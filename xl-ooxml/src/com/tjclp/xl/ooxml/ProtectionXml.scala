package com.tjclp.xl.ooxml

import java.util.Base64
import scala.util.Try
import scala.xml.{Elem, Node, UnprefixedAttribute}
import cats.syntax.all.*
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.protection.*

/**
 * CT_WorkbookProtection / CT_SheetProtection. Updating one option changes only its corresponding
 * attributes on a source element. Other namespaces, children, and untouched verifier text ride.
 */
private[xl] object ProtectionXml:
  /**
   * Resolve an XF's active protection, including a referenced style master. Dormant XF children
   * keep their original bytes in the source stylesheet.
   */
  def cell(xf: Node, masters: scala.collection.Seq[Node]): Option[CellProtection] =
    def active(node: Node): Option[CellProtection] =
      val apply = node \@ "applyProtection"
      if apply == "0" || apply == "false" then None
      else
        (node \ "protection").headOption
          .map { p =>
            CellProtection(!Set("0", "false")(p \@ "locked"), Set("1", "true")(p \@ "hidden"))
          }
          .orElse(Option.when(apply == "1" || apply == "true")(CellProtection()))
    active(xf).orElse(
      masters
        .lift((xf \@ "xfId").toIntOption.getOrElse(0))
        .flatMap(active)
        .filter(_ != CellProtection())
    )

  private def field(prefix: String, key: String) =
    if prefix.isEmpty then key else prefix + key.capitalize
  private def attr(e: Elem, k: String) = e.attribute(k).map(_.text)
  private def flag(e: Elem, k: String, default: Boolean): XLResult[Boolean] =
    attr(e, k).fold[XLResult[Boolean]](Right(default)) {
      case "1" | "true" => Right(true); case "0" | "false" => Right(false);
      case _ => Left(XLError.ParseError(e.label, s"invalid boolean attribute $k"))
    }

  private def password(
    e: Elem,
    prefix: String,
    legacyKey: String = "password"
  ): XLResult[ProtectionPassword] =
    def get(k: String) = attr(e, field(prefix, k))
    def bytes(k: String): XLResult[Vector[Byte]] =
      get(k).toRight(XLError.ParseError(e.label, s"missing verifier $k")).flatMap { s =>
        Try(Base64.getDecoder.decode(s.filterNot(_.isWhitespace)).toVector).toEither.left
          .map(_ => XLError.ParseError(e.label, s"invalid verifier $k"))
      }
    for
      legacy <- get(legacyKey).traverse(LegacyProtectionHash.fromHex)
      iso <-
        if Vector("algorithmName", "hashValue", "saltValue", "spinCount")
            .forall(k => get(k).isEmpty)
        then Right(None)
        else
          for
            alg <- get("algorithmName").toRight(
              XLError.ParseError(e.label, "missing verifier algorithm")
            )
            hash <- bytes("hashValue"); salt <- bytes("saltValue")
            n <- get("spinCount")
              .flatMap(_.toLongOption)
              .toRight(XLError.ParseError(e.label, "invalid protection spin count"))
            v <- ProtectionHash.fromStored(alg, hash, salt, n)
          yield Some(v)
    yield ProtectionPassword(legacy, iso)

  def fileSharing(e: Elem): XLResult[FileSharing] = for
    rec <- flag(e, "readOnlyRecommended", false)
    verifier <- password(e, "", "reservationPassword")
  yield FileSharing(rec, attr(e, "userName"), verifier)

  def book(e: Elem): XLResult[WorkbookProtection] = for
    structure <- flag(e, "lockStructure", false); windows <- flag(e, "lockWindows", false);
    revision <- flag(e, "lockRevision", false)
    pwd <- password(e, "workbook"); revs <- password(e, "revisions")
  yield WorkbookProtection(structure, windows, revision, pwd, revs)

  def sheet(e: Elem): XLResult[SheetProtection] = for
    enabled <- flag(e, "sheet", false)
    blocked <- SheetAction.values.toVector.traverse(a =>
      flag(e, a.attribute, a.blockedByDefault).map(v => Option.when(v)(a))
    )
    pwd <- password(e, "")
  yield SheetProtection(enabled, blocked.flatten.toSet, pwd)

  private def attributes(prefix: String, p: ProtectionPassword): Map[String, String] =
    p.legacy.map(h => field(prefix, "password") -> h.hex).toList.toMap ++ p.iso.toList.flatMap {
      h =>
        Vector(
          "algorithmName" -> h.algorithm,
          "hashValue" -> Base64.getEncoder.encodeToString(h.hash.toArray),
          "saltValue" -> Base64.getEncoder.encodeToString(h.salt.toArray),
          "spinCount" -> h.spinCount.toString
        ).map((k, v) => field(prefix, k) -> v)
    }

  def attrs(s: FileSharing): Map[String, String] =
    attributes("", s.reservation).map {
      case ("password", value) => "reservationPassword" -> value
      case a => a
    } ++ s.userName.map("userName" -> _) ++ Option.when(s.readOnlyRecommended)(
      "readOnlyRecommended" -> "1"
    )

  def fileSharingElement(old: Option[Elem], next: Option[FileSharing]): Option[Elem] =
    overlay(old, next, "fileSharing", fileSharing, attrs)

  def attrs(s: WorkbookProtection): Map[String, String] =
    Vector(
      "lockStructure" -> s.lockStructure,
      "lockWindows" -> s.lockWindows,
      "lockRevision" -> s.lockRevision
    ).collect { case (k, true) => k -> "1" }.toMap ++ attributes(
      "workbook",
      s.workbook
    ) ++ attributes("revisions", s.revisions)

  def attrs(s: SheetProtection): Map[String, String] =
    SheetAction.values.toVector.collect {
      case a if a.blockedByDefault != s.blocked(a) =>
        a.attribute -> (if s.blocked(a) then "1" else "0")
    }.toMap ++
      Option.when(s.enabled)("sheet" -> "1").toList ++ attributes("", s.password)

  private def overlay[A](
    old: Option[Elem],
    next: Option[A],
    tag: String,
    read: Elem => XLResult[A],
    encode: A => Map[String, String]
  ): Option[Elem] =
    next.map { model =>
      old match
        case None => XmlUtil.elem(tag, encode(model).toVector.sortBy(_._1)*)()
        case Some(e) =>
          val before = read(e).map(encode).getOrElse(Map.empty)
          val after = encode(model)
          (before.keySet ++ after.keySet).toVector.sorted
            .filter(k => before.get(k) != after.get(k))
            .foldLeft(e) { (x, k) =>
              val tail = x.attributes.remove(k)
              x.copy(attributes = after.get(k).fold(tail)(v => new UnprefixedAttribute(k, v, tail)))
            }
    }
  def bookElement(old: Option[Elem], next: Option[WorkbookProtection]): Option[Elem] =
    overlay(old, next, "workbookProtection", book, attrs)
  def sheetElement(old: Option[Elem], next: Option[SheetProtection]): Option[Elem] =
    overlay(old, next, "sheetProtection", sheet, attrs)
