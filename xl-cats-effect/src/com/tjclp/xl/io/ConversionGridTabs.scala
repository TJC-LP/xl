package com.tjclp.xl.io

import java.nio.file.Files
import java.util.zip.{ZipEntry, ZipOutputStream}
import scala.collection.mutable
import scala.jdk.CollectionConverters.*
import scala.util.Using
import scala.util.boundary, boundary.break
import scala.xml.{Elem, NamespaceBinding}

import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{
  ContentTypes,
  PreservedSheetKind,
  Relationships,
  SheetKinds,
  XlsxReader,
  XmlUtil
}
import com.tjclp.xl.ooxml.xlsb.{Biff12, Biff12Out}
import com.tjclp.xl.sheets.Sheet

/**
 * Use the ordinary sheet codec for the common cell, formula, style and layout grammar of XLM and
 * dialog sheets. The projection package is private, temporary, and never executed.
 */
private[io] object ConversionGridTabs:
  final case class Tab(
    name: String,
    rid: String,
    path: String,
    kind: PreservedSheetKind,
    relType: String
  ):
    def dialog: Boolean = kind == PreservedSheetKind.Dialog
    def directory: String = if dialog then "dialogsheets" else "macrosheets"
    def contentType(binary: Boolean): String = if dialog then
      if binary then "application/vnd.ms-excel.dialogsheet"
      else "application/vnd.openxmlformats-officedocument.spreadsheetml.dialogsheet+xml"
    else if binary then
      if kind == PreservedSheetKind.InternationalMacro then
        "application/vnd.ms-excel.intlmacrosheet"
      else "application/vnd.ms-excel.macrosheet"
    else if kind == PreservedSheetKind.InternationalMacro then
      "application/vnd.ms-excel.intlmacrosheet+xml"
    else "application/vnd.ms-excel.macrosheet+xml"

  /** Find local qualifiers whose cells would disappear when the destination omits a tab. */
  final class RemovedTabs(physical: Vector[String], removed: Set[String]):
    private def key(s: String) = s.toUpperCase(java.util.Locale.ROOT)
    private val slots = physical.iterator.map(key).zipWithIndex.toMap
    private val gone = removed.map(key)
    private val omittedSlots = gone.flatMap(slots.get)

    def referencedBy(formula: String): Boolean = boundary:
      if gone.isEmpty || !formula.contains('!') then break(false)
      def affected(parts: Vector[String]) = parts match
        case Vector(one) => gone(key(one))
        case Vector(start, end) =>
          (for a <- slots.get(key(start)); b <- slots.get(key(end))
          yield omittedSlots.exists(i => i >= a.min(b) && i <= a.max(b))).getOrElse(false)
        case _ => false
      def nameChar(ch: Char) = ch.isLetterOrDigit || ch == '_' || ch == '.' || ch == '\\'
      var pos = 0
      def quoted(delimiter: Char): String =
        pos += 1
        val value = new StringBuilder
        while pos < formula.length do
          val ch = formula(pos)
          pos += 1
          if ch != delimiter then value += ch
          else if pos < formula.length && formula(pos) == delimiter then
            value += ch
            pos += 1
          else return value.result()
        value.result()
      var endpoints = Vector.empty[String]
      var foreign = false
      var afterColon = false
      while pos < formula.length do
        formula(pos) match
          case '"' =>
            quoted('"')
            endpoints = Vector.empty; foreign = false; afterColon = false
          case '[' =>
            var depth = 1
            pos += 1
            while pos < formula.length && depth > 0 do
              if formula(pos) == '[' then depth += 1
              else if formula(pos) == ']' then depth -= 1
              pos += 1
            endpoints = Vector.empty; foreign = true; afterColon = false
          case ':' =>
            pos += 1; afterColon = endpoints.nonEmpty
          case '!' =>
            if !foreign && affected(endpoints) then break(true)
            endpoints = Vector.empty; foreign = false; afterColon = false; pos += 1
          case ch if ch == '\'' || nameChar(ch) =>
            val value =
              if ch == '\'' then quoted(ch)
              else
                val start = pos
                while pos < formula.length && nameChar(formula(pos)) do pos += 1
                formula.substring(start, pos)
            val pieces = value.split(":", -1).toVector
            endpoints = if afterColon then endpoints ++ pieces else pieces
            foreign = foreign || value.contains('[') || value.contains(']')
            afterColon = false
          case _ =>
            endpoints = Vector.empty; foreign = false; afterColon = false; pos += 1
      false

  def asBinary(
    bytes: Array[Byte],
    path: String,
    dialog: Boolean,
    toWorksheet: Boolean
  ): XLResult[Array[Byte]] =
    if !dialog then Right(bytes)
    else
      val out = new java.io.ByteArrayOutputStream()
      var data = false
      var appended = false
      Biff12
        .foldFrames(path, bytes, ()) { (_, r) =>
          if toWorksheet && !appended && Set(535, 678, 477, 476, 478, 479, 550, 551, 552, 638, 644,
              130)(r.kind)
          then
            out.write(Biff12Out.encode(p => { p.record(145); p.record(146) })); appended = true
          r.kind match
            case 147 =>
              val p = r.payloadBytes
              if p.isEmpty then Left(r.invalid("incomplete sheet properties"))
              else
                p(0) = (if toWorksheet then p(0) & ~16 else p(0) | 16).toByte
                out.write(Biff12Out.encode(_.record(147, p))); Right(())
            case 145 if !toWorksheet => data = true; Right(())
            case 146 if !toWorksheet => data = false; Right(())
            case _ if !toWorksheet && (data || r.kind == 148) => Right(())
            case _ => out.write(bytes, r.frameOffset, r.endOffset - r.frameOffset); Right(())
        }
        .map(_ => out.toByteArray)

  private def worksheetXml(root: Elem, dialog: Boolean): Elem =
    val shell = <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>
    val plain = shell.copy(attributes = root.attributes, scope = root.scope, child = root.child)
    if dialog && !(root.child.exists(_.label == "sheetData")) then
      ConversionPackage.insert(
        plain,
        XmlUtil.elem("sheetData")(),
        Set(
          "sheetProtection",
          "printOptions",
          "pageMargins",
          "pageSetup",
          "headerFooter",
          "drawing",
          "legacyDrawing",
          "extLst"
        )
      )
    else plain

  def specialXml(root: Elem, dialog: Boolean): Elem =
    if dialog then
      root.copy(
        label = "dialogsheet",
        child = root.child.filterNot(n => Set("dimension", "sheetData", "cols")(n.label))
      )
    else
      root.copy(
        prefix = "xm",
        label = "macrosheet",
        scope =
          NamespaceBinding("xm", "http://schemas.microsoft.com/office/excel/2006/main", root.scope)
      )

  def project(
    source: XlsbImport.Package,
    types: ContentTypes,
    main: String,
    bookRels: Relationships,
    binary: Boolean,
    extra: Vector[Tab]
  ): XLResult[Map[String, Sheet]] = boundary:
    import ConversionPackage.*
    if extra.isEmpty then break(Right(Map.empty))
    def take[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    val ext = if binary then "bin" else "xml"
    val aliases = Iterator
      .from(1)
      .map(i => s"xl/worksheets/sheet$i.$ext")
      .filterNot(p => Option(source.zip.getEntry(p)).nonEmpty)
    val entries = mutable.LinkedHashMap.empty[String, Array[Byte]]
    var overrides = types.overrides
    val targets = extra.map { t =>
      val alias = aliases.next()
      entries.update(
        alias,
        if binary then take(asBinary(take(source.part(t.path)), t.path, t.dialog, true))
        else xmlBytes(worksheetXml(take(source.xmlPart(t.path)), t.dialog))
      )
      overrides = overrides.updated(
        "/" + alias,
        if binary then "application/vnd.ms-excel.worksheet" else XmlUtil.ctWorksheet
      )
      val rp = relsPath(t.path)
      if Option(source.zip.getEntry(rp)).nonEmpty then
        val normalized = take(source.relationships(rp)).relationships.map { r =>
          if r.targetMode.contains("External") then r
          else r.copy(target = relative(alias, take(source.target(t.path, r))))
        }
        entries.update(relsPath(alias), xmlBytes(Relationships(normalized).toXml))
      t.rid -> relative(main, alias)
    }.toMap
    val rels = bookRels.relationships.map(r =>
      targets
        .get(r.id)
        .fold(r)(target => r.copy(`type` = XmlUtil.relTypeWorksheet, target = target))
    )
    entries.update(relsPath(main), xmlBytes(Relationships(rels).toXml))
    entries.update("[Content_Types].xml", xmlBytes(types.copy(overrides = overrides).toXml))
    val temp = Files.createTempFile("xl-tab-projection-", "." + ext)
    try
      Using.resource(new ZipOutputStream(Files.newOutputStream(temp))) { zip =>
        source.zip
          .entries()
          .asScala
          .filterNot(_.isDirectory)
          .filterNot(e => entries.contains(e.getName))
          .foreach { e =>
            zip.putNextEntry(new ZipEntry(e.getName))
            Using.resource(take(source.openPart(e.getName)))(_.transferTo(zip))
            zip.closeEntry()
          }
        entries.foreach { (name, bytes) =>
          zip.putNextEntry(new ZipEntry(name)); zip.write(bytes); zip.closeEntry()
        }
      }
      val names = extra.map(_.name).toSet
      val model =
        if binary then XlsbImport.readPreserving(temp, XlsxReader.ReaderConfig.permissive)
        else XlsxReader.read(temp, XlsxReader.ReaderConfig.permissive)
      model.flatMap { wb =>
        val found =
          wb.sheets.filter(s => names.contains(s.name.value)).map(s => s.name.value -> s).toMap
        Either.cond(
          found.keySet == names,
          found,
          XLError.InvalidWorkbook("could not project every macro or dialog sheet")
        )
      }
    finally Files.deleteIfExists(temp)
