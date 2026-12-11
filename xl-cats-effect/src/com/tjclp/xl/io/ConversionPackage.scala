package com.tjclp.xl.io

import java.io.{ByteArrayInputStream, ByteArrayOutputStream}
import java.nio.charset.StandardCharsets.UTF_8
import java.nio.file.{Files, Path}
import java.time.LocalDateTime
import java.util.zip.{CRC32, ZipEntry, ZipInputStream, ZipOutputStream}
import com.tjclp.xl.ooxml.OpcPartName
import scala.collection.mutable
import scala.util.Using
import scala.util.boundary, boundary.break
import scala.xml.{Elem, NamespaceBinding, Null, PrefixedAttribute, TopScope}

import cats.syntax.all.*
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{ContentTypes, Relationship, Relationships, XmlSecurity, XmlUtil}
import com.tjclp.xl.ooxml.writer.Compression
import com.tjclp.xl.ooxml.xlsb.{Biff12, Biff12Out, XlsbProtection, XlsbPageSetup, XlsbSheetHints}

/** A destination package under construction, including byte-preserved OPC relationship closures. */
private[io] final class ConversionPackage(
  initial: Vector[(String, Array[Byte])],
  initialTypes: ContentTypes
):
  import ConversionPackage.*

  private val entries = mutable.LinkedHashMap.from(initial)
  private var types = initialTypes
  private val transferredRels = mutable.Set.empty[String]
  private val reserved = mutable.Set.from(initial.map(_._1))
  private val transferred = mutable.LinkedHashMap.empty[String, String]

  def hasPart(path: String): Boolean = entries.contains(path)

  def wasTransferred(path: String): Boolean =
    transferred.contains(path) || transferredRels.contains(path)
  def reserve(name: String): Unit = { reserved += name; () }
  def copied: Vector[String] = transferred.valuesIterator.toVector
  def add(name: String, bytes: Array[Byte], typ: String): Unit =
    entries.update(name, bytes)
    reserved += name
    types = types.copy(overrides = types.overrides.updated("/" + name, typ))

  def contentType(name: String, typ: String): Unit =
    types = types.copy(overrides = types.overrides.updated("/" + name, typ))

  def bytes(name: String): XLResult[Array[Byte]] =
    entries.get(name).toRight(XLError.InvalidWorkbook(s"missing destination part $name"))

  def applyStyles(
    path: String,
    binary: Boolean,
    positions: ConversionStylePositions
  ): XLResult[Unit] =
    (if binary then bytes(path).flatMap(positions.applyBinary(path, _))
     else xml(path).flatMap(positions.applyXml).map(xmlBytes))
      .map(b => entries.update(path, b))

  def xml(name: String): XLResult[Elem] = entries
    .get(name)
    .toRight(XLError.InvalidWorkbook(s"missing destination part $name"))
    .flatMap(b => XmlSecurity.parseSafe(new String(b, UTF_8), name))

  def binaryPart(name: String): XLResult[Array[Byte]] =
    entries.get(name).toRight(XLError.InvalidWorkbook(s"missing destination part $name"))

  def editBinary(name: String)(f: Array[Byte] => XLResult[Array[Byte]]): XLResult[Unit] =
    entries
      .get(name)
      .toRight(XLError.InvalidWorkbook(s"missing destination part $name"))
      .flatMap(f)
      .map(b => entries.update(name, b))

  def editXml(name: String)(f: Elem => Elem): XLResult[Unit] =
    xml(name).map(root => entries.update(name, xmlBytes(f(root))))

  def relations(owner: String): XLResult[Relationships] =
    val path = relsPath(owner)
    if !entries.contains(path) then Right(Relationships.empty)
    else xml(path).flatMap(e => Relationships.fromXml(e).left.map(XLError.ParseError(path, _)))

  def attach(
    owner: String,
    kind: String,
    absTarget: String,
    preferred: Option[String] = None
  ): XLResult[String] =
    relations(owner).map { rels =>
      val taken = rels.relationships.iterator.map(_.id).toSet
      val id = preferred
        .filterNot(taken.contains)
        .getOrElse(Iterator.from(1).map(i => s"rIdXlTransfer$i").dropWhile(taken.contains).next())
      val rel = Relationship(id, kind, relative(owner, absTarget))
      entries.update(relsPath(owner), xmlBytes(Relationships(rels.relationships :+ rel).toXml))
      id
    }

  /**
   * Copies source assets under the same names when available. Only relationship paths are rewritten
   * on relocation. Records inside drawing, chart, media, and VBA parts stay untouched.
   */
  def transfer(
    source: XlsbImport.Package,
    sourceTypes: ContentTypes,
    root: String,
    replacement: Option[String] = None
  ): XLResult[String] = boundary:
    val queue = mutable.Queue.empty[String]
    // Publish the entire relationship closure together. A failed optional transfer must
    // leave its names reusable and its incomplete parts out of a lossy conversion.
    val planned = mutable.LinkedHashMap.empty[String, String]
    val newNames = mutable.Set.empty[String]
    val parts = Vector.newBuilder[(String, Array[Byte], String)]
    val relationships = Vector.newBuilder[(String, String, Array[Byte])]
    def taken(name: String): Boolean = reserved(name) || newNames(name)
    def allocated(path: String): String = transferred.getOrElse(
      path,
      planned.getOrElseUpdate(
        path, {
          val name =
            if path == root && replacement.nonEmpty then replacement.getOrElse(path)
            else if !taken(path) then path
            else
              val dir = parent(path)
              val leaf = path.drop(dir.length)
              Iterator
                .from(1)
                .map(i => s"${dir}xlTransfer${i}_$leaf")
                .dropWhile(taken)
                .next()
          newNames += name
          queue.enqueue(path)
          name
        }
      )
    )
    val targetRoot = allocated(root)
    while queue.nonEmpty do
      val from = queue.dequeue()
      val to = planned(from)
      val typ = mime(sourceTypes, from).getOrElse(
        break(Left(XLError.ParseError(from, "missing content type")))
      )
      val data = source.part(from).fold(e => break(Left(e)), identity)
      parts += ((to, data, typ))
      val relFile = relsPath(from)
      if source.entry(relFile).isDefined then
        val old = source.relationships(relFile).fold(e => break(Left(e)), identity)
        val changed = old.relationships.map { r =>
          // An Excel shape can point to a cell or defined name in this workbook with a
          // fragment-only hyperlink. There is no OPC part to copy for that relationship.
          if r.targetMode.contains("External") || r.`type` == XmlUtil.relTypeHyperlink && r.target
              .startsWith("#")
          then r
          else
            val dep = source.target(from, r).fold(e => break(Left(e)), identity)
            val dest = allocated(dep)
            if to == from && dest == dep then r else r.copy(target = relative(to, dest))
        }
        val raw =
          if changed == old.relationships then
            source.part(relFile).fold(e => break(Left(e)), identity)
          else xmlBytes(Relationships(changed).toXml)
        relationships += ((relFile, relsPath(to), raw))
    parts.result().foreach((name, data, typ) => add(name, data, typ))
    relationships.result().foreach { (from, to, data) =>
      entries.update(to, data)
      transferredRels += from
    }
    transferred ++= planned
    Right(targetRoot)

  /** The workbook/sheet VBA code name is embedded in the main binary property record. */
  def setCodeName(owner: String, binary: Boolean, sheet: Boolean, name: String): XLResult[Unit] =
    val kind = if sheet then 147 else 153
    if binary then
      entries.get(owner).toRight(XLError.InvalidWorkbook(s"missing destination $owner")).flatMap {
        bytes =>
          val field = if sheet then 19 else 8
          Biff12
            .foldFrames(owner, bytes, Option.empty[Biff12.Record])((found, r) =>
              Right(found.orElse(Option.when(r.kind == kind)(r)))
            )
            .flatMap(_.toRight(XLError.ParseError(owner, "no workbook or worksheet properties")))
            .flatMap { r =>
              r.string(field, 32767).map { _ =>
                val record = Biff12Out.encode(
                  _.record(
                    kind,
                    Biff12Out.encode { p =>
                      p.bytes(r.payloadBytes.take(field)); p.wideString(name)
                    }
                  )
                )
                entries.update(
                  owner,
                  bytes.take(r.frameOffset) ++ record ++ bytes.drop(r.endOffset)
                )
              }
            }
      }
    else
      editXml(owner) { root =>
        val tag = if sheet then "sheetPr" else "workbookPr"
        val attr = new scala.xml.UnprefixedAttribute("codeName", name, Null)
        if root.child.exists(_.label == tag) then
          root.copy(child = root.child.map {
            case e: Elem if e.label == tag => e % attr
            case n => n
          })
        else
          val e = Elem(root.prefix, tag, attr, root.scope, true)
          if sheet then root.copy(child = e +: root.child)
          else
            insert(
              root,
              e,
              Set("bookViews", "sheets", "workbookProtection", "definedNames", "calcPr")
            )
      }

  def setPrint(owner: String, binary: Boolean, print: XlsbPageSetup.Print): XLResult[Unit] =
    if !binary then
      editXml(owner) { root =>
        val late = Set(
          "rowBreaks",
          "colBreaks",
          "customProperties",
          "cellWatches",
          "ignoredErrors",
          "smartTags",
          "drawing",
          "legacyDrawing",
          "legacyDrawingHF",
          "picture",
          "oleObjects",
          "controls",
          "webPublishItems",
          "tableParts",
          "extLst"
        )
        val without =
          root.copy(child = root.child.filterNot(n => Set("printOptions", "pageSetup")(n.label)))
        val a = print.options.fold(without)(e =>
          insert(without, e, late ++ Set("pageMargins", "headerFooter"))
        )
        print.setup.fold(a)(e => insert(a, e, late + "headerFooter"))
      }
    else
      for
        bytes <- entries.get(owner).toRight(XLError.InvalidWorkbook(s"missing destination $owner"))
        records <- XlsbPageSetup.records(print)
        changed <- {
          val out = new java.io.ByteArrayOutputStream()
          var opts = records._1
          var setup = records._2
          Biff12
            .foldFrames(owner, bytes, ()) { (_, r) =>
              if Set(477, 476, 478, 479, 550, 551, 660, 130)(r.kind) then {
                opts.foreach(out.write); opts = None
              }
              if Set(478, 479, 550, 551, 660, 130)(r.kind) then {
                setup.foreach(out.write); setup = None
              }
              if r.kind != 477 && r.kind != 478 then
                out.write(bytes, r.frameOffset, r.endOffset - r.frameOffset)
              Right(())
            }
            .map(_ => out.toByteArray)
        }
      yield entries.update(owner, changed)

  def setHint(owner: String, binary: Boolean, sheet: Boolean, e: Elem): XLResult[Unit] =
    if !binary then
      editXml(owner) { root =>
        if sheet then
          insert(
            root,
            e,
            Set(
              "conditionalFormatting",
              "dataValidations",
              "hyperlinks",
              "printOptions",
              "pageMargins",
              "pageSetup",
              "headerFooter",
              "drawing",
              "legacyDrawing",
              "tableParts",
              "extLst"
            )
          )
        else
          insert(
            root,
            e,
            Set("smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst")
          )
      }
    else
      for
        raw <- entries.get(owner).toRight(XLError.InvalidWorkbook(s"missing destination $owner"))
        b <- XlsbSheetHints.record(e, sheet)
        pos <- Biff12
          .foldFrames(owner, raw, Option.empty[Int]) { (at, r) =>
            val legal =
              if sheet then Set(461, 573, 494, 477, 476, 478, 479, 550, 551, 660, 130)
              else Set(155, 132)
            Right(at.orElse(Option.when(legal(r.kind))(r.frameOffset)))
          }
          .flatMap(_.toRight(XLError.ParseError(owner, "missing sheet/workbook end")))
      yield entries.update(owner, raw.take(pos) ++ b ++ raw.drop(pos))

  def setProtection(
    owner: String,
    binary: Boolean,
    kind: XlsbProtection.Owner,
    element: Elem
  ): XLResult[Unit] =
    if binary then
      for
        raw <- entries.get(owner).toRight(XLError.InvalidWorkbook(s"missing destination $owner"))
        updated <- com.tjclp.xl.ooxml.xlsb.XlsbProtectionEdits.setElement(owner, raw, kind, element)
      yield entries.update(owner, updated)
    else
      editXml(owner) { root =>
        val cleaned = root.copy(child = root.child.filterNot(_.label == element.label))
        if kind == XlsbProtection.Owner.Book then
          insert(cleaned, element, Set("bookViews", "sheets", "definedNames", "calcPr", "extLst"))
        else
          val last =
            cleaned.child.lastIndexWhere(n => n.label == "sheetData" || n.label == "sheetCalcPr")
          cleaned.copy(child = cleaned.child.patch(last + 1, Seq(element), 0))
      }

  def reclassifySheet(
    main: String,
    from: String,
    to: String,
    typeName: String,
    relType: String,
    binary: Boolean,
    dialog: Boolean
  ): XLResult[Unit] =
    for
      raw <- entries.get(from).toRight(XLError.InvalidWorkbook(s"missing generated sheet $from"))
      changed <-
        if binary then ConversionGridTabs.asBinary(raw, from, dialog, false)
        else xml(from).map(e => xmlBytes(ConversionGridTabs.specialXml(e, dialog)))
      saved <- relations(from)
      adjusted = saved.relationships.map { r =>
        if r.targetMode.contains("External") then r
        else
          val resolved = Path
            .of(parent(from))
            .resolve(r.target)
            .normalize()
            .toString
            .replace('\\', '/')
            .stripPrefix("/")
          r.copy(target = relative(to, resolved))
      }
      _ <- replaceSheet(main, from, to, typeName, relType, changed, Relationships(adjusted))
    yield ()

  def replaceSheet(
    main: String,
    placeholder: String,
    destination: String,
    mime: String,
    relType: String,
    bytes: Array[Byte],
    sheetRels: Relationships
  ): XLResult[Unit] =
    relations(main).flatMap { current =>
      val expected = relative(main, placeholder)
      current.relationships
        .find(r => r.target == expected || r.target == "/" + placeholder)
        .toRight(XLError.InvalidWorkbook(s"missing placeholder sheet relationship $placeholder"))
        .map { rel =>
          entries.remove(placeholder)
          entries.remove(relsPath(placeholder))
          types = types.copy(overrides = types.overrides.removed("/" + placeholder))
          add(destination, bytes, mime)
          if sheetRels.relationships.nonEmpty then
            entries.update(relsPath(destination), xmlBytes(sheetRels.toXml))
          val changed = current.relationships.map(r =>
            if r.id == rel.id then r.copy(`type` = relType, target = relative(main, destination))
            else r
          )
          entries.update(relsPath(main), xmlBytes(Relationships(changed).toXml))
        }
    }

  def addDrawing(
    sheetPath: String,
    id: String,
    binary: Boolean,
    legacy: Boolean = false
  ): XLResult[Unit] =
    if binary then
      entries.get(sheetPath).toRight(XLError.InvalidWorkbook(s"missing sheet $sheetPath")).flatMap {
        raw =>
          // A newly generated binary worksheet has a single drawing slot before legacy drawings,
          // sheet pictures, OLE/controls, table references, and the final extension blocks.
          val following =
            if legacy then Set(552, 553, 638, 644, 660, 130)
            else Set(551, 552, 553, 638, 644, 660, 130)
          Biff12
            .foldFrames(sheetPath, raw, Option.empty[Int])((position, r) =>
              Right(position.orElse(Option.when(following(r.kind))(r.frameOffset)))
            )
            .flatMap(_.toRight(XLError.ParseError(sheetPath, "no drawing insertion point")))
            .map { at =>
              val drawing = Biff12Out.encode(
                _.record(if legacy then 551 else 550, Biff12Out.encode(_.wideString(id)))
              )
              entries.update(sheetPath, raw.take(at) ++ drawing ++ raw.drop(at))
            }
      }
    else
      editXml(sheetPath) { root =>
        val element = relatedElem(if legacy then "legacyDrawing" else "drawing", id, root)
        insert(
          root,
          element,
          Set(
            "legacyDrawing",
            "legacyDrawingHF",
            "picture",
            "oleObjects",
            "controls",
            "webPublishItems",
            "tableParts",
            "extLst"
          )
        )
      }

  def addPivotCaches(owner: String, binary: Boolean, refs: Vector[(Long, String)]): XLResult[Unit] =
    if binary then
      entries.get(owner).toRight(XLError.InvalidWorkbook("missing binary workbook")).flatMap {
        source =>
          Biff12
            .fold(owner, source, 131, 132, Option.empty[Int]) { (found, r) =>
              // All earlier workbook sections have already been emitted in file order.
              // Insert before the trailing metadata and FRTWORKBOOK extension collections.
              Right(if Set(144, 354, 39, 157, 549, 397)(r.kind) then Some(r.endOffset) else found)
            }
            .flatMap(_.toRight(XLError.ParseError(owner, "missing pivot cache insertion point")))
            .map { at =>
              val ids = Biff12Out.encode { p =>
                p.record(384);
                refs.foreach { (id, rid) =>
                  p.record(386, Biff12Out.encode(b => { b.int(id.toInt); b.wideString(rid) }));
                  p.record(387)
                };
                p.record(385)
              }
              entries.update(owner, source.take(at) ++ ids ++ source.drop(at))
            }
      }
    else
      editXml(owner) { root =>
        val nodes = refs.map { (id, rid) =>
          relatedElem("pivotCache", rid, root) % new scala.xml.UnprefixedAttribute(
            "cacheId",
            id.toString,
            Null
          )
        }
        val wrapper = <pivotCaches>{nodes}</pivotCaches>
        insert(
          root,
          wrapper,
          Set(
            "smartTagPr",
            "smartTagTypes",
            "webPublishing",
            "fileRecoveryPr",
            "webPublishObjects",
            "extLst"
          )
        )
      }

  def write(path: Path, compression: Compression): XLResult[Unit] =
    entries.update("[Content_Types].xml", xmlBytes(types.toXml))
    XlsbFiles.atomicWrite(path) { tmp =>
      Using.resource(new ZipOutputStream(Files.newOutputStream(tmp))) { zip =>
        entries.foreach { (name, bytes) =>
          val entry = new ZipEntry(name)
          entry.setTimeLocal(LocalDateTime.of(1980, 1, 2, 0, 0))
          entry.setMethod(compression.zipMethod)
          if compression == Compression.Stored then
            val crc = new CRC32()
            crc.update(bytes)
            entry.setSize(bytes.length.toLong)
            entry.setCrc(crc.getValue)
          zip.putNextEntry(entry)
          zip.write(bytes)
          zip.closeEntry()
        }
      }
      Right(())
    }

private[io] object ConversionPackage:
  def from(parts: Vector[(String, Array[Byte])]): XLResult[ConversionPackage] =
    for
      bytes <- parts
        .find(_._1 == "[Content_Types].xml")
        .map(_._2)
        .toRight(XLError.InvalidWorkbook("missing content types"))
      xml <- XmlSecurity.parseSafe(new String(bytes, UTF_8), "[Content_Types].xml")
      types <- ContentTypes.fromXml(xml).left.map(XLError.ParseError("[Content_Types].xml", _))
    yield new ConversionPackage(parts, types)

  def unzip(bytes: Array[Byte]): Vector[(String, Array[Byte])] =
    Using.resource(new ZipInputStream(new ByteArrayInputStream(bytes))) { zip =>
      Iterator
        .continually(Option(zip.getNextEntry))
        .takeWhile(_.nonEmpty)
        .flatten
        .filterNot(_.isDirectory)
        .map(e => e.getName -> zip.readAllBytes())
        .toVector
    }

  def parent(path: String): String = path.take(path.lastIndexOf('/') + 1)
  def relsPath(owner: String): String =
    parent(owner) + "_rels/" + owner.drop(parent(owner).length) + ".rels"
  def relative(owner: String, target: String): String =
    OpcPartName.relative(owner, target)
  def xmlBytes(elem: Elem): Array[Byte] = XmlUtil.compact(elem).getBytes(UTF_8)
  def mime(ct: ContentTypes, path: String): Option[String] = ct.contentType(path)
  def relatedElem(tag: String, id: String, root: Elem): Elem =
    Elem(
      root.prefix,
      tag,
      new PrefixedAttribute("r", "id", id, Null),
      NamespaceBinding("r", XmlUtil.nsRelationships, root.scope),
      minimizeEmpty = true
    )
  def insert(root: Elem, elem: Elem, before: Set[String]): Elem =
    val (leading, trailing) = root.child.span(n => !before(n.label))
    root.copy(child = leading ++ (elem +: trailing))
