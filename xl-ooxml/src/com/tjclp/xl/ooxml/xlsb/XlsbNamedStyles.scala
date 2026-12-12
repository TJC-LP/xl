package com.tjclp.xl.ooxml.xlsb

import java.io.ByteArrayInputStream
import java.nio.charset.StandardCharsets
import java.util.Locale
import scala.collection.mutable
import scala.util.Try
import scala.util.boundary, boundary.break
import scala.xml.{Elem, UnprefixedAttribute, XML}
import cats.syntax.all.*
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{XmlSecurity, XmlUtil}

/**
 * Transplant named styles and their complete cell/style XF ancestry into a freshly authored
 * opposite-format package. Target fonts, fills, borders and cell XFs retain their positions. The
 * caller remaps source worksheet, row and column XF references using cellXfForSource.
 */
private[xl] object XlsbNamedStyles:
  import XlsbStyleXml.*
  final case class Overlay(
    bytes: Array[Byte],
    cellXfForSource: Map[Int, Int],
    fontForSource: Map[Int, Int],
    losses: Vector[String],
    numFmtForSource: Map[Int, Int]
  )

  private final case class Data(
    tables: Map[Section, Vector[Elem]],
    xml: Option[Elem],
    bin: Option[Records],
    uids: Map[Int, XlsbStyleUids.Uid] = Map.empty
  ):
    def apply(s: Section): Vector[Elem] = tables.getOrElse(s, Vector.empty)

  def transcode(
    sourcePath: String,
    sourceBytes: Array[Byte],
    sourceBinary: Boolean,
    freshTargetBytes: Array[Byte]
  ): XLResult[Overlay] = for
    source <- load(sourcePath, sourceBytes, sourceBinary)
    target <- load("fresh target styles", freshTargetBytes, !sourceBinary)
    merged <- merge(source, target, !sourceBinary)
    (rows, cellIds, fontIds, paletteLosses, fmtMap) = merged
    out <- target.xml match
      case Some(doc) =>
        Right(
          (
            XmlUtil.compact(xmlOutput(doc, target, rows)).getBytes(StandardCharsets.UTF_8),
            Vector.empty[String]
          )
        )
      case None => binaryOutput(freshTargetBytes, target, rows)
  yield Overlay(out._1, cellIds, fontIds, (paletteLosses ++ out._2).distinct, fmtMap)

  private def children(e: Elem) = e.child.collect { case c: Elem => c }.toVector
  private def prop(e: Elem, k: String) = e.attribute(k).map(_.text)
  private def set(e: Elem, k: String, v: String) =
    e.copy(attributes = new UnprefixedAttribute(k, v, e.attributes.remove(k)))
  private def id(e: Elem, k: String, default: Int = 0): XLResult[Int] =
    prop(e, k).fold[XLResult[Int]](Right(default))(v =>
      v.toIntOption.filter(_ >= 0).toRight(XLError.StyleError(s"invalid $k=$v"))
    )

  private def load(path: String, b: Array[Byte], native: Boolean): XLResult[Data] =
    if native then
      for
        raw <- records(path, b)
        uids <- XlsbStyleUids.read(path, b)
        tables <- sections.traverse(s =>
          raw.rows
            .getOrElse(s, Vector.empty)
            .traverse(r =>
              row(s, r).map(e =>
                if s == names then XlsbStyleUids.attach(e, uids.get(r.frameOffset)) else e
              )
            )
            .map(s -> _)
        )
      yield Data(tables.toMap, None, Some(raw), uids)
    else
      Try(
        XML
          .withSAXParser(XmlSecurity.secureSaxParserFactory().newSAXParser())
          .load(new ByteArrayInputStream(b))
      ).toEither.left.map(e => XLError.ParseError(path, e.toString)).flatMap { doc =>
        if doc.label != "styleSheet" then
          Left(XLError.ParseError(path, "expected SpreadsheetML styleSheet"))
        else
          val groups = children(doc).map(e => e.label -> e).toMap
          val all = sections.map { s =>
            val section =
              if s == indexed then
                groups.get("colors").flatMap(c => children(c).find(_.label == s.xml))
              else groups.get(s.xml)
            s -> section.toList.flatMap(children).toVector.filter(_.label == s.row)
          }
          Right(Data(all.toMap, Some(doc), None))
      }

  /**
   * Keys compare actual style values, ignoring prefixes and harmless XML default spellings. A
   * source component whose full meaning cannot be transcoded is never collapsed onto a
   * superficially equal target projection.
   */
  private def key(section: Section, e: Elem): Either[String, Vector[Byte]] =
    XlsbStyleBinary
      .encode(section.xml, section, e)
      .toOption
      .collect {
        case (b, losses) if losses.isEmpty => b.toVector
      }
      .toRight(XmlUtil.compact(e))

  private def merge(
    source: Data,
    target: Data,
    binaryTarget: Boolean
  ): XLResult[
    (Map[Section, Vector[Elem]], Map[Int, Int], Map[Int, Int], Vector[String], Map[Int, Int])
  ] =
    boundary:
      def error(reason: String): Nothing = break(Left(XLError.StyleError(reason)))
      def value[A](x: XLResult[A]): A = x.fold(e => break(Left(e)), identity)
      val result = mutable.Map.from(target.tables)
      val losses = Vector.newBuilder[String]
      val sourcePalette = source(indexed).map(e => prop(e, "rgb").map(_.toUpperCase(Locale.ROOT)))
      val targetPalette = target(indexed).map(e => prop(e, "rgb").map(_.toUpperCase(Locale.ROOT)))
      if sourcePalette.size > 64 || (source.bin.isDefined && sourcePalette.nonEmpty && sourcePalette.size != 64)
      then error("native indexed palettes require 64 entries")
      val systemPalette = Vector.tabulate(64)(i =>
        com.tjclp.xl.ooxml.style.ColorHelpers.indexedColorToRgb(i).collect {
          case com.tjclp.xl.styles.color.Color.Rgb(v) => f"$v%08X"
        }
      )
      // Some XML producers write only the initial palette positions. POI indexes these from
      // zero; LibreOffice resolves the remaining slots against the default 64-color table.
      val originalColors = sourcePalette ++ systemPalette.drop(sourcePalette.size)
      val targetColors = targetPalette ++ systemPalette.drop(targetPalette.size)
      val different =
        originalColors.indices
          .filter(i =>
            originalColors
              .lift(i)
              .flatten
              .map(_.takeRight(6)) != targetColors.lift(i).flatten.map(_.takeRight(6))
          )
          .toSet
      def indices(items: Iterable[Elem]): Set[Int] = items.iterator
        .flatMap(e =>
          (e +: (e \\ "_").collect { case child: Elem => child }).iterator
            .flatMap(n => prop(n, "indexed").flatMap(_.toIntOption))
        )
        .toSet
      val targetUses =
        target.xml.fold(indices(target.tables.values.flatten))(doc => indices(Vector(doc)))
      val sourceUses = indices(source.tables.values.flatten)
      val keepTarget = targetUses.exists(different) || target.bin.exists(_.dxfCount > 0)
      val materialize = different.nonEmpty && (sourcePalette.isEmpty || keepTarget)
      if materialize && sourceUses.exists(different) then
        losses += "source and target use different indexed colors; imported named-style colors at conflicting indices were resolved to RGB"
      else if sourcePalette.nonEmpty && !keepTarget && sourcePalette != targetPalette then
        val rows = source(indexed)
        val completed =
          if binaryTarget then
            rows ++ systemPalette
              .drop(rows.size)
              .flatten
              .map(rgb => elem("rgbColor", "rgb" -> rgb)())
          else rows
        result.update(indexed, completed)
      def palette(e: Elem): Elem =
        val children = e.child.map { case n: Elem => palette(n); case x => x }
        val base = e.copy(child = children)
        if !materialize then base
        else
          prop(e, "indexed")
            .flatMap(_.toIntOption)
            .filter(different)
            .flatMap(i => originalColors.lift(i).flatten)
            .fold(base) { rgb =>
              set(
                base.copy(attributes = base.attributes.remove("indexed")),
                "rgb",
                "FF" + rgb.takeRight(6)
              )
            }

      def intern(section: Section, inputs: Vector[Elem]): Map[Int, Int] =
        val existing = mutable.ArrayBuffer.from(result.getOrElse(section, Vector.empty))
        val byKey = mutable.Map.empty[Either[String, Vector[Byte]], Int]
        existing.indices.foreach(i => byKey.getOrElseUpdate(key(section, existing(i)), i))
        val mapping = inputs.zipWithIndex.map { (e, i) =>
          val slot =
            byKey.getOrElseUpdate(key(section, e), { val n = existing.size; existing += e; n })
          i -> slot
        }.toMap
        result.update(section, existing.toVector)
        if inputs.isEmpty then Map(0 -> 0) else mapping

      val f = intern(fonts, source(fonts).map(palette));
      val g = intern(fills, source(fills).map(palette))
      val b = intern(borders, source(borders).map(palette))
      // Some producers write localized IDs outside the BrtFmt ranges. Preserve the code in a
      // portable custom slot on import so the XML output can subsequently be written as valid BIFF12.
      val nonportableNative =
        if source.bin.isEmpty then Set.empty[Int]
        else
          source(formats).iterator
            .map(e => value(id(e, "numFmtId")))
            .filter(i => i < 164 && !XlsbStyleWriter.permitsBuiltInDeclaration(i))
            .toSet
      val (temporary, portable) =
        target(formats).partition(e => nonportableNative(value(id(e, "numFmtId"))))
      val fmts = mutable.ArrayBuffer.from(portable)
      val declared = mutable.Map.from(
        fmts.map(e =>
          value(id(e, "numFmtId")) -> prop(e, "formatCode").getOrElse(
            error("missing target format code")
          )
        )
      )
      // A custom format and a localized built-in can have identical format strings but carry
      // different Excel identities. Deduplicate custom definitions against other customs only.
      val customByCode = mutable.LinkedHashMap.empty[String, Int]
      fmts.foreach { e =>
        val slot = value(id(e, "numFmtId"))
        if slot >= 164 then
          prop(e, "formatCode").foreach(code => customByCode.getOrElseUpdate(code, slot))
      }
      val limit = if binaryTarget then 382 else 65535
      def internCustom(fmt: Elem, sourceId: Int, code: String, cap: Int = limit): Int =
        customByCode.get(code).filter(_ <= cap).getOrElse {
          val n =
            if sourceId >= 164 && sourceId <= cap && !declared.contains(sourceId) then sourceId
            else
              (164 to cap)
                .find(i => !declared.contains(i))
                .getOrElse(error("too many custom number formats"))
          fmts += set(fmt, "numFmtId", n.toString)
          declared.update(n, code); customByCode.update(code, n); n
        }
      // The fresh XML writer can already have materialized this same low declaration and referenced
      // it from a cell or master XF. Rehome it without moving either XF table's slots.
      val temporaryIds = temporary.map { e =>
        val i = value(id(e, "numFmtId"));
        val code = prop(e, "formatCode").getOrElse(error("missing target format code"))
        i -> internCustom(e, i, code, 382)
      }.toMap
      if temporaryIds.nonEmpty then
        Vector(masters, cells).foreach { section =>
          result.update(
            section,
            result.getOrElse(section, Vector.empty).map { e =>
              temporaryIds
                .get(value(id(e, "numFmtId")))
                .fold(e)(n => set(e, "numFmtId", n.toString))
            }
          )
        }
      val declaredFormats = source(formats).map { fmt =>
        val i = value(id(fmt, "numFmtId"));
        val code = prop(fmt, "formatCode").getOrElse(error("missing source format code"))
        val slot =
          if i >= 164 then internCustom(fmt, i, code)
          else if nonportableNative(i) then
            losses += s"source XLSB declares nonstandard built-in number format $i; its exact code was assigned a portable custom format"
            internCustom(fmt, i, code, 382)
          else if binaryTarget && !XlsbStyleWriter.permitsBuiltInDeclaration(i) then
            losses += s"XLSB cannot declare a localized override at built-in number format $i; its code was assigned a custom format"
            internCustom(fmt, i, code)
          else
            declared.get(i) match
              case None => fmts += fmt; declared.update(i, code); i
              case Some(existing) if existing == code => i
              case Some(_) =>
                losses += s"target already declares a different code for built-in number format $i; the source code was assigned a custom format"
                internCustom(fmt, i, code)
        i -> slot
      }.toMap
      val fmtMap =
        if source.bin.isDefined && !declaredFormats.contains(65535) && (source(cells) ++ source(
            masters
          )).exists(e => prop(e, "numFmtId").contains("65535"))
        then
          losses += "undeclared source XF number format 65535 was replaced with General"
          declaredFormats.updated(65535, 0)
        else declaredFormats
      result.update(formats, fmts.toVector)

      def xf(e: Elem, parent: Option[Map[Int, Int]]): Elem =
        val fields = Vector(("fontId", f), ("fillId", g), ("borderId", b))
        val mapped = fields.foldLeft(e) { case (x, (attr, slots)) =>
          val old = value(id(e, attr));
          set(x, attr, slots.getOrElse(old, error(s"unresolved source $attr=$old")).toString)
        }
        val format = value(id(e, "numFmtId"))
        if format >= 164 && !fmtMap.contains(format) then
          error(s"missing source custom format $format")
        val out = set(mapped, "numFmtId", fmtMap.getOrElse(format, format).toString)
        parent.fold(out) { ids =>
          val from = value(id(e, "xfId"));
          set(out, "xfId", ids.getOrElse(from, error(s"missing named-style master $from")).toString)
        }
      def identityOf(e: Elem) = prop(e, "name").map(_.toLowerCase(Locale.ROOT))
      def builtinOf(e: Elem) =
        prop(e, "builtinId").map(i => (i, if i == "1" || i == "2" then prop(e, "iLevel") else None))

      // Two named styles may look identical today. Their master XF identities determine which
      // cells change when the user edits one of those styles in Excel.
      val masterRows = mutable.ArrayBuffer.from(result.getOrElse(masters, Vector.empty))
      val targetByName =
        target(names).flatMap(e => identityOf(e).map(_ -> value(id(e, "xfId")))).toMap
      val targetByBuiltin =
        target(names).flatMap(e => builtinOf(e).map(_ -> value(id(e, "xfId")))).toMap
      val srcNames = source(names).groupBy(e => value(id(e, "xfId")))
      val claimed = mutable.Set.empty[Int]
      val masterIds = source(masters).zipWithIndex.map { (raw, i) =>
        val row = xf(raw, None)
        val existing = srcNames
          .getOrElse(i, Vector.empty)
          .iterator
          .flatMap { n =>
            identityOf(n)
              .flatMap(targetByName.get)
              .orElse(builtinOf(n).flatMap(targetByBuiltin.get))
          }
          .find(j =>
            !claimed(j) && masterRows.lift(j).exists(old => key(masters, old) == key(masters, row))
          )
        val slot = existing.getOrElse {
          val j = masterRows.size; masterRows += row; j
        }
        claimed += slot
        i -> slot
      }.toMap
      val cellIds = intern(
        cells,
        source(cells).map(x => xf(x, Some(if masterIds.isEmpty then Map(0 -> 0) else masterIds)))
      )
      val mergedNames = mutable.ArrayBuffer.from(target(names))
      // Match the earliest target slot by either identity, including after replacement.
      val nameSlots = mutable.Map.empty[Option[String], mutable.TreeSet[Int]]
      val builtinSlots = mutable.Map.empty[(String, Option[String]), mutable.TreeSet[Int]]
      def slots[K](index: mutable.Map[K, mutable.TreeSet[Int]], key: K) =
        index.getOrElseUpdate(key, mutable.TreeSet.empty[Int])
      def indexName(e: Elem, i: Int): Unit =
        slots(nameSlots, identityOf(e)) += i
        builtinOf(e).foreach(k => slots(builtinSlots, k) += i)
      mergedNames.indices.foreach(i => indexName(mergedNames(i), i))
      source(names).foreach { e =>
        val src = value(id(e, "xfId"));
        val dst = masterIds.getOrElse(src, error(s"missing named style master $src"))
        val name = set(e, "xfId", dst.toString)
        val byName = nameSlots.get(identityOf(e)).flatMap(_.headOption)
        val byBuiltin = builtinOf(e).flatMap(builtinSlots.get).flatMap(_.headOption)
        val pos = (byName.toList ++ byBuiltin.toList).minOption.getOrElse(mergedNames.size)
        if pos == mergedNames.size then mergedNames += name
        else
          val previous = mergedNames(pos)
          slots(nameSlots, identityOf(previous)) -= pos
          builtinOf(previous).foreach(k => slots(builtinSlots, k) -= pos)
          mergedNames.update(pos, name)
        indexName(name, pos)
      }
      // A few producers share one XF across several named styles. BIFF12 requires each
      // BrtStyle.ixf to be unique. Give each alias an identical, independently editable master.
      val nameMasters = mutable.Set.empty[Int]
      val finalNames = mergedNames.toVector.map { n =>
        val i = value(id(n, "xfId"))
        if !binaryTarget || nameMasters.add(i) then n
        else
          val j = masterRows.size
          masterRows += masterRows.lift(i).getOrElse(error(s"missing named style master $i"))
          set(n, "xfId", j.toString)
      }
      result.update(masters, masterRows.toVector)
      result.update(names, finalNames)
      if binaryTarget && (result(fonts).size > 65491 || result(fills).size > 65431 || result(
          borders
        ).size > 65430 ||
          result(masters).size > 65430 || result(cells).size > 65430)
      then error("XLSB style table capacity exceeded")
      Right((result.toMap, cellIds, f, losses.result(), fmtMap))

  private val order = Vector(
    "numFmts",
    "fonts",
    "fills",
    "borders",
    "cellStyleXfs",
    "cellXfs",
    "cellStyles",
    "dxfs",
    "tableStyles",
    "colors",
    "extLst"
  )
  private def xmlOutput(doc: Elem, old: Data, rows: Map[Section, Vector[Elem]]): Elem =
    def add(root: Elem, node: Elem, sequence: Vector[String]): Elem =
      val at = root.child.indexWhere {
        case e: Elem => sequence.indexOf(e.label) > sequence.indexOf(node.label); case _ => false
      }
      val i = if at < 0 then root.child.size else at
      root.copy(child = root.child.take(i) ++ Seq(node) ++ root.child.drop(i))
    def bind(e: Elem): Elem = e.copy(
      prefix = doc.prefix,
      scope =
        if e.attribute(XlsbStyleUids.ns, "uid").nonEmpty then
          new scala.xml.NamespaceBinding("xr", XlsbStyleUids.ns, doc.scope)
        else doc.scope,
      child = e.child.map { case c: Elem => bind(c); case x => x }
    )
    def replaceSection(root: Elem, s: Section): Elem =
      val values = rows.getOrElse(s, Vector.empty)
      if old(s) == values then root
      else
        val original = children(root).find(_.label == s.xml)
        val elements =
          values.map(e => if e.namespace == XmlUtil.nsSpreadsheetML then e else bind(e))
        val group = original.getOrElse(bind(elem(s.xml)()))
        val extra = group.child.filter {
          case e: Elem => e.label != s.row; case n => n.text.trim.nonEmpty
        }
        val updated = group.copy(child = elements ++ extra)
        val out = if s == indexed then updated else set(updated, "count", values.size.toString)
        if original.isDefined then
          root.copy(child = root.child.map { case e: Elem if e.label == s.xml => out; case n => n })
        else add(root, out, if s == indexed then Vector("indexedColors", "mruColors") else order)
    val main = sections.filterNot(_ == indexed).foldLeft(doc)(replaceSection)
    val combined =
      if old(indexed) == rows.getOrElse(indexed, Vector.empty) then main
      else
        val previous = children(main).find(_.label == "colors")
        val updated = replaceSection(previous.getOrElse(bind(elem("colors")())), indexed)
        if previous.nonEmpty then
          main.copy(child = main.child.map {
            case e: Elem if e.label == "colors" => updated; case n => n
          })
        else add(main, updated, order)

    if rows.getOrElse(names, Vector.empty).exists(_.attribute(XlsbStyleUids.ns, "uid").nonEmpty)
    then addRevisionScope(combined)
    else combined

  private def addRevisionScope(root: Elem): Elem =
    val mc = "http://schemas.openxmlformats.org/markup-compatibility/2006"
    def available(pre: String, uri: String): String =
      Iterator
        .from(0)
        .map(i => if i == 0 then pre else pre + i)
        .find(p => Option(root.scope.getURI(p)).forall(_ == uri))
        .getOrElse(pre)
    val m = available("mc", mc); val xr = available("xr", XlsbStyleUids.ns)
    val scope = new scala.xml.NamespaceBinding(
      m,
      mc,
      new scala.xml.NamespaceBinding(xr, XlsbStyleUids.ns, root.scope)
    )
    val previous = root
      .attribute(mc, "Ignorable")
      .map(_.text)
      .getOrElse("")
      .split("\\s+")
      .toVector
      .filter(_.nonEmpty)
    root.copy(
      scope = scope,
      attributes = new scala.xml.PrefixedAttribute(
        m,
        "Ignorable",
        (previous :+ xr).distinct.mkString(" "),
        root.attributes.remove(mc, root.scope, "Ignorable")
      )
    )

  private def binaryOutput(
    bytes: Array[Byte],
    target: Data,
    merged: Map[Section, Vector[Elem]]
  ): XLResult[(Array[Byte], Vector[String])] =
    import XlsbWorksheetSpans.Patch
    target.bin.toRight(XLError.InvalidWorkbook("missing binary style section metadata")).flatMap {
      layout =>
        val warnings = Vector.newBuilder[String]
        def encode(s: Section, e: Elem) = for
          pair <- XlsbStyleBinary.encode(s.xml, s, e)
          prefix <- if s == names then XlsbStyleUids.prefix(e) else Right(Array.emptyByteArray)
        yield
          warnings ++= pair._2
          Biff12Out.encode(out => { out.bytes(prefix); out.record(s.item, pair._1) })
        sections.zipWithIndex
          .traverse { (s, rank) =>
            val old = target(s); val items = merged.getOrElse(s, Vector.empty)
            val spans = layout.rows.getOrElse(s, Vector.empty)
            for
              replaced <- old.indices.toVector.traverse { i =>
                if items(i) == old(i) then Right(None)
                else
                  encode(s, items(i)).map(b =>
                    Some(
                      Patch(
                        target.uids.get(spans(i).frameOffset).fold(spans(i).frameOffset)(_.start),
                        spans(i).endOffset,
                        b
                      )
                    )
                  )
              }
              appended <- items.drop(old.size).traverse(encode(s, _))
              edits <-
                if appended.isEmpty then Right(Vector.empty[Patch])
                else
                  layout.begins.get(s) match
                    case Some(start) =>
                      for end <- layout.ends
                          .get(s)
                          .toRight(start.invalid("missing style collection end"))
                      yield
                        val inc =
                          if s == indexed then Vector.empty
                          else
                            Vector(
                              Patch(
                                start.payloadOffset,
                                start.payloadOffset + 4,
                                Biff12Out.encode(_.int(items.size))
                              )
                            )
                        val pos =
                          if s == fonts then spans.lastOption.fold(start.endOffset)(_.endOffset)
                          else end.frameOffset
                        inc :+ Patch(
                          pos,
                          pos,
                          Biff12Out.encode(p => appended.foreach(p.bytes))
                        )
                    case None =>
                      val pos =
                        if s == indexed then
                          layout.paletteStart
                            .map(_.endOffset)
                            .orElse(layout.tableStylesEnd.map(_.endOffset))
                        else
                          sections
                            .drop(rank + 1)
                            .flatMap(layout.begins.get)
                            .headOption
                            .map(_.frameOffset)
                      pos.toRight(XLError.InvalidWorkbook(s"missing anchor for ${s.xml}")).map {
                        at =>
                          val part = Biff12Out.encode { p =>
                            val outer = s == indexed && layout.paletteStart.isEmpty
                            if outer then p.record(473)
                            p.record(
                              s.begin,
                              if s == indexed then Array.emptyByteArray
                              else Biff12Out.encode(_.int(items.size))
                            )
                            appended.foreach(p.bytes); p.record(s.begin + 1)
                            if outer then p.record(474)
                          }
                          Vector(Patch(at, at, part, rank))
                      }
            yield replaced.flatten ++ edits
          }
          .flatMap { changes =>
            XlsbWorksheetSpans
              .render("styles.bin", bytes, changes.flatten)
              .map(_ -> warnings.result())
          }
    }
