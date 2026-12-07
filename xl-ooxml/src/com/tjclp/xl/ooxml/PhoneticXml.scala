package com.tjclp.xl.ooxml

import cats.syntax.all.*
import scala.xml.{Elem, Node, Text}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.style.WorkbookStyles
import com.tjclp.xl.richtext.*

/** CT_Rst ruby content. Normal text and its pronunciation are independent UTF-16 strings. */
private[xl] object PhoneticXml:
  private def children(e: Node, name: String) = (e \ name).collect { case x: Elem => x }.toVector
  def style(e: Elem): Either[String, PhoneticStyle] =
    def attr(name: String) = e.attribute(name).map(_.text)
    for
      font <- attr("fontId")
        .flatMap(_.toIntOption)
        .filter(n => n >= 0 && n <= 65535)
        .toRight("invalid phonetic fontId")
      kind <- PhoneticType.values
        .find(_.token == attr("type").getOrElse("fullwidthKatakana"))
        .toRight("invalid phonetic type")
      align <- PhoneticAlignment.values
        .find(_.token == attr("alignment").getOrElse("left"))
        .toRight("invalid phonetic alignment")
    yield PhoneticStyle(font, kind, align)

  /**
   * Ruby is display data, so it never refuses the string that carries it. Readings go stale when a
   * tool edits the base text without regenerating them; an invalid set of runs is dropped whole
   * (dropping single runs would leave reading text no run owns), keeping valid display settings.
   */
  def read(parent: Elem, base: String): Option[PhoneticText] =
    val spans = children(parent, "rPh"); val props = children(parent, "phoneticPr")
    if spans.isEmpty && props.isEmpty then None
    else
      val common = props.headOption.flatMap(style(_).toOption)
      val parts = spans.traverse { ruby =>
        for
          from <- ruby.attribute("sb").flatMap(_.text.toIntOption)
          until <- ruby.attribute("eb").flatMap(_.text.toIntOption)
          t <- children(ruby, "t").headOption
        yield (from, until, XmlUtil.decodeXstring(XmlUtil.getTextPreservingWhitespace(t)))
      }
      val full = parts.map { ps =>
        val (text, runs) =
          ps.foldLeft((new java.lang.StringBuilder(), Vector.empty[PhoneticRun])) {
            case ((text, rs), (from, until, reading)) =>
              val first = text.length(); text.append(reading);
              (text, rs :+ PhoneticRun(first, from, until - from))
          }
        PhoneticText(text.toString, runs, common)
      }
      full
        .filter(_.validate(base).isRight)
        .orElse(common.map(c => PhoneticText("", Vector.empty, Some(c))))
        .filter(p => p.runs.nonEmpty || p.style.isDefined)

  def attach(parent: Elem, value: CellValue): CellValue = value match
    case CellValue.Text(s) =>
      read(parent, s).fold(value)(p => CellValue.RichText(RichText.plain(s).withPhonetics(p)))
    case CellValue.RichText(rt) =>
      read(parent, rt.toPlainText).fold(value)(p => CellValue.RichText(rt.withPhonetics(p)))
    case _ => value

  /**
   * A worksheet default supplies the effective font/type/alignment when the string has none.
   * Materializing it per cell also preserves shared strings used by sheets with different defaults.
   */
  def inherit(t: RichText, fallback: Option[PhoneticStyle], styles: WorkbookStyles): RichText =
    val effective = t.phonetics match
      case Some(p)
          if p.style.isEmpty && (p.runs.isEmpty || p.runs.exists(
            _.style.isEmpty
          )) && fallback.isDefined =>
        t.withPhonetics(p.copy(style = fallback))
      case _ => t
    resolve(effective, styles)

  def resolve(rt: RichText, styles: WorkbookStyles): RichText = rt.phonetics match
    case Some(ph) if ph.styles.exists(_.font.isEmpty) =>
      rt.withPhonetics(
        ph.mapStyles(s =>
          if s.font.isDefined then s
          else
            s.copy(
              font = styles.fonts.lift(s.fontId),
              rawFontProperties = styles.richRunProperties.lift(s.fontId).flatten
            )
        )
      )
    case _ => rt

  def forXml(input: PhoneticText, baseSize: Int): (PhoneticText, Vector[String]) =
    // Excel stores an unsegmented reading for the full base string with zero explicit PhRuns.
    val p = input.explicit(baseSize)
    val effective = p.runs.map(_.style.orElse(p.style).map(_.portable))
    val distinct = effective.distinct
    val prefix = p.runs.headOption.fold(p.reading.length)(_.readingStart)
    val issues = Vector(
      Option.when(distinct.size > 1)("per-run phonetic display settings"),
      Option.when(prefix > 0)("unassigned phonetic reading text")
    ).flatten
    val chosen = p.style.orElse(effective.collectFirst { case Some(s) => s })
    p.copy(
      reading = p.reading.drop(prefix),
      style = chosen,
      runs = p.runs.map(r => r.copy(readingStart = r.readingStart - prefix, style = None))
    ) -> issues

  def elements(rt: RichText): Vector[Elem] = rt.phonetics.toList.flatMap { ph =>
    val p = forXml(ph, rt.toPlainText.length)._1
    val runs = p.runs.zipWithIndex.flatMap { (r, i) =>
      p.readingAt(i).map { s =>
        val text = XmlUtil.escapeXstring(s)
        val attrs =
          Option.when(XmlUtil.needsXmlSpacePreserve(text))("xml:space" -> "preserve").toList
        XmlUtil.elem(
          "rPh",
          "sb" -> r.baseStart.toString,
          "eb" -> (r.baseStart + r.baseLength).toString
        )(XmlUtil.elem("t", attrs*)(Text(text)))
      }
    }
    runs ++ p.style.map(s =>
      XmlUtil.elem(
        "phoneticPr",
        "fontId" -> s.fontId.toString,
        "type" -> s.kind.token,
        "alignment" -> s.alignment.token
      )()
    )
  }.toVector

  def fontProperties(font: Elem): String =
    XmlUtil.compact(
      font.copy(
        label = "rPr",
        child = font.child.map {
          case e: Elem if e.label == "name" => e.copy(label = "rFont"); case n => n
        }
      )
    )

  def fontElement(xml: String): XLResult[Elem] =
    XmlSecurity.parseSafe(xml, "phonetic font").flatMap { r =>
      Either.cond(
        r.label == "rPr",
        r.copy(
          label = "font",
          child = r.child.map {
            case e: Elem if e.label == "rFont" => e.copy(label = "name"); case n => n
          }
        ),
        XLError.ParseError("phonetic font", "expected rPr")
      )
    }

  private val richTag =
    com.tjclp.xl.sheets.CellStore.tagBit(com.tjclp.xl.sheets.CellStore.TagRichText)

  def entries(wb: com.tjclp.xl.workbooks.Workbook): Iterator[(String, RichText)] =
    wb.sheets.iterator.flatMap { s =>
      val cells =
        if !s.cells.hasTag(richTag) then Iterator.empty
        else
          s.cells.iterator.flatMap { c =>
            c.value match
              case CellValue.RichText(rt) if rt.phonetics.isDefined =>
                Iterator.single(s"${s.name.value}!${c.toA1}" -> rt)
              case _ => Iterator.empty
          }
      val notes =
        s.comments.toVector.sortBy((r, _) => (r.row.index0, r.col.index0)).iterator.collect {
          case (r, c) if c.text.phonetics.isDefined => s"${s.name.value}!${r.toA1} note" -> c.text
        }
      cells ++ notes
    }

  def inheritSheet(
    s: com.tjclp.xl.sheets.Sheet,
    styles: WorkbookStyles,
    path: String,
    hint: => XLResult[Option[Elem]]
  ): XLResult[com.tjclp.xl.sheets.Sheet] =
    val waiting = s.cells.hasTag(richTag) && s.cells.iterator.exists(_.value match
      case CellValue.RichText(t) =>
        t.phonetics.exists(p =>
          p.style.isEmpty && (p.runs.isEmpty || p.runs.exists(_.style.isEmpty))
        )
      case _ => false)
    if !waiting then Right(s)
    else
      hint.flatMap(_.traverse(e => style(e).left.map(XLError.ParseError(path, _)))).map {
        case Some(default) =>
          s.copy(cells = s.cells.transformValues(richTag) {
            case CellValue.RichText(t) if t.phonetics.exists(_.style.isEmpty) =>
              CellValue.RichText(inherit(t, Some(default), styles))
            case v => v
          })
        case None => s
      }

  def check(wb: com.tjclp.xl.workbooks.Workbook): XLResult[Unit] =
    scala.util.boundary {
      var highestUnresolved = -1
      entries(wb).foreach { (at, t) =>
        t.phonetics.foreach { p =>
          p.validate(t.toPlainText).left.foreach(e => scala.util.boundary.break(Left(e)))
          forXml(p, t.toPlainText.length)._2.headOption.foreach(why =>
            scala.util.boundary.break(
              Left(XLError.UnsupportedCapability("write XLSX phonetic text", at, why))
            )
          )
          p.styles.foreach { s =>
            if s.font.isEmpty && s.rawFontProperties.isEmpty then
              highestUnresolved = highestUnresolved.max(s.fontId)
            s.rawFontProperties.foreach(x =>
              fontElement(x).left.foreach(e => scala.util.boundary.break(Left(e)))
            )
          }
        }
      }
      if highestUnresolved >= 0 && highestUnresolved >= com.tjclp.xl.ooxml.style.StyleIndex
          .fromWorkbook(wb, wb.sheets.indices.toSet)
          ._1
          .fonts
          .size
      then Left(XLError.StyleError(s"missing phonetic font $highestUnresolved"))
      else Right(())
    }

  final case class Binding(
    index: com.tjclp.xl.ooxml.style.StyleIndex,
    raw: Map[Int, Elem],
    ids: Map[PhoneticStyle, Int]
  ):
    def text(t: RichText): RichText = t.phonetics match
      case Some(p) if ids.nonEmpty =>
        t.withPhonetics(
          p.mapStyles(s =>
            s.copy(
              fontId = ids.getOrElse(s, s.fontId),
              font = None,
              rawFontProperties = None,
              reservedFlags = 0
            )
          )
        )
      case _ => t
    def sheet(s: com.tjclp.xl.sheets.Sheet): com.tjclp.xl.sheets.Sheet =
      if ids.isEmpty then s
      else
        s.copy(cells = s.cells.transformValues(richTag) {
          case CellValue.RichText(t) if t.phonetics.nonEmpty => CellValue.RichText(text(t))
          case v => v
        })
    def sst(table: SharedStrings): SharedStrings =
      if ids.isEmpty then table
      else SharedStrings.fromDedupedEntries(table.strings.map(_.map(text)), table.totalCount)

  def bind(
    wb: com.tjclp.xl.workbooks.Workbook,
    index: com.tjclp.xl.ooxml.style.StyleIndex
  ): Binding =
    import scala.collection.mutable
    val needed = entries(wb).flatMap(_._2.phonetics.iterator.flatMap(_.styles)).distinct.toVector
    if needed.isEmpty then Binding(index, Map.empty, Map.empty)
    else
      val fonts = mutable.ArrayBuffer.from(index.fonts)
      val typed = mutable.HashMap.from(index.fonts.zipWithIndex.reverseIterator)
      val exact = mutable.HashMap.empty[String, Int]
      val raw = mutable.HashMap.empty[Int, Elem]
      val mappings = needed.map { s =>
        val id = s.rawFontProperties match
          case Some(xml) =>
            exact.getOrElseUpdate(
              xml, {
                val resident = Option.when(
                  wb.sourceContext.isDefined && !raw.contains(s.fontId) && s.font.exists(f =>
                    fonts.lift(s.fontId).contains(f)
                  )
                )(s.fontId)
                val i = resident.getOrElse {
                  val n = fonts.size;
                  fonts += s.font.getOrElse(com.tjclp.xl.styles.font.Font.default); n
                }
                fontElement(xml).foreach(e => raw.update(i, e)); i
              }
            )
          case None =>
            s.font.fold(s.fontId)(f =>
              typed.getOrElseUpdate(f, { val n = fonts.size; fonts += f; n })
            )
        s -> id
      }.toMap
      Binding(
        if fonts.size == index.fonts.size then index else index.copy(fonts = fonts.toVector),
        raw.toMap,
        mappings
      )
