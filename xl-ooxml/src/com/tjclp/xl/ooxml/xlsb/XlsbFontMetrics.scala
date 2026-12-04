package com.tjclp.xl.ooxml.xlsb

import scala.xml.{Elem, NamespaceBinding, Null, PrefixedAttribute, Text, TopScope}
import scala.util.boundary, boundary.break
import com.tjclp.xl.addressing.Row
import com.tjclp.xl.error.{XLError, XLResult}

/**
 * Typographic descent metadata shared by styles and every worksheet using known fonts. MS-XLSB
 * stores whole pixels from 0 to 255. SpreadsheetML permits a floating point value.
 */
private[xl] object XlsbFontMetrics:
  private val ns = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"
  private val mc = "http://schemas.openxmlformats.org/markup-compatibility/2006"
  final case class Sheet(default: Option[BigDecimal], rows: Map[Int, BigDecimal]):
    def present: Boolean = default.nonEmpty || rows.nonEmpty

  private def envelope(kind: Int, payload: Array[Byte]): Array[Byte] = Biff12Out.encode { p =>
    p.record(37, Array[Byte](1, 0, 2, 14, 0, -128)); p.record(kind, payload); p.record(38)
  }
  def rowEnvelope(pixels: Int): XLResult[Array[Byte]] =
    Either.cond(
      pixels >= 0 && pixels <= 255,
      envelope(1024, Biff12Out.encode(_.short(pixels))),
      XLError.InvalidWorkbook(s"invalid binary row descent $pixels")
    )

  final case class RowPrefixes(default: Option[Int], starts: Map[Int, Int])

  /**
   * Physical insertion point before a row (including the preceding alternate-content envelope).
   * Inserting new cells or rows after that envelope would attach it to another row.
   */
  def prefixes(path: String, bytes: Array[Byte]): XLResult[RowPrefixes] =
    var blocks = List.empty[Biff12.Extension]
    var nextPrefix = Option.empty[Int]
    var default = Option.empty[Int]
    val slots = Map.newBuilder[Int, Int]
    Biff12
      .foldFrames(path, bytes, ()) { (_, r) =>
        r.kind match
          case 35 | 37 => Biff12.readExtension(r).map(b => blocks = b :: blocks)
          case 36 | 38 =>
            blocks match
              case first :: tail if first.kind + 1 == r.kind => blocks = tail; Right(())
              case _ => Left(r.invalid("mismatched row metadata envelope"))
          case 1024 if Biff12.excelBlock(blocks, 37) =>
            nextPrefix = blocks.headOption.map(_.offset)
            Right(())
          case 1045 if Biff12.excelBlock(blocks, 37) =>
            for
              lo <- r.byte(0); hi <- r.byte(1);
              _ <- Either.cond(hi == 0, (), r.invalid("invalid sheet descent"))
            yield default = Some(lo)
          case 0 if blocks.isEmpty =>
            nextPrefix.foreach(at => slots += r.frameOffset -> at)
            nextPrefix = None; Right(())
          case _ => Right(())
      }
      .map(_ => RowPrefixes(default, slots.result()))

  def knownBinary(path: String, b: Array[Byte]): XLResult[Boolean] =
    Biff12.foldWithContext(path, b, false)((found, r, blocks) =>
      Right(found || (r.kind == 1025 && Biff12.excelBlock(blocks, 37)))
    )

  /** A chart-only source can have the marker without any worksheet metrics to inherit. */
  def clearKnown(path: String, b: Array[Byte]): XLResult[Array[Byte]] =
    var blocks = List.empty[Biff12.Extension]
    var markers = Vector.empty[Biff12.Record]
    var hasSibling = false
    val edits = Vector.newBuilder[XlsbRecordEdits.Replacement]
    Biff12
      .foldFrames(path, b, ()) { (_, r) =>
        r.kind match
          case 35 | 37 =>
            if blocks.isEmpty then { markers = Vector.empty; hasSibling = false }
            else hasSibling = true
            Biff12.readExtension(r).map(block => blocks = block :: blocks)
          case 36 | 38 =>
            blocks match
              case first :: tail if first.kind + 1 == r.kind =>
                if tail.isEmpty && markers.nonEmpty then
                  if hasSibling then
                    markers.foreach(m =>
                      edits += XlsbRecordEdits
                        .Replacement(m.frameOffset, m.endOffset, Array.emptyByteArray)
                    )
                  else
                    edits += XlsbRecordEdits.Replacement(
                      first.offset,
                      r.endOffset,
                      Array.emptyByteArray
                    )
                blocks = tail
                Right(())
              case _ => Left(r.invalid("mismatched font metadata envelope"))
          case 1025 if Biff12.excelBlock(blocks, 37) => markers :+= r; Right(())
          case _ => hasSibling = true; Right(())
      }
      .flatMap { _ =>
        Either.cond(
          blocks.isEmpty,
          XlsbRecordEdits.replace(b, edits.result()),
          XLError.ParseError(path, "unterminated font metadata envelope")
        )
      }

  def fromBinary(path: String, b: Array[Byte]): XLResult[Sheet] =
    // ACRWDESC and ACWSFMT precede their BrtRowHdr and BrtWsFmtInfo owners.
    var pending = Option.empty[BigDecimal]
    Biff12
      .foldWithContext(path, b, Sheet(None, Map.empty)) { (state, r, blocks) =>
        r.kind match
          case 0 if blocks.isEmpty =>
            r.int(0).map { row =>
              val next =
                pending.fold(state)(value => state.copy(rows = state.rows.updated(row, value)))
              pending = None
              next
            }
          case 1045 | 1024 if Biff12.excelBlock(blocks, 37) =>
            for
              low <- r.byte(0)
              high <- r.byte(1)
              _ <- Either.cond(
                high == 0 && (r.kind == 1045 || pending.isEmpty),
                (),
                r.invalid("invalid typographic descent")
              )
            yield
              if r.kind == 1045 then state.copy(default = Some(BigDecimal(low)))
              else { pending = Some(BigDecimal(low)); state }
          case _ => Right(state)
      }
      .flatMap(s =>
        Either.cond(pending.isEmpty, s, XLError.ParseError(path, "descent without a following row"))
      )

  def knownXml(root: Elem): Boolean = (root \ "fonts").exists(
    _.attribute(ns, "knownFonts").exists(a => a.text == "1" || a.text == "true")
  )

  def fromXml(path: String, root: Elem): XLResult[Sheet] = boundary:
    def attr(n: scala.xml.Node): Option[BigDecimal] = n.attribute(ns, "dyDescent").map { a =>
      scala.util
        .Try(BigDecimal(a.text))
        .toOption
        .getOrElse(break(Left(XLError.ParseError(path, "invalid dyDescent"))))
    }
    val default = (root \ "sheetFormatPr").headOption.flatMap(attr)
    val rows = Map.newBuilder[Int, BigDecimal]
    var next = 0
    (root \ "sheetData" \ "row").foreach { n =>
      val index = n.attribute("r").fold(next) { a =>
        a.text.toIntOption
          .filter(v => v >= 1 && v <= Row.MaxIndex0 + 1)
          .getOrElse(break(Left(XLError.ParseError(path, "invalid XML row number")))) - 1
      }
      if index < next || index > Row.MaxIndex0 then
        break(Left(XLError.ParseError(path, "out of order or out of range XML row")))
      next = index + 1
      attr(n).foreach(value => rows += index -> value)
    }
    Right(Sheet(default, rows.result()))

  private def bind(e: Elem, prefix: String, uri: String): Elem =
    if Option(e.scope.getURI(prefix)).contains(uri) then e
    else e.copy(scope = NamespaceBinding(prefix, uri, e.scope))

  private def set(e: Elem, key: String, value: String, alias: String): Elem =
    bind(e, alias, ns) % new PrefixedAttribute(alias, key, Text(value), Null)

  private def namespaced(root: Elem)(f: (Elem, String) => Elem): Elem =
    def available(e: Elem, prefix: String, uri: String): Boolean =
      Option(e.scope.getURI(prefix)).forall(_ == uri) && e.child.forall {
        case child: Elem => available(child, prefix, uri)
        case _ => true
      }
    def alias(preferred: String, uri: String): String = Iterator
      .from(0)
      .map(i => if i == 0 then preferred else preferred + i)
      .find(p => available(root, p, uri))
      .getOrElse(preferred)
    // Scala XML serializes declarations by walking each child's scope to its parent. A
    // rewritten root needs a common scope chain throughout the subtree, including sheetData.
    def inherit(local: NamespaceBinding, parent: NamespaceBinding): NamespaceBinding =
      if local eq TopScope then parent
      else
        val tail = inherit(local.parent, parent)
        if Option(tail.getURI(local.prefix)) == Option(local.uri) then tail
        else NamespaceBinding(local.prefix, local.uri, tail)
    def descendants(e: Elem): Elem = e.copy(child = e.child.map {
      case child: Elem => descendants(child.copy(scope = inherit(child.scope, e.scope)))
      case other => other
    })
    val prefix = alias("x14ac", ns); val mcPrefix = alias("mc", mc)
    val ignore =
      root.attribute(mc, "Ignorable").map(_.text.split("\\s+").toVector).getOrElse(Vector.empty)
    val r = bind(bind(root, prefix, ns), mcPrefix, mc) % new PrefixedAttribute(
      mcPrefix,
      "Ignorable",
      Text((ignore :+ prefix).distinct.mkString(" ")),
      Null
    )
    descendants(f(r, prefix))

  def styleXml(root: Elem): Elem = namespaced(root) { (r, p) =>
    r.copy(child = r.child.map {
      case e: Elem if e.label == "fonts" => set(e, "knownFonts", "1", p)
      case n => n
    })
  }

  def sheetXml(root: Elem, s: Sheet): Elem =
    if !s.present then root
    else
      namespaced(root) { (r, p) =>
        val values = s.rows
        val hasFormat = (r \ "sheetFormatPr").nonEmpty
        val patched = r.child.map {
          case e: Elem if e.label == "sheetFormatPr" =>
            s.default.fold(e)(v => set(e, "dyDescent", v.toString, p))
          case data: Elem if data.label == "sheetData" =>
            val present = (data \ "row").flatMap(r => (r \@ "r").toIntOption.map(_ - 1)).toSet
            val withRows = data.child.map {
              case e: Elem if e.label == "row" =>
                (e \@ "r").toIntOption
                  .flatMap(n => values.get(n - 1))
                  .fold(e)(v => set(e, "dyDescent", v.toString, p))
              case n => n
            }
            val missing = values.keysIterator.filterNot(present).toVector.sorted
            val filled = missing.foldLeft(withRows) { (nodes, row) =>
              val extra = set(<row r={(row + 1).toString}/>, "dyDescent", values(row).toString, p)
              val at = nodes.indexWhere(n =>
                n.label == "row" && (n \@ "r").toIntOption.exists(_ > row + 1)
              )
              nodes.patch(if at < 0 then nodes.size else at, Seq(extra), 0)
            }
            data.copy(child = filled)
          case n => n
        }
        val plain = r.copy(child = patched)
        if hasFormat || s.default.isEmpty then plain
        else
          val at = plain.child.indexWhere(n => n.label == "sheetData" || n.label == "cols")
          val format = set(
            <sheetFormatPr defaultRowHeight="15"/>,
            "dyDescent",
            s.default.fold("0")(_.toString),
            p
          )
          plain.copy(child =
            plain.child.patch(if at < 0 then plain.child.size else at, Seq(format), 0)
          )
      }

  def styleBinary(path: String, b: Array[Byte]): XLResult[Array[Byte]] =
    Biff12
      .fold(path, b, 278, 279, Option.empty[Int])((found, r) =>
        Right(if r.kind == 612 then Some(r.frameOffset) else found)
      )
      .flatMap(_.toRight(XLError.ParseError(path, "missing fonts table")))
      .map(at =>
        XlsbRecordEdits.replace(
          b,
          Vector(XlsbRecordEdits.Replacement(at, at, envelope(1025, Array.emptyByteArray)))
        )
      )

  def sheetBinary(path: String, b: Array[Byte], s: Sheet): XLResult[Array[Byte]] = boundary:
    def get[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    def frame(kind: Int, n: BigDecimal): Array[Byte] =
      if n < 0 || n > 255 || !n.isWhole then
        break(
          Left(
            XLError.UnsupportedCapability(
              "convert font metrics",
              path,
              s"BIFF12 requires integral pixel descent, found $n"
            )
          )
        )
      envelope(kind, Biff12Out.encode(_.short(n.toInt)))
    val default = s.default.getOrElse(
      break(
        Left(
          XLError.UnsupportedCapability(
            "convert font metrics",
            path,
            "missing sheet-format descent"
          )
        )
      )
    )
    val changes = Vector.newBuilder[XlsbRecordEdits.Replacement]
    val pending = s.rows.toVector.sortBy(_._1).iterator.buffered
    var afterView = 0
    var format = Option.empty[Int]
    var heightTwips = 300
    def insertEarlierRows(until: Int, at: Int): Unit =
      while pending.headOption.exists(_._1 < until) do
        val (row, descent) = pending.next()
        val header = get(XlsbSheetLayout.emptyRowHeader(row, heightTwips))
        changes += XlsbRecordEdits.Replacement(
          at,
          at,
          Biff12Out.encode { out =>
            out.bytes(frame(1024, descent))
            out.record(0, header)
          }
        )
    get(Biff12.fold(path, b, 129, 130, ()) { (_, r) =>
      r.kind match
        case 129 | 147 | 148 | 134 => afterView = r.endOffset
        case 485 =>
          format = Some(r.frameOffset)
          heightTwips = get(r.byte(6)) | (get(r.byte(7)) << 8)
        case 0 =>
          val row = get(r.int(0))
          insertEarlierRows(row, r.frameOffset)
          val descent =
            if pending.headOption.exists(_._1 == row) then pending.next()._2 else default
          changes += XlsbRecordEdits.Replacement(r.frameOffset, r.frameOffset, frame(1024, descent))
        case 146 => insertEarlierRows(Row.MaxIndex0 + 1, r.frameOffset)
        case _ => ()
      Right(())
    })
    if pending.hasNext then
      break(Left(XLError.ParseError(path, "row descent outside the cell table")))
    val at = format.getOrElse(afterView)
    val base =
      if format.nonEmpty then Array.emptyByteArray
      else
        Biff12Out.encode { out =>
          out.record(
            485,
            Biff12Out.encode(p => { p.int(-1); p.short(8); p.short(300); p.short(0); p.short(0) })
          )
        }
    changes += XlsbRecordEdits.Replacement(at, at, frame(1045, default) ++ base)
    Right(XlsbRecordEdits.replace(b, changes.result().sortBy(_.from)))
