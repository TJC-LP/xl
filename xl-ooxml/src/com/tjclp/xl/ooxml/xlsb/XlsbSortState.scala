package com.tjclp.xl.ooxml.xlsb

import scala.util.boundary, boundary.break
import scala.xml.Elem
import com.tjclp.xl.addressing.CellRange
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XmlUtil
import com.tjclp.xl.sheets.FilterIconSet

/**
 * Worksheet SORTSTATE. The sort description records the order Excel already applied to the cells.
 */
private[xl] object XlsbSortState:
  enum By derives CanEqual:
    case Value, CellColor, FontColor, Icon
    def token: String = this match
      case Value => "value"
      case CellColor => "cellColor"
      case FontColor => "fontColor"
      case Icon => "icon"

  final case class Key(
    area: CellRange,
    descending: Boolean,
    by: By,
    custom: Option[String],
    dxf: Option[Int],
    icon: Option[(FilterIconSet, Int)]
  )
  final case class State(area: CellRange, columns: Boolean, sensitive: Boolean, keys: Vector[Key]):
    def remap(ids: Map[Int, Int]): State = copy(keys = keys.map(k => k.copy(dxf = k.dxf.map(ids))))
    def xml: Elem =
      val rows = keys.map { k =>
        val extras = k.custom.map(s => "customList" -> XmlUtil.escapeXstringAttr(s)).toList ++
          k.dxf.map(i => "dxfId" -> i.toString).toList ++ k.icon.toList.flatMap((set, i) =>
            Vector("iconSet" -> set.xmlToken) ++ Option.when(i >= 0)("iconId" -> i.toString).toList
          )
        XmlUtil.elem(
          "sortCondition",
          (Vector(
            "ref" -> k.area.toA1,
            "descending" -> k.descending.toString,
            "sortBy" -> k.by.token
          ) ++ extras)*
        )()
      }
      XmlUtil.elem(
        "sortState",
        "ref" -> area.toA1,
        "columnSort" -> columns.toString,
        "caseSensitive" -> sensitive.toString
      )(rows*)
    def insertBinary(path: String, source: Array[Byte]): XLResult[Array[Byte]] =
      val bytes = Biff12Out.encode { out =>
        out.record(
          530,
          Biff12Out.encode { p =>
            p.short((if columns then 1 else 0) | (if sensitive then 2 else 0))
            XlsbWriter.writeRange(p, area)
          }
        )
        keys.foreach { k =>
          out.record(
            532,
            Biff12Out.encode { p =>
              p.short((k.by.ordinal << 1) | (if k.descending then 1 else 0))
              XlsbWriter.writeRange(p, k.area)
              p.int(
                k.dxf
                  .orElse(
                    k.icon.map((set, _) => if set == FilterIconSet.NoIcons then -1 else set.ordinal)
                  )
                  .getOrElse(0)
              )
              p.int(k.icon.fold(0)(_._2))
              XlsbRuleFields.nullable(p, k.custom)
            }
          )
          out.record(533)
        }
        out.record(531)
      }
      XlsbWorksheetSpans
        .collect(path, source)
        .flatMap(r => XlsbWorksheetSpans.render(path, source, Vector(r.insertion(530, bytes))))

  private def validate(path: String, s: State): XLResult[State] =
    val valid = s.keys.nonEmpty && s.keys.size <= 64 && s.keys.forall(k =>
      s.area.contains(k.area.start) && s.area.contains(k.area.end) &&
        (if s.columns then k.area.height == 1 else k.area.width == 1) &&
        k.dxf.forall(_ >= 0) && k.icon.forall { (set, i) =>
          if set == FilterIconSet.NoIcons then i == -1
          else
            set.ordinal <= FilterIconSet.FiveQuarters.ordinal && i >= 0 && i < set.xmlToken
              .take(1)
              .toIntOption
              .getOrElse(0)
        }
    )
    Either.cond(valid, s, XLError.ParseError(path, "invalid sort conditions or coordinates"))

  def fromXml(path: String, e: Elem): XLResult[State] = boundary:
    val p = new PivotPart(path, err => break(Left(err)))
    import p.*
    if Option(e.namespace).exists(_ != XmlUtil.nsSpreadsheetML) || children(e).exists(k =>
        k.namespace != e.namespace
      )
    then fail("unrecognized sort namespace")
    check(e, Set("ref", "caseSensitive", "columnSort", "sortMethod"), Set("sortCondition"))
    if attr(e, "sortMethod").exists(_ != "none") then
      fail("locale-specific sort method has no distinct binary encoding")
    val keys = children(e).map { k =>
      check(k, Set("ref", "descending", "sortBy", "customList", "dxfId", "iconId", "iconSet"))
      val by = By.values
        .find(_.token == attr(k, "sortBy").getOrElse("value"))
        .getOrElse(fail("unknown sortBy"))
      val dxf = Option.when(by == By.CellColor || by == By.FontColor) {
        required(k, "dxfId"); number(k, "dxfId", max = Int.MaxValue)
      }
      val icon = Option.when(by == By.Icon) {
        val set = FilterIconSet.values
          .find(_.xmlToken == attr(k, "iconSet").getOrElse("3Arrows"))
          .getOrElse(fail("unknown sort icon set"))
        set -> number(k, "iconId", if set == FilterIconSet.NoIcons then -1 else 0)
      }
      Key(
        range(required(k, "ref")),
        bool(k, "descending"),
        by,
        attr(k, "customList").map(XmlUtil.decodeXstring),
        dxf,
        icon
      )
    }
    validate(
      path,
      State(range(required(e, "ref")), bool(e, "columnSort"), bool(e, "caseSensitive"), keys)
    )

  // Read keys into the result builder until the cursor reaches BrtEndSortState.
  @SuppressWarnings(Array("org.wartremover.warts.While"))
  def fromBinary(path: String, bytes: Array[Byte]): XLResult[State] = boundary:
    def ok[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    val sheet = ok(XlsbWorksheetSpans.collect(path, bytes))
    val (a, b) = sheet
      .range(530, 531)
      .filter(_ => sheet.all(530).size == 1)
      .getOrElse(break(Left(XLError.ParseError(path, "expected one sort state"))))
    val stream = new PivotPart(path, err => break(Left(err)))
    val s = new stream.Stream(bytes.slice(a, b))
    val header = s.read(530); val flags = header.word()
    val area = stream.range(header.coordinates()); header.end()
    if (flags & 4) != 0 then stream.fail("source uses an unspecified locale-specific sort method")
    val keys = Vector.newBuilder[Key]
    while s.nextKind != 531 do
      val c = s.read(532); val bits = c.word(); val ref = stream.range(c.coordinates())
      val first = c.int(); val second = c.int()
      val (custom, end) = ok(XlsbRuleFields.nullable(c.record, c.offset, 32767)); c.offset = end;
      c.end()
      val by = By.values.lift((bits >>> 1) & 15).getOrElse(stream.fail("unknown sort criterion"))
      val icon = Option.when(by == By.Icon) {
        val set =
          if first == -1 then FilterIconSet.NoIcons
          else FilterIconSet.values.lift(first).getOrElse(stream.fail("unknown sort icon set"))
        set -> second
      }
      keys += Key(
        ref,
        (bits & 1) != 0,
        by,
        custom.filter(_ => by == By.Value),
        Option.when(by == By.CellColor || by == By.FontColor)(first),
        icon
      )
      s.empty(533)
    s.empty(531); s.eof()
    validate(path, State(area, (flags & 1) != 0, (flags & 2) != 0, keys.result()))
