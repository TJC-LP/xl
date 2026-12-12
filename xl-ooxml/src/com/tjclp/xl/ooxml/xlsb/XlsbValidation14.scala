package com.tjclp.xl.ooxml.xlsb

import scala.util.boundary, boundary.break
import scala.xml.{Elem, NamespaceBinding, Text, TopScope}
import cats.syntax.all.*
import com.tjclp.xl.addressing.CellRange
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{FormulaStorage, XmlUtil}

/** Excel 2010 validation collections. Each rule carries its own FRT range and formula headers. */
private[xl] object XlsbValidation14:
  private val uri = "{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}"
  private val x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
  private val xm = "http://schemas.microsoft.com/office/excel/2006/main"
  private val ac = "http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac"
  private val mc = "http://schemas.openxmlformats.org/markup-compatibility/2006"
  private val types =
    Vector("none", "whole", "decimal", "list", "date", "time", "textLength", "custom")
  private val severity = Vector("stop", "warning", "information")
  private val ime = Vector(
    "noControl",
    "on",
    "off",
    "disabled",
    "hiragana",
    "fullKatakana",
    "halfKatakana",
    "fullAlpha",
    "halfAlpha",
    "fullHangul",
    "halfHangul"
  )
  private val operators = Vector(
    "between",
    "notBetween",
    "equal",
    "notEqual",
    "greaterThan",
    "lessThan",
    "greaterThanOrEqual",
    "lessThanOrEqual"
  )
  private val booleanAttrs = Vector(
    "allowBlank" -> 8,
    "showDropDown" -> 9,
    "showInputMessage" -> 18,
    "showErrorMessage" -> 19
  )
  private val messages =
    Vector("errorTitle" -> 32, "error" -> 225, "promptTitle" -> 32, "prompt" -> 255)
  private val attrs = booleanAttrs.map(_._1).toSet ++ messages
    .map(_._1) ++ Set("type", "errorStyle", "imeMode", "operator")

  private def kids(n: Elem) = n.child.collect { case e: Elem => e }.toVector
  def matches(e: Elem): Boolean = e.label == "ext" && (e \@ "uri").equalsIgnoreCase(uri)
  final case class Rule(
    bits: Int,
    text: Vector[Option[String]],
    ranges: Vector[CellRange],
    formulas: Vector[String],
    uid: Option[String],
    list: Option[String]
  )
  final case class Group(disablePrompts: Boolean, x: Int, y: Int, rules: Vector[Rule])

  // A single sheet scan carries the active group and pending prefixes across record callbacks.
  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  def fromBinary(path: String, bytes: Array[Byte], ctx: XlsbFormula.Context): XLResult[Group] =
    boundary:
      def ok[A](v: XLResult[A]): A = v.fold(e => break(Left(e)), identity)
      var group = Option.empty[Group]
      var expected = -1
      var complete = false
      var uid = Option.empty[String]
      var list = Option.empty[String]
      ok(Biff12.foldWithContext(path, bytes, ()) { (_, r, scope) =>
        def fail(reason: String): Nothing = break(Left(r.invalid(reason)))
        val active = expected >= 0 && !complete
        val ordinary = Biff12.excelBlock(scope, 35)
        if ordinary && r.kind == 1054 then
          if group.isDefined || r.payloadSize != 22 || ok(r.int(0)) != 0 then
            fail("invalid extended validation header")
          expected = ok(r.int(18))
          val x = ok(r.int(6)); val y = ok(r.int(10))
          if expected < 1 || expected > 65534 || x < 0 || x > 65535 || y < 0 || y > 65535 then
            fail("invalid extended validation settings")
          group = Some(Group((ok(r.byte(4)) & 1) != 0, x, y, Vector.empty))
        else if active && scope.nonEmpty then
          r.kind match
            case 3072 if scope.forall(_.includesExcel) && uid.isEmpty =>
              uid = Some(ok(XlsbStyleUids.text(r)))
            case 681
                if scope.map(_.kind) == List(37, 35) && scope
                  .forall(_.includesExcel) && list.isEmpty =>
              list = Some(ok(r.string(0, 32767)))
            case 1053 if ordinary =>
              val header = ok(XlsbFRTHeader.read(r))
              val field = header.sqrefs match
                case Vector(f) if (f.flags & 3) == 2 && f.count > 0 => f
                case _ => fail("unmodeled extended validation target")
              if header.refs.nonEmpty || header.relId.nonEmpty then
                fail("unmodeled extended validation header")
              val rs = ok(field.ranges(r))
              val at = ok(XlsbRuleFields.anchor(rs))
              val bits = ok(r.int(header.dataOffset))
              if ((bits >>> 4) & 7) >= severity.size || (bits & 15) >= types.size || ((bits >>> 10) & 255) >= ime.size ||
                ((bits >>> 20) & 15) >= operators.size || header.formulas.size != Integer.bitCount(
                  (bits >>> 24) & 3
                )
              then fail("invalid extended validation flags")
              val formulas = header.formulas.map { f =>
                ok(XlsbFormula.decode(f.parsed.toArray, at, ctx, shared = true)) match
                  case d: XlsbFormula.Decoded.Expression => d.text
                  case _ => fail("unmodeled extended validation formula")
              }
              var pos = header.dataOffset + 4
              val text = messages.map { (_, limit) =>
                val (v, end) = ok(XlsbRuleFields.nullable(r, pos, limit))
                pos = end
                v
              }
              if pos != r.payloadSize then fail("trailing extended validation bytes")
              group =
                group.map(g => g.copy(rules = g.rules :+ Rule(bits, text, rs, formulas, uid, list)))
              uid = None; list = None
            case 1154
                if ordinary && uid.isEmpty && list.isEmpty && group
                  .exists(_.rules.size == expected) =>
              complete = true
            case _ => fail("unmodeled record in extended validations")
        Right(())
      })
      group
        .filter(_ => complete)
        .toRight(XLError.ParseError(path, "incomplete extended validations"))

  def fromXml(path: String, ext: Elem): XLResult[Group] = boundary:
    val p = new PivotPart(path, e => break(Left(e)))
    import p.*
    def only(e: Elem, ns: String, tag: String): Elem = kids(e) match
      case Vector(v) if v.namespace == ns && v.label == tag => v
      case _ => fail(s"expected one $tag in extended validations")
    def attrId(e: Elem, k: String, values: Vector[String]): Int =
      val i = attr(e, k).fold(0)(values.indexOf(_))
      if i < 0 then fail(s"invalid extended validation $k") else i
    val group = only(ext, x14, "dataValidations")
    check(group, Set("disablePrompts", "xWindow", "yWindow", "count"), Set("dataValidation"))
    val rules = kids(group).map { r =>
      if r.namespace != x14 then fail("unmodeled validation namespace")
      val uidAttrs = r.attributes.asAttrMap.keySet.filter(k =>
        k.endsWith(":uid") && r.scope.getURI(k.takeWhile(_ != ':')) == XlsbStyleUids.ns
      )
      check(r, attrs ++ uidAttrs, Set("formula1", "formula2", "sqref", "AlternateContent"))
      val uid = r.attribute(XlsbStyleUids.ns, "uid").map(_.text)
      val bits = attrId(r, "type", types) | (attrId(r, "errorStyle", severity) << 4) | (attrId(
        r,
        "imeMode",
        ime
      ) << 10) |
        (attrId(r, "operator", operators) << 20) | booleanAttrs.collect {
          case (n, bit) if bool(r, n) => 1 << bit
        }.sum
      val text = messages.map { (k, limit) =>
        val v = attr(r, k).map(XmlUtil.decodeXstring)
        if v.exists(_.length > limit) then fail(s"extended validation $k exceeds $limit code units")
        v
      }
      val (children, list) = kids(r).foldLeft((Vector.empty[Elem], Option.empty[String])) {
        case ((seen, list), n) =>
          if n.namespace == mc && n.label == "AlternateContent" then
            kids(n) match
              case Vector(choice, fallback)
                  if choice.namespace == mc && choice.label == "Choice" && fallback.namespace == mc && fallback.label == "Fallback" && choice.scope
                    .getURI(choice \@ "Requires") == ac && list.isEmpty =>
                (seen ++ kids(fallback), Some(XmlUtil.decodeXstring(only(choice, ac, "list").text)))
              case _ => fail("unmodeled alternate validation list")
          else (seen :+ n, list)
      }
      val (forms, refs) =
        children.span(n => n.namespace == x14 && Set("formula1", "formula2")(n.label))
      val rs = refs match
        case Vector(ref) if ref.namespace == xm && ref.label == "sqref" =>
          ref.text.trim.split("\\s+").toVector.map(range)
        case _ => fail("extended validation needs one range list")
      get(XlsbRuleFields.anchor(rs))
      if forms.size > 2 || forms.map(_.label).distinct != forms.map(_.label) || forms.map(
          _.label
        ) != forms.map(_.label).sorted
      then fail("invalid extended validation formula slots")
      val mask = forms.map(n => if n.label == "formula1" then 1 << 24 else 1 << 25).sum
      val formulas = forms.map(n => FormulaStorage.fromStored(only(n, xm, "f").text))
      Rule(bits | mask, text, rs, formulas, uid, list)
    }
    if rules.isEmpty || rules.size > 65534 then fail("invalid extended validation count")
    count(group, rules.size)
    Right(
      Group(
        bool(group, "disablePrompts"),
        number(group, "xWindow", max = 65535),
        number(group, "yWindow", max = 65535),
        rules
      )
    )

  def toXml(root: Elem, g: Group): Elem =
    val scope = NamespaceBinding("x14", x14, NamespaceBinding("xm", xm, root.scope))
    def node(prefix: String, tag: String, attrs: Seq[(String, String)] = Nil)(
      children: scala.xml.Node*
    ) =
      XmlUtil.elem(tag, attrs*)(children*).copy(prefix = prefix, scope = scope)
    val rules = g.rules.map { r =>
      val b = r.bits
      val attributes = Vector(
        "type" -> types(b & 15),
        "errorStyle" -> severity((b >>> 4) & 7),
        "imeMode" -> ime((b >>> 10) & 255),
        "operator" -> operators((b >>> 20) & 15)
      ) ++
        booleanAttrs.collect { case (n, i) if ((b >>> i) & 1) != 0 => n -> "1" } ++
        messages.map(_._1).zip(r.text).collect { case (k, Some(v)) =>
          k -> XmlUtil.escapeXstringAttr(v)
        }
      val formulas =
        Vector(24, 25).filter(i => ((b >>> i) & 1) != 0).zip(r.formulas).map { (bit, s) =>
          node("x14", if bit == 24 then "formula1" else "formula2")(
            node("xm", "f")(Text(FormulaStorage.toStored(s)))
          )
        }
      val values = r.list.fold(formulas) { s =>
        val binding = NamespaceBinding("mc", mc, NamespaceBinding("x12ac", ac, scope))
        val choice = node("mc", "Choice", Vector("Requires" -> "x12ac"))(
          node("x12ac", "list")(Text(XmlUtil.escapeXstring(s))).copy(scope = binding)
        ).copy(scope = binding)
        Vector(
          node("mc", "AlternateContent")(
            choice,
            node("mc", "Fallback")(formulas*).copy(scope = binding)
          ).copy(scope = binding)
        )
      }
      val sqref = node("xm", "sqref")(
        Text(r.ranges.map(a => if a.start == a.end then a.start.toA1 else a.toA1).mkString(" "))
      )
      XlsbStyleUids.attach(
        node("x14", "dataValidation", attributes)((values :+ sqref)*),
        r.uid.map(XlsbStyleUids.Uid(0, _))
      )
    }
    val container = node(
      "x14",
      "dataValidations",
      Vector(
        "count" -> rules.size.toString,
        "disablePrompts" -> g.disablePrompts.toString,
        "xWindow" -> g.x.toString,
        "yWindow" -> g.y.toString
      )
    )(rules*)
    val ext = XmlUtil.elem("ext", "uri" -> uri)(container).copy(scope = scope)
    if kids(root).exists(_.label == "extLst") then
      root.copy(child = root.child.map {
        case e: Elem if e.label == "extLst" => e.copy(child = e.child :+ ext)
        case n => n
      })
    else root.copy(child = root.child :+ XmlUtil.elem("extLst")(ext).copy(scope = root.scope))

  def toBinary(
    path: String,
    source: Array[Byte],
    g: Group,
    ctx: XlsbFormula.Context
  ): XLResult[Array[Byte]] = boundary:
    def ok[A](v: XLResult[A]): A = v.fold(e => break(Left(e)), identity)
    val data = Biff12Out.encode { out =>
      out.record(35, Biff12Out.encode(_.int(0xe02)))
      out.record(
        1054,
        Biff12Out.encode { p =>
          p.int(0); p.short(if g.disablePrompts then 1 else 0); p.int(g.x); p.int(g.y); p.int(0);
          p.int(g.rules.size)
        }
      )
      g.rules.foreach { r =>
        out.bytes(ok(XlsbStyleUids.prefixValue(r.uid)))
        r.list.foreach { s =>
          out.record(37, Biff12Out.encode(p => { p.short(1); p.short(0xf00); p.short(0x8000) }))
          out.record(681, Biff12Out.encode(_.wideString(s))); out.record(38)
        }
        val at = ok(XlsbRuleFields.anchor(r.ranges))
        val frames = r.formulas.map(s =>
          ok(
            XlsbFRTHeader.formula(
              ok(
                XlsbFormulaEncoder.encode(
                  s,
                  at,
                  ctx,
                  shared = true,
                  extendedValidationList = Some((r.bits & 15) == 3)
                )
              )
            )
          )
        )
        out.record(
          1053,
          Biff12Out.encode { p =>
            p.int(if frames.isEmpty then 2 else 6); p.int(1); p.int(2);
            XlsbRuleFields.sqref(p, r.ranges)
            if frames.nonEmpty then
              p.int(frames.size); frames.foreach(b => { p.int(2); p.bytes(b) })
            p.int(r.bits); r.text.foreach(XlsbRuleFields.nullable(p, _))
          }
        )
      }
      out.record(1154); out.record(36)
    }
    val sheet = ok(XlsbWorksheetSpans.collect(path, source))
    Right(
      XlsbRecordEdits.replace(
        source,
        Vector(XlsbRecordEdits.Replacement(sheet.tail, sheet.tail, data))
      )
    )
