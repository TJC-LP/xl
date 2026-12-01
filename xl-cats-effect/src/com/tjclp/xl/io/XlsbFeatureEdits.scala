package com.tjclp.xl.io

import java.nio.charset.StandardCharsets
import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{Relationships, XmlUtil}
import com.tjclp.xl.ooxml.xlsb.{
  XlsbAnnotationParts,
  XlsbFilterOverlay,
  XlsbFormula,
  XlsbLayoutOverlay,
  XlsbObjectReader,
  XlsbRuleOverlay
}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.styles.Dxf
import com.tjclp.xl.styles.font.Font

private[io] object XlsbFeatureEdits:
  final case class Result(
    sheet: Array[Byte],
    parts: Map[String, Array[Byte]],
    plan: XlsbAnnotationParts.Plan
  )

  def apply(
    pkg: XlsbImport.Package,
    path: String,
    bytes: Array[Byte],
    before: Sheet,
    after: Sheet,
    index: Int,
    layoutIds: Map[Int, Int],
    fonts: Vector[Font],
    context: XlsbFormula.Context,
    dxfs: Vector[Option[Dxf]],
    dxfIds: Map[Dxf, Int],
    reserved: Set[String]
  ): XLResult[Result] =
    val access = XlsbObjectReader.Access(
      pkg.part,
      p =>
        if Option(pkg.zip.getEntry(XlsbImport.relsPath(p))).nonEmpty then
          pkg.relationships(XlsbImport.relsPath(p))
        else Right(Relationships.empty),
      p => Option(pkg.zip.getEntry(XlsbImport.relsPath(p))).nonEmpty,
      pkg.target
    )
    def decode(raw: Array[Byte], at: ARef) =
      XlsbFormula.decode(raw, at, context, shared = true).map {
        case XlsbFormula.Decoded.Expression(t, _) => Some(t)
        case _ => None
      }
    for
      layout <- XlsbLayoutOverlay.patch(path, bytes, before, after, layoutIds)
      rules <- XlsbRuleOverlay.patch(
        path,
        layout,
        before,
        after,
        decode,
        (t, a) => XlsbFormula.encode(t, a, context, shared = true),
        dxfs,
        dxfIds
      )
      filtered <- XlsbFilterOverlay.patch(path, rules, before.autoFilter, after.autoFilter, dxfIds)
      rels <- access.relationships(path)
      notes <- XlsbAnnotationParts.patch(
        path,
        filtered,
        before,
        after,
        index,
        rels,
        access,
        p => reserved(p) || Option(pkg.zip.getEntry(p)).isDefined,
        fonts
      )
    yield
      val relPart = Option.when(rels != notes.relationships)(
        XlsbImport.relsPath(path) -> XmlUtil
          .compact(notes.relationships.toXml)
          .getBytes(StandardCharsets.UTF_8)
      )
      Result(notes.sheet, notes.parts ++ relPart, notes)
