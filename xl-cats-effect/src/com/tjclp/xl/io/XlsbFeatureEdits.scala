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
  XlsbObjectParts,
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

  final case class Objects(catalog: XlsbObjectParts.Catalog, rawNames: Vector[Vector[Byte]])

  def access(pkg: XlsbImport.Package): XlsbObjectReader.Access =
    XlsbObjectReader.Access(
      pkg.part,
      p =>
        if pkg.entry(XlsbImport.relsPath(p)).nonEmpty then pkg.relationships(XlsbImport.relsPath(p))
        else Right(Relationships.empty),
      p => pkg.entry(XlsbImport.relsPath(p)).nonEmpty,
      pkg.target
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
    reserved: Set[String],
    workbook: com.tjclp.xl.workbooks.Workbook,
    objects: Option[Objects],
    rawFontIds: Map[String, Int] = Map.empty,
    axisSteps: Vector[com.tjclp.xl.context.XlsbAxisStep] = Vector.empty
  ): XLResult[Result] =
    val packageAccess = access(pkg)
    def decode(raw: Array[Byte], at: ARef) =
      XlsbFormula.decode(raw, at, context, shared = true).map {
        case XlsbFormula.Decoded.Expression(t, _) => Some(t)
        case _ => None
      }
    for
      layout <- XlsbLayoutOverlay.patch(path, bytes, before, after, layoutIds)
      protectedSheet <- com.tjclp.xl.ooxml.xlsb.XlsbProtectionEdits
        .sheet(path, layout, before.protection, after.protection)
      rules <- XlsbRuleOverlay.patch(
        path,
        protectedSheet,
        before,
        after,
        decode,
        (t, a) => XlsbFormula.encode(t, a, context, shared = true),
        dxfs,
        dxfIds,
        axisSteps
      )
      filtered <- XlsbFilterOverlay.patch(path, rules, before.autoFilter, after.autoFilter, dxfIds)
      sparked <- com.tjclp.xl.ooxml.xlsb.XlsbSparklines
        .patch(path, filtered, before.sparklineGroups, after.sparklineGroups, context)
      rels <- packageAccess.relationships(path)
      notes <- XlsbAnnotationParts.patch(
        path,
        sparked,
        before,
        after,
        index,
        rels,
        packageAccess,
        p => reserved(p) || pkg.entry(p).isDefined,
        fonts,
        rawFontIds,
        axisSteps
      )
      changes <-
        if before.tables == after.tables && before.drawings == after.drawings then Right(notes)
        else
          for
            c <- objects.toRight(XLError.InvalidWorkbook("missing source object catalog"))
            planned <- XlsbObjectParts.patch(
              path,
              notes.sheet,
              before,
              after,
              workbook,
              notes.relationships,
              packageAccess,
              c.catalog.copy(paths = c.catalog.paths ++ reserved).reserve(notes),
              context,
              (id, name) => XlsbTableGuard.removable(id, name, workbook, c.rawNames),
              (id, before, after) => XlsbTableGuard.columns(id, before, after, workbook, c.rawNames)
            )
          yield
            val parts = (notes.parts -- planned.removed) ++ planned.parts
            planned.copy(
              parts = parts,
              removed = (notes.removed -- planned.parts.keySet) ++ planned.removed,
              overrides = (notes.overrides -- planned.removed.map("/" + _)) ++ planned.overrides,
              defaults = notes.defaults ++ planned.defaults
            )
    yield
      val relPart = Option.when(rels != changes.relationships)(
        XlsbImport.relsPath(path) -> XmlUtil
          .compact(changes.relationships.toXml)
          .getBytes(StandardCharsets.UTF_8)
      )
      Result(changes.sheet, changes.parts ++ relPart, changes)
