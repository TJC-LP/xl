package com.tjclp.xl.ooxml.xlsb

import java.util.Locale
import scala.util.boundary, boundary.break
import com.tjclp.xl.addressing.SheetName
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{Relationships, SheetLayout, SheetRef}
import com.tjclp.xl.workbooks.Workbook

/**
 * Map editable worksheet identities to stable package parts, sheet IDs and relationship IDs.
 * Non-worksheet tabs remain attached to their nearest surviving worksheet.
 */
private[xl] object XlsbDirectory:
  final case class SourceTab(ref: SheetRef, path: Option[String], worksheet: Boolean)
  final case class Worksheet(source: Option[Int], ref: SheetRef, path: String)
  final case class Plan(
    slots: Vector[XlsbTabs.Slot],
    worksheets: Vector[Worksheet],
    deleted: Vector[SourceTab],
    active: Int
  )

  def plan(
    source: Vector[SourceTab],
    model: Workbook,
    sourcePaths: Map[SheetName, String],
    rels: Relationships,
    existingParts: Set[String],
    mainPart: String,
    sourceActive: Int
  ): XLResult[Plan] = boundary:
    val paths = model.sheets.map(s => sourcePaths.get(s.name))
    val index = source.zipWithIndex
      .flatMap((s, i) => Option.when(s.worksheet)(s.path.map(_ -> i)).flatten)
      .toMap
    val visible = model.sheets.exists(s =>
      model.metadata.sheetStates.get(s.name).flatten.forall(_ == "visible")
    )
    if model.sheets.isEmpty && !source.exists(s => !s.worksheet && s.ref.state.isEmpty) then
      break(Left(XLError.InvalidWorkbook("XLSB requires at least one visible tab")))
    val occupied =
      source.filterNot(_.worksheet).map(_.ref.name.value.toLowerCase(Locale.ROOT)) ++ model.sheets
        .map(_.name.value.toLowerCase(Locale.ROOT))
    if occupied.distinct.size != occupied.size then
      break(Left(XLError.InvalidWorkbook("duplicate XLSB tab name")))
    if !visible && !source.exists(s => !s.worksheet && s.ref.state.forall(_ == "visible")) then
      break(Left(XLError.InvalidWorkbook("all XLSB tabs are hidden")))
    if paths.flatten.distinct.size != paths.flatten.size then
      break(Left(XLError.InvalidWorkbook("overlapping source worksheet identities")))
    val layout = SheetLayout.planByPath(
      source.map(_.ref),
      source.map(_.worksheet),
      source.map(_.path.getOrElse("")),
      paths
    )
    val dir = mainPart.take(mainPart.lastIndexOf('/') + 1) + "worksheets/"
    var relNumber = Relationships.maxNumericId(rels.relationships).toLong + 1
    var sheetNumber = 1
    var usedIds = source.iterator.map(_.ref.sheetId).toSet
    var usedParts = existingParts
    val sheets = model.sheets.zip(paths).map { (sheet, path) =>
      val state = model.metadata.sheetStates.get(sheet.name).flatten.filterNot(_ == "visible")
      path.flatMap(index.get) match
        case Some(i) =>
          Worksheet(
            Some(i),
            source(i).ref.copy(name = sheet.name, state = state),
            source(i).path.getOrElse("")
          )
        case None =>
          var id = usedIds.maxOption.getOrElse(0) + 1
          if id > 65534 then id = (1 to 65534).find(n => !usedIds(n)).getOrElse(0)
          if id == 0 then break(Left(XLError.InvalidWorkbook("no available binary worksheet ID")))
          while usedParts(dir + s"sheet$sheetNumber.bin") do sheetNumber += 1
          val target = dir + s"sheet$sheetNumber.bin"
          usedParts += target; usedIds += id
          val rid = s"rId$relNumber"; relNumber += 1
          Worksheet(None, SheetRef(sheet.name, id, rid, state), target)
    }
    val slots = layout.slots.map {
      case SheetLayout.Slot.Kept(ref, i) => XlsbTabs.Slot(Some(i), ref)
      case SheetLayout.Slot.Model(i) => XlsbTabs.Slot(sheets(i).source, sheets(i).ref)
    }
    val retained = sheets.flatMap(_.source).toSet
    val removed = source.zipWithIndex.collect { case (s, i) if s.worksheet && !retained(i) => s }
    Right(
      Plan(slots, sheets, removed, layout.activeTab(model.activeSheetIndex, Some(sourceActive)))
    )
