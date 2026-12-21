package com.tjclp.xl.cli.commands

import com.tjclp.xl.addressing.SheetName
import com.tjclp.xl.cells.Cell
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.sheets.{CellStore, Sheet}
import com.tjclp.xl.styles.StyleRegistry
import com.tjclp.xl.styles.numfmt.NumFmt
import com.tjclp.xl.styles.units.StyleId
import com.tjclp.xl.workbooks.Workbook

/** A styles-only import constructs a fresh sheet. No source package or formula is adopted. */
private[cli] object SheetTemplate:
  def append(wb: Workbook, source: Sheet, name: SheetName): XLResult[Workbook] =
    if wb.sourceContext.exists(_.preservedSheetNames.exists(_.value.equalsIgnoreCase(name.value)))
    then Left(XLError.DuplicateSheet(name.value))
    else
      for
        result <- blank(source, name)
        placed <- wb.insertAt(wb.sheets.size, result)
        visible <- placed.setSheetState(name, None)
      yield visible

  private def blank(source: Sheet, name: SheetName): XLResult[Sheet] =
    // Only export styles actually used by this sheet. Source IDs are local to its workbook:
    // custom format 164 in the destination can mean something entirely different.
    val used = (source.cells.iterator.flatMap(_.styleId.iterator) ++
      source.columnProperties.valuesIterator.flatMap(_.styleId.iterator) ++
      source.rowProperties.valuesIterator.flatMap(_.styleId.iterator)).toSet.toVector
      .sortBy(_.value)
    val initial = (StyleRegistry.default, Map.empty[StyleId, StyleId])
    val styles = used.foldLeft[XLResult[(StyleRegistry, Map[StyleId, StyleId])]](Right(initial)) {
      (acc, id) =>
        for
          pair <- acc
          (registry, mapping) = pair
          style <- source.styleRegistry
            .get(id)
            .toRight(
              XLError.StyleError(s"Missing template style ${id.value} on ${source.name.value}")
            )
        yield
          // Protection changes what a user may edit. A raw border can carry extra XML
          // outside the supported visual properties. Keep just the modeled formatting.
          val local = style.copy(
            numFmtId = style.numFmtId.filter(_ < NumFmt.FirstCustomId),
            protection = None,
            border = style.border.copy(sourceXml = None)
          )
          val (next, slot) = registry.register(local)
          (next, mapping.updated(id, slot))
    }
    styles.map { (registry, mapping) =>
      // A record without a style overrides a formatted row or column with General (#897).
      // Keep the blank override, but never copy values or materialize ordinary unstyled cells.
      val cells = CellStore.from(
        source.cells.iterator
          .filter(cell => cell.styleId.isDefined || source.inheritedStyleId(cell.ref).isDefined)
          .map(cell => Cell(cell.ref, styleId = cell.styleId.flatMap(mapping.get)))
      )
      // Keep axis defaults independent of individual cells. A selected tab belongs to its book.
      Sheet(
        name = name,
        cells = cells,
        mergedRanges = source.mergedRanges,
        columnProperties = source.columnProperties.map { (col, props) =>
          col -> props.copy(styleId = props.styleId.flatMap(mapping.get))
        },
        rowProperties = source.rowProperties.map { (row, props) =>
          row -> props.copy(styleId = props.styleId.flatMap(mapping.get))
        },
        defaultColumnWidth = source.defaultColumnWidth,
        defaultRowHeight = source.defaultRowHeight,
        baseColumnWidth = source.baseColumnWidth,
        styleRegistry = registry,
        pageSetup = source.pageSetup,
        freezePane = source.freezePane,
        viewSettings = source.viewSettings.map(_.copy(tabSelected = None)),
        tabColor = source.tabColor
      )
    }
