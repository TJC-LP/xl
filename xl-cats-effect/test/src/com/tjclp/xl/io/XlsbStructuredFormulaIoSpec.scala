package com.tjclp.xl.io

import java.nio.file.Files

import cats.effect.IO
import munit.CatsEffectSuite
import com.tjclp.xl.addressing.SheetName
import com.tjclp.xl.cells.{Cell, CellValue}
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.macros.ref
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.tables.{TableColumn, TableSpec}
import com.tjclp.xl.workbooks.{DefinedName, Workbook, WorkbookMetadata}

class XlsbStructuredFormulaIoSpec extends CatsEffectSuite:
  private def checked[A](r: XLResult[A]): A = r.fold(e => fail(e.message), identity)

  test("the package catalog resolves table formulas in worksheet, named and streaming reads") {
    val folder = Files.createTempFile("xl-structured-io-", ".xlsb")
    val t = TableSpec(
      "Sales",
      "Sales",
      ref"A1:B3",
      Vector(TableColumn(1, "Amount"), TableColumn(2, "Copy"))
    )
    val data = Sheet(SheetName.unsafe("Data"))
      .put(Cell(ref"A1", CellValue.Text("Amount")))
      .put(Cell(ref"B1", CellValue.Text("Copy")))
      .put(Cell(ref"A2", CellValue.Number(4)))
      .put(Cell(ref"B2", checked(CellValue.formula("[@Amount]", Some(CellValue.Number(4))))))
      .withTable(t)
    val summary = Sheet(SheetName.unsafe("Summary")).put(
      Cell(ref"C3", checked(CellValue.formula("SUM(Sales[Amount])", Some(CellValue.Number(4)))))
    )
    val wb = Workbook(
      Vector(data, summary),
      WorkbookMetadata(definedNames = Vector(DefinedName("SalesTotal", "SUM(Sales[Amount])")))
    )
    val excel = ExcelIO.instance[IO]
    def text(value: CellValue): String = value match
      case CellValue.Formula(expr, _, kind) =>
        assert(!kind.isInstanceOf[com.tjclp.xl.cells.FormulaKind.OpaqueBinary]); expr
      case other => fail(s"expected formula; received $other")
    (for
      saved <- excel.writeXlsb(wb, folder)
      _ = checked(saved)
      opened <- excel.read(folder)
      streamed <- excel.readSheetStream(folder, "Summary").compile.toVector
      local <- excel.readSheetStream(folder, "Data").compile.toVector
      metadata <- excel.readMetadata(folder)
    yield
      assertEquals(text(opened.sheets(1)(ref"C3").value), "SUM(Sales[Amount])")
      assertEquals(
        text(streamed.find(_.rowIndex == 3).flatMap(_.cells.get(2)).getOrElse(CellValue.Empty)),
        "SUM(Sales[Amount])"
      )
      assert(
        text(local.find(_.rowIndex == 2).flatMap(_.cells.get(1)).getOrElse(CellValue.Empty))
          .contains("Amount")
      )
      assert(
        opened.metadata.definedNames.exists(d =>
          d.name == "SalesTotal" && d.formula == "SUM(Sales[Amount])"
        )
      )
      assert(
        metadata.definedNames.exists(d =>
          d.name == "SalesTotal" && d.formula == "SUM(Sales[Amount])"
        )
      )
    ).guarantee(IO.blocking(Files.deleteIfExists(folder)).void)
  }
