package com.tjclp.xl.io

import java.nio.{ByteBuffer, ByteOrder}
import munit.FunSuite
import com.tjclp.xl.addressing.{ARef, CellRange, SheetName}
import com.tjclp.xl.cells.{CellValue, FormulaKind}
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.tables.{TableSpec, TableColumn}
import com.tjclp.xl.workbooks.Workbook

class XlsbTableGuardSpec extends FunSuite:
  private val s = Sheet(SheetName.unsafe("Data"))
  private def model(expr: String) = Workbook(s.put(ARef.from0(2, 1), CellValue.Formula(expr)))

  test(
    "structured references distinguish quoted literals, sheet names and other tables' column labels"
  ) {
    assert(
      XlsbTableGuard
        .removable(3, "Sales", model("""SUM("Sales",Other[Sales],Sales!A1)"""), Vector.empty)
        .isRight
    )
    assert(XlsbTableGuard.removable(3, "Sales", model("SUM(Sales[Region])"), Vector.empty).isLeft)
    val old = TableSpec(
      "Sales",
      "Sales",
      CellRange(ARef.from0(0, 0), ARef.from0(2, 4)),
      Vector(TableColumn(1, "Region"), TableColumn(2, "Product"), TableColumn(3, "Amount"))
    )
    val moved = old.copy(columns = Vector(old.columns(0), old.columns(2), old.columns(1)))
    assert(XlsbTableGuard.columns(3, old, moved, model("SUM(Sales[Region])"), Vector.empty).isRight)
    assert(XlsbTableGuard.columns(3, old, moved, model("SUM(Sales[Amount])"), Vector.empty).isLeft)
  }

  test("opaque cell/name token data blocks only the matching table ID") {
    val bytes = ByteBuffer
      .allocate(22)
      .order(ByteOrder.LITTLE_ENDIAN)
      .putInt(14)
      .put(0x18.toByte)
      .put(0x19.toByte)
      .putShort(0)
      .putShort(1)
      .putInt(321)
      .putShort(1)
      .putShort(1)
      .putInt(0)
      .array()
      .toVector
    val cell = CellValue.Formula("#NAME?", None, FormulaKind.OpaqueBinary("extension", bytes))
    val wb = Workbook(s.put(ARef.from0(0, 0), cell))
    assert(XlsbTableGuard.removable(321, "Sales", wb, Vector.empty).isLeft)
    assert(XlsbTableGuard.removable(322, "Other", wb, Vector(bytes)).isRight)
    assert(XlsbTableGuard.removable(321, "Sales", Workbook(s), Vector(bytes)).isLeft)
  }
