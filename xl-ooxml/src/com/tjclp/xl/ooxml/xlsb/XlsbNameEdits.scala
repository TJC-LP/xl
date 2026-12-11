package com.tjclp.xl.ooxml.xlsb

import scala.util.boundary, boundary.break
import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.workbooks.{DefinedName, DefinedNameIndex}

/** Overlay edited BrtName definitions without renumbering incoming PtgName references. */
private[xl] object XlsbNameEdits:
  private def key(name: String, scope: Int) = DefinedNameIndex.caseKey(name) -> scope
  private def key(n: DefinedName): (String, Int) = key(n.name, n.localSheetId.getOrElse(-1))

  def write(
    path: String,
    source: Array[Byte],
    book: XlsbParts.Book,
    changed: Vector[DefinedName],
    external: Map[String, Vector[String]],
    tables: Map[Int, XlsbFormula.Table]
  ): XLResult[(Array[Byte], XlsbParts.Book)] = boundary:
    def take[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    if changed.isEmpty then break(Right(source -> book))
    val byKey = changed.groupBy(n => key(n))
    val known = book.tables.names.groupBy(n => key(n.name, n.scope))
    if byKey.exists((k, ns) => ns.size != 1 || known.get(k).exists(_.size != 1)) then
      break(Left(XLError.InvalidWorkbook("ambiguous edited XLSB defined name")))
    val added = changed.filterNot(n => known.contains(key(n)))
    // Allocate all new ordinals first. Definitions can refer to later definitions in the same save.
    val newSymbols = added.map(n =>
      XlsbFormulaTables.Name(n.name, n.localSheetId.getOrElse(-1), 0, 0, Vector.empty, n.comment)
    )
    val planned = book.tables.copy(names = book.tables.names ++ newSymbols)
    val contexts = changed.iterator
      .map(_.localSheetId.getOrElse(-1))
      .toSet
      .iterator
      .map(scope =>
        scope -> planned
          .context(book.tabs, scope, external)
          .copy(
            tables = tables,
            currentSheet = book.tabs.lift(scope).map(_.name.value)
          )
      )
      .toMap
    val definitions =
      take(book.tables.definitions(book.tabs, external, tables)).map(n => key(n) -> n).toMap
    val cuts = Vector.newBuilder[XlsbRecordEdits.Replacement]
    val (insertAt, _) = take(Biff12.fold(path, source, 131, 132, (0, 0)) {
      case ((position, ordinal), r) =>
        val nextPosition =
          if r.kind == 144 || r.kind == 666 || r.kind == 354 || r.kind == 39 then r.endOffset
          else position
        if r.kind == 39 then
          val old =
            take(book.tables.names.lift(ordinal).toRight(r.invalid("missing source name ordinal")))
          val id = key(old.name, old.scope)
          byKey.get(id).flatMap(_.headOption).foreach { next =>
            if !definitions.contains(id) then
              break(
                Left(
                  XLError.UnsupportedCapability(
                    "edit XLSB defined name",
                    next.name,
                    "Its source definition contains unmodeled formula tokens."
                  )
                )
              )
            if !definitions.get(id).contains(next) then
              val ctx = contexts(old.scope)
              // For a formula-only edit preserve every flag, comment and macro procedure string.
              val payload =
                if definitions.get(id).exists(_.copy(formula = next.formula) == next) then
                  val n = take(r.int(9))
                  val start = 13 + 2 * n
                  val length = if old.formula.isEmpty then 8 else old.formula.size
                  val frame =
                    if next.formula.isEmpty then new Array[Byte](8)
                    else take(XlsbFormula.encode(next.formula, ARef.from0(0, 0), ctx))
                  val bytes = r.payloadBytes
                  bytes.take(start) ++ frame ++ bytes.drop(start + length)
                else take(XlsbCalculation.nameRecord(next, ctx))
              cuts += XlsbRecordEdits
                .Replacement(r.frameOffset, r.endOffset, Biff12Out.encode(_.record(39, payload)))
          }
        Right((nextPosition, if r.kind == 39 then ordinal + 1 else ordinal))
    })
    if added.nonEmpty then
      if insertAt == 0 then
        break(Left(XLError.ParseError(path, "missing defined-name insertion point")))
      val payloads =
        added.map(n => take(XlsbCalculation.nameRecord(n, contexts(n.localSheetId.getOrElse(-1)))))
      cuts += XlsbRecordEdits.Replacement(
        insertAt,
        insertAt,
        Biff12Out.encode(p => payloads.foreach(p.record(39, _)))
      )
    val patches = cuts.result()
    if patches.isEmpty then Right(source -> book)
    else
      val bytes = XlsbRecordEdits.replace(source, patches)
      XlsbParts
        .workbook(path, bytes, model = true)
        .map(b => bytes -> b.copy(tables = b.tables.copy(linked = book.tables.linked)))
