package com.tjclp.xl.ooxml.xlsb

import java.nio.{ByteBuffer, ByteOrder}
import java.util.Arrays
import scala.collection.mutable
import scala.util.boundary
import scala.util.boundary.break

import com.tjclp.xl.addressing.{ARef, CellRange, Column, GridAxisShift, Row}
import com.tjclp.xl.error.{XLError, XLResult}

/**
 * MS-XLSB sections 2.1.6.1 and 2.5.61. Only the shared future-record header has a cross-producer
 * interpretation. Producer data and the relationship identifier follow it.
 */
private[xl] object XlsbFutureHeaders:
  import XlsbRecordEdits.Replacement
  final case class Family(kind: Int, producers: List[(Int, Vector[Biff12.ProductVersion])])
  final case class Slot(family: Family, ordinal: Int)
  private final case class Origin(before: ARef, after: Option[ARef])
  // Excel nests revision UIDs and alternate validation lists within FRT blocks.
  // BrtUid is a bare GUID and BrtDValList starts directly with a wide string,
  // even when its first DWORD happens to look like a dependency mask.
  private[xlsb] def hasHeader(r: Biff12.Record, blocks: List[Biff12.Extension]): Boolean =
    blocks.exists(_.kind == 35) && r.payloadSize >= 4 &&
      !((r.kind == 3072 || r.kind == 681) && blocks.headOption.exists(_.includesExcel))

  private def slot(
    r: Biff12.Record,
    blocks: List[Biff12.Extension],
    counts: mutable.Map[Family, Int]
  ): Slot =
    val family = Family(r.kind, blocks.map(b => (b.kind, b.targets)))
    val i = counts.getOrElse(family, 0); counts.update(family, i + 1); Slot(family, i)

  /**
   * Identify retained source records when a part also has newly generated feature records. Producer
   * paths and per-type ordinals discriminate coincident record IDs.
   */
  def retained(path: String, old: Array[Byte], next: Array[Byte]): XLResult[Set[Slot]] =
    def offsets(bytes: Array[Byte]) =
      val counts = mutable.Map.empty[Family, Int]
      val offsets = Map.newBuilder[Slot, (Int, Int)]
      Biff12
        .foldWithContext(path, bytes, ()) { (_, r, blocks) =>
          if !blocks.exists(_.kind == 35) then Right(())
          else
            val key = slot(r, blocks, counts)
            if !hasHeader(r, blocks) then Right(())
            else
              r.int(0)
                .flatMap(flags =>
                  if (flags & 7) == 0 then Right(())
                  else
                    XlsbFRTHeader
                      .read(r)
                      .map(h => {
                        offsets += key -> (r.payloadOffset, r.payloadOffset + h.dependencyEnd); ()
                      })
                )
        }
        .map(_ => offsets.result())
    for a <- offsets(old); b <- offsets(next)
    yield b.iterator.collect {
      case (key, (from, to))
          if a.get(key).exists((i, j) => Arrays.equals(old, i, j, next, from, to)) =>
        key
    }.toSet

  private def move(r: CellRange, e: XlsbFormulaGridEdit.Edit): Option[CellRange] =
    val rows = e.axis == XlsbFormulaGridEdit.Axis.Rows
    val (a, b, max) =
      if rows then (r.rowStart.index0, r.rowEnd.index0, Row.MaxIndex0)
      else (r.colStart.index0, r.colEnd.index0, Column.MaxIndex0)
    if a == 0 && b == max then Some(r)
    else
      GridAxisShift.interval(a, b, e.first, e.delta, max).map { (first, last) =>
        if rows then
          CellRange(ARef.from0(r.colStart.index0, first), ARef.from0(r.colEnd.index0, last))
        else CellRange(ARef.from0(first, r.rowStart.index0), ARef.from0(last, r.rowEnd.index0))
      }
  private def point(a: ARef, e: XlsbFormulaGridEdit.Edit): Option[ARef] =
    if e.axis == XlsbFormulaGridEdit.Axis.Rows then
      GridAxisShift
        .point(a.row.index0, e.first, e.delta, Row.MaxIndex0)
        .map(r => ARef.from0(a.col.index0, r))
    else
      GridAxisShift
        .point(a.col.index0, e.first, e.delta, Column.MaxIndex0)
        .map(c => ARef.from0(c, a.row.index0))

  def apply(
    path: String,
    source: Array[Byte],
    owner: Option[String],
    edit: XlsbFormulaGridEdit.Edit,
    context: XlsbFormula.Context,
    external: Set[Int],
    worksheet: Boolean = false,
    retained: Option[Set[Slot]] = None
  ): XLResult[Array[Byte]] = boundary:
    val patches = Vector.newBuilder[Replacement]
    val counts = mutable.Map.empty[Family, Int]
    val cfOrigins = mutable.Map.empty[Int, Origin]
    val seen = Biff12.foldWithContext(path, source, ()) { (_, r, blocks) =>
      val inFuture = blocks.exists(_.kind == 35)
      val excel = Biff12.excelBlock(blocks, 35)
      val container = blocks.headOption.map(_.offset)
      if excel && r.kind == 1047 then container.foreach(cfOrigins.remove)
      val inherited =
        if excel && worksheet && (r.kind == 1048 || r.kind == 1050) then
          container.flatMap(cfOrigins.get)
        else None
      val nativeProtection = worksheet && excel && (r.kind == 1103 || r.kind == 1104)
      val allowed = !inFuture || retained.forall(mask => mask(slot(r, blocks, counts)))
      if !allowed || nativeProtection || !hasHeader(r, blocks) then Right(())
      else
        r.int(0).flatMap { header =>
          if (header & 7) == 0 then Right(())
          else
            patchRecord(
              r,
              owner,
              edit,
              context,
              external,
              excel && worksheet,
              inherited,
              origin =>
                if r.kind == 1046 && excel then container.foreach(k => cfOrigins.update(k, origin))
            ).map(_.foreach { bytes =>
              patches += Replacement(
                r.frameOffset,
                r.endOffset,
                Biff12Out.encode(_.record(r.kind, bytes))
              )
            })
        }
    }
    seen.map { _ =>
      val ps = patches.result(); if ps.isEmpty then source else XlsbRecordEdits.replace(source, ps)
    }

  private def patchRecord(
    r: Biff12.Record,
    owner: Option[String],
    edit: XlsbFormulaGridEdit.Edit,
    context: XlsbFormula.Context,
    external: Set[Int],
    excel: Boolean,
    inherited: Option[Origin],
    remember: Origin => Unit
  ): XLResult[Option[Array[Byte]]] = boundary:
    def bad(reason: String): Nothing = break(Left(r.invalid(reason)))
    def opaque(what: String, reason: String): Nothing = break(
      Left(XLError.UnsupportedCapability("save XLSB grid edit", s"${r.location} $what", reason))
    )
    def ok[A](v: XLResult[A]): A = v.fold(e => break(Left(e)), identity)
    val header = ok(XlsbFRTHeader.read(r))
    val edits = Vector.newBuilder[Replacement]
    val local = owner.map(_.equalsIgnoreCase(edit.sheet))
    var base = inherited.map(_.before)
    var newBase = inherited.flatMap(_.after)
    val providesOrigin = excel && Set(1043, 1046, 1053).contains(r.kind)
    def top(previous: Option[ARef], a: ARef) = Some(
      previous.fold(a)(p =>
        ARef.from0(p.col.index0.min(a.col.index0), p.row.index0.min(a.row.index0))
      )
    )
    def adjusted(range: CellRange, label: String): Option[CellRange] = local match
      case Some(false) => Some(range)
      case Some(true) => move(range, edit)
      case None =>
        val possible = move(range, edit)
        if !possible.contains(range) then
          opaque(
            label,
            "The local range would move on the edited sheet and its owning worksheet is unspecified."
          )
        Some(range)

    def ranges(fields: Vector[XlsbFRTHeader.RangeField], multiple: Boolean): Unit =
      fields.zipWithIndex.foreach { (field, i) =>
        val active = (field.flags & 3) == 2
        if active && field.count > 0 && (local != Some(false) || multiple && providesOrigin) then
          val original = ok(field.ranges(r))
          val next =
            original.flatMap(a => adjusted(a, if multiple then s"FRTSqref[$i]" else s"FRTRef[$i]"))
          if multiple && providesOrigin then
            original.foreach(a => base = top(base, a.start));
            next.foreach(a => newBase = top(newBase, a.start))
          if next != original then
            // Keep the original slots of fully deleted references so any fixed-cardinality
            // producer can recover its shape and inspect the standard deletion flag.
            val changed = Biff12Out.encode { p =>
              p.int(field.flags | 4 | (if next.isEmpty then 1 else 0))
              val kept = if next.isEmpty then original else next
              if multiple then p.int(kept.size)
              kept.foreach(a => XlsbWriter.writeRange(p, a))
            }
            edits += Replacement(field.from, field.until, changed)
      }
    ranges(header.refs, false); ranges(header.sqrefs, true)
    if providesOrigin then base.foreach(a => remember(Origin(a, newBase)))
    header.formulas.zipWithIndex.foreach { (formula, i) =>
      val ordinary = formula.parsed.toArray
      if ordinary.length > 8 then
        val old = base.getOrElse {
          if edit.first == 0 && edit.delta < 0 then
            val v = -edit.delta
            if edit.axis == XlsbFormulaGridEdit.Axis.Rows then ARef.from0(0, v.min(Row.MaxIndex0))
            else ARef.from0(v.min(Column.MaxIndex0), 0)
          else ARef.from0(0, 0)
        }
        def translated(onEdited: Boolean): Array[Byte] =
          val originalPosition = if onEdited then point(old, edit) else Some(old)
          val to =
            if onEdited && base.isDefined then newBase.getOrElse(old)
            else originalPosition.getOrElse(old)
          // When the first DV/CF cell was deleted, its surviving rule starts at the
          // post-edit anchor. RefN offsets are relative to the corresponding old survivor.
          val from =
            if onEdited && originalPosition.isEmpty && edit.delta < 0 && newBase.nonEmpty then
              if edit.axis == XlsbFormulaGridEdit.Axis.Rows then
                ARef.from0(to.col.index0, to.row.index0 - edit.delta)
              else ARef.from0(to.col.index0 - edit.delta, to.row.index0)
            else old
          if onEdited && base.isEmpty && originDependent(
              ordinary,
              edit.axis,
              bad,
              (p, s) => opaque(s"FRTFormula[$i] token $p", s)
            )
          then
            opaque(
              s"FRTFormula[$i]",
              "An origin-relative RefN or AreaN depends on the edit; this future record supplies no defined formula origin."
            )
          val scope = if onEdited then edit.sheet else owner.getOrElse("")
          XlsbFormulaGridEdit
            .rewrite(ordinary, from, to, scope, edit, context, unaffectedXtis = external)
            .fold(
              {
                case XLError.ParseError(_, reason) => bad(s"FRTFormula[$i]: $reason")
                case e => opaque(s"FRTFormula[$i]", e.message)
              },
              identity
            )
        val result = local match
          case Some(v) => translated(v)
          case None =>
            val off = translated(false); val on = translated(true)
            if !Arrays.equals(off, on) then
              opaque(
                s"FRTFormula[$i]",
                "Its local operand would move on the edited sheet and the owning worksheet is unspecified."
              )
            off
        if !Arrays.equals(result, ordinary) then
          edits += Replacement(formula.from, formula.until, ok(XlsbFRTHeader.formula(result)))
    }
    // A trailing FRTRelID and every producer-defined byte stay in the original payload.
    val xs = edits.result()
    Right(Option.when(xs.nonEmpty)(XlsbRecordEdits.replace(r.payloadBytes, xs)))

  private def originDependent(
    frame: Array[Byte],
    axis: XlsbFormulaGridEdit.Axis,
    bad: String => Nothing,
    unsupported: (Int, String) => Nothing
  ): Boolean =
    val b = ByteBuffer.wrap(frame).order(ByteOrder.LITTLE_ENDIAN)
    val end = 4 + b.getInt(0); val rows = axis == XlsbFormulaGridEdit.Axis.Rows
    def u8(i: Int) = if i < end then frame(i) & 255 else bad("truncated future formula token")
    def u16(i: Int) =
      if i <= end - 2 then b.getShort(i) & 65535 else bad("truncated future formula operand")
    def relative(row: Int, col: Int): Boolean =
      val c = u16(col)
      if rows then (c & 0x8000) != 0 && (b.getInt(row) & Row.MaxIndex0) != 0
      else (c & 0x4000) != 0 && (c & Column.MaxIndex0) != 0
    var position = 4; var needs = false
    while position < end && !needs do
      val t = XlsbTokenLayout.at(position, end, u8, u16, (_, s) => bad(s), unsupported)
      needs = t.kind match
        case 0x2c => relative(position + 1, position + 5)
        case 0x2d => relative(position + 1, position + 9) || relative(position + 5, position + 11)
        case _ => false
      position = t.end
    needs
