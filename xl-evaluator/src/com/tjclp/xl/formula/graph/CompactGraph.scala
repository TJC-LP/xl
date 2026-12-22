package com.tjclp.xl.formula.graph

import scala.collection.immutable.{BitSet, LongMap}
import scala.collection.mutable

import com.tjclp.xl.CellRange
import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.formula.ast.TExpr
import com.tjclp.xl.formula.eval.RecalcCounters
import com.tjclp.xl.formula.graph.DependencyGraph.{LookupSelector, QualifiedRef}
import com.tjclp.xl.cells.{CellValue, FormulaKind}
import com.tjclp.xl.formula.parser.FormulaParser
import com.tjclp.xl.workbooks.Workbook

/**
 * The recalculation graph with one node per formula, per distinct range read, and per segment of a
 * formula column (#767).
 *
 * Node ids: `[0, F)` formula cells in grid order ([[NodeTable]]), `[F, F + S)` segment nodes,
 * `[F + S, F + S + R)` range nodes. Every edge points from a precedent to a node that reads it, and
 * all edges live in one CSR array:
 *
 *   - formula `p` → formula `f` when `f` reads the single cell `p` (a point read of the reader's
 *     own cell is kept as [[readsItself]] instead of an edge);
 *   - formula → the parent segment of its leaf in its column's segment tree, segment → its parent;
 *   - segment (or a lone leaf formula) → every range node it is a canonical piece of;
 *   - range node → every formula that reads the range.
 *
 * A formula column that some range covers gets an implicit segment tree over its formula rows
 * (nodes `1..m-1` internal, `m..2m-1` the formulas themselves). A range over rows `a..b` of the
 * column takes edges from the O(log m) canonical nodes covering the formulas inside `a..b`, so a
 * formula reaches a range node exactly when it lies inside the range, and a running-total column
 * costs O(rows log rows) edges instead of O(rows²).
 *
 * Reachability between formulas is the per-cell graph's (the `NaiveGraphs.fromWorkbookFormulaGraph`
 * test oracle): a legacy edge `c → f` (formula `c` inside a range `f` reads) is the path `c → … →
 * canonical segment → range → f`, and every virtual path ends at a reader of a range that contains
 * its start. Hence the same cycles, the same transitive dependents and, with the min-heap order of
 * [[kahn]], the same lexicographically smallest topological order of the formulas.
 *
 * Constant cells are not nodes. [[foreachReaderOfCell]] finds a cell's direct readers through the
 * point reads of constants and an [[IntervalIndex]] of the range nodes per column.
 *
 * Segment trees over formula columns follow GridCraft's #66 range-node design
 * (`crates/calc/src/recalc.rs`, MIT/Apache-2.0); the canonical decomposition is the bottom-up
 * segment-tree query.
 */
private[formula] final class CompactGraph private (
  val nodes: NodeTable,
  val segmentCount: Int,
  rangeSheet: IArray[Int],
  rangeRow0: IArray[Int],
  rangeCol0: IArray[Int],
  rangeRow1: IArray[Int],
  rangeCol1: IArray[Int],
  succOff: IArray[Int],
  succDst: IArray[Int],
  selfReads: BitSet,
  columnIndex: LongMap[IntervalIndex],
  wideIndex: Map[Int, IntervalIndex],
  constKeys: IArray[Long],
  constReaders: IArray[Int],
  val parses: FormulaParses,
  /**
   * #949: edges (packed `src << 32 | dst`) that only order a reader of an array's other cell after
   * the array's anchor: anchor to reader for a point read, anchor to the range node for a range
   * read. The reader reads the cell's saved value when the anchor fails, so a failure walk
   * ([[reach]] with `valueOnly`) follows them only for anchors that wrote members.
   */
  orderingOnly: CompactGraph.SortedLongs,
  /**
   * A VLOOKUP/HLOOKUP was narrowed to the strip picked by a selector cell that a data table
   * substitutes. Right for recalculation (the cell holds that value); a what-if pass over that
   * input needs the graph built `whatIfSafe`.
   */
  val narrowsOnWhatIfInput: Boolean
):
  import CompactGraph.*

  /** F: formula nodes. */
  def formulaCount: Int = nodes.formulaCount

  /** R: distinct (sheet, range) nodes. */
  def rangeCount: Int = rangeSheet.length

  /** F + S + R. */
  def nodeCount: Int = formulaCount + segmentCount + rangeCount

  /** Stored edges. */
  def edgeCount: Int = succDst.length

  def isFormula(n: Int): Boolean = n >= 0 && n < formulaCount

  /** The node id of range `i` (`0 <= i < rangeCount`). */
  def rangeNode(i: Int): Int = formulaCount + segmentCount + i

  /** Range `i` as (sheet name, range). */
  def range(i: Int): (SheetName, CellRange) =
    (
      nodes.sheetNames(rangeSheet(i)),
      CellRange(
        com.tjclp.xl.addressing.ARef.from0(rangeCol0(i), rangeRow0(i)),
        com.tjclp.xl.addressing.ARef.from0(rangeCol1(i), rangeRow1(i))
      )
    )

  /** Whether formula `f` reads its own cell through a point reference. */
  def readsItself(f: Int): Boolean = selfReads.contains(f)

  /** Calls `f` with every successor (reader-side neighbour) of node `n`, in insertion order. */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  def foreachSucc(n: Int)(f: Int => Unit): Unit =
    var e = succOff(n)
    val end = succOff(n + 1)
    while e < end do
      f(succDst(e))
      e += 1

  /**
   * Calls `f` with every formula that reads the cell (sheet id, 0-based row, 0-based column)
   * directly: by a point reference or through a range containing it. A reader of both is reported
   * twice.
   */
  def foreachReaderOfCell(sheet: Int, row: Int, col: Int)(f: Int => Unit): Unit =
    val self = nodes.indexOf(sheet, row, col)
    if self >= 0 then
      if readsItself(self) then f(self)
      foreachSucc(self)(n => if n < formulaCount then f(n))
    else
      val key = NodeTable.cellKey(sheet, row, col)
      if key >= 0L then constIndex.get(key).foreach(_.foreach(f))
    val readRange: Int => Unit = i => foreachSucc(rangeNode(i))(f)
    columnIndex.get(columnKey(sheet, col)).foreach(_.foreachStab(row)(readRange))
    wideIndex
      .get(sheet)
      .foreach(
        _.foreachStab(row)(i => if rangeCol0(i) <= col && col <= rangeCol1(i) then readRange(i))
      )

  /** Point reads of constant cells, grouped by cell key; built on first use. */
  private lazy val constIndex: LongMap[IArray[Int]] =
    val grouped = mutable.LongMap.empty[IntBuf]
    constKeys.indices.foreach { i =>
      grouped.getOrElseUpdate(constKeys(i), new IntBuf(4)) += constReaders(i)
    }
    LongMap.from(grouped.iterator.map((k, buf) => k -> IArray.unsafeFromArray(buf.toArray)))

  /**
   * Strongly connected components, by an iterative Tarjan over the CSR (a resumable cursor per
   * frame, so a 100k-deep chain needs no stack). A component is cyclic when it had more than one
   * node before its virtual nodes are discounted, or is one formula reading its own cell (design
   * §3.2): `A5 = SUM(A:A)` forms `{A5, segments, A:A}`, as the legacy self-edge did.
   */
  lazy val components: Components = tarjan()

  /** The formulas of every cyclic component. */
  def cyclicFormulas: BitSet = components.cyclic

  private def tarjan(): Components =
    SccKernel.tarjan(nodeCount, formulaCount, succOff, succDst, selfReads)

  /**
   * Every formula reachable from `seeds` (formula ids) along the edges, the seeds excluded, never
   * entering a formula of `skip`. The legacy `qualifiedTransitiveDependents` over formula edges.
   * With `valueOnly`, only anchors in `writtenArrays` propagate failure to member readers.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  def reach(
    seeds: BitSet,
    skip: BitSet,
    valueOnly: Boolean = false,
    writtenArrays: BitSet = BitSet.empty
  ): Reach =
    val filtered = valueOnly && orderingOnly.nonEmpty
    val n = nodeCount
    val f = formulaCount
    val visited = new Array[Boolean](n)
    val queue = new Array[Int](n)
    var head = 0
    var tail = 0
    seeds.foreach { s =>
      if s >= 0 && s < f && !visited(s) then
        visited(s) = true
        queue(tail) = s
        tail += 1
    }
    val found = mutable.BitSet.empty
    var work = 0L
    while head < tail do
      val u = queue(head)
      head += 1
      val skipMembers = filtered && u < f && !writtenArrays.contains(u)
      var e = succOff(u)
      val end = succOff(u + 1)
      while e < end do
        val s = succDst(e)
        work += 1
        if !visited(s) && !(s < f && skip.contains(s)) &&
          !(skipMembers && orderingOnly.contains((u.toLong << 32) | s.toLong))
        then
          visited(s) = true
          queue(tail) = s
          tail += 1
          if s < f then found += s
        e += 1
    Reach((found --= seeds).toImmutable, work)

  /**
   * #891: the transpose of the edge array — for each node, the nodes it reads from — as one CSR
   * pair (`predOff` of length `nodeCount + 1`, `predDst`), built by a counting pass and a prefix
   * sum. Derived from the graph's value on first use; the graph stays immutable.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private lazy val predecessors: (IArray[Int], IArray[Int]) =
    val n = nodeCount
    val off = new Array[Int](n + 1)
    var e = 0
    while e < succDst.length do
      off(succDst(e) + 1) += 1
      e += 1
    var k = 0
    while k < n do
      off(k + 1) += off(k)
      k += 1
    val dst = new Array[Int](succDst.length)
    val fill = java.util.Arrays.copyOf(off, n)
    var u = 0
    while u < n do
      var i = succOff(u)
      val end = succOff(u + 1)
      while i < end do
        val v = succDst(i)
        dst(fill(v)) = u
        fill(v) += 1
        i += 1
      u += 1
    (IArray.unsafeFromArray(off), IArray.unsafeFromArray(dst))

  /**
   * #891: every formula `seeds` (formula ids) read, directly or transitively, the seeds excluded
   * unless a cycle leads back to them — the upstream mirror of [[reach]]. A formula of `stop` is
   * listed when reached but its own precedents are never walked, a seed's included (a data table's
   * substituted input). Virtual nodes are walked through: a range node reads the segments and
   * formulas that make it up, so a formula reached through a range is every formula inside the
   * range.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  def precedentClosure(seeds: BitSet, stop: BitSet): Reach =
    val (predOff, predDst) = predecessors
    val n = nodeCount
    val f = formulaCount
    val visited = new Array[Boolean](n)
    val queue = new Array[Int](n)
    var head = 0
    var tail = 0
    seeds.foreach { s =>
      if s >= 0 && s < f && !visited(s) then
        visited(s) = true
        queue(tail) = s
        tail += 1
    }
    val found = mutable.BitSet.empty
    var work = 0L
    while head < tail do
      val u = queue(head)
      head += 1
      if !(u < f && stop.contains(u)) then
        var e = predOff(u)
        val end = predOff(u + 1)
        while e < end do
          val p = predDst(e)
          work += 1
          if !visited(p) then
            visited(p) = true
            queue(tail) = p
            tail += 1
            if p < f then found += p
          else if p < f && seeds.contains(p) then found += p
          e += 1
      // a formula that reads itself is its own precedent
      if u < f && readsItself(u) then found += u
    Reach(found.toImmutable, work)

  /**
   * The canonical evaluation order of every formula outside `removed`: Kahn's algorithm with a
   * min-heap on formula id, i.e. the lexicographically smallest topological order in grid order
   * (design §3.4).
   *
   * In-degrees count only edges from nodes that remain (a removed formula never holds a segment or
   * range node above zero). A segment or range node is expanded the moment its in-degree reaches
   * zero, never queued, so a formula becomes ready exactly when all its formula ancestors have been
   * emitted. `nodeOrder` lists every node processed, virtual ones included, in a topological order
   * ([[waveDepths]] walks it).
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  def kahn(removed: BitSet): KahnResult =
    val n = nodeCount
    val f = formulaCount
    def gone(v: Int): Boolean = v < f && removed.contains(v)
    val indeg = new Array[Int](n)
    var work = 0L
    var u = 0
    while u < n do
      if !gone(u) then
        var e = succOff(u)
        val end = succOff(u + 1)
        while e < end do
          indeg(succDst(e)) += 1
          work += 1
          e += 1
      u += 1
    val heap = new IntMinHeap(f)
    val virtual = new Array[Int](math.max(1, n - f))
    var vsp = 0
    val formulaOrder = new IntBuf(math.max(16, f))
    val nodeOrder = new IntBuf(math.max(16, n))

    def release(v: Int): Unit =
      if v < f then heap.push(v)
      else
        virtual(vsp) = v
        vsp += 1

    def visit(v: Int): Unit =
      var e = succOff(v)
      val end = succOff(v + 1)
      while e < end do
        val s = succDst(e)
        work += 1
        if !gone(s) then
          indeg(s) -= 1
          if indeg(s) == 0 then release(s)
        e += 1

    def drainVirtual(): Unit =
      while vsp > 0 do
        vsp -= 1
        val v = virtual(vsp)
        nodeOrder += v
        visit(v)

    u = 0
    while u < n do
      if indeg(u) == 0 && !gone(u) then release(u)
      u += 1
    drainVirtual()
    while heap.nonEmpty do
      val next = heap.pop()
      formulaOrder += next
      nodeOrder += next
      visit(next)
      drainVirtual()

    val order = formulaOrder.toArray
    val expected = f - removed.count(_ < f)
    val remaining =
      if order.length == expected then BitSet.empty
      else
        val emitted = mutable.BitSet.empty
        order.foreach(emitted += _)
        BitSet.fromSpecific((0 until f).iterator.filter(v => !removed.contains(v) && !emitted(v)))
    KahnResult(
      IArray.unsafeFromArray(order),
      IArray.unsafeFromArray(nodeOrder.toArray),
      remaining,
      work
    )

  /**
   * Longest-path depth of every formula of `members` over the formula reachability relation
   * restricted to `members`: 0 with no member ancestor, else one more than the deepest member
   * ancestor. A virtual node passes on the largest depth reaching it, and nothing when no member
   * reaches it, so a formula reading only constant ranges stays at depth 0. Formulas outside
   * `members` get -1. `kahn` must be this graph's [[kahn]] result for a removal set disjoint from
   * `members`.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  def waveDepths(kahn: KahnResult, members: BitSet): IArray[Int] =
    val n = nodeCount
    val f = formulaCount
    val NoDepth = Int.MinValue
    val value = Array.fill(n)(NoDepth)
    val depth = Array.fill(f)(-1)
    val order = kahn.nodeOrder
    var i = 0
    while i < order.length do
      val v = order(i)
      val out =
        if v < f then
          if members.contains(v) then
            val d = math.max(0, value(v))
            depth(v) = d
            d + 1
          else NoDepth
        else value(v)
      if out != NoDepth then
        var e = succOff(v)
        val end = succOff(v + 1)
        while e < end do
          val s = succDst(e)
          if value(s) < out then value(s) = out
          e += 1
      i += 1
    IArray.unsafeFromArray(depth)

  /**
   * The SCC condensation restricted to formulas, in the key-minimum dependency-first order of
   * `DependencyGraph.qualifiedSccOrder`: every component after the components it reads, ties broken
   * by the smallest member id (grid order). Each entry is a component's formula ids ascending and
   * whether it is cyclic. Components made only of virtual nodes are expanded in passing, as in
   * [[kahn]].
   */
  def condensation: Vector[(IArray[Int], Boolean)] =
    SccKernel.condensation(nodeCount, formulaCount, succOff, succDst, components)

  /**
   * Member-to-member reads inside a set of formulas: for each member, the members it reads, found
   * by walking from every member through virtual nodes up to the next formula. Self-reads are left
   * out (they are back edges by definition in `withinComponentOrder`).
   *
   * When every member lies in one strongly connected component (the Gauss-Seidel caller), a virtual
   * path between two members stays inside that component, so the walk never leaves it: the range
   * nodes of a cyclic block are not expanded into their many readers outside the block.
   */
  @SuppressWarnings(Array("org.wartremover.warts.While"))
  def memberPrecedents(members: BitSet): Map[Int, Set[Int]] =
    val f = formulaCount
    val compOf = components.compOf
    val memberComps = members.iterator.map(compOf(_)).distinct.take(2).toVector
    val within: Int => Boolean = memberComps match
      case Vector(only) => v => compOf(v) == only
      case _ => _ => true
    val acc = mutable.HashMap.empty[Int, Set[Int]]
    members.foreach { u =>
      val seen = mutable.HashSet.empty[Int]
      val pending = mutable.ArrayDeque.empty[Int]
      def enqueue(v: Int): Unit = if within(v) then pending.append(v)
      foreachSucc(u)(enqueue)
      while pending.nonEmpty do
        val s = pending.removeHead()
        if seen.add(s) then
          if s < f then
            if s != u && members.contains(s) then acc.update(s, acc.getOrElse(s, Set.empty) + u)
          else foreachSucc(s)(enqueue)
    }
    acc.toMap

  /**
   * #891: [[DependencyGraph.withinComponentOrder]] over formula ids, with the reads among `members`
   * taken from this graph exactly as [[memberPrecedents]] takes them (walking only `members`'
   * component when they share one). Formula ids are in grid order, so the members ascending are the
   * kernel's local ids; one stamp set replaces a visited set per member. Returns formula ids.
   */
  def withinComponentOrder(members: BitSet): Array[Int] = sweepOrder(members)._1

  /**
   * [[withinComponentOrder]] with the scratch its walk allocated, for the pins that hold that
   * scratch to the size of the component (a book of many small cycles orders each one, so scratch
   * sized to the graph makes the pass quadratic). Test-only.
   */
  private[formula] def withinComponentOrderMeasured(members: BitSet): (Array[Int], SweepScratch) =
    sweepOrder(members)

  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def sweepOrder(members: BitSet): (Array[Int], SweepScratch) =
    val ids = members.toArray
    val n = ids.length
    var i = 0
    val compOf = components.compOf
    val memberComps = members.iterator.map(compOf(_)).distinct.take(2).toVector
    val only = memberComps match
      case Vector(c) => c
      case _ => -1
    // scratch sized to the component: a book of many small cycles orders each for its own cost
    val seen = new StampSet(n)
    val pending = new IntBuf(16)
    val src = new IntBuf(math.max(16, n))
    val dst = new IntBuf(math.max(16, n))
    i = 0
    while i < n do
      val u = ids(i)
      pending.clear()
      foreachSucc(u)(v => if only < 0 || compOf(v) == only then pending += v)
      var head = 0
      while head < pending.length do
        val s = pending(head)
        head += 1
        if seen.mark(s, u) then
          if s < formulaCount then
            // `ids` ascends, so a member's position in it is its local id
            val reader = if s == u then -1 else java.util.Arrays.binarySearch(ids, s)
            if reader >= 0 then
              src += i
              dst += reader
          else foreachSucc(s)(v => if only < 0 || compOf(v) == only then pending += v)
      i += 1
    val order = DependencyGraph.cutKahn(n, src, dst)
    val scratch = SweepScratch(
      members = n,
      edges = src.length,
      cells = seen.allocated + pending.capacity + src.capacity + dst.capacity
    )
    (Array.tabulate(n)(k => ids(order(k))), scratch)

private[formula] object CompactGraph:

  /** #949: a sorted, distinct set of packed longs, unboxed, answered by binary search. */
  final class SortedLongs private (values: Array[Long]):
    def nonEmpty: Boolean = values.length > 0
    def size: Int = values.length
    def contains(x: Long): Boolean = java.util.Arrays.binarySearch(values, x) >= 0

    /** The values not in `other`. */
    def without(other: SortedLongs): SortedLongs =
      if !other.nonEmpty then this else new SortedLongs(values.filterNot(other.contains))

  object SortedLongs:
    val empty: SortedLongs = new SortedLongs(Array.emptyLongArray)

    /** `values` sorted and deduplicated (the array is sorted in place). */
    @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
    def of(values: Array[Long]): SortedLongs =
      java.util.Arrays.sort(values)
      var n = 0
      var k = 0
      while k < values.length do
        if n == 0 || values(n - 1) != values(k) then
          values(n) = values(k)
          n += 1
        k += 1
      new SortedLongs(java.util.Arrays.copyOf(values, n))

  /**
   * #949, #737: a balanced interval tree over one sheet's arrays, in first-row order. The midpoint
   * of each slice stores its subtree's last row. One tall spill cannot keep unrelated subtrees in
   * the search for a member of a later spill.
   */
  final class MemberArrays private (
    ranges: Array[CellRange],
    anchors: Array[Int],
    lastRow: Array[Int]
  ):
    /**
     * Visit arrays touching the row band in reverse start order. Return nodes examined for tests.
     */
    def foreachTouching(row0: Int, row1: Int)(f: (CellRange, Int) => Unit): Int =
      def visit(lo: Int, hi: Int): Int =
        if lo >= hi then 0
        else
          val mid = (lo + hi) >>> 1
          if lastRow(mid) < row0 || ranges(lo).start.row.index0 > row1 then 1
          else
            val range = ranges(mid)
            val right =
              if range.start.row.index0 > row1 then 0
              else
                val work = visit(mid + 1, hi)
                if range.end.row.index0 >= row0 then f(range, anchors(mid))
                work
            1 + right + visit(lo, mid)
      visit(0, ranges.length)

  object MemberArrays:
    def apply(arrays: Vector[(CellRange, Int)]): MemberArrays =
      val sorted = arrays.sortBy(_._1.start.row.index0)
      val ranges = sorted.map(_._1).toArray
      val lastRow = new Array[Int](ranges.length)
      def build(lo: Int, hi: Int): Int =
        if lo >= hi then -1
        else
          val mid = (lo + hi) >>> 1
          val below = math.max(build(lo, mid), build(mid + 1, hi))
          lastRow(mid) = math.max(ranges(mid).end.row.index0, below)
          lastRow(mid)
      val _ = build(0, ranges.length)
      new MemberArrays(ranges, sorted.map(_._2).toArray, lastRow)

  /** Tarjan's result: component per node, whether each is cyclic, and the cyclic formulas. */
  final case class Components(
    compOf: IArray[Int],
    count: Int,
    compCyclic: IArray[Int],
    cyclic: BitSet,
    work: Long
  )

  /**
   * What one [[CompactGraph.withinComponentOrder]] call worked with: the members it ordered, the
   * distinct member-to-member reads it found, and the array cells its walk allocated (the visited
   * set with every table it outgrew, the walk queue and the two edge lists). The kernel that orders
   * them afterwards sees only `members` and `edges`, never the graph.
   */
  final case class SweepScratch(members: Int, edges: Int, cells: Long)

  /** Formulas reached by [[CompactGraph.reach]] and the edges it walked. */
  final case class Reach(formulas: BitSet, work: Long)

  /**
   * [[CompactGraph.kahn]]'s result: the formula order, every processed node in order, the formulas
   * it could not order (empty unless a cycle was left in), and the edges it walked.
   */
  final case class KahnResult(
    formulaOrder: IArray[Int],
    nodeOrder: IArray[Int],
    remaining: BitSet,
    work: Long
  )

  /** Ranges wider than this many columns are indexed per sheet, filtered by column at stab time. */
  val Wide: Int = 64

  private def columnKey(sheet: Int, col: Int): Long =
    (sheet.toLong << 32) | (col.toLong & 0xffffffffL)

  /**
   * #905: When the book has just one table, no earlier table can rewrite its axis before
   * substitution. Use only integer literals, never a formula cache. Repeated records for the same
   * table are common. Bound both the scan of a declared axis and the number of strips per lookup.
   * For any uncertain case the caller keeps the whole lookup range.
   */
  private def literalSelectors(wb: Workbook): Map[QualifiedRef, Vector[Int]] =
    // A cached array child can feed a lookup from another sheet. Only the anchor updates.
    // An opaque XLSB formula also keeps its cache. Its #NAME? placeholder parses but
    // cannot reveal a read of the input or the lookup itself. Either rules out narrowing.
    val records = wb.sheets.iterator
      .flatMap { sheet =>
        sheet.cells.iterator.map(_.value).collect {
          case CellValue.Formula(_, _, table: FormulaKind.DataTable) => Some(sheet.name -> table)
          case CellValue.Formula(_, _, _: FormulaKind.OpaqueBinary) => None
          case CellValue.Formula(_, _, arr: FormulaKind.ArrayFormula) if arr.ref.cellCount > 1L =>
            None
        }
      }
      .distinct
      .take(2)
      .toList
    val selector = records match
      case Some((name, table)) :: Nil if !table.dt2D && !table.del1 && !table.del2 =>
        val range = table.ref
        val row = range.start.row.index0
        val col = range.start.col.index0
        // Each output is a source in the seeder. A second source can see the first one's
        // unmodified cache because sources are excluded from the reevaluation cone.
        val outputs = if table.dtr then range.height else range.width
        val length = if table.dtr then range.width else range.height
        for
          sheet <- wb(name).toOption
          input <- table.r1
          if outputs == 1 && row > 0 && col > 0 && length <= 4096
          indices = Vector.tabulate(length) { i =>
            val axis =
              if table.dtr then ARef.from0(col + i, row - 1)
              else ARef.from0(col - 1, row + i)
            sheet.cells.valueAt(axis) match
              case CellValue.Number(n) if n.isValidInt => Some(n.toInt)
              case _ => None
          }
          if indices.forall(_.isDefined)
          choices = indices.flatten.distinct
          if choices.size <= 32
        yield QualifiedRef(sheet.name, input) -> choices
      case _ => None
    selector.toList.toMap

  /**
   * Build the graph of `wb`. Each formula is parsed once (timed as [[RecalcCounters.Phase.Parse]])
   * and its reads extracted with the legacy extractor in range-recording mode, with the precise
   * VLOOKUP/HLOOKUP strips of the ordering graph; each defined-name body is parsed once per build.
   * The parses are kept as [[parses]] for the pass's evaluation (#790). `counters` also receives
   * the node and edge counts.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  def build(
    wb: Workbook,
    counters: RecalcCounters = RecalcCounters.disabled,
    whatIfSafe: Boolean = false
  ): CompactGraph =
    val (nodes, texts) = NodeTable.build(wb)

    // Finish parsing before deriving edges. A selected strip can read an unparseable
    // formula through other cells, including cells encountered later in node order.
    // Its cached value cannot be trusted after substituting the table input.
    val f = nodes.formulaCount
    val parsed = new Array[Option[TExpr[?]]](f)
    var parseAt = 0
    while parseAt < f do
      counters.increment(RecalcCounters.Counter.FormulaParses)
      parsed(parseAt) =
        counters.time(RecalcCounters.Phase.Parse)(FormulaParser.parse(texts(parseAt))).toOption
      parseAt += 1

    val parses = FormulaParses.of(nodes, texts, IArray.unsafeFromArray(parsed))

    // Keep one graph for all substitutions. A selector with no proven finite set of choices
    // still reads the whole range. Ordinary recalculation reads the current strip only.
    var narrowed = false
    // A second table elsewhere can observe the selector without substituting it.
    lazy val choices =
      val candidates =
        if nodes.whatIfInputs.size == 1 && parsed.forall(_.nonEmpty) then literalSelectors(wb)
        else Map.empty[QualifiedRef, Vector[Int]]
      // A parsed cell may read a name whose body hides a dependency on the substituted input.
      // Only inspect name graphs when an otherwise safe lookup could use a saved value.
      if candidates.nonEmpty && DependencyGraph.unresolvedReaders(wb, parses).nonEmpty then
        Map.empty[QualifiedRef, Vector[Int]]
      else candidates
    val whatIfSelector: Option[QualifiedRef => LookupSelector] =
      if nodes.whatIfInputs.isEmpty then None
      else
        Some { q =>
          if !nodes.whatIfInputs.contains(q) then LookupSelector.Current
          else if whatIfSafe then
            choices
              .get(q)
              .fold[LookupSelector](LookupSelector.Unknown)(LookupSelector.Choices.apply)
          else
            narrowed = true
            LookupSelector.Current
        }
    // #949: an array's other cells are constants its anchor's evaluation writes, indexed by
    // row per sheet. Empty, and never consulted, in a book without such arrays.
    val arraysBySheet: Map[Int, CompactGraph.MemberArrays] =
      nodes.memberArrays
        .groupMap(_._1)((_, range, anchor) => (range, anchor))
        .map((s, arrays) => s -> CompactGraph.MemberArrays(arrays))
    def isArrayMember(q: QualifiedRef): Boolean =
      arraysBySheet.get(nodes.sheetOf(q.sheet)).exists { arrays =>
        val row = q.ref.row.index0
        val col = q.ref.col.index0
        var member = false
        arrays.foreachTouching(row, row) { (array, anchor) =>
          if array.contains(q.ref) && (nodes.row(anchor) != row || nodes.col(anchor) != col) then
            member = true
        }
        member
      }
    // An array member holds the preceding generation's value until its anchor runs.
    val foldGuard: Option[QualifiedRef => LookupSelector] =
      if arraysBySheet.isEmpty then whatIfSelector
      else
        Some(q =>
          if isArrayMember(q) then LookupSelector.Unknown
          else whatIfSelector.fold[LookupSelector](LookupSelector.Current)(_(q))
        )

    // ---- 1. reads of every formula -----------------------------------------------------------
    val canonicalSheet = DependencyGraph.sheetCanonicaliser(wb)
    val nameRanges = DependencyGraph.NameRanges.empty
    val offsets = Some(OffsetWindows(wb))
    val nameBodies = mutable.HashMap.empty[String, Option[TExpr[?]]]
    val parseName: String => Option[TExpr[?]] =
      text => nameBodies.getOrElseUpdate(text, FormulaParser.parseDefinition(text).toOption)
    val rangeIds = mutable.HashMap.empty[(Int, Long, Long), Int]
    val rSheet, rRow0, rCol0, rRow1, rCol1 = new IntBuf()
    val pointSrc, pointDst = new IntBuf()
    val orderSrc, orderDst = new IntBuf()
    // range reads that miss the anchor: (anchor, range id), once per distinct range
    val rangeOrderAnchor, rangeOrderRange = new IntBuf()
    val rangesOrdered = mutable.BitSet.empty
    val readerRange, readerDst = new IntBuf()
    val constKeys = new LongBuf()
    val constReaders = new IntBuf()
    val selfReads = mutable.BitSet.empty
    val scratch = new IntBuf()

    def intern(sheet: Int, range: CellRange): Int =
      val r0 = range.start.row.index0
      val c0 = range.start.col.index0
      val r1 = range.end.row.index0
      val c1 = range.end.col.index0
      rangeIds.getOrElseUpdate(
        (
          sheet,
          (r0.toLong << 32) | (c0.toLong & 0xffffffffL),
          (r1.toLong << 32) | (c1.toLong & 0xffffffffL)
        ), {
          rSheet += sheet
          rRow0 += r0
          rCol0 += c0
          rRow1 += r1
          rCol1 += c1
          rSheet.length - 1
        }
      )

    // #949: a read of an array's other cell that misses the anchor orders after the anchor,
    // so an edit upstream of the anchor reaches it: a point read by an edge from the anchor, a range
    // read by one edge from the anchor to the range's node (once per distinct range, `rangeId`)
    var i = 0
    // the read covers a cell of the array that is a constant: a formula of its own in the array's
    // range is a node with its own edges, as a point read finds (`j < 0` below)
    def readsConstant(s: Int, array: CellRange, range: CellRange): Boolean =
      val r0 = math.max(array.start.row.index0, range.start.row.index0)
      val r1 = math.min(array.end.row.index0, range.end.row.index0)
      val c0 = math.max(array.start.col.index0, range.start.col.index0)
      val c1 = math.min(array.end.col.index0, range.end.col.index0)
      var found = false
      var r = r0
      while !found && r <= r1 do
        var c = c0
        while !found && c <= c1 do
          found = nodes.indexOf(s, r, c) < 0
          c += 1
        r += 1
      found
    def readArrayAnchors(s: Int, range: CellRange, rangeId: Int): Unit =
      if rangeId < 0 || !rangesOrdered.contains(rangeId) then
        if rangeId >= 0 then rangesOrdered += rangeId
        arraysBySheet
          .get(s)
          .foreach(_.foreachTouching(range.start.row.index0, range.end.row.index0) {
            (array, anchor) =>
              if array.intersects(range) &&
                !range.contains(ARef.from0(nodes.col(anchor), nodes.row(anchor))) &&
                (rangeId < 0 || readsConstant(s, array, range))
              then
                if rangeId >= 0 then
                  rangeOrderAnchor += anchor
                  rangeOrderRange += rangeId
                // a point read of its own other cell: Excel reports the array circular
                else if anchor == i then selfReads += i
                else
                  orderSrc += anchor
                  orderDst += i
          })

    val record: (SheetName, CellRange) => Set[QualifiedRef] = (target, range) =>
      val s = nodes.sheetOf(target)
      // a range on a sheet the workbook lacks holds no cell, so it orders nothing
      if s >= 0 then
        val id = intern(s, range)
        scratch += id
        if arraysBySheet.nonEmpty then readArrayAnchors(s, range, id)
      Set.empty

    while i < f do
      val sheetName = nodes.sheetNames(nodes.sheet(i))
      scratch.clear()
      parsed(i) match
        case Some(expr) =>
          val points = DependencyGraph.extractQualifiedDependencies(
            expr,
            sheetName,
            record,
            Some(wb),
            preciseLookups = true,
            whatIfSelector = foldGuard,
            canonicalSheet = canonicalSheet,
            nameRanges = nameRanges,
            parseName = parseName,
            reader = Some(ARef.from0(nodes.col(i), nodes.row(i))),
            offsets = offsets
          )
          val reader = i
          points.foreach { p =>
            val s = nodes.sheetOf(p.sheet)
            if s >= 0 then
              val row = p.ref.row.index0
              val col = p.ref.col.index0
              val j = nodes.indexOf(s, row, col)
              if j == reader then selfReads += reader
              else if j >= 0 then
                pointSrc += j
                pointDst += reader
              else
                // a parsed reference always lies on Excel's grid, so its key exists
                val key = NodeTable.cellKey(s, row, col)
                if key >= 0L then
                  constKeys += key
                  constReaders += reader
                if arraysBySheet.nonEmpty then readArrayAnchors(s, CellRange(p.ref, p.ref), -1)
          }
          scratch.sortDistinct()
          var k = 0
          while k < scratch.length do
            readerRange += scratch(k)
            readerDst += reader
            k += 1
        case None => () // an unparseable formula reads nothing (as in the legacy graph)
      i += 1

    val r = rSheet.length

    // ---- 2. formula columns: rows ascending, ids alongside -----------------------------------
    // ids are in (sheet, row, col) order, so appending by id keeps each column's rows ascending
    val colRows = mutable.LongMap.empty[IntBuf]
    val colIds = mutable.LongMap.empty[IntBuf]
    i = 0
    while i < f do
      val key = columnKey(nodes.sheet(i), nodes.col(i))
      colRows.getOrElseUpdate(key, new IntBuf(4)) += nodes.row(i)
      colIds.getOrElseUpdate(key, new IntBuf(4)) += i
      i += 1
    val rowsOf: LongMap[Array[Int]] = LongMap.from(colRows.iterator.map((k, b) => k -> b.toArray))
    val idsOf: LongMap[Array[Int]] = LongMap.from(colIds.iterator.map((k, b) => k -> b.toArray))
    // per sheet, its formula columns ascending
    val sheetCols: Map[Int, Array[Int]] =
      rowsOf.keysIterator.toVector
        .groupMap(k => (k >>> 32).toInt)(k => (k & 0xffffffffL).toInt)
        .view
        .mapValues(_.sorted.toArray)
        .toMap

    // ---- 3. each range's spans over formula columns -----------------------------------------
    val spanRange, spanStart, spanEnd = new IntBuf()
    val spanColumn = new LongBuf()
    val covered = mutable.LongMap.empty[Boolean]
    var ri = 0
    while ri < r do
      val s = rSheet(ri)
      val cols = sheetCols.getOrElse(s, Array.emptyIntArray)
      var ci = lowerBound(cols, rCol0(ri))
      while ci < cols.length && cols(ci) <= rCol1(ri) do
        val key = columnKey(s, cols(ci))
        val rows = rowsOf.getOrElse(key, Array.emptyIntArray)
        val a = lowerBound(rows, rRow0(ri))
        val b = lowerBound(rows, rRow1(ri) + 1) - 1
        if a <= b then
          spanRange += ri
          spanColumn += key
          spanStart += a
          spanEnd += b
          covered.update(key, true)
        ci += 1
      ri += 1

    // ---- 4. segment ids: internal nodes 1..m-1 of each covered column with m >= 2 ------------
    val coveredKeys = covered.keysIterator.toArray
    java.util.Arrays.sort(coveredKeys)
    val segBase = mutable.LongMap.empty[Int]
    var s = 0
    coveredKeys.foreach { key =>
      val m = rowsOf.getOrElse(key, Array.emptyIntArray).length
      segBase.update(key, s)
      if m >= 2 then s += m - 1
    }
    val segments = s
    def segNode(key: Long, k: Int): Int = f + segBase.getOrElse(key, 0) + (k - 1)
    def rangeNode(ri: Int): Int = f + segments + ri

    // ---- 5. edges ----------------------------------------------------------------------------
    val src = new IntBuf(math.max(16, pointSrc.length + readerDst.length + 2 * f))
    val dst = new IntBuf(math.max(16, pointSrc.length + readerDst.length + 2 * f))
    def edge(u: Int, v: Int): Unit =
      src += u
      dst += v
    i = 0
    while i < pointSrc.length do
      edge(pointSrc(i), pointDst(i))
      i += 1
    // #949: ordering edges join the CSR; the pairs no real read also makes are ordering-only
    val orderingOnly =
      if orderSrc.length == 0 && rangeOrderAnchor.length == 0 then SortedLongs.empty
      else
        // an anchor that reads a range over its own cells closes a cycle through the range node,
        // as Excel reports such an array circular
        val pairs = new LongBuf()
        i = 0
        while i < rangeOrderAnchor.length do
          val anchor = rangeOrderAnchor(i)
          val node = rangeNode(rangeOrderRange(i))
          edge(anchor, node)
          pairs += (anchor.toLong << 32) | node.toLong
          i += 1
        i = 0
        while i < orderSrc.length do
          edge(orderSrc(i), orderDst(i))
          pairs += (orderSrc(i).toLong << 32) | orderDst(i).toLong
          i += 1
        val real = new LongBuf()
        i = 0
        while i < pointSrc.length do
          real += (pointSrc(i).toLong << 32) | pointDst(i).toLong
          i += 1
        SortedLongs.of(pairs.toArray).without(SortedLongs.of(real.toArray))
    coveredKeys.foreach { key =>
      val ids = idsOf.getOrElse(key, Array.emptyIntArray)
      val m = ids.length
      if m >= 2 then
        var leaf = 0
        while leaf < m do
          edge(ids(leaf), segNode(key, (m + leaf) / 2))
          leaf += 1
        var k = 2
        while k < m do
          edge(segNode(key, k), segNode(key, k / 2))
          k += 1
    }
    i = 0
    while i < spanRange.length do
      val key = spanColumn(i)
      val ids = idsOf.getOrElse(key, Array.emptyIntArray)
      val m = ids.length
      val target = rangeNode(spanRange(i))
      // bottom-up canonical decomposition of leaves [spanStart, spanEnd]
      var lo = spanStart(i) + m
      var hi = spanEnd(i) + m + 1
      while lo < hi do
        if (lo & 1) == 1 then
          edge(if lo >= m then ids(lo - m) else segNode(key, lo), target)
          lo += 1
        if (hi & 1) == 1 then
          hi -= 1
          edge(if hi >= m then ids(hi - m) else segNode(key, hi), target)
        lo >>>= 1
        hi >>>= 1
      i += 1
    i = 0
    while i < readerDst.length do
      edge(rangeNode(readerRange(i)), readerDst(i))
      i += 1

    // ---- 6. CSR ------------------------------------------------------------------------------
    val n = f + segments + r
    val off = new Array[Int](n + 1)
    i = 0
    while i < src.length do
      off(src(i) + 1) += 1
      i += 1
    i = 0
    while i < n do
      off(i + 1) += off(i)
      i += 1
    val succ = new Array[Int](src.length)
    val cursor = java.util.Arrays.copyOf(off, n)
    i = 0
    while i < src.length do
      val u = src(i)
      succ(cursor(u)) = dst(i)
      cursor(u) += 1
      i += 1

    // ---- 7. interval indexes over range nodes (constant cells → covering ranges) -------------
    val narrow = mutable.LongMap.empty[(IntBuf, IntBuf, IntBuf)]
    val wide = mutable.HashMap.empty[Int, (IntBuf, IntBuf, IntBuf)]
    ri = 0
    while ri < r do
      val width = rCol1(ri) - rCol0(ri) + 1
      if width <= Wide then
        var c = rCol0(ri)
        while c <= rCol1(ri) do
          val (a, b, d) = narrow.getOrElseUpdate(
            columnKey(rSheet(ri), c),
            (new IntBuf(4), new IntBuf(4), new IntBuf(4))
          )
          a += rRow0(ri)
          b += rRow1(ri)
          d += ri
          c += 1
      else
        val (a, b, d) =
          wide.getOrElseUpdate(rSheet(ri), (new IntBuf(4), new IntBuf(4), new IntBuf(4)))
        a += rRow0(ri)
        b += rRow1(ri)
        d += ri
      ri += 1
    def index(t: (IntBuf, IntBuf, IntBuf)): IntervalIndex =
      IntervalIndex.build(t._1.toArray, t._2.toArray, t._3.toArray)

    if counters.enabled then
      counters.add(RecalcCounters.Counter.GraphNodes, f.toLong)
      counters.add(RecalcCounters.Counter.GraphEdges, succ.length.toLong)
      counters.add(RecalcCounters.Counter.VirtualNodes, segments.toLong)
      counters.add(RecalcCounters.Counter.RangeNodes, r.toLong)

    new CompactGraph(
      nodes,
      segments,
      IArray.unsafeFromArray(rSheet.toArray),
      IArray.unsafeFromArray(rRow0.toArray),
      IArray.unsafeFromArray(rCol0.toArray),
      IArray.unsafeFromArray(rRow1.toArray),
      IArray.unsafeFromArray(rCol1.toArray),
      IArray.unsafeFromArray(off),
      IArray.unsafeFromArray(succ),
      selfReads.toImmutable,
      LongMap.from(narrow.iterator.map((k, t) => k -> index(t))),
      wide.iterator.map((k, t) => k -> index(t)).toMap,
      IArray.unsafeFromArray(constKeys.toArray),
      IArray.unsafeFromArray(constReaders.toArray),
      parses,
      orderingOnly,
      narrowed
    )

  /** First index of `sorted` whose element is at least `x`. */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def lowerBound(sorted: Array[Int], x: Int): Int =
    var lo = 0
    var hi = sorted.length
    while lo < hi do
      val mid = (lo + hi) >>> 1
      if sorted(mid) < x then lo = mid + 1 else hi = mid
    lo
