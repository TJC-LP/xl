package com.tjclp.xl.cli.commands

import java.nio.file.Files

import scala.util.Using

import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.macros.ref
import munit.FunSuite

class MergeCacheIndexSpec extends FunSuite:
  test("a long reversed chain with a cycle crosses the spill boundary, then releases its file") {
    val dir = Files.createTempDirectory("xl-merge-index-")
    def count = Using.resource(Files.list(dir))(_.count())
    try
      Using.resource(new MergeCacheIndex(Some(dir))) { index =>
        val n = 25000
        val last = ARef.from0(0, n)
        index.add(2, CellRange(last, last), 5, ref"Z1", cached = true)
        index.add(2, CellRange(last, last), 2, ref"A1", cached = false)
        (n until 0 by -1).foreach { i =>
          val before = ARef.from0(0, i - 1)
          index.add(2, CellRange(before, before), 2, ARef.from0(0, i), cached = false)
        }
        // Readers of B:B must stay independent of the entire A-column chain.
        (1 to 1024).foreach { i =>
          index.add(2, ref"B1:B1048576", 4, ARef.from0(0, i), cached = true)
        }
        assertEquals(count, 1L)
        assertEquals(index.cachedReader(3, ref"A1"), None)
        assertEquals(index.cachedReader(2, ref"A1"), Some(5 -> ref"Z1"))
      }
      assertEquals(count, 0L)
    finally Files.delete(dir)
  }

  test("point queries cover entire columns, rows, edges and unrelated rectangles exactly") {
    val random = new scala.util.Random(1069)
    Using.resource(new MergeCacheIndex(None)) { index =>
      val ranges = Vector.tabulate(450) { _ =>
        val a = ARef.from0(random.nextInt(24), random.nextInt(256))
        val b = ARef.from0(random.nextInt(24), random.nextInt(256))
        CellRange(a, b)
      } ++ Vector(ref"XFD1:XFD1048576", ref"A1048576:XFD1048576", ref"AB1:AZ3")
      ranges.zipWithIndex.foreach { (range, i) =>
        index.add(i % 3, range, 9, ARef.from0(0, i), cached = true)
      }
      val queries = Vector.tabulate(500) { _ =>
        ARef.from0(random.nextInt(70), random.nextInt(320))
      } ++ Vector(ref"XFD1", ref"A1048576", ref"XFD1048576", ref"AB1", ref"AZ3")
      queries.foreach { at =>
        (0 to 3).foreach { sheet =>
          val hits = ranges.indices.filter(i => i % 3 == sheet && ranges(i).contains(at))
          index.cachedReader(sheet, at) match
            case None => assert(hits.isEmpty, at.toA1)
            case Some((target, cell)) =>
              assertEquals(target, 9)
              assert(hits.contains(cell.row.index0), at.toA1)
        }
      }
    }
  }

  test("a disconnected cycle terminates without contaminating another sheet's cache") {
    Using.resource(new MergeCacheIndex(None)) { index =>
      index.add(0, ref"A1:B2", 1, ref"C3", cached = false)
      index.add(1, ref"C3:D4", 0, ref"A1", cached = false)
      index.add(0, ref"C3:D4", 1, ref"F9", cached = true)
      assertEquals(index.cachedReader(0, ref"B1"), None)
      assertEquals(index.cachedReader(0, ref"C3"), Some(1 -> ref"F9"))
    }
  }
