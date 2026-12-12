package com.tjclp.xl.io.streaming

import java.io.ByteArrayInputStream
import java.nio.charset.StandardCharsets.UTF_8
import java.nio.file.{Files, Path}

import scala.util.Using

import cats.effect.{IO, Resource}
import munit.CatsEffectSuite

import com.tjclp.xl.addressing.{ARef, Anchor, CellRange}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.io.SaxStreamingReader
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.{CellMetadataIndex, SharedFormula}

class SharedFormulaIndexSpec extends CatsEffectSuite:
  private def directory =
    Resource.make(IO.blocking(Files.createTempDirectory("xl-master-spec-")))(dir =>
      IO.blocking { Files.delete(dir) }
    )

  private def files(dir: Path): Long = Using.resource(Files.list(dir))(_.count())

  test("the budget covers active groups and text, preserving anchored ranges and Unicode") {
    directory.use { dir =>
      IO.blocking {
        Using.resource(new SharedFormulaIndex(Some(dir), maxGroups = 1, maxCharacters = 8)) {
          index =>
            (1 to 1000).foreach { i =>
              val at = ARef.from0(0, i)
              index.advance(at)
              index.remember(i, at, "A1", CellRange(at, at))
            }
            val at = ref"A1002"
            index.advance(at)
            assertEquals(files(dir), 0L)
            val group = CellRange(at, ref"B1005", Anchor.Absolute, Anchor.AbsRow)
            val expression = "A1+\"雪😀\"" * 12000
            val id = 4294967295L
            index.remember(id, at, expression, group)
            assertEquals(files(dir), 1L)
            index.remember(id, at, "ignored", group)
            index.advance(group.end)
            assertEquals(index.get(id), Some(SharedFormula.Master(at, expression, Some(group))))
            index.advance(ref"C1005")
            assertEquals(index.get(id), None)
            index.remember(id, ref"C1005", "A2", ref"C1005:D1005")
            assertEquals(index.get(id).map(_.expression), Some("A2"))
        }
        assertEquals(files(dir), 0L)
      }
    }
  }

  test("read-ahead never exposes stale or unwritten bytes as the spill grows") {
    directory.use { dir =>
      IO.blocking {
        Using.resource(new SharedFormulaIndex(Some(dir), maxGroups = 0)) { index =>
          val origin = ref"A1"
          val range = ref"A1:A1000"
          def expression(i: Int) = s"A1+$i+" + "x" * (if i == 94 then 17000 else 67)
          (0 until 200).foreach { i =>
            index.remember(i, origin, expression(i), range)
            if i % 10 == 0 then assertEquals(index.get(i).map(_.expression), Some(expression(i)))
          }
          (0 until 200).foreach { i =>
            assertEquals(index.get(i).map(_.expression), Some(expression(i)))
          }
        }
        assertEquals(files(dir), 0L)
      }
    }
  }

  test("disk expiry matches eager eviction with colliding IDs, duplicates and out-of-order cells") {
    directory.use { dir =>
      IO.blocking {
        // The first six IDs collide in the multiplicative hash table.
        val ids = Vector(0L, 10946L, 28657L, 39603L, 57314L, 85971L, 4294967295L, 11L, 12L)
        val random = new scala.util.Random(370L)
        Using.resource(new SharedFormulaIndex(Some(dir), maxGroups = 0)) { index =>
          (1 to 1000).foldLeft(Map.empty[Long, SharedFormula.Master]) { (previous, i) =>
            val id = ids(random.nextInt(ids.size))
            val row = random.nextInt(90)
            val at = ARef.from0(0, row)
            val active = previous.filter { (_, master) =>
              master.range.exists(_.end.row.index0 >= row)
            }
            val range = CellRange(at, ARef.from0(0, row + random.nextInt(50)))
            val expr = s"B$i+1"
            index.advance(at)
            index.remember(id, at, expr, range)
            val expected =
              if active.contains(id) then active
              else active.updated(id, SharedFormula.Master(at, expr, Some(range)))
            ids.foreach(key =>
              assertEquals(index.get(key), expected.get(key), s"step $i, key $key")
            )
            expected
          }
        }
        assertEquals(files(dir), 0L)
      }
    }
  }

  test(
    "row and single-cell readers use spilled masters and release them after errors and early stops"
  ) {
    directory.use { dir =>
      val masters = (1 to 1100).iterator.map { i =>
        s"""<row r="$i"><c r="A$i"><f t="shared" si="$i" ref="A$i:A1200">A$i+$i</f></c></row>"""
      }.mkString
      val target = """<row r="1200"><c r="A1200"><f t="shared" si="1100"/><v>3</v></c></row>"""
      def input(tail: String) =
        new ByteArrayInputStream(s"<worksheet><sheetData>$masters$target$tail".getBytes(UTF_8))
      val end = "</sheetData></worksheet>"
      val lookup = StringLookup.loaded(None)
      def rows(tail: String) = SaxStreamingReader.parseWorksheetWithRuby[IO](
        input(tail),
        lookup,
        Some((1200, 1200)),
        None,
        CellMetadataIndex.empty,
        identity,
        Some(dir)
      )
      val expected = CellValue.Formula("A1200+1100", Some(CellValue.Number(3)))
      for
        parsed <- rows(end).compile.toList
        _ <- IO.blocking {
          assertEquals(parsed.flatMap(_.cells.get(0)), List(expected))
          assertEquals(files(dir), 0L)
          val cell = SaxSingleCellReader.extractIndexed(
            input(end),
            ref"A1200",
            lookup,
            CellMetadataIndex.empty,
            Some(dir)
          )
          assertEquals(cell.map(_.value), Some(expected))
          assertEquals(files(dir), 0L)
        }
        failed <- rows("<bad></worksheet>").compile.drain.attempt
        _ <- IO.blocking {
          assert(failed.isLeft)
          assertEquals(files(dir), 0L)
        }
        _ <- rows(target * 1000 + end).take(1).compile.drain
        _ <- IO.blocking(assertEquals(files(dir), 0L))
      yield ()
    }
  }
