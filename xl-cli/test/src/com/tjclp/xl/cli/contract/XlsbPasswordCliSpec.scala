package com.tjclp.xl.cli.contract

import java.nio.file.Files
import cats.effect.{IO, Resource}
import munit.CatsEffectSuite
import com.tjclp.xl.cli.{Cli, CliIO}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.io.OfficeCrypto
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.TestFixtures

class XlsbPasswordCliSpec extends CatsEffectSuite:
  private def file = Resource.make(IO.blocking(Files.createTempFile("xl-protected-", ".xlsb")))(p =>
    IO.blocking(Files.deleteIfExists(p)).void
  )
  private def run(vars: Map[String, String], args: String*) =
    CliIO.capturing("").flatMap { (io, output) =>
      Cli
        .run(args.toList, io.copy(environment = vars.get))
        .flatMap(e => output.map((out, err) => (e.code, out, err)))
    }

  test("read a protected XLSB through the row stream and rotate its password on a staged edit") {
    val src = TestFixtures.copyToTemp("poi-sample.xlsb")
    val original = "initial test key"
    val rotated = "replacement test key"
    file.use { protectedFile =>
      file.use { dest =>
        for
          encrypted <- OfficeCrypto.encryptPackage[IO](src, protectedFile, original.toCharArray)
          _ = assertEquals(encrypted, Right(()))
          read <- run(
            Map("XL_INPUT_PASSWORD" -> original),
            "-f",
            protectedFile.toString,
            "-s",
            "Sheet1",
            "--stream",
            "view",
            "B1",
            "--format",
            "csv"
          )
          _ = assertEquals(read._1, 0, read._3)
          _ = assertEquals(read._2.trim, "111")
          changed <- run(
            Map("XL_INPUT_PASSWORD" -> original, "XL_OUTPUT_PASSWORD" -> rotated),
            "-f",
            protectedFile.toString,
            "-s",
            "Sheet1",
            "-o",
            dest.toString,
            "put",
            "B1",
            "900"
          )
          _ = assertEquals(changed._1, 0, changed._3)
          newBook <- OfficeCrypto.readXlsb[IO](dest, rotated.toCharArray)
          wrong <- OfficeCrypto.readXlsb[IO](dest, original.toCharArray)
        yield
          assertEquals(newBook.map(_.sheets(0)(ref"B1").value), Right(CellValue.Number(900)))
          assert(wrong.isLeft)
          assert(!changed._2.contains(rotated) && !changed._3.contains(rotated))
      }
    }
  }

  test("wrong password preserves the in-place source and emits a classified failure") {
    val src = TestFixtures.copyToTemp("poi-sample.xlsb")
    file.use { p =>
      for
        _ <- OfficeCrypto.encryptPackage[IO](src, p, "correct".toCharArray)
        before <- IO.blocking(Files.readAllBytes(p).toVector)
        result <- run(
          Map("XL_INPUT_PASSWORD" -> "wrong"),
          "-f",
          p.toString,
          "-i",
          "-s",
          "Sheet1",
          "put",
          "B1",
          "900"
        )
        after <- IO.blocking(Files.readAllBytes(p).toVector)
      yield
        assertEquals(result._1, 3)
        assert(result._3.contains("IO_READ"), result._3)
        assertEquals(after, before)
    }
  }

  test("a missing input password identifies a protected workbook before publishing output") {
    val src = TestFixtures.copyToTemp("poi-sample.xlsb")
    file.use { encrypted =>
      file.use { dst =>
        val sentinel = Array[Byte](1, 3, 5)
        for
          status <- OfficeCrypto.encryptPackage[IO](src, encrypted, "test credential".toCharArray)
          _ = assertEquals(status, Right(()))
          _ <- IO.blocking(Files.write(dst, sentinel))
          result <- run(
            Map.empty,
            "-f",
            encrypted.toString,
            "-s",
            "Sheet1",
            "-o",
            dst.toString,
            "put",
            "B1",
            "900"
          )
          bytes <- IO.blocking(Files.readAllBytes(dst))
        yield
          assertEquals(result._1, 3)
          assert(result._3.contains("XL_INPUT_PASSWORD"), result._3)
          assertEquals(bytes.toVector, sentinel.toVector)
      }
    }
  }

  test("a read-only verb never encrypts its untouched staging file over the -o or -i target") {
    val src = TestFixtures.copyToTemp("poi-sample.xlsb")
    file.use { protectedFile =>
      file.use { existing =>
        for
          _ <- OfficeCrypto.encryptPackage[IO](src, protectedFile, "pw".toCharArray)
          _ <- IO.blocking(
            Files.copy(src, existing, java.nio.file.StandardCopyOption.REPLACE_EXISTING)
          )
          sourceBefore <- IO.blocking(Files.readAllBytes(protectedFile).toVector)
          targetBefore <- IO.blocking(Files.readAllBytes(existing).toVector)
          inPlace <- run(
            Map("XL_INPUT_PASSWORD" -> "pw"),
            "-f",
            protectedFile.toString,
            "-i",
            "sheets"
          )
          output <- run(
            Map("XL_OUTPUT_PASSWORD" -> "x"),
            "-f",
            src.toString,
            "-o",
            existing.toString,
            "sheets"
          )
          sourceAfter <- IO.blocking(Files.readAllBytes(protectedFile).toVector)
          targetAfter <- IO.blocking(Files.readAllBytes(existing).toVector)
        yield
          assertEquals(inPlace._1, 0, inPlace._3)
          assertEquals(output._1, 0, output._3)
          assertEquals(sourceAfter, sourceBefore)
          assertEquals(targetAfter, targetBefore)
      }
    }
  }
