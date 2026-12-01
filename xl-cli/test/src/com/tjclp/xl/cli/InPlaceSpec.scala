package com.tjclp.xl.cli

import java.io.{ByteArrayOutputStream, PrintStream}
import java.nio.charset.StandardCharsets
import java.nio.file.{Files, Path}

import scala.jdk.CollectionConverters.*

import cats.effect.{ExitCode, IO}
import cats.syntax.all.*
import munit.CatsEffectSuite

import com.tjclp.xl.{*, given}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.io.ExcelIO
import com.tjclp.xl.macros.ref

/**
 * Tests for the `--in-place` (`-i`) flag and its atomic-write semantics.
 *
 * Verifies:
 *   - `-o` writes are staged beside their destination before replacement
 *   - Only a run that exits 0 publishes: a failed `--strict` gate (exit 1) leaves the `-o`
 *     destination byte-identical, or absent (#677), as it leaves `-i`'s input
 *   - `-i` alone writes to a sibling temp file, then atomically moves onto the input
 *   - `-i` + `-o` together is an error (mutually exclusive)
 *   - A failed execution leaves the original file untouched and cleans up the temp
 *   - A successful execution produces the expected output in place
 *   - Success messages name the user-visible target, never the temp file (GH-464)
 */
@SuppressWarnings(
  Array(
    "org.wartremover.warts.Var",
    "org.wartremover.warts.OptionPartial",
    "org.wartremover.warts.IterableOps"
  )
)
class InPlaceSpec extends CatsEffectSuite:

  private val excel = ExcelIO.instance[IO]

  private def outcome(
    code: ExitCode = ExitCode.Success,
    output: String = "ok",
    outputComplete: Boolean = true
  ): Main.CommandOutcome =
    Main.CommandOutcome(code, output, outputComplete)

  /** Create a temp xlsx with a single sheet containing A1="Hello", A2=42. */
  private def withTempExcelFile[A](test: Path => IO[A]): IO[A] =
    IO.blocking {
      val tempFile = Files.createTempFile("xl-inplace-test-", ".xlsx")
      tempFile.toFile.deleteOnExit()
      tempFile
    }.flatMap { tempFile =>
      val sheet = Sheet("Test")
        .put(ref"A1", CellValue.Text("Hello"))
        .put(ref"A2", CellValue.Number(BigDecimal(42)))
      val wb = Workbook(Vector(sheet))
      excel.write(wb, tempFile) *> test(tempFile)
    }

  test("runWithOutput: -o stages beside output, then atomically replaces it") {
    IO.blocking {
      val directory = Files.createTempDirectory("xl-output-stage-")
      val out = directory.resolve("output.xlsx")
      Files.writeString(out, "original")
      (directory, out)
    }.bracket { case (_, out) =>
      var captured: Option[Path] = None
      var capturedDisplay: Option[Path] = None
      Main
        .runWithOutput(Some(out), inPlace = false, Path.of("/tmp/input.xlsx")) {
          (received, display) =>
            captured = received
            capturedDisplay = display
            IO.blocking(Files.writeString(received.get, "replacement")).as(outcome())
        }
        .flatMap { code =>
          IO.blocking {
            assertEquals(code, ExitCode.Success)
            assertEquals(capturedDisplay, Some(out))
            assert(captured.exists(_.getParent == out.getParent), s"staging path: $captured")
            assert(captured.exists(_ != out), "-o must not write directly to the destination")
            assert(captured.exists(p => p.getFileName.toString.startsWith(".xl-output-")))
            assertEquals(Files.readString(out), "replacement")
            assert(!captured.exists(Files.exists(_)), "staging file must be gone after commit")
          }
        }
    } { case (directory, out) =>
      IO.blocking {
        Files.deleteIfExists(out)
        Files.deleteIfExists(directory)
      }.void
    }
  }

  test("runWithOutput: -o preserves destination and removes partial staging output on failure") {
    IO.blocking {
      val directory = Files.createTempDirectory("xl-output-failure-")
      val out = directory.resolve("output.xlsx")
      Files.writeString(out, "original")
      (directory, out)
    }.bracket { case (_, out) =>
      var staged: Option[Path] = None
      Main
        .runWithOutput(Some(out), inPlace = false, Path.of("input.xlsx")) { (outOpt, _) =>
          staged = outOpt
          IO.blocking(Files.writeString(outOpt.get, "partial")) *>
            IO.pure(outcome(ExitCode.Error, "failed", outputComplete = false))
        }
        .flatMap { code =>
          IO.blocking {
            assertEquals(code, ExitCode.Error)
            assertEquals(Files.readString(out), "original")
            assert(!staged.exists(Files.exists(_)), "partial staging file must be removed")
          }
        }
    } { case (directory, out) =>
      IO.blocking {
        Files.deleteIfExists(out)
        Files.deleteIfExists(directory)
      }.void
    }
  }

  /** The names in `directory`, sorted, so a leftover staging file shows up in a failure message. */
  private def entries(directory: Path): List[String] =
    val stream = Files.list(directory)
    try stream.iterator.asScala.map(_.getFileName.toString).toList.sorted
    finally stream.close()

  test(
    "runWithOutput: -o withholds a complete gate outcome (exit 1): destination byte-identical, " +
      "staging removed (#677)"
  ) {
    IO.blocking {
      val directory = Files.createTempDirectory("xl-output-strict-")
      val out = directory.resolve("output.xlsx")
      Files.writeString(out, "original")
      (directory, out)
    }.bracket { case (directory, out) =>
      var staged: Option[Path] = None
      Main
        .runWithOutput(Some(out), inPlace = false, Path.of("input.xlsx")) { (outOpt, _) =>
          staged = outOpt
          IO.blocking(Files.writeString(outOpt.get, "complete")) *>
            IO.pure(outcome(ExitCode(1), "strict failure", outputComplete = true))
        }
        .flatMap { code =>
          IO.blocking {
            assertEquals(code, ExitCode(1))
            assertEquals(Files.readString(out), "original")
            assert(!staged.exists(Files.exists(_)), s"staging file must be removed: $staged")
            assertEquals(entries(directory), List("output.xlsx"))
          }
        }
    } { case (directory, out) =>
      IO.blocking {
        Files.deleteIfExists(out)
        Files.deleteIfExists(directory)
      }.void
    }
  }

  test("runWithOutput: -o gate on an absent destination creates nothing (#677)") {
    IO.blocking {
      val directory = Files.createTempDirectory("xl-output-strict-absent-")
      (directory, directory.resolve("output.xlsx"))
    }.bracket { case (directory, out) =>
      Main
        .runWithOutput(Some(out), inPlace = false, Path.of("input.xlsx")) { (outOpt, _) =>
          IO.blocking(Files.writeString(outOpt.get, "complete")) *>
            IO.pure(outcome(ExitCode(1), "strict failure", outputComplete = true))
        }
        .flatMap { code =>
          IO.blocking {
            assertEquals(code, ExitCode(1))
            assert(!Files.exists(out), "a withheld -o must not create the destination")
            assertEquals(entries(directory), Nil)
          }
        }
    } { case (directory, out) =>
      IO.blocking {
        Files.deleteIfExists(out)
        Files.deleteIfExists(directory)
      }.void
    }
  }

  test("runWithOutput: a successful read-only callback does not publish an empty temp") {
    IO.blocking {
      val directory = Files.createTempDirectory("xl-output-read-only-")
      val out = directory.resolve("output.xlsx")
      Files.writeString(out, "original")
      (directory, out)
    }.bracket { case (_, out) =>
      Main
        .runWithOutput(Some(out), inPlace = false, Path.of("input.xlsx")) { (_, _) =>
          IO.pure(outcome(output = "listed sheets"))
        }
        .flatMap { code =>
          IO.blocking {
            assertEquals(code, ExitCode.Success)
            assertEquals(Files.readString(out), "original")
          }
        }
    } { case (directory, out) =>
      IO.blocking {
        Files.deleteIfExists(out)
        Files.deleteIfExists(directory)
      }.void
    }
  }

  test("atomic move falls back only for unsupported or provider-specific replacement") {
    var fallbackRuns = 0
    val unsupported = new java.nio.file.AtomicMoveNotSupportedException("from", "to", "test")
    val existing = new java.nio.file.FileAlreadyExistsException("to")
    val expected = new java.io.IOException("different failure")
    for
      _ <- Main.atomicMoveOrFallback(
        IO.raiseError(unsupported),
        IO(fallbackRuns += 1)
      )
      _ <- Main.atomicMoveOrFallback(
        IO.raiseError(existing),
        IO(fallbackRuns += 1)
      )
      other <- Main
        .atomicMoveOrFallback(
          IO.raiseError(expected),
          IO(fallbackRuns += 1)
        )
        .attempt
    yield
      assertEquals(fallbackRuns, 2)
      assertEquals(other, Left(expected))
  }

  test("runWithOutput: neither flag passes None through") {
    val file = Path.of("/tmp/input.xlsx")
    var captured: Option[Path] = Some(Path.of("/sentinel"))
    var capturedDisplay: Option[Path] = Some(Path.of("/sentinel"))
    Main
      .runWithOutput(None, inPlace = false, file) { (received, display) =>
        captured = received
        capturedDisplay = display
        IO.pure(outcome())
      }
      .map { code =>
        assertEquals(code, ExitCode.Success)
        assertEquals(captured, None)
        assertEquals(capturedDisplay, None)
      }
  }

  test("runWithOutput: -i and -o together is a usage error (exit 2, ADR-017)") {
    val file = Path.of("/tmp/input.xlsx")
    val out = Path.of("/tmp/output.xlsx")
    Main
      .runWithOutput(Some(out), inPlace = true, file)((_, _) => IO.pure(outcome()))
      .map { code => assertEquals(code, ExitCode(2)) }
  }

  test("runWithOutput: -i writes to temp, atomically moves to input on success") {
    withTempExcelFile { tempFile =>
      // Capture the actual path we were asked to write to (should NOT be tempFile)
      var writePath: Option[Path] = None
      val result = Main.runWithOutput(None, inPlace = true, tempFile) { (outOpt, displayOpt) =>
        val out = outOpt.get
        writePath = Some(out)
        // Messages must be rendered against the original file, not the temp (GH-464)
        assertEquals(displayOpt, Some(tempFile))
        // Verify we're writing to a temp file, not the original
        assert(out != tempFile, s"In-place should write to temp, got: $out")
        assert(
          out.getFileName.toString.startsWith(".xl-inplace-"),
          s"Temp should have .xl-inplace- prefix, got: ${out.getFileName}"
        )
        // Simulate a successful write
        val wb = Workbook(
          Vector(Sheet("Test").put(ref"A1", CellValue.Text("Updated")))
        )
        excel.write(wb, out).as(outcome(output = "saved"))
      }

      for
        code <- result
        // After success, original file should have new content
        wb <- excel.read(tempFile)
        value = wb.sheets.head.cells.get(ref"A1").map(_.value)
        // And temp file should be gone
        tempExists = writePath.exists(p => Files.exists(p))
      yield
        assertEquals(code, ExitCode.Success)
        assertEquals(value, Some(CellValue.Text("Updated")))
        assert(!tempExists, "Temp file should be cleaned up after atomic move")
    }
  }

  test("runWithOutput: -i leaves original untouched on error exit") {
    withTempExcelFile { tempFile =>
      var writePath: Option[Path] = None
      val result = Main.runWithOutput(None, inPlace = true, tempFile) { (outOpt, _) =>
        writePath = outOpt
        // Simulate a failure: return Error exit code without writing anything useful
        IO.pure(outcome(ExitCode.Error, "failed", outputComplete = false))
      }

      for
        code <- result
        // Original file should be unchanged (still has original "Hello" / 42)
        wb <- excel.read(tempFile)
        a1 = wb.sheets.head.cells.get(ref"A1").map(_.value)
        // And temp file should be gone
        tempExists = writePath.exists(p => Files.exists(p))
      yield
        assertEquals(code, ExitCode.Error)
        assertEquals(a1, Some(CellValue.Text("Hello")))
        assert(!tempExists, "Temp file should be cleaned up on failure")
    }
  }

  test("runWithOutput: -i leaves original untouched when execute throws (rendered, exit 3)") {
    withTempExcelFile { tempFile =>
      var writePath: Option[Path] = None
      val result = Main.runWithOutput(None, inPlace = true, tempFile) { (outOpt, _) =>
        writePath = outOpt
        IO.raiseError[Main.CommandOutcome](new RuntimeException("simulated crash"))
      }

      for
        outcome <- result.attempt
        wb <- excel.read(tempFile)
        a1 = wb.sheets.head.cells.get(ref"A1").map(_.value)
        tempExists = writePath.exists(p => Files.exists(p))
      yield
        // the staging step's last-resort handler renders the escape as a failure, never rethrows
        assertEquals(outcome, Right(ExitCode(3)), "an escaped exception is a rendered failure")
        assertEquals(a1, Some(CellValue.Text("Hello")))
        assert(!tempExists, "Temp file should be cleaned up on exception")
    }
  }

  // ========== Success message names the target, not the temp (GH-464) ==========

  private def xlCommand = com.monovore.decline.Command("xl", "test")(Main.main)

  private def captureStdout[A](io: IO[A]): IO[(A, String)] =
    IO.blocking(new ByteArrayOutputStream()).flatMap { baos =>
      IO.blocking {
        val prev = System.out
        System.setOut(new PrintStream(baos, true, StandardCharsets.UTF_8))
        prev
      }.bracket(_ => io)(prev => IO.blocking(System.setOut(prev)))
        .map(result => (result, baos.toString(StandardCharsets.UTF_8)))
    }

  /** Parse a full CLI invocation and run it, capturing everything printed to stdout. */
  private def runCliCaptured(args: String*): IO[(ExitCode, String)] =
    IO.fromEither(
      xlCommand.parse(args, Map.empty).left.map(help => new Exception(help.toString))
    ).flatMap(captureStdout)

  test("runWithOutput: failed final replacement prints no success message") {
    IO.blocking {
      val destination = Files.createTempDirectory("xl-inplace-move-failure-")
      Files.writeString(destination.resolve("keep"), "keep")
      destination
    }.bracket { destination =>
      val attempted = Main
        .runWithOutput(None, inPlace = true, destination) { (outOpt, _) =>
          val out = outOpt.get
          IO.blocking(Files.writeString(out, "replacement"))
            .as(outcome(output = s"Saved: $destination"))
        }
        .attempt
      captureStdout(attempted).map { case (outcome, stdout) =>
        // the commit failure is an IO_WRITE failure (exit 3), rendered — nothing escapes
        assertEquals(outcome, Right(ExitCode(3)), "replacing a non-empty directory must fail")
        assert(!stdout.contains("Saved:"), s"success was printed before replacement:\n$stdout")
        assert(Files.isDirectory(destination), "failed replacement must preserve the destination")
      }
    } { destination =>
      IO.blocking {
        Files.deleteIfExists(destination.resolve("keep"))
        Files.deleteIfExists(destination)
      }.void
    }
  }

  test("-i recalc: success message names the original file, not the temp (GH-464)") {
    withTempExcelFile { tempFile =>
      runCliCaptured("-f", tempFile.toString, "-i", "recalc").map { case (code, out) =>
        assertEquals(code, ExitCode.Success)
        assert(out.contains(s"Saved: $tempFile"), s"expected 'Saved: $tempFile' in:\n$out")
        assert(!out.contains(".xl-inplace-"), s"message leaks the temp path:\n$out")
      }
    }
  }

  test("-i put: success message names the original file, not the temp (GH-464)") {
    withTempExcelFile { tempFile =>
      runCliCaptured("-f", tempFile.toString, "-s", "Test", "-i", "put", "A2", "99").map {
        case (code, out) =>
          assertEquals(code, ExitCode.Success)
          assert(out.contains(s"Saved: $tempFile"), s"expected 'Saved: $tempFile' in:\n$out")
          assert(!out.contains(".xl-inplace-"), s"message leaks the temp path:\n$out")
      }
    }
  }

  test("-o put: success message still names the -o target (GH-464 regression guard)") {
    withTempExcelFile { tempFile =>
      IO.blocking {
        val out = Files.createTempFile("xl-inplace-test-out-", ".xlsx")
        Files.deleteIfExists(out)
        out.toFile.deleteOnExit()
        out
      }.flatMap { outFile =>
        runCliCaptured(
          "-f",
          tempFile.toString,
          "-s",
          "Test",
          "-o",
          outFile.toString,
          "put",
          "A2",
          "99"
        ).map { case (code, out) =>
          assertEquals(code, ExitCode.Success)
          assert(out.contains(s"Saved: $outFile"), s"expected 'Saved: $outFile' in:\n$out")
        }
      }
    }
  }

  test("GH-483: error message names the target, never the deleted temp") {
    val temp = Path.of("/data/.xl-inplace-482910.xlsx")
    val target = Path.of("/data/book.xlsx")
    val rendered = Main.renderErrorMessage(
      new Exception(s"No space left on device writing $temp"),
      Some(temp),
      Some(target)
    )
    assert(rendered.contains(target.toString), s"error must name the target:\n$rendered")
    assert(!rendered.contains(".xl-inplace-"), s"error leaks the temp path:\n$rendered")
  }

  test("GH-483: null exception message renders the exception class, not 'null'") {
    val temp = Path.of("/data/.xl-inplace-482910.xlsx")
    val target = Path.of("/data/book.xlsx")
    val rendered =
      Main.renderErrorMessage(new IllegalStateException(), Some(temp), Some(target))
    assert(rendered.contains("IllegalStateException"), s"expected exception class in:\n$rendered")
    assert(!rendered.contains("null"), s"error prints literal 'null':\n$rendered")
  }

  // GH-868: -o and -i stage the output in an owner-only temp file, which used to be renamed into
  // place with its 0600 mode. A new output now gets the umask's mode; a replaced one keeps its own
  // exactly (#930).

  private val posix =
    java.nio.file.FileSystems.getDefault.supportedFileAttributeViews.contains("posix")

  private def mode(p: Path): String =
    java.nio.file.attribute.PosixFilePermissions.toString(Files.getPosixFilePermissions(p))

  private def setMode(p: Path, m: String): Unit =
    Files.setPosixFilePermissions(
      p,
      java.nio.file.attribute.PosixFilePermissions.fromString(m)
    ): Unit

  /** The mode this process's umask gives a new file in `dir`. */
  private def freshMode(dir: Path): String =
    val probe = Files.createFile(dir.resolve("umask-probe"))
    try mode(probe)
    finally Files.delete(probe)

  test("-o put: a new output gets the umask's mode, not 0600 (GH-868)") {
    assume(posix, "POSIX permissions only")
    withTempExcelFile { input =>
      IO.blocking(Files.createTempDirectory("xl-gh868-o-new-")).flatMap { dir =>
        val out = dir.resolve("out.xlsx")
        runCliCaptured("-f", input.toString, "-s", "Test", "-o", out.toString, "put", "A2", "99")
          .map { case (code, _) =>
            assertEquals(code, ExitCode.Success)
            assertEquals(mode(out), freshMode(dir))
          }
      }
    }
  }

  test("-o put: a replaced output keeps its mode (GH-868)") {
    assume(posix, "POSIX permissions only")
    withTempExcelFile { input =>
      IO.blocking {
        val dir = Files.createTempDirectory("xl-gh868-o-keep-")
        val out = dir.resolve("out.xlsx")
        Files.copy(input, out)
        out
      }.flatMap { out =>
        // #930: every bit kept, the group's included (640 used to become 600, 664 became 644)
        replacedModes.traverse_ { m =>
          IO.blocking(setMode(out, m)) *>
            runCliCaptured(
              "-f",
              input.toString,
              "-s",
              "Test",
              "-o",
              out.toString,
              "put",
              "A2",
              "99"
            ).map { case (code, _) =>
              assertEquals(code, ExitCode.Success)
              assertEquals(mode(out), m, s"-o over a $m file")
            }
        }
      }
    }
  }

  test("-i put: the input keeps its mode exactly, group bits included (GH-868, #930)") {
    assume(posix, "POSIX permissions only")
    withTempExcelFile { input =>
      replacedModes.traverse_ { m =>
        IO.blocking(setMode(input, m)) *>
          runCliCaptured("-f", input.toString, "-s", "Test", "-i", "put", "A2", "99").map {
            case (code, _) =>
              assertEquals(code, ExitCode.Success)
              assertEquals(mode(input), m, s"-i on a $m file")
          }
      }
    }
  }

  /**
   * #930: the modes a replace keeps bit for bit. 640, 660 and 664 used to lose their group bits to
   * a cap at the others bits; 600, 644 and 755 were already kept.
   */
  private val replacedModes =
    List("rw-r-----", "rw-rw----", "rw-rw-r--", "rw-------", "rw-r--r--", "rwxr-xr-x")

  /** Run the CLI in a child JVM under `umask` (a JVM cannot change its own); true on exit 0. */
  private def runUnderUmask(umask: String, args: String*): Boolean =
    val java = Path.of(System.getProperty("java.home"), "bin", "java").toString
    val command =
      Seq(java, "-cp", System.getProperty("java.class.path"), "com.tjclp.xl.cli.Main") ++ args
    val quoted = command.map(a => "'" + a.replace("'", "'\\''") + "'").mkString(" ")
    val proc = new ProcessBuilder("sh", "-c", s"umask $umask && exec $quoted")
      .redirectErrorStream(true)
      .start()
    proc.getInputStream.readAllBytes(): Unit
    proc.waitFor() == 0

  // Give each cold JVM start its own test timeout (#968).
  List("022" -> "rw-r--r--", "002" -> "rw-rw-r--", "077" -> "rw-------").foreach {
    (umask, expected) =>
      test(s"-o put: a new output follows umask ${umask} (#930)") {
        assume(posix, "POSIX permissions only")
        withTempExcelFile { input =>
          IO.blocking {
            val dir = Files.createTempDirectory("xl-930-umask-")
            val out = dir.resolve("out.xlsx")
            try
              val args =
                Seq("-f", input.toString, "-s", "Test", "-o", out.toString, "put", "A2", "99")
              assert(runUnderUmask(umask, args*), s"xl under umask $umask failed")
              assertEquals(mode(out), expected, s"a new output under umask $umask")
            finally
              Files.deleteIfExists(out)
              Files.deleteIfExists(dir): Unit
          }
        }
      }
  }
