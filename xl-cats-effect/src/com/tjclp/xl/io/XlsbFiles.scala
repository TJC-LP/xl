package com.tjclp.xl.io

import java.nio.file.{AtomicMoveNotSupportedException, Files, Path, StandardCopyOption}
import scala.util.Try

import com.tjclp.xl.context.{SourceContent, SourceFingerprint}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.OutputFileMode
import com.tjclp.xl.ooxml.xlsb.XlsbWriter
import com.tjclp.xl.workbooks.Workbook

/** File operations around a binary workbook. Publish only a completely verified staged archive. */
private[io] object XlsbFiles:
  private def io[A](f: => XLResult[A]): XLResult[A] =
    Try(f).toEither.left
      .map(e => XLError.IOError(Option(e.getMessage).getOrElse(e.toString)))
      .flatten

  def withSnapshot[A](source: Path)(f: (Path, SourceFingerprint) => XLResult[A]): XLResult[A] =
    io {
      val snapshot = Files.createTempFile("xl-binary-source-", ".zip")
      try
        Files.copy(source, snapshot, StandardCopyOption.REPLACE_EXISTING)
        f(snapshot, SourceFingerprint.fromPath(snapshot))
      finally Files.deleteIfExists(snapshot)
    }

  def atomicWrite(path: Path)(emit: Path => XLResult[Unit]): XLResult[Unit] =
    io {
      val temp = Files.createTempFile(path.toAbsolutePath.getParent, ".xl-binary-", ".tmp")
      try
        emit(temp).map { _ =>
          OutputFileMode.prepare(temp, path)
          try
            Files.move(
              temp,
              path,
              StandardCopyOption.REPLACE_EXISTING,
              StandardCopyOption.ATOMIC_MOVE
            )
          catch
            case _: AtomicMoveNotSupportedException =>
              Files.move(temp, path, StandardCopyOption.REPLACE_EXISTING)
          ()
        }
      finally Files.deleteIfExists(temp)
    }

  def write(workbook: Workbook, path: Path): XLResult[Unit] =
    (for ctx <- workbook.sourceContext; binary <- ctx.xlsb yield (ctx, binary)) match
      case Some((ctx, source)) =>
        // Source sheets can be edited independently, copied, discarded, renamed or replaced.
        // Only the final model's matching source stores contribute standalone grid operations.
        val pending = workbook.sheets
          .flatMap { sheet =>
            sheet.cells.gridTrace
              .filter(t =>
                t.fingerprint == ctx.fingerprint && ctx.sheetPathMapping
                  .get(sheet.name)
                  .contains(t.part)
              )
              .toList
              .flatMap(_.pending)
          }
          .groupMap(_._1)(_._2)
        val binary =
          if pending.isEmpty then source
          else
            source.copy(axisSteps =
              (0 to source.axisSteps.size).toVector.flatMap(i =>
                pending.getOrElse(i, Vector.empty) ++ source.axisSteps.lift(i).toList
              )
            )
        atomicWrite(path) { temp =>
          ctx.content.physical match
            case SourceContent.OnDisk(original) =>
              Files.copy(original, temp, StandardCopyOption.REPLACE_EXISTING)
            case SourceContent.InMemory(bytes) => Files.write(temp, SourceContent.rawArray(bytes))
          if SourceFingerprint.fromPath(temp) != ctx.fingerprint then
            Left(XLError.IOError("XLSB source changed after it was read"))
          else if binary.axisSteps.isEmpty && workbook.copy(sourceContext = None) == binary.baseline
          then Right(())
          else XlsbPackageEdits(temp, ctx, binary, workbook)
        }
      case None if workbook.sourceContext.isDefined =>
        Left(
          XLError.UnsupportedCapability(
            "write XLSB",
            "XML source package",
            "Use Excel.write with an .xlsb output or WorkbookConversion.convert for a conversion report."
          )
        )
      case None =>
        atomicWrite(path)(temp =>
          XlsbWriter.writeToBytes(workbook).map { bytes =>
            Files.write(temp, bytes)
            ()
          }
        )
