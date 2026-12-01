package com.tjclp.xl.io

import java.nio.file.{AtomicMoveNotSupportedException, Files, Path, StandardCopyOption}
import scala.util.Try

import com.tjclp.xl.context.{SourceContent, SourceFingerprint}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.OutputFileMode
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
      case Some((ctx, binary)) =>
        atomicWrite(path) { temp =>
          ctx.content.physical match
            case SourceContent.OnDisk(original) =>
              Files.copy(original, temp, StandardCopyOption.REPLACE_EXISTING)
            case SourceContent.InMemory(bytes) => Files.write(temp, SourceContent.rawArray(bytes))
          if SourceFingerprint.fromPath(temp) != ctx.fingerprint then
            Left(XLError.IOError("XLSB source changed after it was read"))
          else if workbook.copy(sourceContext = None) == binary.baseline then Right(())
          else
            Left(
              XLError.UnsupportedCapability(
                "save edited XLSB",
                "BIFF12 record edits",
                "This writer currently supports verbatim saves of an imported workbook"
              )
            )
        }
      case None =>
        Left(
          XLError.UnsupportedCapability(
            "write XLSB",
            "binary workbook source",
            "Use readXlsb to open a source package"
          )
        )
