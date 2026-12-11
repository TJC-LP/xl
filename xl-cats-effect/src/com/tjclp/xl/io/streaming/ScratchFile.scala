package com.tjclp.xl.io.streaming

import java.io.RandomAccessFile
import java.nio.file.{Files, Path}

/**
 * A temporary path and its open handle. The caller supplies a fresh temporary file and scopes this
 * object with Using or Resource. Even a failed handle acquisition releases the already-created
 * path.
 */
private[io] final class ScratchFile(openPath: () => Path) extends AutoCloseable:
  private val path = openPath()

  val file: RandomAccessFile =
    try new RandomAccessFile(path.toFile, "rw")
    catch
      case failure: Throwable =>
        try Files.deleteIfExists(path)
        catch case cleanup: Throwable => failure.addSuppressed(cleanup)
        throw failure

  override def close(): Unit =
    try file.close()
    finally
      Files.deleteIfExists(path)
      ()

private[io] object ScratchFile:
  def create(dir: Option[Path], prefix: String, suffix: String): ScratchFile =
    new ScratchFile(() =>
      dir.fold(Files.createTempFile(prefix, suffix))(d => Files.createTempFile(d, prefix, suffix))
    )
