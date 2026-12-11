package com.tjclp.xl.io.streaming

import java.io.RandomAccessFile
import java.nio.ByteBuffer

/**
 * Read ahead on the immutable spill files, so sequential lookups share a single bulk read. All
 * access is under the index lock and only private copies escape to concurrent decoders.
 */
private[streaming] final class SpillWindow(file: RandomAccessFile):
  private val bytes = new Array[Byte](16384)
  private val view = ByteBuffer.wrap(bytes)
  private var start = 0L
  private var length = 0

  private def locate(at: Long, n: Int): Int =
    if at < start || at - start > length - n then
      // A distant random seek should not pay for a full buffer until the reads go sequential.
      val request = if at >= start && at - start <= length then bytes.length else n.max(512)
      file.seek(at)
      length = 0
      val got = file.read(bytes, 0, request).max(0)
      if got < n then file.readFully(bytes, got, n - got)
      start = at
      length = got.max(n)
    (at - start).toInt

  def long(at: Long): Long = view.getLong(locate(at, 8))

  def copy(at: Long, n: Int): Array[Byte] =
    if n > bytes.length then
      val result = new Array[Byte](n)
      file.seek(at)
      file.readFully(result)
      result
    else
      val i = locate(at, n)
      java.util.Arrays.copyOfRange(bytes, i, i + n)
