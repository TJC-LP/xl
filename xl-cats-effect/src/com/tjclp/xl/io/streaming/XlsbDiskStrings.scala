package com.tjclp.xl.io.streaming

import java.io.{OutputStream, RandomAccessFile}
import java.nio.ByteBuffer

import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.xlsb.Biff12Out

/** BIFF12 counts and record framing over the on-disk dictionary of exact RichStr records. */
@SuppressWarnings(Array("org.wartremover.warts.Var"))
private[streaming] final class XlsbDiskStrings(file: RandomAccessFile):
  // ByteBuffer keys compare complete RichStr payloads by content, including run metadata.
  private val strings = new SpillableStrings[ByteBuffer](64 * 1024):
    override protected def open(): RandomAccessFile = file
    override protected def length(key: ByteBuffer): Long = key.remaining().toLong
    override protected def encode(key: ByteBuffer): Array[Byte] = key.array()
    override protected def decode(bytes: Array[Byte]): ByteBuffer = ByteBuffer.wrap(bytes)

  private var count = 0

  def nonEmpty: Boolean = count > 0

  def intern(payload: Array[Byte]): XLResult[Int] =
    if count == Int.MaxValue then
      Left(XLError.InvalidWorkbook("too many XLSB shared-string references"))
    else
      count += 1
      Right(strings.intern(ByteBuffer.wrap(payload)))

  def emit(out: OutputStream): Unit =
    out.write(
      Biff12Out.encode(
        _.record(159, Biff12Out.encode(p => { p.int(count); p.int(strings.uniqueCount) }))
      )
    )
    strings.foreach(key => out.write(Biff12Out.encode(_.record(19, key.array()))))
    out.write(Biff12Out.encode(_.record(160)))
