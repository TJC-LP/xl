package com.tjclp.xl.io.streaming

import java.io.{InputStream, OutputStream}

/**
 * Keep the bytes SAX read ahead of the current start tag so the ZIP writer can switch to a raw copy
 * at the first untouched row. The parser still decides whether a row starts and which row it is. No
 * seek, second inflation or worksheet-sized array is needed.
 *
 * A literal '<' in well-formed XML starts markup. Follow the SAX start events in lockstep, skipping
 * closing tags, PIs, comments and CDATA (which may themselves contain row-shaped text). When the
 * read-ahead window is exhausted, or markup cannot be matched unambiguously, the caller continues
 * the normal SAX transform. The caller owns the input, including after SAX closes us.
 */
@SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
private[streaming] final class WorksheetSpliceInput(in: InputStream) extends InputStream:
  private val pending = new Array[Byte](128 * 1024)
  private var start = 0
  private var end = 0
  private var enabled = true

  override def read(): Int =
    val b = in.read()
    if b >= 0 && reserve(1) then
      pending(end) = b.toByte
      end += 1
    b

  override def read(bytes: Array[Byte], offset: Int, length: Int): Int =
    val n = in.read(bytes, offset, length)
    if n > 0 && reserve(n) then
      System.arraycopy(bytes, offset, pending, end, n)
      end += n
    n

  private def reserve(n: Int): Boolean =
    if enabled && n > pending.length - end then
      end -= start
      if n > pending.length - end then enabled = false
      else System.arraycopy(pending, start, pending, 0, end)
      start = 0
    enabled

  private def matches(s: String): Boolean =
    var i = 0
    while i < s.length && i < end - start && pending(start + i) == s.charAt(i) do i += 1
    i == s.length

  private def skipThrough(marker: String): Unit =
    while start < end && !matches(marker) do start += 1
    if start == end then enabled = false
    else start += marker.length

  /** Locate this start tag only. Unconsumed data may already contain the next several rows. */
  def nextElement(): Unit =
    if enabled then
      var found = false
      while enabled && !found do
        while start < end && pending(start) != '<' do start += 1
        if start + 1 >= end then enabled = false
        else if matches("</") then start += 2
        else if matches("<?") then skipThrough("?>")
        else if matches("<!--") then skipThrough("-->")
        else if matches("<![CDATA[") then skipThrough("]]>")
        else if matches("<!") then enabled = false
        else
          start += 1
          found = true

  /** Keep the two spellings the old splice recognized. Other forms use normal re-emission. */
  def atRow(index: Int): Boolean =
    enabled && start > 0 &&
      (matches(s"""row r="$index"""") || matches(s"""row  r="$index""""))

  def writeSuffix(out: OutputStream): Unit =
    out.write(pending, start - 1, end - start + 1)
    in.transferTo(out)
    ()
