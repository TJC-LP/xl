package com.tjclp.xl.ooxml.xlsb

import java.io.ByteArrayOutputStream

/**
 * Little-endian BIFF12 fields and record framing (MS-XLSB §2.1.4).
 *
 * The backing buffer is confined to one encoding. Callers supply record kinds from the BIFF12
 * enumeration and payloads within the format's 28-bit record size limit.
 */
private[xl] final class Biff12Out private (out: ByteArrayOutputStream):
  def byte(value: Int): Unit = out.write(value)

  def short(value: Int): Unit =
    byte(value)
    byte(value >>> 8)

  def int(value: Int): Unit =
    short(value)
    short(value >>> 16)

  def long(value: Long): Unit =
    int(value.toInt)
    int((value >>> 32).toInt)

  def double(value: Double): Unit = long(java.lang.Double.doubleToRawLongBits(value))

  def bytes(value: Array[Byte]): Unit = out.write(value, 0, value.length)

  def wideString(value: String): Unit =
    int(value.length)
    value.foreach(c => short(c.toInt))

  private def variable(value: Int): Unit =
    if value < 128 then byte(value)
    else
      byte(value | 0x80)
      variable(value >>> 7)

  def recordHeader(kind: Int, size: Int): Unit =
    variable(kind)
    variable(size)

  /** A full Cell record. The caller appends exactly valueSize bytes of scalar data. */
  def cellHeader(kind: Int, col: Int, xf: Int, valueSize: Int): Unit =
    recordHeader(kind, 8 + valueSize)
    int(col)
    int(xf)

  def record(kind: Int, payload: Array[Byte] = Array.emptyByteArray): Unit =
    recordHeader(kind, payload.length)
    bytes(payload)

private[xl] object Biff12Out:
  def encode(f: Biff12Out => Unit): Array[Byte] =
    val output = new ByteArrayOutputStream()
    f(new Biff12Out(output))
    output.toByteArray
