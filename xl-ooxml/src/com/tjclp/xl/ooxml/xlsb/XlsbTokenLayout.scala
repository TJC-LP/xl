package com.tjclp.xl.ooxml.xlsb

/** Wire widths of Rgce tokens. Both structural edit paths must agree on every byte boundary. */
private[xlsb] object XlsbTokenLayout:
  final case class Span(tag: Int, kind: Int, end: Int)
  def at(
    pos: Int,
    last: Int,
    u8: Int => Int,
    u16: Int => Int,
    invalid: (Int, String) => Nothing,
    unsupported: (Int, String) => Nothing
  ): Span =
    val tag = u8(pos)
    if tag >= 128 then invalid(pos, "invalid token class")
    val kind = if tag < 32 then tag else (tag & 31) | 32
    val length = kind match
      case 1 => 5 // PtgExp row; column remains in rgcb.
      case k if k >= 3 && k <= 22 => 1
      case 0x17 => 3 + 2 * u16(pos + 1)
      case 0x18 =>
        u8(pos + 1) match
          case 0x19 => 14 // PtgList (including ixti)
          case 0x1d => 6 // PtgSxName
          case k => unsupported(pos, f"extended token 0x$k%02x")
      case 0x19 =>
        val attr = u8(pos + 1)
        attr match
          case 4 => 4 + 2 * (1 + u16(pos + 2))
          case 0 | 1 | 2 | 8 | 16 | 32 | 33 | 64 | 65 | 128 => 4
          case _ => unsupported(pos, f"attribute 0x$attr%02x")
      case 0x1c | 0x1d => 2
      case 0x1e | 0x21 | 0x29 => 3
      case 0x1f => 9
      case 0x20 => 15
      case 0x22 => 4
      case 0x23 => 5
      case 0x24 | 0x26 | 0x27 | 0x28 | 0x2a | 0x2c | 0x39 => 7
      case 0x25 | 0x2b | 0x2d => 13
      case 0x3a | 0x3c => 9
      case 0x3b | 0x3d => 15
      case _ => unsupported(pos, f"token 0x$tag%02x")
    val end = pos + length
    if end > last then invalid(pos, "truncated token")
    Span(tag, kind, end)
