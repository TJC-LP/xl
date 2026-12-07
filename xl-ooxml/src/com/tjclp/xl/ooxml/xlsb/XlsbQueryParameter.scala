package com.tjclp.xl.ooxml.xlsb

import java.nio.{ByteBuffer, ByteOrder}
import scala.util.boundary, boundary.break
import scala.xml.Elem
import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.error.{XLError, XLResult}

/** Passive query parameter values and formula references, §2.4.63 / §2.5.98.14. */
private[xlsb] object XlsbQueryParameter:
  private val origin = ARef.from0(0, 0)
  private val types = Vector("prompt", "value", "cell")
  private val values = Map("double" -> 1, "string" -> 2, "boolean" -> 4, "integer" -> 0x800)
  def read(r: Biff12.Record, context: XlsbFormula.Context): XLResult[Elem] = boundary:
    val p = new PivotPart(r.location, e => break(Left(e))); import p.*
    val c = new Cursor(r); val f = c.word();
    val typ = types.lift(f & 7).getOrElse(fail("unknown query parameter type"))
    val sql = c.word().toShort.toString; val dt = if typ != "prompt" then c.int() else 0
    val prompt = typ == "prompt" && c.int() != 0; val name = c.wide(255)
    val v = typ match
      case "prompt" => Option.when(prompt)("prompt" -> c.wide(65535))
      case "value" =>
        Some(dt match
          case 1 => "double" -> c.double().toString
          case 2 => "string" -> c.wide(255)
          case 4 =>
            val b = c.byte(); if b > 1 then fail("invalid Boolean query parameter");
            "boolean" -> b.toString
          case 0x800 | 0x8000 =>
            val n = c.double();
            if !n.isValidInt || n != n.toInt.toDouble then fail("invalid integer query parameter");
            "integer" -> n.toInt.toString
          case _ => fail("unknown query parameter value type"))
      case _ =>
        val frame = r.payloadBytes.drop(c.offset); c.offset = r.payloadSize
        Some("cell" -> (get(XlsbFormula.decode(frame, origin, context)) match
          case XlsbFormula.Decoded.Expression(text, _) => text.stripPrefix("=")
          case _ => fail("untranslated query parameter formula")))
    c.end()
    Right(
      xml(
        "parameter",
        Vector(
          "name" -> name,
          "parameterType" -> typ,
          "sqlType" -> sql,
          "refreshOnChange" -> ((f >>> 3) & 1).toString
        ) ++ v
      )
    )

  def write(path: String, e: Elem, context: XlsbFormula.Context): XLResult[Array[Byte]] = boundary:
    val p = new PivotPart(path, err => break(Left(err))); import p.*
    val typ = attr(e, "parameterType").getOrElse("prompt"); val tag = types.indexOf(typ)
    if tag < 0 then fail("invalid query parameter type")
    check(
      e,
      Set("name", "parameterType", "sqlType", "refreshOnChange") ++ (typ match
        case "prompt" => Set("prompt")
        case "cell" => Set("cell")
        case _ => values.keySet)
    )
    if bool(e, "refreshOnChange") && typ != "cell" then
      fail("refresh-on-change requires a cell parameter")
    val data = values.keySet.filter(k => attr(e, k).isDefined)
    if typ == "value" && data.size != 1 then fail("query parameter requires exactly one value")
    val kind = data.headOption.flatMap(values.get).getOrElse(0)
    def shortString(k: String, n: Int): String =
      val s = attr(e, k).getOrElse("");
      if s.length > n then fail(s"query parameter $k exceeds its length limit"); s
    Right(Biff12Out.encode { o =>
      o.short(tag | (if bool(e, "refreshOnChange") then 8 else 0));
      o.short(number(e, "sqlType", min = -32768, max = 32767))
      if typ == "prompt" then o.int(if attr(e, "prompt").isDefined then 1 else 0) else o.int(kind)
      o.wideString(shortString("name", 255))
      typ match
        case "prompt" => attr(e, "prompt").foreach(_ => o.wideString(shortString("prompt", 65535)))
        case "cell" =>
          val frame = get(XlsbFormula.encode(required(e, "cell"), origin, context))
          val size = ByteBuffer.wrap(frame).order(ByteOrder.LITTLE_ENDIAN).getInt(0)
          val tag = frame(4) & 0x1f
          val valid = Map(3 -> 5, 4 -> 7, 5 -> 13, 0x1a -> 9, 0x1b -> 15).get(tag).contains(size)
          if !valid then fail("query parameter must refer to a cell, range or defined name")
          frame(4) = (0x20 | tag).toByte; o.bytes(frame)
        case _ =>
          kind match
            case 1 => o.double(decimal(e, "double"))
            case 2 => o.wideString(shortString("string", 255))
            case 4 => o.byte(if bool(e, "boolean") then 1 else 0)
            case _ =>
              o.double(number(e, "integer", min = Int.MinValue, max = Int.MaxValue).toDouble)
    })
