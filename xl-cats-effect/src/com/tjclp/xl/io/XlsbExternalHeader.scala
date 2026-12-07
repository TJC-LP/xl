package com.tjclp.xl.io

import java.io.InputStream
import java.nio.{ByteBuffer, ByteOrder}
import scala.util.boundary
import scala.util.boundary.break
import com.tjclp.xl.error.{XLError, XLException, XLResult}
import com.tjclp.xl.io.streaming.{XlsbRawRecords, ZipEntryGuard}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.xlsb.XlsbExternalNames

/**
 * Read sheet/name declarations from the archive's local externalLink part. Stop before cached
 * worksheet rows and skip opaque expression bodies through the bounded record cursor.
 */
private[io] object XlsbExternalHeader:
  def read(
    path: String,
    in: InputStream,
    config: ReaderConfig
  ): XLResult[XlsbExternalNames.Symbols] =
    try
      boundary:
        def get[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
        def bad(s: String): Nothing = break(Left(XLError.ParseError(path, s)))
        var dde = false
        var began = false; var sawTabs = false; var tabNames = Vector.empty[String]
        val names = Vector.newBuilder[(String, Option[Int])]
        var pending = Option.empty[String]; var stage = 0
        def finish(): Nothing =
          if !began || !sawTabs || stage != 0 then bad("incomplete external name catalog")
          break(Right(XlsbExternalNames.Symbols(tabNames, names.result(), dde = dde)))
        new XlsbRawRecords(path, in, config).foreach { f =>
          if !f.semantic then f.skip()
          else
            f.kind match
              case 360 if !began =>
                val typ =
                  ByteBuffer.wrap(f.prefix(2)).order(ByteOrder.LITTLE_ENDIAN).getShort().toInt
                if typ == 2 then break(Right(XlsbExternalNames.Symbols(Vector.empty, Vector.empty)))
                if typ != 0 && typ != 1 then bad("unknown external link type")
                dde = typ == 1; sawTabs = dde
                began = true; f.skip()
              case _ if !began => bad("missing external link header")
              case 577 if dde && stage == 0 =>
                if f.size > 514 then bad("invalid DDE item length")
                val item = get(f.record().string(0, 255));
                if item.isEmpty then bad("empty DDE item")
                names += item -> None; stage = 1
              case 586 if dde && stage == 1 =>
                if f.size != 7 then bad("invalid DDE item flags")
                stage = 2; f.skip()
              case 578 if dde && stage == 2 =>
                if f.size != 8 then bad("invalid DDE value dimensions")
                stage = 3; f.skip()
              case k if dde && stage == 3 && k >= 580 && k <= 584 => f.skip()
              case 579 if dde && stage == 3 => stage = 4; f.skip()
              case 587 if dde && (stage == 2 || stage == 4) => stage = 0; f.skip()
              case 588 if dde => finish()
              case k if dde => bad(s"misordered DDE item record $k")
              case 359 if !sawTabs =>
                if f.size > 4 + 66 * 65535 then bad("excessive external tab list")
                val r = f.record(); val n = get(r.int(0))
                if n < 0 || n > 65535 || n > (r.payloadSize - 4) / 4 then
                  bad("invalid external tab count")
                val ts = Vector.newBuilder[String]; var at = 4; var i = 0
                while i < n do
                  val v = get(r.string(at, 31)); ts += v; at += 4 + 2 * v.length; i += 1
                if at != r.payloadSize then bad("trailing external sheet names")
                sawTabs = true; tabNames = ts.result()
              case 577 if sawTabs && stage == 0 =>
                if f.size > 514 then bad("invalid external name size")
                val n = get(f.record().string(0, 255)); if n.isEmpty then bad("empty external name")
                pending = Some(n); stage = 1
              case 585 if stage == 1 =>
                val n = ByteBuffer.wrap(f.prefix(4)).order(ByteOrder.LITTLE_ENDIAN).getInt()
                if n < 0 || n != f.size - 4 then bad("invalid external name formula length")
                f.skip(); stage = 2
              case 586 if stage == 2 || stage == 1 =>
                if f.size != 7 then bad("invalid external name properties size")
                val b = f.record(); val id = get(b.int(2))
                if id < 0 || id > tabNames.size then bad("invalid external defined-name scope")
                pending.foreach(n => names += n -> Option.when(id > 0)(id - 1)); stage = 3
              case 587 if stage == 3 => pending = None; stage = 0; f.skip()
              case 363 | 588 => finish()
              case 359 | 577 | 585 | 586 | 587 => bad("misordered external name catalog records")
              case _ => f.skip()
        }
        bad("incomplete external link header")
    catch
      case e: XLException => Left(e.error)
      case e: ZipEntryGuard.LimitExceeded => Left(e.error)
