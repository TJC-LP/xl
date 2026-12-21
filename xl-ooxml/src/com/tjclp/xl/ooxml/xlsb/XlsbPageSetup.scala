package com.tjclp.xl.ooxml.xlsb

import scala.xml.{Elem, NamespaceBinding, PrefixedAttribute}
import cats.syntax.all.*
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XmlUtil
import com.tjclp.xl.sheets.PrintOptions

/**
 * Worksheet print options and page setup include printer relationship IDs and device settings
 * outside XL's display model. Keep their direct XML representation for cross-format conversion.
 */
private[xl] object XlsbPageSetup:
  final case class Print(options: Option[Elem], setup: Option[Elem])
  private val optionNames =
    Vector("horizontalCentered", "verticalCentered", "headings", "gridLines")
  // BrtPrintOptions uses the low four bits in optionNames order. A missing setting
  // leaves its bit untouched during source edits.
  def options(flags: Int): PrintOptions =
    def bit(i: Int) = Some((flags & (1 << i)) != 0)
    PrintOptions(
      gridLines = bit(3),
      headings = bit(2),
      horizontalCentered = bit(0),
      verticalCentered = bit(1)
    )

  def flags(p: PrintOptions, original: Int): Int =
    Vector(p.horizontalCentered, p.verticalCentered, p.headings, p.gridLines).zipWithIndex
      .foldLeft(original) {
        case (bits, (Some(true), i)) => bits | (1 << i)
        case (bits, (Some(false), i)) => bits & ~(1 << i)
        case (bits, _) => bits
      }

  private val fields = Vector(
    "paperSize",
    "scale",
    "horizontalDpi",
    "verticalDpi",
    "copies",
    "firstPageNumber",
    "fitToWidth",
    "fitToHeight"
  )
  private val errorModes = Vector("displayed", "blank", "dash", "NA")
  private def el(name: String, attrs: Seq[(String, String)]) = XmlUtil.elem(name, attrs*)()
  def related(p: Elem, id: String): Elem = p.copy(
    attributes = new PrefixedAttribute(
      "r",
      "id",
      id,
      p.attributes.remove(XmlUtil.nsRelationships, p.scope, "id")
    ),
    scope = NamespaceBinding("r", XmlUtil.nsRelationships, p.scope)
  )
  def rid(p: Elem): Option[String] =
    p.attribute(XmlUtil.nsRelationships, "id").map(_.text).filter(_.nonEmpty)
  def fromXml(root: Elem): Print = Print(
    (root \ "printOptions").collectFirst { case e: Elem => e },
    (root \ "pageSetup").collectFirst { case e: Elem => e }
  )

  def fromBinary(path: String, bytes: Array[Byte]): XLResult[Print] =
    XlsbWorksheetSpans.foldOutsideViews(path, bytes, Print(None, None)) { (state, r) =>
      r.kind match
        case 477 =>
          r.byte(0).map { flags =>
            state.copy(options =
              Some(
                el(
                  "printOptions",
                  optionNames.zipWithIndex
                    .map((n, i) => n -> (if (flags & (1 << i)) != 0 then "1" else "0"))
                )
              )
            )
          }
        case 478 =>
          for
            f <- r.int(32).map(_ & 0xffff)
            n <- r.int(34)
            rel <-
              if n == -1 then Right(None) else r.string(34, 255).map(Option(_).filter(_.nonEmpty))
            values <- fields.zipWithIndex.traverse((name, i) =>
              r.int(i * 4).map(v => name -> java.lang.Integer.toUnsignedString(v))
            )
          yield
            def flag(i: Int) = if (f & (1 << i)) != 0 then "1" else "0"
            val attrs = values ++ Vector(
              "pageOrder" -> (if (f & 1) != 0 then "overThenDown" else "downThenOver"),
              "orientation" -> (if (f & 64) != 0 then "default"
                                else if (f & 2) != 0 then "landscape"
                                else "portrait"),
              "blackAndWhite" -> flag(3),
              "draft" -> flag(4),
              "useFirstPageNumber" -> flag(7),
              "cellComments" -> (if (f & 32) == 0 then "none"
                                 else if (f & 256) != 0 then "atEnd"
                                 else "asDisplayed"),
              "errors" -> errorModes((f >> 9) & 3)
            )
            val e = el("pageSetup", attrs)
            state.copy(setup = Some(rel.fold(e)(related(e, _))))
        case _ => Right(state)
    }

  def records(print: Print): XLResult[(Option[Array[Byte]], Option[Array[Byte]])] =
    def boolean(e: Elem, k: String): XLResult[Boolean] = e.attribute(k).map(_.text) match
      case None | Some("0") | Some("false") => Right(false)
      case Some("1") | Some("true") => Right(true)
      case _ => Left(XLError.InvalidWorkbook(s"invalid print flag $k"))
    for
      opts <- print.options.traverse { e =>
        // Validate the lexical forms before applying the same effective gridline rule as XLSX.
        (optionNames :+ "gridLinesSet").traverse_(boolean(e, _)).map { _ =>
          val options = com.tjclp.xl.ooxml.worksheet.parsePrintOptions(Some(e))
          Biff12Out.encode(_.record(477, Biff12Out.encode(_.short(flags(options, 0)))))
        }
      }
      setup <- print.setup.traverse { e =>
        def attr(k: String, d: String) = e.attribute(k).fold(d)(_.text)
        val orientation = attr("orientation", "default")
        val comments = attr("cellComments", "none")
        val err = errorModes.indexOf(attr("errors", "displayed"))
        for
          numbers <- fields.zip(Vector(1, 100, 600, 600, 1, 1, 1, 1)).traverse { (name, default) =>
            attr(name, default.toString).toLongOption
              .filter(i => i >= 0 && i <= 0xffffffffL)
              .map(_.toInt)
              .toRight(XLError.InvalidWorkbook(s"invalid page setup $name"))
          }
          _ <- Either.cond(
            err >= 0 && Set("default", "portrait", "landscape")(orientation) && Set(
              "none",
              "atEnd",
              "asDisplayed"
            )(comments),
            (),
            XLError.InvalidWorkbook("invalid page setup flags")
          )
          bw <- boolean(e, "blackAndWhite")
          draft <- boolean(e, "draft")
          first <- boolean(e, "useFirstPageNumber")
        yield Biff12Out.encode(
          _.record(
            478,
            Biff12Out.encode { p =>
              numbers.foreach(p.int)
              p.short(
                (if attr("pageOrder", "downThenOver") == "overThenDown" then 1
                 else 0) | (if orientation == "landscape" then 2
                            else 0) | (if bw then 8 else 0) | (if draft then 16 else 0) |
                  (if comments != "none" then 32
                   else 0) | (if orientation == "default" then 64
                              else
                                0) | (if first then 128 else 0) | (if comments == "atEnd" then 256
                                                                   else 0) | (err << 9)
              )
              rid(e).fold(p.int(-1))(p.wideString)
            }
          )
        )
      }
    yield opts -> setup
