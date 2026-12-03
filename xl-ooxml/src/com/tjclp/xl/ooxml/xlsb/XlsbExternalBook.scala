package com.tjclp.xl.ooxml.xlsb

import scala.collection.mutable
import scala.util.boundary, boundary.break
import scala.xml.{Elem, NamespaceBinding, Null, PrefixedAttribute, TopScope}
import cats.syntax.all.*

import com.tjclp.xl.addressing.{ARef, Column, Row}
import com.tjclp.xl.cells.{CellError, CellValue}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XmlUtil

/** Cross-format representation of an external workbook and its last known worksheet values. */
private[xl] final case class XlsbExternalBook(
  id: String,
  tabs: Vector[String],
  caches: Vector[XlsbExternalBook.Cache],
  unknown: Vector[String],
  names: Vector[XlsbExternalNames.Name] = Vector.empty,
  dde: Option[XlsbDdeLink] = None
):
  import XlsbExternalBook.*

  def symbols: XlsbExternalNames.Symbols =
    dde.fold(XlsbExternalNames.Symbols(tabs, names.map(n => n.spelling -> n.scope)))(d =>
      XlsbExternalNames.Symbols(Vector.empty, d.items.map(i => i.name -> None), dde = true)
    )

  def xml: Elem = dde.fold(workbookXml)(_.xml)

  private def workbookXml: Elem =
    val table =
      if caches.isEmpty then Seq.empty
      else
        Seq(<sheetDataSet>{
          caches.map { cache =>
            <sheetData sheetId={cache.sheet.toString} refreshError={
              if cache.refreshError then "1" else "0"
            }>{
              cache.rows.map { (row, cells) =>
                <row r={(row + 1).toString}>{
                  cells.map { (col, value) =>
                    val (typ, text) = value match
                      case CellValue.Text(s) => ("str", Some(s))
                      case CellValue.Bool(b) => ("b", Some(if b then "1" else "0"))
                      case CellValue.Number(n) => ("n", Some(n.toString))
                      case CellValue.Error(e) => ("e", Some(e.toExcel))
                      case _ => ("n", None)
                    <cell r={ARef.from0(col, row).toA1} t={typ}>{
                      text.map(s => <v>{s}</v>).toList
                    }</cell>
                  }
                }</row>
              }
            }</sheetData>
          }
        }</sheetDataSet>)
    val definitions =
      Option.when(names.nonEmpty)(<definedNames>{names.map(_.xml)}</definedNames>).toList
    val children = <sheetNames>{
      tabs.map(s => <sheetName val={s}/>)
    }</sheetNames> +: (definitions ++ table)
    <externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id={
      id
    }>{children}</externalBook></externalLink>

  def binary: XLResult[Array[Byte]] = dde.fold(workbookBinary)(d => Right(d.binary))

  private def workbookBinary: XLResult[Array[Byte]] = boundary:
    Right(Biff12Out.encode { out =>
      out.record(360, Biff12Out.encode { p => p.short(0); p.wideString(id); p.int(-1) })
      out.record(359, Biff12Out.encode { p => p.int(tabs.size); tabs.foreach(p.wideString) })
      names.foreach(_.write(out))
      caches.foreach { cache =>
        out.record(
          363,
          Biff12Out.encode { p => p.int(cache.sheet); p.byte(if cache.refreshError then 1 else 0) }
        )
        cache.rows.foreach { (row, cells) =>
          out.record(366, Biff12Out.encode(_.int(row)))
          cells.foreach { (col, v) =>
            def cell(k: Int)(f: Biff12Out => Unit): Unit =
              out.record(k, Biff12Out.encode(p => { p.int(col); f(p) }))
            v match
              case CellValue.Empty => cell(367)(_ => ())
              case CellValue.Number(n) if n.toDouble.isFinite => cell(368)(_.double(n.toDouble))
              case CellValue.Bool(b) => cell(369)(_.byte(if b then 1 else 0))
              case CellValue.Error(e) =>
                cell(370)(
                  _.byte(
                    XlsbWriter.errorCodes.getOrElse(
                      e,
                      break(Left(XLError.InvalidWorkbook("unrepresentable external error")))
                    )
                  )
                )
              case CellValue.Text(s) if s.length <= 32767 => cell(371)(_.wideString(s))
              case _ => break(Left(XLError.InvalidWorkbook("unrepresentable external cell cache")))
          }
        }
        out.record(364)
      }
      out.record(588)
    })

private[xl] object XlsbExternalBook:
  final case class Cache(
    sheet: Int,
    refreshError: Boolean,
    rows: Vector[(Int, Vector[(Int, CellValue)])]
  )

  def fromXml(path: String, root: Elem): XLResult[XlsbExternalBook] =
    root.child.collect { case e: Elem => e } match
      case Seq(d) if d.label == "ddeLink" =>
        XlsbDdeLink
          .fromXml(path, d)
          .map(link =>
            XlsbExternalBook("", Vector.empty, Vector.empty, Vector.empty, dde = Some(link))
          )
      case _ => workbookFromXml(path, root)

  private def workbookFromXml(path: String, root: Elem): XLResult[XlsbExternalBook] =
    def attr(e: scala.xml.Node, name: String): String = e.attribute(name).fold("")(_.text)
    def invalid(s: String) = XLError.ParseError(path, s)
    (root \ "externalBook").headOption
      .toRight(invalid("unsupported external link type"))
      .flatMap { b =>
        val unsupported = b.child.collect {
          case e: Elem if !Set("sheetNames", "sheetDataSet", "definedNames")(e.label) => e.label
        }.toVector ++
          root.child.collect { case e: Elem if e.label != "externalBook" => e.label }
        val tabs = (b \ "sheetNames" \ "sheetName").map(attr(_, "val")).toVector
        for
          id <- b
            .attribute(XmlUtil.nsRelationships, "id")
            .map(_.text)
            .filter(_.nonEmpty)
            .toRight(invalid("missing externalBook relationship"))
          definitions <- (b \ "definedNames" \ "definedName")
            .collect { case n: Elem => n }
            .toVector
            .traverse(XlsbExternalNames.fromXml(_, tabs))
          caches <- (b \ "sheetDataSet" \ "sheetData").toVector.traverse { t =>
            for
              k <- attr(t, "sheetId").toIntOption
                .filter(tabs.indices.contains)
                .toRight(invalid("external cache sheet index"))
              rows <- (t \ "row").toVector.traverse { row =>
                for
                  row1 <- attr(row, "r").toIntOption
                    .filter(i => i > 0 && i <= Row.MaxIndex0 + 1)
                    .toRight(invalid("invalid external row"))
                  cells <- (row \ "cell").toVector.traverse { cell =>
                    val typ = attr(cell, "t")
                    val value = (cell \ "v").headOption.map(_.text)
                    for
                      ref <- ARef.parse(attr(cell, "r")).left.map(invalid)
                      _ <- Either.cond(
                        ref.row.index1 == row1,
                        (),
                        invalid("inconsistent external cell coordinate")
                      )
                      v <- value match
                        case None => Right(CellValue.Empty)
                        case Some(s) if typ == "str" => Right(CellValue.Text(s))
                        case Some(s) if typ == "b" && Set("0", "1", "true", "false")(s) =>
                          Right(CellValue.Bool(s == "1" || s == "true"))
                        case Some(s) if typ == "e" =>
                          CellError.parse(s).left.map(invalid).map(CellValue.Error.apply)
                        case Some(s) if typ == "n" || typ == "" =>
                          // The cache holds a binary64 value; Excel spells it with up to
                          // 17 digits. Keep the value the BIFF12 record will store.
                          scala.util
                            .Try(BigDecimal(s).toDouble)
                            .toOption
                            .filter(_.isFinite)
                            .map(d => CellValue.Number(BigDecimal.decimal(d)))
                            .toRight(invalid("invalid external number"))
                        case _ => Left(invalid(s"unsupported external cell type $typ"))
                    yield ref.col.index0 -> v
                  }
                yield row1 - 1 -> cells
              }
            yield Cache(k, Set("1", "true")(attr(t, "refreshError")), rows)
          }
        yield XlsbExternalBook(
          id,
          tabs,
          caches,
          unsupported ++ definitions.flatMap(_._2),
          definitions.map(_._1)
        )
      }

  def fromBinary(path: String, bytes: Array[Byte]): XLResult[XlsbExternalBook] =
    val tables = Vector.newBuilder[Cache]
    val other = mutable.LinkedHashSet.empty[String]
    val names = new XlsbExternalNames.Reader(path)
    var id = ""
    var dde = Option.empty[XlsbDdeLink.Reader]
    var tabs = Vector.empty[String]
    var sheet = -1
    var failed = false
    var row = -1
    val rows = mutable.LinkedHashMap.empty[Int, Vector[(Int, CellValue)]]
    Biff12
      .fold(path, bytes, 360, 588, ()) { (_, r) =>
        r.kind match
          case 360 =>
            for
              t <- r.byte(0)
              hi <- r.byte(1)
              _ <- (t, hi) match
                case (0, 0) => r.string(2, 255).map(s => id = s)
                case (1, 0) => XlsbDdeLink.start(r).map(d => dde = Some(d))
                case _ => Left(r.invalid("unsupported external link type"))
            yield ()
          case _ if dde.isDefined => dde.fold[XLResult[Unit]](Right(()))(_.accept(r))
          case 359 =>
            r.int(0).flatMap { n =>
              if n < 0 || n > 65535 then Left(r.invalid("invalid sheet count"))
              else
                (0 until n).toVector
                  .foldM(4 -> Vector.empty[String]) { case ((offset, found), _) =>
                    r.string(offset, 31).map(s => (offset + 4 + 2 * s.length) -> (found :+ s))
                  }
                  .map(v => tabs = v._2)
            }
          case 577 | 585 | 586 | 587 => names.accept(r, tabs)
          case 363 =>
            for
              i <- r.int(0)
              flags <- r.byte(4)
              _ <- Either.cond(
                tabs.indices.contains(i) && sheet < 0,
                (),
                r.invalid("invalid external cache")
              )
            yield { sheet = i; failed = (flags & 1) != 0; rows.clear(); row = -1 }
          case 364 if sheet >= 0 =>
            tables += Cache(sheet, failed, rows.toVector); sheet = -1; Right(())
          case 366 if sheet >= 0 =>
            r.int(0)
              .flatMap(i =>
                Either.cond(
                  i > row && i <= Row.MaxIndex0, {
                    row = i; rows.update(i, Vector.empty)
                  },
                  r.invalid("invalid cached row")
                )
              )
          case k if k >= 367 && k <= 371 =>
            for
              col <- r.int(0)
              _ <- Either.cond(
                row >= 0 && sheet >= 0 && col >= 0 && col <= Column.MaxIndex0,
                (),
                r.invalid("invalid cached cell")
              )
              v <- k match
                case 367 => Right(CellValue.Empty)
                case 368 =>
                  r.double(4)
                    .flatMap(n => Either.cond(n.isFinite, n, r.invalid("invalid external number")))
                    .map(n => CellValue.Number(BigDecimal.decimal(n)))
                case 369 => r.byte(4).map(i => CellValue.Bool(i != 0))
                case 370 =>
                  r.byte(4)
                    .flatMap(i =>
                      XlsbWriter.errorCodes
                        .find(_._2 == i)
                        .map(p => CellValue.Error(p._1))
                        .toRight(r.invalid("unknown error"))
                    )
                case _ => r.string(4, 32767).map(CellValue.Text.apply)
            yield rows.update(row, rows(row) :+ (col -> v))
          case 588 => Right(())
          case k => other += s"external workbook record $k"; Right(())
      }
      .flatMap(_ => names.finish())
      .map(_ =>
        XlsbExternalBook(
          id,
          tabs,
          tables.result(),
          other.toVector ++ names.unknown,
          names.records,
          dde.map(_.result)
        )
      )
