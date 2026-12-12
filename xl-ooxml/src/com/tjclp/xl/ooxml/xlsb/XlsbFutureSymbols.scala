package com.tjclp.xl.ooxml.xlsb

import java.util.Locale
import com.tjclp.xl.error.{XLError, XLResult}

/** Append callable/parameter declarations without moving existing PtgName or PtgNameX indices. */
private[xl] object XlsbFutureSymbols:
  def append(
    path: String,
    source: Array[Byte],
    expressions: IterableOnce[String]
  ): XLResult[(Array[Byte], XlsbParts.Book)] =
    appendScoped(path, source, expressions.iterator.map(-1 -> _))

  /** The scope is a zero-based physical tab index, or -1 for workbook scope. */
  def appendScoped(
    path: String,
    source: Array[Byte],
    expressions: IterableOnce[(Int, String)],
    linked: Map[String, XlsbExternalNames.Symbols] = Map.empty
  ): XLResult[(Array[Byte], XlsbParts.Book)] =
    XlsbParts.workbook(path, source, model = true).flatMap { book =>
      val existing = book.tables.names
        .groupMap(_.scope)(_.name.toUpperCase(Locale.ROOT))
        .view
        .mapValues(_.toSet)
        .toMap
      val addinIndex = book.tables.suppliers.indexOf(XlsbFormulaTables.Supplier.Addin)
      val declaredAddins = book.tables.placeholders
        .getOrElse(addinIndex, Vector.empty)
        .map(s => XlsbCalculation.addinName(s).toUpperCase(Locale.ROOT))
        .toSet
      val externalScopes = scala.collection.mutable.Set.empty[(Int, String)]
      val symbols = expressions.iterator
        .flatMap { (scope, expression) =>
          if expression.contains('[') && expression.contains('!') then
            externalScopes ++= XlsbExternalNames.qualifiers(expression)
          val declared = existing.getOrElse(-1, Set.empty) ++ existing.getOrElse(scope, Set.empty)
          XlsbCalculation.symbols(expression).filterNot { name =>
            val key = name.toUpperCase(Locale.ROOT)
            declared(key) || declaredAddins(key)
          }
        }
        .toVector
        .distinctBy(_.toUpperCase(Locale.ROOT))
      val declarations: XLResult[(Array[Byte], XlsbParts.Book)] =
        if symbols.isEmpty then Right(source -> book)
        else if symbols.exists(_.length > 255) then
          Left(XLError.InvalidWorkbook("XLSB formula identifier exceeds 255 code units"))
        else
          val (addins, names) = symbols.partition(XlsbCalculation.isAddin)
          var early = 0; var namesAt = 0; var placeholderAt = 0; var supplier = -1
          var table = Option.empty[Biff12.Record]
          Biff12
            .fold(path, source, 131, 132, ()) { (_, r) =>
              r.kind match
                case 144 | 666 => early = r.endOffset; namesAt = early
                case 354 | 39 => namesAt = r.endOffset
                case 357 | 358 | 667 | 355 =>
                  supplier += 1
                  if supplier == addinIndex then placeholderAt = r.endOffset
                case 361 if supplier == addinIndex => placeholderAt = r.endOffset
                case 362 => table = Some(r)
                case _ => ()
              Right(())
            }
            .flatMap { _ =>
              if early <= 0 then
                Left(XLError.ParseError(path, "missing insertion point for binary defined names"))
              else
                val cuts = Vector.newBuilder[XlsbRecordEdits.Replacement]
                def insert(position: Int, bytes: Array[Byte]): Unit =
                  cuts += XlsbRecordEdits.Replacement(position, position, bytes)
                if addins.nonEmpty then
                  val allocated = if addinIndex < 0 then book.tables.suppliers.size else addinIndex
                  val placeholderRecords = Biff12Out.encode { p =>
                    if addinIndex < 0 then p.record(667)
                    addins.foreach(n => p.record(361, Biff12Out.encode(_.wideString(n))))
                  }
                  def xti(p: Biff12Out): Unit = { p.int(allocated); p.int(-2); p.int(-2) }
                  table match
                    case None =>
                      insert(
                        early,
                        Biff12Out.encode { p =>
                          p.record(353); p.bytes(placeholderRecords)
                          p.record(362, Biff12Out.encode(q => { q.int(1); xti(q) })); p.record(354)
                        }
                      )
                    case Some(r) =>
                      val at = if addinIndex < 0 then r.frameOffset else placeholderAt
                      insert(at, placeholderRecords)
                      if !book.tables.xtis.exists(_.supplier == allocated) then
                        val payload = Biff12Out.encode { p =>
                          p.int(book.tables.xtis.size + 1); p.bytes(r.payloadBytes.drop(4)); xti(p)
                        }
                        cuts += XlsbRecordEdits.Replacement(
                          r.frameOffset,
                          r.endOffset,
                          Biff12Out.encode(_.record(362, payload))
                        )
                if names.nonEmpty then
                  insert(
                    namesAt,
                    Biff12Out
                      .encode(p =>
                        names.foreach(n => p.record(39, XlsbCalculation.symbolRecord(n)))
                      )
                  )
                val bytes =
                  XlsbRecordEdits.replace(source, cuts.result().sortBy(x => (x.from, x.until)))
                XlsbParts.workbook(path, bytes, model = true).map(bytes -> _)
            }
      declarations
        .flatMap((bytes, b) =>
          XlsbExternalNames.ensureScopes(path, bytes, b, externalScopes.toSet, linked)
        )
    }
