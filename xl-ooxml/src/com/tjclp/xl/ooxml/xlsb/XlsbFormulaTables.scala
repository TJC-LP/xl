package com.tjclp.xl.ooxml.xlsb

import java.util.Locale

import cats.syntax.all.*
import com.tjclp.xl.addressing.{ARef, SheetName}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.workbooks.DefinedName

/**
 * Workbook lookup tables used by formula tokens. XTI indices are positions in BrtExternSheet; their
 * supplier indices count every SupBook, including add-ins and the current workbook.
 */
private[xl] final case class XlsbFormulaTables(
  suppliers: Vector[XlsbFormulaTables.Supplier] = Vector.empty,
  xtis: Vector[XlsbFormulaTables.Xti] = Vector.empty,
  names: Vector[XlsbFormulaTables.Name] = Vector.empty,
  placeholders: Map[Int, Vector[String]] = Map.empty,
  linked: Map[String, XlsbExternalNames.Symbols] = Map.empty
):
  import XlsbFormulaTables.*

  private lazy val globalSelfNames = names.iterator.zipWithIndex.collect {
    case (n, i) if n.scope < 0 => (i + 1) -> ("[0]!" + n.name)
  }.toMap

  def record(r: Biff12.Record): XLResult[XlsbFormulaTables] = r.kind match
    case 357 => Right(copy(suppliers = suppliers :+ Supplier.Self))
    case 358 => Right(copy(suppliers = suppliers :+ Supplier.CurrentSheet))
    case 667 => Right(copy(suppliers = suppliers :+ Supplier.Addin))
    case 355 => r.string(0, 255).map(id => copy(suppliers = suppliers :+ Supplier.External(id)))
    case 361 =>
      val supplier = suppliers.size - 1
      suppliers.lastOption match
        case Some(Supplier.Addin | Supplier.CurrentSheet) =>
          r.string(0, 255)
            .map(n =>
              copy(placeholders =
                placeholders.updated(supplier, placeholders.getOrElse(supplier, Vector.empty) :+ n)
              )
            )
        case _ => Left(r.invalid("external placeholder name has no supporting link"))
    case 362 =>
      r.int(0).flatMap { n =>
        if n < 0 || n >= 65536 || r.payloadSize != 4 + n * 12 then
          Left(r.invalid("invalid XTI table size"))
        else
          (0 until n).toVector
            .traverse { i =>
              val off = 4 + i * 12
              for
                supplier <- r.int(off)
                first <- r.int(off + 4)
                last <- r.int(off + 8)
              yield Xti(supplier, first, last)
            }
            .map(xs => copy(xtis = xtis ++ xs))
      }
    case 39 => readName(r).map(n => copy(names = names :+ n))
    case _ => Right(this)

  def context(
    tabs: Vector[XlsbParts.Tab],
    tabIndex: Int,
    externalTabs: Map[String, Vector[String]]
  ): XlsbFormula.Context =
    def qualifier(sheetNames: Vector[String], first: Int, last: Int): Option[String] =
      for
        from <- sheetNames.lift(first)
        to <- sheetNames.lift(last)
      yield if first == last then from else from + ":" + to

    val localNames = tabs.map(_.name.value)
    val externalNumbers =
      suppliers.collect { case Supplier.External(rid) => rid }.zipWithIndex.toMap
    val sheetIndex = xtis.zipWithIndex.flatMap { (x, i) =>
      suppliers
        .lift(x.supplier)
        .flatMap {
          case Supplier.Self => qualifier(localNames, x.first, x.last)
          case Supplier.CurrentSheet => localNames.lift(tabIndex)
          case Supplier.External(rid) =>
            for
              external <- externalTabs.get(rid)
              n <- externalNumbers.get(rid)
              s <- qualifier(external, x.first, x.last)
            yield s"[${n + 1}]$s"
          case Supplier.Addin => None
        }
        .map(i -> _)
    }.toMap
    val shadowed = names.iterator
      .filter(_.scope == tabIndex)
      .filter(_.scope >= 0)
      .map(_.name.toLowerCase(Locale.ROOT))
      .toSet
    val nameIndex = names.zipWithIndex.flatMap { (n, i) =>
      if n.scope < 0 && shadowed(n.name.toLowerCase(Locale.ROOT)) then
        Some((i + 1) -> ("[0]!" + n.name))
      else if n.scope < 0 || n.scope == tabIndex then Some((i + 1) -> n.name)
      else
        localNames.lift(n.scope).map(s => (i + 1) -> (SheetName.quoteForFormula(s) + "!" + n.name))
    }.toMap
    val selfGlobal = xtis.zipWithIndex.collect {
      case (x, i)
          if suppliers.lift(x.supplier).contains(Supplier.Self) && x.first == -2 && x.last == -2 =>
        i
    }.toSet
    // PtgNameX through the current workbook qualifies a local name by sheet and a global name
    // by the OOXML workbook index [0]. Share the dictionary across equivalent self XTIs.
    val selfNames =
      if selfGlobal.isEmpty then globalSelfNames
      else
        globalSelfNames ++ names.iterator.zipWithIndex.flatMap { (n, j) =>
          localNames
            .lift(n.scope)
            .map(s => (j + 1) -> (SheetName.quoteForFormula(s) + "!" + n.name))
        }
    val externalNames = xtis.zipWithIndex.flatMap { (x, i) =>
      val addin = suppliers.lift(x.supplier).contains(Supplier.Addin)
      placeholders.getOrElse(x.supplier, Vector.empty).zipWithIndex.map { (s, j) =>
        (i, j + 1) -> (if addin then XlsbCalculation.addinName(s) else s)
      }
    }.toMap
    val externalBooks = xtis.zipWithIndex.flatMap { (x, i) =>
      suppliers.lift(x.supplier).flatMap {
        case Supplier.External(rid) => externalNumbers.get(rid).map(n => i -> (n + 1))
        case _ => None
      }
    }.toMap
    val definitions = linked.flatMap((rid, n) => externalNumbers.get(rid).map(i => (i + 1) -> n))
    val global = xtis.zipWithIndex.collect {
      case (x, i) if externalBooks.contains(i) && x.first == -2 && x.last == -2 => i
    }.toSet
    // -1 is a missing sheet endpoint; -2 instead identifies workbook-level scope.
    // An unrecognized supporting link remains distinct from an explicitly dead target.
    val deleted = xtis.zipWithIndex.collect {
      case (x, i)
          if (x.first == -1 || x.last == -1) &&
            suppliers.lift(x.supplier).exists {
              case Supplier.Self | Supplier.External(_) => true; case _ => false
            } =>
        i
    }.toSet
    XlsbFormula.Context(
      sheetIndex,
      nameIndex,
      externalNames,
      externalBooks = externalBooks,
      externalDefinitions = definitions,
      externalBookScopes = global,
      selfGlobalXtis = selfGlobal,
      selfNames = selfNames,
      deletedXtis = deleted
    )

  def definitions(
    tabs: Vector[XlsbParts.Tab],
    externalTabs: Map[String, Vector[String]],
    tables: Map[Int, XlsbFormula.Table] = Map.empty
  ): XLResult[Vector[DefinedName]] =
    val contexts = names.iterator
      .map(_.scope)
      .toSet
      .map(scope =>
        scope -> context(tabs, scope, externalTabs)
          .copy(tables = tables, currentSheet = tabs.lift(scope).map(_.name.value))
      )
      .toMap
    names
      .traverse { n =>
        if n.scope < -1 || n.scope >= tabs.length then
          Left(XLError.InvalidWorkbook(s"invalid local sheet for name ${n.name}"))
        else if n.futurePlaceholder then Right(Some(DefinedName(n.name, "#NAME?", hidden = true)))
        else
          val expression: XLResult[Option[String]] =
            if n.formula.isEmpty then Right(Some(""))
            else
              XlsbFormula
                .decode(n.formula.toArray, ARef.from0(0, 0), contexts(n.scope), shared = true)
                .map {
                  case XlsbFormula.Decoded.Expression(text, _) => Some(text)
                  case _ => None // Raw BrtName remains in the original workbook part.
                }
          expression.map(
            _.map(text =>
              DefinedName(
                n.name,
                text,
                Option.when(n.scope >= 0)(n.scope),
                (n.flags & 1) != 0,
                n.comment,
                function = (n.flags & 8) != 0,
                vbProcedure = (n.flags & 4) != 0,
                xlm = (n.flags & 2) != 0,
                functionGroupId = Option.when((n.flags & 8) != 0)((n.flags >>> 6 & 0x1ff).toLong),
                shortcutKey = Option.when(n.key != 0)(n.key.toChar.toString),
                publishToServer = (n.flags & 0x8000) != 0,
                workbookParameter = (n.flags & 0x10000) != 0
              )
            )
          )
      }
      .map(_.flatten)

private[xl] object XlsbFormulaTables:
  /** Sheet names in a binary External Link part. The relational target stays inside the ZIP. */
  def externalTabNames(path: String, bytes: Array[Byte]): XLResult[Vector[String]] =
    Biff12.fold(path, bytes, 360, 588, Vector.empty[String]) { (names, r) =>
      if r.kind != 359 then Right(names)
      else
        for
          count <- r.int(0)
          _ <- Either.cond(
            count >= 0 && count < 65535 && count <= (r.payloadSize - 4) / 4,
            (),
            r.invalid("invalid external sheet count")
          )
          result <- (0 until count).toVector.foldM((4, Vector.empty[String])) {
            case ((off, entries), _) =>
              r.string(off, 31).map(s => (off + 4 + s.length * 2, entries :+ s))
          }
          _ <- Either.cond(result._1 == r.payloadSize, (), r.invalid("trailing sheet names"))
        yield result._2
    }

  enum Supplier:
    case Self, CurrentSheet, Addin
    case External(relationshipId: String)
  final case class Xti(supplier: Int, first: Int, last: Int)
  final case class Name(
    name: String,
    scope: Int,
    flags: Int,
    key: Int,
    formula: Vector[Byte],
    comment: Option[String],
    futurePlaceholder: Boolean = false
  )

  private def readName(r: Biff12.Record): XLResult[Name] =
    for
      flags <- r.int(0)
      key <- r.byte(4)
      scope <- r.int(5)
      name <- r.string(9, 255)
      start = 13 + name.length * 2
      codeLength <- r.int(start)
      _ <- Either.cond(
        codeLength >= 0 && codeLength <= XlsbFormula.maxTokens,
        (),
        r.invalid("invalid defined-name token length")
      )
      extraOffset = start + 4 + codeLength
      extraLength <- r.int(extraOffset)
      _ <- Either.cond(
        extraLength >= 0 && extraLength <= r.payloadSize - extraOffset - 4,
        (),
        r.invalid("invalid defined-name ancillary length")
      )
      end = extraOffset + 4 + extraLength
      commentSize <- r.int(end)
      comment <- if commentSize == -1 then Right(None) else r.string(end, 255).map(Some(_))
      // Built-in names are stored without the XML spelling's _xlnm. prefix.
      canonical = if (flags & 32) != 0 && !name.startsWith("_xlnm.") then "_xlnm." + name else name
      payload = r.payloadBytes
      raw = if codeLength == 0 then Vector.empty else payload.slice(start, end).toVector
      // BrtName uses procedure bits for registered future functions (§2.4.718). Excel-derived
      // files also occur with fCalcExp set on this constant error expression. The reserved
      // spelling, declaration bit, scope, token, and five null strings identify the placeholder.
      future = name.regionMatches(true, 0, "_xlfn.", 0, 6) &&
        (flags & 0x3ffff & ~0x10) == XlsbCalculation.futureFlags && scope == -1 && key == 0 &&
        raw == XlsbCalculation.futureError && payload.length - end == 20 &&
        payload.view.drop(end).forall(_ == -1)
    yield Name(canonical, scope, flags, key, raw, comment, future)
