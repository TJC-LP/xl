package com.tjclp.xl.ooxml.xlsb

import java.nio.{ByteBuffer, ByteOrder}
import scala.util.boundary, boundary.break
import cats.syntax.all.*
import com.tjclp.xl.addressing.{ARef, CellRange}
import com.tjclp.xl.charts.*
import com.tjclp.xl.error.{XLError, XLResult}

/** BIFF12 worksheet SPARKLINEGROUPS, including the FRT source formulas and destination cells. */
private[xl] object XlsbSparklines:
  val kinds: Set[Int] = Set(1041, 1042, 1043, 1056, 1057, 1058, 1059)
  private val bits = Vector(
    3 -> SparklineOption.Markers,
    4 -> SparklineOption.High,
    5 -> SparklineOption.Low,
    6 -> SparklineOption.First,
    7 -> SparklineOption.Last,
    8 -> SparklineOption.Negative,
    9 -> SparklineOption.DisplayAxis,
    10 -> SparklineOption.DisplayHidden,
    15 -> SparklineOption.RightToLeft
  )
  private val roles = SparklineColorRole.values.toVector
  private val origin = ARef.from0(0, 0)
  private def bad(path: String, why: String): XLError = XLError.ParseError(path, why)

  private def color(r: Biff12.Record, at: Int): XLResult[Option[SparklineColor]] =
    for
      flag <- r.byte(at); idx <- r.byte(at + 1); lo <- r.byte(at + 2); hi <- r.byte(at + 3);
      v <- r.int(at + 4)
      value <- (flag >>> 1) match
        case 0 => Right(None) // producer representation of an omitted XML color
        case 1 => Right(Some(SparklineInk.Indexed(idx)))
        case 2 =>
          Right(Some(SparklineInk.Rgb((v & 0xff00ff00) | ((v & 255) << 16) | ((v >>> 16) & 255))))
        case 3 if idx <= 11 => Right(Some(SparklineInk.Theme(idx)))
        case _ => Left(r.invalid("unknown sparkline color"))
    yield
      val n = (lo | (hi << 8)).toShort.toInt
      value.map(ink => SparklineColor(ink, n.toDouble / (if n < 0 then 32768 else 32767)))

  private def putColor(out: Biff12Out, c: Option[SparklineColor]): XLResult[Unit] =
    c match
      case None => Right(out.long(0))
      case Some(value) =>
        for
          _ <- Either.cond(
            value.tint.isFinite && value.tint >= -1 && value.tint <= 1,
            (),
            bad("sparkline", "invalid color tint")
          )
          fields <- value.ink match
            case SparklineInk.Rgb(argb) =>
              Right((5, 0, (argb & 0xff00ff00) | ((argb & 255) << 16) | ((argb >>> 16) & 255)))
            case SparklineInk.Indexed(i) if i >= 0 && i <= 255 => Right((2, i, 0))
            case SparklineInk.Theme(i) if i >= 0 && i <= 11 => Right((6, i, 0))
            case _ => Left(bad("sparkline", "invalid color index"))
        yield
          out.byte(fields._1); out.byte(fields._2)
          out.short(math.round(value.tint * (if value.tint < 0 then 32768 else 32767)).toInt);
          out.int(fields._3)

  private def verifyFormula(bytes: Array[Byte]): XLResult[Unit] =
    if bytes.length < 9 then Left(bad("sparkline", "missing range formula"))
    else
      val b = ByteBuffer.wrap(bytes).order(ByteOrder.LITTLE_ENDIAN)
      val token = (b.get(4) & 31) | 32
      val size = token match
        case 0x23 => 5
        case 0x39 => 7
        case 0x3a | 0x3c => 9
        case 0x3b | 0x3d => 15
        case _ => 0
      if size == 0 || b.getInt(0) != size || bytes.length != size + 8 then
        Left(
          XLError.UnsupportedCapability(
            "sparkline data reference",
            "a name or a single-sheet range",
            "Use a sheet-qualified row or column, or a defined name."
          )
        )
      else if token == 0x3b && b.getInt(7) != b
          .getInt(11) && (b.getShort(15) & 0x3fff) != (b.getShort(17) & 0x3fff)
      then Left(bad("sparkline", "data must lie in one row or one column"))
      else Right(())

  private def formula(
    header: XlsbFRTHeader.Header,
    at: ARef,
    ctx: XlsbFormula.Context
  ): XLResult[Option[String]] =
    header.formulas match
      case Vector() => Right(None)
      case Vector(f) =>
        val b = f.parsed.toArray
        for
          _ <- verifyFormula(b)
          decoded <- XlsbFormula.decode(b, at, ctx)
          expr <- decoded match
            case XlsbFormula.Decoded.Expression(s, _) => Right(Some(s))
            case _ => Left(bad("sparkline", "unresolved range formula"))
        yield expr
      case _ => Left(bad("sparkline", "multiple range formulas"))

  private def readSettings(r: Biff12.Record, ctx: XlsbFormula.Context): XLResult[SparklineGroup] =
    for
      h <- XlsbFRTHeader.read(r)
      _ <- Either.cond(
        h.refs.isEmpty && h.sqrefs.isEmpty && h.relId.isEmpty && r.payloadSize - h.dataOffset == 94,
        (),
        r.invalid("invalid sparkline group fields")
      )
      date <- formula(h, origin, ctx)
      p = h.dataOffset
      lo <- r.byte(p); hi <- r.byte(p + 1); flags = lo | (hi << 8)
      _ <- Either.cond(
        ((flags & 1) != 0) == date.isDefined,
        (),
        r.invalid("inconsistent sparkline date axis")
      )
      palette <- roles.zipWithIndex.traverse((role, i) =>
        color(r, p + 2 + i * 8).map(_.map(role -> _))
      )
      mx <- r.double(p + 66); mn <- r.double(p + 74); weight <- r.double(p + 82); k <- r.int(p + 90)
      kind <- SparklineType.values.lift(k).toRight(r.invalid("invalid sparkline type"))
      blanks <- SparklineEmptyCells.values
        .lift((flags >>> 1) & 3)
        .toRight(r.invalid("invalid empty cell mode"))
      _ <- Either.cond(
        weight.isFinite && weight >= 0 && weight <= 1584 && mx.isFinite && mn.isFinite,
        (),
        r.invalid("invalid sparkline scale or weight")
      )
      low <- limit(flags, 12, 14, mn); high <- limit(flags, 11, 13, mx)
    yield SparklineGroup(
      Vector.empty,
      kind,
      blanks,
      weight,
      low,
      high,
      date,
      bits.collect { case (i, v) if (flags & (1 << i)) != 0 => v }.toSet,
      palette.flatten.toMap
    )

  private def limit(
    flags: Int,
    individual: Int,
    group: Int,
    value: Double
  ): XLResult[SparklineLimit] =
    ((flags & (1 << individual)) != 0, (flags & (1 << group)) != 0) match
      case (true, false) => Right(SparklineLimit.Individual)
      case (false, true) => Right(SparklineLimit.Group)
      case (false, false) => Right(SparklineLimit.Custom(value))
      case _ => Left(bad("sparkline", "conflicting axis limits"))

  def read(
    path: String,
    bytes: Array[Byte],
    ctx: XlsbFormula.Context
  ): XLResult[Vector[SparklineGroup]] = boundary:
    def get[A](v: XLResult[A]): A = v.fold(e => break(Left(e)), identity)
    var open = false
    var list = false
    var current = Option.empty[SparklineGroup]
    var seen = Set.empty[ARef]
    val groups = Vector.newBuilder[SparklineGroup]
    get(Biff12.foldWithContext(path, bytes, ()) { (_, r, blocks) =>
      def reject(): Nothing = break(Left(r.invalid("unexpected sparkline record sequence")))
      if Biff12.excelBlock(blocks, 35) then
        r.kind match
          case 1058 if !open => open = true
          case 1041 if open && current.isEmpty => current = Some(get(readSettings(r, ctx)))
          case 1056 if current.isDefined && !list => list = true
          case 1043 if list =>
            val h = get(XlsbFRTHeader.read(r))
            if h.refs.nonEmpty || h.relId.nonEmpty || h.dataOffset != r.payloadSize then reject()
            val loc = h.sqrefs match
              case Vector(field) =>
                get(field.ranges(r)) match
                  case Vector(area) if area.start == area.end => area.start
                  case _ => reject()
              case _ => reject()
            if seen(loc) then reject()
            seen += loc
            val item = Sparkline(loc, get(formula(h, loc, ctx)))
            current = current.map(g => g.copy(sparklines = g.sparklines :+ item))
          case 1057 if list => list = false
          case 1042 if !list =>
            groups += current.filter(_.sparklines.nonEmpty).getOrElse(reject()); current = None
          case 1059 if open && current.isEmpty => open = false
          case k if kinds(k) => reject()
          case _ => ()
      else if r.kind == 3072 && current.isDefined && !list && (blocks match
          case a :: f :: Nil => a.kind == 37 && a.includesExcel && f.kind == 35 && f.includesExcel
          case _ => false)
      then current = current.map(_.copy(revisionUid = Some(get(XlsbStyleUids.text(r)))))
      Right(())
    })
    if open || list || current.isDefined then Left(bad(path, "unclosed sparkline group"))
    else Right(groups.result())

  def write(groups: Vector[SparklineGroup], ctx: XlsbFormula.Context): XLResult[Array[Byte]] =
    encode(groups, ctx, true)

  private def encode(
    groups: Vector[SparklineGroup],
    ctx: XlsbFormula.Context,
    envelope: Boolean
  ): XLResult[Array[Byte]] = boundary:
    def get[A](x: XLResult[A]): A = x.fold(e => break(Left(e)), identity)
    def encoded(text: Option[String], at: ARef) = get(
      text.traverse(s => XlsbFormula.encode(s, at, ctx).flatMap(b => verifyFormula(b).map(_ => b)))
    )
    val locations = groups.flatMap(_.sparklines.map(_.location))
    if locations.distinct.size != locations.size then
      break(Left(bad("sparkline", "duplicate destination cell")))
    Right(Biff12Out.encode { out =>
      if groups.nonEmpty then
        if envelope then out.record(35, Array[Byte](2, 14, 0, 0))
        out.record(1058)
        groups.foreach { g =>
          if g.sparklines.isEmpty || !g.lineWeight.isFinite || g.lineWeight < 0 || g.lineWeight > 1584
          then break(Left(bad("sparkline", "empty group or invalid line weight")))
          val header = get(XlsbFRTHeader.write(None, encoded(g.dates, origin)))
          val props = Biff12Out.encode { p =>
            p.bytes(header)
            var flags = (if g.dates.nonEmpty then 1 else 0) | (g.emptyCells.ordinal << 1)
            bits.foreach((i, v) => if g.options(v) then flags |= 1 << i)
            def bound(v: SparklineLimit, ind: Int, all: Int): Double = v match
              case SparklineLimit.Individual => flags |= 1 << ind; 0
              case SparklineLimit.Group => flags |= 1 << all; 0
              case SparklineLimit.Custom(n) if n.isFinite => n
              case _ => break(Left(bad("sparkline", "invalid custom axis bound")))
            val max = bound(g.maximum, 11, 13); val min = bound(g.minimum, 12, 14)
            p.short(flags); roles.foreach(role => get(putColor(p, g.colors.get(role))))
            p.double(max); p.double(min); p.double(g.lineWeight); p.int(g.kind.ordinal)
          }
          out.record(1041, props); out.bytes(get(XlsbStyleUids.prefixValue(g.revisionUid)));
          out.record(1056)
          g.sparklines.foreach { line =>
            out.record(
              1043,
              get(
                XlsbFRTHeader.write(
                  Some(CellRange(line.location, line.location)),
                  encoded(line.source, line.location)
                )
              )
            )
          }
          out.record(1057); out.record(1042)
        }
        out.record(1059)
        if envelope then out.record(36)
    })

  /**
   * Replace just the known collection. Records elsewhere in the source retain their bytes and
   * order, including unknown records sharing the same future-record envelope.
   */
  def patch(
    path: String,
    bytes: Array[Byte],
    before: Vector[SparklineGroup],
    after: Vector[SparklineGroup],
    ctx: XlsbFormula.Context
  ): XLResult[Array[Byte]] = boundary:
    if before == after || read(path, bytes, ctx).contains(after) then break(Right(bytes))
    def get[A](r: XLResult[A]): A = r.fold(e => break(Left(e)), identity)
    var blocks = List.empty[Biff12.Extension]
    var groupOwner = Option.empty[Biff12.Extension]
    var innerStart = 0; var innerEnd = 0; var firstPayload = 0; var closeStart = 0; var closeEnd = 0
    var beginsAtEnvelope = false
    var hasUnmodeled = false; var seenData = false
    var suffix = Option.empty[Int]; var endSheet = Option.empty[Int]; var firstRecord = true
    get(Biff12.foldFrames(path, bytes, ()) { (_, r) =>
      r.kind match
        case 35 | 37 =>
          val b = get(Biff12.readExtension(r))
          if blocks.isEmpty then
            firstPayload = r.endOffset; firstRecord = true
            if seenData && b.kind == 37 && suffix.isEmpty then suffix = Some(b.offset)
          blocks = b :: blocks
        case 36 | 38 =>
          blocks match
            case b :: tail if b.kind + 1 == r.kind =>
              if groupOwner.contains(b) && tail.isEmpty then
                closeStart = r.frameOffset; closeEnd = r.endOffset
              blocks = tail
            case _ => break(Left(r.invalid("mismatched sparkline envelope")))
        case 130 if blocks.isEmpty => endSheet = Some(r.frameOffset)
        case _ if blocks.isEmpty =>
          if r.kind == 146 then seenData = true
          if seenData then suffix = None
        case _ =>
          val excel = Biff12.excelBlock(blocks, 35)
          if seenData && firstRecord && blocks.size == 1 then
            if !(excel && Set(1054, 1135)(r.kind)) && suffix.isEmpty then
              suffix = blocks.headOption.map(_.offset)
            firstRecord = false
          if excel && r.kind == 1058 then
            if groupOwner.isDefined then break(Left(r.invalid("multiple sparkline collections")))
            groupOwner = blocks.headOption; innerStart = r.frameOffset
            // Remember if the containing FRT started immediately before the sparkline collection.
            beginsAtEnvelope = innerStart == firstPayload
          else if excel && r.kind == 1059 && groupOwner == blocks.headOption then
            innerEnd = r.endOffset
          else if groupOwner.isDefined && innerEnd == 0 && !kinds(r.kind) &&
            !(r.kind == 3072 && blocks.map(_.kind) == List(37, 35) && blocks.forall(
              _.includesExcel
            ))
          then hasUnmodeled = true
      Right(())
    })
    if blocks.nonEmpty then break(Left(bad(path, "unclosed worksheet extension envelope")))
    if hasUnmodeled then
      break(
        Left(
          XLError.UnsupportedCapability(
            "edit sparklines",
            path,
            "a sparkline group contains an unknown extension"
          )
        )
      )
    val change = groupOwner match
      case Some(b) if innerEnd > innerStart && closeEnd > 0 =>
        val onlyGroup = beginsAtEnvelope && innerEnd == closeStart
        if after.isEmpty && onlyGroup then
          XlsbRecordEdits.Replacement(b.offset, closeEnd, Array.emptyByteArray)
        else XlsbRecordEdits.Replacement(innerStart, innerEnd, get(encode(after, ctx, false)))
      case Some(_) => break(Left(bad(path, "incomplete sparkline collection")))
      case None =>
        val at = suffix.orElse(endSheet).getOrElse(break(Left(bad(path, "missing sheet end"))))
        XlsbRecordEdits.Replacement(at, at, get(write(after, ctx)))
    Right(XlsbRecordEdits.replace(bytes, Vector(change)))
