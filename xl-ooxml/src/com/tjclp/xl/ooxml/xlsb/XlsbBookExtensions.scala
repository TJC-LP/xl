package com.tjclp.xl.ooxml.xlsb

import scala.xml.{Elem, Node}
import com.tjclp.xl.addressing.CellRange
import com.tjclp.xl.error.{XLError, XLResult}

/**
 * Workbook extensions shared by the two dialects. Workbook locations are stored as text and never
 * resolved or opened. Revision pointers describe the originating Excel runtime session.
 */
private[xl] object XlsbBookExtensions:
  private val mc = "http://schemas.openxmlformats.org/markup-compatibility/2006"
  private val x15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
  private val x15ac = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"
  private val trackingUri = "{140A7094-0E35-4892-8432-C4D2E57EDEB5}"
  private val calcNs = "http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures"
  private val calcUri = "{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}"
  final case class Values(
    path: Option[String] = None,
    chartTracking: Option[Boolean] = None,
    calcFeatures: Vector[String] = Vector.empty,
    web: Option[XlsbWebPublishing.Settings] = None,
    image: Option[XlsbImageOptions.Settings] = None,
    compatibility: Option[XlsbCompatibilityVersion.Settings] = None,
    embeddedRange: Option[CellRange] = None
  )

  private def children(n: Node) = n.child.collect { case e: Elem => e }.toVector
  private def abs(e: Elem): Boolean =
    e.namespace == x15ac && e.label == "absPath" && e.attribute("url").isDefined
  private def tracker(e: Elem): Boolean = e.namespace == x15 && e.label == "workbookPr"
  private def tracking(e: Elem): Boolean =
    e.label == "ext" && (e \@ "uri").equalsIgnoreCase(trackingUri) && children(
      e
    ).nonEmpty && children(e).forall(tracker)
  private def calculation(e: Elem): Boolean =
    def feature(child: Elem): Boolean =
      child.namespace == calcNs && child.label == "feature" && child.attribute("name").isDefined &&
        child.attributes.asAttrMap.keySet == Set("name") && children(child).isEmpty
    e.label == "ext" && (e \@ "uri").equalsIgnoreCase(calcUri) && (children(e) match
      case Vector(list) =>
        list.namespace == calcNs && list.label == "calcFeatures" && list.attributes.isEmpty &&
        children(list).nonEmpty && children(list).forall(feature)
      case _ => false)
  private def choice(e: Elem): Boolean =
    e.namespace == mc && e.label == "Choice" && children(e).size == 1 && children(e).forall(abs)

  private def embedded(e: Elem): Option[CellRange] =
    if e.label == "oleSize" && children(e).isEmpty && e.attributes.asAttrMap.keySet == Set("ref")
    then CellRange.parse(e \@ "ref").toOption.map(r => CellRange(r.start, r.end))
    else None

  def recognizedXml(e: Elem): Boolean = e.label match
    // MS-XLSX 2.4.72 directs applications other than Excel to omit its runtime revision pointer.
    case "revisionPtr" if e.namespace == XlsbStyleUids.ns => true
    case "AlternateContent" if e.namespace == mc =>
      children(e).exists(choice) && children(e).forall(c =>
        choice(c) || (c.namespace == mc && c.label == "Fallback" && children(c).isEmpty)
      )
    case "oleSize" => embedded(e).nonEmpty
    case "webPublishing" => XlsbWebPublishing.fromXml(e).isDefined
    case "extLst" =>
      children(e).nonEmpty && children(e).forall(ext =>
        tracking(ext) || calculation(ext) || XlsbImageOptions
          .fromXml(ext)
          .nonEmpty || XlsbCompatibilityVersion.fromXml(ext).nonEmpty
      )
    case _ => false

  def fromXml(root: Elem): XLResult[Values] =
    val embeddedRanges = children(root).flatMap(embedded)
    val web = children(root).filter(_.label == "webPublishing").flatMap(XlsbWebPublishing.fromXml)
    val locations = children(root)
      .filter(e => e.namespace == mc && e.label == "AlternateContent")
      .flatMap(children)
      .filter(choice)
      .flatMap(children)
      .map(_ \@ "url")
    val extensions = children(root).filter(_.label == "extLst").flatMap(children)
    val images = extensions.flatMap(XlsbImageOptions.fromXml)
    val versions = extensions.flatMap(XlsbCompatibilityVersion.fromXml)
    val flags = extensions
      .filter(tracking)
      .flatMap(children)
      .map(e => e.attribute("chartTrackingRefBase").fold("false")(_.text))
    val groups = extensions.filter(calculation)
    val features = groups.flatMap(children).flatMap(children).map(_ \@ "name")
    if Seq(
        locations.size,
        flags.size,
        groups.size,
        web.size,
        images.size,
        versions.size,
        embeddedRanges.size
      ).exists(
        _ > 1
      )
    then Left(XLError.InvalidWorkbook("duplicate workbook extension"))
    else
      val trackingValue: XLResult[Option[Boolean]] = flags.headOption match
        case Some("1" | "true") => Right(Some(true))
        case Some("0" | "false") => Right(Some(false))
        case None => Right(None)
        case _ => Left(XLError.InvalidWorkbook("invalid chartTrackingRefBase flag"))
      trackingValue.map(flag =>
        Values(
          locations.headOption,
          flag,
          features,
          web.headOption,
          images.headOption,
          versions.headOption,
          embeddedRanges.headOption
        )
      )

  def fromBinary(path: String, bytes: Array[Byte]): XLResult[Values] =
    type Reading = (Values, Option[Vector[String]])
    Biff12
      .foldWithContext[Reading](path, bytes, (Values(), None)) { case ((v, pending), r, blocks) =>
        r.kind match
          case 5135 if XlsbCompatibilityVersion.owns(blocks) =>
            if v.compatibility.nonEmpty then
              Left(r.invalid("duplicate workbook compatibility version"))
            else
              XlsbCompatibilityVersion.read(r).map(s => v.copy(compatibility = Some(s)) -> pending)
          case 549 if blocks.isEmpty =>
            if v.embeddedRange.isDefined || r.payloadSize != 16 then
              Left(r.invalid("invalid embedded workbook range"))
            else
              XlsbSheetObjects
                .range(r, 0)
                .map(range => v.copy(embeddedRange = Some(range)) -> pending)
          case 553 if blocks.isEmpty =>
            XlsbWebPublishing.read(r).map(s => v.copy(web = Some(s)) -> pending)
          case 1117 if Biff12.excelBlock(blocks, 35) =>
            XlsbImageOptions.read(r).map(s => v.copy(image = Some(s)) -> pending)
          case 2071 if Biff12.excelBlock(blocks, 37) =>
            r.string(0, 32767).map(s => v.copy(path = Some(s)) -> pending)
          case 2091 if Biff12.excelBlock(blocks, 35) =>
            r.byte(if r.payloadSize >= 5 then 4 else 0)
              .map(b => v.copy(chartTracking = Some((b & 1) != 0)) -> pending)
          case 5095 if Biff12.excelBlock(blocks, 35) =>
            if pending.nonEmpty || v.calcFeatures.nonEmpty then
              Left(r.invalid("duplicate calculation features"))
            else Right(v -> Some(Vector.empty))
          case 5097 if Biff12.excelBlock(blocks, 35) =>
            for
              prior <- pending.toRight(r.invalid("calculation feature outside its list"))
              blank <- r.int(0)
              _ <- Either.cond(blank == 0, (), r.invalid("invalid calculation feature FRTBlank"))
              name <- r.string(4, 0)
              _ <- Either.cond(
                r.payloadSize == 8 + 2 * name.length,
                (),
                r.invalid("trailing calculation feature data")
              )
            yield v -> Some(prior :+ name)
          case 5096 if Biff12.excelBlock(blocks, 35) =>
            pending
              .filter(_.nonEmpty)
              .toRight(r.invalid("empty or missing calculation feature list"))
              .map(names => v.copy(calcFeatures = names) -> None)
          case _ => Right(v -> pending)
      }
      .flatMap {
        case (v, None) => Right(v)
        case _ => Left(XLError.ParseError(path, "unterminated calculation feature list"))
      }

  def toXml(root: Elem, v: Values): Elem =
    val withPath = v.path.fold(root) { url =>
      val item =
        <mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><mc:Choice Requires="x15"><x15ac:absPath xmlns:x15ac="http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac" url={
          url
        }/></mc:Choice></mc:AlternateContent>
      val at = root.child.indexWhere(n =>
        Set("workbookProtection", "bookViews", "sheets").contains(n.label)
      )
      root.copy(child = root.child.patch(if at < 0 then root.child.size else at, Seq(item), 0))
    }
    val tracker = v.chartTracking.toList.map { enabled =>
      <ext uri={
        trackingUri
      }><x15:workbookPr xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main" chartTrackingRefBase={
        if enabled then "1" else "0"
      }/></ext>
    }
    val features = Option.when(v.calcFeatures.nonEmpty) {
      <ext uri={
        calcUri
      }><xcalcf:calcFeatures xmlns:xcalcf="http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures">{
        v.calcFeatures.map(name => <xcalcf:feature name={name}/>)
      }</xcalcf:calcFeatures></ext>
    }
    val extensions =
      v.image.toList.map(XlsbImageOptions.xml) ++ tracker ++ features.toList ++ v.compatibility.map(
        XlsbCompatibilityVersion.xml
      )
    val withRange = v.embeddedRange.fold(withPath) { r =>
      val later = Set(
        "customWorkbookViews",
        "pivotCaches",
        "smartTagPr",
        "smartTagTypes",
        "webPublishing",
        "fileRecoveryPr",
        "webPublishObjects",
        "extLst"
      )
      val at = withPath.child.indexWhere(n => later(n.label))
      val item = (<oleSize ref={r.toA1}/>).copy(scope = withPath.scope)
      withPath.copy(child =
        withPath.child.patch(if at < 0 then withPath.child.size else at, Seq(item), 0)
      )
    }
    val withWeb = v.web.fold(withRange) { settings =>
      val at = withRange.child.indexWhere(n =>
        Set("fileRecoveryPr", "webPublishObjects", "extLst").contains(n.label)
      )
      withRange.copy(child =
        withRange.child.patch(
          if at < 0 then withRange.child.size else at,
          Seq(XlsbWebPublishing.xml(settings, withRange)),
          0
        )
      )
    }
    if extensions.isEmpty then withWeb
    else
      val at = withWeb.child.indexWhere(_.label == "extLst")
      if at < 0 then withWeb.copy(child = withWeb.child :+ <extLst>{extensions}</extLst>)
      else
        withWeb.child(at) match
          case e: Elem =>
            withWeb.copy(child = withWeb.child.updated(at, e.copy(child = e.child ++ extensions)))
          case _ => withWeb

  def toBinary(path: String, bytes: Array[Byte], v: Values): XLResult[Array[Byte]] =
    if v == Values() then Right(bytes)
    else
      final case class Positions(
        properties: Int = 0,
        calculation: Int = 0,
        web: Int = 0,
        end: Int = 0
      )
      Biff12
        .fold(path, bytes, 131, 132, Positions()) { (s, r) =>
          r.kind match
            case 131 | 128 | 153 => Right(s.copy(properties = r.endOffset))
            case 144 | 666 | 354 | 39 | 157 =>
              Right(s.copy(calculation = r.endOffset, web = r.endOffset))
            case 549 | 397 | 385 | 154 | 598 => Right(s.copy(web = r.endOffset))
            case 132 => Right(s.copy(end = r.frameOffset))
            case _ => Right(s)
        }
        .map { positions =>
          val end = positions.end
          val embeddedSize = v.embeddedRange.map { range =>
            val frame =
              Biff12Out.encode(_.record(549, Biff12Out.encode(XlsbWriter.writeRange(_, range))))
            XlsbRecordEdits.Replacement(positions.calculation, positions.calculation, frame)
          }
          val location = v.path.toList.toVector.map { text =>
            val frame = Biff12Out.encode { out =>
              out.record(37, Array[Byte](1, 0, 3, 15, 0, -128))
              out.record(2071, Biff12Out.encode(_.wideString(text))); out.record(38)
            }
            XlsbRecordEdits.Replacement(positions.properties, positions.properties, frame)
          }
          val images =
            v.image.map(s => XlsbRecordEdits.Replacement(end, end, XlsbImageOptions.frame(s)))
          val tracking = v.chartTracking.toList.toVector.map { on =>
            val frame = Biff12Out.encode { out =>
              out.record(35, Array[Byte](3, 15, 0, 0));
              out.record(2091, Array(if on then 1.toByte else 0.toByte)); out.record(36)
            }
            XlsbRecordEdits.Replacement(end, end, frame)
          }
          val calculation = Option.when(v.calcFeatures.nonEmpty) {
            val frame = Biff12Out.encode { out =>
              out.record(35, Array[Byte](0, 17, 0, 0))
              out.record(5095)
              v.calcFeatures.foreach { name =>
                out.record(
                  5097,
                  Biff12Out.encode { data =>
                    data.int(0)
                    data.wideString(name)
                  }
                )
              }
              out.record(5096)
              out.record(36)
            }
            XlsbRecordEdits.Replacement(end, end, frame)
          }
          val compatibility = v.compatibility
            .map(s => XlsbRecordEdits.Replacement(end, end, XlsbCompatibilityVersion.frame(s)))
          val web = v.web.map(s =>
            XlsbRecordEdits.Replacement(positions.web, positions.web, XlsbWebPublishing.frame(s))
          )
          XlsbRecordEdits.replace(
            bytes,
            (location ++ embeddedSize ++ web ++ images ++ tracking ++ calculation ++ compatibility)
              .sortBy(_.from)
          )
        }
