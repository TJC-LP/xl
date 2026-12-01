package com.tjclp.xl.ooxml.xlsb

import scala.xml.{Elem, Node}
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
  final case class Values(path: Option[String] = None, chartTracking: Option[Boolean] = None)

  private def children(n: Node) = n.child.collect { case e: Elem => e }.toVector
  private def abs(e: Elem): Boolean =
    e.namespace == x15ac && e.label == "absPath" && e.attribute("url").isDefined
  private def tracker(e: Elem): Boolean = e.namespace == x15 && e.label == "workbookPr"
  private def tracking(e: Elem): Boolean =
    e.label == "ext" && (e \@ "uri").equalsIgnoreCase(trackingUri) && children(
      e
    ).nonEmpty && children(e).forall(tracker)
  private def choice(e: Elem): Boolean =
    e.namespace == mc && e.label == "Choice" && children(e).size == 1 && children(e).forall(abs)

  def recognizedXml(e: Elem): Boolean = e.label match
    case "AlternateContent" if e.namespace == mc =>
      children(e).exists(choice) && children(e).forall(c =>
        choice(c) || (c.namespace == mc && c.label == "Fallback" && children(c).isEmpty)
      )
    case "extLst" => children(e).nonEmpty && children(e).forall(tracking)
    case _ => false

  def fromXml(root: Elem): XLResult[Values] =
    val locations = children(root)
      .filter(e => e.namespace == mc && e.label == "AlternateContent")
      .flatMap(children)
      .filter(choice)
      .flatMap(children)
      .map(_ \@ "url")
    val flags = children(root)
      .filter(_.label == "extLst")
      .flatMap(children)
      .filter(tracking)
      .flatMap(children)
      .map(e => e.attribute("chartTrackingRefBase").fold("false")(_.text))
    if locations.size > 1 || flags.size > 1 then
      Left(XLError.InvalidWorkbook("duplicate workbook extension"))
    else
      flags.headOption match
        case Some("1" | "true") => Right(Values(locations.headOption, Some(true)))
        case Some("0" | "false") => Right(Values(locations.headOption, Some(false)))
        case None => Right(Values(locations.headOption, None))
        case _ => Left(XLError.InvalidWorkbook("invalid chartTrackingRefBase flag"))

  def fromBinary(path: String, bytes: Array[Byte]): XLResult[Values] =
    Biff12.foldWithContext(path, bytes, Values()) { (v, r, blocks) =>
      r.kind match
        case 2071 if blocks == List(37) => r.string(0, 32767).map(s => v.copy(path = Some(s)))
        case 2091 if blocks == List(35) =>
          r.byte(if r.payloadSize >= 5 then 4 else 0)
            .map(b => v.copy(chartTracking = Some((b & 1) != 0)))
        case _ => Right(v)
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
    v.chartTracking.fold(withPath) { enabled =>
      val ext = <ext uri={
        trackingUri
      }><x15:workbookPr xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main" chartTrackingRefBase={
        if enabled then "1" else "0"
      }/></ext>
      val at = withPath.child.indexWhere(_.label == "extLst")
      if at < 0 then withPath.copy(child = withPath.child :+ <extLst>{ext}</extLst>)
      else
        withPath.child(at) match
          case e: Elem =>
            withPath.copy(child = withPath.child.updated(at, e.copy(child = e.child :+ ext)))
          case _ => withPath
    }

  def toBinary(path: String, bytes: Array[Byte], v: Values): XLResult[Array[Byte]] =
    if v == Values() then Right(bytes)
    else
      Biff12
        .fold(path, bytes, 131, 132, (0, 0)) { (s, r) =>
          r.kind match
            case 131 | 128 | 153 => Right(r.endOffset -> s._2)
            case 132 => Right(s._1 -> r.frameOffset)
            case _ => Right(s)
        }
        .map { (afterProperties, end) =>
          val location = v.path.toList.toVector.map { text =>
            val frame = Biff12Out.encode { out =>
              out.record(37, Array[Byte](1, 0, 3, 15, 0, -128))
              out.record(2071, Biff12Out.encode(_.wideString(text))); out.record(38)
            }
            XlsbRecordEdits.Replacement(afterProperties, afterProperties, frame)
          }
          val tracking = v.chartTracking.toList.toVector.map { on =>
            val frame = Biff12Out.encode { out =>
              out.record(35, Array[Byte](3, 15, 0, 0));
              out.record(2091, Array(if on then 1.toByte else 0.toByte)); out.record(36)
            }
            XlsbRecordEdits.Replacement(end, end, frame)
          }
          XlsbRecordEdits.replace(bytes, location ++ tracking)
        }
