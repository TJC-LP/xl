package com.tjclp.xl.ooxml.xlsb

import scala.xml.Elem
import com.tjclp.xl.error.XLResult

/** MS-XLSB 2.4.872 and the SpreadsheetML 2024 workbook compatibility extension. */
private[xl] object XlsbCompatibilityVersion:
  private val uri = "{D14903EA-33C4-47F7-8F05-3474C54BE107}"
  private val ns =
    "http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion"
  private val producer = Biff12.ProductVersion(2, 77, true)

  final case class Settings private[XlsbCompatibilityVersion] (warnBelow: Long, version: Long)

  def owns(blocks: List[Biff12.Extension]): Boolean = blocks match
    case block :: Nil => block.kind == 35 && block.targets == Vector(producer)
    case _ => false

  def fromXml(ext: Elem): Option[Settings] =
    def unsigned(text: String) = text.trim.toLongOption.filter(n => n >= 0 && n <= 0xffffffffL)
    for
      _ <- Option.when(
        ext.label == "ext" && (ext \@ "uri").equalsIgnoreCase(uri) &&
          ext.attributes.asAttrMap.keySet == Set("uri") && ext.text.trim.isEmpty
      )(())
      node <- ext.child.collect { case e: Elem => e }.toList match
        case e :: Nil if e.label == "version" && e.namespace == ns => Some(e)
        case _ => None
      if !node.child.exists(_.isInstanceOf[Elem]) &&
        node.attributes.asAttrMap.keySet.subsetOf(Set("warnBelowVersion", "setVersion"))
      lower <- unsigned(node.attribute("warnBelowVersion").fold("0")(_.text))
      version <- node.attribute("setVersion").flatMap(v => unsigned(v.text))
      if version >= lower
    yield Settings(lower, version)

  def read(r: Biff12.Record): XLResult[Settings] =
    for
      _ <- Either.cond(
        r.payloadSize == 12,
        (),
        r.invalid("invalid workbook compatibility record length")
      )
      blank <- r.int(0)
      _ <- Either.cond(blank == 0, (), r.invalid("invalid workbook compatibility FRT header"))
      lower <- r.int(4).map(Integer.toUnsignedLong)
      version <- r.int(8).map(Integer.toUnsignedLong)
      _ <- Either.cond(
        version >= lower,
        (),
        r.invalid("workbook compatibility version below warning threshold")
      )
    yield Settings(lower, version)

  def xml(s: Settings): Elem =
    <ext uri={
      uri
    }><xcv:version xmlns:xcv="http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion" warnBelowVersion={
      s.warnBelow.toString
    } setVersion={s.version.toString}/></ext>

  def frame(s: Settings): Array[Byte] = Biff12Out.encode { out =>
    out.record(35, Biff12Out.encode(_.int((producer.product << 16) | producer.version)))
    out.record(
      5135,
      Biff12Out.encode { fields =>
        fields.int(0)
        fields.int(s.warnBelow.toInt)
        fields.int(s.version.toInt)
      }
    )
    out.record(36)
  }
