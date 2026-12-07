package com.tjclp.xl.ooxml.xlsb

import scala.xml.Elem

import com.tjclp.xl.error.XLResult

/** Excel 2010 workbook image and calculation settings (MS-XLSB 2.4.869, MS-XLSX 2.6.10). */
private[xl] object XlsbImageOptions:
  private val ns = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
  private val uri = "{79F54976-1DA5-4618-B147-4CDE4B953A38}"
  // The published enum lists the three resampling resolutions. Excel producers also use
  // 32767 for their high-fidelity setting, in both the binary and XML workbook records.
  private val resolutions = Set(96, 150, 220, 32767)
  private val attributes = Set("discardImageEditData", "defaultImageDpi", "accuracyVersion")

  final case class Settings private[XlsbImageOptions] (
    discardEdits: Boolean,
    dpi: Int,
    accuracy: Long
  )

  def fromXml(ext: Elem): Option[Settings] =
    def children(e: Elem) = e.child.collect { case n: Elem => n }.toVector
    for
      _ <- Option.when(ext.label == "ext" && (ext \@ "uri").equalsIgnoreCase(uri))(())
      node <- children(ext) match
        case Vector(e) if e.label == "workbookPr" && e.namespace == ns => Some(e)
        case _ => None
      if children(node).isEmpty && node.attributes.asAttrMap.keySet.subsetOf(attributes)
      discard <- node.attribute("discardImageEditData").fold("false")(_.text) match
        case "0" | "false" => Some(false)
        case "1" | "true" => Some(true)
        case _ => None
      dpi <- node.attribute("defaultImageDpi").fold("220")(_.text).toIntOption.filter(resolutions)
      accuracy <- node
        .attribute("accuracyVersion")
        .fold("0")(_.text)
        .toLongOption
        .filter(n => n >= 0 && n <= 0xffffffffL)
    yield Settings(discard, dpi, accuracy)

  def read(r: Biff12.Record): XLResult[Settings] =
    for
      _ <- Either.cond(r.payloadSize == 13, (), r.invalid("invalid workbook image options length"))
      blank <- r.int(0)
      _ <- Either.cond(blank == 0, (), r.invalid("invalid workbook image options FRT header"))
      flags <- r.byte(4)
      dpi <- r.int(5)
      _ <- Either.cond(resolutions(dpi), (), r.invalid("invalid default image resolution"))
      accuracy <- r.int(9)
    yield Settings((flags & 1) != 0, dpi, Integer.toUnsignedLong(accuracy))

  def xml(s: Settings): Elem =
    <ext uri={
      uri
    }><x14:workbookPr xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" discardImageEditData={
      if s.discardEdits then "1" else "0"
    } defaultImageDpi={s.dpi.toString} accuracyVersion={s.accuracy.toString}/></ext>

  def frame(s: Settings): Array[Byte] = Biff12Out.encode { out =>
    out.record(35, Array[Byte](2, 14, 0, 0))
    out.record(
      1117,
      Biff12Out.encode { fields =>
        fields.int(0)
        fields.byte(if s.discardEdits then 1 else 0)
        fields.int(s.dpi)
        fields.int(s.accuracy.toInt)
      }
    )
    out.record(36)
  }
