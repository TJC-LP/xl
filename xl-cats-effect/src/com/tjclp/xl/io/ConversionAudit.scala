package com.tjclp.xl.io

import scala.collection.mutable
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.xlsb.XlsbSlicerRefs
import com.tjclp.xl.ooxml.xlsb.{
  Biff12,
  XlsbBookExtensions,
  XlsbCompatibilityVersion,
  XlsbFilters,
  XlsbSheetSettings
}

/** Inventory unrepresented features of the source workbook or worksheet before publishing. */
private[io] object ConversionAudit:
  private val bookXml = Set(
    "fileVersion",
    "fileSharing",
    "pivotCaches",
    "workbookPr",
    "workbookProtection",
    "smartTagPr",
    "bookViews",
    "sheets",
    "externalReferences",
    "definedNames",
    "calcPr"
  )
  private val sheetXml = Set(
    "sheetPr",
    "dimension",
    "sheetViews",
    "sheetFormatPr",
    "cols",
    "sheetData",
    "sheetProtection",
    "phoneticPr",
    "autoFilter",
    "sortState",
    "mergeCells",
    "conditionalFormatting",
    "dataValidations",
    "hyperlinks",
    "printOptions",
    "pageMargins",
    "pageSetup",
    "headerFooter",
    "drawing",
    "legacyDrawing",
    "tableParts"
  )
  private val bookProtection = Set(534, 677, 548, 676)
  private val bookRecords = Set(128, 131, 132, 135, 136, 143, 144, 153, 155, 156, 157, 158, 353,
    354, 355, 357, 358, 362, 384, 385, 386, 387, 39)
  private val sheetRecords = (0 to 18).toSet ++ (461 to 471) ++ Set(49, 60, 62, 64, 129, 130, 133,
    134, 137, 138, 145, 146, 147, 148, 151, 152, 161, 162, 176, 177, 178, 390, 391, 426, 427, 428,
    476, 477, 478, 479, 480, 485, 494, 550, 551, 564, 573, 574, 660, 661, 662)
  def parts(
    source: XlsbImport.Package,
    path: String,
    binary: Boolean,
    sheet: Boolean,
    registerSlicers: Vector[XlsbSlicerRefs.Ref] => Unit = _ => (),
    registerSort: () => Unit = () => (),
    registerValidations: () => Unit = () => ()
  ): XLResult[Vector[String]] =
    def inventory(ids: XLResult[Vector[XlsbSlicerRefs.Ref]]): Vector[String] = ids match
      case Left(error) => Vector(error.message)
      case Right(found) => if found.nonEmpty then registerSlicers(found); Vector.empty

    if !binary then
      source.xmlPart(path).map { root =>
        if sheet && ((root \ "sortState").nonEmpty || (root \ "autoFilter" \ "sortState").nonEmpty)
        then registerSort()

        if sheet && (root \ "extLst" \ "ext").exists {
            case e: scala.xml.Elem => com.tjclp.xl.ooxml.xlsb.XlsbValidation14.matches(e)
            case _ => false
          }
        then registerValidations()
        val sparklineLosses =
          if sheet then
            val extensions = (root \ "extLst" \ "ext").collect {
              case e: scala.xml.Elem if com.tjclp.xl.ooxml.SparklineXml.matches(e) => e
            }
            if extensions.size > 1 then
              Vector("multiple worksheet sparkline extensions cannot be represented")
            else extensions.flatMap(com.tjclp.xl.ooxml.SparklineXml.unsupported).toVector
          else Vector.empty
        val known = if sheet then sheetXml else bookXml
        val slicers = inventory(XlsbSlicerRefs.refsXml(path, root, !sheet))
        def supported(e: scala.xml.Elem): Boolean =
          if e.label != "extLst" then !sheet && XlsbBookExtensions.recognizedXml(e)
          else
            val children = e.child.collect { case x: scala.xml.Elem => x }
            val other = children.filterNot(XlsbSlicerRefs.isExtension(_, !sheet))
            children.nonEmpty && (other.isEmpty || !sheet && XlsbBookExtensions.recognizedXml(
              e.copy(child = other)
            ))

        val extraFilters =
          if sheet then
            (root \ "autoFilter")
              .collect { case e: scala.xml.Elem => e }
              .flatMap(e =>
                com.tjclp.xl.ooxml.worksheet.AutoFilterCodec.conversionLosses(
                  e.copy(child =
                    e.child.filterNot(n => n.label == "sortState" && n.namespace == e.namespace)
                  )
                )
              )
              .toVector
          else Vector.empty
        root.child.collect {
          case e: scala.xml.Elem
              if e.label == "fileSharing" &&
                (e.child.exists(_.isInstanceOf[scala.xml.Elem]) ||
                  (e.attributes.asAttrMap.keySet -- Set(
                    "readOnlyRecommended",
                    "userName",
                    "reservationPassword",
                    "algorithmName",
                    "hashValue",
                    "saltValue",
                    "spinCount"
                  )).nonEmpty) =>
            "unconverted fileSharing extension"
          case e: scala.xml.Elem
              if sheet && e.label == "extLst" && e.child
                .collect { case ext: scala.xml.Elem => ext }
                .exists(ext =>
                  !com.tjclp.xl.ooxml.SparklineXml.matches(
                    ext
                  ) && !com.tjclp.xl.ooxml.xlsb.XlsbValidation14.matches(ext) && !XlsbSlicerRefs
                    .isExtension(ext, false)
                ) =>
            "unconverted worksheet extension"
          case e: scala.xml.Elem
              if !known(e.label) && !(sheet && XlsbSheetSettings.recognized(
                e
              )) && !(sheet && e.label == "extLst") && (sheet || !supported(
                e
              )) && !(e.label == "workbookProtection" && e.attributes.isEmpty && e.child.isEmpty) =>
            s"unconverted ${e.label} element"
        }.toVector ++ extraFilters ++ sparklineLosses ++ slicers
      }
    else
      source.part(path).flatMap { bytes =>
        val known =
          if sheet then
            sheetRecords ++ Set(392, 393, 394, 395, 396, 625, 535, 537, 648, 649, 650, 663, 678)
          else bookRecords ++ bookProtection ++ Set(154, 549, 553)
        val unknown = mutable.LinkedHashSet.empty[String]
        var addinSupplier = false
        var inFilter = false
        var hasCriteria = false
        var inColumn = false
        var hasSlicers = false
        var inSparklines = false
        var inValidations14 = false
        Biff12
          .foldWithContext(path, bytes, ()) { (_, r, blocks) =>
            if sheet && blocks.isEmpty && r.kind == 137 then
              com.tjclp.xl.ooxml.xlsb.XlsbViewScales.read(r).map { scales =>
                unknown ++= scales.omitted; ()
              }
            else if !sheet && blocks.isEmpty && (r.kind == 548 || r.kind == 676) then
              com.tjclp.xl.ooxml.xlsb.XlsbFileSharing.hasTrailingData(r).map { extra =>
                if extra then unknown += "unconverted file-sharing record extension"
                ()
              }
            else
              r.kind match
                case k if XlsbSlicerRefs.record(k, blocks, !sheet) => hasSlicers = true
                case 530 if sheet && blocks.isEmpty => registerSort()
                case 531 | 532 | 533 if sheet && blocks.isEmpty => ()
                case 161 if sheet && blocks.isEmpty => inFilter = true
                case 162 if sheet && blocks.isEmpty => inFilter = false
                case 163 if inFilter && blocks.isEmpty => inColumn = true; hasCriteria = true
                case 164 if inFilter && blocks.isEmpty => inColumn = false
                case k if inFilter && blocks.isEmpty && XlsbFilters.columnRecordKinds(k) =>
                  hasCriteria = true
                // The predicate reader validates both selectors and both alternatives before
                // it considers a versioned column representable.
                case k
                    if inColumn && (XlsbFilters
                      .modernRecordKinds(k) && blocks.forall(_.includesExcel) ||
                      Biff12.excelBlock(blocks, 37) && XlsbFilters.columnRecordKinds(k)) =>
                  hasCriteria = true
                case 1054 if sheet && Biff12.excelBlock(blocks, 35) =>
                  registerValidations(); inValidations14 = true
                case 1053 if inValidations14 && Biff12.excelBlock(blocks, 35) => ()
                case 681 | 3072 if inValidations14 && blocks.forall(_.includesExcel) => ()
                case 1154 if inValidations14 && Biff12.excelBlock(blocks, 35) =>
                  inValidations14 = false
                case 1058 if sheet && Biff12.excelBlock(blocks, 35) => inSparklines = true
                case 1059 if inSparklines && Biff12.excelBlock(blocks, 35) => inSparklines = false
                case k
                    if inSparklines && Biff12.excelBlock(
                      blocks,
                      35
                    ) && com.tjclp.xl.ooxml.xlsb.XlsbSparklines.kinds(k) =>
                  ()
                case 3072
                    if inSparklines && blocks
                      .map(_.kind) == List(37, 35) && blocks.forall(_.includesExcel) =>
                  ()
                case 1024 | 1045 if Biff12.excelBlock(blocks, 37) && sheet => ()
                case 5135 if !sheet && XlsbCompatibilityVersion.owns(blocks) => ()
                // The XML expression carries the XLL/COM name (including its ProgID).
                // BrtPlaceholderName is the supplier's lookup slot for that same spelling.
                case 667 if !sheet && blocks.isEmpty && r.payloadSize == 0 => addinSupplier = true
                case 355 | 357 | 358 | 354 if !sheet && blocks.isEmpty => addinSupplier = false
                case 361 if !sheet && blocks.isEmpty && addinSupplier => ()
                case 2071 if Biff12.excelBlock(blocks, 37) && !sheet => ()
                case 1117 | 2091 | 5095 | 5096 | 5097 if Biff12.excelBlock(blocks, 35) && !sheet =>
                  ()
                // MS-XLSB 2.4.769 requires non-Excel consumers to ignore the runtime revision pointer.
                case 3073 if Biff12.excelBlock(blocks, 37) && !sheet => ()
                case 3072 if Biff12.excelBlock(blocks, 37) => () // optional revision UID
                case k if blocks.nonEmpty =>
                  val target = blocks.headOption.map(_.description).filter(_.nonEmpty)
                  unknown += s"unconverted BIFF12 extension record $k" + target
                    .fold("")(s => s" ($s)")
                case k if !known(k) => unknown += s"unconverted BIFF12 record $k"
                case _ => ()
              Right(())
          }
          .flatMap { _ =>
            if hasSlicers then unknown ++= inventory(XlsbSlicerRefs.refsBinary(path, bytes, !sheet))
            if hasCriteria then
              XlsbFilters
                .read(path, bytes)
                .map(info =>
                  unknown.toVector ++ info.unmodeledColumnIds
                    .map(id => s"unconverted autoFilter column $id predicate")
                )
            else Right(unknown.toVector)
          }
      }
