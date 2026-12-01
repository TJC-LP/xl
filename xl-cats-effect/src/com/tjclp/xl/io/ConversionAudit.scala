package com.tjclp.xl.io

import scala.collection.mutable
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.xlsb.Biff12

/** Inventory unrepresented features of the source workbook or worksheet before publishing. */
private[io] object ConversionAudit:
  private val bookXml = Set(
    "fileVersion",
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
  private val bookProtection = Set(534, 677)
  private val bookRecords = Set(128, 131, 132, 135, 136, 143, 144, 153, 155, 156, 157, 158, 353,
    354, 355, 357, 358, 362, 39)
  private val sheetRecords = (0 to 18).toSet ++ (461 to 471) ++ Set(49, 60, 62, 64, 129, 130, 133,
    134, 137, 138, 145, 146, 147, 148, 151, 152, 161, 162, 176, 177, 178, 390, 391, 426, 427, 428,
    476, 477, 478, 479, 480, 485, 494, 550, 551, 564, 573, 574, 660, 661, 662)
  def parts(
    source: XlsbImport.Package,
    path: String,
    binary: Boolean,
    sheet: Boolean
  ): XLResult[Vector[String]] =
    if !binary then
      source.xmlPart(path).map { root =>
        val known = if sheet then sheetXml else bookXml
        root.child
          .collect {
            case e: scala.xml.Elem
                if !known(
                  e.label
                ) && !(e.label == "workbookProtection" && e.attributes.isEmpty && e.child.isEmpty) =>
              s"unconverted ${e.label} element"
          }
          .distinct
          .toVector
      }
    else
      source.part(path).flatMap { bytes =>
        val known =
          if sheet then sheetRecords ++ Set(535, 537, 678) else bookRecords ++ bookProtection + 154
        val unknown = mutable.LinkedHashSet.empty[String]
        var depth = 0
        Biff12
          .foldFrames(path, bytes, ()) { (_, r) =>
            r.kind match
              case 35 | 37 => depth += 1
              case 36 | 38 => depth -= 1
              case 3072 if depth > 0 => () // optional revision UID
              case k if depth > 0 => unknown += s"unconverted BIFF12 extension record $k"
              case k if !known(k) => unknown += s"unconverted BIFF12 record $k"
              case _ => ()
            Right(())
          }
          .map(_ => unknown.toVector)
      }

  /**
   * Cell appearance and the Normal style have typed projections. Additional named style definitions
   * are authoring data and must appear in the conversion loss report.
   */
  def styles(source: XlsbImport.Package, path: String, binary: Boolean): XLResult[Vector[String]] =
    if !binary then
      source.xmlPart(path).map { root =>
        (root \ "cellStyles" \ "cellStyle")
          .map(_ \@ "name")
          .filterNot(_.equalsIgnoreCase("Normal"))
          .map(n => s"named cell style '$n'")
          .toVector
      }
    else
      source.part(path).flatMap { bytes =>
        Biff12.fold(path, bytes, 278, 279, Vector.empty[String]) { (acc, r) =>
          if r.kind == 48 then
            r.string(8, 255)
              .map(n =>
                if n.equalsIgnoreCase("Normal") then acc else acc :+ s"named cell style '$n'"
              )
          else Right(acc)
        }
      }
