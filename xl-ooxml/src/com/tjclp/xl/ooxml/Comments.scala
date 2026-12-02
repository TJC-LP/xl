package com.tjclp.xl.ooxml

import com.tjclp.xl.styles.font.FontScript

import scala.xml.*
import XmlUtil.*
import SaxSupport.*
import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.richtext.RichText
import com.tjclp.xl.styles.color.Color
import com.tjclp.xl.styles.font.Underline
import com.tjclp.xl.error.XLError

/**
 * OOXML comment in xl/commentsN.xml.
 *
 * Maps to Excel's comment model with author attribution and rich text content. Supports forwards
 * compatibility via otherAttrs/otherChildren for unknown properties.
 *
 * OOXML structure:
 * {{{
 * <comment ref="A1" authorId="0" [guid="..."]>
 *   <text>
 *     <r><t>Comment text</t></r>
 *   </text>
 * </comment>
 * }}}
 *
 * @param ref
 *   Cell reference (e.g., A1, B2)
 * @param authorId
 *   Index into authors list (0-based)
 * @param text
 *   Rich text content (may contain multiple formatted runs)
 * @param guid
 *   Optional GUID for comment tracking
 * @param otherAttrs
 *   Unknown attributes for forwards compatibility
 * @param otherChildren
 *   Unknown child elements for forwards compatibility
 */
final case class OoxmlComment(
  ref: ARef,
  authorId: Int,
  text: RichText,
  shapeId: Int = 0,
  guid: Option[String] = None,
  otherAttrs: Map[String, String] = Map.empty,
  otherChildren: Seq[Elem] = Seq.empty
)

/**
 * OOXML comments part (xl/commentsN.xml).
 *
 * Contains author list and comment list for a single worksheet.
 *
 * OOXML structure:
 * {{{
 * <comments>
 *   <authors>
 *     <author>John Doe</author>
 *     <author>Jane Smith</author>
 *   </authors>
 *   <commentList>
 *     <comment>...</comment>
 *   </commentList>
 * </comments>
 * }}}
 *
 * @param authors
 *   Author names (indexed by authorId in comments)
 * @param comments
 *   Comments for this worksheet
 * @param otherChildren
 *   Unknown child elements for forwards compatibility
 */
final case class OoxmlComments(
  authors: Vector[String],
  comments: Vector[OoxmlComment],
  otherChildren: Seq[Elem] = Seq.empty
) extends XmlWritable,
      SaxSerializable:

  def toXml: Elem = OoxmlComments.toXml(this)

  def writeSax(writer: SaxWriter): Unit =
    writer.startDocument()
    writer.writeElem(toXml)
    writer.endDocument()
    writer.flush()

object OoxmlComments extends XmlReadable[OoxmlComments]:

  /**
   * Parse comments from XML.
   *
   * REQUIRES: elem is <comments> element from xl/commentsN.xml ENSURES:
   *   - Returns OoxmlComments with authors and comments
   *   - Preserves unknown attributes/children for forwards compatibility
   *   - Returns error if structure is invalid (missing ref, authorId, or text)
   * DETERMINISTIC: Yes (stable iteration order)
   *
   * @param elem
   *   The <comments> root element
   * @return
   *   Either[String, OoxmlComments] with error if parsing fails
   */
  def fromXml(elem: Elem): Either[String, OoxmlComments] =
    if elem.label != "comments" then Left(s"Expected <comments> but found <${elem.label}>")
    else
      // Parse authors
      val authors = (elem \ "authors" \ "author").map(_.text.trim).toVector

      // Parse comments
      val commentsE = (elem \ "commentList" \ "comment").collect { case c: Elem => c }

      val parsedComments = commentsE.toVector.map(decodeComment).partitionMap(identity) match
        case (errors, _) if errors.nonEmpty =>
          Left(s"Comment parse errors: ${errors.mkString("; ")}")
        case (_, comments) => Right(comments)

      parsedComments.map { cs =>
        val knownNodes = (elem \ "authors") ++ (elem \ "commentList")
        val other = elem.child.collect {
          case el: Elem if !knownNodes.contains(el) => el
        }.toVector

        OoxmlComments(
          authors = authors,
          comments = cs,
          otherChildren = other
        )
      }

  /**
   * Parse single comment from XML.
   *
   * REQUIRES: elem is <comment> element ENSURES:
   *   - Returns OoxmlComment with ref, authorId, and text
   *   - Preserves unknown attributes for forwards compatibility
   *   - Returns error if missing required attributes (ref, authorId) or <text> element
   *
   * @param elem
   *   The <comment> element
   * @return
   *   Either[String, OoxmlComment] with error if parsing fails
   */
  private def decodeComment(elem: Elem): Either[String, OoxmlComment] =
    for
      refStr <- getAttr(elem, "ref")
      ref <- ARef.parse(refStr).left.map(err => s"Invalid cell ref '$refStr': $err")
      authorIdStr <- getAttr(elem, "authorId")
      authorId <- authorIdStr.toIntOption.toRight(s"Invalid authorId: $authorIdStr")
      textElem <- getChild(elem, "text")
      text <- parseCommentText(textElem)
    yield
      val known = Set("ref", "authorId", "shapeId", "guid")
      val revision = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
      val attrs = elem.attributes.asAttrMap.filterNot { case (k, _) =>
        known.contains(k) || (k.endsWith(":uid") && Option(elem.scope.getURI(k.dropRight(4)))
          .contains(revision))
      }
      val others = elem.child.collect {
        case el: Elem if el.label != "text" => el
      }.toVector

      // Parse xr:uid (namespaced attribute) - try both xr:uid and plain guid for backwards compat
      val guid = elem.attribute(revision, "uid").map(_.text).orElse(getAttrOpt(elem, "guid"))

      OoxmlComment(
        ref = ref,
        authorId = authorId,
        text = text,
        shapeId = getAttrOpt(elem, "shapeId").flatMap(_.toIntOption).getOrElse(0),
        guid = guid,
        otherAttrs = attrs,
        otherChildren = others
      )

  /**
   * Parse comment text from <text> element.
   *
   * Comment text uses same structure as shared strings: <r> elements for rich text runs.
   *
   * REQUIRES: textElem is <text> element from comment ENSURES:
   *   - Returns RichText with one or more TextRun elements
   *   - Handles both plain text (single run) and formatted text (multiple runs)
   *
   * @param textElem
   *   The <text> element
   * @return
   *   Either[String, RichText] with error if parsing fails
   */
  private def parseCommentText(textElem: Elem): Either[String, RichText] =
    val runElems = textElem.child.collect { case e: Elem if e.label == "r" => e }

    val base: Either[String, RichText] =
      if runElems.isEmpty then
        // Plain text comment (no rich formatting) - create single run
        val text = decodeXstring((textElem \ "t").headOption.fold(textElem.text.trim)(_.text))
        if text.isEmpty then Left("Comment <text> element is empty")
        else Right(RichText.plain(text))
      else
        // Rich text comment - parse runs
        parseTextRuns(runElems)

    base.flatMap(rt => PhoneticXml.read(textElem, rt.toPlainText).map(_.fold(rt)(rt.withPhonetics)))

  /**
   * Write comments to XML.
   *
   * REQUIRES: comments is valid OoxmlComments ENSURES:
   *   - Returns <comments> element with authors and commentList
   *   - Preserves unknown children for forwards compatibility
   *   - Deterministic attribute ordering for stable diffs
   * DETERMINISTIC: Yes (sorted attributes, stable iteration)
   *
   * @param comments
   *   The comments to serialize
   * @return
   *   XML element <comments>...</comments>
   */
  def toXml(comments: OoxmlComments): Elem =
    <comments xmlns={nsSpreadsheetML}
              xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
              mc:Ignorable="xr"
              xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision">
      <authors>
        {comments.authors.map(a => <author>{a}</author>)}
      </authors>
      <commentList>
        {comments.comments.map(encodeComment)}
      </commentList>
      {comments.otherChildren}
    </comments>

  /**
   * Write single comment to XML.
   *
   * REQUIRES: c is valid OoxmlComment ENSURES:
   *   - Returns <comment> element with ref, authorId, and text
   *   - Preserves unknown attributes/children for forwards compatibility
   *   - Deterministic attribute ordering for stable diffs
   * DETERMINISTIC: Yes (sorted attributes)
   *
   * @param c
   *   The comment to serialize
   * @return
   *   XML element <comment>...</comment>
   */
  private def encodeComment(c: OoxmlComment): Elem =
    val baseAttrs = Map(
      "ref" -> c.ref.toA1,
      "authorId" -> c.authorId.toString,
      "shapeId" -> c.shapeId.toString
    ) ++ c.otherAttrs

    // Sort attributes for deterministic output
    val sortedAttrs = baseAttrs.toSeq.sortBy(_._1).foldLeft(Null: MetaData) { case (acc, (k, v)) =>
      new UnprefixedAttribute(k, v, acc)
    }

    // Add xr:uid as namespaced attribute if guid is present
    // Note: xr namespace is declared at root <comments> element, not here
    val xrNs = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
    val attrsWithGuid = c.guid match
      case Some(guid) =>
        new PrefixedAttribute(
          "xr",
          "uid",
          guid,
          sortedAttrs
        )
      case None => sortedAttrs

    val textXml = encodeCommentText(c.text)

    // Include xr namespace binding if GUID present (required for PrefixedAttribute)
    val scope = c.guid match
      case Some(_) => NamespaceBinding("xr", xrNs, TopScope)
      case None => TopScope

    Elem(
      null,
      "comment",
      attrsWithGuid,
      scope,
      minimizeEmpty = true,
      textXml +: c.otherChildren*
    )

  /**
   * Write comment text to XML.
   *
   * REQUIRES: text is valid RichText ENSURES:
   *   - Returns <text> element with <r> run elements
   *   - Each run contains <rPr> (optional) and <t> elements
   *   - Preserves whitespace with xml:space="preserve" when needed
   * DETERMINISTIC: Yes (stable run iteration)
   *
   * @param text
   *   The rich text to serialize
   * @return
   *   XML element <text>...</text>
   */
  private def encodeCommentText(text: RichText): Elem =
    val runElems = text.runs.map { run =>
      // Preserved raw <rPr> wins (byte-perfect: keeps indexed run colors, <charset>, … that
      // the Font model cannot represent — GH-433, same pattern as SharedStrings); otherwise
      // build <rPr> from the Font model if formatting is present.
      val preservedRPr = run.rawRPrXml.flatMap { xmlString =>
        XmlSecurity.parseSafe(xmlString, "comment rPr").toOption.map(stripNamespaces)
      }
      val rPrElem = preservedRPr.orElse(run.font.map { f =>
        val props = Seq.newBuilder[Elem]

        if f.bold then props += elem("b")()
        if f.italic then props += elem("i")()
        if f.strike then props += elem("strike")()
        if f.script != FontScript.Baseline then
          props += elem("vertAlign", "val" -> f.script.token)()
        f.underline match
          case Underline.None => ()
          case Underline.Single => props += elem("u")()
          case other => props += elem("u", "val" -> Underline.token(other))()

        f.color.foreach {
          case Color.Rgb(argb) =>
            props += elem("color", "rgb" -> f"$argb%08X")()
          case Color.Theme(slot, tint) =>
            // GH-448: themeSlotToIndex, NOT slot.ordinal (enum order swaps dark/light pairs)
            val attrs =
              Seq("theme" -> style.ColorHelpers.themeSlotToIndex(slot).toString) ++
                style.OoxmlStyles.tintToken(tint).map("tint" -> _)
            props += elem("color", attrs*)()
        }

        props += elem("sz", "val" -> f.sizePt.toString)()
        // CT_RPrElt spells the font element <rFont>, not the CT_Font <name> (GH-383)
        props += elem("rFont", "val" -> f.name)()

        elem("rPr")(props.result()*)
      })

      // Build <t> with xml:space="preserve" if needed (_xHHHH_-escaped per GH-288)
      val runText = escapeXstring(run.text)
      val textElem =
        if needsXmlSpacePreserve(runText) then
          Elem(
            null,
            "t",
            PrefixedAttribute("xml", "space", "preserve", Null),
            TopScope,
            minimizeEmpty = true,
            Text(runText)
          )
        else elem("t")(Text(runText))

      elem("r")(rPrElem.toList :+ textElem*)
    }

    elem("text")((runElems ++ PhoneticXml.elements(text))*)
