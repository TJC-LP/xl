package com.tjclp.xl.ooxml.xlsb

import cats.syntax.all.*

import com.tjclp.xl.addressing.{Column, Row}
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.{OoxmlComment, OoxmlComments}
import com.tjclp.xl.richtext.RichText

private[xlsb] object XlsbComments:
  /**
   * MS-XLSB §2.1.7.8. A single space represents an unattributed note because author names must
   * contain at least one character. XL canonicalizes whitespace-only authors on import.
   */
  def write(comments: OoxmlComments, styles: XlsbWriteStyles): XLResult[Array[Byte]] =
    for
      _ <- Either.cond(
        comments.authors.forall(_.length <= 54),
        (),
        XLError.InvalidWorkbook("XLSB comment author exceeds 54 characters")
      )
      rows <- comments.comments.toVector.traverse(comment(_, styles))
    yield Biff12Out.encode { out =>
      out.record(628)
      out.record(630)
      comments.authors.foreach(s =>
        out.record(632, Biff12Out.encode(_.wideString(if s.isEmpty then " " else s)))
      )
      out.record(631)
      out.record(633)
      rows.foreach(out.bytes)
      out.record(634)
      out.record(629)
    }

  private def comment(c: OoxmlComment, styles: XlsbWriteStyles): XLResult[Array[Byte]] =
    val row = c.ref.row.index0
    val col = c.ref.col.index0
    if row < 0 || row > Row.MaxIndex0 || col < 0 || col > Column.MaxIndex0 then
      Left(XLError.InvalidWorkbook(s"invalid XLSB comment position ${c.ref.toA1}"))
    else
      val runs = c.text.runs.filter(_.text.nonEmpty)
      val text = runs.headOption.map { first =>
        // BrtCommentText requires fRichStr, even for a wholly unformatted note.
        val explicit = first.copy(font = first.font.orElse(styles.index.fonts.headOption))
        CellValue.RichText(c.text.copy(runs = explicit +: runs.drop(1)))
      }
      for
        uid <- XlsbStyleUids.prefixValue(c.guid)
        rich <- text.traverse(
          XlsbRichString.write(_, styles.fontIds, 0, styles.fontCount, None, styles.rawFonts)
        )
      yield Biff12Out.encode { out =>
        out.bytes(uid)
        out.record(
          635,
          Biff12Out.encode { p =>
            p.int(c.authorId)
            p.int(row)
            p.int(row)
            p.int(col)
            p.int(col)
            p.long(0L)
            p.long(0L)
          }
        )
        rich.foreach(out.record(637, _))
        out.record(636)
      }
