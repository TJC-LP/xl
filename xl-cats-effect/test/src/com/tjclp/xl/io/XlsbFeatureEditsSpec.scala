package com.tjclp.xl.io

import java.nio.file.Files
import cats.effect.{IO, Resource}
import munit.CatsEffectSuite
import com.tjclp.xl.cells.{Comment, Hyperlink}
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.TestFixtures

class XlsbFeatureEditsSpec extends CatsEffectSuite:
  private val excel = ExcelIO.instance[IO]
  private def dest = Resource.make(IO.blocking(Files.createTempFile("xl-overlay-", ".xlsb")))(p =>
    IO.blocking(Files.deleteIfExists(p)).void
  )
  test(
    "preserving writes retain cell data and publish independent annotation parts for multiple sheets"
  ) {
    val source = TestFixtures.copyToTemp("poi-sample.xlsb")
    dest.use { first =>
      dest.use { second =>
        for
          book <- excel.read(source)
          a = book.sheets(0)
          b = book.sheets(1)
          note = Comment.plainText("check the input", Some("Reviewer"))
          link = Hyperlink("https://example.org/inputs")
          as = a.merge(ref"D2:E2").comment(ref"A1", note).put(a(ref"B2").withHyperlink(link))
          bs = b.comment(ref"B3", Comment.plainText("different note", Some("Analyst")))
          put <- excel.writeR(book.put(as).put(bs), first)
          _ = assertEquals(put, Right(()))
          loaded <- excel.read(first)
          clean = loaded.sheets(0).removeComment(ref"A1")
          rm <- excel.writeR(loaded.put(clean), second)
          _ = assertEquals(rm, Right(()))
          finalBook <- excel.read(second)
        yield
          assert(loaded.sheets(0).mergedRanges.contains(ref"D2:E2"))
          val loadedNote =
            loaded.sheets(0).comments.get(ref"A1").getOrElse(fail("missing source-backed note"))
          assertEquals(loadedNote.author, note.author)
          assertEquals(loadedNote.text.toPlainText, note.text.toPlainText)
          assertEquals(loaded.sheets(0).hyperlinkAt(ref"B2"), Some(link))
          assertEquals(finalBook.sheets(0).comments.get(ref"A1"), None)
          assertEquals(finalBook.sheets(1).comments.get(ref"B3").flatMap(_.author), Some("Analyst"))
          assertEquals(finalBook.sheets(0)(ref"B10").value, a(ref"B10").value)
      }
    }
  }
