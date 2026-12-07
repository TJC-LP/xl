package com.tjclp.xl.io

import java.io.ByteArrayInputStream
import java.nio.file.{Files, Path}
import scala.util.Using

import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite
import org.apache.poi.poifs.crypt.{EncryptionInfo, EncryptionMode}
import org.apache.poi.poifs.filesystem.POIFSFileSystem
import com.tjclp.xl.addressing.SheetName
import com.tjclp.xl.context.SourceContent
import com.tjclp.xl.cells.{Cell, CellValue}
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.macros.ref
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.ooxml.xlsb.XlsbWriter
import com.tjclp.xl.sheets.Sheet
import com.tjclp.xl.workbooks.Workbook

class OfficeCryptoSpec extends CatsEffectSuite:
  private def checked[A](result: XLResult[A]): A = result.fold(e => fail(e.message), identity)
  private val password = "disposable fixture".toCharArray
  private val fresh = Workbook(
    Sheet(SheetName.unsafe("Demo")).put(Cell(ref"B2", CellValue.Number(1)))
  )

  private def file = Resource.make(IO.blocking(Files.createTempFile("xl-crypto-test-", ".xlsb")))(
    p => IO.blocking(Files.deleteIfExists(p)).void
  )

  private def external(p: Path): IO[Unit] = IO.blocking {
    Using.resource(getClass.getResourceAsStream("/fixtures/poi-protected.xlsb")) { in =>
      Files.copy(in, p, java.nio.file.StandardCopyOption.REPLACE_EXISTING)
      ()
    }
  }

  test("read a foreign Agile XLSB, reject the wrong password and enforce the payload limit") {
    file.use { path =>
      for
        _ <- external(path)
        good <- OfficeCrypto.readXlsb[IO](path, "tika".toCharArray)
        bad <- OfficeCrypto.readXlsb[IO](path, password)
        bounded <- OfficeCrypto
          .readXlsb[IO](path, "tika".toCharArray, ReaderConfig(maxUncompressedSize = 128))
      yield
        val wb = checked(good)
        assert(wb.sheets.nonEmpty)
        assert(wb.sourceContext.exists(_.content.physical.isInstanceOf[SourceContent.InMemory]))
        assert(bad.left.exists(_.code == "SECURITY_ERROR"))
        assert(bounded.left.exists(_.code == "SECURITY_ERROR"))
    }
  }

  test(
    "write randomized Agile AES-256 and save an edited decrypted workbook after source removal"
  ) {
    (file, file).tupled.use { (a, b) =>
      for
        one <- OfficeCrypto.writeXlsb[IO](fresh, a, password)
        two <- OfficeCrypto.writeXlsb[IO](fresh, b, password)
        _ = checked(one)
        _ = checked(two)
        independent <- IO.blocking {
          val randomized = Files.mismatch(a, b) != -1
          Using.resource(new POIFSFileSystem(a.toFile, true)) { ole =>
            val info = new EncryptionInfo(ole)
            (
              randomized,
              info.getEncryptionMode.toString,
              info.getHeader.getKeySize,
              info.getHeader.getHashAlgorithm.name
            )
          }
        }
        read <- OfficeCrypto.readXlsb[IO](a, password)
        wb = checked(read)
        _ <- IO.blocking(Files.delete(a))
        edited = wb.put(wb.sheets(0).put(Cell(ref"B2", CellValue.Number(2))))
        rewrite <- OfficeCrypto.writeXlsb[IO](edited, b, password)
        _ = checked(rewrite)
        reopened <- OfficeCrypto.readXlsb[IO](b, password)
      yield
        assertEquals(independent, (true, "agile", 256, "sha512"))
        assertEquals(
          checked(reopened).sheets(0)(ref"B2").value,
          com.tjclp.xl.cells.CellValue.Number(2)
        )
    }
  }

  test("detect a changed Agile ciphertext before exposing workbook bytes") {
    file.use { path =>
      for
        _ <- external(path)
        _ <- IO.blocking {
          Using.resource(new POIFSFileSystem(path.toFile, false)) { ole =>
            val payload = Using.resource(ole.getRoot.createDocumentInputStream("EncryptedPackage"))(
              _.readAllBytes()
            )
            payload(payload.length - 1) = (payload(payload.length - 1) ^ 1).toByte
            ole.createOrUpdateDocument(new ByteArrayInputStream(payload), "EncryptedPackage")
            ole.writeFilesystem()
          }
        }
        result <- OfficeCrypto.readXlsb[IO](path, "tika".toCharArray)
      yield assert(result.left.exists(_.message.contains("integrity")))
    }
  }

  test("read a Standard AES protected XLSB package") {
    file.use { path =>
      for
        _ <- IO.blocking {
          Using.resource(new POIFSFileSystem()) { fs =>
            val enc = new EncryptionInfo(EncryptionMode.standard).getEncryptor
            enc.confirmPassword(new String(password))
            Using.resource(enc.getDataStream(fs))(_.write(checked(XlsbWriter.writeToBytes(fresh))))
            Using.resource(Files.newOutputStream(path))(fs.writeFilesystem)
          }
        }
        r <- OfficeCrypto.readXlsb[IO](path, password)
      yield assertEquals(
        checked(r).sheets(0)(ref"B2").value,
        com.tjclp.xl.cells.CellValue.Number(1)
      )
    }
  }

  test("a failed protected write preserves an existing output") {
    file.use { path =>
      for
        _ <- IO.blocking(Files.write(path, Array[Byte](7, 6, 5)))
        result <- OfficeCrypto.writeXlsb[IO](Workbook(Vector.empty), path, password)
        bytes <- IO.blocking(Files.readAllBytes(path))
      yield
        assert(result.isLeft)
        assertEquals(bytes.toVector, Vector[Byte](7, 6, 5))
    }
  }

  test("scoped plaintext path supports headless streaming callers and is removed on release") {
    file.use { fixture =>
      for
        _ <- external(fixture)
        staged <- OfficeCrypto.decryptedPackage[IO](fixture, "tika".toCharArray).use { r =>
          IO.blocking {
            val p = checked(r)
            assert(Files.exists(p))
            assert(
              Using.resource(new java.util.zip.ZipFile(p.toFile))(z =>
                Option(z.getEntry("xl/workbook.bin")).isDefined
              )
            )
            p
          }
        }
        present <- IO.blocking(Files.exists(staged))
      yield assert(!present)
    }
  }

  test("explicit Office 2007-compatible output uses Standard AES and can be read again") {
    file.use { file =>
      for
        written <- OfficeCrypto
          .writeXlsb[IO](fresh, file, password, OfficeCrypto.Protection.StandardAes128)
        _ = checked(written)
        mode <- IO.blocking {
          Using.resource(new POIFSFileSystem(file.toFile, true)) { fs =>
            val info = new EncryptionInfo(fs)
            (info.getEncryptionMode.toString, info.getHeader.getKeySize)
          }
        }
        reopened <- OfficeCrypto.readXlsb[IO](file, password)
      yield
        assertEquals(mode, ("standard", 128))
        assertEquals(checked(reopened).sheets(0)(ref"B2").value, CellValue.Number(1))
    }
  }
