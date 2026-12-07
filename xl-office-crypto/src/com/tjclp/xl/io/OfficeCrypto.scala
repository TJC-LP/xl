package com.tjclp.xl.io

import java.io.{IOException, OutputStream}
import java.nio.file.{Files, Path}
import java.security.{GeneralSecurityException, MessageDigest}
import javax.crypto.spec.SecretKeySpec

import scala.collection.immutable.ArraySeq
import scala.util.Using
import scala.util.control.NonFatal

import cats.effect.{Resource, Sync}
import org.apache.poi.poifs.crypt.{
  ChainingMode,
  CipherAlgorithm,
  CryptoFunctions,
  EncryptionInfo,
  EncryptionMode,
  HashAlgorithm
}
import org.apache.poi.poifs.filesystem.POIFSFileSystem

import com.tjclp.xl.context.SourceContent
import com.tjclp.xl.error.{XLError, XLResult}
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig
import com.tjclp.xl.workbooks.Workbook

/**
 * Office password encryption for XLSB packages. Reads support Standard AES and password-based Agile
 * encryption. Writes use Agile AES-256/CBC with SHA-512 and fresh salt. The password is used only
 * while the effect runs, and is never placed in the Workbook or a diagnostic.
 */
object OfficeCrypto:
  /**
   * New protected files use Agile AES-256 by default. Select Standard AES-128 explicitly for
   * consumers limited to the Office Standard encryption container.
   */
  enum Protection derives CanEqual:
    case AgileAes256, StandardAes128

  private val packageEntry = "EncryptedPackage"
  private val infoEntry = "EncryptionInfo"

  /** Whether an OLE compound file contains the two Office encrypted-package streams. */
  private[xl] def hasEncryptedPackage[F[_]: Sync](path: Path): F[Boolean] =
    Sync[F].blocking {
      Using(new POIFSFileSystem(path.toFile, true)) { file =>
        val root = file.getRoot
        root.hasEntry(infoEntry) && root.hasEntry(packageEntry)
      }.getOrElse(false)
    }

  /**
   * Decrypt and read the workbook. The model owns the decrypted package bytes required for
   * subsequent surgical saves. `config.maxUncompressedSize` also bounds this in-memory ZIP.
   */
  def readXlsb[F[_]: Sync](
    path: Path,
    password: Array[Char],
    config: ReaderConfig = ReaderConfig.default
  ): F[XLResult[Workbook]] =
    decryptedPackage[F](path, password, config).use {
      case Left(error) => Sync[F].pure(Left(error))
      case Right(plain) =>
        Sync[F].blocking(protect {
          if Files.size(plain) >= Int.MaxValue then
            Left(XLError.InvalidWorkbook("decrypted XLSB is too large for an in-memory workbook"))
          else
            XlsbImport.readPreserving(plain, config).flatMap { wb =>
              wb.sourceContext
                .flatMap(ctx => ctx.xlsb.map(ctx -> _))
                .toRight(
                  XLError.InvalidWorkbook("missing decrypted XLSB source package")
                )
                .map { (ctx, source) =>
                  val physical: SourceContent.InMemory =
                    SourceContent.InMemory(ArraySeq.unsafeWrapArray(Files.readAllBytes(plain)))
                  wb.copy(sourceContext =
                    Some(ctx.copy(content = SourceContent.Xlsb(physical, source)))
                  )
                }
            }
        })
    }

  /**
   * A temporary plaintext package for streaming or metadata operations. Agile payloads are
   * authenticated before use. The path is valid only inside Resource.use. Releasing or canceling
   * the consumer removes the file. The maximum uncompressed size also bounds the decrypted ZIP on
   * disk (zero disables it).
   */
  def decryptedPackage[F[_]: Sync](
    path: Path,
    password: Array[Char],
    config: ReaderConfig = ReaderConfig.default
  ): Resource[F, XLResult[Path]] =
    Resource
      .make(Sync[F].blocking(protect(Right(Files.createTempFile("xl-office-", ".zip"))))) {
        result =>
          Sync[F].blocking(result.foreach(p => { Files.deleteIfExists(p); () }))
      }
      .evalMap {
        case Left(error) => Sync[F].pure(Left(error))
        case Right(plain) =>
          Sync[F].blocking(protect {
            XlsbFiles
              .withSnapshot(path)((snap, _) => decryptTo(snap, plain, password, config))
              .map(_ => plain)
          })
      }

  /** Atomically publish a protected XLSB. Any existing destination survives a failed write. */
  def writeXlsb[F[_]: Sync](
    workbook: Workbook,
    path: Path,
    password: Array[Char]
  ): F[XLResult[Unit]] =
    writeXlsb(workbook, path, password, Protection.AgileAes256)

  def writeXlsb[F[_]: Sync](
    workbook: Workbook,
    path: Path,
    password: Array[Char],
    protection: Protection
  ): F[XLResult[Unit]] =
    Sync[F].blocking(protect {
      withPlaintextFile { plain =>
        XlsbFiles
          .write(workbook, plain)
          .flatMap(_ => encryptFile(plain, path, password, protection))
      }
    })

  /** Protect an already-written Office ZIP (including a streaming writer's output). */
  def encryptPackage[F[_]: Sync](
    plain: Path,
    target: Path,
    password: Array[Char]
  ): F[XLResult[Unit]] =
    encryptPackage(plain, target, password, Protection.AgileAes256)

  def encryptPackage[F[_]: Sync](
    plain: Path,
    target: Path,
    password: Array[Char],
    protection: Protection
  ): F[XLResult[Unit]] =
    Sync[F].blocking(protect {
      XlsbFiles.withSnapshot(plain)((snapshot, _) =>
        encryptFile(snapshot, target, password, protection)
      )
    })

  private def encryptFile(
    plain: Path,
    path: Path,
    password: Array[Char],
    protection: Protection
  ): XLResult[Unit] =
    XlsbFiles.atomicWrite(path) { staged =>
      Using.resource(new POIFSFileSystem()) { ole =>
        val info = protection match
          case Protection.AgileAes256 =>
            new EncryptionInfo(
              EncryptionMode.agile,
              CipherAlgorithm.aes256,
              HashAlgorithm.sha512,
              256,
              16,
              ChainingMode.cbc
            )
          case Protection.StandardAes128 =>
            new EncryptionInfo(
              EncryptionMode.standard,
              CipherAlgorithm.aes128,
              HashAlgorithm.sha1,
              128,
              16,
              ChainingMode.ecb
            )
        val enc = info.getEncryptor
        enc.confirmPassword(new String(password))
        Using.resource(enc.getDataStream(ole))(stream => Files.copy(plain, stream))
        Using.resource(Files.newOutputStream(staged))(ole.writeFilesystem)
      }
      Right(())
    }

  private def withPlaintextFile[A](f: Path => XLResult[A]): XLResult[A] =
    // createTempFile uses owner-only permissions on POSIX file systems.
    val path = Files.createTempFile("xl-office-", ".zip")
    try f(path)
    finally Files.deleteIfExists(path)

  private def decryptTo(
    path: Path,
    destination: Path,
    password: Array[Char],
    config: ReaderConfig
  ): XLResult[Unit] =
    Using.resource(new POIFSFileSystem(path.toFile, true)) { file =>
      val root = file.getRoot
      if !root.hasEntry(infoEntry) || !root.hasEntry(packageEntry) then
        Left(XLError.InvalidWorkbook("expected an Office password-protected workbook"))
      else
        val info = new EncryptionInfo(root)
        val mode = info.getEncryptionMode
        if mode != EncryptionMode.agile && mode != EncryptionMode.standard then
          Left(
            XLError.UnsupportedCapability(
              "decrypt workbook",
              s"Office encryption mode $mode",
              "Use an Agile or Standard AES package."
            )
          )
        else if info.getVerifier.getSpinCount < 0 || info.getVerifier.getSpinCount > 10000000 then
          Left(XLError.SecurityError("Office password spin count exceeds the MS-OFFCRYPTO limit"))
        else
          val dec = info.getDecryptor
          if !dec.verifyPassword(new String(password)) then
            Left(XLError.SecurityError("incorrect workbook password"))
          else
            Using.resource(dec.getDataStream(file)) { input =>
              val length = dec.getLength
              if length < 0 || (config.maxUncompressedSize > 0 && length > config.maxUncompressedSize)
              then
                Left(
                  XLError.SecurityError("decrypted workbook exceeds the configured size limit")
                )
              else if mode == EncryptionMode.agile && !intact(file, info) then
                Left(XLError.SecurityError("encrypted workbook integrity check failed"))
              else
                val copied = Using.resource(Files.newOutputStream(destination))(input.transferTo)
                Either.cond(
                  copied == length,
                  (),
                  XLError.InvalidWorkbook("truncated encrypted workbook")
                )
            }
    }

  /**
   * MS-OFFCRYPTO §2.3.4.14 authenticates the complete EncryptedPackage stream, including its
   * eight-byte plaintext length. POI verifies the password and unwraps the integrity key and tag.
   */
  private def intact(file: POIFSFileSystem, info: EncryptionInfo): Boolean =
    val hash = info.getHeader.getHashAlgorithm
    val dec = info.getDecryptor
    val mac = CryptoFunctions.getMac(hash)
    mac.init(new SecretKeySpec(dec.getIntegrityHmacKey, hash.jceHmacId))
    Using.resource(file.getRoot.createDocumentInputStream(packageEntry)) { in =>
      in.transferTo(new OutputStream:
        override def write(b: Int): Unit = mac.update(b.toByte)
        override def write(b: Array[Byte], off: Int, len: Int): Unit = mac.update(b, off, len))
    }
    MessageDigest.isEqual(mac.doFinal(), dec.getIntegrityHmacValue)

  private def protect[A](body: => XLResult[A]): XLResult[A] =
    try body
    catch
      case _: GeneralSecurityException =>
        Left(XLError.SecurityError("Office workbook decryption or encryption failed"))
      case e: IOException =>
        Left(XLError.IOError(Option(e.getMessage).getOrElse(e.getClass.getSimpleName)))
      case NonFatal(e) =>
        Left(
          XLError.InvalidWorkbook(
            s"invalid Office encryption container (${e.getClass.getSimpleName})"
          )
        )
