package com.tjclp.xl.cli

import java.nio.file.{Files, Path}
import java.util.Arrays
import scala.util.Using

import cats.effect.{IO, Resource}
import cats.syntax.all.*
import com.tjclp.xl.cli.contract.{CliError, CliException, ErrorCode, Location}
import com.tjclp.xl.io.OfficeCrypto
import com.tjclp.xl.ooxml.XlsxReader.ReaderConfig

/** Credentials belong to one invocation; filenames and diagnostics never include their values. */
private[cli] object WorkbookPasswords:
  private val signature = Array[Byte](
    0xd0.toByte,
    0xcf.toByte,
    0x11,
    0xe0.toByte,
    0xa1.toByte,
    0xb1.toByte,
    0x1a,
    0xe1.toByte
  )

  private def chars(s: String): Resource[IO, Array[Char]] =
    Resource.make(IO(s.toCharArray))(a => IO(Arrays.fill(a, '\u0000')))

  def input[A](path: Path, io: CliIO, config: ReaderConfig)(
    use: (Path, Option[Array[Char]]) => IO[A]
  ): IO[A] =
    IO.blocking(
      Files.isRegularFile(path) && Using.resource(Files.newInputStream(path))(in =>
        Arrays.equals(in.readNBytes(8), signature)
      )
    ).flatMap {
      case false => use(path, None)
      case true =>
        def inputError(message: String): IO[A] = IO.raiseError(
          CliException(
            CliError(ErrorCode.IO_READ, message, location = Some(Location.file(path.toString)))
          )
        )
        io.environment("XL_INPUT_PASSWORD") match
          case None =>
            OfficeCrypto.hasEncryptedPackage[IO](path).flatMap {
              case true =>
                inputError("This workbook is encrypted. Set XL_INPUT_PASSWORD to open it.")
              case false => use(path, None)
            }
          case Some(secret) =>
            chars(secret).use { password =>
              OfficeCrypto.decryptedPackage[IO](path, password, config).use {
                case Right(plain) => use(plain, Some(password))
                case Left(e) => inputError(e.message)
              }
            }
    }

  /**
   * The caller owns a private staging file and publishes it only after encryption succeeds. An
   * empty staging file is one a read-only verb never wrote: it stays empty, so the caller's
   * non-empty commit rule withholds it instead of publishing an encrypted empty package over the
   * `-o`/`-i` target.
   */
  def protect(staged: Path, sourcePassword: Option[Array[Char]], io: CliIO): IO[Unit] =
    if !protectable(staged) then IO.unit
    else
      IO.blocking(java.nio.file.Files.size(staged) > 0L)
        .ifM(encryptStaged(staged, sourcePassword, io), IO.unit)

  private def encryptStaged(
    staged: Path,
    sourcePassword: Option[Array[Char]],
    io: CliIO
  ): IO[Unit] =
    def encrypt(p: Array[Char]) = OfficeCrypto
      .encryptPackage[IO](staged, staged, p)
      .flatMap(r =>
        IO.fromEither(r.leftMap(e => CliException(CliError(ErrorCode.IO_WRITE, e.message))))
      )
    io.environment("XL_OUTPUT_PASSWORD") match
      case Some(secret) => chars(secret).use(encrypt)
      case None => sourcePassword.traverse_(encrypt)

  def protectable(path: Path): Boolean =
    val name = path.getFileName.toString.toLowerCase(java.util.Locale.ROOT)
    name.endsWith(".xlsb") || name.endsWith(".xlsx") || name.endsWith(".xlsm")

  def needsProtection(io: CliIO): Boolean = io.environment("XL_OUTPUT_PASSWORD").nonEmpty
