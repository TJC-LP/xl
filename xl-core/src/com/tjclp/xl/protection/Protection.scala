package com.tjclp.xl.protection

import java.nio.{ByteBuffer, ByteOrder}
import java.nio.charset.StandardCharsets
import java.security.MessageDigest
import scala.annotation.tailrec
import scala.util.Try
import com.tjclp.xl.error.{XLError, XLResult}

/** Stored 16-bit Excel editing-protection verifier. */
opaque type LegacyProtectionHash = Int
object LegacyProtectionHash:
  def fromInt(v: Int): XLResult[LegacyProtectionHash] =
    Either.cond(
      v >= 0 && v <= 0xffff,
      v,
      XLError.InvalidWorkbook("legacy protection verifier must fit 16 bits")
    )
  def fromHex(s: String): XLResult[LegacyProtectionHash] =
    if s.isEmpty || s.length > 4 || !s.forall(c => Character.digit(c, 16) >= 0) then
      Left(XLError.InvalidWorkbook("invalid hexadecimal protection verifier"))
    else fromInt(Integer.parseInt(s, 16))

  /**
   * Legacy password verifier method 1. Supply the already encoded byte string when its legacy code
   * page is known; ASCII avoids locale-dependent narrowing.
   */
  def fromPasswordBytes(bytes: Vector[Byte]): XLResult[LegacyProtectionHash] =
    if bytes.size > 255 then
      Left(XLError.InvalidWorkbook("legacy protection password exceeds one-byte length"))
    else
      def rotate(n: Int) = ((n << 1) & 0x7fff) | ((n >>> 14) & 1)
      val h = bytes.reverseIterator.foldLeft(0)((n, b) => rotate(n) ^ (b & 255))
      Right(if bytes.isEmpty then 0 else rotate(h) ^ bytes.size ^ 0xce4b)

  def fromAsciiPassword(password: String): XLResult[LegacyProtectionHash] =
    if password.forall(_ <= 127) then
      fromPasswordBytes(password.getBytes(StandardCharsets.US_ASCII).toVector)
    else
      Left(
        XLError.InvalidWorkbook(
          "supply the password's legacy encoding or an ISO verifier for non-ASCII text"
        )
      )
  extension (hash: LegacyProtectionHash)
    def value: Int = hash
    def hex: String = f"$hash%04X"

/**
 * ISO write-protection verifier. Reading a file decodes these values without performing its
 * requested hash iterations. Unknown algorithm names can round-trip unchanged.
 */
final case class ProtectionHash private (
  algorithm: String,
  hash: Vector[Byte],
  salt: Vector[Byte],
  spinCount: Long
) derives CanEqual
object ProtectionHash:
  def fromStored(
    algorithm: String,
    hash: Vector[Byte],
    salt: Vector[Byte],
    spinCount: Long
  ): XLResult[ProtectionHash] =
    Either.cond(
      algorithm.nonEmpty && algorithm.length <= 32767 && hash.nonEmpty && spinCount >= 0 && spinCount <= 0xffffffffL,
      new ProtectionHash(algorithm, hash, salt, spinCount),
      XLError.InvalidWorkbook("invalid ISO protection verifier")
    )

  /**
   * ISO write protection (MS-OFFCRYPTO §2.4.2.4), for an explicitly chosen password and salt.
   * Supplying the salt makes derivation deterministic. Packages store only the resulting verifier.
   */
  def derive(
    password: String,
    salt: Vector[Byte],
    spinCount: Int,
    algorithm: String = "SHA-512"
  ): XLResult[ProtectionHash] =
    if spinCount < 0 then Left(XLError.InvalidWorkbook("negative protection iteration count"))
    else
      Try(MessageDigest.getInstance(algorithm)).toEither.left
        .map(_ => XLError.InvalidWorkbook("unavailable protection digest algorithm"))
        .flatMap { md =>
          md.update(salt.toArray)
          val initial = md.digest(password.getBytes(StandardCharsets.UTF_16LE))
          val counter = ByteBuffer.allocate(4).order(ByteOrder.LITTLE_ENDIAN)
          @tailrec def rounds(i: Int, previous: Array[Byte]): Array[Byte] =
            if i == spinCount then previous
            else
              counter.putInt(0, i)
              md.update(previous)
              rounds(i + 1, md.digest(counter.array()))
          fromStored(algorithm, rounds(0, initial).toVector, salt, spinCount.toLong)
        }

/** Both verifier forms can coexist in one Office file. */
final case class ProtectionPassword(
  legacy: Option[LegacyProtectionHash] = None,
  iso: Option[ProtectionHash] = None
) derives CanEqual

/** XML permits a workbook verifier and an independent revisions verifier. */
final case class WorkbookProtection(
  lockStructure: Boolean = false,
  lockWindows: Boolean = false,
  lockRevision: Boolean = false,
  workbook: ProtectionPassword = ProtectionPassword(),
  revisions: ProtectionPassword = ProtectionPassword()
) derives CanEqual

enum SheetAction(val attribute: String, val blockedByDefault: Boolean) derives CanEqual:
  case EditObjects extends SheetAction("objects", false)
  case EditScenarios extends SheetAction("scenarios", false)
  case FormatCells extends SheetAction("formatCells", true)
  case FormatColumns extends SheetAction("formatColumns", true)
  case FormatRows extends SheetAction("formatRows", true)
  case InsertColumns extends SheetAction("insertColumns", true)
  case InsertRows extends SheetAction("insertRows", true)
  case InsertHyperlinks extends SheetAction("insertHyperlinks", true)
  case DeleteColumns extends SheetAction("deleteColumns", true)
  case DeleteRows extends SheetAction("deleteRows", true)
  case SelectLockedCells extends SheetAction("selectLockedCells", false)
  case Sort extends SheetAction("sort", true)
  case AutoFilter extends SheetAction("autoFilter", true)
  case PivotTables extends SheetAction("pivotTables", true)
  case SelectUnlockedCells extends SheetAction("selectUnlockedCells", false)

/** A present disabled record can still contain permissions and verifier material to preserve. */
final case class SheetProtection(
  enabled: Boolean = true,
  blocked: Set[SheetAction] = SheetProtection.defaultBlocked,
  password: ProtectionPassword = ProtectionPassword()
) derives CanEqual:
  def allows(action: SheetAction): Boolean = !enabled || !blocked(action)
  def allow(action: SheetAction): SheetProtection = copy(blocked = blocked - action)
  def deny(action: SheetAction): SheetProtection = copy(blocked = blocked + action)
object SheetProtection:
  val defaultBlocked: Set[SheetAction] = SheetAction.values.filter(_.blockedByDefault).toSet

/** Per-cell XF permissions. Excel enforces them while the worksheet is protected. */
final case class CellProtection(locked: Boolean = true, hidden: Boolean = false) derives CanEqual

/** Read-only recommendation and write-reservation verifier stored in the workbook. */
final case class FileSharing(
  readOnlyRecommended: Boolean = false,
  userName: Option[String] = None,
  reservation: ProtectionPassword = ProtectionPassword()
) derives CanEqual
