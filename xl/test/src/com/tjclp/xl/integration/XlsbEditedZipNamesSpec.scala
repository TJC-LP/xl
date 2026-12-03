package com.tjclp.xl.integration

import java.nio.{ByteBuffer, ByteOrder}
import java.nio.charset.StandardCharsets
import java.nio.file.{Files, Path}
import java.util.zip.{ZipFile, ZipInputStream}
import scala.jdk.CollectionConverters.*
import scala.util.Using
import munit.FunSuite
import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.cells.CellValue
import com.tjclp.xl.io.Excel

class XlsbEditedZipNamesSpec extends FunSuite:
  private def directory(file: Path) = Using.resource(new ZipFile(file.toFile)) { z =>
    z.entries()
      .asScala
      .filterNot(_.isDirectory)
      .map(e => e.getName -> (e.getCrc, e.getSize, e.getMethod))
      .toMap
  }
  private def locals(file: Path) = Using.resource(new ZipInputStream(Files.newInputStream(file))) {
    z =>
      Iterator
        .continually(Option(z.getNextEntry))
        .takeWhile(_.nonEmpty)
        .flatten
        .filterNot(_.isDirectory)
        .map(e => e.getName -> z.readAllBytes().toVector)
        .toMap
  }
  private def shorterLocalName(bytes: Array[Byte]): Array[Byte] =
    val out = bytes.clone()
    val wrongName = "xl/vbaProjectX.bi".getBytes(StandardCharsets.UTF_8)
    val at = out.indexOfSlice(wrongName)
    assert(at >= 30)
    val fields = ByteBuffer.wrap(out).order(ByteOrder.LITTLE_ENDIAN)
    assertEquals(fields.getShort(at - 4).toInt, wrongName.length)
    assertEquals(fields.getShort(at - 2).toInt, 0)
    fields.putShort(at - 4, (wrongName.length - 4).toShort)
    fields.putShort(at - 2, 4.toShort)
    // Exchange the last four name bytes for a well-formed empty ZIP extra field. The start of
    // compressed data and all central directory offsets stay the same.
    fields.putInt(at + wrongName.length - 4, 0xcafe)
    out

  private def zip64Directory(bytes: Array[Byte]): Array[Byte] =
    val endAt = bytes.length - 22
    val end = ByteBuffer.wrap(bytes.drop(endAt)).order(ByteOrder.LITTLE_ENDIAN)
    assertEquals(end.getInt(0), 0x06054b50)
    assertEquals(end.getShort(20).toInt, 0)
    val directory = ByteBuffer.allocate(76).order(ByteOrder.LITTLE_ENDIAN)
    directory.putInt(0x06064b50).putLong(44).putShort(45).putShort(45).putInt(0).putInt(0)
    directory.putLong(end.getShort(8) & 0xffffL).putLong(end.getShort(10) & 0xffffL)
    directory.putLong(end.getInt(12) & 0xffffffffL).putLong(end.getInt(16) & 0xffffffffL)
    directory.putInt(0x07064b50).putInt(0).putLong(endAt.toLong).putInt(1)
    end.putShort(8, -1).putShort(10, -1).putInt(12, -1).putInt(16, -1)
    bytes.take(endAt) ++ directory.array() ++ end.array()

  Vector[(String, Array[Byte] => Array[Byte])](
    "original" -> identity,
    "shorter local entry name" -> shorterLocalName,
    "ZIP64 directory" -> zip64Directory
  ).foreach { (variant, prepare) =>
    test(s"an edited archive reconciles the VBA local name and payload ($variant)") {
      val dir = Files.createTempDirectory("xlsb-local-header-")
      try
        val src = dir.resolve("in.xlsb"); val out = dir.resolve("out.xlsb");
        val copy = dir.resolve("unmodified.xlsb")
        Using.resource(
          Option(getClass.getResourceAsStream("/fixtures/calamine-local-name-mismatch.xlsb"))
            .getOrElse(fail("missing calamine fixture"))
        )(in => Files.write(src, prepare(in.readAllBytes())))
        val old = directory(src); val previous = locals(src)
        val name = "xl/vbaProject.bin"
        assert(old.contains(name)); assert(!previous.contains(name))
        val wrongName = previous.keySet.diff(old.keySet).toVector
        assertEquals(wrongName.size, 1)
        val wb = Excel.read(src.toString)
        Excel.write(wb, copy.toString)
        assertEquals(Files.mismatch(src, copy), -1L)
        val target = ARef.from0(7, 11)
        Excel.write(wb.put(wb.sheets(0).put(target, CellValue.Number(42))), out.toString)
        val indexed = directory(out); val sequential = locals(out)
        assertEquals(indexed.keySet, sequential.keySet)
        assertEquals(indexed(name), old(name))
        assertEquals(sequential(name), previous(wrongName(0)))
        assertEquals(Excel.read(out.toString).sheets(0).cells.valueAt(target), CellValue.Number(42))
      finally
        Using.resource(Files.walk(dir))(
          _.iterator.asScala.toVector.reverse.foreach(Files.deleteIfExists)
        )
    }
  }
