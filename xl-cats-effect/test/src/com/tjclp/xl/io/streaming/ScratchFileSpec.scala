package com.tjclp.xl.io.streaming

import java.io.IOException
import java.nio.file.Files

import scala.util.Using

import munit.FunSuite

class ScratchFileSpec extends FunSuite:
  test("closing a scratch file releases the handle and removes the temporary path") {
    val path = Files.createTempFile("xl-scratch-", ".bin")
    val channel = Using.resource(new ScratchFile(() => path)) { scratch =>
      scratch.file.writeLong(37L)
      assertEquals(Files.size(path), 8L)
      scratch.file.getChannel
    }
    assert(!channel.isOpen)
    assert(!Files.exists(path))
  }

  test("a failed second-stage acquisition releases its newly created path") {
    // An empty directory reliably fails RandomAccessFile acquisition, including when run as root.
    val path = Files.createTempDirectory("xl-scratch-open-failure-")
    try
      intercept[IOException](new ScratchFile(() => path))
      assert(!Files.exists(path))
    finally Files.deleteIfExists(path)
  }
