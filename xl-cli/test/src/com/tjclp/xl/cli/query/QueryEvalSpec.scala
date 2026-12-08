package com.tjclp.xl.cli.query

import java.nio.file.Files

import scala.concurrent.duration.*

import cats.effect.{IO, Resource}
import munit.CatsEffectSuite

import com.tjclp.xl.cli.contract.TestFixtures

/**
 * The 20 made-up questions over the 30 made-up workbooks: at least 18 must be answered right. The
 * clock is `QueryEvalMain`'s business; this suite asserts no wall time.
 */
class QueryEvalSpec extends CatsEffectSuite:

  override def munitIOTimeout: Duration = 5.minutes

  private val fixtures = ResourceSuiteLocalFixture(
    "query-eval-fixtures",
    Resource.make(
      IO.blocking(Files.createTempDirectory("xl-query-eval-")).flatTap(QueryFixtures.writeAll(_))
    )(TestFixtures.delete)
  )

  override def munitFixtures = List(fixtures)

  test("at least 18 of the 20 questions are answered right") {
    QueryEval.run(fixtures()).map { report =>
      assert(report.score >= 18, s"\n${report.table}")
    }
  }
