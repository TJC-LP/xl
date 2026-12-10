package com.tjclp.xl.cli.query

import java.nio.file.Files

import scala.concurrent.duration.*

import cats.effect.{IO, Resource}
import munit.CatsEffectSuite

import com.tjclp.xl.cli.contract.TestFixtures

/**
 * The 20 made-up questions over the 30 made-up workbooks: at least 18 must be answered right and no
 * single answer may be wrong (a wrong answer is worse than a list). The 15 layout questions over
 * the 8 layout fixtures: at least 13, and no wrong `ok` among them or the probes. The clock is
 * `QueryEvalMain`'s business; this suite asserts no wall time.
 */
class QueryEvalSpec extends CatsEffectSuite:

  override def munitIOTimeout: Duration = 5.minutes

  private val fixtures = ResourceSuiteLocalFixture(
    "query-eval-fixtures",
    Resource.make(
      IO.blocking(Files.createTempDirectory("xl-query-eval-")).flatTap(QueryFixtures.writeAll(_))
    )(TestFixtures.delete)
  )

  private val layouts = ResourceSuiteLocalFixture(
    "query-layout-fixtures",
    Resource.make(
      IO.blocking(Files.createTempDirectory("xl-query-layouts-"))
        .flatTap(QueryFixtures.writeLayouts(_))
    )(TestFixtures.delete)
  )

  override def munitFixtures = List(fixtures, layouts)

  test("at least 18 of the 20 questions are answered right, and no `ok` answer is wrong") {
    QueryEval.run(fixtures()).map { report =>
      assert(report.score >= 18, s"\n${report.table}")
      val wrong = report.outcomes.filter(o => o.status == QueryStatus.Ok.name && !o.correct)
      assertEquals(wrong.map(_.id), Vector.empty, s"\n${report.table}")
    }
  }

  test("layouts: at least 13 of the 15 are answered right; no question or probe is a wrong `ok`") {
    QueryEval.run(layouts(), QueryEval.layoutQuestionsFile).map { report =>
      assert(report.score >= 13, s"\n${report.table}")
      assertEquals(report.wrongOk.map(_.id), Vector.empty, s"\n${report.table}")
      // The probes of the side-by-side tables, $/% twins, open periods and sparse quarter rows
      // (`lr…`), and their trap twins, are each answered as expected
      val missed = report.probes.filter(p => p.id.startsWith("lr") && !p.correct).map(_.id)
      assertEquals(missed, Vector.empty, s"\n${report.table}")
    }
  }
