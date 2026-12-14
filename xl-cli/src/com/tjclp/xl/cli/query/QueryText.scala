package com.tjclp.xl.cli.query

import java.util.Locale

/**
 * A question split into what to look for: label `terms` (canonical tokens), at most one `period`,
 * the `entity` words that pick workbooks, and a `sheetHint` (`… in Summary`) that becomes a hard
 * sheet filter when a candidate workbook has such a sheet (otherwise the question is parsed again
 * with `allowHint = false`, so the words count as ordinary text). `optional` holds the free words
 * among the terms (`by`, `on`): like a weak word, one may go unmatched, but only when no cell
 * matches every word, so a label that holds it wins. `breakdown` maps `by` / `across` to the
 * question word right after it (kept even when that word is an entity word): the free word may go
 * unmatched only when a label of the cell itself holds that word.
 */
final case class ParsedQuery(
  text: String,
  terms: Vector[String],
  period: Option[Period],
  entity: Vector[String],
  sheetHint: Option[String],
  optional: Vector[String] = Vector.empty,
  breakdown: Map[String, String] = Map.empty
) derives CanEqual:

  /** What a label is scored against: the terms and the free words. */
  def scored: Vector[String] = (terms ++ optional).distinct

/** Question text to [[ParsedQuery]]: deterministic rules, no model. Pure. */
object QueryText:

  private val sheetHintRx = "(?i)^(.*\\S)\\s+(?:in|sheet)\\s+(\\S.*)$".r

  /** Words of the question form (`which`, `how much`, `did`): dropped, they are not labels. */
  val questionWords: Set[String] = Set(
    "which",
    "who",
    "whom",
    "how",
    "much",
    "many",
    "did",
    "does",
    "do",
    "had",
    "has",
    "have",
    "are",
    "were",
    "be",
    "been",
    "will",
    "would",
    "can",
    "could",
    "show",
    "tell",
    "give",
    "find",
    "get",
    "me",
    "please",
    "there",
    "their",
    "our",
    "my",
    "your"
  )

  /**
   * Free words: a label need not hold them when no label holds every word (`revenue by segment`).
   * `per` is not one: it names a ratio (`revenue per store`).
   */
  val freeWords: Set[String] = Set("by", "on", "as", "from", "with", "during", "across")

  /** Free words that ask for a breakdown: the word after them must be in the cell's own labels. */
  val breakdownWords: Set[String] = Set("by", "across")
  private val entityRx = "(?i)\\b(for|of)\\s+(.+)$".r
  private val hintThenEntityRx = "(?i)^(.*?\\S)\\s+((for|of)\\s+(\\S.*))$".r

  /** Lowercase tokens of a file name, split on `_ - . space` (the extension dropped). */
  def fileTokens(fileName: String): Vector[String] =
    val base = fileName.lastIndexOf('.') match
      case i if i > 0 => fileName.substring(0, i)
      case _ => fileName
    base.toLowerCase(Locale.ROOT).split("[_\\-. ]+").toVector.filter(_.nonEmpty)

  /**
   * Parse `text`. `vocabulary` holds the file-name tokens of the catalogue: a term outside the
   * finance lexicon that is one of them is an implicit entity (`Acme`, `LBO`). Words after `for`
   * name the entity; words after `of` only when a file name holds them (`days of inventory`).
   */
  def parse(text: String, vocabulary: Set[String], allowHint: Boolean = true): ParsedQuery =
    val trimmed = text.trim
    def named(words: String): Vector[String] =
      Labels.tokensOfCleaned(Period.extract(Labels.clean(words))._2)
    val (body, hint) = trimmed match
      // `in Summary for Acme` (or `of Acme`, a file-name word): the sheet is the words before it,
      // the entity stays in the body
      case sheetHintRx(before, hintThenEntityRx(sheet, entity, kw, words))
          if allowHint && (kw.equalsIgnoreCase("for") || {
            val ws = named(words).filterNot(Labels.lexicon.contains)
            ws.nonEmpty && ws.forall(vocabulary.contains)
          }) =>
        (s"$before $entity", Some(sheet.trim))
      case sheetHintRx(before, sheet) if allowHint => (before, Some(sheet.trim))
      case _ => (trimmed, None)
    val (period, rest) = Period.extract(Labels.clean(body))
    val words = Labels.tokensOfCleaned(rest).filterNot(questionWords.contains)
    val explicit = entityRx
      .findFirstMatchIn(body)
      .toList
      .toVector
      .flatMap { m =>
        val words = named(m.group(2))
        if m.group(1).equalsIgnoreCase("of") then words.filter(vocabulary.contains) else words
      }
      .filterNot(Labels.lexicon.contains)
    val implicitEntity = words.filter(w => !Labels.lexicon.contains(w) && vocabulary.contains(w))
    val entity = (explicit ++ implicitEntity).distinct
    val terms = words.filterNot(entity.contains)
    val free = terms.filter(freeWords.contains)
    val breakdown = words.zipWithIndex.collect {
      case (w, i) if breakdownWords.contains(w) && terms.contains(w) && i + 1 < words.size =>
        w -> words(i + 1)
    }.toMap
    ParsedQuery(
      text = trimmed,
      terms = terms,
      period = period,
      entity = entity,
      sheetHint = hint,
      optional = free,
      breakdown = breakdown
    )
