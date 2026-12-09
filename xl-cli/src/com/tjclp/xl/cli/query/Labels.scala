package com.tjclp.xl.cli.query

import java.text.Normalizer
import java.util.Locale

/**
 * Label text as `xl query` compares it (query words and cell text alike): footnote marks and unit
 * parentheticals dropped, `&` and hyphens inside words deleted, plurals folded, finance synonyms
 * mapped to one canonical token. Pure.
 */
object Labels:

  /** A cell with more tokens or characters than this is prose, never a label. */
  val MaxTokens: Int = 8
  val MaxChars: Int = 80

  /** Extra label tokens that cost almost nothing (`Total Revenue` is still revenue). */
  val softTokens: Set[String] = Set("total", "consolidated", "less", "plus")

  val stopWords: Set[String] =
    Set("the", "a", "an", "for", "of", "at", "to", "in", "what", "is", "was", "and")

  /**
   * Words a question may hold that no label is asked to match (`balance`, `total`, `year end`): one
   * or two of them may go unmatched, but only when no cell matches every word (see [[GridSearch]]).
   */
  val weakTerms: Set[String] = Set(
    "balance",
    "amount",
    "value",
    "figure",
    "number",
    "level",
    "total",
    "ending",
    "year",
    "quarter",
    "month",
    "fiscal",
    "full",
    "period"
  )

  /** Canonical token to the phrases that mean it. Phrase rules apply before token rules. */
  private val synonymTable: Map[String, Vector[String]] = Map(
    "revenue" -> Vector("rev", "revs", "sales", "net sales", "turnover", "top line"),
    "cogs" -> Vector("cost of goods sold", "cost of sales"),
    "grossprofit" -> Vector("gross profit", "gp"),
    "opex" -> Vector("operating expenses", "operating costs"),
    "sga" -> Vector("sg&a", "selling general administrative"),
    "salesmarketing" -> Vector("sales & marketing", "s&m"),
    "da" -> Vector(
      "d&a",
      "depreciation amortization",
      "depreciation & amortization",
      "depreciation"
    ),
    "ebit" -> Vector("operating income", "operating profit"),
    "netincome" -> Vector("net income", "net profit", "net earnings", "ni"),
    "capex" -> Vector("capital expenditure", "capital expenditures"),
    "fcf" -> Vector("free cash flow"),
    "nwc" -> Vector("net working capital"),
    "ev" -> Vector("enterprise value", "tev"),
    "headcount" -> Vector("hc", "fte", "ftes"),
    "adjusted" -> Vector("adj"),
    "variance" -> Vector("var"),
    "%" -> Vector("pct", "percent"),
    "ltm" -> Vector("ttm"),
    "ending" -> Vector("end", "ended", "closing", "eop"),
    "beginning" -> Vector("opening", "bop"),
    "excluding" -> Vector("ex", "excl", "exclude", "excludes", "excluded"),
    "prioryear" -> Vector("prior year", "last year", "previous year", "py", "ly")
  )

  /** The canonical tokens: fixed points of [[tokens]] (`cogs` is never folded to `cog`). */
  val canonicals: Set[String] = synonymTable.keySet

  /** Finance words that are never an entity, even when a file name contains them. */
  private val financeWords: Set[String] = Set(
    "ebitda",
    "margin",
    "moic",
    "irr",
    "debt",
    "equity",
    "multiple",
    "cash",
    "tax",
    "interest"
  )

  private val scenarioWords: Set[String] =
    Set("actual", "budget", "plan", "forecast", "estimate", "projected")

  // --- normalisation --------------------------------------------------------------------------

  private val superscriptDigits = "[⁰¹²³⁴⁵⁶⁷⁸⁹]".r
  private val edgeMarks = "^[\\s*†‡]+|[\\s*†‡:]+$".r
  private val footnoteNumber = "^[(\\[]\\d{1,2}[)\\]]\\s*|\\s*[(\\[]\\d{1,2}[)\\]]$".r
  private val parenthetical = "\\(([^()]*)\\)".r
  private val unitWords =
    "(?:^|[\\s;,])(?:\\$|€|£|mm|m|bn|k|000s?|usd|eur|gbp|millions?|thousands?|billions?)(?:$|[\\s;,])".r

  /** Whether a parenthetical's content names a unit or scale (`$ in millions`, `000s`, `USD`). */
  private def isUnit(content: String): Boolean =
    content
      .exists(c => c == '$' || c == '€' || c == '£') || unitWords.findFirstIn(content).isDefined

  private val wholeUnit =
    "(?i)^[$€£]?\\s*(?:in\\s+)?(?:mm|m|bn|k|000s?|usd|eur|gbp|millions?|thousands?|billions?)$|^[$€£]$".r

  /**
   * The unit note a label or title states (`Revenue ($mm)` → `$mm`, `Income Statement ($ in
   * millions)` → `$ in millions`, a `$mm` header cell), the text [[clean]] drops.
   */
  def unitOf(text: String): Option[String] =
    val t = Normalizer.normalize(text, Normalizer.Form.NFKC).trim
    parenthetical
      .findAllMatchIn(t)
      .map(_.group(1))
      .find(isUnit)
      .flatMap(_.split(';').headOption)
      .map(_.trim)
      .orElse(Option.when(wholeUnit.matches(t))(t))

  private val bareUnit = "(?i)^(?:x|%)$".r

  /** A cell that holds nothing but a unit (`$mm`, `000s`, `x`, `%`): the unit of its row. */
  def unitCell(text: String): Option[String] =
    val t = Normalizer.normalize(text, Normalizer.Form.NFKC).trim
    Option.when(wholeUnit.matches(t) || bareUnit.matches(t))(t)

  private val possessive = "(?<=\\p{L})['’]s\\b".r

  /**
   * NFKC, lowercase, trimmed; possessive `'s`, footnote marks (`*`, `†`, `‡`, superscript digits,
   * `(1)`, a trailing `:`) and unit parentheticals removed. Periods are still in the text (see
   * [[Period.extract]]).
   */
  def clean(text: String): String =
    val noSuper = superscriptDigits.replaceAllIn(text, " ")
    val nfkc = possessive.replaceAllIn(
      Normalizer.normalize(noSuper, Normalizer.Form.NFKC).toLowerCase(Locale.ROOT),
      ""
    )
    val marks = edgeMarks.replaceAllIn(footnoteNumber.replaceAllIn(nfkc.trim, ""), "")
    val units = parenthetical.replaceAllIn(
      marks,
      m => if isUnit(m.group(1)) then " " else java.util.regex.Matcher.quoteReplacement(m.matched)
    )
    edgeMarks.replaceAllIn(footnoteNumber.replaceAllIn(units.trim, ""), "").trim

  private val innerAmp = "(?<=[\\p{L}\\p{N}])&(?=[\\p{L}\\p{N}])".r
  private val innerHyphen = "(?<=[\\p{L}\\p{N}])-(?=[\\p{L}\\p{N}])".r

  /**
   * A token: a number standing alone (`9.0x`, `7.50`; a trailing `x` is part of it), a run of
   * letters and digits, or `%`.
   */
  private val tokenRx =
    "(?<![\\p{L}\\p{N}.])(\\d+(?:\\.\\d+)?x?)(?![\\p{L}\\p{N}])|[\\p{L}\\p{N}]+|%".r

  /** `9.0x`, `9.00x` and `9x` are `9x`; `7.50` is `7.5`; integers are kept as they are. */
  private def canonicalNumber(n: String): String =
    val (digits, x) = if n.endsWith("x") then (n.dropRight(1), "x") else (n, "")
    val trimmed =
      if digits.contains('.') then digits.reverse.dropWhile(_ == '0').dropWhile(_ == '.').reverse
      else digits
    trimmed + x

  /** Whether a token is a number term (`9x`, `7.5`, `2030`): only an equal label token meets it. */
  def isNumber(token: String): Boolean = token.headOption.exists(_.isDigit)

  /**
   * Fold an English plural (`expenses` → `expense`, `taxes` → `tax`); short words and canonical
   * tokens are kept.
   */
  def singular(token: String): String =
    if token.length <= 3 || !token.endsWith("s") || token.forall(_.isDigit) ||
      canonicals.contains(token)
    then token
    else if token.endsWith("ss") || token.endsWith("us") || token.endsWith("is") then token
    else if Vector("xes", "ches", "shes", "sses").exists(token.endsWith) then token.dropRight(2)
    else token.dropRight(1)

  /**
   * Raw tokens of cleaned text: `&`/hyphens in words deleted, numbers canonical (`9.0x` = `9x`),
   * `%` kept, plurals folded.
   */
  private def rawTokens(cleaned: String): Vector[String] =
    val joined = innerHyphen.replaceAllIn(innerAmp.replaceAllIn(cleaned, ""), "")
    tokenRx
      .findAllMatchIn(joined)
      .map(m => Option(m.group(1)).fold(m.matched)(canonicalNumber))
      .toVector
      .filter(t => t.nonEmpty && t != "and")
      .map(singular)

  /** Phrase rules (two or more tokens), longest first, then the one-token rules. */
  private val rules: Vector[(Vector[String], String)] =
    synonymTable.toVector.flatMap { (canonical, variants) =>
      variants.map(v => rawTokens(v.toLowerCase(Locale.ROOT)) -> canonical)
    }
  private val phraseRules: Vector[(Vector[String], String)] =
    rules.filter(_._1.size > 1).sortBy(p => (-p._1.size, p._1.mkString(" ")))
  private val tokenRules: Map[String, String] =
    rules.collect { case (Vector(t), c) => t -> c }.toMap

  private def applySynonyms(tokens: Vector[String]): Vector[String] =
    @scala.annotation.tailrec
    def loop(rest: Vector[String], acc: Vector[String]): Vector[String] =
      if rest.isEmpty then acc
      else
        phraseRules.find((phrase, _) => rest.startsWith(phrase)) match
          case Some((phrase, canonical)) => loop(rest.drop(phrase.size), acc :+ canonical)
          case None =>
            val t = rest.headOption.getOrElse("")
            loop(rest.drop(1), acc :+ tokenRules.getOrElse(t, t))
    loop(tokens, Vector.empty)

  /** Canonical tokens of already-[[clean]]ed text: synonyms applied, stop words dropped, unique. */
  def tokensOfCleaned(cleaned: String): Vector[String] =
    applySynonyms(rawTokens(cleaned)).filterNot(stopWords.contains).distinct

  /** Canonical tokens of arbitrary text. */
  def tokens(text: String): Vector[String] = tokensOfCleaned(clean(text))

  /**
   * A word that names what follows it only to exclude it (`net of`, `excluding` / `ex`, `before`,
   * `without`), with the words it excludes, up to the next punctuation mark.
   */
  private val negationRx =
    "\\b(net\\s+of|excluding|excludes|excluded|exclude|excl\\.?|ex|before|without)\\s+([^,;:()\\[\\]/]+)".r

  /**
   * The words a label names only to exclude them, by the token of the negating word: `First Lien
   * Debt, Net of Cash` is `net -> cash`, `Overall (ex Halberd)` is `excluding -> halberd`. A word
   * the label also names outside such a clause (`Cash, Net of Restricted Cash`) is not listed.
   */
  def negated(text: String): Vector[(String, Vector[String])] =
    val cleaned = clean(text)
    val found = negationRx.findAllMatchIn(cleaned).toVector
    if found.isEmpty then Vector.empty
    else
      val outside = tokensOfCleaned(negationRx.replaceAllIn(cleaned, " ")).toSet
      found.flatMap { m =>
        val neg = m.group(1).split("\\s+").headOption.getOrElse("") match
          case "net" => "net"
          case "before" => "before"
          case "without" => "without"
          case _ => "excluding"
        val words = tokensOfCleaned(m.group(2)).filterNot(outside.contains)
        Option.when(words.nonEmpty)(neg -> words)
      }

  /** Every word the synonym table, the finance list and the scenario words know. */
  val lexicon: Set[String] =
    synonymTable.keySet ++
      synonymTable.values.flatten.flatMap(v => rawTokens(v.toLowerCase(Locale.ROOT))) ++
      financeWords ++ scenarioWords ++ softTokens

  // --- matching -------------------------------------------------------------------------------

  /** Levenshtein distance capped at 2 (all callers ask "at most one edit?"). */
  private def withinOneEdit(a: String, b: String): Boolean =
    if a == b then true
    else if math.abs(a.length - b.length) > 1 then false
    else
      val (s, t) = if a.length <= b.length then (a, b) else (b, a)
      val i = s.indices.find(k => s(k) != t(k)).getOrElse(s.length)
      if s.length == t.length then s.substring(i + 1) == t.substring(i + 1)
      else s.substring(i) == t.substring(i + 1)

  /** 1.0 for an exact match, 0.9 for one edit between words of 5+ letters (no number), else 0. */
  def tokenMatch(query: String, label: String): Double =
    if query == label then 1.0
    else if query.length >= 5 && label.length >= 5 && !query.exists(_.isDigit) &&
      !label.exists(_.isDigit) && withinOneEdit(query, label)
    then 0.9
    else 0.0

  /** The label tokens that match no query token and are not soft. */
  def hardExtras(query: Vector[String], label: Vector[String]): Vector[String] =
    label.filter(l => !softTokens.contains(l) && query.forall(q => tokenMatch(q, l) == 0.0))

  /** The best match factor of `query` among `label`'s tokens (0 when absent). */
  def matchIn(query: String, label: Vector[String]): Double =
    label.foldLeft(0.0)((best, l) => math.max(best, tokenMatch(query, l)))

  /**
   * How well a label explains its share of the query: `1 − 0.5 × extra / |L|`, where `extra` counts
   * label tokens that match no query token and are not soft (each soft extra costs 0.03), times 0.9
   * for each query token matched only by one edit. An empty label scores 1.
   */
  def score(query: Vector[String], label: Vector[String]): Double =
    if label.isEmpty then 1.0
    else
      val extras = label.filter(l => query.forall(q => tokenMatch(q, l) == 0.0))
      val (soft, hard) = extras.partition(softTokens.contains)
      val fuzzy = query.map(matchIn(_, label)).filter(m => m > 0.0 && m < 1.0)
      val base = 1.0 - 0.5 * hard.size.toDouble / label.size - 0.03 * soft.size
      math.max(0.0, base) * fuzzy.foldLeft(1.0)(_ * _)
