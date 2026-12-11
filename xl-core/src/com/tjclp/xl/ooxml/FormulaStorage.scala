package com.tjclp.xl.ooxml

import java.util.Locale

/**
 * GH-556: the storage form of formula text — how a cell formula is spelled inside `<f>`.
 *
 * Excel stores functions introduced after Excel 2007 with a `_xlfn.` prefix (`_xlfn.MAXIFS(...)`,
 * `_xlfn.XLOOKUP(...)`), the dynamic-array pair FILTER/SORT under `_xlfn._xlws.`, and the parameter
 * names of LET and LAMBDA — each declaration and each reference — under `_xlpm.`
 * (`_xlfn.LET(_xlpm.x,1,_xlpm.x+1)`). A bare `MAXIFS(` in the file is an undefined name to desktop
 * Excel and LibreOffice: the cell shows `#NAME?` as soon as it recalculates, even though the cached
 * value was correct; a LET whose names lack `_xlpm.` is reported as unreadable content on open. The
 * model keeps the user-facing bare spelling (what Excel's own formula bar shows); this object maps
 * between the two at the `<f>` boundary in both directions:
 *
 *   - [[toStored]] — model → file: strip the display form's leading '=' (GH-456), prefix every call
 *     to a function in [[FutureFunctions]] that is not already prefixed, and prefix every
 *     LET/LAMBDA parameter (declaration or reference) that is not already prefixed.
 *   - [[fromStored]] — file → model: strip `_xlfn.` / `_xlfn._xlws.` from calls to functions in
 *     [[FutureFunctions]] and `_xlpm.` from LET/LAMBDA parameters. A prefix the writer would not
 *     restore — on a function outside the list, or `_xlpm.` on a token outside a recognized
 *     parameter position — is kept verbatim, so a round trip never loses one.
 *   - [[bareFunctionName]] — the parser's rule: any `_xlfn.` / `_xlws.` prefix is dropped before
 *     the registry lookup, so inherited formulas parse whether or not the reader canonicalized
 *     them.
 *   - [[bareFutureCalls]] — the lint's rule (`xlfn-missing`, GH-577): the calls in a stored formula
 *     that [[toStored]] would still prefix, observed by the same scanner.
 *
 * The scanner is grammar-light on purpose: it skips string literals (`"..."` with `""` escapes),
 * quoted sheet names (`'...'` with `''` escapes), bracketed structured/external references
 * (`Table1[...]`, `[1]Sheet!A1`, with their `'`-escaped specials), array constants (`{...}`) and
 * error literals (`#N/A`), and rewrites only identifier tokens directly followed by `(` — plus,
 * inside a LET or LAMBDA call, the identifiers at parameter positions and the references to them.
 * Everything else is copied byte for byte, so formulas the evaluator cannot parse still get the
 * right storage form.
 *
 * Both mappings return their input untouched, without scanning or allocating, on the common miss: a
 * formula without a call for [[toStored]], a formula without `_xl` anywhere for [[fromStored]].
 */
object FormulaStorage:

  /**
   * External-workbook ordinals (>= 1) referenced by a formula's stored text (GH-525): the `[N]` of
   * `'[3]Sheet Name'!A1`, `[5]Data!B2`, `'[5]Q1:Q4'!C3` and `[2]!ExtName`. Ordinal 0 is the
   * self-workbook and is never returned; ordinals past Int range clamp to Int.MaxValue (still
   * dangling). Precision rules, false-positive-averse by construction:
   *
   *   - double-quoted string literals are skipped (`""` escape), so `"see [3]"` never counts
   *   - a quoted sheet name only yields an ordinal immediately after the opening apostrophe (`''`
   *     escape) — Excel forbids `[`/`]` in sheet names, so no other bracket occurs inside
   *   - a bracket preceded directly by an identifier character or `]` is a structured reference
   *     (`Table1[Col]`, `Table1[[#This Row],[Col]]`, R1C1-style `R[1]C[2]`) and is skipped to its
   *     matching close, nesting-aware — a table column literally named "3" never counts
   *   - a non-numeric bracket in reference position (`[Book1.xlsx]Sheet1!A1` file-name form) is
   *     skipped: lint is not a syntax validator
   */
  private[xl] def externalOrdinals(formula: String): Set[Int] =
    val n = formula.length

    def isIdentChar(c: Char): Boolean =
      c.isLetterOrDigit || c == '_' || c == '.' || c == ']'

    @annotation.tailrec
    def skipString(i: Int): Int = // i is the first index after the opening '"'
      if i >= n then n
      else if formula(i) == '"' then
        if i + 1 < n && formula(i + 1) == '"' then skipString(i + 2) else i + 1
      else skipString(i + 1)

    @annotation.tailrec
    def skipQuotedName(i: Int): Int = // i is the first index after the opening '\''
      if i >= n then n
      else if formula(i) == '\'' then
        if i + 1 < n && formula(i + 1) == '\'' then skipQuotedName(i + 2) else i + 1
      else skipQuotedName(i + 1)

    @annotation.tailrec
    def skipStructured(i: Int, open: Int): Int = // i is the first index after an opening '['
      if i >= n then n
      else
        formula(i) match
          case '\'' => skipStructured(i + 2, open) // structured-header escape, including '[' / ']'
          case '[' => skipStructured(i + 1, open + 1)
          case ']' => if open == 1 then i + 1 else skipStructured(i + 1, open - 1)
          case _ => skipStructured(i + 1, open)

    // i points at '['; Some((ordinal, index after ']')) when the bracket holds only digits
    def ordinalAt(i: Int): Option[(Int, Int)] =
      val close = formula.indexOf(']', i + 1)
      if close <= i + 1 then None
      else
        val digits = formula.substring(i + 1, close)
        if digits.forall(c => c >= '0' && c <= '9') then
          val ordinal =
            digits.toLongOption.fold(Int.MaxValue)(l => math.min(l, Int.MaxValue.toLong).toInt)
          Some((ordinal, close + 1))
        else None

    @annotation.tailrec
    def loop(i: Int, prev: Option[Char], acc: Set[Int]): Set[Int] =
      if i >= n then acc
      else
        formula(i) match
          case '"' => loop(skipString(i + 1), Some('"'), acc)
          case '\'' =>
            if i + 1 < n && formula(i + 1) == '[' then
              ordinalAt(i + 1) match
                case Some((ordinal, after)) =>
                  loop(
                    skipQuotedName(after),
                    Some('\''),
                    if ordinal >= 1 then acc + ordinal else acc
                  )
                case None => loop(skipQuotedName(i + 1), Some('\''), acc)
            else loop(skipQuotedName(i + 1), Some('\''), acc)
          case '[' =>
            if prev.exists(isIdentChar) then loop(skipStructured(i + 1, 1), Some(']'), acc)
            else
              ordinalAt(i) match
                case Some((ordinal, after)) =>
                  loop(after, Some(']'), if ordinal >= 1 then acc + ordinal else acc)
                case None => loop(skipStructured(i + 1, 1), Some(']'), acc)
          case c => loop(i + 1, Some(c), acc)

    loop(0, None, Set.empty)

  /** The prefix Excel stores in front of post-2007 functions. */
  val XlfnPrefix: String = "_xlfn."

  /** The extra prefix Excel stores in front of the worksheet-scoped dynamic-array functions. */
  val XlwsPrefix: String = "_xlws."

  /** The prefix Excel stores in front of every LET / LAMBDA parameter name and reference. */
  val XlpmPrefix: String = "_xlpm."

  /**
   * Functions Excel stores as `_xlfn._xlws.NAME` (the rest of [[FutureFunctions]] take `_xlfn.`).
   */
  val WorksheetScoped: Set[String] = Set("FILTER", "SORT")

  /**
   * Functions whose parameter names Excel stores as `_xlpm.NAME`: LET (a name at every even
   * argument position, each followed by its value, the last argument being the calculation) and
   * LAMBDA (every argument but the last, an optional one in brackets: `[y]`). A reference to a
   * declared name anywhere inside the call carries the prefix too.
   */
  val ParameterScoped: Set[String] = Set("LET", "LAMBDA")

  /**
   * Upper-case names of every function Excel stores with a `_xlfn.` prefix: Microsoft's published
   * future-function list (Excel 2010 through the 2024 dynamic-array and REGEX additions).
   */
  val FutureFunctions: Set[String] = Set(
    // Excel 2010
    "AGGREGATE",
    "BETA.DIST",
    "BETA.INV",
    "BINOM.DIST",
    "BINOM.INV",
    "CEILING.PRECISE",
    "CHISQ.DIST",
    "CHISQ.DIST.RT",
    "CHISQ.INV",
    "CHISQ.INV.RT",
    "CHISQ.TEST",
    "CONFIDENCE.NORM",
    "CONFIDENCE.T",
    "COVARIANCE.P",
    "COVARIANCE.S",
    "ERF.PRECISE",
    "ERFC.PRECISE",
    "EXPON.DIST",
    "F.DIST",
    "F.DIST.RT",
    "F.INV",
    "F.INV.RT",
    "F.TEST",
    "FLOOR.PRECISE",
    "GAMMA.DIST",
    "GAMMA.INV",
    "GAMMALN.PRECISE",
    "HYPGEOM.DIST",
    "ISO.CEILING",
    "LOGNORM.DIST",
    "LOGNORM.INV",
    "MODE.MULT",
    "MODE.SNGL",
    "NEGBINOM.DIST",
    "NETWORKDAYS.INTL",
    "NORM.DIST",
    "NORM.INV",
    "NORM.S.DIST",
    "NORM.S.INV",
    "PERCENTILE.EXC",
    "PERCENTILE.INC",
    "PERCENTRANK.EXC",
    "PERCENTRANK.INC",
    "POISSON.DIST",
    "QUARTILE.EXC",
    "QUARTILE.INC",
    "RANK.AVG",
    "RANK.EQ",
    "STDEV.P",
    "STDEV.S",
    "T.DIST",
    "T.DIST.2T",
    "T.DIST.RT",
    "T.INV",
    "T.INV.2T",
    "T.TEST",
    "VAR.P",
    "VAR.S",
    "WEIBULL.DIST",
    "WORKDAY.INTL",
    "Z.TEST",
    // Excel 2013
    "ACOT",
    "ACOTH",
    "ARABIC",
    "BASE",
    "BINOM.DIST.RANGE",
    "BITAND",
    "BITLSHIFT",
    "BITOR",
    "BITRSHIFT",
    "BITXOR",
    "CEILING.MATH",
    "COMBINA",
    "COT",
    "COTH",
    "CSC",
    "CSCH",
    "DAYS",
    "DECIMAL",
    "ENCODEURL",
    "FILTERXML",
    "FLOOR.MATH",
    "FORMULATEXT",
    "GAMMA",
    "GAUSS",
    "IFNA",
    "IMCOSH",
    "IMCOT",
    "IMCSC",
    "IMCSCH",
    "IMSEC",
    "IMSECH",
    "IMSINH",
    "IMTAN",
    "ISFORMULA",
    "ISOWEEKNUM",
    "MUNIT",
    "NUMBERVALUE",
    "PDURATION",
    "PERMUTATIONA",
    "PHI",
    "RRI",
    "SEC",
    "SECH",
    "SHEET",
    "SHEETS",
    "SKEW.P",
    "UNICHAR",
    "UNICODE",
    "WEBSERVICE",
    "XOR",
    // Excel 2016
    "CONCAT",
    "FORECAST.ETS",
    "FORECAST.ETS.CONFINT",
    "FORECAST.ETS.SEASONALITY",
    "FORECAST.ETS.STAT",
    "FORECAST.LINEAR",
    "IFS",
    "MAXIFS",
    "MINIFS",
    "SWITCH",
    "TEXTJOIN",
    // Excel 2019 / 365 (dynamic arrays, LET/LAMBDA, XLOOKUP)
    "ANCHORARRAY",
    "BYCOL",
    "BYROW",
    "FIELDVALUE",
    "FILTER",
    "ISOMITTED",
    "LAMBDA",
    "LET",
    "MAKEARRAY",
    "MAP",
    "RANDARRAY",
    "REDUCE",
    "SCAN",
    "SEQUENCE",
    "SINGLE",
    "SORT",
    "SORTBY",
    "STOCKHISTORY",
    "UNIQUE",
    "XLOOKUP",
    "XMATCH",
    // Excel 365 2022+ (text and array-shaping functions, IMAGE)
    "ARRAYTOTEXT",
    "CHOOSECOLS",
    "CHOOSEROWS",
    "DROP",
    "EXPAND",
    "HSTACK",
    "IMAGE",
    "TAKE",
    "TEXTAFTER",
    "TEXTBEFORE",
    "TEXTSPLIT",
    "TOCOL",
    "TOROW",
    "VALUETOTEXT",
    "VSTACK",
    "WRAPCOLS",
    "WRAPROWS",
    // Excel 365 2024+
    "DETECTLANGUAGE",
    "GROUPBY",
    "PERCENTOF",
    "PIVOTBY",
    "PY",
    "REGEXEXTRACT",
    "REGEXREPLACE",
    "REGEXTEST",
    "TRANSLATE",
    "TRIMRANGE"
  )

  /**
   * The storage form of a model formula: no leading '=' (GH-456), every future-function call
   * carrying Excel's `_xlfn.` (or `_xlfn._xlws.`) prefix, and every LET/LAMBDA parameter carrying
   * `_xlpm.`. Tokens already carrying their prefix are left alone, so the mapping is idempotent; a
   * call spelled with `_xlws.` alone (which Excel does not resolve) gains the `_xlfn.` in front of
   * it, and an openpyxl-style `_xlfn.LET(x,1,x+1)` gains the `_xlpm.` on its parameters.
   *
   * Byte-identical re-serialization holds for Excel-authored books. A third-party writer that
   * spells FILTER/SORT as plain `_xlfn.FILTER(` (no `_xlws.`) reads back bare and is re-written in
   * Excel's own `_xlfn._xlws.FILTER(` form.
   */
  def toStored(expr: String): String =
    val bare = expr.stripPrefix("=")
    // Fast path: without a '(' there is no call and no LET/LAMBDA scope, without an '@' no
    // implicit intersection (GH-604) and without a '#' no spill reference (GH-655) — nothing to
    // prefix
    if bare.indexOf('(') < 0 && bare.indexOf('@') < 0 && bare.indexOf('#') < 0 then bare
    else rewriteCalls(wrapOperators(bare, _ => ()))(storedCall, (token, _) => storedParam(token))

  /**
   * Workbook-level BrtName entries required by the BIFF12 representation of this formula. The same
   * quote-aware scanner that handles XML storage recognizes calls and lexical binders. Preserve
   * first use and spelling. Name identity itself is case-insensitive.
   */
  private[xl] def binarySymbols(
    expr: String,
    namedCall: String => Boolean = _ => false
  ): Vector[String] =
    if !expr.exists(c => c == '(' || c == '#' || c == '@') then Vector.empty
    else
      val symbols = scala.collection.mutable.LinkedHashMap.empty[String, String]
      def collect(token: String, allowed: Boolean): String =
        if allowed then symbols.getOrElseUpdate(token.toUpperCase(Locale.ROOT), token)
        token
      rewriteCalls(toStored(expr))(
        token =>
          collect(
            token,
            namedCall(token) || (startsWithIgnoreCase(token, XlfnPrefix) && isIn(
              FutureFunctions,
              bareFunctionName(token)
            ))
          ),
        (token, _) => collect(token, startsWithIgnoreCase(token, XlpmPrefix))
      )
      symbols.valuesIterator.toVector

  /**
   * GH-577: the upper-case bare names of the calls in a stored formula whose spelling [[toStored]]
   * would change — a [[FutureFunctions]] call without `_xlfn.` (or with `_xlws.` alone, which Excel
   * does not resolve), a LET / LAMBDA whose parameters lack `_xlpm.` (the openpyxl-style
   * `_xlfn.LET(x,1,x+1)`), the token `@` for an implicit intersection stored bare (GH-604) and the
   * token `#` for a spill reference stored bare (GH-655) — distinct, in order of first appearance.
   * This runs the SAME scanner as [[toStored]] with recording callbacks in place of the rewriting
   * ones, so `bareFutureCalls(text).isEmpty` holds exactly when `toStored(text)` returns `text`
   * (minus a leading '=') unchanged: a lint built on it cannot disagree with the writer. Excel and
   * LibreOffice show `#NAME?` for a bare future function on the first recalculation and report a
   * LET / LAMBDA without `_xlpm.` as unreadable content on open.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  def bareFutureCalls(text: String): Vector[String] =
    // Same fast path as toStored: without a '(', an '@' or a '#' there is nothing the writer
    // would change
    if text.indexOf('(') < 0 && text.indexOf('@') < 0 && text.indexOf('#') < 0 then Vector.empty
    else
      var found = Vector.empty[String]
      def record(name: String): Unit = if !found.contains(name) then found = found :+ name
      // GH-604/GH-654/GH-655: a bare `@x` (Excel stores `_xlfn.SINGLE(x)`) or `x#` (Excel stores
      // `_xlfn.ANCHORARRAY(x)`) in a file is recorded as the token the file holds, `@` or `#` —
      // the lint names what the user can find, not a call that is not there
      val wrapped = wrapOperators(text, record)
      rewriteCalls(wrapped)(
        token =>
          if storedCall(token) != token then
            record(bareFunctionName(token).toUpperCase(Locale.ROOT))
          token
        ,
        (token, isLet) =>
          if storedParam(token) != token then record(if isLet then "LET" else "LAMBDA")
          token
      )
      found

  /**
   * The model form of a stored formula: `_xlfn.` / `_xlfn._xlws.` stripped from calls to functions
   * in [[FutureFunctions]], `_xlpm.` stripped from LET/LAMBDA parameters. A prefix on any other
   * function, or a `_xlpm.` outside a recognized parameter position, is kept verbatim (the writer
   * would not restore it), so `fromStored` then `toStored` reproduces the file's text — with one
   * deliberate exception (GH-687): xl 0.23.0–0.23.1's `_xlfn.ANCHORARRAY(Sheet!)REF!` reads back as
   * Excel's `Sheet!#REF!`, so the next write restores the spelling Excel wrote (see
   * [[corruptSpillQualifiers]]).
   */
  def fromStored(text: String): String = fromStoredWith(text, _ => ())

  /**
   * GH-687: the sheet qualifiers of every `_xlfn.ANCHORARRAY(<qualifier>!)` in a stored formula —
   * `Support!` for `_xlfn.ANCHORARRAY(Support!)REF!` — in order of appearance. xl 0.23.0–0.23.1
   * wrote Excel's `Sheet!#REF!` (a deleted target) that way on every in-memory write; Excel never
   * does (`ANCHORARRAY` takes a reference, and a bare qualifier is none). [[fromStored]] heals each
   * one back to `<qualifier>#`, so this runs the SAME scan with a recording callback:
   * `corruptSpillQualifiers(text).nonEmpty` holds exactly when [[fromStored]] heals something, and
   * a lint or a writer gate built on it cannot disagree with the reader.
   */
  def corruptSpillQualifiers(text: String): Vector[String] =
    // the lint runs this per formula site: a text naming no ANCHORARRAY call skips the unwrap scan
    if !containsIgnoreCase(text, "ANCHORARRAY(") then Vector.empty
    else corruptSpillQualifiersScan(text)

  private def containsIgnoreCase(text: String, needle: String): Boolean =
    (0 to text.length - needle.length).exists(i =>
      text.regionMatches(true, i, needle, 0, needle.length)
    )

  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private def corruptSpillQualifiersScan(text: String): Vector[String] =
    var found = Vector.empty[String]
    fromStoredWith(text, q => found = found :+ q)
    found

  /**
   * True when the writer must spell `text` differently from the file: a post-2007 call still
   * missing its storage prefix ([[bareFutureCalls]], GH-593) or an xl 0.23.x
   * `_xlfn.ANCHORARRAY(Sheet!)` corruption the reader heals ([[corruptSpillQualifiers]], GH-687).
   * The CLEAN gates that keep preserved defined-name / CF / DV bytes compare MODELS, and both
   * spellings parse to the model of the correct text — this is the storage-form half of the gate.
   */
  def storageNeedsHealing(text: String): Boolean =
    bareFutureCalls(text).nonEmpty || corruptSpillQualifiers(text).nonEmpty

  /**
   * [[fromStored]] with a callback receiving the qualifier of every corrupted
   * `ANCHORARRAY(<qualifier>!)` healed on the way (GH-687).
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private def fromStoredWith(text: String, onHeal: String => Unit): String =
    // Fast path: every storage prefix starts with "_xl"; a formula without it is already bare
    if !containsStoragePrefix(text) then text
    else
      // GH-654: the unwrap pass runs only when the call scan met a SINGLE or an ANCHORARRAY — every
      // other prefixed formula (a 1M-row book of _xlfn.XLOOKUP cells on the SAX read path) pays
      // one scan, not two
      var sawOperatorCall = false
      val bare = rewriteCalls(text)(
        token =>
          if !sawOperatorCall then
            val name = bareFunctionName(token)
            if name.equalsIgnoreCase("SINGLE") || name.equalsIgnoreCase("ANCHORARRAY") then
              sawOperatorCall = true
          modelCall(token)
        ,
        (token, _) => modelParam(token)
      )
      if sawOperatorCall then unwrapOperators(bare, onHeal) else bare

  // ===== GH-604 / GH-655: the implicit-intersection and spill-reference operators =====
  //
  // Excel 365 stores `@x` (implicit intersection — the formula bar's spelling) as
  // `_xlfn.SINGLE(x)` and the spill reference `x#` as `_xlfn.ANCHORARRAY(x)`. The model keeps the
  // formula-bar form: [[toStored]] wraps every `@` operand in `_xlfn.SINGLE(...)` and every
  // `reference#` in `_xlfn.ANCHORARRAY(...)`; [[fromStored]] unwraps every one-argument
  // `SINGLE(...)` call back to `@` and every `ANCHORARRAY(reference)` back to `reference#`. The
  // operand of `#` is one reference token — a cell (`$`-anchored, sheet- or workbook-qualified) or
  // a name. The operand of `@` is one primary, exactly what the parser's `@` arm accepts: a reference
  // or name (optionally sheet-qualified, quoted or external), a function call, a structured
  // reference, a string / number / boolean / error literal, another `@`, or a parenthesized
  // expression, optionally after whitespace — so `@acq`, `@'M&A'!I12:I40`, `@INDEX(rng,,2)`,
  // `@"x"`, `@@A1:A3`, `@A1#` and `@(A1:A3*2)` all wrap, and the parens of the last are the call's
  // own: `_xlfn.SINGLE(A1:A3*2)`. Both directions rescan an `@` operand, so a nested `@` / `#` /
  // `SINGLE(` / `ANCHORARRAY(` inside it (`@INDEX(@A1:A3,1)`, `@A1#`) is rewritten too (GH-654).
  // An `@` or `#` inside a structured reference (`Table1[@Col]`, `Table1[#All]`), a string, an
  // error literal (`#REF!`), or an `@` with no operand after it is copied verbatim.

  /**
   * Wrap the two operator spellings Excel stores as calls: `@operand` as `_xlfn.SINGLE(operand)`
   * and `reference#` as `_xlfn.ANCHORARRAY(reference)`, calling `onWrap` with the operator token
   * (`"@"` / `"#"`) once per rewrite. An `@` operand is rescanned rather than copied, so a nested
   * `@` or `#` inside it wraps too; whitespace between `@` and its operand is dropped (`@ A1`
   * stores as `_xlfn.SINGLE(A1)`, the parser's own reading). A `#` applies to the reference token
   * just before it, copied verbatim inside the call.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def wrapOperators(text: String, onWrap: String => Unit): String =
    if text.indexOf('@') < 0 && text.indexOf('#') < 0 then text
    else
      val n = text.length
      val sb = new java.lang.StringBuilder(n + 16)
      var i = 0
      var bracketDepth = 0
      // indices at which a wrapping `)` is due — innermost operand first (nested ends never cross)
      var pendingClose: List[Int] = Nil
      def closeDue(): Unit =
        while pendingClose.headOption.contains(i) do
          sb.append(')')
          pendingClose = pendingClose.drop(1)
      while i < n do
        closeDue()
        val c = text.charAt(i)
        // a reference token followed by '#': `A1#`, `$A$1#`, `Sheet1!A1#`, `'My Sheet'!A1#`,
        // `[1]Book!A1#`, `name#`
        val spillEnd =
          if bracketDepth == 0 && atTokenStart(text, i) then spillOperandEnd(text, i) else -1
        if spillEnd > i && spillEnd < n && text.charAt(spillEnd) == '#' then
          onWrap("#")
          sb.append(XlfnPrefix).append("ANCHORARRAY(").append(text, i, spillEnd).append(')')
          i = spillEnd + 1
        else if bracketDepth == 0 && (c == '"' || c == '\'') then
          val end = closingQuote(text, i, c)
          sb.append(text, i, end)
          i = end
        else if bracketDepth > 0 && c == '\'' then
          val end = math.min(i + 2, n)
          sb.append(text, i, end)
          i = end
        else if c == '[' then
          bracketDepth += 1
          sb.append(c)
          i += 1
        else if c == ']' then
          if bracketDepth > 0 then bracketDepth -= 1
          sb.append(c)
          i += 1
        else if bracketDepth == 0 && c == '@' then
          val start = skipSpaces(text, i + 1)
          val end = intersectionOperandEnd(text, start)
          if end > start then
            onWrap("@")
            sb.append(XlfnPrefix).append("SINGLE(")
            if text.charAt(start) == '(' then
              // `@(expr)` — the parens become the call's own: skip the '(' and let the ')' at
              // end - 1 close the call as the scan reaches it
              i = start + 1
            else
              pendingClose = end :: pendingClose
              i = start
          else
            sb.append(c)
            i += 1
        else
          sb.append(c)
          i += 1
      // every wrap opened is closed here at the latest — balanced output is a property of this
      // loop, not of the operand scanner (closeDue() has already fired for i == n)
      while pendingClose.nonEmpty do
        sb.append(')')
        pendingClose = pendingClose.drop(1)
      sb.toString

  /**
   * True when `i` begins a reference / name token: an identifier start, `$`, a quoted sheet name or
   * an external-workbook bracket, not preceded by another token character (so the `A1` of
   * `Sheet1!A1` is not a start — that token began at `Sheet1`).
   */
  private def atTokenStart(text: String, i: Int): Boolean =
    val c = text.charAt(i)
    (isIdentStart(c) || c == '$' || c == '\'' || c == '[') &&
    (i == 0 || {
      val p = text.charAt(i - 1)
      !isIdentChar(p) && p != '!' && p != '\'' && p != ']'
    })

  /**
   * Index just past the reference / name token at `start`: an optional qualifier (`'quoted'!`,
   * `[n]`), then a body of identifier characters and `!` (`Sheet1!$A$1`, `Sales.Total`); `start`
   * when nothing reference-shaped is there. Unlike [[intersectionOperandEnd]] it admits no call, no
   * structured reference and no `:` — the operand of `#` is one cell or one name.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def spillOperandEnd(text: String, start: Int): Int =
    val n = text.length
    if start >= n then start
    else
      val c = text.charAt(start)
      val afterQualifier =
        if c == '\'' then
          val q = closingQuote(text, start, '\'')
          if q < n && text.charAt(q) == '!' then q + 1 else -1
        else if c == '[' then closingBracket(text, start)
        else start
      if afterQualifier < 0 then start
      else
        var i = afterQualifier
        while i < n && (isIdentChar(text.charAt(i)) || text.charAt(i) == '!') do i += 1
        // GH-687: a token ending in `!` is a bare sheet qualifier with no cell reference — the `#`
        // after it opens an error literal (`Sheet1!#REF!`, Excel's spelling of a deleted target),
        // never a spill of the qualifier
        if i == afterQualifier || text.charAt(i - 1) == '!' then start else i

  /**
   * GH-687: index just past a bare sheet qualifier at `start` — `Sheet1!`, `'My Sheet'!`,
   * `'It''s'!`, `[1]Sheet1!`, `[1]'My Sheet'!`, `'[1]My Sheet'!` — or `start` when the text there
   * is not one. Read side only: [[unwrapOperators]] heals xl 0.23.x's `ANCHORARRAY(<qualifier>)`
   * with it. The write side ([[spillOperandEnd]]) refuses a bare qualifier, so the heal can never
   * be undone.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def bareQualifierEnd(text: String, start: Int): Int =
    val n = text.length
    val afterBook =
      if start < n && text.charAt(start) == '[' then closingBracket(text, start) else start
    if afterBook < 0 || afterBook >= n then start
    else if text.charAt(afterBook) == '\'' then
      val q = closingQuote(text, afterBook, '\'')
      // a quoted name holds at least one character: `''!` is not a qualifier
      if q > afterBook + 2 && q < n && text.charAt(q - 1) == '\'' && text.charAt(q) == '!' then
        q + 1
      else start
    else
      var i = afterBook
      while i < n && isIdentChar(text.charAt(i)) do i += 1
      if i > afterBook && i < n && text.charAt(i) == '!' then i + 1 else start

  /**
   * Rewrite every one-argument `SINGLE(x)` call (any storage prefix already stripped) to `@x`, and
   * every `ANCHORARRAY(reference)` to `reference#`. A `SINGLE` argument is rescanned rather than
   * copied, so a nested `SINGLE(` / `ANCHORARRAY(` unwraps too; an `ANCHORARRAY` argument is one
   * reference token and is copied verbatim (a call with any other argument keeps its spelling).
   *
   * GH-687: an `ANCHORARRAY` whose argument is a bare sheet qualifier ([[bareQualifierEnd]]) —
   * never valid Excel, only ever written by xl 0.23.0–0.23.1 in place of `Sheet!#REF!` — unwraps to
   * `<qualifier>#` too, so the error literal that follows the call reads back whole
   * (`ANCHORARRAY(Support!)REF!` → `Support!#REF!`); `onHeal` receives the qualifier.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def unwrapOperators(text: String, onHeal: String => Unit): String =
    val n = text.length
    val sb = new java.lang.StringBuilder(n)
    var i = 0
    var bracketDepth = 0
    // indices of the `)` closing an unwrapped call whose operand needs no parens — dropped as the
    // scan reaches them (innermost first; two calls never close on the same character)
    var dropClose: List[Int] = Nil
    while i < n do
      val c = text.charAt(i)
      if dropClose.headOption.contains(i) then
        dropClose = dropClose.drop(1)
        i += 1
      else if bracketDepth == 0 && (c == '"' || c == '\'') then
        val end = closingQuote(text, i, c)
        sb.append(text, i, end)
        i = end
      else if bracketDepth > 0 && c == '\'' then
        val end = math.min(i + 2, n)
        sb.append(text, i, end)
        i = end
      else if c == '[' then
        bracketDepth += 1
        sb.append(c)
        i += 1
      else if c == ']' then
        if bracketDepth > 0 then bracketDepth -= 1
        sb.append(c)
        i += 1
      else if bracketDepth == 0 && isIdentStart(c) && (i == 0 || !isIdentChar(text.charAt(i - 1)))
        && text.regionMatches(true, i, "SINGLE(", 0, 7)
      then
        val open = i + 6
        val close = closingParen(text, open)
        val inner = if close < 0 then "" else text.substring(open + 1, close - 1)
        if close > 0 && singleArgument(inner) then
          val simple = inner.nonEmpty && intersectionOperandEnd(inner, 0) == inner.length &&
            inner.charAt(0) != '('
          sb.append('@')
          // the operand is rescanned from open + 1: a simple operand sheds the call's parens (the
          // `)` at close - 1 is dropped on arrival), any other keeps them as its grouping
          if simple then dropClose = (close - 1) :: dropClose else sb.append('(')
          i = open + 1
        else
          sb.append(text, i, open + 1)
          i = open + 1
      else if bracketDepth == 0 && isIdentStart(c) && (i == 0 || !isIdentChar(text.charAt(i - 1)))
        && text.regionMatches(true, i, "ANCHORARRAY(", 0, 12)
      then
        // GH-655: `ANCHORARRAY(reference)` → `reference#`; any other argument keeps the call
        val open = i + 11
        val close = closingParen(text, open)
        val inner = if close < 0 then "" else text.substring(open + 1, close - 1)
        if close > 0 && inner.nonEmpty && singleArgument(inner) &&
          spillOperandEnd(inner, 0) == inner.length
        then
          sb.append(inner).append('#')
          i = close
        else if close > 0 && inner.nonEmpty && bareQualifierEnd(inner, 0) == inner.length then
          // GH-687: xl 0.23.x's `ANCHORARRAY(Sheet!)` — heal to `Sheet!#`
          onHeal(inner)
          sb.append(inner).append('#')
          i = close
        else
          sb.append(text, i, open + 1)
          i = open + 1
      else
        sb.append(c)
        i += 1
    sb.toString

  /**
   * Index just past the operand of an `@` starting at `start`: a parenthesized expression, a string
   * or error literal, another `@` and its operand, or a reference / name / number (quoted-sheet,
   * unquoted-sheet or external-workbook qualified) optionally followed by a call's argument list or
   * a structured reference's brackets. `start` when nothing operand-shaped follows.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def intersectionOperandEnd(text: String, start: Int): Int =
    val n = text.length
    if start >= n then start
    else
      val c = text.charAt(start)
      def orStart(end: Int): Int = if end < 0 then start else end
      if c == '(' then orStart(closingParen(text, start))
      else if c == '"' then closingQuote(text, start, '"')
      else if c == '#' then
        val end = errorLiteralEnd(text, start)
        if end > start + 1 then end else start
      else if c == '@' then
        // GH-654: `@@A1:A3` — the outer operand ends where the inner one does
        val innerStart = skipSpaces(text, start + 1)
        val end = intersectionOperandEnd(text, innerStart)
        if end > innerStart then end else start
      else
        // qualifier: 'quoted sheet'! or [n]Sheet!
        val afterQualifier =
          if c == '\'' then
            val q = closingQuote(text, start, '\'')
            if q < n && text.charAt(q) == '!' then q + 1 else q
          else if c == '[' then closingBracket(text, start)
          else start
        if afterQualifier < 0 then start
        else
          // the reference / name body (Sheet1!A1:B2, $A$1, name.part, A:A)
          var i = afterQualifier
          while i < n && (isIdentChar(text.charAt(i)) || text.charAt(i) == '!' ||
              text.charAt(i) == ':')
          do i += 1
          if i == start then start
          // GH-687: `@Sheet1!#REF!` — a `#` straight after the qualifier's `!` opens an error
          // literal, which is the rest of the operand (not a spill suffix)
          else if i < n && text.charAt(i) == '#' && text.charAt(i - 1) == '!' then
            errorLiteralEnd(text, i)
          else if i < n && text.charAt(i) == '(' then orStart(closingParen(text, i))
          else if i < n && text.charAt(i) == '[' then orStart(closingBracket(text, i))
          // GH-655: `@A1#` — the spill suffix belongs to the operand
          else if i < n && text.charAt(i) == '#' then i + 1
          else i

  /** True when `inner` (a call's argument text) holds exactly one argument: no top-level comma. */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def singleArgument(inner: String): Boolean =
    val n = inner.length
    var i = 0
    var depth = 0
    var bracketDepth = 0
    var single = true
    while single && i < n do
      val c = inner.charAt(i)
      if bracketDepth == 0 && (c == '"' || c == '\'') then i = closingQuote(inner, i, c)
      else
        if c == '[' then bracketDepth += 1
        else if c == ']' then { if bracketDepth > 0 then bracketDepth -= 1 }
        else if bracketDepth == 0 && (c == '(' || c == '{') then depth += 1
        else if bracketDepth == 0 && (c == ')' || c == '}') then depth -= 1
        else if bracketDepth == 0 && depth == 0 && c == ',' then single = false
        i += 1
    single

  /**
   * Index just past the `)` matching the `(` at `open` (strings and quoted names skipped); -1 when
   * unbalanced.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def closingParen(text: String, open: Int): Int =
    val n = text.length
    var i = open + 1
    var depth = 1
    var bracketDepth = 0
    while depth > 0 && i < n do
      val c = text.charAt(i)
      if bracketDepth == 0 && (c == '"' || c == '\'') then i = closingQuote(text, i, c)
      else
        if c == '[' then bracketDepth += 1
        else if c == ']' then { if bracketDepth > 0 then bracketDepth -= 1 }
        else if bracketDepth == 0 && c == '(' then depth += 1
        else if bracketDepth == 0 && c == ')' then depth -= 1
        i += 1
    if depth == 0 then i else -1

  /**
   * Index just past the `]` matching the `[` at `open` (`'`-escaped specials skipped); -1 when
   * unbalanced.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def closingBracket(text: String, open: Int): Int =
    val n = text.length
    var i = open + 1
    var depth = 1
    while depth > 0 && i < n do
      val c = text.charAt(i)
      if c == '\'' then i += 2
      else
        if c == '[' then depth += 1
        else if c == ']' then depth -= 1
        i += 1
    if depth == 0 then math.min(i, n) else -1

  private def storedCall(token: String): String =
    if startsWithIgnoreCase(token, XlfnPrefix) then token
    else if startsWithIgnoreCase(token, XlwsPrefix) then s"$XlfnPrefix$token"
    else if isIn(WorksheetScoped, token) then s"$XlfnPrefix$XlwsPrefix$token"
    else if isIn(FutureFunctions, token) then s"$XlfnPrefix$token"
    else token

  private def storedParam(token: String): String =
    if startsWithIgnoreCase(token, XlpmPrefix) then token else s"$XlpmPrefix$token"

  private def modelCall(token: String): String =
    if !hasStoragePrefix(token) then token
    else
      val bare = bareFunctionName(token)
      if isIn(FutureFunctions, bare) then bare else token

  private def modelParam(token: String): String = bareParameterName(token)

  /**
   * Drop any `_xlfn.` and `_xlws.` prefixes from a function identifier (case-insensitive). The
   * parser applies this before the registry lookup so `_xlfn.XLOOKUP(` resolves to XLOOKUP. A name
   * without a prefix is returned as-is with no allocation — this sits on the parse hot path.
   */
  def bareFunctionName(name: String): String =
    @annotation.tailrec
    def loop(s: String): String =
      if startsWithIgnoreCase(s, XlfnPrefix) then loop(s.substring(XlfnPrefix.length))
      else if startsWithIgnoreCase(s, XlwsPrefix) then loop(s.substring(XlwsPrefix.length))
      else s
    if hasStoragePrefix(name) then loop(name) else name

  /**
   * Drop the `_xlpm.` prefix from a parameter name (case-insensitive); no allocation without it.
   */
  private def bareParameterName(name: String): String =
    if startsWithIgnoreCase(name, XlpmPrefix) then name.substring(XlpmPrefix.length) else name

  /** Case-insensitive prefix test without allocating (all prefixes are ASCII). */
  private def startsWithIgnoreCase(s: String, prefix: String): Boolean =
    s.regionMatches(true, 0, prefix, 0, prefix.length)

  private def hasStoragePrefix(s: String): Boolean =
    startsWithIgnoreCase(s, XlfnPrefix) || startsWithIgnoreCase(s, XlwsPrefix)

  /** True when `text` contains `_xl` in any letter case — the stem every storage prefix shares. */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def containsStoragePrefix(text: String): Boolean =
    var i = text.indexOf('_')
    var found = false
    while !found && i >= 0 && i + 2 < text.length do
      val x = text.charAt(i + 1)
      val l = text.charAt(i + 2)
      found = (x == 'x' || x == 'X') && (l == 'l' || l == 'L')
      if !found then i = text.indexOf('_', i + 1)
    found

  /**
   * Membership of a token spelled in the author's case. The common all-caps spelling hits (or
   * misses) without allocating; only a token that actually carries lower-case letters is
   * upper-cased (Locale.ROOT: a Turkish default locale must not turn `ifs` into `İFS`) for a second
   * look.
   */
  private def isIn(names: Set[String], token: String): Boolean =
    names.contains(token) ||
      (hasLowerCase(token) && names.contains(token.toUpperCase(Locale.ROOT)))

  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def hasLowerCase(s: String): Boolean =
    var i = 0
    var found = false
    while !found && i < s.length do
      found = s.charAt(i).isLower
      i += 1
    found

  /**
   * Identifier body: names, references (`$A$1` is one token, so `$A$1` never matches a name `A`).
   */
  private def isIdentChar(c: Char): Boolean =
    c.isLetterOrDigit || c == '_' || c == '.' || c == '$'

  private def isIdentStart(c: Char): Boolean =
    c.isLetter || c == '_'

  /**
   * One open LET / LAMBDA call: the paren depth of its argument list, the index of the argument
   * being scanned, and the (upper-cased) names it has declared so far.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var"))
  private final class ParameterScope(val depth: Int, val isLet: Boolean):
    var argIndex: Int = 0
    var names: Set[String] = Set.empty

  /**
   * Rebind references to tables on a copied sheet, preserving strings, selectors and LET bindings.
   */
  private[xl] def rebindTables(
    text: String,
    sheet: String,
    replacements: Map[String, String]
  ): String =
    if replacements.isEmpty then text
    else
      val quotedSheet = "'" + sheet.replace("'", "''") + "'"
      def qualifiedHere(bang: Int): Boolean = Vector(quotedSheet, sheet).exists { spelling =>
        val start = bang - spelling.length
        start >= 0 && text.regionMatches(true, start, spelling, 0, spelling.length) &&
        (start == 0 || (!isIdentChar(text(start - 1)) && text(start - 1) != ']' && text(
          start - 1
        ) != ':'))
      }
      rewriteCalls(text)(
        identity,
        (t, _) => t,
        Some { (start, end) =>
          val name = text.substring(start, end)
          if start > 0 && text(start - 1) == '!' && !qualifiedHere(start - 1) then name
          else replacements.getOrElse(name.toLowerCase(Locale.ROOT), name)
        }
      )

  /**
   * Copy `text`, applying `onCall` to every identifier token that is directly followed (modulo
   * whitespace) by `(` — i.e. every function call — and `onParam` to every LET/LAMBDA parameter (a
   * declaration at a parameter position, or a later reference to a declared name; the second
   * argument is true inside a LET, false inside a LAMBDA), outside string literals, quoted sheet
   * names, bracketed references, array constants and error literals. Inside brackets nothing is
   * interpreted except the `'` escape (`Table1['[Total]`), which keeps the bracket depth honest;
   * quote handling there would swallow the rest of the formula. Every other byte is copied in
   * place, so the result equals `text` exactly when both callbacks are identities on every token
   * they see — the property [[bareFutureCalls]] relies on.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def rewriteCalls(text: String)(
    onCall: String => String,
    onParam: (String, Boolean) => String,
    onName: Option[(Int, Int) => String] = None
  ): String =
    val n = text.length
    val sb = new java.lang.StringBuilder(n + 16)
    var i = 0
    var bracketDepth = 0
    var braceDepth = 0
    var parenDepth = 0
    var scopes: List[ParameterScope] = Nil
    // 1: a LET call token was just emitted, 2: a LAMBDA — its '(' opens a parameter scope
    var pendingScope = 0
    while i < n do
      val c = text.charAt(i)
      if bracketDepth == 0 && c == '"' then
        // String literal: copy through the closing quote, honoring "" escapes
        val end = closingQuote(text, i, '"')
        sb.append(text, i, end)
        i = end
      else if bracketDepth == 0 && c == '\'' then
        // Quoted sheet name: copy through the closing quote, honoring '' escapes
        val end = closingQuote(text, i, '\'')
        sb.append(text, i, end)
        i = end
      else if bracketDepth > 0 && c == '\'' then
        // Structured-reference escape: the quote and the special it escapes are one unit
        val end = math.min(i + 2, n)
        sb.append(text, i, end)
        i = end
      else if c == '[' then
        scopes match
          case head :: _ if bracketDepth == 0 && !head.isLet && head.depth == parenDepth =>
            // LAMBDA optional parameter `[y]`: a declaration like any other
            val end = optionalParameterEnd(text, i)
            if end > 0 then
              val token = text.substring(i + 1, end - 1).trim
              head.names += bareParameterName(token).toUpperCase(Locale.ROOT)
              sb.append('[').append(onParam(token, head.isLet)).append(']')
              i = end
            else
              bracketDepth += 1
              sb.append(c)
              i += 1
          case _ =>
            bracketDepth += 1
            sb.append(c)
            i += 1
      else if c == ']' then
        if bracketDepth > 0 then bracketDepth -= 1
        sb.append(c)
        i += 1
      else if bracketDepth == 0 && c == '{' then
        braceDepth += 1
        sb.append(c)
        i += 1
      else if bracketDepth == 0 && c == '}' then
        if braceDepth > 0 then braceDepth -= 1
        sb.append(c)
        i += 1
      else if bracketDepth == 0 && braceDepth == 0 && c == '(' then
        parenDepth += 1
        if pendingScope != 0 then
          scopes = new ParameterScope(parenDepth, pendingScope == 1) :: scopes
          pendingScope = 0
        sb.append(c)
        i += 1
      else if bracketDepth == 0 && braceDepth == 0 && c == ')' then
        scopes match
          case head :: tail if head.depth == parenDepth => scopes = tail
          case _ => ()
        if parenDepth > 0 then parenDepth -= 1
        sb.append(c)
        i += 1
      else if bracketDepth == 0 && braceDepth == 0 && c == ',' then
        scopes match
          case head :: _ if head.depth == parenDepth => head.argIndex += 1
          case _ => ()
        sb.append(c)
        i += 1
      else if bracketDepth == 0 && braceDepth == 0 && c == '#' then
        // Error literal (#N/A, #DIV/0!, #NAME?, ...): opaque, so a parameter named N is not
        // mistaken for the N in #N/A. A spill reference's trailing '#' consumes nothing.
        val end = errorLiteralEnd(text, i)
        sb.append(text, i, end)
        i = end
      else if bracketDepth == 0 && braceDepth == 0 && isIdentChar(c) then
        var end = i + 1
        while end < n && isIdentChar(text.charAt(end)) do end += 1
        var probe = end
        while probe < n && text.charAt(probe).isWhitespace do probe += 1
        val next = if probe < n then text.charAt(probe) else ' '
        def reference(): Unit =
          onName match
            case Some(replace) if isIdentStart(c) && next != '!' && next != '(' =>
              sb.append(replace(i, end)); ()
            case _ => sb.append(text, i, end); ()
        if isIdentStart(c) && next == '(' && (i == 0 || text.charAt(i - 1) != '!') then
          val token = text.substring(i, end)
          if isIn(ParameterScoped, bareFunctionName(token)) then
            pendingScope = if bareFunctionName(token).equalsIgnoreCase("LET") then 1 else 2
          sb.append(onCall(token))
        else if isIdentStart(c) && scopes.nonEmpty then
          val token = text.substring(i, end)
          val key = bareParameterName(token).toUpperCase(Locale.ROOT)
          // `A:A` beside a parameter named A is still a column reference
          val partOfRange = next == ':' || (i > 0 && text.charAt(i - 1) == ':')
          val declares = scopes match
            case head :: _ =>
              !partOfRange && head.depth == parenDepth && next == ',' &&
              (!head.isLet || head.argIndex % 2 == 0)
            case Nil => false
          scopes match
            case head :: _ if declares =>
              head.names += key
              sb.append(onParam(token, head.isLet))
            case _ =>
              // A reference resolves to the innermost scope declaring the name
              scopes.find(_.names.contains(key)) match
                case Some(scope) if !partOfRange => sb.append(onParam(token, scope.isLet))
                case _ => reference()
        else reference()
        i = end
      else
        sb.append(c)
        i += 1
    sb.toString

  /** Index of the first non-whitespace character at or after `start` (`n` when none). */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def skipSpaces(text: String, start: Int): Int =
    var i = start
    while i < text.length && text.charAt(i).isWhitespace do i += 1
    i

  /** Index just past the quote closing the literal that opens at `start` (or `n` if unclosed). */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def closingQuote(text: String, start: Int, quote: Char): Int =
    val n = text.length
    var i = start + 1
    var end = -1
    while end < 0 && i < n do
      if text.charAt(i) == quote then
        if i + 1 < n && text.charAt(i + 1) == quote then i += 2
        else end = i + 1
      else i += 1
    if end < 0 then n else end

  /**
   * For a `[` at `start` inside a LAMBDA argument list: the index just past the matching `]` when
   * the brackets enclose exactly one identifier (an optional parameter, `[y]`), else -1.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def optionalParameterEnd(text: String, start: Int): Int =
    val n = text.length
    var i = start + 1
    while i < n && text.charAt(i).isWhitespace do i += 1
    if i < n && isIdentStart(text.charAt(i)) then
      while i < n && isIdentChar(text.charAt(i)) do i += 1
      while i < n && text.charAt(i).isWhitespace do i += 1
      if i < n && text.charAt(i) == ']' then i + 1 else -1
    else -1

  /**
   * Index just past the error literal opening with the `#` at `start`: letters (and `_`), then an
   * optional `/` segment (`#DIV/0!`, `#N/A`), then an optional `!` or `?`. A `#` followed by
   * nothing letter-like (a spill reference `A1#`) yields `start + 1`.
   */
  @SuppressWarnings(Array("org.wartremover.warts.Var", "org.wartremover.warts.While"))
  private def errorLiteralEnd(text: String, start: Int): Int =
    val n = text.length
    var i = start + 1
    while i < n && (text.charAt(i).isLetter || text.charAt(i) == '_') do i += 1
    if i == start + 1 then i
    else
      if i < n && text.charAt(i) == '/' then
        i += 1
        while i < n && text.charAt(i).isLetterOrDigit do i += 1
      if i < n && (text.charAt(i) == '!' || text.charAt(i) == '?') then i += 1
      i
