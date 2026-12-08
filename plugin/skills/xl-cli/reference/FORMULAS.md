# Supported Formula Functions

`xl eval "=F(...)"` evaluates any function below (`xl -f book.xlsx -s Sheet eval` against a
workbook, no `-f` for constants); `xl evala` displays an array result. The table is
generated from the binary — `xl functions --json` prints the same rows with their arity, argument
slots and flags — so it never drifts from what the installed `xl` evaluates. The prose notes below
it are hand-written semantics worth knowing.

- `args`: accepted argument count; `n+` = at least n, no upper bound.
- `arguments`: each slot as the parser describes it (`optional …` may be omitted, `…...` repeats).
- `flags`: `date`/`time` — the result is a date or time and infers a number format;
  `dynamic deps` — the cells read are decided at evaluation time (`INDIRECT`, `OFFSET`), so such
  cells are always recalculated; `volatile` — the value can change between two recalculations
  with no input changing (`TODAY`, `NOW`, `RAND`, `RANDBETWEEN`; `xl audit` lists the cells);
  `special form` — parsed by the formula parser itself (`LET`).

<!-- generated:functions:begin -->
| function | args | arguments | flags |
| --- | --- | --- | --- |
| `ABS` | 1 | number | — |
| `ADDRESS` | 2–5 | number, number, optional number, optional boolean, optional text | — |
| `ANCHORARRAY` | 1 | array or range | dynamic deps |
| `AND` | 1+ | boolean... | — |
| `AREAS` | 1 | reference | — |
| `AVERAGE` | 1+ | number or range... | — |
| `AVERAGEIF` | 2–3 | range, value, optional range | — |
| `AVERAGEIFS` | 3+ | range, range, value... | — |
| `CEILING` | 2 | number, number | — |
| `CELL` | 1–2 | text, optional value | — |
| `CHOOSE` | 2+ | value... | — |
| `COLUMN` | 0–1 | optional value | — |
| `COLUMNS` | 1 | value | — |
| `CONCATENATE` | 1+ | text... | — |
| `COUNT` | 1+ | number or range... | — |
| `COUNTA` | 1+ | number or range... | — |
| `COUNTBLANK` | 1+ | number or range... | — |
| `COUNTIF` | 2 | range, value | — |
| `COUNTIFS` | 2+ | range, value... | — |
| `DATE` | 3 | integer, integer, integer | date |
| `DATEDIF` | 3 | date, date, text | — |
| `DATEVALUE` | 1 | text | — |
| `DAY` | 1 | date | — |
| `EDATE` | 2 | date, integer | date |
| `EOMONTH` | 2 | date, integer | date |
| `ERROR.TYPE` | 1 | cell | — |
| `EXP` | 1 | number | — |
| `FALSE` | 0 | — | — |
| `FILTER` | 2–3 | range, array or range, optional value | — |
| `FIND` | 2–3 | text, text, optional integer | — |
| `FLOOR` | 2 | number, number | — |
| `FV` | 3–5 | number, number, number, optional number, optional number | — |
| `HLOOKUP` | 3–4 | cell, range, integer, optional boolean | — |
| `HYPERLINK` | 1–2 | text, optional text | — |
| `IF` | 2–3 | boolean, value, optional value | — |
| `IFERROR` | 2 | cell, cell | — |
| `IFNA` | 2 | cell, cell | — |
| `IFS` | 2+ | value... | — |
| `INDEX` | 2–4 | reference, number, optional number, optional number | — |
| `INDIRECT` | 1–2 | text, optional boolean | dynamic deps |
| `INT` | 1 | number | — |
| `IRR` | 1–2 | range, optional number | — |
| `ISBLANK` | 1 | cell | — |
| `ISERR` | 1 | cell | — |
| `ISERROR` | 1 | cell | — |
| `ISNA` | 1 | cell | — |
| `ISNONTEXT` | 1 | cell | — |
| `ISNUMBER` | 1 | cell | — |
| `ISTEXT` | 1 | cell | — |
| `LARGE` | 2 | range, integer | — |
| `LEFT` | 2 | text, integer | — |
| `LEN` | 1 | text | — |
| `LN` | 1 | number | — |
| `LOG` | 1–2 | number, optional number | — |
| `LOOKUP` | 2–3 | cell, range, optional range | — |
| `LOWER` | 1 | text | — |
| `MATCH` | 2–3 | cell, range, optional number | — |
| `MAX` | 1+ | number or range... | — |
| `MAXIFS` | 3+ | range, range, value... | — |
| `MEDIAN` | 1+ | number or range... | — |
| `MID` | 3 | text, integer, integer | — |
| `MIN` | 1+ | number or range... | — |
| `MINIFS` | 3+ | range, range, value... | — |
| `MOD` | 2 | number, number | — |
| `MONTH` | 1 | date | — |
| `MROUND` | 2 | number, number | — |
| `N` | 1 | cell | — |
| `NA` | 0 | — | — |
| `NETWORKDAYS` | 2–3 | date, date, optional range | — |
| `NOT` | 1 | boolean | — |
| `NOW` | 0 | — | time, volatile |
| `NPER` | 3–5 | number, number, number, optional number, optional number | — |
| `NPV` | 2–255 | number, value, value... | — |
| `OFFSET` | 3–5 | value, integer, integer, optional integer, optional integer | dynamic deps |
| `OR` | 1+ | boolean... | — |
| `PERCENTILE` | 2 | range, number | — |
| `PI` | 0 | — | — |
| `PMT` | 3–5 | number, number, number, optional number, optional number | — |
| `POWER` | 2 | number, number | — |
| `PV` | 3–5 | number, number, number, optional number, optional number | — |
| `QUARTILE` | 2 | range, integer | — |
| `RAND` | 0 | — | volatile |
| `RANDBETWEEN` | 2 | number, number | volatile |
| `RANK` | 2–3 | number, range, optional integer | — |
| `RATE` | 3–6 | number, number, number, optional number, optional number, optional number | — |
| `RIGHT` | 2 | text, integer | — |
| `ROUND` | 2 | number, number | — |
| `ROUNDDOWN` | 2 | number, number | — |
| `ROUNDUP` | 2 | number, number | — |
| `ROW` | 0–1 | optional value | — |
| `ROWS` | 1 | value | — |
| `RRI` | 3 | number, number, number | — |
| `SEARCH` | 2–3 | text, text, optional integer | — |
| `SEQUENCE` | 1–4 | integer, optional integer, optional number, optional number | — |
| `SIGN` | 1 | number | — |
| `SINGLE` | 1 | array or range | — |
| `SLN` | 3 | number, number, number | — |
| `SMALL` | 2 | range, integer | — |
| `SORT` | 1–3 | range, optional integer, optional integer | — |
| `SQRT` | 1 | number | — |
| `STDEV` | 1+ | number or range... | — |
| `STDEVP` | 1+ | number or range... | — |
| `SUBSTITUTE` | 3–4 | text, text, text, optional integer | — |
| `SUM` | 1+ | number or range... | — |
| `SUMIF` | 2–3 | range, value, optional range | — |
| `SUMIFS` | 3+ | range, range, value... | — |
| `SUMPRODUCT` | 1+ | array or range... | — |
| `SWITCH` | 3+ | value... | — |
| `SYD` | 4 | number, number, number, number | — |
| `T` | 1 | cell | — |
| `TEXT` | 2 | value, text | — |
| `TODAY` | 0 | — | date, volatile |
| `TRANSPOSE` | 1 | range | — |
| `TRIM` | 1 | text | — |
| `TRUE` | 0 | — | — |
| `TRUNC` | 1–2 | number, optional number | — |
| `UNIQUE` | 1–3 | range, optional boolean, optional boolean | — |
| `UPPER` | 1 | text | — |
| `VALUE` | 1 | text | — |
| `VAR` | 1+ | number or range... | — |
| `VARP` | 1+ | number or range... | — |
| `VLOOKUP` | 3–4 | cell, range, integer, optional boolean | — |
| `WORKDAY` | 2–3 | date, integer, optional range | date |
| `XIRR` | 2–3 | range, range, optional number | — |
| `XLOOKUP` | 3–6 | cell, range, range, optional value, optional integer, optional integer | — |
| `XMATCH` | 2–4 | cell, range, optional integer, optional integer | — |
| `XNPV` | 3 | number, range, range | — |
| `YEAR` | 1 | date | — |
| `YEARFRAC` | 2–3 | date, date, optional integer | — |
| `LET` | 3+ | name, value, name, value..., calculation | special form |
<!-- generated:functions:end -->

## Notes on semantics

**Aggregates and criteria.** `SUM`, `COUNT`, `AVERAGE`, `MIN`, `MAX`, `MEDIAN`, `STDEV`, `VAR` and
their variants are variadic: `=SUM(1,2,3)`, `=SUM(A1:A5, B1:B5)`, `=SUM(A1, 5, B1:B3)`. Criteria for
`SUMIF`/`COUNTIF`/`AVERAGEIF`/`SUMIFS`/`COUNTIFS`/`AVERAGEIFS`/`MAXIFS`/`MINIFS` follow Excel:
`">100"`, `"<>0"`, `"Yes"`, and `*`/`?` wildcards (`"Widget*"`), which match text cells only.
`"<>0"` counts every cell but the number 0: blanks, text and errors too. `"=a*"` is the same
wildcard as `"a*"`; a bare `"="` counts truly empty cells. `~*`, `~?` and `~~` match a literal
`*`, `?` and `~`, but only in a criterion that contains a `*` or `?`; without one, `~` is an ordinary
character (`"a~~b"` matches only `a~~b`). So to match a text key exactly, use it as is when it has no
`*` or `?`, and otherwise escape every `~`, `*` and `?` (not `SUBSTITUTE(key,"~","~~")` alone).
`MAXIFS`/`MINIFS` return `0` when nothing matches. `SUMPRODUCT` accepts array expressions such as
`(A1:A5="Yes")*B1:B5`.

**Statistics.** `STDEV`/`VAR` are the sample forms (n−1); `STDEVP`/`VARP` the population forms
(n). With too few values (sample forms under two, population forms none) the result is `#DIV/0!`,
as in Excel; both use Welford's algorithm for numerical stability. `LARGE`/`SMALL` take a 1-based `k`; `RANK` orders descending
unless `order` is non-zero; `PERCENTILE` takes `p` in `[0, 1]` with inclusive interpolation;
`QUARTILE` takes `quart` 0–4 (0 = min, 2 = median, 4 = max).

**Logic.** `IFS` returns the first TRUE condition's value, else `#N/A`. `SWITCH` takes an optional
trailing default. `CHOOSE` is 1-based; an index out of range is `#VALUE!`. `IFNA` catches only
`#N/A`; `IFERROR` catches every error. `ISERR` is TRUE for every error except `#N/A`; `ISERROR`
includes it. `ISBLANK` is FALSE for a cell holding an empty string. `N` converts to a number
(TRUE → 1, text → 0) and `T` keeps only text (a number, boolean, date or blank → `""`; both
pass an error through), `NA()` yields `#N/A`. A `VLOOKUP`/`HLOOKUP`/`MATCH`/`XLOOKUP` miss is
`#N/A`: guard with `IFNA`; an unguarded miss is cached as `#N/A` and listed by `xl audit`.

**Text.** `TRIM` strips ASCII spaces and collapses internal runs. `MID`/`FIND`/`SEARCH` are 1-indexed;
`FIND` is case-sensitive, `SEARCH` is not and accepts wildcards. `SUBSTITUTE` replaces every
occurrence unless `instance` names one. `VALUE` parses currency, percent and accounting
parentheses (`=VALUE("$1,234.56")` → 1234.56). `TEXT` supports `0`, `#`, `,`, `%`, `$` and date
tokens (`=TEXT(A1, "#,##0.00")`).

**Dates.** `TODAY`/`NOW` are volatile (`xl audit` lists the cells that hold them). `DATEDIF` units:
`"Y"` years, `"M"` months, `"D"` days, `"MD"` days ignoring months and years, `"YM"` months ignoring
years, `"YD"` days ignoring years. `YEARFRAC` basis: 0 = US 30/360, 1 = actual/actual,
2 = actual/360, 3 = actual/365, 4 = European 30/360. `NETWORKDAYS`/`WORKDAY` exclude weekends and
the optional holiday range.

**Financial.** `PMT`, `FV`, `PV`, `RATE`, `NPER` use the standard time-value-of-money identities:
`rate` per period, `nper` periods, `pmt` per period (negative = outflow), `pv` present value
(negative = outflow), `fv` future value (default 0), `type` 0 = end of period (default), 1 =
beginning. `NPV` discounts `value1…` from period 1; `IRR`/`XIRR` accept an optional `guess`;
`XNPV`/`XIRR` pair values with dates.

**Lookup and reference.** `VLOOKUP`/`HLOOKUP` take an optional exact/approximate flag (`FALSE` =
exact); `MATCH` takes `match_type` 0 for exact. `XLOOKUP` takes lookup, lookup array and return
array and returns a reference — the matched row of a 2-D return array (the matched column for a
one-row lookup array): `=SUM(XLOOKUP(key, ids, B:M))` sums a year's row, `xl evala
"=XLOOKUP(2, A1:A3, B1:C3)"` shows `{20, 200}`, and a plain cell reads the row's cell in its own
column (Excel shows `=@XLOOKUP(…)`); a 2-D lookup array is `#VALUE!`, `if_not_found` is a value.
`OFFSET` returns a range and composes with aggregates (`=SUM(OFFSET(A1, 1, 0, 5, 1))`);
`INDIRECT` reads the cell its text names. Both are dynamic: the dependency graph cannot see their
targets, so cells holding them are always recalculated. **The range operator `:`** joins
reference-valued operands into their bounding range: `=SUM(A1:INDEX(A:A, COUNTA(A:A)))` (the
non-volatile dynamic range — not always recalculated), `=SUM(INDEX(r, 1):INDEX(r, 2))`,
`=SUM(B1:XLOOKUP(k, ids, B:B))`, `=SUM(Start:Finish)` with two names. Both ends must be on one
sheet (`#VALUE!` otherwise); no spaces around `:`. Like `OFFSET`, `INDIRECT` and `INDEX`, a
computed range is not accepted yet as a range-typed argument (the `SUMIF`/`COUNTIF`/`VLOOKUP`/
`MATCH`/`XLOOKUP` ranges): the parse error says so. `ADDRESS` `abs_num`: 1 = `$A$1`, 2 = `A$1`,
3 = `$A1`, 4 = `A1`. `ROW()`/`COLUMN()` without an argument refer to the cell being evaluated.
Over a multi-cell range they are arrays of row or column numbers in an array context (`evala`,
SUMPRODUCT, an array formula): `=SUMPRODUCT((MOD(ROW(r),2)=0)*r)` sums every other row,
`ROW(r)-ROW(first)+1` numbers positions. A plain cell keeps the first number (`=SUM(ROW(A1:A10))`
is 1, as in legacy Excel), so fold ROW's array with SUMPRODUCT. Inside SUMPRODUCT a whole column
is trimmed to the sheet's used rows, so `=SUMPRODUCT((A:A="x")*ROW(A:A))` lines up, but
`=SUMPRODUCT(ROW(A:A))` sums only the used rows' numbers where Excel sums 1 to 1,048,576: bound
the range (`ROW(A1:A1000)`) when every row must count.
`CELL("filename")` reports the path of the file the workbook was read from as `dir/[file]sheet`
(empty for a book never saved), `CELL("address", ref)`, `CELL("row", ref)` and `CELL("col", ref)`
the reference parts, `CELL("width", ref)` the column width in whole characters (0 when hidden),
`CELL("contents", ref)` the top-left cell's value and `CELL("type", ref)` `b` (blank), `l` (text)
or `v` (anything else); these two need a reference. `CELL("format", ref)` is Excel's code for the
cell's number format (`G` General/text/fraction, `F2` `0.00`, `,0` `#,##0`, `C2` currency, `P0`
`0%`, `S2` scientific, `D1`–`D9` dates and times, plus `-` for coloured negatives and `()` for
parenthesised positives); `CELL("color", ref)` and `CELL("parentheses", ref)` are those two flags
as 1 or 0. After a `style`-only edit their saved results are stale until `xl recalc` (#1001).
`prefix` and `protect` are `#VALUE!`.

**Arrays (dynamic arrays).** `TRANSPOSE`, `SEQUENCE`, `SORT`, `UNIQUE` and `FILTER` return a grid.
Use `xl evala "=..."` to display it (`--at <ref>` anchors the displayed result; `evala` writes
nothing); a 1×1 result collapses to a scalar. `SEQUENCE(rows, [cols], [start], [step])` defaults to one column starting at
1 with step 1; `SORT(array, [sort_index], [sort_order])` sorts rows by a 1-based column, 1 =
ascending (default), −1 = descending; `UNIQUE` keeps first-seen order; `FILTER(array, include,
[if_empty])` keeps the rows where `include` is truthy and returns `if_empty` (else `#N/A`) when
none match. Scalar functions lift over arrays as in Excel 365 — `=SUMPRODUCT(--(B2:B4>0),
ABS(C2:C4+D2:D4))`, `=SUMPRODUCT(--ISNUMBER(r))`, `=SUMPRODUCT(1/COUNTIF(r,r))` (the distinct
count of a bounded `r` without blanks) work.

**`putf` writes a plain (legacy) formula, and Excel evaluates it with implicit intersection.**
Excel 365 opens a plain `<f>` as a legacy formula, and xl computes its value the same way (the
exceptions are listed under "Plain cells are legacy formulas" in `docs/LIMITATIONS.md`). A
multi-cell range in a value position reads the cell in the formula's own row (a column) or column
(a row), and is `#VALUE!` where that row or column misses it. Value positions are operands, `&`,
scalar arguments, criteria, the IF condition and the CHOOSE index. So in row 3, `=C2:C4*2` is
`C3*2`, `=ABS(C2:C4)` is `ABS(C3)` and `COUNTIF(r,">"&r)` compares with r's row-3 cell. **Inside
SUM/MAX/AVERAGE/COUNT an expression is still a value**: `=SUM(A1:A10*B1:B10)` in row 5 is
`A5*B5`, and `#VALUE!` outside rows 1–10. References stay whole there — a range, a name, a LET
name bound to one, the reference IF/CHOOSE select and the one OFFSET/INDIRECT/INDEX/XLOOKUP/`:` return:
`SUM(A1:A10)`, `SUM(OFFSET(A1,0,0,10,1))`, `LET(r,A1:A10,SUM(r))`, and `SUM(IF(c,A1:A10,0))` when `c`
holds in the formula's row. **For array math in one cell, use SUMPRODUCT**:
`=SUMPRODUCT(A1:A10*B1:B10)`, `=SUMPRODUCT(--(r>0))`, `=SUMPRODUCT(ABS(r))`. Inside SUMPRODUCT
write a condition as a factor (`=SUMPRODUCT((r>2)*r)`, `=SUMPRODUCT(--(r>2))`), not as `IF` or
`IFERROR`: Excel evaluates IF and IFERROR inside a plain SUMPRODUCT as legacy and gets the row's
value, while xl gets the array's. **Or write the formula as an array formula: `putf --array`**
(batch `"array": true`) stores it as Excel 365 stores a typed formula — a dynamic array anchored
at the cell, with no implicit intersection: `putf --array C5 "=SUM(A1:A10*B1:B10)"` is the array
sum in any row, and `putf --array A1 "=SORT(B1:B3)"` spills A1:A3. One cell, one formula; a spill
into occupied cells is refused.
`eval` without a cell answers as the formula typed into a new Excel 365 cell would (its top-left
value); `evala` shows the whole array. `eval --at <ref>` answers as the plain cell at `<ref>` would,
without writing: `xl eval "=SUM(A1:A10*B1:B10)" --at D5` is `A5*B5`, as `putf D5` would show.

- A qualified `--at Data!D5` names the sheet; `--with` still applies.
- A formula that reads `<ref>` back is a circular reference (`FORMULA_ERROR`), whether directly,
  through precedents, as `Data!D5`, or through INDIRECT, OFFSET or a defined name.
- Known gaps: another sheet's cached formula that reads `<ref>`, and an XLOOKUP return cell that
  reaches it at run time, go unseen.

In an array context (`evala`, SUMPRODUCT, an array formula)
EDATE/EOMONTH/WORKDAY/NETWORKDAYS/YEARFRAC/MROUND answer `#VALUE!` for a multi-cell range reference;
pass `+A2:A10` to lift them. In a plain cell `+A2:A10` reads the formula's row like any operand. No
array constants (`{1,2,3}`).

**Randomness.** `RAND()` and `RANDBETWEEN(lo, hi)` are volatile; `xl recalc` and `--eval` draw fresh
values on every run.

**LET (special form).** `=LET(name1, value1, [name2, value2, ...], calculation)` binds names for
the calculation. Scope is lexical with `let*` semantics: binding N is visible to bindings N+1… and
to the body, exactly as in Excel. At least one name/value pair and a final calculation are
required; a trailing pair without a body is a parse error. Range-shaped bindings
(`A1:B10`, `Sheet2!A1:A10`) are substituted at their use sites, so `=LET(r, A1:A10, SUM(r))` works.
