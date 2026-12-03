package com.tjclp.xl

/**
 * Pure Scala 3 Excel (OOXML) Library.
 *
 * Import `com.tjclp.xl.api.*` for the full domain model (cells, sheets, workbooks, styles, etc.)
 * and `com.tjclp.xl.syntax.*` for helpers like `col`, `row`, `ref`, and `String` parsing extensions
 * (requires `xl-macros`). Macro-free builds can use `com.tjclp.xl.coreSyntax.*`.
 *
 * Example:
 * {{{
 * import com.tjclp.xl.api.*
 * import com.tjclp.xl.syntax.*
 *
 * val sheet = Sheet("Demo").map { s =>
 *   s.put(col(0) -> row(0), CellValue.Text("Hello"))
 * }
 * }}}
 */
object api:
  export com.tjclp.xl.charts.{
    Sparkline,
    SparklineGroup,
    SparklineColor,
    SparklineColorRole,
    SparklineInk,
    SparklineOption,
    SparklineType,
    SparklineLimit,
    SparklineEmptyCells
  }
  // Error types
  export error.{XLError, XLResult}

  // Cell types
  export cells.{ArrayMode, Cell, CellValue, CellError, Comment, FormulaKind}

  // Addressing types — non-opaque types use export forwarders as usual
  export addressing.{CellRange, RefType, Anchor}

  // Opaque addressing types use explicit alias + singleton-typed companion val pairs instead of
  // exports (0.11.0). Export-generated term forwarders give factory results path-dependent types
  // that defeat extension lookup at external call sites (`Column.from0(0).toLetter` fails), and
  // export forwarders for the extension methods themselves produce proxy types ($proxy.ARef)
  // that never unify. With explicit singleton vals, factory results are properly anchored and
  // the extensions resolve through each opaque type's companion implicit scope.
  type ARef = addressing.ARef
  val ARef: addressing.ARef.type = addressing.ARef
  type Column = addressing.Column
  val Column: addressing.Column.type = addressing.Column
  type Row = addressing.Row
  val Row: addressing.Row.type = addressing.Row
  type SheetName = addressing.SheetName
  val SheetName: addressing.SheetName.type = addressing.SheetName

  // Cell hyperlink target: opaque over String, same alias + singleton val treatment
  type Hyperlink = cells.Hyperlink
  val Hyperlink: cells.Hyperlink.type = cells.Hyperlink

  // Rich text types
  export richtext.{
    TextRun,
    RichText,
    PhoneticText,
    PhoneticRun,
    PhoneticStyle,
    PhoneticType,
    PhoneticAlignment
  }

  // A sheet's cell store (#891): a plain final class, exported as an explicit type + val pair so
  // `CellStore.of`/`CellStore.empty`/`CellStore.newBuilder` resolve outside the package.
  type CellStore = sheets.CellStore
  val CellStore: sheets.CellStore.type = sheets.CellStore

  // Sheet types
  export sheets.{
    Sheet,
    ColumnProperties,
    RowProperties,
    DataValidation,
    DvKind,
    DvOperator,
    DvErrorStyle,
    DvBoundedType,
    DvMessages,
    AutoFilterState,
    RangeHyperlink
  }

  // A sheet's range hyperlinks (#931): a plain final class with a private constructor, exported as
  // an explicit type + val pair (the CellStore treatment) so `RangeHyperlinks.empty`/`.from` resolve
  // outside the package.
  type RangeHyperlinks = sheets.RangeHyperlinks
  val RangeHyperlinks: sheets.RangeHyperlinks.type = sheets.RangeHyperlinks

  // Drawing types (GH-221) — case classes/enums, so plain export forwarders are safe.
  // NEVER export anything named `Anchor` here (taken by addressing above).
  export drawings.{AnchorPoint, Drawing, DrawingAnchor, EditAs, Extent, ImageData, ImageFormat}

  // Chart types (GH-222) — all plain enums/case classes, safe export forwarders.
  export charts.{
    BarDirection,
    BarGrouping,
    Chart,
    ChartType,
    DataRef,
    Legend,
    LegendPosition,
    Series,
    SeriesName
  }

  // Conditional formatting (GH-136) — plain enums/case classes, safe export forwarders. CfPaint /
  // CfBar / CfOverlay: the evaluated paint the renderers' overlay overloads draw (GH-497).
  export cf.{
    ConditionalFormat,
    CfRule,
    CfOperator,
    CfTextOp,
    Cfvo,
    CfPoint,
    CfPaint,
    CfBar,
    CfOverlay
  }

  // Patch types
  export patch.Patch

  // The edit algebra (ADR-017 §2.12, W2.1): Edit and its targets, hints, overlay, scope, schema
  // and the formula-support seam. Edit.FillDir / SortDir / SortMode stay nested in the companion
  // and are deliberately NOT exported here: xl-cli's FillDirection / SortDirection / SortMode must
  // stay unambiguous under `import com.tjclp.xl.{*, given}`. `ops.Scope` travels as `EditScope`:
  // a bare `Scope` on the wildcard surface collides with JMH's and ZIO's `Scope` in any file that
  // imports both (xl-benchmarks did).
  export ops.{
    Applied,
    Area,
    ClearWhat,
    ColSpan,
    Edit,
    EditField,
    EditSchema,
    EditSpec,
    FieldKind,
    FormatHint,
    FormulaSupport,
    Loc,
    OffGridRef,
    Planned,
    RowSpan,
    Scope as EditScope,
    StyleMode,
    StyleOverlay
  }

  // Workbook types. DefinedName is a plain case class + companion (PrintArea, PrintTitles,
  // sameName, the `matches` extension) — not opaque, so the term forwarder is safe (GH-462/GH-538).
  export workbooks.{Workbook, WorkbookMetadata, CalcPr, CalcMode, DefinedName}

  // Context types (for surgical modification)
  export context.{SourceContext, SourceFingerprint}

  // Optics types
  export optics.{Lens, Optional, Optics}

  // Formatted type + runtime parsers (incl. total smart detection: FormattedParsers.detect)
  export formatted.{Formatted, FormattedParsers}

  // Codec types
  export codec.{CellCodec, CellReader, CellWriter, CodecError}
  // Records as rows (GH-590); `@header` renames a field's header (GH-614)
  export codec.{FieldCodec, RowCodec, RowCodecError, RowsPlaced, header}

  // Style types - core (Dxf/DxfFont: differential formats for conditional formatting, GH-136)
  export styles.{CellStyle, StyleRegistry, Dxf, DxfFont}
  export protection.{
    CellProtection,
    FileSharing,
    LegacyProtectionHash,
    ProtectionHash,
    ProtectionPassword,
    SheetAction,
    SheetProtection,
    WorkbookProtection
  }

  // Style types - alignment
  export styles.alignment.{HAlign, VAlign, Align}

  // Style types - border
  export styles.border.{BorderStyle, BorderSide, Border, DiagonalBorder}

  // Style types - color
  export styles.color.{ThemeSlot, Color, ThemePalette}

  // Style types - fill
  export styles.fill.{PatternType, Fill}

  // Style types - font
  export styles.font.{Font, FontScript, Underline}

  // Style types - numfmt
  export styles.numfmt.NumFmt

  // Style types - patch
  export styles.patch.StylePatch

  // Style types - units: opaque, same explicit alias + singleton val treatment as addressing
  type Pt = styles.units.Pt
  val Pt: styles.units.Pt.type = styles.units.Pt
  type Px = styles.units.Px
  val Px: styles.units.Px.type = styles.units.Px
  type Emu = styles.units.Emu
  val Emu: styles.units.Emu.type = styles.units.Emu
  type StyleId = styles.units.StyleId
  val StyleId: styles.units.StyleId.type = styles.units.StyleId

  // Column.toLetter resolves through Column's companion implicit scope (see ARef note above)

  // Export renderers and render syntax
  export render.{HtmlRenderer, SvgRenderer}
  export render.syntax.*

  // ========== String Parsing Helpers ==========
  extension (s: String)
    /** Parse string as cell reference */
    def asCell: XLResult[ARef] =
      ARef.parse(s).left.map(err => XLError.InvalidCellRef(s, err))

    /** Parse string as range */
    def asRange: XLResult[CellRange] =
      CellRange.parse(s).left.map(err => XLError.InvalidRange(s, err))

    /** Parse string as sheet name */
    def asSheetName: XLResult[SheetName] =
      SheetName(s).left.map(err => XLError.InvalidSheetName(s, err))

export api.*
export syntax.given
