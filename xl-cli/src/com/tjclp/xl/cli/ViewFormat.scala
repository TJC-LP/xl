package com.tjclp.xl.cli

/**
 * Output format for view command.
 */
enum ViewFormat derives CanEqual:
  case Markdown, Html, Svg, Json, Ndjson, Csv
  case Png, Jpeg, WebP, Pdf
