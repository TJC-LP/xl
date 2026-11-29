package com.tjclp.xl.cli.raster

import java.nio.charset.StandardCharsets
import java.nio.file.Path

import cats.effect.IO

/**
 * CairoSvg integration for converting SVG to raster formats.
 *
 * CairoSvg is a Python library that provides high-quality SVG rendering using Cairo. xl uses it
 * when the `cairosvg` command or Python module is already installed; the install hints name no pip
 * command, since `pip install` takes an unpinned registry release.
 *
 * This is the primary fallback for native image builds since it's pre-installed in Claude.ai.
 */
object CairoSvg extends Rasterizer:

  val name: String = "cairosvg"

  /**
   * Check if cairosvg is available.
   *
   * Tries the `cairosvg` command first, then falls back to `python3 -m cairosvg`.
   */
  def isAvailable: IO[Boolean] =
    isCommandAvailable.flatMap {
      case true => IO.pure(true)
      case false => isPythonModuleAvailable
    }

  /**
   * Check if `cairosvg` command is available.
   */
  private def isCommandAvailable: IO[Boolean] =
    PipedBackend.probe("cairosvg", List("--version"))

  /**
   * Check if cairosvg is available as a Python module.
   */
  private def isPythonModuleAvailable: IO[Boolean] =
    PipedBackend.probe("python3", List("-c", "import cairosvg; print('ok')"))

  /**
   * Determine how to invoke cairosvg.
   */
  private def findInvocation: IO[Option[(String, List[String])]] =
    isCommandAvailable.flatMap {
      case true => IO.pure(Some(("cairosvg", Nil)))
      case false =>
        isPythonModuleAvailable.map {
          case true => Some(("python3", List("-m", "cairosvg")))
          case false => None
        }
    }

  /**
   * Convert SVG to raster format using cairosvg.
   *
   * cairosvg supports PNG, PDF, PS, and SVG output. JPEG requires additional libraries.
   */
  def convertSvgToRaster(
    svg: String,
    outputPath: Path,
    format: RasterFormat,
    dpi: Int = 144
  ): IO[Unit] =
    // Check format support - cairosvg doesn't support WebP or JPEG
    format match
      case RasterFormat.WebP | RasterFormat.Jpeg(_) =>
        IO.raiseError(RasterError.FormatNotSupported(name, format))
      case _ =>
        val formatArg = format match
          case RasterFormat.Png => "png"
          case RasterFormat.Pdf => "pdf"
          case _ => "png" // unreachable: WebP/JPEG rejected above

        findInvocation.flatMap {
          case None =>
            IO.raiseError(
              RasterError.RasterizerNotFound(name, RasterInstall.hintFor(name))
            )

          case Some((cmd, prefix)) =>
            // Build command:
            // cairosvg - -o output.png -d 144 -f png
            // or: python3 -m cairosvg - -o output.png -d 144 -f png
            val args = prefix ++ List(
              "-", // Read from stdin
              "-o",
              outputPath.toAbsolutePath.toString,
              "-d",
              dpi.toString,
              "-f",
              formatArg
            )

            PipedBackend.run(name, cmd, args, svg.getBytes(StandardCharsets.UTF_8))
        }
