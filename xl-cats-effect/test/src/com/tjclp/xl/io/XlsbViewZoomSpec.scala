package com.tjclp.xl.io

import java.nio.file.{Files, Path, StandardCopyOption}
import java.util.zip.ZipFile
import scala.util.Using
import cats.effect.{IO, Resource}
import cats.syntax.all.*
import munit.CatsEffectSuite
import com.tjclp.xl.error.XLResult
import com.tjclp.xl.ooxml.xlsb.{Biff12, XlsbViewScales}
import com.tjclp.xl.sheets.{Sheet, SheetView}
import com.tjclp.xl.addressing.SheetName
import com.tjclp.xl.workbooks.Workbook

class XlsbViewZoomSpec extends CatsEffectSuite:
  private val api = ExcelIO.instance[IO]
  private def temp(ext: String) = Resource.make(
    IO.blocking(Files.createTempFile("xl-view-zoom-", ext))
  )(p => IO.blocking(Files.deleteIfExists(p)).void)
  private def fixture(name: String) = temp(".xlsb").evalTap(p =>
    IO.blocking(
      Using.resource(getClass.getResourceAsStream("/xlsb-view-zoom/" + name))(in =>
        Files.copy(in, p, StandardCopyOption.REPLACE_EXISTING)
      )
    ).void
  )
  private def ok[A](res: XLResult[A]): A = res.fold(e => fail(e.message), identity)
  private def scales(path: Path): XlsbViewScales =
    val name = "xl/worksheets/sheet1.bin"
    val bytes = Using.resource(new ZipFile(path.toFile))(z =>
      Using.resource(z.getInputStream(z.getEntry(name)))(_.readAllBytes())
    )
    ok(
      Biff12.foldFrames(name, bytes, Vector.empty[XlsbViewScales])((v, r) =>
        if r.kind == 137 then XlsbViewScales.read(r).map(v :+ _) else Right(v)
      )
    ).head

  for name <- Vector("apachepoi_ReferencePtg.xls.xlsb", "apachepoi_3dFormulas.xls.xlsb") do
    test(
      s"$name imports its visible view, preserves the legacy zoom cache, and reports it on conversion"
    ) {
      (fixture(name), temp(".xlsb"), temp(".xlsb"), temp(".xlsx")).tupled.use {
        (src, copy, edited, xml) =>
          for
            w <- api.read(src)
            _ = assertEquals(w.sheets.length, 3)
            _ = assert(
              w.sheets.forall(s =>
                s.viewSettings.exists(v =>
                  v.zoomScale.contains(100) && v.zoomScaleSheetLayoutView.isEmpty
                )
              )
            )
            same <- api.writeR(w, copy); _ = ok(same);
            _ = assertEquals(Files.mismatch(src, copy), -1L)
            first = w.sheets(0); v = first.viewSettings.getOrElse(fail("view"))
            changed <- api.writeR(
              w.put(
                first.copy(viewSettings =
                  Some(v.copy(zoomScale = Some(130), zoomScalePageLayoutView = Some(75)))
                )
              ),
              edited
            )
            _ = ok(changed); _ = assertEquals(scales(edited), XlsbViewScales(130, 0, 1, 75))
            result <- WorkbookConversion.convert[IO](src, xml, WorkbookConversion.Policy.AllowLoss)
          yield assert(
            ok(result).losses.exists(_.feature.contains("cached Page Break Preview zoom 1%"))
          )
      }
    }

  test("both file formats round-trip all three valid per-mode scale memories") {
    val view = SheetView(
      zoomScale = Some(125),
      view = Some("pageLayout"),
      zoomScaleNormal = Some(110),
      zoomScaleSheetLayoutView = Some(80),
      zoomScalePageLayoutView = Some(150)
    )
    val book = Workbook(Sheet(SheetName.unsafe("Zoom")).copy(viewSettings = Some(view)))
    (temp(".xlsx"), temp(".xlsb"), temp(".xlsx")).tupled.use { (xml, bin, back) =>
      for
        written <- api.writeR(book, xml); _ = ok(written)
        forward <- WorkbookConversion.convert[IO](xml, bin); _ = ok(forward);
        _ = assertEquals(scales(bin), XlsbViewScales(125, 110, 80, 150))
        reverse <- WorkbookConversion.convert[IO](bin, back); _ = ok(reverse)
        w <- api.read(back)
      yield
        val v = w.sheets(0).viewSettings.getOrElse(fail("view"))
        assertEquals(v.zoomScalePageLayoutView, Some(150))
        assertEquals(v.zoomScaleSheetLayoutView, Some(80))
    }
  }

  test("the published seven-field SheetView entry points retain the page-layout zoom on copy") {
    val source = SheetView(zoomScale = Some(125), zoomScalePageLayoutView = Some(65))
    val cls = classOf[SheetView]
    val ctor = cls.getConstructors
      .find(_.getParameterCount == 7)
      .getOrElse(fail("missing published SheetView constructor"))
    val args = source.productIterator.take(7).map(_.asInstanceOf[AnyRef]).toArray
    val init = source.copy(zoomScalePageLayoutView = None)
    assertEquals(ctor.newInstance(args*), init: AnyRef)
    assertEquals(
      SheetView.getClass.getMethod("apply", ctor.getParameterTypes*).invoke(SheetView, args*),
      init: AnyRef
    )
    assertEquals(
      cls.getMethod("copy", ctor.getParameterTypes*).invoke(source, args*),
      source: AnyRef
    )
    assertEquals(
      summon[scala.deriving.Mirror.ProductOf[SheetView]].fromProduct(Tuple.fromArray(args)),
      init
    )
  }
