package com.tjclp.xl.ooxml.worksheet

import scala.xml.{Elem, NamespaceBinding, TopScope}
import com.tjclp.xl.ooxml.XmlUtil
import com.tjclp.xl.sheets.*
import com.tjclp.xl.styles.Dxf

/** Worksheet filter-column AlternateContent from MS-XLSX §2.2.4.6 / ISO 29500-3. */
private[worksheet] object AutoFilterAlternates:
  private val mc = "http://schemas.openxmlformats.org/markup-compatibility/2006"
  private val x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
  private val main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
  import AutoFilterCodec.children
  private def in(e: Elem, ns: String): Boolean =
    Option(e.namespace).contains(ns) || ns == main && Option(e.prefix).isEmpty && Option(
      e.namespace
    ).isEmpty
  private def allowed(e: Elem, keys: String*) = (e.attributes.asAttrMap.keySet -- keys).isEmpty
  private def basicCustom(e: Elem, ns: String) =
    e.label == "customFilters" && in(e, ns) && allowed(e, "and") &&
      children(e).nonEmpty && children(e).size <= 2 && children(e).forall(v =>
        v.label == "customFilter" && in(v, ns) && allowed(v, "val", "operator") && children(
          v
        ).isEmpty
      )
  private def primary(e: Elem): Boolean =
    basicCustom(e, x14) ||
      e.label == "iconFilter" && e.namespace == x14 && allowed(e, "iconId", "iconSet") && children(
        e
      ).isEmpty ||
      e.label == "filters" && in(e, main) && allowed(
        e,
        "blank",
        "calendarType"
      ) && children(e).forall(v =>
        v.label == "filter" && v.namespace == x14 && allowed(v, "val") && children(v).isEmpty
      )

  def parse(container: Elem, dxfs: Vector[Option[Dxf]]): Option[FilterCriteria.Alternate] =
    def criterion(e: Elem) =
      AutoFilterCodec.column(XmlUtil.elem("filterColumn", "colId" -> "0")(e), dxfs).map(_.criterion)
    children(container) match
      case Vector(choice, fallback)
          if container.namespace == mc && container.label == "AlternateContent" && allowed(
            container
          ) &&
            choice.namespace == mc && choice.label == "Choice" && allowed(choice, "Requires") &&
            choice
              .attribute("Requires")
              .exists(p =>
                p.text.nonEmpty && !p.text.exists(_.isWhitespace) && choice
                  .getNamespace(p.text) == x14
              ) &&
            fallback.namespace == mc && fallback.label == "Fallback" && allowed(fallback) =>
        for
          current <- children(choice) match
            case Vector(e) if primary(e) => criterion(e)
            case _ => None
          old <- children(fallback) match
            case Vector() => Some(None)
            case Vector(e) if basicCustom(e, main) =>
              criterion(e).collect {
                case f: FilterCriteria.Custom if !FilterCriteria.requiresOffice2010(f) => Some(f)
              }
            case _ => None
        yield FilterCriteria.Alternate(current, old)
      case _ => None

  def element(a: FilterCriteria.Alternate): Elem =
    val scope = NamespaceBinding(
      "mc",
      mc,
      NamespaceBinding(
        "x14",
        x14,
        (<filterColumn xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>).scope
      )
    )
    def withScope(e: Elem, modern: Boolean): Elem = e.copy(
      scope = scope,
      prefix =
        if modern && Set("filter", "customFilters", "customFilter", "iconFilter")(e.label) then
          "x14"
        else e.prefix,
      child = e.child.map { case c: Elem => withScope(c, modern); case n => n }
    )
    def nodes(k: FilterCriteria, modern: Boolean) =
      children(AutoFilterCodec.encode(FilterColumn(0, k), modern)).map(withScope(_, modern))
    val current = XmlUtil
      .elem("Choice", "Requires" -> "x14")(nodes(a.primary, true)*)
      .copy(prefix = "mc", scope = scope)
    val fallback = XmlUtil
      .elem("Fallback")(a.fallback.toList.flatMap(k => nodes(k, false))*)
      .copy(prefix = "mc", scope = scope)
    XmlUtil.elem("AlternateContent")(current, fallback).copy(prefix = "mc", scope = scope)
