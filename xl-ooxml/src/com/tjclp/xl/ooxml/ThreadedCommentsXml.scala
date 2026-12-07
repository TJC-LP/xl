package com.tjclp.xl.ooxml

import java.util.Locale
import scala.collection.mutable
import scala.xml.{Elem, UnprefixedAttribute}
import cats.syntax.all.*
import com.tjclp.xl.addressing.ARef
import com.tjclp.xl.error.{XLError, XLResult}

/** The same XML people and conversation parts are used by XLSB, XLSX and XLSM. */
private[xl] object ThreadedCommentsXml:
  val peopleRel = "http://schemas.microsoft.com/office/2017/10/relationships/person"
  val threadRel = "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment"
  val ns = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"
  private def id(e: Elem, attr: String): String = (e \@ attr).toLowerCase(Locale.ROOT)
  private def children(e: Elem, name: String): Vector[Elem] = e.child.collect {
    case n: Elem if n.namespace == ns && n.label == name => n
  }.toVector

  private def descendants(notes: Vector[Elem], roots: Set[String]): Set[String] =
    val found = mutable.Set.from(roots)
    val replies = notes.groupMap(id(_, "parentId"))(id(_, "id"))
    val pending = mutable.ArrayDeque.from(roots)
    while pending.nonEmpty do
      replies.getOrElse(pending.removeHead(), Vector.empty).foreach { child =>
        if found.add(child) then pending.append(child)
      }
    found.toSet

  private def validThread(root: Elem, notes: Vector[Elem]): Boolean =
    val ids = notes.map(id(_, "id")).toSet
    val roots = notes.collect { case n if id(n, "parentId").isEmpty => id(n, "id") }.toSet
    root.namespace == ns && root.label == "ThreadedComments" && !ids("") &&
    ids.size == notes.size && descendants(notes, roots).size == notes.size

  def people(path: String, root: Elem): XLResult[Set[String]] =
    val values = children(root, "person").map(id(_, "id"))
    val unique = values.toSet
    Either.cond(
      root.namespace == ns && root.label == "personList" &&
        !unique("") && unique.size == values.size,
      unique,
      XLError.ParseError(path, "invalid threaded-comment person list")
    )

  def validate(path: String, root: Elem, people: Set[String]): XLResult[Unit] =
    val notes = children(root, "threadedComment")
    val valid = validThread(root, notes) && notes.forall { n =>
      people(id(n, "personId")) && children(n, "mentions")
        .flatMap(children(_, "mention"))
        .forall(m => people(id(m, "mentionpersonId")))
    }
    Either.cond(
      valid,
      (),
      XLError.ParseError(path, "unresolved threaded-comment author, mention, or parent")
    )

  /**
   * Shift explicit anchors and remove replies to deleted comments, preserving the other XML nodes.
   */
  def move(path: String, root: Elem, translate: ARef => XLResult[Option[ARef]]): XLResult[Elem] =
    val notes = children(root, "threadedComment")
    if !validThread(root, notes) then
      Left(XLError.ParseError(path, "invalid threaded-comment directory"))
    else
      notes
        .traverse { note =>
          val raw = note.attribute("ref").map(_.text)
          raw match
            case None => Right(note -> Some(note))
            case Some(value) =>
              ARef.parse(value).left.map(e => XLError.ParseError(path, e)).flatMap { old =>
                translate(old).map(ref =>
                  note -> ref.map { to =>
                    if to == old then note
                    else
                      note.copy(attributes =
                        UnprefixedAttribute("ref", to.toA1, note.attributes.remove("ref"))
                      )
                  }
                )
              }
        }
        .map { changes =>
          val removed = descendants(notes, changes.collect { case (n, None) => id(n, "id") }.toSet)
          val byId = changes.map((note, next) => id(note, "id") -> next).toMap
          if removed.isEmpty && changes.forall((old, next) => next.contains(old)) then root
          else
            root.copy(child = root.child.flatMap {
              case e: Elem if e.namespace == ns && e.label == "threadedComment" =>
                byId.get(id(e, "id")).flatten.filterNot(n => removed(id(n, "id"))).toList
              case n => List(n)
            })
        }
