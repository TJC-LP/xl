package com.tjclp.xl.ooxml

import munit.FunSuite

class ThreadedCommentsXmlSpec extends FunSuite:
  private val root =
    <ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">
      <threadedComment id="a" personId="p" ref="B3"><text>Hello</text>
        <mentions><mention mentionpersonId="q" mentionId="m" startIndex="0" length="1"/></mentions>
      </threadedComment>
      <threadedComment id="b" personId="q" parentId="a"><text>Reply</text></threadedComment>
      <extLst><vendor xmlns="urn:vendor">unchanged</vendor></extLst>
    </ThreadedComments>

  test(
    "mentions resolve through the workbook people, and a reply inherits its deleted parent's anchor"
  ) {
    assertEquals(ThreadedCommentsXml.validate("comments", root, Set("p", "q")), Right(()))
    assert(ThreadedCommentsXml.validate("comments", root, Set("p")).isLeft)
    val erased = ThreadedCommentsXml
      .move("comments", root, _ => Right(None))
      .fold(e => fail(e.message), identity)
    assertEquals((erased \ "threadedComment").size, 0)
    assertEquals((erased \ "extLst").toString, (root \ "extLst").toString)
  }

  test("an orphan or cycle fails without silently transferring ownership") {
    val invalid = root.copy(child =
      Seq(
        <threadedComment id="a" personId="p" parentId="b"/>,
        <threadedComment id="b" personId="q" parentId="a"/>
      ).map(_.copy(scope = root.scope))
    )
    assert(ThreadedCommentsXml.validate("comments", invalid, Set("p", "q")).isLeft)
    assert(ThreadedCommentsXml.move("comments", invalid, ref => Right(Some(ref))).isLeft)
  }
