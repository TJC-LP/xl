package com.tjclp.xl.ooxml

/**
 * OPC part names use ASCII case-insensitive equivalence (ECMA-376, Part 2 §7.2.3.5). The archive
 * keeps the original spelling; this key is used only for lookups and uniqueness.
 */
private[xl] object OpcPartName:
  /** Relationship target between two package entries, independent of the host filesystem. */
  def relative(owner: String, target: String): String =
    val directory = owner.split('/').toVector.dropRight(1)
    val parts = target.split('/').toVector
    val common = directory.iterator.zip(parts.iterator).takeWhile((a, b) => a == b).size
    (Vector.fill(directory.size - common)("..") ++ parts.drop(common)).mkString("/")

  def key(path: String): String =
    path.map(c => if c >= 'A' && c <= 'Z' then (c + ('a' - 'A')).toChar else c)
