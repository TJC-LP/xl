# Editing protection

A workbook can lock its structure, windows or revision history. A worksheet stores an independent set of editing restrictions. Each cell format can mark its cells locked and its formulas hidden. XL reads and writes these settings in XLSB and XLSX.

```scala
import com.tjclp.xl.{*, given}

val inputStyle = CellStyle.default.withProtection(CellProtection(locked = false))
val sheet = Sheet("Input").style("B2:B20", inputStyle)
  .withProtection(SheetProtection().allow(SheetAction.Sort))
val book = Workbook(sheet).withProtection(WorkbookProtection(lockStructure = true))

sheet.protection.map(_.allows(SheetAction.Sort))
sheet.cellProtectionAt(ref"B2")
```

`sheet.withoutProtection` and `book.withoutProtection` remove their respective settings. To keep a stored verifier and permissions for later use, set the sheet protection's `enabled` field to false.

`ProtectionPassword` can carry a legacy 16-bit verifier and an ISO verifier. For a newly written XLSB protection group, choose one form. The native format requires an empty legacy slot when an ISO verifier is present and permits up to 10,000,000 iterations. `LegacyProtectionHash.fromHex` accepts existing verifier values. `fromAsciiPassword` derives one for a known ASCII password, and `fromPasswordBytes` accepts an explicitly encoded legacy password. For ISO protection, `ProtectionHash.fromStored` takes the algorithm, hash bytes, salt bytes and iteration count. `ProtectionHash.derive` derives the verifier for a chosen password and salt. Reading a workbook leaves the stored verifier data intact without running hash iterations.

A preserving save keeps unedited workbook and sheet protection attributes, individual XF flags and verifier metadata. Workbook file encryption is handled by the encrypted I/O APIs.

## Read-only recommendation and write reservation

`book.withFileSharing(FileSharing(readOnlyRecommended = true))` asks Excel to recommend opening the file read-only. Set `userName` and `reservation` to store the write-reservation owner and verifier, and use `book.withoutFileSharing` to remove them. These settings are independent of workbook structure locks and file encryption.

XLSB write reservations accept owner names of up to 54 UTF-16 code units, and a strong verifier can have at most 10,000,000 iterations. When a strong verifier is present its companion legacy hash field must be zero.

## Scala compatibility

Code compiled against XL 0.28.1 can use its original constructors, factories, copies and product mirrors for `CellStyle`, `Sheet`, `WorkbookMetadata` and `SourceContext`. Existing copies retain protection and file-sharing metadata. When recompiling a positional case-class pattern, include wildcards for the added trailing fields or read the named properties directly. The library uses the Scala compiler's parameter-only forwarding annotations so client projects can compile with their usual settings. [Scala parameter unrolling](https://docs.scala-lang.org/scala3/reference/experimental/unrolled-defs.html)
