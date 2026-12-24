# StringBerth 1.0

[配布ZIPをダウンロード](./StringBerth-v1.0.zip)。GitHubの「Code → Download ZIP」ではなく、この配布ZIPを使ってください。


日本語（配布ZIP内: `README.ja.md`） · MIT · Local XLSX shared-string reference migration review

A spreadsheet package is rebuilt and the shared-string table is reordered. A worksheet cell still stores index 0, but index 0 used to mean North and now means South. The cell XML can remain completely unchanged while the actual literal string changes. Other cells may have been intentionally reindexed correctly, or may have changed their intended value.

StringBerth compares two explicit XLSX snapshots and caller-confirmed sheet correspondences. It identifies stale same-index references and proposes an index change only when exactly one admitted plain string in the revised table equals the original string. It writes a separate workbook changing **only the selected cell's decimal shared-string index bytes**. The shared-string table, unselected cells and other package members are not rewritten.

## Quick start

Python 3.10+ standard library only for the app. No dependency installation, account, network or fees. Extract the ZIP.

~~~sh
python string_berth.py audit examples/generated/before.xlsx examples/generated/after.xlsx examples/generated/plan.json
python string_berth.py prepare examples/generated/before.xlsx examples/generated/after.xlsx examples/generated/plan.json my-prepared.xlsx
~~~

The audit intentionally exits 3. The synthetic old Items sheet maps to revised Items Revised. In the included example:
- A1 index 0 used to resolve North, now South. The revised index 1 holds North. A2 and Control!A1 are separate same-index drift candidates, not implicitly approved.
- A3 unchanged. A4 old Archive no longer exists in the revised table. A5 old padded text still exists at index 5; the spaces are retained using xml:space="preserve".
- A6 index changed but text stayed the same (correctly reindexed). A7 index and text both changed (held rather than guessing). A8 has a rich-text shared item (outside the plain-text patch scope).
- Seven review rows, four candidates, three aligned/reindexed rows. The supplied explicit plan selects only Items Revised A1 and A5. The two other candidates and all other cells remain unmodified. The original and revised shared-string table bytes are not changed by the patch.

## Use with your own file

1. Save exact old and revised ordinary XLSX snapshots. Confirm which sheets correspond (not inferred from equal names, positions or relationship IDs). Create a plan JSON with empty pins:

~~~json
{
  "sheets": [
    {"before": "Items", "after": "Items Revised"},
    {"before": "Control", "after": "Control"}
  ],
  "pins": []
}
~~~

2. Run audit. It inventories mapped coordinates wherever either snapshot has a shared-string cell. Read the before/after stored index (zero-based), plain text if supported, type and possible matching revised indices. Old/new same coordinates do not establish real-world item identity; verify the particular row/cell intent.
3. Copy the plan_template from the audit. Retain the exact old/new XLSX SHA-256 and explicit sheet correspondence. Enter only confirmed stale cells with exact old text. Example:

~~~json
{
  "sheets": [{"before": "Items", "after": "Items Revised"}],
  "before_sha256": "copy original hash",
  "after_sha256": "copy revised hash",
  "pins": [{"sheet": "Items Revised", "cell": "A1", "old_text": "North"}]
}
~~~

4. Run prepare with both original XLSX paths, the reviewed plan, and a new output filename. A single held/incorrect/stale selection aborts everything. An empty selection is an exact copy of the revised workbook. Chosen byte spans are the actual decimal v contents of existing shared-string cells. The old text itself is not copied into the workbook: its unique existing plain-string target in the new shared table is reused. No new table entries, changes to count/uniqueCount, cell type or style, workbook recalc flags or formulas are written.
5. Open the **separate repaired workbook** in your intended spreadsheet application. Verify changed values, formulas, displayed formatting and dependent items; recalculate/rebuild any dependent caches as needed. The app does not recalculate formulas or regenerate chart/pivot/other derived caches. This is a scoped text reference edit, not a whole workbook integrity or delivery certification.

Exit 0 for audit means no held/review rows within mapped shared-reference scope; 3 means receipt requiring review. Prepare 0 means selected reference repairs verified (unselected issues may remain); 2 means input/plan/validation/I/O refusal. JSON stdout and diagnostic stderr. Redirect reports only to new paths, never to input workbooks. Original files are read only; new output is created exclusively (no overwrite).

## Receipt statuses

- aligned: same shared index and same admitted plain text.
- reindexed_same_text: changed index but same admitted plain text; no edit.
- candidate: same shared index in both, different admitted plain strings, exactly one matching revised plain index and verified lexical numeric span. Candidate does not mean actual user intent.
- hold_old_text_absent / hold_multiple_plain_targets: no match or ambiguous plain-text matches in revised table; no new entry added and no arbitrary match selected.
- hold_changed_index_and_text: revised index also changed; do not assume old text should be restored.
- hold_unsupported_entry: rich/phonetic/extensible or unsupported escaped/whitespace string representation on one side. Even unchanged unsupported entry produces review; no flattening or rich-text inference.
- hold_lexical_value_span: valid parsed index but its raw XML value is not an exact decimal byte span (e.g. escaped numeric character reference), so no rewrite.
- representation_or_presence_changed: shared cell became another type, appeared/disappeared or changed to/from an inline value. Not automatically corrected.

The receipt includes shared-string table count/uniqueCount declarations, entry count and observed workbook-wide shared references. Those are separate observations, not a full compliance check (inline strings and unused table entries can complicate count interpretation). A pin never changes the number of shared references or table entries. For revised cells, the reopened workbook's all modeled cell references are verified; the shared-string table and all untouched package-member contents match exactly. For each changed sheet, removing just the inserted index bytes and restoring the original indices reconstructs its original content byte-for-byte. ZIP headers/compression/container details may differ in a changed copy; no signature claim.

## Primary sources and concrete difference

- [Microsoft Open XML SDK: Working with the shared string table](https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/working-with-the-shared-string-table) explains workbook-level string storage, shared indices, plain strings and rich runs.
- [Microsoft Working with sheets](https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/working-with-sheets) explains zero-based SST cell v lookup by cell data type. [CellValue](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.cellvalue) distinguishes shared value and inline string representation. [SharedStringTable](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.sharedstringtable) documents count and uniqueCount.
- SheetBeacon in this portfolio audits internal sheet hyperlinks, ShareFence audits shared formulas, LiteralLedger handles literal SUMIF criteria, FilterWitness/PivotWitness use different workbook semantics. Local README inventory and Masanori-Spec shared-string search found no direct duplicate of same-index text drift with an existing-target-only cell index repair. Existing spreadsheet SDKs resolve shared strings; this tool adds before/after reference provenance and an explicit partial repair receipt. No claim of market novelty, patentability or tested demand.

## Conservative scope

Trusted ordinary unencrypted Transitional .xlsx ZIP ≤32 MiB, 2,000 regular ZIP members, 16 MiB per member and 96 MiB total expanded; no directory entries, unsafe/non-ASCII package paths, duplicate/casefold path collisions, prefix conflicts, encrypted/unsupported compression, external relationships, macro/signature/embedded/ActiveX/connection/pivot cache parts. UTF-8 XML without BOM, DTD/custom entities or AlternateContent. Conventional xl/workbook.xml, workbook relationships, xl/sharedStrings.xml and worksheet parts; expected content types and exact one-to-one sheets. 1–100 ordinary sheets, ≤50,000 worksheet cells and ≤50,000 shared items, valid unique A1 refs and canonical zero-based decimal indices. Shared cells must have a single v child, no formula child. Selected worksheet v bytes must match the exact parsed index. No XLS, XLSB, Strict OOXML, workbook without SST, alternate package routing or arbitrary formula verification.

Supported SST entries are plain si/t with no extra children/attributes beyond xml:space on text; UTF-8 parsed text, ≤32,767 characters, explicit preserve for boundary XML whitespace. Rich text, phonetics/extensions, ST_Xstring escape-like sequences, unsupported whitespace interpretation are held. This is not rich-text formatting or display equivalence; only exact plain text matching. Inline cells may be inventoried for representation changes but not converted. Shared table entries can be unused/duplicated in a revised package; duplicate plain candidates intentionally block reassignment, not an integrity certificate.

The app never considers whether the old text is actually correct business data or whether changing a particular string affects a downstream formula or chart. Derived formula cache/other dependent metadata untouched. Not a malware or file safety scanner; only analyze trusted copies. No write to original, no extraction/remote access or user account needed. Reports may include confidential spreadsheet strings; keep local. Other OS, Microsoft Excel UI, arbitrary workbook formats, actual organizational data and demand not verified.

## Verification

~~~sh
python tests/oracle.py
python tests/guards.py
python tests/fixtures.py rebuilt-examples
python tests/native_writer.py
# Optional installed Calc consumer test:
python tests/native_writer.py --calc
~~~

The app has no third-party dependency. The optional real spreadsheet tests use installed openpyxl/XlsxWriter/Calc; they do not install anything. With Python 3.12.16 and 3.13.5, each generated suite: 120 before/after pairs, 240 input books, 2,348 audited references, 847 candidates, 411 selected repairs, 1,330 unselected references checked, 19 exact no-op copies; 118 aligned, 19 reindexed, 154 changed-index/text, 32 missing old string, 26 duplicate plain candidates, 305 unsupported entries and 847 representation/presence changes. 52 guard/control cases. Actual openpyxl 3.1.5 reads 360 input/output books, checking 7,642 cell values against generated truth. A real XlsxWriter 3.3.5 probe produced four drift candidates; one selected repair and all 18 input/output cell values matched openpyxl. This result is in verification/native-writer.json. The optional Calc resave attempt was interrupted by a cloud transport reconnect before a result was available; Calc is explicitly unverified (verification/calc-attempt.json). Generated suites use the public main entry function in process, actual CLI example/guard subprocesses also exercised. All data synthetic.
