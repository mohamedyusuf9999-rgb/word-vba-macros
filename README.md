# Word VBA Macros Toolkit

A collection of Microsoft Word VBA macros built to automate repetitive document review, tracked-changes handling, and multi-column table editing workflows.

## Included Macros (`src/`)

| Order & File | Macro (`Sub`) | Description |
| :--- | :--- | :--- |
| `01_ExtractTrackedChanges.bas` | `ExtractAllTrackedChanges` | Extracts all insertions and deletions (`[DELETED]`) across the document body, headers, footers, and footnotes into a new file (`TrackedChangesOutput.docx`). |
| `02_TrackedChangesToHighlight.bas` | `tracked_to_highlighted` | Accepts tracked revisions in place and marks the affected ranges with green highlight while preserving the original Track Changes state. |
| `03_HighlightNumberedSentences.bas` | `HighlightSentencesStartingWithNumberDotPattern` | Highlights sentences starting with single or multi-level numbering (e.g., `1. `, `5.3. `, `5.3.1. `) in yellow using Regex. |
| `04_DeleteSecondWordPerLine.bas` | `DeleteSecondWordInEveryLine` | Removes the second space-delimited token on each line across paragraphs. |
| `05_HighlightTableColumn3.bas` | `HighlightThirdColumnEnglishText` | Highlights the 3rd column across all tables in the active document in yellow (useful for bilingual/review tables). |
| `06_CopyTableColumn4To5.bas` | `CopyColumn4To5_SafelyWithFormatting` | Safely copies text and character/paragraph formatting from column 4 to column 5 across all tables without corrupting end-of-cell markers. |

## Installation & Usage

1. Open Microsoft Word and press **`Alt + F11`** to open the **VBA Editor**.
2. In the Project Explorer, right-click **`Normal`** (to make macros available globally) or your active document, then select **Import File...**.
3. Select the desired `.bas` file(s) from the `src/` folder.
4. Close the VBA Editor, press **`Alt + F8`** in Word, choose the macro name, and click **Run**.

## Notes & Safety

- **Test on a backup copy first:** Several macros modify document text, tables, or revision history directly in place.
- **Merged table cells:** `06_CopyTableColumn4To5.bas` assumes standard rows with at least 5 cells (`tbl.Columns.count >= 5`); heavily merged tables may skip or alter cells differently.
- **Macro security:** Only import `.bas` modules from sources you trust and review the code in the VBA Editor before running.
