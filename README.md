# Excel VBA Merge Sheets

A VBA macro that automatically merges several worksheets of an Excel workbook into a single sheet named `Fusion`.

## Features

- Merges every sheet of the workbook into one sheet.
- Copies the header row only once.
- Skips empty sheets.
- Two versions: with or without a column identifying the source sheet.

## Repository contents

| File | Description |
|---|---|
| `fusion_feuilles.bas` | VBA module containing the macros |
| `LICENSE` | MIT License |

## Installation

1. Open Excel and press ALT + F11 to open the VBA editor.
2. Choose Insert > Module, or use File > Import File.
3. Import `fusion_feuilles.bas`.
4. Save the workbook in a macro-enabled format (.xlsm).

## Usage

Run one of the two macros (ALT + F8):

- `FusionnerFeuilles`: merges all sheets into `Fusion`.
- `FusionnerFeuillesAvecSource`: merges all sheets into `Fusion` and keeps track of the sheet each row comes from.

## License

Released under the MIT License. See [LICENSE](LICENSE).
