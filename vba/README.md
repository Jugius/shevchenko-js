# shevchenko.js for Excel (VBA port)

**Version 1.1.0** — an independent, standalone VBA port of [shevchenko.js 4.0.3](https://github.com/tooleks/shevchenko-js) for inflecting Ukrainian personal names in Microsoft Excel. It is maintained in this fork; it is not an official upstream release.

- Six oblique/vocative cases, with nominative input.
- Automatic grammatical gender detection from a patronymic; explicit gender is supported.
- Scalar worksheet formulas and two-dimensional range results.
- 124 original rules, 1,152 classifier corrections, and 1,089 model coefficients embedded in VBA.
- No Node.js, .NET, external executables, COM components, regular-expression library, network requests or runtime data files.

## Installation (Excel 2024 for Windows)

### Install the ready-to-use add-in

1. Download [NameDeclension.xlam](https://github.com/Jugius/shevchenko-js/releases/download/vba-v1.1.0/NameDeclension.xlam) and [LICENSE-upstream.txt](https://github.com/Jugius/shevchenko-js/releases/download/vba-v1.1.0/LICENSE-upstream.txt) from the [v1.1.0 release](https://github.com/Jugius/shevchenko-js/releases/tag/vba-v1.1.0).
2. In Excel, open File → Options → Add-ins. Under Manage, select Excel Add-ins, then Go → Browse.
3. Select `NameDeclension.xlam` and make sure the add-in is enabled. Use the functions in a separate workbook.

### Build from VBA source

1. Open a new macro-enabled workbook (`.xlsm`), or a copy of an existing workbook.
2. Open the VBA editor (Alt+F11).
3. Import **all ten** `.bas` files from [modules/](modules/) (File → Import File / Ctrl+M).
4. Run Debug → Compile VBAProject and save the workbook.
5. To use the functions across workbooks, save a separate workbook as `NameDeclension.xlam` and enable it via File → Options → Add-ins → Excel Add-ins → Go → Browse.

Enable VBA only in accordance with your organization's macro security policy. No additional runtime installation is necessary.

## Usage

Input must be in the nominative case, in surname–given name–patronymic order.

| Formula | Case |
| --- | --- |
| `=ToGenitive(A2)` | Родовий |
| `=ToDative(A2)` | Давальний |
| `=ToAccusative(A2)` | Знахідний |
| `=ToInstrumental(A2)` | Орудний |
| `=ToLocative(A2)` | Місцевий |
| `=ToVocative(A2)` | Кличний |

Example: `Шевченко Тарас Іванович` → `Шевченка Тараса Івановича` with `ToAccusative`.

Universal function: `=DeclineName(A2;"Accusative")` or `=DeclineName(A2;"Знахідний")`.
Explicit gender: `=ToAccusative(A2;"M")` or `=ToAccusative(A2;"F")`.
For a range: `=ToAccusative(A2:A4001)` (enter outside an Excel Table, with a free spill range). Adjust the argument separator to your locale.

`ToNominative` is private: the library does **not** reverse-inflect names. The generic nominative case only normalizes a nominative input.

Blank cells return an empty string; existing cell errors propagate. Invalid inputs return `#VALUE!`; an unknown gender returns `#N/A`. Two-component names require an explicit gender. Latin-script names, initials, quoted names, and names containing additional whitespace-separated components are outside this version's supported input.

## Tests and validation

Import the seven BAS files from [test/](test/) in addition to the production modules; run `RunNameDeclensionTests` (Alt+F8).
The suite expects 8,626 checks, with zero errors, plus three preliminary Base64 checks. It includes a 4,000-row array test. Debug details are printed in the Immediate Window (Ctrl+G).

The V1.1 patch was successfully tested by the maintainer in Excel 2024: 8,626/8,626 checks, zero errors, 0.594 seconds for a 4,000-row VBA array call (not full Excel recalculation). Approximately 400 real names were also manually reviewed with no reported errors. No real personnel list is included here.

For this public package, two illustrative test names have been replaced with synthetic combinations, and the nominative wrapper made private. The embedded-table verification was rerun: 2,471/2,471 expected full-name results and 1,435/1,435 classifier results. The exact repackaged build has not been rerun in Excel. The published XLAM was statically checked against the v1.1.0 source; its worksheet is empty and its VBA project was preserved byte-for-byte during metadata cleanup. It has not been independently run in Excel after cleanup.

Test parity against the upstream library is not proof of universal linguistic accuracy. Review unusual names.

## Development

The runtime uses a generated deterministic finite automaton, ordinary numeric arrays for the classifier, and compressed generated data modules. The pinned upstream data and build scripts are in [tools/](tools/).

To verify the checked-in data using Python 3.12:

```bash
python tools/verify_embedded.py
```

To regenerate tables from the pinned data:

```bash
python tools/compile_rules.py
python tools/generate_data.py
python tools/verify_embedded.py
```

Node.js is required only to regenerate the upstream reference test outputs, not to use the VBA port. The generator is pinned to shevchenko 4.0.3 in tools/package.json.

## License and attribution

MIT. The upstream copyright and permission notice are preserved in [LICENSE-upstream.txt](LICENSE-upstream.txt). The original project is by Oleksandr Tolochko, Tetyana Tolochko and Anna Tolochko. The VBA port is a downstream adaptation, not an official release of the upstream project.
