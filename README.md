# MAJIKA: Automated Mail Merge to Word and PDF

A VBA program that runs a mail merge from an Excel data source and a Word template, and generates one Word document and one PDF file for each record.

## How it works

The program uses a Word template (`MODELY`) and an Excel data source (`LISITRA`). For every row of the data source it fills the template, then saves the result as a Word document, a PDF file, or both.

## Repository contents

| File | Description |
|---|---|
| `majika.cls` | VBA class module with the macros |
| `MODELY.doc` | Word template used for the mail merge |
| `LISITRA.xls` | Excel data source |
| `Logique.png` | Diagram of the program logic |
| `PRESENTATION.mp4` | Project presentation video |
| `Activer Mode DEVELOPPEUR.mp4` | How to enable the Developer tab |
| `Lancer LES MACROS.mp4` | How to run the macros |

## Prerequisites

- Microsoft Word and Microsoft Excel with macros enabled.
- The Word template `MODELY` and the Excel data source `LISITRA`.
- Two output folders next to the files, created automatically by the macros if they are missing:
  - `MAJIKA_WORD` for the generated Word files.
  - `MAJIKA_PDF` for the generated PDF files.

The data source must contain at least two columns, because the name of each generated file is built from the values of those fields.

## Macros

| Macro | Purpose |
|---|---|
| `Enregistrer_Word` | Generates a Word document for each record and saves it in `MAJIKA_WORD` |
| `Enregistrer_Pdf` | Generates a document for each record and saves it as PDF in `MAJIKA_PDF` |

## Usage

1. Place the template and the data source in the same folder as the code.
2. Run `Enregistrer_Word` or `Enregistrer_Pdf`, depending on the type of file you want to generate.

The program counts the records of the data source automatically and displays a message when processing is complete.

## Skills useful to adapt the program

- Word mail merge: data import and templates.
- Excel: clean, reliable data sources.
- VBA: macros, loops, variables, and the `Document` and `MailMergeDataSource` objects.
- File handling in VBA to save Word and PDF documents, including dynamic save paths.
- Error handling and debugging with `Debug.Print`.

## Author

Jean Narivelo

## License

Released under the MIT License. See [LICENSE](LICENSE).
