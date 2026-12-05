# SlideTrace

SlideTrace reads PowerPoint (PPTX) files and reports slides, objects and tables that carry the same
creation identifiers in more than one file. A shared identifier indicates that the content has a common
origin, even when the text or formatting was changed afterwards.

| Identifier | Scope | Location in the package |
|---|---|---|
| `p14:creationId` | slide | `ppt/slides/slideN.xml`, extension list of `p:cSld` |
| `a16:creationId` | object (shape, picture, table, group, connector, ink) | extension list of `p:cNvPr` |
| `a16:rowId`, `a16:colId` | table rows and columns | `a:tr` and `a:gridCol` |

## Install

    pip install -r requirements.txt

Python 3.9 or later. The analysis and the command line use the standard library only.
PySide6 is needed for the graphical interface.

## Standalone program

On Windows, run `build_exe.bat`. It creates `dist\SlideTrace.exe`, which runs without Python.
The workflow in `.github/workflows/build.yml` builds the Windows and macOS programs on GitHub
when a tag such as `v1.1.1` is pushed.

## Graphical interface

    python run_gui.py

Drop files or a folder on the window. The analysis starts on its own.

- **Overview**: counts, a graph of the files that share identifiers, and the list of file pairs.
- **Compare**: the slides of two files side by side. A line joins slides that share identifiers
  (green: identical slide part, orange: same slide with different content, purple: table rows and
  columns, blue: objects, grey: template identifier). Objects that also occur in the other file are
  highlighted. Click a slide to list its objects. **Save figure** writes the diagram as PNG (300 dpi)
  or SVG.
- **Shared identifiers**: every match, with filters.
- **File contents**: all identifiers of one file, its hash and properties.
- **Export report** writes the files listed under Output.

The slide drawings are schematics made from the position and size of each object. They are not
renderings of the slides.

## Command line

    python -m slidetrace deckA.pptx deckB.pptx -o results
    python -m slidetrace evidence_folder -o results

Folders are searched recursively. `--all-objects` also prints object matches inside slides that
already match.

## Output

| File | Content |
|---|---|
| `report.html` | one self-contained page: files with SHA-256, graph, slide correspondence diagrams, matches |
| `files.csv` | one row per file: SHA-256, application, timestamps, identifier counts, observations |
| `inventory.csv` | every slide and object with its identifiers |
| `matches.csv` | identifiers shared between two files |
| `duplicates.csv` | identifiers that occur more than once inside one file |
| `results.json` | all of the above in one file |
| `graph.svg` | files as nodes, shared identifiers as edges |

## How matches are decided

- **Slide**: equal `p14:creationId` in two files. The result states how many object identifiers the
  two slides share and whether the slide parts are byte-identical (SHA-256).
- **Object**: equal `a16:creationId` in two files. Matches inside slides that already match are
  hidden by default.
- **Table**: two tables share at least two row or column identifiers. Values below 1,000,000 are
  ignored because applications write small fixed defaults that are not random.

Matches are undirected. The tool does not state which file is the source.

A slide identifier that is fixed in a template supplied with the software is marked as a template
identifier. Such a match is listed, but it is not counted as a relation between the two files and no
edge is drawn for it in the graph. One such value is known: 109857222, the first slide of every blank
presentation created in PowerPoint for the web (`KNOWN_TEMPLATE_SLIDE_IDS` in `compare.py`).

Equal identifiers show a common origin. The common origin can be a template that both authors used,
so a match on a slide that comes from a template does not show that one file was copied from the other.

## Design notes

- Files are opened read-only and parsed in memory. Nothing is extracted to disk and no input is
  modified. The SHA-256 of each input is recorded.
- Slide order is taken from `ppt/presentation.xml`, not from part names.
- Objects inside groups are included. For `mc:AlternateContent` only the `mc:Choice` branch is read,
  so an ink object is counted once.
- A file that cannot be parsed is listed with its error. The remaining files are still analyzed.

## Samples and tests

`samples/` contains files written by PowerPoint for Windows, PowerPoint for Mac and PowerPoint for the
web, and synthetic files, see `samples/README.md`.

    pip install pytest
    python -m pytest tests

The tests build small PPTX packages in memory and need no sample files.

## Layout

    slidetrace/parser.py    read identifiers from one file
    slidetrace/compare.py   match identifiers across files
    slidetrace/visual.py    diagrams (SVG)
    slidetrace/report.py    CSV, JSON and HTML output
    slidetrace/gui.py       graphical interface
    slidetrace/__main__.py  command line
    tools/make_samples.py   builds the synthetic sample files (needs python-pptx)

## License

MIT, see `LICENSE`.
