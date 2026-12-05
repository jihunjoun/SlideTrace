# Sample files

The author names in the document properties of the files in `powerpoint/`, `powerpoint_mac/` and
`powerpoint_web/` were replaced with "Author". No other part of these files was changed, so the
identifiers and the slide parts are as the applications wrote them.

## powerpoint/

Files written by Microsoft PowerPoint for Windows (Microsoft 365).

| File | How it was made |
|---|---|
| `deckA.pptx` | original, three slides |
| `deckA_saveas.pptx` | Save As of deckA |
| `deckA_edited.pptx` | deckA with edits |
| `deckA_dup.pptx` | deckA with slide 2 duplicated inside the same file (the duplicate receives new identifiers) |
| `deckB_pasted.pptx` | another deck with slide 2 of deckA pasted as slide 3 |
| `deckB_pasted_2.pptx` | as above, then text changed and a shape added |
| `11.pptx`, `22_2.pptx` | a single shape copied from one file to the other (the shape receives a new identifier, no match) |

## powerpoint_mac/

Files written by PowerPoint for Mac (version 16.114).

| File | How it was made |
|---|---|
| `macA.pptx` | original, three slides; slide 2 contains a shape and a table |
| `macB_slide.pptx` | another deck with slide 2 of macA pasted |
| `macB_edited.pptx` | as above, then the title changed and a shape added |
| `macA_dup.pptx` | macA with slide 2 duplicated inside the same file (new slide and object identifiers, row and column identifiers kept) |
| `macC_objects.pptx` | the shape and the table of macA pasted without their slide (new object identifiers, row and column identifiers kept) |

## powerpoint_web/

Blank presentations created in PowerPoint for the web from three entry points, and one created from
Windows Explorer for comparison.

| File | How it was made |
|---|---|
| `web_new.pptx` | new blank presentation from the Office website |
| `onedrive_new.pptx` | new blank presentation from OneDrive |
| `teams_new.pptx` | new blank presentation from Teams |
| `shell_new.pptx` | New > Microsoft PowerPoint Presentation in Windows Explorer, opened in the desktop program |

The first slide of the three web files carries the same `p14:creationId`, 109857222. The tool marks
matches on this value as template identifiers. The file made from Windows Explorer has a random value.

## synthetic/

Files built by `tools/make_samples.py` with python-pptx. The identifiers were written by the script to
reproduce the behaviour observed for PowerPoint. These files were not produced by PowerPoint and are
not experimental data. They are for trying and testing the tool.

| File | Expected result against `01_original.pptx` |
|---|---|
| `02_slides_pasted_and_edited.pptx` | slide 2 identical, slide 4 same slide with different content |
| `03_table_copied_alone.pptx` | table match through row and column identifiers |
| `04_shapes_copied_alone.pptx` | no match (objects copied alone receive new identifiers) |
| `05_identifiers_removed.pptx` | no match, file has no identifiers |
| `06_unrelated.pptx` | no match |
