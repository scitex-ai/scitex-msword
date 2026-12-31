---
description: |
  [TOPIC] Python API
  [DETAILS] Public Python API of scitex-msword: reading and writing .docx with
  profiles, LaTeX export, diff, highlights, bold words, comments, Track
  Changes and tables, with signatures and return values.
tags: [scitex-msword-python-api]
---

# Python API

```python
import scitex_msword as sxm
```

There are two kinds of document. `load_docx` gives a **dict** (the writer
document). The functions for editing take a python-docx **`Document`** and
change it in place.

## Word to dict and back

| Call | Returns |
|------|---------|
| `load_docx(path, profile=None, extract_images=True)` | The dict |
| `save_docx(doc, path, profile=None, overwrite=True, template_path=None)` | The path. With `overwrite=False` an existing file raises `FileExistsError` |
| `convert_docx_to_tex(input_path, output_path, profile=None, *, image_dir=None, link_images=True, link_mode="by-number", normalize_headings=True, validate=True)` | The path of the `.tex`. Needs `scitex-tex`, otherwise `ImportError`. `link_mode` can be `"by-proximity"` |

The dict has the keys `blocks`, `metadata`, `images`, `references` and
`warnings`. A block has `index`, `type` (`heading`, `paragraph`, `caption`, ...),
`text`, `style` and `runs`; a heading also `level`, a caption also
`caption_type`, `number` and `caption_text`.

These take the dict and return it:

- `normalize_section_headings(doc)`: "intro" becomes "Introduction".
- `link_captions_to_images(doc)`: Figure 1 gets the first image, and so on.
- `link_captions_to_images_by_proximity(doc)`: by the order in the document.
- `validate_document(doc)`: fills `doc["warnings"]`.

## Profiles

- `list_profiles()`: the names, such as `generic`, `ieee`, `mdpi-ijerph`.
- `get_profile(name)`: a `BaseWordProfile`; an unknown name raises `KeyError`.
- `register_profile(profile)`: adds a `BaseWordProfile` of your own.
- `create_post_import_hook(*functions)`: joins functions on the dict into one,
  for the `post_import_hooks` of a profile.

```python
from dataclasses import replace

import scitex_msword as sxm

mine = replace(
    sxm.get_profile("generic"),
    name="my-journal",
    post_import_hooks=[
        sxm.create_post_import_hook(sxm.normalize_section_headings, sxm.validate_document)
    ],
)
sxm.register_profile(mine)
doc = sxm.load_docx("draft.docx", profile="my-journal")
```

`WordReader` and `WordWriter` are the classes behind `load_docx` and `save_docx`.

## Compare

- `diff_docx(a, b, *, include_run_diff=True)`: a list with one dict per
  paragraph: `op` (`equal`, `insert`, `delete`, `modify`), `index`, `text_a`,
  `text_b`, and `runs_changed` for `modify`. Takes paths or `Document`s.
- `summarize_diff(ops)`: the number of each `op`.

## Track Changes

| Call | Effect |
|------|--------|
| `enable_track_changes(document, enabled=True)` | Switches Word's Track Changes on or off |
| `is_track_changes_enabled(document)` | `True` or `False` |
| `wrap_as_tracked_insertion(paragraph, runs, author="agent", date=None)` | Marks runs (their indexes or the runs) as inserted |
| `wrap_as_tracked_deletion(paragraph, runs, author="agent", date=None)` | Marks runs as deleted |
| `extract_tracked_changes(document)` | A list of dicts: `type`, `paragraph_idx`, `author`, `date`, `id`, `text` |
| `accept_all_tracked_changes(document)`, `reject_all_tracked_changes(document)` | Like "Accept All" and "Reject All" in Word |
| `save_with_track_changes_on(document, path)` | Saves with the switch on; returns the document |

## Highlights, bold words, comments, tables

- `mark_additions(document, runs)`, `mark_modifications(document, runs)`:
  highlight runs, given as `(paragraph index, run index)`; both take `color=`.
- `extract_highlights(document)`: a dict, color to list of runs.
- `clear_highlights(document, colors=None)`: removes them.
- `preserve_bold_tokens(document, tokens, *, font_name=..., case_sensitive=True)`:
  makes each occurrence of the words bold. The default font is a Japanese
  Gothic, so give `font_name` for other texts.
- `extract_comments(path_or_document)`: the comments of Word as a list of dicts.
- `apply_comments_as_edits(document)`: carries out comments that begin with
  `REPLACE:`; returns `applied`, `skipped` and `details`.
- `insert_table_after_paragraph(document, paragraph_index, rows, ...)`: see
  [04_cli-reference.md](04_cli-reference.md).
- `save_document(document, path)`: saves a `Document`; returns the path.

`scitex_msword.hooks` holds a framework for checks of your own on documents; its
docstring describes it.
