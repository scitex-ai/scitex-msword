---
description: |
  [TOPIC] Quick Start
  [DETAILS] Read a .docx into a dict and write it in a journal style, compare
  two versions, and edit with Track Changes so that Word can accept or reject.
tags: [scitex-msword-quick-start]
---

# Quick Start

## Read, check, write in another style

```python
import scitex_msword as sxm

doc = sxm.load_docx("draft.docx")                    # a dict; profile "generic"
for block in doc["blocks"]:
    print(block["type"], block["text"])              # heading, paragraph, caption, ...

doc = sxm.validate_document(doc)
print(doc["warnings"])                               # such as "Missing section: Methods"

sxm.save_docx(doc, "submission.docx", profile="mdpi-ijerph")
```

`sxm.list_profiles()` names the styles.

## Compare two versions

```python
import scitex_msword as sxm

ops = sxm.diff_docx("draft.docx", "revised.docx")
print(sxm.summarize_diff(ops))       # {'equal': 3, 'insert': 0, 'delete': 0, 'modify': 1}
```

## Edit as a tracked change

The tools for editing work on a python-docx `Document`, not on the dict above,
so the rest of the file stays as it is.

```python
from docx import Document
import scitex_msword as sxm

document = Document("draft.docx")
paragraph = document.paragraphs[1]
paragraph.add_run(" New sentence.")
sxm.wrap_as_tracked_insertion(paragraph, runs=[len(paragraph.runs) - 1], author="me")

for change in sxm.extract_tracked_changes(document):
    print(change["type"], change["author"], change["text"])

sxm.save_with_track_changes_on(document, "reviewed.docx")
```

See [03_python-api.md](03_python-api.md) for all functions.
