---
'@betteroffice/docx': minor
---

`applyEdits` adds `insertTable` and `deleteTable` steps, and `insertParagraphs` takes `list: { kind, level }` for bullet and numbered items. `deleteParagraphs` now deletes the tables inside its span, and saving adds missing numbering definitions.
