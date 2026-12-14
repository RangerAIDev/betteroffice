---
'@betteroffice/docx': minor
---

`applyEdits` adds an `insertTable` step, `insertParagraphs` takes `list: { kind, level }` for bullet and numbered items, and saving adds missing numbering definitions. Behaviour change: `deleteParagraphs` now deletes the tables inside its span instead of refusing.
