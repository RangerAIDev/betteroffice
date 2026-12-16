---
'@betteroffice/docx': minor
---

`applyEdits` adds `insertTable` and `deleteTable` steps, `insertParagraphs` takes `list: { kind, level }` for bullet and numbered items, and saving adds missing numbering definitions. Behaviour change: `deleteParagraphs` now deletes the tables inside its span instead of refusing.
