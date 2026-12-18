---
'@betteroffice/docx': minor
---

Adds a `readTextMarks` read that reports the marks a text target carries, run by run, in the shape `formatText`'s `set` takes. A run's marks hold what its paragraph's style gives it as well as what was set on top, so a heading's own size is reported and a host can ask what text looks like before changing it.
