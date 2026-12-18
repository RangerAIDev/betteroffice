---
'@betteroffice/docx-react': patch
---

`readStories` on the editor ref is served from the worker while proposals are held there, instead of waiting for a replica that is deferred.
