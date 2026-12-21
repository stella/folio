---
"@stll/folio-core": minor
---

A saved suggestion no longer restages onto a file another producer changed outside its text, such as an added comment, picture or bookmark: the saved story's fingerprint covers every block's content hash. A content control's lock is a permission rather than content, so locking a control leaves its block's content hash unchanged. Loading the same records twice also restages them both times when a host's live view differs from its saved one.

Breaking: `FolioPendingSuggestionRegistry.replaceRestagedStory` is removed. Restage saved records with `loadPendingSuggestions`, which checks each one against the saved story.
