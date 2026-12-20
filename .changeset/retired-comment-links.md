---
"@stll/docx-core": patch
"@stll/folio-core": patch
---

A replacement that takes a comment's reference mark retires the comment whole, in direct and in tracked mode once accepted. A replacement naming a comment whose reference mark it leaves outside the replaced text, or that a pending deletion holds, is refused with `invalidOperation`; widen the range to take the mark, or leave the comment out of `retireCommentIds`.

A direct replacement retiring some of the comments it reaches keeps the markers of the others.

Deleting or retiring a comment drops a hyperlink, content control or wrapper left holding nothing but its markers, as accepting the same suggestion does. A reply retired without its thread goes alone.

A whole-block replacement names for retirement only the comments whose reference mark the block holds, and takes the block whole, so a mark between tabs or after the visible text goes with it.
