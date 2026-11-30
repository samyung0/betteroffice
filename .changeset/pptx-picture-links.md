---
"@betteroffice/pptx": minor
"@betteroffice/pptx-react": minor
"@betteroffice/rust-crates": minor
---

Pictures keep their http(s) click link, on by default: `link` on snapshots and image primitives, and `insertImage` option `link`. Adds `onLinkedPicture`, `linkedPictureAction` and host-owned full screen to `PptxEditor` and `PresentationOverlay`. Deck schema moves to 7.0, so older peers refuse stored decks.
