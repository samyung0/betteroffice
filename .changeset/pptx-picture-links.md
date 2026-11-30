---
"@betteroffice/pptx": patch
"@betteroffice/pptx-react": patch
"@betteroffice/rust-crates": patch
---

Pictures keep their http(s) click link: `link` on snapshots and image primitives, `insertImage` option `link`, and `PptxEditor` props `onLinkedPicture` (Ctrl/Cmd-click, show click), `linkedPictureAction` and `presentationFullscreen`. `PresentationOverlay` gains `onLinkedPicture` and host-owned `fullscreen`. Opt-in. Deck schema is now 7.0.
