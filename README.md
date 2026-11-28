# PPTX Align

Line up nearby text boxes, shapes, and pictures in a PowerPoint file. The tool looks for rows and columns, then saves an editable copy with the proposed moves applied. Everything runs locally.

## Get started

Install Node.js 20 or later. Open this folder in IntelliJ IDEA or in a terminal, then run:

```sh
npm install
node align.js "My slides.pptx"
```

If the tool finds changes, it writes `My slides.aligned.pptx` beside the original. Use `-o` to pick a different filename. It will ask for a different name if the output already exists.

```sh
# See which objects would move on slide 4 without writing a file
node align.js "My slides.pptx" --slide 4 --dry-run

# Work on only slide 4 and save a named copy
node align.js "My slides.pptx" --slide 4 -o "Slide 4 aligned.pptx"
```

## How it decides what to move

Similar objects near the same height can line up along their top edge. Similar objects in a column can line up along their left edge. The tool favors the position already shared by the middle of the group. It moves objects without resizing them and skips moves that would introduce a collision or break a large overlap.

The default tolerance is `0.38` inches. Use `--tolerance 0.2` for smaller adjustments or try a larger value to catch bigger offsets. Preview the moves on slides with staggered or irregular layouts. The tool only moves unrotated top-level shapes and pictures with explicit coordinates. Placeholder, group, table, chart and connector editing is outside its scope.

## Development

Run `npm test` to check generated example decks. PptxGenJS builds those examples. The CLI edits coordinates inside the original `.pptx` package so the document's contents stay editable. You can also install dependencies with `pnpm install --frozen-lockfile`.
