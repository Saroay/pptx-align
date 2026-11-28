# pptx align

A small script for when a few boxes on a PowerPoint slide are just a little off. It looks for things that are already roughly in a row or column and lines them up. Runs on your computer.

## running it

You'll need Node.js 20 or newer. Open a terminal in the project folder (the one in IntelliJ is fine):

```sh
npm install
node align.js "My slides.pptx"
```

Look for **`PptxGenJS Presentation.pptx`** next to your original. The copy's **Subject** in PowerPoint's file properties is **PptxGenJS Presentation**, too. You get a copy even if the script didn't find anything to move. Your original stays put.

Just want to look at slide 4 first? This prints what would move:

```sh
node align.js "My slides.pptx" --slide 4 --dry-run
```

If the output name is already taken, pick a different one with `-o "My new copy.pptx"`.

## a couple of notes

- Rows line up along the top edge, columns along the left edge. Boxes keep their original size.
- It looks for offsets of about `0.38` inches by default. Try `--tolerance 0.2` for smaller adjustments. If you staggered things on purpose, preview first.
- It works on top-level text boxes, shapes, and pictures. It skips groups, charts, tables, connectors, placeholders, and rotated objects.

If you're changing the script, `npm test` runs it on a few example decks made with PptxGenJS. `pnpm install --frozen-lockfile` also works for setup.
