# Jim Open Office

A small open office suite, built with Univer and pptx-viewer (Apache-2.0) and
SuperDoc (AGPL-3.0, Open Word only). Published with
GitHub Pages at https://jeffxiao.github.io/jim-open-office/.

## Apps

| App | Folder | Live |
| --- | --- | --- |
| Open Sheet (spreadsheet) | `open-sheet/` | https://jeffxiao.github.io/jim-open-office/open-sheet/ |
| Open PPT (presentations) | `open-ppt/` | https://jeffxiao.github.io/jim-open-office/open-ppt/ |
| Open Word (word processor) | `open-word/` | https://jeffxiao.github.io/jim-open-office/open-word/ |

The site root is a small landing page (`index.html`) linking to the apps.

## Layout

- `open-sheet/` — the Univer Sheets app (Vite + TypeScript). Its own
  README lives inside that folder.
- `open-ppt/` — Open PPT, the PowerPoint-compatible presentation app
  (Vite + TypeScript, pptx-viewer engine). Its own README lives inside
  that folder.
- `open-word/` — Open Word, the Word-compatible word processor
  (Vite + TypeScript, SuperDoc engine, AGPL-3.0). Its own README lives
  inside that folder.
- `.github/workflows/deploy.yml` — builds `open-sheet/`, `open-ppt/`,
  and `open-word/`, then assembles the Pages artifact: the landing page
  at the root, the built sheet under `open-sheet/`, Open PPT under
  `open-ppt/`, and Open Word under `open-word/`.

## Develop

```sh
cd open-sheet   # or: cd open-ppt / cd open-word
npm ci
npm run dev
```

## Deploy

Push to `main`. The workflow builds all three apps and deploys to GitHub Pages
(GitHub Actions source).
