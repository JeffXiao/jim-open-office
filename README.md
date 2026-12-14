# Jim Open Office

A small open office suite, built with Univer and pptx-viewer (Apache-2.0). Published with
GitHub Pages at https://jeffxiao.github.io/jim-open-office/.

## Apps

| App | Folder | Live |
| --- | --- | --- |
| Open Sheet (spreadsheet) | `open-sheet/` | https://jeffxiao.github.io/jim-open-office/open-sheet/ |
| Open PPT (presentations) | `open-ppt/` | https://jeffxiao.github.io/jim-open-office/open-ppt/ |
| Open Word (word processor) | `open-word/` (not built yet) | — |

The site root is a small landing page (`index.html`) linking to the apps.

## Layout

- `open-sheet/` — the Univer Sheets app (Vite + TypeScript). Its own
  README lives inside that folder.
- `open-ppt/` — Open PPT, the PowerPoint-compatible presentation app
  (Vite + TypeScript, pptx-viewer engine). Its own README lives inside
  that folder.
- `.github/workflows/deploy.yml` — builds `open-sheet/` and `open-ppt/`,
  then assembles the Pages artifact: the landing page at the root, the
  built sheet under `open-sheet/`, and Open PPT under `open-ppt/`.

## Develop

```sh
cd open-sheet   # or: cd open-ppt
npm ci
npm run dev
```

## Deploy

Push to `main`. The workflow builds both apps and deploys to GitHub Pages
(GitHub Actions source).
