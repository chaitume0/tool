# Loco Trail Comparator (web)

Static, browser-only version of the Windows app. Excel files are read locally in the browser and never uploaded.

## Deploy on Vercel
1. Push this folder to a GitHub repo (index.html at the repo root).
2. Vercel -> Add New -> Project -> import the repo.
3. Framework Preset: **Other**. Leave Build Command and Output Directory empty. Deploy.

(CLI alternative: `npm i -g vercel`, then run `vercel --prod` in this folder.)

## Use
Open the site in desktop Chrome or Edge, choose Parent Folder 1 and 2, set the tolerance, click Start Comparison,
then download the results (single files or one .zip).

## Test the matching engine
`npm test` (Node 18+).
