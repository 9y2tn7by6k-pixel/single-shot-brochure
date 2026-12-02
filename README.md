# Single Shot Construction – Brochure & Website

```
single-shot-brochure/
├── brochure_data.xlsx   ← the only file you edit
├── photos/              ← drop photos here (named by rule, see below)
├── archive/             ← dated copy of the workbook + PDFs from every publish
└── _engine/             ← build code, layouts, fonts – don't edit
```

Each publish rebuilds the **website** and two **PDFs** (the full portfolio and a 1-page capability statement) from the workbook and photos. It then saves a dated copy in `archive/`.

## Publishing an update

**Option A – upload on GitHub**
1. Edit `brochure_data.xlsx`, save it, and **close Excel**.
2. On github.com, open the repository → **Add file → Upload files** → drag in the workbook and any new photos.
   - When you upload a photo this way, it lands at the top level of the repository. Open the `photos` folder first, then upload, so it goes in the right place.
3. Click **Commit changes**. The **Actions** tab shows progress. A green check after about 3 minutes means it's live.

**Option B – ask Claude**
Save the workbook and photos in this folder on your Mac. Then, in the *Project Govt Infrastructure* project, say **"publish the brochure."** Claude checks the build report, fixes or flags problems, pushes, and copies the new archive folder back to your Mac.

## Photo names
| File | Used for |
|---|---|
| `cover.jpg` | PDF cover and website banner |
| `logo.png` or `logo.svg`, plus `logo-white.png` | Logo (white version for dark backgrounds). Until then, a text wordmark is used |
| `P001-hero.jpg` | Main photo for project P001 |
| `P001-1.jpg`, `P001-2.jpg` … | Extra photos for P001 |
| `P001-before.jpg` + `P001-after.jpg` | Before/after slider for P001 |
| `jane-doe.jpg` | Headshot for team member "Jane Doe" |

JPG, PNG, HEIC (iPhone) and WEBP all work. Capitalization doesn't matter. The build report lists any photos it couldn't match.

## Build report
On GitHub, open **Actions** → the latest run → **Brochure build report**. It lists:
- missing photos
- photos that weren't used
- text too long for a PDF page
- `[SAMPLE]` text left in after Draft Mode is turned off

## Rolling back
Download the workbook from an `archive/<date>/` folder, upload it as `brochure_data.xlsx`, and publish.

## Website link tricks
- `?tag=gov` shows only projects tagged `gov`
- `?type=Tribal` pre-filters by client type
- `?project=P001` opens one project directly

## Notes
- The repository is **public**, which free GitHub Pages requires. Anyone can download the workbook, so keep confidential notes and reference contacts out of it.
- **Custom domain (later):** repository **Settings → Pages → Custom domain**. Then add the URL to the Profile tab (`Website URL`).
