# Stark County Auditor — Monday Pipeline Onboarding

How to run the weekly MLS/CAMA Review Portal pipeline, grounded in the run of
**Monday August 10, 2026 (week 2026-W33)**. Follow top to bottom. Commands are run
from the project root: `Portal Builder/`.

> Paths below are written relative to the project root (`<portal-root>`) because
> that's where the pipeline scripts run. A fresh PowerShell window does **not**
> open there — it opens in your user profile — so a bare `.\run_zillow_photos.bat`
> fails with `CommandNotFoundException`. Use the full quoted path with the `&`
> call operator (quotes for the spaces in the path, `&` to actually execute it
> rather than just echo the string back):
> `& "<portal-root>\run_zillow_photos.bat"`

- **Live portal:** https://starkcountyohio.github.io/cama-review-portal/review_portal.html
- **Repo:** https://github.com/Starkcountyohio/cama-review-portal (public — never commit keys)
- **Cadence:** the operator (Bethany Miller as of 2026-W44; Jason Jeffries no longer runs it) runs this Monday. Appraisers review Tue–Fri. Field-visit flags assigned the following Tuesday.

---

## Prerequisites (once per machine)
- `Automation Domination/credentials.py` present. **Not** committed and never will
  be — copy `credentials.example.py` to `credentials.py` and fill in the real
  values from the internal setup notes. Every other pipeline script *is* tracked,
  so a fresh clone plus this one file is a working build machine.
- Network access to the CAMA database and to MLS Now from the build machine.
  If step 1 fails, check credentials and the database service before assuming a
  connectivity problem — that is rarely the cause on a configured build machine.
- Python 3 with openpyxl, Pillow, pandas, oracledb, playwright.
- Node.js, so `check_portal.py` can run its Babel parse (skipped without it).

### New operator setup (first run on your own machine)
Learned on the 2026-W44 handover. Every operator uses **their own** accounts —
nothing of another operator's should be on your machine.

1. **`credentials.py`** — copy from `credentials.example.py` and fill in *your*
   Oracle, MLS, iasWorld (Microsoft sign-in) and Anthropic values, plus the
   operator block: `APPRAISER_INITIALS`, `APPRAISER_FULL_NAME` (stamped on every
   SALETAB/MassEntrance row) and `MLS_EXPORT_NAME`. A missing value stops the
   run on purpose. Open it with
   `notepad "<portal-root>\Automation Domination\credentials.py"` —
   double-clicking a `.py` runs it instead of opening it.
2. **No `cloud_session.json` from anyone else.** It's a saved Tyler/Microsoft
   login; if one was copied over with the other files, delete it. Run
   `create_future_year.py` with `--no-save-session` if you don't want yours
   saved either.
3. **The CAMA SQL file** (`PROD - IASW.sql…`) is gitignored — copy it by hand.
4. **MLS custom export.** Exports are per MLS account, so create your own in
   Matrix with exactly these 37 fields, in order, and put its name in
   `MLS_EXPORT_NAME`. Names must match exactly — `compare.py` silently skips a
   comparison field it can't find, which reads as a clean match:
   Address, City, State Or Province, Postal Code, **Parcel Number**,
   Additional Parcels Description, Listing #, List Price, Close Price, List Date,
   Closed Date, Days On Market, Lot Size Acres, Lot Size Area, Lot Size Units,
   Lot Size Dimensions Source, Lot Size Frontage, Lot Features,
   Lot Size Dimensions, Architectural Style, **Bedrooms Total**,
   Fireplaces Total, Stories, **Bathrooms Full**, **Bathrooms Half**,
   Basement YN, Basement, **Above Grade Finished Area**,
   Above Grade Finished Area Source, **Below Grade Finished Area**,
   Below Grade Finished Area Source, Heating, **Cooling**, Year Built,
   Public Remarks, Buyer Financing, *Special Listing Conditions*. (Bold =
   compared against CAMA. *Special Listing Conditions* was added 2026-12-07.
   Any listing marked Auction is set to SALEVAL = 1 on the Sale Tab and gets a
   portal note. Without the column, the compare prints a ⚠ warning and marks
   nothing.)
5. **GitHub push access.** Git must sign in as an account with write access to
   `Starkcountyohio/cama-review-portal` — a personal account without it gets
   `403 Permission denied`. To switch:
   `git credential-manager github logout <account>`, then push and sign in as
   the right account in the browser window.
6. **OneDrive:** set the Portal folder to *Always keep on this device* and let
   it finish syncing. Cloud-only files fail with "cloud operation was not
   completed" or "Permission denied".
7. **Shell gotcha:** commands in this guide are typed into PowerShell *without*
   a leading `!` — the `!` prefix is only for the Claude Code prompt.

The Apps Script `SHARED_API_URL` in `build_portal.py` is **not** per operator —
all reviewers share one status sheet. Change it only if the sheet is redeployed.
It belongs to the Apps Script project **MLS/CAMA Portal**, which is attached to
the tracker Sheet. Open the Sheet, then Extensions → Apps Script. The live
deployment is **Portal backend (LIVE)** under Deploy → Manage deployments; its
ID starts `AKfycbwSrhfyWd8F…`. To change the script, paste the code, press
Ctrl+S, then **edit that deployment** and set its version to *New version*.
**Never use "New deployment"**: it gets a new URL, and the portal keeps using
the old script. The source is `apps_script/Code.gs`, which isn't in git, so keep
a copy.

---

## The pipeline, in order

There are **two ways** to run it — both do the same 8 steps in the same order:

- **All-in-one (default):** one command, three human gates. Use when the operator runs
  the whole thing himself at the keyboard. → **§1–§6 below.**
- **Split (assisted):** the automated halves are separated from the interactive
  middle, so the data pull and the build can be driven by an assistant (e.g.
  Claude Code) while the operator handles the Zillow CAPTCHAs and the photo review. Same
  outputs, same order — just cut at the human gates. → **see "Split run" next.**

### Split run (data-pull / Zillow / build) — assisted mode
Used the week of 2026-W31. Two helper scripts do the non-interactive halves;
they call the exact same functions as `run_weekly.py`, and both default to
**today's date**, so run them on the Monday.

**A. Data pull — steps 1–3 (CAMA + MLS + compare), stops before Zillow:**
```powershell
python "Automation Domination\run_datapull.py"
```
Writes the 4 Excel files to `MLSvsCAMA\<week>\` and stops. Only gate is the MLS
Auth0 login. Sanity-check the comparison summary (see §1). Note: mismatch **rows
≠ parcels** — a parcel gets one row per mismatched field, and a relisted property
can appear in *both* the mismatch and perfect files. The portal count is unique
parcels, deduped across both files (mismatch wins, so the discrepancy still shows).
W33: 109 CAMA → 81 mismatch rows / 47 parcels + 21 perfects, 0 in both =
**68 unique parcels**. (W32: 173 CAMA → 134 unique parcels. W31: 174 → 122.)

Two summary numbers look alarming and are not:
- **"Missing in CAMA: 2,759"** — the MLS saved search returns the whole
  active/sold set (2,827 listings in W33), not just last week's sales. Nearly all
  of it is simply not last week's Stark County sales. Normal.
- **Weekly volume swings of ±40%.** 2026 has ranged 97–174 CAMA sales/week
  (mean ≈133). W33's 109 followed W31/W32 at 174/173, the year's two highest.
  Before suspecting the extract, check that (a) all five business days appear in
  the window — sales only record Mon–Fri — and (b) the drop is spread across
  cities rather than one city going to zero. In W33 both held, so the week was
  genuinely light, not broken. A single city collapsing to zero *would* point at
  `TAXDIST_TO_ZONE` or a filter. Closings also cluster at month-end, so a window
  covering the first week of a month runs light.

> **If step 2 fails with "✗ Matrix icon not found — cannot continue":** read
> `Automation Domination\matrix_icon_missing.html` *before* touching any selector.
> If it ends in `<!-- ends eula -->` and contains `doEulaUpdate()`, nothing is
> broken — MLS Now is serving its **End User License Agreement** and it sits in
> front of the portal, so there's no Matrix icon to find. The error message blames
> the wrong subsystem. Fix: log in at https://mdweb.mmsi2.com/mlsnow/ in a normal
> browser, accept the agreement, re-run. Acceptance is stored server-side, so it's
> once per agreement version. **Don't script the "I agree" checkbox** — that's a
> license acceptance on the county's behalf, not an automation's call. First hit
> 2026-08-03. A related tell: `⚠ still on login portal after submit (attempt 1)`
> is the same redirect confusing the login check, not a credentials problem.

**B. Zillow photos — the operator solves CAPTCHAs:**
```powershell
.\run_zillow_photos.bat
```
**Don't close the Zillow browser window** — solve CAPTCHAs in it. Closing it
doesn't stop the script; every remaining parcel just logs `Not Found`. If
failures come in a long unbroken run, Zillow is throttling: wait ~30 min, then
re-run (it skips parcels that already have a `-1.jpg`).
Runs the downloader on value_mismatches then perfect_matches into `Photos_New`
(and builds `Photos_New_Portal` + the upload CSV). **Edit the two dates inside
the .bat each week** — they're hardcoded to one week's paths. Auto-skips parcels
that already have a photo, so it's safe to re-run after any interruption. For a
few stragglers, build a tiny retry `.xlsx` of just those rows and pass it to
`ZillowPhotos\download_zillow_photos.py <retry.xlsx> MLSvsCAMA\<week>\Photos_New`.

**C. Photo review** — fix bad exteriors in BOTH folders. → **§2.**

**D. Regenerate CSV + build — steps 6–7, NO push:**
```powershell
python "Automation Domination\run_build.py"
```
Runs the **photo gate** (see §2a) first, then regenerates the photo-upload CSV,
then builds `review_portal.html` + `version.json` + `archive/YYYY-WNN.json`, and
refreshes `archive/index.json` (each week's parcel count, which the home page's
progress percentages depend on). Does **not** commit or push. If the gate finds a hard failure it exits 1 and
builds nothing — fix the photos and re-run.

**E. Sanity-check, then push** — verify the built HTML (see §4), then:
```powershell
git add review_portal.html version.json archive/<YYYY-WNN>.json archive/index.json
git commit -m "Portal update — Week of <Month DD, YYYY>"
git push origin main
```

After build + push, continue with the **future-year records (§5)** and the
**manual iasWorld steps (§6)** — identical in both modes.

### 1. Run the weekly pipeline (all-in-one)
```powershell
python "Automation Domination\run_weekly.py"
```
This runs 8 steps: CAMA extract → MLS export → Compare → Zillow photos → photo
verify → photo-upload CSV → build portal → git push. It **pauses** at three
human gates:

- **MLS export** — Playwright login (Auth0 SSO). Log in when prompted.
- **Zillow photos** — solve CAPTCHAs as they appear.
- **Photo-review gate** — a hard stop to eyeball every exterior. Aborts if there's
  no interactive terminal, so run it in a real console.

Sanity-check the Step 3 comparison summary (mismatches / perfects / missing)
before continuing. This week: 109 CAMA sales → **47 mismatch + 21 perfect
parcels** (68 unique), 41 missing in MLS.

Ignore these known non-issues:
- Auction/Kiko sales showing "missing in MLS" = posting lag, self-corrects.
- `likely_parcel_mismatches` file = advisory only, glance and dismiss.

**How the compare decides it pulled the right sale (from W48, 2026-11-23):**
- **Likely parcel typos must match on address.** The CAMA extract adds
  `SITUS_ADDRESS` from PARDAT. A typo pair is offered only when the house number
  matches and the street name is close, so MLS's "Clifmont" still matches
  iasWorld's "CLIFTMONT". Before this check, price + date alone flagged three
  unrelated houses in W48 that happened to sell for the same price the same week.
  The run prints how many hits the address check dropped. If the file isn't
  written at all, there were no real typo candidates.
- **Pending listings pair whatever the price.** A listing with no close price yet,
  listed on or before the CAMA sale, is treated as the same sale. Each one is
  printed as "is pending … paired anyway, price differs". Glance at those lines.
- **Closed listings still need the price to agree** (within 10%). A
  "doesn't match the CAMA sale — not paired" line means the parcel stays out of
  the portal. "Skipped; another listing for this parcel matches" is a flip's
  older listing and needs no action.
- **Split deeds aren't summed.** In W48, 6705 Arlington Ave NW sold for $600k
  in MLS but was recorded in CAMA as two $300k deeds the same day. The extract
  keeps one deed, so the price check fails and the parcel isn't in the portal.
  Add a parcel like that by hand if it matters.
- **Looking up sales by hand:** filter `SALES` on `CUR = 'Y'`. A deleted and
  re-entered sale keeps its old key with `CUR = 'D'`, which looks like a
  duplicate sale but isn't.

**Auctions are automatic (from 2026-W51).** The compare reads MLS *Special
Listing Conditions*. For an auction it sets `SALEVAL` = 1 on every parcel of
the sale and writes an `Operator_Note`. It prints a line for each auction, and
for any other non-standard condition (short sale, REO, ...). For those, decide
by hand. The SALETAB log line shows how many rows have SALEVAL = 1. Until the
column is in your MLS export, check pending $0 listings by hand.

**Bank sales are flagged, not set (from 2026-12-07).** A listing whose
condition includes *Real Estate Owned (REO)* or *Bank* is a bank sale, which is
unqualified: **SALEVAL = D**. The compare does NOT set D. It prints a
⚠ **BANK SALE(S) — CONFIRM** box at the end of the compare, listing parcel, MLS
number and address. Bethany or Jason checks each one in MLS, **before** the
Zillow photos.

- **It is a bank sale:** set SALEVAL = D (Bank OREO) in iasWorld, then **remove
  the parcel from the portal and from the Sale Tab file.** Delete its rows from
  `value_mismatches_*.xlsx` / `perfect_matches_*.xlsx` and from
  `SALETAB_MassUpdate_*.xlsx`. The compare writes SALEVAL 0 for it, which would
  overwrite the D if loaded. After editing the SALETAB file, run
  `compare._xlsx_inline_to_shared_strings` on it (see below). A re-run of the
  data pull will **not** bring it back: the CAMA query only pulls sales with
  SALEVAL = P, so the D in iasWorld is the permanent exclusion. W52: 212830
  (1416 McGregor Ave NW), removed 2026-12-21.
- **It isn't a bank sale:** MLS sometimes marks a listing REO by mistake. Leave
  it at SALEVAL 0 and in the portal. W52: 5201229 (4630 Lindford Ave NE) was
  listed as REO in MLS but isn't bank-owned.

W50's 2808194 (REO) was kept in the portal with a note. That was before
2026-12-21, when Bethany decided confirmed bank sales come out.

**Estate listings** get a "special listing condition 'Estate' — review" line,
with SALEVAL left at 0. They're usually ordinary qualified sales, so keep them
unless MLS shows otherwise. W52: 1616538, 2600857 and 4300197 were all kept.

**Leaving a note for the appraiser (from 2026-W50).** To flag something on a
parcel, such as lead paint sold as-is, type it in the `Operator_Note` column of
that week's `value_mismatches_*.xlsx` or `perfect_matches_*.xlsx`. The compare
writes this column; on an older file, add it yourself. Put the text on the
parcel's row (one row is enough for a mismatch parcel). Do
this before the build. The portal shows it as an amber "Note for appraiser" box
on the card, and it's kept in the weekly archive. Re-running the data pull
rewrites these files, so add notes after the final pull. W50: parcel 223337,
lead-based paint, not remediated, sold as-is.

**Qualified-questionable sales by hand.** For a sale the compare didn't catch, set `SALEVAL`
to 1 on that parcel's row in `SALETAB_MassUpdate_*.xlsx` (every parcel of a
multi-parcel sale). Edit it with openpyxl and then run
`compare._xlsx_inline_to_shared_strings` on the file, or open it in Excel and
save it. The cloud uploader rejects inline strings. W50: 105670, 105671 and 201618.

### 2. Fix bad photos at the review gate
Zillow sometimes returns a **realtor headshot** or wrong house instead of an
exterior. For each bad one, look up its MLS number (match the parcel ID against
`value_mismatches_*.xlsx` / `perfect_matches_*.xlsx`, column `Listing_Number`),
pull the correct exterior, and save it as `<parcel>-1.jpg`. The extension must be
**`.jpg`** — browsers often save MLS photos as `.jpeg`, and the pipeline globs
`*.jpg` only, so a `.jpeg` is silently ignored (W42 and W43). Rename it.

**Check the parcel number in every file name**, not just `-1.jpg`. A mistyped
secondary photo (`-2` to `-4`) is silently left out of the portal. W52 had two:
`43314181-4.jpg` (should be 4314181) and `604830-3.jpg` (should be 608340).
The photo check now warns about any photo whose parcel isn't in this week's
portal. A file's save time, between that parcel's other photos, shows which
parcel it was meant for.

**Skipped by Zillow:** "Listing photos taken down (Street View only)" means you
need to save the exterior from MLS yourself. "Zillow page is for '…', not '…'"
is usually a bad MLS address (W52: "5476 **NW** Severn Cir NW"), and the Zillow
page is often the right house.

**Save each swap ONCE, into either folder** — as of W34 the build syncs them:
- `MLSvsCAMA/<week>/Photos_New/` → feeds the iasWorld photo-upload CSV
- `MLSvsCAMA/<week>/Photos_New_Portal/` → feeds the portal build

`photo_checks.sync_primaries()` runs at the top of `run_build.py` (and right after
the review gate in `run_weekly.py`), propagates any `<parcel>-1.jpg` that exists in
only one folder or differs between them, and prints every file it moved. Direction
is by mtime, so the copy you just saved wins. Saving into both by hand is still
fine — identical bytes are a no-op.

**The photo gate will NOT catch a one-off headshot.** `photo_checks.py` flags a
headshot only when the *same image* is the lead on 2+ parcels. A single unique
headshot passes every hard check and ships to staff and to iasWorld. In W33,
`5218513` was a headshot the gate rated clean — it was caught only by eyeballing
the two parcels the geometry warning flagged as portrait/square. **Always open
the lead photos the geometry warning lists**; that warning is the only automated
hint you get. (W33's other two flagged leads, `4307614` at 320x320 and the
portrait phone shots, were genuine exteriors — the warning is a hint, not proof,
in both directions.)

W33 photo work, for shape: 1 headshot replaced (`5218513`), 4 primaries pulled
manually (`106726`, `2204333`, `211596`, `213306`), and 1 promoted from a
secondary (`5218304`, whose `-2` was a clean front exterior). Coverage went
63/68 → **68/68**.

Promoting a secondary to `-1` is a judgment call, not a default: it makes that
image the official primary in iasWorld. In W33 only `5218304` qualified —
`211596`'s secondary was a rear/side view and `213306`'s was an interior bedroom,
so both got manual pulls instead.

**Why a parcel shows up with secondaries but no primary** (fixed in W34).
`download_zillow_photos.py` used to reject photo 1 whenever it was portrait
(`h > w`), on the theory that headshots are portrait and houses are landscape.
When that fires, `-1` is written to *neither* folder while `-2/-3/-4` still land in
`Photos_New_Portal` — the "3 secondaries, no primary" signature, visible in the
mapping CSV as `Success` with `Photos = 3`. The rule was wrong both ways: in W34 it
**rejected two genuine houses** (`202027`, `209854` — 576x768 portrait phone shots
that then had to be pulled by hand) while **missing the actual headshot** on
`247844`, which was 240x240 — *square*, so `h > w` was false. The recurring W30/W32
headshot was the same 240x240.

The screen now requires **small AND near-square** (`< 20 KB or < 300 px on the long
edge`, aspect 0.9–1.1), which is the real signature of the headshot family.
Validated against all 166 lead photos across W33+W34: zero genuine exteriors
rejected, both headshot profiles caught.

**The thresholds are thin on purpose — do not loosen them casually.** The two
closest real data points are only:

| | dimensions | bytes | verdict |
|---|---|---|---|
| `247844` (W34) headshot | 240x240 | 8,860 | reject |
| `4307614` (W33) genuine house | 320x320 | 38,127 | keep |

A 40 KB floor — the obvious first guess — drops that real house. Because the margin
is this narrow, the **photo-review gate remains the actual defense**; this screen
only trims the obvious cases.

**Root cause, found in W34 — earlier versions of this guide had it wrong.** This
was described for six weeks (W22, W24, W30, W32, W33, W34) as a copy that
"silently does not take". There was no such copy. **No code path writes one photo
folder without the other**, so nothing existed to fail intermittently:
`download_zillow_photos.py:521-527` downloads photo 1 into `Photos_New_Portal` and
then *derives* `Photos_New` from it with `shutil.copy2`. The real data flow is
**Portal → Photos_New**, the reverse of what this guide used to imply. A manual fix
was therefore propagated only by the operator remembering to write the same file
into two directories, with nothing but a printed reminder enforcing it — and
`Photos_New`, which holds only `-1.jpg` files, reads as "the primaries folder"
where a replacement primary naturally belongs. Six weeks out of six is a process
gap, not a filesystem gremlin. `sync_primaries()` now closes it.

The verification below is still worth knowing, but it is now a **check that the
sync worked**, not the thing standing between a missed swap and the live portal:

```bash
# from MLSvsCAMA/<week>/
for f in Photos_New/*.jpg; do b=$(basename "$f"); \
  cmp -s "$f" "Photos_New_Portal/$b" || echo "MISSED: $b"; done
```
PowerShell equivalent (what actually gets used on the build machine — it also
reports files missing from the portal folder entirely, which the `cmp` loop
does not):

```powershell
$w = "<portal-root>\MLSvsCAMA\<week>"
Get-ChildItem "$w\Photos_New" -Filter *.jpg -File | ForEach-Object {
  $c = "$w\Photos_New_Portal\$($_.Name)"
  if (-not (Test-Path $c)) { "MISSING: $($_.Name)" }
  elseif ((Get-FileHash $_.FullName -Algorithm MD5).Hash -ne
          (Get-FileHash $c -Algorithm MD5).Hash) { "DIFFERS: $($_.Name)" }
}
```

Any line printed = a swap that only hit `Photos_New`; copy it into
`Photos_New_Portal` and re-check. (The build resizes at load time, so full-size
source photos in the portal folder are correct — no pre-resize needed.)

Expected steady state: `Photos_New` holds one `-1.jpg` per covered parcel plus
the downloader's `mapping_*.csv` files (those are *not* copied to the portal
folder — 2 "missing" CSVs is correct, not a fault). `Photos_New_Portal` holds
the same primaries plus `-2/-3/-4` secondaries. W33: 68 primaries + 2 CSVs in
`Photos_New`, 259 files in `Photos_New_Portal`, 0 differing.

### 3. Regenerate the photo-upload CSV after any manual photo work
```powershell
python "Automation Domination\make_photo_upload.py" --week <M-DD-YY>
```
It rescans `Photos_New`, so late downloads and manual swaps are picked up, and
stamps `Taxyr = create_future_year.TARGET_TAX_YEAR` (**2027**). `run_build.py`
runs it automatically as step 6, so a separate call is only needed if you fixed
photos after a build. W33: **68 rows @ Taxyr=2027**, one per covered parcel.

### 4. Build & push the portal
`run_weekly.py` does this automatically as steps 7–8. If the pipeline was paused
and you fixed photos out of band, build directly (mirrors steps 7–8): build
`review_portal.html`, write `version.json` with the **same** `generatedAt`
baked into the HTML (mismatched = permanent false reload banner), save
`archive/YYYY-WNN.json` (which also refreshes `archive/index.json`), then
commit + push those four files to `main`
(GitHub Pages source branch).

Before pushing, sanity-check the built HTML — a broken template ships a blank
navy screen. What to confirm, all of which has failed at least once:

- `https://api.anthropic.com/v1/messages` present and model id `claude-sonnet-4-6`
  (no dated snapshot like `claude-*-20250514` — those retire and silently break
  the Suggest button)
- `generatedAt` in the HTML **matches** `version.json` exactly, or staff get a
  permanent false reload banner
- `EFF_AGE_BASE_YEAR` is the current year
- no `unpkg.com` / `cdn.sheetjs.com` refs — libs must stay self-hosted in `lib/`
- no real API key. Note `sk-ant-` **does** legitimately appear twice, as the
  settings input placeholder and an error-message hint, so a bare grep for
  `sk-ant-` is a false alarm. Match `sk-ant-[A-Za-z0-9_\-]{6,}` instead; that
  should return nothing.

W33: 7.3 MB, 68 parcels, 259 photos, all checks clean, pushed as `bd0b18b`.

> If you built out of band, **press `Q`** in the paused `run_weekly.py` terminal
> so it doesn't build/push a duplicate commit.

### 5. Create the future-year (2027) records — BEFORE the manual iasWorld steps

> **PAUSED from 2026-W48 (Nov 23) until summer 2027. Skip this step.**
> On Tuesday 2026-11-17 a mass roll moved **every** parcel to tax year 2027 in
> iasWorld, so the 2027 layer already exists for all of them. Bethany will say
> when weekly future-year creation is needed again. Until then, go straight to §6.
> Keep `create_future_year.py` where it is: `make_photo_upload.py` and
> `monthly_retrain.py` import `TARGET_TAX_YEAR` from it on every run.

All manual iasWorld steps below apply to the **2027** record, so the 2027 layer
must exist first.

```bash
# Bash tool, from Automation Domination/ :
echo YES | python create_future_year.py --env prod
```
Runs ~15–20 min, one unattended pass. **Don't touch the Chromium window it
opens.** W33: 74 parcels → **73 created, 1 `exists`, 0 errors.** The log lands at
`MLSvsCAMA/<week>/future_year_log_<date>.csv`.

The parcel count here is normally *higher* than the portal parcel count (W33: 74
vs 68) — multi-parcel sales need a 2027 record for each parcel, not one per sale.
An occasional `exists` is fine: iasWorld blocks a duplicate future-year layer, so
that parcel already had one.

Gotchas (both learned the hard way):
- Pipe the confirmation with **`echo YES | python …` in Bash**, NOT PowerShell's
  `Write-Output "YES" | python …` — the PowerShell pipe doesn't reach `input()`
  and the script aborts (non-destructive, but nothing happens).
- Typing at the prompt yourself? It must be **`YES` in capitals** — lowercase
  `yes` prints `Aborted.` and does nothing (W43).
- Piped stdout is **block-buffered** — a background run shows no interim progress
  until it exits. The log CSV is written all at once at the end. A quiet output
  file is NOT a hang.
- Re-runs are non-destructive: iasWorld blocks duplicate future-year layers and
  logs them as `exists`.

### 6. Manual iasWorld steps (on the 2027 records)
As of 2026-W43 (Oct 19) there is **one** weekly manual step:

1. **Sale Tab Mass Update** — `SALETAB_MassUpdate_MMDDYY.xlsx`. No tax-year
   column, so it attaches to 2027 automatically. The SOURCE column is set per
   operator: **0 for Jason Frost**, 4 (OTHER) for everyone else. It's matched
   on `APPRAISER_FULL_NAME` in `credentials.py` (`SALES_SOURCE_BY_OPERATOR` in
   `compare.py`), and the build log prints the value it used next to the
   SALETAB line. Check it before you load the file.

The pipeline still writes two other files each week; neither is loaded by the
operator right now:

- **MassEntrance** (`MassEntranceMMDDYY.csv`) — **not loaded.** Appraisers now
  enter it on each parcel as they review it. The file is still generated and is
  harmless to leave in the week folder.
- **Photo upload** (`Photo Upload M-D-YYYY.csv`, `Taxyr=2027`) — **parked.** The
  desktop Document Loader has no Tyler cloud equivalent, and Tyler has not yet
  supplied a bulk-upload tool. Keep generating the CSV (step 3) and leave it in
  the week folder; it is the only year-sensitive file, so confirm `Taxyr=2027`
  when a loader does arrive. Photos are not hand-uploaded parcel by parcel.

---

## Portal troubleshooting (staff reports)

- **A parcel goes back to unreviewed after a refresh, even though Reviewed was
  clicked.** The cause is the tracker's Google Sheet, not the portal. The Sheet
  has **two rows for the same parcel and week**: the save updates one row, and
  the read returns the other, blank one. Fix it by opening the tracker Sheet,
  filtering on the parcel ID, and deleting the extra row for that week (W34
  parcel 6900356, 2026-11-24). The save request itself returns `ok`, so nothing
  in the portal shows an error.
- **A past week shows the wrong parcels** (e.g. "36 unreviewed, 0 reviewed"). That
  week's `archive/<week>.json` was overwritten by a later build. W16 was restored
  on 2026-11-24 from the parcels embedded in an old `review_portal.html` in git
  history. If the tracker's statuses don't match the archive's parcel IDs, look
  there for the original.
- **Notify Support: how the queue works.** The blue **Notify Support** button
  (top right) lists the week's Field Visit parcels that haven't been emailed
  yet. **Send** emails only the checked parcels, grouped by zone to support
  staff, and stamps the send time in `NotifiedAt` (column I of the tracker's
  `ReviewStatuses` tab), so they leave everyone's queue. If an appraiser changes
  a notified parcel's status or note, `NotifiedAt` is cleared and the parcel
  re-queues. **To clear a parcel by hand**, type a date in its column I. Staff
  refresh to see the change.
- **Notify Support re-sends parcels that were already sent, or the queue never
  empties.** The live script has reverted to the old version (v1), which emails
  every Field Visit in the week and never stamps `NotifiedAt`. Check by opening
  `<SHARED_API_URL>?weekKey=2026-W51`: the reply must include `reviewers` and
  `notified`. If it doesn't, redeploy v2 as described under the setup steps.
  Fixed 2026-12-21: version 4 (Oct 26) had been deployed with the v1 code still
  in the editor. W51 parcels 113552, 1309510 and 8500080 were stamped by hand.
- **The Notify Support email arrives hours late.** It isn't the script: it
  sends the moment Send is clicked. The delay is in county email filtering of
  mail from Google. Ask IT to run a message trace (W51: about 3 hours).
- **A fix is pushed but staff still see the old version.** GitHub Pages lets
  browsers cache files for up to 10 minutes. Have them press **Ctrl+Shift+R**.

## Annual rollover (each January)
> **January 2027: check with Bethany before bumping.** After the Nov 2026 mass
> roll, 2027 is the working layer and future-year creation is paused until summer.
> Bumping to 2028 in January would stamp photo uploads `Taxyr=2028`, and the
> monthly retrain would read the wrong layer.

The weekly comparison's tax year is a **separate** setting: `CAMA_TAX_YEAR` in
`Automation Domination/cama_extract.py` (2027 from 2026-W48). It no longer follows
the calendar. Change it by hand only when Bethany says the working tax year has moved.

Bump `TARGET_TAX_YEAR` in `Automation Domination/create_future_year.py`
(single source of truth — `make_photo_upload.py` imports it) and roll
`EFF_AGE_BASE_YEAR` forward in both the template and the built portal.

---

## This week's result (2026-W33) — reference
- CAMA: 109 sales (Aug 1–7) · MLS: 2,827 listings, clean login, no EULA gate
- Portal: 47 mismatch + 21 perfect = **68 unique parcels** · 41 missing in MLS
- Photos: 259 embedded · coverage 63/68 → **68/68** after 1 headshot replaced,
  4 primaries pulled manually, 1 promoted from a secondary
- Portal-folder sync failed again (4 missing + 1 stale) — caught by hash, fixed
- Upload CSV: 68 rows @ Taxyr=2027
- Built 7.3 MB, pushed `bd0b18b`, live
- Future-year: 73 created / 1 exists / 0 errors of 74 parcels
- Volume note: 109 vs 173/174 the prior two weeks — verified genuine (all 5
  business days present, decline spread across all cities), not a pipeline fault
