# store/ — Google Workspace Marketplace submission procedure

This folder prepares INOUT's submission to the **Google Workspace
Marketplace** as a Sheets editor add-on. **Nothing has been submitted
yet.** This document is the procedure, in execution order. Each step is
tagged with who performs it:

- **[Hokuto]** — must be done by Hokuto himself (his Google account,
  his decisions, console actions under his identity).
- **[Ayuri]** — can be prepared or executed on Ayuri's side.
- **[Joint]** — Hokuto operates, Ayuri prepares/checks alongside.

The add-on code is the same as `apps-script/` (menu + sidebar +
library). The store edition adds the surrounding apparatus: a Google
Cloud project, an OAuth consent screen, published policy pages,
verification, a listing, and Google's review.

## Files

| File | Role |
|---|---|
| `appsscript.json` | Manifest for the store edition. Scopes pinned to the minimum (see "Scope check" below). Placed in the Apps Script project for the submission build. |
| `listing.md` | Listing copy (name, short/detailed descriptions, category proposal) and the graphics spec list. |
| `privacy-policy.md` | Privacy policy draft (English). Must be published at a public URL before verification (step 4). |
| `terms.md` | Terms of service draft (English). Same publication requirement. |
| `README.md` | This procedure. |

---

## STEP 0 — Prerequisite: verify the script edition for real — NOT DONE

**Nothing below this step proceeds until this is done.** The store
build must not be the first real-environment test.

- [ ] **[Hokuto]** Install the `apps-script/` edition into a real
      spreadsheet in his own Google account (paste-in per
      `apps-script/README.md`, including the manifest pinning in the
      "Permissions" section there).
- [ ] **[Joint]** Run the behaviour matrix on the real install:
      open a Parquet file → values land in a new sheet; export the
      active sheet → Parquet downloads; zero-padded codes (`06`, `001`)
      survive both directions; a mixed-type column stops with an
      `INOUT_E006` explanation; a large file hits the 300,000-row cap
      with a visible notice, not a hang.
- [ ] **[Ayuri]** Fix whatever the real run surfaces, regenerate the
      `Lib*.html` includes, and record the results in
      `apps-script/README.md` (replacing its "not yet tested" status).

## STEP 1 — Google Cloud project — DONE (2026-12-10)

- [x] **[Hokuto]** Create a standard Google Cloud project for the
      add-on (Cloud Console, his account).
      Done 2026-12-10: project name **office2parquet**, project ID
      **office2parquet**, project number **564661341627**.
- [x] **[Hokuto]** In the Apps Script project: Project Settings →
      Google Cloud Platform project → switch to that project number.
      Done 2026-12-10: script project (Sheets-bound test project)
      switched from the default project to office2parquet
      (564661341627). Note: switching revoked the old project's
      authorizations; the script re-asks on next run.
- [x] **[Ayuri]** Record the project number/name here once it exists.

## STEP 2 — Marketplace SDK — IN PROGRESS (APIs enabled 2026-12-10: Google Workspace Marketplace SDK and Google Apps Script API, both confirmed 'Enabled' in project office2parquet; app configuration still to be done at step 6)

- [ ] **[Hokuto]** In the Cloud project, enable the
      **Google Workspace Marketplace SDK**.
- [ ] **[Hokuto]** Open the SDK's app configuration and set it as an
      Apps Script editor add-on for Google Sheets, pointing at the
      script project's deployment (a deployment is created in step 6;
      the configuration screen is revisited then).

## STEP 3 — OAuth consent screen — CONFIGURED (2026-12-10, not yet published/verified)

- [x] **[Hokuto]** Configure the consent screen in the Cloud project:
      app name **office2parquet** (Hokuto's decision, 2026-12-10),
      user support email and developer contact both
      hokuto.kym@gmail.com, audience External, publishing status
      still "Testing". No logo uploaded.
- [x] **[Hokuto]** Declare the scopes (two, since the 2026-12-10
      real-device test):
      `https://www.googleapis.com/auth/spreadsheets.currentonly` and
      `https://www.googleapis.com/auth/script.container.ui`
      (matches `appsscript.json`. The UI scope grants no data access;
      Google requires it for `Ui.showSidebar` — without it the sidebar
      throws. `currentonly` is *sensitive*, so verification in step 5
      applies.)
- [x] **[Ayuri]** Step 0 real-device test (2026-12-10): PASSED.
      Menu and script ran in Hokuto's real spreadsheet (code pushed
      with clasp into a Sheets-bound project). Two defects found and
      fixed the same day: (1) sidebar failed on the missing
      `script.container.ui` scope — manifest, listing, privacy policy
      and Apps Script README corrected; the scope was also added in
      the Cloud console (classified *sensitive* there; no restricted
      scopes). (2) The sidebar then opened but the library failed to
      load: the header comment of lib/index.js contained literal
      script tags, and the Apps Script build inlines that file into an
      HTML script block, which the comment terminated early. Comment
      reworded, LibFacade.html regenerated, regression check added
      (test/html-safety-check.js). Final retest: import wrote the
      565-row Kashiwa table into a new sheet; export rebuilt a Parquet
      from that sheet — 565 rows x 10 columns, all 5,650 cells equal
      to the original file, zero-padded codes preserved as strings.
      Environment note: with several Google accounts signed into the
      same browser, the sidebar's server calls fail with
      PERMISSION_DENIED before reaching the script (no execution is
      logged); a single-account context works. This is an Apps Script
      platform behaviour, not an add-on defect.
- [ ] **[Ayuri]** Scope justification text is prepared from
      `listing.md` ("Private by construction") and the scope check
      below: the add-on only ever touches the spreadsheet it is opened
      in, only in response to user actions in the sidebar.

## STEP 4 — Publish the privacy policy and terms pages — DONE (2026-12-10)

Published via GitHub Pages (main branch, /docs folder):
- Homepage: https://melnus.github.io/parquet-library/
- Privacy policy: https://melnus.github.io/parquet-library/privacy-policy.html
- Terms: https://melnus.github.io/parquet-library/terms.html
Canonical texts remain in store/privacy-policy.md and store/terms.md;
the docs/ copies carry the effective date (2026-12-10).

Verification and the listing both require public URLs for
`privacy-policy.md` and `terms.md`.

**Route decision (prepared by [Ayuri], confirmed by [Hokuto]):**

- **Recommended: GitHub Pages on this repository.**
  `https://melnus.github.io/parquet-library/store/privacy-policy.html`
  (and `.../terms.html`). Pages renders the drafts as standalone public
  pages at stable URLs, which is what OAuth verification expects for
  the app homepage / privacy policy links.
  - [ ] **[Ayuri]** Prepare the Pages-ready versions (HTML or
        front-matter Markdown) and the enabling commit.
  - [ ] **[Hokuto]** Enable Pages in the repository settings
        (Settings → Pages → deploy from `main`), or explicitly delegate
        that settings change.
- **Fallback only: link to the files in the repository (blob view).**
  Publicly reachable, but it is a code-view page rather than a
  standalone policy page; reviewers can reject it, and the layout is
  outside our control. Not recommended as the primary route.
- **Known caveat:** OAuth verification may ask for the policy/homepage
  domain to be a *verified* domain (Search Console). `github.io` is not
  a domain Hokuto owns, so if Google enforces that, a custom domain
  becomes necessary. That is a cost/ownership decision for Hokuto at
  that point — do not buy or bind a domain pre-emptively.

## STEP 5 — OAuth verification — NOT DONE

- [ ] **[Hokuto]** Submit the verification request from the consent
      screen (account-owner action).
- [ ] **[Ayuri]** Prepare the scope-justification answers and, if
      asked, a short demo video script showing the scope in use
      (open sidebar → import → export; the video asset in `listing.md`
      can serve both).
- [ ] **[Joint]** Answer reviewer follow-ups. Expect questions on why
      any Sheets scope is needed at all; the answer is the scope check
      below.
- **Risk on record:** if review reclassifies anything as a *restricted*
  scope, a third-party security assessment may be required. That
  changes the cost of this project — stop and take a fresh decision
  before proceeding (see decision items).

## STEP 6 — Submission build and test deployment — NOT DONE

- [ ] **[Joint]** In the Apps Script project, replace the manifest with
      `appsscript.json` from this folder and confirm the add-on still
      runs in Hokuto's test spreadsheet.
- [ ] **[Hokuto]** Create a versioned deployment of the editor add-on
      and connect it in the Marketplace SDK configuration (step 2).
- [ ] **[Joint]** Install from the SDK's test listing into a test
      spreadsheet and re-run the full step-0 matrix on the test
      install.

## STEP 7 — Listing assets — PARTLY DONE

- [x] **[Ayuri]** Listing copy: `listing.md` (name, descriptions,
      category proposal).
- [ ] **[Ayuri]** Graphics per the spec list in `listing.md`
      (icons 128×128 / 32×32, banner 1150×425) — candidates can be
      produced on Ayuri's side; **[Hokuto]** approves the final
      artwork.
- [ ] **[Joint]** Screenshots (1280×800) captured from the step-6 test
      install, showing real behaviour including an error code.

## STEP 8 — Listing registration — NOT DONE

- [ ] **[Hokuto]** Fill the Marketplace SDK listing form (console
      action under his account), pasting from `listing.md`:
      descriptions, category (proposal: Productivity), regions,
      support URL/email, privacy policy URL, terms URL (step 4),
      graphics (step 7).
- Blocked until the **support contact decision** below is made.

## STEP 9 — Review submission and publication — NOT DONE

- [ ] **[Hokuto]** Submit the listing for Google's Marketplace review.
- [ ] **[Joint]** Respond to review feedback; fix and resubmit as
      needed.
- [ ] **[Hokuto]** Publish. Consider a limited initial release while
      support capacity is unproven — that choice is part of the support
      decision below.

---

## Scope check (done at preparation time)

What `Code.gs` actually does, checked against the declared scope:

- Server side uses only `SpreadsheetApp` on the **active** spreadsheet
  (`getActiveSpreadsheet`, `getActiveSheet`, insert sheet, read display
  values, write values) and `HtmlService` for the sidebar. No
  `UrlFetchApp`, no Drive, no Gmail, no external requests of any kind.
- The sidebar loads no external resources (all library code is bundled
  via the `Lib*.html` includes) and makes no network calls; the file
  the user picks is read with the browser's File API.
- **Conclusion:** every operation fits inside
  `spreadsheets.currentonly`. The manifest's single scope and the code
  agree.

**One discrepancy, noted in both places:** the `apps-script/` edition
ships no manifest. Pasted into a fresh project *without* one, Apps
Script auto-detects scopes and can request the broader
`.../auth/spreadsheets` scope instead. The remedy is documented in
`apps-script/README.md` ("Permissions"): enable the manifest file in
the project and use this folder's `appsscript.json`. The store build
always uses the pinned manifest, so the discrepancy affects only the
paste-in edition's install prompt, not what the code can do.

**Where the name "INOUT" lives:** an editor add-on's manifest has no
name field (an `addOns` section would switch the project to the
Workspace add-on / CardService model, which this HtmlService code is
not built for). The name is set in the OAuth consent screen (step 3)
and the Marketplace listing (step 8); keep them identical.

**Exception-logging check (before step 6):** the manifest sets
`exceptionLogging: STACKDRIVER`, so crash reports (error message +
stack trace) land in the Cloud project's logs, where they are visible
for debugging. `privacy-policy.md` discloses exactly this. If the final
build turns exception logging off instead, delete that bullet from the
policy before publishing it — policy and manifest must match.

## Decision items (Hokuto's call — deliberately not decided here)

1. **Support contact and ownership.** Decided by Hokuto on 2026-12-10:
   support email is hokuto.kym@gmail.com; the GitHub repository serves
   as the support URL. Recorded in listing.md, privacy-policy.md and
   terms.md. Note: a store listing still creates an ongoing obligation
   (user questions, breakage when Google changes Apps Script) — the
   address is settled, the workload question remains Hokuto's to
   revisit if the listing draws real traffic.
2. **Policy-page domain.** GitHub Pages is the prepared route
   (step 4). If OAuth verification demands a verified custom domain,
   acquiring/binding one is a separate decision.
3. **Restricted-scope escalation.** If verification reclassifies the
   scope as restricted and demands a paid third-party security
   assessment, proceeding is a fresh decision, not a formality.


## Progress notes (2026-12-10, autonomous run)

- Branding links set in the consent screen: homepage, privacy policy
  and terms URLs (GitHub Pages), and the authorized domain
  melnus.github.io was added as the console required it.
- Script version 1 created ("office2parquet 0.1.0") with clasp. Editor
  add-ons are referenced by script project ID + version number; the
  editor's "new deployment" dialog has no editor-add-on type (its
  "Add-on" type is the Workspace add-on kind).
- Marketplace SDK app configuration saved as a draft: public
  visibility, individual + admin install, Sheets add-on extension
  pointing at script project 19vaq7SmdqFWsQUT8tXWG2wjnlXSl_IIlmUG09BtBtTys4HPXhjDJNIY8
  version 1; developer name Melnus, trader status non-trader,
  developer website/email recorded.
- Store listing saved as a draft: name office2parquet, category
  "Office applications" (the console has no Productivity category),
  support URL = GitHub repo, regions = all regions, post-install hint
  written. Listing assets created in store/assets/ (icons 32/128,
  banner 920x680, two 1280x800 screenshots built from the real
  device capture and the exported sheet print) and uploaded.
- Remaining before publication: OAuth verification submission and
  the Marketplace review submission (both are Hokuto's button), and
  optionally replacing the screenshots with direct captures.
- 2026-12-10 (later): publishing status moved to Production as a
  verification prerequisite. Branding verification failed because the
  homepage was not a verified website. Search Console ownership of
  https://melnus.github.io/parquet-library/ was verified the same day
  (HTML file googlefbb2a52fa926f344.html, now in docs/ — do not
  delete). Google asks for 24 hours before the branding re-check can
  pass; an immediate re-check still failed. A one-shot retry is
  scheduled for 2026-12-11 ~17:45 JST (cron
  office2parquet-verification-retry): re-run the branding check, and
  if it passes, submit the prepared scope justifications for
  verification (demo video field left blank — no video exists).
