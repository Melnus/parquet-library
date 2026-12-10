# store/ — Google Workspace Marketplace edition

This folder is the staging area for submitting INOUT to the
**Google Workspace Marketplace** as a Sheets editor add-on, so anyone can
install it from inside Google Sheets. **Nothing has been submitted yet.**
This document is the checklist of what submission requires and what is
still outstanding.

The add-on code is the same as `apps-script/` (menu + sidebar + library).
What the store edition adds is the surrounding apparatus: a Google Cloud
project, an OAuth consent screen, a Marketplace listing, and Google's
review.

## Files

| File | Role |
|---|---|
| `appsscript.json` | Manifest template for the store edition (scopes kept to the minimum: current spreadsheet only). Place it in the Apps Script project when preparing the submission build. |

## Submission checklist

### 1. Google Cloud project — NOT DONE
- [ ] Create a standard Google Cloud project for the add-on.
- [ ] Switch the Apps Script project to that Cloud project
      (Apps Script: Project Settings → Google Cloud Platform project).
- [ ] Enable the **Google Workspace Marketplace SDK** in the Cloud project.

### 2. OAuth consent screen — NOT DONE
- [ ] Configure the consent screen (app name "INOUT", support email,
      developer contact).
- [ ] Declare only the scopes actually used:
      `https://www.googleapis.com/auth/spreadsheets.currentonly`
      (sensitive scope — expect Google's verification process, including
      a justification and possibly a demo video of the scope in use).
- [ ] Prepare a public **privacy policy** page and **terms of service**
      page (URLs are required for verification and the listing).
      The honest policy is short: INOUT runs locally in the sidebar,
      reads/writes only the current spreadsheet, and sends no data anywhere.
- [ ] Complete publisher/organization verification for external publication.

### 3. Marketplace listing — NOT DONE
- [ ] App name, short and long descriptions (reuse the positioning from
      the root README; screenshots must show real behaviour).
- [ ] Icon set (128×128 and 32×32) and listing graphics/screenshots.
- [ ] Category, target regions/languages (start: Japan + English).
- [ ] Support URL / contact email that someone actually answers.
      (Ongoing support is a real commitment — decide who owns it before
      submitting, not after.)

### 4. Build and test deployment — NOT DONE
- [ ] Replace the script project's manifest with `appsscript.json`
      from this folder and confirm the add-on still runs.
- [ ] Create a test deployment of the editor add-on and install it into
      a test spreadsheet from the Marketplace SDK's test listing.
- [ ] Run the full matrix on the test install: open a Parquet file,
      write to sheet, export sheet to Parquet, mixed-type column error,
      zero-padded code preservation.
- [ ] First verify the `apps-script/` edition on a real account —
      the store build must not be the first real-environment test.

### 5. Review and publication — NOT DONE
- [ ] Submit the OAuth verification request.
- [ ] Submit the Marketplace listing for Google's review.
- [ ] Publish (initially consider a limited release while support
      capacity is unproven).

## Known open questions

- **Scope classification.** `spreadsheets.currentonly` is treated as a
  *sensitive* scope. If review reclassifies anything as *restricted*, a
  third-party security assessment could be required — that would change
  the cost of this project and needs a fresh decision before proceeding.
- **Support ownership.** A store listing creates an ongoing obligation
  (user questions, breakage when Google changes Apps Script). This is
  deliberately left undecided here; the script edition in `apps-script/`
  carries no such obligation.
- **Branding.** "INOUT" and "parquet-library" naming, and the icon,
  are placeholders until the listing is actually prepared.
