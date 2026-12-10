# Privacy Policy — INOUT (Google Sheets add-on)

DRAFT — for publication before the Marketplace submission.
Effective date: [to be set at publication]
Developer: Melnus (project home: https://github.com/Melnus/parquet-library)
Contact: hokuto.kym@gmail.com

This policy describes what the INOUT add-on does with data. It is kept
short because the add-on is built to have almost nothing to describe:
INOUT has no servers, no accounts, and no analytics.

## What INOUT accesses

- **Only the spreadsheet it is opened in.** INOUT requests the OAuth
  scope `https://www.googleapis.com/auth/spreadsheets.currentonly`,
  which limits it to the current spreadsheet, plus
  `https://www.googleapis.com/auth/script.container.ui`, which Google
  requires to display the add-on's sidebar and grants no access to any
  data. It cannot open your other spreadsheets, your Drive, or your
  email.
- **Only when you ask it to.** The add-on reads or writes spreadsheet
  values only in response to your actions in its sidebar: importing a
  Parquet file writes that file's table into a new sheet; exporting
  reads the active sheet's displayed values to build a Parquet file.
- **Files you select stay on your device.** The Parquet file you pick in
  the sidebar is read and parsed locally in your browser. It is never
  uploaded to the developer or to any third party. (Values you choose to
  import are written into your own spreadsheet by Google Apps Script, as
  part of normal Google Sheets operation.)

## What INOUT collects

- **Nothing is collected by the developer.** The developer operates no
  server that receives your spreadsheet data, your files, or your usage.
  There is no sign-up, no tracking, no advertising, and no third-party
  analytics in the add-on.
- **Error reports.** If the add-on itself crashes, Google Apps Script
  records an error report (the error message and stack trace) in the
  Google Cloud error logging of the add-on's project, where the
  developer can see it for debugging. An error message can contain a
  column name or a single cell value that caused a type error. Error
  reports are used only to find and fix bugs, are never used for any
  other purpose, and are retained only under Google Cloud Logging's
  default retention.
  [Pre-submission check: if exception logging is disabled in the final
  manifest, delete this bullet before publishing this policy.]

## How data is used and shared

- Data is used only to perform the import/export you requested, inside
  your own spreadsheet.
- No data is sold, shared, or transferred to anyone. No human reads your
  spreadsheet content; the only developer-visible data is the error
  reports described above.
- INOUT's use and transfer of information received from Google APIs
  adheres to the Google API Services User Data Policy, including the
  Limited Use requirements.

## Security and retention

- Because the developer holds no user data, there is no developer-side
  database to secure or to delete from. Your spreadsheet remains under
  your own Google account's controls at all times; uninstalling the
  add-on ends its access immediately.

## Changes to this policy

If a future version of INOUT changes what it accesses (for example, by
requesting an additional scope), this policy will be updated and the new
version published at the same URL before that version is released.

## Contact

hokuto.kym@gmail.com
Development is public: https://github.com/Melnus/parquet-library
