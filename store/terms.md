# Terms of Service — INOUT (Google Sheets add-on)

DRAFT — for publication before the Marketplace submission.
Effective date: [to be set at publication]
Developer: Melnus (project home: https://github.com/Melnus/parquet-library)
Contact: [SUPPORT CONTACT — to be filled in before submission; see the
decision items in store/README.md]

## The service

INOUT is a Google Sheets editor add-on that opens Apache Parquet files
into a sheet and exports a sheet as a Parquet file. It runs in your
browser and in Google Apps Script under your own Google account, and
accesses only the spreadsheet it is opened in. By installing or using
INOUT you agree to these terms.

## License

INOUT's own code is open source under the MIT License; the vendored
Parquet engine it includes is third-party MIT-licensed code (see the
repository's LICENSE and lib/vendor/THIRD-PARTY-NOTICES.md). These terms
cover the add-on as a service; they do not limit your rights under those
licenses in the source code.

## Your data, your responsibility

- Your spreadsheets and files remain yours. INOUT does not claim any
  right over them.
- Conversion involves type inference: INOUT applies documented rules
  (for example, zero-padded codes are kept as strings, and a column
  mixing numbers and text is rejected with an explanation rather than
  converted silently). You are responsible for checking that an imported
  or exported table is fit for your purpose before relying on it, and
  for keeping your own backups.

## No warranty

INOUT is provided "as is" and "as available", without warranties of any
kind, express or implied, including fitness for a particular purpose.
The developer does not warrant that conversions will be error-free or
that the add-on will always be available; Google may change Google
Sheets or Apps Script in ways that affect it.

## Limitation of liability

To the maximum extent permitted by law, the developer is not liable for
any indirect, incidental, or consequential damages arising from the use
of INOUT, including loss of data — keep backups of anything that matters.

## Acceptable use

Do not use INOUT to violate applicable law or the terms of Google
Workspace. There is little else to restrict: the add-on processes data
locally, under your account, at your direction.

## Changes and termination

These terms may be updated; the current version will always be
published at this URL, and material changes will be noted in the
repository. You may stop using INOUT at any time by uninstalling the
add-on, which ends its access to your spreadsheets.

## Contact

[SUPPORT CONTACT — to be filled in before submission.]
Development is public: https://github.com/Melnus/parquet-library
