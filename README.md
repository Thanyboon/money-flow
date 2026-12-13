# MONEY FLOW v1.8.3 — QR Image + Mobile App Polish

## Changes
- QR images use the Google Drive thumbnail endpoint for inline display, rather than the `uc?export=view` URL that can fail in embedded image rendering.
- The front end normalizes previously saved Drive URLs to thumbnail URLs, so existing QR records do not need to be uploaded again.
- The bill detail QR image keeps a direct-open link as a fallback.
- The MONEY FLOW top header is no longer sticky, preventing it from covering content while scrolling.
- Mobile navigation gets safe-area spacing, translucent app-like styling, and tap feedback.

## Install
1. Replace the front-end files on GitHub Pages with the files in this ZIP.
2. Replace `Code.gs` in the existing Apps Script project with this version.
3. Save, then Deploy > Manage deployments > Edit > New version > Deploy.
4. Reload the PWA. Existing QR images should display without uploading again.

No sheet reset or database initialization is required. Existing data remains in place.

## Validation
JavaScript syntax and ZIP integrity were checked. Inline Drive image display still depends on the QR file being shared as Anyone with the link, Viewer; the upload function already applies that sharing setting. This build has not been live-tested against the user's Google account.
