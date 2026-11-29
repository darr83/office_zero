# Distribution

How Office Zero reaches people on Windows 10 and 11, and what is still needed.

## What exists today

CI builds an **unsigned NSIS installer** (`Office Zero_<version>_x64-setup.exe`)
on every pull request and attaches it to the run as an artifact. Pushing a tag
such as `v0.1.0` builds the installer and creates a draft GitHub release.

The installer:

- installs for the current user, without needing administrator rights;
- adds Start menu and desktop shortcuts;
- offers file associations for .docx, .xlsx and .pptx as checkboxes that are
  **unticked by default**, and removes them on uninstall;
- downloads the Microsoft WebView2 runtime if the PC does not have it. Windows
  11 and up-to-date Windows 10 already include it.

## Signed direct installer

An unsigned installer triggers a SmartScreen warning. To sign it, the project
needs one of these, which only the project owner can obtain:

1. **Azure Trusted Signing** (now called Artifact Signing). A monthly
   subscription, with identity checks. Works well from GitHub Actions and
   builds SmartScreen reputation quickly. Availability depends on country and
   on whether the applicant is an organisation or an individual.
2. **An OV or EV code-signing certificate** from a certificate authority. Keys
   must live on a hardware token or a cloud HSM, so CI signing needs a cloud
   signing service from the authority.
3. **SignPath Foundation**, which signs open-source projects for free after an
   application. Office Zero's MPL-2.0 licence qualifies in principle.

Once one is chosen, the signing step goes in `.github/workflows/release.yml`
and the credentials go in GitHub Actions secrets. Nothing needs to change in
the app.

## Microsoft Store

The Store accepts two kinds of submission:

1. **A link to the signed installer** (an "EXE or MSI app"). This is the least
   work: the same installer, hosted on GitHub releases. It must be signed and
   must install silently, which it already does (`/S`).
2. **An MSIX package**. The Store signs it and handles updates. Tauri does not
   produce MSIX directly, so this needs an extra packaging step.

Either way the owner needs a Microsoft Partner Center developer account. The
recommendation is to start with option 1 after signing is in place.

## Updates

Automatic updates are not built yet. They are planned to use Tauri's updater
with signed update files, and to be turned off in the Store version, where the
Store does the updating.

## Privacy

Office Zero makes no network requests. Crash reports are opt-in, off by
default, and the sending side is not built.
