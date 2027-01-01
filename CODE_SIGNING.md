# Code signing policy

[FullRes PDF Plugin for Word](https://github.com/Perfactiona/FullRes-PDF-Plugin-for-Word) is maintained by [Perfactiona](https://github.com/Perfactiona) and released under the [MIT License](LICENSE).

## Current releases

**Windows signing is pending approval.** The Windows v1.1.0 MSI is unsigned. Its [GitHub attestation](https://github.com/Perfactiona/FullRes-PDF-Plugin-for-Word/actions/runs/53188482927) verifies a published checksum. The [macOS preview](https://github.com/Perfactiona/FullRes-PDF-Plugin-for-Word/releases/tag/v1.2.0-mac.1) has an ad hoc signature and GitHub build attestations. It has no Apple Developer ID signature or Apple notarization.

The project is applying for Windows code signing through SignPath Foundation. The following credit applies only to releases explicitly identified as signed through that programme, once approved.

> Free code signing provided by [SignPath.io](https://signpath.io/), certificate by [SignPath Foundation](https://signpath.org/).

## Roles and release process

| Role | Maintainer |
| --- | --- |
| Author and committer | [Perfactiona](https://github.com/Perfactiona) |
| Reviewer for external contributions | [Perfactiona](https://github.com/Perfactiona) |
| Signing approver | [Perfactiona](https://github.com/Perfactiona) |

All team members must use multi-factor authentication for GitHub and SignPath. A maintainer reviews changes from external contributors before merging. Each signing request requires explicit approval by the signing approver after reviewing the exact source revision, build and intended release.

The [Windows build workflow](.github/workflows/windows.yml) builds from repository source. Signing requests are limited to the project’s own Windows installer, Word add-in and uninstall helper. The project will not request separate signatures for bundled third-party binaries. The release page will identify signed files and their checksums.

## Privacy policy

FullRes PDF processes documents and images on the computer where it runs. It uses local temporary files and stores the selected language in the current user’s settings. It has no analytics, advertising, automatic updates or telemetry. The plugin does not send documents, images or personal information to the maintainer, SignPath or any other service.

Microsoft Word, the operating system and any folder synchronisation services you use operate under their own settings. Saving a PDF in a synced folder can cause your sync service to upload it. See the [Microsoft privacy statement](https://privacy.microsoft.com/privacystatement) and [Apple privacy policy](https://www.apple.com/legal/privacy/). [GitHub’s privacy statement](https://docs.github.com/en/site-policy/privacy-policies/github-general-privacy-statement) applies when visiting the repository or downloading a release.
