# Contributing to Decks

Thanks for helping improve Decks.

## Before opening a pull request

1. Search existing issues to avoid duplicate reports.
2. For a bug, describe the Android version, device/WebView version if known, steps to reproduce, expected behavior, and actual behavior.
3. Keep changes focused. Avoid unrelated UI rewrites, new dependencies, or online services unless there is a clear need.
4. Do not attach presentations containing personal, school, work, or otherwise confidential information. Create a small sanitized reproduction file instead.

## Development checks

- Run `node --check app/src/main/assets/viewer/viewer.js` when changing viewer JavaScript (Node.js required).
- Build with `bash gradlew :app:assembleDebug` in an environment with the required Android SDK and Gradle distribution.
- Manually test file opening, slide navigation, presentation mode (tap, swipe, exit, Back), pinch/button zoom, theme changes, the Settings show/hide icon toggle, and PNG/JPG export when touching those paths.
- Keep JavaScript bridge method names in sync with `MainActivity.NativeBridge`.
- Add Javadoc to non-obvious public APIs and bridge methods; avoid comments that merely restate the code.

## Pull requests

Explain the problem, the approach, any trade-offs, and the checks you actually ran. Do not report device tests or builds as passing unless they were performed.
