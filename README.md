<div align="center">

<img src="icon/decks.png" alt="Decks app icon" width="128" height="128">

# Decks

**Present PowerPoint slides from your phone — offline, private, and small.**

Decks is a lightweight Android viewer for local `.pptx` presentations. Open a file, read slides in a continuous view, present full screen with tap or swipe, and export slides as images or a full-slide PDF. Everything happens on your device: no account, no cloud upload, no internet required.

<p>
  <a href="https://github.com/SudiptoKumar/Decks/releases/latest/download/Decks-1.0.6.apk"><strong>Download Decks for Android</strong></a>
  &nbsp;·&nbsp;
  <a href="https://github.com/SudiptoKumar/Decks/releases">All releases</a>
  &nbsp;·&nbsp;
  <a href="https://github.com/SudiptoKumar/Decks/issues">Report a bug</a>
</p>

<a href="https://github.com/SudiptoKumar/Decks/releases/latest/download/Decks-1.0.6.apk"><img alt="Download APK" src="https://img.shields.io/badge/Download-Android%20APK-B95230?style=for-the-badge&logo=android&logoColor=white"></a>
<a href="https://github.com/SudiptoKumar/Decks/blob/main/LICENSE"><img alt="License: MIT" src="https://img.shields.io/badge/License-MIT-22251F?style=for-the-badge"></a>
<img alt="Platform: Android" src="https://img.shields.io/badge/Platform-Android-22251F?style=for-the-badge&logo=android&logoColor=white">
<img alt="Offline" src="https://img.shields.io/badge/Offline-No%20account%20needed-22251F?style=for-the-badge">

</div>

---

## Screenshots

<table>
  <tr>
    <td align="center"><img src="screenshots/home.jpg" alt="Decks home screen on a real device, dark theme, with a recently opened presentation" width="100%"><br><sub>Home</sub></td>
    <td align="center"><img src="screenshots/viewer.jpg" alt="Decks slide viewer on a real device showing slides 7 to 9 of 19 with Present, Export, and Open controls" width="100%"><br><sub>Slide viewer</sub></td>
    <td align="center"><img src="screenshots/settings.png" alt="Decks settings, About, and developer information" width="100%"><br><sub>Settings</sub></td>
  </tr>
</table>

<p align="center"><img src="screenshots/present.png" alt="Decks presentation mode in landscape with controls hidden" width="100%"><br><sub>Presentation mode — landscape, controls hidden until Back is pressed</sub></p>

<sub>Home and slide viewer are real device screenshots; Settings and presentation mode show the Decks interface with a sample presentation.</sub>

## Features

- **Presentation mode** — tap Present and Decks auto-rotates to landscape, full-screen, one slide fitted to your screen, system bars hidden and screen kept awake. Tap the left or right half or swipe to change slides with no controls on screen; press the Android Back button to show the Exit button, slide counter, and previous/next controls, and Back again to hide them.
- **Continuous slide view** — scroll through the whole presentation in document order.
- **Zoom and navigation** — pinch to zoom, use zoom buttons, or jump with previous/next controls.
- **Slide export** — save selected slides as PNG or JPG images to `Download/Decks/<Presentation Name>/`, or export a **full-slide PDF with selectable text** (complete slide on every page, nothing cropped, page size matches the slide aspect ratio; slide text can be selected, copied, and searched in a PDF reader) to `Download/Decks/<Presentation Name>.pdf`. All slides are selected by default, and one slim fast loading line shows the percent after its end while exporting.
- **Open from anywhere** — pick a `.pptx` file in the app, or tap a PPTX file in your file manager and choose Decks.
- **Recent presentations** — reopen recent files while Android's saved permission remains valid.
- **Show or hide the app icon** — a Settings toggle controls whether the Decks icon appears on your home screen and app drawer. Hidden Decks still opens from PPTX file taps, where you can turn the icon back on.
- **Light and dark themes** — switch from the home screen or from Settings.
- **About and developer information** — built-in Settings sections with the About text, developer name, and GitHub and Portfolio links (no URLs shown on screen).
- **Offline by design** — the renderer is bundled with the app; presentations are processed on-device.

## Download and install

1. Tap **Download Decks for Android** above to get the latest `Decks-1.0.6.apk`.
2. Open the downloaded APK on your Android device.
3. If Android asks, allow your browser or file manager to install apps from that source.
4. Follow the Android installation prompt, then open Decks or tap any PPTX file.

Android may show a warning because the app is installed outside the Play Store. Only install APKs published by this repository.

**Updating from 1.0.2 or older:** uninstall the old Decks once, then install 1.0.6. Older builds were signed with a temporary key, so Android refuses to update over them ("package conflicts with an existing package"). From 1.0.3 onward Decks is signed with one permanent release key, and future updates install over the previous version normally.

## How it works

- Decks is a native Android Java app hosting a local WebView.
- The WebView loads only bundled HTML, CSS, JavaScript, and the PPTX renderer from app assets — no CDN, no online converter.
- Android's Storage Access Framework provides access to the presentation you select; the file is copied to the app cache so the renderer can read it in chunks.
- Presentation mode auto-rotates to landscape and clones the current rendered slide into a full-screen stage fitted to the screen; controls stay hidden while you tap or swipe between slides, the Android Back button shows or hides them, and Exit restores your orientation, scroll position, zoom, and slide.
- The home-screen icon is a launcher activity-alias; Settings enables or disables that alias while the main activity keeps handling PPTX file taps.
- Image and PDF export are handled by Android-native code through MediaStore. For PDF, each selected slide is captured complete — fitted full-screen with no app header or controls — and written as one full page per slide at the slide aspect ratio, with an invisible selectable-text layer drawn over each page image. During export a plain native cover with a slim loading line covers the viewer, so capture never flashes over the export sheet.

## Privacy and safety

- Presentation processing is local to your device; files are never uploaded.
- No account, no analytics, and no network access for the viewer.
- Recent history stores only document names, URI references, and timestamps in app-private preferences.
- Selecting a file creates a temporary cached copy for rendering.
- Developer links in Settings open only the allowlisted GitHub and portfolio pages in your browser.

## Limitations

- Rendering fidelity depends on the bundled renderer. Some PowerPoint animations, transitions, embedded objects, fonts, and complex vector features may not match Microsoft PowerPoint exactly.
- Large presentations can use substantial memory and processing time.
- Recent-file reopening depends on the document provider and Android's persisted URI permission. If a file is moved or deleted, select it again.
- Export output depends on the rendered slide and Android WebView capture behaviour. Check exported images before relying on them for production or archival use.
- Some launchers refresh the home-screen icon with a short delay after you show or hide it in Settings.

## Tech stack

- Android Java (min SDK 26, target SDK 36)
- Android WebView with bundled HTML/CSS/JavaScript viewer
- [@aiden0z/pptx-renderer](https://github.com/aiden0z/pptx-renderer) 1.3.0 for PPTX parsing and rendering
- Gradle with Android Gradle Plugin; GitHub Actions for builds and releases

## Build from source

### Requirements

- JDK 17
- Android SDK Platform 36
- The Gradle wrapper included in this repository

### Debug build

```bash
git clone https://github.com/SudiptoKumar/Decks.git
cd Decks
bash gradlew :app:assembleDebug
```

The debug APK is written to `app/build/outputs/apk/debug/`.

### Release build

```bash
bash gradlew :app:assembleRelease
```

Without a private signing configuration, the release build falls back to the debug key so test APKs stay installable. For a production-signed build, copy `release.properties.example` to `release.properties`, point it at your own keystore, and keep that file and keystore private — never commit them.

## Project structure

- `app/src/main/java/io/github/sudiptokumar/decks/` — Android activity and the native bridge (documents, theme, launcher icon, presentation mode, export)
- `app/src/main/assets/viewer/` — viewer interface (`index.html`, `viewer.css`, `viewer.js`) and the bundled PPTX renderer with its licence notices
- `app/src/main/res/` — Android resources, launcher icons, and themes
- `icon/` — Decks app icon artwork
- `screenshots/` — interface screenshots used in this README
- `.github/workflows/` — build and release automation

## Credits and licences

- Original viewer code: MIT License — see [`LICENSE`](LICENSE) for the full text and copyright notice.
- PPTX rendering: **[@aiden0z/pptx-renderer](https://github.com/aiden0z/pptx-renderer)** by **aiden0z**, Apache License 2.0. See [`CREDITS.md`](CREDITS.md) and the notices bundled with the renderer.
- Bundled dependency notices, including mtx-decompressor (MPL-2.0), are preserved in the repository.

Third-party components retain their respective licences and notices; the root MIT licence does not replace them.

## Contributing

Bug reports, reproduction steps, and focused pull requests are welcome. See [`CONTRIBUTING.md`](CONTRIBUTING.md). Please do not attach presentations containing personal or confidential information.

## Author

**Sudipto Kumar**

- GitHub: [github.com/SudiptoKumar](https://github.com/SudiptoKumar)
- Portfolio: [sudiptokumar.vercel.app](https://sudiptokumar.vercel.app)

---

<div align="center">
<sub>Decks — your presentations, on your device, ready to present.</sub>
</div>
