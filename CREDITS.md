# Credits

Decks is built on the work of the following projects and standards. Their license notices remain applicable to the bundled material.

- **[@aiden0z/pptx-renderer](https://github.com/aiden0z/pptx-renderer)** by **aiden0z** — the core PPTX parsing and browser-rendering engine used by Decks. Decks bundles the standalone browser build from npm package [`@aiden0z/pptx-renderer`](https://www.npmjs.com/package/@aiden0z/pptx-renderer), version **1.3.0**, in `app/src/main/assets/viewer/aiden0z-pptx-renderer.browser.es.js`. The renderer is licensed under the **Apache License 2.0**. The original project source, documentation, and updates are available at [github.com/aiden0z/pptx-renderer](https://github.com/aiden0z/pptx-renderer).
- **[mtx-decompressor](https://github.com/ChristopherVR/mtx-decompressor)** — bundled dependency under Mozilla Public License 2.0 (MPL-2.0).
- **ECMA International / ECMA-376** — the DrawingML geometry definitions and related provenance are described in the bundled third-party notices.
- **Android Open Source Project** — Android platform APIs and WebView used by the native application.

The bundled renderer's Apache 2.0 license text is preserved at [`app/src/main/assets/viewer/RENDERER-LICENSE.txt`](app/src/main/assets/viewer/RENDERER-LICENSE.txt). Its bundled dependency notices are preserved at [`app/src/main/assets/viewer/THIRD_PARTY_NOTICES.md`](app/src/main/assets/viewer/THIRD_PARTY_NOTICES.md). The MIT license in the repository root (see [`LICENSE`](LICENSE), including its copyright notice) applies to the original viewer code Decks is based on; it does **not** replace the renderer's Apache 2.0 license or other third-party license terms.

Thanks to aiden0z and the maintainers and contributors of the projects and standards listed here.
