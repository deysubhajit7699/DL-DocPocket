# DocPocket: an ad-free document reader and editor for Android

DocPocket opens and edits PDF, Word, Excel and PowerPoint files on your phone. It has **no ads**, **no trackers** and **no internet permission**, so it cannot show ads or send your files anywhere. Everything runs on the phone.

## Install on your phone

1. Copy **`DocPocket.apk`** to your phone. You can use a USB cable, Google Drive, or send it to yourself on WhatsApp/Telegram.
2. On the phone, tap the file. Android will ask you to allow installing apps from that source (Files, Chrome or WhatsApp). Allow it once.
3. Tap **Install**. Play Protect may warn you that it doesn't recognise the app, because the app isn't on the Play Store. Tap **More details → Install anyway**.
4. To make DocPocket the default app: open any PDF/DOCX in your file manager, choose **DocPocket**, then tap **Always**.

## What it can do

| File | View | Edit |
|---|---|---|
| PDF | Yes: smooth scrolling, pinch-zoom, search, password-protected PDFs | Draw with a pen, highlight, add text in any language. Saved into the PDF |
| Word (.docx) | Yes: **Reading view** (text fits the phone) or **Page view** (exact layout) | Edit any text, plus bold/italic/underline and new paragraphs. Formatting, images and tables are kept |
| Excel (.xlsx, .xls, .ods, .csv) | Yes: all sheets, merged cells, colours | Type in cells and formulas. SUM, AVERAGE, IF, ROUND and others recalculate live. The original formatting is kept |
| PowerPoint (.pptx) | Yes: themes, shapes, pictures, tables | Edit any text on any slide |
| Text, CSV, images | Yes | Text files can be edited |

It can also create a **new Word document, Excel sheet or text note**, share files, and keep a list of recent files.

**Not supported:** old `.doc`/`.ppt` (1997–2003) formats, and `.odt`/`.odp`. Save those as `.docx`/`.pptx` first. Charts and SmartArt in slides show as a placeholder box.

## Download website

`site/` is a ready-made download page (`index.html`, `DocPocket.apk`, screenshots in `img/`). `DocPocket-website.zip` holds the same files. Upload them to any static web host; all links are relative.

- **GitHub Pages:** create a public repository, upload the contents of `site/` to it, then go to Settings → Pages → Deploy from branch `main` / root. The page appears at `https://<your-username>.github.io/<repo>/`.
- **Netlify Drop:** go to app.netlify.com/drop and drag the `site` folder onto the page. Sign up for a free account to keep the site online.

When you release a new version, rebuild the APK, copy it to `site/DocPocket.apk`, raise `versionCode`/`versionName` in `android/app/build.gradle.kts`, and update the version, size and SHA-256 shown in `site/index.html`. Get the SHA-256 with `Get-FileHash site\DocPocket.apk`.

## Project layout (for developers)

```
web/        The document engine (HTML/JS). It runs fully offline.
  js/app.js           App shell: home screen, open, save, share, recent files
  js/viewers/*.js     One viewer/editor per format (pdf, docx, xlsx, pptx, text, image)
  lib/                pdf.js, pdf-lib, SheetJS, JSZip, docx-preview (open-source libraries)
android/    Native Android shell (Java, no extra libraries). It loads web/ from the APK.
```

To rebuild the APK, you need JDK 17+ and the Android SDK:

```
cd android
gradlew assembleRelease
```

The output is `android/app/build/outputs/apk/release/app-release.apk`.

**Keep `android/docpocket-release.jks` and `android/keystore.properties` safe.** Future updates of the app must be signed with the same key, or Android will refuse to install them over the old version.

To test in a desktop browser, run `node deps/serve.js` and open http://localhost:8765.
