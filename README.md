# Lonewalker Office

Simple documents, spreadsheets and presentations for PC and phones. Projects made in the app are saved as `.lop` files. Microsoft Office and LibreOffice files open and save directly.

| Folder | What it is |
| --- | --- |
| `editor/` | The app itself: home screen, the three editors, and all file reading and writing (React + TypeScript) |
| `desktop/` | Electron shell for Windows, macOS and Linux |
| `App.tsx`, `android/`, `ios/` | React Native shell for phones; shows the same editor |

## Run it

```sh
npm run setup          # install everything (first time)
npm run desktop        # PC
npm run android        # Android device or emulator
npm run ios            # iPhone (needs a Mac; run `bundle exec pod install` in ios/ first)
npm test               # all tests
npm run desktop:dist   # build a PC installer into desktop/dist
```

React Native loads a packed copy of the editor (`mobile/editorHtml.generated.js`). The commands above rebuild it. After changing `editor/` while Metro is running, run `npm run build:editor`.

## Android release

Copy `android/keystore.properties.example` to `android/keystore.properties` and fill in your signing key. Then, in `android/`, run `gradlew assembleRelease` for an APK or `gradlew bundleRelease` for Google Play, after `npm run build:editor`. Without a key, APKs are signed with the public debug key and bundles are refused. Raise `versionCode` in `android/app/build.gradle` for every upload.

Release builds are shrunk and renamed by R8, so test one on a phone after adding a native library. If something breaks only in release, it probably needs a keep rule in `android/app/proguard-rules.pro`.

## PC release

`npm run desktop:dist` builds for the system it runs on, into `desktop/dist`:

| Build on | You get |
| --- | --- |
| Windows | `nsis-web/Lonewalker-Office-Setup-….exe`, a small installer that asks where to install and downloads the app, and the `….nsis.7z` package it downloads |
| macOS | a `.dmg` for Apple silicon and one for Intel |
| Linux | an `.AppImage`, which runs from any folder |

The Windows installer downloads from `build.publish.url` in `desktop/package.json`, followed by the package's name. That is a release in the public [LonewalkerOffice-Downloads](https://github.com/Lonewalker-Studios/LonewalkerOffice-Downloads) repository, tagged with the version (`v1.0.2`). Attach the `.nsis.7z` file there without renaming it. This repository holds only the source code. With the package beside it, the installer works offline. Changing the address or the package means building the installer again.

To build for Windows and Linux without a PC of each, use the `PC release` workflow on GitHub. It leaves out macOS for now; add `macos-latest` to its `os` list to bring it back. Run it from the Actions tab to get the files, or push a tag that matches the version (`v1.0.2` for `1.0.2`) to also get a draft release in the downloads repository. Installers work once that draft is published.

The workflow needs a secret named `DOWNLOADS_TOKEN` in this repository: a fine-grained access token limited to `LonewalkerOffice-Downloads`, with read and write access to Contents.

## Version

The home screen shows the version from each platform's own file:

| | Where to change it |
| --- | --- |
| Android | `versionName` in `android/app/build.gradle` |
| iOS | `MARKETING_VERSION` in the Xcode project |
| PC | `version` in `desktop/package.json` |

## What each editor can do

| | Besides the usual formatting |
| --- | --- |
| Documents | headers, footers and page numbers, footnotes, a table of contents that updates itself, outline and word count, find and replace, copy look, special characters, charts |
| Spreadsheets | filters, sorting, colour rules, dropdowns and limits, summary tables, named cells, notes, frozen rows and columns, custom number formats, find and replace, charts |
| Presentations | speaker notes, presenter view with timer and a separate window for the audience, transitions, slide numbers, selecting and lining up several items, find and replace, charts |

Not covered: macros, mail merge, tracked changes, animations inside a slide, pivot tables (a summary table follows the numbers, but not new groups or rows added below) and databases.

## Files

| | Open and save | Open, then save as the newer format |
| --- | --- | --- |
| Documents | docx docm dotx dotm odt ott fodt rtf txt md html | doc dot |
| Spreadsheets | xlsx xlsm xltx xltm ods ots fods csv tsv | xls xlsb xlt dif slk dbf |
| Presentations | pptx pptm ppsx ppsm potx potm odp otp fodp odg otg fodg | ppt pps pot |

- Saving over a Word, Excel or PowerPoint file changes only what was edited. Parts the app doesn't show, such as comments in documents, animations and macros, stay in the file.
- Other formats are written from scratch. If something would be lost, the app says what and offers to save a copy.
- Password-protected files ask for their password and stay protected when saved. Formats that can't hold a password (rtf, md, html, txt, csv, flat ODF, pdf) are exported without it, and the app says so. The very old Word "XOR" protection isn't supported.
- Charts (column, bar, line, area, pie, doughnut, scatter) can be added and edited in all three editors. In spreadsheets they follow their cells. Kinds the app can't draw stay in Office files untouched. In rtf and md files charts become pictures.
- PDF export is in the ⋮ menu on PC and phones.
- PDFs open in a reader with zoom, search and links. **Save a copy** stores the same file on the device. **Edit as document** turns it into text, headings, lists, tables, links, pictures, header and footer. **Save PDF** then writes the edited version as a new PDF; *Save as* in the ⋮ menu offers `.lop`, `.docx` and the rest. The layout is worked out from positions, so complex pages need tidying up, and text colours, drawn graphics and form fields are left out. Scanned pages come in as pictures.

## Fonts

**Font menu → Add fonts** takes `.ttf`, `.otf`, `.woff` and `.woff2` files, or downloads fonts from Google Fonts (the default), Bunny Fonts or your own source. Your own source can be a server that works like Google Fonts, an https address with `{name}` in it, or a link to one font or stylesheet. Added fonts stay on the device. Files only store the font's name, so another device needs the font too, but PDFs carry it with them.

The page that shows your files has no network access. Downloads go through the PC or phone shell and only happen in the font window.

The app icon is `icon.png`. The copies in `desktop/`, `android/` and `ios/` are made from it.

A `.lop` file is a zip with `manifest.json` (kind, name, version), `content.json` (the project) and, if it began as an Office file, that file as `origin.bin`.

`editor/vendor/` holds SheetJS 0.20.3, which is published on its own site rather than npm. It reads the older spreadsheet formats.
