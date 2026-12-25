# Importwise

Import Word documents (.docx) into Obsidian as clean Markdown notes. Works on desktop and mobile, with no Pandoc, no account and no upload: the file is converted on your device.

![Importwise before and after](https://formchime.com/assets/obsidian-gifs/importwise-before-after.gif)
*Before → after: a .docx file that can't be opened or searched inside Obsidian becomes an editable Markdown note with properties, headings, and lists.*

![Import preview: the dialog lists the comment, tracked changes and equation that the free version leaves out and Pro keeps](docs/preview-modal.png)

![The imported note with Word document properties](docs/imported-note.png)

**Optional payments.** **Free:** import one Word document at a time, with headings, lists, tables, pictures, footnotes and links, no time limit. **Pro** (US$12 once, plus tax where applicable; no subscription) adds batch import of several files or a whole folder, a note-name template, and keeps Word comments, tracked changes and equations (as CriticMarkup and LaTeX). Without Pro, comments are left out, tracked changes come in as accepted text and equations as plain text. Choosing several files still shows the list, and you can import the first document for free.

**[Product page](https://formchime.com/importwise/)** · **[Buy Importwise Pro – US$12 once](https://formchime.com/importwise/#pro)** · Install free: Settings → Community plugins → Browse → "Importwise". After you buy, paste the license key under Settings → Importwise → License key and press **Activate**.

## Install

In Obsidian, open **Settings → Community plugins → Browse**, search for **Importwise**, then choose **Install** and **Enable**. The plugin is also listed in the [Obsidian community directory](https://community.obsidian.md/plugins/importwise).

To install by hand instead, download `main.js`, `manifest.json` and `styles.css` from the [latest release](https://github.com/formchime/importwise/releases/latest) and put them in `.obsidian/plugins/importwise/` inside your vault.

## What gets imported

| Word | In your note |
| --- | --- |
| Headings (Heading 1–6, Title, outline levels) | `#` headings |
| Bold, italic, strikethrough, highlight, underline, superscript, subscript | `**bold**`, `*italic*`, `~~strike~~`, `==highlight==`, `<u>`, `<sup>`, `<sub>` |
| Bulleted and numbered lists, nested, with their start numbers | Markdown lists |
| Checkbox paragraphs (☐ ☒) | Tasks (`- [ ]`, `- [x]`) |
| Tables, including merged cells | Markdown tables |
| Pictures | Saved as attachments (your attachment folder setting), linked with your link format |
| Footnotes and endnotes | `[^1]` footnotes |
| Web links and links to headings in the document | Markdown links and `[[#Heading]]` links |
| Quote styles, text boxes | `>` quotes |
| Code styles or monospace paragraphs | Fenced code blocks |
| Title, author, dates and keywords (File → Properties) | Note properties, plus the day you imported (can be turned off) |

Markdown characters in your text, such as `*`, `_`, `#`, `[`, `$` and `|`, are escaped, so text never turns into formatting, tags or links by accident.

Not imported: charts and SmartArt (the import tells you how many were left out), the table of contents (Obsidian's Outline view lists the headings), page layout (headers, footers, columns, page breaks) and fonts or colours. Old `.doc` files and password-protected documents can't be read; save them as `.docx` in Word or LibreOffice first.

## How to use it

1. Run **Importwise: Import a Word document** from the command palette, or click the ribbon icon. You can also drop a `.docx` onto an open note.
2. Choose a `.docx` file on this device, or one that is already in your vault. You can also right-click a `.docx` file in the file explorer and choose **Import as note**.
3. Check the preview: word count, what was found, the path that will be written, and anything that could not be imported. Change the note name or folder if you like. When the document has comments, tracked changes or equations, **See Importwise Pro** is shown next to that note. Choosing it keeps the preview open so Import still writes the note.
4. Press **Import**. The notice has **Open note** if you want to jump to it.

**Upgrade to Pro or enter license key** opens Settings → Importwise at the Pro section. It is not shown while Pro is active.

Importwise never overwrites a note. If the name is taken, it adds a number (`Report 1`). A file picked from your device is read once and is not copied into your vault.

## Pro

Importwise Pro is a one-time purchase of US$12 (plus tax where it applies), with no subscription. Details and the buy button are on the [Importwise page](https://formchime.com/importwise/#pro). It adds:

- **Batch import**: pick several `.docx` files, drop several onto a note, or right-click a folder and choose **Import all Word documents here** or **Import Word documents here and in subfolders**. You see the list first, then **Import all**. The notice can open the first note.
- **Note name template**: `{{name}}`, `{{title}}`, `{{author}}` and `{{date}}`.
- **Comments** as CriticMarkup comments next to the text they belong to: `{>>Author: comment<<}`.
- **Tracked changes** as CriticMarkup suggestions: `{++inserted++}` and `{--deleted--}`. Without Pro, tracked changes are imported as accepted (the current text).
- **Equations as LaTeX** (`$…$` and `$$…$$`). Without Pro, equations are imported as plain text.

Each Pro feature can be switched off in settings. The free features will stay free.

Pro is not sold in Japan. After you buy, Polar emails you a license key; paste it into the plugin's settings and press **Activate**. One key works on up to 5 devices. The product page is at <https://formchime.com/importwise/>.

Or choose the [Obsidian Pro Bundle](https://formchime.com/obsidian-bundle/): US$39 once, including Importwise Pro and the Pro licenses of Streakwise, Docxwise, Passagewise, Binderwise and Sheetwise. Bought separately, those six Pro licenses are US$76.

## Network use

- Importing never uses the network. Documents are converted on your device and are never uploaded. A file picked with **Choose a .docx file on this device…** is read once in memory and is not copied into the vault.
- Pro license (only after you enter a key and press **Activate**): the key, the FormChime Polar organization ID, an activation ID and a device label such as `Obsidian – macOS – a1b2` are sent to Polar (`api.polar.sh`) to activate and validate the key, then at most once a day. **Remove** sends the key and activation ID to Polar to free the device slot. A key is accepted only if Polar reports the Importwise Pro license benefit (`benefit_id` check), so keys for other FormChime products do not unlock Pro. Pro keeps working offline for 7 days after the last successful check.
- Opening the settings tab without an active key calls `https://formchime.com/api/region` to decide whether to show Buy Pro (it is not sold in Japan). The server sees only your IP address and stores nothing. This request is never made once a Pro key is active.
- No telemetry, analytics or ads. Document contents, note contents, file names and vault names are never sent anywhere.
- The license key is kept in Obsidian Keychain (Obsidian 1.11.4+), otherwise in this plugin's `data.json`.

## Accounts

No account is needed to use the plugin. Buying Pro happens on Polar's checkout page (Polar is the merchant of record), which asks for an email address for the receipt and license key.

The Pro settings row mentions the six-plugin bundle as plain text with a link to formchime.com. Nothing is loaded from the internet.

## More from FormChime

The settings tab has a **More from FormChime** section with plain links to our other plugins (Docxwise, Passagewise and Streakwise). It is static text inside the plugin's own settings: nothing is loaded from the internet and nothing is tracked.

## Privacy

- License key: kept in Obsidian's Keychain (Obsidian 1.11.4 or later), otherwise in this plugin's `data.json`.
- Settings: kept in this plugin's `data.json` in your vault's `.obsidian` folder.
- Imported notes and images are ordinary files in your vault.

## Known limits

- Tested with documents written by python-docx, LibreOffice and Docxwise, and with fixtures that follow the .docx structure Microsoft Word and Google Docs write (see `test/fixtures`).
- Mobile support relies only on APIs available on mobile; it has not been checked on a real phone yet.
- Very large documents (hundreds of pages with many images) can take a while on a phone.

## Support

Email support@formchime.com or open an issue on GitHub.

## Development

```sh
npm install
npm run build   # type check + bundle main.js
npm run lint
npm test        # converts the fixtures in test/fixtures and checks the Markdown
npm run fixtures  # rebuilds fixtures. Word and Google Docs fixtures need only Python 3; the python-docx and LibreOffice fixtures also need python-docx and soffice
```

The `docxwise-*.docx` fixtures are files written by Docxwise's own test suite.

## License

MIT. Copyright (c) 2026 Smallbench Labs. See [LICENSE](LICENSE).

## Other FormChime plugins

Step by step, with screenshots: [How to import a Word document into Obsidian](https://formchime.com/import-word-to-obsidian/).

Other plugins from FormChime, each with a free version:

- [Docxwise](https://formchime.com/docxwise/): exports an Obsidian note, a folder or linked notes to a clean `.docx` file. [Guide](https://formchime.com/obsidian-to-word/)
- [Passagewise](https://formchime.com/passagewise/): imports Kindle, Kobo, KOReader and Moon+ Reader highlights into one note per book. [Guide](https://formchime.com/kobo-highlights-to-obsidian/)
- [Streakwise](https://formchime.com/streakwise/): turns the habits in your daily notes into a heatmap and streak tracker. [Guide](https://formchime.com/obsidian-writing-streak/)
- [Binderwise](https://formchime.com/binderwise/): imports a Scrivener 3 or 2 zip backup as folders and notes in binder order. [Guide](https://formchime.com/scrivener-to-obsidian/)
- [Sheetwise](https://formchime.com/sheetwise/): imports an Excel or CSV file as a Markdown table and exports a Markdown table to `.xlsx`. [Guide](https://formchime.com/excel-to-obsidian/)
- [Mapwise](https://formchime.com/mapwise/): shows a note as a mind map built from its headings and lists. [Guide](https://formchime.com/obsidian-mind-map/)

Or choose the [Obsidian Pro Bundle](https://formchime.com/obsidian-bundle/): US$39 once, including Importwise Pro and the Pro licenses of Streakwise, Docxwise, Passagewise, Binderwise and Sheetwise. Bought separately, those six Pro licenses are US$76.

See how all seven plugins fit together in order (01–07): [FormChime Obsidian Workflow](https://formchime.com/obsidian-workflow/).
