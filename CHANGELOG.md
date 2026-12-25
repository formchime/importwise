# Changelog

## 0.1.9

- The Get Pro row in settings now offers the Obsidian Pro Bundle as a clear alternative: six Pro licenses, including Importwise Pro, US$39 once. Buying Importwise Pro on its own stays US$12. The README Pro section says the same.

## 0.1.8

- The US$39 Obsidian Pro Bundle now covers all six Pro licenses (Importwise, Binderwise, Sheetwise, Passagewise, Streakwise and Docxwise), US$39 once instead of US$76. The Get Pro row and README say so.
- The free-user line under Pro prompts also mentions Passagewise (ebook highlights). Nothing is sent.

## 0.1.7

- README shows the import preview and the imported note.
- The plugin author and the settings heading are FormChime.
- Free Pro prompts add one line: Binderwise imports Scrivener projects, Sheetwise imports Excel/CSV. The names open those plugins in Obsidian. Nothing is sent.

## 0.1.6

- The import preview shows the note path that will be written. If that name is taken, it says the numbered name and that nothing is overwritten. After import, the notice has Open note.
- Document properties can include Word keywords and the day you imported. Drop a .docx onto an open note to import it; turn that off in settings if you want Obsidian to copy the file instead.
- Importing several documents, or a folder, first shows the list. Pro writes them with Import all, then Open first note. Free users can import the first document from that list. Right-click a folder to include Word documents in subfolders. Pro can set a note-name template with {{name}}, {{title}}, {{author}} and {{date}}.

## 0.1.5

- After a free import of a document that has comments, tracked changes or equations, the "Imported" notice adds one line saying what Importwise Pro (US$12 once) keeps, with See Importwise Pro (opens settings on the Pro section) and Don't show again. At most once per Obsidian session, never when Pro is on, and never again after Don't show again. Nothing is sent anywhere.
- See Importwise Pro in the import preview no longer closes the preview, so the note is still written when you press Import.

## 0.1.4

- License activation and validation requests now send the `Polar-Version: 2026-10` header, so they keep using the current Polar API version after Polar switches unversioned requests to 2027-01 on January 11, 2027. No change to license behavior.

## 0.1.3

- The import preview shows See Importwise Pro when the document has comments, tracked changes or equations. It opens Pro settings and does not write the note.
- After Buy opens checkout, settings say where to paste the license key. The Pro row mentions the four-plugin bundle (US$39).

## 0.1.2

- Word and Google Docs documents import more reliably: East Asian bold and italic, Google Docs highlights, checklists, merged table columns, heading links and the spaces around a link.
- A page break no longer joins the words on either side. Page layout is still left out.
- Automated tests cover fixtures written in the .docx shape Microsoft Word and Google Docs save.

## 0.1.1

- Settings explain what is free and what Pro adds.
- Upgrade to Pro or enter license key opens the Pro section of settings.

## 0.1.0

- Import one Word document at a time as a Markdown note.
