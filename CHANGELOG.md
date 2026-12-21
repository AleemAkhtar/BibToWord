# Changelog

## 2.0.0 – 2026-12-21

### Added
- **Several entries at once.** Paste several BibTeX entries (e.g. the content of a `.bib` or `.txt` file) into the text box. Each entry is added as a source, or reused if it is already in the document. Each gets its own citation at the cursor, in the order of the entries, and the cursor ends after the last one. `@comment`, `@string` and `@preamble` blocks and other text between entries are ignored.
- **Web site sources from a URL.** Paste only a web address (`https://…`, `www.…` or a bare domain such as `stackoverflow.com/questions/123`) into the text box. The macro then creates a Word *Web site* source with:
  - **URL**: the address as given.
  - **Name of Web Site** and **Corporate Author**: the site's main domain without subdomains, e.g. `https://www.geeksforgeeks.org/…` → `geeksforgeeks.org`, `docs.python.org` → `python.org`. Country domains with a second level stay whole, e.g. `www.bbc.co.uk` → `bbc.co.uk`.
  - **Year**: the current year.
  - **Date accessed**: the current month and year.
  - **Tag**: site + year + a checksum of the URL, e.g. `geeksforgeeksorg2026-83053`. Each page gets its own source, and the same page always gets the same tag.
- **URL and DOI.** `url` → URL, `doi` → DOI (prefixes such as `https://doi.org/` or `doi:` are removed), and `howpublished = {\url{…}}` → URL.
- **Last access date.** Read from `urldate`, `accessed`, `accessdate`, `access-date`, `lastaccessed`, `last-accessed` and `visited`, and from notes such as `Accessed: 2023-05` or Wikipedia's `[Online; accessed 21-December-2026]`. Only year and month are kept: a day, if given, is left out. Year and month alone are enough. Accepted forms: `2023-05-12`, `2023-05`, `2023/05`, `May 2023`, `Sept. 2021`, `12 May 2023`, `12-May-2023`, `March 3rd, 2022`, `Jan 9, 2020`, `12/05/2023` and `2019`.
- **Other languages.** LaTeX accents and letters become real Unicode letters: `{\"u}`, `\"{u}`, `\'e`, `` \`a ``, `\^o`, `\~n`, `\c{c}`, `\v{s}`, `\H{o}`, `\k{a}`, `\={o}`, `\.{z}`, `\r{a}`, `{\ss}`, `{\o}`, `{\ae}`, `{\oe}`, `{\aa}`, `{\l}`, `\'{\i}` and more. This covers German, French, Italian, Spanish, Portuguese, Nordic, Polish, Czech, Hungarian and others. Letters that are already Unicode (e.g. `Müller`) are left as they are.
- **Corporate authors.** An author wrapped in braces, e.g. `{{World Health Organization}}`, becomes Word's corporate author. Braces also keep `{Johnson and Johnson}` from being split into two people.
- **Tests.** `tests\Run-Tests.ps1` runs the converter, rewritten as VBScript, against BibTeX fixtures, with 239 checks. With `-Word`, it also adds every result to a hidden Word document and checks that Word cites it and stores every field. It then checks that posting each source again would match the source Word stored (29 checks), and replays inserting several entries at the cursor in the main text and in a footnote. The documents are closed without saving. Word copies added sources into its master list (`%APPDATA%\Microsoft\Bibliography\Sources.xml`), so the script backs that file up first and restores it afterwards. Close Word before running it.

### Fixed
- **`&` crashed the macro** (`Error … handling XML data`), e.g. `Computers & Society` or a URL with several parameters. `&`, `<` and `>` are now escaped for XML everywhere. BibTeX escapes `\&`, `\%`, `\_`, `\#` and `\$` become the plain characters. Entities that are already present, such as `&amp;`, are not escaped twice.
- **A field is split at its first `=` only**, so URLs with query strings (`?id=42`) are kept whole.
- **The year is left out unless it is a 4-digit year**, so `year = {n.d.}`, `{n.d.a}` or `{in press}` no longer appear as the year and Word uses its own text for a missing year.
- **Field values with spaces around `=`** (`title = {X}`) lost their last letter and kept a brace. **Bare values** (`year = 2020`) lost their first and last character. Both are now read correctly.
- **Posting the same entry or URL twice** made Word refuse the source. Now nothing new is added to the sources: the citation is inserted for the source that is already in the document. A source counts as the same when it has the same tag. A web site also counts when its URL matches, so a page posted again in a later year (which would get another tag) is not added twice.
- Entry types are matched in any case (`@Article`, `@ARTICLE`), and any line-break style is accepted.
- Protective braces (`{AI}`) and formatting commands (`\emph{…}`, `\textbf{…}`) are removed. Page ranges use a plain hyphen (`45--67` → `45-67`). In other fields `--` and `---` become en and em dashes (e.g. `Smith--Waterman`), and ` `` ` / `''` become curly quotes.
- All given names after the first now go into the middle name, instead of only the second one.

### Changed
- The conversion logic moved out of `CommandButton1_Click` into functions that do not need Word (`BibTexToSourceXml`, `UrlToSourceXml`, …), so it can be tested. Replace the whole code of your form with the new `BibToWord.vba`. The form itself (`xmlSource` text box, `CommandButton1`) is unchanged.

### Known limitations
- One field per line: a value that spans several lines (e.g. a long abstract) is not read.
- Author names must be written `Last, First Middle`, as Google Scholar and most exports do. `First Last` is stored as a last name.
- Numeric access dates like `05/06/2023` are read day first. A date is read month first only when the second number can't be a month (e.g. `05/31/2023`).
- A web site source has no page title. Add one in Word's *Manage Sources* if you want it.

## 1.0.0
- First version: converts `@article`, `@book`, `@inproceedings`, `@misc` and `@techreport` entries (title, year, volume, pages, number, journal, booktitle, publisher, organization, institution, authors) into a Word source and inserts a citation.
