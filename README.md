# BibTeX to Word Bibliography Converter

This VBA macro facilitates the conversion of BibTeX-formatted references into Microsoft Word's bibliography format. By parsing BibTeX entries, it generates the corresponding XML structure and integrates the sources directly into your Word document.

## Features

- **BibTeX Parsing:** Processes various BibTeX entry types, including `@book`, `@article`, `@inproceedings`, and more.
- **Field Extraction:** Extracts essential fields such as title, year, volume, pages, and authors.
- **Author Handling:** Supports multiple authors, parsing their names into first, middle, and last components.
- **Word Integration:** Adds the converted sources to the document's bibliography and inserts citations at the current cursor position.
- **URL, DOI and Access Date:** Reads `url`, `doi`, `howpublished = {\url{...}}`, `urldate` / `accessed` and "Accessed ..." notes, keeping only year and month of the access date.
- **Special Characters and Languages:** Escapes `&`, `<` and `>`, and turns LaTeX accents such as `{\"u}`, `\'e` or `{\ss}` into real letters (German, French, Italian, Spanish, Nordic, Polish, Czech, ...).
- **Several Entries at Once:** Paste a whole `.bib` file; every entry is added and cited at the cursor, one after another.
- **Web Sites from a URL:** Paste only a URL to create a web site source with the site name (main domain) as corporate author, the current year and the current month and year as access date.

## Usage Instructions

1. **Prepare BibTeX Data:** Ensure your BibTeX entries are correctly formatted and accessible.
2. **Execute the Macro:** Run the `CommandButton1_Click` subroutine in your VBA environment.
3. **Review the Output:** The macro will add the parsed sources to your Word document's bibliography and insert citations where applicable.

## Limitations

- **One Field per Line:** A field value that spans several lines is not read.
- **Author Format:** Author names must be written `Last, First Middle`.

See [CHANGELOG.md](CHANGELOG.md) for all changes.

## Testing

`tests\Run-Tests.ps1` checks the conversion against the BibTeX samples in `tests\fixtures` without opening the VBA editor. Add `-Word` to also add each result to a hidden Word document and check that Word accepts and cites it. Close Word first: the script restores Word's master source list afterwards.

```powershell
powershell -ExecutionPolicy Bypass -File .\tests\Run-Tests.ps1 -Word
```

## Contribution

Contributions to enhance the macro's functionality, such as adding support for special characters and additional languages, are welcome. Please feel free to update and improve the code.

