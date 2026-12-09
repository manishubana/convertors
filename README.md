# Convertors

A small Windows desktop app with a modular conversion engine. The first converter turns Word files into PDFs, keeping the original filename and saving beside the source. Documents stay on your computer.

## Run

Requires Windows 10/11, Windows PowerShell 5.1 (included with Windows), and installed, activated Microsoft Word desktop. No Python, Node.js, or additional packages are needed. Open Word once to finish any first-run setup, then double-click **Start.cmd**.

1. Click **Browse files...** and select between one and five documents.
2. Click **Convert to PDF**.
3. Watch the percentage and individual file results. Find each PDF in its original folder: `C:\Documents\Report.docx` becomes `C:\Documents\Report.pdf`.

Supports Word documents and templates (`.doc`, `.docx`, `.docm`, `.dot`, `.dotx`, `.dotm`), plus `.rtf`, `.odt`, Word-compatible `.xml`, and `.wbk` backups that your Word installation can open. Arbitrary XML, encrypted/password-protected documents, damaged files, and formats requiring unavailable legacy import filters may fail; errors appear beside each file and the remaining files continue. Files opened in Protected View or restricted by organizational policy may require manual intervention in Word.

Existing PDFs are never overwritten. Move an existing PDF before retrying. Two inputs with the same basename in the same folder are rejected together because both would produce the same PDF. Source documents open read-only, macros are disabled, and no changes are saved back to them.

If Word stops reporting progress for five minutes, the app stops the conversion worker and shows a helpful error. Word may remain open and an unfinished `.convertors-*.pdf` temporary file may remain beside the source; the destination PDF is never replaced with a partial export. Finish Word activation and dismiss document prompts before retrying. The five-minute limit also applies to exceptionally large documents.

The percentage reflects completed conversion stages across the batch: starting Word, opening, exporting, saving, and processing each file. Word does not expose a continuous PDF export percentage, so progress can pause while a large document exports. 100% means the batch has finished processing; check each row for success or failure.

## Structure and extension

- `src/App.ps1`: file picker, result list, progress, and worker monitoring; the UI stays responsive while Word works.
- `src/Worker.ps1`: isolated STA PowerShell process with serialized requests and progress events, allowing stalled Office calls to time out.
- `src/Core.psm1`: shared batch validation, filename rules, event reporting, and per-file error isolation.
- `src/Registry.psd1`: converter names, supported inputs, output extensions, and module paths.
- `src/Converters/WordToPdf.psm1`: Word COM automation and PDF output. Temporary output is moved into place only after export completes; a failure does not leave a partial destination PDF.

To add a converter, create a module exporting `Export-Document -Source <path> -Destination <path> -OnProgress <scriptblock>` and add a registry entry. Call the callback with a percentage from 0 to 100 and a brief stage message. Throw on failure. Keep UI code out of converters. The picker discovers entries automatically; changing the conversion type clears the previous selection.

Word document opening options follow [Microsoft's Documents.Open reference](https://learn.microsoft.com/en-us/office/vba/api/word.documents.open). This initial version is Windows-only and uses Word for formatting fidelity.

## Verification

Run from the repository folder:

```powershell
powershell -NoProfile -STA -File tests\Test-Core.ps1
powershell -NoProfile -STA -File src\App.ps1 -SmokeTest
powershell -NoProfile -STA -File tests\Test-WordOpen.ps1
powershell -NoProfile -STA -File tests\Test-WordIntegration.ps1
```

The integration check creates sample documents under `tests/artifacts`, converts actual Word formats, checks PDF signatures, verifies source preservation and overwrite protection, and exercises the background batch worker. It requires Microsoft Word.

`Test-WordOpen.ps1` is a focused real-Word regression for document opening: it creates an RTF sample directly, opens it through the production code, checks read-only access, and closes Word. This covers the null-reference failure caused by passing `Type.Missing` through the PowerShell COM binder. Add `-Export` to also attempt PDF export; export still requires a working Word installation.

Initial development checks: core tests, the real child-process protocol with a fake converter, PowerShell parsing, and UI launch/render passed. Live Word integration is not verified on the development computer because Word reports an expired Microsoft 365 subscription and blocks automation. Run the integration test with an activated Word installation before relying on production document conversion.

The real-Word document-opening regression also passes after replacing missing optional arguments with concrete COM values. Full PDF export remains unverified on this computer.
