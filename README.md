# CSV & Excel Merger (Custom PHP)

A browser-based PHP tool that accepts two CSV/XLSX files, merges rows by matching header names, removes exact duplicate rows, and downloads an XLSX result.

## Requirements
- PHP 8.2+
- Composer
- PHP extensions required by PhpSpreadsheet (including `zip`, `xml`, `xmlreader`, `xmlwriter`, `mbstring`, and `gd` as applicable)

## Install
1. Upload this folder to a PHP-enabled web server.
2. From the folder, run: `composer install --no-dev`
3. Ensure PHP can write to the system temporary directory.
4. Open `index.php` in a browser.

## Behaviour
- First row in each file is treated as the header row.
- Header names are trimmed and matched case-sensitively.
- File 1 column order is preserved; columns unique to File 2 are appended.
- Rows are appended from File 1, then File 2.
- Exact duplicates across all output columns are removed; the first occurrence is retained.
- Completely blank data rows are skipped.
- Output is always `.xlsx`.
- Upload limit is 20 MB per file (adjust `MAX_FILE_BYTES` if required).

## Production notes
Use HTTPS, set appropriate PHP `upload_max_filesize` and `post_max_size`, and consider adding authentication/rate limiting if the tool is not intended for public use. The temporary output is deleted after download.
