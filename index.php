<?php
/**
 * CSV / XLSX Merger
 * Requirements: PHP 8.2+, Composer, PhpSpreadsheet
 */
declare(strict_types=1);
session_start();

require __DIR__ . '/vendor/autoload.php';

use PhpOffice\PhpSpreadsheet\IOFactory;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;

const MAX_FILE_BYTES = 20 * 1024 * 1024; // 20 MB per file

if (empty($_SESSION['csrf_token'])) {
    $_SESSION['csrf_token'] = bin2hex(random_bytes(32));
}

function h(string $value): string {
    return htmlspecialchars($value, ENT_QUOTES | ENT_SUBSTITUTE, 'UTF-8');
}

function readUpload(array $file): array {
    if (($file['error'] ?? UPLOAD_ERR_NO_FILE) !== UPLOAD_ERR_OK) {
        throw new RuntimeException('Upload failed. Please select both files again.');
    }
    if (($file['size'] ?? 0) > MAX_FILE_BYTES) {
        throw new RuntimeException('Each file must be 20 MB or smaller.');
    }
    $extension = strtolower(pathinfo((string)$file['name'], PATHINFO_EXTENSION));
    if (!in_array($extension, ['csv', 'xlsx'], true)) {
        throw new RuntimeException('Only CSV and XLSX files are supported.');
    }
    $readerType = IOFactory::identify($file['tmp_name']);
    if (($extension === 'csv' && $readerType !== 'Csv') || ($extension === 'xlsx' && $readerType !== 'Xlsx')) {
        throw new RuntimeException('The file content does not match its extension, or the file is invalid.');
    }

    $reader = IOFactory::createReader($readerType);
    $reader->setReadDataOnly(true);
    $book = $reader->load($file['tmp_name']);
    $sheet = $book->getActiveSheet();
    $rows = $sheet->toArray(null, true, true, false);
    $book->disconnectWorksheets();
    unset($book);

    if (!$rows || count($rows) < 1) {
        throw new RuntimeException('One of the uploaded files is empty.');
    }
    $headers = array_map(static fn($v) => trim((string)($v ?? '')), array_shift($rows));
    if (!$headers || in_array('', $headers, true)) {
        throw new RuntimeException('The first row of each file must contain non-empty column headers.');
    }
    if (count(array_unique($headers)) !== count($headers)) {
        throw new RuntimeException('Duplicate column names were found in a file. Please make each header unique.');
    }
    return [$headers, $rows];
}

$error = '';
$stats = null;
if ($_SERVER['REQUEST_METHOD'] === 'POST') {
    try {
        if (!hash_equals($_SESSION['csrf_token'], (string)($_POST['csrf_token'] ?? ''))) {
            throw new RuntimeException('Security token expired. Refresh the page and try again.');
        }
        if (!isset($_FILES['file1'], $_FILES['file2'])) {
            throw new RuntimeException('Please upload both files.');
        }
        [$headers1, $rows1] = readUpload($_FILES['file1']);
        [$headers2, $rows2] = readUpload($_FILES['file2']);

        // Keep File 1 column order; append any new columns found in File 2.
        $headers = $headers1;
        foreach ($headers2 as $header) {
            if (!in_array($header, $headers, true)) $headers[] = $header;
        }
        $headerIndex = array_flip($headers);
        $combined = [];
        $seen = [];
        $duplicateCount = 0;

        $appendRows = static function(array $sourceHeaders, array $sourceRows) use (&$combined, &$seen, &$duplicateCount, $headerIndex, $headers): void {
            foreach ($sourceRows as $sourceRow) {
                $mapped = array_fill(0, count($headers), null);
                $hasValue = false;
                foreach ($sourceHeaders as $i => $header) {
                    $value = $sourceRow[$i] ?? null;
                    if ($value !== null && $value !== '') $hasValue = true;
                    $mapped[$headerIndex[$header]] = $value;
                }
                if (!$hasValue) continue; // Ignore completely blank rows.

                // Exact-row deduplication across all merged columns.
                $key = json_encode($mapped, JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES | JSON_PARTIAL_OUTPUT_ON_ERROR);
                if (isset($seen[$key])) {
                    $duplicateCount++;
                    continue;
                }
                $seen[$key] = true;
                $combined[] = $mapped;
            }
        };
        $appendRows($headers1, $rows1);
        $appendRows($headers2, $rows2);

        $output = new Spreadsheet();
        $sheet = $output->getActiveSheet();
        $sheet->setTitle('Merged Data');
        $sheet->fromArray($headers, null, 'A1');
        if ($combined) $sheet->fromArray($combined, null, 'A2');
        $sheet->getStyle('1:1')->getFont()->setBold(true);
        $sheet->freezePane('A2');
        foreach (range(1, count($headers)) as $col) {
            $sheet->getColumnDimensionByColumn($col)->setAutoSize(true);
        }

        $filename = 'merged-deduplicated-' . date('Ymd-His') . '.xlsx';
        $tempPath = tempnam(sys_get_temp_dir(), 'merge_');
        if ($tempPath === false) throw new RuntimeException('Could not create the output file.');
        (new Xlsx($output))->save($tempPath);
        $output->disconnectWorksheets();

        $stats = [
            'filename' => $filename,
            'path' => $tempPath,
            'file1_rows' => count($rows1),
            'file2_rows' => count($rows2),
            'merged_rows' => count($combined),
            'duplicates' => $duplicateCount,
            'columns' => count($headers),
        ];
    } catch (Throwable $e) {
        $error = $e->getMessage();
    }
}

if (isset($_GET['download'], $_SESSION['download_path'], $_SESSION['download_name'])) {
    $path = $_SESSION['download_path'];
    $name = $_SESSION['download_name'];
    if (is_file($path)) {
        header('Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        header('Content-Disposition: attachment; filename="' . basename($name) . '"');
        header('Content-Length: ' . filesize($path));
        header('X-Content-Type-Options: nosniff');
        readfile($path);
        @unlink($path);
        unset($_SESSION['download_path'], $_SESSION['download_name']);
        exit;
    }
}
if ($stats) {
    $_SESSION['download_path'] = $stats['path'];
    $_SESSION['download_name'] = $stats['filename'];
}
?>
<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>CSV & Excel Merger</title>
<style>
*{box-sizing:border-box}body{margin:0;background:#f4f6fa;color:#172033;font:15px/1.5 Arial,sans-serif}.wrap{max-width:760px;margin:50px auto;padding:0 18px}.panel{background:#fff;border:1px solid #e4e8f0;border-radius:14px;padding:28px;box-shadow:0 8px 28px rgba(20,35,60,.06)}h1{margin:0 0 8px;font-size:27px}.muted{color:#667085;margin:0 0 24px}.field{border:1px solid #d8deea;border-radius:10px;padding:16px;margin:14px 0}.field label{display:block;font-weight:700;margin-bottom:8px}.field input{width:100%}.hint{font-size:12px;color:#667085;margin-top:7px}.btn{border:0;border-radius:9px;background:#2457d6;color:white;padding:12px 20px;font-weight:700;cursor:pointer;margin-top:10px}.alert{padding:13px 15px;border-radius:9px;margin:0 0 18px}.error{background:#fff0f0;color:#a21d1d}.success{background:#edfbf2;color:#176b39}.stats{display:grid;grid-template-columns:repeat(2,1fr);gap:10px;margin:15px 0}.stat{background:#f6f8fc;padding:13px;border-radius:9px}.stat strong{display:block;font-size:21px}.small{font-size:13px;color:#667085}@media(max-width:520px){.panel{padding:20px}.wrap{margin:20px auto}.stats{grid-template-columns:1fr 1fr}}
</style>
</head>
<body><main class="wrap"><section class="panel">
<h1>CSV & Excel Merger</h1><p class="muted">Upload two CSV or XLSX files, merge their rows, and remove exact duplicates.</p>
<?php if ($error): ?><div class="alert error"><?=h($error)?></div><?php endif; ?>
<?php if ($stats): ?>
<div class="alert success">Files merged successfully. Your output is ready.</div>
<div class="stats">
<div class="stat"><strong><?=number_format($stats['file1_rows'])?></strong><span class="small">Rows in File 1</span></div>
<div class="stat"><strong><?=number_format($stats['file2_rows'])?></strong><span class="small">Rows in File 2</span></div>
<div class="stat"><strong><?=number_format($stats['merged_rows'])?></strong><span class="small">Final unique rows</span></div>
<div class="stat"><strong><?=number_format($stats['duplicates'])?></strong><span class="small">Duplicate rows removed</span></div>
</div>
<p class="small">Columns in output: <?=number_format($stats['columns'])?>. File 1 column order is retained; additional File 2 columns are appended.</p>
<a class="btn" href="?download=1" style="display:inline-block;text-decoration:none">Download merged XLSX</a>
<hr style="border:0;border-top:1px solid #e7eaf0;margin:24px 0">
<?php endif; ?>
<form method="post" enctype="multipart/form-data">
<input type="hidden" name="csrf_token" value="<?=h($_SESSION['csrf_token'])?>">
<div class="field"><label for="file1">File 1 – Main file</label><input id="file1" type="file" name="file1" accept=".csv,.xlsx" required><div class="hint">Supported formats: CSV, XLSX. Maximum 20 MB.</div></div>
<div class="field"><label for="file2">File 2 – File to merge</label><input id="file2" type="file" name="file2" accept=".csv,.xlsx" required><div class="hint">Headers are matched by name, even if their order differs.</div></div>
<button class="btn" type="submit">Merge files & remove duplicates</button>
</form>
<p class="hint" style="margin-top:20px">Duplicate rule: rows are considered duplicates only when every merged column value matches exactly. Completely blank rows are ignored.</p>
</section></main></body></html>
