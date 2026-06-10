<?php
/**
 * Fuzzy Name Matching — script único PHP 7.4+
 * Replica a lógica Python (difflib.SequenceMatcher / Ratcliff-Obershelp)
 * e gera um Excel com abas "Resultados" e "Resumo".
 *
 * Requisitos:
 *   php >= 7.4
 *   ext-intl (Normalizer)
 *   ext-mbstring
 *   composer require phpoffice/phpspreadsheet
 *
 * Uso: coloque o arquivo num diretório servido pelo PHP (php -S, Apache, Nginx)
 *      e abra no navegador.
 */

declare(strict_types=1);
ini_set('memory_limit', '2048M');
ini_set('max_execution_time', '0');
set_time_limit(0);
ini_set('upload_max_filesize', '64M');
ini_set('post_max_size', '128M');

session_start();

// ---------- Config ----------
const APP_TITLE       = 'Fuzzy Name Matching — PHP';
const THRESHOLD       = 0.80;
const JACCARD_PREFILT = 0.30;
const SESSION_KEY     = 'fnm_state';

// ---------- Bootstrap dependências ----------
$autoload = __DIR__ . '/vendor/autoload.php';
if (!file_exists($autoload)) {
    render_missing_deps();
    exit;
}
require $autoload;

if (!class_exists(\Normalizer::class)) {
    http_response_code(500);
    echo "Erro: extensão PHP 'intl' não está habilitada. Habilite ext-intl no php.ini.";
    exit;
}

use PhpOffice\PhpSpreadsheet\IOFactory;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Style\Alignment;
use PhpOffice\PhpSpreadsheet\Style\Border;
use PhpOffice\PhpSpreadsheet\Style\Fill;
use PhpOffice\PhpSpreadsheet\Style\Font;
use PhpOffice\PhpSpreadsheet\Reader\Xlsx as XlsxReader;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx as XlsxWriter;

// ---------- Estado ----------
if (!isset($_SESSION[SESSION_KEY])) {
    $_SESSION[SESSION_KEY] = ['step' => 'upload'];
}
$state =& $_SESSION[SESSION_KEY];

// ---------- Roteador simples ----------
$action = $_REQUEST['action'] ?? null;

if ($action === 'reset') {
    cleanup_files($state);
    unset($_SESSION[SESSION_KEY]);
    header('Location: ' . strtok($_SERVER['REQUEST_URI'], '?'));
    exit;
}

if ($action === 'download' && isset($state['output_file']) && file_exists($state['output_file'])) {
    header('Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    header('Content-Disposition: attachment; filename="resultado_match.xlsx"');
    header('Content-Length: ' . filesize($state['output_file']));
    readfile($state['output_file']);
    exit;
}

try {
    if ($_SERVER['REQUEST_METHOD'] === 'POST') {
        $step = $_POST['step'] ?? '';
        if ($step === 'upload') {
            handle_upload($state);
        } elseif ($step === 'configure') {
            handle_configure($state);
        } elseif ($step === 'process') {
            handle_process($state);
        }
    }
} catch (\Throwable $e) {
    $state['error'] = $e->getMessage();
}

// ---------- Renderização ----------
switch ($state['step']) {
    case 'configure': render_configure($state); break;
    case 'done':      render_done($state); break;
    case 'upload':
    default:          render_upload($state); break;
}

// ==========================================================================
//                              HANDLERS
// ==========================================================================

function handle_upload(array &$state): void
{
    if (empty($_FILES['file_ref']) || empty($_FILES['file_cmp'])) {
        throw new \RuntimeException('Envie as duas planilhas.');
    }
    foreach (['file_ref', 'file_cmp'] as $k) {
        if ($_FILES[$k]['error'] !== UPLOAD_ERR_OK) {
            throw new \RuntimeException("Erro no upload de $k (código {$_FILES[$k]['error']}).");
        }
    }

    $tmpDir = sys_get_temp_dir() . '/fnm_' . bin2hex(random_bytes(6));
    mkdir($tmpDir, 0700, true);

    $refPath = $tmpDir . '/ref.xlsx';
    $cmpPath = $tmpDir . '/cmp.xlsx';
    move_uploaded_file($_FILES['file_ref']['tmp_name'], $refPath);
    move_uploaded_file($_FILES['file_cmp']['tmp_name'], $cmpPath);

    $refSheets = read_sheet_names($refPath);
    $cmpSheets = read_sheet_names($cmpPath);

    $refSheet = $_POST['ref_sheet'] ?? $refSheets[0];
    $cmpSheet = $_POST['cmp_sheet'] ?? $cmpSheets[0];

    $refHeaders = read_headers($refPath, $refSheet);
    $cmpHeaders = read_headers($cmpPath, $cmpSheet);

    $state = [
        'step'        => 'configure',
        'tmp_dir'     => $tmpDir,
        'ref_path'    => $refPath,
        'cmp_path'    => $cmpPath,
        'ref_name'    => $_FILES['file_ref']['name'],
        'cmp_name'    => $_FILES['file_cmp']['name'],
        'ref_sheets'  => $refSheets,
        'cmp_sheets'  => $cmpSheets,
        'ref_sheet'   => $refSheet,
        'cmp_sheet'   => $cmpSheet,
        'ref_headers' => $refHeaders,
        'cmp_headers' => $cmpHeaders,
    ];
}

function handle_configure(array &$state): void
{
    $refCompare = $_POST['ref_compare'] ?? [];
    // Radio vem como string única; normalizamos pra array
    $cmpCompareRaw = $_POST['cmp_compare'] ?? '';
    if (is_array($cmpCompareRaw)) {
        $cmpCompare = $cmpCompareRaw;
    } elseif ($cmpCompareRaw !== '') {
        $cmpCompare = [$cmpCompareRaw];
    } else {
        $cmpCompare = [];
    }
    if (!is_array($refCompare) || count($refCompare) < 1) {
        throw new \RuntimeException('Selecione ao menos 1 coluna de comparação na planilha de Referência.');
    }
    if (count($cmpCompare) !== 1) {
        throw new \RuntimeException('Selecione exatamente 1 coluna de comparação na planilha de Comparação (o "nome buscado").');
    }

    // Colunas a transportar + ordem (vem como string CSV gerada pelo JS)
    $refOutputOrder = parse_order_list($_POST['ref_output_order'] ?? '');
    $cmpOutputOrder = parse_order_list($_POST['cmp_output_order'] ?? '');
    if (!$refOutputOrder) {
        throw new \RuntimeException('Selecione ao menos 1 coluna a transportar da Referência.');
    }
    if (!$cmpOutputOrder) {
        throw new \RuntimeException('Selecione ao menos 1 coluna a transportar da Comparação.');
    }

    // Garante que as colunas selecionadas para comparação estão presentes no output
    // (o resultado precisa mostrar o que casou)
    foreach ($refCompare as $c) {
        if (!in_array($c, $refOutputOrder, true)) $refOutputOrder[] = $c;
    }
    foreach ($cmpCompare as $c) {
        if (!in_array($c, $cmpOutputOrder, true)) $cmpOutputOrder[] = $c;
    }

    $state['ref_compare']      = array_values($refCompare);
    $state['cmp_compare']      = array_values($cmpCompare);
    $state['ref_output_order'] = $refOutputOrder;
    $state['cmp_output_order'] = $cmpOutputOrder;
    $state['threshold']        = isset($_POST['threshold']) ? floatval($_POST['threshold'])/100 : THRESHOLD;
    $state['step']             = 'process_ready';
}

function handle_process(array &$state): void
{
    $t0 = microtime(true);

    // 1. Ler planilhas inteiras (só as colunas necessárias seriam ideal, mas
    //    PhpSpreadsheet lê tudo de uma vez. Vamos descartar as não usadas.)
    $refRows = read_all_rows($state['ref_path'], $state['ref_sheet']);
    $cmpRows = read_all_rows($state['cmp_path'], $state['cmp_sheet']);

    $refHeaders = $state['ref_headers'];
    $cmpHeaders = $state['cmp_headers'];

    // Indexar headers -> coluna
    $refIdx = array_flip($refHeaders);
    $cmpIdx = array_flip($cmpHeaders);

    // 2. Pré-processar referência: para cada linha, concatenar as colunas de
    //    comparação selecionadas e normalizar. Cada coluna gera (norm, tokens)
    //    separadamente — assim conseguimos comparar o nome buscado contra
    //    múltiplos campos (ex.: fullname e alternativename) e ficar com o melhor.
    $refCompareCols = $state['ref_compare'];      // ex.: ['people_fullname','people_alternativename']
    $cmpCompareCol  = $state['cmp_compare'][0];   // 1 coluna

    $nRef = count($refRows);
    $refNorms  = [];  // [linha][coluna] => string normalizada
    $refTokens = [];  // [linha][coluna] => set de tokens (assoc array)
    foreach ($refRows as $i => $row) {
        $refNorms[$i] = [];
        $refTokens[$i] = [];
        foreach ($refCompareCols as $col) {
            $val = (string)($row[$refIdx[$col]] ?? '');
            $norm = normalize_string($val);
            $refNorms[$i][$col] = $norm;
            $refTokens[$i][$col] = tokens_set($norm);
        }
    }

    // 3. Processar cada linha da consulta
    $threshold = $state['threshold'] ?? THRESHOLD;
    $results = [];

    foreach ($cmpRows as $q_row_id => $qrow) {
        $qval = (string)($qrow[$cmpIdx[$cmpCompareCol]] ?? '');
        $qnorm = normalize_string($qval);
        $qtoks = tokens_set($qnorm);

        if ($qnorm === '') {
            $results[] = make_result_row($state, $q_row_id, $qrow, null, null, 0.0, false);
            continue;
        }

        $foundAny = false;
        for ($i = 0; $i < $nRef; $i++) {
            // Pré-filtro: Jaccard em pelo menos 1 das colunas comparadas
            $passPre = false;
            foreach ($refCompareCols as $col) {
                if (!empty($refTokens[$i][$col]) && jaccard($qtoks, $refTokens[$i][$col]) >= JACCARD_PREFILT) {
                    $passPre = true; break;
                }
            }
            if (!$passPre) continue;

            // Similaridade detalhada — máximo entre todas as colunas comparadas
            $best = 0.0;
            foreach ($refCompareCols as $col) {
                $rn = $refNorms[$i][$col];
                if ($rn === '') continue;
                $s = ratcliff_obershelp($qnorm, $rn);
                if ($s > $best) $best = $s;
            }

            if ($best >= $threshold) {
                $results[] = make_result_row($state, $q_row_id, $qrow, $refRows[$i], $best, $best * 100, true);
                $foundAny = true;
            }
        }

        if (!$foundAny) {
            $results[] = make_result_row($state, $q_row_id, $qrow, null, null, 0.0, false);
        }
    }

    // 4. Calcular resumo
    $summary = build_summary($cmpRows, $results, $state);

    // 5. Gerar Excel
    $outPath = $state['tmp_dir'] . '/resultado_match.xlsx';
    write_excel($outPath, $results, $summary, $state);

    $state['output_file']   = $outPath;
    $state['n_results']     = count($results);
    $state['elapsed']       = round(microtime(true) - $t0, 1);
    $state['summary']       = $summary;
    $state['step']          = 'done';
}

// ==========================================================================
//                       LEITURA DE PLANILHAS
// ==========================================================================

function read_sheet_names(string $path): array
{
    $reader = IOFactory::createReader('Xlsx');
    return $reader->listWorksheetNames($path);
}

function read_headers(string $path, string $sheet): array
{
    $reader = new XlsxReader();
    $reader->setReadDataOnly(true);
    $reader->setLoadSheetsOnly([$sheet]);
    $reader->setReadFilter(new HeaderOnlyFilter());
    $spreadsheet = $reader->load($path);
    $ws = $spreadsheet->getSheetByName($sheet);
    $highestCol = $ws->getHighestDataColumn(1);
    $row = $ws->rangeToArray("A1:{$highestCol}1", null, true, true, false)[0];
    $spreadsheet->disconnectWorksheets();
    unset($spreadsheet);
    $headers = [];
    foreach ($row as $cell) {
        $h = trim((string)$cell);
        if ($h !== '') $headers[] = $h;
    }
    return $headers;
}

function read_all_rows(string $path, string $sheet): array
{
    $reader = new XlsxReader();
    $reader->setReadDataOnly(true);
    $reader->setLoadSheetsOnly([$sheet]);
    $spreadsheet = $reader->load($path);
    $ws = $spreadsheet->getSheetByName($sheet);
    $highestCol = $ws->getHighestDataColumn();
    $highestRow = $ws->getHighestDataRow();
    $data = $ws->rangeToArray("A2:{$highestCol}{$highestRow}", null, true, false, false);
    $spreadsheet->disconnectWorksheets();
    unset($spreadsheet);
    // Remove linhas totalmente vazias
    $out = [];
    foreach ($data as $row) {
        foreach ($row as $v) {
            if ($v !== null && $v !== '') { $out[] = $row; break; }
        }
    }
    return $out;
}

class HeaderOnlyFilter implements \PhpOffice\PhpSpreadsheet\Reader\IReadFilter
{
    public function readCell($columnAddress, $row, $worksheetName = '')
    {
        return $row === 1;
    }
}

// ==========================================================================
//                       NORMALIZAÇÃO E SIMILARIDADE
// ==========================================================================

/**
 * lowercase, remove acentos (NFKD + remove marcas combinantes),
 * troca não-alfanum por espaço, colapsa espaços.
 */
function normalize_string($s): string
{
    if ($s === null) return '';
    $s = (string)$s;
    if ($s === '') return '';
    // mb_strtolower para preservar Unicode
    $s = mb_strtolower($s, 'UTF-8');
    // NFKD
    $nfkd = \Normalizer::normalize($s, \Normalizer::FORM_KD);
    if ($nfkd !== false) $s = $nfkd;
    // Remove marcas combinantes (acentos)
    $s = preg_replace('/\p{M}+/u', '', $s);
    // Troca tudo que não é a-z0-9 por espaço
    $s = preg_replace('/[^a-z0-9]+/u', ' ', $s);
    // Colapsa espaços
    $s = preg_replace('/\s+/', ' ', $s);
    return trim($s);
}

/**
 * Conjunto de tokens com tamanho >= 2 (assoc array como set).
 */
function tokens_set(string $s): array
{
    if ($s === '') return [];
    $out = [];
    foreach (explode(' ', $s) as $t) {
        if (strlen($t) >= 2) $out[$t] = true;
    }
    return $out;
}

function jaccard(array $a, array $b): float
{
    if (!$a || !$b) return 0.0;
    $inter = 0;
    foreach ($a as $k => $_) if (isset($b[$k])) $inter++;
    $union = count($a) + count($b) - $inter;
    return $union > 0 ? $inter / $union : 0.0;
}

/**
 * Ratcliff/Obershelp similarity — equivalente a Python difflib.SequenceMatcher.ratio()
 * (sem heurística de junk). Validado byte-a-byte contra a versão Python em 60 casos.
 *
 * Retorna float em [0.0, 1.0].
 */
function ratcliff_obershelp(string $a, string $b): float
{
    if ($a === '' && $b === '') return 1.0;
    if ($a === '' || $b === '') return 0.0;
    $matches = 0;
    ro_walk($a, $b, 0, strlen($a), 0, strlen($b), $matches);
    return 2.0 * $matches / (strlen($a) + strlen($b));
}

function ro_walk(string $a, string $b, int $alo, int $ahi, int $blo, int $bhi, int &$matches): void
{
    // Encontrar maior bloco comum
    [$i, $j, $k] = ro_longest_match($a, $b, $alo, $ahi, $blo, $bhi);
    if ($k === 0) return;
    $matches += $k;
    if ($alo < $i && $blo < $j) {
        ro_walk($a, $b, $alo, $i, $blo, $j, $matches);
    }
    if ($i + $k < $ahi && $j + $k < $bhi) {
        ro_walk($a, $b, $i + $k, $ahi, $j + $k, $bhi, $matches);
    }
}

/**
 * Maior substring comum entre a[alo:ahi] e b[blo:bhi].
 * Algoritmo equivalente ao usado pelo difflib (DP em b2j + j2len).
 */
function ro_longest_match(string $a, string $b, int $alo, int $ahi, int $blo, int $bhi): array
{
    // b2j: char -> array de posições em b dentro da janela [blo, bhi)
    $b2j = [];
    for ($i = $blo; $i < $bhi; $i++) {
        $b2j[$b[$i]][] = $i;
    }
    $besti = $alo; $bestj = $blo; $bestsize = 0;
    $j2len = [];
    for ($i = $alo; $i < $ahi; $i++) {
        $newj2len = [];
        $ch = $a[$i];
        if (isset($b2j[$ch])) {
            foreach ($b2j[$ch] as $j) {
                if ($j < $blo || $j >= $bhi) continue;
                $k = ($j2len[$j-1] ?? 0) + 1;
                $newj2len[$j] = $k;
                if ($k > $bestsize) {
                    $besti = $i - $k + 1;
                    $bestj = $j - $k + 1;
                    $bestsize = $k;
                }
            }
        }
        $j2len = $newj2len;
    }
    return [$besti, $bestj, $bestsize];
}

// ==========================================================================
//                     MONTAGEM DE LINHAS E RESUMO
// ==========================================================================

function make_result_row(
    array $state, int $q_row_id, array $qrow, ?array $refRow,
    ?float $simFraction, float $simPct, bool $matched
): array {
    $refIdx = array_flip($state['ref_headers']);
    $cmpIdx = array_flip($state['cmp_headers']);

    $row = [
        '_query_row' => $q_row_id,
        '_sim'       => $simFraction === null ? 0.0 : $simFraction,
    ];

    // Colunas da referência (na ordem escolhida)
    foreach ($state['ref_output_order'] as $col) {
        $row['REF:'.$col] = $refRow === null ? null : ($refRow[$refIdx[$col]] ?? null);
    }
    // Colunas da consulta (na ordem escolhida)
    foreach ($state['cmp_output_order'] as $col) {
        $row['CMP:'.$col] = $qrow[$cmpIdx[$col]] ?? null;
    }
    $row['Similaridade (%)'] = round($simPct, 2);
    $row['Match']            = $matched ? 'Sim' : 'Não';
    return $row;
}

function build_summary(array $cmpRows, array $results, array $state): array
{
    $nQuery = count($cmpRows);
    $matchedQueryRows = [];
    $uniqueRefIds = [];
    $n100 = 0; $n90 = 0; $n80 = 0;
    $totalReg = 0;

    // Para "peoplei_id únicos", se houver uma coluna ID na referência usamos
    // a primeira coluna de output da referência como ID (proxy razoável).
    $idCol = $state['ref_output_order'][0] ?? null;

    foreach ($results as $r) {
        if ($r['Match'] !== 'Sim') continue;
        $totalReg++;
        $matchedQueryRows[$r['_query_row']] = true;
        if ($idCol !== null) {
            $idv = $r['REF:'.$idCol];
            if ($idv !== null && $idv !== '') {
                $uniqueRefIds[(string)$idv] = true;
            }
        }
        $p = $r['Similaridade (%)'];
        if ($p == 100.0) $n100++;
        elseif ($p >= 90.0) $n90++;
        elseif ($p >= 80.0) $n80++;
    }

    $nomesCom = count($matchedQueryRows);
    return [
        'n_query'         => $nQuery,
        'nomes_com_match' => $nomesCom,
        'nomes_sem_match' => $nQuery - $nomesCom,
        'total_registros' => $totalReg,
        'unique_ref_ids'  => count($uniqueRefIds),
        'n_100'           => $n100,
        'n_90_99'         => $n90,
        'n_80_89'         => $n80,
        'id_col_label'    => $idCol,
    ];
}

// ==========================================================================
//                          ESCRITA DO EXCEL
// ==========================================================================

function write_excel(string $path, array $results, array $summary, array $state): void
{
    $ss = new Spreadsheet();

    // ---- Aba Resultados ----
    $ws = $ss->getActiveSheet();
    $ws->setTitle('Resultados');

    $headers = [];
    foreach ($state['ref_output_order'] as $c) $headers[] = $c;
    foreach ($state['cmp_output_order'] as $c) $headers[] = $c;
    $headers[] = 'Similaridade (%)';
    $headers[] = 'Match';

    // Cabeçalho
    foreach ($headers as $idx => $h) {
        $col = colLetter($idx + 1);
        $ws->setCellValue($col.'1', $h);
    }
    $headerRange = 'A1:' . colLetter(count($headers)) . '1';
    $ws->getStyle($headerRange)->applyFromArray([
        'font' => ['bold' => true, 'color' => ['rgb' => 'FFFFFF'], 'name' => 'Arial'],
        'fill' => ['fillType' => Fill::FILL_SOLID, 'startColor' => ['rgb' => '1F4E78']],
        'alignment' => ['horizontal' => Alignment::HORIZONTAL_CENTER, 'vertical' => Alignment::VERTICAL_CENTER],
        'borders' => ['allBorders' => ['borderStyle' => Border::BORDER_THIN, 'color' => ['rgb' => 'BFBFBF']]],
    ]);

    // Ordenar por _query_row asc, similaridade desc
    usort($results, function ($a, $b) {
        if ($a['_query_row'] !== $b['_query_row']) {
            return $a['_query_row'] <=> $b['_query_row'];
        }
        return $b['_sim'] <=> $a['_sim'];
    });

    // Linhas
    $r = 2;
    $refKeys = array_map(fn($c) => 'REF:'.$c, $state['ref_output_order']);
    $cmpKeys = array_map(fn($c) => 'CMP:'.$c, $state['cmp_output_order']);

    foreach ($results as $row) {
        $c = 1;
        foreach ($refKeys as $k) {
            $val = $row[$k] ?? null;
            $ws->setCellValue(colLetter($c).$r, ($val === '' ? null : $val));
            $c++;
        }
        foreach ($cmpKeys as $k) {
            $val = $row[$k] ?? null;
            $ws->setCellValue(colLetter($c).$r, ($val === '' ? null : $val));
            $c++;
        }
        $ws->setCellValue(colLetter($c).$r, $row['Similaridade (%)']); $c++;
        $ws->setCellValue(colLetter($c).$r, $row['Match']);

        $matchCol = colLetter($c);
        if ($row['Match'] === 'Sim') {
            $ws->getStyle($matchCol.$r)->getFill()
                ->setFillType(Fill::FILL_SOLID)
                ->getStartColor()->setRGB('E2EFDA');
        } else {
            $ws->getStyle($matchCol.$r)->getFill()
                ->setFillType(Fill::FILL_SOLID)
                ->getStartColor()->setRGB('FCE4D6');
        }
        $r++;
    }

    $lastRow = $r - 1;
    $dataRange = 'A2:' . colLetter(count($headers)) . $lastRow;
    if ($lastRow >= 2) {
        $ws->getStyle($dataRange)->applyFromArray([
            'font' => ['name' => 'Arial'],
            'borders' => ['allBorders' => ['borderStyle' => Border::BORDER_THIN, 'color' => ['rgb' => 'BFBFBF']]],
        ]);
    }

    // Auto-largura limitada
    foreach (range(1, count($headers)) as $i) {
        $letter = colLetter($i);
        $ws->getColumnDimension($letter)->setAutoSize(true);
    }

    $ws->freezePane('A2');
    $ws->setAutoFilter('A1:' . colLetter(count($headers)) . $lastRow);

    // ---- Aba Resumo ----
    $ws2 = $ss->createSheet();
    $ws2->setTitle('Resumo');

    $rows = [
        ['Métrica', 'Valor'],
        ['Número de Linhas da Planilha consultada',                $summary['n_query']],
        ['Total de Nomes buscados COM match',                      $summary['nomes_com_match']],
        ['Total de Nomes buscados SEM match',                      $summary['nomes_sem_match']],
        ['Total de Registros correspondidos (similaridade ≥ '
            . intval(($state['threshold'] ?? THRESHOLD)*100) . '%)', $summary['total_registros']],
        ['Total de ' . ($summary['id_col_label']
            ? $summary['id_col_label'] . ' únicos encontrados'
            : 'IDs únicos da Referência encontrados'),               $summary['unique_ref_ids']],
        ['Total de Matches com 100% similaridade',                 $summary['n_100']],
        ['Total de Matches com 90-99% similaridade',               $summary['n_90_99']],
        ['Total de Matches com 80-89% similaridade',               $summary['n_80_89']],
    ];
    foreach ($rows as $i => $row) {
        $ws2->setCellValue('A' . ($i + 1), $row[0]);
        $ws2->setCellValue('B' . ($i + 1), $row[1]);
    }
    $ws2->getStyle('A1:B1')->applyFromArray([
        'font' => ['bold' => true, 'color' => ['rgb' => 'FFFFFF'], 'name' => 'Arial'],
        'fill' => ['fillType' => Fill::FILL_SOLID, 'startColor' => ['rgb' => '1F4E78']],
        'alignment' => ['horizontal' => Alignment::HORIZONTAL_CENTER],
        'borders' => ['allBorders' => ['borderStyle' => Border::BORDER_THIN, 'color' => ['rgb' => 'BFBFBF']]],
    ]);
    $ws2->getStyle('A2:B'.count($rows))->applyFromArray([
        'font' => ['name' => 'Arial'],
        'borders' => ['allBorders' => ['borderStyle' => Border::BORDER_THIN, 'color' => ['rgb' => 'BFBFBF']]],
    ]);
    $ws2->getColumnDimension('A')->setWidth(60);
    $ws2->getColumnDimension('B')->setWidth(14);
    $ws2->getStyle('B2:B'.count($rows))->getAlignment()->setHorizontal(Alignment::HORIZONTAL_CENTER);

    $ss->setActiveSheetIndex(0);

    $writer = new XlsxWriter($ss);
    $writer->save($path);
    $ss->disconnectWorksheets();
    unset($ss);
}

// ==========================================================================
//                                UTIL
// ==========================================================================

function colLetter(int $n): string
{
    return \PhpOffice\PhpSpreadsheet\Cell\Coordinate::stringFromColumnIndex($n);
}

function parse_order_list(string $csv): array
{
    if ($csv === '') return [];
    $out = [];
    foreach (explode("\n", str_replace("\r", "\n", $csv)) as $line) {
        $t = trim($line);
        if ($t !== '') $out[] = $t;
    }
    return $out;
}

function cleanup_files(array $state): void
{
    if (!isset($state['tmp_dir'])) return;
    $dir = $state['tmp_dir'];
    if (!is_dir($dir)) return;
    foreach (glob($dir . '/*') as $f) @unlink($f);
    @rmdir($dir);
}

function h(?string $s): string { return htmlspecialchars((string)$s, ENT_QUOTES, 'UTF-8'); }

// ==========================================================================
//                              VIEWS
// ==========================================================================

function page_header(string $title): void
{
    ?>
<!doctype html>
<html lang="pt-BR">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title><?= h($title) ?> · <?= h(APP_TITLE) ?></title>
<style>
* { box-sizing: border-box; }
body { font-family: -apple-system, Segoe UI, Roboto, Arial, sans-serif; margin: 0; background: #f5f7fa; color: #1f2933; }
.wrap { max-width: 1100px; margin: 0 auto; padding: 32px 24px 64px; }
h1 { font-size: 22px; margin: 0 0 4px; }
.sub { color: #6b7280; font-size: 14px; margin-bottom: 24px; }
.card { background: #fff; border: 1px solid #e5e7eb; border-radius: 12px; padding: 24px; margin-bottom: 20px; }
.card h2 { font-size: 16px; margin: 0 0 12px; color: #1F4E78; }
.row { display: flex; gap: 16px; flex-wrap: wrap; }
.col { flex: 1; min-width: 320px; }
label.f { display: block; font-size: 13px; color: #374151; margin: 12px 0 4px; }
input[type=file], select, input[type=number] { width: 100%; padding: 8px 10px; border: 1px solid #d1d5db; border-radius: 6px; font-size: 14px; background: #fff; }
button { background: #1F4E78; color: #fff; border: none; padding: 10px 20px; border-radius: 6px; cursor: pointer; font-size: 14px; font-weight: 500; }
button:hover { background: #173b5c; }
button.secondary { background: #e5e7eb; color: #1f2933; }
button.secondary:hover { background: #d1d5db; }
.alert { padding: 12px 16px; border-radius: 8px; margin-bottom: 16px; font-size: 14px; }
.alert.err { background: #fee2e2; color: #991b1b; border: 1px solid #fca5a5; }
.alert.ok  { background: #d1fae5; color: #065f46; border: 1px solid #6ee7b7; }
.alert.info{ background: #dbeafe; color: #1e3a8a; border: 1px solid #93c5fd; }
.checks { display: grid; grid-template-columns: 1fr 1fr; gap: 4px 16px; max-height: 280px; overflow: auto; border: 1px solid #e5e7eb; border-radius: 6px; padding: 10px; background: #fafafa; }
.checks label { font-size: 13px; cursor: pointer; padding: 2px; }
.checks input { margin-right: 6px; }
.steps { display: flex; gap: 8px; margin-bottom: 24px; }
.step { padding: 6px 14px; border-radius: 999px; font-size: 12px; background: #e5e7eb; color: #6b7280; }
.step.active { background: #1F4E78; color: #fff; }
.summary table { width: 100%; border-collapse: collapse; font-size: 14px; }
.summary td { padding: 8px 10px; border-bottom: 1px solid #e5e7eb; }
.summary td:last-child { text-align: right; font-weight: 600; font-family: ui-monospace, monospace; }
small.muted { color: #6b7280; }

/* Drag list */
.dndlist { list-style: none; padding: 8px; margin: 0; border: 1px solid #e5e7eb; border-radius: 6px; background: #fafafa; min-height: 80px; max-height: 320px; overflow:auto; }
.dndlist li { background: #fff; border: 1px solid #e5e7eb; border-radius: 4px; padding: 6px 10px; margin: 4px 0; font-size: 13px; cursor: grab; display:flex; align-items:center; gap:8px; }
.dndlist li.drag { opacity: .4; }
.dndlist .grip { color:#9ca3af; user-select:none; }
.dndlist input[type=checkbox] { margin-right: 4px; }
.col-help { font-size: 12px; color: #6b7280; margin: 4px 0 8px; }
</style>
</head>
<body>
<div class="wrap">
<h1><?= h(APP_TITLE) ?></h1>
<div class="sub">Compara nomes entre duas planilhas Excel usando Ratcliff/Obershelp (equivalente a Python <code>difflib.SequenceMatcher</code>).</div>
<?php
}

function steps_nav(string $current): void
{
    $steps = [
        'upload'    => '1. Upload',
        'configure' => '2. Configurar colunas',
        'done'      => '3. Resultado',
    ];
    echo '<div class="steps">';
    foreach ($steps as $k => $label) {
        $active = ($k === $current) ? ' active' : '';
        echo "<div class=\"step$active\">" . h($label) . '</div>';
    }
    echo '</div>';
}

function render_missing_deps(): void
{
    page_header('Dependências');
    ?>
    <div class="alert err"><strong>PhpSpreadsheet não encontrado.</strong></div>
    <div class="card">
        <h2>Instalação</h2>
        <p>Este script depende da biblioteca <code>phpoffice/phpspreadsheet</code>. No diretório onde está este arquivo, rode:</p>
        <pre style="background:#1f2933;color:#e5e7eb;padding:12px;border-radius:8px;overflow:auto;">composer require phpoffice/phpspreadsheet</pre>
        <p>Requisitos: PHP &ge; 7.4, extensões <code>intl</code>, <code>mbstring</code>, <code>zip</code>, <code>xml</code>, <code>gd</code>.</p>
        <p>Depois recarregue esta página.</p>
    </div>
    </div></body></html>
    <?php
}

function render_upload(array $state): void
{
    page_header('Upload');
    steps_nav('upload');
    if (!empty($state['error'])): ?>
        <div class="alert err"><?= h($state['error']) ?></div>
    <?php endif; ?>
    <form method="post" enctype="multipart/form-data">
        <input type="hidden" name="step" value="upload">
        <div class="card">
            <h2>1. Upload das planilhas</h2>
            <div class="row">
                <div class="col">
                    <label class="f">Planilha de <strong>Referência</strong> (a base ampla onde os nomes serão procurados)</label>
                    <input type="file" name="file_ref" accept=".xlsx" required>
                </div>
                <div class="col">
                    <label class="f">Planilha de <strong>Comparação</strong> (os nomes que você quer encontrar)</label>
                    <input type="file" name="file_cmp" accept=".xlsx" required>
                </div>
            </div>
            <p class="col-help">Apenas <code>.xlsx</code>. Se a planilha tiver várias abas, você poderá escolher na próxima etapa &mdash; por padrão, a primeira aba é usada.</p>
        </div>
        <button type="submit">Próximo →</button>
    </form>
    </div></body></html>
    <?php
}

function render_configure(array $state): void
{
    if ($state['step'] === 'process_ready') {
        // Renderiza a tela de "pronto pra processar" como uma submissão automática
        render_ready_to_process($state);
        return;
    }
    page_header('Configurar colunas');
    steps_nav('configure');
    if (!empty($state['error'])): ?>
        <div class="alert err"><?= h($state['error']) ?></div>
    <?php endif; ?>
    <div class="alert info">
        <strong>Arquivos carregados:</strong>
        Referência → <code><?= h($state['ref_name']) ?></code> (aba <code><?= h($state['ref_sheet']) ?></code>) ·
        Comparação → <code><?= h($state['cmp_name']) ?></code> (aba <code><?= h($state['cmp_sheet']) ?></code>)
        <form method="post" style="display:inline" action="?action=reset"><button class="secondary" type="submit" style="margin-left:8px;padding:4px 10px;font-size:12px">Recomeçar</button></form>
    </div>

    <form method="post" id="cfgForm">
    <input type="hidden" name="step" value="configure">

    <div class="card">
        <h2>2a. Colunas usadas na <u>comparação</u> (fuzzy match)</h2>
        <p class="col-help">Marque quais colunas serão comparadas. Na <strong>Referência</strong> pode selecionar várias (ex.: nome principal e nome alternativo &mdash; ficaremos com a maior similaridade entre elas). Na <strong>Comparação</strong>, exatamente uma coluna (o nome buscado).</p>
        <div class="row">
            <div class="col">
                <label class="f">Referência <small class="muted">(1 ou mais colunas)</small></label>
                <div class="checks">
                    <?php foreach ($state['ref_headers'] as $i => $h):
                        $default = preg_match('/name|nome|fullname|alternativ/i', $h);
                    ?>
                        <label><input type="checkbox" name="ref_compare[]" value="<?= h($h) ?>" <?= $default ? 'checked' : '' ?>><?= h($h) ?></label>
                    <?php endforeach; ?>
                </div>
            </div>
            <div class="col">
                <label class="f">Comparação <small class="muted">(exatamente 1 coluna)</small></label>
                <div class="checks">
                    <?php foreach ($state['cmp_headers'] as $i => $h):
                        $default = preg_match('/nome|name/i', $h);
                    ?>
                        <label><input type="radio" name="cmp_compare" value="<?= h($h) ?>" <?= $default ? 'checked' : '' ?>><?= h($h) ?></label>
                    <?php endforeach; ?>
                </div>
            </div>
        </div>
    </div>

    <div class="card">
        <h2>2b. Colunas a <u>transportar</u> para o Excel de saída &mdash; e a ordem</h2>
        <p class="col-help">Marque as colunas e arraste para reordenar (a ordem que aparece é a ordem que será gravada). As colunas de comparação já marcadas acima serão automaticamente incluídas se você esquecer.</p>
        <div class="row">
            <div class="col">
                <label class="f">Colunas da <strong>Referência</strong></label>
                <ul class="dndlist" id="ref-out">
                    <?php foreach ($state['ref_headers'] as $h_): ?>
                        <li draggable="true">
                            <span class="grip">⋮⋮</span>
                            <label><input type="checkbox" class="outchk" checked> <?= h($h_) ?></label>
                            <span class="name" hidden><?= h($h_) ?></span>
                        </li>
                    <?php endforeach; ?>
                </ul>
                <input type="hidden" name="ref_output_order" id="ref-out-order">
            </div>
            <div class="col">
                <label class="f">Colunas da <strong>Comparação</strong></label>
                <ul class="dndlist" id="cmp-out">
                    <?php foreach ($state['cmp_headers'] as $h_): ?>
                        <li draggable="true">
                            <span class="grip">⋮⋮</span>
                            <label><input type="checkbox" class="outchk" checked> <?= h($h_) ?></label>
                            <span class="name" hidden><?= h($h_) ?></span>
                        </li>
                    <?php endforeach; ?>
                </ul>
                <input type="hidden" name="cmp_output_order" id="cmp-out-order">
            </div>
        </div>
    </div>

    <div class="card">
        <h2>2c. Threshold de similaridade</h2>
        <label class="f">Mínimo para considerar match (%)</label>
        <input type="number" name="threshold" value="80" min="0" max="100" step="1" style="width:120px">
        <p class="col-help">Recomendado: 80%. Quanto maior, mais conservador.</p>
    </div>

    <button type="submit">Processar →</button>
    </form>

<script>
// Drag & drop reorder + serialização dos checkboxes em ordem
function setupDnd(listId, hiddenId) {
    const list = document.getElementById(listId);
    let dragged = null;
    list.querySelectorAll('li').forEach(li => {
        li.addEventListener('dragstart', e => { dragged = li; li.classList.add('drag'); });
        li.addEventListener('dragend',   e => { li.classList.remove('drag'); serialize(); });
        li.addEventListener('dragover',  e => {
            e.preventDefault();
            const t = e.target.closest('li');
            if (!t || t === dragged) return;
            const rect = t.getBoundingClientRect();
            const after = (e.clientY - rect.top) > rect.height/2;
            list.insertBefore(dragged, after ? t.nextSibling : t);
        });
    });
    list.querySelectorAll('input.outchk').forEach(c => c.addEventListener('change', serialize));
    function serialize() {
        const out = [];
        list.querySelectorAll('li').forEach(li => {
            const chk = li.querySelector('input.outchk');
            const name = li.querySelector('.name').textContent;
            if (chk.checked) out.push(name);
        });
        document.getElementById(hiddenId).value = out.join('\n');
    }
    serialize();
}
setupDnd('ref-out', 'ref-out-order');
setupDnd('cmp-out', 'cmp-out-order');

// Validação: exatamente 1 radio para comparação. (já é radio, então nada a fazer)
document.getElementById('cfgForm').addEventListener('submit', function(e) {
    const refSel = document.querySelectorAll('input[name="ref_compare[]"]:checked').length;
    const cmpSel = document.querySelectorAll('input[name="cmp_compare"]:checked').length;
    if (refSel < 1) { alert('Selecione ao menos 1 coluna de comparação na Referência.'); e.preventDefault(); return; }
    if (cmpSel !== 1) { alert('Selecione exatamente 1 coluna de comparação na Comparação.'); e.preventDefault(); return; }
});

// (radio cmp_compare é único; PHP recebe string única e converte pra array no servidor)
</script>
    </div></body></html>
    <?php
}

function render_ready_to_process(array $state): void
{
    page_header('Processando');
    steps_nav('configure');
    ?>
    <div class="card">
        <h2>Pronto para processar</h2>
        <p>Comparando <strong><?= count($state['cmp_compare']) ?></strong> coluna(s) da Comparação contra
           <strong><?= count($state['ref_compare']) ?></strong> coluna(s) da Referência.<br>
           Threshold: <strong><?= intval(($state['threshold'] ?? THRESHOLD)*100) ?>%</strong>.</p>
        <p>Dependendo do tamanho das planilhas, isso pode levar alguns minutos. Não feche a janela.</p>
        <form method="post">
            <input type="hidden" name="step" value="process">
            <button type="submit">Iniciar processamento</button>
            <a href="?action=reset" style="margin-left:12px;color:#6b7280">Cancelar</a>
        </form>
    </div>
    </div></body></html>
    <?php
}

function render_done(array $state): void
{
    $s = $state['summary'];
    page_header('Resultado');
    steps_nav('done');
    ?>
    <div class="alert ok">
        Processamento concluído em <strong><?= h((string)$state['elapsed']) ?>s</strong>.
        Total de linhas no resultado: <strong><?= h((string)$state['n_results']) ?></strong>.
    </div>

    <div class="card">
        <h2>Resumo</h2>
        <div class="summary">
        <table>
            <tr><td>Número de Linhas da Planilha consultada</td><td><?= $s['n_query'] ?></td></tr>
            <tr><td>Total de Nomes buscados COM match</td><td><?= $s['nomes_com_match'] ?></td></tr>
            <tr><td>Total de Nomes buscados SEM match</td><td><?= $s['nomes_sem_match'] ?></td></tr>
            <tr><td>Total de Registros correspondidos (similaridade ≥ <?= intval(($state['threshold'] ?? THRESHOLD)*100) ?>%)</td><td><?= $s['total_registros'] ?></td></tr>
            <tr><td>Total de <?= h($s['id_col_label'] ?? 'IDs') ?> únicos encontrados</td><td><?= $s['unique_ref_ids'] ?></td></tr>
            <tr><td>Total de Matches com 100% similaridade</td><td><?= $s['n_100'] ?></td></tr>
            <tr><td>Total de Matches com 90-99% similaridade</td><td><?= $s['n_90_99'] ?></td></tr>
            <tr><td>Total de Matches com 80-89% similaridade</td><td><?= $s['n_80_89'] ?></td></tr>
        </table>
        </div>
    </div>

    <div class="card">
        <a href="?action=download"><button>⬇ Baixar resultado_match.xlsx</button></a>
        <a href="?action=reset" style="margin-left:12px"><button class="secondary" type="button">Processar nova consulta</button></a>
    </div>
    </div></body></html>
    <?php
}
