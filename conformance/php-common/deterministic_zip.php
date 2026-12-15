<?php

declare(strict_types=1);

/**
 * Canonicalizes an XLSX archive into a byte-for-byte deterministic STORE-mode ZIP
 * so `kit parity check` produces identical outputs across environments and zlib versions.
 */
function canonicalize_xlsx_to_store_zip(string $srcPath, string $dstPath): void
{
    $zip = new ZipArchive();
    if ($zip->open($srcPath) !== true) {
        throw new RuntimeException("Failed to open source XLSX: {$srcPath}");
    }

    $entries = [];
    for ($i = 0; $i < $zip->numFiles; $i++) {
        $name = $zip->getNameIndex($i);
        if ($name === false) {
            continue;
        }
        $data = $zip->getFromIndex($i);
        if ($data === false) {
            throw new RuntimeException("Failed to read ZIP entry {$name}");
        }
        if ($name === 'docProps/core.xml') {
            $data = preg_replace(
                '/<dcterms:created[^>]*>[^<]*<\/dcterms:created>/',
                '<dcterms:created xsi:type="dcterms:W3CDTF">2026-01-01T00:00:00Z</dcterms:created>',
                $data
            ) ?? $data;
            $data = preg_replace(
                '/<dcterms:modified[^>]*>[^<]*<\/dcterms:modified>/',
                '<dcterms:modified xsi:type="dcterms:W3CDTF">2026-01-01T00:00:00Z</dcterms:modified>',
                $data
            ) ?? $data;
        }
        $entries[$name] = $data;
    }
    $zip->close();

    ksort($entries, SORT_STRING);

    $bytes = build_deterministic_store_zip($entries);
    $dir = dirname($dstPath);
    if (!is_dir($dir)) {
        mkdir($dir, 0777, true);
    }
    file_put_contents($dstPath, $bytes);
}

/**
 * Pure-PHP STORE-mode ZIP builder with fixed DOS timestamp (2026-01-01 00:00:00).
 *
 * @param array<string, string> $entries
 */
function build_deterministic_store_zip(array $entries): string
{
    // DOS date for 2026-01-01: ((2026 - 1980) << 9) | (1 << 5) | 1 = (46 << 9) | 32 | 1 = 23585
    $dosTime = 0x0000;
    $dosDate = ((2026 - 1980) << 9) | (1 << 5) | 1;

    $localParts = '';
    $centralDir = '';
    $offset = 0;
    $count = 0;

    foreach ($entries as $name => $data) {
        $crc = crc32($data) & 0xFFFFFFFF;
        $size = strlen($data);
        $nameLen = strlen($name);

        // Local file header
        $localHeader = pack(
            'VvvvvvVVVvv',
            0x04034B50, // signature
            20,         // version needed to extract (2.0)
            0x0800,     // UTF-8 filename flag
            0,          // compression method = STORE
            $dosTime,
            $dosDate,
            $crc,
            $size,
            $size,
            $nameLen,
            0           // extra field length
        );

        $localParts .= $localHeader . $name . $data;

        // Central directory header
        $centralHeader = pack(
            'VvvvvvvVVVvvvvvVV',
            0x02014B50, // signature
            20,         // version made by
            20,         // version needed
            0x0800,     // UTF-8 filename flag
            0,          // compression method = STORE
            $dosTime,
            $dosDate,
            $crc,
            $size,
            $size,
            $nameLen,
            0,          // extra length
            0,          // comment length
            0,          // disk number start
            0,          // internal attrs
            0,          // external attrs
            $offset
        );

        $centralDir .= $centralHeader . $name;
        $offset += strlen($localHeader) + $nameLen + $size;
        $count++;
    }

    $eocd = pack(
        'VvvvvVVv',
        0x06054B50,
        0,
        0,
        $count,
        $count,
        strlen($centralDir),
        $offset,
        0
    );

    return $localParts . $centralDir . $eocd;
}

/**
 * Extracts deterministic data-level metadata (column widths, sheet views, autoFilter,
 * mergeCells, properties, style counts) from an XLSX archive.
 *
 * @return array<string, mixed>
 */
function inspect_xlsx_metadata(string $xlsxPath): array
{
    $zip = new ZipArchive();
    if ($zip->open($xlsxPath) !== true) {
        throw new RuntimeException("Failed to open XLSX for inspection: {$xlsxPath}");
    }

    $meta = [
        'sheets' => [],
        'properties' => [],
        'has_shared_strings' => $zip->locateName('xl/sharedStrings.xml') !== false,
    ];

    $coreXml = $zip->getFromName('docProps/core.xml');
    if (is_string($coreXml)) {
        $dom = new DOMDocument();
        $dom->loadXML($coreXml);
        foreach (['title', 'subject', 'creator', 'keywords', 'description', 'category', 'lastModifiedBy'] as $prop) {
            $nodes = $dom->getElementsByTagName($prop);
            if ($nodes->length > 0) {
                $val = $nodes->item(0)?->textContent ?? '';
                if ($val !== '') {
                    $meta['properties'][$prop] = $val;
                }
            }
        }
    }

    // Read workbook.xml for sheet names & visibility
    $wbXml = $zip->getFromName('xl/workbook.xml');
    $sheetInfos = [];
    if (is_string($wbXml)) {
        $dom = new DOMDocument();
        $dom->loadXML($wbXml);
        $sheets = $dom->getElementsByTagName('sheet');
        for ($i = 0; $i < $sheets->length; $i++) {
            $el = $sheets->item($i);
            if (!$el instanceof DOMElement) {
                continue;
            }
            $state = $el->getAttribute('state');
            $sheetInfos[] = [
                'index' => $i,
                'name' => $el->getAttribute('name'),
                'visible' => $state !== 'hidden' && $state !== 'veryHidden',
            ];
        }
    }

    foreach ($sheetInfos as $idx => $info) {
        $sheetNum = $idx + 1;
        $sheetXml = $zip->getFromName("xl/worksheets/sheet{$sheetNum}.xml");
        $entry = [
            'index' => $info['index'],
            'name' => $info['name'],
            'visible' => $info['visible'],
            'cols' => [],
            'merge_cells' => [],
            'auto_filter' => null,
            'right_to_left' => false,
            'show_grid_lines' => true,
            'freeze_row' => null,
            'freeze_col' => null,
        ];
        if (is_string($sheetXml)) {
            $dom = new DOMDocument();
            $dom->loadXML($sheetXml);

            $cols = $dom->getElementsByTagName('col');
            for ($c = 0; $c < $cols->length; $c++) {
                $col = $cols->item($c);
                if (!$col instanceof DOMElement) {
                    continue;
                }
                $colEntry = [
                    'min' => (int) $col->getAttribute('min'),
                    'max' => (int) $col->getAttribute('max'),
                ];
                if ($col->hasAttribute('width')) {
                    $colEntry['width'] = round((float) $col->getAttribute('width'), 2);
                }
                if ($col->getAttribute('hidden') === '1' || $col->getAttribute('hidden') === 'true') {
                    $colEntry['hidden'] = true;
                }
                if ($col->getAttribute('collapsed') === '1' || $col->getAttribute('collapsed') === 'true') {
                    $colEntry['collapsed'] = true;
                }
                if ($col->hasAttribute('outlineLevel')) {
                    $colEntry['outline_level'] = (int) $col->getAttribute('outlineLevel');
                }
                $entry['cols'][] = $colEntry;
            }

            $merges = $dom->getElementsByTagName('mergeCell');
            for ($m = 0; $m < $merges->length; $m++) {
                $el = $merges->item($m);
                if ($el instanceof DOMElement && $el->hasAttribute('ref')) {
                    $entry['merge_cells'][] = $el->getAttribute('ref');
                }
            }

            $af = $dom->getElementsByTagName('autoFilter');
            if ($af->length > 0 && $af->item(0) instanceof DOMElement) {
                $entry['auto_filter'] = $af->item(0)->getAttribute('ref');
            }

            $sv = $dom->getElementsByTagName('sheetView');
            if ($sv->length > 0 && $sv->item(0) instanceof DOMElement) {
                $svEl = $sv->item(0);
                $entry['right_to_left'] = $svEl->getAttribute('rightToLeft') === '1' || $svEl->getAttribute('rightToLeft') === 'true';
                if ($svEl->hasAttribute('showGridLines')) {
                    $entry['show_grid_lines'] = $svEl->getAttribute('showGridLines') !== '0' && $svEl->getAttribute('showGridLines') !== 'false';
                }
                $panes = $svEl->getElementsByTagName('pane');
                if ($panes->length > 0 && $panes->item(0) instanceof DOMElement) {
                    $pane = $panes->item(0);
                    if ($pane->hasAttribute('ySplit')) {
                        $entry['freeze_row'] = (int) $pane->getAttribute('ySplit');
                    }
                    if ($pane->hasAttribute('xSplit')) {
                        $entry['freeze_col'] = (int) $pane->getAttribute('xSplit');
                    }
                }
            }
        }
        $meta['sheets'][] = $entry;
    }

    $zip->close();
    return $meta;
}

/**
 * Deterministic JSON encoder with trailing newline.
 */
function write_json_fixture(string $path, array $data): void
{
    $dir = dirname($path);
    if (!is_dir($dir)) {
        mkdir($dir, 0777, true);
    }
    $json = json_encode($data, JSON_PRETTY_PRINT | JSON_UNESCAPED_SLASHES | JSON_UNESCAPED_UNICODE | JSON_THROW_ON_ERROR);
    file_put_contents($path, $json . "\n");
}
