<?php


use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Style\Alignment;
use PhpOffice\PhpSpreadsheet\Style\Fill;
use PhpOffice\PhpSpreadsheet\Worksheet\Worksheet;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;

class RegistryGenerator
{
    public string $db_database;
    public string $db_schema;
    public array $db_tables;
    private PDO $pdo;
    private Spreadsheet $spreadsheet;
    private Worksheet $sheet;
    private array $existingData;
    private array $descriptions;

    public function __construct(PDO $pdo, string $db_database, string $schema, array $db_tables)
    {
        $this->pdo = $pdo;
        $this->pdo->setAttribute(PDO::ATTR_CASE, PDO::CASE_LOWER);
        $this->db_database = $db_database;
        $this->db_schema = $schema;
        $this->db_tables = $db_tables;
        if (file_exists("/var/www/html/outputs/$this->db_database.xlsx")) {
            // Créer une copie avec un nom contenant un timestamp
            $timestamp = date('Y-m-d_H-i-s');
            $backupPath = "/var/www/html/outputs/{$this->db_database}_{$timestamp}.xlsx";
            copy("/var/www/html/outputs/$this->db_database.xlsx", $backupPath);
        }
        $this->descriptions = $this->loadDescriptions();
        $this->existingData = $this->loadExistingData();
        $this->spreadsheet = new Spreadsheet();
        $this->sheet = $this->spreadsheet->getActiveSheet();
    }

    private function loadDescriptions(): array
    {
        $filePath = __DIR__ . '/../assets/descriptions.json';

        if (!file_exists($filePath)) {
            return []; // Retourne tableau vide si le fichier n'existe pas
        }

        $json = file_get_contents($filePath);
        $data = json_decode($json, true);

        if (json_last_error() !== JSON_ERROR_NONE) {
            // Erreur de parsing JSON
            return [];
        }

        return $data ?? [];
    }

    /**
     * Charge les données du fichier Excel existant
     */
    private function loadExistingData(): array
    {
        $existingData = [];

        if (!file_exists("/var/www/html/outputs/$this->db_database.xlsx")) {
            return $existingData;
        }

        try {
            $reader = new \PhpOffice\PhpSpreadsheet\Reader\Xlsx();
            $reader->setReadDataOnly(true); // Optimisation mémoire

            $existingSpreadsheet = $reader->load("/var/www/html/outputs/$this->db_database.xlsx");
            $existingSheet = $existingSpreadsheet->getActiveSheet();
            $highestRow = $existingSheet->getHighestRow();

            // Parcourt les lignes à partir de la ligne 4 (données)
            for ($row = 4; $row <= $highestRow; $row++) {
                $key = $existingSheet->getCell("A{$row}")->getValue();
                $technicalName = $existingSheet->getCell("B{$row}")->getValue();

                // Ignore les lignes vides ou les lignes de titre de table
                if (empty($key)) {
                    continue;
                }

                // Stocke toutes les données de la ligne indexées par la clé unique
                $existingData[$key] = [
                    'key' => $key,
                    'technical_name' => $technicalName,
                    'label' => $existingSheet->getCell("C{$row}")->getValue(),
                    'legal_base' => $existingSheet->getCell("D{$row}")->getValue(),
                    'category' => $existingSheet->getCell("E{$row}")->getValue(),
                    'usage' => $existingSheet->getCell("F{$row}")->getValue(),
                    'recipients' => $existingSheet->getCell("G{$row}")->getValue(),
                    'retention' => $existingSheet->getCell("H{$row}")->getValue(),
                    'security' => $existingSheet->getCell("I{$row}")->getValue(),
                    'risk' => $existingSheet->getCell("J{$row}")->getValue(),
                    'comment_manager' => $existingSheet->getCell("K{$row}")->getValue(),
                    'comment_dpo' => $existingSheet->getCell("L{$row}")->getValue(),
                ];
            }
            // Libère la mémoire
            $existingSpreadsheet->disconnectWorksheets();
            unset($existingSpreadsheet);
            gc_collect_cycles();

        } catch (Exception $e) {
            // Fichier corrompu ou erreur de lecture - retourne tableau vide
        }

        return $existingData;
    }

    /**
     * Génère l'en-tête du document (titre + colonnes)
     */
    public function generateHeader(): void
    {
        // Titre fusionné sur 2 lignes
        $this->sheet->mergeCells('A1:L2');
        $this->sheet->setCellValue('A1', $this->descriptions['registry_title']);
        $this->sheet->getStyle('A1:L2')->applyFromArray([
            'font' => [
                'bold' => true,
                'size' => $this->descriptions['properties']['header']['fontSize'],
                'color' => ['rgb' => $this->descriptions['properties']['header']['fontColor']]
            ],
            'fill' => [
                'fillType' => Fill::FILL_SOLID,
                'startColor' => ['rgb' => $this->descriptions['properties']['header']['fillColor']]
            ],
            'alignment' => [
                'horizontal' => Alignment::HORIZONTAL_CENTER,
                'vertical' => Alignment::VERTICAL_CENTER
            ]
        ]);

        $this->sheet->getRowDimension(1)->setRowHeight(25);
        $this->sheet->getRowDimension(2)->setRowHeight(25);

        // En-têtes des colonnes
        $headers = [
            $this->descriptions['columns_title']['key'],
            $this->descriptions['columns_title']['technical_name'],
            $this->descriptions['columns_title']['label'],
            $this->descriptions['columns_title']['legal_base'],
            $this->descriptions['columns_title']['categories'],
            $this->descriptions['columns_title']['usage'],
            $this->descriptions['columns_title']['recipients'],
            $this->descriptions['columns_title']['retention'],
            $this->descriptions['columns_title']['security'],
            $this->descriptions['columns_title']['risk'],
            $this->descriptions['columns_title']['commentary_resp'],
            $this->descriptions['columns_title']['commentary_dpo']
        ];
        $this->sheet->fromArray($headers, NULL, 'A3');

        $this->sheet->getStyle('A3:L3')->applyFromArray([
            'font' => [
                'bold' => true,
                'size' => $this->descriptions['properties']['header1']['fontSize'],
                'color' => ['rgb' => $this->descriptions['properties']['header1']['fontColor']]
            ],
            'fill' => [
                'fillType' => Fill::FILL_SOLID,
                'startColor' => ['rgb' => $this->descriptions['properties']['header1']['fillColor']]
            ],
            'alignment' => ['horizontal' => Alignment::HORIZONTAL_CENTER]
        ]);
    }

    /**
     * Génère les données de la table (tables + colonnes)
     */
    public function generateTable(): void
    {
        $query = $this->pdo->query("
            SELECT
                t.table_name,
                c.column_name,
                c.data_type,
                c.character_maximum_length,
                c.is_nullable
            FROM information_schema.tables t
            JOIN information_schema.columns c ON t.table_name = c.table_name
            WHERE t.table_schema = '$this->db_schema'
            ORDER BY t.table_name, c.ordinal_position
        ");

        $row = 4;
        $currentTable = null;

        while ($data = $query->fetch(PDO::FETCH_ASSOC)) {
            if (in_array($data['table_name'], $this->db_tables)) {
                if ($data['table_name'] !== $currentTable) {
                    $tableTitleKey = $this->generateUniqueKey($data['table_name'], '');
                    $this->sheet->mergeCells("B{$row}:L{$row}");
                    $tableKey = isset($this->existingData[$tableTitleKey]) ? $this->existingData[$tableTitleKey]['key'] : $tableTitleKey;
                    $this->sheet->setCellValue("A{$row}", $tableKey);
                    $tableTitle = isset($this->existingData[$tableTitleKey]) ? $this->existingData[$tableTitleKey]['technical_name'] : $data['table_name'] . ' : ';
                    $this->sheet->setCellValue("B{$row}", $tableTitle);
                    $this->sheet->getStyle("B{$row}:L{$row}")->applyFromArray([
                        'font' => ['bold' => true],
                        'fill' => ['fillType' => Fill::FILL_SOLID, 'startColor' => ['rgb' => 'D9E1F2']],
                        'alignment' => ['horizontal' => Alignment::HORIZONTAL_LEFT]
                    ]);
                    $currentTable = $data['table_name'];
                    $row++;
                }

                $uniqueKey = $this->generateUniqueKey($data['table_name'], $data['column_name']);

                // Si la ligne existe déjà, restaure toutes ses données
                if (isset($this->existingData[$uniqueKey])) {
                    $this->sheet->setCellValue("A{$row}", $this->existingData[$uniqueKey]['key']);
                    $this->sheet->setCellValue("B{$row}", $this->existingData[$uniqueKey]['technical_name']);
                    $this->sheet->setCellValue("C{$row}", $this->existingData[$uniqueKey]['label']);
                    $this->sheet->setCellValue("D{$row}", $this->existingData[$uniqueKey]['legal_base']);
                    $this->sheet->setCellValue("E{$row}", $this->existingData[$uniqueKey]['category']);
                    $this->sheet->setCellValue("F{$row}", $this->existingData[$uniqueKey]['usage']);
                    $this->sheet->setCellValue("G{$row}", $this->existingData[$uniqueKey]['recipients']);
                    $this->sheet->setCellValue("H{$row}", $this->existingData[$uniqueKey]['retention']);
                    $this->sheet->setCellValue("I{$row}", $this->existingData[$uniqueKey]['security']);
                    $this->sheet->setCellValue("J{$row}", $this->existingData[$uniqueKey]['risk']);
                    $this->sheet->setCellValue("K{$row}", $this->existingData[$uniqueKey]['comment_manager']);
                    $this->sheet->setCellValue("L{$row}", $this->existingData[$uniqueKey]['comment_dpo']);
                } else {
                    // Nouvelle ligne : initialise uniquement la clé et le nom technique
                    $this->sheet->setCellValue("A{$row}", $uniqueKey);
                    $this->sheet->setCellValue("B{$row}", $data['column_name']);
                }
                foreach (['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L'] as $colLetter) {
                    $this->sheet->getStyle("{$colLetter}{$row}")->applyFromArray([
                        'alignment' => [
                            'vertical' => Alignment::VERTICAL_CENTER
                        ]
                    ]);
                }

                $row++;
            }
        }
    }

    /**
     * Génère une clé unique pour une colonne (MD5 tronqué)
     */
    private function generateUniqueKey(string $tableName, string $columnName): string
    {
        return strtoupper(substr(md5($tableName . '.' . $columnName), 0, 8));
    }

    /**
     * Ajuste automatiquement la largeur des colonnes
     */
    public function autoSizeColumns(): void
    {
        foreach (['B', 'D'] as $col) {
            $this->setExactColumnWidth($col);
        }
        foreach (['C', 'D', 'E', 'F', 'G', 'H', 'I'] as $col) {
            $this->setExactWrappedColumn($col);
        }
        foreach (['K', 'L'] as $col) {
            $this->sheet->getColumnDimension($col)->setWidth(50);
        }

        $this->sheet->getColumnDimension('A')->setWidth(1);
    }

    private function setExactColumnWidth(string $col): void
    {
        $maxLength = 0;
        $highestRow = $this->sheet->getHighestRow();

        for ($row = 1; $row <= $highestRow; $row++) {
            if (!$this->isBtoLMerged($this->sheet, $row)) {
                $value = $this->sheet->getCell("{$col}{$row}")->getValue();
                if ($value !== null) {
                    $length = mb_strlen((string)$value);
                    if ($length > $maxLength) {
                        $maxLength = $length;
                    }
                }
            }
        }

        $width = $maxLength * 0.93;
        $this->sheet->getColumnDimension($col)->setWidth($width);
    }

    function isBtoLMerged(Worksheet $sheet, int $row): bool
    {
        $searchRange = "B{$row}:L{$row}";

        foreach ($sheet->getMergeCells() as $mergeRange) {
            if ($mergeRange === $searchRange) {
                return true;
            }
        }
        return false;
    }

    private function setExactWrappedColumn(string $col): void
    {
        $highestRow = $this->sheet->getHighestRow();

        for ($row = 1; $row <= $highestRow; $row++) {
            $this->sheet->getStyle("{$col}{$row}")->applyFromArray([
                'alignment' => [
                    'wrapText' => true,
                    'vertical' => Alignment::VERTICAL_CENTER
                ]
            ]);
        }

        $this->sheet->getColumnDimension($col)->setWidth(30);
    }

    /**
     * Sauvegarde le fichier Excel
     */
    public function save(): void
    {
        $writer = new Xlsx($this->spreadsheet);
        $writer->save("/var/www/html/outputs/$this->db_database.xlsx");
        chmod("/var/www/html/outputs/$this->db_database.xlsx", 0777);
    }

    /**
     * Applique les couleurs conditionnelles sur la colonne Risque
     */
    public function applyRiskColors(): void
    {
        $highestRow = $this->sheet->getHighestRow();

        $conditionalStyles = [];
        foreach ($this->descriptions['risks_levels']['properties'] as $key => $risk) {
            $conditionalStyles[] = ['value' => $risk['value'], 'color' => $risk['color']];
        }

        foreach ($conditionalStyles as $style) {
            $conditional = new \PhpOffice\PhpSpreadsheet\Style\Conditional();
            $conditional->setConditionType(\PhpOffice\PhpSpreadsheet\Style\Conditional::CONDITION_CELLIS);
            $conditional->setOperatorType(\PhpOffice\PhpSpreadsheet\Style\Conditional::OPERATOR_EQUAL);
            $conditional->addCondition($style['value']);
            $conditional->getStyle()->applyFromArray([
                'fill' => [
                    'fillType' => Fill::FILL_SOLID,
                    'startColor' => ['rgb' => $style['color']]
                ]
            ]);

            $conditionalRange = "J4:J{$highestRow}";
            $conditionalStylesArray = $this->sheet->getStyle($conditionalRange)->getConditionalStyles();
            $conditionalStylesArray[] = $conditional;
            $this->sheet->getStyle($conditionalRange)->setConditionalStyles($conditionalStylesArray);
        }
    }

    /**
     * Centre les colonnes Clé et Risque
     */
    public function formatColumns(): void
    {
        $highestRow = $this->sheet->getHighestRow();

        foreach (['A', 'J'] as $col) {
            $this->sheet->getStyle("{$col}4:{$col}{$highestRow}")->applyFromArray([
                'alignment' => [
                    'horizontal' => Alignment::HORIZONTAL_CENTER,
                    'vertical' => Alignment::VERTICAL_CENTER
                ]
            ]);
        }
    }

    /**
     * Ajoute une liste déroulante sur la colonne Catégorie
     */
    public function addCategoryDropdown(): void
    {
        $highestRow = $this->sheet->getHighestRow();

        $categories = [];
        foreach ($this->descriptions['categories']['list'] as $cat) {
            $categories[] = $cat['title'];
        }

        $validation = $this->sheet->getCell("E4")->getDataValidation();
        $validation->setType(\PhpOffice\PhpSpreadsheet\Cell\DataValidation::TYPE_LIST);
        $validation->setErrorStyle(\PhpOffice\PhpSpreadsheet\Cell\DataValidation::STYLE_INFORMATION);
        $validation->setAllowBlank(true);
        $validation->setShowInputMessage(true);
        $validation->setShowErrorMessage(true);
        $validation->setShowDropDown(true);
        $validation->setErrorTitle($this->descriptions['error']);
        $validation->setError($this->descriptions['categories']['error']);
        $validation->setPromptTitle($this->descriptions['category']);
        $validation->setPrompt($this->descriptions['categories']['select']);
        $validation->setFormula1('"' . implode(',', $categories) . '"');

        // Applique la validation sur toute la colonne
        $this->sheet->setDataValidation("E4:E{$highestRow}", $validation);
    }

    /**
     * Ajoute une liste déroulante sur la colonne Bases légales
     */
    public function addLegalBasesDropdown(): void
    {
        $highestRow = $this->sheet->getHighestRow();

        $legals = [];
        foreach ($this->descriptions['legal_bases']['list'] as $leg) {
            $legals[] = $leg['title'];
        }

        $validation = $this->sheet->getCell("D4")->getDataValidation();
        $validation->setType(\PhpOffice\PhpSpreadsheet\Cell\DataValidation::TYPE_LIST);
        $validation->setErrorStyle(\PhpOffice\PhpSpreadsheet\Cell\DataValidation::STYLE_INFORMATION);
        $validation->setAllowBlank(true);
        $validation->setShowInputMessage(true);
        $validation->setShowErrorMessage(true);
        $validation->setShowDropDown(true);
        $validation->setErrorTitle($this->descriptions['error']);
        $validation->setError($this->descriptions['legal_bases']['error']);
        $validation->setPromptTitle($this->descriptions['category']);
        $validation->setPrompt($this->descriptions['legal_bases']['select']);
        $validation->setFormula1('"' . implode(',', $legals) . '"');

        // Applique la validation sur toute la colonne
        $this->sheet->setDataValidation("D4:D{$highestRow}", $validation);
    }

    /**
     * Ajoute une liste déroulante sur la colonne Durée
     */
    public function addDurationDropdown(): void
    {
        $highestRow = $this->sheet->getHighestRow();

        $durations = [];
        foreach ($this->descriptions['durations']['list'] as $dur) {
            $durations[] = $dur['title'];
        }

        $validation = $this->sheet->getCell("H4")->getDataValidation();
        $validation->setType(\PhpOffice\PhpSpreadsheet\Cell\DataValidation::TYPE_LIST);
        $validation->setErrorStyle(\PhpOffice\PhpSpreadsheet\Cell\DataValidation::STYLE_INFORMATION);
        $validation->setAllowBlank(true);
        $validation->setShowInputMessage(true);
        $validation->setShowErrorMessage(true);
        $validation->setShowDropDown(true);
        $validation->setErrorTitle($this->descriptions['error']);
        $validation->setError($this->descriptions['durations']['error']);
        $validation->setPromptTitle($this->descriptions['duration']);
        $validation->setPrompt($this->descriptions['durations']['select']);
        $validation->setFormula1('"' . implode(',', $durations) . '"');

        // Applique la validation sur toute la colonne
        $this->sheet->setDataValidation("H4:H{$highestRow}", $validation);
    }

    /**
     * Ajoute une liste déroulante sur la colonne Sécurité
     */
    public function addSecurityDropdown(): void
    {
        $highestRow = $this->sheet->getHighestRow();

        $securities = [];
        foreach ($this->descriptions['securities']['list'] as $sec) {
            $securities[] = $sec['title'];
        }

        $validation = $this->sheet->getCell("I4")->getDataValidation();
        $validation->setType(\PhpOffice\PhpSpreadsheet\Cell\DataValidation::TYPE_LIST);
        $validation->setErrorStyle(\PhpOffice\PhpSpreadsheet\Cell\DataValidation::STYLE_INFORMATION);
        $validation->setAllowBlank(true);
        $validation->setShowInputMessage(true);
        $validation->setShowErrorMessage(true);
        $validation->setShowDropDown(true);
        $validation->setErrorTitle($this->descriptions['error']);
        $validation->setError($this->descriptions['securities']['error']);
        $validation->setPromptTitle($this->descriptions['security']);
        $validation->setPrompt($this->descriptions['securities']['select']);
        $validation->setFormula1('"' . implode(',', $securities) . '"');

        // Applique la validation sur toute la colonne
        $this->sheet->setDataValidation("I4:I{$highestRow}", $validation);
    }

    /**
     * Ajoute une liste déroulante sur la colonne Sécurité
     */
    public function addRecipientDropdown(): void
    {
        $highestRow = $this->sheet->getHighestRow();

        $securities = [];
        foreach ($this->descriptions['recipients']['list'] as $sec) {
            $securities[] = $sec['title'];
        }

        $validation = $this->sheet->getCell("G4")->getDataValidation();
        $validation->setType(\PhpOffice\PhpSpreadsheet\Cell\DataValidation::TYPE_LIST);
        $validation->setErrorStyle(\PhpOffice\PhpSpreadsheet\Cell\DataValidation::STYLE_INFORMATION);
        $validation->setAllowBlank(true);
        $validation->setShowInputMessage(true);
        $validation->setShowErrorMessage(true);
        $validation->setShowDropDown(true);
        $validation->setErrorTitle($this->descriptions['error']);
        $validation->setError($this->descriptions['recipients']['error']);
        $validation->setPromptTitle($this->descriptions['recipient']);
        $validation->setPrompt($this->descriptions['recipients']['select']);
        $validation->setFormula1('"' . implode(',', $securities) . '"');

        // Applique la validation sur toute la colonne
        $this->sheet->setDataValidation("G4:G{$highestRow}", $validation);
    }

    /**
     * Renomme la feuille principale et crée une feuille Légende
     */
    public function setupSheets(): void
    {
        // Renomme la feuille active en "Registre"
        $this->sheet->setTitle($this->descriptions['worksheet_registry_title']);

        // Crée une nouvelle feuille "Légende"
        $legendSheet = $this->spreadsheet->createSheet();
        $legendSheet->setTitle($this->descriptions['worksheet_legends_title']);

        // Génère le contenu de la légende
        $this->generateLegend($legendSheet);
    }

    /**
     * Génère le contenu de la feuille Légende
     */
    private function generateLegend(Worksheet $legendSheet): void
    {
        // Titre
        $legendSheet->mergeCells('A1:C2');
        $legendSheet->setCellValue('A1', $this->descriptions['legends_title']);
        $legendSheet->getStyle('A1:C2')->applyFromArray([
            'font' => [
                'bold' => true,
                'size' => $this->descriptions['properties']['header']['fontSize'],
                'color' => ['rgb' => $this->descriptions['properties']['header']['fontColor']]
            ],
            'fill' => [
                'fillType' => Fill::FILL_SOLID,
                'startColor' => ['rgb' => $this->descriptions['properties']['header']['fillColor']]
            ],
            'alignment' => ['horizontal' => Alignment::HORIZONTAL_CENTER, 'vertical' => Alignment::VERTICAL_CENTER]
        ]);

        $legendSheet->getRowDimension(1)->setRowHeight(25);
        $legendSheet->getRowDimension(2)->setRowHeight(25);

        $row = $this->generateRiskLegend($legendSheet, 4) + 2;
        $row = $this->generateCategoriesLegend($legendSheet, $row) + 2;
        $row = $this->generateDurationsLegend($legendSheet, $row) + 2;
        $row = $this->generateSecuritiesLegend($legendSheet, $row) + 2;
        $row = $this->generateRecipientsLegend($legendSheet, $row);


        $legendSheet->getColumnDimension('A')->setWidth(70);
        $legendSheet->getColumnDimension('B')->setWidth(130);
        $legendSheet->getColumnDimension('C')->setWidth(10);
    }

    private function generateRiskLegend(Worksheet $legendSheet, int $row): int
    {
        $legendSheet->mergeCells("A{$row}:C{$row}");
        $legendSheet->setCellValue("A{$row}", $this->descriptions['risks_levels']['title']);
        $legendSheet->getStyle("A{$row}:C{$row}")->applyFromArray([
            'font' => [
                'bold' => true,
                'size' => $this->descriptions['properties']['header1']['fontSize'],
                'color' => ['rgb' => $this->descriptions['properties']['header1']['fontColor']]
            ],
            'fill' => [
                'fillType' => Fill::FILL_SOLID,
                'startColor' => ['rgb' => $this->descriptions['properties']['header1']['fillColor']]
            ],
            'alignment' => ['horizontal' => Alignment::HORIZONTAL_CENTER]
        ]);
        $row++;

        // En-têtes
        $legendSheet->setCellValue("A{$row}", $this->descriptions['title']);
        $legendSheet->setCellValue("B{$row}", $this->descriptions['description']);
        $legendSheet->setCellValue("C{$row}", $this->descriptions['value']);
        $legendSheet->getStyle("A{$row}:C{$row}")->applyFromArray([
            'font' => ['bold' => true],
            'fill' => ['fillType' => Fill::FILL_SOLID, 'startColor' => ['rgb' => 'D9E1F2']],
            'alignment' => ['horizontal' => Alignment::HORIZONTAL_CENTER]
        ]);
        $row++;

        foreach ($this->descriptions['risks_levels']['properties'] as $key => $risk) {
            $legendSheet->setCellValue("A{$row}", $risk['title']);
            $legendSheet->setCellValue("B{$row}", $risk['description']);
            $legendSheet->setCellValue("C{$row}", (string)$risk['value']);
            $legendSheet->getStyle("A{$row}")->applyFromArray([
                'alignment' => [
                    'vertical' => Alignment::VERTICAL_CENTER
                ]
            ]);
            $legendSheet->getStyle("B{$row}")->applyFromArray([
                'alignment' => [
                    'wrapText' => true,
                    'vertical' => Alignment::VERTICAL_CENTER
                ]
            ]);
            $legendSheet->getStyle("C{$row}")->applyFromArray([
                'fill' => ['fillType' => Fill::FILL_SOLID, 'startColor' => ['rgb' => $risk['color']]],
                'alignment' => ['vertical' => Alignment::VERTICAL_CENTER, 'horizontal' => Alignment::HORIZONTAL_CENTER]
            ]);
            $row++;
        }
        return $row;
    }

    private function generateCategoriesLegend(Worksheet $legendSheet, int $row): int
    {
        $legendSheet->mergeCells("A{$row}:B{$row}");
        $legendSheet->setCellValue("A{$row}", $this->descriptions['categories']['title']);
        $legendSheet->getStyle("A{$row}:B{$row}")->applyFromArray([
            'font' => [
                'bold' => true,
                'size' => $this->descriptions['properties']['header1']['fontSize'],
                'color' => ['rgb' => $this->descriptions['properties']['header1']['fontColor']]
            ],
            'fill' => [
                'fillType' => Fill::FILL_SOLID,
                'startColor' => ['rgb' => $this->descriptions['properties']['header1']['fillColor']]
            ],
            'alignment' => ['horizontal' => Alignment::HORIZONTAL_CENTER]
        ]);
        $row++;

        // En-têtes
        $legendSheet->setCellValue("A{$row}", $this->descriptions['title']);
        $legendSheet->setCellValue("B{$row}", $this->descriptions['description']);
        $legendSheet->getStyle("A{$row}:B{$row}")->applyFromArray([
            'font' => ['bold' => true],
            'fill' => ['fillType' => Fill::FILL_SOLID, 'startColor' => ['rgb' => 'D9E1F2']],
            'alignment' => ['horizontal' => Alignment::HORIZONTAL_CENTER]
        ]);
        $row++;

        foreach ($this->descriptions['categories']['list'] as $cat) {
            $legendSheet->setCellValue("A{$row}", $cat['title']);
            $legendSheet->setCellValue("B{$row}", $cat['description']);
            $legendSheet->getStyle("A{$row}")->applyFromArray([
                'alignment' => [
                    'vertical' => Alignment::VERTICAL_CENTER
                ]
            ]);
            $legendSheet->getStyle("B{$row}")->applyFromArray([
                'alignment' => [
                    'wrapText' => true,
                    'vertical' => Alignment::VERTICAL_CENTER
                ]
            ]);
            $row++;
        }
        return $row;
    }

    private function generateDurationsLegend(Worksheet $legendSheet, int $row): int
    {
        $legendSheet->mergeCells("A{$row}:B{$row}");
        $legendSheet->setCellValue("A{$row}", $this->descriptions['durations']['title']);
        $legendSheet->getStyle("A{$row}:B{$row}")->applyFromArray([
            'font' => [
                'bold' => true,
                'size' => $this->descriptions['properties']['header1']['fontSize'],
                'color' => ['rgb' => $this->descriptions['properties']['header1']['fontColor']]
            ],
            'fill' => [
                'fillType' => Fill::FILL_SOLID,
                'startColor' => ['rgb' => $this->descriptions['properties']['header1']['fillColor']]
            ],
            'alignment' => ['horizontal' => Alignment::HORIZONTAL_CENTER]
        ]);
        $row++;

        // En-têtes
        $legendSheet->setCellValue("A{$row}", $this->descriptions['title']);
        $legendSheet->setCellValue("B{$row}", $this->descriptions['description']);
        $legendSheet->getStyle("A{$row}:B{$row}")->applyFromArray([
            'font' => ['bold' => true],
            'fill' => ['fillType' => Fill::FILL_SOLID, 'startColor' => ['rgb' => 'D9E1F2']],
            'alignment' => ['horizontal' => Alignment::HORIZONTAL_CENTER]
        ]);
        $row++;

        foreach ($this->descriptions['durations']['list'] as $dur) {
            $legendSheet->setCellValue("A{$row}", $dur['title']);
            $legendSheet->setCellValue("B{$row}", $dur['description']);
            $legendSheet->getStyle("A{$row}")->applyFromArray([
                'alignment' => [
                    'vertical' => Alignment::VERTICAL_CENTER
                ]
            ]);
            $legendSheet->getStyle("B{$row}")->applyFromArray([
                'alignment' => [
                    'wrapText' => true,
                    'vertical' => Alignment::VERTICAL_CENTER
                ]
            ]);
            $row++;
        }
        return $row;
    }

    private function generateSecuritiesLegend(Worksheet $legendSheet, int $row): int
    {
        $legendSheet->mergeCells("A{$row}:B{$row}");
        $legendSheet->setCellValue("A{$row}", $this->descriptions['securities']['title']);
        $legendSheet->getStyle("A{$row}:B{$row}")->applyFromArray([
            'font' => [
                'bold' => true,
                'size' => $this->descriptions['properties']['header1']['fontSize'],
                'color' => ['rgb' => $this->descriptions['properties']['header1']['fontColor']]
            ],
            'fill' => [
                'fillType' => Fill::FILL_SOLID,
                'startColor' => ['rgb' => $this->descriptions['properties']['header1']['fillColor']]
            ],
            'alignment' => ['horizontal' => Alignment::HORIZONTAL_CENTER]
        ]);
        $row++;

        // En-têtes
        $legendSheet->setCellValue("A{$row}", $this->descriptions['title']);
        $legendSheet->setCellValue("B{$row}", $this->descriptions['description']);
        $legendSheet->getStyle("A{$row}:B{$row}")->applyFromArray([
            'font' => ['bold' => true],
            'fill' => ['fillType' => Fill::FILL_SOLID, 'startColor' => ['rgb' => 'D9E1F2']],
            'alignment' => ['horizontal' => Alignment::HORIZONTAL_CENTER]
        ]);
        $row++;

        foreach ($this->descriptions['securities']['list'] as $sec) {
            $legendSheet->setCellValue("A{$row}", $sec['title']);
            $legendSheet->setCellValue("B{$row}", $sec['description']);
            $legendSheet->getStyle("A{$row}")->applyFromArray([
                'alignment' => [
                    'vertical' => Alignment::VERTICAL_CENTER
                ]
            ]);
            $legendSheet->getStyle("B{$row}")->applyFromArray([
                'alignment' => [
                    'wrapText' => true,
                    'vertical' => Alignment::VERTICAL_CENTER
                ]
            ]);
            $row++;
        }
        return $row;
    }

    private function generateRecipientsLegend(Worksheet $legendSheet, int $row): int
    {
        $legendSheet->mergeCells("A{$row}:B{$row}");
        $legendSheet->setCellValue("A{$row}", $this->descriptions['recipients']['title']);
        $legendSheet->getStyle("A{$row}:B{$row}")->applyFromArray([
            'font' => [
                'bold' => true,
                'size' => $this->descriptions['properties']['header1']['fontSize'],
                'color' => ['rgb' => $this->descriptions['properties']['header1']['fontColor']]
            ],
            'fill' => [
                'fillType' => Fill::FILL_SOLID,
                'startColor' => ['rgb' => $this->descriptions['properties']['header1']['fillColor']]
            ],
            'alignment' => ['horizontal' => Alignment::HORIZONTAL_CENTER]
        ]);
        $row++;

        // En-têtes
        $legendSheet->setCellValue("A{$row}", $this->descriptions['title']);
        $legendSheet->setCellValue("B{$row}", $this->descriptions['description']);
        $legendSheet->getStyle("A{$row}:B{$row}")->applyFromArray([
            'font' => ['bold' => true],
            'fill' => ['fillType' => Fill::FILL_SOLID, 'startColor' => ['rgb' => 'D9E1F2']],
            'alignment' => ['horizontal' => Alignment::HORIZONTAL_CENTER]
        ]);
        $row++;

        foreach ($this->descriptions['recipients']['list'] as $rec) {
            $legendSheet->setCellValue("A{$row}", $rec['title']);
            $legendSheet->setCellValue("B{$row}", $rec['description']);
            $legendSheet->getStyle("A{$row}")->applyFromArray([
                'alignment' => [
                    'vertical' => Alignment::VERTICAL_CENTER
                ]
            ]);
            $legendSheet->getStyle("B{$row}")->applyFromArray([
                'alignment' => [
                    'wrapText' => true,
                    'vertical' => Alignment::VERTICAL_CENTER
                ]
            ]);
            $row++;
        }
        return $row;
    }
}
