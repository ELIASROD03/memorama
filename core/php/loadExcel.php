<?php
header('Content-type: application/json; charset=utf-8');

// 1. Incluir el cargador de Composer (asegúrate de que la ruta sea correcta)
require_once __DIR__ . '/vendor/autoload.php';

use PhpOffice\PhpSpreadsheet\IOFactory;

include_once "Couple.php";
include_once "ParejasManager.php";

$archivo = $_FILES['file']['tmp_name'];

// Validar si el archivo se subió correctamente
if (!isset($archivo) || !file_exists($archivo)) {
    echo json_encode(["status" => "error", "message" => "No se recibió o no se encontró el archivo Excel."]);
    exit;
}

try {
    // 2. Cargar el archivo usando la factoría de PhpSpreadsheet
    $spreadsheet = IOFactory::load($archivo);
    $sheet = $spreadsheet->getActiveSheet();

    $conceptColumn = 'A';
    $definitionColumn = 'B';
    $idMatterColumn = 'C';

    $coupleList = [];
    $number = 2; // Asumiendo que la fila 1 son encabezados

    // 3. Lectura de celdas: En PhpSpreadsheet se usa getCell()->getValue() igual
    while ($sheet->getCell($conceptColumn . $number)->getValue() !== null) {
        $concept = $sheet->getCell($conceptColumn . $number)->getValue();
        $definition = $sheet->getCell($definitionColumn . $number)->getValue();
        $idMatter = $sheet->getCell($idMatterColumn . $number)->getValue();
        
        $couple = new Couple($concept, $definition, $idMatter);
        $coupleList[] = $couple;
        $number++;
    }

    // 4. Inserción en Base de Datos
    $parejasManager = ParejasManager::getInstance();
    foreach ($coupleList as $myCouple) {
        $id = $myCouple->getIdMatter();
        $con = $myCouple->getConcept();
        $def = $myCouple->getDefinition();

        $parejasManager->setPareja($id, $con, $def);
    }

    echo json_encode(["status" => "success", "message" => "Proceso completado correctamente."]);

} catch (Exception $e) {
    echo json_encode(["status" => "error", "message" => "Excepción: " . $e->getMessage()]);
}


