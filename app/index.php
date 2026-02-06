<?php
require_once __DIR__ . '/vendor/autoload.php';
require_once __DIR__ . '/services/generator.php';

$db_engine = getenv('DB_ENGINE');
$db_host = getenv('DB_HOST');
$db_database = getenv('DB_DATABASE');
$db_schema = getenv('DB_SCHEMA');
$db_tables = getenv('DB_TABLES');
$db_user = getenv('DB_USER');
$db_password = getenv('DB_PASSWORD');
$lang = getenv('LANG');
$json_layout = file_get_contents("assets/i18n/$lang.json");
$layout = json_decode($json_layout, true);

$success = false;
$error = null;
$version = null;
$filename = null;

try {
    $pdo = new PDO("$db_engine:host=$db_host;dbname=$db_database", $db_user, $db_password);
    $pdo->setAttribute(PDO::ATTR_ERRMODE, PDO::ERRMODE_EXCEPTION);

    $version = $pdo->query("SELECT version()")->fetchColumn();

    $generator = new RegistryGenerator($pdo, $db_database, $db_schema, explode(',', $db_tables));
    $generator->setupSheets();
    $generator->generateHeader();
    $generator->generateTable();
    $generator->addLegalBasesDropdown();
    $generator->addCategoryDropdown();
    $generator->addDurationDropdown();
    $generator->addSecurityDropdown();
    $generator->addRecipientDropdown();
    $generator->formatColumns();
    $generator->applyRiskColors();
    $generator->autoSizeColumns();
    $generator->save();

    $filename = "$db_database.xlsx";
    $success = true;

} catch (Exception $e) {
    $error = $e->getMessage();
}
?>
<!DOCTYPE html>
<html lang="fr">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title><?php echo $layout['main_title']; ?></title>
    <link rel="stylesheet" href="./assets/style.css">
</head>
<body>
<div class="container">
    <div class="card">
        <h1><?php echo $layout['main_title']; ?></h1>
        <p class="subtitle"><?php echo $layout['sub_title']; ?></p>

        <?php if ($success): ?>
            <div class="status status-success">
                <span class="status-icon">✅</span>
                <span><strong><?php echo $layout['success']; ?> !</strong> <?php echo $layout['generation_success']; ?></span>
            </div>

            <div class="info-grid">
                <div class="info-item">
                    <div class="info-label"><?php echo $layout['database']; ?></div>
                    <div class="info-value"><?= htmlspecialchars($db_database) ?></div>
                </div>
                <div class="info-item">
                    <div class="info-label"><?php echo $layout['server']; ?></div>
                    <div class="info-value"><?= htmlspecialchars($db_host) ?></div>
                </div>
                <div class="info-item">
                    <div class="info-label"><?php echo $layout['engine']; ?></div>
                    <div class="info-value"><?= strtoupper(htmlspecialchars($db_engine)) ?></div>
                </div>
            </div>

            <?php if ($version): ?>
                <div class="version-box">
                    <strong><?php echo $layout['db_server_version']; ?></strong><br>
                    <?= htmlspecialchars($version) ?>
                </div>
            <?php endif; ?>

            <div class="steps">
                <div class="step">
                    <span class="step-number">1</span>
                    <span class="step-text"><?php echo $layout['db_server_connection']; ?></span>
                </div>
                <div class="step">
                    <span class="step-number">2</span>
                    <span class="step-text"><?php echo $layout['db_tables_extracted']; ?> : <b><?php echo $db_tables; ?></b</span>
                </div>
                <div class="step">
                    <span class="step-number">3</span>
                    <span class="step-text"><?php echo $layout['xlsx_generation']; ?></span>
                </div>
                <div class="step">
                    <span class="step-number">4</span>
                    <span class="step-text"><?php echo $layout['xlsx_validation']; ?></span>
                </div>
            </div>

            <div class="btn-group">
                <a href="/outputs/<?= htmlspecialchars($filename) ?>" class="default-btn download-btn" download>
                    <?php echo $layout['download_registry']; ?> (<?= htmlspecialchars($filename) ?>)
                </a>
                <a href="/" class="default-btn regenerate-btn">
                    <?php echo $layout['regenerate']; ?>
                </a>
            </div>

        <?php else: ?>
            <div class="status status-error">
                <span class="status-icon">❌</span>
                <span><strong><?php echo $layout['error']; ?> !</strong> <?php echo $layout['generation_error']; ?></span>
            </div>

            <div class="version-box" style="background: #f8d7da; border-color: #dc3545; color: #721c24;">
                <strong><?php echo $layout['error_details']; ?> :</strong><br>
                <?= htmlspecialchars($error) ?>
            </div>

            <div class="info-grid">
                <div class="info-item">
                    <div class="info-label"><?php echo $layout['connection_attempt_to']; ?></div>
                    <div class="info-value"><?= htmlspecialchars($db_host) ?></div>
                </div>
                <div class="info-item">
                    <div class="info-label"><?php echo $layout['database']; ?></div>
                    <div class="info-value"><?= htmlspecialchars($db_database) ?></div>
                </div>
            </div>
        <?php endif; ?>
    </div>

    <div class="footer">
        <p><?php echo $layout['powered_by']; ?> <a style="color: #b4c6a6;" href="https://github.com/salviridis"
                                                   target="_blank">Salvidiris</a>
        </p>
    </div>
</div>
</body>
</html>
