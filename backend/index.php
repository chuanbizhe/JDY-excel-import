<?php

declare(strict_types=1);

use PhpOffice\PhpSpreadsheet\Cell\Cell;
use PhpOffice\PhpSpreadsheet\Cell\Coordinate;
use PhpOffice\PhpSpreadsheet\IOFactory;
use PhpOffice\PhpSpreadsheet\Shared\Date as ExcelDate;

require __DIR__ . '/vendor/autoload.php';

date_default_timezone_set('Asia/Shanghai');

/**
 * 上传文件最大大小：20MB
 */
const MAX_FILE_SIZE = 20 * 1024 * 1024;

/**
 * 最大允许导入的数据行数。
 * 不包含第一行表头。
 */
const MAX_DATA_ROWS = 5000;

/**
 * 最多读取 Excel 前 10 列。
 *
 * A～J 列分别对应插件中的 10 个返回子字段。
 */
const COLUMN_COUNT = 10;

/**
 * 禁止浏览器和中间代理缓存页面。
 */
header('Content-Type: text/html; charset=utf-8');
header('Cache-Control: no-store, no-cache, must-revalidate, max-age=0');
header('Pragma: no-cache');
header('Expires: 0');
header('X-Content-Type-Options: nosniff');
header('Referrer-Policy: no-referrer');

/**
 * 将 PHP 数据安全转换为 JavaScript JSON。
 */
function jsonForJavaScript(mixed $value): string
{
    $json = json_encode(
        $value,
        JSON_UNESCAPED_UNICODE
        | JSON_UNESCAPED_SLASHES
        | JSON_HEX_TAG
        | JSON_HEX_AMP
        | JSON_HEX_APOS
        | JSON_HEX_QUOT
    );

    return $json === false ? 'null' : $json;
}

/**
 * 格式化上传错误信息。
 */
function getUploadErrorMessage(int $errorCode): string
{
    return match ($errorCode) {
        UPLOAD_ERR_INI_SIZE =>
            '文件大小超过服务器允许的上传限制。',

        UPLOAD_ERR_FORM_SIZE =>
            '文件大小超过页面允许的上传限制。',

        UPLOAD_ERR_PARTIAL =>
            '文件只上传了一部分，请重新上传。',

        UPLOAD_ERR_NO_FILE =>
            '没有选择需要上传的文件。',

        UPLOAD_ERR_NO_TMP_DIR =>
            '服务器缺少临时文件目录。',

        UPLOAD_ERR_CANT_WRITE =>
            '服务器无法写入临时文件。',

        UPLOAD_ERR_EXTENSION =>
            '文件上传被服务器扩展程序终止。',

        UPLOAD_ERR_OK =>
            '上传成功。',

        default =>
            '文件上传失败，错误代码：' . $errorCode,
    };
}

/**
 * 读取 Excel 单元格的真实值。
 *
 * 处理：
 * 1. 普通文本；
 * 2. 数字；
 * 3. 布尔值；
 * 4. Excel 日期和时间；
 * 5. 公式计算结果；
 * 6. 空值。
 */
function getCellValue(Cell $cell): mixed
{
    try {
        if ($cell->isFormula()) {
            try {
                $value = $cell->getCalculatedValue();
            } catch (Throwable) {
                $value = $cell->getOldCalculatedValue();
            }
        } else {
            $value = $cell->getValue();
        }
    } catch (Throwable) {
        $value = '';
    }

    if ($value === null) {
        return '';
    }

    /**
     * Excel 内部通常使用数字存储日期。
     */
    if (
        is_numeric($value)
        && ExcelDate::isDateTime($cell)
    ) {
        try {
            $date = ExcelDate::excelToDateTimeObject(
                (float)$value
            );

            $timePart = $date->format('H:i:s');

            if ($timePart === '00:00:00') {
                return $date->format('Y-m-d');
            }

            return $date->format('Y-m-d H:i:s');
        } catch (Throwable) {
            return (string)$value;
        }
    }

    if (is_bool($value)) {
        return $value ? '是' : '否';
    }

    if (is_string($value)) {
        return trim($value);
    }

    if (is_int($value) || is_float($value)) {
        return $value;
    }

    return trim((string)$value);
}

/**
 * 输出结果页面，并把数据传回简道云插件。
 *
 * 返回消息结构：
 *
 * {
 *   type: "excelImportResult",
 *   success: true,
 *   message: "成功解析",
 *   rows: [
 *     ["A列", "B列", ...]
 *   ],
 *   rowCount: 1
 * }
 */
function renderResultPage(
    bool $success,
    string $message,
    array $rows = []
): never {
    $payload = jsonForJavaScript([
        'type' => 'excelImportResult',
        'success' => $success,
        'message' => $message,
        'rows' => $rows,
        'rowCount' => count($rows),
    ]);

    $statusClass = $success
        ? 'success'
        : 'error';

    $statusTitle = $success
        ? '解析完成'
        : '解析失败';

    $safeStatusTitle = htmlspecialchars(
        $statusTitle,
        ENT_QUOTES,
        'UTF-8'
    );

    $safeMessage = htmlspecialchars(
        $message,
        ENT_QUOTES,
        'UTF-8'
    );

    echo <<<HTML
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">

    <meta
        name="viewport"
        content="width=device-width, initial-scale=1,
        maximum-scale=1, user-scalable=no"
    >

    <title>{$safeStatusTitle}</title>

    <style>
        * {
            box-sizing: border-box;
        }

        html,
        body {
            width: 100%;
            min-height: 100%;
        }

        body {
            margin: 0;
            padding: 20px;
            background: #f5f6f8;
            color: #1f2329;
            font-family:
                -apple-system,
                BlinkMacSystemFont,
                "Segoe UI",
                "PingFang SC",
                "Microsoft YaHei",
                sans-serif;
        }

        .card {
            width: 100%;
            max-width: 560px;
            margin: 40px auto;
            padding: 32px 24px;
            background: #ffffff;
            border-radius: 12px;
            box-shadow:
                0 6px 24px rgba(31, 35, 41, 0.08);
            text-align: center;
        }

        .status {
            font-size: 21px;
            font-weight: 600;
        }

        .status.success {
            color: #16a34a;
        }

        .status.error {
            color: #dc2626;
        }

        .message {
            margin-top: 14px;
            color: #646a73;
            font-size: 14px;
            line-height: 1.7;
            word-break: break-word;
        }

        .waiting {
            margin-top: 18px;
            color: #8f959e;
            font-size: 13px;
        }
    </style>
</head>

<body>
    <div class="card">
        <div
            id="status"
            class="status {$statusClass}"
        >
            {$safeStatusTitle}
        </div>

        <div
            id="message"
            class="message"
        >
            {$safeMessage}
        </div>

        <div class="waiting">
            正在返回简道云并关闭弹窗……
        </div>
    </div>

    <script>
        (function () {
            const result = {$payload};

            try {
                window.parent.postMessage(
                    {
                        pluginMessage: result
                    },
                    '*'
                );
            } catch (error) {
                const statusElement =
                    document.getElementById('status');

                const messageElement =
                    document.getElementById('message');

                statusElement.className =
                    'status error';

                statusElement.textContent =
                    '数据返回失败';

                messageElement.textContent =
                    error && error.message
                        ? error.message
                        : String(error);
            }
        })();
    </script>
</body>
</html>
HTML;

    exit;
}

/**
 * 输出 Excel 文件上传页面。
 */
function renderUploadPage(): never
{
    echo <<<HTML
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">

    <meta
        name="viewport"
        content="width=device-width, initial-scale=1,
        maximum-scale=1, user-scalable=no"
    >

    <title>上传 Excel</title>

    <style>
        * {
            box-sizing: border-box;
        }

        html,
        body {
            width: 100%;
            min-height: 100%;
        }

        body {
            margin: 0;
            padding: 18px;
            background: #f5f6f8;
            color: #1f2329;
            font-family:
                -apple-system,
                BlinkMacSystemFont,
                "Segoe UI",
                "PingFang SC",
                "Microsoft YaHei",
                sans-serif;
        }

        .container {
            width: 100%;
            max-width: 620px;
            margin: 0 auto;
        }

        .card {
            padding: 24px;
            background: #ffffff;
            border-radius: 12px;
            box-shadow:
                0 5px 20px rgba(31, 35, 41, 0.07);
        }

        h1 {
            margin: 0 0 10px;
            font-size: 21px;
        }

        .description {
            margin-bottom: 20px;
            color: #646a73;
            font-size: 14px;
            line-height: 1.7;
        }

        .upload-box {
            display: block;
            padding: 34px 18px;
            border: 1px dashed #9ca3af;
            border-radius: 10px;
            background: #fafafa;
            text-align: center;
            cursor: pointer;
            transition:
                border-color 0.2s,
                background-color 0.2s;
        }

        .upload-box:hover {
            border-color: #3370ff;
            background: #f5f8ff;
        }

        input[type="file"] {
            display: none;
        }

        .upload-title {
            color: #1f2329;
            font-size: 16px;
            font-weight: 600;
        }

        .file-name {
            margin-top: 12px;
            color: #3370ff;
            font-size: 14px;
            word-break: break-all;
        }

        button {
            width: 100%;
            margin-top: 18px;
            padding: 13px;
            border: 0;
            border-radius: 8px;
            background: #3370ff;
            color: #ffffff;
            font-size: 16px;
            cursor: pointer;
        }

        button:hover:not(:disabled) {
            opacity: 0.92;
        }

        button:disabled {
            background: #b8c5e5;
            cursor: not-allowed;
        }

        .loading {
            display: none;
            margin-top: 16px;
            color: #3370ff;
            font-size: 14px;
            text-align: center;
        }

        .rules {
            margin-top: 22px;
            padding: 14px;
            border-radius: 8px;
            background: #f5f6f8;
            color: #646a73;
            font-size: 13px;
            line-height: 1.8;
        }

        @media (max-width: 480px) {
            body {
                padding: 12px;
            }

            .card {
                padding: 20px 16px;
            }

            .upload-box {
                padding: 30px 14px;
            }
        }
    </style>
</head>

<body>
    <div class="container">
        <div class="card">
            <h1>导入 Excel</h1>

            <div class="description">
                请选择需要导入的 Excel 文件。
                解析完成后，数据将自动返回简道云。
            </div>

            <form
                id="uploadForm"
                method="post"
                enctype="multipart/form-data"
            >
                <label
                    class="upload-box"
                    for="excelFile"
                >
                    <div class="upload-title">
                        点击选择 Excel 文件
                    </div>

                    <div
                        class="file-name"
                        id="fileName"
                    >
                        尚未选择文件
                    </div>
                </label>

                <input
                    id="excelFile"
                    name="excel_file"
                    type="file"
                    accept=".xlsx,.xls,.csv"
                    required
                >

                <button
                    id="submitButton"
                    type="submit"
                    disabled
                >
                    上传并解析
                </button>

                <div
                    id="loading"
                    class="loading"
                >
                    正在上传并解析 Excel，请稍候……
                </div>
            </form>

            <div class="rules">
                第一行为表头，不会导入。<br>
                第二行开始作为子表单数据。<br>
                最多读取 Excel 的前 10 列。<br>
                Excel 少于 10 列时，缺少的列返回空值。<br>
                Excel 超过 10 列时，第 11 列以后不读取。<br>
                完全空白的数据行会自动忽略。<br>
                支持 xlsx、xls、csv，文件最大 20MB。
            </div>
        </div>
    </div>

    <script>
        (function () {
            const form =
                document.getElementById('uploadForm');

            const fileInput =
                document.getElementById('excelFile');

            const fileName =
                document.getElementById('fileName');

            const submitButton =
                document.getElementById('submitButton');

            const loading =
                document.getElementById('loading');

            fileInput.addEventListener(
                'change',
                function () {
                    const file =
                        fileInput.files &&
                        fileInput.files[0];

                    if (!file) {
                        fileName.textContent =
                            '尚未选择文件';

                        submitButton.disabled = true;

                        return;
                    }

                    const allowedExtensions = [
                        'xlsx',
                        'xls',
                        'csv'
                    ];

                    const fileParts =
                        file.name.split('.');

                    const extension =
                        fileParts.length > 1
                            ? fileParts
                                .pop()
                                .toLowerCase()
                            : '';

                    if (
                        allowedExtensions.indexOf(
                            extension
                        ) === -1
                    ) {
                        fileInput.value = '';

                        fileName.textContent =
                            '请选择 xlsx、xls 或 csv 文件';

                        submitButton.disabled = true;

                        return;
                    }

                    const maxFileSize =
                        20 * 1024 * 1024;

                    if (file.size > maxFileSize) {
                        fileInput.value = '';

                        fileName.textContent =
                            '文件不能超过 20MB';

                        submitButton.disabled = true;

                        return;
                    }

                    fileName.textContent = file.name;
                    submitButton.disabled = false;
                }
            );

            form.addEventListener(
                'submit',
                function () {
                    const file =
                        fileInput.files &&
                        fileInput.files[0];

                    if (!file) {
                        return;
                    }

                    submitButton.disabled = true;

                    submitButton.textContent =
                        '正在解析……';

                    loading.style.display =
                        'block';
                }
            );
        })();
    </script>
</body>
</html>
HTML;

    exit;
}

try {
    /**
     * GET 请求展示上传页面。
     */
    if ($_SERVER['REQUEST_METHOD'] !== 'POST') {
        renderUploadPage();
    }

    /**
     * 检查上传字段。
     */
    if (
        !isset($_FILES['excel_file'])
        || !is_array($_FILES['excel_file'])
    ) {
        throw new RuntimeException(
            '没有收到 Excel 文件。'
        );
    }

    $file = $_FILES['excel_file'];

    /**
     * 检查上传错误。
     */
    $uploadError = (int)(
        $file['error']
        ?? UPLOAD_ERR_NO_FILE
    );

    if ($uploadError !== UPLOAD_ERR_OK) {
        throw new RuntimeException(
            getUploadErrorMessage($uploadError)
        );
    }

    /**
     * 检查文件大小。
     */
    $fileSize = (int)(
        $file['size']
        ?? 0
    );

    if ($fileSize <= 0) {
        throw new RuntimeException(
            '上传的 Excel 文件为空。'
        );
    }

    if ($fileSize > MAX_FILE_SIZE) {
        throw new RuntimeException(
            'Excel 文件不能超过 20MB。'
        );
    }

    /**
     * 检查扩展名。
     */
    $originalName = trim(
        (string)(
            $file['name']
            ?? ''
        )
    );

    if ($originalName === '') {
        throw new RuntimeException(
            '无法获取上传文件名称。'
        );
    }

    $extension = strtolower(
        pathinfo(
            $originalName,
            PATHINFO_EXTENSION
        )
    );

    $allowedExtensions = [
        'xlsx',
        'xls',
        'csv',
    ];

    if (
        !in_array(
            $extension,
            $allowedExtensions,
            true
        )
    ) {
        throw new RuntimeException(
            '只支持 xlsx、xls、csv 文件。'
        );
    }

    /**
     * 检查 PHP 临时上传文件。
     */
    $temporaryPath = trim(
        (string)(
            $file['tmp_name']
            ?? ''
        )
    );

    if ($temporaryPath === '') {
        throw new RuntimeException(
            '上传临时文件路径为空。'
        );
    }

    if (!is_uploaded_file($temporaryPath)) {
        throw new RuntimeException(
            '上传文件验证失败。'
        );
    }

    /**
     * 根据文件内容自动选择读取器。
     */
    $reader = IOFactory::createReaderForFile(
        $temporaryPath
    );

    /**
     * CSV 编码处理。
     */
    if (
        $reader instanceof
        \PhpOffice\PhpSpreadsheet\Reader\Csv
    ) {
        $reader->setDelimiter(',');
        $reader->setEnclosure('"');
        $reader->setSheetIndex(0);

        /**
         * 常见中文 CSV 可能是 UTF-8 或 GBK。
         * PhpSpreadsheet 默认优先按 UTF-8 读取。
         */
        $reader->setInputEncoding('UTF-8');
    }

    /**
     * false 表示保留单元格格式信息，
     * 便于识别日期和时间。
     */
    $reader->setReadDataOnly(false);

    $spreadsheet = $reader->load(
        $temporaryPath
    );

    /**
     * 默认读取第一个工作表。
     */
    $worksheet =
        $spreadsheet->getActiveSheet();

    $highestRow =
        $worksheet->getHighestDataRow();

    $highestColumn =
        $worksheet->getHighestDataColumn();

    $highestColumnIndex =
        Coordinate::columnIndexFromString(
            $highestColumn
        );

    /**
     * 第一行是表头，所以至少需要两行。
     */
    if ($highestRow < 2) {
        throw new RuntimeException(
            'Excel 中没有可导入的数据行。'
        );
    }

    $dataRowCount = $highestRow - 1;

    if ($dataRowCount > MAX_DATA_ROWS) {
        throw new RuntimeException(
            'Excel 数据不能超过 '
            . MAX_DATA_ROWS
            . ' 行。'
        );
    }

    $resultRows = [];

    /**
     * 从第二行开始读取数据。
     */
    for (
        $rowIndex = 2;
        $rowIndex <= $highestRow;
        $rowIndex++
    ) {
        $rowData = [];
        $rowHasValue = false;

        /**
         * 固定循环 10 次，从 A 到 J。
         *
         * 实际存在的 Excel 列正常读取；
         * 不存在的 Excel 列返回空字符串。
         */
        for (
            $columnIndex = 1;
            $columnIndex <= COLUMN_COUNT;
            $columnIndex++
        ) {
            if (
                $columnIndex
                <= $highestColumnIndex
            ) {
                $cell = $worksheet->getCell([
                    $columnIndex,
                    $rowIndex,
                ]);

                $value = getCellValue($cell);
            } else {
                $value = '';
            }

            if (
                $value !== ''
                && $value !== null
            ) {
                $rowHasValue = true;
            }

            $rowData[] = $value;
        }

        /**
         * 整行都是空值时不返回。
         */
        if ($rowHasValue) {
            $resultRows[] = $rowData;
        }
    }

    /**
     * 释放工作簿占用的内存。
     */
    $spreadsheet->disconnectWorksheets();

    unset(
        $worksheet,
        $spreadsheet,
        $reader
    );

    if ($resultRows === []) {
        throw new RuntimeException(
            'Excel 中没有有效的数据行。'
        );
    }

    renderResultPage(
        true,
        '成功解析 '
        . count($resultRows)
        . ' 条数据。',
        $resultRows
    );
} catch (Throwable $exception) {
    renderResultPage(
        false,
        $exception->getMessage(),
        []
    );
}