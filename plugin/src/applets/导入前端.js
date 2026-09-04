/**
 * Excel 导入插件
 *
 * Excel 第一行是表头，第二行开始导入。
 * 最多读取前 10 列。
 * Excel 不足 10 列时，其余字段返回空字符串。
 */

const PHP_URL =
    'https://jdy.dingdanduo.net/excel-import/index.php';

const RETURN_OBJECT_ID =
    '_widget_17847869427301';

const CHILD_FIELD_IDS = [
    '_widget_17847870040101',
    '_widget_17847870046671',
    '_widget_17847870080201',
    '_widget_17847870082301',
    '_widget_17847870085981',
    '_widget_17847877009361',
    '_widget_17847877013951',
    '_widget_17847877015661',
    '_widget_17847877017701',
    '_widget_17847877019891'
];

return new Promise(function (resolve) {
    let finished = false;

    function finish(rows) {
        if (finished) {
            return;
        }

        finished = true;

        try {
            $g.utils.closeModal();
        } catch (error) {
            console.log('弹窗关闭失败：', error);
        }

        const result = {};

        result[RETURN_OBJECT_ID] =
            Array.isArray(rows) ? rows : [];

        resolve(result);
    }

    $g.ui.onmessage = function (message) {
        if (finished) {
            return;
        }

        if (
            !message ||
            typeof message !== 'object' ||
            message.type !== 'excelImportResult'
        ) {
            return;
        }

        if (!message.success) {
            try {
                $g.message.error(
                    message.message || 'Excel 解析失败'
                );
            } catch (error) {
                console.log(
                    message.message || 'Excel 解析失败'
                );
            }

            finish([]);
            return;
        }

        const sourceRows =
            Array.isArray(message.rows)
                ? message.rows
                : [];

        const resultRows = sourceRows.map(
            function (row) {
                const item = {};

                CHILD_FIELD_IDS.forEach(
                    function (fieldId, index) {
                        const value =
                            Array.isArray(row)
                                ? row[index]
                                : undefined;

                        item[fieldId] =
                            value === undefined ||
                            value === null
                                ? ''
                                : value;
                    }
                );

                return item;
            }
        );

        try {
            $g.message.success(
                '成功解析 ' +
                resultRows.length +
                ' 条 Excel 数据'
            );
        } catch (error) {
            console.log(
                '成功解析 ' +
                resultRows.length +
                ' 条 Excel 数据'
            );
        }

        finish(resultRows);
    };

    try {
        $g.utils.openModal({
            title: '上传 Excel',
            url:
                PHP_URL +
                '?_t=' +
                Date.now()
        });
    } catch (error) {
        try {
            $g.message.error(
                '上传页面打开失败：' +
                (
                    error && error.message
                        ? error.message
                        : String(error)
                )
            );
        } catch (ignoreError) {
            console.log(error);
        }

        finish([]);
    }
});