# JDY Excel Import

简道云 Excel 转子表单（十列版）插件。用户在简道云中点击插件，上传 Excel 或 CSV，云端解析后将前 10 列数据返回到目标子表单。

## 功能

- 支持 `xlsx`、`xls`、`csv`；
- 文件最大 20MB，最多 5000 条数据行；
- 第一行作为表头，从第二行开始导入；
- 读取 A～J 共 10 列，不足列返回空值，超出列忽略；
- 自动处理日期、公式、数字、布尔值和空白行；
- 文件只在 PHP 临时目录中处理，不写入业务数据库。

## 目录

- `plugin/`：简道云插件安装包；
- `backend/`：PHP 上传解析服务及 Composer 配置。

## 部署后端

环境要求：PHP 8.1+、FileInfo、ZIP、XML、MBString 扩展，以及 HTTPS 域名。

1. 将 `backend/` 上传到站点目录，例如 `/excel-import/`。
2. 在该目录执行 `composer install --no-dev --prefer-dist`，生成或更新 `vendor/`。
3. 确认 PHP 上传限制不小于 20MB，建议配置 `upload_max_filesize=20M`、`post_max_size=24M`。
4. 访问 `index.php` 确认上传页面可以打开。

本仓库不包含 `vendor/`，依赖由 `composer.lock` 固定版本安装。云端现有部署包含完整 `vendor/` 目录。

## 安装插件

在简道云「开放平台 → 自定义插件」中导入 `plugin/` 目录中的插件包。插件默认请求：

```text
https://jdy.dingdanduo.net/excel-import/index.php
```

如果后端部署在其他域名，请修改 `plugin/src/applets/导入前端.js` 中的 `PHP_URL`，然后重新打包导入。

插件返回一个子表单数组，内含 10 个返回字段。使用时应将返回参数映射到目标子表单的 10 个字段；字段顺序对应 Excel 的 A～J 列。

## 安全与限制

仅允许上传 `xlsx`、`xls`、`csv` 扩展名，并通过 `is_uploaded_file()` 校验临时文件。不要将上传目录设置为可执行文件存储目录，也不要把生产域名、日志或上传文件提交到公开仓库。

## 版权与许可

原创代码、插件及文档版权归 `dingdanduo.net` 所有。本项目免费使用，但不保证使用效果。Apache-2.0 正式文本见 [LICENSE](LICENSE)，中文参考见 [LICENSE.zh-CN.md](LICENSE.zh-CN.md)。授权、部署支持或商业合作请联系 `boss@elohumo.com`。
