# Acceptance Invoice Form

Acceptance Invoice Form 是一个面向 Windows 的命令行项目，用于基于 Excel 模板自动生成验收发票表格，并尽量保留原模板格式。

这个项目适合以下场景：

- 已经有结构化票据数据，需要自动填写验收表
- 需要输出 `.xls` 或 `.xlsx` 表格
- 希望开源脚本，但不希望把学校、项目、个人电话等敏感信息公开
- 需要兼容自己上传的 Excel 模板，而不是绑定某一个固定模板

英文说明见 [README.md](README.md)。

## 功能

- 按配置将数据写入 Excel 验收单模板
- 使用本地 Excel COM，尽量保留原始格式
- 支持 Windows 下的 `.xls` 和 `.xlsx` 模板
- 通过 JSON 配置适配自定义模板
- 提供模板结构检查命令
- 提供新模板配置初始化命令
- 提供开源前敏感信息扫描命令

## 项目结构

- `src/acceptance_invoice_form/`
  核心代码和 CLI。
- `examples/configs/`
  示例模板映射配置。
- `examples/data/`
  脱敏后的示例数据。
- `examples/templates/`
  可公开的脱敏模板。
- `examples/output/`
  生成后的示例输出。
- `tests/`
  配置和安全扫描相关测试。

## 环境要求

- Windows
- 本机已安装 Microsoft Excel
- Python 3.10 及以上

安装：

```bash
pip install -r requirements.txt
```

## 快速开始

生成仓库自带的公开示例：

```bash
acceptance-invoice-form render ^
  --template examples/templates/material_acceptance_public.xls ^
  --config examples/configs/material_acceptance_public.json ^
  --data examples/data/sample_invoice_data_public.json ^
  --output examples/output/material_acceptance_public_filled.xls
```

先查看你自己的模板结构：

```bash
acceptance-invoice-form inspect --template your_template.xlsx
```

为你自己的模板生成一个起始配置：

```bash
acceptance-invoice-form init-config ^
  --output my_template_config.json ^
  --sheet-name Sheet1 ^
  --total-text "合    计"
```

发布到 GitHub 前做敏感信息扫描：

```bash
acceptance-invoice-form scan --root .
```

## 自定义模板使用方式

支持“用户上传 Excel 模板后自定义输出”，流程如下：

1. 把你的模板放到本地目录，例如 `workspace/`。
2. 运行 `inspect` 查看工作表名、已用区域、关键行位置。
3. 运行 `init-config` 生成一个起始 JSON 配置。
4. 修改 JSON 配置，使其匹配你的模板单元格和表格列。
5. 使用 `render` 命令生成最终结果。

配置文件可以控制：

- 使用哪个工作表
- 标题、日期、单位、项目代码等写入到哪些单元格
- 明细表从哪一行开始
- 材料名称、单位、数量、单价、金额、供应商分别落在哪些列
- 合计行如何定位、合计金额写入哪一列

## 开源与隐私建议

仓库中的示例文件已经做了脱敏处理。

建议你在实际使用时：

- 将真实发票、真实导出表格放到 `workspace/`、`user_uploads/` 或 `private/`
- 不要提交原始 PDF、姓名、电话、学校识别信息、税号等敏感内容
- 每次推送前执行 `acceptance-invoice-form scan --root .`

## 开发

```bash
pip install -r requirements-dev.txt
pytest
```

## 许可证

使用 [MIT License](LICENSE)。
