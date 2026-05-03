# Order Fill Workflow

这个工作流用于把 `Order control.xls` 中 `当前产品状态 = 待装柜` 的记录按 article number 汇总，然后填入新的 Data form 表格中，并继续计算“箱数 / 总净重 / 总毛重 / 总体积”。

## 使用方法

1. 把最新的 `Order control.xls` 放入 `input` 文件夹。
2. 把新的 `Data form*.xlsx` 放入 `input` 文件夹。
3. 在 PowerShell 中运行：

```powershell
.\scripts\run.ps1
```

也可以显式指定文件：

```powershell
.\scripts\run.ps1 -OrderControlPath "C:\path\Order control.xls" -DataPath "C:\path\Data form.xlsx"
```

## 输出

输出在 `output` 文件夹：

- 回填完成的 Excel
- `匹配日志.csv`
- `校验报告.csv`
- `validation_report.json`
- `order_control.sqlite`
- `run_summary.json`

如果同名输出 Excel 正在被打开，脚本会自动生成一个带时间戳的新 Excel 文件，避免覆盖失败。

## Docker 部署

仓库根目录已经提供了 `Dockerfile` 和 `docker-compose.yml`，可以直接用 Docker 运行整套 Web 服务：

```powershell
docker compose up -d --build
```

启动后访问 `http://localhost:8000`。镜像会先构建前端，再由 FastAPI 统一托管页面和 API。

Compose 会把这些目录挂载到宿主机，方便保留输入文件、输出结果和维护库：

- `input`
- `output`
- `work`
- `.runtime`

如果你想停止服务：

```powershell
docker compose down
```

## 校验规则

脚本会在回填 Excel 之前先生成校验报告。校验不通过时会停止回填，避免把错误状态写进结果表。

校验报告输出在 `output` 文件夹：

- `校验报告.csv`
- `validation_report.json`

阻断错误：

- Data form 中存在某个 `Article number`，但 `Order control.xls` 中没有对应的 `当前产品状态 = 待装柜` 记录；这通常表示忘记把新产品状态改为 `待装柜`
- `Order control.xls` 中仍有 `当前产品状态 = 待装柜` 的记录，但本次 Data form 不包含该 article；这通常表示忘记把上一次的 `待装柜` 清空
- Data form 中的 `Pcs` 为空、不是数字或为 0，导致无法计算箱数

提示警告：

- 同一个 article 在 Data form 中出现多行
- 同一个 article 在 `Order control.xls` 中有多条 `待装柜` 记录；脚本会汇总数量
- Data form 中缺少 `NW outer carton (kg)`、`GW outer carton (kg)` 或 `Volume outer carton (kg)`，对应的计算结果会留空
- 目标表缺少 `数量`、`箱数`、`总净重`、`总毛重` 或 `总体积` 表头时，脚本不会写入固定列，只会在校验报告中提示

## 规则

规则在 `scripts\config.json` 中维护。默认规则：

- 源表状态列：`当前产品状态`
- 筛选状态：`待装柜`
- 源表 article 字段：`货号`
- 源表数量字段：`订单数量`
- 目标表 article 字段：`Article number`
- 目标表数量列：只按表头 `数量` 查找；找不到则不填
- 目标表箱数列：只按表头 `箱数` 查找；找不到则不填
- 目标表总净重列：只按表头 `总净重` 查找；找不到则不填
- 目标表总毛重列：只按表头 `总毛重` 查找；找不到则不填
- 目标表总体积列：只按表头 `总体积` 查找；找不到则不填
- 脚本不会在找不到表头时使用固定列号兜底，避免把数据写入错误列
- 未匹配到时填 `0`

## Data form 计算规则

脚本会先回填 `数量`，然后按同一行的 Data form 参数继续计算：

- `箱数 = 数量 / Pcs`
- `总净重 = NW outer carton (kg) * 箱数`
- `总毛重 = GW outer carton (kg) * 箱数`
- `总体积 = Volume outer carton (kg) * 箱数`

这些字段在 `scripts\config.json` 的 `target.calculated_columns` 中维护：

```json
"calculated_columns": {
  "pcs_header": "Pcs",
  "box_count_header": "箱数",
  "net_weight_factor_header": "NW outer carton (kg)",
  "total_net_weight_header": "总净重",
  "gross_weight_header": "GW outer carton (kg)",
  "total_gross_weight_header": "总毛重",
  "volume_header": "Volume outer carton (kg)",
  "total_volume_header": "总体积"
}
```

如果以后要改为“待出货”，只需要修改 `scripts\config.json`：

```json
"status_filter": "待出货"
```

## YP invoice 独立工作流

这个工作流和上面的 Data form 回填流程互不耦合，使用独立入口、独立配置和独立输出：

- 入口脚本：`scripts\run_yp_invoice.ps1`
- 配置文件：`scripts\config_yp_invoice.json`
- 处理脚本：`scripts\process_yp_invoice.py`

它仍然读取 `Order control.xls` 作为数据源，并从 `Data form*.xlsx` 读取 `Article number` 列，然后把这些 article 依次写入 YP invoice 副本：

- `Article number`：从第 20 行、第 5 列开始写入，也就是 Excel 的 `E20`
- `QUANTITY, PCS`：从第 20 行、第 21 列开始写入，也就是 `U20`
- `UNIT PRICE FOB NINGBO, CHINA (CNY)`：从第 20 行、第 24 列开始写入，也就是 `X20`
- `AMOUNT (CNY)`：从第 20 行、第 29 列开始写入，也就是 `AC20`

运行方式：

```powershell
.\scripts\run_yp_invoice.ps1 -InvoicePath "C:\path\YP2602011  invoice-YP.xlsx"
```

也可以显式指定全部文件：

```powershell
.\scripts\run_yp_invoice.ps1 `
  -OrderControlPath "C:\path\Order control.xls" `
  -DataPath "C:\path\Data form.xlsx" `
  -InvoicePath "C:\path\YP2602011  invoice-YP.xlsx"
```

输出在 `output` 文件夹：

- `YP2602011  invoice-YP - 待装柜发票.xlsx`
- `YP invoice 匹配日志.csv`
- `yp_invoice_run_summary.json`

如果 `Order control.xls` 正被 Excel 打开，新入口会先复制一份到 `work` 文件夹，再对副本做 OLEDB 抽取，避免影响原文件和原工作流。

## YP packing list 独立工作流

这个工作流使用第一套流程输出后的完整 Data form 作为数据源，不直接读取 `Order control.xls`，也不调用 invoice 工作流：

- 入口脚本：`scripts\run_yp_packing.ps1`
- 配置文件：`scripts\config_yp_packing.json`
- 处理脚本：`scripts\process_yp_packing.py`

字段映射：

- `ART NO.` ← `Article number`
- `QUANTITY,PCS` ← `数量`
- `PCS/CTN` ← `Pcs`
- `TOTAL,CTN` ← `箱数`
- 第一组 `N.W. (KGS)` ← `NW outer carton (kg)`
- 第一组 `G.W. (KGS)` ← `GW outer carton (kg)`
- 第二组 `N.W. (KGS)` ← `总净重`
- 第二组 `G.W. (KGS)` ← `总毛重`
- `CBM` ← `总体积`

运行方式：

```powershell
.\scripts\run_yp_packing.ps1 -PackingPath "C:\path\YP2602011  Packing List.xlsx"
```

默认会从 `output` 文件夹中选择最新的 `Data form*.xlsx` 成品。也可以显式指定：

```powershell
.\scripts\run_yp_packing.ps1 `
  -DataFormPath "C:\path\Data form of Top-20260423-YP weights - 待装柜数量.xlsx" `
  -PackingPath "C:\path\YP2602011  Packing List.xlsx"
```

输出在 `output` 文件夹：

- `YP2602011  Packing List - 待装柜装箱单.xlsx`
- `YP packing list 检查日志.csv`
- `YP packing list 检查报告.md`
- `yp_packing_run_summary.json`

校验处理规则：

- Data form 缺少必须表头时，对应字段不填，并写入检查报告
- 同一个 article 在 Data form 中出现多行时，不随意选择其中一行，该 article 的目标字段留空
- Packing List 已有 article 但 Data form 缺少对应数据时，目标字段留空
- Data form 有 article 但 Packing List 预置明细区没有对应 article 时，不自动追加到已有清单，只写入检查报告
- 单个字段为空或不是数字时，只留空该字段，其他正确字段继续填入
