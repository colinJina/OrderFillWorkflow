# Web 化运行说明

这个版本在现有三条 Python 工作流外包了一层 FastAPI API 和 Vite React 单页界面，业务规则仍然来自 `scripts` 目录里的配置和处理脚本。

## 后端

```powershell
python -m uvicorn webapp.main:app --host 127.0.0.1 --port 8100 --reload
```

接口：

- `POST /api/jobs`：multipart 上传文件，`workflows` 使用 JSON 数组或逗号分隔字符串。
- `GET /api/jobs/{id}`：查询任务状态、进度、摘要和错误。
- `GET /api/jobs/{id}/download`：下载 zip；响应完成后清理该任务临时目录。
- `GET /api/order-control`：读取项目级 `output/order_control.sqlite` 中的 Order control 行，支持 `search`、`status=all|blank|待装柜`。
- `PATCH /api/order-control/{id}/status`：维护单行 `current_product_status`，只允许空或 `待装柜`。
- `POST /api/order-control/import`：上传最新 `Order control.xls` 并刷新项目级 SQLite 维护库。

当前实现会先按行内容签名匹配已有记录，再重建 SQLite 维护库并保留已存在的 `current_product_status`。新增行会按导入文件初始化，已存在行的状态会尽量延续。

上传字段：

- `order_control_file`
- `data_form_file`
- `completed_data_form_file`
- `invoice_template_file`
- `packing_template_file`

`order_control_file` 现在用于导入或刷新维护库。只要 `output/order_control.sqlite` 已存在并维护好状态，运行 `order_fill` / `yp_invoice` 时可以不再上传 Order control；后端会复制当前维护库作为本次任务快照，并把这份 `order_control.sqlite` 放入结果包。

`.xls` 默认用 Python `xlrd` 抽取。Windows 上如需回退到 OLEDB PowerShell 抽取器，可设置：

```powershell
$env:ORDERFILL_OLEDB_FALLBACK = "1"
```

也可以强制指定：

```powershell
$env:ORDERFILL_EXTRACTOR = "python"
$env:ORDERFILL_EXTRACTOR = "oledb"
```

## 前端

```powershell
cd frontend
npm install
npm run dev
```

Vite 开发服会把 `/api` 代理到 `http://127.0.0.1:8100`。

生产构建：

```powershell
cd frontend
npm run build
```

如果 `frontend/dist` 存在，FastAPI 会直接托管构建后的单页界面。

## Docker 部署

仓库根目录已经提供 `Dockerfile` 和 `docker-compose.yml`，推荐直接用 Compose 启动：

```powershell
docker compose up -d --build
```

启动后访问 `http://localhost:8000`。容器会自动构建前端并由同一个 FastAPI 进程同时提供页面和 API。

为了保留上传文件、任务结果和长期维护库，Compose 会把这些目录挂载到宿主机：

- `input`
- `output`
- `work`
- `.runtime`

## 清理策略

每个任务写入 `.runtime/jobs/{job_id}`。下载完成后立即删除；未下载或失败任务会在 API 被调用时按 12 小时 TTL 清理。服务重启后内存状态会丢失，不保存历史记录。

`output/order_control.sqlite` 是长期维护库，不会随任务下载清理。前端维护表只改这里的 `current_product_status` 字段。
