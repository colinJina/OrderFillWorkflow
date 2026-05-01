import {
  AlertCircle,
  CheckCircle2,
  Clock3,
  Database,
  Download,
  FileSpreadsheet,
  PackageCheck,
  Play,
  RefreshCw,
  Save,
  Search,
  UploadCloud
} from "lucide-react";
import { ChangeEvent, useCallback, useEffect, useMemo, useState } from "react";

import {
  Alert,
  Badge,
  Button,
  Card,
  CardContent,
  CardHeader,
  CardTitle,
  Checkbox,
  Progress,
  Table,
  Tooltip
} from "./components/ui";
import { cn } from "./lib/utils";

type WorkflowId = "order_fill" | "yp_invoice" | "yp_packing";
type FileKey =
  | "order_control_file"
  | "data_form_file"
  | "completed_data_form_file"
  | "invoice_template_file"
  | "packing_template_file";
type JobStatus = "queued" | "running" | "succeeded" | "failed";
type OrderControlStatus = "" | "待装柜" | null;

type JobResponse = {
  id: string;
  selected_workflows: WorkflowId[];
  status: JobStatus;
  progress: number;
  step: string;
  summary: Record<string, unknown>;
  error?: string | null;
  created_at: string;
  updated_at: string;
  download_ready: boolean;
};

type OrderControlRow = {
  id: number;
  sheet_name: string;
  source_row: number;
  article_number: string;
  article_number_raw: string | null;
  order_quantity: number | null;
  current_product_status: OrderControlStatus;
  contract_no: string | null;
  inbound_no: string | null;
  packaging: string | null;
};

type OrderControlResponse = {
  database: string;
  exists: boolean;
  rows: OrderControlRow[];
  total: number;
  limit: number;
  offset: number;
  status_counts: Array<{ status: string; label: string; row_count: number }>;
};

const workflowOptions: Array<{
  id: WorkflowId;
  label: string;
  description: string;
  badge: string;
}> = [
  {
    id: "order_fill",
    label: "Data form 回填",
    description: "使用维护库里的待装柜状态",
    badge: "基础"
  },
  {
    id: "yp_invoice",
    label: "YP invoice",
    description: "从维护库读取数量和价格",
    badge: "发票"
  },
  {
    id: "yp_packing",
    label: "YP packing",
    description: "优先使用本次回填产物",
    badge: "装箱"
  }
];

const fileLabels: Record<FileKey, { label: string; accept: string }> = {
  order_control_file: { label: "Order control.xls", accept: ".xls,.xlsx" },
  data_form_file: { label: "Data form.xlsx", accept: ".xlsx,.xlsm" },
  completed_data_form_file: { label: "已回填 Data form.xlsx", accept: ".xlsx,.xlsm" },
  invoice_template_file: { label: "YP invoice 模板", accept: ".xlsx,.xlsm" },
  packing_template_file: { label: "YP packing 模板", accept: ".xlsx,.xlsm" }
};

const initialFiles: Record<FileKey, File | null> = {
  order_control_file: null,
  data_form_file: null,
  completed_data_form_file: null,
  invoice_template_file: null,
  packing_template_file: null
};

function requiredFiles(selected: WorkflowId[], orderControlReady: boolean): Set<FileKey> {
  const required = new Set<FileKey>();
  if ((selected.includes("order_fill") || selected.includes("yp_invoice")) && !orderControlReady) {
    required.add("order_control_file");
  }
  if (selected.includes("order_fill") || selected.includes("yp_invoice")) {
    required.add("data_form_file");
  }
  if (selected.includes("yp_invoice")) {
    required.add("invoice_template_file");
  }
  if (selected.includes("yp_packing")) {
    required.add("packing_template_file");
    if (!selected.includes("order_fill")) {
      required.add("completed_data_form_file");
    }
  }
  return required;
}

function formatBytes(size: number) {
  if (size < 1024) return `${size} B`;
  if (size < 1024 * 1024) return `${(size / 1024).toFixed(1)} KB`;
  return `${(size / (1024 * 1024)).toFixed(1)} MB`;
}

function formatNumber(value: number | null) {
  if (value === null || value === undefined) return "";
  return Number.isInteger(value) ? String(value) : value.toFixed(2);
}

function valueAt(source: Record<string, unknown>, path: string) {
  return path.split(".").reduce<unknown>((current, key) => {
    if (current && typeof current === "object" && key in current) {
      return (current as Record<string, unknown>)[key];
    }
    return undefined;
  }, source);
}

function summaryRows(summary: Record<string, unknown>) {
  const specs = [
    ["Data form", "filled_target_rows", "回填行数"],
    ["Data form", "matched_articles", "匹配 article"],
    ["Data form", "validation_warning_count", "警告"],
    ["YP invoice", "data_form_articles", "Data form article"],
    ["YP invoice", "matched_articles", "匹配 article"],
    ["YP invoice", "zero_or_missing_articles", "未匹配 article"],
    ["YP packing", "written_rows", "写入行数"],
    ["YP packing", "complete_rows", "完整行"],
    ["YP packing", "rows_with_blanks", "留空行"]
  ] as const;
  const sectionMap: Record<string, string> = {
    "Data form": "order_fill",
    "YP invoice": "yp_invoice",
    "YP packing": "yp_packing"
  };

  return specs.flatMap(([section, metric, label]) => {
    const key = sectionMap[section];
    const sectionData = valueAt(summary, key);
    if (!sectionData || typeof sectionData !== "object") return [];
    const value = (sectionData as Record<string, unknown>)[metric];
    if (value === undefined || value === null) return [];
    return [{ section, label, value: String(value) }];
  });
}

function statusTone(status?: JobStatus) {
  if (status === "succeeded") return "green";
  if (status === "failed") return "red";
  if (status === "running") return "blue";
  return "amber";
}

async function readApiError(response: Response) {
  const payload = await response.json().catch(() => null);
  const detail = payload?.detail;
  if (detail?.missing?.length) {
    return `${detail.message} ${detail.missing.join("、")}`;
  }
  return detail?.message || response.statusText || "请求失败";
}

function FileField({
  fileKey,
  file,
  required,
  onChange
}: {
  fileKey: FileKey;
  file: File | null;
  required: boolean;
  onChange: (key: FileKey, file: File | null) => void;
}) {
  const meta = fileLabels[fileKey];
  return (
    <label className={cn("file-field", required && !file && "file-field--required", file && "file-field--ready")}>
      <input
        type="file"
        accept={meta.accept}
        onChange={(event: ChangeEvent<HTMLInputElement>) =>
          onChange(fileKey, event.target.files?.[0] ?? null)
        }
      />
      <span className="file-field__icon">
        {file ? <FileSpreadsheet size={18} /> : <UploadCloud size={18} />}
      </span>
      <span className="file-field__body">
        <strong>{meta.label}</strong>
        <small>{file ? `${file.name} · ${formatBytes(file.size)}` : required ? "必填" : "可选"}</small>
      </span>
    </label>
  );
}

export default function App() {
  const [selected, setSelected] = useState<WorkflowId[]>(["order_fill"]);
  const [files, setFiles] = useState<Record<FileKey, File | null>>(initialFiles);
  const [job, setJob] = useState<JobResponse | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [isSubmitting, setIsSubmitting] = useState(false);
  const [orderControl, setOrderControl] = useState<OrderControlResponse | null>(null);
  const [orderControlError, setOrderControlError] = useState<string | null>(null);
  const [orderControlSearch, setOrderControlSearch] = useState("");
  const [orderControlStatus, setOrderControlStatus] = useState<"all" | "blank" | "待装柜">("all");
  const [isOrderControlLoading, setIsOrderControlLoading] = useState(false);
  const [isImportingOrderControl, setIsImportingOrderControl] = useState(false);

  const orderControlReady = Boolean(orderControl?.exists);
  const required = useMemo(() => requiredFiles(selected, orderControlReady), [selected, orderControlReady]);
  const missing = useMemo(
    () => Array.from(required).filter((key) => !files[key]).map((key) => fileLabels[key].label),
    [files, required]
  );
  const rows = job?.summary ? summaryRows(job.summary) : [];
  const waitingCount = orderControl?.status_counts.find((item) => item.status === "待装柜")?.row_count ?? 0;

  const fetchOrderControl = useCallback(async () => {
    setIsOrderControlLoading(true);
    setOrderControlError(null);
    const params = new URLSearchParams({
      search: orderControlSearch,
      status: orderControlStatus,
      limit: "100",
      offset: "0"
    });
    try {
      const response = await fetch(`/api/order-control?${params.toString()}`);
      if (!response.ok) throw new Error(await readApiError(response));
      setOrderControl(await response.json());
    } catch (fetchError) {
      setOrderControlError(fetchError instanceof Error ? fetchError.message : "读取维护库失败");
    } finally {
      setIsOrderControlLoading(false);
    }
  }, [orderControlSearch, orderControlStatus]);

  useEffect(() => {
    void fetchOrderControl();
  }, [fetchOrderControl]);

  useEffect(() => {
    if (!job || !["queued", "running"].includes(job.status)) return;
    const timer = window.setInterval(async () => {
      const response = await fetch(`/api/jobs/${job.id}`);
      if (response.ok) {
        setJob(await response.json());
      }
    }, 1200);
    return () => window.clearInterval(timer);
  }, [job?.id, job?.status]);

  function toggleWorkflow(id: WorkflowId) {
    setSelected((current) => {
      if (current.includes(id)) {
        const next = current.filter((item) => item !== id);
        return next.length ? next : current;
      }
      return [...current, id];
    });
  }

  function updateFile(key: FileKey, file: File | null) {
    setFiles((current) => ({ ...current, [key]: file }));
  }

  async function importOrderControl() {
    setError(null);
    const file = files.order_control_file;
    if (!file) {
      setError("请选择 Order control.xls 后再导入维护库。");
      return;
    }
    setIsImportingOrderControl(true);
    const body = new FormData();
    body.append("order_control_file", file);
    try {
      const response = await fetch("/api/order-control/import", { method: "POST", body });
      if (!response.ok) throw new Error(await readApiError(response));
      await fetchOrderControl();
    } catch (importError) {
      setError(importError instanceof Error ? importError.message : "导入维护库失败");
    } finally {
      setIsImportingOrderControl(false);
    }
  }

  async function updateOrderControlStatus(row: OrderControlRow, status: "" | "待装柜") {
    setOrderControlError(null);
    const previous = orderControl;
    if (previous) {
      setOrderControl({
        ...previous,
        rows: previous.rows.map((item) =>
          item.id === row.id ? { ...item, current_product_status: status || null } : item
        )
      });
    }
    try {
      const response = await fetch(`/api/order-control/${row.id}/status`, {
        method: "PATCH",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ status })
      });
      if (!response.ok) throw new Error(await readApiError(response));
      await fetchOrderControl();
    } catch (updateError) {
      if (previous) setOrderControl(previous);
      setOrderControlError(updateError instanceof Error ? updateError.message : "状态保存失败");
    }
  }

  async function startJob() {
    setError(null);
    if (missing.length) {
      setError(`缺少文件：${missing.join("、")}`);
      return;
    }
    setIsSubmitting(true);
    const body = new FormData();
    body.append("workflows", JSON.stringify(selected));
    Object.entries(files).forEach(([key, file]) => {
      if (file) body.append(key, file);
    });
    try {
      const response = await fetch("/api/jobs", { method: "POST", body });
      if (!response.ok) {
        throw new Error(await readApiError(response));
      }
      setJob(await response.json());
    } catch (submitError) {
      setError(submitError instanceof Error ? submitError.message : "提交失败");
    } finally {
      setIsSubmitting(false);
    }
  }

  const running = isSubmitting || job?.status === "queued" || job?.status === "running";

  return (
    <main className="app-shell">
      <header className="topbar">
        <div>
          <p className="eyebrow">Order Fill Workflow</p>
          <h1>三工作流处理台</h1>
        </div>
        <div className="topbar__status">
          <Badge tone={orderControlReady ? "green" : "amber"}>
            <Database size={13} />
            {orderControlReady ? `${waitingCount} 待装柜` : "维护库未导入"}
          </Badge>
          <Badge tone={statusTone(job?.status)}>
            {job ? `${job.status} · ${job.progress}%` : "idle"}
          </Badge>
          <Tooltip content="刷新当前任务状态">
            <Button
              type="button"
              variant="ghost"
              size="icon"
              disabled={!job}
              onClick={async () => {
                if (!job) return;
                const response = await fetch(`/api/jobs/${job.id}`);
                if (response.ok) setJob(await response.json());
              }}
              aria-label="刷新"
            >
              <RefreshCw size={18} />
            </Button>
          </Tooltip>
        </div>
      </header>

      <div className="workspace-grid">
        <Card className="panel panel--workflows">
          <CardHeader>
            <CardTitle>流程</CardTitle>
            <Badge tone="blue">{selected.length} selected</Badge>
          </CardHeader>
          <CardContent>
            <div className="workflow-list">
              {workflowOptions.map((workflow) => (
                <div className="workflow-item" key={workflow.id}>
                  <Checkbox
                    id={workflow.id}
                    checked={selected.includes(workflow.id)}
                    onChange={() => toggleWorkflow(workflow.id)}
                    label={workflow.label}
                    description={workflow.description}
                  />
                  <Badge tone={workflow.id === "order_fill" ? "green" : workflow.id === "yp_invoice" ? "amber" : "blue"}>
                    {workflow.badge}
                  </Badge>
                </div>
              ))}
            </div>
          </CardContent>
        </Card>

        <Card className="panel panel--files">
          <CardHeader>
            <CardTitle>文件</CardTitle>
            <Badge tone={missing.length ? "amber" : "green"}>
              {missing.length ? `${missing.length} missing` : "ready"}
            </Badge>
          </CardHeader>
          <CardContent>
            <div className="file-grid">
              {(Object.keys(fileLabels) as FileKey[]).map((key) => (
                <FileField
                  key={key}
                  fileKey={key}
                  file={files[key]}
                  required={required.has(key)}
                  onChange={updateFile}
                />
              ))}
            </div>
            <div className="file-actions">
              <Button
                type="button"
                variant="secondary"
                disabled={!files.order_control_file || isImportingOrderControl}
                onClick={importOrderControl}
              >
                {isImportingOrderControl ? <Clock3 size={18} /> : <Save size={18} />}
                导入维护库
              </Button>
              <Button type="button" variant="ghost" onClick={() => void fetchOrderControl()}>
                <RefreshCw size={18} />
                刷新维护库
              </Button>
            </div>
          </CardContent>
        </Card>

        <Card className="panel panel--order-control">
          <CardHeader>
            <CardTitle>Order control 维护</CardTitle>
            <Badge tone={orderControlReady ? "green" : "amber"}>
              {orderControlReady ? `${orderControl?.total ?? 0} rows` : "empty"}
            </Badge>
          </CardHeader>
          <CardContent>
            <div className="maintenance-toolbar">
              <label className="search-box">
                <Search size={16} />
                <input
                  value={orderControlSearch}
                  onChange={(event) => setOrderControlSearch(event.target.value)}
                  placeholder="Article / 合同号 / 进仓编号"
                />
              </label>
              <div className="segmented">
                {[
                  ["all", "全部"],
                  ["blank", "空"],
                  ["待装柜", "待装柜"]
                ].map(([value, label]) => (
                  <button
                    key={value}
                    type="button"
                    className={orderControlStatus === value ? "is-active" : ""}
                    onClick={() => setOrderControlStatus(value as "all" | "blank" | "待装柜")}
                  >
                    {label}
                  </button>
                ))}
              </div>
              <Button type="button" variant="ghost" size="icon" onClick={() => void fetchOrderControl()}>
                <RefreshCw size={17} />
              </Button>
            </div>

            {orderControlError ? (
              <Alert tone="danger">
                <AlertCircle size={18} />
                <span>{orderControlError}</span>
              </Alert>
            ) : null}

            {orderControlReady ? (
              <div className="table-wrap">
                <Table>
                  <thead>
                    <tr>
                      <th>Article</th>
                      <th>数量</th>
                      <th>状态</th>
                      <th>Sheet / 行</th>
                      <th>合同号</th>
                      <th>进仓编号</th>
                    </tr>
                  </thead>
                  <tbody>
                    {orderControl?.rows.map((row) => (
                      <tr key={row.id}>
                        <td>
                          <strong>{row.article_number_raw || row.article_number}</strong>
                          <small>{row.article_number}</small>
                        </td>
                        <td>{formatNumber(row.order_quantity)}</td>
                        <td>
                          <div className="status-toggle">
                            <button
                              type="button"
                              className={!row.current_product_status ? "is-active" : ""}
                              onClick={() => void updateOrderControlStatus(row, "")}
                            >
                              空
                            </button>
                            <button
                              type="button"
                              className={row.current_product_status === "待装柜" ? "is-active" : ""}
                              onClick={() => void updateOrderControlStatus(row, "待装柜")}
                            >
                              待装柜
                            </button>
                          </div>
                        </td>
                        <td>
                          <span>{row.sheet_name}</span>
                          <small>#{row.source_row}</small>
                        </td>
                        <td>{row.contract_no || ""}</td>
                        <td>{row.inbound_no || ""}</td>
                      </tr>
                    ))}
                  </tbody>
                </Table>
                {isOrderControlLoading ? <div className="table-loading">加载中</div> : null}
              </div>
            ) : (
              <div className="empty-state">
                <Database size={22} />
                <span>请选择 Order control.xls 并导入维护库</span>
              </div>
            )}
          </CardContent>
        </Card>

        <Card className="panel panel--run">
          <CardHeader>
            <CardTitle>任务</CardTitle>
            {job ? <Badge tone={statusTone(job.status)}>{job.id}</Badge> : null}
          </CardHeader>
          <CardContent>
            <div className="run-stack">
              <div className="action-row">
                <Button type="button" onClick={startJob} disabled={running}>
                  {running ? <Clock3 size={18} /> : <Play size={18} />}
                  {running ? "运行中" : "运行"}
                </Button>
                <Button
                  type="button"
                  variant="secondary"
                  disabled={!job?.download_ready}
                  onClick={() => {
                    if (job?.download_ready) window.location.href = `/api/jobs/${job.id}/download`;
                  }}
                >
                  <Download size={18} />
                  下载结果
                </Button>
              </div>

              {error ? (
                <Alert tone="danger">
                  <AlertCircle size={18} />
                  <span>{error}</span>
                </Alert>
              ) : null}

              {job ? (
                <div className="job-console">
                  <div className="job-console__head">
                    <span>{job.step}</span>
                    <strong>{job.progress}%</strong>
                  </div>
                  <Progress value={job.progress} />
                  {job.status === "failed" && job.error ? (
                    <Alert tone="danger">
                      <AlertCircle size={18} />
                      <span>{job.error}</span>
                    </Alert>
                  ) : null}
                  {job.status === "succeeded" ? (
                    <Alert tone="success">
                      <CheckCircle2 size={18} />
                      <span>结果包已生成</span>
                    </Alert>
                  ) : null}
                </div>
              ) : (
                <div className="empty-state">
                  <PackageCheck size={22} />
                  <span>等待运行</span>
                </div>
              )}
            </div>
          </CardContent>
        </Card>

        <Card className="panel panel--summary">
          <CardHeader>
            <CardTitle>摘要</CardTitle>
            <Badge tone={rows.length ? "green" : "neutral"}>{rows.length} metrics</Badge>
          </CardHeader>
          <CardContent>
            {rows.length ? (
              <Table>
                <thead>
                  <tr>
                    <th>流程</th>
                    <th>指标</th>
                    <th>值</th>
                  </tr>
                </thead>
                <tbody>
                  {rows.map((row) => (
                    <tr key={`${row.section}-${row.label}`}>
                      <td>{row.section}</td>
                      <td>{row.label}</td>
                      <td>{row.value}</td>
                    </tr>
                  ))}
                </tbody>
              </Table>
            ) : (
              <div className="empty-state">
                <FileSpreadsheet size={22} />
                <span>暂无摘要</span>
              </div>
            )}
          </CardContent>
        </Card>
      </div>
    </main>
  );
}
