import {
  AlertCircle,
  CheckCircle2,
  Clock3,
  Download,
  FileSpreadsheet,
  PackageCheck,
  Play,
  RefreshCw,
  UploadCloud
} from "lucide-react";
import { ChangeEvent, useEffect, useMemo, useState } from "react";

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

const workflowOptions: Array<{
  id: WorkflowId;
  label: string;
  description: string;
  badge: string;
}> = [
  {
    id: "order_fill",
    label: "Data form 回填",
    description: "Order control + Data form",
    badge: "基础"
  },
  {
    id: "yp_invoice",
    label: "YP invoice",
    description: "复用 Order control 抽取结果",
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

function requiredFiles(selected: WorkflowId[]): Set<FileKey> {
  const required = new Set<FileKey>();
  if (selected.includes("order_fill") || selected.includes("yp_invoice")) {
    required.add("order_control_file");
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

  const required = useMemo(() => requiredFiles(selected), [selected]);
  const missing = useMemo(
    () => Array.from(required).filter((key) => !files[key]).map((key) => fileLabels[key].label),
    [files, required]
  );
  const rows = job?.summary ? summaryRows(job.summary) : [];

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

