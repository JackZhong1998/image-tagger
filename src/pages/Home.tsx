/*
Swiss / International Typographic Style (简洁瑞士风)
- 清晰网格、留白、细线边框
- 以信息层级为主：三栏（行 / 图片+打标 / 文本）
- 组件克制：少阴影、少粗边
*/

import React, { useEffect, useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";
import { toast } from "sonner";

import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Badge } from "@/components/ui/badge";
import { Checkbox } from "@/components/ui/checkbox";
import {
  ResizableHandle,
  ResizablePanel,
  ResizablePanelGroup,
} from "@/components/ui/resizable";
import { ScrollArea } from "@/components/ui/scroll-area";
import {
  Select,
  SelectContent,
  SelectItem,
  SelectTrigger,
  SelectValue,
} from "@/components/ui/select";
import { Alert } from "@/components/ui/alert";
import { Textarea } from "@/components/ui/textarea";
import {
  Dialog,
  DialogContent,
  DialogHeader,
  DialogTitle,
  DialogFooter,
} from "@/components/ui/dialog";

import ImagePreviewDialog from "@/components/ImagePreviewDialog";
import HistoryDialog from "@/components/HistoryDialog";

import { Download, Upload, Tags, Columns, Settings2, Trash2, History, PanelRightClose, PanelRightOpen } from "lucide-react";
import { deleteCachedFile, getCachedFile, listCachedFiles, putCachedFile, type CachedFileRecord } from "@/lib/fileCache";

interface HomeProps {
  targetSection?: string;
}

type Cell = string | number | boolean | null | undefined;

type ParsedTable = {
  fileName: string;
  fileType: "xlsx" | "csv";
  headers: string[];
  rows: Cell[][]; // without header row
  rowOffset: number; // 展示/标注用：对应原始表格行号的偏移（hasHeader?2:1）
};

type ColumnStat = {
  colIndex: number;
  header: string;
  imageCount: number;
  rowHasAny: number;
};

type RowView = { rowIndex: number; images: string[] };

type LabelColumn = {
  id: string;
  headerName: string; // 导出列名
  optionsText: string; // textarea 原始文本（每行一个选项）
  options: string[]; // 解析后的 options
};

type LabelsByRow = Record<number, Record<string, string[]>>; // rowIndex -> colId -> labels

type JsonRender = { kind: "json"; pretty: string } | { kind: "text"; text: string };

function uid() {
  return `${Date.now()}_${Math.random().toString(16).slice(2)}`;
}



function safeJsonParse(input: string): unknown | null {
  try {
    return JSON.parse(input);
  } catch {
    return null;
  }
}

function isLikelyJsonArray(s: string) {
  const t = s.trim();
  return t.startsWith("[") && t.endsWith("]") && t.length >= 2;
}

function extractImageUrlsFromCell(cell: Cell): string[] {
  if (typeof cell !== "string") return [];
  const s = cell.trim();
  if (!isLikelyJsonArray(s)) return [];
  const parsed = safeJsonParse(s);
  if (!Array.isArray(parsed)) return [];

  const urls: string[] = [];
  for (const item of parsed) {
    if (item && typeof item === "object") {
      const url = (item as { url?: unknown }).url;
      if (typeof url === "string" && url.startsWith("http")) urls.push(url);
    }
  }
  return urls;
}

function extractUrlsFromUserPrompt(userPrompt: string): string[] {
  if (!userPrompt) return [];
  const parsed = safeJsonParse(userPrompt);
  if (!parsed || typeof parsed !== "object") return [];

  const urls: string[] = [];
  
  // 递归遍历对象，查找所有url字段
  function findUrls(obj: any) {
    if (obj && typeof obj === "object") {
      if (typeof obj.url === "string" && obj.url.startsWith("http")) {
        urls.push(obj.url);
      }
      for (const key in obj) {
        if (obj.hasOwnProperty(key)) {
          findUrls(obj[key]);
        }
      }
    } else if (Array.isArray(obj)) {
      obj.forEach(item => findUrls(item));
    }
  }

  findUrls(parsed);
  return urls;
}

function downloadBlob(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

function normalizeHeaders(headers: Cell[], colCount: number) {
  const out: string[] = [];
  for (let i = 0; i < colCount; i++) {
    const raw = headers[i];
    const base =
      typeof raw === "string" && raw.trim() ? raw.trim() : `列_${i + 1}`;
    let name = base;
    let k = 2;
    while (out.includes(name)) {
      name = `${base}_${k}`;
      k++;
    }
    out.push(name);
  }
  return out;
}

function inferHasHeader(firstRow: Cell[] | undefined, secondRow: Cell[] | undefined) {
  if (!firstRow) return false;

  const row1JsonCells = firstRow.filter(
    (c) => typeof c === "string" && extractImageUrlsFromCell(c).length > 0
  ).length;
  const row2JsonCells = (secondRow ?? []).filter(
    (c) => typeof c === "string" && extractImageUrlsFromCell(c).length > 0
  ).length;
  if (row1JsonCells === 0 && row2JsonCells > 0) return true;

  const texty = firstRow.filter(
    (c) => typeof c === "string" && c.trim().length > 0 && c.trim().length <= 40
  ).length;
  const numeric = firstRow.filter((c) => typeof c === "number").length;
  return texty >= Math.max(2, numeric + 1);
}

async function parseFile(file: File): Promise<ParsedTable> {
  // Note: 浏览器出于安全原因，无法持久化“本地路径”。我们改为缓存原始文件 Blob，
  // 以便下次无需重新选择文件也能恢复数据。

  const name = file.name;
  const lower = name.toLowerCase();
  const isCsv = lower.endsWith(".csv") || file.type.includes("csv");

  if (isCsv) {
    const text = await file.text();
    const wb = XLSX.read(text, { type: "string" });
    const sheetName = wb.SheetNames[0];
    const ws = wb.Sheets[sheetName];
    const aoa = XLSX.utils.sheet_to_json(ws, {
      header: 1,
      raw: true,
    }) as Cell[][];

    const colCount = Math.max(0, ...aoa.map((r) => r.length));
    const hasHeader = inferHasHeader(aoa[0], aoa[1]);
    const rowOffset = hasHeader ? 2 : 1;
    const headers = normalizeHeaders(hasHeader ? aoa[0] ?? [] : [], colCount);
    const rows = (hasHeader ? aoa.slice(1) : aoa).map((r) => {
      const rr = r.slice(0, colCount);
      while (rr.length < colCount) rr.push(null);
      return rr;
    });

    return { fileName: name, fileType: "csv", headers, rows, rowOffset };
  }

  const ab = await file.arrayBuffer();
  const wb = XLSX.read(ab, { type: "array" });
  const sheetName = wb.SheetNames[0];
  const ws = wb.Sheets[sheetName];
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true }) as Cell[][];

  const colCount = Math.max(0, ...aoa.map((r) => r.length));
  const hasHeader = inferHasHeader(aoa[0], aoa[1]);
  const rowOffset = hasHeader ? 2 : 1;
  const headers = normalizeHeaders(hasHeader ? aoa[0] ?? [] : [], colCount);
  const rows = (hasHeader ? aoa.slice(1) : aoa).map((r) => {
    const rr = r.slice(0, colCount);
    while (rr.length < colCount) rr.push(null);
    return rr;
  });

  return { fileName: name, fileType: "xlsx", headers, rows, rowOffset };
}

function cellToText(v: Cell) {
  if (v === null || v === undefined) return "";
  if (typeof v === "string") return v;
  if (typeof v === "number" || typeof v === "boolean") return String(v);
  return String(v);
}

function parseOptions(text: string) {
  return text
    .split(/\r?\n/)
    .map((x) => x.trim())
    .filter((x) => x.length > 0);
}

function toJsonRender(raw: string): JsonRender {
  const t = (raw ?? "").trim();
  if (!t) return { kind: "text", text: "" };
  try {
    const obj = JSON.parse(t);
    const pretty = JSON.stringify(obj, null, 2);
    return { kind: "json", pretty };
  } catch {
    // fallback: try to extract JSON substring (simple heuristic)
    const first = t.indexOf("{");
    const last = t.lastIndexOf("}");
    if (first >= 0 && last > first) {
      const sub = t.slice(first, last + 1);
      try {
        const obj = JSON.parse(sub);
        const pretty = JSON.stringify(obj, null, 2);
        return { kind: "json", pretty };
      } catch {
        // ignore
      }
    }
    return { kind: "text", text: raw };
  }
}

function makeUniqueHeaders(baseHeaders: string[]) {
  const out: string[] = [];
  for (const h of baseHeaders) {
    const base = h.trim() || "labels";
    let name = base;
    let k = 2;
    while (out.includes(name)) {
      name = `${base}_${k}`;
      k++;
    }
    out.push(name);
  }
  return out;
}

export default function Home({ targetSection }: HomeProps) {
  // 兼容模板的 hash 滚动逻辑（本工具不依赖，但保留无害）
  useEffect(() => {
    if (targetSection) {
      document
        .getElementById(targetSection)
        ?.scrollIntoView({ behavior: "smooth" });
    }
  }, [targetSection]);

  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const [table, setTable] = useState<ParsedTable | null>(null);
  const [selectedRow, setSelectedRow] = useState<number>(0);
  const [imageColumn, setImageColumn] = useState<number | null>(null);

  // 多列标签
  const [labelColumns, setLabelColumns] = useState<LabelColumn[]>(() => {
    try {
      const globalConfig = localStorage.getItem("excel-image-tagger:globalLabelConfig");
      if (globalConfig) {
        const parsed = JSON.parse(globalConfig);
        if (Array.isArray(parsed) && parsed.length > 0) return parsed;
      }
    } catch (e) {
      console.error("Failed to load global label config", e);
    }
    return [
      {
        id: "labels",
        headerName: "labels",
        optionsText: "通过\n不通过\n不确定",
        options: ["通过", "不通过", "不确定"],
      },
    ];
  });
  const [labelsByRow, setLabelsByRow] = useState<LabelsByRow>({});

  const [newLabelColName, setNewLabelColName] = useState<string>("tag_1");

  // 配置模式
  const [configMode, setConfigMode] = useState(false);
  const [localConfigLabelColumns, setLocalConfigLabelColumns] = useState<LabelColumn[]>([]);
  const [localNewLabelColName, setLocalNewLabelColName] = useState<string>("tag_1");
  const configComposingRef = useRef<Record<string, boolean>>({});

  useEffect(() => {
    if (configMode) {
      setLocalConfigLabelColumns(labelColumns);
      setLocalNewLabelColName(newLabelColName);
    }
  }, [configMode, labelColumns, newLabelColName]);

  const handleConfigModeUpdateLocal = (colId: string, patch: Partial<{ headerName: string; optionsText: string }>) => {
    setLocalConfigLabelColumns(prev => prev.map(c => 
      c.id === colId ? { 
        ...c, 
        ...patch,
        ...(patch.optionsText !== undefined ? { options: parseOptions(patch.optionsText) } : {})
      } : c
    ));
  };

  const handleConfigModeBlur = (colId: string, type: 'headerName' | 'optionsText', value: string) => {
    if (type === 'headerName') {
      updateLabelColumn(colId, { headerName: value });
    } else {
      updateLabelColumn(colId, { optionsText: value, options: parseOptions(value) });
    }
  };

  // 历史记录弹窗（浏览器缓存）
  const [historyOpen, setHistoryOpen] = useState(false);
  const [historyItems, setHistoryItems] = useState<CachedFileRecord[]>([]);
  const [activeCacheId, setActiveCacheId] = useState<string | null>(null);

  // 右侧文本面板折叠
  const [textPanelOpen, setTextPanelOpen] = useState(true);

  // 图片放大状态
  const [enlargedImages, setEnlargedImages] = useState<Record<string, boolean>>({});

  // 使用useRef缓存计算结果，避免不必要的重新计算
  const tableRef = useRef(table);
  const columnStatsRef = useRef<ColumnStat[]>([]);
  const defaultImageColumnRef = useRef<number | null>(null);
  const rowViewsRef = useRef<RowView[]>([]);
  const labeledCountRef = useRef(0);
  const headerIndexRef = useRef(new Map<string, number>());

  // 当table变化时才重新计算columnStats
  if (table !== tableRef.current) {
    tableRef.current = table;
    if (!table) {
      columnStatsRef.current = [];
      defaultImageColumnRef.current = null;
      rowViewsRef.current = [];
      labeledCountRef.current = 0;
      headerIndexRef.current = new Map<string, number>();
    } else {
      // 计算columnStats
      columnStatsRef.current = table.headers.map((h, colIndex) => {
        let imageCount = 0;
        let rowHasAny = 0;
        for (const r of table.rows) {
          const urls = extractImageUrlsFromCell(r[colIndex]);
          imageCount += urls.length;
          if (urls.length > 0) rowHasAny++;
        }
        return { colIndex, header: h, imageCount, rowHasAny };
      });

      // 计算defaultImageColumn
      const best = columnStatsRef.current.slice().sort((a, b) => b.imageCount - a.imageCount)[0];
      defaultImageColumnRef.current = best && best.imageCount > 0 ? best.colIndex : null;

      // 计算rowViews
      const col = imageColumn ?? defaultImageColumnRef.current;
      rowViewsRef.current = table.rows.map((r, idx) => {
        const images = col === null ? [] : extractImageUrlsFromCell(r[col]);
        return { rowIndex: idx, images };
      });

      // 计算labeledCount
      let cnt = 0;
      for (let i = 0; i < table.rows.length; i++) {
        const per = labelsByRow[i];
        const hasAny = per && Object.values(per).some((arr) => (arr ?? []).length > 0);
        if (hasAny) cnt++;
      }
      labeledCountRef.current = cnt;

      // 计算headerIndex
      const m = new Map<string, number>();
      table.headers.forEach((h, idx) => m.set(h, idx));
      headerIndexRef.current = m;
    }
  }

  // 当labelsByRow变化时重新计算labeledCount
  useEffect(() => {
    if (table) {
      let cnt = 0;
      for (let i = 0; i < table.rows.length; i++) {
        const per = labelsByRow[i];
        const hasAny = per && Object.values(per).some((arr) => (arr ?? []).length > 0);
        if (hasAny) cnt++;
      }
      labeledCountRef.current = cnt;
    }
  }, [labelsByRow, table]);

  // 当imageColumn或defaultImageColumn变化时重新计算rowViews
  useEffect(() => {
    if (table) {
      const col = imageColumn ?? defaultImageColumnRef.current;
      rowViewsRef.current = table.rows.map((r, idx) => {
        const images = col === null ? [] : extractImageUrlsFromCell(r[col]);
        return { rowIndex: idx, images };
      });
    }
  }, [imageColumn, table]);

  const columnStats = columnStatsRef.current;
  const defaultImageColumn = defaultImageColumnRef.current;
  const effectiveImageColumn = imageColumn ?? defaultImageColumn;
  const rowViews = rowViewsRef.current;
  const labeledCount = labeledCountRef.current;
  const headerIndex = headerIndexRef.current;

  const userPromptCol = headerIndex.get("user_prompt");
  const toolCallParamCol = headerIndex.get("tool_call_param");

  const currentRowData = useMemo(() => {
    if (!table) return null;
    const r = table.rows[selectedRow];
    if (!r) return null;
    const user_prompt = userPromptCol !== undefined ? cellToText(r[userPromptCol]) : "";
    const tool_call_param = toolCallParamCol !== undefined ? cellToText(r[toolCallParamCol]) : "";
    const user_prompt_urls = extractUrlsFromUserPrompt(user_prompt);
    return {
      user_prompt,
      tool_call_param,
      user_prompt_render: toJsonRender(user_prompt),
      tool_call_param_render: toJsonRender(tool_call_param),
      user_prompt_urls,
    };
  }, [table, selectedRow, userPromptCol, toolCallParamCol]);

  const currentLabels = useMemo(() => labelsByRow[selectedRow] ?? {}, [labelsByRow, selectedRow]);

  const displayRowNo = (idx: number) => {
    if (!table) return idx + 1;
    return (table.rowOffset ?? 1) + idx;
  };



  // 当 labelsByRow 变化时持久化到 localStorage（按 cacheId 分类）
  useEffect(() => {
    if (!activeCacheId) return;
    try {
      localStorage.setItem(`excel-image-tagger:records:${activeCacheId}`, JSON.stringify(labelsByRow));
    } catch (e) {
      console.error("Failed to save records", e);
    }
  }, [labelsByRow, activeCacheId]);

  // 当 labelColumns 变化时持久化到全局 localStorage
  useEffect(() => {
    try {
      localStorage.setItem("excel-image-tagger:globalLabelConfig", JSON.stringify(labelColumns));
    } catch (e) {
      console.error("Failed to save global label config", e);
    }
  }, [labelColumns]);

  // 当加载新表格时：重置状态，并自动选最佳图片列
  useEffect(() => {
    if (!table || !activeCacheId) return;
    setSelectedRow(0);
    
    // 优先从该文件的专属缓存中恢复 labelsByRow
    try {
      const recordsRaw = localStorage.getItem(`excel-image-tagger:records:${activeCacheId}`);
      if (recordsRaw) {
        const parsed = JSON.parse(recordsRaw);
        if (parsed && typeof parsed === "object") {
          setLabelsByRow(parsed);
        } else {
          setLabelsByRow({});
        }
      } else {
        setLabelsByRow({});
      }
    } catch (e) {
      console.error("Failed to load records for file", e);
      setLabelsByRow({});
    }

    setImageColumn(defaultImageColumn);
  }, [table, defaultImageColumn, activeCacheId]);

  // 恢复上次会话（从浏览器缓存加载原始文件）
  useEffect(() => {
    (async () => {
      try {
        const raw = localStorage.getItem("excel-image-tagger:lastSession");
        if (!raw) return;
        const s = JSON.parse(raw);
        if (!s?.cacheId) return;
        const rec = await getCachedFile(String(s.cacheId));
        if (!rec) return;

        const buf = await rec.blob.arrayBuffer();
        const file = new File([buf], rec.name, { type: rec.type, lastModified: rec.lastModified });
        const t = await parseFile(file);
        setTable(t);
        setActiveCacheId(rec.id);

        // restore labels/config
        if (Array.isArray(s.labelColumns)) setLabelColumns(s.labelColumns);
        
        // 尝试加载该 cacheId 对应的记录
        const recordsRaw = localStorage.getItem(`excel-image-tagger:records:${rec.id}`);
        if (recordsRaw) {
          try {
            const parsed = JSON.parse(recordsRaw);
            if (parsed && typeof parsed === "object") {
              setLabelsByRow(parsed);
            } else if (s.labelsByRow && typeof s.labelsByRow === "object") {
              setLabelsByRow(s.labelsByRow);
            }
          } catch {
            if (s.labelsByRow && typeof s.labelsByRow === "object") setLabelsByRow(s.labelsByRow);
          }
        } else if (s.labelsByRow && typeof s.labelsByRow === "object") {
          setLabelsByRow(s.labelsByRow);
        }

        if (typeof s.imageColumn === "number" || s.imageColumn === null) setImageColumn(s.imageColumn);
        if (typeof s.selectedRow === "number") setSelectedRow(s.selectedRow);
      } catch {
        // ignore
      }
    })();
  }, []);

  // 历史记录弹窗打开时加载列表
  useEffect(() => {
    if (!historyOpen) return;
    (async () => {
      try {
        const items = await listCachedFiles();
        setHistoryItems(items);
      } catch {
        setHistoryItems([]);
      }
    })();
  }, [historyOpen]);

  // 当 selectedRow 或 imageColumn 变化时持久化到 lastSession
  useEffect(() => {
    if (!activeCacheId) return;
    try {
      localStorage.setItem(
        "excel-image-tagger:lastSession",
        JSON.stringify({
          cacheId: activeCacheId,
          imageColumn,
          labelColumns,
          labelsByRow,
          selectedRow,
        })
      );
    } catch (e) {
      console.error("Failed to save session", e);
    }
  }, [activeCacheId, imageColumn, labelColumns, labelsByRow, selectedRow]);

  // 键盘上下键切换行（避免在输入框内触发）
  useEffect(() => {
    function isTypingTarget(el: EventTarget | null) {
      const t = el as HTMLElement | null;
      if (!t) return false;
      const tag = (t.tagName || "").toLowerCase();
      return tag === "input" || tag === "textarea" || (t as { isContentEditable?: boolean }).isContentEditable;
    }

    function goRow(delta: number) {
      if (!table) return;
      const next = Math.min(table.rows.length - 1, Math.max(0, selectedRow + delta));
      if (next === selectedRow) return;
      setSelectedRow(next);
      // 重置放大状态，避免切换行后图片仍保持放大状态
      setEnlargedImages({});
    }

    const onKeyDown = (e: KeyboardEvent) => {
      if (e.metaKey || e.ctrlKey || e.altKey) return;
      if (isTypingTarget(e.target)) return;
      if (e.key === "ArrowUp") {
        e.preventDefault();
        goRow(-1);
      }
      if (e.key === "ArrowDown") {
        e.preventDefault();
        goRow(1);
      }
    };

    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [table, selectedRow, rowViews]);

  async function onPickFile(file: File) {
    const id = toast.loading("正在解析文件…");
    try {
      // cache original file blob to IndexedDB
      const cacheId = uid();
      await putCachedFile({
        id: cacheId,
        name: file.name,
        type: file.type || (file.name.toLowerCase().endsWith(".csv") ? "text/csv" : "application/octet-stream"),
        size: file.size,
        lastModified: file.lastModified,
        savedAt: Date.now(),
        blob: new Blob([await file.arrayBuffer()], { type: file.type || "application/octet-stream" }),
      });
      setActiveCacheId(cacheId);

      const t = await parseFile(file);
      setTable(t);

      toast.success(`已加载：${t.fileName}（${t.rows.length} 行）`, { id });
    } catch (e: unknown) {
      console.error(e);
      toast.error(`解析失败：${(e as Error)?.message ?? "未知错误"}`, { id });
    }
  }

  function toggleLabel(rowIndex: number, colId: string, label: string, checked: boolean) {
    setLabelsByRow((prev) => {
      const perRow = prev[rowIndex] ?? {};
      const cur = new Set(perRow[colId] ?? []);
      if (checked) cur.add(label);
      else cur.delete(label);
      return { ...prev, [rowIndex]: { ...perRow, [colId]: Array.from(cur) } };
    });
  }

  function addLabelColumn() {
    const headerName = newLabelColName.trim();
    if (!headerName) {
      toast.error("请先输入该标签列的表头名");
      return;
    }
    if (labelColumns.some((c) => c.headerName === headerName)) {
      toast.error("该表头名已存在（请换一个）");
      return;
    }
    setLabelColumns((prev) => [
      ...prev,
      {
        id: uid(),
        headerName,
        optionsText: "",
        options: [],
      },
    ]);
    setNewLabelColName((prev) => {
      const m = prev.match(/^(.*?)(\d+)$/);
      if (!m) return "tag_2";
      const base = m[1];
      const n = Number(m[2] || "1") + 1;
      return `${base}${n}`;
    });
  }

  const updateLabelColumn = React.useCallback((colId: string, patch: Partial<LabelColumn>) => {
    setLabelColumns((prev) => prev.map((c) => (c.id === colId ? { ...c, ...patch } : c)));
  }, []);

  function removeLabelColumn(colId: string) {
    setLabelColumns((prev) => prev.filter((c) => c.id !== colId));
    setLabelsByRow((prev) => {
      const out: LabelsByRow = {};
      for (const [k, v] of Object.entries(prev)) {
        const rowIndex = Number(k);
        // eslint-disable-next-line @typescript-eslint/no-unused-vars
        const { [colId]: _, ...rest } = v;
        out[rowIndex] = rest;
      }
      return out;
    });
  }

  function exportTable() {
    if (!table) return;

    const labelHeaders = makeUniqueHeaders(
      labelColumns.map((c) => (c.headerName || "labels").trim() || "labels")
    );

    const headers = [...table.headers, ...labelHeaders];
    const aoa: (string | number | boolean | null | undefined)[][] = [headers];

    for (let i = 0; i < table.rows.length; i++) {
      const base = table.rows[i].slice();
      const perRow = labelsByRow[i] ?? {};
      const labelCells = labelColumns.map((c) => (perRow[c.id] ?? []).join("|"));
      aoa.push([...base, ...labelCells]);
    }

    const ws = XLSX.utils.aoa_to_sheet(aoa);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Sheet1");

    if (table.fileType === "csv") {
      const csv = XLSX.utils.sheet_to_csv(ws);
      downloadBlob(
        new Blob([csv], { type: "text/csv;charset=utf-8" }),
        table.fileName.replace(/\.[^.]+$/, "") + "_labeled.csv"
      );
      toast.success("已导出 CSV");
      return;
    }

    const out = XLSX.write(wb, { bookType: "xlsx", type: "array" });
    downloadBlob(
      new Blob([out], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      }),
      table.fileName.replace(/\.[^.]+$/, "") + "_labeled.xlsx"
    );
    toast.success("已导出 XLSX");
  }

  return (
    <div className="h-screen w-screen bg-background text-foreground flex flex-col">
      <input
        ref={fileInputRef}
        type="file"
        accept=".xlsx,.xls,.csv"
        className="hidden"
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) onPickFile(f);
          e.currentTarget.value = "";
        }}
      />

      <main className="w-full flex-1 min-h-0 p-4">
        {!table ? (
          <div className="h-full w-full grid place-items-center">
            <div className="w-full max-w-3xl">
              <div className="text-3xl font-semibold tracking-tight">表格图片打标工具</div>
              <div className="mt-2 text-muted-foreground">
                上传 Excel/CSV → 自动从每行 JSON 中抽取图片链接 → 逐行打标 → 导出追加标签列。
              </div>

              <div className="mt-6 flex items-center gap-3">
                <Button
                  variant="outline"
                  className="h-11 rounded-sm"
                  onClick={() => fileInputRef.current?.click()}
                >
                  <Upload className="h-4 w-4" />
                  上传表格
                </Button>
              </div>

              <div className="mt-6 text-sm text-muted-foreground leading-relaxed">
                <div className="font-medium text-foreground">要求：</div>
                <ul className="list-disc pl-5 mt-2 space-y-1">
                  <li>图片列单元格为 JSON 数组，数组元素含 <code className="font-mono">url</code> 字段（http 开头）。</li>
                  <li>若存在 <code className="font-mono">user_prompt</code> / <code className="font-mono">tool_call_param</code> 两列，会在右侧显示。</li>
                </ul>
              </div>
            </div>
          </div>
        ) : (
          <ResizablePanelGroup
            direction="horizontal"
            className="h-full min-h-0 border border-border rounded-sm"
          >
            {/* 左：行 */}
            <ResizablePanel defaultSize={22} minSize={16}>
              <div className="h-full min-h-0 flex flex-col">
                <div className="p-3 border-b border-border">
                  <div className="flex items-center justify-between gap-2">
                    <Button
                      variant="outline"
                      size="icon"
                      className="h-9 w-9 rounded-sm"
                      onClick={() => setHistoryOpen(true)}
                      title="历史记录"
                    >
                      <History className="h-4 w-4" />
                    </Button>
                    <div>
                      <div className="text-base font-semibold">行</div>
                      <div className="text-sm text-muted-foreground">
                        {table.fileName} · {table.rows.length} 行
                      </div>
                    </div>
                    <Badge variant="secondary" className="rounded-sm">
                      {labeledCount}/{table.rows.length}
                    </Badge>
                  </div>

                  <div className="mt-3">
                    <div className="text-sm text-muted-foreground mb-1">图片列</div>
                    <Select
                      value={effectiveImageColumn === null ? "__none__" : String(effectiveImageColumn)}
                      onValueChange={(v) => setImageColumn(v === "__none__" ? null : Number(v))}
                    >
                      <SelectTrigger className="h-10 rounded-sm">
                        <SelectValue placeholder="选择图片列" />
                      </SelectTrigger>
                      <SelectContent>
                        <SelectItem value="__none__">（不从任何列抽图）</SelectItem>
                        {columnStats
                          .slice()
                          .sort((a, b) => b.imageCount - a.imageCount)
                          .map((c) => (
                            <SelectItem key={c.colIndex} value={String(c.colIndex)}>
                              {c.header} · {c.rowHasAny} 行 / {c.imageCount} 张
                            </SelectItem>
                          ))}
                      </SelectContent>
                    </Select>
                  </div>
                </div>

                <ScrollArea className="flex-1 min-h-0">
                  <div className="p-2">
                    {rowViews.map((r) => {
                      const active = r.rowIndex === selectedRow;
                      const per = labelsByRow[r.rowIndex] ?? {};
                      const tagCount = Object.values(per).reduce((acc, x) => acc + (x?.length ?? 0), 0);
                      return (
                        <button
                          key={r.rowIndex}
                          onClick={() => setSelectedRow(r.rowIndex)}
                          className={
                            "w-full text-left px-3 py-2 mb-2 rounded-sm border transition-colors " +
                            (active
                              ? "border-foreground bg-muted"
                              : "border-border hover:border-foreground")
                          }
                        >
                          <div className="flex items-center justify-between gap-2">
                            <div className="text-sm font-medium">行 {displayRowNo(r.rowIndex)}</div>
                            <div className="flex items-center gap-1 text-xs text-muted-foreground">
                              <span>{r.images.length} 图</span>
                              <span>·</span>
                              <span>{tagCount} 标</span>
                            </div>
                          </div>
                        </button>
                      );
                    })}
                  </div>
                </ScrollArea>
              </div>
            </ResizablePanel>

            <ResizableHandle withHandle />

            {/* 中：工具栏 + 图片 + 打标 */}
            <ResizablePanel defaultSize={56} minSize={38}>
              <div className="h-full min-h-0 flex flex-col">
                {/* 中间顶部工具栏 */}
                <div className="px-4 py-3 border-b border-border flex items-center gap-2">
                  <div className="text-base font-semibold mr-2">预览</div>

                  <Button variant="outline" className="h-10 rounded-sm" onClick={() => fileInputRef.current?.click()}>
                    <Upload className="h-4 w-4" />
                    上传
                  </Button>

                  <Button className="h-10 rounded-sm" onClick={exportTable}>
                    <Download className="h-4 w-4" />
                    导出
                  </Button>

                  <div className="ml-auto flex items-center gap-2">
                    <div className="text-xs text-muted-foreground mr-2">↑/↓ 键切换行</div>
                    <Button
                      variant="outline"
                      size="icon"
                      className="h-10 w-10 rounded-sm"
                      onClick={() => setTextPanelOpen((v) => !v)}
                      title={textPanelOpen ? "收起右侧文本" : "展开右侧文本"}
                    >
                      {textPanelOpen ? <PanelRightClose className="h-4 w-4" /> : <PanelRightOpen className="h-4 w-4" />}
                    </Button>
                    <div className="text-sm text-muted-foreground">
                      行 {displayRowNo(selectedRow)} · {rowViews[selectedRow]?.images.length ?? 0} 张图
                    </div>
                  </div>
                </div>

                <div className="flex-1 min-h-0 flex flex-col">
                  {/* 图片区：铺开、看全图、无序号 */}
                  <ScrollArea className="flex-1 min-h-0 p-2">
                    {(rowViews[selectedRow]?.images.length ?? 0) === 0 ? (
                      <Alert className="rounded-sm border border-border">
                        这一行没有解析到图片：请切换“图片列”，或检查该单元格 JSON 是否为数组且包含 url。
                      </Alert>
                    ) : (
                      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 2xl:grid-cols-4 gap-2">
                        {rowViews[selectedRow]?.images.map((src, idx) => {
                          const isEnlarged = enlargedImages[src + idx];
                          return (
                            <div
                              key={src + idx}
                              className={`border border-border rounded-sm bg-card transition-all duration-300 ${isEnlarged ? 'col-span-1 md:col-span-2 lg:col-span-2 xl:col-span-2' : ''}`}
                            >
                              <button
                                type="button"
                                className="block w-full text-left hover:border-foreground transition-colors p-1"
                                onClick={() => {
                                  setEnlargedImages(prev => ({
                                    ...prev,
                                    [src + idx]: !prev[src + idx]
                                  }));
                                }}
                              >
                                <div className="w-full bg-muted/30">
                                  <img
                                    src={src}
                                    alt="img"
                                    loading="lazy"
                                    className="w-full h-auto object-contain transition-all duration-300"
                                    onError={(e) => {
                                      (e.currentTarget as HTMLImageElement).style.opacity = "0.2";
                                    }}
                                  />
                                </div>
                              </button>
                            </div>
                          );
                        })}
                      </div>
                    )}

                    {/* user_prompt 中的 URL 图片 */}
                    {currentRowData?.user_prompt_urls && currentRowData.user_prompt_urls.length > 0 && (
                      <div className="mt-6">
                        <div className="text-sm font-medium mb-2">user_prompt 中的图片</div>
                        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 2xl:grid-cols-4 gap-2">
                          {currentRowData.user_prompt_urls.map((src, idx) => {
                            const key = `user_prompt_${src}_${idx}`;
                            const isEnlarged = enlargedImages[key];
                            return (
                              <div
                                key={key}
                                className={`border border-border rounded-sm bg-card transition-all duration-300 ${isEnlarged ? 'col-span-1 md:col-span-2 lg:col-span-2 xl:col-span-2' : ''}`}
                              >
                                <button
                                  type="button"
                                  className="block w-full text-left hover:border-foreground transition-colors p-1"
                                  onClick={() => {
                                    setEnlargedImages(prev => ({
                                      ...prev,
                                      [key]: !prev[key]
                                    }));
                                  }}
                                >
                                  <div className="w-full bg-muted/30">
                                    <img
                                      src={src}
                                      alt="user_prompt_img"
                                      loading="lazy"
                                      className="w-full h-auto object-contain transition-all duration-300"
                                      onError={(e) => {
                                        (e.currentTarget as HTMLImageElement).style.opacity = "0.2";
                                      }}
                                    />
                                  </div>
                                </button>
                              </div>
                            );
                          })}
                        </div>
                      </div>
                    )}
                  </ScrollArea>

                  {/* 打标区：底部固定，可滚动 */}
                  <div className="bg-background border-t border-border flex flex-col" style={{ maxHeight: '40vh' }}>
                    <div className="flex items-center justify-between gap-2 px-4 py-3 border-b border-border flex-shrink-0">
                      <div className="flex items-center gap-2">
                        <Tags className="h-4 w-4" />
                        <div className="text-sm font-semibold">{configMode ? "配置打标" : "打标"}</div>
                      </div>
                      <Button
                        variant="outline"
                        size="sm"
                        className="h-8 rounded-sm"
                        onClick={() => setConfigMode(!configMode)}
                      >
                        <Settings2 className="h-4 w-4 mr-1" />
                        {configMode ? "返回" : "配置"}
                      </Button>
                    </div>

                    <ScrollArea className="flex-1 min-h-0">
                      <div className="p-4 space-y-3">
                        {configMode ? (
                          // 配置模式
                          <>
                            {localConfigLabelColumns.map((col) => (
                              <div key={col.id} className="border border-border rounded-sm p-3">
                                <div className="flex items-start justify-between gap-3 mb-3">
                                  <div className="space-y-2">
                                    <div className="text-sm font-medium">表头名称</div>
                                    <Input
                                      value={col.headerName}
                                      onChange={(e) => handleConfigModeUpdateLocal(col.id, { headerName: e.target.value })}
                                      onBlur={(e) => handleConfigModeBlur(col.id, 'headerName', e.target.value)}
                                      onCompositionStart={() => { configComposingRef.current[col.id + '_header'] = true; }}
                                      onCompositionEnd={(e) => {
                                        configComposingRef.current[col.id + '_header'] = false;
                                        handleConfigModeBlur(col.id, 'headerName', e.currentTarget.value);
                                      }}
                                      className="h-9 rounded-sm w-64"
                                    />
                                  </div>
                                  {localConfigLabelColumns.length > 1 ? (
                                    <Button
                                      variant="destructive"
                                      size="sm"
                                      className="h-9 rounded-sm"
                                      onClick={() => removeLabelColumn(col.id)}
                                    >
                                      <Trash2 className="h-4 w-4" />
                                    </Button>
                                  ) : null}
                                </div>
                                <div className="space-y-2">
                                  <div className="text-sm font-medium">选项（每行一个）</div>
                                  <Textarea
                                    value={col.optionsText}
                                    onChange={(e) => handleConfigModeUpdateLocal(col.id, { optionsText: e.target.value })}
                                    onBlur={(e) => handleConfigModeBlur(col.id, 'optionsText', e.target.value)}
                                    onCompositionStart={() => { configComposingRef.current[col.id + '_options'] = true; }}
                                    onCompositionEnd={(e) => {
                                      configComposingRef.current[col.id + '_options'] = false;
                                      handleConfigModeBlur(col.id, 'optionsText', e.currentTarget.value);
                                    }}
                                    className="min-h-[100px] rounded-sm font-mono text-sm"
                                    placeholder="例如：\n通过\n不通过\n不确定"
                                  />
                                </div>
                              </div>
                            ))}
                            <div className="flex items-center gap-2">
                              <Input
                                value={localNewLabelColName}
                                onChange={(e) => setLocalNewLabelColName(e.target.value)}
                                onBlur={(e) => setNewLabelColName(e.target.value)}
                                onCompositionEnd={(e) => setNewLabelColName(e.currentTarget.value)}
                                placeholder="新标签列表头…"
                                className="h-9 rounded-sm w-64"
                              />
                              <Button variant="outline" className="h-9 rounded-sm" onClick={() => {
                                setNewLabelColName(localNewLabelColName);
                                addLabelColumn();
                              }}>
                                <Columns className="h-4 w-4 mr-1" />
                                添加列
                              </Button>
                            </div>
                          </>
                        ) : (
                          // 打标模式
                          labelColumns.map((col) => {
                            const selected = currentLabels[col.id] ?? [];
                            return (
                              <div key={col.id} className="border border-border rounded-sm p-3">
                                <div className="flex items-center justify-between gap-2 mb-3">
                                  <div className="text-sm font-medium">{col.headerName || "（未命名）"}</div>
                                  <Badge variant="secondary" className="rounded-sm text-sm">
                                    {selected.length}
                                  </Badge>
                                </div>

                                <div>
                                  {col.options.length === 0 ? (
                                    <div className="text-sm text-muted-foreground">
                                      未配置选项，请点右上角“配置”。
                                    </div>
                                  ) : (
                                    <div className="flex flex-wrap gap-2">
                                      {col.options.map((opt) => {
                                        const checked = selected.includes(opt);
                                        return (
                                          <label
                                            key={opt}
                                            className={
                                              "flex items-center gap-2 px-3 py-2 rounded-sm border cursor-pointer select-none transition-colors text-sm " +
                                              (checked
                                                ? "border-foreground bg-muted"
                                                : "border-border hover:border-foreground")
                                            }
                                          >
                                            <Checkbox
                                              checked={checked}
                                              onCheckedChange={(v) =>
                                                toggleLabel(selectedRow, col.id, opt, Boolean(v))
                                              }
                                              className="h-4 w-4"
                                            />
                                            <span>{opt}</span>
                                          </label>
                                        );
                                      })}
                                    </div>
                                  )}
                                </div>
                              </div>
                            );
                          })
                        )}
                      </div>
                    </ScrollArea>
                  </div>
                </div>
              </div>
            </ResizablePanel>

            <ResizableHandle withHandle />

            {/* 右：文本 */}
            {textPanelOpen ? (
              <ResizablePanel defaultSize={22} minSize={18}>
                <div className="h-full min-h-0 flex flex-col">
                <div className="p-3 border-b border-border">
                  <div className="text-base font-semibold">文本</div>
                  <div className="text-sm text-muted-foreground">
                    user_prompt / tool_call_param
                  </div>
                </div>

                <div className="flex-1 min-h-0 grid grid-rows-2">
                  <div className="min-h-0 border-b border-border">
                    <div className="px-3 py-2 text-sm font-medium border-b border-border">user_prompt</div>
                    <ScrollArea className="h-full">
                      <div className="p-3 text-sm leading-relaxed whitespace-pre-wrap break-words">
                        {currentRowData?.user_prompt_render?.kind === "json" ? (
                          <pre className="font-mono text-xs leading-relaxed whitespace-pre-wrap break-words">
                            {currentRowData.user_prompt_render.pretty}
                          </pre>
                        ) : (
                          <div className="whitespace-pre-wrap break-words">{currentRowData?.user_prompt || ""}</div>
                        )}
                      </div>
                    </ScrollArea>
                  </div>

                  <div className="min-h-0">
                    <div className="px-3 py-2 text-sm font-medium border-b border-border">tool_call_param</div>
                    <ScrollArea className="h-full">
                      <div className="p-3 text-sm leading-relaxed whitespace-pre-wrap break-words">
                        {currentRowData?.tool_call_param_render?.kind === "json" ? (
                          <pre className="font-mono text-xs leading-relaxed whitespace-pre-wrap break-words">
                            {currentRowData.tool_call_param_render.pretty}
                          </pre>
                        ) : (
                          <div className="whitespace-pre-wrap break-words">{currentRowData?.tool_call_param || ""}</div>
                        )}
                      </div>
                    </ScrollArea>
                  </div>
                </div>
                </div>
              </ResizablePanel>
            ) : null}
          </ResizablePanelGroup>
        )}
      </main>



      {/* 历史记录弹窗：浏览器缓存 */}
      <Dialog open={historyOpen} onOpenChange={setHistoryOpen}>
        <DialogContent className="max-w-3xl">
          <DialogHeader>
            <DialogTitle>已上传文件（浏览器缓存）</DialogTitle>
          </DialogHeader>

          <div className="text-sm text-muted-foreground">
            说明：浏览器无法持久化本地文件路径；这里缓存的是原始文件内容（Blob）+ 元信息，可一键恢复、下载、删除。
          </div>

          <ScrollArea className="max-h-[60vh] mt-4">
            <div className="space-y-3 pr-3">
              {historyItems.length === 0 ? (
                <div className="text-sm text-muted-foreground">暂无缓存记录</div>
              ) : (
                historyItems.map((it) => (
                  <div key={it.id} className="border border-border rounded-sm p-4">
                    <div className="flex items-start justify-between gap-3">
                      <div>
                        <div className="text-base font-semibold">{it.name}</div>
                        <div className="text-sm text-muted-foreground mt-1">
                          {Math.round((it.size ?? 0) / 1024)} KB · 保存时间：{new Date(it.savedAt).toLocaleString()}
                        </div>
                      </div>
                      <div className="flex items-center gap-2">
                        <Button
                          variant="outline"
                          className="h-10 rounded-sm"
                          onClick={async () => {
                            const rec = await getCachedFile(it.id);
                            if (!rec) return;
                            const buf = await rec.blob.arrayBuffer();
                            const file = new File([buf], rec.name, { type: rec.type, lastModified: rec.lastModified });
                            const tId = toast.loading("正在恢复…");
                            try {
                              const t = await parseFile(file);
                              setTable(t);
                              setActiveCacheId(rec.id);
                              setHistoryOpen(false);
                              setSelectedRow(0);
                              toast.success("已恢复文件", { id: tId });
                            } catch (e: unknown) {
                              toast.error(`恢复失败：${(e as Error)?.message ?? "未知错误"}`, { id: tId });
                            }
                          }}
                        >
                          载入
                        </Button>
                        <Button
                          variant="outline"
                          className="h-10 rounded-sm"
                          onClick={async () => {
                            const rec = await getCachedFile(it.id);
                            if (!rec) return;
                            downloadBlob(rec.blob, rec.name);
                          }}
                        >
                          下载
                        </Button>
                        <Button
                          variant="destructive"
                          className="h-10 rounded-sm"
                          onClick={async () => {
                            await deleteCachedFile(it.id);
                            setHistoryItems((p) => p.filter((x) => x.id !== it.id));
                            if (activeCacheId === it.id) setActiveCacheId(null);
                          }}
                        >
                          删除
                        </Button>
                      </div>
                    </div>
                  </div>
                ))
              )}
            </div>
          </ScrollArea>

          <DialogFooter>
            <Button variant="outline" className="rounded-sm" onClick={() => setHistoryOpen(false)}>
              关闭
            </Button>
          </DialogFooter>
        </DialogContent>
      </Dialog>


    </div>
  );
}
