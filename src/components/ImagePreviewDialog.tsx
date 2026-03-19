import React from "react";
import { Dialog, DialogContent, DialogClose, DialogHeader, DialogTitle, DialogFooter } from "@/components/ui/dialog";
import { Button } from "@/components/ui/button";
import { Badge } from "@/components/ui/badge";
import { Checkbox } from "@/components/ui/checkbox";
import { ScrollArea } from "@/components/ui/scroll-area";
import { Tags } from "lucide-react";

interface ImagePreviewDialogProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  previewSrc: string | null;
  selectedRow: number;
  displayRowNo: (idx: number) => number;
  rowViews: { rowIndex: number; images: string[] }[];
  labelColumns: {
    id: string;
    headerName: string;
    options: string[];
  }[];
  currentLabels: Record<string, string[]>;
  onPreviousRow: () => void;
  onNextRow: () => void;
  onToggleLabel: (rowIndex: number, colId: string, label: string, checked: boolean) => void;
  isPreviousDisabled: boolean;
  isNextDisabled: boolean;
}

const ImagePreviewDialog: React.FC<ImagePreviewDialogProps> = React.memo(({
  open,
  onOpenChange,
  previewSrc,
  selectedRow,
  displayRowNo,
  rowViews,
  labelColumns,
  currentLabels,
  onPreviousRow,
  onNextRow,
  onToggleLabel,
  isPreviousDisabled,
  isNextDisabled
}) => {
  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="w-screen h-screen max-w-none rounded-none p-0">
        <div className="h-full w-full bg-background grid grid-rows-[auto_1fr]">
          {/* 顶部：翻行/关闭 */}
          <div className="px-4 py-3 border-b border-border flex items-center gap-3">
            <div className="text-base font-semibold">大图预览</div>
            <div className="text-sm text-muted-foreground">行 {displayRowNo(selectedRow)}</div>

            <div className="ml-auto flex items-center gap-2">
              <Button
                variant="outline"
                className="h-10 rounded-sm"
                onClick={onPreviousRow}
                disabled={isPreviousDisabled}
              >
                上一行
              </Button>
              <Button
                variant="outline"
                className="h-10 rounded-sm"
                onClick={onNextRow}
                disabled={isNextDisabled}
              >
                下一行
              </Button>
              <Button variant="outline" className="h-10 rounded-sm" onClick={() => onOpenChange(false)}>
                关闭
              </Button>
            </div>
          </div>

          {/* 内容：左大图（全屏可看全） + 右打标 */}
          <div className="min-h-0 grid lg:grid-cols-[1fr_420px]">
            <div className="min-h-0 border-r border-border bg-black">
              <div className="h-full w-full grid place-items-center bg-black">
                {previewSrc ? (
                  <img
                    src={previewSrc}
                    alt="preview"
                    decoding="async"
                    fetchPriority="high"
                    className="w-full h-full object-contain"
                    onError={(e) => {
                      (e.currentTarget as HTMLImageElement).style.opacity = "0.2";
                    }}
                  />
                ) : (
                  <div className="text-sm text-muted-foreground">未选择图片</div>
                )}
              </div>
            </div>

            <div className="min-h-0 flex flex-col">
              <div className="px-4 py-3 border-b border-border">
                <div className="text-base font-semibold flex items-center gap-2">
                  <Tags className="h-4 w-4" />
                  打标
                </div>
                <div className="text-sm text-muted-foreground mt-1">勾选即写入当前行；导出时多选用 | 拼接。</div>
              </div>

              <ScrollArea className="flex-1 min-h-0">
                <div className="p-4 space-y-3">
                  {labelColumns.map((col) => {
                    const selected = currentLabels[col.id] ?? [];
                    return (
                      <div key={col.id} className="border border-border rounded-sm p-3">
                        <div className="flex items-center justify-between gap-3">
                          <div>
                            <div className="text-sm font-medium">{col.headerName || "（未命名）"}</div>
                            <div className="text-xs text-muted-foreground">已选 {selected.length} / {col.options.length}</div>
                          </div>
                          <Badge variant="secondary" className="rounded-sm">{selected.length}</Badge>
                        </div>

                        <div className="mt-3">
                          {col.options.length === 0 ? (
                            <div className="text-sm text-muted-foreground">
                              未配置选项，请点主界面顶部“配置”。
                            </div>
                          ) : (
                            <div className="flex flex-wrap gap-2">
                              {col.options.map((opt) => {
                                const checked = selected.includes(opt);
                                return (
                                  <label
                                    key={opt}
                                    className={
                                      "flex items-center gap-2 px-3 py-2 rounded-sm border cursor-pointer select-none transition-colors " +
                                      (checked ? "border-foreground bg-muted" : "border-border hover:border-foreground")
                                    }
                                  >
                                    <Checkbox
                                      checked={checked}
                                      onCheckedChange={(v) => onToggleLabel(selectedRow, col.id, opt, Boolean(v))}
                                    />
                                    <span className="text-sm">{opt}</span>
                                  </label>
                                );
                              })}
                            </div>
                          )}
                        </div>
                      </div>
                    );
                  })}
                </div>
              </ScrollArea>
            </div>
          </div>
        </div>
      </DialogContent>
    </Dialog>
  );
});

ImagePreviewDialog.displayName = "ImagePreviewDialog";

export default ImagePreviewDialog;