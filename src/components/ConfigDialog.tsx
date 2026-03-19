import React, { useState, useRef, useEffect } from "react";
import { Dialog, DialogContent, DialogHeader, DialogTitle, DialogFooter } from "@/components/ui/dialog";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Textarea } from "@/components/ui/textarea";
import { ScrollArea } from "@/components/ui/scroll-area";
import { Trash2 } from "lucide-react";

interface ConfigDialogProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  labelColumns: {
    id: string;
    headerName: string;
    optionsText: string;
    options: string[];
  }[];
  onUpdateLabelColumn: (colId: string, patch: Partial<{
    headerName: string;
    optionsText: string;
    options: string[];
  }>) => void;
  onRemoveLabelColumn: (colId: string) => void;
  parseOptions: (text: string) => string[];
}

const ConfigDialog: React.FC<ConfigDialogProps> = React.memo(({
  open,
  onOpenChange,
  labelColumns,
  onUpdateLabelColumn,
  onRemoveLabelColumn,
  parseOptions
}) => {
  const [localLabelColumns, setLocalLabelColumns] = useState(labelColumns);
  const composingRef = useRef<Record<string, boolean>>({});

  useEffect(() => {
    if (open) {
      setLocalLabelColumns(labelColumns);
    }
  }, [open, labelColumns]);

  const handleUpdateLocal = (colId: string, patch: Partial<{ headerName: string; optionsText: string }>) => {
    setLocalLabelColumns(prev => prev.map(c => 
      c.id === colId ? { 
        ...c, 
        ...patch,
        ...(patch.optionsText !== undefined ? { options: parseOptions(patch.optionsText) } : {})
      } : c
    ));
  };

  const handleBlur = (colId: string, type: 'headerName' | 'optionsText', value: string) => {
    if (type === 'headerName') {
      onUpdateLabelColumn(colId, { headerName: value });
    } else {
      onUpdateLabelColumn(colId, { optionsText: value, options: parseOptions(value) });
    }
  };

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="max-w-3xl">
        <DialogHeader>
          <DialogTitle>配置标签列</DialogTitle>
        </DialogHeader>

        <div className="text-sm text-muted-foreground">
          这里一次性维护所有标签列：修改“导出表头名”，以及“选项（每行一个）”。
        </div>

        <ScrollArea className="max-h-[60vh] mt-4">
          <div className="space-y-4 pr-3">
            {localLabelColumns.map((col) => (
              <div key={col.id} className="border border-border rounded-sm p-4">
                <div className="flex items-start justify-between gap-3">
                  <div>
                    <div className="text-base font-semibold">{col.headerName || "（未命名）"}</div>
                    <div className="text-sm text-muted-foreground">选项数：{col.options.length}</div>
                  </div>
                  {localLabelColumns.length > 1 ? (
                    <Button
                      variant="destructive"
                      className="h-10 rounded-sm"
                      onClick={() => onRemoveLabelColumn(col.id)}
                    >
                      <Trash2 className="h-4 w-4" />
                      删除
                    </Button>
                  ) : null}
                </div>

                <div className="grid md:grid-cols-2 gap-3 mt-4">
                  <div className="space-y-2">
                    <div className="text-sm font-medium">导出表头名</div>
                    <Input
                      value={col.headerName}
                      onChange={(e) => handleUpdateLocal(col.id, { headerName: e.target.value })}
                      onBlur={(e) => handleBlur(col.id, 'headerName', e.target.value)}
                      onCompositionStart={() => { composingRef.current[col.id + '_header'] = true; }}
                      onCompositionEnd={(e) => {
                        composingRef.current[col.id + '_header'] = false;
                        handleBlur(col.id, 'headerName', e.currentTarget.value);
                      }}
                      className="h-10 rounded-sm"
                    />
                  </div>
                  <div className="space-y-2">
                    <div className="text-sm font-medium">选项（每行一个）</div>
                    <Textarea
                      value={col.optionsText}
                      onChange={(e) => handleUpdateLocal(col.id, { optionsText: e.target.value })}
                      onBlur={(e) => handleBlur(col.id, 'optionsText', e.target.value)}
                      onCompositionStart={() => { composingRef.current[col.id + '_options'] = true; }}
                      onCompositionEnd={(e) => {
                        composingRef.current[col.id + '_options'] = false;
                        handleBlur(col.id, 'optionsText', e.currentTarget.value);
                      }}
                      className="min-h-[140px] rounded-sm font-mono text-sm"
                      placeholder="例如：\n通过\n不通过\n不确定"
                    />
                  </div>
                </div>
              </div>
            ))}
          </div>
        </ScrollArea>

        <DialogFooter>
          <Button variant="outline" className="rounded-sm" onClick={() => onOpenChange(false)}>
            关闭
          </Button>
        </DialogFooter>
      </DialogContent>
    </Dialog>
  );
});

ConfigDialog.displayName = "ConfigDialog";

export default ConfigDialog;