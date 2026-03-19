import React from "react";
import { Dialog, DialogContent, DialogHeader, DialogTitle, DialogFooter } from "@/components/ui/dialog";
import { Button } from "@/components/ui/button";
import { ScrollArea } from "@/components/ui/scroll-area";
import type { CachedFileRecord } from "@/lib/fileCache";

interface HistoryDialogProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  historyItems: CachedFileRecord[];
  onLoadFile: (file: CachedFileRecord) => void;
  onDownloadFile: (file: CachedFileRecord) => void;
  onDeleteFile: (fileId: string) => void;
}

const HistoryDialog: React.FC<HistoryDialogProps> = React.memo(({
  open,
  onOpenChange,
  historyItems,
  onLoadFile,
  onDownloadFile,
  onDeleteFile
}) => {
  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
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
                        onClick={() => onLoadFile(it)}
                      >
                        载入
                      </Button>
                      <Button
                        variant="outline"
                        className="h-10 rounded-sm"
                        onClick={() => onDownloadFile(it)}
                      >
                        下载
                      </Button>
                      <Button
                        variant="destructive"
                        className="h-10 rounded-sm"
                        onClick={() => onDeleteFile(it.id)}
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
          <Button variant="outline" className="rounded-sm" onClick={() => onOpenChange(false)}>
            关闭
          </Button>
        </DialogFooter>
      </DialogContent>
    </Dialog>
  );
});

HistoryDialog.displayName = "HistoryDialog";

export default HistoryDialog;