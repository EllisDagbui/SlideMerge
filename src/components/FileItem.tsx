import React from "react";
import { ArrowUp, ArrowDown, Trash2, FileText, Presentation } from "lucide-react";
import { UploadedFile } from "../types";

interface FileItemProps {
  fileItem: UploadedFile;
  index: number;
  totalFiles: number;
  onMoveUp: (index: number) => void;
  onMoveDown: (index: number) => void;
  onRemove: (id: string) => void;
}

export const FileItem: React.FC<FileItemProps> = ({
  fileItem,
  index,
  totalFiles,
  onMoveUp,
  onMoveDown,
  onRemove,
}) => {
  const formatSize = (bytes: number) => {
    if (bytes === 0) return "0 B";
    const k = 1024;
    const sizes = ["B", "KB", "MB"];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    return `${parseFloat((bytes / Math.pow(k, i)).toFixed(1))} ${sizes[i]}`;
  };

  const isPdf = fileItem.kind === "pdf";

  return (
    <div
      id={`file-item-${fileItem.id}`}
      className="flex items-center justify-between gap-4 px-4 py-3 bg-[#0F172A] border border-slate-800 rounded-xl hover:border-slate-700 transition-colors duration-150"
    >
      <div className="flex items-center gap-3.5 min-w-0">
        <div
          className={`flex items-center justify-center w-10 h-10 rounded-lg shrink-0 border ${
            isPdf
              ? "bg-rose-500/10 text-rose-400 border-rose-500/20"
              : "bg-amber-500/10 text-amber-400 border-amber-500/20"
          }`}
          aria-hidden="true"
        >
          {isPdf ? <FileText className="w-5 h-5" /> : <Presentation className="w-5 h-5" />}
        </div>

        <div className="min-w-0">
          <p className="text-sm font-semibold text-slate-100 truncate">
            {fileItem.name}
          </p>
          <div className="flex items-center gap-2 text-xs text-slate-400 font-mono tabular-nums mt-0.5">
            <span className={isPdf ? "text-rose-400 font-medium" : "text-amber-400 font-medium"}>
              {isPdf ? "PDF" : "PPTX"}
            </span>
            <span aria-hidden="true">·</span>
            <span>{formatSize(fileItem.size)}</span>
            <span aria-hidden="true">·</span>
            <span>Position {index + 1}</span>
          </div>
        </div>
      </div>

      <div className="flex items-center gap-1.5 shrink-0">
        <button
          id={`btn-move-up-${fileItem.id}`}
          type="button"
          onClick={() => onMoveUp(index)}
          disabled={index === 0}
          className="flex items-center justify-center w-9 h-9 rounded-lg text-slate-400 hover:text-sky-400 hover:bg-slate-800 disabled:opacity-30 disabled:hover:bg-transparent disabled:hover:text-slate-400 transition-colors cursor-pointer disabled:cursor-not-allowed focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-sky-400"
          title="Move file earlier in sequence"
          aria-label={`Move ${fileItem.name} up`}
        >
          <ArrowUp className="w-4 h-4" />
        </button>

        <button
          id={`btn-move-down-${fileItem.id}`}
          type="button"
          onClick={() => onMoveDown(index)}
          disabled={index === totalFiles - 1}
          className="flex items-center justify-center w-9 h-9 rounded-lg text-slate-400 hover:text-sky-400 hover:bg-slate-800 disabled:opacity-30 disabled:hover:bg-transparent disabled:hover:text-slate-400 transition-colors cursor-pointer disabled:cursor-not-allowed focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-sky-400"
          title="Move file later in sequence"
          aria-label={`Move ${fileItem.name} down`}
        >
          <ArrowDown className="w-4 h-4" />
        </button>

        <div className="w-px h-5 bg-slate-800 mx-1" aria-hidden="true" />

        <button
          id={`btn-remove-${fileItem.id}`}
          type="button"
          onClick={() => onRemove(fileItem.id)}
          className="flex items-center justify-center w-9 h-9 rounded-lg text-slate-400 hover:text-rose-400 hover:bg-rose-500/10 transition-colors cursor-pointer focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-rose-400"
          title="Remove file from queue"
          aria-label={`Remove ${fileItem.name}`}
        >
          <Trash2 className="w-4 h-4" />
        </button>
      </div>
    </div>
  );
};
