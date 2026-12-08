import React, { useState, useRef, useEffect } from "react";
import {
  FileUp,
  Layers,
  Download,
  X,
  Plus,
  CheckCircle2,
  AlertCircle,
  ChevronLeft,
  ChevronRight,
  RotateCcw,
  RefreshCw,
  ArrowLeft,
} from "lucide-react";
import { UploadedFile, MergeResponse, FileKind } from "./types";
import { FileItem } from "./components/FileItem";
import { SlideCard } from "./components/SlideCard";
import { mergeMixedFiles } from "./lib/mixedMerger";

export default function App() {
  const [files, setFiles] = useState<UploadedFile[]>([]);
  const [outputFormat, setOutputFormat] = useState<FileKind>("pdf");
  const [isMerging, setIsMerging] = useState(false);
  const [mergeStatus, setMergeStatus] = useState<string>("");
  const [error, setError] = useState<string | null>(null);
  const [mergeResult, setMergeResult] = useState<MergeResponse | null>(null);
  const [currentPreviewIndex, setCurrentPreviewIndex] = useState(0);

  const fileInputRef = useRef<HTMLInputElement>(null);
  const [isDragOver, setIsDragOver] = useState(false);

  // Revoke object URLs on unmount or when replaced
  useEffect(() => {
    const currentUrl = mergeResult?.downloadUrl;
    return () => {
      if (currentUrl && currentUrl.startsWith("blob:")) {
        URL.revokeObjectURL(currentUrl);
      }
    };
  }, [mergeResult]);

  const detectFileKind = (file: File): FileKind | "legacy-ppt" | null => {
    const lowerName = file.name.toLowerCase();
    if (
      lowerName.endsWith(".pptx") ||
      file.type ===
        "application/vnd.openxmlformats-officedocument.presentationml.presentation"
    ) {
      return "pptx";
    }
    if (lowerName.endsWith(".pdf") || file.type === "application/pdf") {
      return "pdf";
    }
    if (lowerName.endsWith(".ppt") || file.type === "application/vnd.ms-powerpoint") {
      return "legacy-ppt";
    }
    return null;
  };

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files) {
      addFiles(Array.from(e.target.files));
    }
  };

  const addFiles = (newFiles: File[]) => {
    setError(null);
    const accepted: UploadedFile[] = [];
    const legacyPptNames: string[] = [];
    const unsupportedNames: string[] = [];

    for (const file of newFiles) {
      const kind = detectFileKind(file);
      if (kind === "pptx" || kind === "pdf") {
        accepted.push({
          id: `${Date.now()}_${Math.random().toString(36).substring(2, 9)}`,
          file,
          name: file.name,
          size: file.size,
          kind,
        });
      } else if (kind === "legacy-ppt") {
        legacyPptNames.push(file.name);
      } else {
        unsupportedNames.push(file.name);
      }
    }

    if (legacyPptNames.length > 0) {
      setError(
        `Legacy binary .ppt files (${legacyPptNames.join(", ")}) cannot be converted directly in the browser. Save them as .pptx first, then drop them here.`
      );
    } else if (unsupportedNames.length > 0) {
      setError(
        `Skipped unsupported file${unsupportedNames.length > 1 ? "s" : ""}: ${unsupportedNames.join(", ")}. Only PowerPoint (.pptx) and PDF (.pdf) files are supported.`
      );
    }

    if (accepted.length > 0) {
      setFiles((prev) => [...prev, ...accepted]);
      setMergeResult(null);
      setCurrentPreviewIndex(0);
    }

    if (fileInputRef.current) {
      fileInputRef.current.value = "";
    }
  };

  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragOver(true);
  };

  const handleDragLeave = () => {
    setIsDragOver(false);
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragOver(false);
    if (e.dataTransfer.files) {
      addFiles(Array.from(e.dataTransfer.files));
    }
  };

  const handleMoveUp = (index: number) => {
    if (index === 0) return;
    setFiles((prev) => {
      const next = [...prev];
      const temp = next[index];
      next[index] = next[index - 1];
      next[index - 1] = temp;
      return next;
    });
  };

  const handleMoveDown = (index: number) => {
    if (index === files.length - 1) return;
    setFiles((prev) => {
      const next = [...prev];
      const temp = next[index];
      next[index] = next[index + 1];
      next[index + 1] = temp;
      return next;
    });
  };

  const handleRemoveFile = (id: string) => {
    setFiles((prev) => prev.filter((item) => item.id !== id));
  };

  const handleEditQueue = () => {
    setMergeResult(null);
    setError(null);
    setCurrentPreviewIndex(0);
  };

  const handleReset = () => {
    setFiles([]);
    setMergeResult(null);
    setError(null);
    setCurrentPreviewIndex(0);
  };

  const triggerDownload = (url: string, filename: string) => {
    try {
      const link = document.createElement("a");
      link.href = url;
      link.download = filename;
      link.target = "_blank";
      link.rel = "noopener noreferrer";
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
    } catch (e) {
      console.error("Download error:", e);
      window.location.href = url;
    }
  };

  const handleMerge = async () => {
    if (files.length === 0) {
      setError("Please add at least one PowerPoint (.pptx) or PDF (.pdf) file.");
      return;
    }

    setIsMerging(true);
    setMergeStatus("Initializing mixed-format merger...");
    setError(null);

    try {
      const result = await mergeMixedFiles(files, outputFormat, (status) => {
        setMergeStatus(status);
      });

      const downloadUrl = URL.createObjectURL(result.blob);
      const response: MergeResponse = {
        success: true,
        downloadId: `merged_${Date.now()}`,
        outputFormat: result.outputFormat,
        slidesCount: result.slidesCount,
        slides: result.slides,
        downloadUrl,
        downloadFilename: result.filename,
      };

      setMergeResult(response);
      setCurrentPreviewIndex(0);
      triggerDownload(downloadUrl, result.filename);
    } catch (err: any) {
      console.error("Merge error:", err);
      setError(err?.message || "An unexpected error occurred while merging your files.");
    } finally {
      setIsMerging(false);
    }
  };

  const pptxCount = files.filter((f) => f.kind === "pptx").length;
  const pdfCount = files.filter((f) => f.kind === "pdf").length;

  return (
    <div className="min-h-screen bg-[#070B13] text-slate-100 font-sans antialiased pb-20">
      {/* Hidden unified file input */}
      <input
        id="file-upload-input"
        type="file"
        ref={fileInputRef}
        onChange={handleFileChange}
        multiple
        accept=".pptx,.pdf,application/pdf,application/vnd.openxmlformats-officedocument.presentationml.presentation"
        className="hidden"
      />

      {/* Top Navigation Bar (3-zone contract) */}
      <header className="border-b border-slate-800/80 bg-[#070B13]/95 backdrop-blur-sm sticky top-0 z-30">
        <div className="max-w-5xl mx-auto px-6 h-16 flex items-center justify-between gap-8">
          <a
            href="#upload-section"
            className="text-lg font-bold tracking-tight text-white whitespace-nowrap shrink-0"
          >
            Slide &amp; PDF Merger
          </a>

          <nav className="hidden md:flex items-center gap-6 text-sm font-medium text-slate-400">
            <a
              href="#upload-section"
              className="hover:text-white transition-colors whitespace-nowrap shrink-0"
            >
              Upload
            </a>
            <a
              href="#file-queue-section"
              className="hover:text-white transition-colors whitespace-nowrap shrink-0"
            >
              Queue
            </a>
            <a
              href="#preview-section"
              className="hover:text-white transition-colors whitespace-nowrap shrink-0"
            >
              Preview
            </a>
          </nav>

          <div className="flex items-center shrink-0">
            <button
              id="btn-header-add"
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="flex items-center gap-2 px-4 py-2 bg-sky-500 hover:bg-sky-400 text-slate-950 font-semibold rounded-lg text-xs transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Plus className="w-3.5 h-3.5" />
              <span>Add Files</span>
            </button>
          </div>
        </div>
      </header>

      {/* Main Workspace */}
      <main className="max-w-5xl mx-auto px-6 pt-10 md:pt-12">
        {/* Workspace Headline */}
        <section className="mb-8">
          <h1
            className="text-3xl md:text-4xl font-bold text-white tracking-tight mb-2"
            style={{ textWrap: "balance" }}
          >
            Combine PowerPoint and PDF files in any order
          </h1>
          <p className="text-slate-400 text-sm md:text-base max-w-2xl leading-relaxed">
            Drop any mix of .pptx decks and .pdf documents into one sequence, preview every page visually, and export a single combined .pptx or .pdf file.
          </p>
        </section>

        {/* Global Error Banner */}
        {error && (
          <div
            role="alert"
            className="flex flex-col sm:flex-row items-start sm:items-center justify-between gap-3 p-4 bg-rose-500/10 border border-rose-500/30 text-rose-200 rounded-xl mb-6 text-sm"
          >
            <div className="flex items-start gap-3 min-w-0">
              <AlertCircle className="w-5 h-5 shrink-0 text-rose-400 mt-0.5" />
              <div className="flex-grow">
                <p className="font-semibold text-rose-100">Unable to Complete Action</p>
                <p className="whitespace-pre-line text-rose-200/90 text-xs md:text-sm mt-0.5">
                  {error}
                </p>
              </div>
            </div>
            <div className="flex items-center gap-2 self-end sm:self-center shrink-0">
              {files.length > 0 && !mergeResult && (
                <button
                  id="btn-retry-merge"
                  type="button"
                  onClick={handleMerge}
                  disabled={isMerging}
                  className="flex items-center gap-1.5 px-3 py-1.5 bg-rose-500/20 hover:bg-rose-500/30 text-rose-100 font-semibold rounded-lg text-xs transition-colors cursor-pointer disabled:opacity-50 whitespace-nowrap shrink-0"
                >
                  <RefreshCw className={`w-3.5 h-3.5 ${isMerging ? "animate-spin" : ""}`} />
                  <span>Retry</span>
                </button>
              )}
              <button
                id="btn-close-error"
                type="button"
                onClick={() => setError(null)}
                className="p-1.5 text-rose-300/80 hover:text-rose-100 transition-colors cursor-pointer"
                title="Dismiss notice"
                aria-label="Dismiss error"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
          </div>
        )}

        {!mergeResult ? (
          <div className="space-y-6">
            {/* Unified Mixed Dropzone */}
            <section
              id="upload-section"
              className={`p-6 md:p-8 border-2 border-dashed rounded-2xl transition-colors duration-150 ${
                isDragOver
                  ? "border-sky-400 bg-sky-500/5"
                  : "border-slate-800 bg-[#0F172A]/60 hover:border-slate-700"
              }`}
              onDragOver={handleDragOver}
              onDragLeave={handleDragLeave}
              onDrop={handleDrop}
            >
              <div className="flex flex-col items-center justify-center text-center py-6">
                <div className="w-14 h-14 bg-[#070B13] border border-slate-800 rounded-xl flex items-center justify-center text-sky-400 mb-4">
                  <FileUp className="w-7 h-7" />
                </div>
                <h2 className="text-lg font-semibold text-white mb-1">
                  Drop .pptx and .pdf files here
                </h2>
                <p className="text-xs md:text-sm text-slate-400 mb-6 max-w-md">
                  Mix presentations and PDFs in the same upload batch. Files are processed locally in your browser.
                </p>

                <button
                  id="btn-trigger-upload"
                  type="button"
                  onClick={() => fileInputRef.current?.click()}
                  className="flex items-center gap-2 px-6 py-2.5 bg-sky-500 hover:bg-sky-400 text-slate-950 font-semibold rounded-xl text-sm transition-colors cursor-pointer whitespace-nowrap shrink-0"
                >
                  <Plus className="w-4 h-4" />
                  <span>Select PPTX or PDF Files</span>
                </button>
              </div>
            </section>

            {/* Unified File Queue */}
            {files.length > 0 && (
              <section
                id="file-queue-section"
                className="bg-[#0F172A]/70 border border-slate-800 rounded-2xl p-6"
              >
                <div className="flex flex-wrap items-center justify-between gap-3 mb-4 pb-4 border-b border-slate-800">
                  <div>
                    <h2 className="text-base font-semibold text-white">
                      Merge Queue
                    </h2>
                    <p className="text-xs text-slate-400 font-mono tabular-nums mt-0.5">
                      {files.length} file{files.length !== 1 ? "s" : ""} · {pptxCount} PPTX · {pdfCount} PDF
                    </p>
                  </div>

                  <button
                    id="btn-clear-all"
                    type="button"
                    onClick={handleReset}
                    className="flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-400 hover:text-white border border-slate-800 hover:border-slate-700 rounded-lg transition-colors cursor-pointer whitespace-nowrap shrink-0"
                  >
                    <RotateCcw className="w-3.5 h-3.5" />
                    <span>Clear Queue</span>
                  </button>
                </div>

                <div className="space-y-2.5 max-h-[420px] overflow-y-auto pr-1">
                  {files.map((fileItem, idx) => (
                    <FileItem
                      key={fileItem.id}
                      fileItem={fileItem}
                      index={idx}
                      totalFiles={files.length}
                      onMoveUp={handleMoveUp}
                      onMoveDown={handleMoveDown}
                      onRemove={handleRemoveFile}
                    />
                  ))}
                </div>

                {/* Output Format Selector & Merge Action */}
                <div className="mt-6 pt-5 border-t border-slate-800 flex flex-col md:flex-row md:items-end justify-between gap-4">
                  <div className="w-full md:max-w-sm">
                    <span className="block text-xs font-medium text-slate-400 mb-2">
                      Output File Format
                    </span>
                    <div className="grid grid-cols-2 gap-1.5 bg-[#070B13] p-1 rounded-xl border border-slate-800">
                      <button
                        id="btn-target-pdf"
                        type="button"
                        onClick={() => setOutputFormat("pdf")}
                        className={`py-2 px-3 text-xs font-semibold rounded-lg transition-colors whitespace-nowrap cursor-pointer ${
                          outputFormat === "pdf"
                            ? "bg-sky-500 text-slate-950"
                            : "text-slate-400 hover:text-white"
                        }`}
                      >
                        Combined PDF (.pdf)
                      </button>
                      <button
                        id="btn-target-pptx"
                        type="button"
                        onClick={() => setOutputFormat("pptx")}
                        className={`py-2 px-3 text-xs font-semibold rounded-lg transition-colors whitespace-nowrap cursor-pointer ${
                          outputFormat === "pptx"
                            ? "bg-sky-500 text-slate-950"
                            : "text-slate-400 hover:text-white"
                        }`}
                      >
                        Combined PPTX (.pptx)
                      </button>
                    </div>
                  </div>

                  <button
                    id="btn-merge-action"
                    type="button"
                    onClick={handleMerge}
                    disabled={isMerging}
                    className="w-full md:w-auto flex items-center justify-center gap-2 px-7 py-3 bg-sky-500 hover:bg-sky-400 text-slate-950 font-semibold rounded-xl text-sm transition-colors cursor-pointer disabled:opacity-50 whitespace-nowrap shrink-0"
                  >
                    {isMerging ? (
                      <>
                        <div className="w-4 h-4 border-2 border-slate-950 border-t-transparent rounded-full animate-spin" />
                        <span>Merging...</span>
                      </>
                    ) : (
                      <>
                        <Layers className="w-4 h-4" />
                        <span>
                          Merge into {outputFormat === "pdf" ? "PDF" : "PPTX"}
                        </span>
                      </>
                    )}
                  </button>
                </div>

                {isMerging && (
                  <div className="mt-4 px-4 py-3 bg-[#070B13] border border-slate-800 rounded-xl text-xs font-mono text-sky-400 text-center">
                    {mergeStatus}
                  </div>
                )}
              </section>
            )}
          </div>
        ) : (
          /* Visual Page & Slide Preview Section */
          <section
            id="preview-section"
            className="bg-[#0F172A]/70 border border-slate-800 rounded-2xl p-6"
          >
            {/* Completion Status */}
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4 p-4 bg-emerald-500/10 border border-emerald-500/25 text-emerald-200 rounded-xl mb-6 text-sm">
              <div className="flex items-start sm:items-center gap-3">
                <CheckCircle2 className="w-5 h-5 shrink-0 text-emerald-400 mt-0.5 sm:mt-0" />
                <div>
                  <p className="font-semibold text-emerald-100">
                    Combined {mergeResult.outputFormat.toUpperCase()} Ready
                  </p>
                  <p className="text-xs text-emerald-200/80 font-mono tabular-nums mt-0.5">
                    {mergeResult.slidesCount}{" "}
                    {mergeResult.outputFormat === "pdf" ? "pages" : "slides"} merged into{" "}
                    {mergeResult.downloadFilename}
                  </p>
                </div>
              </div>

              <button
                id="btn-download-primary"
                type="button"
                onClick={() =>
                  triggerDownload(mergeResult.downloadUrl, mergeResult.downloadFilename)
                }
                className="flex items-center justify-center gap-2 px-5 py-2.5 bg-sky-500 hover:bg-sky-400 text-slate-950 font-semibold rounded-xl text-xs transition-colors cursor-pointer whitespace-nowrap shrink-0"
              >
                <Download className="w-4 h-4" />
                <span>
                  Download {mergeResult.outputFormat === "pdf" ? "PDF" : "PPTX"}
                </span>
              </button>
            </div>

            {/* Preview Header & Stepper */}
            <div className="flex flex-wrap items-center justify-between gap-3 mb-4">
              <div>
                <h2 className="text-base font-semibold text-white">
                  Visual Output Preview
                </h2>
                <p className="text-xs text-slate-400">
                  Inspect each {mergeResult.outputFormat === "pdf" ? "page" : "slide"} in the merged sequence
                </p>
              </div>

              <div className="flex items-center gap-2">
                <button
                  id="btn-preview-prev"
                  type="button"
                  onClick={() => setCurrentPreviewIndex((p) => Math.max(0, p - 1))}
                  disabled={currentPreviewIndex === 0}
                  className="flex items-center justify-center w-9 h-9 bg-[#070B13] border border-slate-800 hover:border-slate-700 text-slate-200 rounded-lg disabled:opacity-30 transition-colors cursor-pointer disabled:cursor-not-allowed"
                  aria-label="Previous page"
                >
                  <ChevronLeft className="w-4 h-4" />
                </button>
                <span className="text-xs font-mono tabular-nums text-slate-300 px-2">
                  {currentPreviewIndex + 1} / {mergeResult.slidesCount}
                </span>
                <button
                  id="btn-preview-next"
                  type="button"
                  onClick={() =>
                    setCurrentPreviewIndex((p) =>
                      Math.min(mergeResult.slidesCount - 1, p + 1)
                    )
                  }
                  disabled={currentPreviewIndex >= mergeResult.slidesCount - 1}
                  className="flex items-center justify-center w-9 h-9 bg-[#070B13] border border-slate-800 hover:border-slate-700 text-slate-200 rounded-lg disabled:opacity-30 transition-colors cursor-pointer disabled:cursor-not-allowed"
                  aria-label="Next page"
                >
                  <ChevronRight className="w-4 h-4" />
                </button>
              </div>
            </div>

            {/* Active Slide / Page Canvas */}
            {mergeResult.slides.length > 0 ? (
              <SlideCard
                slide={mergeResult.slides[currentPreviewIndex]}
                totalSlides={mergeResult.slidesCount}
                outputFormat={mergeResult.outputFormat}
              />
            ) : (
              <div className="p-12 text-center text-slate-400 text-sm bg-[#070B13] border border-slate-800 rounded-xl">
                No pages found in the combined document.
              </div>
            )}

            {/* Thumbnail Strip */}
            {mergeResult.slides.length > 1 && (
              <div className="mt-4 pt-4 border-t border-slate-800">
                <div className="flex gap-2.5 overflow-x-auto pb-2">
                  {mergeResult.slides.map((s, idx) => {
                    const isActive = idx === currentPreviewIndex;
                    return (
                      <button
                        key={s.number}
                        type="button"
                        onClick={() => setCurrentPreviewIndex(idx)}
                        className={`group shrink-0 w-28 rounded-lg border p-1.5 text-left transition-colors cursor-pointer ${
                          isActive
                            ? "border-sky-400 bg-sky-500/10"
                            : "border-slate-800 bg-[#070B13] hover:border-slate-700"
                        }`}
                      >
                        <div className="w-full h-16 rounded bg-slate-900 overflow-hidden flex items-center justify-center mb-1.5">
                          {s.previewImageUrl ? (
                            <img
                              src={s.previewImageUrl}
                              alt={`Thumbnail ${s.number}`}
                              className="w-full h-full object-contain"
                            />
                          ) : (
                            <span className="text-[10px] font-mono text-slate-500">
                              {s.sourceType.toUpperCase()}
                            </span>
                          )}
                        </div>
                        <div className="flex items-center justify-between text-[11px] font-mono tabular-nums text-slate-400">
                          <span className={isActive ? "text-sky-400 font-semibold" : ""}>
                            #{s.number}
                          </span>
                          <span>{s.sourceType.toUpperCase()}</span>
                        </div>
                      </button>
                    );
                  })}
                </div>
              </div>
            )}

            {/* Bottom Workspace Navigation */}
            <div className="mt-6 pt-5 border-t border-slate-800 flex flex-col sm:flex-row gap-3 justify-between items-center">
              <div className="flex flex-wrap items-center gap-2.5 w-full sm:w-auto">
                <button
                  id="btn-edit-queue"
                  type="button"
                  onClick={handleEditQueue}
                  className="flex items-center justify-center gap-2 px-4 py-2.5 border border-slate-800 hover:border-slate-700 hover:bg-slate-800/50 text-slate-200 font-medium rounded-xl text-xs transition-colors cursor-pointer whitespace-nowrap"
                >
                  <ArrowLeft className="w-3.5 h-3.5" />
                  <span>Edit Queue or Output Format</span>
                </button>
                <button
                  id="btn-reset-app"
                  type="button"
                  onClick={handleReset}
                  className="flex items-center justify-center gap-2 px-4 py-2.5 border border-slate-800 hover:border-slate-700 hover:bg-slate-800/50 text-slate-400 hover:text-white font-medium rounded-xl text-xs transition-colors cursor-pointer whitespace-nowrap"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  <span>Start Fresh</span>
                </button>
              </div>
            </div>
          </section>
        )}
      </main>
    </div>
  );
}
