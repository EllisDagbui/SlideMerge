import PptxGenJS from "pptxgenjs";
import { PDFDocument } from "pdf-lib";
import { FileKind, MergedSlide, UploadedFile } from "../types";
import { renderPdfPagesToImages } from "./pdfRenderer";
import { inspectPptxPackage, renderPptxSlidesToImages } from "./pptxRenderer";
import { mergePptxBuffers } from "./pptxMerger";

export interface MixedMergeOutput {
  blob: Blob;
  filename: string;
  outputFormat: FileKind;
  slides: MergedSlide[];
  slidesCount: number;
}

/**
 * Unified mixed-format merger supporting any sequence of .pptx and .pdf files
 * and exporting either one combined .pptx or one combined .pdf with layout preservation.
 */
export async function mergeMixedFiles(
  files: UploadedFile[],
  outputFormat: FileKind,
  onProgress?: (status: string) => void
): Promise<MixedMergeOutput> {
  if (files.length === 0) {
    throw new Error("Please add at least one PowerPoint (.pptx) or PDF (.pdf) file to merge.");
  }

  if (outputFormat === "pdf") {
    return mergeIntoSinglePdf(files, onProgress);
  }

  return mergeIntoSinglePptx(files, onProgress);
}

async function mergeIntoSinglePdf(
  files: UploadedFile[],
  onProgress?: (status: string) => void
): Promise<MixedMergeOutput> {
  const mergedPdf = await PDFDocument.create();
  const previewSlides: MergedSlide[] = [];

  for (let i = 0; i < files.length; i++) {
    const item = files[i];

    if (item.kind === "pdf") {
      onProgress?.(`Adding PDF pages from "${item.name}" (${i + 1} of ${files.length})...`);

      const arrayBuffer = await item.file.arrayBuffer();
      let sourcePdf: PDFDocument;
      try {
        sourcePdf = await PDFDocument.load(arrayBuffer, { ignoreEncryption: true });
      } catch {
        throw new Error(
          `Could not read "${item.name}". Please ensure it is a valid, uncorrupted, and unencrypted PDF document.`
        );
      }

      const pageCount = sourcePdf.getPageCount();
      const pageIndices = Array.from({ length: pageCount }, (_, idx) => idx);
      const copiedPages = await mergedPdf.copyPages(sourcePdf, pageIndices);

      for (const page of copiedPages) {
        mergedPdf.addPage(page);
      }

      // Render visual page previews via PDF.js for the interactive preview deck
      try {
        const renderedPages = await renderPdfPagesToImages(item.file, {
          targetScale: 1.4,
          maxDimensionPx: 1400,
          onPageProgress: (pageNum, total) => {
            onProgress?.(
              `Preparing preview for "${item.name}" (Page ${pageNum} of ${total})...`
            );
          },
        });

        for (const page of renderedPages) {
          const globalNum = previewSlides.length + 1;
          previewSlides.push({
            number: globalNum,
            title: `${item.name} · Page ${page.pageNumber}`,
            content: page.text
              ? [page.text.slice(0, 260) + (page.text.length > 260 ? "..." : "")]
              : [`PDF page ${page.pageNumber} of ${page.totalPages}`],
            fullText: page.text || `Source: ${item.name} Page ${page.pageNumber}`,
            sourceType: "pdf",
            sourceFile: item.name,
            previewImageUrl: page.imageDataUrl,
          });
        }
      } catch (previewErr) {
        console.warn(`PDF preview rendering skipped for "${item.name}":`, previewErr);
        for (let p = 1; p <= pageCount; p++) {
          const globalNum = previewSlides.length + 1;
          previewSlides.push({
            number: globalNum,
            title: `${item.name} · Page ${p}`,
            content: [`Native PDF page ${p} of ${pageCount}`],
            fullText: `${item.name} Page ${p}`,
            sourceType: "pdf",
            sourceFile: item.name,
          });
        }
      }
    } else {
      onProgress?.(`Rendering slides from "${item.name}" (${i + 1} of ${files.length})...`);

      const renderedSlides = await renderPptxSlidesToImages(item.file, {
        onSlideProgress: (slideNum, total) => {
          onProgress?.(
            `Rendering "${item.name}" to PDF (Slide ${slideNum} of ${total})...`
          );
        },
      });

      for (const slide of renderedSlides) {
        const pngImage = await mergedPdf.embedPng(slide.pngBytes);
        const page = mergedPdf.addPage([slide.widthPt, slide.heightPt]);
        page.drawImage(pngImage, {
          x: 0,
          y: 0,
          width: slide.widthPt,
          height: slide.heightPt,
        });

        const globalNum = previewSlides.length + 1;
        previewSlides.push({
          number: globalNum,
          title: slide.title || `${item.name} · Slide ${slide.slideNumber}`,
          content: slide.content,
          fullText: slide.fullText,
          sourceType: "pptx",
          sourceFile: item.name,
          previewImageUrl: slide.imageDataUrl,
        });
      }
    }
  }

  onProgress?.("Saving combined PDF document...");
  const pdfBytes = await mergedPdf.save();
  const blob = new Blob([new Uint8Array(pdfBytes).buffer], { type: "application/pdf" });

  return {
    blob,
    filename: "merged_document.pdf",
    outputFormat: "pdf",
    slides: previewSlides,
    slidesCount: previewSlides.length,
  };
}

async function mergeIntoSinglePptx(
  files: UploadedFile[],
  onProgress?: (status: string) => void
): Promise<MixedMergeOutput> {
  // Determine target slide dimensions from the first .pptx file in the queue, or default 16:9 widescreen
  let targetWidthIn = 13.333;
  let targetHeightIn = 7.5;

  const firstPptx = files.find((f) => f.kind === "pptx");
  if (firstPptx) {
    try {
      const firstInfo = await inspectPptxPackage(await firstPptx.file.arrayBuffer());
      targetWidthIn = firstInfo.widthIn;
      targetHeightIn = firstInfo.heightIn;
    } catch {
      // Keep default 16:9 dimensions
    }
  }

  const pptxBuffers: ArrayBuffer[] = [];
  const previewSlides: MergedSlide[] = [];

  for (let i = 0; i < files.length; i++) {
    const item = files[i];

    if (item.kind === "pptx") {
      onProgress?.(`Processing presentation "${item.name}" (${i + 1} of ${files.length})...`);
      const buffer = await item.file.arrayBuffer();
      pptxBuffers.push(buffer);

      // Render visual preview images for PPTX slides
      const renderedSlides = await renderPptxSlidesToImages(item.file, {
        onSlideProgress: (slideNum, total) => {
          onProgress?.(
            `Preparing preview for "${item.name}" (Slide ${slideNum} of ${total})...`
          );
        },
      });

      for (const slide of renderedSlides) {
        const globalNum = previewSlides.length + 1;
        previewSlides.push({
          number: globalNum,
          title: slide.title || `${item.name} · Slide ${slide.slideNumber}`,
          content: slide.content,
          fullText: slide.fullText,
          sourceType: "pptx",
          sourceFile: item.name,
          previewImageUrl: slide.imageDataUrl,
        });
      }
    } else {
      onProgress?.(`Converting PDF "${item.name}" to slides (${i + 1} of ${files.length})...`);

      const renderedPages = await renderPdfPagesToImages(item.file, {
        targetScale: 2.0,
        maxDimensionPx: 2200,
        onPageProgress: (pageNum, total) => {
          onProgress?.(
            `Converting "${item.name}" to slides (Page ${pageNum} of ${total})...`
          );
        },
      });

      const pres = new PptxGenJS();
      pres.defineLayout({
        name: "MIXED_TARGET",
        width: targetWidthIn,
        height: targetHeightIn,
      });
      pres.layout = "MIXED_TARGET";

      for (const page of renderedPages) {
        const slide = pres.addSlide();
        slide.background = { color: "FFFFFF" };

        // Fit PDF page proportionally inside the target slide canvas
        const pageAspect = page.widthPt / Math.max(page.heightPt, 1);
        const slideAspect = targetWidthIn / Math.max(targetHeightIn, 1);

        let drawW = targetWidthIn;
        let drawH = targetHeightIn;
        if (pageAspect > slideAspect) {
          drawW = targetWidthIn;
          drawH = targetWidthIn / pageAspect;
        } else {
          drawH = targetHeightIn;
          drawW = targetHeightIn * pageAspect;
        }

        const drawX = (targetWidthIn - drawW) / 2;
        const drawY = (targetHeightIn - drawH) / 2;

        slide.addImage({
          data: page.imageDataUrl,
          x: drawX,
          y: drawY,
          w: drawW,
          h: drawH,
        });

        const globalNum = previewSlides.length + 1;
        previewSlides.push({
          number: globalNum,
          title: `${item.name} · Page ${page.pageNumber}`,
          content: page.text
            ? [page.text.slice(0, 260) + (page.text.length > 260 ? "..." : "")]
            : [`PDF page ${page.pageNumber} of ${page.totalPages}`],
          fullText: page.text || `Source: ${item.name} Page ${page.pageNumber}`,
          sourceType: "pdf",
          sourceFile: item.name,
          previewImageUrl: page.imageDataUrl,
        });
      }

      const generatedBuffer = (await pres.write({ outputType: "arraybuffer" })) as ArrayBuffer;
      pptxBuffers.push(generatedBuffer);
    }
  }

  onProgress?.("Assembling unified PowerPoint presentation...");
  const mergedBlob = await mergePptxBuffers(pptxBuffers, onProgress);

  return {
    blob: mergedBlob,
    filename: "merged_presentation.pptx",
    outputFormat: "pptx",
    slides: previewSlides,
    slidesCount: previewSlides.length,
  };
}
