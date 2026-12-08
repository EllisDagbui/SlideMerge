import * as pdfjsLib from "pdfjs-dist";
import workerUrl from "pdfjs-dist/build/pdf.worker.min.mjs?url";

pdfjsLib.GlobalWorkerOptions.workerSrc = workerUrl;

export interface RenderedPdfPage {
  pageNumber: number;
  totalPages: number;
  widthPt: number;
  heightPt: number;
  widthPx: number;
  heightPx: number;
  imageDataUrl: string;
  pngBytes: Uint8Array;
  text: string;
}

function canvasToPngBytes(canvas: HTMLCanvasElement): Promise<Uint8Array> {
  return new Promise((resolve, reject) => {
    canvas.toBlob(async (blob) => {
      if (!blob) {
        reject(new Error("Failed to export rendered PDF page to PNG."));
        return;
      }
      try {
        const buffer = await blob.arrayBuffer();
        resolve(new Uint8Array(buffer));
      } catch (err) {
        reject(err);
      }
    }, "image/png");
  });
}

/**
 * Renders every page of a PDF file to high-DPI PNG images via PDF.js
 * while extracting page dimensions (points) and text content.
 */
export async function renderPdfPagesToImages(
  file: File,
  options?: {
    targetScale?: number;
    maxDimensionPx?: number;
    onPageProgress?: (pageNum: number, totalPages: number) => void;
  }
): Promise<RenderedPdfPage[]> {
  const targetScale = options?.targetScale ?? 2.0;
  const maxDimensionPx = options?.maxDimensionPx ?? 2200;

  const arrayBuffer = await file.arrayBuffer();
  const loadingTask = pdfjsLib.getDocument({
    data: new Uint8Array(arrayBuffer),
    useSystemFonts: true,
  });

  const pdfDoc = await loadingTask.promise;
  const totalPages = pdfDoc.numPages;
  const renderedPages: RenderedPdfPage[] = [];

  try {
    for (let pageNum = 1; pageNum <= totalPages; pageNum++) {
      options?.onPageProgress?.(pageNum, totalPages);

      const page = await pdfDoc.getPage(pageNum);
      const baseViewport = page.getViewport({ scale: 1 });

      // Clamp scale so extremely large architectural/poster PDFs do not exceed canvas limits
      const maxBaseDim = Math.max(baseViewport.width, baseViewport.height, 1);
      const effectiveScale = Math.min(targetScale, maxDimensionPx / maxBaseDim);
      const viewport = page.getViewport({ scale: effectiveScale });

      const canvas = document.createElement("canvas");
      canvas.width = Math.max(1, Math.round(viewport.width));
      canvas.height = Math.max(1, Math.round(viewport.height));

      const ctx = canvas.getContext("2d");
      if (!ctx) {
        throw new Error("Could not initialize 2D canvas context for PDF rendering.");
      }

      // Paint crisp white paper background before rendering PDF content
      ctx.fillStyle = "#ffffff";
      ctx.fillRect(0, 0, canvas.width, canvas.height);

      await page.render({
        canvasContext: ctx,
        viewport,
        canvas,
      }).promise;

      let extractedText = "";
      try {
        const textContent = await page.getTextContent();
        extractedText = textContent.items
          .map((item: any) => (typeof item.str === "string" ? item.str : ""))
          .join(" ")
          .replace(/\s+/g, " ")
          .trim();
      } catch {
        extractedText = "";
      }

      const imageDataUrl = canvas.toDataURL("image/png");
      const pngBytes = await canvasToPngBytes(canvas);

      renderedPages.push({
        pageNumber: pageNum,
        totalPages,
        widthPt: baseViewport.width,
        heightPt: baseViewport.height,
        widthPx: canvas.width,
        heightPx: canvas.height,
        imageDataUrl,
        pngBytes,
        text: extractedText,
      });

      page.cleanup();
      canvas.width = 0;
      canvas.height = 0;
    }
  } finally {
    await pdfDoc.cleanup();
    await loadingTask.destroy();
  }

  return renderedPages;
}
