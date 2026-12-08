import JSZip from "jszip";
import { PPTXViewer } from "pptxviewjs";

export interface PptxSlideMetadata {
  slideNumber: number;
  title: string;
  content: string[];
  fullText: string;
}

export interface RenderedPptxSlide {
  slideNumber: number;
  totalSlides: number;
  widthIn: number;
  heightIn: number;
  widthPt: number;
  heightPt: number;
  imageDataUrl: string;
  pngBytes: Uint8Array;
  title: string;
  content: string[];
  fullText: string;
}

export interface PptxPackageInfo {
  widthIn: number;
  heightIn: number;
  widthPt: number;
  heightPt: number;
  slides: PptxSlideMetadata[];
}

function decodeXmlEntities(str: string): string {
  return str
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#39;/g, "'");
}

export function extractTextsFromSlideXml(slideXml: string): string[] {
  const lines: string[] = [];
  const paraRegex = /<a:p[\s>][\s\S]*?<\/a:p>/g;
  const paragraphs = slideXml.match(paraRegex) || [];

  for (const para of paragraphs) {
    const tMatches = para.match(/<a:t[^>]*>([\s\S]*?)<\/a:t>/g) || [];
    const textPieces = tMatches.map((m) => {
      const rawText = m.replace(/<a:t[^>]*>/, "").replace(/<\/a:t>/, "");
      return decodeXmlEntities(rawText);
    });
    const fullParaText = textPieces.join("").trim();
    if (fullParaText) {
      lines.push(fullParaText);
    }
  }

  if (lines.length === 0) {
    const rawMatches = slideXml.match(/<a:t[^>]*>([\s\S]*?)<\/a:t>/g) || [];
    for (const m of rawMatches) {
      const rawText = m.replace(/<a:t[^>]*>/, "").replace(/<\/a:t>/, "");
      const cleaned = decodeXmlEntities(rawText).trim();
      if (cleaned) {
        lines.push(cleaned);
      }
    }
  }

  return lines;
}

export function sortSlidePaths(paths: string[]): string[] {
  return [...paths].sort((a, b) => {
    const numA = parseInt(a.replace(/^.*slide(\d+)\.xml$/, "$1"), 10);
    const numB = parseInt(b.replace(/^.*slide(\d+)\.xml$/, "$1"), 10);
    return numA - numB;
  });
}

/**
 * Reads presentation slide dimensions and ordered slide text metadata from a PPTX file.
 */
export async function inspectPptxPackage(buffer: ArrayBuffer): Promise<PptxPackageInfo> {
  const zip = await JSZip.loadAsync(buffer);

  // Read slide dimensions from ppt/presentation.xml (<p:sldSz cx="..." cy="..."/>)
  let cx = 9144000; // Default 10 inches
  let cy = 5143500; // Default 5.625 inches (16:9)
  const presXmlFile = zip.file("ppt/presentation.xml");
  if (presXmlFile) {
    const presXml = await presXmlFile.async("text");
    const sldSzMatch = presXml.match(/<p:sldSz[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/i)
      || presXml.match(/<p:sldSz[^>]*\bcy="(\d+)"[^>]*\bcx="(\d+)"/i);
    if (sldSzMatch) {
      const cxAttr = presXml.match(/<p:sldSz[^>]*\bcx="(\d+)"/i);
      const cyAttr = presXml.match(/<p:sldSz[^>]*\bcy="(\d+)"/i);
      if (cxAttr && cyAttr) {
        cx = parseInt(cxAttr[1], 10) || cx;
        cy = parseInt(cyAttr[1], 10) || cy;
      }
    }
  }

  const widthIn = cx / 914400;
  const heightIn = cy / 914400;
  const widthPt = widthIn * 72;
  const heightPt = heightIn * 72;

  const slideFiles = sortSlidePaths(
    Object.keys(zip.files).filter(
      (f) => f.startsWith("ppt/slides/slide") && f.endsWith(".xml")
    )
  );

  // Try to honor presentation.xml slide order via presentation.xml.rels if available
  const orderedSlidePaths = await resolvePresentationSlideOrder(zip, slideFiles);

  const slides: PptxSlideMetadata[] = [];
  for (let i = 0; i < orderedSlidePaths.length; i++) {
    const sf = orderedSlidePaths[i];
    const file = zip.file(sf);
    if (!file) continue;
    const xml = await file.async("text");
    const texts = extractTextsFromSlideXml(xml);
    const num = i + 1;
    slides.push({
      slideNumber: num,
      title: texts[0] || `Slide ${num}`,
      content: texts.slice(1),
      fullText: texts.join(" ") || `Slide ${num}`,
    });
  }

  return {
    widthIn,
    heightIn,
    widthPt,
    heightPt,
    slides,
  };
}

async function resolvePresentationSlideOrder(
  zip: JSZip,
  fallbackSlideFiles: string[]
): Promise<string[]> {
  try {
    const presXmlFile = zip.file("ppt/presentation.xml");
    const presRelsFile = zip.file("ppt/_rels/presentation.xml.rels");
    if (!presXmlFile || !presRelsFile) return fallbackSlideFiles;

    const presXml = await presXmlFile.async("text");
    const presRels = await presRelsFile.async("text");

    const rIdToTarget = new Map<string, string>();
    const relMatches = presRels.matchAll(/<Relationship\b[^>]*>/g);
    for (const m of relMatches) {
      const tag = m[0];
      const idMatch = tag.match(/\bId="([^"]+)"/);
      const targetMatch = tag.match(/\bTarget="([^"]+)"/);
      if (idMatch && targetMatch) {
        let target = targetMatch[1].replace(/^\//, "");
        if (!target.startsWith("ppt/")) {
          target = `ppt/${target}`;
        }
        rIdToTarget.set(idMatch[1], target);
      }
    }

    const ordered: string[] = [];
    const sldIdMatches = presXml.matchAll(/<p:sldId\b[^>]*\br:id="([^"]+)"/g);
    for (const m of sldIdMatches) {
      const target = rIdToTarget.get(m[1]);
      if (target && zip.file(target)) {
        ordered.push(target);
      }
    }

    return ordered.length > 0 ? ordered : fallbackSlideFiles;
  } catch {
    return fallbackSlideFiles;
  }
}

function canvasToPngBytes(canvas: HTMLCanvasElement): Promise<Uint8Array> {
  return new Promise((resolve, reject) => {
    canvas.toBlob(async (blob) => {
      if (!blob) {
        reject(new Error("Failed to export rendered slide to PNG."));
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

function drawFallbackSlideOnCanvas(
  canvas: HTMLCanvasElement,
  metadata: PptxSlideMetadata,
  totalSlides: number
) {
  const ctx = canvas.getContext("2d");
  if (!ctx) return;

  const w = canvas.width;
  const h = canvas.height;
  const scale = w / 1280;

  ctx.fillStyle = "#0f172a";
  ctx.fillRect(0, 0, w, h);

  ctx.fillStyle = "#38bdf8";
  ctx.fillRect(0, 0, w, 8 * scale);

  ctx.fillStyle = "#f8fafc";
  ctx.font = `bold ${Math.round(34 * scale)}px "Plus Jakarta Sans", sans-serif`;
  ctx.textAlign = "left";
  ctx.fillText(metadata.title.slice(0, 80), 72 * scale, 100 * scale, w - 144 * scale);

  ctx.strokeStyle = "#334155";
  ctx.lineWidth = Math.max(1, 2 * scale);
  ctx.beginPath();
  ctx.moveTo(72 * scale, 126 * scale);
  ctx.lineTo(w - 72 * scale, 126 * scale);
  ctx.stroke();

  ctx.fillStyle = "#cbd5e1";
  ctx.font = `${Math.round(22 * scale)}px "Plus Jakarta Sans", sans-serif`;
  let y = 180 * scale;
  const lines = metadata.content.length > 0 ? metadata.content : [metadata.fullText];
  for (const line of lines.slice(0, 10)) {
    if (y > h - 90 * scale) break;
    ctx.fillStyle = "#38bdf8";
    ctx.beginPath();
    ctx.arc(82 * scale, y - 7 * scale, 4 * scale, 0, Math.PI * 2);
    ctx.fill();

    ctx.fillStyle = "#cbd5e1";
    ctx.fillText(line.slice(0, 95), 104 * scale, y, w - 176 * scale);
    y += 42 * scale;
  }

  ctx.fillStyle = "#64748b";
  ctx.font = `${Math.round(14 * scale)}px "JetBrains Mono", monospace`;
  ctx.fillText(`Slide ${metadata.slideNumber} of ${totalSlides}`, 72 * scale, h - 36 * scale);
}

/**
 * Renders every slide of a .pptx file visually onto high-resolution PNG images
 * using PptxViewJS canvas rendering, with automatic styled fallback if an element fails.
 */
export async function renderPptxSlidesToImages(
  file: File,
  options?: {
    onSlideProgress?: (slideNum: number, totalSlides: number) => void;
  }
): Promise<RenderedPptxSlide[]> {
  if (typeof window !== "undefined" && !(window as any).JSZip) {
    (window as any).JSZip = JSZip;
  }

  const buffer = await file.arrayBuffer();
  const pkgInfo = await inspectPptxPackage(buffer);

  const logicalWidth = 1440;
  const logicalHeight = Math.max(1, Math.round(logicalWidth * (pkgInfo.heightPt / pkgInfo.widthPt)));
  const dpr = typeof window !== "undefined" ? Math.min(window.devicePixelRatio || 1, 2) : 1;

  const canvas = document.createElement("canvas");
  canvas.style.width = `${logicalWidth}px`;
  canvas.style.height = `${logicalHeight}px`;
  canvas.width = Math.round(logicalWidth * dpr);
  canvas.height = Math.round(logicalHeight * dpr);

  const viewer = new PPTXViewer({
    canvas,
    slideSizeMode: "fit",
    enableThumbnails: false,
    autoRenderFirstSlide: false,
    autoChartRerenderDelayMs: 0,
    backgroundColor: "#ffffff",
  });

  const results: RenderedPptxSlide[] = [];

  try {
    await viewer.loadFile(buffer);
    const totalSlides = Math.max(viewer.getSlideCount(), pkgInfo.slides.length);

    for (let idx = 0; idx < totalSlides; idx++) {
      options?.onSlideProgress?.(idx + 1, totalSlides);
      const meta = pkgInfo.slides[idx] || {
        slideNumber: idx + 1,
        title: `Slide ${idx + 1}`,
        content: [],
        fullText: `Slide ${idx + 1}`,
      };

      // Reset canvas dimensions before each slide render
      canvas.style.width = `${logicalWidth}px`;
      canvas.style.height = `${logicalHeight}px`;
      canvas.width = Math.round(logicalWidth * dpr);
      canvas.height = Math.round(logicalHeight * dpr);

      let renderedOk = false;
      try {
        await viewer.renderSlide(idx, canvas);
        renderedOk = true;
      } catch (renderErr) {
        console.warn(`Visual slide render fallback for slide ${idx + 1}:`, renderErr);
      }

      if (!renderedOk) {
        drawFallbackSlideOnCanvas(canvas, meta, totalSlides);
      }

      const imageDataUrl = canvas.toDataURL("image/png");
      const pngBytes = await canvasToPngBytes(canvas);

      results.push({
        slideNumber: idx + 1,
        totalSlides,
        widthIn: pkgInfo.widthIn,
        heightIn: pkgInfo.heightIn,
        widthPt: pkgInfo.widthPt,
        heightPt: pkgInfo.heightPt,
        imageDataUrl,
        pngBytes,
        title: meta.title,
        content: meta.content,
        fullText: meta.fullText,
      });
    }
  } catch (loadErr) {
    console.warn(`PPTXViewer failed for "${file.name}", falling back to structured slide canvases:`, loadErr);
    const totalSlides = pkgInfo.slides.length;
    for (let idx = 0; idx < totalSlides; idx++) {
      options?.onSlideProgress?.(idx + 1, totalSlides);
      const meta = pkgInfo.slides[idx];
      drawFallbackSlideOnCanvas(canvas, meta, totalSlides);
      const imageDataUrl = canvas.toDataURL("image/png");
      const pngBytes = await canvasToPngBytes(canvas);

      results.push({
        slideNumber: idx + 1,
        totalSlides,
        widthIn: pkgInfo.widthIn,
        heightIn: pkgInfo.heightIn,
        widthPt: pkgInfo.widthPt,
        heightPt: pkgInfo.heightPt,
        imageDataUrl,
        pngBytes,
        title: meta.title,
        content: meta.content,
        fullText: meta.fullText,
      });
    }
  } finally {
    try {
      viewer.destroy();
    } catch {
      // Ignore cleanup errors
    }
    canvas.width = 0;
    canvas.height = 0;
  }

  return results;
}
