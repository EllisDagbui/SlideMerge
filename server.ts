import express from "express";
import path from "path";
import fs from "fs";
import os from "os";
import multer from "multer";
import JSZip from "jszip";
import pkg from "pptx-automizer";
import { createServer as createViteServer } from "vite";
import { PDFDocument } from "pdf-lib";

const Automizer = (pkg as any).Automizer || pkg;

const app = express();
const PORT = 3000;

// Body parsers for standard API requests
app.use(express.json({ limit: "50mb" }));
app.use(express.urlencoded({ extended: true, limit: "50mb" }));

// Set up memory storage for uploaded files
const upload = multer({
  storage: multer.memoryStorage(),
  limits: {
    fileSize: 50 * 1024 * 1024, // 50MB limit per file
  }
});

// Cache for merged files to allow subsequent downloads
const fileCache = new Map<string, { buffer: Buffer; filename: string; timestamp: number; contentType?: string }>();

// Periodic cache cleanup (every 10 minutes, remove files older than 30 minutes)
setInterval(() => {
  const now = Date.now();
  for (const [key, value] of fileCache.entries()) {
    if (now - value.timestamp > 30 * 60 * 1000) {
      fileCache.delete(key);
    }
  }
}, 10 * 1000 * 60);

// Helper to extract text content from PPTX slides
async function getSlideTextContent(pptxBuffer: Buffer) {
  try {
    const zip = await JSZip.loadAsync(pptxBuffer);
    const slideFiles = Object.keys(zip.files).filter(
      (name) => name.startsWith("ppt/slides/slide") && name.endsWith(".xml")
    );

    // Sort slides numerically (e.g., slide1.xml, slide2.xml, slide10.xml)
    slideFiles.sort((a, b) => {
      const numA = parseInt(a.replace("ppt/slides/slide", "").replace(".xml", ""), 10);
      const numB = parseInt(b.replace("ppt/slides/slide", "").replace(".xml", ""), 10);
      return numA - numB;
    });

    const slidesData = [];
    for (const slideFile of slideFiles) {
      const slideXml = await zip.files[slideFile].async("string");
      const slideNum = parseInt(slideFile.replace("ppt/slides/slide", "").replace(".xml", ""), 10);

      // Extract text content inside <a:t>...</a:t> elements
      const texts: string[] = [];
      const matches = slideXml.match(/<a:t>([^<]*)<\/a:t>/g);
      if (matches) {
        for (const match of matches) {
          const text = match.replace(/<\/?a:t>/g, "");
          if (text && text.trim().length > 0) {
            texts.push(text.trim());
          }
        }
      }

      // Identify header (first line of text) and body paragraphs
      const title = texts.length > 0 ? texts[0] : `Slide ${slideNum}`;
      const content = texts.slice(1);

      slidesData.push({
        number: slideNum,
        title,
        content,
        fullText: texts.join(" "),
      });
    }

    return slidesData;
  } catch (err) {
    console.error("Error parsing slide text:", err);
    return [];
  }
}

// API Routes
app.post("/api/merge", upload.array("files"), async (req, res) => {
  try {
    const files = req.files as Express.Multer.File[];
    if (!files || files.length === 0) {
      return res.status(400).json({ error: "No files uploaded" });
    }

    // Get order of files (comma-separated indices list, e.g. "0,2,1")
    const orderParam = req.body.order as string;
    let orderedFiles = [...files];
    if (orderParam) {
      const indices = orderParam.split(",").map((idx) => parseInt(idx, 10));
      orderedFiles = indices
        .map((idx) => files[idx])
        .filter((file) => file !== undefined);
    }

    if (orderedFiles.length === 0) {
      return res.status(400).json({ error: "Invalid order parameters" });
    }

    console.log(`Merging ${orderedFiles.length} files...`);

    // Ensure cache directory under temp dir exists and is fully writable
    const cacheDir = path.join(os.tmpdir(), "automizer-cache");
    if (!fs.existsSync(cacheDir)) {
      try {
        fs.mkdirSync(cacheDir, { recursive: true });
      } catch (err) {
        console.error("Failed to create automizer-cache directory:", err);
      }
    }

    // Setup pptx-automizer with safe temporary storage configuration
    const automizer = new Automizer({
      autoImportSlideMasters: true,
      archiveType: {
        mode: "jszip",
        baseDir: cacheDir,
        workDir: "work",
        cleanupWorkDir: true,
      }
    });

    // Load first file as root template
    const firstFile = orderedFiles[0];
    try {
      automizer.loadRoot(firstFile.buffer);
    } catch (loadError: any) {
      console.error("Error loading root template:", loadError);
      return res.status(400).json({
        error: `Failed to load the first file "${firstFile.originalname}" as the root presentation template. Make sure it is a valid, uncorrupted .pptx file.`,
        details: loadError.message || String(loadError),
        stack: loadError.stack
      });
    }

    // Load subsequent files as templates
    for (let i = 1; i < orderedFiles.length; i++) {
      try {
        automizer.load(orderedFiles[i].buffer, `tpl_${i}`);
      } catch (loadError: any) {
        console.error(`Error loading template #${i} ("${orderedFiles[i].originalname}"):`, loadError);
        return res.status(400).json({
          error: `Failed to load file #${i + 1} ("${orderedFiles[i].originalname}"). Make sure it is a valid, uncorrupted .pptx file.`,
          details: loadError.message || String(loadError),
          stack: loadError.stack
        });
      }
    }

    // Add all slides from subsequent templates to root template
    for (let i = 1; i < orderedFiles.length; i++) {
      const tplKey = `tpl_${i}`;
      const file = orderedFiles[i];
      let slideNumbers: number[] = [];

      try {
        const template = automizer.getTemplate(tplKey);
        slideNumbers = await template.getAllSlideNumbers();
      } catch (slideErr: any) {
        console.error(`Error reading slide numbers from "${file.originalname}":`, slideErr);
        return res.status(400).json({
          error: `Failed to read slides from file #${i + 1} ("${file.originalname}").`,
          details: slideErr.message || String(slideErr),
          stack: slideErr.stack
        });
      }

      for (const slideNum of slideNumbers) {
        try {
          automizer.addSlide(tplKey, slideNum);
        } catch (addErr: any) {
          console.error(`Error adding slide ${slideNum} from "${file.originalname}":`, addErr);
          return res.status(500).json({
            error: `Failed to import slide ${slideNum} from "${file.originalname}". This can happen if the slide contains complex elements, custom layouts, or animations that aren't supported by the merger.`,
            details: addErr.message || String(addErr),
            stack: addErr.stack
          });
        }
      }
    }

    // Write merged presentation to a temp file
    const tempOutputDir = os.tmpdir();
    const tempOutputFilename = `merged_${Date.now()}_${Math.random().toString(36).slice(2, 9)}.pptx`;
    const tempOutputPath = path.join(tempOutputDir, tempOutputFilename);

    try {
      await automizer.write(tempOutputPath);
    } catch (writeError: any) {
      console.error("Error writing merged presentation:", writeError);
      return res.status(500).json({
        error: `Failed to generate the merged PowerPoint file. This often happens if the input presentations have conflicting master layouts, corrupted slide relationships, or unsupported media files (like certain video or audio embeddings).`,
        details: writeError.message || String(writeError),
        stack: writeError.stack
      });
    }

    // Read file buffer
    const mergedBuffer = await fs.promises.readFile(tempOutputPath);

    // Clean up temp file
    await fs.promises.unlink(tempOutputPath).catch(() => {});

    // Generate unique ID for download cache
    const downloadId = `dl_${Date.now()}_${Math.random().toString(36).slice(2, 9)}`;
    fileCache.set(downloadId, {
      buffer: mergedBuffer,
      filename: "merged_presentation.pptx",
      contentType: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
      timestamp: Date.now(),
    });

    // Extract slide text for rich preview
    const slidesPreview = await getSlideTextContent(mergedBuffer);

    res.json({
      success: true,
      downloadId,
      slidesCount: slidesPreview.length,
      slides: slidesPreview,
    });
  } catch (error: any) {
    console.error("Error during merge:", error);
    res.status(500).json({ error: error.message || "An error occurred during merging files" });
  }
});

// API Route for PDF Merging
app.post("/api/merge-pdf", upload.array("files"), async (req, res) => {
  try {
    const files = req.files as Express.Multer.File[];
    if (!files || files.length === 0) {
      return res.status(400).json({ error: "No files uploaded" });
    }

    // Get order of files (comma-separated indices list, e.g. "0,2,1")
    const orderParam = req.body.order as string;
    let orderedFiles = [...files];
    if (orderParam) {
      const indices = orderParam.split(",").map((idx) => parseInt(idx, 10));
      orderedFiles = indices
        .map((idx) => files[idx])
        .filter((file) => file !== undefined);
    }

    if (orderedFiles.length === 0) {
      return res.status(400).json({ error: "Invalid order parameters" });
    }

    console.log(`Merging ${orderedFiles.length} PDF files...`);

    const mergedPdf = await PDFDocument.create();
    const pagesMetadata = [];

    for (let i = 0; i < orderedFiles.length; i++) {
      const file = orderedFiles[i];
      try {
        const pdf = await PDFDocument.load(file.buffer, { ignoreEncryption: true });
        const count = pdf.getPageCount();
        const pageIndices = Array.from({ length: count }, (_, idx) => idx);
        const copiedPages = await mergedPdf.copyPages(pdf, pageIndices);
        
        for (let j = 0; j < copiedPages.length; j++) {
          mergedPdf.addPage(copiedPages[j]);
          pagesMetadata.push({
            number: pagesMetadata.length + 1,
            title: `Page ${pagesMetadata.length + 1}`,
            sourceFile: file.originalname,
            sourcePage: j + 1,
            content: [`Source: ${file.originalname} (Page ${j + 1})`],
            fullText: `Source: ${file.originalname} Page ${j + 1}`
          });
        }
      } catch (err: any) {
        console.error(`Error loading PDF "${file.originalname}":`, err);
        return res.status(400).json({
          error: `Failed to read pages from PDF file "${file.originalname}". Make sure it is a valid, uncorrupted, and unencrypted PDF.`,
          details: err.message || String(err),
          stack: err.stack
        });
      }
    }

    // Save the merged PDF
    const mergedPdfBytes = await mergedPdf.save();
    const buffer = Buffer.from(mergedPdfBytes);

    // Generate unique ID for download cache
    const downloadId = `dl_${Date.now()}_${Math.random().toString(36).slice(2, 9)}`;
    fileCache.set(downloadId, {
      buffer,
      filename: "merged_document.pdf",
      contentType: "application/pdf",
      timestamp: Date.now(),
    });

    res.json({
      success: true,
      downloadId,
      pagesCount: pagesMetadata.length,
      pages: pagesMetadata,
    });

  } catch (error: any) {
    console.error("Error during PDF merge:", error);
    res.status(500).json({ error: error.message || "An error occurred during merging PDF files" });
  }
});

// API Download route
app.get("/api/download/:id", (req, res) => {
  const id = req.params.id;
  const cached = fileCache.get(id) as any;

  if (!cached) {
    return res.status(404).send("File not found or link has expired. Please merge your files again.");
  }

  res.setHeader("Content-Disposition", `attachment; filename="${cached.filename}"`);
  res.setHeader("Content-Type", cached.contentType || "application/octet-stream");
  res.send(cached.buffer);
});

// Health check endpoint
app.get("/api/health", (req, res) => {
  res.json({ status: "ok" });
});

// Catch-all for undefined /api/* routes to prevent leaking SPA HTML
app.all("/api/*", (req, res) => {
  res.status(404).json({
    error: `API route ${req.method} ${req.originalUrl} not found`,
  });
});

// Global error handling middleware for Multer & other Express exceptions
app.use((err: any, req: express.Request, res: express.Response, next: express.NextFunction) => {
  console.error("Global Error Caught:", err);
  if (res.headersSent) {
    return next(err);
  }
  const status = err.status || err.statusCode || 500;
  res.status(status).json({
    error: err.message || "An unexpected error occurred on the server.",
    details: err.code || String(err)
  });
});

// Vite Dev Middleware or Static Production Build handler
async function startServer() {
  if (process.env.NODE_ENV !== "production") {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.join(process.cwd(), "dist");
    app.use(express.static(distPath));
    app.get("*", (req, res) => {
      res.sendFile(path.join(distPath, "index.html"));
    });
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running on http://localhost:${PORT}`);
  });
}

startServer();
