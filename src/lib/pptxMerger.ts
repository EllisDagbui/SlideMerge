import JSZip from "jszip";

const MIME_BY_EXTENSION: Record<string, string> = {
  png: "image/png",
  jpg: "image/jpeg",
  jpeg: "image/jpeg",
  gif: "image/gif",
  svg: "image/svg+xml",
  bmp: "image/bmp",
  webp: "image/webp",
  emf: "image/x-emf",
  wmf: "image/x-wmf",
};

function ensureContentTypeDefault(contentTypesXml: string, ext: string): string {
  const lowerExt = ext.toLowerCase();
  const hasDefault = new RegExp(`<Default\\b[^>]*Extension=["']${lowerExt}["']`, "i").test(
    contentTypesXml
  );
  if (hasDefault) return contentTypesXml;

  const mime = MIME_BY_EXTENSION[lowerExt];
  if (!mime) return contentTypesXml;

  const defaultTag = `<Default Extension="${lowerExt}" ContentType="${mime}"/>`;
  return contentTypesXml.replace("</Types>", `${defaultTag}</Types>`);
}

function resolveSlideFilesInOrder(zip: JSZip, presXml: string, presRelsXml: string): string[] {
  const rIdToTarget = new Map<string, string>();
  const relMatches = presRelsXml.matchAll(/<Relationship\b[^>]*>/g);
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

  if (ordered.length > 0) return ordered;

  return Object.keys(zip.files)
    .filter((f) => f.startsWith("ppt/slides/slide") && f.endsWith(".xml"))
    .sort((a, b) => {
      const numA = parseInt(a.replace(/^.*slide(\d+)\.xml$/, "$1"), 10);
      const numB = parseInt(b.replace(/^.*slide(\d+)\.xml$/, "$1"), 10);
      return numA - numB;
    });
}

function getFallbackSlideLayoutTarget(primaryZip: JSZip): string {
  const layouts = Object.keys(primaryZip.files)
    .filter((f) => f.startsWith("ppt/slideLayouts/slideLayout") && f.endsWith(".xml"))
    .sort();
  if (layouts.length > 0) {
    const filename = layouts[0].replace("ppt/slideLayouts/", "");
    return `../slideLayouts/${filename}`;
  }
  return "../slideLayouts/slideLayout1.xml";
}

/**
 * Merges multiple PPTX ArrayBuffers in exact sequence into a single valid OpenXML PPTX Blob,
 * namespacing media assets per source presentation to prevent filename collisions and
 * validating slideLayout / notesSlide relationships.
 */
export async function mergePptxBuffers(
  buffers: ArrayBuffer[],
  onProgress?: (status: string) => void
): Promise<Blob> {
  if (buffers.length === 0) {
    throw new Error("No PowerPoint decks provided to merge.");
  }

  if (buffers.length === 1) {
    return new Blob([buffers[0]], {
      type: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    });
  }

  const primaryZip = await JSZip.loadAsync(buffers[0]);
  const presXmlFile = primaryZip.file("ppt/presentation.xml");
  const presRelsFile = primaryZip.file("ppt/_rels/presentation.xml.rels");
  const contentTypesFile = primaryZip.file("[Content_Types].xml");

  if (!presXmlFile || !presRelsFile || !contentTypesFile) {
    throw new Error("Base presentation does not contain a valid OpenXML presentation manifest.");
  }

  let presXml = await presXmlFile.async("text");
  let presRelsXml = await presRelsFile.async("text");
  let contentTypesXml = await contentTypesFile.async("text");

  const existingSlideFiles = Object.keys(primaryZip.files).filter(
    (f) => f.startsWith("ppt/slides/slide") && f.endsWith(".xml")
  );
  let nextSlideNumber = existingSlideFiles.length + 1;

  // Determine highest rId
  const rIdMatches = presRelsXml.match(/Id="rId(\d+)"/g) || [];
  let maxRId = 0;
  for (const m of rIdMatches) {
    const num = parseInt(m.replace(/Id="rId(\d+)"/, "$1"), 10);
    if (num > maxRId) maxRId = num;
  }

  // Determine highest slide ID
  const sldIdMatches = presXml.match(/<p:sldId[^>]*id="(\d+)"/g) || [];
  let maxSldId = 255;
  for (const m of sldIdMatches) {
    const match = m.match(/id="(\d+)"/);
    if (match) {
      const num = parseInt(match[1], 10);
      if (num > maxSldId) maxSldId = num;
    }
  }

  const fallbackLayoutTarget = getFallbackSlideLayoutTarget(primaryZip);

  for (let fileIdx = 1; fileIdx < buffers.length; fileIdx++) {
    onProgress?.(`Combining PowerPoint segment ${fileIdx + 1} of ${buffers.length}...`);

    const currentZip = await JSZip.loadAsync(buffers[fileIdx]);
    const currPresXmlFile = currentZip.file("ppt/presentation.xml");
    const currPresRelsFile = currentZip.file("ppt/_rels/presentation.xml.rels");

    const currPresXml = currPresXmlFile ? await currPresXmlFile.async("text") : "";
    const currPresRels = currPresRelsFile ? await currPresRelsFile.async("text") : "";

    const currentSlideFiles = resolveSlideFilesInOrder(currentZip, currPresXml, currPresRels);

    // Track copied media files for this presentation to avoid duplicating within same file
    const mediaRemap = new Map<string, string>();

    for (const origSlidePath of currentSlideFiles) {
      const origZipFile = currentZip.file(origSlidePath);
      if (!origZipFile) continue;

      const targetSlideNum = nextSlideNumber++;
      const targetSlidePath = `ppt/slides/slide${targetSlideNum}.xml`;
      const origSlideXml = await origZipFile.async("text");

      primaryZip.file(targetSlidePath, origSlideXml);

      // Process relationships for this slide
      const origSlideFilename = origSlidePath.replace("ppt/slides/", "");
      const origRelsPath = `ppt/slides/_rels/${origSlideFilename}.rels`;
      const targetRelsPath = `ppt/slides/_rels/slide${targetSlideNum}.xml.rels`;
      const relsFile = currentZip.file(origRelsPath);

      if (relsFile) {
        let relsXml = await relsFile.async("text");

        // Strip dangling notesSlide / comment relationships that are not copied
        relsXml = relsXml.replace(
          /<Relationship\b[^>]*Type="[^"]*\/(notesSlide|comments)"[^>]*\/>/g,
          ""
        );

        // Rewrite relationships safely
        const relTagRegex = /<Relationship\b[^>]*>/g;
        const relTags = relsXml.match(relTagRegex) || [];

        for (const tag of relTags) {
          const targetMatch = tag.match(/\bTarget="([^"]+)"/);
          const typeMatch = tag.match(/\bType="([^"]+)"/);
          if (!targetMatch) continue;

          const relTarget = targetMatch[1];
          const relType = typeMatch ? typeMatch[1] : "";

          // Remap media files with unique per-deck prefix
          if (relTarget.includes("media/")) {
            const normalizedMediaPath = relTarget.startsWith("../")
              ? `ppt/${relTarget.slice(3)}`
              : relTarget.replace(/^\//, "");
            const mediaZipFile = currentZip.file(normalizedMediaPath);
            if (mediaZipFile && !mediaZipFile.dir) {
              let newMediaTarget = mediaRemap.get(normalizedMediaPath);
              if (!newMediaTarget) {
                const origBasename = normalizedMediaPath.split("/").pop() || "asset.png";
                const namespacedName = `m_${fileIdx}_${origBasename}`;
                const destMediaPath = `ppt/media/${namespacedName}`;
                const mediaData = await mediaZipFile.async("arraybuffer");
                primaryZip.file(destMediaPath, mediaData);

                const ext = origBasename.split(".").pop();
                if (ext) {
                  contentTypesXml = ensureContentTypeDefault(contentTypesXml, ext);
                }

                newMediaTarget = `../media/${namespacedName}`;
                mediaRemap.set(normalizedMediaPath, newMediaTarget);
              }
              const updatedTag = tag.replace(`Target="${relTarget}"`, `Target="${newMediaTarget}"`);
              relsXml = relsXml.replace(tag, updatedTag);
            }
          } else if (relType.endsWith("/slideLayout") || relTarget.includes("slideLayouts/")) {
            // Ensure referenced slideLayout exists in primaryZip; otherwise point to fallback layout
            const normalizedLayoutPath = relTarget.startsWith("../")
              ? `ppt/${relTarget.slice(3)}`
              : relTarget.replace(/^\//, "");
            if (!primaryZip.file(normalizedLayoutPath)) {
              const updatedTag = tag.replace(
                `Target="${relTarget}"`,
                `Target="${fallbackLayoutTarget}"`
              );
              relsXml = relsXml.replace(tag, updatedTag);
            }
          }
        }

        primaryZip.file(targetRelsPath, relsXml);
      }

      // Register slide in presentation.xml.rels & presentation.xml
      maxRId++;
      maxSldId++;
      const newRId = `rId${maxRId}`;

      const newRel = `<Relationship Id="${newRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${targetSlideNum}.xml"/>`;
      presRelsXml = presRelsXml.replace("</Relationships>", `${newRel}</Relationships>`);

      const newSldId = `<p:sldId id="${maxSldId}" r:id="${newRId}"/>`;
      if (presXml.includes("</p:sldIdLst>")) {
        presXml = presXml.replace("</p:sldIdLst>", `${newSldId}</p:sldIdLst>`);
      } else if (presXml.includes("</p:sldMasterIdLst>")) {
        presXml = presXml.replace(
          "</p:sldMasterIdLst>",
          `</p:sldMasterIdLst><p:sldIdLst>${newSldId}</p:sldIdLst>`
        );
      }

      const newOverride = `<Override PartName="/${targetSlidePath}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`;
      contentTypesXml = contentTypesXml.replace("</Types>", `${newOverride}</Types>`);
    }
  }

  onProgress?.("Finalizing combined PowerPoint package...");

  primaryZip.file("ppt/presentation.xml", presXml);
  primaryZip.file("ppt/_rels/presentation.xml.rels", presRelsXml);
  primaryZip.file("[Content_Types].xml", contentTypesXml);

  return primaryZip.generateAsync({
    type: "blob",
    mimeType: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });
}
