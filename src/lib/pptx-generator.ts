/**
 * BDG PPTX Generator — Pure TypeScript
 *
 * Approach:
 *  1. Unpack: treat .pptx as zip, extract all XML + media
 *  2. XML-edit: find text shapes by EMU position, replace text runs preserving formatting
 *  3. Media swap: replace image files in ppt/media/ (same filename = same position/crop)
 *  4. Repack: zip back to valid .pptx
 */

import JSZip from "jszip";
import { readFile } from "fs/promises";
import path from "path";
import {
  NUM_TEMPLATE_SLIDES,
  SLIDE_FIELDS,
  IMAGE_SLOTS,
  PLACEHOLDER_RE,
  FONT_HEADING,
  FONT_BODY,
  COLOR_PRIMARY,
  COLOR_WHITE,
  computeFields,
  type ImageSlotDef,
} from "./pptx-config";

// ─── Template caching ─────────────────────────────────────────────
let templateCache: Buffer | null = null;

async function getTemplate(): Promise<Buffer> {
  if (templateCache) return templateCache;
  const templatePath = path.join(process.cwd(), "public", "template.pptx");
  templateCache = await readFile(templatePath);
  return templateCache;
}

// ─── Types ────────────────────────────────────────────────────────
export interface SlideContent {
  [key: string]: unknown;
}

export interface SlideImages {
  [key: string]: Buffer;
}

// ─── Position matching ────────────────────────────────────────────
const TOLERANCE = 300_000; // EMU

function findTextShapeXml(
  slideXml: string,
  targetLeft: number,
  targetTop: number,
): { start: number; end: number; shapeXml: string } | null {
  // Find all <p:sp> elements that contain <p:txBody>
  const spRegex = /<p:sp>[\s\S]*?<\/p:sp>/g;
  let best: { start: number; end: number; shapeXml: string; dist: number } | null = null;

  let match;
  while ((match = spRegex.exec(slideXml)) !== null) {
    const shapeXml = match[0];
    if (!shapeXml.includes("<p:txBody>") && !shapeXml.includes("<p:txBody ")) continue;

    // Extract position from <a:off x="..." y="..."/>
    const offMatch = shapeXml.match(/<a:off x="(\d+)" y="(\d+)"/);
    if (!offMatch) continue;

    const x = parseInt(offMatch[1], 10);
    const y = parseInt(offMatch[2], 10);
    const dl = Math.abs(x - targetLeft);
    const dt = Math.abs(y - targetTop);

    if (dl < TOLERANCE && dt < TOLERANCE) {
      const dist = dl + dt;
      if (!best || dist < best.dist) {
        best = { start: match.index, end: match.index + shapeXml.length, shapeXml, dist };
      }
    }
  }

  return best ? { start: best.start, end: best.end, shapeXml: best.shapeXml } : null;
}

// ─── XML element extraction (tag-balanced) ───────────────────────

/**
 * Extract a complete XML element by tag name, properly handling nested
 * child elements that may contain self-closing tags.
 * Returns the full element string including open and close tags.
 */
function extractElement(xml: string, tagName: string): string | null {
  // Try self-closing first: <tagName ... />
  const selfCloseRegex = new RegExp(`<${tagName}(?:\\s[^>]*)?\\/>`);
  const selfCloseMatch = xml.match(selfCloseRegex);

  // Try open/close pair: <tagName ...>...</tagName>
  const openTag = `<${tagName}`;
  const closeTag = `</${tagName}>`;
  const openIdx = xml.indexOf(openTag);

  if (openIdx === -1) return null;

  // Check if this is self-closing (no children)
  const tagEnd = xml.indexOf(">", openIdx);
  if (tagEnd === -1) return null;
  if (xml[tagEnd - 1] === "/") {
    // Self-closing tag
    return xml.substring(openIdx, tagEnd + 1);
  }

  // Has children — find the balanced close tag
  let depth = 1;
  let pos = tagEnd + 1;
  while (depth > 0 && pos < xml.length) {
    const nextOpen = xml.indexOf(openTag, pos);
    const nextClose = xml.indexOf(closeTag, pos);

    if (nextClose === -1) return null; // malformed

    if (nextOpen !== -1 && nextOpen < nextClose) {
      // Check if this open tag is self-closing
      const innerEnd = xml.indexOf(">", nextOpen);
      if (innerEnd !== -1 && xml[innerEnd - 1] === "/") {
        pos = innerEnd + 1; // skip self-closing, don't change depth
      } else {
        depth++;
        pos = nextOpen + openTag.length;
      }
    } else {
      depth--;
      if (depth === 0) {
        return xml.substring(openIdx, nextClose + closeTag.length);
      }
      pos = nextClose + closeTag.length;
    }
  }

  // Fallback to self-closing match if balanced search failed
  return selfCloseMatch ? selfCloseMatch[0] : null;
}

// ─── Text replacement (preserving formatting) ─────────────────────

function replaceTextInShape(shapeXml: string, newText: string): string {
  // Find the <p:txBody>...</p:txBody> section
  const txBodyStart = shapeXml.indexOf("<p:txBody>");
  const txBodyEnd = shapeXml.indexOf("</p:txBody>");
  if (txBodyStart === -1 || txBodyEnd === -1) return shapeXml;

  const txBody = shapeXml.substring(txBodyStart, txBodyEnd + "</p:txBody>".length);

  // Extract bodyPr and lstStyle (everything before first <a:p>)
  const firstPIdx = txBody.indexOf("<a:p>");
  const firstPIdxAlt = txBody.indexOf("<a:p ");
  const pStart = firstPIdx === -1 ? firstPIdxAlt :
    firstPIdxAlt === -1 ? firstPIdx :
    Math.min(firstPIdx, firstPIdxAlt);

  if (pStart === -1) return shapeXml;

  const headerPart = txBody.substring(0, pStart); // <p:txBody><a:bodyPr.../><a:lstStyle/>

  // Extract formatting using balanced tag extraction
  const rPr = extractElement(txBody, "a:rPr") || '<a:rPr lang="nl-NL" dirty="0"/>';
  const pPr = extractElement(txBody, "a:pPr") || "";
  const endParaRPr = extractElement(txBody, "a:endParaRPr") || "";

  // Build new paragraphs
  const lines = newText ? newText.split("\n") : [""];
  const paragraphs = lines
    .map((line) => {
      const escapedLine = escapeXml(line);
      return `<a:p>${pPr}<a:r>${rPr}<a:t>${escapedLine}</a:t></a:r>${endParaRPr}</a:p>`;
    })
    .join("");

  const newTxBody = `${headerPart}${paragraphs}</p:txBody>`;

  return shapeXml.substring(0, txBodyStart) + newTxBody + shapeXml.substring(txBodyEnd + "</p:txBody>".length);
}

function escapeXml(str: string): string {
  return str
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

// ─── Placeholder cleanup ──────────────────────────────────────────

function cleanPlaceholderText(slideXml: string): string {
  // Find all text shapes and check for placeholder text
  const spRegex = /<p:sp>[\s\S]*?<\/p:sp>/g;
  let result = slideXml;

  let match;
  // Collect all matches first to avoid mutation during iteration
  const shapes: { start: number; end: number; xml: string }[] = [];
  while ((match = spRegex.exec(slideXml)) !== null) {
    shapes.push({ start: match.index, end: match.index + match[0].length, xml: match[0] });
  }

  // Process in reverse to preserve indices
  for (let i = shapes.length - 1; i >= 0; i--) {
    const shape = shapes[i];
    if (!shape.xml.includes("<p:txBody")) continue;

    // Extract plain text from all <a:t> elements
    const texts: string[] = [];
    const tRegex = /<a:t>([^<]*)<\/a:t>/g;
    let tMatch;
    while ((tMatch = tRegex.exec(shape.xml)) !== null) {
      texts.push(tMatch[1]);
    }
    const fullText = texts.join("");

    if (PLACEHOLDER_RE.test(fullText)) {
      const cleaned = replaceTextInShape(shape.xml, "");
      result = result.substring(0, shape.start) + cleaned + result.substring(shape.end);
    }
  }

  return result;
}

// ─── Image replacement ────────────────────────────────────────────

function getImageContentType(ext: string): string {
  const types: Record<string, string> = {
    jpg: "image/jpeg",
    jpeg: "image/jpeg",
    png: "image/png",
    gif: "image/gif",
    svg: "image/svg+xml",
    emf: "image/x-emf",
    webp: "image/webp",
  };
  return types[ext.toLowerCase()] || "image/jpeg";
}

async function replaceImages(
  zip: JSZip,
  slideIndex: number,
  images: SlideImages,
): Promise<void> {
  const slots = IMAGE_SLOTS[slideIndex];
  if (!slots || Object.keys(images).length === 0) return;

  const slideNum = slideIndex + 1;
  const slideXmlPath = `ppt/slides/slide${slideNum}.xml`;
  const slideRelsPath = `ppt/slides/_rels/slide${slideNum}.xml.rels`;

  const slideXml = await zip.file(slideXmlPath)!.async("string");
  const relsXml = await zip.file(slideRelsPath)?.async("string") || "";

  for (const slot of slots) {
    const imageBuffer = images[slot.key];
    if (!imageBuffer) continue;

    let mediaPath: string | null = null;

    if (slot.idx >= 0) {
      // Find placeholder by idx in XML, get its rId, then resolve media path
      mediaPath = findMediaPathByPlaceholder(slideXml, relsXml, slot.idx);
    }

    if (!mediaPath) {
      // Find image by position matching
      mediaPath = findMediaPathByPosition(slideXml, relsXml, slot.pos);
    }

    if (mediaPath) {
      // Replace the media file directly — same filename, new content
      zip.file(mediaPath, imageBuffer);
    } else {
      // Fallback: add new image and create relationship
      await addNewImage(zip, slideIndex, slot, imageBuffer, slideXml, slideXmlPath, relsXml, slideRelsPath);
    }
  }
}

function findMediaPathByPlaceholder(
  slideXml: string,
  relsXml: string,
  placeholderIdx: number,
): string | null {
  // Find shape with <p:ph idx="N"/>, then get its r:embed rId
  const phPattern = new RegExp(
    `<p:ph[^>]*idx="${placeholderIdx}"[^/]*/>`
  );
  const phMatch = slideXml.match(phPattern);
  if (!phMatch) return null;

  // Find the enclosing <p:pic> or <p:sp> to get the r:embed
  const phPos = slideXml.indexOf(phMatch[0]);

  // Look backwards for the start of the pic element
  const picStart = slideXml.lastIndexOf("<p:pic>", phPos);
  if (picStart === -1) return null;
  const picEnd = slideXml.indexOf("</p:pic>", phPos);
  if (picEnd === -1) return null;

  const picXml = slideXml.substring(picStart, picEnd + 8);
  const embedMatch = picXml.match(/r:embed="([^"]+)"/);
  if (!embedMatch) return null;

  return resolveMediaPath(relsXml, embedMatch[1]);
}

function findMediaPathByPosition(
  slideXml: string,
  relsXml: string,
  pos: [number, number, number, number],
): string | null {
  const [targetLeft, targetTop] = pos;
  const tolerance = 500_000;

  // Find all <p:pic> elements
  const picRegex = /<p:pic>[\s\S]*?<\/p:pic>/g;
  let match;
  let bestRId: string | null = null;
  let bestDist = Infinity;

  while ((match = picRegex.exec(slideXml)) !== null) {
    const picXml = match[0];
    const offMatch = picXml.match(/<a:off x="(-?\d+)" y="(-?\d+)"/);
    if (!offMatch) continue;

    const x = parseInt(offMatch[1], 10);
    const y = parseInt(offMatch[2], 10);
    const dl = Math.abs(x - targetLeft);
    const dt = Math.abs(y - targetTop);

    if (dl < tolerance && dt < tolerance) {
      const dist = dl + dt;
      if (dist < bestDist) {
        bestDist = dist;
        const embedMatch = picXml.match(/r:embed="([^"]+)"/);
        if (embedMatch) bestRId = embedMatch[1];
      }
    }
  }

  if (!bestRId) return null;
  return resolveMediaPath(relsXml, bestRId);
}

function resolveMediaPath(relsXml: string, rId: string): string | null {
  const relPattern = new RegExp(
    `Id="${rId}"[^>]*Target="([^"]+)"`,
  );
  const relMatch = relsXml.match(relPattern);
  if (!relMatch) return null;

  // Target is relative like "../media/image2.jpg"
  const target = relMatch[1];
  return `ppt/${target.replace("../", "")}`;
}

async function addNewImage(
  zip: JSZip,
  slideIndex: number,
  slot: ImageSlotDef,
  imageBuffer: Buffer,
  slideXml: string,
  slideXmlPath: string,
  relsXml: string,
  slideRelsPath: string,
): Promise<void> {
  // Determine next available media filename
  const mediaFiles = Object.keys(zip.files).filter((f) => f.startsWith("ppt/media/image"));
  const maxNum = mediaFiles.reduce((max, f) => {
    const m = f.match(/image(\d+)/);
    return m ? Math.max(max, parseInt(m[1], 10)) : max;
  }, 0);
  const newNum = maxNum + 1;
  const newMediaPath = `ppt/media/image${newNum}.jpg`;

  // Add the image file
  zip.file(newMediaPath, imageBuffer);

  // Find next rId
  const rIdNums = [...relsXml.matchAll(/Id="rId(\d+)"/g)].map((m) => parseInt(m[1], 10));
  const nextRId = `rId${Math.max(0, ...rIdNums) + 1}`;

  // Add relationship
  const newRel = `<Relationship Id="${nextRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image${newNum}.jpg"/>`;
  const updatedRels = relsXml.replace("</Relationships>", `${newRel}</Relationships>`);
  zip.file(slideRelsPath, updatedRels);

  // Add pic element to slide XML
  const [left, top, width, height] = slot.pos;
  const picXml = `<p:pic><p:nvPicPr><p:cNvPr id="${100 + newNum}" name="Image ${newNum}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${nextRId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="${left}" y="${top}"/><a:ext cx="${width}" cy="${height}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;

  // Insert before </p:spTree>
  const updatedSlideXml = slideXml.replace("</p:spTree>", `${picXml}</p:spTree>`);
  zip.file(slideXmlPath, updatedSlideXml);

  // Ensure Content_Types has jpg
  const ctPath = "[Content_Types].xml";
  const ct = await zip.file(ctPath)!.async("string");
  if (!ct.includes('Extension="jpg"')) {
    const updatedCt = ct.replace(
      "</Types>",
      '<Default Extension="jpg" ContentType="image/jpeg"/></Types>',
    );
    zip.file(ctPath, updatedCt);
  }
}

// ─── Table handling (slide 19) ────────────────────────────────────

function handleTable(slideXml: string, content: SlideContent): string {
  const headers = content.headers as string[];
  const rows = content.rows as string[][];
  if (!headers?.length || !rows?.length) return slideXml;

  // Find existing table
  const tblMatch = slideXml.match(/<a:tbl>[\s\S]*?<\/a:tbl>/);
  if (!tblMatch) return slideXml;

  // Build column grid
  const numCols = headers.length;
  const totalWidth = 10467040;
  const colWidth = Math.floor(totalWidth / numCols);

  const gridCols = headers
    .map(() => `<a:gridCol w="${colWidth}"/>`)
    .join("");

  // Build header row
  const headerCells = headers
    .map((h) => {
      const escaped = escapeXml(String(h));
      return `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="nl-NL" sz="1000" b="1" dirty="0"><a:solidFill><a:srgbClr val="${COLOR_WHITE}"/></a:solidFill><a:latin typeface="${FONT_HEADING}"/></a:rPr><a:t>${escaped}</a:t></a:r></a:p></a:txBody><a:tcPr><a:solidFill><a:srgbClr val="${COLOR_PRIMARY}"/></a:solidFill></a:tcPr></a:tc>`;
    })
    .join("");
  const headerRow = `<a:tr h="370840">${headerCells}</a:tr>`;

  // Build data rows
  const dataRows = rows
    .map((row) => {
      const cells = row
        .slice(0, numCols)
        .map((val) => {
          const escaped = escapeXml(String(val));
          return `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="nl-NL" sz="1000" dirty="0"><a:latin typeface="${FONT_BODY}"/></a:rPr><a:t>${escaped}</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>`;
        })
        .join("");
      // Pad with empty cells if row is shorter than headers
      const padding = Array.from({ length: Math.max(0, numCols - row.length) })
        .map(() => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="nl-NL"/></a:p></a:txBody><a:tcPr/></a:tc>`)
        .join("");
      return `<a:tr h="370840">${cells}${padding}</a:tr>`;
    })
    .join("");

  const newTable = `<a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{5940675A-B579-460E-94D1-54222C63F5DA}</a:tableStyleId></a:tblPr><a:tblGrid>${gridCols}</a:tblGrid>${headerRow}${dataRows}</a:tbl>`;

  return slideXml.replace(tblMatch[0], newTable);
}

// ─── Remove slides 25-26 (icon reference sheets) ─────────────────

async function removeIconSheets(zip: JSZip): Promise<void> {
  // Remove from presentation.xml: last 2 <p:sldId> entries
  const presPath = "ppt/presentation.xml";
  let presXml = await zip.file(presPath)!.async("string");

  // Parse slide IDs
  const sldIdListMatch = presXml.match(/<p:sldIdLst>([\s\S]*?)<\/p:sldIdLst>/);
  if (!sldIdListMatch) return;

  const sldIds = [...sldIdListMatch[1].matchAll(/<p:sldId[^/]*\/>/g)].map((m) => m[0]);
  if (sldIds.length <= NUM_TEMPLATE_SLIDES) return;

  // Get rIds for slides to remove
  const toRemove = sldIds.slice(NUM_TEMPLATE_SLIDES);
  const rIdsToRemove = toRemove
    .map((s) => s.match(/r:id="([^"]+)"/)?.[1])
    .filter(Boolean) as string[];

  // Remove from sldIdLst
  const keptSldIds = sldIds.slice(0, NUM_TEMPLATE_SLIDES).join("");
  presXml = presXml.replace(sldIdListMatch[0], `<p:sldIdLst>${keptSldIds}</p:sldIdLst>`);
  zip.file(presPath, presXml);

  // Remove from presentation.xml.rels
  const presRelsPath = "ppt/_rels/presentation.xml.rels";
  let presRels = await zip.file(presRelsPath)!.async("string");

  // Resolve slide filenames to remove
  const slideFilesToRemove: string[] = [];
  for (const rId of rIdsToRemove) {
    const relMatch = presRels.match(new RegExp(`<Relationship[^>]*Id="${rId}"[^>]*Target="([^"]+)"[^/]*/>`));
    if (relMatch) {
      slideFilesToRemove.push(`ppt/${relMatch[1]}`);
      presRels = presRels.replace(relMatch[0], "");
    }
  }
  zip.file(presRelsPath, presRels);

  // Remove slide files and their rels
  for (const slidePath of slideFilesToRemove) {
    zip.remove(slidePath);
    const slideRelsPath = slidePath.replace("slides/", "slides/_rels/") + ".rels";
    if (zip.file(slideRelsPath)) {
      zip.remove(slideRelsPath);
    }
  }

  // Clean up [Content_Types].xml — remove Override entries for deleted slides
  const ctPath = "[Content_Types].xml";
  let ct = await zip.file(ctPath)!.async("string");
  for (const slidePath of slideFilesToRemove) {
    const partName = `/${slidePath}`;
    const escaped = partName.replace(/\//g, "\\/");
    const overridePattern = new RegExp(`<Override[^>]*PartName="${escaped}"[^>]*/>`);
    ct = ct.replace(overridePattern, "");
  }
  zip.file(ctPath, ct);

  // Clean up notes slides that reference removed slides
  const notesRelsDir = "ppt/notesSlides/_rels/";
  const notesSlideDir = "ppt/notesSlides/";
  for (const filePath of Object.keys(zip.files)) {
    if (!filePath.startsWith(notesRelsDir) || !filePath.endsWith(".rels")) continue;
    const relsContent = await zip.file(filePath)!.async("string");
    for (const removedSlide of slideFilesToRemove) {
      const slideFileName = removedSlide.split("/").pop();
      if (relsContent.includes(slideFileName!)) {
        // Remove this notes slide and its rels
        const notesFileName = filePath.replace(notesRelsDir, "").replace(".rels", "");
        zip.remove(filePath);
        const notesPath = notesSlideDir + notesFileName;
        if (zip.file(notesPath)) {
          zip.remove(notesPath);
          // Also remove from Content_Types
          const notesPartName = `/${notesPath}`;
          const notesEscaped = notesPartName.replace(/\//g, "\\/");
          ct = ct.replace(new RegExp(`<Override[^>]*PartName="${notesEscaped}"[^>]*/>`), "");
        }
        break;
      }
    }
  }
  // Write final Content_Types
  zip.file(ctPath, ct);
}

// ─── Main entry point ─────────────────────────────────────────────

export async function generatePptx(
  slidesContent: SlideContent[],
  slidesImages: SlideImages[],
): Promise<Buffer> {
  // 1. UNPACK: Load template into JSZip
  const templateBuffer = await getTemplate();
  const zip = await JSZip.loadAsync(templateBuffer);

  // 2. Process each of the 24 slides
  for (let i = 0; i < NUM_TEMPLATE_SLIDES; i++) {
    const content = slidesContent[i] || {};
    const images = slidesImages[i] || {};
    const slideNum = i + 1;
    const slideXmlPath = `ppt/slides/slide${slideNum}.xml`;

    let slideXml = await zip.file(slideXmlPath)!.async("string");

    // 2a. XML-EDIT: Replace text fields
    const computed = computeFields(i, content);
    const allFields = { ...content, ...computed };
    const fieldDefs = SLIDE_FIELDS[i] || [];

    for (const fieldDef of fieldDefs) {
      const value = allFields[fieldDef.key];
      if (value) {
        const found = findTextShapeXml(slideXml, fieldDef.pos[0], fieldDef.pos[1]);
        if (found) {
          const updatedShape = replaceTextInShape(found.shapeXml, String(value));
          slideXml = slideXml.substring(0, found.start) + updatedShape + slideXml.substring(found.end);
        }
      }
    }

    // 2b. Handle table (slide 19)
    if (i === 19) {
      slideXml = handleTable(slideXml, content);
    }

    // 2c. Clean up placeholder text
    slideXml = cleanPlaceholderText(slideXml);

    // Write updated slide XML back
    zip.file(slideXmlPath, slideXml);

    // 3. MEDIA SWAP: Replace images
    if (Object.keys(images).length > 0) {
      await replaceImages(zip, i, images);
    }
  }

  // 4. Remove icon reference sheets (slides 25-26)
  await removeIconSheets(zip);

  // 5. REPACK: Generate output .pptx
  const outputBuffer = await zip.generateAsync({
    type: "nodebuffer",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });

  return outputBuffer;
}
