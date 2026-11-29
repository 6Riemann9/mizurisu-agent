import {
  DOMParser,
  XMLSerializer,
  type Document,
  type Element,
  type Node,
} from "@xmldom/xmldom";
import JSZip from "jszip";

const DML_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";

export interface PptSlideInPlaceUpdate {
  /** 幻灯片页码（从 1 开始） */
  slideIndex: number;
  replacements?: Array<{ find: string; replace: string; replaceAll?: boolean }>;
  tableUpdates?: Array<{
    tableIndex?: number;
    rowIndex: number;
    colIndex: number;
    text: string;
  }>;
  notes?: string;
}

export interface UpdatePptInPlaceSpec {
  variables?: Record<string, string>;
  slideUpdates?: PptSlideInPlaceUpdate[];
}

export interface UpdatePptInPlaceResult {
  bytes: Uint8Array;
  modifiedSlides: number[];
  replacedCount: number;
  diffSummary: string;
  details: string[];
}

function getElementsByTagLocal(parent: Element | Document, localName: string): Element[] {
  const result: Element[] = [];
  const walk = (node: Node) => {
    if (node.nodeType === 1) {
      const el = node as Element;
      const name = el.localName || el.tagName?.split(":").pop();
      if (name === localName) {
        result.push(el);
      }
    }
    const children = node.childNodes;
    if (children) {
      for (let i = 0; i < children.length; i++) {
        walk(children[i]);
      }
    }
  };
  walk(parent);
  return result;
}

function getDirectChildrenByLocal(parent: Element, localName: string): Element[] {
  const out: Element[] = [];
  for (let i = 0; i < parent.childNodes.length; i++) {
    const child = parent.childNodes[i];
    if (child.nodeType === 1) {
      const el = child as Element;
      const name = el.localName || el.tagName?.split(":").pop();
      if (name === localName) out.push(el);
    }
  }
  return out;
}

function replaceInDrawingParagraph(
  paragraph: Element,
  find: string,
  replace: string,
  replaceAll: boolean
): number {
  if (!find) return 0;
  let count = 0;
  while (true) {
    const tNodes = getElementsByTagLocal(paragraph, "t");
    if (tNodes.length === 0) break;

    const segments: Array<{ node: Element; start: number; end: number; text: string }> = [];
    let full = "";
    for (const t of tNodes) {
      const str = t.textContent || "";
      const start = full.length;
      full += str;
      segments.push({ node: t, start, end: full.length, text: str });
    }

    const hitIdx = full.indexOf(find);
    if (hitIdx < 0) break;
    const hitEnd = hitIdx + find.length;
    const touched = segments.filter((s) => s.end > hitIdx && s.start < hitEnd);
    if (touched.length === 0) break;

    const first = touched[0];
    const last = touched[touched.length - 1];
    const prefix = first.text.slice(0, hitIdx - first.start);
    const suffix = last.text.slice(hitEnd - last.start);

    if (first === last) {
      first.node.textContent = `${prefix}${replace}${suffix}`;
    } else {
      first.node.textContent = `${prefix}${replace}`;
      for (let i = 1; i < touched.length - 1; i++) {
        touched[i].node.textContent = "";
      }
      last.node.textContent = suffix;
    }

    count++;
    if (!replaceAll) break;
  }
  return count;
}

function setDrawingParagraphText(doc: Document, paragraph: Element, text: string): void {
  const runs = getDirectChildrenByLocal(paragraph, "r");
  if (runs.length > 0) {
    let t = getDirectChildrenByLocal(runs[0], "t")[0];
    if (!t) {
      t = doc.createElementNS(DML_NS, "a:t");
      runs[0].appendChild(t);
    }
    t.textContent = text;
    for (let i = 1; i < runs.length; i++) {
      for (const extraT of getElementsByTagLocal(runs[i], "t")) {
        extraT.textContent = "";
      }
    }
    return;
  }
  const r = doc.createElementNS(DML_NS, "a:r");
  const t = doc.createElementNS(DML_NS, "a:t");
  t.textContent = text;
  r.appendChild(t);
  paragraph.appendChild(r);
}

function escapeXmlText(text: string): string {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

const DEFAULT_NOTES_MASTER_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notesMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
</p:notesMaster>`;

function buildNotesParagraphsXml(notesText: string): string {
  const lines = notesText.replace(/\r\n/g, "\n").split("\n");
  if (lines.length === 0 || (lines.length === 1 && lines[0] === "")) {
    return `<a:p><a:endParaRPr lang="zh-CN"/></a:p>`;
  }
  return lines
    .map((line) =>
      line.length > 0
        ? `<a:p><a:r><a:rPr lang="zh-CN" dirty="0"/><a:t>${escapeXmlText(line)}</a:t></a:r></a:p>`
        : `<a:p><a:endParaRPr lang="zh-CN"/></a:p>`
    )
    .join("");
}

function buildNotesSlideXml(notesText: string): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
        <p:txBody><a:bodyPr/><a:lstStyle/>${buildNotesParagraphsXml(notesText)}</p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:notes>`;
}

async function ensureContentTypeOverride(
  zip: JSZip,
  partName: string,
  contentType: string
): Promise<void> {
  const ctFile = zip.file("[Content_Types].xml");
  if (!ctFile) return;
  const xml = await ctFile.async("string");
  if (xml.includes(`PartName="${partName}"`)) return;
  const overrideTag = `<Override PartName="${partName}" ContentType="${contentType}"/>`;
  if (xml.includes("</Types>")) {
    zip.file("[Content_Types].xml", xml.replace("</Types>", `${overrideTag}</Types>`));
  }
}

async function ensureRelsEntry(
  zip: JSZip,
  relsPath: string,
  relType: string,
  target: string
): Promise<void> {
  const existing = zip.file(relsPath);
  const raw = existing
    ? await existing.async("string")
    : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;

  if (raw.includes(`Target="${target}"`) && raw.includes(`Type="${relType}"`)) {
    return;
  }

  let maxId = 0;
  for (const m of raw.matchAll(/Id="rId(\d+)"/g)) {
    const num = Number(m[1]);
    if (Number.isFinite(num) && num > maxId) maxId = num;
  }
  const nextId = `rId${maxId + 1}`;
  const tag = `<Relationship Id="${nextId}" Type="${relType}" Target="${target}"/>`;
  const nextXml = raw.includes("</Relationships>")
    ? raw.replace("</Relationships>", `${tag}</Relationships>`)
    : raw.replace(/<Relationships([^>]*)\/>/, `<Relationships$1>${tag}</Relationships>`);
  zip.file(relsPath, nextXml);
}

/** 精准查找备注页的正文文本框（优先匹配 <p:ph type="body"/>，避开 sldNum 页码占位符） */
function findNotesBodyTxBody(noteDoc: Document): Element | undefined {
  const shapes = getElementsByTagLocal(noteDoc, "sp");
  for (const sp of shapes) {
    const phs = getElementsByTagLocal(sp, "ph");
    if (phs.some((ph) => (ph.getAttribute("type") || "").toLowerCase() === "body")) {
      const body = getDirectChildrenByLocal(sp, "txBody")[0];
      if (body) return body;
    }
  }
  for (const sp of shapes) {
    const phs = getElementsByTagLocal(sp, "ph");
    const isMetaPh = phs.some((ph) => {
      const t = (ph.getAttribute("type") || "").toLowerCase();
      return t === "sldimg" || t === "sldnum" || t === "dt" || t === "hdr" || t === "ftr";
    });
    if (!isMetaPh) {
      const body = getDirectChildrenByLocal(sp, "txBody")[0];
      if (body) return body;
    }
  }
  const txBodies = getElementsByTagLocal(noteDoc, "txBody");
  return txBodies[1] || txBodies[0];
}

/**
 * 为指定页码写入或新建合规的 OOXML 演讲者备注（notesSlide + notesMaster + Content_Types）
 */
export async function ensureSlideNotesInZip(
  zip: JSZip,
  slideIdx: number,
  notesText: string,
  parser = new DOMParser(),
  serializer = new XMLSerializer()
): Promise<boolean> {
  const relPath = `ppt/slides/_rels/slide${slideIdx}.xml.rels`;
  const relFile = zip.file(relPath);
  if (relFile) {
    const relXml = await relFile.async("string");
    const m = relXml.match(/Target="\.\.\/notesSlides\/(notesSlide\d+\.xml)"/i);
    if (m) {
      const notePath = `ppt/notesSlides/${m[1]}`;
      const noteFile = zip.file(notePath);
      if (noteFile) {
        const noteXml = await noteFile.async("string");
        const noteDoc = parser.parseFromString(noteXml, "application/xml");
        const targetBody = findNotesBodyTxBody(noteDoc);
        if (targetBody) {
          const oldParas = getDirectChildrenByLocal(targetBody, "p");
          for (const oldP of oldParas) {
            targetBody.removeChild(oldP);
          }
          const lines = notesText.replace(/\r\n/g, "\n").split("\n");
          for (const line of lines.length > 0 ? lines : [""]) {
            const p = noteDoc.createElementNS(DML_NS, "a:p");
            if (line.length > 0) {
              const r = noteDoc.createElementNS(DML_NS, "a:r");
              const t = noteDoc.createElementNS(DML_NS, "a:t");
              t.textContent = line;
              r.appendChild(t);
              p.appendChild(r);
            }
            targetBody.appendChild(p);
          }
          zip.file(notePath, serializer.serializeToString(noteDoc));
          return true;
        }
      }
    }
  }

  // 若无 notesSlide，则按 OOXML 标准新建 notesMaster1 与对应 notesSlide
  if (!zip.file("ppt/notesMasters/notesMaster1.xml")) {
    zip.file("ppt/notesMasters/notesMaster1.xml", DEFAULT_NOTES_MASTER_XML);
    const hasTheme = Boolean(zip.file("ppt/theme/theme1.xml"));
    const masterRels = hasTheme
      ? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/></Relationships>`
      : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;
    zip.file("ppt/notesMasters/_rels/notesMaster1.xml.rels", masterRels);
    await ensureContentTypeOverride(
      zip,
      "/ppt/notesMasters/notesMaster1.xml",
      "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"
    );
  }

  let noteNumber = slideIdx;
  while (zip.file(`ppt/notesSlides/notesSlide${noteNumber}.xml`)) {
    noteNumber++;
  }
  const noteFileName = `notesSlide${noteNumber}.xml`;
  const notePath = `ppt/notesSlides/${noteFileName}`;
  const noteRelsPath = `ppt/notesSlides/_rels/${noteFileName}.rels`;

  zip.file(notePath, buildNotesSlideXml(notesText));
  zip.file(
    noteRelsPath,
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide${slideIdx}.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster" Target="../notesMasters/notesMaster1.xml"/></Relationships>`
  );
  await ensureRelsEntry(
    zip,
    relPath,
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide",
    `../notesSlides/${noteFileName}`
  );
  await ensureContentTypeOverride(
    zip,
    `/${notePath}`,
    "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"
  );
  return true;
}

/**
 * 为已生成的 PPTX 字节数组批量注入每页演讲者备注（1 对 1 按页序对应）
 */
export async function injectNotesIntoPptxBytes(
  bytes: Uint8Array,
  notesBySlideIndex: Array<string | undefined>
): Promise<Uint8Array> {
  // 非有效 ZIP/PPTX 数据（如轻量化测试占位字节）直接安全原样返回
  if (bytes.length < 4 || bytes[0] !== 0x50 || bytes[1] !== 0x4b) return bytes;
  const hasAnyNotes = notesBySlideIndex.some((n) => typeof n === "string" && n.trim().length > 0);
  if (!hasAnyNotes) return bytes;

  const zip = await JSZip.loadAsync(bytes);
  const parser = new DOMParser();
  const serializer = new XMLSerializer();

  const slidePaths = Object.keys(zip.files)
    .filter((p) => /^ppt\/slides\/slide\d+\.xml$/i.test(p))
    .sort((a, b) => {
      const na = Number(a.match(/(\d+)\.xml$/)?.[1] || 0);
      const nb = Number(b.match(/(\d+)\.xml$/)?.[1] || 0);
      return na - nb;
    });

  let changed = false;
  for (let i = 0; i < slidePaths.length && i < notesBySlideIndex.length; i++) {
    const noteText = notesBySlideIndex[i]?.trim();
    if (!noteText) continue;
    const slideIdx = Number(slidePaths[i].match(/(\d+)\.xml$/)?.[1] || i + 1);
    const ok = await ensureSlideNotesInZip(zip, slideIdx, noteText, parser, serializer);
    if (ok) changed = true;
  }

  return changed ? await zip.generateAsync({ type: "uint8array" }) : bytes;
}

/**
 * 纯 JS OOXML 原地更新既有 `.pptx` 演示文稿，完整保留企业母版、主题、背景、图形与动画。
 */
export async function updatePptDocumentInPlace(
  bytes: Uint8Array,
  spec: UpdatePptInPlaceSpec
): Promise<UpdatePptInPlaceResult> {
  const zip = await JSZip.loadAsync(bytes);
  const parser = new DOMParser();
  const serializer = new XMLSerializer();

  const globalVarReps = Object.entries(spec.variables || {}).map(([k, v]) => ({
    find: k.startsWith("{{") && k.endsWith("}}") ? k : `{{${k}}}`,
    replace: v,
    replaceAll: true,
  }));

  const slideUpdateMap = new Map<number, PptSlideInPlaceUpdate>();
  for (const su of spec.slideUpdates || []) {
    slideUpdateMap.set(su.slideIndex, su);
  }

  const slidePaths = Object.keys(zip.files)
    .filter((p) => /^ppt\/slides\/slide\d+\.xml$/i.test(p))
    .sort((a, b) => {
      const na = Number(a.match(/(\d+)\.xml$/)?.[1] || 0);
      const nb = Number(b.match(/(\d+)\.xml$/)?.[1] || 0);
      return na - nb;
    });

  const modifiedSlideSet = new Set<number>();
  let replacedCount = 0;
  const details: string[] = [];

  for (const slidePath of slidePaths) {
    const slideIdx = Number(slidePath.match(/(\d+)\.xml$/)?.[1] || 0);
    const perSlide = slideUpdateMap.get(slideIdx);
    const reps = [...globalVarReps, ...(perSlide?.replacements || [])];
    if (reps.length === 0 && !perSlide?.tableUpdates?.length && perSlide?.notes === undefined) {
      continue;
    }

    const file = zip.file(slidePath);
    if (!file) continue;
    const rawXml = await file.async("string");
    const doc = parser.parseFromString(rawXml, "application/xml");
    let modifiedThisSlide = false;

    if (reps.length > 0) {
      const paragraphs = getElementsByTagLocal(doc, "p");
      for (const rep of reps) {
        let repHits = 0;
        for (const p of paragraphs) {
          const hit = replaceInDrawingParagraph(
            p,
            rep.find,
            rep.replace,
            rep.replaceAll !== false
          );
          if (hit > 0) {
            repHits += hit;
            modifiedThisSlide = true;
            if (rep.replaceAll === false) break;
          }
        }
        if (repHits > 0) {
          replacedCount += repHits;
          details.push(`第 ${slideIdx} 页替换「${rep.find}」→「${rep.replace}」（${repHits} 处）`);
        }
      }
    }

    if (perSlide?.tableUpdates?.length) {
      const tables = getElementsByTagLocal(doc, "tbl");
      for (const tu of perSlide.tableUpdates) {
        const tblIdx = tu.tableIndex ?? 0;
        const tbl = tables[tblIdx];
        if (!tbl) {
          throw new Error(`第 ${slideIdx} 页未找到第 ${tblIdx + 1} 个表格`);
        }
        const rows = getDirectChildrenByLocal(tbl, "tr");
        const row = rows[tu.rowIndex];
        if (!row) {
          throw new Error(`第 ${slideIdx} 页表格不存在第 ${tu.rowIndex + 1} 行`);
        }
        const cells = getDirectChildrenByLocal(row, "tc");
        const cell = cells[tu.colIndex];
        if (!cell) {
          throw new Error(`第 ${slideIdx} 页表格第 ${tu.rowIndex + 1} 行不存在第 ${tu.colIndex + 1} 列`);
        }
        const cellParas = getElementsByTagLocal(cell, "p");
        if (cellParas.length > 0) {
          setDrawingParagraphText(doc, cellParas[0], tu.text);
          modifiedThisSlide = true;
          details.push(`第 ${slideIdx} 页更新表单元格 (${tu.rowIndex + 1},${tu.colIndex + 1})`);
        }
      }
    }

    if (modifiedThisSlide) {
      zip.file(slidePath, serializer.serializeToString(doc));
      modifiedSlideSet.add(slideIdx);
    }

    // 更新或补建对应页演讲者备注
    if (perSlide?.notes !== undefined) {
      const noted = await ensureSlideNotesInZip(zip, slideIdx, perSlide.notes, parser, serializer);
      if (noted) {
        modifiedSlideSet.add(slideIdx);
        details.push(`更新第 ${slideIdx} 页演讲者备注`);
      }
    }
  }

  const outBytes = await zip.generateAsync({ type: "uint8array" });
  const modifiedSlides = [...modifiedSlideSet].sort((a, b) => a - b);

  return {
    bytes: outBytes,
    modifiedSlides,
    replacedCount,
    diffSummary:
      modifiedSlides.length > 0
        ? `已修改第 ${modifiedSlides.join("、")} 页（替换 ${replacedCount} 处文本）`
        : "未命中需要修改的幻灯片内容",
    details,
  };
}
