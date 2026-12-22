export const MAX_PREVIEW_BYTES = 20 * 1024 * 1024;
const MAX_ARCHIVE_ENTRY_BYTES = 8 * 1024 * 1024;
const MAX_ARCHIVE_TOTAL_BYTES = 24 * 1024 * 1024;
const MAX_ARCHIVE_ENTRIES = 150;
const MAX_ZIP_ENTRIES = 2_000;
const FORMAT_ERROR = '文件内容与格式不符';
const OVERSIZED_OFFICE_ERROR = '文件内部内容过大';
export class PreviewError extends Error {}
function decodeXmlBytes(bytes: Uint8Array): string {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes.subarray(2));
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder('utf-16be').decode(bytes.subarray(2));
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch {
    throw new PreviewError(FORMAT_ERROR);
  }
}

export function parseOfficeXml(bytes: Uint8Array): Document {
  if (bytes.byteLength > MAX_ARCHIVE_ENTRY_BYTES) throw new PreviewError(OVERSIZED_OFFICE_ERROR);
  const text = decodeXmlBytes(bytes);
  if (!text || /<!DOCTYPE|<!ENTITY/i.test(text) || typeof DOMParser === 'undefined') {
    throw new PreviewError(FORMAT_ERROR);
  }
  let document: Document;
  try {
    document = new DOMParser().parseFromString(text, 'application/xml');
  } catch {
    throw new PreviewError(FORMAT_ERROR);
  }
  if (!document.documentElement || document.getElementsByTagNameNS('*', 'parsererror').length) {
    throw new PreviewError(FORMAT_ERROR);
  }
  return document;
}

export function hasUnsafeRelationships(bytes: Uint8Array): boolean {
  const xml = parseOfficeXml(bytes);
  for (const rel of Array.from(xml.getElementsByTagNameNS('*', 'Relationship'))) {
    if (rel.getAttribute('TargetMode')?.trim().toLowerCase() !== 'external') continue;
    const type = rel.getAttribute('Type');
    if (type !== 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink' &&
        type !== 'http://purl.oclc.org/ooxml/officeDocument/relationships/hyperlink') return true;
    const target = rel.getAttribute('Target') || '';
    if (!/^https?:\/\//i.test(target) || !URL.canParse(target)) return true;
  }
  return false;
}

export async function readOfficeZip(
  blob: Blob,
  accept: (name: string) => boolean
): Promise<Record<string, Uint8Array>> {
  if (blob.size > MAX_PREVIEW_BYTES) throw new PreviewError('文件较大');
  const bytes = new Uint8Array(await blob.arrayBuffer());
  if (bytes.length < 4 || bytes[0] !== 0x50 || bytes[1] !== 0x4b) {
    throw new PreviewError(FORMAT_ERROR);
  }
  let unzipSync: typeof import('fflate').unzipSync;
  try {
    ({ unzipSync } = await import('fflate'));
  } catch {
    throw new PreviewError('预览组件加载失败，请稍后重试');
  }
  let inspectedEntries = 0;
  let entryCount = 0;
  let declaredSize = 0;
  let entries: Record<string, Uint8Array>;
  try {
    entries = unzipSync(bytes, {
      filter(entry) {
        inspectedEntries += 1;
        if (inspectedEntries > MAX_ZIP_ENTRIES) throw new PreviewError(OVERSIZED_OFFICE_ERROR);
        if (!accept(entry.name)) return false;
        if (entry.compression !== 0 && entry.compression !== 8) {
          throw new PreviewError(FORMAT_ERROR);
        }
        entryCount += 1;
        declaredSize += entry.originalSize;
        if (
          entryCount > MAX_ARCHIVE_ENTRIES ||
          entry.originalSize > MAX_ARCHIVE_ENTRY_BYTES ||
          declaredSize > MAX_ARCHIVE_TOTAL_BYTES
        ) {
          throw new PreviewError(OVERSIZED_OFFICE_ERROR);
        }
        return true;
      }
    });
  } catch (error) {
    if (error instanceof PreviewError) throw error;
    throw new PreviewError(FORMAT_ERROR);
  }
  let actualSize = 0;
  for (const data of Object.values(entries)) {
    actualSize += data.byteLength;
    if (data.byteLength > MAX_ARCHIVE_ENTRY_BYTES || actualSize > MAX_ARCHIVE_TOTAL_BYTES) {
      throw new PreviewError(OVERSIZED_OFFICE_ERROR);
    }
  }
  return entries;
}


const requiredParts = {
  docx: 'word/document.xml',
  xlsx: 'xl/workbook.xml',
  pptx: 'ppt/presentation.xml'
};

export async function inspectOffice(source: Blob, kind: keyof typeof requiredParts) {
  const entries = await readOfficeZip(source, () => true);
  if (!entries['[Content_Types].xml'] || !entries[requiredParts[kind]]) {
    throw new PreviewError('文件内容与扩展名不符，或缺少必要的文档内容。');
  }
  for (const [path, data] of Object.entries(entries)) {
    if (/vbaProject\.bin$|\/embeddings\//i.test(path)) {
      throw new PreviewError('文件含宏或嵌入对象，请使用桌面软件打开。');
    }
    if (path.toLowerCase().endsWith('.rels') && hasUnsafeRelationships(data)) {
      throw new PreviewError('文档引用了不支持的外部资源。');
    }
  }
  return entries;
}
