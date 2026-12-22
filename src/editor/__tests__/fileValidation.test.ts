import { expect, it } from 'vitest';
import { strToU8, zipSync } from 'fflate';
import { inspectOffice } from '../../preview/preview';

function sample(part: string, extra = {}) {
  const data = strToU8('<root/>');
  return new Blob([new Uint8Array(zipSync({ '[Content_Types].xml': data, [part]: data, ...extra }))]);
}

it.each([
  ['docx', 'word/document.xml'],
  ['xlsx', 'xl/workbook.xml'],
  ['pptx', 'ppt/presentation.xml']
] as const)('checks the main part of %s', async (kind, part) => {
  expect((await inspectOffice(sample(part), kind))[part]).toBeDefined();
});

it('rejects renamed files and corrupt data', async () => {
  await expect(inspectOffice(sample('xl/workbook.xml'), 'docx')).rejects.toThrow('扩展名');
  await expect(inspectOffice(new Blob(['PKbad']), 'docx')).rejects.toThrow();
});

it.each(['word/vbaProject.bin', 'word/embeddings/object.bin'])('rejects %s', async path => {
  await expect(inspectOffice(sample('word/document.xml', { [path]: strToU8('a') }), 'docx')).rejects.toThrow('嵌入对象');
});

import { exportName } from '../../toolbar/fileName';

it('keeps the original extension when renaming the exported file', () => {
  expect(exportName(' 方案.v2.docx ', '原稿.DOCX')).toBe('方案.v2.DOCX');
  expect(exportName('报表.pptx', '原稿.xlsx')).toBe('报表.xlsx');
});
it.each(['', 'a/b', 'NUL', '..', 'a:b', '文'.repeat(100)])('rejects invalid file name %s', value => {
  expect(() => exportName(value, '原稿.docx')).toThrow();
});
