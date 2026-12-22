import { shallowRef } from 'vue';

const aliases = [
  ['宋体', 'SimSun', 'Songti SC', 'STSong'],
  ['黑体', 'SimHei', 'Heiti SC', 'STHeiti'],
  ['楷体', 'KaiTi', 'Kaiti SC', 'STKaiti'],
  ['仿宋', 'FangSong', 'STFangsong'],
  ['微软雅黑', 'Microsoft YaHei', 'PingFang SC'],
  ['等线', 'DengXian', 'PingFang SC']
];

export const chineseFamilies = aliases.map(([name]) => name);
export const localFamilies = shallowRef<string[]>([]);
export const localFaces = shallowRef<FontFace[]>([]);

// Resolve missing Windows faces locally without changing the font name saved in Office files.
export const fallbackFaces = typeof FontFace === 'undefined' ? [] : aliases.flatMap(names =>
  names.slice(0, 2).map(name => {
    const source = names.map(f => 'local(' + JSON.stringify(f) + ')').join(', ');
    const face = new FontFace(name, source);
    document.fonts.add(face);
    return face;
  })
);

type LocalFace = { family: string; fullName: string; postscriptName: string; style: string };
export async function readOfficeFonts() {
  const browser = window as Window & { queryLocalFonts?: () => Promise<LocalFace[]> };
  if (!browser.queryLocalFonts) throw new Error('unsupported');
  const rows = await browser.queryLocalFonts();
  const families = new Map<string, LocalFace>();
  for (const row of rows) {
    if (!row.family || row.family.startsWith('@')) continue;
    if (!families.has(row.family) || /^(regular|normal|常规)$/i.test(row.style)) families.set(row.family, row);
  }
  if (!families.size) throw new Error('empty');
  localFamilies.value = [...families.keys()].toSorted((a, b) => a.localeCompare(b, 'zh-CN'));
  localFaces.value = [...families.values()].map(row =>
    new FontFace(row.family, [row.postscriptName, row.fullName].map(name => 'local(' + JSON.stringify(name) + ')').join(', '))
  );
  return families.size;
}
