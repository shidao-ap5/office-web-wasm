export interface FormulaPreset {
  id: string;
  category: 'algebra' | 'calculus' | 'geometry' | 'statistics' | 'finance';
  name: string;
  preview: string;
  linear: string;
  oMathXml: string;
}

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';

function esc(value: string): string {
  return value.replace(/[&<>"']/g, ch =>
    ch === '&' ? '&amp;' : ch === '<' ? '&lt;' : ch === '>' ? '&gt;' : ch === '"' ? '&quot;' : '&apos;'
  );
}

function mRun(text: string, italic = false): string {
  const sty = italic ? '' : '<m:rPr><m:sty m:val="p"/></m:rPr>';
  return `<m:r>${sty}<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr><m:t>${esc(text)}</m:t></m:r>`;
}

function mFrac(num: string, den: string): string {
  return `<m:f><m:num>${num}</m:num><m:den>${den}</m:den></m:f>`;
}

function mSup(base: string, sup: string): string {
  return `<m:sSup><m:e>${base}</m:e><m:sup>${sup}</m:sup></m:sSup>`;
}

function mSub(base: string, sub: string): string {
  return `<m:sSub><m:e>${base}</m:e><m:sub>${sub}</m:sub></m:sSub>`;
}

function mSubSup(base: string, sub: string, sup: string): string {
  return `<m:sSubSup><m:e>${base}</m:e><m:sub>${sub}</m:sub><m:sup>${sup}</m:sup></m:sSubSup>`;
}

function mRad(expr: string, deg?: string): string {
  return deg
    ? `<m:rad><m:deg>${deg}</m:deg><m:e>${expr}</m:e></m:rad>`
    : `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${expr}</m:e></m:rad>`;
}

function mNary(chr: string, sub: string, sup: string, expr: string): string {
  return `<m:nary><m:naryPr><m:chr m:val="${esc(chr)}"/><m:limLoc m:val="undOvr"/></m:naryPr><m:sub>${sub}</m:sub><m:sup>${sup}</m:sup><m:e>${expr}</m:e></m:nary>`;
}

function mParen(inner: string, beg = '(', end = ')'): string {
  return `<m:d><m:dPr><m:begChr m:val="${esc(beg)}"/><m:endChr m:val="${esc(end)}"/></m:dPr><m:e>${inner}</m:e></m:d>`;
}

function mMatrix(rows: string[][]): string {
  const mrs = rows.map(cols => `<m:mr>${cols.map(c => `<m:e>${c}</m:e>`).join('')}</m:mr>`).join('');
  return `<m:d><m:dPr><m:begChr m:val="["/><m:endChr m:val="]"/></m:dPr><m:e><m:m>${mrs}</m:m></m:e></m:d>`;
}

function wrapMath(inner: string): string {
  return `<m:oMath xmlns:m="${M_NS}" xmlns:w="${W_NS}">${inner}</m:oMath>`;
}

export const FORMULA_CATEGORY_LABELS: Record<FormulaPreset['category'], string> = {
  algebra: '代数方程',
  calculus: '微积分与级数',
  geometry: '几何与三角',
  statistics: '概率与统计',
  finance: '财务与指标'
};

export const FORMULA_PRESETS: readonly FormulaPreset[] = [
  {
    id: 'quadratic',
    category: 'algebra',
    name: '一元二次求根公式',
    preview: 'x = (-b ± √(b² - 4ac)) / (2a)',
    linear: 'x = (-b ± √(b^2 - 4ac)) / (2a)',
    oMathXml: wrapMath(
      mRun('x = ', true) +
        mFrac(
          mRun('-b ± ', true) + mRad(mSup(mRun('b', true), mRun('2')) + mRun(' - 4ac', true)),
          mRun('2a', true)
        )
    )
  },
  {
    id: 'pythagorean',
    category: 'geometry',
    name: '勾股定理',
    preview: 'a² + b² = c²',
    linear: 'a^2 + b^2 = c^2',
    oMathXml: wrapMath(
      mSup(mRun('a', true), mRun('2')) +
        mRun(' + ') +
        mSup(mRun('b', true), mRun('2')) +
        mRun(' = ') +
        mSup(mRun('c', true), mRun('2'))
    )
  },
  {
    id: 'binomial',
    category: 'algebra',
    name: '二项式定理',
    preview: '(a + b)ⁿ = ∑ C(n, k) aⁿ⁻ᵏ bᵏ',
    linear: '(a + b)^n = Σ_{k=0}^{n} C_n^k a^{n-k} b^k',
    oMathXml: wrapMath(
      mSup(mParen(mRun('a + b', true)), mRun('n', true)) +
        mRun(' = ') +
        mNary(
          '∑',
          mRun('k=0'),
          mRun('n', true),
          mSubSup(mRun('C', true), mRun('n', true), mRun('k', true)) +
            mSup(mRun('a', true), mRun('n-k', true)) +
            mSup(mRun('b', true), mRun('k', true))
        )
    )
  },
  {
    id: 'fraction-ratio',
    category: 'finance',
    name: '同比增长率',
    preview: 'r = (本期数 - 同期数) / 同期数 × 100%',
    linear: 'r = (本期数 - 同期数) / 同期数 × 100%',
    oMathXml: wrapMath(
      mRun('r = ', true) + mFrac(mRun('本期数 − 同期数'), mRun('同期数')) + mRun(' × 100%')
    )
  },
  {
    id: 'cagr',
    category: 'finance',
    name: '复合年均增长率 (CAGR)',
    preview: 'CAGR = (终值 / 初值)^(1/n) - 1',
    linear: 'CAGR = (终值 / 初值)^(1/n) - 1',
    oMathXml: wrapMath(
      mRun('CAGR = ') +
        mSup(mParen(mFrac(mRun('终值'), mRun('初值'))), mFrac(mRun('1'), mRun('n', true))) +
        mRun(' − 1')
    )
  },
  {
    id: 'integral',
    category: 'calculus',
    name: '定积分与牛顿-莱布尼茨',
    preview: '∫ₐᵇ f(x)dx = F(b) - F(a)',
    linear: '∫_{a}^{b} f(x) dx = F(b) - F(a)',
    oMathXml: wrapMath(
      mNary('∫', mRun('a', true), mRun('b', true), mRun('f(x) dx', true)) + mRun(' = F(b) - F(a)', true)
    )
  },
  {
    id: 'derivative',
    category: 'calculus',
    name: '导数定义（极限形式）',
    preview: "f'(x) = lim(Δx→0) [f(x+Δx) - f(x)] / Δx",
    linear: "f'(x) = lim_{Δx→0} (f(x+Δx) - f(x)) / Δx",
    oMathXml: wrapMath(
      mRun("f'(x) = ", true) +
        mSub(mRun('lim'), mRun('Δx→0')) +
        mFrac(mRun('f(x + Δx) - f(x)', true), mRun('Δx'))
    )
  },
  {
    id: 'taylor',
    category: 'calculus',
    name: '指数函数泰勒展开',
    preview: 'eˣ = ∑ xⁿ / n!',
    linear: 'e^x = Σ_{n=0}^{∞} x^n / n!',
    oMathXml: wrapMath(
      mSup(mRun('e', true), mRun('x', true)) +
        mRun(' = ') +
        mNary('∑', mRun('n=0'), mRun('∞'), mFrac(mSup(mRun('x', true), mRun('n', true)), mRun('n!')))
    )
  },
  {
    id: 'circle-area',
    category: 'geometry',
    name: '圆面积与周长',
    preview: 'S = πr², C = 2πr',
    linear: 'S = πr^2, C = 2πr',
    oMathXml: wrapMath(mRun('S = π') + mSup(mRun('r', true), mRun('2')) + mRun(' ,  C = 2πr'))
  },
  {
    id: 'trig-identity',
    category: 'geometry',
    name: '三角函数平方关系',
    preview: 'sin²θ + cos²θ = 1',
    linear: 'sin^2 θ + cos^2 θ = 1',
    oMathXml: wrapMath(
      mSup(mRun('sin'), mRun('2')) +
        mRun('θ + ') +
        mSup(mRun('cos'), mRun('2')) +
        mRun('θ = 1')
    )
  },
  {
    id: 'mean-variance',
    category: 'statistics',
    name: '样本均值与标准差',
    preview: 's = √[ ∑(xᵢ - x̄)² / (n - 1) ]',
    linear: 's = √( Σ_{i=1}^{n} (x_i - x̄)^2 / (n - 1) )',
    oMathXml: wrapMath(
      mRun('s = ', true) +
        mRad(
          mFrac(
            mNary('∑', mRun('i=1'), mRun('n', true), mSup(mParen(mSub(mRun('x', true), mRun('i', true)) + mRun(' - x̄', true)), mRun('2'))),
            mRun('n - 1', true)
          )
        )
    )
  },
  {
    id: 'bayes',
    category: 'statistics',
    name: '贝叶斯公式',
    preview: 'P(A|B) = P(B|A)P(A) / P(B)',
    linear: 'P(A|B) = (P(B|A) × P(A)) / P(B)',
    oMathXml: wrapMath(
      mRun('P(A|B) = ', true) + mFrac(mRun('P(B|A)·P(A)', true), mRun('P(B)', true))
    )
  },
  {
    id: 'matrix2x2',
    category: 'algebra',
    name: '二阶矩阵',
    preview: '[a b; c d]',
    linear: '[a, b; c, d]',
    oMathXml: wrapMath(
      mRun('A = ', true) + mMatrix([[mSub(mRun('a', true), mRun('11')), mSub(mRun('a', true), mRun('12'))], [mSub(mRun('a', true), mRun('21')), mSub(mRun('a', true), mRun('22'))]])
    )
  }
];

function stripGroup(value: string): string {
  const s = value.trim();
  if ((s.startsWith('{') && s.endsWith('}')) || (s.startsWith('(') && s.endsWith(')'))) {
    // Ensure balanced parens across the entire string before unwrapping
    const open = s[0];
    const close = s[s.length - 1];
    let depth = 0;
    let wrapped = true;
    for (let i = 0; i < s.length; i++) {
      if (s[i] === open) depth++;
      else if (s[i] === close) depth--;
      if (depth === 0 && i < s.length - 1) {
        wrapped = false;
        break;
      }
    }
    if (wrapped && depth === 0) return s.slice(1, -1).trim();
  }
  return s;
}

function splitTopLevel(input: string, separator: string): string[] {
  const out: string[] = [];
  let depth = 0;
  let cur = '';
  for (let i = 0; i < input.length; i++) {
    const ch = input[i];
    if (ch === '(' || ch === '{' || ch === '[') depth++;
    else if (ch === ')' || ch === '}' || ch === ']') depth = Math.max(0, depth - 1);
    if (depth === 0 && input.slice(i, i + separator.length) === separator) {
      out.push(cur);
      cur = '';
      i += separator.length - 1;
      continue;
    }
    cur += ch;
  }
  out.push(cur);
  return out;
}

function convertSegmentToOmml(raw: string): string {
  const text = raw.trim();
  if (!text) return mRun('');

  // Matrix syntax: [a, b; c, d]
  if (text.startsWith('[') && text.endsWith(']') && text.includes(';')) {
    const body = text.slice(1, -1);
    const rows = splitTopLevel(body, ';').map(row =>
      splitTopLevel(row, ',').map(cell => convertSegmentToOmml(cell.trim()))
    );
    if (rows.length > 0 && rows.every(r => r.length === rows[0].length)) {
      return mMatrix(rows);
    }
  }

  // Handle n-ary sum/integral: ∑_{sub}^{sup} expr or ∫_{sub}^{sup} expr
  const naryMatch = /^(∑|∫|∏)\s*(?:_\{([^}]+)\}|_([^\s^]+))?\s*(?:\^\{([^}]+)\}|\^([^\s]+))?\s*(.*)$/.exec(text);
  if (naryMatch && (naryMatch[2] || naryMatch[3] || naryMatch[4] || naryMatch[5])) {
    const chr = naryMatch[1];
    const sub = convertSegmentToOmml(naryMatch[2] || naryMatch[3] || '');
    const sup = convertSegmentToOmml(naryMatch[4] || naryMatch[5] || '');
    const rest = convertSegmentToOmml(naryMatch[6] || ' ');
    return mNary(chr, sub, sup, rest);
  }

  // Handle top-level '=' comparison split so fractions on sides look clean
  const eqParts = splitTopLevel(text, '=');
  if (eqParts.length > 1) {
    return eqParts.map(p => convertSegmentToOmml(p)).join(mRun(' = '));
  }

  // Handle top-level '/' fraction when there's no bare '+' or '-' outside parens
  const slashParts = splitTopLevel(text, '/');
  if (slashParts.length === 2 && !splitTopLevel(text, '+').slice(1).length && !splitTopLevel(text, ' - ').slice(1).length) {
    return mFrac(convertSegmentToOmml(stripGroup(slashParts[0])), convertSegmentToOmml(stripGroup(slashParts[1])));
  }

  // Tokenize linear runs, roots √(...), superscripts ^, subscripts _
  let out = '';
  let i = 0;
  let buf = '';
  const flush = () => {
    if (buf) {
      out += mRun(buf);
      buf = '';
    }
  };
  const readGroup = (): string => {
    while (i < text.length && text[i] === ' ') i++;
    const ch = text[i];
    if (ch === '{' || ch === '(') {
      const close = ch === '{' ? '}' : ')';
      let depth = 0;
      const start = i + 1;
      for (; i < text.length; i++) {
        if (text[i] === ch) depth++;
        else if (text[i] === close) {
          depth--;
          if (depth === 0) {
            const inner = text.slice(start, i);
            i++;
            return inner;
          }
        }
      }
      return text.slice(start);
    }
    const start = i;
    while (i < text.length && !/[\s+\-*/=^_(){}[\],;]/.test(text[i])) i++;
    return text.slice(start, i) || '';
  };

  while (i < text.length) {
    if (text[i] === '√') {
      flush();
      i++;
      const inner = readGroup();
      out += mRad(convertSegmentToOmml(inner || 'x'));
      continue;
    }
    if ((text[i] === '^' || text[i] === '_') && i > 0) {
      const op = text[i];
      i++;
      const arg = readGroup();
      // Pull last atom from buf or previous XML element
      const baseText = buf.slice(-1) || 'x';
      if (buf.length > 1) {
        out += mRun(buf.slice(0, -1));
      }
      buf = '';
      // Peek if followed immediately by opposite script
      let secondOp = '';
      let secondArg = '';
      if (i < text.length && (text[i] === '^' || text[i] === '_') && text[i] !== op) {
        secondOp = text[i];
        i++;
        secondArg = readGroup();
      }
      if (secondOp) {
        const sub = op === '_' ? arg : secondArg;
        const sup = op === '^' ? arg : secondArg;
        out += mSubSup(mRun(baseText), convertSegmentToOmml(sub), convertSegmentToOmml(sup));
      } else if (op === '^') {
        out += mSup(mRun(baseText), convertSegmentToOmml(arg));
      } else {
        out += mSub(mRun(baseText), convertSegmentToOmml(arg));
      }
      continue;
    }
    buf += text[i];
    i++;
  }
  flush();
  return out || mRun(text);
}

/** Convert a linear mathematical expression into valid OOXML `<m:oMath>` XML. */
export function buildOmmlFromLinear(linear: string): string {
  const cleaned = linear.trim();
  const preset = FORMULA_PRESETS.find(item => item.linear === cleaned);
  if (preset) return preset.oMathXml;
  return wrapMath(convertSegmentToOmml(cleaned));
}
