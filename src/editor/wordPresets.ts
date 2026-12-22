export function wordDates(date: Date) {
  const year = String(date.getFullYear());
  const month = date.getMonth() + 1;
  const day = date.getDate();
  const weekday = '星期' + '日一二三四五六'[date.getDay()];
  const digits = '〇一二三四五六七八九';
  const chinese = (n: number) => {
    if (n < 10) return digits[n];
    return (n >= 20 ? digits[Math.floor(n / 10)] : '') + '十' + (n % 10 ? digits[n % 10] : '');
  };
  const full = year + '年' + month + '月' + day + '日';
  const written = Array.from(year, d => digits[Number(d)]).join('') + '年' + chinese(month) + '月' + chinese(day) + '日';
  const pair = [month, day].map(n => String(n).padStart(2, '0'));
  return [full, [year, ...pair].join('-'), [year, ...pair].join('/'), full + weekday,
    [year.slice(-2), ...pair].join('.'), written, written + weekday, date.toLocaleString('zh-CN')];
}

export const watermarkNames = ['保密', '严禁复制', '原件', '样本', '绝密', '紧急'];
export function watermarkPreset(text: string) {
  const layout: 'horizontal' | 'diagonal' = ['原件', '样本', '紧急'].includes(text) ? 'horizontal' : 'diagonal';
  return { text, layout, fontFamily: '宋体', fontSizePt: text.length > 2 ? 56 : 80, color: 'C0C0C0' };
}
