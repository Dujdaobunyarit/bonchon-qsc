// The "สรุป:" line and examples shown for one question's comments.
const key = v => String(v ?? '').toLowerCase().replace(/[\s_]/g, '');
// Listed by precedence: the earlier theme wins a tie.
const THEMES = [
  [/P\.?U\.?D|พียูดี/i, 'ส่วนใหญ่เกี่ยวกับการเขียนหรือควบคุม P.U.D. ไม่ถูกต้อง'],
  [/หมดอายุ/i, 'ส่วนใหญ่พบสินค้าหมดอายุหรือยืนยันวันหมดอายุไม่ได้'],
  [/ไม่สะอาด|คราบ|ฝุ่น|สกปรก|หยากไย่|เชื้อรา/i, 'ส่วนใหญ่เกี่ยวข้องกับคราบสะสมและการทำความสะอาด'],
  [/จับเวลา|นาที|เวลา/i, 'ส่วนใหญ่พบการควบคุมเวลาไม่เป็นไปตามมาตรฐาน'],
  [/ลูกค้า|Rider|ไหว้|ทวน|แนะนำ|สอบถาม|ติดตามผล|แจ้งชื่อ|Inmoment/i, 'ส่วนใหญ่เกี่ยวข้องกับขั้นตอนบริการและการสื่อสาร'],
  [/ชำรุด|เสีย|แตก|ไม่พร้อมใช้|ลอกล่อน|ลอกร่อน|บิ่น|บุบ/i, 'ส่วนใหญ่พบอุปกรณ์ชำรุดหรือไม่พร้อมใช้งาน'],
];
export const NO_THEME = 'ควรตรวจรายละเอียดรายสาขาเพิ่มเติม';
/** The theme shared by at least half of the comments, else NO_THEME. */
export function insight(comments) {
  // Some audits fill the box with "." or "-" only; those say nothing.
  const said = comments.filter(c => /[\p{L}\p{N}]/u.test(c));
  let best = NO_THEME, most = 0;
  for (const [pattern, text] of THEMES) {
    const count = said.filter(c => pattern.test(c)).length;
    if (count > most && count * 2 >= said.length) { best = text; most = count; }
  }
  return best;
}
export function commentDetail(cs) {
  const cleaned = cs.map(x => x.replace(/\s+/g, ' ').trim()).filter(Boolean), counts = new Map();
  cleaned.forEach(text => {
    const k = key(text), old = counts.get(k);
    counts.set(k, { text: old?.text || text, count: (old?.count || 0) + 1 });
  });
  const examples = [...counts.values()]
    .sort((a, b) => b.count - a.count || a.text.localeCompare(b.text))
    .slice(0, 2)
    .map(x => `• ${x.text.slice(0, 150)}${x.text.length > 150 ? '…' : ''}${x.count > 1 ? ` (${x.count} ร้าน)` : ''}`);
  return cleaned.length
    ? [`สรุป: ${insight(cleaned)}`, ...examples].join('\n')
    : 'ไม่พบรายละเอียดในไฟล์ Comment';
}
