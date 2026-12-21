import { test } from 'node:test';
import assert from 'node:assert/strict';
import { insight, commentDetail, NO_THEME } from '../app/qsc-insight.js';
test('comments without a known theme are never labelled P.U.D.', () => {
  assert.equal(insight(['พบแมลงสาบในครัว']), NO_THEME);
  assert.equal(insight([]), NO_THEME);
});
test('the theme most comments share wins, not the first one listed', () => {
  assert.match(insight(['ตรวจพบแป้งต๊อกไม่ติด PUD', 'มิริน หมดอายุ 1 ขวด', 'น้ำแป้งมันหมดอายุ', 'แป้งต๊อกหมดอายุ', 'เกลือหมดอายุ']), /สินค้าหมดอายุ/);
  assert.match(insight(['กระทะไข่ดาวลอกล่อน ไม่พร้อมใช้งาน', 'หม้อญี่ปุ่นไม่พร้อมใช้งาน', 'หม้อญี่ปุ่น มีคราบดำสะสม, กระทะลอกล่อน 2 ใบ']), /อุปกรณ์ชำรุดหรือไม่พร้อมใช้งาน/);
});
test('service comments that do not say "ลูกค้า" are still service', () => {
  assert.match(insight(['พนักงานไม่ทวนรายการอาหารก่อนส่งมอบ', 'ไม่ทวนรายการอาหารก่อนส่งมอบ']), /ขั้นตอนบริการ/);
  assert.match(insight(['FOH ไม่ได้แนะนำเมนูของหวาน']), /ขั้นตอนบริการ/);
});
test('"ส่วนใหญ่" needs at least half of the comments; placeholders do not count', () => {
  assert.equal(insight(['ไม่ติด PUD', 'พบแมลงสาบ', 'พนักงานเล็บยาว']), NO_THEME);
  assert.match(insight(['ไม่ติด PUD', '.', '-', '.']), /P\.U\.D\./);
});
test('detail keeps the heading, the examples and how many stores said the same', () => {
  assert.equal(commentDetail(['ไม่ติด PUD', 'ไม่ติด  PUD', 'PUD ผิด', ' ']),
    'สรุป: ส่วนใหญ่เกี่ยวกับการเขียนหรือควบคุม P.U.D. ไม่ถูกต้อง\n• ไม่ติด PUD (2 ร้าน)\n• PUD ผิด');
  assert.equal(commentDetail([]), 'ไม่พบรายละเอียดในไฟล์ Comment');
});
