import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import test from 'node:test';
import { JSDOM } from 'jsdom';
import JSZip from 'jszip';

const source = await readFile(new URL('../qianniu-chat-excel.user.js', import.meta.url), 'utf8');
const begin = source.indexOf('  const PREFIX =');
const end = source.indexOf('  function settingsDialog()', begin);
assert.ok(begin >= 0 && end > begin);
const helpers = source.slice(begin, end);

function makeHelpers(document) {
  return new Function('document', 'JSZip', `${helpers}; return { chatArea, customers, readMessages, excelFile };`)(document, JSZip);
}

test('客户列表已加载时只插入一个导出按钮', () => {
  const dom = new JSDOM('<div class="results-list" title="buyer">buyer</div>', { url: 'https://market.m.taobao.com/' });
  let timers = 0;
  new Function('document', 'JSZip', 'setInterval', 'clearInterval', source)(
    dom.window.document, JSZip, () => { timers++; }, () => {}
  );
  assert.equal(dom.window.document.querySelectorAll('#qn-excel-trigger').length, 1);
  assert.equal(timers, 0);
});

test('从脱敏的当前页面结构读取客户、客服、图片和日期', () => {
  const dom = new JSDOM(`<div class="results-list results-list-active" title="buyer">buyer</div>
    <section><div class="_groupTime_abc">2026-11-01</div>
    <div class="_chatWrap_abc"><div class="_chatTime_abc">21:51:27</div><div class="_chatContent_abc"><span class="_chatTextLeft_abc" title="产品是正品吗">产品是正品吗</span><span class="_chatName_abc">buyer</span></div></div>
    <div class="_chatWrap_abc"><div class="_chatTime_abc">21:52:16</div><div class="_chatContent_abc _chatContentXiaoer_abc"><span class="_chatTextLeft_abc" title="支持官方验机">支持官方验机</span><span class="_chatName_abc">客服A</span></div></div>
    <div class="_chatWrap_abc"><div class="_chatTime_abc">21:55:59</div><div class="_chatContent_abc"><img src="https://example.invalid/image.png"><span class="_chatName_abc">buyer</span></div></div>
    </section>`, { url: 'https://market.m.taobao.com/' });
  dom.window.HTMLElement.prototype.getClientRects = () => [{}];
  const api = makeHelpers(dom.window.document);
  assert.equal(api.chatArea(), dom.window.document);
  assert.deepEqual(api.customers(dom.window.document, 5), ['buyer']);
  const rows = api.readMessages(dom.window.document, 'buyer');
  assert.equal(rows.length, 3);
  assert.deepEqual(rows.map(r => r.role), ['客户', '客服', '客户']);
  assert.equal(rows[0].date, '2026-11-01');
  assert.equal(rows[1].text, '支持官方验机');
  assert.match(rows[2].image, /image\.png$/);
});

test('生成可解析的 Excel 包，特殊字符与公式样式正文仍为文本', async () => {
  const dom = new JSDOM('', { url: 'https://market.m.taobao.com/' });
  const { excelFile } = makeHelpers(dom.window.document);
  const blob = await excelFile([
    { customer: 'buyer', role: '客户', sender: 'buyer', date: '2026-11-01', time: '21:51:27', text: '<型号>&=1+1', image: '', unavailable: false },
    { customer: 'buyer', role: '客服', sender: '客服A', date: '2026-11-01', time: '21:52:16', text: '=1+1', image: '', unavailable: false }
  ]);
  const zip = await JSZip.loadAsync(await blob.arrayBuffer());
  for (const part of ['[Content_Types].xml', '_rels/.rels', 'xl/workbook.xml', 'xl/_rels/workbook.xml.rels', 'xl/worksheets/sheet1.xml']) {
    assert.ok(zip.file(part), part);
  }
  const sheet = await zip.file('xl/worksheets/sheet1.xml').async('string');
  const xml = new JSDOM(sheet, { contentType: 'text/xml' }).window.document;
  assert.equal(xml.querySelectorAll('sheetData row').length, 3);
  assert.equal(xml.querySelector('c[r="F2"] t').textContent, '<型号>&=1+1');
  assert.equal(xml.querySelector('c[r="F3"] t').textContent, '=1+1');
  assert.equal(xml.querySelectorAll('f').length, 0);
});
