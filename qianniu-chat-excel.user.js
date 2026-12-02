// ==UserScript==
// @name         千牛聊天记录 Excel 导出
// @namespace    https://github.com/jasonglobal008-eng/qianniu-chat-excel-exporter
// @version      1.0.0
// @description  从千牛聊天记录查询页读取当前已显示的客户会话并在本地下载 Excel
// @author       jasonglobal008-eng
// @license      MIT
// @homepageURL  https://github.com/jasonglobal008-eng/qianniu-chat-excel-exporter
// @supportURL   https://github.com/jasonglobal008-eng/qianniu-chat-excel-exporter/issues
// @updateURL    https://raw.githubusercontent.com/jasonglobal008-eng/qianniu-chat-excel-exporter/main/qianniu-chat-excel.user.js
// @downloadURL  https://raw.githubusercontent.com/jasonglobal008-eng/qianniu-chat-excel-exporter/main/qianniu-chat-excel.user.js
// @match        https://market.m.taobao.com/*
// @run-at       document-idle
// @grant        none
// @require      https://cdn.jsdelivr.net/npm/jszip@3.10.1/dist/jszip.min.js
// ==/UserScript==

(function () {
  'use strict';

  const PREFIX = {
    day: '_groupTime_', row: '_chatWrap_', clock: '_chatTime_',
    body: '_chatContent_', text: '_chatTextLeft_', sender: '_chatName_'
  };
  const HIDDEN_MESSAGE = '请在客户端查看原始聊天记录，网页版无法展示';
  const BTN_ID = 'qn-excel-trigger';

  function classStarts(element, prefix) {
    return !!element && [...element.classList].some(name => name.startsWith(prefix));
  }

  function findDescendant(parent, prefix) {
    return [...parent.querySelectorAll('[class]')].find(element => classStarts(element, prefix)) || null;
  }

  function pageAreas() {
    const pending = [document];
    const visited = new Set();
    while (pending.length) {
      const area = pending.shift();
      if (!area || visited.has(area)) continue;
      visited.add(area);
      for (const element of area.querySelectorAll('*')) {
        if (element.shadowRoot) pending.push(element.shadowRoot);
        if (element.tagName === 'IFRAME' || element.tagName === 'FRAME') {
          try { if (element.contentDocument) pending.push(element.contentDocument); } catch (_) { /* cross origin */ }
        }
      }
    }
    return [...visited];
  }

  function chatArea() {
    return pageAreas().find(area => area.querySelector('.results-list[title]')) || null;
  }

  function customers(area, limit) {
    const names = new Set();
    for (const element of area.querySelectorAll('.results-list[title]')) {
      const name = element.getAttribute('title')?.trim();
      if (name) names.add(name);
      if (names.size >= limit) break;
    }
    return [...names];
  }

  function visibleRows(area) {
    return [...area.querySelectorAll('[class*="_chatWrap_"]')]
      .filter(element => classStarts(element, PREFIX.row) && element.getClientRects().length > 0);
  }

  function snapshot(area) {
    const rows = visibleRows(area);
    const first = rows[0]?.textContent || '';
    const last = rows.at(-1)?.textContent || '';
    return `${rows.length}|${first}|${last}`;
  }

  function readMessages(area, customer) {
    const messages = [];
    for (const row of visibleRows(area)) {
      const day = [...(row.parentElement?.children || [])]
        .find(element => classStarts(element, PREFIX.day));
      const clock = findDescendant(row, PREFIX.clock);
      const body = findDescendant(row, PREFIX.body);
      const sender = findDescendant(row, PREFIX.sender);
      if (!day || !clock || !body || !sender) {
        throw new Error('聊天行缺少日期、时间、内容或发送人；页面结构可能已更新');
      }
      const content = findDescendant(body, PREFIX.text);
      const text = (content?.getAttribute('title') || content?.textContent || '').trim();
      const image = body.querySelector('img')?.src || '';
      messages.push({
        customer,
        role: sender.textContent.trim() === customer ? '客户' : '客服',
        sender: sender.textContent.trim(),
        date: day.textContent.trim(),
        time: clock.textContent.trim(),
        text, image,
        unavailable: text.includes(HIDDEN_MESSAGE) || (!text && !image)
      });
    }
    return messages;
  }

  function pause(ms) { return new Promise(resolve => setTimeout(resolve, ms)); }

  async function openConversation(area, customer, waitMs) {
    const entry = [...area.querySelectorAll('.results-list[title]')]
      .find(element => element.getAttribute('title')?.trim() === customer);
    if (!entry) throw new Error(`客户列表已变化：${customer}`);
    const before = snapshot(area);
    const wasActive = classStarts(entry, 'results-list-active');
    entry.click();
    await pause(waitMs);
    for (let attempt = 0; attempt < 25; attempt++) {
      const active = area.querySelector('.results-list-active')?.getAttribute('title')?.trim();
      const now = snapshot(area);
      if (active === customer && !now.startsWith('0|') && (wasActive || now !== before)) return;
      await pause(200);
    }
    throw new Error(`无法确认 ${customer} 的聊天内容已加载，已停止以防串客户`);
  }

  function safeXml(value) {
    return String(value ?? '').slice(0, 32767)
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '')
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&apos;');
  }

  function cell(letter, row, content) {
    return `<c r="${letter}${row}" t="inlineStr"><is><t xml:space="preserve">${safeXml(content)}</t></is></c>`;
  }

  async function excelFile(messages) {
    if (messages.length > 1048575) throw new Error('消息数超过 Excel 单表容量');
    const archive = new JSZip();
    const headers = ['客户', '角色', '发送人', '日期', '时间', '消息正文', '图片链接', '网页不可见原文'];
    const table = [headers, ...messages.map(m => [
      m.customer, m.role, m.sender, m.date, m.time, m.text, m.image, m.unavailable ? '是' : '否'
    ])];
    const letters = 'ABCDEFGH';
    const body = table.map((values, index) => {
      const row = index + 1;
      return `<row r="${row}">${values.map((value, col) => cell(letters[col], row, value)).join('')}</row>`;
    }).join('');
    const xmlHead = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
    archive.file('[Content_Types].xml', xmlHead + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>');
    archive.file('_rels/.rels', xmlHead + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
    archive.file('xl/workbook.xml', xmlHead + '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="聊天明细" sheetId="1" r:id="rId1"/></sheets></workbook>');
    archive.file('xl/_rels/workbook.xml.rels', xmlHead + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>');
    archive.file('xl/worksheets/sheet1.xml', xmlHead + `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:H${table.length}"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols><col min="1" max="1" width="25" customWidth="1"/><col min="2" max="2" width="10" customWidth="1"/><col min="3" max="3" width="28" customWidth="1"/><col min="4" max="5" width="15" customWidth="1"/><col min="6" max="6" width="80" customWidth="1"/><col min="7" max="7" width="55" customWidth="1"/><col min="8" max="8" width="20" customWidth="1"/></cols><sheetData>${body}</sheetData><autoFilter ref="A1:H${table.length}"/></worksheet>`);
    return archive.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }

  function download(blob) {
    const value = new Date();
    const stamp = `${value.getFullYear()}-${String(value.getMonth() + 1).padStart(2, '0')}-${String(value.getDate()).padStart(2, '0')}_${String(value.getHours()).padStart(2, '0')}-${String(value.getMinutes()).padStart(2, '0')}-${String(value.getSeconds()).padStart(2, '0')}`;
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `千牛聊天记录_${stamp}.xlsx`;
    document.body.appendChild(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
  }

  function settingsDialog() {
    const doc = document;
    const dialog = doc.createElement('dialog');
    dialog.style.cssText = 'border:0;border-radius:10px;padding:20px;box-shadow:0 8px 35px #0004;min-width:320px;z-index:2147483647;font:14px sans-serif;color:#222';
    dialog.innerHTML = `<h3 style="margin:0 0 16px">导出聊天记录</h3>
      <label style="display:block;margin:10px 0">最多客户数 <input name="limit" type="number" min="1" max="9999" value="200" style="float:right;width:85px"></label>
      <label style="display:block;margin:10px 0">切换等待(ms) <input name="wait" type="number" min="200" max="10000" value="600" style="float:right;width:85px"></label>
      <p style="font-size:12px;line-height:1.5;color:#555;margin-top:18px">仅导出当前查询结果中已加载客户的网页可见消息；原文无法展示时只能保留提示。</p>
      <div style="display:flex;gap:8px"><button type="button" data-start>开始导出</button><button type="button" data-close>取消</button></div>
      <progress value="0" max="1" style="display:none;width:100%;margin-top:14px"></progress>
      <p data-status style="font-size:12px;min-height:16px"></p>`;
    doc.body.appendChild(dialog);
    dialog.showModal();
    dialog.querySelector('[data-close]').onclick = () => dialog.close();
    dialog.addEventListener('close', () => dialog.remove());
    dialog.querySelector('[data-start]').onclick = async () => {
      const limit = Math.min(9999, Math.max(1, Number(dialog.querySelector('[name="limit"]').value) || 200));
      const wait = Math.min(10000, Math.max(200, Number(dialog.querySelector('[name="wait"]').value) || 600));
      const start = dialog.querySelector('[data-start]');
      const close = dialog.querySelector('[data-close]');
      const bar = dialog.querySelector('progress');
      const status = dialog.querySelector('[data-status]');
      start.disabled = close.disabled = true;
      bar.style.display = 'block';
      try {
        const area = chatArea();
        if (!area) throw new Error('未找到当前查询结果中的客户列表');
        const names = customers(area, limit);
        if (!names.length) throw new Error('客户列表为空，请先在页面查询');
        const all = [];
        const seen = new Set();
        bar.max = names.length;
        for (let i = 0; i < names.length; i++) {
          status.textContent = `读取 ${i + 1}/${names.length}：${names[i]}`;
          await openConversation(area, names[i], wait);
          const batch = readMessages(area, names[i]);
          if (!batch.length) throw new Error(`第 ${i + 1} 位客户没有可读取的消息`);
          for (const message of batch) {
            const identity = [message.customer, message.date, message.time, message.sender, message.text, message.image].join('\u0001');
            if (!seen.has(identity)) { seen.add(identity); all.push(message); }
          }
          bar.value = i + 1;
        }
        status.textContent = '正在生成 Excel 文件…';
        download(await excelFile(all));
        status.textContent = `完成：${names.length} 位客户、${all.length} 条去重后消息`;
        close.disabled = false;
        close.textContent = '关闭';
      } catch (error) {
        status.textContent = `导出失败：${error.message}`;
        console.error('千牛聊天记录导出失败', error);
        start.disabled = close.disabled = false;
      }
    };
  }

  function placeButton() {
    const area = chatArea();
    if (!area) return false;
    if (area.querySelector(`#${BTN_ID}`)) return true;
    const doc = area.ownerDocument || area;
    const button = doc.createElement('button');
    button.id = BTN_ID;
    button.textContent = '导出聊天记录';
    button.style.cssText = 'position:fixed;top:12px;right:12px;z-index:2147483646;padding:9px 14px;border:0;border-radius:6px;background:#008b39;color:white;font:14px sans-serif;cursor:pointer';
    button.onclick = settingsDialog;
    (area.body || area).appendChild(button);
    return true;
  }

  if (!placeButton()) {
    let checks = 0;
    const timer = setInterval(() => {
      if (placeButton() || ++checks >= 80) clearInterval(timer);
    }, 1000);
  }
})();
