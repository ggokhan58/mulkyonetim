const { app, BrowserWindow, dialog } = require('electron');
const fs = require('node:fs');
const path = require('node:path');
const assert = require('node:assert/strict');
const { pathToFileURL } = require('node:url');
const output = fs.mkdtempSync(path.resolve(__dirname, '../release/receipt-check-'));
app.setPath('userData', output);
app.disableHardwareAcceleration();
BrowserWindow.prototype.show = function () {};
BrowserWindow.prototype.focus = function () {};
dialog.showSaveDialog = async () => ({ canceled: false, filePath: path.join(output, 'transactions.xlsx') });
const timeout = setTimeout(() => { console.error('Timeout'); app.exit(1); }, 30000);
app.on('browser-window-created', (_, window) => {
  window.webContents.once('did-finish-load', async () => {
    const run = code => window.webContents.executeJavaScript(code);
    const wait = () => new Promise(resolve => setTimeout(resolve, 150));
    const click = text => run(`[...document.querySelectorAll('button')].find(b => b.textContent.includes(${JSON.stringify(text)})).click()`);
    try {
      for (let i = 0; i < 50; i++) { if (await run(`!!document.querySelector('nav button')`)) break; await wait(); }
      await run(`window.alert = message => { throw new Error(message); }; window.confirm = () => true; undefined;`);
      await run(`[...document.querySelectorAll('nav button')].find(b => /Finans/.test(b.textContent)).click()`);
      await wait();
      await click('Tahsilat Ekle'); await wait();
      await run(`(() => {
        const form = document.querySelector('[role="dialog"] form');
        const fill = (selector, value) => {
          const input = form.querySelector(selector);
          Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, value);
          input.dispatchEvent(new Event('input', { bubbles: true }));
        };
        fill('input:not([type])', 'Test Dış Kaynak');
        fill('input[type="number"]', '1250.50');
      })()`);
      await wait(); await click('Kaydet ve Kasaya Ekle'); await wait();
      assert.equal(await run(`document.querySelector('[role="dialog"]') === null`), true);
      assert.equal(await run(`window.api.getFinanceSummary().then(s => s.nakit_total)`), 1250.5);
      assert.equal(await run(`window.api.fetchProperties().then(p => p.length)`), 0);
      await click('Tahsilat Geçmişi'); await wait();
      assert.ok(await run(`document.querySelector('[role="dialog"]').textContent.includes('Test Dış Kaynak')`));
      const exported = await run(`window.api.exportTransactionsExcel()`);
      assert.equal(exported.success, true);
      assert.ok(fs.statSync(exported.path).size > 0);
      await click('Sil'); await wait();
      assert.equal(await run(`window.api.getFinanceSummary().then(s => s.nakit_total)`), 0);
      assert.ok(await run(`document.querySelector('[role="dialog"]').textContent.includes('Henüz dış tahsilat kaydı yok')`));
      console.log('PASS: real Electron UI receipt form, save, history, balance, deletion and Excel export');
      console.log('Test artifacts: ' + output);
      clearTimeout(timeout); app.exit(0);
    } catch (error) { console.error(error); app.exit(1); }
  });
});
const entry = process.argv.includes('--packaged')
  ? path.resolve(__dirname, '../release', require('../package.json').version, 'win-unpacked/resources/app.asar/dist-electron/main.js')
  : path.resolve(__dirname, '../dist-electron/main.js');
import(pathToFileURL(entry).href);

