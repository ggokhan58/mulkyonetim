// Integration check against the packaged 1.0.9 code, in an isolated local database.
const { app, BrowserWindow } = require('electron');
const fs = require('node:fs');
const path = require('node:path');
const { pathToFileURL } = require('node:url');
const assert = require('node:assert/strict');
const output = path.resolve(__dirname, '../release/rent-check-2026-11-02');
fs.mkdirSync(output, { recursive: true });
app.setPath('userData', output);
app.disableHardwareAcceleration();
const packageRoot = path.resolve(__dirname, '../release/1.0.9/win-unpacked/resources/app.asar');
const version = JSON.parse(fs.readFileSync(path.join(packageRoot, 'package.json'), 'utf8')).version;
let running = false;
app.on('browser-window-created', (_event, window) => {
  window.webContents.once('did-finish-load', async () => {
    if (running) return;
    running = true;
    const evaluate = code => window.webContents.executeJavaScript(code);
    const api = (method, data) => evaluate(`window.api[${JSON.stringify(method)}](${data === undefined ? '' : JSON.stringify(data)})`);
    const snapshot = async () => {
      const properties = await api('fetchProperties');
      return { properties, payments: await Promise.all(properties.map(p => api('fetchPayments', p.id))), finance: await api('getFinanceSummary') };
    };
    try {
      if (process.argv.includes('--verify-restart')) {
        const reportPath = path.join(output, 'report.json');
        const report = JSON.parse(fs.readFileSync(reportPath, 'utf8'));
        assert.deepEqual(await snapshot(), report.after, 'Persisted records and totals must survive a new app process');
        report.checks.push('new Electron process reopens SQLite with identical records and totals');
        fs.writeFileSync(reportPath, JSON.stringify(report, null, 2));
        console.log('PASS: new app process, persisted SQLite records and totals unchanged');
        app.exit(0);
        return;
      }
      assert.equal((await api('fetchProperties')).length, 0, 'Use a fresh test directory');
      const properties = [];
      for (const [name, tenant, rent] of [['TEST Daire A', 'TEST Ayşe', 10000], ['TEST Daire B', 'TEST Mehmet', 15000], ['TEST Daire C', 'TEST Zeynep', 8000]]) {
        properties.push(await api('saveProperty', { name, tenant, rent_amount: rent, address: 'TEST kaydı', status: 'Dolu - Eşyasız', tenant_phone: '', tenant_email: '', payment_status: '—', deduction_amount: 0, deduction_note: '', payment_due_day: 1, contract_start_date: '2025-01-01', contract_end_date: '', note: 'Yalnızca kira geçmişi testi', contract_file_path: '' }));
      }
      const months = [['Aralık', 2025, '2025-12-01'], ['Ocak', 2026, '2026-01-01'], ['Ekim', 2026, '2026-10-01']];
      for (let i = 0; i < properties.length; i++) {
        for (let m = 0; m < months.length; m++) {
          const [month, year, payment_date] = months[m];
          const deduction = i === 0 && m === 2 ? 1500 : 0;
          const amount = properties[i].rent_amount - deduction;
          await api('savePayment', { property_id: properties[i].id, month, year, payment_date, status: i === 2 && m === 2 ? 'Gecikti' : 'Ödendi', amount_paid: amount, deduction_amount: deduction, note: deduction ? 'TEST bakım kesintisi' : '', payment_method: i === 1 ? 'Havale (Tahir Çam)' : 'Nakit', tahir_payi: i === 1 ? amount : 0, bekir_payi: 0, tarik_payi: 0, halil_payi: 0, ozcam_payi: 0, ozcam_insaat_payi: 0 });
        }
      }
      const before = await snapshot();
      assert.equal(before.finance.nakit_total, 44500);
      assert.equal(before.finance.tahir_total, 45000);
      const increases = [14000, 18000, 11000];
      for (let i = 0; i < properties.length; i++) await api('updateProperty', { ...properties[i], rent_amount: increases[i], rent_effective_date: '2026-11-01' });
      const after = await snapshot();
      assert.deepEqual(after.payments, before.payments);
      assert.deepEqual(after.finance, before.finance);
      assert.deepEqual(after.properties.map(p => p.last_amount_paid), before.properties.map(p => p.last_amount_paid));
      assert.deepEqual(after.properties.map(p => p.deduction_amount), before.properties.map(p => p.deduction_amount));
      for (let i = 0; i < properties.length; i++) assert.deepEqual(JSON.parse(after.properties[i].rent_history), [{ effective_date: '2025-01-01', amount: properties[i].rent_amount }, { effective_date: '2026-11-01', amount: increases[i] }]);
      let rejected = false;
      try { await api('updateProperty', { ...after.properties[0], rent_amount: 17000, rent_effective_date: '2026-10-01' }); } catch { rejected = true; }
      assert.ok(rejected, 'Out-of-order rent change must be rejected');
      assert.deepEqual(await snapshot(), after);
      await new Promise(resolve => { window.webContents.once('did-finish-load', resolve); window.reload(); });
      await new Promise(resolve => setTimeout(resolve, 700));
      assert.deepEqual(await snapshot(), after);
      const rendered = await evaluate('document.body.innerText');
      assert.ok(rendered.includes('43.000'), 'Current contract total must reflect increases');
      assert.ok(rendered.includes('8.500 tahsil edildi'), 'Historical net receipt must stay 8,500');
      fs.writeFileSync(path.join(output, 'after-increase.png'), (await window.webContents.capturePage()).toPNG());
      fs.writeFileSync(path.join(output, 'report.json'), JSON.stringify({ version, before, after, checks: ['9 historical payments unchanged', 'cash and bank totals unchanged', 'deductions unchanged', 'rent history preserved', 'out-of-order change rejected atomically', 'renderer reload preserved data', 'current contract total 33000 -> 43000', 'historical net receipt remains 8500'], rendered }, null, 2));
      window.setTitle(`Mülk Yönetim ${version} — TEST: kira geçmişi`);
      console.log('PASS: packaged application, preload IPC, 3 tenants, 9 payments, 3 increases, historical totals, rejection and reload. ' + output);
    } catch (error) {
      fs.writeFileSync(path.join(output, 'failure.txt'), String(error.stack));
      console.error(error);
      app.exit(1);
    }
  });
});
import(pathToFileURL(path.join(packageRoot, 'dist-electron/main.js')).href).catch(error => { console.error(error); app.exit(1); });
