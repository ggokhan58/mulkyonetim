import { useEffect, useRef, useState } from 'react';

export interface ExternalReceipt {
  id: number;
  payer: string;
  account: string;
  amount: number;
  receipt_date: string;
  description: string;
}
const accounts = ['Nakit', 'Havale (Tahir Çam)', 'Havale (Bekir Çam)', 'Havale (Tarık Çam)', 'Havale (Halil Çam)', 'Havale (Özçam Yönetim Kurulu)', 'Havale (Özçam İnşaat)'];
const today = () => {
  const date = new Date();
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}-${String(date.getDate()).padStart(2, '0')}`;
};

export default function ExternalReceipts({ mode, onClose, onChange }: {
  mode: 'add' | 'history'; onClose: () => void; onChange: () => void;
}) {
  const [form, setForm] = useState({ payer: '', account: 'Nakit', amount: '', receipt_date: today(), description: '' });
  const [rows, setRows] = useState<ExternalReceipt[]>([]);
  const [loading, setLoading] = useState(mode === 'history');
  const [busy, setBusy] = useState(false);
  const lock = useRef(false);
  const [error, setError] = useState('');
  useEffect(() => {
    if (mode === 'history') window.api.getExternalReceipts().then(setRows)
      .catch(() => setError('Tahsilat geçmişi yüklenemedi. Lütfen yeniden deneyin.')).finally(() => setLoading(false));
  }, [mode]);
  const fieldClass = 'w-full border border-gray-200 rounded-lg px-3 py-2 text-sm bg-gray-50';
  return (
    <div className="fixed inset-0 z-[60] flex items-center justify-center p-4 bg-gray-900/60 backdrop-blur-sm">
      <div role="dialog" aria-modal="true" aria-labelledby="receipt-title" className={`bg-white rounded-2xl shadow-2xl w-full ${mode === 'add' ? 'max-w-lg' : 'max-w-5xl'} max-h-[85vh] flex flex-col overflow-hidden`}>
        <div className="px-6 py-5 border-b bg-emerald-50 flex justify-between items-center">
          <div><h3 id="receipt-title" className="text-lg font-bold text-gray-900">{mode === 'add' ? 'Tahsilat Ekle' : 'Tahsilat Geçmişi'}</h3>
            <p className="text-xs text-gray-500 mt-1">Kiracı ödemelerinden bağımsız, dışarıdan gelen para girişleri.</p></div>
          <button type="button" aria-label="Kapat" disabled={busy} onClick={onClose} className="px-3 py-2 text-gray-500">✕</button>
        </div>
        {error && <p role="alert" className="px-6 py-3 text-sm text-red-700 bg-red-50">{error}</p>}
        {mode === 'add' ? (
          <form className="p-6 space-y-4 overflow-y-auto" onSubmit={async event => {
            event.preventDefault();
            if (lock.current) return;
            lock.current = true; setBusy(true); setError('');
            try {
              await window.api.addExternalReceipt({ ...form, amount: Number(form.amount) });
              onChange(); onClose();
            } catch { setError('Tahsilat kaydedilemedi. Kimden alındığını, tutarı ve tarihi kontrol edip yeniden deneyin.'); }
            finally { lock.current = false; setBusy(false); }
          }}>
            <label className="block text-sm font-medium">Kimden Alındı?
              <input autoFocus required maxLength={200} value={form.payer} onChange={e => setForm({ ...form, payer: e.target.value })} className={fieldClass} placeholder="Örn: Gökhan — kasaya eklenen para" /></label>
            <label className="block text-sm font-medium">Giriş Yapılacak Kasa / Hesap
              <select value={form.account} onChange={e => setForm({ ...form, account: e.target.value })} className={fieldClass}>{accounts.map(account => <option key={account}>{account}</option>)}</select></label>
            <label className="block text-sm font-medium">Tutar (₺)
              <input required type="number" min="0.01" step="0.01" value={form.amount} onChange={e => setForm({ ...form, amount: e.target.value })} className={fieldClass} /></label>
            <label className="block text-sm font-medium">İşlem Tarihi
              <input required type="date" value={form.receipt_date} onChange={e => setForm({ ...form, receipt_date: e.target.value })} className={fieldClass} /></label>
            <label className="block text-sm font-medium">Açıklama (İsteğe Bağlı)
              <textarea rows={2} value={form.description} onChange={e => setForm({ ...form, description: e.target.value })} className={fieldClass} placeholder="Örn: Bakım giderlerini karşılamak için" /></label>
            <div className="flex justify-end gap-2 pt-3 border-t">
              <button type="button" disabled={busy} onClick={onClose} className="px-4 py-2 rounded-lg bg-gray-100 text-sm">İptal</button>
              <button disabled={busy} type="submit" className="px-4 py-2 rounded-lg bg-emerald-600 text-white text-sm font-bold disabled:opacity-50">{busy ? 'Kaydediliyor…' : 'Kaydet ve Kasaya Ekle'}</button>
            </div>
          </form>
        ) : (
          <div className="overflow-auto">
            {loading ? <p className="p-8 text-center">Yükleniyor…</p> : rows.length === 0 ? <p className="p-8 text-center text-gray-500">Henüz dış tahsilat kaydı yok.</p> : (
              <table className="w-full text-left text-sm"><thead className="bg-gray-50"><tr>{['Tarih', 'Kimden Alındı', 'Giriş Hesabı', 'Açıklama', 'Tutar', 'İşlem'].map(title => <th key={title} className="px-4 py-3">{title}</th>)}</tr></thead>
                <tbody>{rows.map(row => <tr key={row.id} className="border-t">
                  <td className="px-4 py-3 whitespace-nowrap">{new Date(row.receipt_date + 'T12:00:00').toLocaleDateString('tr-TR')}</td>
                  <td className="px-4 py-3">{row.payer}</td><td className="px-4 py-3">{row.account}</td><td className="px-4 py-3 whitespace-pre-wrap break-words">{row.description || '—'}</td>
                  <td className="px-4 py-3 text-emerald-700 font-bold whitespace-nowrap">+₺{row.amount.toLocaleString('tr-TR')}</td>
                  <td className="px-4 py-3"><button disabled={busy} className="text-red-600 disabled:opacity-50" onClick={async () => {
                    if (lock.current || !window.confirm(`${row.payer} kişisinden alınan ₺${row.amount.toLocaleString('tr-TR')} tahsilat silinsin mi? ${row.account} bakiyesi bu tutar kadar azalacaktır.`)) return;
                    lock.current = true; setBusy(true); setError('');
                    try {
                      await window.api.deleteExternalReceipt(row.id);
                      setRows(current => current.filter(item => item.id !== row.id)); onChange();
                    } catch { setError('Tahsilat silinemedi. Lütfen yeniden deneyin.'); }
                    finally { lock.current = false; setBusy(false); }
                  }}>Sil</button></td>
                </tr>)}</tbody>
              </table>
            )}
          </div>
        )}
      </div>
    </div>
  );
}
