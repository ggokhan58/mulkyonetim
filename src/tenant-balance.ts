import { localDate, periodRent, readRentHistory } from './rent-history';
export const rentMonths = ['Ocak', 'Şubat', 'Mart', 'Nisan', 'Mayıs', 'Haziran', 'Temmuz', 'Ağustos', 'Eylül', 'Ekim', 'Kasım', 'Aralık'];
export function tenantBalance(tenant: any, payments: any[], today = localDate()) {
  const history = readRentHistory(tenant.rent_history);
  const start = tenant.contract_start_date || history[0]?.effective_date;
  const end = tenant.ended_on && tenant.ended_on < today ? tenant.ended_on : today;
  let debt = 0, unknown = !tenant.contract_start_date, periods = 0;
  if (!start) return { debt, unknown: true, periods };
  for (let year = Number(start.slice(0, 4)); year <= Number(end.slice(0, 4)); year++) {
    for (let month = 0; month < 12; month++) {
      const day = Math.min(Math.max(Number(tenant.payment_due_day) || 1, 1), new Date(year, month + 1, 0).getDate());
      const due = `${year}-${String(month + 1).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
      if (due < start || due > end) continue;
      const rent = periodRent(history, year, month, day);
      if (rent === undefined) { unknown = true; continue; }
      const paid = payments.filter(p => p.year === year && p.month === rentMonths[month]);
      const settled = paid.reduce((sum, p) => sum + (p.status === 'Ödendi' ? Number(p.amount_paid || 0) : 0) + Number(p.deduction_amount || 0), 0);
      debt += Math.max(0, rent - settled);
      periods++;
    }
  }
  return { debt, unknown, periods };
}
