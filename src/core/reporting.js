/**
 * Reporting aggregation and Excel export row builder.
 * Zero external dependencies.
 */
import { clientTotal, isoToFr, isValidIsoDate, pad2, parseIsoDate, toIsoDate } from './format.js';

export function weekStartIso(isoStr) {
  const d = parseIsoDate(isoStr);
  if (!d) return '';
  d.setDate(d.getDate() - d.getDay());
  return toIsoDate(d);
}

export function buildReportData({ clients, mode = 'j', startIso, endIso }) {
  if (!isValidIsoDate(startIso) || !isValidIsoDate(endIso)) {
    return { ok: false, error: 'Veuillez saisir des dates de période valides.', rows: [], totals: null };
  }
  if (startIso > endIso) {
    return {
      ok: false,
      error: 'La date de début (« Du ») doit être antérieure ou égale à la date de fin (« Au »).',
      rows: [],
      totals: null,
    };
  }

  const buckets = new Map();
  const bucketKey = (s) => (mode === 'm' ? s.slice(0, 7) : mode === 's' ? weekStartIso(s) : s);
  const getBucket = (k) => {
    if (!buckets.has(k)) buckets.set(k, { g: 0, mt: 0, dp: 0, ap: 0, rc: 0 });
    return buckets.get(k);
  };

  clients.forEach((o) => {
    const add = (d, fn) => {
      if (d && d >= startIso && d <= endIso) {
        fn(getBucket(bucketKey(d)));
      }
    };
    add(o.gen, (r) => {
      r.g++;
      r.mt += clientTotal(o);
    });
    add(o.dep, (r) => {
      r.dp++;
    });
    add(o.app, (r) => {
      r.ap++;
      r.rc += Number(o.rec) || 0;
    });
  });

  const emptyRow = () => ({ g: 0, mt: 0, dp: 0, ap: 0, rc: 0 });
  const totals = emptyRow();
  const acc = (target, src) => {
    target.g += src.g;
    target.mt += src.mt;
    target.dp += src.dp;
    target.ap += src.ap;
    target.rc += src.rc;
  };

  const rows = [];
  if (mode === 'j') {
    let weekAcc = emptyRow();
    const d = parseIsoDate(startIso);
    const end = parseIsoDate(endIso);
    const daysFr = ['dim.', 'lun.', 'mar.', 'mer.', 'jeu.', 'ven.', 'sam.'];
    for (let n = 0; d <= end && n < 800; n++, d.setDate(d.getDate() + 1)) {
      const k = toIsoDate(d);
      const r = buckets.get(k) || emptyRow();
      rows.push({
        label: `${daysFr[d.getDay()]} ${isoToFr(k)}`,
        isSummary: false,
        ...r,
      });
      acc(weekAcc, r);
      acc(totals, r);

      const next = new Date(d);
      next.setDate(next.getDate() + 1);
      if (d.getDay() === 6 || next > end) {
        const ws = weekStartIso(k);
        const wsDate = parseIsoDate(ws);
        wsDate.setDate(wsDate.getDate() + 6);
        rows.push({
          label: `Semaine du ${isoToFr(ws)} au ${isoToFr(toIsoDate(wsDate))}`,
          isSummary: true,
          ...weekAcc,
        });
        weekAcc = emptyRow();
      }
    }
  } else {
    [...buckets.keys()].sort().forEach((k) => {
      const r = buckets.get(k);
      acc(totals, r);
      let label = k;
      if (mode === 'm') {
        label = `${pad2(Number(k.slice(5)))}/${k.slice(0, 4)}`;
      } else {
        const wsDate = parseIsoDate(k);
        wsDate.setDate(wsDate.getDate() + 6);
        label = `Semaine du ${isoToFr(k)} au ${isoToFr(toIsoDate(wsDate))}`;
      }
      rows.push({ label, isSummary: false, ...r });
    });
  }

  return { ok: true, error: '', rows, totals };
}
