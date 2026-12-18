import {
  gudangDb,
  gudangTahunDb,
  konfigurasiGet,
  resolveTahun,
  getUserBareaIds,
  getUserSlocs,
} from './db.ts';
import type { AppUser } from './auth.ts';

export interface NavLink {
  label: string;
  href: string;
  active: boolean;
  icon: string;
}

export interface NavSection {
  title: string;
  items: NavLink[];
}

export function buildGudangNav(user: AppUser, currentPath: string, activeGroup: string): NavSection[] {
  const isAdmin = user.role === 'admin';
  const base = isAdmin ? '/gudang/admin' : '/gudang/user';
  const p = currentPath.split('?')[0];

  if (isAdmin) {
    return [
      {
        title: 'Utama',
        items: [
          { icon: 'grid', label: 'Ringkasan', href: `${base}/`, active: activeGroup === 'dashboard' },
          { icon: 'globe', label: 'Dashboard Publik', href: '/gudang/public-dashboard.php', active: activeGroup === 'public' || p.includes('/public-dashboard') },
        ],
      },
      {
        title: 'Data & Perencanaan',
        items: [
          { icon: 'map', label: 'Master Blok', href: `${base}/master/blok/`, active: p.includes('/master/blok') },
          { icon: 'box', label: 'Master Material', href: `${base}/master/material/`, active: p.includes('/master/material') },
          { icon: 'clipboard', label: 'Rencana Kerja', href: `${base}/master/rencana_kerja/`, active: p.includes('/master/rencana_kerja') },
          { icon: 'receipt', label: 'SPK & MIGO', href: `${base}/master/spk_migo/`, active: p.includes('/master/spk') || p.includes('/master/migo') },
        ],
      },
      {
        title: 'Operasional Gudang',
        items: [
          { icon: 'layers', label: 'Stok & Persediaan', href: `${base}/stok/`, active: activeGroup === 'stok' },
          { icon: 'arrows', label: 'Pengiriman & Penerimaan', href: `${base}/transaksi/`, active: activeGroup === 'transaksi' },
        ],
      },
      {
        title: 'Analitik & Laporan',
        items: [
          { icon: 'check', label: 'Realisasi Pekerjaan', href: `${base}/laporan/realisasi/`, active: p.includes('/laporan/realisasi') },
          { icon: 'activity', label: 'Tracking Aktivitas', href: `${base}/laporan/tracking/`, active: p.includes('/laporan/tracking') },
          { icon: 'chart', label: 'Penggunaan Material', href: `${base}/laporan/penggunaan_material/`, active: p.includes('/laporan/penggunaan_material') },
          { icon: 'list', label: 'Stok Rencana', href: `${base}/laporan/stok/rencana.php`, active: p.includes('/laporan/stok/rencana') },
          { icon: 'arrows', label: 'Laporan Pergerakan', href: `${base}/laporan/transaksi/`, active: p.includes('/laporan/transaksi') },
        ],
      },
      {
        title: 'Sistem & Administrasi',
        items: [
          { icon: 'users', label: 'Kelola Pengguna', href: `${base}/control/user/`, active: p.includes('/control/user') },
          { icon: 'database', label: 'Basis Data', href: `${base}/control/database/`, active: p.includes('/control/database') },
          { icon: 'shield', label: 'Cadangan Data', href: `${base}/control/backup/`, active: p.includes('/control/backup') },
          { icon: 'archive', label: 'Arsip Tahun', href: `${base}/control/arsip/`, active: p.includes('/control/arsip') },
          { icon: 'sliders', label: 'Konfigurasi', href: `${base}/control/konfigurasi/`, active: p.includes('/control/konfigurasi') },
          { icon: 'clock', label: 'Riwayat Aktivitas', href: `${base}/aktivitas/`, active: activeGroup === 'aktivitas' },
        ],
      },
    ];
  }

  return [
    {
      title: 'Utama',
      items: [
        { icon: 'grid', label: 'Ringkasan', href: `${base}/`, active: activeGroup === 'dashboard' },
        { icon: 'globe', label: 'Dashboard Publik', href: '/gudang/public-dashboard.php', active: activeGroup === 'public' || p.includes('/public-dashboard') },
      ],
    },
    {
      title: 'Operasional Saya',
      items: [
        { icon: 'check', label: 'Input Realisasi', href: `${base}/realisasi/`, active: activeGroup === 'realisasi' },
        { icon: 'arrows', label: 'Pengiriman & Penerimaan', href: `${base}/transaksi/`, active: activeGroup === 'transaksi' },
        { icon: 'layers', label: 'Stok Saya', href: `${base}/stok/`, active: activeGroup === 'stok' },
      ],
    },
    {
      title: 'Laporan',
      items: [
        { icon: 'chart', label: 'Laporan Wilayah', href: `${base}/laporan/`, active: activeGroup === 'laporan' },
        { icon: 'clock', label: 'Aktivitas Saya', href: `${base}/aktifitas/`, active: activeGroup === 'aktivitas' },
      ],
    },
  ];
}

export function getMasterLookups() {
  const gdb = gudangDb();
  const bareas = gdb.prepare('SELECT id, kode, COALESCE(nama, kode) AS nama FROM barea WHERE COALESCE(is_active,1)=1 ORDER BY kode COLLATE NOCASE').all() as Array<{ id: number; kode: string; nama: string }>;
  const slocs = gdb.prepare('SELECT id, kode, COALESCE(nama, kode) AS nama FROM sloc WHERE COALESCE(is_active,1)=1 ORDER BY kode COLLATE NOCASE').all() as Array<{ id: number; kode: string; nama: string }>;
  const materials = gdb.prepare(`
    SELECT m.id, m.kode, m.nama, COALESCE(m.jenis, '') AS jenis, COALESCE(s.singkatan, '') AS satuan
    FROM material m
    LEFT JOIN satuan s ON s.id = m.satuan_id
    WHERE COALESCE(m.is_active,1)=1
    ORDER BY m.kode COLLATE NOCASE
  `).all() as Array<{ id: number; kode: string; nama: string; jenis: string; satuan: string }>;

  const bareaMap = new Map<number, { id: number; kode: string; nama: string }>();
  for (const b of bareas) bareaMap.set(Number(b.id), b);

  const slocMap = new Map<number, { id: number; kode: string; nama: string }>();
  for (const s of slocs) slocMap.set(Number(s.id), s);

  const materialMap = new Map<number, { id: number; kode: string; nama: string; jenis: string; satuan: string }>();
  for (const m of materials) materialMap.set(Number(m.id), m);

  return { bareas, slocs, materials, bareaMap, slocMap, materialMap };
}

export interface PlanProgressDivision {
  barea_id: number;
  barea_nama: string;
  rkt: number;
  tabur: number;
  qty_une: number;
  pct_rkt: number;
  pct_tabur: number;
  blok_total: number;
  blok_realized: number;
}

export interface PlanPresentation {
  id: number;
  nama: string;
  doc_header: string;
  material_nama: string;
  material_satuan: string;
  total_rkt: number;
  total_tabur: number;
  total_qty_une: number;
  pct_rkt: number;
  pct_tabur: number;
  blok_total: number;
  blok_realized: number;
  divisions: PlanProgressDivision[];
}

export function getDashboardAnalytics(options: {
  tahun?: number;
  from?: string;
  to?: string;
  onlySelectedPlans?: boolean;
  restrictBareaIds?: number[];
  restrictSlocIds?: number[];
}) {
  const tahun = resolveTahun(options.tahun);
  const ydb = gudangTahunDb(tahun);
  const { bareaMap, slocMap, materialMap, materials, slocs, bareas } = getMasterLookups();

  const defaultFrom = konfigurasiGet('gudang_dashboard_from', `${tahun}-01-01`) || `${tahun}-01-01`;
  const defaultTo = konfigurasiGet('gudang_dashboard_to', `${tahun}-12-31`) || `${tahun}-12-31`;
  let from = options.from && /^\d{4}-\d{2}-\d{2}$/.test(options.from) ? options.from : defaultFrom;
  let to = options.to && /^\d{4}-\d{2}-\d{2}$/.test(options.to) ? options.to : defaultTo;
  if (from > to) [from, to] = [to, from];

  const compareMode = konfigurasiGet('gudang_realisasi_compare_mode', 'both') || 'both';
  let selectedPlanIds: number[] = [];
  try {
    const parsed = JSON.parse(konfigurasiGet('gudang_dashboard_presentasi_plans', '[]') || '[]');
    if (Array.isArray(parsed)) {
      selectedPlanIds = parsed.map(Number).filter((n) => Number.isInteger(n) && n > 0);
    }
  } catch {
    selectedPlanIds = [];
  }

  const allPlans = ydb
    .prepare("SELECT id, nama, COALESCE(doc_header, '') AS doc_header, material_id, tanggal_rencana FROM rencana_kerja WHERE COALESCE(is_active,1)=1 ORDER BY id")
    .all() as Array<{ id: number; nama: string; doc_header: string; material_id: number | null; tanggal_rencana: string | null }>;

  const plansToShow =
    options.onlySelectedPlans && selectedPlanIds.length > 0
      ? allPlans.filter((p) => selectedPlanIds.includes(Number(p.id)))
      : allPlans;

  // Query rencana_kerja_blok grouped by rencana_id and barea_id
  const rkbRows = ydb
    .prepare(
      `SELECT rencana_id, barea_id, COUNT(*) AS blok_total,
              COALESCE(SUM(rkt), 0) AS total_rkt,
              COALESCE(SUM(tabur), 0) AS total_tabur
       FROM rencana_kerja_blok
       WHERE COALESCE(is_active, 1) = 1
       GROUP BY rencana_id, barea_id`
    )
    .all() as Array<{ rencana_id: number; barea_id: number | null; blok_total: number; total_rkt: number; total_tabur: number }>;

  // Query realisasi joined with rencana_kerja_blok in date range
  const realRows = ydb
    .prepare(
      `SELECT rkb.rencana_id, rkb.barea_id,
              COUNT(DISTINCT r.rkb_id) AS blok_realized,
              COALESCE(SUM(r.qty_une), 0) AS total_qty
       FROM realisasi r
       JOIN rencana_kerja_blok rkb ON rkb.id = r.rkb_id
       WHERE r.qty_une IS NOT NULL AND r.tanggal >= ? AND r.tanggal <= ?
       GROUP BY rkb.rencana_id, rkb.barea_id`
    )
    .all(from, to) as Array<{ rencana_id: number; barea_id: number | null; blok_realized: number; total_qty: number }>;

  const realLookup = new Map<string, { blok_realized: number; total_qty: number }>();
  for (const rr of realRows) {
    realLookup.set(`${rr.rencana_id}:${rr.barea_id ?? 0}`, {
      blok_realized: Number(rr.blok_realized),
      total_qty: Number(rr.total_qty),
    });
  }

  const restrictBareas = options.restrictBareaIds && options.restrictBareaIds.length > 0 ? new Set(options.restrictBareaIds) : null;

  const presentations: PlanPresentation[] = [];
  let grandRkt = 0;
  let grandTabur = 0;
  let grandQty = 0;
  let grandBlokTotal = 0;
  let grandBlokRealized = 0;

  for (const plan of plansToShow) {
    const pid = Number(plan.id);
    const mat = plan.material_id ? materialMap.get(Number(plan.material_id)) : undefined;
    const planRkb = rkbRows.filter((r) => Number(r.rencana_id) === pid);

    const divisions: PlanProgressDivision[] = [];
    let pRkt = 0;
    let pTabur = 0;
    let pQty = 0;
    let pBlokTotal = 0;
    let pBlokRealized = 0;

    for (const row of planRkb) {
      const bid = Number(row.barea_id ?? 0);
      if (restrictBareas && !restrictBareas.has(bid)) continue;
      const barea = bareaMap.get(bid);
      const rStat = realLookup.get(`${pid}:${bid}`) ?? { blok_realized: 0, total_qty: 0 };
      const rkt = Number(row.total_rkt ?? 0);
      const tabur = Number(row.total_tabur ?? 0);
      const qty = rStat.total_qty;
      const bt = Number(row.blok_total ?? 0);
      const br = rStat.blok_realized;

      pRkt += rkt;
      pTabur += tabur;
      pQty += qty;
      pBlokTotal += bt;
      pBlokRealized += br;

      divisions.push({
        barea_id: bid,
        barea_nama: barea ? `${barea.kode} — ${barea.nama}` : `BArea #${bid}`,
        rkt,
        tabur,
        qty_une: qty,
        pct_rkt: rkt > 0 ? Math.min(100, (qty / rkt) * 100) : 0,
        pct_tabur: tabur > 0 ? Math.min(100, (qty / tabur) * 100) : 0,
        blok_total: bt,
        blok_realized: br,
      });
    }

    divisions.sort((a, b) => a.barea_nama.localeCompare(b.barea_nama));

    grandRkt += pRkt;
    grandTabur += pTabur;
    grandQty += pQty;
    grandBlokTotal += pBlokTotal;
    grandBlokRealized += pBlokRealized;

    presentations.push({
      id: pid,
      nama: plan.nama,
      doc_header: plan.doc_header,
      material_nama: mat ? `${mat.kode} — ${mat.nama}` : '-',
      material_satuan: mat?.satuan || 'KG',
      total_rkt: pRkt,
      total_tabur: pTabur,
      total_qty_une: pQty,
      pct_rkt: pRkt > 0 ? (pQty / pRkt) * 100 : 0,
      pct_tabur: pTabur > 0 ? (pQty / pTabur) * 100 : 0,
      blok_total: pBlokTotal,
      blok_realized: pBlokRealized,
      divisions,
    });
  }

  // Stock by SLOC
  const ledgerBySloc = ydb
    .prepare(
      `SELECT sloc_id, COALESCE(SUM(CASE WHEN jenis='masuk' THEN jumlah ELSE -jumlah END), 0) AS saldo
       FROM material_stock_ledger
       GROUP BY sloc_id`
    )
    .all() as Array<{ sloc_id: number; saldo: number }>;
  const slocSaldoMap = new Map<number, number>();
  for (const r of ledgerBySloc) slocSaldoMap.set(Number(r.sloc_id), Number(r.saldo));

  const restrictSlocs = options.restrictSlocIds && options.restrictSlocIds.length > 0 ? new Set(options.restrictSlocIds) : null;
  const slocStocks = slocs
    .filter((s) => !restrictSlocs || restrictSlocs.has(Number(s.id)))
    .map((s) => ({
      id: Number(s.id),
      kode: s.kode,
      nama: s.nama,
      saldo: slocSaldoMap.get(Number(s.id)) ?? 0,
    }));

  // Stock by Material + SLOC
  const rawMatSloc = ydb
    .prepare(
      `SELECT material_id, sloc_id,
              COALESCE(SUM(CASE WHEN jenis='masuk' THEN jumlah ELSE -jumlah END), 0) AS saldo
       FROM material_stock_ledger
       GROUP BY material_id, sloc_id
       HAVING ABS(saldo) > 0.000001`
    )
    .all() as Array<{ material_id: number; sloc_id: number; saldo: number }>;

  const materialSlocStocks = rawMatSloc
    .filter((r) => !restrictSlocs || restrictSlocs.has(Number(r.sloc_id)))
    .map((r) => {
      const m = materialMap.get(Number(r.material_id));
      const s = slocMap.get(Number(r.sloc_id));
      return {
        material_id: Number(r.material_id),
        material_kode: m?.kode ?? `#${r.material_id}`,
        material_nama: m?.nama ?? 'Material',
        material_jenis: m?.jenis ?? '',
        satuan: m?.satuan ?? '',
        sloc_id: Number(r.sloc_id),
        sloc_kode: s?.kode ?? `#${r.sloc_id}`,
        sloc_nama: s?.nama ?? '',
        saldo: Number(r.saldo),
      };
    })
    .sort((a, b) => a.sloc_kode.localeCompare(b.sloc_kode) || a.material_kode.localeCompare(b.material_kode));

  // Recent realizations
  const recentRealisasiRaw = ydb
    .prepare(
      `SELECT r.id, r.tanggal, r.qty_une, r.spk, r.migo, r.user_name, r.keterangan,
              rkb.blok_kode, rkb.barea_id, rkb.rencana_id, rk.nama AS rencana_nama, r.material_id
       FROM realisasi r
       JOIN rencana_kerja_blok rkb ON rkb.id = r.rkb_id
       LEFT JOIN rencana_kerja rk ON rk.id = rkb.rencana_id
       WHERE r.tanggal >= ? AND r.tanggal <= ?
       ORDER BY r.tanggal DESC, r.id DESC
       LIMIT 100`
    )
    .all(from, to) as any[];

  const recentRealisasi = recentRealisasiRaw
    .filter((r) => !restrictBareas || restrictBareas.has(Number(r.barea_id)))
    .slice(0, 30)
    .map((r) => {
      const b = bareaMap.get(Number(r.barea_id));
      const m = materialMap.get(Number(r.material_id));
      return {
        ...r,
        barea_nama: b ? `${b.kode} — ${b.nama}` : '-',
        material_nama: m ? m.nama : '-',
        satuan: m?.satuan || '',
      };
    });

  // Counts
  const totalBlokMaster = Number((gudangDb().prepare('SELECT COUNT(*) AS c FROM blok WHERE COALESCE(is_active,1)=1').get() as any)?.c ?? 0);
  const totalMaterialMaster = materials.length;
  const totalRealisasiCount = Number((ydb.prepare('SELECT COUNT(*) AS c FROM realisasi').get() as any)?.c ?? 0);
  const pendingTransfers = Number(
    (ydb.prepare("SELECT COUNT(*) AS c FROM material_stock_transfer_request WHERE status='pending'").get() as any)?.c ?? 0
  );

  return {
    tahun,
    from,
    to,
    compareMode,
    allPlans,
    selectedPlanIds,
    presentations,
    totals: {
      rkt: grandRkt,
      tabur: grandTabur,
      qty_une: grandQty,
      pct_rkt: grandRkt > 0 ? (grandQty / grandRkt) * 100 : 0,
      pct_tabur: grandTabur > 0 ? (grandQty / grandTabur) * 100 : 0,
      blok_total: grandBlokTotal,
      blok_realized: grandBlokRealized,
      totalBlokMaster,
      totalMaterialMaster,
      totalRealisasiCount,
      pendingTransfers,
    },
    slocStocks,
    materialSlocStocks,
    recentRealisasi,
    bareas,
    slocs,
    materials,
  };
}

export function getUserDashboardSummary(user: AppUser, tahun: number) {
  const ydb = gudangTahunDb(tahun);
  const bareaIds = getUserBareaIds(user.id);
  const slocs = getUserSlocs(user.id);
  const slocIds = slocs.map((s) => Number(s.id));

  let stokItems = 0;
  if (slocIds.length > 0) {
    const ph = slocIds.map(() => '?').join(',');
    const row = ydb
      .prepare(
        `SELECT COUNT(*) AS c FROM (
          SELECT material_id, sloc_id, SUM(CASE WHEN jenis='masuk' THEN jumlah ELSE -jumlah END) AS saldo
          FROM material_stock_ledger WHERE sloc_id IN (${ph})
          GROUP BY material_id, sloc_id HAVING saldo > 0
        )`
      )
      .get(...slocIds) as any;
    stokItems = Number(row?.c ?? 0);
  }

  const transferPending = Number(
    (ydb.prepare("SELECT COUNT(*) AS c FROM material_stock_transfer_request WHERE status='pending' AND receiver_user_id=?").get(user.id) as any)?.c ?? 0
  );

  let realisasiCount = 0;
  if (bareaIds.length > 0) {
    const ph = bareaIds.map(() => '?').join(',');
    const row = ydb
      .prepare(
        `SELECT COUNT(DISTINCT r.id) AS c
         FROM realisasi r JOIN rencana_kerja_blok rkb ON rkb.id = r.rkb_id
         WHERE r.qty_une IS NOT NULL AND rkb.barea_id IN (${ph})`
      )
      .get(...bareaIds) as any;
    realisasiCount = Number(row?.c ?? 0);
  }

  const aktivitasCount = Number((ydb.prepare('SELECT COUNT(*) AS c FROM aktivitas WHERE user_id=?').get(user.id) as any)?.c ?? 0);

  return {
    bareaIds,
    slocs,
    slocIds,
    summary: {
      stok: stokItems,
      transfer_pending: transferPending,
      realisasi: realisasiCount,
      aktivitas: aktivitasCount,
    },
  };
}
