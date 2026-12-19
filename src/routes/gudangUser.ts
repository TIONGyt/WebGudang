import express from 'express';
import crypto from 'node:crypto';
import {
  availableYears,
  fmtDate,
  fmtDateOnly,
  fmtNum,
  fmtQty,
  gudangDb,
  gudangTahunDb,
  logAktivitas,
  resolveTahun,
  usersDb,
} from '../db.ts';
import { popFlash, requireGudangAccess, setFlash, type AppUser } from '../auth.ts';
import { buildGudangNav, getDashboardAnalytics, getMasterLookups, getUserDashboardSummary } from '../gudangData.ts';
import { parseMultiMaterialItems } from '../excelHelper.ts';
import { buildPagination, buildQueryBaseUrl, paginateArray } from '../pagination.ts';

export const gudangUserRouter = express.Router();
gudangUserRouter.use(requireGudangAccess);

function getCommon(req: express.Request, res: express.Response, activeGroup: string) {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.query.tahun || req.body?.tahun || req.session.tahun);
  req.session.tahun = tahun;
  const userInfo = getUserDashboardSummary(user, tahun);
  return {
    user,
    tahun,
    years: availableYears(),
    userInfo,
    nav: buildGudangNav(user, req.originalUrl, activeGroup),
    flashSuccess: popFlash(req, 'success'),
    flashError: popFlash(req, 'error'),
    fmtNum,
    fmtQty,
    fmtDate,
    fmtDateOnly,
    today: new Date().toISOString().slice(0, 10),
  };
}

gudangUserRouter.get(['/', '/index.php'], (req, res) => {
  const user = res.locals.user as AppUser;
  if (user.role === 'admin') {
    return res.redirect('/gudang/admin/');
  }
  const common = getCommon(req, res, 'dashboard');
  const data = getDashboardAnalytics({
    tahun: common.tahun,
    onlySelectedPlans: true,
    restrictBareaIds: common.userInfo.bareaIds,
    restrictSlocIds: common.userInfo.slocIds,
  });
  res.render('gudang/user/dashboard', { ...common, section: 'dashboard', pageTitle: 'Ringkasan Gudang', data });
});

gudangUserRouter.get(['/realisasi', '/realisasi/', '/realisasi/index.php'], (req, res) => {
  const common = getCommon(req, res, 'realisasi');
  const ydb = gudangTahunDb(common.tahun);
  const { materialMap } = getMasterLookups();

  let availableRkb: any[] = [];
  let rows: any[] = [];
  const baseUrl = buildQueryBaseUrl('/gudang/user/realisasi/', { tahun: common.tahun });
  let pagination = buildPagination(0, req.query.page, baseUrl);

  if (common.userInfo.bareaIds.length > 0) {
    const ph = common.userInfo.bareaIds.map(() => '?').join(',');
    availableRkb = ydb
      .prepare(
        `SELECT rkb.id, rkb.blok_kode, rkb.rkt, rkb.tabur, rk.nama AS rencana_nama
         FROM rencana_kerja_blok rkb
         JOIN rencana_kerja rk ON rk.id = rkb.rencana_id AND COALESCE(rk.is_active,1)=1
         WHERE COALESCE(rkb.is_active,1)=1 AND rkb.barea_id IN (${ph})
         ORDER BY rk.id, rkb.blok_kode
         LIMIT 500`
      )
      .all(...common.userInfo.bareaIds);

    const totalCount = Number(
      (
        ydb
          .prepare(
            `SELECT COUNT(*) AS c
             FROM realisasi r
             JOIN rencana_kerja_blok rkb ON rkb.id = r.rkb_id
             WHERE rkb.barea_id IN (${ph})`
          )
          .get(...common.userInfo.bareaIds) as any
      )?.c ?? 0
    );
    pagination = buildPagination(totalCount, req.query.page, baseUrl);

    const rawRows = ydb
      .prepare(
        `SELECT r.*, rkb.blok_kode, rk.nama AS rencana_nama
         FROM realisasi r
         JOIN rencana_kerja_blok rkb ON rkb.id = r.rkb_id
         LEFT JOIN rencana_kerja rk ON rk.id = rkb.rencana_id
         WHERE rkb.barea_id IN (${ph})
         ORDER BY r.tanggal DESC, r.id DESC
         LIMIT ? OFFSET ?`
      )
      .all(...common.userInfo.bareaIds, pagination.pageSize, pagination.offset) as any[];

    rows = rawRows.map((r) => ({
      ...r,
      material_nama: materialMap.get(Number(r.material_id))?.nama ?? '-',
    }));
  }

  res.render('gudang/user/dashboard', {
    ...common,
    section: 'realisasi',
    pageTitle: 'Input Realisasi Pekerjaan',
    availableRkb,
    rows,
    pagination,
  });
});

gudangUserRouter.post('/realisasi/create', (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const userInfo = getUserDashboardSummary(user, tahun);
  const rkbId = Number(req.body.rkb_id);
  const tanggal = String(req.body.tanggal || new Date().toISOString().slice(0, 10));
  const qtyUne = Number(req.body.qty_une);
  const spk = String(req.body.spk || '').trim();
  const migo = String(req.body.migo || '').trim();
  const keterangan = String(req.body.keterangan || '').trim();

  const ydb = gudangTahunDb(tahun);
  const rkb = ydb.prepare('SELECT id, rencana_id, material_id, blok_kode, barea_id FROM rencana_kerja_blok WHERE id = ?').get(rkbId) as any;
  if (!rkb || !(qtyUne > 0) || !userInfo.bareaIds.includes(Number(rkb.barea_id))) {
    setFlash(req, 'error', 'Data realisasi tidak valid atau blok di luar wilayah Anda.');
    return res.redirect(`/gudang/user/realisasi/?tahun=${tahun}`);
  }

  ydb
    .prepare(
      `INSERT INTO realisasi (rkb_id, tanggal, material_id, qty_une, spk, migo, keterangan, user_id, user_name, rencana_id)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
    )
    .run(rkb.id, tanggal, rkb.material_id, qtyUne, spk, migo, keterangan, user.id, user.username, rkb.rencana_id);

  logAktivitas(tahun, user, 'create', 'realisasi', rkb.blok_kode, `Input realisasi ${qtyUne}`, req.ip || null);
  setFlash(req, 'success', `Realisasi untuk blok ${rkb.blok_kode} berhasil disimpan.`);
  res.redirect(`/gudang/user/realisasi/?tahun=${tahun}`);
});

gudangUserRouter.post('/realisasi/delete', (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const id = Number(req.body.id || 0);
  if (id > 0) {
    const info = gudangTahunDb(tahun).prepare('DELETE FROM realisasi WHERE id = ? AND user_id = ?').run(id, user.id);
    if (Number(info.changes) > 0) {
      logAktivitas(tahun, user, 'delete', 'realisasi', String(id), 'Hapus realisasi sendiri', req.ip || null);
      setFlash(req, 'success', 'Catatan realisasi berhasil dihapus.');
    } else {
      setFlash(req, 'error', 'Anda hanya dapat menghapus realisasi yang Anda input sendiri.');
    }
  }
  res.redirect(`/gudang/user/realisasi/?tahun=${tahun}`);
});

gudangUserRouter.get(['/stok', '/stok/', '/stok/index.php'], (req, res) => {
  const common = getCommon(req, res, 'stok');
  const data = getDashboardAnalytics({
    tahun: common.tahun,
    restrictSlocIds: common.userInfo.slocIds,
  });
  const baseUrl = buildQueryBaseUrl('/gudang/user/stok/', { tahun: common.tahun });
  const { rows, pagination } = paginateArray(data.materialSlocStocks, req.query.page, baseUrl);
  res.render('gudang/user/dashboard', {
    ...common,
    section: 'stok',
    pageTitle: 'Stok Saya',
    rows,
    pagination,
  });
});

gudangUserRouter.get(['/transaksi', '/transaksi/', '/transaksi/index.php'], (req, res) => {
  const common = getCommon(req, res, 'transaksi');
  const ydb = gudangTahunDb(common.tahun);
  const gdb = gudangDb();
  const { slocs, slocMap, materialMap, materials } = getMasterLookups();
  const allUsers = usersDb()
    .prepare('SELECT id, username, role FROM users WHERE is_active = 1 ORDER BY username COLLATE NOCASE')
    .all() as Array<{ id: number; username: string; role: string }>;

  // Build default SLOC map for every user so picking Akun Penerima auto-selects their default SLOC
  const userBareaRows = gdb.prepare('SELECT user_id, barea_id FROM gudang_user_barea').all() as Array<{ user_id: number; barea_id: number }>;
  const bareaSlocRows = gdb.prepare('SELECT barea_id, sloc_id FROM barea_sloc WHERE COALESCE(is_active,1)=1').all() as Array<{ barea_id: number; sloc_id: number }>;
  const bareaToSlocs = new Map<number, number[]>();
  for (const bs of bareaSlocRows) {
    const arr = bareaToSlocs.get(Number(bs.barea_id)) || [];
    arr.push(Number(bs.sloc_id));
    bareaToSlocs.set(Number(bs.barea_id), arr);
  }
  const rm20Sloc = slocs.find((s) => s.kode.toUpperCase() === 'RM20');
  const userDefaultSlocMap: Record<string, number> = {};
  for (const u of allUsers) {
    if (u.role === 'admin' && rm20Sloc) {
      userDefaultSlocMap[String(u.id)] = Number(rm20Sloc.id);
      continue;
    }
    for (const ub of userBareaRows) {
      if (Number(ub.user_id) === Number(u.id)) {
        const sids = bareaToSlocs.get(Number(ub.barea_id)) || [];
        if (sids.length > 0) {
          userDefaultSlocMap[String(u.id)] = sids[0];
          break;
        }
      }
    }
  }

  // Unified transaction history for this user (Transfers + Documents + Standalone SLOC Ledger)
  const knownCodes = new Set<string>();
  const unifiedHistory: any[] = [];

  const rawTransfers = ydb
    .prepare('SELECT * FROM material_stock_transfer_request WHERE sender_user_id = ? OR receiver_user_id = ? ORDER BY id DESC')
    .all(common.user.id, common.user.id) as any[];
  const itemsStmt = ydb.prepare('SELECT material_id, jumlah FROM material_stock_transfer_request_item WHERE request_id = ?');
  for (const t of rawTransfers) {
    if (t.request_code) knownCodes.add(String(t.request_code));
    const items = itemsStmt.all(t.id) as Array<{ material_id: number; jumlah: number }>;
    const summary = items
      .map((it) => {
        const m = materialMap.get(Number(it.material_id));
        return `${m?.nama ?? '#' + it.material_id} (${fmtQty(it.jumlah)} ${m?.satuan || ''})`.trim();
      })
      .join(', ');
    unifiedHistory.push({
      kind: 'transfer',
      id: Number(t.id),
      code: t.request_code,
      type_label: 'Transfer SLOC',
      tanggal: t.transaction_date || String(t.created_at || '').slice(0, 10),
      sort_ts: String(t.created_at || t.transaction_date || ''),
      is_pending: t.status === 'pending' ? 1 : 0,
      sender_user_id: Number(t.sender_user_id),
      receiver_user_id: Number(t.receiver_user_id),
      sender_label: t.sender_user_name || '-',
      sender_sub: slocMap.get(Number(t.sender_sloc_id))?.kode ?? `#${t.sender_sloc_id}`,
      receiver_label: t.receiver_user_name || '-',
      receiver_sub: slocMap.get(Number(t.receiver_sloc_id))?.kode ?? `#${t.receiver_sloc_id}`,
      items_summary: summary || '-',
      status: t.status,
      status_label: t.status === 'accepted' ? 'Diterima' : t.status === 'rejected' ? 'Ditolak' : 'Menunggu',
      status_class: t.status === 'accepted' ? 'status-ok' : t.status === 'rejected' ? 'status-err' : 'status-warn',
      response_message: t.response_message || '',
      keterangan: t.keterangan || '',
    });
  }

  const rawDocs = ydb
    .prepare('SELECT * FROM material_stock_document WHERE sender_user_id = ? OR receiver_user_id = ? ORDER BY id DESC')
    .all(common.user.id, common.user.id) as any[];
  const docItemsStmt = ydb.prepare('SELECT material_id, jumlah FROM material_stock_document_item WHERE document_id = ?');
  for (const d of rawDocs) {
    if (d.document_code) knownCodes.add(String(d.document_code));
    const items = docItemsStmt.all(d.id) as Array<{ material_id: number; jumlah: number }>;
    const summary = items
      .map((it) => {
        const m = materialMap.get(Number(it.material_id));
        return `${m?.nama ?? '#' + it.material_id} (${fmtQty(it.jumlah)} ${m?.satuan || ''})`.trim();
      })
      .join(', ');
    unifiedHistory.push({
      kind: 'document',
      id: Number(d.id),
      code: d.document_code,
      type_label: 'Pengiriman / Penerimaan',
      tanggal: d.transaction_date || String(d.created_at || '').slice(0, 10),
      sort_ts: String(d.created_at || d.transaction_date || ''),
      is_pending: 0,
      sender_label: d.sender_name || '-',
      sender_sub: d.sender_sloc_id ? (slocMap.get(Number(d.sender_sloc_id))?.kode ?? '') : d.sender_type,
      receiver_label: d.receiver_name || '-',
      receiver_sub: d.receiver_sloc_id ? (slocMap.get(Number(d.receiver_sloc_id))?.kode ?? '') : d.receiver_type,
      items_summary: summary || '-',
      status_label: 'Selesai',
      status_class: 'status-ok',
      keterangan: d.keterangan || '',
    });
  }

  const slocMaterialStock: Record<string, Record<string, number>> = {};
  if (common.userInfo.slocIds.length > 0) {
    const ph = common.userInfo.slocIds.map(() => '?').join(',');
    const rawLedger = ydb
      .prepare(`SELECT * FROM material_stock_ledger WHERE sloc_id IN (${ph}) ORDER BY id DESC`)
      .all(...common.userInfo.slocIds) as any[];
    for (const l of rawLedger) {
      const tc = l.transfer_code ? String(l.transfer_code) : '';
      if (tc && knownCodes.has(tc)) continue;
      const mat = materialMap.get(Number(l.material_id));
      const slocKode = slocMap.get(Number(l.sloc_id))?.kode ?? `#${l.sloc_id}`;
      const actor = l.actor_user_name || l.user_name || '-';
      const isMasuk = l.jenis === 'masuk';
      unifiedHistory.push({
        kind: 'ledger',
        id: Number(l.id),
        code: tc || `MUT-${l.id}`,
        type_label: isMasuk ? 'Stok Masuk' : 'Stok Keluar',
        tanggal: String(l.created_at || ''),
        sort_ts: String(l.created_at || ''),
        is_pending: 0,
        sender_label: isMasuk ? '-' : actor,
        sender_sub: isMasuk ? '' : slocKode,
        receiver_label: isMasuk ? actor : '-',
        receiver_sub: isMasuk ? slocKode : '',
        items_summary: `${mat?.nama ?? '#' + l.material_id} (${fmtQty(l.jumlah)} ${mat?.satuan || ''})`.trim(),
        status_label: isMasuk ? 'Masuk' : 'Keluar',
        status_class: isMasuk ? 'status-ok' : 'status-err',
        keterangan: l.keterangan || '',
      });
    }

    const stockRows = ydb
      .prepare(
        `SELECT sloc_id, material_id,
                COALESCE(SUM(CASE WHEN jenis='masuk' THEN jumlah ELSE -jumlah END), 0) AS saldo
         FROM material_stock_ledger
         WHERE sloc_id IN (${ph})
         GROUP BY sloc_id, material_id
         HAVING saldo > 0.000001`
      )
      .all(...common.userInfo.slocIds) as Array<{ sloc_id: number; material_id: number; saldo: number }>;
    for (const r of stockRows) {
      const sk = String(r.sloc_id);
      if (!slocMaterialStock[sk]) slocMaterialStock[sk] = {};
      slocMaterialStock[sk][String(r.material_id)] = Number(r.saldo);
    }
  }

  unifiedHistory.sort((a, b) => {
    if (b.is_pending !== a.is_pending) return b.is_pending - a.is_pending;
    return String(b.sort_ts).localeCompare(String(a.sort_ts)) || b.id - a.id;
  });

  const baseUrl = buildQueryBaseUrl('/gudang/user/transaksi/', { tahun: common.tahun });
  const { rows: historyRows, pagination } = paginateArray(unifiedHistory, req.query.page, baseUrl);

  res.render('gudang/user/dashboard', {
    ...common,
    section: 'transaksi',
    pageTitle: 'Pengiriman & Penerimaan Material',
    historyRows,
    pagination,
    materials,
    allSlocs: slocs,
    allUsers,
    slocMaterialStock,
    userDefaultSlocMap,
  });
});

gudangUserRouter.post('/transaksi/stock-move', (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const userInfo = getUserDashboardSummary(user, tahun);
  const slocId = Number(req.body.sloc_id || 0);
  const materialId = Number(req.body.material_id || 0);
  const jenis = req.body.jenis === 'keluar' ? 'keluar' : 'masuk';
  const jumlah = Number(req.body.jumlah || 0);
  const keterangan = String(req.body.keterangan || '').trim() || (jenis === 'masuk' ? 'Barang masuk' : 'Barang keluar');

  if (!userInfo.slocIds.includes(slocId)) {
    setFlash(req, 'error', 'SLOC tidak termasuk wilayah kerja Anda.');
    return res.redirect(`/gudang/user/transaksi/?tahun=${tahun}`);
  }
  if (!(materialId > 0) || !(jumlah > 0)) {
    setFlash(req, 'error', 'Material dan jumlah harus diisi dengan benar.');
    return res.redirect(`/gudang/user/transaksi/?tahun=${tahun}`);
  }

  const ydb = gudangTahunDb(tahun);
  if (jenis === 'keluar') {
    const balRow = ydb
      .prepare("SELECT COALESCE(SUM(CASE WHEN jenis='masuk' THEN jumlah ELSE -jumlah END), 0) AS saldo FROM material_stock_ledger WHERE sloc_id = ? AND material_id = ?")
      .get(slocId, materialId) as any;
    const saldo = Number(balRow?.saldo ?? 0);
    if (jumlah > saldo + 0.000001) {
      setFlash(req, 'error', `Saldo tidak mencukupi untuk barang keluar (saldo saat ini: ${fmtQty(saldo)}).`);
      return res.redirect(`/gudang/user/transaksi/?tahun=${tahun}`);
    }
  }

  ydb
    .prepare(
      `INSERT INTO material_stock_ledger (material_id, sloc_id, jenis, jumlah, user_id, user_name, actor_user_id, actor_user_name, keterangan)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)`
    )
    .run(materialId, slocId, jenis, jumlah, user.id, user.username, user.id, user.username, keterangan);

  logAktivitas(tahun, user, jenis, 'stok_user', `M${materialId}/S${slocId}`, `${jenis} ${jumlah} — ${keterangan}`, req.ip || null);
  setFlash(req, 'success', `Barang ${jenis} (${fmtQty(jumlah)}) berhasil dicatat.`);
  res.redirect(`/gudang/user/transaksi/?tahun=${tahun}`);
});

// User kirim permintaan transfer multi-item ke akun / SLOC lain
gudangUserRouter.post('/transaksi/transfer', (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const userInfo = getUserDashboardSummary(user, tahun);
  const senderSlocId = Number(req.body.sender_sloc_id || 0);
  const receiverUserId = Number(req.body.receiver_user_id || 0);
  const receiverSlocId = Number(req.body.receiver_sloc_id || 0);
  const transactionDate = String(req.body.transaction_date || new Date().toISOString().slice(0, 10));
  const keterangan = String(req.body.keterangan || '').trim() || null;
  const items = parseMultiMaterialItems(req.body);

  if (!userInfo.slocIds.includes(senderSlocId)) {
    setFlash(req, 'error', 'SLOC pengirim harus termasuk wilayah kerja Anda.');
    return res.redirect(`/gudang/user/transaksi/?tahun=${tahun}`);
  }
  const receiver = usersDb().prepare('SELECT id, username FROM users WHERE id = ?').get(receiverUserId) as any;
  if (!receiver || !(receiverSlocId > 0) || items.length === 0) {
    setFlash(req, 'error', 'Lengkapi penerima, SLOC tujuan, dan minimal 1 item material.');
    return res.redirect(`/gudang/user/transaksi/?tahun=${tahun}`);
  }

  const ydb = gudangTahunDb(tahun);
  const { materialMap, slocMap } = getMasterLookups();
  const balStmt = ydb.prepare(
    "SELECT COALESCE(SUM(CASE WHEN jenis='masuk' THEN jumlah ELSE -jumlah END), 0) AS saldo FROM material_stock_ledger WHERE sloc_id = ? AND material_id = ?"
  );
  for (const it of items) {
    const saldo = Number((balStmt.get(senderSlocId, it.material_id) as any)?.saldo ?? 0);
    if (it.jumlah > saldo + 0.000001) {
      const m = materialMap.get(it.material_id);
      const s = slocMap.get(senderSlocId);
      setFlash(req, 'error', `Stok ${m?.nama || '#' + it.material_id} di SLOC ${s?.kode || senderSlocId} tidak mencukupi (tersedia ${fmtQty(saldo)}).`);
      return res.redirect(`/gudang/user/transaksi/?tahun=${tahun}`);
    }
  }

  const code = `REQ-${tahun}-${crypto.randomBytes(5).toString('hex').toUpperCase()}`;
  const info = ydb
    .prepare(
      `INSERT INTO material_stock_transfer_request
        (request_code, transaction_date, sender_user_id, sender_user_name, sender_sloc_id, receiver_user_id, receiver_user_name, receiver_sloc_id, keterangan, status)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'pending')`
    )
    .run(code, transactionDate, user.id, user.username, senderSlocId, receiver.id, receiver.username, receiverSlocId, keterangan);

  const insItem = ydb.prepare('INSERT INTO material_stock_transfer_request_item (request_id, material_id, jumlah) VALUES (?, ?, ?)');
  for (const it of items) {
    insItem.run(info.lastInsertRowid, it.material_id, it.jumlah);
  }

  logAktivitas(tahun, user, 'create', 'transfer_request', code, `Kirim transfer ${items.length} item ke ${receiver.username}`, req.ip || null);
  setFlash(req, 'success', `Permintaan pengiriman ${code} (${items.length} item) berhasil dikirim ke ${receiver.username}.`);
  res.redirect(`/gudang/user/transaksi/?tahun=${tahun}`);
});

gudangUserRouter.post('/transaksi/cancel', (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const id = Number(req.body.id || 0);
  const ydb = gudangTahunDb(tahun);
  const row = ydb
    .prepare("SELECT request_code FROM material_stock_transfer_request WHERE id = ? AND sender_user_id = ? AND status = 'pending'")
    .get(id, user.id) as any;
  if (row) {
    ydb.prepare('DELETE FROM material_stock_transfer_request_item WHERE request_id = ?').run(id);
    ydb.prepare('DELETE FROM material_stock_transfer_request WHERE id = ?').run(id);
    setFlash(req, 'success', `Permintaan pengiriman ${row.request_code} dibatalkan.`);
  }
  res.redirect(`/gudang/user/transaksi/?tahun=${tahun}`);
});

gudangUserRouter.post('/transaksi/respond', (req, res) => {
  const user = res.locals.user as AppUser;
  const tahun = resolveTahun(req.body.tahun || req.session.tahun);
  const id = Number(req.body.id);
  const action = req.body.action === 'accept' ? 'accept' : 'reject';
  const customMsg = String(req.body.response_message || '').trim();
  const ydb = gudangTahunDb(tahun);

  const reqRow = ydb
    .prepare('SELECT * FROM material_stock_transfer_request WHERE id = ? AND receiver_user_id = ?')
    .get(id, user.id) as any;

  if (!reqRow || reqRow.status !== 'pending') {
    setFlash(req, 'error', 'Permintaan transfer tidak ditemukan atau sudah diproses.');
    return res.redirect(`/gudang/user/transaksi/?tahun=${tahun}`);
  }

  if (action === 'accept') {
    const items = ydb.prepare('SELECT material_id, jumlah FROM material_stock_transfer_request_item WHERE request_id = ?').all(id) as Array<{
      material_id: number;
      jumlah: number;
    }>;
    const ins = ydb.prepare(
      `INSERT INTO material_stock_ledger (material_id, sloc_id, jenis, jumlah, user_id, user_name, actor_user_id, actor_user_name, keterangan, transfer_code)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
    );
    const insTr = ydb.prepare(
      `INSERT OR IGNORE INTO material_stock_transfer
        (transfer_code, material_id, jumlah, source_user_id, source_user_name, source_sloc_id, destination_user_id, destination_user_name, destination_sloc_id, keterangan, actor_user_id, actor_user_name)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
    );
    for (let idx = 0; idx < items.length; idx++) {
      const it = items[idx];
      ins.run(it.material_id, reqRow.sender_sloc_id, 'keluar', it.jumlah, reqRow.sender_user_id, reqRow.sender_user_name, user.id, user.username, `Transfer ${reqRow.request_code}`, reqRow.request_code);
      ins.run(it.material_id, reqRow.receiver_sloc_id, 'masuk', it.jumlah, reqRow.receiver_user_id, reqRow.receiver_user_name, user.id, user.username, `Transfer ${reqRow.request_code}`, reqRow.request_code);
      insTr.run(
        items.length > 1 ? `${reqRow.request_code}-${idx + 1}` : reqRow.request_code,
        it.material_id,
        it.jumlah,
        reqRow.sender_user_id,
        reqRow.sender_user_name,
        reqRow.sender_sloc_id,
        reqRow.receiver_user_id,
        reqRow.receiver_user_name,
        reqRow.receiver_sloc_id,
        reqRow.keterangan || null,
        user.id,
        user.username
      );
    }
    const msg = customMsg || 'Permintaan disetujui.';
    ydb
      .prepare("UPDATE material_stock_transfer_request SET status='accepted', response_message=?, responded_at=datetime('now') WHERE id=?")
      .run(msg, id);
    logAktivitas(tahun, user, 'accept', 'transfer_request', reqRow.request_code, msg, req.ip || null);
    setFlash(req, 'success', `Transfer ${reqRow.request_code} diterima dan stok SLOC Anda diperbarui.`);
  } else {
    const msg = customMsg || 'Permintaan ditolak.';
    ydb
      .prepare("UPDATE material_stock_transfer_request SET status='rejected', response_message=?, responded_at=datetime('now') WHERE id=?")
      .run(msg, id);
    logAktivitas(tahun, user, 'reject', 'transfer_request', reqRow.request_code, msg, req.ip || null);
    setFlash(req, 'success', `Transfer ${reqRow.request_code} ditolak.`);
  }
  res.redirect(`/gudang/user/transaksi/?tahun=${tahun}`);
});

gudangUserRouter.get(['/laporan', '/laporan/', '/laporan/index.php'], (req, res) => {
  const common = getCommon(req, res, 'laporan');
  const data = getDashboardAnalytics({
    tahun: common.tahun,
    restrictBareaIds: common.userInfo.bareaIds,
    restrictSlocIds: common.userInfo.slocIds,
  });
  res.render('gudang/user/dashboard', { ...common, section: 'laporan', pageTitle: 'Laporan Wilayah', data });
});

gudangUserRouter.get(['/aktifitas', '/aktifitas/', '/aktifitas/index.php', '/aktivitas', '/aktivitas/'], (req, res) => {
  const common = getCommon(req, res, 'aktivitas');
  const ydb = gudangTahunDb(common.tahun);
  const totalCount = Number((ydb.prepare('SELECT COUNT(*) AS c FROM aktivitas WHERE user_id = ?').get(common.user.id) as any)?.c ?? 0);
  const baseUrl = buildQueryBaseUrl('/gudang/user/aktivitas/', { tahun: common.tahun });
  const pagination = buildPagination(totalCount, req.query.page, baseUrl);
  const rows = ydb
    .prepare('SELECT * FROM aktivitas WHERE user_id = ? ORDER BY id DESC LIMIT ? OFFSET ?')
    .all(common.user.id, pagination.pageSize, pagination.offset);
  res.render('gudang/user/dashboard', { ...common, section: 'aktivitas', pageTitle: 'Aktivitas Saya', rows, pagination });
});
