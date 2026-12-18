import express from 'express';
import crypto from 'node:crypto';
import {
  availableYears,
  fmtDate,
  fmtDateOnly,
  fmtNum,
  fmtQty,
  gudangTahunDb,
  logAktivitas,
  resolveTahun,
  usersDb,
} from '../db.ts';
import { popFlash, requireGudangAccess, setFlash, type AppUser } from '../auth.ts';
import { buildGudangNav, getDashboardAnalytics, getMasterLookups, getUserDashboardSummary } from '../gudangData.ts';
import { parseMultiMaterialItems } from '../excelHelper.ts';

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

    const rawRows = ydb
      .prepare(
        `SELECT r.*, rkb.blok_kode, rk.nama AS rencana_nama
         FROM realisasi r
         JOIN rencana_kerja_blok rkb ON rkb.id = r.rkb_id
         LEFT JOIN rencana_kerja rk ON rk.id = rkb.rencana_id
         WHERE rkb.barea_id IN (${ph})
         ORDER BY r.tanggal DESC, r.id DESC
         LIMIT 150`
      )
      .all(...common.userInfo.bareaIds) as any[];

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
  res.render('gudang/user/dashboard', {
    ...common,
    section: 'stok',
    pageTitle: 'Stok Saya',
    rows: data.materialSlocStocks,
  });
});

gudangUserRouter.get(['/transaksi', '/transaksi/', '/transaksi/index.php'], (req, res) => {
  const common = getCommon(req, res, 'transaksi');
  const ydb = gudangTahunDb(common.tahun);
  const { slocs, slocMap, materialMap, materials } = getMasterLookups();
  const allUsers = usersDb()
    .prepare('SELECT id, username, role FROM users WHERE is_active = 1 ORDER BY username COLLATE NOCASE')
    .all();

  const rawTransfers = ydb
    .prepare('SELECT * FROM material_stock_transfer_request WHERE sender_user_id = ? OR receiver_user_id = ? ORDER BY id DESC LIMIT 100')
    .all(common.user.id, common.user.id) as any[];

  const itemsStmt = ydb.prepare('SELECT material_id, jumlah FROM material_stock_transfer_request_item WHERE request_id = ?');
  const transfers = rawTransfers.map((t) => {
    const items = itemsStmt.all(t.id) as Array<{ material_id: number; jumlah: number }>;
    const summary = items
      .map((it) => {
        const m = materialMap.get(Number(it.material_id));
        return `${m?.nama ?? '#' + it.material_id} (${fmtQty(it.jumlah)} ${m?.satuan || ''})`.trim();
      })
      .join(', ');
    return {
      ...t,
      sender_sloc_kode: slocMap.get(Number(t.sender_sloc_id))?.kode ?? `#${t.sender_sloc_id}`,
      receiver_sloc_kode: slocMap.get(Number(t.receiver_sloc_id))?.kode ?? `#${t.receiver_sloc_id}`,
      items_summary: summary || '-',
    };
  });

  // Dokumen Penerimaan / Pengiriman yang melibatkan akun ini
  const rawDocs = ydb
    .prepare('SELECT * FROM material_stock_document WHERE sender_user_id = ? OR receiver_user_id = ? ORDER BY id DESC LIMIT 50')
    .all(common.user.id, common.user.id) as any[];
  const docItemsStmt = ydb.prepare('SELECT material_id, jumlah FROM material_stock_document_item WHERE document_id = ?');
  const myDocuments = rawDocs.map((d) => {
    const items = docItemsStmt.all(d.id) as Array<{ material_id: number; jumlah: number }>;
    const summary = items
      .map((it) => {
        const m = materialMap.get(Number(it.material_id));
        return `${m?.nama ?? '#' + it.material_id} (${fmtQty(it.jumlah)} ${m?.satuan || ''})`.trim();
      })
      .join(', ');
    return {
      ...d,
      sender_sloc_kode: d.sender_sloc_id ? slocMap.get(Number(d.sender_sloc_id))?.kode ?? '' : '',
      receiver_sloc_kode: d.receiver_sloc_id ? slocMap.get(Number(d.receiver_sloc_id))?.kode ?? '' : '',
      items_summary: summary || '-',
    };
  });

  let myLedger: any[] = [];
  if (common.userInfo.slocIds.length > 0) {
    const ph = common.userInfo.slocIds.map(() => '?').join(',');
    const rawLedger = ydb
      .prepare(`SELECT * FROM material_stock_ledger WHERE sloc_id IN (${ph}) ORDER BY id DESC LIMIT 100`)
      .all(...common.userInfo.slocIds) as any[];
    myLedger = rawLedger.map((l) => ({
      ...l,
      sloc_kode: slocMap.get(Number(l.sloc_id))?.kode ?? `#${l.sloc_id}`,
      material_nama: materialMap.get(Number(l.material_id))?.nama ?? `#${l.material_id}`,
      satuan: materialMap.get(Number(l.material_id))?.satuan ?? '',
    }));
  }

  res.render('gudang/user/dashboard', {
    ...common,
    section: 'transaksi',
    pageTitle: 'Pengiriman & Penerimaan Material',
    transfers,
    myDocuments,
    materials,
    allSlocs: slocs,
    allUsers,
    myLedger,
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

  const code = `REQ-${tahun}-${crypto.randomBytes(5).toString('hex').toUpperCase()}`;
  const ydb = gudangTahunDb(tahun);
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
  const rows = gudangTahunDb(common.tahun)
    .prepare('SELECT * FROM aktivitas WHERE user_id = ? ORDER BY id DESC LIMIT 150')
    .all(common.user.id);
  res.render('gudang/user/dashboard', { ...common, section: 'aktivitas', pageTitle: 'Aktivitas Saya', rows });
});
