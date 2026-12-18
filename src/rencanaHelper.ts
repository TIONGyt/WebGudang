import { gudangDb, gudangTahunDb } from './db.ts';

export interface TahunTanamRuleInput {
  tahun_tanam: number | null;
  dosis: number;
  kode_aktivitas: string | null;
}

// Exact threshold lookup for auto-generating WBS Activity Suffix from Dosis
export const DOSIS_KODE_AKTIVITAS_TABLE: ReadonlyArray<{ max: number; kode: string }> = [
  { max: 0.12, kode: '-12-36' },
  { max: 0.5, kode: '-12-37' },
  { max: 0.75, kode: '-12-38' },
  { max: 1, kode: '-12-39' },
  { max: 1.25, kode: '-12-40' },
  { max: 1.5, kode: '-12-41' },
  { max: 1.75, kode: '-12-42' },
  { max: 2, kode: '-12-43' },
  { max: 2.25, kode: '-12-44' },
  { max: 2.5, kode: '-12-45' },
  { max: 4, kode: '-12-46' },
];

export function dosisToKodeAktivitas(dosis: number): string {
  const val = Number(dosis);
  if (!Number.isFinite(val) || val <= 0) return '';
  for (const row of DOSIS_KODE_AKTIVITAS_TABLE) {
    if (val <= row.max + 1e-9) return row.kode;
  }
  return '-12-46';
}

export function calculateRktAndTabur(params: {
  populasi: number;
  dosis: number;
  operator: string;
  operator_nilai: number;
  persentase_rkt: number;
  pembulatan: number;
}): { rkt: number; tabur: number } {
  const populasi = Number(params.populasi) || 0;
  const dosis = Number(params.dosis) || 0;
  const op = String(params.operator || 'none');
  const opVal = Number(params.operator_nilai) || 0;
  const pct = Number.isFinite(Number(params.persentase_rkt)) ? Number(params.persentase_rkt) : 100;
  const roundStep = Number(params.pembulatan) || 0;

  let base = populasi * dosis;
  if (op !== 'none' && opVal !== 0) {
    if (op === '/') base = base / opVal;
    else if (op === 'x') base = base * opVal;
    else if (op === '+') base = base + opVal;
    else if (op === '-') base = Math.max(0, base - opVal);
  }

  const rkt = Math.round(base * (pct / 100) * 100) / 100;
  const tabur = roundStep > 0 ? Math.round(rkt / roundStep) * roundStep : rkt;
  return { rkt, tabur };
}

export function parseTahunTanamRules(body: Record<string, any>): TahunTanamRuleInput[] {
  const rawTt = body.tt_tahun_tanam;
  const rawDosis = body.tt_dosis;
  const rawKode = body.tt_kode_aktivitas;

  const ttArr = Array.isArray(rawTt) ? rawTt : rawTt !== undefined ? [rawTt] : [];
  const dosisArr = Array.isArray(rawDosis) ? rawDosis : rawDosis !== undefined ? [rawDosis] : [];
  const kodeArr = Array.isArray(rawKode) ? rawKode : rawKode !== undefined ? [rawKode] : [];

  const maxLen = Math.max(ttArr.length, dosisArr.length, kodeArr.length);
  const dedup = new Map<string, TahunTanamRuleInput>();

  for (let i = 0; i < maxLen; i++) {
    const ttStr = String(ttArr[i] ?? '').trim();
    const dosisVal = Number(dosisArr[i]);
    if (!Number.isFinite(dosisVal) || dosisVal <= 0) continue;
    const rawKodeVal = String(kodeArr[i] ?? '').trim();
    const kodeVal = rawKodeVal || dosisToKodeAktivitas(dosisVal) || null;
    const tahunTanam = ttStr && /^\d{4}$/.test(ttStr) ? Number(ttStr) : null;
    const key = tahunTanam !== null ? String(tahunTanam) : '__ALL__';
    // Prevent conflicting duplicate rules for the same Tahun Tanam
    dedup.set(key, {
      tahun_tanam: tahunTanam,
      dosis: dosisVal,
      kode_aktivitas: kodeVal,
    });
  }

  const rules = Array.from(dedup.values());

  // Fallback if single default dosis was provided without rows
  if (rules.length === 0) {
    const fallbackDosis = Number(body.dosis || 0);
    const fallbackKode = String(body.kode_aktivitas || '').trim() || dosisToKodeAktivitas(fallbackDosis) || null;
    if (fallbackDosis > 0) {
      rules.push({ tahun_tanam: null, dosis: fallbackDosis, kode_aktivitas: fallbackKode });
    }
  }

  return rules;
}

export function generateRencanaBloks(tahun: number, rencanaId: number): {
  totalGenerated: number;
  insertedCount: number;
  updatedCount: number;
} {
  const gdb = gudangDb();
  const ydb = gudangTahunDb(tahun);

  const rencana = ydb.prepare('SELECT * FROM rencana_kerja WHERE id = ?').get(rencanaId) as any;
  if (!rencana) return { totalGenerated: 0, insertedCount: 0, updatedCount: 0 };

  const ttRules = ydb
    .prepare('SELECT tahun_tanam, dosis, kode_aktivitas FROM rencana_kerja_tahun_tanam WHERE rencana_id = ? ORDER BY id')
    .all(rencanaId) as Array<{ tahun_tanam: number | null; dosis: number; kode_aktivitas: string | null }>;

  const specificRuleMap = new Map<number, { dosis: number; kode_aktivitas: string | null }>();
  let wildcardRule: { dosis: number; kode_aktivitas: string | null } | null = null;
  for (const r of ttRules) {
    if (r.tahun_tanam !== null && r.tahun_tanam !== undefined) {
      specificRuleMap.set(Number(r.tahun_tanam), { dosis: Number(r.dosis), kode_aktivitas: r.kode_aktivitas });
    } else if (!wildcardRule) {
      wildcardRule = { dosis: Number(r.dosis), kode_aktivitas: r.kode_aktivitas };
    }
  }

  const fixedSlocRow =
    rencana.sloc_mode === 'fixed' && rencana.sloc_fixed
      ? (gdb.prepare('SELECT id FROM sloc WHERE UPPER(kode) = UPPER(?) LIMIT 1').get(String(rencana.sloc_fixed).trim()) as any)
      : null;
  const fixedSlocId = fixedSlocRow ? Number(fixedSlocRow.id) : null;

  const bloks = rencana.barea_id
    ? (gdb.prepare('SELECT * FROM blok WHERE COALESCE(is_active,1)=1 AND barea_id = ? ORDER BY blok COLLATE NOCASE').all(Number(rencana.barea_id)) as any[])
    : (gdb.prepare('SELECT * FROM blok WHERE COALESCE(is_active,1)=1 ORDER BY blok COLLATE NOCASE').all() as any[]);

  const existingRows = ydb
    .prepare('SELECT id, blok_id FROM rencana_kerja_blok WHERE rencana_id = ?')
    .all(rencanaId) as Array<{ id: number; blok_id: number }>;
  const existingByBlokId = new Map<number, number>();
  for (const er of existingRows) existingByBlokId.set(Number(er.blok_id), Number(er.id));

  const matchedBlokIds = new Set<number>();
  let insertedCount = 0;
  let updatedCount = 0;

  const insertStmt = ydb.prepare(
    `INSERT INTO rencana_kerja_blok
      (rencana_id, tanggal, blok_id, blok_kode, barea_id, sloc_id, hektar, populasi, dosis, rkt, tabur, material_id, wbs, plant, tahun_tanam, gl_acc, is_active)
     VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 1)`
  );
  const updateStmt = ydb.prepare(
    `UPDATE rencana_kerja_blok
     SET tanggal=?, blok_kode=?, barea_id=?, sloc_id=?, hektar=?, populasi=?, dosis=?, rkt=?, tabur=?, material_id=?, wbs=?, plant=?, tahun_tanam=?, gl_acc=?, is_active=1
     WHERE id=?`
  );

  for (const b of bloks) {
    const tt = b.tahun_tanam !== null && b.tahun_tanam !== undefined ? Number(b.tahun_tanam) : null;
    let appliedRule: { dosis: number; kode_aktivitas: string | null } | null = null;

    if (ttRules.length > 0) {
      if (tt !== null && specificRuleMap.has(tt)) {
        appliedRule = specificRuleMap.get(tt)!;
      } else if (wildcardRule) {
        appliedRule = wildcardRule;
      } else {
        continue;
      }
    } else {
      appliedRule = { dosis: Number(rencana.dosis || 0), kode_aktivitas: rencana.kode_aktivitas || null };
    }

    const populasi =
      rencana.populasi_jenis === 'statement'
        ? Number(b.populasi_hektar_statement || 0)
        : Number(b.populasi_dabeo || 0);

    const { rkt, tabur } = calculateRktAndTabur({
      populasi,
      dosis: appliedRule.dosis,
      operator: rencana.operator || 'none',
      operator_nilai: Number(rencana.operator_nilai || 0),
      persentase_rkt: Number(rencana.persentase_rkt ?? 100),
      pembulatan: Number(rencana.pembulatan ?? 1),
    });

    const suffix = String(appliedRule.kode_aktivitas || rencana.kode_aktivitas || dosisToKodeAktivitas(appliedRule.dosis) || '').trim();
    const baseWbs = String(b.wbs_plant || '').trim();
    const wbs = baseWbs ? (suffix && !baseWbs.endsWith(suffix) ? `${baseWbs}${suffix}` : baseWbs) : suffix || null;
    const slocId = rencana.sloc_mode === 'fixed' && fixedSlocId ? fixedSlocId : b.sloc_id ? Number(b.sloc_id) : null;

    matchedBlokIds.add(Number(b.id));
    const existId = existingByBlokId.get(Number(b.id));
    if (existId) {
      updateStmt.run(
        rencana.tanggal_rencana || null,
        b.blok,
        b.barea_id ? Number(b.barea_id) : null,
        slocId,
        b.hektar !== null ? Number(b.hektar) : null,
        populasi,
        appliedRule.dosis,
        rkt,
        tabur,
        rencana.material_id ? Number(rencana.material_id) : null,
        wbs,
        b.plant || null,
        tt,
        b.gl_acc || null,
        existId
      );
      updatedCount++;
    } else {
      insertStmt.run(
        rencanaId,
        rencana.tanggal_rencana || null,
        Number(b.id),
        b.blok,
        b.barea_id ? Number(b.barea_id) : null,
        slocId,
        b.hektar !== null ? Number(b.hektar) : null,
        populasi,
        appliedRule.dosis,
        rkt,
        tabur,
        rencana.material_id ? Number(rencana.material_id) : null,
        wbs,
        b.plant || null,
        tt,
        b.gl_acc || null
      );
      insertedCount++;
    }
  }

  const deactivateStmt = ydb.prepare(
    `UPDATE rencana_kerja_blok SET is_active = 0
     WHERE id = ? AND NOT EXISTS (SELECT 1 FROM realisasi r WHERE r.rkb_id = rencana_kerja_blok.id)`
  );
  for (const [blokId, rkbId] of existingByBlokId.entries()) {
    if (!matchedBlokIds.has(blokId)) {
      deactivateStmt.run(rkbId);
    }
  }

  return { totalGenerated: insertedCount + updatedCount, insertedCount, updatedCount };
}
