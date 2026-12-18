import { execFile, execFileSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { promisify } from 'node:util';
import { DATA_DIR, ROOT_DIR } from './db.ts';

const execFileAsync = promisify(execFile);

export const TOOLS_DIR = path.join(ROOT_DIR, 'tools');
export const DATA_CONFIG_DIR = path.join(DATA_DIR, 'config');
export const DATA_BACKUPS_DIR = path.join(DATA_DIR, 'backups');
export const DATA_LOGS_DIR = path.join(DATA_DIR, 'logs');
export const DATA_EXPORTS_DIR = path.join(DATA_DIR, 'exports');
const GIT_CONFIG_PATH = path.join(DATA_CONFIG_DIR, 'git-sync.json');
const LAUNCHER_LOG_PATH = path.join(DATA_LOGS_DIR, 'launcher.log');

export interface ToolCheck {
  id: 'node' | 'npm' | 'git' | 'sqlite' | 'dependencies';
  name: string;
  required: boolean;
  detected: boolean;
  source: 'system' | 'portable' | 'builtin' | 'missing';
  version: string;
  location: string;
  portableSupported: boolean;
}

export interface GitSyncConfig {
  repoUrl: string;
  branch: string;
  userName: string;
  userEmail: string;
  token?: string;
}

export function ensureOrganizedDirs(): void {
  const dirs = [
    TOOLS_DIR,
    path.join(TOOLS_DIR, 'node'),
    path.join(TOOLS_DIR, 'git'),
    DATA_DIR,
    DATA_CONFIG_DIR,
    DATA_BACKUPS_DIR,
    DATA_LOGS_DIR,
    DATA_EXPORTS_DIR,
  ];
  for (const d of dirs) {
    if (!fs.existsSync(d)) fs.mkdirSync(d, { recursive: true });
  }
}

export function appendLauncherLog(action: string, message: string): void {
  ensureOrganizedDirs();
  const stamp = new Date().toISOString().replace('T', ' ').slice(0, 19);
  const safeMsg = message.replace(/https:\/\/[^@\s]+@/g, 'https://***@');
  const line = `[${stamp}] [${action}] ${safeMsg}\n`;
  fs.appendFileSync(LAUNCHER_LOG_PATH, line, 'utf8');
}

export function readLauncherLogs(maxLines = 40): string {
  if (!fs.existsSync(LAUNCHER_LOG_PATH)) return 'Belum ada log aktivitas launcher.';
  const lines = fs.readFileSync(LAUNCHER_LOG_PATH, 'utf8').trim().split('\n');
  return lines.slice(-maxLines).join('\n');
}

function findBinary(binName: string): string | null {
  try {
    const cmd = process.platform === 'win32' ? 'where' : 'which';
    const out = execFileSync(cmd, [binName], { encoding: 'utf8', timeout: 4000 }).trim();
    return out.split(/\r?\n/)[0] || null;
  } catch {
    return null;
  }
}

function findPortableBinary(tool: 'node' | 'git'): string | null {
  const base = path.join(TOOLS_DIR, tool);
  if (!fs.existsSync(base)) return null;
  const targets =
    tool === 'node'
      ? [
          path.join(base, 'bin', 'node'),
          path.join(base, 'node.exe'),
          path.join(base, 'node'),
        ]
      : [
          path.join(base, 'cmd', 'git.exe'),
          path.join(base, 'bin', 'git'),
          path.join(base, 'git.exe'),
        ];
  for (const t of targets) {
    if (fs.existsSync(t)) return t;
  }
  // Check one directory deep (extracted archive folder)
  try {
    for (const entry of fs.readdirSync(base, { withFileTypes: true })) {
      if (!entry.isDirectory()) continue;
      const subTargets =
        tool === 'node'
          ? [path.join(base, entry.name, 'bin', 'node'), path.join(base, entry.name, 'node.exe')]
          : [path.join(base, entry.name, 'cmd', 'git.exe'), path.join(base, entry.name, 'bin', 'git')];
      for (const st of subTargets) {
        if (fs.existsSync(st)) return st;
      }
    }
  } catch {
    // ignore
  }
  return null;
}

function getBinaryVersion(binPath: string, args: string[]): string {
  try {
    return execFileSync(binPath, args, { encoding: 'utf8', timeout: 4000 }).trim().split(/\r?\n/)[0] || 'Terdeteksi';
  } catch {
    return 'Terdeteksi';
  }
}

export function resolveGitBinary(): string | null {
  return findPortableBinary('git') || findBinary('git');
}

export function detectEnvironment(): {
  platform: string;
  arch: string;
  toolsDir: string;
  dataDir: string;
  checks: ToolCheck[];
} {
  ensureOrganizedDirs();

  const portableNode = findPortableBinary('node');
  const systemNode = findBinary('node');
  const nodePath = portableNode || systemNode || process.execPath;

  const systemNpm = findBinary('npm');
  const portableGit = findPortableBinary('git');
  const systemGit = findBinary('git');
  const gitPath = portableGit || systemGit;

  const nodeModulesExists = fs.existsSync(path.join(ROOT_DIR, 'node_modules', 'express'));

  const checks: ToolCheck[] = [
    {
      id: 'node',
      name: 'Node.js Runtime',
      required: true,
      detected: Boolean(nodePath),
      source: portableNode ? 'portable' : systemNode ? 'system' : 'builtin',
      version: nodePath ? getBinaryVersion(nodePath, ['-v']) : '-',
      location: nodePath || 'Tidak ditemukan',
      portableSupported: true,
    },
    {
      id: 'npm',
      name: 'NPM Package Manager',
      required: true,
      detected: Boolean(systemNpm),
      source: systemNpm ? 'system' : 'missing',
      version: systemNpm ? `v${getBinaryVersion(systemNpm, ['-v'])}` : '-',
      location: systemNpm || 'Ikut paket portable Node.js',
      portableSupported: true,
    },
    {
      id: 'git',
      name: 'Git CLI (Sinkronisasi Repo)',
      required: false,
      detected: Boolean(gitPath),
      source: portableGit ? 'portable' : systemGit ? 'system' : 'missing',
      version: gitPath ? getBinaryVersion(gitPath, ['--version']) : '-',
      location: gitPath || 'Belum terdeteksi (tersedia versi portable)',
      portableSupported: true,
    },
    {
      id: 'sqlite',
      name: 'SQLite Engine (node:sqlite)',
      required: true,
      detected: true,
      source: 'builtin',
      version: `Built-in Node ${process.version}`,
      location: 'Bawaan Node.js 22',
      portableSupported: false,
    },
    {
      id: 'dependencies',
      name: 'Modul Aplikasi (node_modules)',
      required: true,
      detected: nodeModulesExists,
      source: nodeModulesExists ? 'system' : 'missing',
      version: nodeModulesExists ? 'Terpasang' : 'Belum terpasang',
      location: path.join(ROOT_DIR, 'node_modules'),
      portableSupported: false,
    },
  ];

  return {
    platform: process.platform,
    arch: process.arch,
    toolsDir: TOOLS_DIR,
    dataDir: DATA_DIR,
    checks,
  };
}

export async function downloadPortableTool(tool: 'node' | 'git'): Promise<{ ok: boolean; message: string }> {
  ensureOrganizedDirs();
  const targetDir = path.join(TOOLS_DIR, tool);
  fs.mkdirSync(targetDir, { recursive: true });

  if (tool === 'node') {
    const ver = 'v22.14.0';
    const isWin = process.platform === 'win32';
    const arch = process.arch === 'arm64' ? 'arm64' : 'x64';
    const fileName = isWin ? `node-${ver}-win-${arch}.zip` : `node-${ver}-linux-${arch}.tar.xz`;
    const url = `https://nodejs.org/dist/${ver}/${fileName}`;
    const archivePath = path.join(targetDir, fileName);

    appendLauncherLog('PORTABLE', `Mengunduh Node.js portable dari ${url}`);
    try {
      const resp = await fetch(url);
      if (!resp.ok) throw new Error(`HTTP ${resp.status} saat mengunduh ${url}`);
      const buf = Buffer.from(await resp.arrayBuffer());
      fs.writeFileSync(archivePath, buf);

      if (isWin) {
        await execFileAsync('powershell', [
          '-NoProfile',
          '-Command',
          `Expand-Archive -Path '${archivePath}' -DestinationPath '${targetDir}' -Force`,
        ]);
      } else {
        await execFileAsync('tar', ['-xJf', archivePath, '-C', targetDir]);
      }
      fs.rmSync(archivePath, { force: true });
      const bin = findPortableBinary('node');
      appendLauncherLog('PORTABLE', `Node.js portable siap di ${bin || targetDir}`);
      return { ok: true, message: `Node.js portable (${ver}) berhasil diunduh dan diekstrak ke tools/node/.` };
    } catch (err: any) {
      appendLauncherLog('PORTABLE_ERR', `Gagal mengunduh Node.js portable: ${err.message}`);
      return { ok: false, message: `Gagal mengunduh Node.js portable: ${err.message}` };
    }
  }

  // Portable Git (MinGit for Windows; on Linux fetch info or verify system git)
  if (process.platform === 'win32') {
    const url = 'https://github.com/git-for-windows/git/releases/download/v2.47.1.windows.2/MinGit-2.47.1.2-64-bit.zip';
    const archivePath = path.join(targetDir, 'MinGit-portable.zip');
    appendLauncherLog('PORTABLE', `Mengunduh MinGit portable dari ${url}`);
    try {
      const resp = await fetch(url);
      if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
      fs.writeFileSync(archivePath, Buffer.from(await resp.arrayBuffer()));
      await execFileAsync('powershell', [
        '-NoProfile',
        '-Command',
        `Expand-Archive -Path '${archivePath}' -DestinationPath '${targetDir}' -Force`,
      ]);
      fs.rmSync(archivePath, { force: true });
      appendLauncherLog('PORTABLE', `MinGit portable berhasil diekstrak ke tools/git/`);
      return { ok: true, message: 'Git portable (MinGit) berhasil diunduh ke tools/git/.' };
    } catch (err: any) {
      appendLauncherLog('PORTABLE_ERR', `Gagal mengunduh MinGit: ${err.message}`);
      return { ok: false, message: `Gagal mengunduh MinGit portable: ${err.message}` };
    }
  }

  const sysGit = findBinary('git');
  if (sysGit) {
    appendLauncherLog('PORTABLE', `Git sistem sudah terdeteksi di ${sysGit}`);
    return { ok: true, message: `Git sudah tersedia di sistem (${sysGit}). Untuk Windows, Launcher Desktop akan otomatis mengunduh MinGit ke tools/git/.` };
  }
  return { ok: false, message: 'Git tidak ditemukan pada Linux container ini. Gunakan Launcher Desktop di Windows untuk unduh MinGit otomatis ke tools/git/.' };
}

export function getDataFolderSummary(): Array<{ folder: string; files: number; sizeKb: string }> {
  ensureOrganizedDirs();
  const buckets = ['users', 'master', 'gudang', 'backups', 'config', 'logs', 'exports'];
  const walk = (dir: string): { files: number; bytes: number } => {
    if (!fs.existsSync(dir)) return { files: 0, bytes: 0 };
    let files = 0;
    let bytes = 0;
    for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
      const full = path.join(dir, entry.name);
      if (entry.isDirectory()) {
        const sub = walk(full);
        files += sub.files;
        bytes += sub.bytes;
      } else {
        files += 1;
        bytes += fs.statSync(full).size;
      }
    }
    return { files, bytes };
  };

  return buckets.map((b) => {
    const stat = walk(path.join(DATA_DIR, b));
    return { folder: `data/${b}/`, files: stat.files, sizeKb: (stat.bytes / 1024).toFixed(1) };
  });
}

export function organizeAutoGeneratedData(): { moved: number; message: string } {
  ensureOrganizedDirs();
  let moved = 0;
  const legacyBackupDir = path.join(ROOT_DIR, 'backup');
  if (fs.existsSync(legacyBackupDir)) {
    for (const name of fs.readdirSync(legacyBackupDir)) {
      if (!name.endsWith('.sqlite')) continue;
      const src = path.join(legacyBackupDir, name);
      const dst = path.join(DATA_BACKUPS_DIR, name);
      if (!fs.existsSync(dst)) {
        fs.copyFileSync(src, dst);
        moved += 1;
      }
      fs.rmSync(src, { force: true });
    }
    try {
      if (fs.readdirSync(legacyBackupDir).length === 0) fs.rmdirSync(legacyBackupDir);
    } catch {
      // ignore
    }
  }
  appendLauncherLog('DATA_ORGANIZE', `Organisasi folder data/ selesai (${moved} file dipindahkan ke data/backups/)`);
  return {
    moved,
    message:
      moved > 0
        ? `${moved} file cadangan lama berhasil dirapikan ke dalam data/backups/.`
        : 'Seluruh data otomatis sudah terorganisir rapi di dalam folder data/.',
  };
}

export function getGitConfig(): GitSyncConfig {
  ensureOrganizedDirs();
  if (!fs.existsSync(GIT_CONFIG_PATH)) {
    return { repoUrl: '', branch: 'main', userName: 'Admin Gudang', userEmail: 'admin@webgudang.local', token: '' };
  }
  try {
    const raw = JSON.parse(fs.readFileSync(GIT_CONFIG_PATH, 'utf8'));
    return {
      repoUrl: String(raw.repoUrl || ''),
      branch: String(raw.branch || 'main'),
      userName: String(raw.userName || 'Admin Gudang'),
      userEmail: String(raw.userEmail || 'admin@webgudang.local'),
      token: String(raw.token || ''),
    };
  } catch {
    return { repoUrl: '', branch: 'main', userName: 'Admin Gudang', userEmail: 'admin@webgudang.local', token: '' };
  }
}

export function saveGitConfig(input: Partial<GitSyncConfig>): GitSyncConfig {
  ensureOrganizedDirs();
  const prev = getGitConfig();
  const next: GitSyncConfig = {
    repoUrl: input.repoUrl !== undefined ? String(input.repoUrl).trim() : prev.repoUrl,
    branch: input.branch !== undefined && String(input.branch).trim() ? String(input.branch).trim() : prev.branch || 'main',
    userName: input.userName !== undefined && String(input.userName).trim() ? String(input.userName).trim() : prev.userName,
    userEmail: input.userEmail !== undefined && String(input.userEmail).trim() ? String(input.userEmail).trim() : prev.userEmail,
    token: input.token !== undefined && String(input.token).trim() !== '' ? String(input.token).trim() : prev.token,
  };
  fs.writeFileSync(GIT_CONFIG_PATH, JSON.stringify(next, null, 2), 'utf8');
  appendLauncherLog('GIT_CONFIG', `Konfigurasi Git diperbarui (branch: ${next.branch}, repo: ${next.repoUrl || '-'})`);
  return next;
}

function buildAuthenticatedUrl(repoUrl: string, token?: string): string {
  const clean = repoUrl.trim();
  if (!token || !clean.startsWith('https://')) return clean;
  try {
    const parsed = new URL(clean);
    parsed.username = 'x-access-token';
    parsed.password = token;
    return parsed.toString();
  } catch {
    return clean;
  }
}

function maskSecrets(text: string): string {
  return text.replace(/https:\/\/[^@\s]+@/g, 'https://***@');
}

function ensureGitignore(): void {
  const ignorePath = path.join(ROOT_DIR, '.gitignore');
  const required = ['node_modules/', 'tools/', 'data/config/git-sync.json', 'data/logs/', '.env'];
  let current = fs.existsSync(ignorePath) ? fs.readFileSync(ignorePath, 'utf8') : '';
  let changed = false;
  for (const item of required) {
    if (!current.split(/\r?\n/).includes(item)) {
      current += (current && !current.endsWith('\n') ? '\n' : '') + item + '\n';
      changed = true;
    }
  }
  if (changed) fs.writeFileSync(ignorePath, current, 'utf8');
}

export async function getGitStatus(): Promise<{
  available: boolean;
  initialized: boolean;
  branch: string;
  lastCommit: string;
  changedFiles: string[];
  remoteUrl: string;
}> {
  const git = resolveGitBinary();
  if (!git) {
    return { available: false, initialized: false, branch: '-', lastCommit: '-', changedFiles: [], remoteUrl: '' };
  }
  const isRepo = fs.existsSync(path.join(ROOT_DIR, '.git'));
  if (!isRepo) {
    return { available: true, initialized: false, branch: '-', lastCommit: 'Belum ada commit', changedFiles: [], remoteUrl: '' };
  }

  const run = async (args: string[]) => {
    try {
      const { stdout } = await execFileAsync(git, args, { cwd: ROOT_DIR, timeout: 8000 });
      return stdout.trim();
    } catch {
      return '';
    }
  };

  const branch = (await run(['rev-parse', '--abbrev-ref', 'HEAD'])) || 'main';
  const lastCommit = (await run(['log', '-1', '--pretty=format:%h — %s (%ci)'])) || 'Belum ada commit';
  const statusOut = await run(['status', '--short']);
  const remoteOut = maskSecrets(await run(['remote', 'get-url', 'origin']));

  return {
    available: true,
    initialized: true,
    branch,
    lastCommit,
    changedFiles: statusOut ? statusOut.split(/\r?\n/).filter(Boolean) : [],
    remoteUrl: remoteOut,
  };
}

export async function gitUpload(commitMessage?: string): Promise<{ ok: boolean; output: string }> {
  const git = resolveGitBinary();
  if (!git) return { ok: false, output: 'Git CLI belum terdeteksi di sistem maupun folder tools/git/.' };

  const cfg = getGitConfig();
  if (!cfg.repoUrl) {
    return { ok: false, output: 'URL repository Git belum diisi. Simpan konfigurasi Git terlebih dahulu.' };
  }

  ensureGitignore();
  const logs: string[] = [];
  const runGit = async (args: string[]) => {
    const { stdout, stderr } = await execFileAsync(git, args, { cwd: ROOT_DIR, timeout: 30000 });
    if (stdout.trim()) logs.push(maskSecrets(stdout.trim()));
    if (stderr.trim()) logs.push(maskSecrets(stderr.trim()));
  };

  try {
    if (!fs.existsSync(path.join(ROOT_DIR, '.git'))) {
      await runGit(['init', '-b', cfg.branch]);
    }
    await runGit(['config', 'user.name', cfg.userName]);
    await runGit(['config', 'user.email', cfg.userEmail]);
    await runGit(['add', '-A']);

    const msg = (commitMessage || '').trim() || `Update WebGudang ${new Date().toISOString().slice(0, 19).replace('T', ' ')}`;
    try {
      await runGit(['commit', '-m', msg]);
    } catch (e: any) {
      const combined = String(e.stdout || '') + String(e.stderr || '');
      if (combined.includes('nothing to commit')) {
        logs.push('Tidak ada perubahan baru untuk di-commit. Melanjutkan push...');
      } else {
        throw e;
      }
    }

    const pushUrl = buildAuthenticatedUrl(cfg.repoUrl, cfg.token);
    try {
      await runGit(['remote', 'set-url', 'origin', cfg.repoUrl]);
    } catch {
      await runGit(['remote', 'add', 'origin', cfg.repoUrl]);
    }

    await runGit(['push', '-u', pushUrl, `HEAD:${cfg.branch}`]);
    const out = logs.join('\n') || 'Upload (push) ke Git berhasil.';
    appendLauncherLog('GIT_UPLOAD', `Push berhasil ke branch ${cfg.branch}`);
    return { ok: true, output: out };
  } catch (err: any) {
    const detail = maskSecrets([err.stdout, err.stderr, err.message].filter(Boolean).join('\n'));
    appendLauncherLog('GIT_UPLOAD_ERR', detail.slice(0, 300));
    return { ok: false, output: detail || 'Gagal upload ke Git.' };
  }
}

export async function gitDownload(): Promise<{ ok: boolean; output: string }> {
  const git = resolveGitBinary();
  if (!git) return { ok: false, output: 'Git CLI belum terdeteksi di sistem maupun folder tools/git/.' };

  const cfg = getGitConfig();
  if (!cfg.repoUrl) {
    return { ok: false, output: 'URL repository Git belum diisi. Simpan konfigurasi Git terlebih dahulu.' };
  }

  ensureGitignore();
  const logs: string[] = [];
  const runGit = async (args: string[]) => {
    const { stdout, stderr } = await execFileAsync(git, args, { cwd: ROOT_DIR, timeout: 30000 });
    if (stdout.trim()) logs.push(maskSecrets(stdout.trim()));
    if (stderr.trim()) logs.push(maskSecrets(stderr.trim()));
  };

  try {
    if (!fs.existsSync(path.join(ROOT_DIR, '.git'))) {
      await runGit(['init', '-b', cfg.branch]);
    }
    try {
      await runGit(['remote', 'set-url', 'origin', cfg.repoUrl]);
    } catch {
      await runGit(['remote', 'add', 'origin', cfg.repoUrl]);
    }

    const pullUrl = buildAuthenticatedUrl(cfg.repoUrl, cfg.token);
    await runGit(['fetch', pullUrl, cfg.branch]);
    await runGit(['pull', '--ff-only', pullUrl, cfg.branch]);
    const out = logs.join('\n') || 'Download (pull) dari Git berhasil.';
    appendLauncherLog('GIT_DOWNLOAD', `Pull berhasil dari branch ${cfg.branch}`);
    return { ok: true, output: out };
  } catch (err: any) {
    const detail = maskSecrets([err.stdout, err.stderr, err.message].filter(Boolean).join('\n'));
    appendLauncherLog('GIT_DOWNLOAD_ERR', detail.slice(0, 300));
    return { ok: false, output: detail || 'Gagal download dari Git.' };
  }
}
