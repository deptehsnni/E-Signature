import Database from 'better-sqlite3';
import path from 'path';
import crypto from 'crypto';

const db = new Database('esignature.db');

// Initialize tables
db.exec(`
  CREATE TABLE IF NOT EXISTS users (
    id_karyawan TEXT PRIMARY KEY,
    nama_lengkap TEXT NOT NULL,
    jabatan TEXT NOT NULL,
    password_hash TEXT NOT NULL,
    status TEXT DEFAULT 'Pending',
    reset_status TEXT DEFAULT 'None',
    qr_logo TEXT
  );

  CREATE TABLE IF NOT EXISTS log_signatures (
    signature_id TEXT PRIMARY KEY,
    id_karyawan TEXT NOT NULL,
    nama_karyawan TEXT NOT NULL,
    jenis_dokumen TEXT NOT NULL,
    nomor_dokumen TEXT NOT NULL,
    waktu_ttd DATETIME DEFAULT CURRENT_TIMESTAMP,
    hash_code TEXT NOT NULL,
    qr_link TEXT NOT NULL,
    FOREIGN KEY (id_karyawan) REFERENCES users(id_karyawan)
  );
`);

// Seed Admin
const adminId = 'Admin';
const adminPass = 'Admin99';
const adminHash = crypto.createHash('sha256').update(adminPass).digest('hex');

const checkAdmin = db.prepare('SELECT * FROM users WHERE id_karyawan = ?').get(adminId);
if (!checkAdmin) {
  db.prepare('INSERT INTO users (id_karyawan, nama_lengkap, jabatan, password_hash, status) VALUES (?, ?, ?, ?, ?)')
    .run(adminId, 'Administrator', 'System Admin', adminHash, 'Active');
}

export default db;
