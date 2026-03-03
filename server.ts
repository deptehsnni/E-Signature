import express from "express";
import { createServer as createViteServer } from "vite";
import db from "./db.ts";
import crypto from "crypto";
import { v4 as uuidv4 } from "uuid";
import path from "path";
import { fileURLToPath } from "url";
import axios from "axios";
import fs from "fs";
import archiver from "archiver";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const SECRET_SALT = "EHS_PT_NNI";

async function startServer() {
  const app = express();
  app.use(express.json());
  const PORT = 3000;

  // --- AUTH ROUTES ---
  app.post("/api/auth/login", (req, res) => {
    const { id_karyawan, password } = req.body;
    const hash = crypto.createHash('sha256').update(password).digest('hex');
    
    const user = db.prepare('SELECT * FROM users WHERE id_karyawan = ? AND password_hash = ?').get(id_karyawan, hash);
    
    if (!user) {
      return res.status(401).json({ error: "ID atau Password salah" });
    }
    
    if (user.status !== 'Active' && id_karyawan.toLowerCase() !== 'admin') {
      return res.status(403).json({ error: "Akun Anda masih dalam status Pending. Silakan hubungi Admin." });
    }
    
    res.json(user);
  });

  app.post("/api/auth/forgot-password", (req, res) => {
    const { id_karyawan } = req.body;
    const user = db.prepare('SELECT * FROM users WHERE id_karyawan = ?').get(id_karyawan);
    if (!user) return res.status(404).json({ error: "ID Karyawan tidak ditemukan" });
    
    db.prepare('UPDATE users SET reset_status = ? WHERE id_karyawan = ?').run('Requested', id_karyawan);
    res.json({ success: true });
  });

  app.get("/api/auth/check-reset-status/:id", (req, res) => {
    const user = db.prepare('SELECT reset_status FROM users WHERE id_karyawan = ?').get(req.params.id);
    if (!user) return res.status(404).json({ error: "User not found" });
    res.json({ reset_status: user.reset_status });
  });

  app.post("/api/auth/reset-password", (req, res) => {
    const { id_karyawan, new_password } = req.body;
    const user = db.prepare('SELECT reset_status FROM users WHERE id_karyawan = ?').get(id_karyawan);
    
    if (!user || user.reset_status !== 'Approved') {
      return res.status(403).json({ error: "Permintaan reset belum disetujui oleh Admin" });
    }
    
    const hash = crypto.createHash('sha256').update(new_password).digest('hex');
    db.prepare('UPDATE users SET password_hash = ?, reset_status = ? WHERE id_karyawan = ?')
      .run(hash, 'None', id_karyawan);
    
    res.json({ success: true });
  });

  app.post("/api/auth/register", (req, res) => {
    const { id_karyawan, nama_lengkap, jabatan, password } = req.body;
    const hash = crypto.createHash('sha256').update(password).digest('hex');
    
    try {
      db.prepare('INSERT INTO users (id_karyawan, nama_lengkap, jabatan, password_hash, status) VALUES (?, ?, ?, ?, ?)')
        .run(id_karyawan, nama_lengkap, jabatan, hash, 'Pending');
      res.json({ success: true });
    } catch (e) {
      res.status(400).json({ error: "ID Karyawan sudah terdaftar" });
    }
  });

  // --- ADMIN ROUTES ---
  app.get("/api/admin/all-signatures", (req, res) => {
    const sigs = db.prepare('SELECT * FROM log_signatures ORDER BY waktu_ttd DESC').all();
    res.json(sigs);
  });

  app.get("/api/admin/pending-users", (req, res) => {
    const users = db.prepare('SELECT * FROM users WHERE status = ?').all('Pending');
    res.json(users);
  });

  app.get("/api/admin/reset-requests", (req, res) => {
    const users = db.prepare('SELECT * FROM users WHERE reset_status = ?').all('Requested');
    res.json(users);
  });

  app.post("/api/admin/approve-user", (req, res) => {
    const { id_karyawan } = req.body;
    db.prepare('UPDATE users SET status = ? WHERE id_karyawan = ?').run('Active', id_karyawan);
    res.json({ success: true });
  });

  app.post("/api/admin/approve-reset", (req, res) => {
    const { id_karyawan } = req.body;
    db.prepare('UPDATE users SET reset_status = ? WHERE id_karyawan = ?').run('Approved', id_karyawan);
    res.json({ success: true });
  });

  // --- PROFILE ROUTES ---
  app.post("/api/profile/update", (req, res) => {
    const { id_karyawan, nama_lengkap, jabatan, qr_logo } = req.body;
    db.prepare('UPDATE users SET nama_lengkap = ?, jabatan = ?, qr_logo = ? WHERE id_karyawan = ?')
      .run(nama_lengkap, jabatan, qr_logo || null, id_karyawan);
    res.json({ success: true });
  });

  const DEFAULT_LOGO_URL = "https://img.icons8.com/color/96/shield-check.png";

  app.get("/api/default-logo", (req, res) => {
    res.redirect(DEFAULT_LOGO_URL);
  });

  app.get("/api/user/:id/logo", (req, res) => {
    // Return default logo for everyone now
    res.redirect('/api/default-logo');
  });

  app.post("/api/profile/change-password", (req, res) => {
    const { id_karyawan, old_password, new_password } = req.body;
    
    // Verify old password
    const oldHash = crypto.createHash('sha256').update(old_password).digest('hex');
    const user = db.prepare('SELECT * FROM users WHERE id_karyawan = ? AND password_hash = ?').get(id_karyawan, oldHash);
    
    if (!user) {
      return res.status(401).json({ error: "Password lama salah" });
    }
    
    const newHash = crypto.createHash('sha256').update(new_password).digest('hex');
    db.prepare('UPDATE users SET password_hash = ? WHERE id_karyawan = ?').run(newHash, id_karyawan);
    
    res.json({ success: true });
  });

  // --- SIGNATURE ROUTES ---
  app.post("/api/signatures/create", (req, res) => {
    const { id_karyawan, password, jenis_dokumen, nomor_dokumen } = req.body;
    
    // Verify password again
    const passHash = crypto.createHash('sha256').update(password).digest('hex');
    const user = db.prepare('SELECT * FROM users WHERE id_karyawan = ? AND password_hash = ?').get(id_karyawan, passHash);
    
    if (!user) {
      return res.status(401).json({ error: "Konfirmasi password gagal" });
    }

    const waktu_ttd = new Date().toISOString();
    const signature_id = uuidv4();
    
    // Logic Keamanan: ID_Karyawan + Nama_Karyawan + Jenis_Dokumen + Nomor_Dokumen + Waktu_TTD + Secret_Salt
    const rawData = `${id_karyawan}${user.nama_lengkap}${jenis_dokumen}${nomor_dokumen}${waktu_ttd}${SECRET_SALT}`;
    const hash_code = crypto.createHash('sha256').update(rawData).digest('hex');
    
    // QR Link points to the verification page
    // Use dynamic origin from headers to support both Dev and Shared environments
    const appUrl = (process.env.APP_URL || `${req.protocol}://${req.get('host')}`).replace(/\/$/, '');
    const verificationUrl = `${appUrl}/?verify=${hash_code}`;
    const qr_link = `https://quickchart.io/qr?text=${encodeURIComponent(verificationUrl)}&ecLevel=M&size=300`;

    db.prepare(`
      INSERT INTO log_signatures (signature_id, id_karyawan, nama_karyawan, jenis_dokumen, nomor_dokumen, waktu_ttd, hash_code, qr_link)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?)
    `).run(signature_id, id_karyawan, user.nama_lengkap, jenis_dokumen, nomor_dokumen, waktu_ttd, hash_code, qr_link);

    res.json({ success: true, signature_id, hash_code, qr_link });
  });

  app.post("/api/admin/bulk-generate", async (req, res) => {
    const { id_karyawan, nama_dokumen, start_num, end_num, static_part } = req.body;
    
    // Basic admin check
    if (id_karyawan.toLowerCase() !== 'admin') {
      return res.status(403).json({ error: "Unauthorized" });
    }

    const user = db.prepare('SELECT * FROM users WHERE id_karyawan = ?').get(id_karyawan);
    if (!user) return res.status(404).json({ error: "User not found" });

    const start = parseInt(start_num);
    const end = parseInt(end_num);
    
    if (isNaN(start) || isNaN(end) || start > end) {
      return res.status(400).json({ error: "Range nomor tidak valid" });
    }

    if (end - start > 100) {
      return res.status(400).json({ error: "Maksimal 100 dokumen sekaligus" });
    }

    const padding = start_num.length;
    const appUrl = (process.env.APP_URL || `${req.protocol}://${req.get('host')}`).replace(/\/$/, '');
    const archive = archiver('zip', { zlib: { level: 9 } });
    res.attachment(`Bulk_QR_${Date.now()}.zip`);
    archive.pipe(res);

    try {
      for (let i = start; i <= end; i++) {
        const dynamicPart = i.toString().padStart(padding, '0');
        const nomor_dokumen = `${dynamicPart}${static_part}`;
        const waktu_ttd = new Date().toISOString();
        const signature_id = uuidv4();
        
        const rawData = `${id_karyawan}${user.nama_lengkap}${nama_dokumen}${nomor_dokumen}${waktu_ttd}${SECRET_SALT}`;
        const hash_code = crypto.createHash('sha256').update(rawData).digest('hex');
        
        const verificationUrl = `${appUrl}/?verify=${hash_code}`;
        const qr_link = `https://quickchart.io/qr?text=${encodeURIComponent(verificationUrl)}&ecLevel=M&size=300`;

        // Save to DB
        db.prepare(`
          INSERT INTO log_signatures (signature_id, id_karyawan, nama_karyawan, jenis_dokumen, nomor_dokumen, waktu_ttd, hash_code, qr_link)
          VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        `).run(signature_id, id_karyawan, user.nama_lengkap, nama_dokumen, nomor_dokumen, waktu_ttd, hash_code, qr_link);

        // Download QR Image
        let response;
        const axiosConfig = { responseType: 'arraybuffer' as const, timeout: 15000 };
        try {
          const u = new URL(qr_link);
          response = await axios.get(u.origin + u.pathname, { ...axiosConfig, params: Object.fromEntries(u.searchParams) });
        } catch (e) {
          console.error(`Bulk QR failed for ${nomor_dokumen}:`, e.message);
          // Try a fallback provider if QuickChart fails
          const u = new URL(qr_link);
          const text = u.searchParams.get('text') || '';
          const secondaryUrl = `https://api.qrserver.com/v1/create-qr-code/?data=${encodeURIComponent(text)}&size=300x300`;
          response = await axios.get(secondaryUrl, axiosConfig);
        }
        archive.append(Buffer.from(response.data), { name: `QR_${nomor_dokumen.replace(/[\/\\?%*:|"<>]/g, '_')}.png` });
      }
      
      await archive.finalize();
    } catch (error) {
      console.error("Bulk generate error:", error);
      if (!res.headersSent) {
        res.status(500).json({ error: "Gagal generate bulk QR" });
      }
    }
  });

  app.get("/api/proxy-qr", async (req, res) => {
    const { url, filename } = req.query;
    if (!url || typeof url !== 'string') return res.status(400).send("URL required");
    
    const downloadName = filename ? `${filename}.png` : 'qr-code.png';
    
    try {
      console.log(`Proxying QR request for URL: ${url}`);
      let response;
      const axiosConfig = { 
        responseType: 'arraybuffer' as const,
        timeout: 15000,
        headers: {
          'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'
        }
      };

      try {
        const u = new URL(url);
        response = await axios.get(u.origin + u.pathname, {
          ...axiosConfig,
          params: Object.fromEntries(u.searchParams)
        });
      } catch (innerError: any) {
        console.warn("QR request failed, trying secondary provider...", innerError.message);
        const u = new URL(url);
        const text = u.searchParams.get('text') || '';
        const secondaryUrl = `https://api.qrserver.com/v1/create-qr-code/?data=${encodeURIComponent(text)}&size=300x300`;
        response = await axios.get(secondaryUrl, axiosConfig);
      }
      
      res.setHeader('Content-Type', 'image/png');
      res.setHeader('Content-Disposition', `attachment; filename="${downloadName}"`);
      res.send(Buffer.from(response.data));
    } catch (e: any) {
      console.error("Proxy QR Error Final:", e.message);
      res.status(500).send("Failed to fetch QR");
    }
  });

  app.get("/api/signatures/user/:id", (req, res) => {
    const sigs = db.prepare('SELECT * FROM log_signatures WHERE id_karyawan = ? ORDER BY waktu_ttd DESC').all(req.params.id);
    res.json(sigs);
  });

  app.delete("/api/signatures/:id", (req, res) => {
    const { id_karyawan } = req.body;
    console.log(`Delete request for ${req.params.id} from user ${id_karyawan}`);
    const sig = db.prepare('SELECT * FROM log_signatures WHERE signature_id = ?').get(req.params.id);
    
    if (!sig) {
      console.log("Signature not found");
      return res.status(404).json({ error: "Data tidak ditemukan" });
    }
    
    if (sig.id_karyawan !== id_karyawan && id_karyawan.toLowerCase() !== 'admin') {
      console.log(`Access denied: sig.id_karyawan=${sig.id_karyawan}, req.id_karyawan=${id_karyawan}`);
      return res.status(403).json({ error: "Anda tidak memiliki akses" });
    }

    db.prepare('DELETE FROM log_signatures WHERE signature_id = ?').run(req.params.id);
    console.log("Signature deleted successfully");
    res.json({ success: true });
  });

  // --- VERIFICATION ROUTE (PUBLIC) ---
  app.get("/api/verify/:hash", (req, res) => {
    const sig = db.prepare(`
      SELECT s.*, u.jabatan 
      FROM log_signatures s 
      JOIN users u ON s.id_karyawan = u.id_karyawan 
      WHERE s.hash_code = ?
    `).get(req.params.hash);

    if (sig) {
      res.json({ valid: true, data: sig });
    } else {
      res.json({ valid: false });
    }
  });

  // Vite middleware for development
  if (process.env.NODE_ENV !== "production") {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
    
    // Fallback to index.html for SPA routing in development
    app.get("*", async (req, res, next) => {
      const url = req.originalUrl;
      try {
        const templatePath = path.resolve(__dirname, "index.html");
        let template = fs.readFileSync(templatePath, "utf-8");
        template = await vite.transformIndexHtml(url, template);
        res.status(200).set({ 'Content-Type': 'text/html' }).end(template);
      } catch (e) {
        vite.ssrFixStacktrace(e as Error);
        next(e);
      }
    });
  } else {
    // Production: Serve static files from dist
    const distPath = path.join(__dirname, "dist");
    app.use(express.static(distPath));
    app.get("*", (req, res) => {
      res.sendFile(path.join(distPath, "index.html"));
    });
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running on http://localhost:${PORT}`);
  });
}

startServer();
