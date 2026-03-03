/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useEffect } from 'react';
import { 
  ShieldCheck, 
  User, 
  IdCard,
  FileText, 
  History, 
  QrCode, 
  LogOut, 
  CheckCircle2, 
  XCircle, 
  Plus, 
  UserPlus,
  Lock,
  Menu,
  X,
  Camera,
  Upload,
  Search,
  ChevronRight,
  Download,
  Settings,
  Shield,
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { cn, formatDate } from './lib/utils';
import * as XLSX from 'xlsx';
import jsQR from 'jsqr';

// --- Types ---
interface UserData {
  id_karyawan: string;
  nama_lengkap: string;
  jabatan: string;
  status: string;
}

interface Signature {
  signature_id: string;
  id_karyawan: string;
  nama_karyawan: string;
  jenis_dokumen: string;
  nomor_dokumen: string;
  waktu_ttd: string;
  hash_code: string;
  qr_link: string;
  jabatan?: string;
}

// --- Components ---

const Button = React.forwardRef<HTMLButtonElement, React.ButtonHTMLAttributes<HTMLButtonElement> & { variant?: 'primary' | 'secondary' | 'danger' | 'ghost' }>(
  ({ className, variant = 'primary', ...props }, ref) => {
    const variants = {
      primary: 'bg-indigo-600 text-white hover:bg-indigo-700 shadow-sm',
      secondary: 'bg-white text-gray-900 border border-gray-200 hover:bg-gray-50 shadow-sm',
      danger: 'bg-red-600 text-white hover:bg-red-700 shadow-sm',
      ghost: 'bg-transparent text-gray-600 hover:bg-gray-100',
    };
    return (
      <button
        ref={ref}
        className={cn(
          'inline-flex items-center justify-center rounded-lg px-4 py-2 text-sm font-medium transition-colors disabled:opacity-50 disabled:cursor-not-allowed',
          variants[variant],
          className
        )}
        {...props}
      />
    );
  }
);

const Input = React.forwardRef<HTMLInputElement, React.InputHTMLAttributes<HTMLInputElement>>(
  ({ className, ...props }, ref) => (
    <input
      ref={ref}
      className={cn(
        'flex h-10 w-full rounded-lg border border-gray-200 bg-white px-3 py-2 text-sm ring-offset-white file:border-0 file:bg-transparent file:text-sm file:font-medium placeholder:text-gray-500 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 focus-visible:ring-offset-2 disabled:cursor-not-allowed disabled:opacity-50',
        className
      )}
      {...props}
    />
  )
);

const Toast = ({ message, type, onClose }: { message: string; type: 'success' | 'error' | 'info'; onClose: () => void }) => {
  const icons = {
    success: <CheckCircle2 className="text-emerald-500" size={20} />,
    error: <XCircle className="text-red-500" size={20} />,
    info: <Shield className="text-indigo-500" size={20} />,
  };

  const bgColors = {
    success: 'bg-emerald-50 border-emerald-100',
    error: 'bg-red-50 border-red-100',
    info: 'bg-indigo-50 border-indigo-100',
  };

  return (
    <motion.div
      initial={{ opacity: 0, y: 50, scale: 0.9 }}
      animate={{ opacity: 1, y: 0, scale: 1 }}
      exit={{ opacity: 0, scale: 0.9 }}
      className={cn(
        "fixed bottom-6 right-6 z-[100] flex items-center gap-3 px-4 py-3 rounded-2xl border shadow-xl backdrop-blur-md",
        bgColors[type]
      )}
    >
      {icons[type]}
      <p className="text-sm font-bold text-gray-800">{message}</p>
      <button onClick={onClose} className="ml-2 text-gray-400 hover:text-gray-600">
        <X size={16} />
      </button>
    </motion.div>
  );
};

const VerificationResultDisplay = ({ result, onClear }: { result: { valid: boolean; data?: Signature }; onClear?: () => void }) => {
  if (!result.valid) {
    return (
      <div className="bg-red-50 border border-red-100 rounded-3xl p-8 text-center shadow-sm">
        <div className="inline-flex items-center justify-center w-20 h-20 rounded-full bg-red-100 text-red-500 mb-4">
          <XCircle size={48} />
        </div>
        <h3 className="text-xl font-bold text-red-700 uppercase tracking-tight">Data Tidak Valid</h3>
        <p className="text-sm text-red-600 mt-2 max-w-xs mx-auto">
          Hash tidak ditemukan dalam database kami atau data dokumen telah dimodifikasi secara ilegal.
        </p>
        {onClear && (
          <Button variant="ghost" className="mt-6 text-red-600 hover:bg-red-100" onClick={onClear}>
            Coba Lagi
          </Button>
        )}
      </div>
    );
  }

  const { data } = result;
  const handlePrint = () => {
    const printWindow = window.open('', '_blank');
    if (!printWindow) {
      alert("Silakan izinkan popup untuk mencetak sertifikat.");
      return;
    }

    // Get all styles from current document
    const styles = Array.from(document.styleSheets)
      .map(styleSheet => {
        try {
          return Array.from(styleSheet.cssRules)
            .map(rule => rule.cssText)
            .join('');
        } catch (e) {
          return '';
        }
      })
      .join('');

    // Clone the certificate content
    const content = document.getElementById('certificate-to-print');
    if (!content) return;

    printWindow.document.write(`
      <html>
        <head>
          <title>Sertifikat Digital - ${data?.nomor_dokumen}</title>
          <style>
            ${styles}
            body { background: white !important; padding: 40px !important; }
            .no-print { display: none !important; }
            .certificate-card { 
              box-shadow: none !important; 
              border: 2px solid #e2e8f0 !important;
              max-width: 800px;
              margin: 0 auto;
              background: white !important;
            }
          </style>
        </head>
        <body>
          <div class="certificate-card bg-white border-2 border-emerald-500/20 rounded-[2rem] p-8 overflow-hidden relative">
            ${content.innerHTML}
          </div>
          <script>
            window.onload = () => {
              setTimeout(() => {
                window.print();
                // window.close();
              }, 500);
            };
          </script>
        </body>
      </html>
    `);
    printWindow.document.close();
  };

  return (
    <div className="relative">
      <div id="certificate-to-print" className="bg-white border-2 border-emerald-500/20 rounded-[2rem] p-8 shadow-2xl shadow-emerald-500/5 overflow-hidden">
        {/* Professional Background Elements */}
        <div className="absolute top-0 right-0 -mr-16 -mt-16 w-64 h-64 bg-emerald-500/5 rounded-full blur-3xl pointer-events-none" />
        <div className="absolute bottom-0 left-0 -ml-16 -mb-16 w-64 h-64 bg-indigo-500/5 rounded-full blur-3xl pointer-events-none" />
        
        <div className="relative z-10">
          <div className="flex flex-col md:flex-row items-center gap-6 mb-8 pb-8 border-b border-gray-100">
            <div className="relative">
              <div className="w-24 h-24 rounded-full bg-emerald-50 flex items-center justify-center text-emerald-600 shadow-inner">
                <CheckCircle2 size={48} />
              </div>
              <div className="absolute -bottom-2 -right-2 bg-white rounded-full p-1 shadow-md">
                <ShieldCheck size={24} className="text-indigo-600" />
              </div>
            </div>
            <div className="text-center md:text-left">
              <div className="inline-block px-3 py-1 rounded-full bg-emerald-100 text-emerald-700 text-[10px] font-bold uppercase tracking-widest mb-2">
                Dokumen Otentik
              </div>
              <h3 className="text-2xl font-black text-gray-900 tracking-tight">TERVERIFIKASI</h3>
              <p className="text-gray-500 text-sm">Dokumen ini sah dan terdaftar secara resmi</p>
            </div>
          </div>

          <div className="grid grid-cols-1 md:grid-cols-2 gap-y-8 gap-x-12">
            <div className="space-y-1">
              <label className="text-[10px] font-bold text-gray-400 uppercase tracking-wider flex items-center gap-1.5">
                <User size={12} className="text-indigo-500" /> Penandatangan
              </label>
              <p className="text-lg font-bold text-gray-900 leading-tight">{data?.nama_karyawan}</p>
              <p className="text-sm text-gray-500 font-medium">{data?.jabatan}</p>
            </div>

            <div className="space-y-1">
              <label className="text-[10px] font-bold text-gray-400 uppercase tracking-wider flex items-center gap-1.5">
                <IdCard size={12} className="text-indigo-500" /> ID Karyawan
              </label>
              <p className="text-lg font-bold text-gray-900 leading-tight">{data?.id_karyawan}</p>
              <p className="text-xs text-gray-500 font-medium">Identitas Terverifikasi</p>
            </div>

            <div className="space-y-1">
              <label className="text-[10px] font-bold text-gray-400 uppercase tracking-wider flex items-center gap-1.5">
                <FileText size={12} className="text-indigo-500" /> Jenis Dokumen
              </label>
              <p className="text-lg font-bold text-gray-900 leading-tight">{data?.jenis_dokumen}</p>
              <p className="text-xs text-gray-500 font-medium">Rekaman Resmi</p>
            </div>

            <div className="space-y-1">
              <label className="text-[10px] font-bold text-gray-400 uppercase tracking-wider flex items-center gap-1.5">
                <Lock size={12} className="text-indigo-500" /> Nomor Dokumen
              </label>
              <p className="text-base font-bold text-gray-900 font-mono tracking-tight">{data?.nomor_dokumen}</p>
            </div>

            <div className="space-y-1">
              <label className="text-[10px] font-bold text-gray-400 uppercase tracking-wider flex items-center gap-1.5">
                <History size={12} className="text-indigo-500" /> Tanggal TTD
              </label>
              <p className="text-base font-bold text-gray-900">{formatDate(data?.waktu_ttd || '')}</p>
            </div>

            <div className="md:col-span-2 pt-4">
              <div className="p-4 rounded-2xl bg-gray-50 border border-gray-100">
                <label className="text-[10px] font-bold text-gray-400 uppercase tracking-wider mb-2 block">Sidik Jari Digital SHA-256</label>
                <p className="text-[10px] font-mono text-gray-500 break-all bg-white p-2 rounded-lg border border-gray-100 shadow-sm">
                  {data?.hash_code ? `${data.hash_code.slice(0, -3)}***` : ''}
                </p>
              </div>
            </div>
          </div>

          <div className="mt-10 flex flex-col sm:flex-row gap-3 no-print">
            <Button className="flex-1 py-6 rounded-2xl shadow-lg shadow-indigo-100" onClick={handlePrint}>
              <Download size={18} className="mr-2" /> Cetak Sertifikat
            </Button>
            {onClear && (
              <Button variant="ghost" className="flex-1 py-6 rounded-2xl hover:bg-gray-100" onClick={onClear}>
                Verifikasi Lainnya
              </Button>
            )}
          </div>
        </div>
      </div>
      
      {/* Decorative Seal */}
      <div className="absolute -bottom-6 -right-6 w-32 h-32 opacity-10 pointer-events-none rotate-12">
        <ShieldCheck size={128} />
      </div>
    </div>
  );
};

const Card = ({ children, className, ...props }: { children: React.ReactNode; className?: string; [key: string]: any }) => (
  <div className={cn('bg-white rounded-2xl border border-gray-100 shadow-sm overflow-hidden', className)} {...props}>
    {children}
  </div>
);

// --- Main App ---

export default function App() {
  const [toast, setToast] = useState<{ message: string; type: 'success' | 'error' | 'info' } | null>(null);

  const showToast = (message: string, type: 'success' | 'error' | 'info' = 'info') => {
    setToast({ message, type });
    setTimeout(() => setToast(null), 3000);
  };

  const [user, setUser] = useState<UserData | null>(null);
  const [view, setView] = useState<'login' | 'register' | 'dashboard' | 'admin' | 'verify' | 'forgot-password'>(() => {
    if (typeof window !== 'undefined') {
      const params = new URLSearchParams(window.location.search);
      if (params.has('verify') || window.location.pathname.startsWith('/verify/')) {
        return 'verify';
      }
    }
    return 'login';
  });
  const [dashboardPage, setDashboardPage] = useState<'home' | 'sign' | 'database' | 'verify' | 'settings'>('home');
  const [adminPage, setAdminPage] = useState<'home' | 'bulk' | 'users' | 'security' | 'database' | 'verify'>('home');
  const [dbFilter, setDbFilter] = useState<'all' | 'admin' | 'user'>('all');
  const [settingsPage, setSettingsPage] = useState<'profile' | 'privacy'>('profile');
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [signatures, setSignatures] = useState<Signature[]>([]);
  const [searchTerm, setSearchTerm] = useState('');
  const [verificationResult, setVerificationResult] = useState<{ valid: boolean; data?: Signature } | null>(null);
  
  // Forms
  const [loginForm, setLoginForm] = useState({ id: '', password: '' });
  const [regForm, setRegForm] = useState({ id: '', name: '', role: '', password: '' });
  const [sigForm, setSigForm] = useState({ type: '', number: '', password: '' });
  const [bulkForm, setBulkForm] = useState({ name: '', start: '', end: '', static: '' });
  const [profileForm, setProfileForm] = useState({ name: '', role: '' });
  const [changePasswordForm, setChangePasswordForm] = useState({ oldPassword: '', newPassword: '', confirmPassword: '' });
  const [confirmModal, setConfirmModal] = useState<{
    show: boolean;
    title: string;
    message: string;
    action: () => void;
    type: 'danger' | 'primary' | 'success';
  }>({
    show: false,
    title: '',
    message: '',
    action: () => {},
    type: 'primary'
  });
  const [verifyHash, setVerifyHash] = useState('');
  const [isScanning, setIsScanning] = useState(false);
  const isScanningRef = React.useRef(false);
  const videoRef = React.useRef<HTMLVideoElement>(null);
  const canvasRef = React.useRef<HTMLCanvasElement>(null);
  const fileInputRef = React.useRef<HTMLInputElement>(null);
  const [forgotId, setForgotId] = useState('');
  const [newPassword, setNewPassword] = useState('');
  const [resetStatus, setResetStatus] = useState<'None' | 'Requested' | 'Approved'>('None');

  function PendingUsersList() {
    const [pending, setPending] = useState<UserData[]>([]);

    const fetchPending = async () => {
      try {
        const res = await fetch('/api/admin/pending-users');
        const data = await res.json();
        setPending(data);
      } catch (e) {
        showToast("Gagal mengambil data pending", "error");
      }
    };

    useEffect(() => {
      fetchPending();
    }, []);

    const approve = async (id: string) => {
      try {
        const res = await fetch('/api/admin/approve-user', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ id_karyawan: id })
        });
        if (res.ok) {
          showToast("User berhasil disetujui", "success");
          fetchPending();
        } else {
          showToast("Gagal menyetujui user", "error");
        }
      } catch (e) {
        showToast("Terjadi kesalahan koneksi", "error");
      }
    };

    return (
      <div className="space-y-4">
        {pending.length === 0 ? (
          <Card className="p-8 text-center text-gray-400 text-sm italic">
            Tidak ada permintaan akun baru.
          </Card>
        ) : (
          pending.map(u => (
            <Card key={u.id_karyawan} className="p-4 flex items-center justify-between bg-white border border-gray-100">
              <div>
                <h3 className="font-bold text-gray-900 text-sm">{u.nama_lengkap}</h3>
                <p className="text-xs text-gray-500">{u.jabatan} • ID: {u.id_karyawan}</p>
              </div>
              <Button onClick={() => approve(u.id_karyawan)} className="text-xs px-3 py-1">Setujui</Button>
            </Card>
          ))
        )}
      </div>
    );
  }

  function ResetRequestsList() {
    const [requests, setRequests] = useState<UserData[]>([]);

    const fetchRequests = async () => {
      try {
        const res = await fetch('/api/admin/reset-requests');
        const data = await res.json();
        setRequests(data);
      } catch (e) {
        showToast("Gagal mengambil data reset", "error");
      }
    };

    useEffect(() => {
      fetchRequests();
    }, []);

    const approveReset = async (id: string) => {
      try {
        const res = await fetch('/api/admin/approve-reset', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ id_karyawan: id })
        });
        if (res.ok) {
          showToast("Reset password disetujui", "success");
          fetchRequests();
        } else {
          showToast("Gagal menyetujui reset", "error");
        }
      } catch (e) {
        showToast("Terjadi kesalahan koneksi", "error");
      }
    };

    return (
      <div className="space-y-4">
        {requests.length === 0 ? (
          <Card className="p-8 text-center text-gray-400 text-sm italic">
            Tidak ada permintaan reset password.
          </Card>
        ) : (
          requests.map(u => (
            <Card key={u.id_karyawan} className="p-4 flex items-center justify-between bg-white border border-gray-100">
              <div>
                <h3 className="font-bold text-gray-900 text-sm">{u.nama_lengkap}</h3>
                <p className="text-xs text-gray-500">ID: {u.id_karyawan}</p>
              </div>
              <Button onClick={() => approveReset(u.id_karyawan)} className="text-xs px-3 py-1 bg-orange-600 hover:bg-orange-700">Izinkan Reset</Button>
            </Card>
          ))
        )}
      </div>
    );
  }

  useEffect(() => {
    const params = new URLSearchParams(window.location.search);
    const verifyParam = params.get('verify');
    if (verifyParam) {
      handleVerify(verifyParam);
      return;
    }

    const path = window.location.pathname;
    if (path.startsWith('/verify/')) {
      const hash = path.split('/')[2];
      if (hash) {
        handleVerify(hash);
      }
    }
  }, []);

  useEffect(() => {
    if (user) {
      fetchSignatures();
      setProfileForm({ name: user.nama_lengkap, role: user.jabatan });
    }
  }, [user]);

  useEffect(() => {
    if (user?.id_karyawan.toLowerCase() === 'admin' && (adminPage === 'database' || dashboardPage === 'database')) {
      fetchAllSignatures();
    } else if (user) {
      fetchSignatures();
    }
  }, [adminPage, dashboardPage, user]);

  const fetchSignatures = async () => {
    if (!user) return;
    console.log("Fetching signatures for:", user.id_karyawan);
    try {
      const res = await fetch(`/api/signatures/user/${user.id_karyawan}`);
      const data = await res.json();
      console.log("Signatures fetched:", data.length);
      setSignatures(data);
    } catch (e) {
      console.error("Failed to fetch signatures", e);
    }
  };

  const fetchAllSignatures = async () => {
    if (!user || user.id_karyawan.toLowerCase() !== 'admin') return;
    try {
      const res = await fetch('/api/admin/all-signatures');
      const data = await res.json();
      setSignatures(data);
    } catch (e) {
      console.error("Failed to fetch all signatures", e);
    }
  };

  useEffect(() => {
    if (dashboardPage !== 'verify') {
      stopScanning();
    }
    return () => stopScanning();
  }, [dashboardPage]);

  const handleLogin = async (e: React.FormEvent) => {
    e.preventDefault();
    setLoading(true);
    setError(null);
    try {
      const res = await fetch('/api/auth/login', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ id_karyawan: loginForm.id, password: loginForm.password })
      });
      const data = await res.json();
      if (res.ok) {
        setUser(data);
        showToast(`Selamat datang, ${data.nama_lengkap}!`, "success");
        if (loginForm.id.toLowerCase() === 'admin') {
          setView('admin');
        } else {
          setView('dashboard');
        }
      } else {
        setError(data.error || "Login gagal");
        showToast(data.error || "Login gagal", "error");
      }
    } catch (e) {
      setError("Terjadi kesalahan koneksi");
      showToast("Terjadi kesalahan koneksi ke server", "error");
    } finally {
      setLoading(false);
    }
  };

  const handleForgotPassword = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!forgotId) {
      showToast("Masukkan ID Karyawan", "error");
      return;
    }
    setLoading(true);
    setError(null);
    try {
      const res = await fetch('/api/auth/forgot-password', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ id_karyawan: forgotId })
      });
      if (res.ok) {
        setResetStatus('Requested');
        showToast("Permintaan reset password telah dikirim ke Admin", "info");
      } else {
        const data = await res.json();
        setError(data.error);
        showToast(data.error, "error");
      }
    } catch (e) {
      setError("Gagal mengirim permintaan");
      showToast("Gagal mengirim permintaan reset", "error");
    } finally {
      setLoading(false);
    }
  };

  const checkResetStatus = async () => {
    if (!forgotId) {
      showToast("Masukkan ID Karyawan terlebih dahulu", "info");
      return;
    }
    try {
      const res = await fetch(`/api/auth/check-reset-status/${forgotId}`);
      const data = await res.json();
      setResetStatus(data.reset_status);
      if (data.reset_status === 'Approved') {
        showToast("Admin telah menyetujui reset password", "success");
      } else if (data.reset_status === 'Requested') {
        showToast("Permintaan masih menunggu persetujuan Admin", "info");
      } else {
        showToast("Belum ada permintaan reset untuk ID ini", "info");
      }
    } catch (e) {
      showToast("Gagal mengecek status reset", "error");
    }
  };

  const handleResetPassword = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!newPassword) {
      showToast("Masukkan password baru", "error");
      return;
    }
    setLoading(true);
    try {
      const res = await fetch('/api/auth/reset-password', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ id_karyawan: forgotId, new_password: newPassword })
      });
      if (res.ok) {
        showToast("Password berhasil diperbarui! Silakan login.", "success");
        setView('login');
        setForgotId('');
        setNewPassword('');
        setResetStatus('None');
      } else {
        const data = await res.json();
        showToast(data.error, "error");
      }
    } catch (e) {
      showToast("Gagal mereset password", "error");
    } finally {
      setLoading(false);
    }
  };

  const handleRegister = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!regForm.id || !regForm.name || !regForm.role || !regForm.password) {
      showToast("Semua field registrasi harus diisi", "error");
      return;
    }
    setLoading(true);
    setError(null);
    try {
      const res = await fetch('/api/auth/register', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          id_karyawan: regForm.id,
          nama_lengkap: regForm.name,
          jabatan: regForm.role,
          password: regForm.password
        })
      });
      const data = await res.json();
      if (res.ok) {
        showToast("Registrasi berhasil! Menunggu persetujuan Admin.", "success");
        setView('login');
      } else {
        setError(data.error || "Registrasi gagal");
        showToast(data.error || "Registrasi gagal", "error");
      }
    } catch (e) {
      setError("Terjadi kesalahan koneksi");
      showToast("Terjadi kesalahan koneksi saat registrasi", "error");
    } finally {
      setLoading(false);
    }
  };

  const handleCreateSignature = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!user) return;
    
    if (!sigForm.type || !sigForm.number || !sigForm.password) {
      showToast("Semua field harus diisi", "error");
      return;
    }

    setLoading(true);
    setError(null);
    try {
      const res = await fetch('/api/signatures/create', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          id_karyawan: user.id_karyawan,
          password: sigForm.password,
          jenis_dokumen: sigForm.type,
          nomor_dokumen: sigForm.number
        })
      });
      const data = await res.json();
      if (res.ok) {
        setSigForm({ type: '', number: '', password: '' });
        fetchSignatures();
        setDashboardPage('database');
        showToast("Tanda tangan digital berhasil dibuat!", "success");
      } else {
        setError(data.error || "Gagal membuat tanda tangan");
        showToast(data.error || "Gagal membuat tanda tangan", "error");
      }
    } catch (e) {
      setError("Terjadi kesalahan koneksi");
      showToast("Terjadi kesalahan koneksi ke server", "error");
    } finally {
      setLoading(false);
    }
  };

  const handleBulkGenerate = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!user || user.id_karyawan.toLowerCase() !== 'admin') return;
    
    if (!bulkForm.name || !bulkForm.start || !bulkForm.end) {
      showToast("Nama dokumen, nomor awal, dan nomor akhir harus diisi", "error");
      return;
    }

    const start = parseInt(bulkForm.start);
    const end = parseInt(bulkForm.end);

    if (isNaN(start) || isNaN(end) || start > end) {
      showToast("Range nomor tidak valid", "error");
      return;
    }

    if (end - start > 100) {
      showToast("Maksimal 100 dokumen sekaligus", "error");
      return;
    }

    setLoading(true);
    try {
      const res = await fetch('/api/admin/bulk-generate', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          id_karyawan: user.id_karyawan,
          nama_dokumen: bulkForm.name,
          start_num: bulkForm.start,
          end_num: bulkForm.end,
          static_part: bulkForm.static
        })
      });

      if (res.ok) {
        const blob = await res.blob();
        const url = window.URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = `Bulk_QR_${bulkForm.name.replace(/\s+/g, '_')}.zip`;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        window.URL.revokeObjectURL(url);
        setBulkForm({ name: '', start: '', end: '', static: '' });
        showToast("Bulk QR berhasil digenerate dan didownload!", "success");
      } else {
        const data = await res.json();
        showToast(data.error || "Gagal generate bulk QR", "error");
      }
    } catch (e) {
      showToast("Terjadi kesalahan koneksi saat generate bulk QR", "error");
    } finally {
      setLoading(false);
    }
  };

  const handleVerify = async (hash: string) => {
    if (!hash || hash.trim().length < 8) {
      showToast("Hash tidak valid atau terlalu pendek", "error");
      return;
    }

    setLoading(true);
    try {
      const res = await fetch(`/api/verify/${hash}`);
      const data = await res.json();
      if (data.valid) {
        setVerificationResult({ valid: true, data: data.data });
        showToast("Verifikasi Berhasil: Dokumen Valid", "success");
      } else {
        setVerificationResult({ valid: false });
        showToast("Verifikasi Gagal: Dokumen Tidak Ditemukan", "error");
      }
    } catch (e) {
      setVerificationResult({ valid: false });
      showToast("Gagal melakukan verifikasi. Cek koneksi Anda.", "error");
    } finally {
      setLoading(false);
    }
  };

  const getHashFromQR = (data: string) => {
    const trimmedData = data.trim();
    // Handle URL with query parameter ?verify=HASH
    if (trimmedData.includes('?verify=')) {
      const parts = trimmedData.split('?verify=');
      const hashPart = parts[parts.length - 1];
      return hashPart.split('&')[0].replace(/\/$/, ''); // Remove trailing slash
    }
    // Handle URL with path /verify/HASH (legacy or alternative)
    if (trimmedData.includes('/verify/')) {
      const parts = trimmedData.split('/verify/');
      const hashPart = parts[parts.length - 1];
      return hashPart.split('?')[0].split('#')[0].replace(/\/$/, ''); // Remove trailing slash
    }
    return trimmedData;
  };

  const processQRFile = (file: File) => {
    // Robust file validation
    if (!file.type.startsWith('image/')) {
      showToast("File harus berupa gambar (PNG, JPG, etc.)", "error");
      return;
    }

    if (file.size > 10 * 1024 * 1024) { // 10MB limit
      showToast("Ukuran file terlalu besar (maksimal 10MB)", "error");
      return;
    }

    const reader = new FileReader();
    reader.onerror = () => {
      showToast("Gagal membaca file gambar", "error");
    };

    reader.onload = (event) => {
      const img = new Image();
      img.onerror = () => {
        showToast("Gagal memproses gambar", "error");
      };

      img.onload = () => {
        try {
          const canvas = document.createElement('canvas');
          const context = canvas.getContext('2d');
          if (!context) {
            showToast("Gagal menginisialisasi canvas pemrosesan", "error");
            return;
          }
          canvas.width = img.width;
          canvas.height = img.height;
          context.drawImage(img, 0, 0);
          const imageData = context.getImageData(0, 0, canvas.width, canvas.height);
          const code = jsQR(imageData.data, imageData.width, imageData.height);
          if (code) {
            const hash = getHashFromQR(code.data);
            if (hash) {
              setVerifyHash(hash);
              handleVerify(hash);
            } else {
              showToast("QR Code valid tapi tidak berisi hash verifikasi yang dikenali", "error");
            }
          } else {
            showToast("QR Code tidak terdeteksi dalam gambar. Pastikan QR Code terlihat jelas.", "error");
          }
        } catch (err) {
          console.error("QR Processing Error:", err);
          showToast("Terjadi kesalahan saat memproses QR Code", "error");
        } finally {
          if (fileInputRef.current) fileInputRef.current.value = '';
        }
      };
      img.src = event.target?.result as string;
    };
    reader.readAsDataURL(file);
  };

  const handleUploadQR = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) processQRFile(file);
  };

  const [isOverDropZone, setIsOverDropZone] = useState(false);

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsOverDropZone(false);
    
    let file: File | null = null;
    
    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      file = e.dataTransfer.files[0];
    } else if (e.dataTransfer.items && e.dataTransfer.items.length > 0) {
      const item = e.dataTransfer.items[0];
      if (item.kind === 'file') {
        file = item.getAsFile();
      }
    }

    if (file && file.type.startsWith('image/')) {
      processQRFile(file);
    }
  };

  const handlePaste = (e: ClipboardEvent) => {
    if (dashboardPage !== 'verify' && view !== 'verify') return;
    const items = e.clipboardData?.items;
    if (!items) return;
    for (let i = 0; i < items.length; i++) {
      if (items[i].type.indexOf('image') !== -1) {
        const file = items[i].getAsFile();
        if (file) processQRFile(file);
        break;
      }
    }
  };

  useEffect(() => {
    window.addEventListener('paste', handlePaste);
    return () => window.removeEventListener('paste', handlePaste);
  }, [dashboardPage, view]);

  const startScanning = async () => {
    if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
      alert("Browser Anda tidak mendukung akses kamera atau tidak berada dalam konteks aman (HTTPS).");
      return;
    }

    setIsScanning(true);
    isScanningRef.current = true;
    
    try {
      let stream: MediaStream;
      try {
        // Try environment (back) camera first - best for QR scanning
        stream = await navigator.mediaDevices.getUserMedia({ 
          video: { facingMode: { ideal: 'environment' } } 
        });
      } catch (e) {
        // Fallback to any available camera (e.g., front camera on laptop)
        console.warn("Ideal environment camera not found, trying any camera...");
        stream = await navigator.mediaDevices.getUserMedia({ video: true });
      }

      if (videoRef.current) {
        videoRef.current.srcObject = stream;
        videoRef.current.setAttribute("playsinline", "true");
        videoRef.current.play();
        requestAnimationFrame(scanFrame);
      }
    } catch (err) {
      console.error("Camera error:", err);
      let msg = "Gagal mengakses kamera.";
      if (err instanceof Error) {
        if (err.name === 'NotAllowedError') msg = "Izin kamera ditolak. Silakan berikan izin di pengaturan browser.";
        else if (err.name === 'NotFoundError' || err.name === 'DevicesNotFoundError') msg = "Kamera tidak ditemukan pada perangkat ini.";
        else if (err.name === 'NotReadableError' || err.name === 'TrackStartError') msg = "Kamera sedang digunakan oleh aplikasi lain.";
        else if (err.name === 'OverconstrainedError') msg = "Kamera tidak mendukung spesifikasi yang diminta.";
      }
      alert(msg);
      setIsScanning(false);
      isScanningRef.current = false;
    }
  };

  const stopScanning = () => {
    setIsScanning(false);
    isScanningRef.current = false;
    if (videoRef.current && videoRef.current.srcObject) {
      const stream = videoRef.current.srcObject as MediaStream;
      stream.getTracks().forEach(track => track.stop());
      videoRef.current.srcObject = null;
    }
  };

  const scanFrame = () => {
    if (!isScanningRef.current) return;
    if (videoRef.current && videoRef.current.readyState === videoRef.current.HAVE_ENOUGH_DATA) {
      const canvas = canvasRef.current;
      const video = videoRef.current;
      if (canvas) {
        const context = canvas.getContext('2d');
        if (context) {
          canvas.height = video.videoHeight;
          canvas.width = video.videoWidth;
          context.drawImage(video, 0, 0, canvas.width, canvas.height);
          const imageData = context.getImageData(0, 0, canvas.width, canvas.height);
          const code = jsQR(imageData.data, imageData.width, imageData.height);
          if (code) {
            const hash = getHashFromQR(code.data);
            setVerifyHash(hash);
            handleVerify(hash);
            stopScanning();
            return;
          }
        }
      }
    }
    requestAnimationFrame(scanFrame);
  };

  const handleChangePassword = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!user) return;
    
    if (changePasswordForm.newPassword !== changePasswordForm.confirmPassword) {
      showToast("Konfirmasi password baru tidak cocok", "error");
      return;
    }

    setLoading(true);
    try {
      const res = await fetch('/api/profile/change-password', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          id_karyawan: user.id_karyawan,
          old_password: changePasswordForm.oldPassword,
          new_password: changePasswordForm.newPassword
        })
      });
      
      const data = await res.json();
      if (res.ok) {
        showToast("Password berhasil diubah", "success");
        setChangePasswordForm({ oldPassword: '', newPassword: '', confirmPassword: '' });
      } else {
        showToast(data.error || "Gagal mengubah password", "error");
      }
    } catch (e) {
      showToast("Terjadi kesalahan koneksi saat ubah password", "error");
    } finally {
      setLoading(false);
    }
  };

  const handleUpdateProfile = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!user) return;
    setLoading(true);
    try {
      const res = await fetch('/api/profile/update', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          id_karyawan: user.id_karyawan,
          nama_lengkap: profileForm.name,
          jabatan: profileForm.role
        })
      });
      if (res.ok) {
        setUser({ ...user, nama_lengkap: profileForm.name, jabatan: profileForm.role });
        showToast("Profil berhasil diperbarui", "success");
      } else {
        showToast("Gagal memperbarui profil", "error");
      }
    } catch (e) {
      showToast("Gagal memperbarui profil. Cek koneksi Anda.", "error");
    } finally {
      setLoading(false);
    }
  };

  const handleDeleteSignature = async (id: string) => {
    if (!user) {
      showToast("Sesi berakhir, silakan login kembali", "error");
      return;
    }
    
    setLoading(true);
    try {
      const res = await fetch(`/api/signatures/${id}`, {
        method: 'DELETE',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ id_karyawan: user.id_karyawan })
      });
      
      if (res.ok) {
        showToast("Data berhasil dihapus", "success");
        fetchSignatures();
      } else {
        const data = await res.json();
        showToast(data.error || "Gagal menghapus data", "error");
      }
    } catch (e) {
      showToast("Terjadi kesalahan saat menghapus data", "error");
    } finally {
      setLoading(false);
      setConfirmModal({ ...confirmModal, show: false });
    }
  };

  const downloadQR = async (url: string, filename: string) => {
    try {
      const proxyUrl = `/api/proxy-qr?url=${encodeURIComponent(url)}&filename=${encodeURIComponent(filename)}`;
      const response = await fetch(proxyUrl);
      if (!response.ok) throw new Error("Gagal mengunduh file");
      
      const blob = await response.blob();
      const blobUrl = window.URL.createObjectURL(blob);
      
      const link = document.createElement('a');
      link.href = blobUrl;
      link.download = `${filename}.png`;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      window.URL.revokeObjectURL(blobUrl);
      showToast("QR Code berhasil diunduh", "success");
    } catch (error) {
      showToast("Gagal mengunduh QR Code", "error");
    } finally {
      setConfirmModal({ ...confirmModal, show: false });
    }
  };

  const copyToClipboard = async (text: string) => {
    try {
      if (navigator.clipboard && navigator.clipboard.writeText) {
        await navigator.clipboard.writeText(text);
        showToast("Hash disalin ke clipboard!", "success");
      } else {
        const textArea = document.createElement("textarea");
        textArea.value = text;
        textArea.style.position = "fixed";
        textArea.style.left = "-9999px";
        textArea.style.top = "0";
        document.body.appendChild(textArea);
        textArea.focus();
        textArea.select();
        document.execCommand('copy');
        document.body.removeChild(textArea);
        showToast("Hash disalin ke clipboard!", "success");
      }
    } catch (err) {
      showToast("Gagal menyalin hash", "error");
    } finally {
      setConfirmModal({ ...confirmModal, show: false });
    }
  };

  const exportToExcel = () => {
    const dataToExport = filteredSignatures.map(sig => ({
      'ID Signature': sig.signature_id,
      'ID Karyawan': sig.id_karyawan,
      'Nama Karyawan': sig.nama_karyawan,
      'Jenis Dokumen': sig.jenis_dokumen,
      'Nomor Dokumen': sig.nomor_dokumen,
      'Waktu TTD': formatDate(sig.waktu_ttd),
      'Hash Code': sig.hash_code
    }));

    const worksheet = XLSX.utils.json_to_sheet(dataToExport);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Signatures");
    XLSX.writeFile(workbook, `Database_Dokumen_${user?.id_karyawan}.xlsx`);
  };

  const filteredSignatures = signatures.filter(sig => {
    const matchesSearch = 
      sig.jenis_dokumen.toLowerCase().includes(searchTerm.toLowerCase()) ||
      sig.nomor_dokumen.toLowerCase().includes(searchTerm.toLowerCase()) ||
      sig.hash_code.toLowerCase().includes(searchTerm.toLowerCase());
    
    if (!matchesSearch) return false;

    if (user?.id_karyawan.toLowerCase() === 'admin') {
      if (dbFilter === 'admin') return sig.id_karyawan.toLowerCase() === 'admin';
      if (dbFilter === 'user') return sig.id_karyawan.toLowerCase() !== 'admin';
    }
    
    return true;
  });

  const handleLogout = () => {
    setUser(null);
    setView('login');
    setDashboardPage('home');
    setVerificationResult(null);
    window.history.pushState({}, '', '/');
  };

  // --- Dashboard Pages (Render Functions) ---

  const renderHomePage = () => (
    <div className="space-y-8">
      <div className="bg-indigo-600 rounded-3xl p-8 text-white shadow-xl shadow-indigo-100 relative overflow-hidden">
        <div className="relative z-10">
          <h2 className="text-3xl font-bold mb-2">Halo, {user?.nama_lengkap}!</h2>
          <p className="opacity-80">Selamat datang di Sistem E-Signature QR. Apa yang ingin Anda lakukan hari ini?</p>
        </div>
        <div className="absolute top-0 right-0 -mr-16 -mt-16 w-64 h-64 bg-white/10 rounded-full blur-3xl"></div>
      </div>

      <div className="grid grid-cols-2 md:grid-cols-4 gap-4">
        {[
          { id: 'sign', label: 'Tanda Tangan', icon: <Plus size={28} />, color: 'bg-blue-500' },
          { id: 'database', label: 'Database', icon: <FileText size={28} />, color: 'bg-emerald-500' },
          { id: 'verify', label: 'Validasi QR', icon: <QrCode size={28} />, color: 'bg-purple-500' },
          { id: 'settings', label: 'Pengaturan', icon: <Settings size={28} />, color: 'bg-orange-500' },
        ].map((item) => (
          <button
            key={item.id}
            onClick={() => setDashboardPage(item.id as any)}
            className="group bg-white p-6 rounded-3xl border border-gray-100 shadow-sm hover:shadow-md transition-all text-center flex flex-col items-center gap-4"
          >
            <div className={cn("w-14 h-14 rounded-2xl flex items-center justify-center text-white shadow-lg transition-transform group-hover:scale-110", item.color)}>
              {item.icon}
            </div>
            <span className="font-bold text-gray-700">{item.label}</span>
          </button>
        ))}
      </div>

      <div className="space-y-4">
        <h3 className="font-bold text-gray-900 flex items-center gap-2">
          <History size={18} className="text-gray-400" />
          Aktivitas Terbaru
        </h3>
        <div className="space-y-3">
          {signatures.slice(0, 3).map(sig => (
            <div key={sig.signature_id} className="bg-white p-4 rounded-2xl border border-gray-100 flex items-center justify-between">
              <div className="flex items-center gap-3">
                <div className="w-10 h-10 rounded-xl bg-gray-50 flex items-center justify-center text-gray-400">
                  <FileText size={20} />
                </div>
                <div>
                  <p className="font-bold text-sm text-gray-900">{sig.jenis_dokumen}</p>
                  <p className="text-xs text-gray-500">{formatDate(sig.waktu_ttd)}</p>
                </div>
              </div>
              <div className="text-right">
                <span className="text-[10px] font-mono text-gray-400 block">{sig.nomor_dokumen}</span>
                <span className="text-[10px] text-emerald-600 font-bold uppercase">Verified</span>
              </div>
            </div>
          ))}
          {signatures.length === 0 && (
            <div className="text-center py-8 text-gray-400 text-sm italic">Belum ada aktivitas tanda tangan.</div>
          )}
          {signatures.length > 0 && (
            <button onClick={() => setDashboardPage('database')} className="w-full py-2 text-sm text-indigo-600 font-medium hover:underline">
              Lihat Semua Riwayat
            </button>
          )}
        </div>
      </div>
    </div>
  );

  const renderSignPage = () => (
    <div className="max-w-2xl mx-auto">
      <button onClick={() => setDashboardPage('home')} className="mb-6 text-sm text-gray-500 flex items-center gap-1 hover:text-indigo-600">
        <X size={16} /> Kembali ke Beranda
      </button>
      <Card className="p-8">
        <div className="flex items-center gap-3 mb-6 text-indigo-600">
          <div className="w-12 h-12 rounded-2xl bg-indigo-50 flex items-center justify-center">
            <Plus size={24} />
          </div>
          <div>
            <h2 className="text-xl font-bold">Buat Tanda Tangan Digital</h2>
            <p className="text-sm text-gray-500">Generate QR Code untuk dokumen baru</p>
          </div>
        </div>
        <form onSubmit={handleCreateSignature} className="space-y-6">
          <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
            <div>
              <label className="block text-xs font-semibold text-gray-500 uppercase mb-2">Jenis Dokumen</label>
              <Input 
                required
                placeholder="Contoh: Surat Keputusan"
                value={sigForm.type}
                onChange={e => setSigForm({ ...sigForm, type: e.target.value })}
              />
            </div>
            <div>
              <label className="block text-xs font-semibold text-gray-500 uppercase mb-2">Nomor Dokumen</label>
              <Input 
                required
                placeholder="Contoh: 001/SK/2024"
                value={sigForm.number}
                onChange={e => setSigForm({ ...sigForm, number: e.target.value })}
              />
            </div>
          </div>
          <div className="pt-4 border-t border-gray-100">
            <label className="block text-xs font-semibold text-gray-500 uppercase mb-2 flex items-center gap-1">
              <Lock size={12} /> Konfirmasi Password Akun
            </label>
            <Input 
              required
              type="password"
              placeholder="Masukkan password Anda untuk verifikasi"
              value={sigForm.password}
              onChange={e => setSigForm({ ...sigForm, password: e.target.value })}
            />
            <p className="text-[10px] text-gray-400 mt-2 italic">
              * Dengan memasukkan password, Anda secara sadar memberikan tanda tangan digital pada dokumen ini.
            </p>
          </div>
          {error && (
            <div className="p-3 rounded-xl bg-red-50 text-red-600 text-sm flex items-center gap-2">
              <XCircle size={16} />
              {error}
            </div>
          )}
          <Button type="submit" className="w-full py-6 text-lg" disabled={loading}>
            {loading ? 'Sedang Memproses...' : 'Generate QR Signature'}
          </Button>
        </form>
      </Card>
    </div>
  );

  const renderDatabasePage = () => (
    <div className="space-y-6">
      <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
        <div>
          <button 
            type="button"
            onClick={() => setDashboardPage('home')} 
            className="mb-2 text-sm text-gray-500 flex items-center gap-1 hover:text-indigo-600 cursor-pointer"
          >
            <X size={16} /> Kembali
          </button>
          <h2 className="text-2xl font-bold text-gray-900">Database Dokumen</h2>
          <p className="text-sm text-gray-500">Daftar semua dokumen yang telah divalidasi</p>
        </div>
        <div className="flex gap-2">
          <Button variant="secondary" onClick={exportToExcel} className="flex gap-2 bg-emerald-50 text-emerald-700 border-emerald-100 hover:bg-emerald-100">
            <FileText size={18} /> Export Excel
          </Button>
        </div>
      </div>

      <div className="flex flex-col md:flex-row gap-4 items-center">
        <div className="relative flex-grow w-full">
          <Search className="absolute left-3 top-1/2 -translate-y-1/2 text-gray-400" size={18} />
          <Input 
            className="pl-10 py-6 text-lg"
            placeholder="Cari berdasarkan jenis, nomor dokumen, atau hash..."
            value={searchTerm}
            onChange={e => setSearchTerm(e.target.value)}
          />
        </div>
        {user?.id_karyawan.toLowerCase() === 'admin' && (
          <div className="flex bg-white rounded-xl border border-gray-200 p-1 shadow-sm w-full md:w-auto">
            <button 
              onClick={() => setDbFilter('all')}
              className={cn(
                "flex-1 md:flex-none px-4 py-2 rounded-lg text-xs font-bold transition-all",
                dbFilter === 'all' ? "bg-indigo-600 text-white shadow-md" : "text-gray-500 hover:bg-gray-50"
              )}
            >
              Semua
            </button>
            <button 
              onClick={() => setDbFilter('admin')}
              className={cn(
                "flex-1 md:flex-none px-4 py-2 rounded-lg text-xs font-bold transition-all",
                dbFilter === 'admin' ? "bg-indigo-600 text-white shadow-md" : "text-gray-500 hover:bg-gray-50"
              )}
            >
              Admin
            </button>
            <button 
              onClick={() => setDbFilter('user')}
              className={cn(
                "flex-1 md:flex-none px-4 py-2 rounded-lg text-xs font-bold transition-all",
                dbFilter === 'user' ? "bg-indigo-600 text-white shadow-md" : "text-gray-500 hover:bg-gray-50"
              )}
            >
              User
            </button>
          </div>
        )}
      </div>

      <div className="space-y-4">
        {filteredSignatures.length === 0 ? (
          <div className="text-center py-20 bg-white rounded-3xl border border-dashed border-gray-200">
            <Search size={48} className="mx-auto text-gray-200 mb-4" />
            <p className="text-gray-500">Tidak ada dokumen yang ditemukan.</p>
          </div>
        ) : (
          filteredSignatures.map((sig) => (
            <Card key={sig.signature_id} className="p-5 flex flex-col md:flex-row gap-6 items-start md:items-center group relative">
              <div className="bg-white p-2 rounded-xl border border-gray-100 shadow-sm flex-shrink-0 relative group/qr overflow-hidden">
                <img src={sig.qr_link} alt="QR Code" className="w-24 h-24" referrerPolicy="no-referrer" />
                <button 
                  type="button"
                  onClick={(e) => { 
                    e.stopPropagation(); 
                    setConfirmModal({
                      show: true,
                      title: 'Download QR Code?',
                      message: 'Apakah Anda yakin ingin mendownload QR Code ini?',
                      type: 'success',
                      action: () => downloadQR(sig.qr_link, `QR_${sig.nomor_dokumen.replace(/\//g, '_')}`)
                    });
                  }}
                  className="absolute inset-0 bg-black/40 opacity-0 group-hover/qr:opacity-100 transition-opacity flex items-center justify-center rounded-xl text-white cursor-pointer z-10"
                >
                  <Download size={20} />
                </button>
              </div>
              <div className="flex-grow space-y-1 z-10">
                <div className="flex items-center gap-2">
                  <h3 className="font-bold text-gray-900">{sig.jenis_dokumen}</h3>
                  <span className="text-xs text-gray-400">•</span>
                  <span className="text-xs font-mono text-gray-500">{sig.nomor_dokumen}</span>
                </div>
                <p className="text-sm text-gray-500">Divalidasi pada {formatDate(sig.waktu_ttd)}</p>
                <div className="pt-2 flex flex-wrap gap-4">
                  <a 
                    href={`/?verify=${sig.hash_code}`} 
                    target="_blank" 
                    rel="noopener noreferrer"
                    className="text-xs font-bold text-indigo-600 hover:underline cursor-pointer"
                  >
                    Detail
                  </a>
                   <button 
                    type="button"
                    onClick={(e) => { 
                      e.stopPropagation(); 
                      setConfirmModal({
                        show: true,
                        title: 'Salin Hash?',
                        message: 'Apakah Anda yakin ingin menyalin hash ini?',
                        type: 'primary',
                        action: () => copyToClipboard(sig.hash_code)
                      });
                    }} 
                    className="text-xs font-bold text-gray-500 hover:text-gray-700 cursor-pointer"
                  >
                    Salin Hash
                  </button>
                  <button 
                    type="button"
                    onClick={(e) => { 
                      e.stopPropagation(); 
                      setConfirmModal({
                        show: true,
                        title: 'Download QR Code?',
                        message: 'Apakah Anda yakin ingin mendownload QR Code ini?',
                        type: 'success',
                        action: () => downloadQR(sig.qr_link, `QR_${sig.nomor_dokumen.replace(/\//g, '_')}`)
                      });
                    }} 
                    className="text-xs font-bold text-emerald-600 hover:text-emerald-700 cursor-pointer"
                  >
                    Download QR
                  </button>
                  <button 
                    type="button"
                    onClick={(e) => { 
                      e.preventDefault();
                      e.stopPropagation(); 
                      setConfirmModal({
                        show: true,
                        title: 'Hapus Validasi?',
                        message: 'Apakah Anda yakin ingin menghapus data validasi ini? Tindakan ini tidak dapat dibatalkan.',
                        type: 'danger',
                        action: () => handleDeleteSignature(sig.signature_id)
                      });
                    }} 
                    className="text-xs font-bold text-red-500 hover:text-red-700 cursor-pointer p-2 rounded-lg hover:bg-red-50 transition-all active:scale-95 border border-transparent hover:border-red-100"
                  >
                    Hapus Validasi
                  </button>
                </div>
              </div>
              <div className="flex-shrink-0 ml-auto">
                <div className="inline-flex items-center gap-1 px-3 py-1 rounded-full bg-emerald-50 text-emerald-700 text-[10px] font-bold uppercase tracking-wider">
                  <CheckCircle2 size={12} /> Verified
                </div>
              </div>
            </Card>
          ))
        )}
      </div>
    </div>
  );

  const renderVerifyPage = () => (
    <div className="max-w-2xl mx-auto">
      <button 
        onClick={() => view === 'admin' ? setAdminPage('home') : setDashboardPage('home')} 
        className="mb-6 text-sm text-gray-500 flex items-center gap-1 hover:text-indigo-600"
      >
        <X size={16} /> Kembali
      </button>
      <Card 
        className={cn(
          "p-8 transition-all duration-300 relative overflow-hidden",
          isOverDropZone ? "border-indigo-500 bg-indigo-50/50 scale-[1.02] shadow-xl" : "border-gray-100"
        )}
        onDragOver={(e) => { e.preventDefault(); e.stopPropagation(); setIsOverDropZone(true); }}
        onDragEnter={(e) => { e.preventDefault(); e.stopPropagation(); setIsOverDropZone(true); }}
        onDragLeave={(e) => { e.preventDefault(); e.stopPropagation(); setIsOverDropZone(false); }}
        onDrop={handleDrop}
      >
        {isOverDropZone && (
          <div className="absolute inset-0 z-20 flex flex-col items-center justify-center bg-indigo-600/10 backdrop-blur-[2px] pointer-events-none">
            <div className="w-20 h-20 rounded-full bg-indigo-600 text-white flex items-center justify-center animate-bounce shadow-lg">
              <Upload size={40} />
            </div>
            <p className="mt-4 font-bold text-indigo-600 text-lg">Lepaskan untuk Upload QR</p>
          </div>
        )}
        <div className="text-center mb-8">
          <div className="inline-flex items-center justify-center w-16 h-16 rounded-3xl bg-purple-50 text-purple-600 mb-4">
            <QrCode size={32} />
          </div>
          <h2 className="text-2xl font-bold text-gray-900">Validasi QR Code</h2>
          <p className="text-gray-500 mt-1">Cek keaslian tanda tangan digital</p>
        </div>

        <div className="space-y-6">
          <div className="flex gap-2">
            <Input 
              placeholder="Masukkan Kode Hash SHA-256..."
              value={verifyHash}
              onChange={e => setVerifyHash(e.target.value)}
              className="py-6"
            />
            <Button onClick={() => handleVerify(verifyHash)} disabled={loading || !verifyHash} className="px-8">
              Cek
            </Button>
          </div>
          
          <AnimatePresence>
            {isScanning && (
              <motion.div 
                initial={{ opacity: 0, height: 0 }}
                animate={{ opacity: 1, height: 'auto' }}
                exit={{ opacity: 0, height: 0 }}
                className="overflow-hidden"
              >
                <div className="relative rounded-3xl overflow-hidden bg-black aspect-video">
                  <video ref={videoRef} className="w-full h-full object-cover" />
                  <div className="absolute inset-0 border-2 border-indigo-500/50 flex items-center justify-center pointer-events-none">
                    <div className="w-48 h-48 border-2 border-white rounded-2xl shadow-[0_0_0_1000px_rgba(0,0,0,0.5)]"></div>
                  </div>
                  <Button 
                    variant="ghost" 
                    className="absolute top-4 right-4 bg-black/50 text-white hover:bg-black/70 rounded-full w-10 h-10 p-0"
                    onClick={stopScanning}
                  >
                    <X size={20} />
                  </Button>
                  <div className="absolute bottom-4 left-0 right-0 text-center">
                    <span className="bg-black/50 text-white text-xs px-3 py-1 rounded-full backdrop-blur-sm">
                      Arahkan kamera ke QR Code
                    </span>
                  </div>
                </div>
                <canvas ref={canvasRef} className="hidden" />
              </motion.div>
            )}

            {verificationResult && (
              <motion.div 
                initial={{ opacity: 0, scale: 0.95 }}
                animate={{ opacity: 1, scale: 1 }}
                className="mt-6"
              >
                <VerificationResultDisplay 
                  result={verificationResult} 
                  onClear={() => setVerificationResult(null)} 
                />
              </motion.div>
            )}
          </AnimatePresence>

          <div className="relative py-4">
            <div className="absolute inset-0 flex items-center"><div className="w-full border-t border-gray-200"></div></div>
            <div className="relative flex justify-center text-xs uppercase"><span className="bg-white px-2 text-gray-500">Atau</span></div>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <Button 
              variant="secondary" 
              className={cn("flex gap-2 py-6 rounded-2xl", isScanning && "bg-indigo-50 text-indigo-600 border-indigo-200")}
              onClick={isScanning ? stopScanning : startScanning}
            >
              <Camera size={20} /> {isScanning ? 'Stop Kamera' : 'Kamera'}
            </Button>
            <Button 
              variant="secondary" 
              className="flex gap-2 py-6 rounded-2xl"
              onClick={() => fileInputRef.current?.click()}
            >
              <Upload size={20} /> Upload QR
            </Button>
            <input 
              type="file" 
              ref={fileInputRef} 
              className="hidden" 
              accept="image/*" 
              onChange={handleUploadQR} 
            />
          </div>
          <p className="text-center text-[10px] text-gray-400 mt-2">
            Tips: Anda juga bisa <span className="font-bold">Drag & Drop</span> gambar ke sini atau <span className="font-bold">Paste (Ctrl+V)</span> langsung.
          </p>
        </div>
      </Card>
    </div>
  );

  const renderSettingsPage = () => (
    <div className="max-w-4xl mx-auto">
      <button onClick={() => setDashboardPage('home')} className="mb-6 text-sm text-gray-500 flex items-center gap-1 hover:text-indigo-600">
        <X size={16} /> Kembali
      </button>
      
      <div className="grid grid-cols-1 md:grid-cols-3 gap-8">
        <Card className="p-4 h-fit">
          <div className="space-y-1">
            <button 
              onClick={() => setSettingsPage('profile')}
              className={cn(
                "w-full flex items-center gap-3 px-4 py-3 rounded-xl text-sm font-bold transition-all",
                settingsPage === 'profile' ? "bg-indigo-600 text-white shadow-lg shadow-indigo-100" : "text-gray-500 hover:bg-gray-50"
              )}
            >
              <User size={18} /> Profil
            </button>
            <button 
              onClick={() => setSettingsPage('privacy')}
              className={cn(
                "w-full flex items-center gap-3 px-4 py-3 rounded-xl text-sm font-bold transition-all",
                settingsPage === 'privacy' ? "bg-indigo-600 text-white shadow-lg shadow-indigo-100" : "text-gray-500 hover:bg-gray-50"
              )}
            >
              <Shield size={18} /> Privasi
            </button>
          </div>
        </Card>

        <div className="md:col-span-2">
          <AnimatePresence mode="wait">
            {settingsPage === 'profile' ? (
              <motion.div
                key="profile-settings"
                initial={{ opacity: 0, y: 10 }}
                animate={{ opacity: 1, y: 0 }}
                exit={{ opacity: 0, y: -10 }}
              >
                <Card className="p-8">
                  <div className="flex items-center gap-4 mb-8">
                    <div className="w-16 h-16 rounded-2xl bg-orange-50 text-orange-500 flex items-center justify-center">
                      <User size={32} />
                    </div>
                    <div>
                      <h2 className="text-xl font-bold text-gray-900">Pengaturan Profil</h2>
                      <p className="text-sm text-gray-500">Kelola informasi publik Anda</p>
                    </div>
                  </div>
                  
                  <form onSubmit={handleUpdateProfile} className="space-y-6">
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                      <div>
                        <label className="block text-xs font-semibold text-gray-400 uppercase mb-2">ID Karyawan</label>
                        <Input disabled value={user?.id_karyawan} className="bg-gray-50" />
                      </div>
                      <div>
                        <label className="block text-xs font-semibold text-gray-400 uppercase mb-2">Status Akun</label>
                        <div className="h-10 flex items-center px-3 rounded-lg bg-emerald-50 text-emerald-700 font-bold text-sm border border-emerald-100">
                          Active
                        </div>
                      </div>
                      <div className="md:col-span-2">
                        <label className="block text-xs font-semibold text-gray-400 uppercase mb-2">Nama Lengkap</label>
                        <Input 
                          value={profileForm.name}
                          onChange={e => setProfileForm({ ...profileForm, name: e.target.value.toUpperCase() })}
                        />
                      </div>
                      <div className="md:col-span-2">
                        <label className="block text-xs font-semibold text-gray-400 uppercase mb-2">Jabatan</label>
                        <Input 
                          value={profileForm.role}
                          onChange={e => setProfileForm({ ...profileForm, role: e.target.value.toUpperCase() })}
                        />
                      </div>
                    </div>
                    <Button type="submit" className="w-full py-6" disabled={loading}>
                      {loading ? 'Menyimpan...' : 'Simpan Perubahan'}
                    </Button>
                  </form>
                </Card>
              </motion.div>
            ) : (
              <motion.div
                key="privacy-settings"
                initial={{ opacity: 0, y: 10 }}
                animate={{ opacity: 1, y: 0 }}
                exit={{ opacity: 0, y: -10 }}
              >
                <Card className="p-8">
                  <div className="flex items-center gap-4 mb-8">
                    <div className="w-16 h-16 rounded-2xl bg-indigo-50 text-indigo-500 flex items-center justify-center">
                      <Shield size={32} />
                    </div>
                    <div>
                      <h2 className="text-xl font-bold text-gray-900">Keamanan & Privasi</h2>
                      <p className="text-sm text-gray-500">Perbarui kata sandi akun Anda</p>
                    </div>
                  </div>
                  
                  <form onSubmit={handleChangePassword} className="space-y-6">
                    <div className="space-y-4">
                      <div>
                        <label className="block text-xs font-semibold text-gray-400 uppercase mb-2">Password Lama</label>
                        <Input 
                          required
                          type="password"
                          placeholder="••••••••"
                          value={changePasswordForm.oldPassword}
                          onChange={e => setChangePasswordForm({ ...changePasswordForm, oldPassword: e.target.value })}
                        />
                      </div>
                      <div className="pt-4 border-t border-gray-50">
                        <label className="block text-xs font-semibold text-gray-400 uppercase mb-2">Password Baru</label>
                        <Input 
                          required
                          type="password"
                          placeholder="••••••••"
                          value={changePasswordForm.newPassword}
                          onChange={e => setChangePasswordForm({ ...changePasswordForm, newPassword: e.target.value })}
                        />
                      </div>
                      <div>
                        <label className="block text-xs font-semibold text-gray-400 uppercase mb-2">Konfirmasi Password Baru</label>
                        <Input 
                          required
                          type="password"
                          placeholder="••••••••"
                          value={changePasswordForm.confirmPassword}
                          onChange={e => setChangePasswordForm({ ...changePasswordForm, confirmPassword: e.target.value })}
                        />
                      </div>
                    </div>
                    <Button type="submit" className="w-full py-6" disabled={loading}>
                      {loading ? 'Memproses...' : 'Ubah Password'}
                    </Button>
                  </form>
                </Card>
              </motion.div>
            )}
          </AnimatePresence>
        </div>
      </div>
    </div>
  );

  // --- Main Render Logic ---

  if (view === 'login') {
    return (
      <>
        <div className="min-h-screen bg-gray-50 flex items-center justify-center p-6">
          <Card className="w-full max-w-md p-8">
            <div className="text-center mb-8">
              <div className="inline-flex items-center justify-center w-16 h-16 rounded-3xl bg-indigo-600 text-white mb-4 shadow-lg shadow-indigo-100">
                <ShieldCheck size={32} />
              </div>
              <h1 className="text-2xl font-bold text-gray-900">E-Signature QR</h1>
              <p className="text-gray-500 mt-1">Masuk ke akun Anda</p>
            </div>

            <form onSubmit={handleLogin} className="space-y-4">
              <div>
                <label className="block text-xs font-semibold text-gray-500 uppercase mb-2">ID Karyawan</label>
                <Input 
                  required
                  placeholder="Masukkan ID Karyawan"
                  value={loginForm.id}
                  onChange={e => setLoginForm({ ...loginForm, id: e.target.value })}
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-gray-500 uppercase mb-2">Password</label>
                <Input 
                  required
                  type="password"
                  placeholder="••••••••"
                  value={loginForm.password}
                  onChange={e => setLoginForm({ ...loginForm, password: e.target.value })}
                />
              </div>
              {error && (
                <div className="p-3 rounded-xl bg-red-50 text-red-600 text-sm flex items-center gap-2">
                  <XCircle size={16} />
                  {error}
                </div>
              )}
              <Button type="submit" className="w-full py-6" disabled={loading}>
                {loading ? 'Masuk...' : 'Masuk Sekarang'}
              </Button>
            </form>

            <div className="mt-8 pt-6 border-t border-gray-100 text-center space-y-4">
              <p className="text-sm text-gray-500">
                Belum punya akun?{' '}
                <button onClick={() => setView('register')} className="text-indigo-600 font-bold hover:underline">Daftar</button>
              </p>
              <button onClick={() => setView('forgot-password')} className="text-sm text-gray-400 hover:text-indigo-600 transition-colors">
                Lupa Password?
              </button>
              <div className="pt-2">
                <button onClick={() => setView('verify')} className="text-xs text-gray-400 hover:text-indigo-600 transition-colors">
                  Validasi QR Tanpa Login
                </button>
              </div>
            </div>
          </Card>
        </div>
        <AnimatePresence>
          {toast && <Toast message={toast.message} type={toast.type} onClose={() => setToast(null)} />}
        </AnimatePresence>
      </>
    );
  }

  if (view === 'register') {
    return (
      <>
        <div className="min-h-screen bg-gray-50 flex items-center justify-center p-6">
          <Card className="w-full max-w-md p-8">
            <div className="text-center mb-8">
              <h1 className="text-2xl font-bold text-gray-900">Daftar Akun</h1>
              <p className="text-gray-500 mt-1">Buat akun E-Signature baru</p>
            </div>

            <form onSubmit={handleRegister} className="space-y-4">
              <div>
                <label className="block text-xs font-semibold text-gray-500 uppercase mb-2">ID Karyawan</label>
                <Input 
                  required
                  placeholder="ID Karyawan"
                  value={regForm.id}
                  onChange={e => setRegForm({ ...regForm, id: e.target.value })}
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-gray-500 uppercase mb-2">Nama Lengkap</label>
                <Input 
                  required
                  placeholder="Nama Lengkap"
                  value={regForm.name}
                  onChange={e => setRegForm({ ...regForm, name: e.target.value.toUpperCase() })}
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-gray-500 uppercase mb-2">Jabatan</label>
                <Input 
                  required
                  placeholder="Jabatan"
                  value={regForm.role}
                  onChange={e => setRegForm({ ...regForm, role: e.target.value.toUpperCase() })}
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-gray-500 uppercase mb-2">Password</label>
                <Input 
                  required
                  type="password"
                  placeholder="••••••••"
                  value={regForm.password}
                  onChange={e => setRegForm({ ...regForm, password: e.target.value })}
                />
              </div>
              {error && (
                <div className="p-3 rounded-xl bg-red-50 text-red-600 text-sm flex items-center gap-2">
                  <XCircle size={16} />
                  {error}
                </div>
              )}
              <Button type="submit" className="w-full py-6" disabled={loading}>
                {loading ? 'Mendaftar...' : 'Daftar Akun'}
              </Button>
            </form>

            <div className="mt-6 text-center">
              <button onClick={() => setView('login')} className="text-sm text-gray-500 hover:text-indigo-600">
                Sudah punya akun? <span className="font-bold">Masuk</span>
              </button>
            </div>
          </Card>
        </div>
        <AnimatePresence>
          {toast && <Toast message={toast.message} type={toast.type} onClose={() => setToast(null)} />}
        </AnimatePresence>
      </>
    );
  }

  if (view === 'verify') {
    return (
      <>
        <div className="min-h-screen bg-[#f8fafc] relative overflow-hidden">
          {/* Abstract Background Patterns */}
          <div className="absolute top-0 left-0 w-full h-64 bg-indigo-600 pointer-events-none">
            <div className="absolute inset-0 opacity-10" style={{ backgroundImage: 'radial-gradient(circle at 2px 2px, white 1px, transparent 0)', backgroundSize: '24px 24px' }}></div>
            <div className="absolute bottom-0 left-0 right-0 h-32 bg-gradient-to-t from-[#f8fafc] to-transparent"></div>
          </div>

          <div className="relative z-10 max-w-3xl mx-auto px-6 pt-12 pb-24">
            <div className="flex flex-col items-center text-center mb-12">
              <motion.div 
                initial={{ y: -20, opacity: 0 }}
                animate={{ y: 0, opacity: 1 }}
                className="w-16 h-16 rounded-2xl bg-white shadow-xl flex items-center justify-center text-indigo-600 mb-6"
              >
                <ShieldCheck size={32} />
              </motion.div>
              <motion.h1 
                initial={{ y: -10, opacity: 0 }}
                animate={{ y: 0, opacity: 1 }}
                transition={{ delay: 0.1 }}
                className="text-3xl font-black text-white md:text-gray-900 tracking-tight"
              >
                E-Signature Validator
              </motion.h1>
              <motion.p 
                initial={{ y: -10, opacity: 0 }}
                animate={{ y: 0, opacity: 1 }}
                transition={{ delay: 0.2 }}
                className="text-indigo-100 md:text-gray-500 mt-2 font-medium"
              >
                Sistem Verifikasi Keaslian Dokumen Digital
              </motion.p>
            </div>
            
            <motion.div
              initial={{ y: 20, opacity: 0 }}
              animate={{ y: 0, opacity: 1 }}
              transition={{ delay: 0.3 }}
            >
              <Card 
                onDragOver={(e) => { e.preventDefault(); e.stopPropagation(); setIsOverDropZone(true); }}
                onDragEnter={(e) => { e.preventDefault(); e.stopPropagation(); setIsOverDropZone(true); }}
                onDragLeave={(e) => { e.preventDefault(); e.stopPropagation(); setIsOverDropZone(false); }}
                onDrop={handleDrop}
                className={cn(
                  "p-1 md:p-2 bg-white/80 backdrop-blur-xl border-white shadow-2xl rounded-[2.5rem] transition-all duration-300",
                  isOverDropZone && "ring-4 ring-indigo-500/30 border-indigo-500 bg-indigo-50/50 scale-[1.02]"
                )}
              >
                <div className="p-6 md:p-8">
                  {loading && !verificationResult ? (
                    <div className="py-20 flex flex-col items-center justify-center space-y-6">
                      <div className="relative">
                        <div className="w-20 h-20 border-4 border-indigo-100 border-t-indigo-600 rounded-full animate-spin"></div>
                        <div className="absolute inset-0 flex items-center justify-center text-indigo-600">
                          <Shield size={24} className="animate-pulse" />
                        </div>
                      </div>
                      <div className="text-center">
                        <h3 className="text-lg font-bold text-gray-900">Memverifikasi Dokumen</h3>
                        <p className="text-sm text-gray-500 mt-1">Menghubungkan ke database keamanan...</p>
                      </div>
                    </div>
                  ) : !verificationResult ? (
                    <div className="space-y-8">
                      <div className="text-center">
                        <h2 className="text-xl font-bold text-gray-900">Cek Validitas</h2>
                        <p className="text-sm text-gray-500 mt-1">Masukkan kode hash SHA-256 dokumen Anda</p>
                      </div>
                      
                      <div className="flex flex-col sm:flex-row gap-3">
                        <div className="relative flex-1">
                          <div className="absolute inset-y-0 left-4 flex items-center pointer-events-none text-gray-400">
                            <Search size={18} />
                          </div>
                          <Input 
                            placeholder="Tempel kode hash di sini..."
                            value={verifyHash}
                            onChange={e => setVerifyHash(e.target.value)}
                            className="pl-12 py-7 rounded-2xl border-gray-100 bg-gray-50/50 focus:bg-white transition-all text-base"
                          />
                        </div>
                        <Button 
                          onClick={() => handleVerify(verifyHash)} 
                          disabled={loading || !verifyHash} 
                          className="px-10 py-7 rounded-2xl shadow-lg shadow-indigo-100 font-bold text-base"
                        >
                          {loading ? 'Mengecek...' : 'Verifikasi'}
                        </Button>
                      </div>

                      <div className="pt-6 border-t border-gray-50 flex flex-col items-center gap-4">
                        <p className="text-xs text-gray-400 font-medium uppercase tracking-widest">Atau Scan QR Code</p>
                        <div className="flex gap-4">
                          <Button variant="secondary" className="rounded-xl px-6" onClick={() => fileInputRef.current?.click()}>
                            <Upload size={18} className="mr-2" /> Upload Gambar
                          </Button>
                          <input type="file" ref={fileInputRef} className="hidden" accept="image/*" onChange={handleUploadQR} />
                        </div>
                        <p className="text-[10px] text-gray-400 font-medium">
                          Tips: <span className="font-bold">Drag & Drop</span> gambar ke sini atau <span className="font-bold">Paste (Ctrl+V)</span>
                        </p>
                      </div>
                    </div>
                  ) : (
                    <div className="space-y-6">
                      <VerificationResultDisplay 
                        result={verificationResult} 
                        onClear={() => {
                          setVerificationResult(null);
                          setVerifyHash('');
                        }} 
                      />
                    </div>
                  )}
                </div>
              </Card>
            </motion.div>

            <div className="mt-12 text-center">
              <button 
                onClick={() => {
                  window.history.pushState({}, '', '/');
                  setView('login');
                }} 
                className="inline-flex items-center gap-2 text-sm font-bold text-gray-400 hover:text-indigo-600 transition-all group"
              >
                <div className="w-8 h-8 rounded-full bg-gray-100 flex items-center justify-center group-hover:bg-indigo-50 transition-all">
                  <ChevronRight size={16} className="rotate-180" />
                </div>
                Kembali ke Halaman Login
              </button>
            </div>
          </div>
          
          {/* Footer Info */}
          <div className="absolute bottom-8 left-0 right-0 text-center">
            <p className="text-[10px] text-gray-400 font-medium uppercase tracking-[0.2em]">
              &copy; 2024 E-Signature Security Protocol &bull; SHA-256 Encrypted
            </p>
          </div>
        </div>
        <AnimatePresence>
          {toast && <Toast message={toast.message} type={toast.type} onClose={() => setToast(null)} />}
        </AnimatePresence>
      </>
    );
  }

  if (view === 'forgot-password') {
    return (
      <>
        <div className="min-h-screen bg-gray-50 flex items-center justify-center p-6">
          <Card className="w-full max-w-md p-8">
            <div className="text-center mb-8">
              <div className="inline-flex items-center justify-center w-16 h-16 rounded-3xl bg-orange-50 text-orange-600 mb-4">
                <Lock size={32} />
              </div>
              <h1 className="text-2xl font-bold text-gray-900">Lupa Password</h1>
              <p className="text-gray-500 mt-1">Reset password akun Anda</p>
            </div>

            {resetStatus === 'Approved' ? (
              <form onSubmit={handleResetPassword} className="space-y-4">
                <div>
                  <label className="block text-xs font-semibold text-gray-500 uppercase mb-2">Password Baru</label>
                  <Input 
                    required
                    type="password"
                    placeholder="••••••••"
                    value={newPassword}
                    onChange={e => setNewPassword(e.target.value)}
                  />
                </div>
                <Button type="submit" className="w-full py-6" disabled={loading}>
                  {loading ? 'Menyimpan...' : 'Simpan Password Baru'}
                </Button>
              </form>
            ) : (
              <form onSubmit={handleForgotPassword} className="space-y-4">
                <div>
                  <label className="block text-xs font-semibold text-gray-500 uppercase mb-2">ID Karyawan</label>
                  <Input 
                    required
                    placeholder="Masukkan ID Karyawan"
                    value={forgotId}
                    onChange={e => setForgotId(e.target.value)}
                  />
                </div>
                {error && (
                  <div className="p-3 rounded-xl bg-red-50 text-red-600 text-sm flex items-center gap-2">
                    <XCircle size={16} />
                    {error}
                  </div>
                )}
                <Button type="submit" className="w-full py-6" disabled={loading || resetStatus === 'Requested'}>
                  {resetStatus === 'Requested' ? 'Menunggu Admin...' : 'Minta Reset Password'}
                </Button>
                {resetStatus === 'Requested' && (
                  <Button variant="secondary" type="button" className="w-full py-4 text-xs" onClick={checkResetStatus}>
                    Cek Status Persetujuan Admin
                  </Button>
                )}
              </form>
            )}

            <div className="mt-6 text-center">
              <button onClick={() => { setView('login'); setResetStatus('None'); setForgotId(''); setError(null); }} className="text-sm text-gray-500 hover:text-indigo-600">
                Kembali ke <span className="font-bold">Login</span>
              </button>
            </div>
          </Card>
        </div>
        <AnimatePresence>
          {toast && <Toast message={toast.message} type={toast.type} onClose={() => setToast(null)} />}
        </AnimatePresence>
      </>
    );
  }

  const renderAdminHome = () => (
    <div className="space-y-8">
      <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
        <div className="flex items-center gap-4">
          <div className="w-16 h-16 rounded-3xl bg-indigo-600 text-white flex items-center justify-center shadow-xl shadow-indigo-100">
            <Shield size={32} />
          </div>
          <div>
            <h2 className="text-2xl font-bold text-gray-900">Halo, Administrator</h2>
            <p className="text-sm text-gray-500 font-medium">Sistem Kendali E-Signature PT. NNI</p>
          </div>
        </div>
        <div className="flex gap-3">
          <div className="bg-white px-6 py-3 rounded-2xl border border-gray-100 shadow-sm flex flex-col items-center">
            <span className="text-[10px] font-bold text-gray-400 uppercase tracking-wider">Total Dokumen</span>
            <span className="text-xl font-black text-indigo-600">{signatures.length}</span>
          </div>
        </div>
      </div>

      <div className="grid grid-cols-2 md:grid-cols-5 gap-4">
        {[
          { id: 'bulk', label: 'Bulk Generate', icon: <QrCode size={28} />, color: 'bg-indigo-500' },
          { id: 'users', label: 'Persetujuan User', icon: <UserPlus size={28} />, color: 'bg-emerald-500' },
          { id: 'security', label: 'Reset Password', icon: <Lock size={28} />, color: 'bg-orange-500' },
          { id: 'database', label: 'Semua Database', icon: <FileText size={28} />, color: 'bg-purple-500' },
          { id: 'verify', label: 'Validasi QR', icon: <ShieldCheck size={28} />, color: 'bg-blue-500' },
        ].map((item) => (
          <button
            key={item.id}
            onClick={() => setAdminPage(item.id as any)}
            className="group bg-white p-6 rounded-3xl border border-gray-100 shadow-sm hover:shadow-md transition-all text-center flex flex-col items-center gap-4"
          >
            <div className={cn("w-14 h-14 rounded-2xl flex items-center justify-center text-white shadow-lg transition-transform group-hover:scale-110", item.color)}>
              {item.icon}
            </div>
            <span className="font-bold text-gray-700 text-sm">{item.label}</span>
          </button>
        ))}
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
        <div className="space-y-4">
          <h3 className="font-bold text-gray-900 flex items-center gap-2">
            <UserPlus size={18} className="text-emerald-500" />
            User Menunggu Persetujuan
          </h3>
          <PendingUsersList />
        </div>
        <div className="space-y-4">
          <h3 className="font-bold text-gray-900 flex items-center gap-2">
            <Lock size={18} className="text-orange-500" />
            Permintaan Reset Password
          </h3>
          <ResetRequestsList />
        </div>
      </div>
    </div>
  );

  const renderAdminBulkPage = () => (
    <div className="max-w-3xl mx-auto">
      <button onClick={() => setAdminPage('home')} className="mb-6 text-sm text-gray-500 flex items-center gap-1 hover:text-indigo-600">
        <X size={16} /> Kembali ke Dashboard
      </button>
      <Card className="p-8">
        <div className="flex items-center gap-3 mb-6 text-indigo-600">
          <div className="w-12 h-12 rounded-2xl bg-indigo-50 flex items-center justify-center">
            <QrCode size={24} />
          </div>
          <div>
            <h2 className="text-xl font-bold">Bulk Generate QR Signature</h2>
            <p className="text-sm text-gray-500">Generate banyak QR sekaligus dalam format ZIP</p>
          </div>
        </div>
        <form onSubmit={handleBulkGenerate} className="space-y-6">
          <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
            <div className="md:col-span-2">
              <label className="block text-xs font-semibold text-gray-500 uppercase mb-2">Nama Dokumen</label>
              <Input 
                required
                placeholder="Contoh: Surat Keputusan Direksi"
                value={bulkForm.name}
                onChange={e => setBulkForm({ ...bulkForm, name: e.target.value })}
              />
            </div>
            <div>
              <label className="block text-xs font-semibold text-gray-500 uppercase mb-2">Nomor Dokumen Awal (Dinamis)</label>
              <Input 
                required
                placeholder="Contoh: 001"
                value={bulkForm.start}
                onChange={e => setBulkForm({ ...bulkForm, start: e.target.value })}
              />
            </div>
            <div>
              <label className="block text-xs font-semibold text-gray-500 uppercase mb-2">Nomor Dokumen Akhir (Dinamis)</label>
              <Input 
                required
                placeholder="Contoh: 005"
                value={bulkForm.end}
                onChange={e => setBulkForm({ ...bulkForm, end: e.target.value })}
              />
            </div>
            <div className="md:col-span-2">
              <label className="block text-xs font-semibold text-gray-500 uppercase mb-2">Nomor Dokumen Statis (Akhir)</label>
              <Input 
                required
                placeholder="Contoh: /SK-DIR/NNI/2024"
                value={bulkForm.static}
                onChange={e => setBulkForm({ ...bulkForm, static: e.target.value })}
              />
            </div>
          </div>
          <div className="p-4 bg-indigo-50 rounded-2xl border border-indigo-100">
            <p className="text-xs text-indigo-700 leading-relaxed">
              <span className="font-bold">Preview Format:</span> {bulkForm.start || '001'}{bulkForm.static || '/XXX/XXX'} sampai {bulkForm.end || '005'}{bulkForm.static || '/XXX/XXX'}
            </p>
          </div>
          <Button type="submit" className="w-full py-6 text-lg" disabled={loading}>
            {loading ? 'Sedang Memproses Bulk...' : 'Generate & Download Bulk QR (.zip)'}
          </Button>
        </form>
      </Card>
    </div>
  );

  if (view === 'admin') {
    return (
      <>
        <div className="min-h-screen bg-gray-50">
          <nav className="bg-white border-b border-gray-100 px-6 py-4 flex items-center justify-between sticky top-0 z-50">
            <div className="flex items-center gap-3 cursor-pointer" onClick={() => setAdminPage('home')}>
              <div className="w-10 h-10 rounded-xl bg-indigo-600 text-white flex items-center justify-center">
                <Shield size={24} />
              </div>
              <div className="hidden sm:block">
                <h1 className="font-bold text-lg text-gray-900 leading-tight">Admin Panel</h1>
                <p className="text-xs text-gray-500">PT. NNI System</p>
              </div>
            </div>
            
            <div className="flex items-center gap-4">
              <div className="hidden md:flex items-center gap-6 mr-6">
                {[
                  { id: 'home', label: 'Dashboard' },
                  { id: 'bulk', label: 'Bulk QR' },
                  { id: 'verify', label: 'Validasi' },
                  { id: 'users', label: 'Users' },
                  { id: 'security', label: 'Security' },
                  { id: 'database', label: 'Database' },
                ].map(item => (
                  <button
                    key={item.id}
                    onClick={() => setAdminPage(item.id as any)}
                    className={cn(
                      "text-sm font-bold transition-colors",
                      adminPage === item.id ? "text-indigo-600" : "text-gray-400 hover:text-gray-600"
                    )}
                  >
                    {item.label}
                  </button>
                ))}
              </div>
              <Button variant="ghost" onClick={handleLogout} className="flex gap-2 text-red-500 hover:bg-red-50 hover:text-red-600">
                <LogOut size={18} /> <span className="hidden sm:inline">Keluar</span>
              </Button>
            </div>
          </nav>

          <main className="max-w-6xl mx-auto p-6">
            <AnimatePresence mode="wait">
              <motion.div
                key={adminPage}
                initial={{ opacity: 0, y: 10 }}
                animate={{ opacity: 1, y: 0 }}
                exit={{ opacity: 0, y: -10 }}
                transition={{ duration: 0.2 }}
              >
                {adminPage === 'home' && renderAdminHome()}
                {adminPage === 'bulk' && renderAdminBulkPage()}
                {adminPage === 'verify' && renderVerifyPage()}
                {adminPage === 'users' && (
                  <div className="max-w-2xl mx-auto space-y-6">
                    <button onClick={() => setAdminPage('home')} className="text-sm text-gray-500 flex items-center gap-1 hover:text-indigo-600">
                      <X size={16} /> Kembali
                    </button>
                    <h2 className="text-2xl font-bold text-gray-900">Persetujuan User Baru</h2>
                    <PendingUsersList />
                  </div>
                )}
                {adminPage === 'security' && (
                  <div className="max-w-2xl mx-auto space-y-6">
                    <button onClick={() => setAdminPage('home')} className="text-sm text-gray-500 flex items-center gap-1 hover:text-indigo-600">
                      <X size={16} /> Kembali
                    </button>
                    <h2 className="text-2xl font-bold text-gray-900">Permintaan Reset Password</h2>
                    <ResetRequestsList />
                  </div>
                )}
                {adminPage === 'database' && (
                  <div className="space-y-6">
                    <button onClick={() => setAdminPage('home')} className="text-sm text-gray-500 flex items-center gap-1 hover:text-indigo-600">
                      <X size={16} /> Kembali
                    </button>
                    {renderDatabasePage()}
                  </div>
                )}
              </motion.div>
            </AnimatePresence>
          </main>
        </div>
        <AnimatePresence>
          {toast && <Toast message={toast.message} type={toast.type} onClose={() => setToast(null)} />}
        </AnimatePresence>
      </>
    );
  }

  return (
    <div className="min-h-screen bg-gray-50">
      <AnimatePresence>
        {toast && <Toast message={toast.message} type={toast.type} onClose={() => setToast(null)} />}
      </AnimatePresence>
      {/* Universal Confirmation Modal */}
      <AnimatePresence>
        {confirmModal.show && (
          <div className="fixed inset-0 z-[100] flex items-center justify-center p-4 bg-black/60 backdrop-blur-sm">
            <motion.div 
              initial={{ opacity: 0, scale: 0.9 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.9 }}
              className="bg-white rounded-3xl p-8 max-w-md w-full shadow-2xl border border-gray-100"
            >
              <div className={cn(
                "w-16 h-16 rounded-2xl flex items-center justify-center mb-6 mx-auto",
                confirmModal.type === 'danger' ? "bg-red-50 text-red-600" : 
                confirmModal.type === 'success' ? "bg-emerald-50 text-emerald-600" : 
                "bg-indigo-50 text-indigo-600"
              )}>
                {confirmModal.type === 'danger' ? <XCircle size={32} /> : 
                 confirmModal.type === 'success' ? <Download size={32} /> : 
                 <FileText size={32} />}
              </div>
              <h3 className="text-xl font-bold text-center text-gray-900 mb-2">{confirmModal.title}</h3>
              <p className="text-gray-500 text-center mb-8">
                {confirmModal.message}
              </p>
              <div className="flex gap-3">
                <button 
                  className="flex-1 py-4 px-4 rounded-xl font-bold text-gray-500 hover:bg-gray-50 transition-colors"
                  onClick={() => setConfirmModal({ ...confirmModal, show: false })}
                  disabled={loading}
                >
                  Batal
                </button>
                <button 
                  className={cn(
                    "flex-1 py-4 px-4 rounded-xl font-bold text-white shadow-lg transition-all active:scale-95",
                    confirmModal.type === 'danger' ? "bg-red-600 hover:bg-red-700 shadow-red-100" : 
                    confirmModal.type === 'success' ? "bg-emerald-600 hover:bg-emerald-700 shadow-emerald-100" : 
                    "bg-indigo-600 hover:bg-indigo-700 shadow-indigo-100"
                  )}
                  onClick={confirmModal.action}
                  disabled={loading}
                >
                  {loading ? 'Memproses...' : 'Ya, Lanjutkan'}
                </button>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      <nav className="bg-white border-b border-gray-100 px-6 py-4 flex items-center justify-between sticky top-0 z-50">
        <div className="flex items-center gap-3 cursor-pointer" onClick={() => setDashboardPage('home')}>
          <div className="w-10 h-10 rounded-xl bg-indigo-600 text-white flex items-center justify-center">
            <ShieldCheck size={24} />
          </div>
          <div className="hidden sm:block">
            <h1 className="font-bold text-lg text-gray-900 leading-tight">E-Signature</h1>
            <p className="text-xs text-gray-500">PT. NNI System</p>
          </div>
        </div>
        
        <div className="flex items-center gap-4">
          <div className="hidden md:flex items-center gap-6 mr-6">
            {[
              { id: 'home', label: 'Beranda' },
              { id: 'sign', label: 'Tanda Tangan' },
              { id: 'database', label: 'Database' },
              { id: 'verify', label: 'Validasi' },
              { id: 'settings', label: 'Pengaturan' },
            ].map(item => (
              <button
                key={item.id}
                onClick={() => setDashboardPage(item.id as any)}
                className={cn(
                  "text-sm font-bold transition-colors flex items-center gap-1",
                  dashboardPage === item.id ? "text-indigo-600" : "text-gray-400 hover:text-gray-600"
                )}
              >
                {item.id === 'settings' && <Settings size={14} />}
                {item.label}
              </button>
            ))}
          </div>
          <Button variant="ghost" onClick={handleLogout} className="flex gap-2 text-red-500 hover:bg-red-50 hover:text-red-600">
            <LogOut size={18} /> <span className="hidden sm:inline">Keluar</span>
          </Button>
        </div>
      </nav>

      <main className="max-w-6xl mx-auto p-6">
        <AnimatePresence mode="wait">
          <motion.div
            key={dashboardPage}
            initial={{ opacity: 0, x: 20 }}
            animate={{ opacity: 1, x: 0 }}
            exit={{ opacity: 0, x: -20 }}
            transition={{ duration: 0.2 }}
          >
            {dashboardPage === 'home' && renderHomePage()}
            {dashboardPage === 'sign' && renderSignPage()}
            {dashboardPage === 'database' && renderDatabasePage()}
            {dashboardPage === 'verify' && renderVerifyPage()}
            {dashboardPage === 'settings' && renderSettingsPage()}
          </motion.div>
        </AnimatePresence>
      </main>
    </div>
  );
}
