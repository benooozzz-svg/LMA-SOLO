import React, { useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  AlertTriangle,
  ArrowDown,
  ArrowUp,
  ArrowUpDown,
  Banknote,
  BarChart3,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  Code2,
  Database,
  Download,
  Eye,
  EyeOff,
  FileSpreadsheet,
  FileText,
  LogOut,
  Menu,
  Pencil,
  Plus,
  Printer,
  RefreshCw,
  RotateCcw,
  Search,
  ShieldCheck,
  Trash2,
  Upload,
  Users,
  X,
} from 'lucide-react';
import {
  BankCode,
  ExcelPreviewRow,
  MachineType,
  MasterAtm,
  PengisianDenom,
  SaldoLog,
  UserAccount,
  UserRole,
} from './types/atm';
import {
  BANKS,
  calcDenomTotal,
  computeMetrics,
  createInitialMasterAtms,
  createInitialPengisianDenoms,
  createInitialSaldoLogs,
  createInitialUsers,
  formatRp,
  formatShortRp,
  nowTimestamp,
  shiftDateISO,
  todayISO,
} from './utils/calculations';
import {
  BANK_PALETTE,
  BankBalanceChart,
  BankShareDonutChart,
  BankSummaryItem,
  HourlyTrendChart,
  HourlyTrendItem,
} from './components/Charts';
import { GasCodeViewer } from './components/GasCodeViewer';

type TabKey = 'dashboard' | 'inputSaldo' | 'pengisianDenom' | 'masterAtm' | 'laporan' | 'userAkses' | 'appsScript';

function normalizeHeaderKey(key: string): string {
  return String(key || '').toLowerCase().replace(/[^a-z0-9]/g, '');
}

function pickCol(obj: Record<string, unknown>, aliases: string[]): unknown {
  const keys = Object.keys(obj);
  for (const alias of aliases) {
    const match = keys.find((k) => normalizeHeaderKey(k) === alias);
    if (match !== undefined) return obj[match];
  }
  return '';
}

function parseBankCode(raw: string): BankCode | null {
  const upper = raw.toUpperCase().trim();
  if (upper.includes('BNI')) return 'BNI';
  if (upper.includes('BSI') || upper.includes('SYARIAH')) return 'BSI';
  if (upper.includes('DANAMON') || upper === 'DMN') return 'DANAMON';
  if (upper.includes('BTN')) return 'BTN';
  if (upper.includes('MEGA')) return 'MEGA';
  return null;
}

export default function App() {
  const [users, setUsers] = useState<UserAccount[]>(() => createInitialUsers());
  const [masters, setMasters] = useState<MasterAtm[]>(() => createInitialMasterAtms());
  const [saldoLogs, setSaldoLogs] = useState<SaldoLog[]>(() => createInitialSaldoLogs(createInitialMasterAtms()));
  const [pengisianDenoms, setPengisianDenoms] = useState<PengisianDenom[]>(() =>
    createInitialPengisianDenoms(createInitialMasterAtms())
  );

  // Auth state
  const [currentUser, setCurrentUser] = useState<UserAccount | null>(null);
  const [loginUsername, setLoginUsername] = useState('');
  const [loginPassword, setLoginPassword] = useState('');
  const [showPassword, setShowPassword] = useState(false);
  const [loginError, setLoginError] = useState('');

  // Navigation & Global Filters
  const [activeTab, setActiveTab] = useState<TabKey>('dashboard');
  const [mobileNavOpen, setMobileNavOpen] = useState(false);
  const [selectedDate, setSelectedDate] = useState<string>(todayISO());
  const [dashboardBankFilter, setDashboardBankFilter] = useState<string>('SEMUA');
  const [dashboardStatusTab, setDashboardStatusTab] = useState<'ALL' | 'URGENT' | 'NO_DROP' | 'AMAN'>('ALL');
  const [dashboardHourFilter, setDashboardHourFilter] = useState<string>('LATEST');
  const [dashboardPersenSort, setDashboardPersenSort] = useState<'asc' | 'desc'>('asc');
  const [detailAtmId, setDetailAtmId] = useState<string | null>(null);

  // Input Saldo & Excel Import state
  const [saldoBankFilter, setSaldoBankFilter] = useState<string>('SEMUA');
  const [saldoPersenSort, setSaldoPersenSort] = useState<'none' | 'asc' | 'desc'>('none');
  const [excelPreview, setExcelPreview] = useState<ExcelPreviewRow[]>([]);
  const [excelFileName, setExcelFileName] = useState<string>('');

  // Laporan Filters
  const [lapDateMode, setLapDateMode] = useState<'ACTIVE' | 'ALL'>('ACTIVE');
  const [lapBank, setLapBank] = useState<string>('SEMUA');
  const [lapStatusSaldo, setLapStatusSaldo] = useState<string>('SEMUA');
  const [lapStatusDrop, setLapStatusDrop] = useState<string>('SEMUA');
  const [lapSearch, setLapSearch] = useState<string>('');
  const [lapPersenSort, setLapPersenSort] = useState<'none' | 'asc' | 'desc'>('none');

  // Modals & Toasts
  const [toast, setToast] = useState<{ message: string; type: 'success' | 'error' } | null>(null);
  const [confirmState, setConfirmState] = useState<{ title: string; message: string; onConfirm: () => void } | null>(null);

  // Modal Form states
  const [saldoModal, setSaldoModal] = useState<{ mode: 'create' | 'edit'; item?: SaldoLog; titleOverride?: string } | null>(null);
  const [masterModal, setMasterModal] = useState<{ mode: 'create' | 'edit'; item?: MasterAtm } | null>(null);
  const [userModal, setUserModal] = useState<{ mode: 'create' | 'edit'; item?: UserAccount } | null>(null);

  // Form controlled values
  const [fSaldoTgl, setFSaldoTgl] = useState(todayISO());
  const [fSaldoJam, setFSaldoJam] = useState('11:00');
  const [fSaldoAtm, setFSaldoAtm] = useState('');
  const [fSaldoVal, setFSaldoVal] = useState('');

  const [fAtmId, setFAtmId] = useState('');
  const [fAtmBank, setFAtmBank] = useState<BankCode>('BNI');
  const [fAtmTipe, setFAtmTipe] = useState<MachineType>('ATM');
  const [fAtmStatus, setFAtmStatus] = useState<'Aktif' | 'Nonaktif'>('Aktif');
  const [fAtmLokasi, setFAtmLokasi] = useState('');
  const [fAtmKap, setFAtmKap] = useState('800000000');
  const [fAtmUrg, setFAtmUrg] = useState('20');
  const [fAtmKet, setFAtmKet] = useState('');

  // Pengisian Denom Filter & Modal state
  const [denomBankFilter, setDenomBankFilter] = useState<string>('SEMUA');
  const [denomSearch, setDenomSearch] = useState<string>('');
  const [denomModal, setDenomModal] = useState<{ mode: 'create' | 'edit'; item?: PengisianDenom; titleOverride?: string } | null>(null);
  const [fDenTgl, setFDenTgl] = useState(todayISO());
  const [fDenJam, setFDenJam] = useState('11:00');
  const [fDenAtm, setFDenAtm] = useState('');
  const [fDen20k, setFDen20k] = useState('0');
  const [fDen50k, setFDen50k] = useState('0');
  const [fDen100k, setFDen100k] = useState('0');
  const [fDenKet, setFDenKet] = useState('');
  const [fDenUpdateSaldo, setFDenUpdateSaldo] = useState(true);

  const [fUsrName, setFUsrName] = useState('');
  const [fUsrFull, setFUsrFull] = useState('');
  const [fUsrPass, setFUsrPass] = useState('');
  const [fUsrRole, setFUsrRole] = useState<UserRole>('Operator');
  const [fUsrStatus, setFUsrStatus] = useState<'Aktif' | 'Nonaktif'>('Aktif');
  const [fUsrBank, setFUsrBank] = useState('SEMUA');

  const notify = (message: string, type: 'success' | 'error' = 'success') => {
    setToast({ message, type });
    setTimeout(() => setToast(null), 3500);
  };

  const allowedBanks = useMemo<BankCode[]>(() => {
    if (!currentUser || currentUser.aksesBank.toUpperCase() === 'SEMUA') return BANKS;
    const parts = currentUser.aksesBank.split(',').map((s) => s.trim().toUpperCase());
    return BANKS.filter((b) => parts.includes(b));
  }, [currentUser]);

  const handleLogin = (e: React.FormEvent) => {
    e.preventDefault();
    setLoginError('');
    const uname = loginUsername.trim().toLowerCase();
    const found = users.find((u) => u.username.toLowerCase() === uname);
    if (!found) {
      setLoginError('Username tidak ditemukan dalam database.');
      return;
    }
    if (found.status !== 'Aktif') {
      setLoginError('Akun Anda berstatus Nonaktif. Hubungi Administrator.');
      return;
    }
    if (found.password !== loginPassword) {
      setLoginError('Password yang Anda masukkan salah.');
      return;
    }
    setCurrentUser(found);
    setActiveTab('dashboard');
    notify(`Selamat datang, ${found.namaLengkap}`);
  };

  const handleLogout = () => {
    setCurrentUser(null);
    setLoginPassword('');
    setLoginError('');
  };

  const handleResetDemoData = () => {
    const freshMasters = createInitialMasterAtms();
    setUsers(createInitialUsers());
    setMasters(freshMasters);
    setSaldoLogs(createInitialSaldoLogs(freshMasters));
    setPengisianDenoms(createInitialPengisianDenoms(freshMasters));
    setSelectedDate(todayISO());
    setDashboardBankFilter('SEMUA');
    setDashboardHourFilter('LATEST');
    setDashboardStatusTab('ALL');
    notify('Data simulasi dikembalikan ke kondisi awal.');
  };

  const availableDates = useMemo(() => {
    const dateSet = new Set<string>();
    saldoLogs.forEach((l) => {
      if (allowedBanks.includes(l.bank) && l.tanggal) dateSet.add(l.tanggal);
    });
    pengisianDenoms.forEach((p) => {
      if (allowedBanks.includes(p.bank) && p.tanggal) dateSet.add(p.tanggal);
    });
    return Array.from(dateSet).sort((a, b) => b.localeCompare(a));
  }, [saldoLogs, pengisianDenoms, allowedBanks]);

  const handleSelectDate = (nextDate: string) => {
    setSelectedDate(nextDate || todayISO());
    setDashboardHourFilter('LATEST');
  };

  // Dashboard Analytics Computation
  const dashboardData = useMemo(() => {
    const permittedLogs = saldoLogs.filter((l) => allowedBanks.includes(l.bank));
    const logsOnDate = permittedLogs
      .filter((l) => l.tanggal === selectedDate)
      .sort((a, b) => `${a.tanggal} ${a.jam}`.localeCompare(`${b.tanggal} ${b.jam}`));

    const availableHours = Array.from(new Set(logsOnDate.map((l) => l.jam))).sort();
    const effectiveHourFilter =
      dashboardHourFilter === 'LATEST' || availableHours.includes(dashboardHourFilter)
        ? dashboardHourFilter
        : 'LATEST';

    const snapshotMap = new Map<string, SaldoLog>();
    logsOnDate
      .filter((l) => effectiveHourFilter === 'LATEST' || l.jam === effectiveHourFilter)
      .forEach((l) => snapshotMap.set(l.idAtm, l));
    const snapshotAll = Array.from(snapshotMap.values());

    const bankSummary: BankSummaryItem[] = allowedBanks.map((bank) => {
      const units = snapshotAll.filter((u) => u.bank === bank);
      const totalSaldo = units.reduce((acc, u) => acc + u.saldoSekarang, 0);
      const totalKapasitas = units.reduce((acc, u) => acc + u.kapasitasMax, 0);
      return {
        bank,
        totalSaldo,
        totalKapasitas,
        persenRata: totalKapasitas > 0 ? Number(((totalSaldo / totalKapasitas) * 100).toFixed(2)) : 0,
        jumlahUnit: units.length,
        jumlahUrgent: units.filter((u) => u.persenSaldo < 20).length,
        jumlahNoDrop: units.filter((u) => u.statusPenurunan === 'Tidak Ada Penurunan Saldo').length,
        penurunanTerakhir: units.reduce((acc, u) => acc + (u.penurunanSaldo > 0 ? u.penurunanSaldo : 0), 0),
      };
    });

    const filteredLatest =
      dashboardBankFilter === 'SEMUA'
        ? snapshotAll
        : snapshotAll.filter((l) => l.bank === dashboardBankFilter);

    const urgentUnits = filteredLatest
      .filter((u) => u.persenSaldo < 20)
      .sort((a, b) => a.persenSaldo - b.persenSaldo);

    const noDropUnits = filteredLatest.filter((u) => u.statusPenurunan === 'Tidak Ada Penurunan Saldo');
    const dropUnits = filteredLatest.filter((u) => u.penurunanSaldo > 0);

    const totalSaldo = filteredLatest.reduce((acc, u) => acc + u.saldoSekarang, 0);
    const totalKapasitas = filteredLatest.reduce((acc, u) => acc + u.kapasitasMax, 0);
    const totalPenurunanTerakhir = dropUnits.reduce((acc, u) => acc + u.penurunanSaldo, 0);

    const hoursMap = new Map<string, HourlyTrendItem>();
    logsOnDate
      .filter((l) => dashboardBankFilter === 'SEMUA' || l.bank === dashboardBankFilter)
      .forEach((l) => {
        const existing = hoursMap.get(l.jam) || {
          jam: l.jam,
          totalSaldo: 0,
          totalPenurunan: 0,
          byBank: { BNI: 0, BSI: 0, DANAMON: 0, BTN: 0, MEGA: 0 },
        };
        existing.totalSaldo += l.saldoSekarang;
        if (l.penurunanSaldo > 0) existing.totalPenurunan += l.penurunanSaldo;
        existing.byBank[l.bank] = (existing.byBank[l.bank] || 0) + l.saldoSekarang;
        hoursMap.set(l.jam, existing);
      });

    const hourlyTrend = Array.from(hoursMap.values()).sort((a, b) => a.jam.localeCompare(b.jam));

    const tableRows = filteredLatest
      .filter((r) => {
        if (dashboardStatusTab === 'URGENT') return r.persenSaldo < 20;
        if (dashboardStatusTab === 'NO_DROP') return r.statusPenurunan === 'Tidak Ada Penurunan Saldo';
        if (dashboardStatusTab === 'AMAN') return r.persenSaldo >= 35;
        return true;
      })
      .sort((a, b) =>
        dashboardPersenSort === 'asc'
          ? a.persenSaldo - b.persenSaldo
          : b.persenSaldo - a.persenSaldo
      );

    const pengisianFiltered = pengisianDenoms.filter(
      (p) =>
        allowedBanks.includes(p.bank) &&
        p.tanggal === selectedDate &&
        (dashboardBankFilter === 'SEMUA' || p.bank === dashboardBankFilter)
    );
    const pengisianSummary = {
      count: pengisianFiltered.length,
      totalNominal: pengisianFiltered.reduce((acc, p) => acc + p.totalNominal, 0),
      totalLbr20k: pengisianFiltered.reduce((acc, p) => acc + p.lbr20k, 0),
      totalNominal20k: pengisianFiltered.reduce((acc, p) => acc + p.lbr20k * 20_000, 0),
      totalLbr50k: pengisianFiltered.reduce((acc, p) => acc + p.lbr50k, 0),
      totalNominal50k: pengisianFiltered.reduce((acc, p) => acc + p.lbr50k * 50_000, 0),
      totalLbr100k: pengisianFiltered.reduce((acc, p) => acc + p.lbr100k, 0),
      totalNominal100k: pengisianFiltered.reduce((acc, p) => acc + p.lbr100k * 100_000, 0),
    };

    return {
      availableHours,
      totalUnitAkt: masters.filter((m) => allowedBanks.includes(m.bank) && m.statusMesin === 'Aktif').length,
      totalMonitor: filteredLatest.length,
      totalSaldo,
      totalKapasitas,
      rataPersen: totalKapasitas > 0 ? Number(((totalSaldo / totalKapasitas) * 100).toFixed(2)) : 0,
      urgentUnits,
      noDropUnits,
      dropUnitsCount: dropUnits.length,
      totalPenurunanTerakhir,
      bankSummary,
      hourlyTrend,
      tableRows,
      pengisianSummary,
    };
  }, [saldoLogs, pengisianDenoms, masters, allowedBanks, selectedDate, dashboardBankFilter, dashboardHourFilter, dashboardStatusTab, dashboardPersenSort]);

  const filteredPengisianDenoms = useMemo(() => {
    const q = denomSearch.trim().toLowerCase();
    return pengisianDenoms
      .filter((p) => allowedBanks.includes(p.bank))
      .filter((p) => !selectedDate || p.tanggal === selectedDate)
      .filter((p) => denomBankFilter === 'SEMUA' || p.bank === denomBankFilter)
      .filter((p) => !q || p.idAtm.toLowerCase().includes(q) || p.lokasi.toLowerCase().includes(q) || p.keterangan.toLowerCase().includes(q))
      .sort((a, b) => `${b.tanggal} ${b.jam} ${b.idPengisian}`.localeCompare(`${a.tanggal} ${a.jam} ${a.idPengisian}`));
  }, [pengisianDenoms, allowedBanks, selectedDate, denomBankFilter, denomSearch]);

  const selectedAtmHistory = useMemo(() => {
    if (!detailAtmId) return null;
    const master = masters.find((m) => m.idAtm === detailAtmId);
    const logs = saldoLogs
      .filter((l) => l.idAtm === detailAtmId && l.tanggal === selectedDate)
      .sort((a, b) => a.jam.localeCompare(b.jam));
    return { master, logs };
  }, [detailAtmId, masters, saldoLogs, selectedDate]);

  const filteredSaldoLogs = useMemo(() => {
    return saldoLogs
      .filter((l) => allowedBanks.includes(l.bank))
      .filter((l) => !selectedDate || l.tanggal === selectedDate)
      .filter((l) => saldoBankFilter === 'SEMUA' || l.bank === saldoBankFilter)
      .sort((a, b) => {
        if (saldoPersenSort === 'asc') return a.persenSaldo - b.persenSaldo;
        if (saldoPersenSort === 'desc') return b.persenSaldo - a.persenSaldo;
        return `${b.tanggal} ${b.jam} ${b.idLog}`.localeCompare(`${a.tanggal} ${a.jam} ${a.idLog}`);
      });
  }, [saldoLogs, allowedBanks, selectedDate, saldoBankFilter, saldoPersenSort]);

  const filteredLaporan = useMemo(() => {
    const q = lapSearch.trim().toLowerCase();
    return saldoLogs
      .filter((l) => allowedBanks.includes(l.bank))
      .filter((l) => lapDateMode === 'ALL' || !selectedDate || l.tanggal === selectedDate)
      .filter((l) => lapBank === 'SEMUA' || l.bank === lapBank)
      .filter((l) => lapStatusSaldo === 'SEMUA' || l.statusSaldo === lapStatusSaldo)
      .filter((l) => lapStatusDrop === 'SEMUA' || l.statusPenurunan === lapStatusDrop)
      .filter((l) => !q || l.idAtm.toLowerCase().includes(q) || l.lokasi.toLowerCase().includes(q))
      .sort((a, b) => {
        if (lapPersenSort === 'asc') return a.persenSaldo - b.persenSaldo;
        if (lapPersenSort === 'desc') return b.persenSaldo - a.persenSaldo;
        return `${b.tanggal} ${b.jam}`.localeCompare(`${a.tanggal} ${a.jam}`);
      });
  }, [saldoLogs, allowedBanks, lapDateMode, selectedDate, lapBank, lapStatusSaldo, lapStatusDrop, lapSearch, lapPersenSort]);

  const pengisianByAtmDateMap = useMemo(() => {
    const map = new Map<string, { totalNominal: number; count: number; lbr20k: number; lbr50k: number; lbr100k: number }>();
    pengisianDenoms.forEach((p) => {
      const key = `${p.tanggal}|${p.idAtm}`;
      const existing = map.get(key) || { totalNominal: 0, count: 0, lbr20k: 0, lbr50k: 0, lbr100k: 0 };
      existing.totalNominal += p.totalNominal;
      existing.count += 1;
      existing.lbr20k += p.lbr20k;
      existing.lbr50k += p.lbr50k;
      existing.lbr100k += p.lbr100k;
      map.set(key, existing);
    });
    return map;
  }, [pengisianDenoms]);

  const laporanTotalPengisian = useMemo(() => {
    const seen = new Set<string>();
    let total = 0;
    filteredLaporan.forEach((r) => {
      const key = `${r.tanggal}|${r.idAtm}`;
      if (!seen.has(key)) {
        seen.add(key);
        total += pengisianByAtmDateMap.get(key)?.totalNominal || 0;
      }
    });
    return total;
  }, [filteredLaporan, pengisianByAtmDateMap]);

  const handleDownloadTemplate = () => {
    const rows = [
      { Tanggal: selectedDate, Jam: '11:00', ID_ATM: 'BNI-ATM-001', Bank: 'BNI', Tipe_Mesin: 'ATM', Lokasi: 'Lobby Utama Kantor Pusat', Kapasitas_Max: 800_000_000, Saldo_Sekarang: 130_000_000 },
      { Tanggal: selectedDate, Jam: '11:00', ID_ATM: 'BSI-ATM-001', Bank: 'BSI', Tipe_Mesin: 'ATM', Lokasi: 'Area Pelayanan Syariah', Kapasitas_Max: 800_000_000, Saldo_Sekarang: 105_000_000 },
      { Tanggal: selectedDate, Jam: '11:00', ID_ATM: 'DMN-ATM-001', Bank: 'DANAMON', Tipe_Mesin: 'ATM', Lokasi: 'Kantin & Plaza Selatan', Kapasitas_Max: 600_000_000, Saldo_Sekarang: 240_000_000 },
      { Tanggal: selectedDate, Jam: '11:00', ID_ATM: 'BTN-ATM-001', Bank: 'BTN', Tipe_Mesin: 'ATM', Lokasi: 'Loket Kredit KPR', Kapasitas_Max: 700_000_000, Saldo_Sekarang: 480_000_000 },
      { Tanggal: selectedDate, Jam: '11:00', ID_ATM: 'MGA-ATM-001', Bank: 'MEGA', Tipe_Mesin: 'ATM', Lokasi: 'Lobby Tower B', Kapasitas_Max: 600_000_000, Saldo_Sekarang: 90_000_000 },
    ];
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Template_Saldo_Perjam');
    XLSX.writeFile(wb, 'Template_Saldo_ATM_CRM.xlsx');
    notify('Template Excel berhasil diunduh.');
  };

  const handleExcelFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setExcelFileName(file.name);

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const data = new Uint8Array(evt.target?.result as ArrayBuffer);
        const wb = XLSX.read(data, { type: 'array' });
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const json = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, { defval: '' });

        const parsed: ExcelPreviewRow[] = [];
        json.forEach((r) => {
          const bank = parseBankCode(String(pickCol(r, ['bank', 'namabank', 'kodebank']) || ''));
          const idAtm = String(pickCol(r, ['idatm', 'terminalid', 'kodeatm', 'tid', 'idmesin']) || '')
            .toUpperCase()
            .trim();
          if (!bank || !idAtm) return;

          const saldoRaw = pickCol(r, ['saldosekarang', 'saldo', 'nominal', 'sisasaldo', 'balance']);
          const capRaw = pickCol(r, ['kapasitasmax', 'kapasitas', 'limit', 'maxsaldo']);
          const tipeRaw = String(pickCol(r, ['tipemesin', 'tipe', 'jenis']) || 'ATM').toUpperCase();
          const tipeMesin: MachineType = tipeRaw.includes('CRM') ? 'CRM' : 'ATM';

          const rawJam = String(pickCol(r, ['jam', 'waktu', 'pukul', 'time']) || '11:00').trim();
          const jamMatch = rawJam.match(/^(\d{1,2})[:.](\d{2})/);
          const jam = jamMatch ? `${jamMatch[1].padStart(2, '0')}:${jamMatch[2]}` : '11:00';

          parsed.push({
            tanggal: String(pickCol(r, ['tanggal', 'tgl', 'date']) || selectedDate).trim(),
            jam,
            idAtm,
            bank,
            tipeMesin,
            lokasi: String(pickCol(r, ['lokasi', 'cabang', 'area']) || 'Lokasi Import Excel').trim(),
            kapasitasMax: Number(String(capRaw).replace(/[^0-9.-]/g, '')) || 800_000_000,
            saldoSekarang: Number(String(saldoRaw).replace(/[^0-9.-]/g, '')) || 0,
          });
        });

        if (parsed.length === 0) {
          notify('Tidak ada baris valid untuk bank BNI, BSI, DANAMON, BTN, atau MEGA.', 'error');
          return;
        }
        setExcelPreview(parsed);
        notify(`${parsed.length} baris dari Excel siap diimpor.`);
      } catch {
        notify('Gagal membaca file Excel. Pastikan format .xlsx, .xls, atau .csv valid.', 'error');
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const handleCommitExcelImport = () => {
    if (excelPreview.length === 0) return;
    let nextMasters = [...masters];
    const nextLogs = [...saldoLogs];
    let maxSeq = nextLogs.reduce((max, l) => {
      const m = l.idLog.match(/(\d+)$/);
      return m ? Math.max(max, parseInt(m[1], 10)) : max;
    }, 0);
    const ts = nowTimestamp();

    const sorted = [...excelPreview].sort((a, b) => `${a.tanggal} ${a.jam}`.localeCompare(`${b.tanggal} ${b.jam}`));
    sorted.forEach((row) => {
      let master = nextMasters.find((m) => m.idAtm === row.idAtm);
      if (!master) {
        master = {
          idAtm: row.idAtm,
          bank: row.bank,
          tipeMesin: row.tipeMesin,
          lokasi: row.lokasi,
          kapasitasMax: row.kapasitasMax,
          batasUrgent: 20,
          statusMesin: 'Aktif',
          keterangan: 'Auto-register dari Excel',
          diperbaruiPada: ts,
        };
        nextMasters = [...nextMasters, master];
      }

      const metrics = computeMetrics(row.idAtm, row.tanggal, row.jam, master.kapasitasMax, row.saldoSekarang, nextLogs);
      maxSeq++;
      nextLogs.push({
        idLog: `LOG-${String(maxSeq).padStart(4, '0')}`,
        tanggal: row.tanggal,
        jam: row.jam,
        idAtm: row.idAtm,
        bank: row.bank,
        tipeMesin: master.tipeMesin,
        lokasi: master.lokasi,
        kapasitasMax: master.kapasitasMax,
        saldoSebelumnya: metrics.saldoSebelumnya,
        saldoSekarang: row.saldoSekarang,
        penurunanSaldo: metrics.penurunanSaldo,
        persenSaldo: metrics.persenSaldo,
        statusSaldo: metrics.statusSaldo,
        statusPenurunan: metrics.statusPenurunan,
        sumberInput: `Excel: ${excelFileName}`,
        diinputOleh: currentUser?.username || 'admin',
        waktuInput: ts,
      });
    });

    setMasters(nextMasters);
    setSaldoLogs(nextLogs);
    setExcelPreview([]);
    setExcelFileName('');
    notify(`Berhasil mengimpor ${sorted.length} data saldo per jam.`);
  };

  const openReplenishModal = (unit: SaldoLog) => {
    const nextHourNum = Math.min(23, (parseInt(unit.jam.split(':')[0], 10) || 10) + 1);
    const nextJam = `${String(nextHourNum).padStart(2, '0')}:00`;
    setDenomModal({ mode: 'create', titleOverride: `Catat Pengisian Denom · ${unit.idAtm}` });
    setFDenTgl(unit.tanggal);
    setFDenJam(nextJam);
    setFDenAtm(unit.idAtm);
    setFDen20k('0');
    setFDen50k('1000');
    setFDen100k('2000');
    setFDenKet(`Pengisian kas unit urgent (${unit.persenSaldo}%)`);
    setFDenUpdateSaldo(true);
  };

  const openDenomModal = (mode: 'create' | 'edit', item?: PengisianDenom) => {
    setDenomModal({ mode, item });
    setFDenTgl(item ? item.tanggal : selectedDate);
    setFDenJam(item ? item.jam : `${String(new Date().getHours()).padStart(2, '0')}:00`);
    setFDenAtm(item ? item.idAtm : masters.filter((m) => allowedBanks.includes(m.bank))[0]?.idAtm || '');
    setFDen20k(item ? String(item.lbr20k) : '0');
    setFDen50k(item ? String(item.lbr50k) : '1000');
    setFDen100k(item ? String(item.lbr100k) : '2000');
    setFDenKet(item ? item.keterangan : '');
    setFDenUpdateSaldo(mode === 'create');
  };

  const handleSaveDenom = (e: React.FormEvent) => {
    e.preventDefault();
    const master = masters.find((m) => m.idAtm === fDenAtm);
    if (!master) return;
    const l20 = Math.max(0, Math.floor(Number(fDen20k) || 0));
    const l50 = Math.max(0, Math.floor(Number(fDen50k) || 0));
    const l100 = Math.max(0, Math.floor(Number(fDen100k) || 0));
    const totalNominal = calcDenomTotal(l20, l50, l100);
    if (totalNominal <= 0) {
      notify('Masukkan minimal 1 lembar pada salah satu pecahan (20.000 / 50.000 / 100.000).', 'error');
      return;
    }
    const ts = nowTimestamp();

    if (denomModal?.mode === 'edit' && denomModal.item) {
      const targetId = denomModal.item.idPengisian;
      setPengisianDenoms((prev) =>
        prev.map((p) =>
          p.idPengisian === targetId
            ? {
                ...p,
                tanggal: fDenTgl,
                jam: fDenJam,
                idAtm: master.idAtm,
                bank: master.bank,
                tipeMesin: master.tipeMesin,
                lokasi: master.lokasi,
                lbr20k: l20,
                lbr50k: l50,
                lbr100k: l100,
                totalNominal,
                keterangan: fDenKet.trim(),
                diinputOleh: currentUser?.username || 'admin',
                waktuInput: ts,
              }
            : p
        )
      );
      notify(`Pengisian denom ${targetId} (${formatRp(totalNominal)}) berhasil diperbarui.`);
    } else {
      const maxSeq = pengisianDenoms.reduce((max, p) => {
        const m = p.idPengisian.match(/(\d+)$/);
        return m ? Math.max(max, parseInt(m[1], 10)) : max;
      }, 0);
      const idPengisian = `FIL-${String(maxSeq + 1).padStart(4, '0')}`;
      setPengisianDenoms((prev) => [
        ...prev,
        {
          idPengisian,
          tanggal: fDenTgl,
          jam: fDenJam,
          idAtm: master.idAtm,
          bank: master.bank,
          tipeMesin: master.tipeMesin,
          lokasi: master.lokasi,
          lbr20k: l20,
          lbr50k: l50,
          lbr100k: l100,
          totalNominal,
          keterangan: fDenKet.trim() || 'Pengisian kas denom',
          diinputOleh: currentUser?.username || 'admin',
          waktuInput: ts,
        },
      ]);

      if (fDenUpdateSaldo) {
        const prevUnitLogs = saldoLogs
          .filter((l) => l.idAtm === master.idAtm && `${l.tanggal} ${l.jam}` < `${fDenTgl} ${fDenJam}`)
          .sort((a, b) => `${b.tanggal} ${b.jam}`.localeCompare(`${a.tanggal} ${a.jam}`));
        const lastSaldo = prevUnitLogs.length > 0 ? prevUnitLogs[0].saldoSekarang : 0;
        const newSaldo = Math.min(master.kapasitasMax, lastSaldo + totalNominal);
        const logSeq = saldoLogs.reduce((max, l) => {
          const m = l.idLog.match(/(\d+)$/);
          return m ? Math.max(max, parseInt(m[1], 10)) : max;
        }, 0);
        const idLog = `LOG-${String(logSeq + 1).padStart(4, '0')}`;
        const metrics = computeMetrics(master.idAtm, fDenTgl, fDenJam, master.kapasitasMax, newSaldo, saldoLogs);
        setSaldoLogs((prev) => [
          ...prev,
          {
            idLog,
            tanggal: fDenTgl,
            jam: fDenJam,
            idAtm: master.idAtm,
            bank: master.bank,
            tipeMesin: master.tipeMesin,
            lokasi: master.lokasi,
            kapasitasMax: master.kapasitasMax,
            saldoSebelumnya: metrics.saldoSebelumnya,
            saldoSekarang: newSaldo,
            penurunanSaldo: metrics.penurunanSaldo,
            persenSaldo: metrics.persenSaldo,
            statusSaldo: metrics.statusSaldo,
            statusPenurunan: metrics.statusPenurunan,
            sumberInput: `Pengisian Denom (${idPengisian})`,
            diinputOleh: currentUser?.username || 'admin',
            waktuInput: ts,
          },
        ]);
      }
      notify(`Pengisian ${idPengisian} sebesar ${formatRp(totalNominal)} berhasil dicatat.`);
    }
    setDenomModal(null);
  };

  const openSaldoModal = (mode: 'create' | 'edit', item?: SaldoLog) => {
    setSaldoModal({ mode, item });
    setFSaldoTgl(item ? item.tanggal : selectedDate);
    setFSaldoJam(item ? item.jam : `${String(new Date().getHours()).padStart(2, '0')}:00`);
    setFSaldoAtm(item ? item.idAtm : masters[0]?.idAtm || '');
    setFSaldoVal(item ? String(item.saldoSekarang) : '');
  };

  const handleSaveSaldo = (e: React.FormEvent) => {
    e.preventDefault();
    const master = masters.find((m) => m.idAtm === fSaldoAtm);
    if (!master) return;
    const valNum = Number(fSaldoVal) || 0;
    const ts = nowTimestamp();

    if (saldoModal?.mode === 'edit' && saldoModal.item) {
      const targetId = saldoModal.item.idLog;
      const metrics = computeMetrics(master.idAtm, fSaldoTgl, fSaldoJam, master.kapasitasMax, valNum, saldoLogs, targetId);
      setSaldoLogs((prev) =>
        prev.map((l) =>
          l.idLog === targetId
            ? {
                ...l,
                tanggal: fSaldoTgl,
                jam: fSaldoJam,
                idAtm: master.idAtm,
                bank: master.bank,
                tipeMesin: master.tipeMesin,
                lokasi: master.lokasi,
                kapasitasMax: master.kapasitasMax,
                saldoSebelumnya: metrics.saldoSebelumnya,
                saldoSekarang: valNum,
                penurunanSaldo: metrics.penurunanSaldo,
                persenSaldo: metrics.persenSaldo,
                statusSaldo: metrics.statusSaldo,
                statusPenurunan: metrics.statusPenurunan,
                diinputOleh: currentUser?.username || 'admin',
                waktuInput: ts,
              }
            : l
        )
      );
      notify(`Log saldo ${targetId} berhasil diperbarui.`);
    } else {
      const maxSeq = saldoLogs.reduce((max, l) => {
        const m = l.idLog.match(/(\d+)$/);
        return m ? Math.max(max, parseInt(m[1], 10)) : max;
      }, 0);
      const idLog = `LOG-${String(maxSeq + 1).padStart(4, '0')}`;
      const metrics = computeMetrics(master.idAtm, fSaldoTgl, fSaldoJam, master.kapasitasMax, valNum, saldoLogs);
      setSaldoLogs((prev) => [
        ...prev,
        {
          idLog,
          tanggal: fSaldoTgl,
          jam: fSaldoJam,
          idAtm: master.idAtm,
          bank: master.bank,
          tipeMesin: master.tipeMesin,
          lokasi: master.lokasi,
          kapasitasMax: master.kapasitasMax,
          saldoSebelumnya: metrics.saldoSebelumnya,
          saldoSekarang: valNum,
          penurunanSaldo: metrics.penurunanSaldo,
          persenSaldo: metrics.persenSaldo,
          statusSaldo: metrics.statusSaldo,
          statusPenurunan: metrics.statusPenurunan,
          sumberInput: saldoModal?.titleOverride ? 'Pengisian Kas' : 'Input Manual',
          diinputOleh: currentUser?.username || 'admin',
          waktuInput: ts,
        },
      ]);
      notify(`Data saldo ${idLog} (${master.idAtm}) berhasil disimpan.`);
    }
    setSaldoModal(null);
  };

  const openMasterModal = (mode: 'create' | 'edit', item?: MasterAtm) => {
    setMasterModal({ mode, item });
    setFAtmId(item ? item.idAtm : '');
    setFAtmBank(item ? item.bank : 'BNI');
    setFAtmTipe(item ? item.tipeMesin : 'ATM');
    setFAtmStatus(item ? item.statusMesin : 'Aktif');
    setFAtmLokasi(item ? item.lokasi : '');
    setFAtmKap(item ? String(item.kapasitasMax) : '800000000');
    setFAtmUrg(item ? String(item.batasUrgent) : '20');
    setFAtmKet(item ? item.keterangan : '');
  };

  const handleSaveMaster = (e: React.FormEvent) => {
    e.preventDefault();
    const idClean = fAtmId.trim().toUpperCase();
    if (!idClean) return;
    const ts = nowTimestamp();

    if (masterModal?.mode === 'create') {
      if (masters.some((m) => m.idAtm === idClean)) {
        notify(`ID ATM/CRM "${idClean}" sudah terdaftar.`, 'error');
        return;
      }
      setMasters((prev) => [
        ...prev,
        {
          idAtm: idClean,
          bank: fAtmBank,
          tipeMesin: fAtmTipe,
          lokasi: fAtmLokasi.trim(),
          kapasitasMax: Number(fAtmKap) || 800_000_000,
          batasUrgent: Number(fAtmUrg) || 20,
          statusMesin: fAtmStatus,
          keterangan: fAtmKet.trim(),
          diperbaruiPada: ts,
        },
      ]);
      notify(`Unit ${idClean} berhasil ditambahkan.`);
    } else if (masterModal?.item) {
      setMasters((prev) =>
        prev.map((m) =>
          m.idAtm === masterModal.item!.idAtm
            ? {
                ...m,
                bank: fAtmBank,
                tipeMesin: fAtmTipe,
                lokasi: fAtmLokasi.trim(),
                kapasitasMax: Number(fAtmKap) || 800_000_000,
                batasUrgent: Number(fAtmUrg) || 20,
                statusMesin: fAtmStatus,
                keterangan: fAtmKet.trim(),
                diperbaruiPada: ts,
              }
            : m
        )
      );
      notify(`Unit ${masterModal.item.idAtm} berhasil diperbarui.`);
    }
    setMasterModal(null);
  };

  const openUserModal = (mode: 'create' | 'edit', item?: UserAccount) => {
    setUserModal({ mode, item });
    setFUsrName(item ? item.username : '');
    setFUsrFull(item ? item.namaLengkap : '');
    setFUsrPass('');
    setFUsrRole(item ? item.role : 'Operator');
    setFUsrStatus(item ? item.status : 'Aktif');
    setFUsrBank(item ? item.aksesBank : 'SEMUA');
  };

  const handleSaveUser = (e: React.FormEvent) => {
    e.preventDefault();
    const uname = fUsrName.trim();
    if (!uname) return;
    const ts = nowTimestamp();

    if (userModal?.mode === 'create') {
      if (users.some((u) => u.username.toLowerCase() === uname.toLowerCase())) {
        notify(`Username "${uname}" sudah digunakan.`, 'error');
        return;
      }
      const maxSeq = users.reduce((max, u) => {
        const m = u.idUser.match(/(\d+)$/);
        return m ? Math.max(max, parseInt(m[1], 10)) : max;
      }, 0);
      setUsers((prev) => [
        ...prev,
        {
          idUser: `USR-${String(maxSeq + 1).padStart(3, '0')}`,
          username: uname,
          password: fUsrPass || '123456',
          namaLengkap: fUsrFull.trim() || uname,
          role: fUsrRole,
          aksesBank: fUsrBank.trim().toUpperCase() || 'SEMUA',
          status: fUsrStatus,
          dibuatPada: ts,
          diperbaruiPada: ts,
        },
      ]);
      notify(`User ${uname} berhasil dibuat.`);
    } else if (userModal?.item) {
      setUsers((prev) =>
        prev.map((u) =>
          u.idUser === userModal.item!.idUser
            ? {
                ...u,
                username: uname,
                namaLengkap: fUsrFull.trim(),
                password: fUsrPass ? fUsrPass : u.password,
                role: fUsrRole,
                aksesBank: fUsrBank.trim().toUpperCase(),
                status: fUsrStatus,
                diperbaruiPada: ts,
              }
            : u
        )
      );
      notify(`Data user ${uname} berhasil diperbarui.`);
    }
    setUserModal(null);
  };

  const handleExportReportExcel = () => {
    if (filteredLaporan.length === 0) {
      notify('Tidak ada data laporan untuk diekspor.', 'error');
      return;
    }
    const exportRows = filteredLaporan.map((r) => ({
      idLog: r.idLog,
      tanggal: r.tanggal,
      jam: r.jam,
      idAtm: r.idAtm,
      bank: r.bank,
      tipeMesin: r.tipeMesin,
      lokasi: r.lokasi,
      kapasitasMax: r.kapasitasMax,
      saldoSebelumnya: r.saldoSebelumnya,
      saldoSekarang: r.saldoSekarang,
      penurunanSaldo: r.penurunanSaldo,
      persenSaldo: r.persenSaldo,
      statusSaldo: r.statusSaldo,
      jumlahPengisian: pengisianByAtmDateMap.get(`${r.tanggal}|${r.idAtm}`)?.totalNominal || 0,
      statusPenurunan: r.statusPenurunan,
      sumberInput: r.sumberInput,
      diinputOleh: r.diinputOleh,
    }));
    const ws = XLSX.utils.json_to_sheet(exportRows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Laporan_Saldo_ATM');
    XLSX.writeFile(wb, `Laporan_Monitoring_ATM_${selectedDate}.xlsx`);
    notify('Laporan Excel berhasil diunduh.');
  };

  /* ============================================================================
   * RENDER: LOGIN VIEW (Variation 3 Obsidian Terminal)
   * ============================================================================ */
  if (!currentUser) {
    return (
      <div className="min-h-screen grid grid-cols-1 lg:grid-cols-12 bg-[#0C0C0E] text-[#E0E0E6]">
        <div className="hidden lg:flex lg:col-span-7 flex-col justify-between p-14 terminal-grid-bg border-r border-[#2A2A2E]">
          <div>
            <div className="text-xs font-bold tracking-widest text-[#FF3E00] uppercase">
              Operasional Kas Perbankan Kantor
            </div>
            <h1 className="font-display text-4xl font-extrabold uppercase tracking-tight text-white mt-5 max-w-xl leading-tight text-balance">
              Terminal Monitoring Saldo ATM &amp; CRM
            </h1>
            <p className="text-zinc-400 mt-4 max-w-lg text-sm leading-relaxed font-sans">
              Pantau pergerakan kas BNI, BSI, DANAMON, BTN, dan MEGA secara real-time per jam.
              Dilengkapi deteksi otomatis saldo urgent dibawah 20%, penurunan kas per jam, dan import lampiran Excel.
            </p>
          </div>

          <div className="grid grid-cols-5 gap-3 pt-8 border-t border-[#2A2A2E]">
            {BANKS.map((b) => (
              <div
                key={b}
                className="bg-[#141417] p-3 border border-[#2A2A2E]"
                style={{ borderTopWidth: '2px', borderTopColor: BANK_PALETTE[b].primary }}
              >
                <div className="flex items-center gap-1.5">
                  <span
                    className="w-2 h-2 rounded-full"
                    style={{ backgroundColor: BANK_PALETTE[b].primary }}
                  />
                  <span className="text-xs font-bold text-white">{b}</span>
                </div>
                <div className="text-[11px] text-zinc-500 mt-1">ATM &amp; CRM</div>
              </div>
            ))}
          </div>
        </div>

        <div className="lg:col-span-5 bg-[#141417] flex items-center justify-center p-8 sm:p-12">
          <div className="w-full max-w-sm">
            <div className="text-[11px] font-bold tracking-wider text-[#FF3E00] uppercase">
              Akses Masuk Terminal
            </div>
            <h2 className="font-display text-2xl font-extrabold text-white mt-1.5 uppercase">
              Login Monitoring ATM
            </h2>
            <p className="text-xs text-zinc-400 mt-1 mb-6 font-sans">
              Masukkan username dan password Anda untuk membuka terminal kas.
            </p>

            {loginError && (
              <div className="mb-4 p-3 bg-[#FF3E00]/10 border border-[#FF3E00]/40 text-xs font-medium text-[#FF3E00]">
                {loginError}
              </div>
            )}

            <form onSubmit={handleLogin} className="space-y-4">
              <div>
                <label htmlFor="loginUser" className="block text-[11px] font-semibold uppercase text-zinc-400 mb-1.5">
                  Username
                </label>
                <input
                  id="loginUser"
                  type="text"
                  value={loginUsername}
                  onChange={(e) => setLoginUsername(e.target.value)}
                  placeholder="Masukkan username"
                  required
                  className="w-full px-3.5 py-2.5 text-sm bg-black text-white border border-[#2A2A2E] focus:outline-none focus:border-[#FF3E00]"
                />
              </div>
              <div>
                <label htmlFor="loginPass" className="block text-[11px] font-semibold uppercase text-zinc-400 mb-1.5">
                  Password
                </label>
                <div className="relative">
                  <input
                    id="loginPass"
                    type={showPassword ? 'text' : 'password'}
                    value={loginPassword}
                    onChange={(e) => setLoginPassword(e.target.value)}
                    placeholder="Masukkan password"
                    required
                    className="w-full px-3.5 py-2.5 pr-10 text-sm bg-black text-white border border-[#2A2A2E] focus:outline-none focus:border-[#FF3E00]"
                  />
                  <button
                    type="button"
                    onClick={() => setShowPassword((v) => !v)}
                    aria-label="Tampilkan password"
                    className="absolute right-3 top-1/2 -translate-y-1/2 text-zinc-500 hover:text-white"
                  >
                    {showPassword ? <EyeOff className="w-4 h-4" /> : <Eye className="w-4 h-4" />}
                  </button>
                </div>
              </div>
              <button
                type="submit"
                className="w-full py-2.5 px-4 bg-[#FF3E00] hover:bg-[#e63800] text-white text-xs font-bold uppercase tracking-wider transition-colors"
              >
                Masuk ke Terminal
              </button>
            </form>

            <div className="mt-6 pt-5 border-t border-[#2A2A2E]">
              <div className="text-[11px] font-semibold uppercase text-zinc-500 mb-2">Akun Uji Cepat:</div>
              <div className="grid grid-cols-2 gap-2">
                <button
                  type="button"
                  onClick={() => {
                    setLoginUsername('admin');
                    setLoginPassword('admin123');
                  }}
                  className="px-3 py-2 text-left bg-black border border-[#2A2A2E] hover:border-[#FF3E00] transition-colors"
                >
                  <div className="text-xs font-bold text-white">Admin (Full CRUD)</div>
                  <div className="text-[11px] font-mono text-[#00FF94]">admin / admin123</div>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setLoginUsername('operator');
                    setLoginPassword('op123');
                  }}
                  className="px-3 py-2 text-left bg-black border border-[#2A2A2E] hover:border-[#00FF94] transition-colors"
                >
                  <div className="text-xs font-bold text-white">Operator</div>
                  <div className="text-[11px] font-mono text-zinc-400">operator / op123</div>
                </button>
              </div>
            </div>
          </div>
        </div>
      </div>
    );
  }

  /* ============================================================================
   * RENDER: MAIN APPLICATION SHELL (Variation 3: 48px Rail + 240px Sidebar + 1fr)
   * ============================================================================ */
  const navItems: { key: TabKey; code: string; label: string; icon: React.ReactNode; adminOnly?: boolean }[] = [
    { key: 'dashboard', code: '01', label: 'Dashboard', icon: <BarChart3 className="w-4 h-4" /> },
    { key: 'inputSaldo', code: '02', label: 'Input Saldo & Excel', icon: <FileSpreadsheet className="w-4 h-4" /> },
    { key: 'pengisianDenom', code: '03', label: 'Pengisian Denom', icon: <Banknote className="w-4 h-4" /> },
    { key: 'masterAtm', code: '04', label: 'Master ATM & CRM', icon: <Database className="w-4 h-4" /> },
    { key: 'laporan', code: '05', label: 'Laporan Data', icon: <FileText className="w-4 h-4" /> },
    { key: 'userAkses', code: '06', label: 'User Akses', icon: <Users className="w-4 h-4" />, adminOnly: true },
    { key: 'appsScript', code: '07', label: 'Apps Script', icon: <Code2 className="w-4 h-4" /> },
  ];

  const visibleNavItems = navItems.filter((item) => !item.adminOnly || currentUser.role === 'Admin');

  const tabHeaderMeta: Record<TabKey, { title: string; subtitle: string }> = {
    dashboard: {
      title: 'Terminal Operasional Saldo ATM & CRM',
      subtitle: 'Klik kartu bank, batang grafik, atau ID mesin untuk memantau detail dan mencatat pengisian kas',
    },
    inputSaldo: {
      title: 'Input Saldo Perjam & Import Excel',
      subtitle: 'Unggah lampiran data Excel BNI, BSI, DANAMON, BTN, MEGA atau input manual (CRUD)',
    },
    pengisianDenom: {
      title: 'Input Pengisian Kas Sesuai Denom',
      subtitle: 'Catat pengisian pecahan Rp 20.000, Rp 50.000, dan Rp 100.000 beserta rekapitulasi ke Dashboard (CRUD)',
    },
    masterAtm: {
      title: 'Master Unit ATM & CRM Kantor',
      subtitle: 'Kelola daftar mesin, kapasitas maksimal kas, dan ambang batas urgent (CRUD)',
    },
    laporan: {
      title: 'Laporan Data Monitoring',
      subtitle: 'Filter histori saldo per jam, cetak laporan, atau ekspor ke file Excel',
    },
    userAkses: {
      title: 'Manajemen User Akses',
      subtitle: 'Kelola akun login, password, role pengguna, dan hak akses bank (CRUD)',
    },
    appsScript: {
      title: 'Kode Apps Script & Panduan Setup',
      subtitle: 'File Code.gs, Index.html, dan tutorial lengkap penempatan di Google Spreadsheet',
    },
  };

  return (
    <div className="min-h-screen lg:h-screen flex bg-[#0C0C0E] text-[#E0E0E6] lg:overflow-hidden">
      {/* Left 48px Icon Rail (Desktop) */}
      <div className="no-print hidden lg:flex w-12 shrink-0 bg-black border-r border-[#2A2A2E] flex-col items-center py-4 gap-4">
        {visibleNavItems.map((item) => {
          const active = activeTab === item.key;
          return (
            <button
              key={`rail-${item.key}`}
              type="button"
              title={item.label}
              onClick={() => setActiveTab(item.key)}
              className={`w-7 h-7 flex items-center justify-center rounded-sm border transition-all ${
                active
                  ? 'border-[#FF3E00] bg-[#FF3E00] text-white'
                  : 'border-[#2A2A2E] text-zinc-500 hover:text-white hover:border-zinc-500'
              }`}
            >
              {item.icon}
            </button>
          );
        })}
      </div>

      {/* Mobile Sidebar Backdrop */}
      {mobileNavOpen && (
        <div
          className="fixed inset-0 bg-black/70 z-30 lg:hidden"
          onClick={() => setMobileNavOpen(false)}
        />
      )}

      {/* 240px Navigation Sidebar */}
      <aside
        className={`no-print fixed lg:static inset-y-0 left-0 z-40 w-60 shrink-0 bg-[#141417] border-r border-[#2A2A2E] flex flex-col p-4 transition-transform duration-200 ${
          mobileNavOpen ? 'translate-x-0' : '-translate-x-full lg:translate-x-0'
        }`}
      >
        <div className="flex items-center justify-between mb-6">
          <div>
            <div className="text-[11px] font-bold text-[#FF3E00] tracking-wider uppercase">
              ATM Monitor Kantor
            </div>
            <div className="text-[11px] text-zinc-500 mt-0.5">
              BNI · BSI · DMN · BTN · MEGA
            </div>
          </div>
          <button
            type="button"
            onClick={() => setMobileNavOpen(false)}
            className="lg:hidden text-zinc-400 hover:text-white"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <nav className="flex-1 overflow-y-auto">
          {visibleNavItems.map((item) => {
            const active = activeTab === item.key;
            return (
              <button
                key={item.key}
                type="button"
                onClick={() => {
                  setActiveTab(item.key);
                  setMobileNavOpen(false);
                }}
                className={`w-full flex items-center justify-between px-3 py-3 text-xs border-b border-[#2A2A2E] transition-colors whitespace-nowrap ${
                  active
                    ? 'bg-black text-white font-bold border-l-2 border-l-[#FF3E00]'
                    : 'text-zinc-300 hover:bg-black hover:text-[#FF3E00]'
                }`}
              >
                <span className="inline-flex items-center gap-2">
                  {item.icon}
                  <span>{item.label}</span>
                </span>
                <span className="text-[10px] text-zinc-600">{item.code}</span>
              </button>
            );
          })}
        </nav>

        <div className="mt-4 p-3 bg-black border border-[#2A2A2E] text-xs space-y-2">
          <div className="text-[10px] uppercase text-zinc-500">Pengguna Aktif:</div>
          <div className="font-bold text-white truncate">{currentUser.namaLengkap}</div>
          <div className="text-[11px] text-zinc-400 truncate">
            {currentUser.role} · {currentUser.aksesBank}
          </div>
          <button
            type="button"
            onClick={handleLogout}
            className="w-full inline-flex items-center justify-center gap-1.5 pt-2 mt-1 border-t border-[#2A2A2E] text-xs font-bold text-[#FF3E00] hover:underline"
          >
            <LogOut className="w-3.5 h-3.5" /> Keluar Sesi
          </button>
        </div>
      </aside>

      {/* Main Content Shell */}
      <div className="flex-1 min-w-0 flex flex-col lg:h-screen overflow-hidden">
        <header className="no-print px-6 py-3.5 border-b border-[#2A2A2E] bg-[#0C0C0E] flex items-center justify-between gap-4 shrink-0">
          <div className="flex items-center gap-3 min-w-0">
            <button
              type="button"
              onClick={() => setMobileNavOpen(true)}
              className="lg:hidden p-2 border border-[#2A2A2E] text-zinc-300 hover:bg-[#141417]"
            >
              <Menu className="w-4 h-4" />
            </button>
            <div className="min-w-0">
              <h1 className="font-display text-base sm:text-lg font-extrabold uppercase tracking-wide text-white truncate">
                {tabHeaderMeta[activeTab].title}
              </h1>
              <p className="text-[11px] text-zinc-400 truncate hidden sm:block font-sans">
                {tabHeaderMeta[activeTab].subtitle}
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-1.5 shrink-0">
            <button
              type="button"
              onClick={handleResetDemoData}
              className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-[11px] font-semibold border border-[#2A2A2E] bg-black text-zinc-200 hover:border-zinc-500 whitespace-nowrap"
            >
              <RotateCcw className="w-3 h-3" /> Reset Simulasi
            </button>

            <div className="inline-flex items-center border border-[#2A2A2E] bg-[#141417]">
              <button
                type="button"
                title="Tanggal Sebelumnya (H-1)"
                onClick={() => handleSelectDate(shiftDateISO(selectedDate, -1))}
                className="px-2 py-1.5 text-zinc-300 hover:text-white hover:bg-black border-r border-[#2A2A2E]"
              >
                <ChevronLeft className="w-3.5 h-3.5" />
              </button>
              <input
                type="date"
                value={selectedDate}
                onChange={(e) => handleSelectDate(e.target.value)}
                className="px-2.5 py-1 text-[11px] font-mono bg-transparent text-white focus:outline-none"
              />
              <button
                type="button"
                title="Tanggal Berikutnya (H+1)"
                onClick={() => handleSelectDate(shiftDateISO(selectedDate, 1))}
                className="px-2 py-1.5 text-zinc-300 hover:text-white hover:bg-black border-l border-[#2A2A2E]"
              >
                <ChevronRight className="w-3.5 h-3.5" />
              </button>
            </div>

            <select
              aria-label="Pilih tanggal riwayat"
              value={availableDates.includes(selectedDate) ? selectedDate : ''}
              onChange={(e) => e.target.value && handleSelectDate(e.target.value)}
              className="hidden md:block px-2.5 py-1.5 text-[11px] font-mono border border-[#2A2A2E] bg-[#141417] text-zinc-200 focus:outline-none focus:border-[#FF3E00]"
            >
              {!availableDates.includes(selectedDate) && (
                <option value="">{selectedDate} (Kosong)</option>
              )}
              {availableDates.map((d) => {
                const t = todayISO();
                const y = shiftDateISO(t, -1);
                const label = d === t ? `${d} (Hari Ini)` : d === y ? `${d} (Kemarin)` : d;
                return (
                  <option key={d} value={d}>
                    {label}
                  </option>
                );
              })}
            </select>

            {selectedDate !== todayISO() && (
              <button
                type="button"
                onClick={() => handleSelectDate(todayISO())}
                className="px-2.5 py-1.5 text-[11px] font-bold border border-[#00FF94]/50 bg-black text-[#00FF94] hover:bg-[#00FF94]/10 whitespace-nowrap"
              >
                Hari Ini
              </button>
            )}
          </div>
        </header>

        <main className="flex-1 overflow-y-auto terminal-grid-bg p-4 sm:p-5 space-y-4">
          {/* ===================== TAB 1: DASHBOARD ===================== */}
          {activeTab === 'dashboard' && (
            <>
              {dashboardData.totalMonitor === 0 && availableDates.length > 0 && (
                <div className="bg-[#141417] border border-amber-500/50 px-4 py-3 flex flex-wrap items-center justify-between gap-3">
                  <div className="text-xs text-amber-300">
                    Belum ada log saldo tercatat pada tanggal <strong>{selectedDate}</strong>. Pilih tanggal sebelumnya yang memiliki data:
                  </div>
                  <div className="flex flex-wrap items-center gap-1.5">
                    {availableDates.slice(0, 5).map((d) => (
                      <button
                        key={d}
                        type="button"
                        onClick={() => handleSelectDate(d)}
                        className="px-2.5 py-1 text-[11px] font-bold border border-[#2A2A2E] bg-black text-zinc-200 hover:border-[#00FF94] hover:text-[#00FF94]"
                      >
                        {d === todayISO() ? `${d} (Hari Ini)` : d === shiftDateISO(todayISO(), -1) ? `${d} (Kemarin)` : d}
                      </button>
                    ))}
                  </div>
                </div>
              )}
              {/* 4-Column High-Density KPI Widgets */}
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
                <div className="bg-[#141417]/90 border border-[#2A2A2E] p-4">
                  <span className="text-[10px] uppercase tracking-wider text-zinc-500 block mb-1.5">
                    Total Saldo Terpantau
                  </span>
                  <div className="text-2xl font-bold text-white tabular-nums">
                    {formatShortRp(dashboardData.totalSaldo)}
                  </div>
                  <div className="text-[11px] text-zinc-400 mt-1.5 tabular-nums">
                    Kapasitas: {formatShortRp(dashboardData.totalKapasitas)}
                  </div>
                </div>

                <div className="bg-[#141417]/90 border border-[#2A2A2E] p-4">
                  <span className="text-[10px] uppercase tracking-wider text-zinc-500 block mb-1.5">
                    Rata-rata Keterisian Kas
                  </span>
                  <div className="text-2xl font-bold text-[#00FF94] tabular-nums">
                    {dashboardData.rataPersen}%
                  </div>
                  <div className="text-[11px] text-zinc-400 mt-1.5 tabular-nums">
                    {dashboardData.totalMonitor} / {dashboardData.totalUnitAkt} unit aktif
                  </div>
                </div>

                <button
                  type="button"
                  onClick={() => setDashboardStatusTab(dashboardStatusTab === 'URGENT' ? 'ALL' : 'URGENT')}
                  className="text-left bg-[#141417]/90 border border-[#FF3E00] p-4 hover:bg-[#FF3E00]/10 transition-colors"
                >
                  <span className="text-[10px] uppercase tracking-wider text-[#FF3E00] font-bold block mb-1.5">
                    Saldo Urgent (&lt; 20%)
                  </span>
                  <div className="text-2xl font-bold text-[#FF3E00] tabular-nums">
                    {String(dashboardData.urgentUnits.length).padStart(2, '0')} Unit
                  </div>
                  <div className="text-[11px] text-zinc-300 mt-1.5">
                    Harus dilakukan pengisian · Klik filter
                  </div>
                </button>

                <button
                  type="button"
                  onClick={() => setDashboardStatusTab(dashboardStatusTab === 'NO_DROP' ? 'ALL' : 'NO_DROP')}
                  className="text-left bg-[#141417]/90 border border-[#2A2A2E] hover:border-indigo-400 p-4 transition-colors"
                >
                  <span className="text-[10px] uppercase tracking-wider text-zinc-500 block mb-1.5">
                    Penurunan Saldo / Jam
                  </span>
                  <div className="text-2xl font-bold text-white tabular-nums">
                    {formatShortRp(dashboardData.totalPenurunanTerakhir)}
                  </div>
                  <div className="text-[11px] text-indigo-400 mt-1.5 tabular-nums">
                    {dashboardData.noDropUnits.length} unit tidak ada penurunan · Klik filter
                  </div>
                </button>
              </div>

              {/* Rekap Pengisian Kas Berdasarkan Denom (20.000 / 50.000 / 100.000) */}
              <div className="bg-[#141417]/90 border border-[#2A2A2E] p-4">
                <div className="flex flex-wrap items-center justify-between gap-3 mb-3">
                  <div>
                    <span className="text-[10px] uppercase tracking-wider text-[#00FF94] font-bold block">
                      Rekap Pengisian Kas Berdasarkan Denom ({dashboardBankFilter === 'SEMUA' ? 'Semua Bank' : dashboardBankFilter})
                    </span>
                    <div className="text-xs text-zinc-400 mt-0.5 tabular-nums">
                      Total {dashboardData.pengisianSummary.count} transaksi pengisian tercatat pada {selectedDate}
                    </div>
                  </div>
                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      onClick={() => openDenomModal('create')}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 text-[11px] font-bold bg-[#00FF94] text-black hover:bg-[#00e685] whitespace-nowrap"
                    >
                      <Plus className="w-3.5 h-3.5" /> Input Pengisian Denom
                    </button>
                    <button
                      type="button"
                      onClick={() => setActiveTab('pengisianDenom')}
                      className="px-3 py-1.5 text-[11px] font-semibold border border-[#2A2A2E] bg-black text-zinc-200 hover:border-zinc-500 whitespace-nowrap"
                    >
                      Kelola Denom &rarr;
                    </button>
                  </div>
                </div>

                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
                  <div className="bg-black border border-[#2A2A2E] border-l-2 border-l-[#00FF94] p-3">
                    <div className="text-[10px] uppercase text-zinc-500">Total Jumlah Pengisian</div>
                    <div className="text-lg font-bold text-[#00FF94] mt-1 tabular-nums">
                      {formatRp(dashboardData.pengisianSummary.totalNominal)}
                    </div>
                    <div className="text-[11px] text-zinc-400 mt-0.5 tabular-nums">
                      {(dashboardData.pengisianSummary.totalLbr20k + dashboardData.pengisianSummary.totalLbr50k + dashboardData.pengisianSummary.totalLbr100k).toLocaleString('id-ID')} total lembar
                    </div>
                  </div>

                  <div className="bg-black border border-[#2A2A2E] border-l-2 border-l-cyan-400 p-3">
                    <div className="text-[10px] uppercase text-zinc-500">Denom Rp 20.000</div>
                    <div className="text-lg font-bold text-white mt-1 tabular-nums">
                      {formatRp(dashboardData.pengisianSummary.totalNominal20k)}
                    </div>
                    <div className="text-[11px] text-cyan-400 mt-0.5 tabular-nums">
                      {dashboardData.pengisianSummary.totalLbr20k.toLocaleString('id-ID')} lembar &times; Rp 20.000
                    </div>
                  </div>

                  <div className="bg-black border border-[#2A2A2E] border-l-2 border-l-blue-400 p-3">
                    <div className="text-[10px] uppercase text-zinc-500">Denom Rp 50.000</div>
                    <div className="text-lg font-bold text-white mt-1 tabular-nums">
                      {formatRp(dashboardData.pengisianSummary.totalNominal50k)}
                    </div>
                    <div className="text-[11px] text-blue-400 mt-0.5 tabular-nums">
                      {dashboardData.pengisianSummary.totalLbr50k.toLocaleString('id-ID')} lembar &times; Rp 50.000
                    </div>
                  </div>

                  <div className="bg-black border border-[#2A2A2E] border-l-2 border-l-[#FF3E00] p-3">
                    <div className="text-[10px] uppercase text-zinc-500">Denom Rp 100.000</div>
                    <div className="text-lg font-bold text-white mt-1 tabular-nums">
                      {formatRp(dashboardData.pengisianSummary.totalNominal100k)}
                    </div>
                    <div className="text-[11px] text-[#FF3E00] mt-0.5 tabular-nums">
                      {dashboardData.pengisianSummary.totalLbr100k.toLocaleString('id-ID')} lembar &times; Rp 100.000
                    </div>
                  </div>
                </div>
              </div>

              {/* 6-Column Bank Breakdown + Import Excel Trigger */}
              <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-3">
                {dashboardData.bankSummary.map((b) => {
                  const pal = BANK_PALETTE[b.bank];
                  const isActive = dashboardBankFilter === b.bank;
                  const totalAll = dashboardData.bankSummary.reduce((acc, x) => acc + x.totalSaldo, 0);
                  const share = totalAll > 0 ? ((b.totalSaldo / totalAll) * 100).toFixed(1) : '0.0';
                  const hasUrgent = b.jumlahUrgent > 0;

                  return (
                    <button
                      key={b.bank}
                      type="button"
                      onClick={() => setDashboardBankFilter(isActive ? 'SEMUA' : b.bank)}
                      className={`text-left p-3 bg-[#141417] border border-[#2A2A2E] transition-all ${
                        isActive ? 'ring-1 ring-white bg-black' : 'hover:bg-black/80'
                      }`}
                      style={{
                        borderTopWidth: '2px',
                        borderTopColor: hasUrgent ? '#FF3E00' : pal.primary,
                      }}
                    >
                      <div className="flex items-center justify-between gap-1">
                        <span className="text-xs font-bold text-white inline-flex items-center gap-1.5">
                          <span
                            className="w-2 h-2 rounded-full"
                            style={{ backgroundColor: pal.primary }}
                          />
                          {b.bank}
                        </span>
                        <span className="text-[10px] text-zinc-400 tabular-nums">{b.persenRata}%</span>
                      </div>
                      <div
                        className={`text-sm font-bold mt-1 tabular-nums ${
                          hasUrgent ? 'text-[#FF3E00]' : 'text-white'
                        }`}
                      >
                        {formatShortRp(b.totalSaldo)}
                      </div>
                      <div className="text-[10px] text-zinc-500 mt-1 tabular-nums">
                        {hasUrgent ? `${b.jumlahUrgent} Urgent (<20%)` : `${share}% porsi kas`}
                      </div>
                    </button>
                  );
                })}

                <button
                  type="button"
                  onClick={() => setActiveTab('inputSaldo')}
                  className="text-left p-3 bg-[#FF3E00] hover:bg-[#e63800] text-white border border-[#FF3E00] transition-colors flex flex-col justify-between"
                >
                  <div className="text-xs font-bold inline-flex items-center gap-1.5">
                    <Upload className="w-3.5 h-3.5" /> IMPORT
                  </div>
                  <div className="text-sm font-extrabold mt-1">EXCEL</div>
                  <div className="text-[10px] text-white/85 mt-1">Input saldo per jam</div>
                </button>
              </div>

              {/* Interactive Full-Color Charts Grid */}
              <div className="grid grid-cols-1 lg:grid-cols-12 gap-4">
                <div className="lg:col-span-4">
                  <BankBalanceChart
                    data={dashboardData.bankSummary}
                    selectedBank={dashboardBankFilter}
                    onSelectBank={setDashboardBankFilter}
                  />
                </div>
                <div className="lg:col-span-4">
                  <HourlyTrendChart data={dashboardData.hourlyTrend} allowedBanks={allowedBanks} />
                </div>
                <div className="lg:col-span-4">
                  <BankShareDonutChart
                    data={dashboardData.bankSummary}
                    selectedBank={dashboardBankFilter}
                    onSelectBank={setDashboardBankFilter}
                  />
                </div>
              </div>

              {/* 8 / 4 Split: Asset Registry Table + Refill Urgent Queue */}
              <div className="grid grid-cols-1 lg:grid-cols-12 gap-4">
                {/* 8 Cols: Detailed Registry Table */}
                <div className="lg:col-span-8 bg-black border border-[#2A2A2E] p-4">
                  <div className="flex flex-wrap items-center justify-between gap-3 mb-3">
                    <div>
                      <span className="text-[10px] uppercase tracking-wider text-zinc-500 block">
                        Registri Unit ATM &amp; CRM
                      </span>
                      <h3 className="text-sm font-bold text-white mt-0.5">
                        Kondisi Terkini Mesin ({dashboardData.tableRows.length} unit)
                      </h3>
                    </div>

                    <div className="flex flex-wrap items-center gap-2">
                      <div className="flex items-center gap-1 p-0.5 bg-[#141417] border border-[#2A2A2E]">
                        {(
                          [
                            { id: 'ALL', label: 'Semua' },
                            { id: 'URGENT', label: 'Urgent <20%' },
                            { id: 'NO_DROP', label: 'Tanpa Turun' },
                            { id: 'AMAN', label: 'Aman' },
                          ] as const
                        ).map((tab) => (
                          <button
                            key={tab.id}
                            type="button"
                            onClick={() => setDashboardStatusTab(tab.id)}
                            className={`px-2 py-1 text-[11px] font-semibold transition-colors whitespace-nowrap ${
                              dashboardStatusTab === tab.id
                                ? 'bg-[#FF3E00] text-white'
                                : 'text-zinc-400 hover:text-white'
                            }`}
                          >
                            {tab.label}
                          </button>
                        ))}
                      </div>

                      <button
                        type="button"
                        onClick={() => setDashboardPersenSort((prev) => (prev === 'asc' ? 'desc' : 'asc'))}
                        className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-mono border border-[#2A2A2E] bg-[#141417] text-[#00FF94] hover:border-[#00FF94] whitespace-nowrap"
                        title="Urutkan berdasarkan prosentase keterisian saldo"
                      >
                        {dashboardPersenSort === 'asc' ? (
                          <ArrowUp className="w-3 h-3 text-[#FF3E00]" />
                        ) : (
                          <ArrowDown className="w-3 h-3 text-[#00FF94]" />
                        )}
                        <span>
                          Sort %: {dashboardPersenSort === 'asc' ? 'Terendah' : 'Tertinggi'}
                        </span>
                      </button>

                      <select
                        value={dashboardHourFilter}
                        onChange={(e) => setDashboardHourFilter(e.target.value)}
                        className="px-2.5 py-1 text-[11px] font-mono border border-[#2A2A2E] bg-[#141417] text-white"
                      >
                        <option value="LATEST">Jam Terakhir</option>
                        {dashboardData.availableHours.map((h) => (
                          <option key={h} value={h}>
                            Jam {h}
                          </option>
                        ))}
                      </select>
                    </div>
                  </div>

                  <div className="overflow-x-auto">
                    <table className="w-full text-xs">
                      <thead>
                        <tr className="bg-[#0C0C0E] border-b border-[#2A2A2E] text-[10px] uppercase text-zinc-500">
                          <th className="py-2 px-2.5 text-left">ID Mesin</th>
                          <th className="py-2 px-2.5 text-left">Bank</th>
                          <th className="py-2 px-2.5 text-left">Jam</th>
                          <th className="py-2 px-2.5 text-right">Saldo Sekarang</th>
                          <th className="py-2 px-2.5 text-right">Selisih/Jam</th>
                          <th className="py-2 px-2.5 text-left w-36">
                            <button
                              type="button"
                              onClick={() => setDashboardPersenSort((prev) => (prev === 'asc' ? 'desc' : 'asc'))}
                              className="inline-flex items-center gap-1 uppercase text-white hover:text-[#FF3E00] transition-colors whitespace-nowrap"
                            >
                              <span>Keterisian (%)</span>
                              {dashboardPersenSort === 'asc' ? (
                                <ArrowUp className="w-3 h-3 text-[#FF3E00]" />
                              ) : (
                                <ArrowDown className="w-3 h-3 text-[#00FF94]" />
                              )}
                            </button>
                          </th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-[#1a1a1c]">
                        {dashboardData.tableRows.length === 0 ? (
                          <tr>
                            <td colSpan={6} className="py-8 text-center text-zinc-500">
                              Tidak ada unit untuk filter ini.
                            </td>
                          </tr>
                        ) : (
                          dashboardData.tableRows.map((r) => {
                            const isUrgent = r.persenSaldo < 20;
                            const isNoDrop = r.statusPenurunan === 'Tidak Ada Penurunan Saldo';
                            return (
                              <tr key={r.idLog} className="hover:bg-[#141417]">
                                <td className="py-2.5 px-2.5 font-bold">
                                  <button
                                    type="button"
                                    onClick={() => setDetailAtmId(r.idAtm)}
                                    className={`hover:underline ${isUrgent ? 'text-[#FF3E00]' : 'text-[#00FF94]'}`}
                                  >
                                    {r.idAtm}
                                  </button>
                                  <div className="text-[10px] font-normal text-zinc-500 truncate max-w-[160px]">
                                    {r.lokasi}
                                  </div>
                                </td>
                                <td className="py-2.5 px-2.5">
                                  <span className="inline-flex items-center gap-1.5 font-semibold text-zinc-200">
                                    <span
                                      className="w-2 h-2 rounded-full"
                                      style={{ backgroundColor: BANK_PALETTE[r.bank].primary }}
                                    />
                                    {r.bank} · {r.tipeMesin}
                                  </span>
                                </td>
                                <td className="py-2.5 px-2.5 text-zinc-400 tabular-nums">{r.jam}</td>
                                <td className="py-2.5 px-2.5 text-right font-bold text-white tabular-nums">
                                  {formatRp(r.saldoSekarang)}
                                </td>
                                <td
                                  className={`py-2.5 px-2.5 text-right tabular-nums ${
                                    isNoDrop
                                      ? 'text-indigo-400 font-semibold'
                                      : r.penurunanSaldo < 0
                                      ? 'text-[#00FF94] font-semibold'
                                      : 'text-zinc-300'
                                  }`}
                                >
                                  {r.penurunanSaldo > 0
                                    ? `-${formatShortRp(r.penurunanSaldo)}`
                                    : r.penurunanSaldo < 0
                                    ? `+${formatShortRp(Math.abs(r.penurunanSaldo))}`
                                    : 'Rp 0 (Tetap)'}
                                </td>
                                <td className="py-2.5 px-2.5">
                                  <div className="flex items-center justify-between text-[11px] tabular-nums">
                                    <span className={isUrgent ? 'text-[#FF3E00] font-bold' : 'text-zinc-200'}>
                                      {r.persenSaldo}%
                                    </span>
                                    {isUrgent && <span className="text-[10px] text-[#FF3E00] font-bold">URGENT</span>}
                                  </div>
                                  <div className="h-1 bg-[#2A2A2E] w-full mt-1">
                                    <div
                                      className="h-full transition-all duration-300"
                                      style={{
                                        width: `${Math.min(100, r.persenSaldo)}%`,
                                        backgroundColor: isUrgent ? '#FF3E00' : '#00FF94',
                                      }}
                                    />
                                  </div>
                                </td>
                              </tr>
                            );
                          })
                        )}
                      </tbody>
                    </table>
                  </div>
                </div>

                {/* 4 Cols: Refill Urgent Queue & Stagnant Alert */}
                <div className="lg:col-span-4 space-y-4">
                  <div className="bg-[#FF3E00]/5 border border-[#FF3E00]/30 p-4">
                    <span className="text-[11px] uppercase tracking-wider text-[#FF3E00] font-bold block">
                      Antrean Pengisian Urgent (&lt; 20%)
                    </span>
                    <div className="space-y-2.5 mt-3">
                      {dashboardData.urgentUnits.length === 0 ? (
                        <div className="p-4 bg-black border border-[#2A2A2E] text-xs text-[#00FF94] text-center">
                          Semua unit aman di atas 20%.
                        </div>
                      ) : (
                        dashboardData.urgentUnits.map((u) => (
                          <div key={u.idAtm} className="bg-black p-3 border border-[#FF3E00]">
                            <div className="flex items-center justify-between text-[11px]">
                              <span className="text-zinc-400">{u.idAtm} · {u.bank}</span>
                              <span className="font-bold text-[#FF3E00] tabular-nums">{u.persenSaldo}%</span>
                            </div>
                            <div className="text-xs font-bold text-white mt-1 truncate">{u.lokasi}</div>
                            <div className="text-[11px] text-zinc-400 mt-0.5 tabular-nums">
                              Sisa: {formatRp(u.saldoSekarang)}
                            </div>
                            <button
                              type="button"
                              onClick={() => openReplenishModal(u)}
                              className="mt-2.5 w-full py-1.5 bg-[#FF3E00] hover:bg-[#e63800] text-white text-[11px] font-bold uppercase tracking-wide transition-colors"
                            >
                              Catat Pengisian Kas
                            </button>
                          </div>
                        ))
                      )}
                    </div>
                  </div>

                  <div className="bg-[#141417]/90 border border-[#2A2A2E] p-4">
                    <span className="text-[11px] uppercase tracking-wider text-indigo-400 font-bold block">
                      Tidak Ada Penurunan Saldo ({dashboardData.noDropUnits.length})
                    </span>
                    <div className="space-y-2 mt-3">
                      {dashboardData.noDropUnits.length === 0 ? (
                        <div className="text-xs text-zinc-500">Semua unit mengalami transaksi aktif.</div>
                      ) : (
                        dashboardData.noDropUnits.map((n) => (
                          <div key={n.idAtm} className="p-2.5 bg-black border border-[#2A2A2E] flex items-center justify-between gap-2 text-xs">
                            <div className="min-w-0">
                              <div className="font-bold text-white truncate">{n.idAtm}</div>
                              <div className="text-[10px] text-zinc-500 truncate">{n.bank} · Jam {n.jam}</div>
                            </div>
                            <div className="text-right shrink-0 tabular-nums">
                              <div className="text-indigo-400 font-semibold">{formatShortRp(n.saldoSekarang)}</div>
                              <div className="text-[10px] text-zinc-500">Selisih Rp 0</div>
                            </div>
                          </div>
                        ))
                      )}
                    </div>
                  </div>
                </div>
              </div>
            </>
          )}

          {/* ===================== TAB 2: INPUT SALDO & EXCEL ===================== */}
          {activeTab === 'inputSaldo' && (
            <>
              <div className="bg-[#141417]/90 border border-[#2A2A2E] p-5 space-y-4">
                <div className="flex flex-wrap items-start justify-between gap-4">
                  <div>
                    <h3 className="text-sm font-bold text-white">
                      Import Lampiran Data Excel Saldo Perjam (BNI, BSI, DANAMON, BTN, MEGA)
                    </h3>
                    <p className="text-xs text-zinc-400 mt-0.5 font-sans">
                      Unggah file <span className="font-mono text-[#00FF94]">.xlsx / .xls / .csv</span> dari laporan bank. Penurunan saldo per jam dan status urgent &lt; 20% dihitung otomatis.
                    </p>
                  </div>
                  <button
                    type="button"
                    onClick={handleDownloadTemplate}
                    className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold border border-[#2A2A2E] bg-black text-[#00FF94] hover:border-[#00FF94]"
                  >
                    <Download className="w-3.5 h-3.5" /> Unduh Template Excel
                  </button>
                </div>

                <label className="block border border-dashed border-[#FF3E00]/60 hover:border-[#FF3E00] bg-black/70 p-6 text-center cursor-pointer transition-colors">
                  <input
                    type="file"
                    accept=".xlsx,.xls,.csv"
                    onChange={handleExcelFileChange}
                    className="hidden"
                  />
                  <FileSpreadsheet className="w-7 h-7 text-[#FF3E00] mx-auto mb-2" />
                  <div className="text-xs font-bold text-white">
                    Klik untuk memilih lampiran Excel saldo perjam
                  </div>
                  <div className="text-[11px] text-zinc-400 mt-1">
                    {excelFileName ? `File dipilih: ${excelFileName}` : 'Format didukung: .xlsx, .xls, .csv'}
                  </div>
                </label>

                {excelPreview.length > 0 && (
                  <div className="space-y-3 pt-2">
                    <div className="flex flex-wrap items-center justify-between gap-3">
                      <div className="text-xs font-semibold text-[#00FF94]">
                        Pratinjau Import: {excelPreview.length} baris siap disimpan
                      </div>
                      <div className="flex items-center gap-2">
                        <button
                          type="button"
                          onClick={() => {
                            setExcelPreview([]);
                            setExcelFileName('');
                          }}
                          className="px-3 py-1.5 text-xs font-semibold border border-[#2A2A2E] bg-black text-zinc-300 hover:text-white"
                        >
                          Batal
                        </button>
                        <button
                          type="button"
                          onClick={handleCommitExcelImport}
                          className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-bold bg-[#00FF94] text-black hover:bg-[#00e685]"
                        >
                          <CheckCircle2 className="w-3.5 h-3.5" /> Simpan Semua Data Excel
                        </button>
                      </div>
                    </div>

                    <div className="overflow-x-auto border border-[#2A2A2E] max-h-60 bg-black">
                      <table className="w-full text-xs">
                        <thead className="bg-[#141417] text-zinc-400 border-b border-[#2A2A2E] sticky top-0">
                          <tr>
                            <th className="py-2 px-3 text-left">Tanggal</th>
                            <th className="py-2 px-3 text-left">Jam</th>
                            <th className="py-2 px-3 text-left">ID ATM/CRM</th>
                            <th className="py-2 px-3 text-left">Bank</th>
                            <th className="py-2 px-3 text-left">Tipe</th>
                            <th className="py-2 px-3 text-left">Lokasi</th>
                            <th className="py-2 px-3 text-right">Kapasitas</th>
                            <th className="py-2 px-3 text-right">Saldo Sekarang</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-[#1a1a1c]">
                          {excelPreview.map((r, idx) => (
                            <tr key={`${r.idAtm}-${idx}`}>
                              <td className="py-2 px-3">{r.tanggal}</td>
                              <td className="py-2 px-3">{r.jam}</td>
                              <td className="py-2 px-3 font-bold text-white">{r.idAtm}</td>
                              <td className="py-2 px-3 font-semibold" style={{ color: BANK_PALETTE[r.bank].primary }}>
                                {r.bank}
                              </td>
                              <td className="py-2 px-3">{r.tipeMesin}</td>
                              <td className="py-2 px-3 text-zinc-400">{r.lokasi}</td>
                              <td className="py-2 px-3 text-right tabular-nums">{formatRp(r.kapasitasMax)}</td>
                              <td className="py-2 px-3 text-right font-bold text-white tabular-nums">{formatRp(r.saldoSekarang)}</td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </div>
                )}
              </div>

              <div className="bg-black border border-[#2A2A2E] p-5">
                <div className="flex flex-wrap items-center justify-between gap-3 mb-4">
                  <div>
                    <h3 className="text-sm font-bold text-white">Data Log Saldo Perjam (CRUD)</h3>
                    <p className="text-xs text-zinc-400 mt-0.5 font-sans">
                      Kelola pencatatan saldo per jam untuk tanggal {selectedDate}
                    </p>
                  </div>
                  <div className="flex flex-wrap items-center gap-2">
                    <select
                      value={saldoPersenSort}
                      onChange={(e) => setSaldoPersenSort(e.target.value as 'none' | 'asc' | 'desc')}
                      className="px-3 py-1.5 text-xs border border-[#2A2A2E] bg-[#141417] text-white"
                    >
                      <option value="none">Urut: Terbaru</option>
                      <option value="asc">Urut %: Terendah (Urgent)</option>
                      <option value="desc">Urut %: Tertinggi</option>
                    </select>
                    <select
                      value={saldoBankFilter}
                      onChange={(e) => setSaldoBankFilter(e.target.value)}
                      className="px-3 py-1.5 text-xs border border-[#2A2A2E] bg-[#141417] text-white"
                    >
                      <option value="SEMUA">Semua Bank</option>
                      {allowedBanks.map((b) => (
                        <option key={b} value={b}>{b}</option>
                      ))}
                    </select>
                    <button
                      type="button"
                      onClick={() => openSaldoModal('create')}
                      className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-bold bg-[#FF3E00] text-white hover:bg-[#e63800] whitespace-nowrap"
                    >
                      <Plus className="w-3.5 h-3.5" /> Input Saldo Manual
                    </button>
                  </div>
                </div>

                <div className="overflow-x-auto border border-[#2A2A2E]">
                  <table className="w-full text-xs">
                    <thead className="bg-[#141417] text-zinc-400 border-b border-[#2A2A2E]">
                      <tr>
                        <th className="py-2.5 px-3 text-left">ID Log</th>
                        <th className="py-2.5 px-3 text-left">Tanggal &amp; Jam</th>
                        <th className="py-2.5 px-3 text-left">ID ATM/CRM</th>
                        <th className="py-2.5 px-3 text-left">Bank</th>
                        <th className="py-2.5 px-3 text-right">Saldo Sebelum</th>
                        <th className="py-2.5 px-3 text-right">Saldo Sekarang</th>
                        <th className="py-2.5 px-3 text-right">Penurunan/Jam</th>
                        <th className="py-2.5 px-3 text-right">
                          <button
                            type="button"
                            onClick={() =>
                              setSaldoPersenSort((prev) =>
                                prev === 'none' ? 'asc' : prev === 'asc' ? 'desc' : 'none'
                              )
                            }
                            className="inline-flex items-center justify-end gap-1 text-white hover:text-[#FF3E00] transition-colors whitespace-nowrap"
                          >
                            <span>%</span>
                            {saldoPersenSort === 'asc' ? (
                              <ArrowUp className="w-3 h-3 text-[#FF3E00]" />
                            ) : saldoPersenSort === 'desc' ? (
                              <ArrowDown className="w-3 h-3 text-[#00FF94]" />
                            ) : (
                              <ArrowUpDown className="w-3 h-3 text-zinc-500" />
                            )}
                          </button>
                        </th>
                        <th className="py-2.5 px-3 text-left">Status</th>
                        <th className="py-2.5 px-3 text-left">Sumber</th>
                        <th className="py-2.5 px-3 text-right">Aksi</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-[#1a1a1c]">
                      {filteredSaldoLogs.length === 0 ? (
                        <tr>
                          <td colSpan={11} className="py-8 text-center text-zinc-500">
                            Belum ada log saldo untuk filter ini.
                          </td>
                        </tr>
                      ) : (
                        filteredSaldoLogs.map((l) => (
                          <tr key={l.idLog} className="hover:bg-[#141417]">
                            <td className="py-2.5 px-3 text-zinc-500">{l.idLog}</td>
                            <td className="py-2.5 px-3">{l.tanggal} {l.jam}</td>
                            <td className="py-2.5 px-3 font-bold text-white">{l.idAtm}</td>
                            <td className="py-2.5 px-3 font-semibold" style={{ color: BANK_PALETTE[l.bank].primary }}>{l.bank}</td>
                            <td className="py-2.5 px-3 text-right tabular-nums text-zinc-400">{formatRp(l.saldoSebelumnya)}</td>
                            <td className="py-2.5 px-3 text-right font-bold text-white tabular-nums">{formatRp(l.saldoSekarang)}</td>
                            <td className="py-2.5 px-3 text-right tabular-nums">{formatRp(l.penurunanSaldo)}</td>
                            <td className="py-2.5 px-3 text-right tabular-nums">{l.persenSaldo}%</td>
                            <td
                              className={`py-2.5 px-3 font-bold ${
                                l.statusSaldo === 'URGENT'
                                  ? 'text-[#FF3E00]'
                                  : l.statusSaldo === 'PERINGATAN'
                                  ? 'text-amber-400'
                                  : 'text-[#00FF94]'
                              }`}
                            >
                              {l.statusSaldo}
                            </td>
                            <td className="py-2.5 px-3 text-zinc-500">{l.sumberInput}</td>
                            <td className="py-2.5 px-3 text-right whitespace-nowrap">
                              <button
                                type="button"
                                onClick={() => openSaldoModal('edit', l)}
                                className="inline-flex items-center gap-1 px-2 py-1 text-xs border border-[#2A2A2E] bg-[#141417] text-zinc-200 hover:border-zinc-500 mr-1"
                              >
                                <Pencil className="w-3 h-3" /> Edit
                              </button>
                              <button
                                type="button"
                                onClick={() =>
                                  setConfirmState({
                                    title: 'Hapus Log Saldo',
                                    message: `Yakin ingin menghapus log ${l.idLog} (${l.idAtm} jam ${l.jam})?`,
                                    onConfirm: () => {
                                      setSaldoLogs((prev) => prev.filter((x) => x.idLog !== l.idLog));
                                      setConfirmState(null);
                                      notify(`Log ${l.idLog} berhasil dihapus.`);
                                    },
                                  })
                                }
                                className="inline-flex items-center gap-1 px-2 py-1 text-xs text-[#FF3E00] border border-[#FF3E00]/40 hover:bg-[#FF3E00]/10"
                              >
                                <Trash2 className="w-3 h-3" /> Hapus
                              </button>
                            </td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </>
          )}

          {/* ===================== TAB 3: PENGISIAN DENOM (20.000 / 50.000 / 100.000) ===================== */}
          {activeTab === 'pengisianDenom' && (
            <div className="space-y-4">
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
                <div className="bg-[#141417]/90 border border-[#2A2A2E] border-t-2 border-t-[#00FF94] p-4">
                  <span className="text-[10px] uppercase text-zinc-500 block mb-1">Total Pengisian ({selectedDate})</span>
                  <div className="text-xl font-bold text-[#00FF94] tabular-nums">
                    {formatRp(filteredPengisianDenoms.reduce((a, b) => a + b.totalNominal, 0))}
                  </div>
                  <div className="text-[11px] text-zinc-400 mt-1 tabular-nums">
                    {filteredPengisianDenoms.length} kali pengisian kas
                  </div>
                </div>
                <div className="bg-[#141417]/90 border border-[#2A2A2E] border-t-2 border-t-cyan-400 p-4">
                  <span className="text-[10px] uppercase text-zinc-500 block mb-1">Pecahan Rp 20.000</span>
                  <div className="text-xl font-bold text-white tabular-nums">
                    {formatRp(filteredPengisianDenoms.reduce((a, b) => a + b.lbr20k * 20_000, 0))}
                  </div>
                  <div className="text-[11px] text-cyan-400 mt-1 tabular-nums">
                    {filteredPengisianDenoms.reduce((a, b) => a + b.lbr20k, 0).toLocaleString('id-ID')} lembar
                  </div>
                </div>
                <div className="bg-[#141417]/90 border border-[#2A2A2E] border-t-2 border-t-blue-400 p-4">
                  <span className="text-[10px] uppercase text-zinc-500 block mb-1">Pecahan Rp 50.000</span>
                  <div className="text-xl font-bold text-white tabular-nums">
                    {formatRp(filteredPengisianDenoms.reduce((a, b) => a + b.lbr50k * 50_000, 0))}
                  </div>
                  <div className="text-[11px] text-blue-400 mt-1 tabular-nums">
                    {filteredPengisianDenoms.reduce((a, b) => a + b.lbr50k, 0).toLocaleString('id-ID')} lembar
                  </div>
                </div>
                <div className="bg-[#141417]/90 border border-[#2A2A2E] border-t-2 border-t-[#FF3E00] p-4">
                  <span className="text-[10px] uppercase text-zinc-500 block mb-1">Pecahan Rp 100.000</span>
                  <div className="text-xl font-bold text-white tabular-nums">
                    {formatRp(filteredPengisianDenoms.reduce((a, b) => a + b.lbr100k * 100_000, 0))}
                  </div>
                  <div className="text-[11px] text-[#FF3E00] mt-1 tabular-nums">
                    {filteredPengisianDenoms.reduce((a, b) => a + b.lbr100k, 0).toLocaleString('id-ID')} lembar
                  </div>
                </div>
              </div>

              <div className="bg-black border border-[#2A2A2E] p-5">
                <div className="flex flex-wrap items-center justify-between gap-3 mb-4">
                  <div>
                    <h3 className="text-sm font-bold text-white">Daftar Pengisian Kas Denom 20.000, 50.000, 100.000 (CRUD)</h3>
                    <p className="text-xs text-zinc-400 mt-0.5 font-sans">
                      Setiap pengisian otomatis menghitung jumlah nominal dan terakumulasi ke Dashboard
                    </p>
                  </div>
                  <div className="flex flex-wrap items-center gap-2">
                    <div className="relative">
                      <Search className="w-3.5 h-3.5 text-zinc-500 absolute left-2.5 top-1/2 -translate-y-1/2" />
                      <input
                        type="text"
                        value={denomSearch}
                        onChange={(e) => setDenomSearch(e.target.value)}
                        placeholder="Cari ID ATM / lokasi..."
                        className="pl-8 pr-3 py-1.5 text-xs border border-[#2A2A2E] bg-[#141417] text-white"
                      />
                    </div>
                    <select
                      value={denomBankFilter}
                      onChange={(e) => setDenomBankFilter(e.target.value)}
                      className="px-3 py-1.5 text-xs border border-[#2A2A2E] bg-[#141417] text-white"
                    >
                      <option value="SEMUA">Semua Bank</option>
                      {allowedBanks.map((b) => (
                        <option key={b} value={b}>{b}</option>
                      ))}
                    </select>
                    <button
                      type="button"
                      onClick={() => openDenomModal('create')}
                      className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-bold bg-[#FF3E00] text-white hover:bg-[#e63800] whitespace-nowrap"
                    >
                      <Plus className="w-3.5 h-3.5" /> Input Pengisian Denom
                    </button>
                  </div>
                </div>

                <div className="overflow-x-auto border border-[#2A2A2E]">
                  <table className="w-full text-xs">
                    <thead className="bg-[#141417] text-zinc-400 border-b border-[#2A2A2E]">
                      <tr>
                        <th className="py-2.5 px-3 text-left">ID Isi</th>
                        <th className="py-2.5 px-3 text-left">Tanggal &amp; Jam</th>
                        <th className="py-2.5 px-3 text-left">ID ATM/CRM</th>
                        <th className="py-2.5 px-3 text-left">Bank</th>
                        <th className="py-2.5 px-3 text-right">Denom 20.000</th>
                        <th className="py-2.5 px-3 text-right">Denom 50.000</th>
                        <th className="py-2.5 px-3 text-right">Denom 100.000</th>
                        <th className="py-2.5 px-3 text-right">Total Nominal</th>
                        <th className="py-2.5 px-3 text-left">Keterangan</th>
                        <th className="py-2.5 px-3 text-right">Aksi</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-[#1a1a1c]">
                      {filteredPengisianDenoms.length === 0 ? (
                        <tr>
                          <td colSpan={10} className="py-8 text-center text-zinc-500">
                            Belum ada data pengisian denom untuk filter ini.
                          </td>
                        </tr>
                      ) : (
                        filteredPengisianDenoms.map((p) => (
                          <tr key={p.idPengisian} className="hover:bg-[#141417]">
                            <td className="py-2.5 px-3 text-zinc-500">{p.idPengisian}</td>
                            <td className="py-2.5 px-3 tabular-nums">{p.tanggal} {p.jam}</td>
                            <td className="py-2.5 px-3 font-bold text-white">
                              {p.idAtm}
                              <div className="text-[10px] font-normal text-zinc-500 truncate max-w-[140px]">{p.lokasi}</div>
                            </td>
                            <td className="py-2.5 px-3 font-semibold" style={{ color: BANK_PALETTE[p.bank].primary }}>
                              {p.bank} · {p.tipeMesin}
                            </td>
                            <td className="py-2.5 px-3 text-right tabular-nums">
                              <div className="text-cyan-400 font-semibold">{p.lbr20k.toLocaleString('id-ID')} lbr</div>
                              <div className="text-[10px] text-zinc-500">{formatShortRp(p.lbr20k * 20_000)}</div>
                            </td>
                            <td className="py-2.5 px-3 text-right tabular-nums">
                              <div className="text-blue-400 font-semibold">{p.lbr50k.toLocaleString('id-ID')} lbr</div>
                              <div className="text-[10px] text-zinc-500">{formatShortRp(p.lbr50k * 50_000)}</div>
                            </td>
                            <td className="py-2.5 px-3 text-right tabular-nums">
                              <div className="text-[#FF3E00] font-semibold">{p.lbr100k.toLocaleString('id-ID')} lbr</div>
                              <div className="text-[10px] text-zinc-500">{formatShortRp(p.lbr100k * 100_000)}</div>
                            </td>
                            <td className="py-2.5 px-3 text-right font-bold text-[#00FF94] tabular-nums">
                              {formatRp(p.totalNominal)}
                            </td>
                            <td className="py-2.5 px-3 text-zinc-400 max-w-[160px] truncate">{p.keterangan}</td>
                            <td className="py-2.5 px-3 text-right whitespace-nowrap">
                              <button
                                type="button"
                                onClick={() => openDenomModal('edit', p)}
                                className="inline-flex items-center gap-1 px-2 py-1 text-xs border border-[#2A2A2E] bg-[#141417] text-zinc-200 hover:border-zinc-500 mr-1"
                              >
                                <Pencil className="w-3 h-3" /> Edit
                              </button>
                              <button
                                type="button"
                                onClick={() =>
                                  setConfirmState({
                                    title: 'Hapus Pengisian Denom',
                                    message: `Yakin ingin menghapus catatan pengisian ${p.idPengisian} (${p.idAtm} sebesar ${formatRp(p.totalNominal)})?`,
                                    onConfirm: () => {
                                      setPengisianDenoms((prev) => prev.filter((x) => x.idPengisian !== p.idPengisian));
                                      setConfirmState(null);
                                      notify(`Data pengisian ${p.idPengisian} berhasil dihapus.`);
                                    },
                                  })
                                }
                                className="inline-flex items-center gap-1 px-2 py-1 text-xs text-[#FF3E00] border border-[#FF3E00]/40 hover:bg-[#FF3E00]/10"
                              >
                                <Trash2 className="w-3 h-3" /> Hapus
                              </button>
                            </td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {/* ===================== TAB 4: MASTER ATM / CRM ===================== */}
          {activeTab === 'masterAtm' && (
            <div className="bg-black border border-[#2A2A2E] p-5">
              <div className="flex flex-wrap items-center justify-between gap-3 mb-4">
                <div>
                  <h3 className="text-sm font-bold text-white">Daftar Master ATM &amp; CRM Kantor (CRUD)</h3>
                  <p className="text-xs text-zinc-400 mt-0.5 font-sans">
                    Tambah, ubah, atau hapus unit mesin dan kapasitas maksimalnya
                  </p>
                </div>
                <button
                  type="button"
                  onClick={() => openMasterModal('create')}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-bold bg-[#FF3E00] text-white hover:bg-[#e63800]"
                >
                  <Plus className="w-3.5 h-3.5" /> Tambah Unit ATM/CRM
                </button>
              </div>

              <div className="overflow-x-auto border border-[#2A2A2E]">
                <table className="w-full text-xs">
                  <thead className="bg-[#141417] text-zinc-400 border-b border-[#2A2A2E]">
                    <tr>
                      <th className="py-2.5 px-3 text-left">ID ATM/CRM</th>
                      <th className="py-2.5 px-3 text-left">Bank</th>
                      <th className="py-2.5 px-3 text-left">Tipe</th>
                      <th className="py-2.5 px-3 text-left">Lokasi</th>
                      <th className="py-2.5 px-3 text-right">Kapasitas Max</th>
                      <th className="py-2.5 px-3 text-right">Batas Urgent</th>
                      <th className="py-2.5 px-3 text-left">Status</th>
                      <th className="py-2.5 px-3 text-left">Keterangan</th>
                      <th className="py-2.5 px-3 text-right">Aksi</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#1a1a1c]">
                    {masters
                      .filter((m) => allowedBanks.includes(m.bank))
                      .map((m) => (
                        <tr key={m.idAtm} className="hover:bg-[#141417]">
                          <td className="py-2.5 px-3 font-bold text-white">{m.idAtm}</td>
                          <td className="py-2.5 px-3 font-semibold" style={{ color: BANK_PALETTE[m.bank].primary }}>{m.bank}</td>
                          <td className="py-2.5 px-3">{m.tipeMesin}</td>
                          <td className="py-2.5 px-3 text-zinc-300">{m.lokasi}</td>
                          <td className="py-2.5 px-3 text-right tabular-nums">{formatRp(m.kapasitasMax)}</td>
                          <td className="py-2.5 px-3 text-right tabular-nums">{m.batasUrgent}%</td>
                          <td className={`py-2.5 px-3 font-bold ${m.statusMesin === 'Aktif' ? 'text-[#00FF94]' : 'text-[#FF3E00]'}`}>
                            {m.statusMesin}
                          </td>
                          <td className="py-2.5 px-3 text-zinc-500">{m.keterangan}</td>
                          <td className="py-2.5 px-3 text-right whitespace-nowrap">
                            <button
                              type="button"
                              onClick={() => openMasterModal('edit', m)}
                              className="inline-flex items-center gap-1 px-2 py-1 text-xs border border-[#2A2A2E] bg-[#141417] text-zinc-200 hover:border-zinc-500 mr-1"
                            >
                              <Pencil className="w-3 h-3" /> Edit
                            </button>
                            <button
                              type="button"
                              onClick={() =>
                                setConfirmState({
                                  title: 'Hapus Unit ATM/CRM',
                                  message: `Yakin ingin menghapus unit ${m.idAtm} (${m.bank})?`,
                                  onConfirm: () => {
                                    setMasters((prev) => prev.filter((x) => x.idAtm !== m.idAtm));
                                    setConfirmState(null);
                                    notify(`Unit ${m.idAtm} berhasil dihapus.`);
                                  },
                                })
                              }
                              className="inline-flex items-center gap-1 px-2 py-1 text-xs text-[#FF3E00] border border-[#FF3E00]/40 hover:bg-[#FF3E00]/10"
                            >
                              <Trash2 className="w-3 h-3" /> Hapus
                            </button>
                          </td>
                        </tr>
                      ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* ===================== TAB 4: LAPORAN DATA ===================== */}
          {activeTab === 'laporan' && (
            <div className="bg-black border border-[#2A2A2E] p-5 space-y-4">
              <div className="flex flex-wrap items-center justify-between gap-3">
                <div>
                  <h3 className="text-sm font-bold text-white">Laporan Data Saldo &amp; Penurunan Perjam</h3>
                  <p className="text-xs text-zinc-400 mt-0.5 font-sans">
                    {lapDateMode === 'ALL' ? 'Menampilkan seluruh riwayat tanggal' : `Tanggal ${selectedDate}`} · Filter multi-kriteria dan ekspor dokumen
                  </p>
                </div>
                <div className="no-print flex items-center gap-2">
                  <button
                    type="button"
                    onClick={handleExportReportExcel}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold border border-[#2A2A2E] bg-[#141417] text-[#00FF94] hover:border-[#00FF94]"
                  >
                    <Download className="w-3.5 h-3.5" /> Unduh Excel (.xlsx)
                  </button>
                  <button
                    type="button"
                    onClick={() => window.print()}
                    className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-bold bg-[#FF3E00] text-white hover:bg-[#e63800]"
                  >
                    <Printer className="w-3.5 h-3.5" /> Cetak Laporan
                  </button>
                </div>
              </div>

              <div className="no-print grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-6 gap-3">
                <div>
                  <label className="block text-[11px] font-semibold text-zinc-400 mb-1">Rentang Tanggal</label>
                  <select
                    value={lapDateMode}
                    onChange={(e) => setLapDateMode(e.target.value as 'ACTIVE' | 'ALL')}
                    className="w-full px-3 py-2 text-xs border border-[#2A2A2E] bg-[#141417] text-white"
                  >
                    <option value="ACTIVE">Tanggal Aktif ({selectedDate})</option>
                    <option value="ALL">Semua Tanggal (Riwayat)</option>
                  </select>
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-zinc-400 mb-1">Bank</label>
                  <select
                    value={lapBank}
                    onChange={(e) => setLapBank(e.target.value)}
                    className="w-full px-3 py-2 text-xs border border-[#2A2A2E] bg-[#141417] text-white"
                  >
                    <option value="SEMUA">Semua Bank</option>
                    {allowedBanks.map((b) => (
                      <option key={b} value={b}>{b}</option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-zinc-400 mb-1">Status Saldo</label>
                  <select
                    value={lapStatusSaldo}
                    onChange={(e) => setLapStatusSaldo(e.target.value)}
                    className="w-full px-3 py-2 text-xs border border-[#2A2A2E] bg-[#141417] text-white"
                  >
                    <option value="SEMUA">Semua Status</option>
                    <option value="URGENT">URGENT (&lt; 20%)</option>
                    <option value="PERINGATAN">PERINGATAN (20–34%)</option>
                    <option value="AMAN">AMAN (&ge; 35%)</option>
                  </select>
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-zinc-400 mb-1">Status Penurunan</label>
                  <select
                    value={lapStatusDrop}
                    onChange={(e) => setLapStatusDrop(e.target.value)}
                    className="w-full px-3 py-2 text-xs border border-[#2A2A2E] bg-[#141417] text-white"
                  >
                    <option value="SEMUA">Semua Pergerakan</option>
                    <option value="Ada Penurunan">Ada Penurunan</option>
                    <option value="Tidak Ada Penurunan Saldo">Tidak Ada Penurunan Saldo</option>
                    <option value="Pengisian / Naik">Pengisian / Naik</option>
                  </select>
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-zinc-400 mb-1">Urut Prosentase</label>
                  <select
                    value={lapPersenSort}
                    onChange={(e) => setLapPersenSort(e.target.value as 'none' | 'asc' | 'desc')}
                    className="w-full px-3 py-2 text-xs border border-[#2A2A2E] bg-[#141417] text-white"
                  >
                    <option value="none">Default (Jam Terbaru)</option>
                    <option value="asc">Prosentase Terendah (&uarr;)</option>
                    <option value="desc">Prosentase Tertinggi (&darr;)</option>
                  </select>
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-zinc-400 mb-1">Cari ID / Lokasi</label>
                  <div className="relative">
                    <Search className="w-3.5 h-3.5 text-zinc-500 absolute left-3 top-1/2 -translate-y-1/2" />
                    <input
                      type="text"
                      value={lapSearch}
                      onChange={(e) => setLapSearch(e.target.value)}
                      placeholder="Ketik ID ATM atau lokasi..."
                      className="w-full pl-8 pr-3 py-2 text-xs border border-[#2A2A2E] bg-[#141417] text-white"
                    />
                  </div>
                </div>
              </div>

              <div className="p-3 bg-[#141417] border border-[#2A2A2E] flex flex-wrap items-center gap-4 text-xs tabular-nums">
                <span><strong>Total Baris:</strong> {filteredLaporan.length}</span>
                <span>·</span>
                <span><strong>Total Saldo:</strong> <span className="text-white">{formatRp(filteredLaporan.reduce((a, b) => a + b.saldoSekarang, 0))}</span></span>
                <span>·</span>
                <span><strong>Total Penurunan:</strong> <span>{formatRp(filteredLaporan.reduce((a, b) => a + (b.penurunanSaldo > 0 ? b.penurunanSaldo : 0), 0))}</span></span>
                <span>·</span>
                <span><strong>Total Pengisian:</strong> <span className="text-[#00FF94] font-bold">{formatRp(laporanTotalPengisian)}</span></span>
                <span>·</span>
                <span className="text-[#FF3E00] font-bold">Urgent: {filteredLaporan.filter((r) => r.statusSaldo === 'URGENT').length}</span>
                <span>·</span>
                <span className="text-indigo-400 font-semibold">Tanpa Penurunan: {filteredLaporan.filter((r) => r.statusPenurunan === 'Tidak Ada Penurunan Saldo').length}</span>
              </div>

              <div className="overflow-x-auto border border-[#2A2A2E]">
                <table className="w-full text-xs">
                  <thead className="bg-[#141417] text-zinc-400 border-b border-[#2A2A2E]">
                    <tr>
                      <th className="py-2.5 px-3 text-left">Tanggal</th>
                      <th className="py-2.5 px-3 text-left">Jam</th>
                      <th className="py-2.5 px-3 text-left">ID ATM/CRM</th>
                      <th className="py-2.5 px-3 text-left">Bank</th>
                      <th className="py-2.5 px-3 text-left">Lokasi</th>
                      <th className="py-2.5 px-3 text-right">Saldo Sebelum</th>
                      <th className="py-2.5 px-3 text-right">Saldo Sekarang</th>
                      <th className="py-2.5 px-3 text-right">Penurunan/Jam</th>
                      <th className="py-2.5 px-3 text-right">
                        <button
                          type="button"
                          onClick={() =>
                            setLapPersenSort((prev) =>
                              prev === 'none' ? 'asc' : prev === 'asc' ? 'desc' : 'none'
                            )
                          }
                          className="inline-flex items-center justify-end gap-1 text-white hover:text-[#FF3E00] transition-colors whitespace-nowrap"
                        >
                          <span>% Kas</span>
                          {lapPersenSort === 'asc' ? (
                            <ArrowUp className="w-3 h-3 text-[#FF3E00]" />
                          ) : lapPersenSort === 'desc' ? (
                            <ArrowDown className="w-3 h-3 text-[#00FF94]" />
                          ) : (
                            <ArrowUpDown className="w-3 h-3 text-zinc-500" />
                          )}
                        </button>
                      </th>
                      <th className="py-2.5 px-3 text-left">Status Saldo</th>
                      <th className="py-2.5 px-3 text-right">Jumlah Pengisian</th>
                      <th className="py-2.5 px-3 text-left">Status Penurunan</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#1a1a1c]">
                    {filteredLaporan.length === 0 ? (
                      <tr>
                        <td colSpan={12} className="py-8 text-center text-zinc-500">
                          Tidak ada data laporan sesuai filter yang dipilih.
                        </td>
                      </tr>
                    ) : (
                      filteredLaporan.map((r) => {
                        const pengisian = pengisianByAtmDateMap.get(`${r.tanggal}|${r.idAtm}`);
                        return (
                          <tr key={r.idLog} className="hover:bg-[#141417]">
                            <td className="py-2.5 px-3">{r.tanggal}</td>
                            <td className="py-2.5 px-3">{r.jam}</td>
                            <td className="py-2.5 px-3 font-bold text-white">{r.idAtm}</td>
                            <td className="py-2.5 px-3 font-semibold" style={{ color: BANK_PALETTE[r.bank].primary }}>{r.bank}</td>
                            <td className="py-2.5 px-3 text-zinc-300">{r.lokasi}</td>
                            <td className="py-2.5 px-3 text-right tabular-nums text-zinc-400">{formatRp(r.saldoSebelumnya)}</td>
                            <td className="py-2.5 px-3 text-right font-bold text-white tabular-nums">{formatRp(r.saldoSekarang)}</td>
                            <td className="py-2.5 px-3 text-right tabular-nums">{formatRp(r.penurunanSaldo)}</td>
                            <td className="py-2.5 px-3 text-right tabular-nums">{r.persenSaldo}%</td>
                            <td className={`py-2.5 px-3 font-bold ${r.statusSaldo === 'URGENT' ? 'text-[#FF3E00]' : r.statusSaldo === 'PERINGATAN' ? 'text-amber-400' : 'text-[#00FF94]'}`}>
                              {r.statusSaldo}
                            </td>
                            <td
                              className="py-2.5 px-3 text-right tabular-nums"
                              title={
                                pengisian && pengisian.totalNominal > 0
                                  ? `20rb: ${pengisian.lbr20k.toLocaleString('id-ID')} lbr | 50rb: ${pengisian.lbr50k.toLocaleString('id-ID')} lbr | 100rb: ${pengisian.lbr100k.toLocaleString('id-ID')} lbr`
                                  : 'Belum ada pengisian kas diinput'
                              }
                            >
                              {pengisian && pengisian.totalNominal > 0 ? (
                                <span className="font-bold text-[#00FF94]">{formatRp(pengisian.totalNominal)}</span>
                              ) : (
                                <span className="text-zinc-600">-</span>
                              )}
                            </td>
                            <td className={`py-2.5 px-3 ${r.statusPenurunan === 'Tidak Ada Penurunan Saldo' ? 'text-indigo-400 font-semibold' : ''}`}>
                              {r.statusPenurunan}
                            </td>
                          </tr>
                        );
                      })
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* ===================== TAB 5: USER AKSES (CRUD) ===================== */}
          {activeTab === 'userAkses' && currentUser.role === 'Admin' && (
            <div className="bg-black border border-[#2A2A2E] p-5">
              <div className="flex flex-wrap items-center justify-between gap-3 mb-4">
                <div>
                  <h3 className="text-sm font-bold text-white flex items-center gap-1.5">
                    <ShieldCheck className="w-4 h-4 text-[#00FF94]" /> Manajemen User Akses (CRUD)
                  </h3>
                  <p className="text-xs text-zinc-400 mt-0.5 font-sans">
                    Buat, ubah, atau hapus akun pengguna, role, serta batasan akses bank
                  </p>
                </div>
                <button
                  type="button"
                  onClick={() => openUserModal('create')}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-bold bg-[#FF3E00] text-white hover:bg-[#e63800]"
                >
                  <Plus className="w-3.5 h-3.5" /> Tambah User Baru
                </button>
              </div>

              <div className="overflow-x-auto border border-[#2A2A2E]">
                <table className="w-full text-xs">
                  <thead className="bg-[#141417] text-zinc-400 border-b border-[#2A2A2E]">
                    <tr>
                      <th className="py-2.5 px-3 text-left">ID User</th>
                      <th className="py-2.5 px-3 text-left">Username</th>
                      <th className="py-2.5 px-3 text-left">Nama Lengkap</th>
                      <th className="py-2.5 px-3 text-left">Role</th>
                      <th className="py-2.5 px-3 text-left">Akses Bank</th>
                      <th className="py-2.5 px-3 text-left">Status</th>
                      <th className="py-2.5 px-3 text-left">Diperbarui</th>
                      <th className="py-2.5 px-3 text-right">Aksi</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#1a1a1c]">
                    {users.map((u) => (
                      <tr key={u.idUser} className="hover:bg-[#141417]">
                        <td className="py-2.5 px-3 text-zinc-500">{u.idUser}</td>
                        <td className="py-2.5 px-3 font-bold text-white">{u.username}</td>
                        <td className="py-2.5 px-3">{u.namaLengkap}</td>
                        <td className="py-2.5 px-3">{u.role}</td>
                        <td className="py-2.5 px-3 text-[#00FF94]">{u.aksesBank}</td>
                        <td className={`py-2.5 px-3 font-bold ${u.status === 'Aktif' ? 'text-[#00FF94]' : 'text-[#FF3E00]'}`}>
                          {u.status}
                        </td>
                        <td className="py-2.5 px-3 text-zinc-500">{u.diperbaruiPada}</td>
                        <td className="py-2.5 px-3 text-right whitespace-nowrap">
                          <button
                            type="button"
                            onClick={() => openUserModal('edit', u)}
                            className="inline-flex items-center gap-1 px-2 py-1 text-xs border border-[#2A2A2E] bg-[#141417] text-zinc-200 hover:border-zinc-500 mr-1"
                          >
                            <Pencil className="w-3 h-3" /> Edit
                          </button>
                          <button
                            type="button"
                            disabled={u.username.toLowerCase() === currentUser.username.toLowerCase()}
                            onClick={() =>
                              setConfirmState({
                                title: 'Hapus User Akses',
                                message: `Yakin ingin menghapus akun "${u.username}"?`,
                                onConfirm: () => {
                                  setUsers((prev) => prev.filter((x) => x.idUser !== u.idUser));
                                  setConfirmState(null);
                                  notify(`User ${u.username} berhasil dihapus.`);
                                },
                              })
                            }
                            className="inline-flex items-center gap-1 px-2 py-1 text-xs text-[#FF3E00] border border-[#FF3E00]/40 hover:bg-[#FF3E00]/10 disabled:opacity-40 disabled:cursor-not-allowed"
                          >
                            <Trash2 className="w-3 h-3" /> Hapus
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* ===================== TAB 6: APPS SCRIPT CODE & TUTORIAL ===================== */}
          {activeTab === 'appsScript' && <GasCodeViewer />}
        </main>

        {/* Clean Functional Footer */}
        <footer className="no-print px-6 py-2 border-t border-[#2A2A2E] bg-black flex flex-wrap items-center justify-between gap-3 text-[11px] text-zinc-400 shrink-0">
          <span>Bank: BNI · BSI · DANAMON · BTN · MEGA</span>
          <span>Ambang Urgent: &lt; 20%</span>
          <span>Tanggal Aktif: {selectedDate}</span>
          <span>User: {currentUser.username} ({currentUser.role})</span>
        </footer>
      </div>

      {/* ===================== MODAL: DETAIL RIWAYAT UNIT ATM/CRM ===================== */}
      {selectedAtmHistory && selectedAtmHistory.master && (
        <div className="fixed inset-0 z-50 bg-black/75 flex items-center justify-center p-4">
          <div className="bg-[#141417] border border-[#2A2A2E] w-full max-w-xl shadow-2xl overflow-hidden">
            <div
              className="px-5 py-4 bg-black border-b border-[#2A2A2E] flex items-center justify-between"
              style={{ borderTopWidth: '3px', borderTopColor: BANK_PALETTE[selectedAtmHistory.master.bank].primary }}
            >
              <div>
                <h3 className="text-sm font-bold text-white">
                  Detail Unit {selectedAtmHistory.master.idAtm} ({selectedAtmHistory.master.bank})
                </h3>
                <div className="text-xs text-zinc-400 mt-0.5">
                  {selectedAtmHistory.master.lokasi} · Kapasitas {formatRp(selectedAtmHistory.master.kapasitasMax)}
                </div>
              </div>
              <button type="button" onClick={() => setDetailAtmId(null)} className="text-zinc-400 hover:text-white">
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-5 space-y-3 max-h-[70vh] overflow-y-auto">
              <div className="text-xs font-semibold text-zinc-300">
                Riwayat Saldo Per Jam ({selectedDate})
              </div>
              {selectedAtmHistory.logs.length === 0 ? (
                <div className="text-xs text-zinc-500 py-4 text-center">Belum ada log pada tanggal ini.</div>
              ) : (
                <div className="space-y-2.5">
                  {selectedAtmHistory.logs.map((l) => (
                    <div key={l.idLog} className="p-3 border border-[#2A2A2E] bg-black space-y-1.5">
                      <div className="flex items-center justify-between text-xs">
                        <span className="font-bold text-white">Jam {l.jam}</span>
                        <span className="font-bold text-[#00FF94] tabular-nums">
                          {formatRp(l.saldoSekarang)} ({l.persenSaldo}%)
                        </span>
                      </div>
                      <div className="w-full h-1.5 bg-[#2A2A2E] overflow-hidden">
                        <div
                          className="h-full"
                          style={{
                            width: `${Math.min(100, l.persenSaldo)}%`,
                            backgroundColor: l.persenSaldo < 20 ? '#FF3E00' : '#00FF94',
                          }}
                        />
                      </div>
                      <div className="flex items-center justify-between text-[11px] text-zinc-400 tabular-nums">
                        <span>{l.statusPenurunan}</span>
                        <span>
                          Selisih: {l.penurunanSaldo > 0 ? `-${formatRp(l.penurunanSaldo)}` : l.penurunanSaldo < 0 ? `+${formatRp(Math.abs(l.penurunanSaldo))}` : 'Rp 0'}
                        </span>
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </div>

            <div className="px-5 py-3 bg-black border-t border-[#2A2A2E] flex justify-between items-center">
              <button
                type="button"
                onClick={() => {
                  const last = selectedAtmHistory.logs[selectedAtmHistory.logs.length - 1];
                  setDetailAtmId(null);
                  if (last) openReplenishModal(last);
                }}
                className="px-3.5 py-2 text-xs font-bold bg-[#FF3E00] text-white hover:bg-[#e63800]"
              >
                + Update / Isi Kas Jam Berikutnya
              </button>
              <button
                type="button"
                onClick={() => setDetailAtmId(null)}
                className="px-3.5 py-2 text-xs font-semibold border border-[#2A2A2E] bg-[#141417] text-zinc-300 hover:text-white"
              >
                Tutup
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ===================== MODAL: SALDO PERJAM (CREATE/EDIT) ===================== */}
      {saldoModal && (
        <div className="fixed inset-0 z-50 bg-black/75 flex items-center justify-center p-4">
          <div className="bg-[#141417] border border-[#2A2A2E] w-full max-w-md shadow-2xl overflow-hidden">
            <div className="px-5 py-4 bg-black border-b border-[#2A2A2E] flex items-center justify-between">
              <h3 className="text-sm font-bold text-white">
                {saldoModal.titleOverride ||
                  (saldoModal.mode === 'edit' ? `Edit Log Saldo (${saldoModal.item?.idLog})` : 'Input Saldo Perjam Manual')}
              </h3>
              <button type="button" onClick={() => setSaldoModal(null)} className="text-zinc-400 hover:text-white">
                <X className="w-4 h-4" />
              </button>
            </div>
            <form onSubmit={handleSaveSaldo}>
              <div className="p-5 space-y-4">
                <div className="grid grid-cols-2 gap-3">
                  <div>
                    <label className="block text-[11px] font-semibold text-zinc-400 mb-1">Tanggal</label>
                    <input type="date" value={fSaldoTgl} onChange={(e) => setFSaldoTgl(e.target.value)} required className="w-full px-3 py-2 text-xs border border-[#2A2A2E] bg-black text-white" />
                  </div>
                  <div>
                    <label className="block text-[11px] font-semibold text-zinc-400 mb-1">Jam Monitoring</label>
                    <input type="time" value={fSaldoJam} onChange={(e) => setFSaldoJam(e.target.value)} required className="w-full px-3 py-2 text-xs border border-[#2A2A2E] bg-black text-white" />
                  </div>
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-zinc-400 mb-1">Unit ATM / CRM</label>
                  <select value={fSaldoAtm} onChange={(e) => setFSaldoAtm(e.target.value)} required className="w-full px-3 py-2 text-xs border border-[#2A2A2E] bg-black text-white">
                    {masters
                      .filter((m) => allowedBanks.includes(m.bank))
                      .map((m) => (
                        <option key={m.idAtm} value={m.idAtm}>
                          {m.idAtm} — {m.bank} ({m.lokasi})
                        </option>
                      ))}
                  </select>
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-zinc-400 mb-1">Saldo Sekarang (Rp)</label>
                  <input type="number" min="0" step="1000" value={fSaldoVal} onChange={(e) => setFSaldoVal(e.target.value)} required placeholder="Contoh: 145000000" className="w-full px-3 py-2 text-xs font-mono border border-[#2A2A2E] bg-black text-white" />
                </div>
              </div>
              <div className="px-5 py-3 bg-black border-t border-[#2A2A2E] flex justify-end gap-2">
                <button type="button" onClick={() => setSaldoModal(null)} className="px-3.5 py-2 text-xs font-semibold border border-[#2A2A2E] bg-[#141417] text-zinc-300">Batal</button>
                <button type="submit" className="px-4 py-2 text-xs font-bold bg-[#FF3E00] text-white hover:bg-[#e63800]">Simpan Data</button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* ===================== MODAL: MASTER ATM (CREATE/EDIT) ===================== */}
      {masterModal && (
        <div className="fixed inset-0 z-50 bg-black/75 flex items-center justify-center p-4">
          <div className="bg-[#141417] border border-[#2A2A2E] w-full max-w-lg shadow-2xl overflow-hidden">
            <div className="px-5 py-4 bg-black border-b border-[#2A2A2E] flex items-center justify-between">
              <h3 className="text-sm font-bold text-white">
                {masterModal.mode === 'edit' ? `Edit Unit (${masterModal.item?.idAtm})` : 'Tambah Unit ATM / CRM'}
              </h3>
              <button type="button" onClick={() => setMasterModal(null)} className="text-zinc-400 hover:text-white">
                <X className="w-4 h-4" />
              </button>
            </div>
            <form onSubmit={handleSaveMaster}>
              <div className="p-5 space-y-3.5">
                <div className="grid grid-cols-2 gap-3">
                  <div>
                    <label className="block text-[11px] font-semibold text-zinc-400 mb-1">ID ATM / CRM</label>
                    <input value={fAtmId} onChange={(e) => setFAtmId(e.target.value)} readOnly={masterModal.mode === 'edit'} required placeholder="BNI-ATM-003" className="w-full px-3 py-2 text-xs font-mono border border-[#2A2A2E] bg-black text-white read-only:opacity-60" />
                  </div>
                  <div>
                    <label className="block text-[11px] font-semibold text-zinc-400 mb-1">Bank</label>
                    <select value={fAtmBank} onChange={(e) => setFAtmBank(e.target.value as BankCode)} className="w-full px-3 py-2 text-xs border border-[#2A2A2E] bg-black text-white">
                      {BANKS.map((b) => <option key={b} value={b}>{b}</option>)}
                    </select>
                  </div>
                </div>
                <div className="grid grid-cols-2 gap-3">
                  <div>
                    <label className="block text-[11px] font-semibold text-zinc-400 mb-1">Tipe Mesin</label>
                    <select value={fAtmTipe} onChange={(e) => setFAtmTipe(e.target.value as MachineType)} className="w-full px-3 py-2 text-xs border border-[#2A2A2E] bg-black text-white">
                      <option value="ATM">ATM</option>
                      <option value="CRM">CRM</option>
                    </select>
                  </div>
                  <div>
                    <label className="block text-[11px] font-semibold text-zinc-400 mb-1">Status Mesin</label>
                    <select value={fAtmStatus} onChange={(e) => setFAtmStatus(e.target.value as 'Aktif' | 'Nonaktif')} className="w-full px-3 py-2 text-xs border border-[#2A2A2E] bg-black text-white">
                      <option value="Aktif">Aktif</option>
                      <option value="Nonaktif">Nonaktif</option>
                    </select>
                  </div>
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-zinc-400 mb-1">Lokasi Penempatan</label>
                  <input value={fAtmLokasi} onChange={(e) => setFAtmLokasi(e.target.value)} required className="w-full px-3 py-2 text-xs border border-[#2A2A2E] bg-black text-white" />
                </div>
                <div className="grid grid-cols-2 gap-3">
                  <div>
                    <label className="block text-[11px] font-semibold text-zinc-400 mb-1">Kapasitas Max (Rp)</label>
                    <input type="number" value={fAtmKap} onChange={(e) => setFAtmKap(e.target.value)} required className="w-full px-3 py-2 text-xs font-mono border border-[#2A2A2E] bg-black text-white" />
                  </div>
                  <div>
                    <label className="block text-[11px] font-semibold text-zinc-400 mb-1">Batas Urgent (%)</label>
                    <input type="number" value={fAtmUrg} onChange={(e) => setFAtmUrg(e.target.value)} required className="w-full px-3 py-2 text-xs font-mono border border-[#2A2A2E] bg-black text-white" />
                  </div>
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-zinc-400 mb-1">Keterangan</label>
                  <input value={fAtmKet} onChange={(e) => setFAtmKet(e.target.value)} className="w-full px-3 py-2 text-xs border border-[#2A2A2E] bg-black text-white" />
                </div>
              </div>
              <div className="px-5 py-3 bg-black border-t border-[#2A2A2E] flex justify-end gap-2">
                <button type="button" onClick={() => setMasterModal(null)} className="px-3.5 py-2 text-xs font-semibold border border-[#2A2A2E] bg-[#141417] text-zinc-300">Batal</button>
                <button type="submit" className="px-4 py-2 text-xs font-bold bg-[#FF3E00] text-white hover:bg-[#e63800]">Simpan Unit</button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* ===================== MODAL: USER AKSES (CREATE/EDIT) ===================== */}
      {userModal && (
        <div className="fixed inset-0 z-50 bg-black/75 flex items-center justify-center p-4">
          <div className="bg-[#141417] border border-[#2A2A2E] w-full max-w-md shadow-2xl overflow-hidden">
            <div className="px-5 py-4 bg-black border-b border-[#2A2A2E] flex items-center justify-between">
              <h3 className="text-sm font-bold text-white">
                {userModal.mode === 'edit' ? `Edit User (${userModal.item?.username})` : 'Tambah User Akses Baru'}
              </h3>
              <button type="button" onClick={() => setUserModal(null)} className="text-zinc-400 hover:text-white">
                <X className="w-4 h-4" />
              </button>
            </div>
            <form onSubmit={handleSaveUser}>
              <div className="p-5 space-y-3.5">
                <div className="grid grid-cols-2 gap-3">
                  <div>
                    <label className="block text-[11px] font-semibold text-zinc-400 mb-1">Username</label>
                    <input value={fUsrName} onChange={(e) => setFUsrName(e.target.value)} required className="w-full px-3 py-2 text-xs border border-[#2A2A2E] bg-black text-white" />
                  </div>
                  <div>
                    <label className="block text-[11px] font-semibold text-zinc-400 mb-1">Nama Lengkap</label>
                    <input value={fUsrFull} onChange={(e) => setFUsrFull(e.target.value)} required className="w-full px-3 py-2 text-xs border border-[#2A2A2E] bg-black text-white" />
                  </div>
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-zinc-400 mb-1">
                    Password {userModal.mode === 'edit' ? '(kosongkan jika tidak diubah)' : ''}
                  </label>
                  <input type="password" value={fUsrPass} onChange={(e) => setFUsrPass(e.target.value)} required={userModal.mode === 'create'} className="w-full px-3 py-2 text-xs border border-[#2A2A2E] bg-black text-white" />
                </div>
                <div className="grid grid-cols-2 gap-3">
                  <div>
                    <label className="block text-[11px] font-semibold text-zinc-400 mb-1">Role</label>
                    <select value={fUsrRole} onChange={(e) => setFUsrRole(e.target.value as UserRole)} className="w-full px-3 py-2 text-xs border border-[#2A2A2E] bg-black text-white">
                      <option value="Admin">Admin</option>
                      <option value="Supervisor">Supervisor</option>
                      <option value="Operator">Operator</option>
                    </select>
                  </div>
                  <div>
                    <label className="block text-[11px] font-semibold text-zinc-400 mb-1">Status</label>
                    <select value={fUsrStatus} onChange={(e) => setFUsrStatus(e.target.value as 'Aktif' | 'Nonaktif')} className="w-full px-3 py-2 text-xs border border-[#2A2A2E] bg-black text-white">
                      <option value="Aktif">Aktif</option>
                      <option value="Nonaktif">Nonaktif</option>
                    </select>
                  </div>
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-zinc-400 mb-1">Akses Bank (SEMUA atau BNI,BSI)</label>
                  <input value={fUsrBank} onChange={(e) => setFUsrBank(e.target.value)} required className="w-full px-3 py-2 text-xs font-mono border border-[#2A2A2E] bg-black text-white" />
                </div>
              </div>
              <div className="px-5 py-3 bg-black border-t border-[#2A2A2E] flex justify-end gap-2">
                <button type="button" onClick={() => setUserModal(null)} className="px-3.5 py-2 text-xs font-semibold border border-[#2A2A2E] bg-[#141417] text-zinc-300">Batal</button>
                <button type="submit" className="px-4 py-2 text-xs font-bold bg-[#FF3E00] text-white hover:bg-[#e63800]">Simpan User</button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* ===================== MODAL: PENGISIAN DENOM (CREATE/EDIT) ===================== */}
      {denomModal && (
        <div className="fixed inset-0 z-50 bg-black/75 flex items-center justify-center p-4">
          <div className="bg-[#141417] border border-[#2A2A2E] w-full max-w-lg shadow-2xl overflow-hidden">
            <div className="px-5 py-4 bg-black border-b border-[#2A2A2E] flex items-center justify-between">
              <h3 className="text-sm font-bold text-white">
                {denomModal.titleOverride ||
                  (denomModal.mode === 'edit'
                    ? `Edit Pengisian Denom (${denomModal.item?.idPengisian})`
                    : 'Input Pengisian Kas Sesuai Denom')}
              </h3>
              <button type="button" onClick={() => setDenomModal(null)} className="text-zinc-400 hover:text-white">
                <X className="w-4 h-4" />
              </button>
            </div>
            <form onSubmit={handleSaveDenom}>
              <div className="p-5 space-y-4 max-h-[75vh] overflow-y-auto">
                <div className="grid grid-cols-2 gap-3">
                  <div>
                    <label className="block text-[11px] font-semibold text-zinc-400 mb-1">Tanggal</label>
                    <input type="date" value={fDenTgl} onChange={(e) => setFDenTgl(e.target.value)} required className="w-full px-3 py-2 text-xs border border-[#2A2A2E] bg-black text-white" />
                  </div>
                  <div>
                    <label className="block text-[11px] font-semibold text-zinc-400 mb-1">Jam Pengisian</label>
                    <input type="time" value={fDenJam} onChange={(e) => setFDenJam(e.target.value)} required className="w-full px-3 py-2 text-xs border border-[#2A2A2E] bg-black text-white" />
                  </div>
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-zinc-400 mb-1">Unit ATM / CRM</label>
                  <select value={fDenAtm} onChange={(e) => setFDenAtm(e.target.value)} required className="w-full px-3 py-2 text-xs border border-[#2A2A2E] bg-black text-white">
                    {masters
                      .filter((m) => allowedBanks.includes(m.bank))
                      .map((m) => (
                        <option key={m.idAtm} value={m.idAtm}>
                          {m.idAtm} — {m.bank} ({m.lokasi})
                        </option>
                      ))}
                  </select>
                </div>

                <div className="space-y-3 bg-black border border-[#2A2A2E] p-3.5">
                  <div className="text-[11px] uppercase tracking-wider text-zinc-400 font-bold">
                    Rincian Lembar Pecahan Kas
                  </div>

                  {/* Denom 20.000 */}
                  <div className="flex flex-wrap items-center justify-between gap-2 pb-2.5 border-b border-[#1f1f24]">
                    <div>
                      <div className="text-xs font-bold text-cyan-400">Denom Rp 20.000</div>
                      <div className="text-[11px] text-zinc-500 tabular-nums">
                        Subtotal: {formatRp((Math.max(0, Number(fDen20k) || 0)) * 20_000)}
                      </div>
                    </div>
                    <div className="flex items-center gap-1.5">
                      <button type="button" onClick={() => setFDen20k((v) => String((Number(v) || 0) + 500))} className="px-2 py-1 text-[10px] border border-[#2A2A2E] bg-[#141417] text-zinc-300 hover:border-cyan-400">+500</button>
                      <button type="button" onClick={() => setFDen20k((v) => String((Number(v) || 0) + 1000))} className="px-2 py-1 text-[10px] border border-[#2A2A2E] bg-[#141417] text-zinc-300 hover:border-cyan-400">+1000</button>
                      <input type="number" min="0" step="1" value={fDen20k} onChange={(e) => setFDen20k(e.target.value)} className="w-24 px-2.5 py-1.5 text-xs text-right font-mono border border-[#2A2A2E] bg-[#141417] text-white" />
                      <span className="text-[11px] text-zinc-500">lbr</span>
                    </div>
                  </div>

                  {/* Denom 50.000 */}
                  <div className="flex flex-wrap items-center justify-between gap-2 pb-2.5 border-b border-[#1f1f24]">
                    <div>
                      <div className="text-xs font-bold text-blue-400">Denom Rp 50.000</div>
                      <div className="text-[11px] text-zinc-500 tabular-nums">
                        Subtotal: {formatRp((Math.max(0, Number(fDen50k) || 0)) * 50_000)}
                      </div>
                    </div>
                    <div className="flex items-center gap-1.5">
                      <button type="button" onClick={() => setFDen50k((v) => String((Number(v) || 0) + 1000))} className="px-2 py-1 text-[10px] border border-[#2A2A2E] bg-[#141417] text-zinc-300 hover:border-blue-400">+1000</button>
                      <button type="button" onClick={() => setFDen50k((v) => String((Number(v) || 0) + 2000))} className="px-2 py-1 text-[10px] border border-[#2A2A2E] bg-[#141417] text-zinc-300 hover:border-blue-400">+2000</button>
                      <input type="number" min="0" step="1" value={fDen50k} onChange={(e) => setFDen50k(e.target.value)} className="w-24 px-2.5 py-1.5 text-xs text-right font-mono border border-[#2A2A2E] bg-[#141417] text-white" />
                      <span className="text-[11px] text-zinc-500">lbr</span>
                    </div>
                  </div>

                  {/* Denom 100.000 */}
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div>
                      <div className="text-xs font-bold text-[#FF3E00]">Denom Rp 100.000</div>
                      <div className="text-[11px] text-zinc-500 tabular-nums">
                        Subtotal: {formatRp((Math.max(0, Number(fDen100k) || 0)) * 100_000)}
                      </div>
                    </div>
                    <div className="flex items-center gap-1.5">
                      <button type="button" onClick={() => setFDen100k((v) => String((Number(v) || 0) + 1000))} className="px-2 py-1 text-[10px] border border-[#2A2A2E] bg-[#141417] text-zinc-300 hover:border-[#FF3E00]">+1000</button>
                      <button type="button" onClick={() => setFDen100k((v) => String((Number(v) || 0) + 2000))} className="px-2 py-1 text-[10px] border border-[#2A2A2E] bg-[#141417] text-zinc-300 hover:border-[#FF3E00]">+2000</button>
                      <input type="number" min="0" step="1" value={fDen100k} onChange={(e) => setFDen100k(e.target.value)} className="w-24 px-2.5 py-1.5 text-xs text-right font-mono border border-[#2A2A2E] bg-[#141417] text-white" />
                      <span className="text-[11px] text-zinc-500">lbr</span>
                    </div>
                  </div>

                  <div className="pt-3 border-t border-[#2A2A2E] flex items-center justify-between">
                    <span className="text-xs font-bold uppercase text-zinc-300">Total Pengisian Kas</span>
                    <span className="text-base font-bold text-[#00FF94] tabular-nums">
                      {formatRp(calcDenomTotal(Number(fDen20k), Number(fDen50k), Number(fDen100k)))}
                    </span>
                  </div>
                </div>

                <div>
                  <label className="block text-[11px] font-semibold text-zinc-400 mb-1">Keterangan / No. BA Pengisian</label>
                  <input value={fDenKet} onChange={(e) => setFDenKet(e.target.value)} placeholder="Contoh: Pengisian kaset pagi / replenish urgent" className="w-full px-3 py-2 text-xs border border-[#2A2A2E] bg-black text-white" />
                </div>

                {denomModal.mode === 'create' && (
                  <label className="flex items-center gap-2 text-xs text-zinc-300 cursor-pointer select-none">
                    <input
                      type="checkbox"
                      checked={fDenUpdateSaldo}
                      onChange={(e) => setFDenUpdateSaldo(e.target.checked)}
                      className="accent-[#00FF94]"
                    />
                    <span>Sekaligus tambahkan nominal ke Log Saldo Perjam unit terkait</span>
                  </label>
                )}
              </div>
              <div className="px-5 py-3 bg-black border-t border-[#2A2A2E] flex justify-end gap-2">
                <button type="button" onClick={() => setDenomModal(null)} className="px-3.5 py-2 text-xs font-semibold border border-[#2A2A2E] bg-[#141417] text-zinc-300">Batal</button>
                <button type="submit" className="px-4 py-2 text-xs font-bold bg-[#FF3E00] text-white hover:bg-[#e63800]">Simpan Pengisian</button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* ===================== MODAL: KONFIRMASI HAPUS ===================== */}
      {confirmState && (
        <div className="fixed inset-0 z-50 bg-black/75 flex items-center justify-center p-4">
          <div className="bg-[#141417] border border-[#2A2A2E] w-full max-w-sm shadow-2xl overflow-hidden">
            <div className="px-5 py-4 bg-black border-b border-[#2A2A2E]">
              <h3 className="text-sm font-bold text-white">{confirmState.title}</h3>
            </div>
            <div className="p-5 text-xs text-zinc-300 leading-relaxed">{confirmState.message}</div>
            <div className="px-5 py-3 bg-black border-t border-[#2A2A2E] flex justify-end gap-2">
              <button type="button" onClick={() => setConfirmState(null)} className="px-3.5 py-2 text-xs font-semibold border border-[#2A2A2E] bg-[#141417] text-zinc-300">Batal</button>
              <button type="button" onClick={confirmState.onConfirm} className="px-3.5 py-2 text-xs font-bold bg-[#FF3E00] text-white hover:bg-[#e63800]">Ya, Hapus</button>
            </div>
          </div>
        </div>
      )}

      {/* ===================== TOAST NOTIFICATION ===================== */}
      {toast && (
        <div
          className={`no-print fixed bottom-10 right-5 z-50 px-4 py-2.5 border text-xs font-bold shadow-xl ${
            toast.type === 'error'
              ? 'bg-black border-[#FF3E00] text-[#FF3E00]'
              : 'bg-black border-[#00FF94] text-[#00FF94]'
          }`}
        >
          {toast.message}
        </div>
      )}
    </div>
  );
}
