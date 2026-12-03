import { BankCode, DropStatus, MasterAtm, PengisianDenom, SaldoLog, SaldoStatus, UserAccount } from '../types/atm';

export const BANKS: BankCode[] = ['BNI', 'BSI', 'DANAMON', 'BTN', 'MEGA'];

export function todayISO(): string {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

export function shiftDateISO(dateStr: string, offsetDays: number): string {
  const parts = (dateStr || todayISO()).split('-').map(Number);
  const d = parts.length === 3 && parts.every((n) => !Number.isNaN(n))
    ? new Date(parts[0], parts[1] - 1, parts[2])
    : new Date();
  d.setDate(d.getDate() + offsetDays);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

export function nowTimestamp(): string {
  const d = new Date();
  return `${todayISO()} ${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}:00`;
}

export function formatRp(val: number): string {
  return `Rp ${Math.round(val || 0).toLocaleString('id-ID')}`;
}

export function formatShortRp(val: number): string {
  const abs = Math.abs(val || 0);
  if (abs >= 1_000_000_000) return `Rp ${(val / 1_000_000_000).toFixed(2)} M`;
  if (abs >= 1_000_000) return `Rp ${(val / 1_000_000).toFixed(1)} Jt`;
  return formatRp(val);
}

export function computeMetrics(
  idAtm: string,
  tanggal: string,
  jam: string,
  kapasitasMax: number,
  saldoSekarang: number,
  allLogs: SaldoLog[],
  excludeIdLog?: string
): {
  saldoSebelumnya: number;
  penurunanSaldo: number;
  persenSaldo: number;
  statusSaldo: SaldoStatus;
  statusPenurunan: DropStatus;
} {
  const targetKey = `${tanggal} ${jam}`;
  const prevLogs = allLogs
    .filter((l) => {
      if (excludeIdLog && l.idLog === excludeIdLog) return false;
      if (l.idAtm !== idAtm) return false;
      return `${l.tanggal} ${l.jam}` < targetKey;
    })
    .sort((a, b) => `${b.tanggal} ${b.jam}`.localeCompare(`${a.tanggal} ${a.jam}`));

  const hasPrev = prevLogs.length > 0;
  const saldoSebelumnya = hasPrev ? prevLogs[0].saldoSekarang : saldoSekarang;
  const penurunanSaldo = hasPrev ? saldoSebelumnya - saldoSekarang : 0;
  const cap = kapasitasMax > 0 ? kapasitasMax : 800_000_000;
  const persenSaldo = Number(((saldoSekarang / cap) * 100).toFixed(2));

  const statusSaldo: SaldoStatus =
    persenSaldo < 20 ? 'URGENT' : persenSaldo < 35 ? 'PERINGATAN' : 'AMAN';

  let statusPenurunan: DropStatus = 'Data Awal';
  if (hasPrev) {
    if (penurunanSaldo > 0) statusPenurunan = 'Ada Penurunan';
    else if (penurunanSaldo === 0) statusPenurunan = 'Tidak Ada Penurunan Saldo';
    else statusPenurunan = 'Pengisian / Naik';
  }

  return {
    saldoSebelumnya,
    penurunanSaldo,
    persenSaldo,
    statusSaldo,
    statusPenurunan,
  };
}

export function createInitialUsers(): UserAccount[] {
  const ts = nowTimestamp();
  return [
    {
      idUser: 'USR-001',
      username: 'admin',
      password: 'admin123',
      namaLengkap: 'Administrator Kantor',
      role: 'Admin',
      aksesBank: 'SEMUA',
      status: 'Aktif',
      dibuatPada: ts,
      diperbaruiPada: ts,
    },
    {
      idUser: 'USR-002',
      username: 'supervisor',
      password: 'spv123',
      namaLengkap: 'Supervisor Kas ATM',
      role: 'Supervisor',
      aksesBank: 'SEMUA',
      status: 'Aktif',
      dibuatPada: ts,
      diperbaruiPada: ts,
    },
    {
      idUser: 'USR-003',
      username: 'operator',
      password: 'op123',
      namaLengkap: 'Petugas Monitoring',
      role: 'Operator',
      aksesBank: 'BNI,BSI,DANAMON,BTN,MEGA',
      status: 'Aktif',
      dibuatPada: ts,
      diperbaruiPada: ts,
    },
  ];
}

export function createInitialMasterAtms(): MasterAtm[] {
  const ts = nowTimestamp();
  return [
    { idAtm: 'BNI-ATM-001', bank: 'BNI', tipeMesin: 'ATM', lokasi: 'Lobby Utama Kantor Pusat', kapasitasMax: 800_000_000, batasUrgent: 20, statusMesin: 'Aktif', keterangan: 'Unit utama lantai 1', diperbaruiPada: ts },
    { idAtm: 'BNI-CRM-002', bank: 'BNI', tipeMesin: 'CRM', lokasi: 'Drive Thru Barat', kapasitasMax: 1_200_000_000, batasUrgent: 20, statusMesin: 'Aktif', keterangan: 'Setor tarik tunai', diperbaruiPada: ts },
    { idAtm: 'BSI-ATM-001', bank: 'BSI', tipeMesin: 'ATM', lokasi: 'Area Pelayanan Syariah', kapasitasMax: 800_000_000, batasUrgent: 20, statusMesin: 'Aktif', keterangan: 'Pecahan 50rb & 100rb', diperbaruiPada: ts },
    { idAtm: 'BSI-CRM-002', bank: 'BSI', tipeMesin: 'CRM', lokasi: 'Gedung Annex Timur', kapasitasMax: 1_000_000_000, batasUrgent: 20, statusMesin: 'Aktif', keterangan: 'Setor tarik tunai', diperbaruiPada: ts },
    { idAtm: 'DMN-ATM-001', bank: 'DANAMON', tipeMesin: 'ATM', lokasi: 'Kantin & Plaza Selatan', kapasitasMax: 600_000_000, batasUrgent: 20, statusMesin: 'Aktif', keterangan: 'Area publik karyawan', diperbaruiPada: ts },
    { idAtm: 'DMN-CRM-002', bank: 'DANAMON', tipeMesin: 'CRM', lokasi: 'Cabang Pembantu Utara', kapasitasMax: 1_000_000_000, batasUrgent: 20, statusMesin: 'Aktif', keterangan: 'CRM prioritas', diperbaruiPada: ts },
    { idAtm: 'BTN-ATM-001', bank: 'BTN', tipeMesin: 'ATM', lokasi: 'Loket Kredit KPR', kapasitasMax: 700_000_000, batasUrgent: 20, statusMesin: 'Aktif', keterangan: 'Pecahan 100rb', diperbaruiPada: ts },
    { idAtm: 'BTN-CRM-002', bank: 'BTN', tipeMesin: 'CRM', lokasi: 'Gerbang Utama Timur', kapasitasMax: 1_000_000_000, batasUrgent: 20, statusMesin: 'Aktif', keterangan: 'CRM 24 jam', diperbaruiPada: ts },
    { idAtm: 'MGA-ATM-001', bank: 'MEGA', tipeMesin: 'ATM', lokasi: 'Lobby Tower B', kapasitasMax: 600_000_000, batasUrgent: 20, statusMesin: 'Aktif', keterangan: 'Area perkantoran', diperbaruiPada: ts },
    { idAtm: 'MGA-CRM-002', bank: 'MEGA', tipeMesin: 'CRM', lokasi: 'Galeri ATM Sentral', kapasitasMax: 1_000_000_000, batasUrgent: 20, statusMesin: 'Aktif', keterangan: 'CRM utama', diperbaruiPada: ts },
  ];
}

export function createInitialSaldoLogs(masters: MasterAtm[]): SaldoLog[] {
  const today = todayISO();
  const yesterday = shiftDateISO(today, -1);
  const twoDaysAgo = shiftDateISO(today, -2);
  const ts = nowTimestamp();

  const dailySeries: Array<{ date: string; seriesMap: Record<string, [number, number, number]> }> = [
    {
      date: twoDaysAgo,
      seriesMap: {
        'BNI-ATM-001': [540_000_000, 485_000_000, 430_000_000],
        'BNI-CRM-002': [980_000_000, 920_000_000, 865_000_000],
        'BSI-ATM-001': [460_000_000, 410_000_000, 355_000_000],
        'BSI-CRM-002': [780_000_000, 725_000_000, 690_000_000],
        'DMN-ATM-001': [190_000_000, 145_000_000, 105_000_000], // 17.50% URGENT H-2
        'DMN-CRM-002': [520_000_000, 470_000_000, 415_000_000],
        'BTN-ATM-001': [560_000_000, 560_000_000, 560_000_000], // Tidak ada penurunan
        'BTN-CRM-002': [720_000_000, 675_000_000, 635_000_000],
        'MGA-ATM-001': [390_000_000, 340_000_000, 295_000_000],
        'MGA-CRM-002': [850_000_000, 800_000_000, 760_000_000],
      },
    },
    {
      date: yesterday,
      seriesMap: {
        'BNI-ATM-001': [415_000_000, 365_000_000, 325_000_000],
        'BNI-CRM-002': [840_000_000, 790_000_000, 750_000_000],
        'BSI-ATM-001': [340_000_000, 295_000_000, 240_000_000],
        'BSI-CRM-002': [675_000_000, 650_000_000, 650_000_000], // Tidak ada penurunan di 10:00
        'DMN-ATM-001': [490_000_000, 430_000_000, 385_000_000], // Setelah pengisian
        'DMN-CRM-002': [395_000_000, 315_000_000, 230_000_000],
        'BTN-ATM-001': [540_000_000, 515_000_000, 495_000_000],
        'BTN-CRM-002': [610_000_000, 185_000_000, 165_000_000], // 16.50% URGENT H-1
        'MGA-ATM-001': [280_000_000, 230_000_000, 185_000_000],
        'MGA-CRM-002': [745_000_000, 745_000_000, 745_000_000], // Tidak ada penurunan
      },
    },
    {
      date: today,
      seriesMap: {
        'BNI-ATM-001': [310_000_000, 240_000_000, 145_000_000], // 18.13% URGENT
        'BNI-CRM-002': [820_000_000, 760_000_000, 710_000_000],
        'BSI-ATM-001': [220_000_000, 150_000_000, 120_000_000], // 15.00% URGENT
        'BSI-CRM-002': [640_000_000, 640_000_000, 640_000_000], // Tidak ada penurunan
        'DMN-ATM-001': [340_000_000, 290_000_000, 255_000_000],
        'DMN-CRM-002': [210_000_000, 190_000_000, 175_000_000], // 17.50% URGENT
        'BTN-ATM-001': [480_000_000, 480_000_000, 480_000_000], // Tidak ada penurunan
        'BTN-CRM-002': [580_000_000, 520_000_000, 470_000_000],
        'MGA-ATM-001': [160_000_000, 125_000_000, 95_000_000], // 15.83% URGENT
        'MGA-CRM-002': [710_000_000, 665_000_000, 620_000_000],
      },
    },
  ];

  const hours = ['08:00', '09:00', '10:00'];
  const logs: SaldoLog[] = [];
  let seq = 1;

  dailySeries.forEach((day) => {
    hours.forEach((jam, idx) => {
      masters.forEach((m) => {
        const series = day.seriesMap[m.idAtm] || [500_000_000, 460_000_000, 420_000_000];
        const saldoSekarang = series[idx];
        const metrics = computeMetrics(m.idAtm, day.date, jam, m.kapasitasMax, saldoSekarang, logs);
        logs.push({
          idLog: `LOG-${String(seq++).padStart(4, '0')}`,
          tanggal: day.date,
          jam,
          idAtm: m.idAtm,
          bank: m.bank,
          tipeMesin: m.tipeMesin,
          lokasi: m.lokasi,
          kapasitasMax: m.kapasitasMax,
          saldoSebelumnya: metrics.saldoSebelumnya,
          saldoSekarang,
          penurunanSaldo: metrics.penurunanSaldo,
          persenSaldo: metrics.persenSaldo,
          statusSaldo: metrics.statusSaldo,
          statusPenurunan: metrics.statusPenurunan,
          sumberInput: 'Seed Sistem',
          diinputOleh: 'admin',
          waktuInput: ts,
        });
      });
    });
  });

  return logs;
}

export function calcDenomTotal(lbr20k: number, lbr50k: number, lbr100k: number): number {
  return (
    (Math.max(0, Math.floor(lbr20k || 0)) * 20_000) +
    (Math.max(0, Math.floor(lbr50k || 0)) * 50_000) +
    (Math.max(0, Math.floor(lbr100k || 0)) * 100_000)
  );
}

export function createInitialPengisianDenoms(masters: MasterAtm[]): PengisianDenom[] {
  const today = todayISO();
  const yesterday = shiftDateISO(today, -1);
  const twoDaysAgo = shiftDateISO(today, -2);
  const ts = nowTimestamp();
  const seeds: Array<{ tanggal: string; idAtm: string; jam: string; lbr20k: number; lbr50k: number; lbr100k: number; ket: string }> = [
    { tanggal: twoDaysAgo, idAtm: 'BNI-ATM-001', jam: '07:30', lbr20k: 400, lbr50k: 1800, lbr100k: 2200, ket: 'Pengisian pagi H-2' },
    { tanggal: twoDaysAgo, idAtm: 'DMN-ATM-001', jam: '11:00', lbr20k: 500, lbr50k: 2000, lbr100k: 2800, ket: 'Top-up urgent H-2' },
    { tanggal: yesterday, idAtm: 'BNI-CRM-002', jam: '07:40', lbr20k: 600, lbr50k: 2200, lbr100k: 3000, ket: 'Replenish harian kemarin' },
    { tanggal: yesterday, idAtm: 'BSI-ATM-001', jam: '08:00', lbr20k: 0, lbr50k: 2000, lbr100k: 2400, ket: 'Pengisian pecahan 50k/100k' },
    { tanggal: yesterday, idAtm: 'BTN-CRM-002', jam: '11:15', lbr20k: 300, lbr50k: 1600, lbr100k: 3200, ket: 'Pengisian darurat urgent H-1' },
    { tanggal: today, idAtm: 'BNI-CRM-002', jam: '07:30', lbr20k: 500, lbr50k: 2000, lbr100k: 3500, ket: 'Pengisian pagi kaset 1-3' },
    { tanggal: today, idAtm: 'BSI-CRM-002', jam: '07:45', lbr20k: 0, lbr50k: 2400, lbr100k: 2800, ket: 'Pengisian awal operasional' },
    { tanggal: today, idAtm: 'DMN-ATM-001', jam: '08:15', lbr20k: 500, lbr50k: 1600, lbr100k: 1500, ket: 'Replenish rutin pagi' },
    { tanggal: today, idAtm: 'BTN-CRM-002', jam: '08:30', lbr20k: 250, lbr50k: 1500, lbr100k: 3000, ket: 'Pengisian kas terjadwal' },
    { tanggal: today, idAtm: 'MGA-CRM-002', jam: '09:10', lbr20k: 400, lbr50k: 1800, lbr100k: 2600, ket: 'Top-up kaset CRM sentral' },
  ];

  return seeds.map((s, idx) => {
    const m = masters.find((x) => x.idAtm === s.idAtm);
    const totalNominal = calcDenomTotal(s.lbr20k, s.lbr50k, s.lbr100k);
    return {
      idPengisian: `FIL-${String(idx + 1).padStart(4, '0')}`,
      tanggal: s.tanggal,
      jam: s.jam,
      idAtm: s.idAtm,
      bank: m ? m.bank : 'BNI',
      tipeMesin: m ? m.tipeMesin : 'ATM',
      lokasi: m ? m.lokasi : '-',
      lbr20k: s.lbr20k,
      lbr50k: s.lbr50k,
      lbr100k: s.lbr100k,
      totalNominal,
      keterangan: s.ket,
      diinputOleh: 'admin',
      waktuInput: ts,
    };
  });
}

