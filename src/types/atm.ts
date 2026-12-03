export type BankCode = 'BNI' | 'BSI' | 'DANAMON' | 'BTN' | 'MEGA';
export type MachineType = 'ATM' | 'CRM';
export type UserRole = 'Admin' | 'Supervisor' | 'Operator';
export type SaldoStatus = 'URGENT' | 'PERINGATAN' | 'AMAN';
export type DropStatus =
  | 'Ada Penurunan'
  | 'Tidak Ada Penurunan Saldo'
  | 'Pengisian / Naik'
  | 'Data Awal';

export interface UserAccount {
  idUser: string;
  username: string;
  password: string;
  namaLengkap: string;
  role: UserRole;
  aksesBank: string; // 'SEMUA' atau daftar bank dipisah koma
  status: 'Aktif' | 'Nonaktif';
  dibuatPada: string;
  diperbaruiPada: string;
}

export interface MasterAtm {
  idAtm: string;
  bank: BankCode;
  tipeMesin: MachineType;
  lokasi: string;
  kapasitasMax: number;
  batasUrgent: number;
  statusMesin: 'Aktif' | 'Nonaktif';
  keterangan: string;
  diperbaruiPada: string;
}

export interface SaldoLog {
  idLog: string;
  tanggal: string; // yyyy-MM-dd
  jam: string; // HH:mm
  idAtm: string;
  bank: BankCode;
  tipeMesin: MachineType;
  lokasi: string;
  kapasitasMax: number;
  saldoSebelumnya: number;
  saldoSekarang: number;
  penurunanSaldo: number;
  persenSaldo: number;
  statusSaldo: SaldoStatus;
  statusPenurunan: DropStatus;
  sumberInput: string;
  diinputOleh: string;
  waktuInput: string;
}

export interface ExcelPreviewRow {
  tanggal: string;
  jam: string;
  idAtm: string;
  bank: BankCode;
  tipeMesin: MachineType;
  lokasi: string;
  kapasitasMax: number;
  saldoSekarang: number;
}

export interface PengisianDenom {
  idPengisian: string;
  tanggal: string;
  jam: string;
  idAtm: string;
  bank: BankCode;
  tipeMesin: MachineType;
  lokasi: string;
  lbr20k: number;
  lbr50k: number;
  lbr100k: number;
  totalNominal: number;
  keterangan: string;
  diinputOleh: string;
  waktuInput: string;
}

