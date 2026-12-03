import React, { useState } from 'react';
import { BankCode } from '../types/atm';
import { formatRp, formatShortRp } from '../utils/calculations';

export const BANK_PALETTE: Record<
  BankCode,
  { primary: string; glow: string }
> = {
  BNI: { primary: '#06B6D4', glow: 'rgba(6, 182, 212, 0.22)' },
  BSI: { primary: '#00FF94', glow: 'rgba(0, 255, 148, 0.20)' },
  DANAMON: { primary: '#FF3E00', glow: 'rgba(255, 62, 0, 0.24)' },
  BTN: { primary: '#3B82F6', glow: 'rgba(59, 130, 246, 0.24)' },
  MEGA: { primary: '#A855F7', glow: 'rgba(168, 85, 247, 0.24)' },
};

export interface BankSummaryItem {
  bank: BankCode;
  totalSaldo: number;
  totalKapasitas: number;
  persenRata: number;
  jumlahUnit: number;
  jumlahUrgent: number;
  jumlahNoDrop: number;
  penurunanTerakhir: number;
}

export interface HourlyTrendItem {
  jam: string;
  totalSaldo: number;
  totalPenurunan: number;
  byBank: Record<BankCode, number>;
}

interface BankBalanceChartProps {
  data: BankSummaryItem[];
  selectedBank: string;
  onSelectBank: (bank: string) => void;
}

export const BankBalanceChart: React.FC<BankBalanceChartProps> = ({
  data,
  selectedBank,
  onSelectBank,
}) => {
  const [hoveredBank, setHoveredBank] = useState<string | null>(null);
  const [mode, setMode] = useState<'nominal' | 'persen'>('nominal');
  const maxCap = Math.max(...data.map((d) => d.totalKapasitas), 1_000_000_000);

  return (
    <div className="bg-[#141417]/90 border border-[#2A2A2E] p-4 flex flex-col justify-between">
      <div className="flex flex-wrap items-start justify-between gap-3 mb-4">
        <div>
          <span className="text-[11px] uppercase tracking-wider text-zinc-400 block">
            Grafik Saldo Per Bank
          </span>
          <h3 className="text-sm font-bold text-white mt-0.5">
            Kapasitas &amp; Saldo Terisi
          </h3>
        </div>
        <div className="flex items-center gap-2">
          <div className="flex items-center gap-1 p-0.5 bg-black border border-[#2A2A2E]">
            <button
              type="button"
              onClick={() => setMode('nominal')}
              className={`px-2.5 py-1 text-[11px] font-semibold transition-colors whitespace-nowrap ${
                mode === 'nominal' ? 'bg-[#FF3E00] text-white' : 'text-zinc-400 hover:text-white'
              }`}
            >
              Nominal Rp
            </button>
            <button
              type="button"
              onClick={() => setMode('persen')}
              className={`px-2.5 py-1 text-[11px] font-semibold transition-colors whitespace-nowrap ${
                mode === 'persen' ? 'bg-[#FF3E00] text-white' : 'text-zinc-400 hover:text-white'
              }`}
            >
              Persentase %
            </button>
          </div>
          {selectedBank !== 'SEMUA' && (
            <button
              type="button"
              onClick={() => onSelectBank('SEMUA')}
              className="text-[11px] font-semibold text-[#FF3E00] hover:underline whitespace-nowrap"
            >
              Reset
            </button>
          )}
        </div>
      </div>

      {data.length === 0 ? (
        <div className="h-52 flex items-center justify-center text-xs text-zinc-500">
          Belum ada data bank tersedia.
        </div>
      ) : (
        <div className="space-y-3">
          <div className="relative grid grid-cols-5 gap-3 items-end h-52 pt-8 px-2 border-b border-[#2A2A2E]">
            {mode === 'persen' && (
              <div
                className="absolute left-2 right-2 border-t border-dashed border-[#FF3E00]/70 pointer-events-none flex justify-end"
                style={{ bottom: '20%' }}
              >
                <span className="text-[10px] font-semibold text-[#FF3E00] bg-[#141417] px-1 -mt-2.5">
                  Batas Urgent 20%
                </span>
              </div>
            )}

            {data.map((item) => {
              const palette = BANK_PALETTE[item.bank];
              const outerHeightPct =
                mode === 'nominal'
                  ? Math.max(18, Math.round((item.totalKapasitas / maxCap) * 100))
                  : 100;
              const innerFillPct =
                mode === 'nominal'
                  ? item.totalKapasitas > 0
                    ? Math.round((item.totalSaldo / item.totalKapasitas) * 100)
                    : 0
                  : Math.min(100, item.persenRata);

              const isSelected = selectedBank === item.bank;
              const isHovered = hoveredBank === item.bank;
              const isLow = item.persenRata < 20;

              return (
                <button
                  key={item.bank}
                  type="button"
                  onClick={() => onSelectBank(isSelected ? 'SEMUA' : item.bank)}
                  onMouseEnter={() => setHoveredBank(item.bank)}
                  onMouseLeave={() => setHoveredBank(null)}
                  className={`group relative flex flex-col items-center justify-end h-full focus:outline-none transition-all duration-150 ${
                    selectedBank !== 'SEMUA' && !isSelected ? 'opacity-35 hover:opacity-80' : 'opacity-100'
                  }`}
                >
                  {isHovered && (
                    <div className="absolute -top-2 z-20 bg-black text-white border border-[#2A2A2E] text-[11px] px-3 py-2 shadow-xl pointer-events-none whitespace-nowrap tabular-nums">
                      <div className="font-bold flex items-center gap-1.5">
                        <span
                          className="w-2 h-2 rounded-full inline-block"
                          style={{ backgroundColor: palette.primary }}
                        />
                        {item.bank} ({item.jumlahUnit} unit)
                      </div>
                      <div className="mt-0.5 text-zinc-300">Saldo: {formatRp(item.totalSaldo)}</div>
                      <div className="text-zinc-400">Kapasitas: {formatRp(item.totalKapasitas)} ({item.persenRata}%)</div>
                      {item.jumlahUrgent > 0 && (
                        <div className="text-[#FF3E00] font-bold mt-0.5">
                          {item.jumlahUrgent} unit Urgent (&lt;20%)
                        </div>
                      )}
                    </div>
                  )}

                  <div
                    className={`text-[11px] font-mono font-bold mb-1 tabular-nums ${
                      isLow ? 'text-[#FF3E00]' : 'text-zinc-200'
                    }`}
                  >
                    {item.persenRata}%
                  </div>

                  <div
                    className={`w-full max-w-[56px] bg-black overflow-hidden flex flex-col justify-end border transition-all ${
                      isSelected ? 'border-[#FF3E00]' : 'border-[#2A2A2E] group-hover:border-zinc-500'
                    }`}
                    style={{ height: `${outerHeightPct}%` }}
                  >
                    <div
                      className="w-full transition-all duration-300"
                      style={{
                        height: `${Math.min(100, innerFillPct)}%`,
                        backgroundColor: isLow ? '#FF3E00' : palette.primary,
                      }}
                    />
                  </div>
                </button>
              );
            })}
          </div>

          <div className="grid grid-cols-5 gap-3 text-center">
            {data.map((item) => {
              const palette = BANK_PALETTE[item.bank];
              return (
                <button
                  key={item.bank}
                  type="button"
                  onClick={() => onSelectBank(selectedBank === item.bank ? 'SEMUA' : item.bank)}
                  className="min-w-0 text-center group focus:outline-none"
                >
                  <div className="inline-flex items-center gap-1.5 text-xs font-bold text-white group-hover:text-[#FF3E00]">
                    <span
                      className="w-2 h-2 rounded-full shrink-0"
                      style={{ backgroundColor: palette.primary }}
                    />
                    <span className="truncate">{item.bank}</span>
                  </div>
                  <div className="text-[11px] font-mono text-zinc-400 tabular-nums truncate mt-0.5">
                    {formatShortRp(item.totalSaldo)}
                  </div>
                  {item.jumlahUrgent > 0 && (
                    <div className="text-[10px] font-bold text-[#FF3E00] tabular-nums">
                      {item.jumlahUrgent} Urgent
                    </div>
                  )}
                </button>
              );
            })}
          </div>
        </div>
      )}
    </div>
  );
};

interface BankShareDonutProps {
  data: BankSummaryItem[];
  selectedBank: string;
  onSelectBank: (bank: string) => void;
}

export const BankShareDonutChart: React.FC<BankShareDonutProps> = ({
  data,
  selectedBank,
  onSelectBank,
}) => {
  const [hovered, setHovered] = useState<string | null>(null);
  const totalAll = data.reduce((a, b) => a + b.totalSaldo, 0);

  const radius = 64;
  const circumference = 2 * Math.PI * radius;
  let accumulated = 0;

  const hoveredItem = hovered ? data.find((d) => d.bank === hovered) : null;

  return (
    <div className="bg-[#141417]/90 border border-[#2A2A2E] p-4 flex flex-col justify-between">
      <div>
        <span className="text-[11px] uppercase tracking-wider text-zinc-400 block">
          Komposisi Kas Aktif
        </span>
        <h3 className="text-sm font-bold text-white mt-0.5">
          Distribusi Saldo Per Bank
        </h3>
      </div>

      <div className="flex flex-col sm:flex-row items-center gap-5 my-3">
        <div className="relative w-40 h-40 shrink-0 flex items-center justify-center">
          <svg viewBox="0 0 160 160" className="w-full h-full -rotate-90">
            <circle cx="80" cy="80" r={radius} fill="none" stroke="#1f1f24" strokeWidth="22" />
            {totalAll > 0 &&
              data.map((item) => {
                const ratio = item.totalSaldo / totalAll;
                const dash = ratio * circumference;
                const offset = -accumulated * circumference;
                accumulated += ratio;
                const isDimmed = selectedBank !== 'SEMUA' && selectedBank !== item.bank;

                return (
                  <circle
                    key={item.bank}
                    cx="80"
                    cy="80"
                    r={radius}
                    fill="none"
                    stroke={BANK_PALETTE[item.bank].primary}
                    strokeWidth={hovered === item.bank ? 26 : 22}
                    strokeDasharray={`${dash} ${circumference}`}
                    strokeDashoffset={offset}
                    className="cursor-pointer transition-all duration-200"
                    style={{ opacity: isDimmed ? 0.25 : 1 }}
                    onMouseEnter={() => setHovered(item.bank)}
                    onMouseLeave={() => setHovered(null)}
                    onClick={() => onSelectBank(selectedBank === item.bank ? 'SEMUA' : item.bank)}
                  />
                );
              })}
          </svg>
          <div className="absolute inset-0 flex flex-col items-center justify-center text-center pointer-events-none px-4">
            <div className="text-[10px] font-semibold uppercase text-zinc-400">
              {hoveredItem ? hoveredItem.bank : 'Total Kas'}
            </div>
            <div className="text-xs font-bold font-mono text-white tabular-nums mt-0.5">
              {formatShortRp(hoveredItem ? hoveredItem.totalSaldo : totalAll)}
            </div>
            {hoveredItem && totalAll > 0 && (
              <div className="text-[10px] font-mono text-[#00FF94] tabular-nums">
                {((hoveredItem.totalSaldo / totalAll) * 100).toFixed(1)}%
              </div>
            )}
          </div>
        </div>

        <div className="flex-1 w-full space-y-1.5">
          {data.map((item) => {
            const share = totalAll > 0 ? ((item.totalSaldo / totalAll) * 100).toFixed(1) : '0.0';
            const isSelected = selectedBank === item.bank;
            return (
              <button
                key={item.bank}
                type="button"
                onClick={() => onSelectBank(isSelected ? 'SEMUA' : item.bank)}
                onMouseEnter={() => setHovered(item.bank)}
                onMouseLeave={() => setHovered(null)}
                className={`w-full flex items-center justify-between px-2.5 py-1.5 border text-xs transition-colors ${
                  isSelected
                    ? 'bg-black text-white border-[#FF3E00]'
                    : 'bg-black/60 hover:bg-black border-[#2A2A2E] text-zinc-200'
                }`}
              >
                <span className="inline-flex items-center gap-2 font-semibold">
                  <span
                    className="w-2 h-2 rounded-full shrink-0"
                    style={{ backgroundColor: BANK_PALETTE[item.bank].primary }}
                  />
                  {item.bank}
                </span>
                <span className="font-mono text-[11px] tabular-nums text-zinc-300">
                  {formatShortRp(item.totalSaldo)} · {share}%
                </span>
              </button>
            );
          })}
        </div>
      </div>
    </div>
  );
};

interface HourlyTrendChartProps {
  data: HourlyTrendItem[];
  allowedBanks: BankCode[];
}

export const HourlyTrendChart: React.FC<HourlyTrendChartProps> = ({ data, allowedBanks }) => {
  const [hoverIdx, setHoverIdx] = useState<number | null>(null);
  const [viewMode, setViewMode] = useState<'total' | 'perBank'>('total');

  if (data.length === 0) {
    return (
      <div className="bg-[#141417]/90 border border-[#2A2A2E] p-4 flex flex-col justify-between">
        <div>
          <span className="text-[11px] uppercase tracking-wider text-zinc-400 block">
            Tren Saldo Per Jam
          </span>
          <h3 className="text-sm font-bold text-white mt-0.5">Pergerakan &amp; Penurunan Kas</h3>
        </div>
        <div className="h-52 flex items-center justify-center text-xs text-zinc-500">
          Belum ada data log per jam untuk tanggal ini.
        </div>
      </div>
    );
  }

  const width = 620;
  const height = 215;
  const padX = 50;
  const padY = 22;
  const innerW = width - padX * 2;
  const innerH = height - padY * 2;

  const maxVal =
    viewMode === 'total'
      ? Math.max(...data.map((d) => Math.max(d.totalSaldo, d.totalPenurunan)), 100_000_000)
      : Math.max(...data.flatMap((d) => allowedBanks.map((b) => d.byBank[b] || 0)), 100_000_000);

  const stepX = data.length > 1 ? innerW / (data.length - 1) : 0;
  const getX = (i: number) => (data.length === 1 ? padX + innerW / 2 : padX + i * stepX);
  const getY = (val: number) => padY + innerH - (val / maxVal) * innerH;

  const saldoPoints = data.map((d, i) => `${getX(i)},${getY(d.totalSaldo)}`).join(' ');
  const dropPoints = data.map((d, i) => `${getX(i)},${getY(d.totalPenurunan)}`).join(' ');
  const areaPoints =
    data.length > 1
      ? `${getX(0)},${padY + innerH} ${saldoPoints} ${getX(data.length - 1)},${padY + innerH}`
      : '';

  return (
    <div className="bg-[#141417]/90 border border-[#2A2A2E] p-4">
      <div className="flex flex-wrap items-start justify-between gap-3 mb-3">
        <div>
          <span className="text-[11px] uppercase tracking-wider text-zinc-400 block">
            Tren Saldo Per Jam
          </span>
          <h3 className="text-sm font-bold text-white mt-0.5">
            Posisi Kas &amp; Penurunan Per Jam
          </h3>
        </div>

        <div className="flex items-center gap-1 p-0.5 bg-black border border-[#2A2A2E]">
          <button
            type="button"
            onClick={() => setViewMode('total')}
            className={`px-2.5 py-1 text-[11px] font-semibold transition-colors whitespace-nowrap ${
              viewMode === 'total' ? 'bg-[#FF3E00] text-white' : 'text-zinc-400 hover:text-white'
            }`}
          >
            Total vs Turun
          </button>
          <button
            type="button"
            onClick={() => setViewMode('perBank')}
            className={`px-2.5 py-1 text-[11px] font-semibold transition-colors whitespace-nowrap ${
              viewMode === 'perBank' ? 'bg-[#FF3E00] text-white' : 'text-zinc-400 hover:text-white'
            }`}
          >
            Multi-Bank
          </button>
        </div>
      </div>

      {hoverIdx !== null && data[hoverIdx] && (
        <div className="mb-2 px-3 py-1.5 bg-black border border-[#2A2A2E] text-white text-xs flex flex-wrap items-center justify-between gap-3 tabular-nums">
          <span className="font-bold text-[#00FF94]">Jam {data[hoverIdx].jam}</span>
          {viewMode === 'total' ? (
            <div className="flex items-center gap-4 font-mono text-[11px]">
              <span className="text-[#00FF94]">Saldo: {formatRp(data[hoverIdx].totalSaldo)}</span>
              <span className="text-[#FF3E00]">Turun: {formatRp(data[hoverIdx].totalPenurunan)}</span>
            </div>
          ) : (
            <div className="flex flex-wrap items-center gap-3 font-mono text-[11px]">
              {allowedBanks.map((b) => (
                <span key={b} className="inline-flex items-center gap-1">
                  <span
                    className="w-2 h-2 rounded-full"
                    style={{ backgroundColor: BANK_PALETTE[b].primary }}
                  />
                  {b}: {formatShortRp(data[hoverIdx].byBank[b] || 0)}
                </span>
              ))}
            </div>
          )}
        </div>
      )}

      <div className="relative w-full">
        <svg viewBox={`0 0 ${width} ${height}`} className="w-full h-52 overflow-visible">
          <defs>
            <linearGradient id="terminalSaldoArea" x1="0" y1="0" x2="0" y2="1">
              <stop offset="0%" stopColor="#00FF94" stopOpacity="0.22" />
              <stop offset="100%" stopColor="#00FF94" stopOpacity="0.01" />
            </linearGradient>
          </defs>

          {[0, 0.25, 0.5, 0.75, 1].map((t) => {
            const y = padY + innerH * (1 - t);
            return (
              <g key={t}>
                <line x1={padX} y1={y} x2={width - padX} y2={y} stroke="#2A2A2E" strokeDasharray="3 3" />
                <text x={padX - 8} y={y + 4} textAnchor="end" className="fill-zinc-500 text-[10px] font-mono">
                  {((maxVal * t) / 1_000_000_000).toFixed(1)}M
                </text>
              </g>
            );
          })}

          {hoverIdx !== null && (
            <line
              x1={getX(hoverIdx)}
              y1={padY}
              x2={getX(hoverIdx)}
              y2={padY + innerH}
              stroke="#52525b"
              strokeDasharray="2 2"
            />
          )}

          {viewMode === 'total' ? (
            <>
              {areaPoints && <polygon points={areaPoints} fill="url(#terminalSaldoArea)" />}
              {data.length > 1 && (
                <>
                  <polyline fill="none" stroke="#00FF94" strokeWidth="2.5" points={saldoPoints} />
                  <polyline fill="none" stroke="#FF3E00" strokeWidth="2.5" strokeDasharray="5 3" points={dropPoints} />
                </>
              )}
              {data.map((d, i) => (
                <g key={d.jam}>
                  <circle cx={getX(i)} cy={getY(d.totalSaldo)} r={hoverIdx === i ? 5.5 : 4} fill="#00FF94" stroke="#0C0C0E" strokeWidth="2" />
                  <circle cx={getX(i)} cy={getY(d.totalPenurunan)} r={hoverIdx === i ? 5.5 : 4} fill="#FF3E00" stroke="#0C0C0E" strokeWidth="2" />
                </g>
              ))}
            </>
          ) : (
            <>
              {allowedBanks.map((bank) => {
                const pts = data.map((d, i) => `${getX(i)},${getY(d.byBank[bank] || 0)}`).join(' ');
                const color = BANK_PALETTE[bank].primary;
                return (
                  <g key={bank}>
                    {data.length > 1 && <polyline fill="none" stroke={color} strokeWidth="2.5" points={pts} />}
                    {data.map((d, i) => (
                      <circle
                        key={`${bank}-${d.jam}`}
                        cx={getX(i)}
                        cy={getY(d.byBank[bank] || 0)}
                        r={hoverIdx === i ? 5.5 : 3.5}
                        fill={color}
                        stroke="#0C0C0E"
                        strokeWidth="1.5"
                      />
                    ))}
                  </g>
                );
              })}
            </>
          )}

          {data.map((d, i) => (
            <g
              key={`hit-${d.jam}`}
              className="cursor-pointer"
              onMouseEnter={() => setHoverIdx(i)}
              onMouseLeave={() => setHoverIdx(null)}
            >
              <rect x={getX(i) - 24} y={padY} width={48} height={innerH + 24} fill="transparent" />
              <text x={getX(i)} y={height - 4} textAnchor="middle" className="fill-zinc-400 text-[11px] font-mono font-semibold">
                {d.jam}
              </text>
            </g>
          ))}
        </svg>
      </div>

      <div className="flex flex-wrap items-center gap-4 text-[11px] text-zinc-400 pt-1">
        {viewMode === 'total' ? (
          <>
            <span className="inline-flex items-center gap-1.5">
              <span className="w-3 h-0.5 bg-[#00FF94] inline-block" /> Total Saldo Kas
            </span>
            <span className="inline-flex items-center gap-1.5">
              <span className="w-3 h-0.5 bg-[#FF3E00] inline-block" /> Penurunan Saldo Per Jam
            </span>
          </>
        ) : (
          allowedBanks.map((bank) => (
            <span key={bank} className="inline-flex items-center gap-1.5 font-medium">
              <span
                className="w-2 h-2 rounded-full inline-block"
                style={{ backgroundColor: BANK_PALETTE[bank].primary }}
              />
              {bank}
            </span>
          ))
        )}
      </div>
    </div>
  );
};
