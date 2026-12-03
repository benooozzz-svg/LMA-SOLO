import React, { useState } from 'react';
import { Check, Copy, Download, FileCode2, BookOpen } from 'lucide-react';
import codeGsRaw from '../gas/Code.gs?raw';
import indexHtmlRaw from '../gas/Index.html?raw';

export const GasCodeViewer: React.FC = () => {
  const [selectedFile, setSelectedFile] = useState<'Code.gs' | 'Index.html' | 'tutorial'>('tutorial');
  const [copied, setCopied] = useState<string | null>(null);

  const activeContent = selectedFile === 'Code.gs' ? codeGsRaw : indexHtmlRaw;

  const handleCopy = async (filename: 'Code.gs' | 'Index.html', text: string) => {
    try {
      await navigator.clipboard.writeText(text);
      setCopied(filename);
      setTimeout(() => setCopied(null), 2000);
    } catch {
      // Fallback
    }
  };

  const handleDownload = (filename: string, text: string) => {
    const blob = new Blob([text], { type: 'text/plain;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.click();
    URL.revokeObjectURL(url);
  };

  return (
    <div className="space-y-4">
      <div className="bg-[#141417]/90 border border-[#2A2A2E] p-4">
        <div className="flex flex-wrap items-center justify-between gap-4">
          <div>
            <span className="text-[11px] uppercase tracking-wider text-[#FF3E00] font-bold block">
              Google Apps Script + Spreadsheet
            </span>
            <h3 className="text-sm font-bold text-white mt-0.5">
              File Code.gs, Index.html &amp; Panduan Penempatan
            </h3>
          </div>
          <div className="flex items-center gap-1 p-0.5 bg-black border border-[#2A2A2E]">
            <button
              type="button"
              onClick={() => setSelectedFile('tutorial')}
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
                selectedFile === 'tutorial' ? 'bg-[#FF3E00] text-white' : 'text-zinc-400 hover:text-white'
              }`}
            >
              <BookOpen className="w-3.5 h-3.5" /> Panduan Penempatan
            </button>
            <button
              type="button"
              onClick={() => setSelectedFile('Code.gs')}
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
                selectedFile === 'Code.gs' ? 'bg-[#FF3E00] text-white' : 'text-zinc-400 hover:text-white'
              }`}
            >
              <FileCode2 className="w-3.5 h-3.5" /> Code.gs
            </button>
            <button
              type="button"
              onClick={() => setSelectedFile('Index.html')}
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
                selectedFile === 'Index.html' ? 'bg-[#FF3E00] text-white' : 'text-zinc-400 hover:text-white'
              }`}
            >
              <FileCode2 className="w-3.5 h-3.5" /> Index.html
            </button>
          </div>
        </div>
      </div>

      {selectedFile === 'tutorial' ? (
        <div className="bg-[#141417]/90 border border-[#2A2A2E] p-5 space-y-5">
          <div className="grid grid-cols-1 md:grid-cols-2 gap-4 pb-5 border-b border-[#2A2A2E]">
            <div className="p-4 bg-black border border-[#2A2A2E] flex items-center justify-between gap-4">
              <div>
                <div className="text-xs font-bold text-white">1. File Backend: Code.gs</div>
                <div className="text-[11px] text-zinc-400 mt-0.5">Auto-generate database, login, dashboard, import Excel &amp; CRUD</div>
              </div>
              <div className="flex items-center gap-2 shrink-0">
                <button
                  type="button"
                  onClick={() => handleCopy('Code.gs', codeGsRaw)}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold bg-[#141417] text-zinc-200 border border-[#2A2A2E] hover:border-zinc-500"
                >
                  {copied === 'Code.gs' ? <Check className="w-3.5 h-3.5 text-[#00FF94]" /> : <Copy className="w-3.5 h-3.5" />}
                  {copied === 'Code.gs' ? 'Tersalin' : 'Salin'}
                </button>
                <button
                  type="button"
                  onClick={() => handleDownload('Code.gs', codeGsRaw)}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold bg-[#FF3E00] text-white hover:bg-[#e63800]"
                >
                  <Download className="w-3.5 h-3.5" /> Unduh
                </button>
              </div>
            </div>

            <div className="p-4 bg-black border border-[#2A2A2E] flex items-center justify-between gap-4">
              <div>
                <div className="text-xs font-bold text-white">2. File Frontend: Index.html</div>
                <div className="text-[11px] text-zinc-400 mt-0.5">Antarmuka HTML Service, Chart.js, parser Excel &amp; form CRUD</div>
              </div>
              <div className="flex items-center gap-2 shrink-0">
                <button
                  type="button"
                  onClick={() => handleCopy('Index.html', indexHtmlRaw)}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold bg-[#141417] text-zinc-200 border border-[#2A2A2E] hover:border-zinc-500"
                >
                  {copied === 'Index.html' ? <Check className="w-3.5 h-3.5 text-[#00FF94]" /> : <Copy className="w-3.5 h-3.5" />}
                  {copied === 'Index.html' ? 'Tersalin' : 'Salin'}
                </button>
                <button
                  type="button"
                  onClick={() => handleDownload('Index.html', indexHtmlRaw)}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold bg-[#FF3E00] text-white hover:bg-[#e63800]"
                >
                  <Download className="w-3.5 h-3.5" /> Unduh
                </button>
              </div>
            </div>
          </div>

          <div className="space-y-3 text-xs text-zinc-300 leading-relaxed font-sans">
            <h4 className="text-sm font-bold text-white font-mono">Langkah Penempatan File di Google Spreadsheet &amp; Apps Script</h4>
            <ol className="list-decimal pl-5 space-y-2.5">
              <li>
                <strong className="text-white">Buat Google Spreadsheet Baru:</strong> Buka Google Drive atau Google Sheets, buat spreadsheet baru bernama <span className="font-mono bg-black border border-[#2A2A2E] px-1.5 py-0.5 text-[#00FF94]">Database Monitoring ATM CRM Kantor</span>.
              </li>
              <li>
                <strong className="text-white">Buka Editor Apps Script:</strong> Pada menu atas Spreadsheet, klik <span className="font-semibold text-white">Extensions (Ekstensi) &rarr; Apps Script</span> agar script terikat langsung dengan file Spreadsheet tersebut.
              </li>
              <li>
                <strong className="text-white">Tempatkan File <span className="font-mono text-[#00FF94]">Code.gs</span>:</strong> Klik file bawaan <span className="font-mono">Code.gs</span> di panel kiri, hapus isinya, tempel kode <span className="font-mono">Code.gs</span>, lalu simpan (<span className="font-mono">Ctrl+S</span>).
              </li>
              <li>
                <strong className="text-white">Buat &amp; Tempatkan File <span className="font-mono text-[#00FF94]">Index.html</span>:</strong> Klik ikon <span className="font-semibold text-white">+</span> di samping <em>Files</em> &rarr; pilih <span className="font-semibold text-white">HTML</span> &rarr; ketik nama <span className="font-mono bg-black border border-[#2A2A2E] px-1.5 py-0.5 text-[#00FF94]">Index</span>. Hapus kode bawaannya, tempel kode <span className="font-mono">Index.html</span>, lalu simpan.
              </li>
              <li>
                <strong className="text-white">Generate Database Otomatis:</strong> Muat ulang Spreadsheet, klik menu <span className="font-semibold text-white">Monitoring ATM &amp; CRM &rarr; Setup / Inisialisasi Database</span> dan setujui izin akses. Empat sheet (<span className="font-mono">Users</span>, <span className="font-mono">Master_ATM</span>, <span className="font-mono">Saldo_Perjam</span>, <span className="font-mono">Log_Aktivitas</span>) terbentuk otomatis.
              </li>
              <li>
                <strong className="text-white">Deploy Sebagai Web App:</strong> Klik <span className="font-semibold text-white">Deploy &rarr; New deployment &rarr; Web app</span>, atur <em>Execute as</em>: <span className="font-mono">Me</span> dan <em>Who has access</em>: <span className="font-mono">Anyone</span>, lalu buka URL Web App dan login dengan <span className="font-mono text-[#00FF94]">admin / admin123</span>.
              </li>
            </ol>
          </div>
        </div>
      ) : (
        <div className="bg-black border border-[#2A2A2E] overflow-hidden">
          <div className="px-4 py-3 bg-[#141417] border-b border-[#2A2A2E] text-white flex items-center justify-between gap-4">
            <div className="text-xs font-mono font-semibold text-[#00FF94]">{selectedFile}</div>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => handleCopy(selectedFile, activeContent)}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold bg-black border border-[#2A2A2E] hover:border-zinc-500 text-zinc-200"
              >
                {copied === selectedFile ? <Check className="w-3.5 h-3.5 text-[#00FF94]" /> : <Copy className="w-3.5 h-3.5" />}
                {copied === selectedFile ? 'Tersalin' : 'Salin Semua Kode'}
              </button>
              <button
                type="button"
                onClick={() => handleDownload(selectedFile, activeContent)}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold bg-[#FF3E00] hover:bg-[#e63800] text-white"
              >
                <Download className="w-3.5 h-3.5" /> Unduh {selectedFile}
              </button>
            </div>
          </div>
          <pre className="p-4 text-xs font-mono text-zinc-300 bg-black overflow-auto max-h-[600px] leading-relaxed">
            {activeContent}
          </pre>
        </div>
      )}
    </div>
  );
};
