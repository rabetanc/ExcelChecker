/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useCallback } from 'react';
import * as XLSX from 'xlsx';
import { motion, AnimatePresence } from 'motion/react';
import { 
  Upload, 
  FileSpreadsheet, 
  CheckCircle2, 
  AlertCircle, 
  Loader2, 
  Search,
  ExternalLink,
  ChevronRight,
  ShieldCheck
} from 'lucide-react';
import { clsx, type ClassValue } from 'clsx';
import { twMerge } from 'tailwind-merge';
import { SpreadsheetData, CellData } from './types';
import { verifyCellContent } from './services/geminiService';

function cn(...inputs: ClassValue[]) {
  return twMerge(clsx(inputs));
}

export default function App() {
  const [data, setData] = useState<SpreadsheetData | null>(null);
  const [isVerifying, setIsVerifying] = useState(false);
  const [progress, setProgress] = useState({ current: 0, total: 0 });

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      const bstr = evt.target?.result;
      const wb = XLSX.read(bstr, { type: 'binary', cellFormula: true, cellStyles: true, cellNF: true });
      const wsname = wb.SheetNames[0];
      const ws = wb.Sheets[wsname];
      
      const jsonData = XLSX.utils.sheet_to_json(ws, { header: 1 }) as any[][];
      if (jsonData.length === 0) return;

      const headers = jsonData[0].map(h => String(h || ''));
      const rows: CellData[][] = [];

      for (let r = 1; r < jsonData.length; r++) {
        const rowData: CellData[] = [];
        for (let c = 0; c < jsonData[r].length; c++) {
          const cellAddress = XLSX.utils.encode_cell({ r, c });
          const cell = ws[cellAddress];
          const value = String(jsonData[r][c] || '');
          
          const links: string[] = [];
          if (cell?.l?.Target) {
            links.push(cell.l.Target);
          }

          const isLinkCell = value.toLowerCase() === 'link' || value.toLowerCase() === 'ref';

          rowData.push({
            value,
            links,
            isLinkCell,
            verification: {
              status: 'idle',
              accuracy: 0,
              discrepancies: [],
              summary: ''
            }
          });
        }
        rows.push(rowData);
      }

      // Post-process to associate "Link/Ref" cells with their parent info cell
      const processedRows = rows.map(row => {
        return row.map((cell, cIndex) => {
          if (cell.isLinkCell) return cell;

          // Look ahead for Link/Ref cells
          const extraLinks: string[] = [];
          let nextIdx = cIndex + 1;
          while (nextIdx < row.length && row[nextIdx].isLinkCell) {
            if (row[nextIdx].links.length > 0) {
              extraLinks.push(...row[nextIdx].links);
            }
            nextIdx++;
          }

          return {
            ...cell,
            links: [...cell.links, ...extraLinks]
          };
        });
      });

      setData({ headers, rows: processedRows });
    };
    reader.readAsBinaryString(file);
  };

  const runVerification = async () => {
    if (!data) return;
    setIsVerifying(true);
    
    const totalCells = data.rows.flat().filter(c => !c.isLinkCell && c.value.trim() !== '').length;
    setProgress({ current: 0, total: totalCells });

    const newData = { ...data };
    let currentCount = 0;

    for (let r = 0; r < newData.rows.length; r++) {
      for (let c = 0; c < newData.rows[r].length; c++) {
        const cell = newData.rows[r][c];
        if (cell.isLinkCell || cell.value.trim() === '') continue;

        newData.rows[r][c].verification!.status = 'loading';
        setData({ ...newData });

        const columnTitle = newData.headers[c];
        const result = await verifyCellContent(cell.value, cell.links, columnTitle);
        
        newData.rows[r][c].verification = {
          ...result,
          status: 'success'
        };
        
        currentCount++;
        setProgress({ current: currentCount, total: totalCells });
        setData({ ...newData });
      }
      // Download row analysis after all cells in the row are processed
      downloadRowAnalysis(r, newData.rows[r], newData.headers);
    }

    setIsVerifying(false);
  };

  const downloadRowAnalysis = (rowIndex: number, row: CellData[], headers: string[]) => {
    const content = row.map((cell, i) => {
      if (cell.isLinkCell || cell.value.trim() === '') return null;
      const v = cell.verification;
      if (!v || v.status !== 'success') return `Column: ${headers[i]}\nValue: ${cell.value}\nStatus: Not Verified\n`;
      
      return [
        `Column: ${headers[i]}`,
        `Value: ${cell.value}`,
        `Accuracy: ${v.accuracy}%`,
        `Summary: ${v.summary}`,
        `Discrepancies: ${v.discrepancies.length > 0 ? v.discrepancies.join('; ') : 'None'}`,
        `Sources: ${cell.links.join(', ')}`
      ].join('\n');
    }).filter(Boolean).join('\n\n' + '='.repeat(30) + '\n\n');

    if (!content) return;

    const blob = new Blob([`ANALYSIS FOR ROW ${rowIndex + 1}\n\n${content}`], { type: 'text/plain' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `row-${rowIndex + 1}-analysis.txt`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  return (
    <div className="min-h-screen flex flex-col">
      {/* Header */}
      <header className="h-16 border-b border-black/5 bg-white/50 backdrop-blur-xl flex items-center justify-between px-8 sticky top-0 z-50">
        <div className="flex items-center gap-3">
          <div className="w-10 h-10 bg-black rounded-xl flex items-center justify-center">
            <ShieldCheck className="text-white w-6 h-6" />
          </div>
          <div>
            <h1 className="font-bold text-lg tracking-tight">VeriSheet</h1>
            <p className="text-[10px] uppercase tracking-widest text-black/40 font-semibold">AI Spreadsheet Auditor</p>
          </div>
        </div>

        <div className="flex items-center gap-4">
          {!data ? (
            <label className="flex items-center gap-2 bg-black text-white px-4 py-2 rounded-full text-sm font-medium cursor-pointer hover:bg-black/80 transition-all active:scale-95">
              <Upload size={16} />
              Upload Spreadsheet
              <input type="file" className="hidden" accept=".xlsx, .xls, .csv" onChange={handleFileUpload} />
            </label>
          ) : (
            <div className="flex items-center gap-3">
              <button 
                onClick={() => setData(null)}
                className="text-sm font-medium text-black/60 hover:text-black"
              >
                Clear
              </button>
              <button 
                onClick={runVerification}
                disabled={isVerifying}
                className={cn(
                  "flex items-center gap-2 px-6 py-2 rounded-full text-sm font-medium transition-all active:scale-95",
                  isVerifying ? "bg-black/5 text-black/40 cursor-not-allowed" : "bg-black text-white hover:bg-black/80"
                )}
              >
                {isVerifying ? (
                  <>
                    <Loader2 size={16} className="animate-spin" />
                    Verifying {progress.current}/{progress.total}
                  </>
                ) : (
                  <>
                    <Search size={16} />
                    Verify All Claims
                  </>
                )}
              </button>
            </div>
          )}
        </div>
      </header>

      <main className="flex-1 p-8 overflow-hidden flex flex-col">
        {!data ? (
          <div className="flex-1 flex flex-col items-center justify-center text-center">
            <motion.div 
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              className="max-w-md"
            >
              <div className="w-20 h-20 bg-black/5 rounded-3xl flex items-center justify-center mx-auto mb-6">
                <FileSpreadsheet className="w-10 h-10 text-black/20" />
              </div>
              <h2 className="text-3xl font-bold tracking-tight mb-4">Audit your data with AI</h2>
              <p className="text-black/50 mb-8">
                Upload an Excel or CSV file. VeriSheet will automatically find claims and their source links, then use Gemini to verify accuracy.
              </p>
              <div className="grid grid-cols-2 gap-4 text-left">
                <div className="p-4 rounded-2xl bg-white border border-black/5">
                  <div className="text-xs font-bold uppercase tracking-wider text-black/40 mb-2">Embedded Links</div>
                  <p className="text-sm text-black/70">Checks hyperlinks directly on the text in any cell.</p>
                </div>
                <div className="p-4 rounded-2xl bg-white border border-black/5">
                  <div className="text-xs font-bold uppercase tracking-wider text-black/40 mb-2">Reference Cells</div>
                  <p className="text-sm text-black/70">Detects "Link" or "Ref" cells to the right of your data.</p>
                </div>
              </div>
            </motion.div>
          </div>
        ) : (
          <div className="flex-1 overflow-auto bg-white rounded-3xl border border-black/5 shadow-2xl shadow-black/5">
            <table className="w-full border-collapse table-fixed">
              <thead>
                <tr>
                  {data.headers.map((header, i) => (
                    <th key={i} className="data-grid-header w-[300px] text-left">
                      {header}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {data.rows.map((row, rIndex) => (
                  <tr key={rIndex} className="group hover:bg-black/[0.01]">
                    {row.map((cell, cIndex) => (
                      <td key={cIndex} className={cn(
                        "data-grid-cell align-top",
                        cell.isLinkCell && "bg-black/[0.02] text-black/30 italic"
                      )}>
                        <div className="flex flex-col gap-2 h-full">
                          <div className="text-sm leading-relaxed">
                            {cell.value}
                            {cell.links.length > 0 && !cell.isLinkCell && (
                              <div className="mt-2 flex flex-wrap gap-1">
                                {cell.links.map((link, lIdx) => (
                                  <a 
                                    key={lIdx} 
                                    href={link} 
                                    target="_blank" 
                                    rel="noopener noreferrer"
                                    className="inline-flex items-center gap-1 px-2 py-0.5 bg-blue-50 text-blue-600 rounded text-[10px] font-medium hover:bg-blue-100 transition-colors"
                                  >
                                    <ExternalLink size={10} />
                                    Source {lIdx + 1}
                                  </a>
                                ))}
                              </div>
                            )}
                          </div>

                          {/* Verification Result */}
                          <AnimatePresence mode="wait">
                            {cell.verification?.status === 'loading' && (
                              <motion.div 
                                initial={{ opacity: 0 }} 
                                animate={{ opacity: 1 }} 
                                exit={{ opacity: 0 }}
                                className="mt-auto pt-2 border-t border-black/5 flex items-center gap-2 text-[10px] font-bold text-black/40 uppercase tracking-widest"
                              >
                                <Loader2 size={12} className="animate-spin" />
                                Verifying...
                              </motion.div>
                            )}

                            {cell.verification?.status === 'success' && (
                              <motion.div 
                                initial={{ opacity: 0, y: 5 }} 
                                animate={{ opacity: 1, y: 0 }}
                                className="mt-auto pt-3 border-t border-black/5"
                              >
                                <div className="flex items-center justify-between mb-2">
                                  <div className={cn(
                                    "flex items-center gap-1.5 px-2 py-1 rounded-full text-[10px] font-bold uppercase tracking-wider",
                                    cell.verification.accuracy >= 80 ? "bg-emerald-50 text-emerald-600" : 
                                    cell.verification.accuracy >= 50 ? "bg-amber-50 text-amber-600" : 
                                    "bg-rose-50 text-rose-600"
                                  )}>
                                    {cell.verification.accuracy >= 80 ? <CheckCircle2 size={12} /> : <AlertCircle size={12} />}
                                    {cell.verification.accuracy}% Accurate
                                  </div>
                                </div>
                                
                                <p className="text-[11px] text-black/60 leading-normal mb-2 italic">
                                  "{cell.verification.summary}"
                                </p>

                                {cell.verification.discrepancies.length > 0 && (
                                  <div className="space-y-1">
                                    {cell.verification.discrepancies.map((d, i) => (
                                      <div key={i} className="flex gap-1.5 text-[10px] text-rose-600 font-medium">
                                        <ChevronRight size={10} className="shrink-0 mt-0.5" />
                                        <span>{d}</span>
                                      </div>
                                    ))}
                                  </div>
                                )}
                              </motion.div>
                            )}
                          </AnimatePresence>
                        </div>
                      </td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </main>

      {/* Footer / Status Bar */}
      {data && (
        <footer className="h-10 border-t border-black/5 bg-white px-8 flex items-center justify-between text-[10px] font-bold uppercase tracking-widest text-black/40">
          <div className="flex gap-6">
            <span>Rows: {data.rows.length}</span>
            <span>Columns: {data.headers.length}</span>
          </div>
          {isVerifying && (
            <div className="flex items-center gap-3">
              <div className="w-32 h-1 bg-black/5 rounded-full overflow-hidden">
                <motion.div 
                  className="h-full bg-black"
                  initial={{ width: 0 }}
                  animate={{ width: `${(progress.current / progress.total) * 100}%` }}
                />
              </div>
              <span>{Math.round((progress.current / progress.total) * 100)}% Complete</span>
            </div>
          )}
        </footer>
      )}
    </div>
  );
}
