import React, { useState, useMemo, useCallback } from 'react';
import * as XLSX from 'xlsx';
import { Upload, FileSpreadsheet, RotateCcw, Download, Search, Filter, AlertCircle, FileText } from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { cn } from './lib/utils';
import { ReportData, ReportItem } from './types';

export default function App() {
  const [data, setData] = useState<ReportData | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [isProcessing, setIsProcessing] = useState(false);
  const [error, setError] = useState<string | null>(null);
  
  // Filters
  const [searchQuery, setSearchQuery] = useState('');
  const [customerFilter, setCustomerFilter] = useState('');
  const [engineerFilter, setEngineerFilter] = useState('');
  const [jobFilter, setJobFilter] = useState('');

  const handleFileUpload = async (file: File) => {
    setError(null);
    setIsProcessing(true);

    if (file.type === 'application/pdf') {
      try {
        const formData = new FormData();
        formData.append('file', file);

        const response = await fetch('/api/extract-pdf', {
          method: 'POST',
          body: formData,
        });

        const contentType = response.headers.get("content-type");
        if (!response.ok) {
          let errorMessage = 'Failed to process PDF';
          if (contentType && contentType.includes("application/json")) {
            const errData = await response.json();
            errorMessage = errData.error || errorMessage;
          } else {
            const textError = await response.text();
            console.error("Server returned non-JSON error:", textError);
            errorMessage = "Server error: The backend service might be unavailable or you are hosting on a static platform like GitHub Pages which doesn't support AI features.";
          }
          throw new Error(errorMessage);
        }

        if (!contentType || !contentType.includes("application/json")) {
          throw new Error("Server returned an invalid response format. This usually means the backend is not configured correctly on this host.");
        }

        const extractedData = await response.json();
        setData(extractedData);
      } catch (err) {
        console.error(err);
        setError(err instanceof Error ? err.message : 'Failed to process PDF file.');
      } finally {
        setIsProcessing(false);
      }
      return;
    }

    // Excel Parser (Client Side)
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = e.target?.result;
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        
        // Convert sheet to JSON for easier parsing of the header info
        const rows: any[][] = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
        
        const report: ReportData = {
          jobNumber: '',
          customer: '',
          engineer: '',
          jobDate: '',
          deliveryDate: '',
          items: []
        };

        // Simple heuristic based parsing based on keywords
        rows.forEach((row) => {
          const rowStr = row.join(' ');
          
          if (rowStr.includes('Job Number') && !report.jobNumber) {
            const match = rowStr.match(/Job Number\s*:\s*(\w+)/i) || row.find(c => typeof c === 'string' && /^\d+$/.test(c));
            if (match) report.jobNumber = Array.isArray(match) ? match[1] : match.toString();
          }
          
          if (rowStr.includes('Customer') && !report.customer) {
            const idx = row.findIndex(c => typeof c === 'string' && c.toLowerCase().includes('customer'));
            if (idx !== -1 && row[idx + 1]) report.customer = row[idx + 1].toString();
            else if (idx !== -1 && row[idx + 2]) report.customer = row[idx + 2].toString();
          }

          if (rowStr.includes('Engineer') && !report.engineer) {
            const idx = row.findIndex(c => typeof c === 'string' && c.toLowerCase().includes('engineer'));
            if (idx !== -1 && row[idx + 1]) report.engineer = row[idx + 1].toString();
          }

          if (rowStr.includes('Job Date') && !report.jobDate) {
            const idx = row.findIndex(c => typeof c === 'string' && c.toLowerCase().includes('job date'));
            if (idx !== -1 && row[idx + 1]) report.jobDate = row[idx + 1].toString();
          }

          if (rowStr.includes('Delivery Date') && !report.deliveryDate) {
            const idx = row.findIndex(c => typeof c === 'string' && c.toLowerCase().includes('delivery date'));
            if (idx !== -1 && row[idx + 1]) report.deliveryDate = row[idx + 1].toString();
          }
        });

        // Parse Table Items
        // The table typically starts after a header row containing "Product Description"
        let tableStartIndex = -1;
        for (let i = 0; i < rows.length; i++) {
          const row = rows[i];
          if (row.some(c => typeof c === 'string' && c.toLowerCase().includes('product description'))) {
            tableStartIndex = i + 1;
            break;
          }
        }

        if (tableStartIndex !== -1) {
          for (let i = tableStartIndex; i < rows.length; i++) {
            const row = rows[i];
            // Skip empty rows or rows that don't look like data (e.g. footer)
            if (!row || row.length < 3 || isNaN(Number(row[0])) || row[0] === null) continue;

            const plannedQty = Number(row[2]) || 0;
            const issuedQty = Number(row[3]) || 0;
            const openQty = Number(row[4]) || 0;
            const availableQty = Number(row[5]) || 0;
            const reservedQty = Number(row[6]) || 0;
            
            // Formula: Shortage item = Planned Qty - Reserved Qty
            const shortageItem = plannedQty - reservedQty;

            report.items.push({
              id: row[0]?.toString() || i.toString(),
              productDescription: row[1]?.toString() || '',
              plannedQty,
              issuedQty,
              openQty,
              availableQty,
              reservedQty,
              shortageItem
            });
          }
        }

        if (report.items.length === 0) {
          throw new Error('No items found in the report. Please check the file structure.');
        }

        setData(report);
      } catch (err) {
        console.error(err);
        setError('Failed to parse the file. Ensure it matches the expected report format.');
      } finally {
        setIsProcessing(false);
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const filteredItems = useMemo(() => {
    if (!data) return [];
    return data.items.filter(item => {
      const matchesSearch = item.productDescription.toLowerCase().includes(searchQuery.toLowerCase());
      const matchesCustomer = !customerFilter || data.customer.toLowerCase().includes(customerFilter.toLowerCase());
      const matchesEngineer = !engineerFilter || data.engineer.toLowerCase().includes(engineerFilter.toLowerCase());
      const matchesJob = !jobFilter || data.jobNumber.toLowerCase().includes(jobFilter.toLowerCase());
      
      return matchesSearch && matchesCustomer && matchesEngineer && matchesJob;
    });
  }, [data, searchQuery, customerFilter, engineerFilter, jobFilter]);

  const handleDownload = () => {
    if (!data) return;
    
    const exportData = filteredItems.map(item => ({
      '#': item.id,
      'Product Description': item.productDescription,
      'Shortage item': item.shortageItem,
      'Planned Qty': item.plannedQty,
      'Issued Qty': item.issuedQty,
      'Open Qty': item.openQty,
      'Available Qty': item.availableQty,
      'Reserved Qty': item.reservedQty
    }));

    const ws = XLSX.utils.json_to_sheet(exportData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Filtered Report');
    XLSX.writeFile(wb, `Report_${data.jobNumber || 'Export'}.xlsx`);
  };

  const resetAll = () => {
    setData(null);
    setSearchQuery('');
    setCustomerFilter('');
    setEngineerFilter('');
    setJobFilter('');
    setError(null);
  };

  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(true);
  };

  const handleDragLeave = () => {
    setIsDragging(false);
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer.files[0];
    if (file) handleFileUpload(file);
  };

  return (
    <div className="min-h-screen bg-slate-50 font-sans text-slate-900 selection:bg-indigo-100 selection:text-indigo-700">
      <header className="sticky top-0 z-10 border-b border-slate-200 bg-white/80 backdrop-blur-md">
        <div className="mx-auto flex max-w-7xl items-center justify-between px-4 py-4 sm:px-6 lg:px-8">
          <div className="flex items-center gap-3">
            <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-indigo-600 text-white shadow-lg shadow-indigo-200">
              <FileSpreadsheet className="h-6 w-6" />
            </div>
            <div>
              <h1 className="text-xl font-bold tracking-tight text-slate-900">Job Report Portal</h1>
              <p className="text-xs font-medium text-slate-500 uppercase tracking-wider">Inventory & Shortage Analysis</p>
            </div>
          </div>
          
          <div className="flex items-center gap-2">
            {data && (
              <>
                <button
                  onClick={handleDownload}
                  className="flex items-center gap-2 rounded-lg bg-indigo-600 px-4 py-2 text-sm font-semibold text-white shadow-sm transition-all hover:bg-indigo-700 hover:shadow-md active:scale-95"
                >
                  <Download className="h-4 w-4" />
                  Download Excel
                </button>
                <button
                  onClick={resetAll}
                  className="flex items-center gap-2 rounded-lg border border-slate-200 bg-white px-4 py-2 text-sm font-semibold text-slate-600 transition-all hover:bg-slate-50 active:scale-95"
                >
                  <RotateCcw className="h-4 w-4" />
                  Reset
                </button>
              </>
            )}
          </div>
        </div>
      </header>

      <main className="mx-auto max-w-7xl px-4 py-8 sm:px-6 lg:px-8">
        {!data ? (
          <div className="flex flex-col items-center justify-center py-20">
            <motion.div
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              className="w-full max-w-2xl"
            >
              <div
                onDragOver={handleDragOver}
                onDragLeave={handleDragLeave}
                onDrop={handleDrop}
                className={cn(
                  "relative flex flex-col items-center justify-center rounded-3xl border-2 border-dashed p-12 transition-all",
                  isDragging 
                    ? "border-indigo-400 bg-indigo-50/50" 
                    : "border-slate-300 bg-white hover:border-slate-400"
                )}
              >
                <input
                  type="file"
                  accept=".xlsx, .xls, .csv, .pdf"
                  onChange={(e) => e.target.files?.[0] && handleFileUpload(e.target.files[0])}
                  className="absolute inset-0 cursor-pointer opacity-0"
                  disabled={isProcessing}
                />
                <div className="mb-6 rounded-full bg-slate-100 p-6 text-slate-400">
                  {isProcessing ? (
                    <motion.div
                      animate={{ rotate: 360 }}
                      transition={{ duration: 1, repeat: Infinity, ease: "linear" }}
                    >
                      <RotateCcw className="h-12 w-12 text-indigo-600" />
                    </motion.div>
                  ) : (
                    <Upload className="h-12 w-12" />
                  )}
                </div>
                <h2 className="mb-2 text-2xl font-bold text-slate-900">
                  {isProcessing ? "Processing Report..." : "Upload Report"}
                </h2>
                <p className="mb-8 text-center text-slate-500">
                  {isProcessing 
                    ? "AI is extracting data from your file. This may take a few seconds." 
                    : "Drag and drop your Excel or PDF file here, or click to browse."}
                  <br />
                  Supports .xlsx, .xls, .csv, and .pdf formats.
                </p>
                <div className="flex flex-wrap justify-center gap-4">
                  <div className="flex items-center gap-2 rounded-full bg-slate-100 px-4 py-2 text-sm font-medium text-slate-600">
                    <AlertCircle className="h-4 w-4" />
                    Standard Structure Required
                  </div>
                </div>
              </div>

              {error && (
                <motion.div
                  initial={{ opacity: 0, height: 0 }}
                  animate={{ opacity: 1, height: 'auto' }}
                  className="mt-6 flex items-start gap-3 rounded-2xl bg-red-50 p-4 text-red-700"
                >
                  <AlertCircle className="h-5 w-5 shrink-0" />
                  <p className="text-sm font-medium">{error}</p>
                </motion.div>
              )}
            </motion.div>
          </div>
        ) : (
          <div className="space-y-8">
            {/* Header Info Cards */}
            <div className="grid grid-cols-1 gap-6 sm:grid-cols-2 lg:grid-cols-4">
              <InfoCard label="Customer" value={data.customer} icon={<FileText className="h-4 w-4" />} />
              <InfoCard label="Engineer" value={data.engineer} icon={<FileText className="h-4 w-4" />} />
              <InfoCard label="Job Number" value={data.jobNumber} icon={<FileText className="h-4 w-4" />} />
              <InfoCard label="Dates" value={`${data.jobDate} → ${data.deliveryDate}`} icon={<FileText className="h-4 w-4" />} />
            </div>

            {/* Filters Bar */}
            <div className="rounded-2xl border border-slate-200 bg-white p-6 shadow-sm">
              <div className="mb-4 flex items-center gap-2">
                <Filter className="h-4 w-4 text-slate-400" />
                <h3 className="text-sm font-semibold text-slate-900 uppercase tracking-wider">Filters</h3>
              </div>
              <div className="grid grid-cols-1 gap-4 sm:grid-cols-2 lg:grid-cols-4">
                <div className="relative">
                  <Search className="absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-slate-400" />
                  <input
                    type="text"
                    placeholder="Search Product..."
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    className="w-full rounded-xl border border-slate-200 bg-slate-50 py-2.5 pl-10 pr-4 text-sm outline-none transition-all focus:border-indigo-500 focus:bg-white focus:ring-4 focus:ring-indigo-100"
                  />
                </div>
                <input
                  type="text"
                  placeholder="Filter Customer..."
                  value={customerFilter}
                  onChange={(e) => setCustomerFilter(e.target.value)}
                  className="w-full rounded-xl border border-slate-200 bg-slate-50 px-4 py-2.5 text-sm outline-none transition-all focus:border-indigo-500 focus:bg-white focus:ring-4 focus:ring-indigo-100"
                />
                <input
                  type="text"
                  placeholder="Filter Engineer..."
                  value={engineerFilter}
                  onChange={(e) => setEngineerFilter(e.target.value)}
                  className="w-full rounded-xl border border-slate-200 bg-slate-50 px-4 py-2.5 text-sm outline-none transition-all focus:border-indigo-500 focus:bg-white focus:ring-4 focus:ring-indigo-100"
                />
                <input
                  type="text"
                  placeholder="Filter Job #..."
                  value={jobFilter}
                  onChange={(e) => setJobFilter(e.target.value)}
                  className="w-full rounded-xl border border-slate-200 bg-slate-50 px-4 py-2.5 text-sm outline-none transition-all focus:border-indigo-500 focus:bg-white focus:ring-4 focus:ring-indigo-100"
                />
              </div>
            </div>

            {/* Data Table */}
            <div className="overflow-hidden rounded-2xl border border-slate-200 bg-white shadow-sm">
              <div className="overflow-x-auto">
                <table className="w-full text-left text-sm">
                  <thead className="bg-slate-50 text-xs font-bold text-slate-500 uppercase tracking-wider">
                    <tr>
                      <th className="px-6 py-4">#</th>
                      <th className="px-6 py-4 min-w-[240px]">Product Description</th>
                      <th className="px-6 py-4 text-right text-indigo-600">Shortage</th>
                      <th className="px-6 py-4 text-right">Planned</th>
                      <th className="px-6 py-4 text-right">Issued</th>
                      <th className="px-6 py-4 text-right">Open</th>
                      <th className="px-6 py-4 text-right">Available</th>
                      <th className="px-6 py-4 text-right">Reserved</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    <AnimatePresence mode="popLayout">
                      {filteredItems.map((item, idx) => (
                        <motion.tr
                          key={item.id + idx}
                          layout
                          initial={{ opacity: 0 }}
                          animate={{ opacity: 1 }}
                          exit={{ opacity: 0 }}
                          className="hover:bg-slate-50/50"
                        >
                          <td className="px-6 py-4 font-medium text-slate-400">{item.id}</td>
                          <td className="px-6 py-4 font-semibold text-slate-700">{item.productDescription}</td>
                          <td className={cn(
                            "px-6 py-4 text-right font-bold underline decoration-indigo-200 underline-offset-4",
                            item.shortageItem > 0 ? "text-amber-600" : item.shortageItem < 0 ? "text-emerald-600" : "text-slate-400"
                          )}>
                            {item.shortageItem.toFixed(2)}
                          </td>
                          <td className="px-6 py-4 text-right text-slate-600">{item.plannedQty.toFixed(2)}</td>
                          <td className="px-6 py-4 text-right text-slate-600">{item.issuedQty.toFixed(2)}</td>
                          <td className="px-6 py-4 text-right text-slate-600">{item.openQty.toFixed(2)}</td>
                          <td className="px-6 py-4 text-right text-slate-600">{item.availableQty.toFixed(2)}</td>
                          <td className="px-6 py-4 text-right text-slate-600">{item.reservedQty.toFixed(2)}</td>
                        </motion.tr>
                      ))}
                    </AnimatePresence>
                  </tbody>
                </table>
              </div>
              {filteredItems.length === 0 && (
                <div className="flex flex-col items-center justify-center py-20 text-slate-400">
                  <Search className="mb-4 h-8 w-8" />
                  <p>No items match your filters.</p>
                </div>
              )}
            </div>
          </div>
        )}
      </main>
    </div>
  );
}

function InfoCard({ label, value, icon }: { label: string; value: string; icon: React.ReactNode }) {
  return (
    <div className="flex flex-col gap-1.5 rounded-2xl border border-slate-200 bg-white p-5 shadow-sm">
      <div className="flex items-center gap-2 text-slate-400">
        {icon}
        <span className="text-xs font-bold uppercase tracking-wider">{label}</span>
      </div>
      <div className="truncate text-lg font-bold text-slate-900" title={value}>
        {value || '—'}
      </div>
    </div>
  );
}
