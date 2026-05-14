/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useRef, useCallback } from 'react';
import * as XLSX from 'xlsx';
import { 
  Upload, 
  Download, 
  FileSpreadsheet, 
  AlertCircle, 
  CheckCircle2, 
  TrendingUp, 
  BarChart3,
  Search,
  Filter,
  ArrowUpDown
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';

// --- Types ---

interface RawProductData {
  [key: string]: any;
}

interface AnalyzedProduct extends RawProductData {
  adPotentialScore: number;
}

interface MetricConfig {
  key: string;
  excelHeader: string;
  displayLabel: string;
  weight: number;
}

// --- Configuration ---

const METRICS: MetricConfig[] = [
  { key: 'impressions', excelHeader: 'Impressions', displayLabel: '曝光量', weight: 0.03 },
  { key: 'opens', excelHeader: 'Opens', displayLabel: '点开次数', weight: 0.05 },
  { key: 'ctr', excelHeader: 'CTR, %', displayLabel: '点击率', weight: 0.12 },
  { key: 'cart', excelHeader: 'Cart', displayLabel: '购物车数量', weight: 0.15 },
  { key: 'openToCart', excelHeader: 'Open to Cart, %', displayLabel: '购物车率', weight: 0.20 },
  { key: 'cr', excelHeader: 'CR, %', displayLabel: '转化率', weight: 0.20 },
  { key: 'purchases', excelHeader: 'Purchases', displayLabel: '购买次数', weight: 0.15 },
  { key: 'sales', excelHeader: 'Sales', displayLabel: '销售量', weight: 0.10 },
];

// --- Utilities ---

const normalize = (val: number, min: number, max: number): number => {
  if (max === min) return 0;
  return (val - min) / (max - min);
};

const calculateScores = (data: RawProductData[]): AnalyzedProduct[] => {
  if (data.length === 0) return [];

  // 1. Calculate Min/Max for each metric
  const stats: Record<string, { min: number; max: number }> = {};
  METRICS.forEach(m => {
    const values = data.map(item => Number(item[m.excelHeader]) || 0);
    stats[m.key] = {
      min: Math.min(...values),
      max: Math.max(...values)
    };
  });

  // 2. Calculate Final Scores
  return data.map(item => {
    let weightedSum = 0;
    METRICS.forEach(m => {
      const val = Number(item[m.excelHeader]) || 0;
      const normalizedVal = normalize(val, stats[m.key].min, stats[m.key].max);
      weightedSum += normalizedVal * m.weight;
    });

    return {
      ...item,
      adPotentialScore: parseFloat((weightedSum * 100).toFixed(2))
    };
  });
};

// --- Components ---

export default function App() {
  const [data, setData] = useState<AnalyzedProduct[]>([]);
  const [isDragging, setIsDragging] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [searchTerm, setSearchTerm] = useState('');
  const [pageSize, setPageSize] = useState(20);
  const [currentPage, setCurrentPage] = useState(1);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const handleFileUpload = (file: File) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const bstr = e.target?.result;
        const workbook = XLSX.read(bstr, { type: 'binary' });
        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];
        const rawJson = XLSX.utils.sheet_to_json(worksheet) as RawProductData[];
        
        if (rawJson.length === 0) {
          setError('文件为空或格式不正确');
          return;
        }

        // 过滤逻辑：点开次数 (Opens) 小于 30 的产品直接删除，不参与分析
        const filteredRawData = rawJson.filter(item => {
          const opens = Number(item['Opens']) || 0;
          return opens >= 30;
        });

        if (filteredRawData.length === 0) {
          setError('过滤后无有效数据（所有产品点击量均小于 30）');
          return;
        }

        const analyzed = calculateScores(filteredRawData);
        // Sort by score descending by default
        analyzed.sort((a, b) => b.adPotentialScore - a.adPotentialScore);
        
        setData(analyzed);
        setCurrentPage(1);
        setError(null);
      } catch (err) {
        setError('文件处理失败，请确保上传了正确的Excel或CSV文件');
        console.error(err);
      }
    };
    reader.readAsBinaryString(file);
  };

  const onDrop = useCallback((e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer.files[0];
    if (file) handleFileUpload(file);
  }, []);

  const onFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) handleFileUpload(file);
  };

  const handleDownload = () => {
    if (data.length === 0) return;
    
    // Create worksheet
    const worksheet = XLSX.utils.json_to_sheet(data);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Analysis_Results");
    
    // Download
    XLSX.writeFile(workbook, "Joom_Ad_Analysis_Results.xlsx");
  };

  const filteredData = data.filter(item => 
    Object.values(item).some(val => 
      String(val).toLowerCase().includes(searchTerm.toLowerCase())
    )
  );

  const totalPages = Math.ceil(filteredData.length / pageSize);
  const paginatedData = filteredData.slice((currentPage - 1) * pageSize, currentPage * pageSize);

  const handleSearch = (val: string) => {
    setSearchTerm(val);
    setCurrentPage(1);
  };

  return (
    <div className="min-h-screen bg-[#F5F5F0] font-sans text-[#141414] selection:bg-[#141414] selection:text-[#E4E3E0]">
      {/* Header */}
      <header className="border-b border-[#141414] p-6 lg:p-10 flex flex-col md:flex-row justify-between items-start md:items-center gap-6">
        <div>
          <h1 className="text-4xl lg:text-5xl font-medium tracking-tight mb-2">
            Joom Ad Analyzer
          </h1>
          <p className="text-sm uppercase tracking-widest opacity-50 font-medium">
            Professional Advertising Potential Scoring System
          </p>
        </div>
        
        {data.length > 0 && (
          <motion.button 
            initial={{ opacity: 0, y: 10 }}
            animate={{ opacity: 1, y: 0 }}
            onClick={handleDownload}
            className="group flex items-center gap-2 bg-[#141414] text-[#E4E3E0] px-6 py-3 rounded-full hover:bg-opacity-90 transition-all active:scale-95"
          >
            <Download size={18} className="transition-transform group-hover:translate-y-0.5" />
            <span className="font-medium">导出分析结果</span>
          </motion.button>
        )}
      </header>

      <main className="p-6 lg:p-10 max-w-[1600px] mx-auto">
        {!data.length ? (
          /* Upload State */
          <div className="flex justify-center items-center h-[60vh]">
            <motion.div 
              initial={{ scale: 0.95, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              onDragOver={(e) => { e.preventDefault(); setIsDragging(true); }}
              onDragLeave={() => setIsDragging(false)}
              onDrop={onDrop}
              onClick={() => fileInputRef.current?.click()}
              className={`
                w-full max-w-2xl aspect-[16/9] border-2 border-dashed rounded-[32px] 
                flex flex-col items-center justify-center cursor-pointer transition-all duration-300
                ${isDragging ? 'border-[#141414] bg-[#141414] bg-opacity-5' : 'border-[#141414] border-opacity-20 hover:border-opacity-100'}
              `}
            >
              <input 
                type="file" 
                hidden 
                ref={fileInputRef} 
                onChange={onFileChange} 
                accept=".xlsx, .xls, .csv" 
              />
              <div className="bg-white p-6 rounded-full mb-6 shadow-sm border border-[#141414] border-opacity-10">
                <Upload className="text-[#141414]" size={36} />
              </div>
              <h3 className="text-2xl font-medium mb-2">上传产品数据表</h3>
              <p className="text-opacity-50 text-[#141414] mb-8 text-center px-6">
                支持 Excel (.xlsx, .xls) 或 CSV 文件<br/>
                拖拽文件至此处或点击上传
              </p>
              
              <div className="flex gap-4 items-center">
                <span className="inline-flex items-center gap-1.5 px-3 py-1 bg-white border border-[#141414] border-opacity-10 rounded-full text-xs font-mono uppercase tracking-wider">
                  <BarChart3 size={12} />
                  8+ 核心指标
                </span>
                <span className="inline-flex items-center gap-1.5 px-3 py-1 bg-white border border-[#141414] border-opacity-10 rounded-full text-xs font-mono uppercase tracking-wider">
                  <TrendingUp size={12} />
                  潜力评分
                </span>
              </div>
            </motion.div>
          </div>
        ) : (
          /* Results State */
          <motion.div 
            initial={{ opacity: 0 }}
            animate={{ opacity: 1 }}
            className="space-y-8"
          >
            {/* Stats Cards */}
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
              <StatCard 
                label="总产品数量" 
                value={data.length} 
                icon={<FileSpreadsheet size={20} />} 
              />
              <StatCard 
                label="平均潜力分" 
                value={(data.reduce((acc, curr) => acc + curr.adPotentialScore, 0) / data.length).toFixed(1)} 
                icon={<TrendingUp size={20} />} 
              />
              <StatCard 
                label="最高分" 
                value={Math.max(...data.map(d => d.adPotentialScore))} 
                isHighlighted
              />
              <div className="bg-white p-6 rounded-[24px] border border-[#141414] border-opacity-10 flex flex-col justify-center">
                <div className="relative">
                  <Search size={18} className="absolute left-0 top-1/2 -translate-y-1/2 opacity-30" />
                  <input 
                    type="text" 
                    placeholder="搜索产品 ID, SKU 或名称..."
                    value={searchTerm}
                    onChange={(e) => handleSearch(e.target.value)}
                    className="w-full bg-transparent pl-7 py-2 focus:outline-none placeholder:opacity-30 border-b border-[#141414] border-opacity-10"
                  />
                </div>
              </div>
            </div>

            {/* Controls */}
            <div className="flex flex-col sm:flex-row justify-between items-center gap-4 bg-white p-4 rounded-[24px] border border-[#141414] border-opacity-10">
              <div className="flex items-center gap-4">
                <span className="text-xs font-mono uppercase opacity-50">每页显示:</span>
                <div className="flex gap-1">
                  {[20, 50, 100].map(size => (
                    <button
                      key={size}
                      onClick={() => { setPageSize(size); setCurrentPage(1); }}
                      className={`px-3 py-1 text-xs font-mono rounded-full border border-[#141414] transition-all ${pageSize === size ? 'bg-[#141414] text-white' : 'bg-transparent opacity-40 hover:opacity-100'}`}
                    >
                      {size}
                    </button>
                  ))}
                </div>
              </div>

              {totalPages > 1 && (
                <div className="flex items-center gap-4">
                  <button
                    disabled={currentPage === 1}
                    onClick={() => setCurrentPage(prev => Math.max(1, prev - 1))}
                    className="p-2 rounded-full border border-[#141414] border-opacity-10 disabled:opacity-10 hover:bg-[#F5F5F0] transition-all"
                  >
                    <ArrowUpDown size={14} className="rotate-90" />
                  </button>
                  <span className="text-xs font-mono uppercase">
                    第 {currentPage} / {totalPages} 页
                  </span>
                  <button
                    disabled={currentPage === totalPages}
                    onClick={() => setCurrentPage(prev => Math.min(totalPages, prev + 1))}
                    className="p-2 rounded-full border border-[#141414] border-opacity-10 disabled:opacity-10 hover:bg-[#F5F5F0] transition-all"
                  >
                    <ArrowUpDown size={14} className="-rotate-90" />
                  </button>
                </div>
              )}
            </div>

            {/* Table */}
            <div className="bg-white rounded-[32px] border border-[#141414] border-opacity-10 shadow-sm overflow-hidden">
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="bg-[#141414] text-[#E4E3E0]">
                      <th className="px-6 py-5 text-xs font-mono uppercase tracking-widest font-medium border-r border-[#E4E3E0] border-opacity-10">产品信息</th>
                      {METRICS.slice(0, 4).map(m => (
                        <th key={m.key} className="px-6 py-5 text-xs font-mono uppercase tracking-widest font-medium border-r border-[#E4E3E0] border-opacity-10">{m.displayLabel}</th>
                      ))}
                      {METRICS.slice(4).map(m => (
                        <th key={m.key} className="px-6 py-5 text-xs font-mono uppercase tracking-widest font-medium border-r border-[#E4E3E0] border-opacity-10">{m.displayLabel}</th>
                      ))}
                      <th className="px-6 py-5 text-xs font-mono uppercase tracking-widest font-medium bg-[#141414] sticky right-0 z-10">广告潜力分</th>
                    </tr>
                  </thead>
                  <tbody>
                    {paginatedData.map((item, idx) => (
                      <tr key={idx} className="group hover:bg-[#F5F5F0] transition-colors border-b border-[#141414] border-opacity-5 last:border-0 cursor-default">
                        <td className="px-6 py-4 min-w-[300px] border-r border-[#141414] border-opacity-5">
                          <div className="font-bold text-sm truncate max-w-[280px]">
                            SKU: {item.SKU || item.sku || 'N/A'}
                          </div>
                          <div className="text-[10px] uppercase tracking-tighter opacity-40 font-mono mt-1">
                            {item.Name || item.name || 'Unknown Item'} • {item['Product ID'] || item.id || 'N/A'}
                          </div>
                        </td>
                        {METRICS.map(m => (
                          <td key={m.key} className="px-6 py-4 text-sm font-mono border-r border-[#141414] border-opacity-5">
                            {item[m.excelHeader] ?? '-'}
                          </td>
                        ))}
                        <td className="px-6 py-4 bg-white group-hover:bg-[#F5F5F0] transition-colors sticky right-0 shadow-[-10px_0_15px_-5px_rgba(0,0,0,0.05)]">
                          <div className="flex items-center gap-3">
                            <div className="flex-1 w-full bg-[#F5F5F0] h-1.5 rounded-full overflow-hidden">
                              <motion.div 
                                initial={{ width: 0 }}
                                animate={{ width: `${item.adPotentialScore}%` }}
                                className={`h-full ${getScoreColor(item.adPotentialScore)}`}
                              />
                            </div>
                            <span className={`text-lg font-bold font-mono min-w-[60px] text-right ${getScoreTextColor(item.adPotentialScore)}`}>
                              {item.adPotentialScore}
                            </span>
                          </div>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>

            {filteredData.length === 0 && (
              <div className="flex flex-col items-center justify-center py-20 opacity-30">
                <Search size={48} className="mb-4" />
                <p className="text-xl font-medium">无匹配搜索结果</p>
              </div>
            )}
          </motion.div>
        )}

        {/* Error Handling */}
        <AnimatePresence>
          {error && (
            <motion.div 
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: 20 }}
              className="fixed bottom-10 left-1/2 -translate-x-1/2 bg-white border-2 border-red-500 text-red-600 px-6 py-4 rounded-2xl shadow-xl flex items-center gap-3 z-50"
            >
              <AlertCircle size={20} />
              <p className="font-medium">{error}</p>
              <button 
                onClick={() => setError(null)}
                className="ml-4 hover:opacity-70"
              >✕</button>
            </motion.div>
          )}
        </AnimatePresence>

        {data.length > 0 && (
          <div className="mt-10 flex justify-center">
             <button 
                onClick={() => { setData([]); setError(null); }}
                className="text-sm font-medium uppercase tracking-widest opacity-40 hover:opacity-100 transition-opacity flex items-center gap-2"
              >
                <ArrowUpDown size={14} /> 重新分析新文件
              </button>
          </div>
        )}
      </main>
    </div>
  );
}

function StatCard({ label, value, icon, isHighlighted }: { label: string, value: string | number, icon?: React.ReactNode, isHighlighted?: boolean }) {
  return (
    <div className={`
      p-6 rounded-[24px] border border-[#141414] border-opacity-10 
      ${isHighlighted ? 'bg-[#141414] text-[#E4E3E0]' : 'bg-white text-[#141414]'}
    `}>
      <div className="flex justify-between items-start mb-4">
        <span className={`text-[10px] uppercase tracking-widest font-medium ${isHighlighted ? 'opacity-60' : 'opacity-40'}`}>
          {label}
        </span>
        {icon}
      </div>
      <div className="text-4xl font-bold font-mono tracking-tighter">
        {value}
      </div>
    </div>
  );
}

function getScoreColor(score: number): string {
  if (score >= 80) return 'bg-emerald-500';
  if (score >= 60) return 'bg-blue-500';
  if (score >= 40) return 'bg-amber-500';
  return 'bg-rose-500';
}

function getScoreTextColor(score: number): string {
  if (score >= 80) return 'text-emerald-600';
  if (score >= 60) return 'text-blue-600';
  if (score >= 40) return 'text-amber-600';
  return 'text-rose-600';
}
