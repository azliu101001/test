/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import { useState, useMemo, useRef, ChangeEvent } from 'react';
import { 
  Users, 
  UserPlus, 
  Shuffle, 
  Trash2, 
  Copy, 
  Check, 
  Settings2,
  ListOrdered,
  RefreshCw,
  Upload,
  Download,
  FileSpreadsheet
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { utils, writeFile, read } from 'xlsx';

type GroupMode = 'count' | 'size';

interface Employee {
  unitCode: string;
  unitName: string;
  empId: string;
  empName: string;
}

interface GroupResult {
  id: number;
  members: Employee[];
}

export default function App() {
  const [inputNames, setInputNames] = useState<string>('');
  const [groupMode, setGroupMode] = useState<GroupMode>('count');
  const [targetValue, setTargetValue] = useState<number>(2);
  const [results, setResults] = useState<GroupResult[]>([]);
  const [copied, setCopied] = useState(false);
  const [isGenerating, setIsGenerating] = useState(false);
  const [exportMode, setExportMode] = useState<'compact' | 'full'>('compact');
  const fileInputRef = useRef<HTMLInputElement>(null);

  const namesList = useMemo(() => {
    return inputNames
      .split('\n')
      .filter(line => {
        const l = line.trim();
        // 過濾掉標題列
        if (l.includes('單位代號') || l.includes('單位名稱') || l.includes('員工號') || l.includes('員工姓名')) {
          return false;
        }
        return l !== '';
      })
      .map(line => {
        // 支援 Tab 或空格分隔
        const parts = line.trim().split(/[\t]+|[\s]{2,}|[,，]+/); // 優化分隔邏輯，處理 Tab 或多個空格
        if (parts.length >= 4) {
          return {
            unitCode: parts[0],
            unitName: parts[1],
            empId: parts[2],
            empName: parts[3],
          };
        } else if (parts.length > 0) {
          return {
            unitCode: parts[0] || '',
            unitName: parts[1] || '',
            empId: parts[2] || '',
            empName: parts[3] || '',
          };
        }
        return null;
      })
      .filter((emp): emp is Employee => emp !== null);
  }, [inputNames]);

  const handleInputChange = (value: string) => {
    setInputNames(value);
  };

  const handleFileUpload = async (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      const bstr = evt.target?.result;
      if (file.name.endsWith('.xlsx') || file.name.endsWith('.xls') || file.name.endsWith('.csv')) {
        const wb = read(bstr, { type: 'binary' });
        const wsname = wb.SheetNames[0];
        const ws = wb.Sheets[wsname];
        // 讀取所有資料
        const data = utils.sheet_to_json(ws, { header: 1 }) as any[][];
        // 將每一列轉為空格分隔的字串以便顯示在 textarea
        const formattedLines = data
          .filter(row => row.length > 0)
          .map(row => row.join('\t'))
          .join('\n');
        handleInputChange(formattedLines);
      } else {
        handleInputChange(bstr as string);
      }
    };

    if (file.name.endsWith('.xlsx') || file.name.endsWith('.xls') || file.name.endsWith('.csv')) {
      reader.readAsBinaryString(file);
    } else {
      reader.readAsText(file);
    }
    
    if (fileInputRef.current) fileInputRef.current.value = '';
  };

  const handleExportExcel = () => {
    if (results.length === 0) return;

    const workbook = utils.book_new();
    const exportData: any[] = [];
    const maxMembers = Math.max(...results.map(g => g.members.length));

    if (exportMode === 'compact') {
      // 橫列分組模式：每一組佔兩欄 [員工號, 員工姓名]
      const headers: string[] = [];
      results.forEach(g => {
        headers.push(`第 ${g.id} 組 (員工號)`);
        headers.push(`第 ${g.id} 組 (員工姓名)`);
      });
      exportData.push(headers);

      for (let i = 0; i < maxMembers; i++) {
        const row: string[] = [];
        results.forEach(g => {
          const emp = g.members[i];
          row.push(emp ? emp.empId : '');
          row.push(emp ? emp.empName : '');
        });
        exportData.push(row);
      }
    } else {
      // 完整列表模式：[組別, 單位代號, 單位名稱, 員工號, 員工姓名]
      exportData.push(['組別', '單位代號', '單位名稱', '員工號', '員工姓名']);
      results.sort((a, b) => a.id - b.id).forEach(g => {
        g.members.forEach(emp => {
          exportData.push([`第 ${g.id} 組`, emp.unitCode, emp.unitName, emp.empId, emp.empName]);
        });
      });
    }

    const ws = utils.aoa_to_sheet(exportData);
    utils.book_append_sheet(workbook, ws, "分組結果");
    writeFile(workbook, `分組結果_${exportMode === 'compact' ? '精簡' : '完整'}.xlsx`);
  };

  const handleGenerateGroups = () => {
    if (namesList.length === 0) return;
    
    setIsGenerating(true);
    
    setTimeout(() => {
      const shuffled = [...namesList].sort(() => Math.random() - 0.5);
      const newResults: GroupResult[] = [];
      
      let numGroups = 0;
      if (groupMode === 'count') {
        numGroups = Math.min(targetValue, shuffled.length);
      } else {
        numGroups = Math.ceil(shuffled.length / targetValue);
      }

      if (numGroups <= 0) numGroups = 1;

      for (let i = 0; i < numGroups; i++) {
        newResults.push({ id: i + 1, members: [] });
      }

      shuffled.forEach((emp, index) => {
        newResults[index % numGroups].members.push(emp);
      });

      setResults(newResults);
      setIsGenerating(false);
    }, 400);
  };

  const handleCopyResults = () => {
    const text = results
      .map(g => `第 ${g.id} 組：\n${g.members.map(m => `${m.empId} ${m.empName}`).join('\n')}`)
      .join('\n\n');
    navigator.clipboard.writeText(text);
    setCopied(true);
    setTimeout(() => setCopied(false), 2000);
  };

  const handleClear = () => {
    setInputNames('');
    setResults([]);
  };

  const handleLoadTestNames = () => {
    const testData = [
      'A001\t人事部\t1001\t陳小明',
      'A001\t人事部\t1002\t王大同',
      'B002\t研發部\t2001\t李美美',
      'B002\t研發部\t2002\t林志強',
      'C003\t業務部\t3001\t張雅婷',
      'C003\t業務部\t3002\t黃小真',
      'D004\t客服部\t4001\t吳建宏',
      'A001\t人事部\t1003\t蔡淑芬',
      'B002\t研發部\t2003\t許嘉豪',
      'C003\t業務部\t3003\t鄭如君',
      'E005\t工程部\t5001\tJohn Doe',
      'E005\t工程部\t5002\tAlice Wu',
    ].join('\n');
    handleInputChange(testData);
  };

  return (
    <div className="min-h-screen bg-[#FFFBEB] flex flex-col font-sans">
      {/* Navbar Style Header */}
      <nav className="h-24 bg-indigo-600 flex items-center justify-between px-6 sm:px-10 shadow-[0_4px_30px_rgba(79,70,229,0.3)] z-50">
        <div className="flex items-center gap-3">
          <div className="w-12 h-12 bg-white rounded-2xl flex items-center justify-center rotate-3 shadow-lg">
            <Users className="w-7 h-7 text-indigo-600" />
          </div>
          <div>
            <h1 className="text-2xl font-black text-white tracking-tighter italic uppercase leading-none">分組 Mixer</h1>
            <p className="text-[10px] font-bold text-indigo-200 mt-1 uppercase tracking-widest">Random Grouping Helper</p>
          </div>
        </div>
        <div className="hidden sm:flex gap-4">
          <button 
            onClick={handleClear}
            className="px-6 py-2 bg-rose-400 hover:bg-rose-500 text-white font-black rounded-full shadow-lg neo-button text-sm uppercase tracking-wider"
          >
            清空全部
          </button>
        </div>
      </nav>

      <main className="flex-1 max-w-7xl mx-auto w-full p-6 sm:p-10 grid grid-cols-1 lg:grid-cols-12 gap-8 lg:overflow-hidden">
        {/* Left Column: Input & Settings */}
        <div className="lg:col-span-5 space-y-8 lg:overflow-y-auto lg:pr-4 custom-scrollbar">
          {/* Input Section */}
          <section className="bg-white rounded-[40px] p-8 shadow-xl border-4 border-indigo-50 relative overflow-hidden">
            <div className="flex items-center justify-between mb-6">
              <h2 className="flex items-center text-lg font-black text-indigo-900 uppercase italic">
                <UserPlus className="w-5 h-5 mr-2" />
                成員名單 ({namesList.length})
              </h2>
              <div className="flex gap-2">
                <input 
                  type="file" 
                  ref={fileInputRef} 
                  onChange={handleFileUpload} 
                  className="hidden" 
                  accept=".xlsx,.xls,.csv,.txt"
                />
                <button
                  onClick={() => fileInputRef.current?.click()}
                  className="text-[10px] font-black px-3 py-1 bg-emerald-500 text-white rounded-full uppercase tracking-widest hover:bg-emerald-600 transition-colors shadow-sm flex items-center gap-1"
                >
                  <Upload className="w-3 h-3" />
                  載入文件
                </button>
                <button
                  onClick={handleLoadTestNames}
                  className="text-[10px] font-black px-3 py-1 bg-amber-100 text-amber-700 rounded-full uppercase tracking-widest hover:bg-amber-200 transition-colors"
                >
                  載入測試
                </button>
                <span className="text-[10px] font-black px-3 py-1 bg-indigo-100 text-indigo-700 rounded-full uppercase tracking-widest">
                  Waitlist
                </span>
              </div>
            </div>
            
            <textarea
              value={inputNames}
              onChange={(e) => handleInputChange(e.target.value)}
              placeholder="請輸入：單位代號 單位名稱 員工號 員工姓名&#10;(支援從 Excel 直接貼上)"
              className="w-full h-56 p-5 bg-slate-50 border-4 rounded-[32px] outline-none transition-all resize-none text-slate-700 font-bold placeholder:text-slate-300 border-slate-100 focus:border-indigo-300"
              id="name-input"
            />
            <div className="mt-4">
              <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest flex items-center">
                <span className="w-1.5 h-1.5 bg-indigo-500 rounded-full mr-2" />
                格式：單位代號 單位名稱 員工號 員工姓名
              </p>
            </div>
          </section>

          {/* Settings Section */}
          <section className="bg-white rounded-[40px] p-8 shadow-xl border-4 border-indigo-50">
            <h2 className="flex items-center text-lg font-black text-indigo-900 uppercase italic mb-8">
              <Settings2 className="w-5 h-5 mr-2" />
              分組設定
            </h2>
            
            <div className="grid grid-cols-2 gap-4 mb-8">
              <button
                onClick={() => setGroupMode('count')}
                className={`flex flex-col items-center justify-center p-6 rounded-[32px] border-4 transition-all neo-button ${
                  groupMode === 'count' 
                  ? 'border-indigo-600 bg-indigo-50 text-indigo-700' 
                  : 'border-slate-50 bg-slate-50 text-slate-400 hover:border-slate-100'
                }`}
                id="mode-count"
              >
                <ListOrdered className="w-6 h-6 mb-2" />
                <span className="text-xs font-black uppercase">固定組數</span>
              </button>
              <button
                onClick={() => setGroupMode('size')}
                className={`flex flex-col items-center justify-center p-6 rounded-[32px] border-4 transition-all neo-button ${
                  groupMode === 'size' 
                  ? 'border-indigo-600 bg-indigo-50 text-indigo-700' 
                  : 'border-slate-50 bg-slate-50 text-slate-400 hover:border-slate-100'
                }`}
                id="mode-size"
              >
                <Users className="w-6 h-6 mb-2" />
                <span className="text-xs font-black uppercase">每組人數</span>
              </button>
            </div>

            <div className="space-y-4">
              <div className="flex items-center justify-between px-2">
                <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest">調整數值</span>
                <span className="text-xl font-black text-indigo-600 italic">{targetValue}</span>
              </div>
              <input
                type="range"
                min="1"
                max={Math.max(2, namesList.length)}
                value={targetValue}
                onChange={(e) => setTargetValue(parseInt(e.target.value))}
                className="w-full h-3 bg-slate-100 rounded-full appearance-none cursor-pointer accent-indigo-600"
                id="target-slider"
              />
              <p className="text-[10px] text-slate-400 font-bold uppercase tracking-widest text-center mt-2">
                {groupMode === 'count' ? `預計分成 ${targetValue} 組` : `預計每組 ${targetValue} 人`}
              </p>
            </div>

            <button
              onClick={handleGenerateGroups}
              disabled={namesList.length === 0 || isGenerating}
              className={`w-full mt-10 py-5 rounded-[32px] flex items-center justify-center font-black text-lg text-white transition-all neo-button ${
                namesList.length === 0 || isGenerating
                ? 'bg-slate-200 shadow-none'
                : 'bg-indigo-600 hover:bg-indigo-700 shadow-[0_8px_0_rgb(49,46,129)]'
              }`}
              id="generate-button"
            >
              {isGenerating ? (
                <RefreshCw className="w-6 h-6 animate-spin" />
              ) : (
                <>
                  <Shuffle className="w-6 h-6 mr-3" />
                  立即隨機分組 ✨
                </>
              )}
            </button>
          </section>
        </div>

        {/* Right Column: Results */}
        <div className="lg:col-span-7 flex flex-col h-full lg:overflow-hidden">
          <div className="bg-white rounded-[48px] flex-1 shadow-[0_20px_50px_rgba(0,0,0,0.05)] border-4 border-white flex flex-col overflow-hidden relative">
            <div className="p-8 border-b-4 border-slate-50 flex flex-wrap items-center justify-between gap-4 bg-white sticky top-0 z-10">
              <div className="flex flex-col">
                <h2 className="text-2xl font-black text-indigo-900 uppercase italic tracking-tighter">分組結果</h2>
                {results.length > 0 && (
                  <div className="flex bg-slate-100 p-1 rounded-xl mt-2 w-fit">
                    <button 
                      onClick={() => setExportMode('compact')}
                      className={`px-3 py-1 text-[10px] font-black rounded-lg transition-all ${exportMode === 'compact' ? 'bg-white shadow-sm text-indigo-600' : 'text-slate-400 hover:text-slate-600'}`}
                    >
                      精簡格式
                    </button>
                    <button 
                      onClick={() => setExportMode('full')}
                      className={`px-3 py-1 text-[10px] font-black rounded-lg transition-all ${exportMode === 'full' ? 'bg-white shadow-sm text-indigo-600' : 'text-slate-400 hover:text-slate-600'}`}
                    >
                      完整格式
                    </button>
                  </div>
                )}
              </div>
              <div className="flex flex-wrap gap-3">
                {results.length > 0 && (
                  <>
                    <button
                      onClick={handleExportExcel}
                      className="px-6 py-2 bg-rose-500 hover:bg-rose-600 text-white font-black rounded-full shadow-lg neo-button text-sm flex items-center uppercase tracking-wider gap-2"
                    >
                      <FileSpreadsheet className="w-4 h-4" />
                      匯出 Excel
                    </button>
                    <button
                      onClick={handleCopyResults}
                      className="px-6 py-2 bg-amber-400 hover:bg-amber-500 text-white font-black rounded-full shadow-lg neo-button text-sm flex items-center uppercase tracking-wider"
                    >
                      {copied ? <Check className="w-4 h-4 mr-2" /> : <Copy className="w-4 h-4 mr-2" />}
                      {copied ? '已複製' : '複製結果'}
                    </button>
                  </>
                )}
              </div>
            </div>

            <div className="flex-1 p-8 overflow-y-auto custom-scrollbar bg-slate-50/30">
              <AnimatePresence mode="wait">
                {results.length > 0 ? (
                  <motion.div 
                    key="results"
                    initial={{ opacity: 0 }}
                    animate={{ opacity: 1 }}
                    exit={{ opacity: 0 }}
                    className="grid grid-cols-1 md:grid-cols-2 gap-6"
                  >
                    {results.map((group, idx) => {
                      const colors = [
                        { bg: 'bg-sky-100', border: 'border-sky-300', text: 'text-sky-800', accent: 'text-sky-500' },
                        { bg: 'bg-rose-100', border: 'border-rose-300', text: 'text-rose-800', accent: 'text-rose-500' },
                        { bg: 'bg-emerald-100', border: 'border-emerald-300', text: 'text-emerald-800', accent: 'text-emerald-500' },
                        { bg: 'bg-amber-100', border: 'border-amber-300', text: 'text-amber-800', accent: 'text-amber-500' },
                      ];
                      const color = colors[idx % colors.length];
                      
                      return (
                        <motion.div
                          key={group.id}
                          initial={{ scale: 0.8, opacity: 0 }}
                          animate={{ scale: 1, opacity: 1 }}
                          transition={{ delay: idx * 0.05, type: 'spring', damping: 12 }}
                          className={`${color.bg} ${color.border} border-4 rounded-[40px] p-6 flex flex-col shadow-sm`}
                          id={`group-card-${group.id}`}
                        >
                          <div className="flex justify-between items-center mb-5">
                            <h3 className={`text-lg font-black ${color.text} uppercase italic`}>第 {group.id} 組</h3>
                            <span className={`bg-white px-3 py-1 rounded-full font-black ${color.accent} text-xs shadow-sm`}>
                              {group.members.length} 人
                            </span>
                          </div>
                          <div className="flex flex-wrap gap-2">
                            {group.members.map((member, mIdx) => (
                              <motion.div 
                                key={mIdx}
                                whileHover={{ scale: 1.05, rotate: 2 }}
                                className="px-4 py-3 bg-white border-2 border-transparent hover:border-white shadow-sm rounded-2xl text-xs flex flex-col gap-0.5 transition-all cursor-default min-w-[80px]"
                              >
                                <span className="font-black text-slate-800">{member.empName}</span>
                                <span className="text-[9px] font-bold text-slate-400 uppercase tracking-tighter">{member.empId}</span>
                              </motion.div>
                            ))}
                          </div>
                        </motion.div>
                      );
                    })}
                  </motion.div>
                ) : (
                  <motion.div 
                    key="empty"
                    initial={{ opacity: 0 }}
                    animate={{ opacity: 1 }}
                    className="h-full flex flex-col items-center justify-center text-center p-12"
                  >
                    <div className="w-24 h-24 bg-white rounded-[40px] border-4 border-indigo-50 shadow-xl flex items-center justify-center mb-8 rotate-6">
                      <Shuffle className="w-10 h-10 text-indigo-200" />
                    </div>
                    <h3 className="text-xl font-black text-indigo-900 uppercase italic mb-2">準備好分組了嗎？</h3>
                    <p className="text-sm font-bold text-slate-400 uppercase tracking-widest leading-relaxed">
                      在左側輸入名單<br />並點擊下方的混亂按鈕
                    </p>
                  </motion.div>
                )}
              </AnimatePresence>
            </div>
          </div>
        </div>
      </main>

      <footer className="h-16 flex items-center justify-center px-10 gap-10">
        <p className="text-[10px] font-black text-slate-300 uppercase tracking-[0.3em] italic">
          高效隨機邏輯 · 隨機分組 Mixer v2.0
        </p>
      </footer>
      
      <style>{`
        .custom-scrollbar::-webkit-scrollbar {
          width: 8px;
        }
        .custom-scrollbar::-webkit-scrollbar-track {
          background: #f8fafc;
        }
        .custom-scrollbar::-webkit-scrollbar-thumb {
          background: #e2e8f0;
          border-radius: 10px;
        }
        .custom-scrollbar::-webkit-scrollbar-thumb:hover {
          background: #cbd5e1;
        }
      `}</style>
    </div>
  );
}
