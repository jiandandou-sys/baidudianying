
import React, { useState, useCallback, useRef, useEffect } from 'react';
import * as XLSX from 'xlsx';
import { 
  Upload, 
  FileText, 
  Download, 
  Play, 
  CheckCircle2, 
  AlertCircle, 
  Loader2, 
  Trash2,
  ChevronRight,
  Search,
  Settings,
  Info,
  ExternalLink,
  Pause,
  RefreshCw,
  Terminal,
  Database,
  Link as LinkIcon,
  SkipForward
} from 'lucide-react';
import { MovieRecord, ProcessingState } from './types';
import { getSEOKeywordsAndTitle } from './services/geminiService';

const App: React.FC = () => {
  const [state, setState] = useState<ProcessingState>({
    isProcessing: false,
    currentIndex: 0,
    total: 0,
    records: [],
  });
  const [logs, setLogs] = useState<string[]>([]);
  const [error, setError] = useState<string | null>(null);
  const [isPaused, setIsPaused] = useState(false);
  const [dragActive, setDragActive] = useState(false);
  
  const fileInputRef = useRef<HTMLInputElement>(null);
  const isPausedRef = useRef(false);
  const stopSignalRef = useRef(false);
  const logEndRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    logEndRef.current?.scrollIntoView({ behavior: 'smooth' });
  }, [logs]);

  const addLog = (message: string) => {
    setLogs(prev => [...prev, `[${new Date().toLocaleTimeString()}] ${message}`].slice(-50));
  };

  const processFile = (file: File) => {
    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        const data = event.target?.result;
        const workbook = XLSX.read(data, { type: 'binary' });
        const sheetName = workbook.SheetNames[0];
        const sheet = workbook.Sheets[sheetName];
        const json: any[] = XLSX.utils.sheet_to_json(sheet, { header: 1 });

        if (json.length === 0) {
          setError("文件内容为空");
          return;
        }

        // Start from row index 1 if row 0 is headers, but we handle it row by row
        const records: MovieRecord[] = json
          .filter(row => row[0] && row[0].toString().trim() !== "" && row[0].toString() !== "电影名称")
          .map((row) => ({
            originalTitle: row[0].toString(),
            extraInfo: row[1] ? row[1].toString() : "",
            relatedKeywords: [],
            optimizedTitle: '',
            status: 'pending',
          }));

        setState({
          isProcessing: false,
          currentIndex: 0,
          total: records.length,
          records: records,
        });
        addLog(`成功加载 ${records.length} 条数据 (已自动排除表头)`);
        setError(null);
      } catch (err) {
        setError("无法解析文件，请确保格式正确");
      }
    };
    reader.readAsBinaryString(file);
  };

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files?.[0]) processFile(e.target.files[0]);
  };

  const handleDrag = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    if (e.type === "dragenter" || e.type === "dragover") setDragActive(true);
    else if (e.type === "dragleave") setDragActive(false);
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setDragActive(false);
    if (e.dataTransfer.files?.[0]) processFile(e.dataTransfer.files[0]);
  };

  const startProcessing = async () => {
    if (state.records.length === 0) return;

    setState(prev => ({ ...prev, isProcessing: true }));
    setIsPaused(false);
    isPausedRef.current = false;
    stopSignalRef.current = false;
    addLog("开始批量 SEO 优化任务...");

    for (let i = state.currentIndex; i < state.records.length; i++) {
      if (stopSignalRef.current) break;

      while (isPausedRef.current) {
        await new Promise(r => setTimeout(r, 500));
        if (stopSignalRef.current) break;
      }
      if (stopSignalRef.current) break;

      const record = state.records[i];
      
      // Check if it's the template row based on user's red line request
      if (record.originalTitle.includes("电影名称")) {
        setState(prev => ({
          ...prev,
          currentIndex: i + 1,
          records: prev.records.map((r, idx) => idx === i ? { 
            ...r, 
            status: 'completed', 
            optimizedTitle: r.originalTitle,
            isSkipped: true 
          } : r)
        }));
        addLog(`⏩ 跳过模板行: ${record.originalTitle.substring(0, 15)}...`);
        continue;
      }

      setState(prev => ({
        ...prev,
        currentIndex: i + 1,
        records: prev.records.map((r, idx) => idx === i ? { ...r, status: 'processing' } : r)
      }));

      addLog(`正在分析: ${record.originalTitle.substring(0, 20)}...`);

      try {
        const result = await getSEOKeywordsAndTitle(record.originalTitle);
        setState(prev => ({
          ...prev,
          records: prev.records.map((r, idx) => 
            idx === i ? { 
              ...r, 
              relatedKeywords: result.relatedKeywords, 
              optimizedTitle: result.optimizedTitle,
              status: 'completed' 
            } : r
          )
        }));
        addLog(`✅ 完成优化 (片名置前): ${record.originalTitle.substring(0, 20)}`);
      } catch (err) {
        setState(prev => ({
          ...prev,
          records: prev.records.map((r, idx) => 
            idx === i ? { ...r, status: 'failed', error: 'API Error' } : r
          )
        }));
        addLog(`❌ 失败: ${record.originalTitle.substring(0, 20)}`);
      }

      await new Promise(resolve => setTimeout(resolve, 800));
    }

    setState(prev => ({ ...prev, isProcessing: false }));
    addLog("任务已结束。");
  };

  const togglePause = () => {
    const newVal = !isPaused;
    setIsPaused(newVal);
    isPausedRef.current = newVal;
    addLog(newVal ? "暂停任务" : "恢复任务");
  };

  const stopTask = () => {
    stopSignalRef.current = true;
    setIsPaused(false);
    isPausedRef.current = false;
    addLog("正在停止任务...");
  };

  const downloadResults = () => {
    // Exact mapping: Optimized Title and Preserved Info
    const dataToExport = state.records.map(record => ({
      "电影名称": record.optimizedTitle || record.originalTitle, 
      "电影信息": record.extraInfo 
    }));

    const ws = XLSX.utils.json_to_sheet(dataToExport);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "SEO结果");
    XLSX.writeFile(wb, `SEO_Optimized_${new Date().getTime()}.xlsx`);
  };

  const reset = () => {
    if (window.confirm("确定要清除所有数据吗？")) {
      setState({ isProcessing: false, currentIndex: 0, total: 0, records: [] });
      setLogs([]);
      setError(null);
    }
  };

  const renderTitleAsTags = (title: string) => {
    if (!title) return null;
    const matches = title.match(/\[(.*?)\]/g) || title.match(/【(.*?)】/g);
    if (!matches) return <span className="text-slate-600 text-sm font-medium">{title}</span>;

    return (
      <div className="flex flex-wrap gap-1">
        {matches.map((m, i) => (
          <span key={i} className="px-1.5 py-0.5 border border-blue-200 bg-blue-50 text-blue-700 text-[11px] font-bold rounded-sm">
            {m.replace(/[\[\]【】]/g, '')}
          </span>
        ))}
      </div>
    );
  };

  return (
    <div className="min-h-screen bg-[#f8fafc] flex">
      <aside className="w-80 bg-white border-r border-slate-200 hidden xl:flex flex-col sticky top-0 h-screen shadow-sm">
        <div className="p-6 border-b border-slate-100 flex items-center gap-3">
          <div className="bg-indigo-600 p-2.5 rounded-2xl shadow-lg shadow-indigo-100">
            <Search className="text-white w-5 h-5" />
          </div>
          <span className="font-extrabold text-slate-900 text-lg tracking-tight">Movie SEO Pro</span>
        </div>
        
        <div className="flex-1 overflow-y-auto p-6 space-y-8">
          <section className="space-y-4">
            <h4 className="text-[10px] font-black text-slate-400 uppercase tracking-widest flex items-center gap-2">
              <Info className="w-4 h-4" /> 优化逻辑
            </h4>
            <div className="bg-indigo-50/50 p-4 rounded-2xl space-y-4 text-sm text-slate-600 leading-relaxed border border-indigo-100/50">
              <div className="flex gap-3">
                <div className="mt-1"><CheckCircle2 className="w-4 h-4 text-indigo-500" /></div>
                <p><strong>片名置前</strong>：首个标签固定为识别出的片名。</p>
              </div>
              <div className="flex gap-3">
                <div className="mt-1"><SkipForward className="w-4 h-4 text-orange-500" /></div>
                <p><strong>智能跳过</strong>：自动识别并跳过模板占位行。</p>
              </div>
              <div className="flex gap-3">
                <div className="mt-1"><LinkIcon className="w-4 h-4 text-indigo-500" /></div>
                <p><strong>保留链接</strong>：B列电影信息将原封不动导出。</p>
              </div>
            </div>
          </section>

          <section className="space-y-4">
            <h4 className="text-[10px] font-black text-slate-400 uppercase tracking-widest flex items-center gap-2">
              <Terminal className="w-4 h-4" /> 处理日志
            </h4>
            <div className="bg-slate-900 text-indigo-300 p-4 rounded-2xl h-64 overflow-y-auto text-[10px] font-mono custom-scrollbar shadow-inner">
              {logs.length === 0 ? <span className="text-slate-600">无活动...</span> : logs.map((log, i) => (
                <div key={i} className="mb-1.5 opacity-80">{log}</div>
              ))}
              <div ref={logEndRef} />
            </div>
          </section>
        </div>
      </aside>

      <main className="flex-1 flex flex-col min-w-0">
        <header className="h-16 bg-white/80 backdrop-blur-xl border-b border-slate-200 px-8 flex items-center justify-between sticky top-0 z-40">
          <div className="flex items-center gap-3 xl:hidden">
            <Search className="text-indigo-600 w-6 h-6" />
            <h1 className="font-bold text-slate-900">Movie SEO Pro</h1>
          </div>
          <div className="hidden md:flex items-center gap-4 text-slate-400 text-sm font-medium">
            <span className="px-3 py-1 bg-indigo-600 text-white rounded-full text-[10px] font-black uppercase tracking-wider">智能标签模式</span>
            <span>Gemini 3 Pro</span>
          </div>
          <div className="flex items-center gap-4">
            {state.records.length > 0 && (
              <button onClick={reset} className="p-2 text-slate-400 hover:text-red-500 transition-colors bg-slate-50 rounded-xl border border-slate-200">
                <Trash2 className="w-4 h-4" />
              </button>
            )}
            <div className="h-6 w-[1px] bg-slate-200" />
            <div className="flex items-center gap-2 text-slate-700 font-bold text-sm bg-slate-50 px-3 py-2 rounded-xl border border-slate-200 cursor-default">
              <Database className="w-4 h-4 text-indigo-500" />
              记录: {state.total}
            </div>
          </div>
        </header>

        <div className="p-8 max-w-7xl mx-auto w-full space-y-8">
          {state.records.length === 0 ? (
            <div 
              onDragEnter={handleDrag}
              onDragLeave={handleDrag}
              onDragOver={handleDrag}
              onDrop={handleDrop}
              className={`relative group h-[450px] border-2 border-dashed rounded-[40px] flex flex-col items-center justify-center transition-all duration-500 ${
                dragActive ? 'border-indigo-600 bg-indigo-50/50 scale-[0.98]' : 'border-slate-200 bg-white hover:border-indigo-300'
              }`}
            >
              <input 
                type="file" 
                className="absolute inset-0 opacity-0 cursor-pointer" 
                onChange={handleFileUpload}
                accept=".xlsx,.xls,.csv"
              />
              <div className="bg-indigo-600 p-8 rounded-[32px] shadow-2xl shadow-indigo-200 group-hover:rotate-12 transition-all duration-500">
                <Upload className="text-white w-12 h-12" />
              </div>
              <h2 className="mt-10 text-3xl font-black text-slate-900 tracking-tight">上传媒体清单</h2>
              <p className="mt-3 text-slate-500 font-semibold text-lg max-w-md text-center">将自动保留信息列，并优化标题标签 (片名置前)</p>
            </div>
          ) : (
            <>
              <div className="bg-white rounded-[32px] shadow-xl shadow-slate-200/50 border border-slate-200 p-10 flex flex-col lg:flex-row items-center justify-between gap-10">
                <div className="space-y-5 flex-1 w-full">
                  <div className="flex justify-between items-end">
                    <div>
                      <h3 className="text-3xl font-black text-slate-900 tracking-tight">正在处理</h3>
                      <p className="text-slate-500 mt-2 font-medium flex items-center gap-2">
                        {state.currentIndex < state.total ? (
                          <>
                            <span className="w-2 h-2 rounded-full bg-indigo-500 animate-pulse" />
                            处理中: <span className="text-indigo-600 font-bold">{state.records[state.currentIndex]?.originalTitle.substring(0, 30)}...</span>
                          </>
                        ) : '优化完成'}
                      </p>
                    </div>
                    <div className="text-right font-black text-indigo-600">
                      <span className="text-5xl">{Math.round((state.currentIndex / state.total) * 100)}</span>
                      <span className="text-2xl text-indigo-300">%</span>
                    </div>
                  </div>
                  <div className="h-4 bg-slate-100 rounded-full overflow-hidden shadow-inner">
                    <div 
                      className="h-full bg-indigo-600 transition-all duration-700 ease-out rounded-full relative"
                      style={{ width: `${(state.currentIndex / state.total) * 100}%` }}
                    >
                      <div className="absolute inset-0 bg-[linear-gradient(45deg,rgba(255,255,255,.2)_25%,transparent_25%,transparent_50%,rgba(255,255,255,.2)_50%,rgba(255,255,255,.2)_75%,transparent_75%,transparent)] bg-[length:32px_32px] animate-[progress-bar-stripes_1s_linear_infinite]" />
                    </div>
                  </div>
                </div>

                <div className="flex gap-4 shrink-0">
                  {state.currentIndex < state.total ? (
                    <>
                      {!state.isProcessing ? (
                        <button 
                          onClick={startProcessing}
                          className="flex items-center gap-3 px-10 py-5 bg-indigo-600 text-white rounded-2xl hover:bg-indigo-700 shadow-2xl shadow-indigo-200 transition-all font-black text-lg"
                        >
                          <Play className="w-6 h-6 fill-current" />
                          开始处理
                        </button>
                      ) : (
                        <div className="flex gap-4">
                          <button 
                            onClick={togglePause}
                            className={`flex items-center gap-3 px-8 py-5 rounded-2xl font-black transition-all border-2 text-lg ${
                              isPaused ? 'bg-green-50 border-green-200 text-green-700' : 'bg-slate-50 border-slate-200 text-slate-700'
                            }`}
                          >
                            {isPaused ? <Play className="w-6 h-6 fill-current" /> : <Pause className="w-6 h-6 fill-current" />}
                            {isPaused ? "继续" : "暂停"}
                          </button>
                          <button 
                            onClick={stopTask}
                            className="flex items-center gap-3 px-8 py-5 bg-red-50 text-red-600 border-2 border-red-100 rounded-2xl font-black hover:bg-red-100 transition-all text-lg"
                          >
                            终止
                          </button>
                        </div>
                      )}
                    </>
                  ) : (
                    <button 
                      onClick={downloadResults}
                      className="flex items-center gap-4 px-12 py-5 bg-green-600 text-white rounded-2xl hover:bg-green-700 shadow-2xl shadow-green-200 transition-all font-black text-xl"
                    >
                      <Download className="w-6 h-6" />
                      导出结果
                    </button>
                  )}
                </div>
              </div>

              <div className="bg-white rounded-[32px] shadow-sm border border-slate-200 overflow-hidden">
                <div className="px-10 py-8 border-b border-slate-100 flex items-center justify-between bg-slate-50/30">
                  <div className="space-y-1">
                    <h3 className="font-black text-slate-900 text-xl tracking-tight">预览列表</h3>
                    <p className="text-slate-400 text-sm font-medium">片名已置于首位，已跳过模板行</p>
                  </div>
                </div>
                <div className="overflow-x-auto">
                  <table className="w-full text-left">
                    <thead>
                      <tr className="bg-slate-50/80 text-[11px] font-black text-slate-400 uppercase tracking-[0.2em]">
                        <th className="px-10 py-5">电影名称 (原)</th>
                        <th className="px-10 py-5">电影信息 (保留)</th>
                        <th className="px-10 py-5">优化后标题 (导出内容)</th>
                        <th className="px-10 py-5">状态</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {state.records.slice(0, 100).map((record, idx) => (
                        <tr key={idx} className={`group hover:bg-indigo-50/30 transition-all duration-300 ${record.status === 'processing' ? 'bg-indigo-50/50' : ''}`}>
                          <td className="px-10 py-6">
                            <div className="font-bold text-slate-900 max-w-[240px] truncate">{record.originalTitle}</div>
                          </td>
                          <td className="px-10 py-6">
                            <div className="flex items-center gap-2 text-slate-400 text-xs font-mono max-w-[200px] truncate">
                              <LinkIcon className="w-3 h-3" />
                              {record.extraInfo}
                            </div>
                          </td>
                          <td className="px-10 py-6">
                            {record.optimizedTitle ? (
                              <div className="max-w-[400px]">{renderTitleAsTags(record.optimizedTitle)}</div>
                            ) : (
                              <span className="text-slate-300 italic text-sm">--</span>
                            )}
                          </td>
                          <td className="px-10 py-6 whitespace-nowrap">
                            {record.isSkipped ? (
                               <div className="flex items-center gap-2 text-orange-500 font-black text-[10px] uppercase">
                                 <SkipForward className="w-3.5 h-3.5" /> 已跳过
                               </div>
                            ) : (
                              <>
                                {record.status === 'processing' && (
                                  <div className="flex items-center gap-2 text-indigo-600 font-black text-[10px] uppercase">
                                    <RefreshCw className="w-3.5 h-3.5 animate-spin" /> 处理中
                                  </div>
                                )}
                                {record.status === 'completed' && (
                                  <div className="flex items-center gap-2 text-green-600 font-black text-[10px] uppercase">
                                    <CheckCircle2 className="w-3.5 h-3.5" /> 已完成
                                  </div>
                                )}
                                {record.status === 'pending' && <span className="text-slate-300 text-[10px] font-black uppercase tracking-widest">等待</span>}
                              </>
                            )}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            </>
          )}

          {error && (
            <div className="bg-red-50 border-2 border-red-100 p-8 rounded-[32px] flex items-center gap-6">
              <AlertCircle className="text-red-500 w-8 h-8" />
              <div>
                <h4 className="font-black text-red-900 text-xl tracking-tight">处理错误</h4>
                <p className="text-red-700 font-bold mt-1">{error}</p>
              </div>
            </div>
          )}
        </div>
      </main>
      <style>{`
        @keyframes progress-bar-stripes {
          from { background-position: 32px 0; }
          to { background-position: 0 0; }
        }
        .custom-scrollbar::-webkit-scrollbar { width: 8px; }
        .custom-scrollbar::-webkit-scrollbar-track { background: #f1f5f9; }
        .custom-scrollbar::-webkit-scrollbar-thumb { background: #cbd5e1; border-radius: 10px; }
      `}</style>
    </div>
  );
};

export default App;
