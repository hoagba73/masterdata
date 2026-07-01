import React, { useState, useRef, useEffect } from 'react';
import {
  UploadCloud, Settings, Play, CheckCircle2, AlertCircle, Loader2, Download, Terminal as TerminalIcon, FileSpreadsheet, FileJson, FileText, ArrowRight, X, FileAxis3d, Network, Wand2, Save, Check, Cpu, Database, Eye, Table as TableIcon, FileArchive
} from 'lucide-react';

type ProcessPhase = 'idle' | 'extracting' | 'transforming' | 'loading' | 'completed';
type Artifact = { name: string; url: string; detail: string };

export default function App() {
  const [phase, setPhase] = useState<ProcessPhase>('idle');
  const [files, setFiles] = useState<File[]>([]);
  const [logs, setLogs] = useState<{ time: string, text: string, type: 'info' | 'success' | 'warning' }[]>([]);
  const [progress, setProgress] = useState(0);
  const [artifacts, setArtifacts] = useState<Artifact[]>([]);
  const [error, setError] = useState<string | null>(null);
  const [jobId, setJobId] = useState<string | null>(null);
  const [stats, setStats] = useState<any>(null);
  const logEndRef = useRef<HTMLDivElement>(null);

  // New states
  const [inspformnum, setInspformnum] = useState<string>('0');
  const [activeTab, setActiveTab] = useState<'flow' | 'overview'>('flow');
  const [previewFile, setPreviewFile] = useState<string | null>(null);
  const [previewData, setPreviewData] = useState<any>(null);
  const [loadingPreview, setLoadingPreview] = useState(false);
  const [activeSheet, setActiveSheet] = useState<string>('');
  const [aiInsights, setAiInsights] = useState<string[]>([]);
  const [currentPage, setCurrentPage] = useState<number>(1);
  const ROWS_PER_PAGE = 100;

  const phases = ['idle', 'extracting', 'transforming', 'loading', 'completed'];

  useEffect(() => {
    logEndRef.current?.scrollIntoView({ behavior: 'smooth' });
  }, [logs]);

  const addLog = (text: string, type: 'info' | 'success' | 'warning' = 'info') => {
    const time = new Date().toLocaleTimeString('en-US', { hour12: false });
    setLogs(prev => [...prev, { time, text, type }]);
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    if (phase !== 'idle') return;
    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      const droppedFiles = Array.from(e.dataTransfer.files);
      if (files.length + droppedFiles.length > 5) {
        setError('Chỉ được phép tải lên tối đa 5 file.');
        return;
      }
      setError(null);
      setFiles(prev => [...prev, ...droppedFiles].slice(0, 5));
    }
  };

  const handleFileInput = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files) {
      const newFiles = Array.from(e.target.files!);
      if (files.length + newFiles.length > 5) {
        setError('Chỉ được phép tải lên tối đa 5 file.');
        return;
      }
      setError(null);
      setFiles(prev => [...prev, ...newFiles].slice(0, 5));
    }
  };

  const removeFile = (index: number) => {
    setFiles(prev => prev.filter((_, i) => i !== index));
    setError(null);
  };

  const startProcessing = async () => {
    if (files.length === 0) return;

    setLogs([]);
    setArtifacts([]);
    setError(null);
    setStats(null);
    setJobId(null);
    setPreviewData(null);
    setAiInsights([]);
    setPhase('extracting');
    setProgress(10);
    addLog('System initialized. Starting batch processing...', 'info');
    addLog(`Identified ${files.length} valid target files for ETL pipeline.`, 'info');

    try {
      const formData = new FormData();
      files.forEach((file) => formData.append('files', file));
      formData.append('inspformnum_start', inspformnum.toString());

      setProgress(25);
      addLog('[EXTRACT] Running Macro ConvertData logic on Cơ/Điện sheets...', 'info');

      const response = await fetch('/api/process', { method: 'POST', body: formData });
      const data = await response.json();

      if (!data.success) {
        throw new Error(data.error || 'Pipeline failed');
      }

      setJobId(data.jobId);
      setStats(data.stats);

      setPhase('transforming');
      setProgress(60);
      (data.logs || []).forEach((log: { text: string; type: string }) => {
        addLog(log.text, (log.type as 'info' | 'success' | 'warning') || 'info');
      });

      setPhase('loading');
      setProgress(90);

      const artifactDetails: Record<string, string> = {
        'MxLoader_Output.xlsx': 'Data mapped to Maximo template (IF_NEW rules)',
        'Macro_Output.xlsx': 'Macro Convert sheet output',
        'Validation_Report.json': `${data.stats?.macro_row_count ?? 0} rows processed`,
        'Processing_Log.txt': 'Complete extraction audit trail',
      };

      setArtifacts(
        (data.artifacts || []).map((a: { name: string; url: string }) => ({
          name: a.name,
          url: a.url,
          detail: artifactDetails[a.name] || 'Generated artifact',
        }))
      );

      setProgress(100);
      setPhase('completed');
      if (data.ai_insights) {
        setAiInsights(data.ai_insights);
      }
    } catch (err) {
      let message = err instanceof Error ? err.message : 'Unknown error';
      if (message.includes('Unexpected end of JSON input') || message.includes('JSON')) {
        message = 'Lỗi quá tải bộ nhớ hệ thống (Out of Memory) do đọc quá nhiều dữ liệu cùng lúc. Vui lòng giảm bớt 1-2 file và chạy lại tiến trình.';
      }
      setError(message);
      addLog(`Pipeline error: ${message}`, 'warning');
      setPhase('idle');
      setProgress(0);
    }
  };

  const loadPreview = async (filename: string, sheet?: string) => {
    if (!jobId) return;
    setLoadingPreview(true);
    setPreviewFile(filename);
    try {
      let url = `/api/preview/${jobId}/${filename}`;
      if (sheet) {
        url += `?sheet=${encodeURIComponent(sheet)}`;
      }
      const res = await fetch(url);
      const data = await res.json();
      if (data.success) {
        setPreviewData(data);
        setActiveSheet(data.current_sheet);
        setCurrentPage(1);
      } else {
        alert('Could not load preview');
      }
    } catch (err) {
      alert('Error fetching preview');
    }
    setLoadingPreview(false);
  };

  const getPhaseIndex = () => phases.indexOf(phase);

  return (
    <div className="min-h-screen bg-[#F8F9FA] text-slate-900 font-sans selection:bg-indigo-500/30">
      <header className="border-b border-slate-200 bg-white sticky top-0 z-10 px-6 py-4 flex items-center justify-between shrink-0 h-16 shadow-sm">
        <div className="flex items-center space-x-3">
          <div className="w-8 h-8 bg-indigo-600 rounded flex items-center justify-center">
            <Network className="w-4 h-4 text-white" />
          </div>
          <div>
            <h1 className="text-lg font-bold text-slate-900 tracking-tight">AMS Data Pipeline AI</h1>
            <p className="text-[10px] text-slate-400 font-bold uppercase tracking-wider">ETL ORCHESTRATOR v2.4</p>
          </div>
        </div>
        <div className="flex items-center space-x-6">
          <div className="flex flex-col items-end">
            <span className="text-[10px] uppercase font-bold text-slate-400 tracking-wider">System Status</span>
            <span className="text-xs font-semibold text-emerald-600 flex items-center gap-1">
              <span className="w-2 h-2 rounded-full bg-emerald-500 animate-pulse"></span>
              System Ready
            </span>
          </div>
          <button className="p-2 hover:bg-slate-100 rounded-full transition-colors border border-transparent hover:border-slate-200">
            <Settings className="w-5 h-5 text-slate-400" />
          </button>
        </div>
      </header>

      {/* Tabs */}
      <div className="max-w-7xl mx-auto px-6 mt-6 flex border-b border-slate-200">
        <button
          className={`px-4 py-2 font-bold text-sm border-b-2 transition-colors ${activeTab === 'flow' ? 'border-indigo-500 text-indigo-600' : 'border-transparent text-slate-500 hover:text-slate-700'}`}
          onClick={() => setActiveTab('flow')}
        >
          Pipeline Flow
        </button>
        <button
          className={`px-4 py-2 font-bold text-sm border-b-2 transition-colors ${activeTab === 'overview' ? 'border-indigo-500 text-indigo-600' : 'border-transparent text-slate-500 hover:text-slate-700'} ${phase !== 'completed' ? 'opacity-50 cursor-not-allowed' : ''}`}
          onClick={() => phase === 'completed' && setActiveTab('overview')}
        >
          Data Overview
        </button>
      </div>

      <main className="max-w-7xl mx-auto p-6 grid grid-cols-1 md:grid-cols-12 gap-6">

        {activeTab === 'flow' && (
          <>
            <div className="md:col-span-4 space-y-6">

              {/* Upload Box */}
              <div className="bg-white rounded-xl border border-slate-200 shadow-sm overflow-hidden">
                <div className="px-4 py-3 border-b border-slate-100 flex justify-between items-center bg-slate-50/50">
                  <h2 className="font-bold text-sm uppercase tracking-wider text-slate-500 flex items-center">
                    <FileAxis3d className="w-4 h-4 mr-2 text-indigo-500" />
                    Staging Area
                  </h2>
                  <span className="px-2 py-0.5 bg-blue-100 text-blue-700 rounded text-[10px] font-bold">BATCH INPUT</span>
                </div>
                <div className="p-5">
                  <div className="mb-4">
                    <label className="block text-xs font-bold text-slate-600 mb-1">Bắt đầu INSPFORMNUM</label>
                    <input
                      type="text"
                      value={inspformnum}
                      onChange={e => setInspformnum(e.target.value)}
                      disabled={phase !== 'idle' && phase !== 'completed'}
                      className="w-full px-3 py-2 border border-slate-200 rounded-md text-sm outline-none focus:border-indigo-400 focus:ring-1 focus:ring-indigo-400"
                    />
                  </div>

                  <div
                    onDragOver={(e) => e.preventDefault()}
                    onDrop={handleDrop}
                    className={`border-2 border-dashed rounded-xl p-8 text-center transition-all ${phase === 'idle' ? 'hover:border-indigo-400 hover:bg-indigo-50/50 border-slate-300 bg-slate-50 cursor-pointer' : 'border-slate-200 bg-slate-50/50 opacity-50 cursor-not-allowed'}`}
                    onClick={() => phase === 'idle' && document.getElementById('file-upload')?.click()}
                  >
                    <UploadCloud className={`w-10 h-10 mx-auto mb-4 ${phase === 'idle' ? 'text-indigo-400' : 'text-slate-400'}`} />
                    <p className="text-sm text-slate-700 font-semibold mb-1">Drag file(.xlsx)</p>
                    <p className="text-xs text-slate-500">Tối đa 5 file</p>
                    <input type="file" id="file-upload" className="hidden" multiple accept=".xlsx" onChange={handleFileInput} disabled={phase !== 'idle'} />
                  </div>

                  {files.length > 0 && (
                    <div className="mt-4 space-y-2 max-h-[160px] overflow-y-auto pr-2 custom-scrollbar">
                      {files.map((file, idx) => (
                        <div key={idx} className="flex items-center justify-between p-3 rounded-lg bg-white border border-slate-200 shadow-sm mb-2">
                          <div className="flex items-center overflow-hidden">
                            <FileSpreadsheet className="w-4 h-4 text-indigo-500 mr-3 flex-shrink-0" />
                            <span className="text-sm font-medium truncate text-slate-700">{file.name}</span>
                          </div>
                          {phase === 'idle' && (
                            <button onClick={(e) => { e.stopPropagation(); removeFile(idx) }} className="text-slate-400 hover:text-rose-500 p-1 transition-colors">
                              <X className="w-4 h-4" />
                            </button>
                          )}
                        </div>
                      ))}
                    </div>
                  )}

                  {error && (
                    <p className="mt-3 text-xs text-rose-600 font-medium">{error}</p>
                  )}

                  <button
                    onClick={startProcessing}
                    disabled={files.length === 0 || (phase !== 'idle' && phase !== 'completed')}
                    className={`w-full mt-5 py-3 rounded-lg text-xs font-bold uppercase tracking-widest flex items-center justify-center transition-all ${files.length > 0 && phase === 'idle' ? 'bg-indigo-600 hover:bg-indigo-700 text-white shadow-lg' : 'bg-slate-100 text-slate-400 cursor-not-allowed border border-slate-200'}`}
                  >
                    {phase === 'idle' ? (
                      <>
                        <Play className="w-4 h-4 mr-2" />
                        Execute Pipeline
                      </>
                    ) : phase === 'completed' ? (
                      <>
                        <CheckCircle2 className="w-4 h-4 mr-2 text-white" />
                        Execution Finished
                      </>
                    ) : (
                      <>
                        <Loader2 className="w-4 h-4 mr-2 animate-spin" />
                        Processing Batch...
                      </>
                    )}
                  </button>
                </div>
              </div>

              {phase === 'completed' && stats && stats.inspformnum_range && (
                <div className="bg-emerald-50 rounded-xl border border-emerald-200 p-5 shadow-sm">
                  <h3 className="font-bold text-xs uppercase text-emerald-600 tracking-wider flex items-center mb-2">
                    <CheckCircle2 className="w-4 h-4 mr-2" />
                    Execution Summary
                  </h3>
                  <div className="text-sm font-medium text-emerald-800">
                    INSPFORMNUM đã dùng:<br />
                    <span className="text-lg font-bold">
                      {stats.inspformnum_range.start} <ArrowRight className="inline w-4 h-4" /> {stats.inspformnum_range.end}
                    </span>
                  </div>
                </div>
              )}
            </div>

            <div className="md:col-span-8 flex flex-col space-y-6">

              {/* Pipeline Visualizer */}
              <div className="bg-white rounded-xl border border-slate-200 overflow-hidden shadow-sm">
                <div className="px-4 py-3 border-b border-slate-100 flex justify-between items-center bg-slate-50/50">
                  <h2 className="font-bold text-sm uppercase tracking-wider text-slate-500 flex items-center">
                    <Network className="w-4 h-4 mr-2 text-indigo-500" />
                    Process Orchestration
                  </h2>
                </div>
                <div className="p-8">
                  <div className="flex items-center justify-between relative">
                    <div className="absolute top-1/2 left-10 right-10 h-1 bg-slate-200 -z-0 -translate-y-1/2 rounded-full overflow-hidden">
                      <div
                        className="h-full bg-indigo-500 transition-all duration-500 ease-out"
                        style={{ width: `${progress}%` }}
                      />
                    </div>
                    <PipelineNode title="Upload" subtitle="Batch XLSX" icon={UploadCloud} colorClass="border-blue-500 bg-blue-50 text-blue-600" state={getPhaseIndex() === 0 ? 'active' : getPhaseIndex() > 0 ? 'done' : 'idle'} />
                    <PipelineNode title="Extract" subtitle="Read & Parse" icon={Cpu} colorClass="border-indigo-500 bg-indigo-50 text-indigo-600" state={getPhaseIndex() === 1 ? 'active' : getPhaseIndex() > 1 ? 'done' : 'idle'} />
                    <PipelineNode title="Transform" subtitle="Map & Apply Rules" icon={Wand2} colorClass="border-amber-500 bg-amber-50 text-amber-600" state={getPhaseIndex() === 2 ? 'active' : getPhaseIndex() > 2 ? 'done' : 'idle'} />
                    <PipelineNode title="Load" subtitle="MxLoader Gen" icon={Save} colorClass="border-emerald-500 bg-emerald-50 text-emerald-600" state={getPhaseIndex() === 3 ? 'active' : getPhaseIndex() > 3 ? 'done' : 'idle'} />
                  </div>
                </div>
              </div>

              {aiInsights.length > 0 && (
                <div className="bg-indigo-50 border border-indigo-200 rounded-xl p-5 shadow-sm">
                  <h3 className="font-bold text-sm text-indigo-800 uppercase tracking-wider mb-3 flex items-center">
                    <Wand2 className="w-5 h-5 mr-2" />
                    AI Assistant Insights
                  </h3>
                  <div className="space-y-3">
                    {aiInsights.map((insight, idx) => (
                      <div key={idx} className="flex items-start">
                        <span className="text-indigo-400 mr-2 mt-0.5">•</span>
                        <p className="text-sm text-indigo-900 font-medium leading-relaxed">{insight}</p>
                      </div>
                    ))}
                  </div>
                </div>
              )}

              <div className="grid grid-cols-1 md:grid-cols-2 gap-6 flex-1">
                <div className="bg-slate-900 rounded-xl flex flex-col shadow-xl overflow-hidden h-[300px]">
                  <div className="flex items-center justify-between px-4 py-3 border-b border-slate-800">
                    <div className="flex items-center space-x-2">
                      <TerminalIcon className="w-4 h-4 text-slate-400" />
                      <h3 className="font-bold text-xs uppercase text-slate-400 tracking-wider">Live Console Log</h3>
                    </div>
                  </div>
                  <div className="p-4 font-mono text-[10px] text-white opacity-80 overflow-y-auto flex-1 space-y-2 custom-scrollbar">
                    {logs.length === 0 ? (
                      <div className="text-slate-600 italic">Waiting for pipeline execution...</div>
                    ) : (
                      logs.map((log, i) => (
                        <div key={i} className="flex space-x-3">
                          <span className="text-slate-600 shrink-0">[{log.time}]</span>
                          <span className={`${log.type === 'success' ? 'text-emerald-400' : log.type === 'warning' ? 'text-amber-400' : 'text-slate-300'}`}>{log.text}</span>
                        </div>
                      ))
                    )}
                    {phase !== 'idle' && phase !== 'completed' && (
                      <div className="flex space-x-3 animate-pulse">
                        <span className="text-slate-600 shrink-0">[{new Date().toLocaleTimeString('en-US', { hour12: false })}]</span>
                        <span className="text-slate-500">_</span>
                      </div>
                    )}
                    <div ref={logEndRef} />
                  </div>
                </div>

                <div className={`rounded-xl border shadow-sm flex flex-col overflow-hidden transition-all duration-500 ${phase === 'completed' ? 'bg-emerald-50 border-emerald-200' : 'bg-white border-slate-200'}`}>
                  <div className={`px-4 py-3 border-b flex justify-between items-center ${phase === 'completed' ? 'border-emerald-100 bg-emerald-50/50' : 'border-slate-100 bg-slate-50/50'}`}>
                    <h2 className={`font-bold text-sm uppercase tracking-wider flex items-center ${phase === 'completed' ? 'text-emerald-700' : 'text-slate-500'}`}>
                      <Download className={`w-4 h-4 mr-2 ${phase === 'completed' ? 'text-emerald-600' : 'text-slate-400'}`} />
                      Generated Artifacts
                    </h2>
                    {phase === 'completed' && jobId && (
                      <a href={`http://localhost:8000/api/export/${jobId}`} target="_blank" rel="noreferrer" className="flex items-center text-[10px] font-bold bg-emerald-600 hover:bg-emerald-700 text-white px-2 py-1 rounded transition-colors uppercase tracking-wider">
                        <FileArchive className="w-3 h-3 mr-1" />
                        Export ZIP
                      </a>
                    )}
                  </div>
                  <div className="p-5 flex-1 flex flex-col justify-center relative">
                    {phase !== 'completed' ? (
                      <div className="text-center text-slate-400 flex flex-col items-center">
                        <Database className="w-10 h-10 mb-3 opacity-20" />
                        <p className="text-xs font-medium">Artifacts will appear here<br />after successful processing.</p>
                      </div>
                    ) : (
                      <div className="space-y-4 animate-in fade-in slide-in-from-bottom-4 duration-500 max-h-[220px] overflow-y-auto custom-scrollbar pr-2">
                        {artifacts.map((artifact) => (
                          <ArtifactButton
                            key={artifact.name}
                            icon={artifact.name.endsWith('.xlsx') ? FileSpreadsheet : artifact.name.endsWith('.json') ? FileJson : FileText}
                            name={artifact.name}
                            detail={artifact.detail}
                            url={`http://localhost:8000${artifact.url}`}
                            color={artifact.name.endsWith('.xlsx') ? 'text-emerald-400' : artifact.name.endsWith('.json') ? 'text-teal-400' : 'text-slate-400'}
                          />
                        ))}
                      </div>
                    )}
                  </div>
                </div>
              </div>
            </div>
          </>
        )}

        {activeTab === 'overview' && (
          <div className="md:col-span-12 grid grid-cols-1 md:grid-cols-4 gap-6 min-h-[500px]">
            {/* Left Sidebar - Files */}
            <div className="bg-white rounded-xl border border-slate-200 shadow-sm overflow-hidden flex flex-col h-[600px]">
              <div className="px-4 py-3 border-b border-slate-100 bg-slate-50/50">
                <h2 className="font-bold text-sm uppercase tracking-wider text-slate-500 flex items-center">
                  <Database className="w-4 h-4 mr-2 text-indigo-500" />
                  Output Files
                </h2>
              </div>
              <div className="p-3 flex-1 overflow-y-auto custom-scrollbar space-y-2">
                {artifacts.filter(a => a.name.endsWith('.xlsx')).map((artifact) => (
                  <button
                    key={artifact.name}
                    onClick={() => loadPreview(artifact.name)}
                    className={`w-full text-left p-3 rounded-lg border transition-colors flex items-center ${previewFile === artifact.name ? 'bg-indigo-50 border-indigo-200 text-indigo-800' : 'bg-white border-slate-200 hover:border-indigo-300 text-slate-700'}`}
                  >
                    <TableIcon className={`w-4 h-4 mr-2 flex-shrink-0 ${previewFile === artifact.name ? 'text-indigo-600' : 'text-slate-400'}`} />
                    <div className="truncate">
                      <p className="text-sm font-bold truncate">{artifact.name}</p>
                      <p className="text-[10px] text-slate-500">Click to preview</p>
                    </div>
                  </button>
                ))}
              </div>
            </div>

            {/* Right Area - Data Viewer */}
            <div className="md:col-span-3 bg-white rounded-xl border border-slate-200 shadow-sm overflow-hidden flex flex-col h-[600px]">
              {previewData ? (
                <>
                  <div className="px-4 py-2 border-b border-slate-200 bg-slate-50 flex items-center space-x-2 overflow-x-auto custom-scrollbar">
                    {previewData.sheets.map((s: string) => (
                      <button
                        key={s}
                        onClick={() => loadPreview(previewData.filename, s)}
                        className={`px-3 py-1.5 text-xs font-bold rounded-t-lg transition-colors whitespace-nowrap ${s === activeSheet ? 'bg-white border-t border-l border-r border-slate-200 text-indigo-600 shadow-sm -mb-[9px] pb-2' : 'text-slate-500 hover:bg-slate-200 hover:text-slate-700 border border-transparent'}`}
                      >
                        {s}
                      </button>
                    ))}
                    {loadingPreview && <Loader2 className="w-4 h-4 animate-spin text-indigo-500 ml-4" />}
                  </div>

                  <div className="flex-1 overflow-auto bg-white relative p-4 custom-scrollbar">
                    {loadingPreview && !previewData.data && (
                      <div className="absolute inset-0 bg-white/50 flex items-center justify-center z-10">
                        <Loader2 className="w-8 h-8 animate-spin text-indigo-500" />
                      </div>
                    )}

                    <div className="text-xs text-slate-400 mb-2 italic">Hiển thị dữ liệu phân trang (100 dòng mỗi trang).</div>

                    {previewData.data && previewData.data.length > 0 ? (
                      <div className="flex flex-col h-full">
                        <div className="flex-1">
                          <table className="w-full text-left border-collapse min-w-max">
                            <thead>
                              <tr>
                                {previewData.data[0].map((h: any, i: number) => (
                                  <th key={i} className="border border-slate-300 bg-slate-100 px-3 py-2 text-xs font-bold text-slate-600 sticky top-0 whitespace-nowrap z-10 shadow-sm">
                                    {h !== null ? String(h) : ''}
                                  </th>
                                ))}
                              </tr>
                            </thead>
                            <tbody>
                              {previewData.data.slice(1 + (currentPage - 1) * ROWS_PER_PAGE, 1 + currentPage * ROWS_PER_PAGE).map((row: any[], rowIndex: number) => (
                                <tr key={rowIndex} className="hover:bg-slate-50">
                                  {row.map((cell: any, cellIndex: number) => (
                                    <td key={cellIndex} className="border border-slate-200 px-3 py-1.5 text-xs text-slate-700 whitespace-nowrap">
                                      {cell !== null ? String(cell) : ''}
                                    </td>
                                  ))}
                                </tr>
                              ))}
                            </tbody>
                          </table>
                        </div>
                        <div className="sticky bottom-0 left-0 right-0 border-t border-slate-200 p-3 bg-slate-50 flex items-center justify-between z-20 shadow-[0_-4px_6px_-1px_rgba(0,0,0,0.05)]">
                          <span className="text-xs text-slate-500 font-medium">
                            Đang xem dòng {previewData.data.length > 1 ? 1 + (currentPage - 1) * ROWS_PER_PAGE : 0} tới {Math.min((previewData.data.length - 1), currentPage * ROWS_PER_PAGE)} trên tổng số {Math.max(0, previewData.data.length - 1)} dòng
                          </span>
                          <div className="flex items-center space-x-3">
                            <button
                              onClick={() => setCurrentPage(p => Math.max(1, p - 1))}
                              disabled={currentPage === 1}
                              className="px-3 py-1.5 rounded-md border border-slate-300 bg-white text-slate-600 disabled:opacity-50 disabled:cursor-not-allowed text-xs font-medium hover:bg-slate-50 transition-colors shadow-sm"
                            >
                              Trang trước
                            </button>
                            <span className="text-xs font-bold text-slate-700 bg-slate-200 px-3 py-1.5 rounded-md">
                              {currentPage} / {Math.max(1, Math.ceil((previewData.data.length - 1) / ROWS_PER_PAGE))}
                            </span>
                            <button
                              onClick={() => setCurrentPage(p => Math.min(Math.ceil((previewData.data.length - 1) / ROWS_PER_PAGE), p + 1))}
                              disabled={currentPage >= Math.ceil((previewData.data.length - 1) / ROWS_PER_PAGE) || previewData.data.length <= 1}
                              className="px-3 py-1.5 rounded-md border border-slate-300 bg-white text-slate-600 disabled:opacity-50 disabled:cursor-not-allowed text-xs font-medium hover:bg-slate-50 transition-colors shadow-sm"
                            >
                              Trang sau
                            </button>
                          </div>
                        </div>
                      </div>
                    ) : (
                      <div className="text-center text-slate-400 p-10">Không tìm thấy dữ liệu trong sheet này.</div>
                    )}
                  </div>
                </>
              ) : (
                <div className="flex-1 flex flex-col items-center justify-center text-slate-400 bg-slate-50/50">
                  {loadingPreview ? (
                    <Loader2 className="w-10 h-10 animate-spin text-indigo-300 mb-4" />
                  ) : (
                    <>
                      <Eye className="w-12 h-12 mb-4 text-slate-300" />
                      <p className="font-medium text-sm">Select a file from the sidebar to view its data.</p>
                    </>
                  )}
                </div>
              )}
            </div>
          </div>
        )}
      </main>

      <style dangerouslySetInnerHTML={{
        __html: `
        .custom-scrollbar::-webkit-scrollbar { width: 6px; height: 6px; }
        .custom-scrollbar::-webkit-scrollbar-track { background: transparent; }
        .custom-scrollbar::-webkit-scrollbar-thumb { background: #cbd5e1; border-radius: 10px; }
        .custom-scrollbar::-webkit-scrollbar-thumb:hover { background: #94a3b8; }
        
        /* Dark scrollbar for terminal */
        .bg-slate-900 .custom-scrollbar::-webkit-scrollbar-thumb { background: #334155; }
        .bg-slate-900 .custom-scrollbar::-webkit-scrollbar-thumb:hover { background: #475569; }
      `}} />
    </div>
  );
}

function PipelineNode({ title, subtitle, icon: Icon, colorClass, state }: { title: string, subtitle: string, icon: any, colorClass: string, state: 'idle' | 'active' | 'done' }) {
  const isActive = state === 'active';
  const isDone = state === 'done';

  return (
    <div className="relative z-10 flex flex-col items-center bg-transparent">
      <div className={`
        w-16 h-16 rounded-2xl flex items-center justify-center border-2 transition-all duration-500
        ${isActive ? 'scale-110 ' + colorClass :
          isDone ? 'border-slate-300 bg-white text-slate-400 shadow-sm' :
            'border-slate-200 bg-slate-50 text-slate-400'}
      `}>
        {isDone ? <CheckCircle2 className="w-8 h-8 text-emerald-500" /> : <Icon className="w-8 h-8" />}
      </div>
      <div className="mt-4 text-center">
        <h4 className={`font-semibold text-sm transition-colors ${isActive ? 'text-slate-900' : isDone ? 'text-slate-700' : 'text-slate-400'}`}>{title}</h4>
        <p className={`text-[10px] uppercase font-bold tracking-wider transition-colors mt-1 ${isActive ? 'text-indigo-600' : 'text-slate-400'}`}>{subtitle}</p>
      </div>
      {isActive && (
        <span className="absolute -top-2 -right-2 flex h-4 w-4">
          <span className="animate-ping absolute inline-flex h-full w-full rounded-full bg-indigo-400 opacity-75"></span>
          <span className="relative inline-flex rounded-full h-4 w-4 bg-indigo-500"></span>
        </span>
      )}
    </div>
  );
}

const ArtifactButton: React.FC<{ icon: any; name: string; detail: string; color: string; url?: string }> = ({ icon: Icon, name, detail, color, url }) => {
  const bgIconColor = color === 'text-emerald-400' ? 'bg-emerald-100 text-emerald-600' : color === 'text-teal-400' ? 'bg-indigo-100 text-indigo-600' : 'bg-slate-100 text-slate-600';

  return (
    <a
      href={url || '#'}
      download={name}
      className="w-full flex items-center justify-between p-3 rounded-xl bg-white border border-emerald-100 shadow-sm hover:shadow hover:border-emerald-300 transition-all group"
    >
      <div className="flex items-center">
        <div className={`p-2 rounded-lg mr-3 ${bgIconColor}`}>
          <Icon className="w-5 h-5" />
        </div>
        <div className="text-left">
          <p className="text-sm font-bold text-slate-700 group-hover:text-emerald-700 transition-colors">{name}</p>
          <p className="text-[10px] uppercase font-bold text-slate-400 tracking-wider mt-0.5">{detail}</p>
        </div>
      </div>
      <Download className="w-4 h-4 text-slate-300 group-hover:text-emerald-500 transition-colors" />
    </a>
  );
}
