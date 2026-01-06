
import React, { useState, useCallback, useRef, useMemo } from 'react';
import * as XLSX from 'xlsx';
import {
  FileSpreadsheet,
  Upload,
  Play,
  Download,
  CheckCircle2,
  AlertCircle,
  Loader2,
  Building2,
  Trash2,
  Search,
  ExternalLink,
  Sparkles,
  FileUp,
  Globe,
  Filter,
  FileJson,
  X,
  ArrowRight
} from 'lucide-react';
import { getCompanyInfo } from '@/services/geminiService.ts';
import { CompanyRow, ProcessingStats } from './types';

const App: React.FC = () => {
  const [data, setData] = useState<CompanyRow[]>([]);
  const [headers, setHeaders] = useState<string[]>([]);
  const [selectedNameCol, setSelectedNameCol] = useState<string | undefined>(undefined);
  const [selectedCnpjCol, setSelectedCnpjCol] = useState<string | undefined>(undefined);
  const [isProcessing, setIsProcessing] = useState(false);
  const [searchTerm, setSearchTerm] = useState('');
  const [stats, setStats] = useState<ProcessingStats>({ total: 0, processed: 0, errors: 0 });
  const fileInputRef = useRef<HTMLInputElement>(null);

  const isFinished = useMemo(() => {
    return stats.total > 0 && (stats.processed + stats.errors) === stats.total;
  }, [stats]);

  const filteredData = useMemo(() => {
    if (!searchTerm) return data;
    return data.filter(row => {
      const name = String(row[selectedNameCol] || '').toLowerCase();
      const cnpj = selectedCnpjCol ? String(row[selectedCnpjCol] || '').toLowerCase() : '';
      const desc = (row.__description || '').toLowerCase();
      return name.includes(searchTerm.toLowerCase()) ||
        cnpj.includes(searchTerm.toLowerCase()) ||
        desc.includes(searchTerm.toLowerCase());
    });
  }, [data, searchTerm, selectedNameCol, selectedCnpjCol]);

  // Função para identificar a fonte pelo domínio
  const getFriendlySourceName = (url: string) => {
    const lowUrl = url.toLowerCase();
    if (lowUrl.includes('cnpj.biz')) return 'CNPJ Biz';
    if (lowUrl.includes('econodata.com.br')) return 'Econodata';
    if (lowUrl.includes('casadosdados.com.br')) return 'Casa dos Dados';
    if (lowUrl.includes('solutudo.com.br')) return 'Solutudo';
    if (lowUrl.includes('transparencia.cc')) return 'Transparência CC';
    if (lowUrl.includes('speedio.com.br')) return 'Speedio';
    if (lowUrl.includes('gov.br')) return 'Receita/Portal Gov';
    if (lowUrl.includes('linkedin.com')) return 'LinkedIn';

    try {
      const hostname = new URL(url).hostname.replace('www.', '');
      return hostname.charAt(0).toUpperCase() + hostname.slice(1);
    } catch {
      return 'Fonte Externa';
    }
  };

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (event) => {
      const bstr = event.target?.result;
      const workbook = XLSX.read(bstr, { type: 'binary' });
      const sheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[sheetName];
      const jsonData = XLSX.utils.sheet_to_json(worksheet) as CompanyRow[];

      if (jsonData.length > 0) {
        const fileHeaders = Object.keys(jsonData[0]);
        setHeaders(fileHeaders);
        setData(jsonData.map(row => ({ ...row, __status: 'pending' })));

        const nameGuess = fileHeaders.find(h => h.toLowerCase().includes('nome') || h.toLowerCase().includes('empresa') || h.toLowerCase().includes('razão'));
        const cnpjGuess = fileHeaders.find(h => h.toLowerCase().includes('cnpj') || h.toLowerCase().includes('documento'));

        setSelectedNameCol(nameGuess || '');
        setSelectedCnpjCol(cnpjGuess || '');

        setStats({ total: jsonData.length, processed: 0, errors: 0 });
        setIsProcessing(false);
      }
      if (fileInputRef.current) fileInputRef.current.value = '';
    };
    reader.readAsBinaryString(file);
  };

  const startProcessing = async () => {
    if (!selectedNameCol || isProcessing) return;

    setIsProcessing(true);
    setStats(prev => ({ ...prev, processed: 0, errors: 0 }));

    const updatedData = [...data];

    for (let i = 0; i < updatedData.length; i++) {
      const row = updatedData[i];
      const name = row[selectedNameCol];
      const cnpj = selectedCnpjCol ? row[selectedCnpjCol] : '';

      updatedData[i] = { ...row, __status: 'processing' };
      setData([...updatedData]);

      try {
        const result = await getCompanyInfo(String(name), String(cnpj));
        updatedData[i] = {
          ...row,
          __description: result.text,
          __sources: result.sources,
          __status: 'done'
        };
        setStats(prev => ({ ...prev, processed: prev.processed + 1 }));
      } catch (error) {
        updatedData[i] = { ...row, __status: 'error' };
        setStats(prev => ({ ...prev, errors: prev.errors + 1 }));
      }

      setData([...updatedData]);
      await new Promise(r => setTimeout(r, 300));
    }

    setIsProcessing(false);
  };

  const downloadXLSX = () => {
    const exportData = data.map(row => {
      const { __status, __sources, __description, ...rest } = row;
      return {
        ...rest,
        'Descrição Atividade (IA)': __description || 'Não processado',
        'Fontes de Pesquisa': (__sources || []).join(' | ')
      };
    });

    const ws = XLSX.utils.json_to_sheet(exportData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Empresas Enriquecidas");
    XLSX.writeFile(wb, "agente_mercado_resultado.xlsx");
  };

  const downloadCSV = () => {
    const exportData = data.map(row => {
      const { __status, __sources, __description, ...rest } = row;
      return {
        ...rest,
        'Descrição Atividade (IA)': __description || 'Não processado',
        'Fontes de Pesquisa': (__sources || []).join(' | ')
      };
    });

    const ws = XLSX.utils.json_to_sheet(exportData);
    const csv = XLSX.utils.sheet_to_csv(ws);
    const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
    const link = document.createElement("a");
    const url = URL.createObjectURL(blob);
    link.setAttribute("href", url);
    link.setAttribute("download", "agente_mercado_resultado.csv");
    link.style.visibility = 'hidden';
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  };

  const triggerNewUpload = () => {
    fileInputRef.current?.click();
  };

  const resetAll = () => {
    if (confirm('Deseja realmente limpar todos os dados?')) {
      setData([]);
      setHeaders([]);
      setSelectedNameCol('');
      setSelectedCnpjCol('');
      setStats({ total: 0, processed: 0, errors: 0 });
      setIsProcessing(false);
      setSearchTerm('');
    }
  };

  return (
    <div className="min-h-screen p-4 md:p-10 animate-fade-in-up">
      <div className="max-w-7xl mx-auto space-y-8">
        <input
          type="file"
          ref={fileInputRef}
          onChange={handleFileUpload}
          accept=".xlsx,.xls,.csv"
          className="hidden"
        />

        {/* Header */}
        <header className="glass-panel p-6 rounded-3xl flex flex-col md:flex-row md:items-center justify-between gap-6 border-indigo-100">
          <div className="flex items-center gap-5">
            <div className="w-16 h-16 bg-gradient-to-br from-indigo-600 to-violet-600 rounded-2xl flex items-center justify-center text-white shadow-xl shadow-indigo-200 rotate-3 transform transition-transform hover:rotate-0">
              <Building2 size={32} />
            </div>
            <div>
              <h1 className="text-2xl md:text-3xl font-black text-slate-900 tracking-tight">
                Intelligence <span className="text-indigo-600">Market</span> Agent
              </h1>
              <p className="text-sm font-medium text-slate-500 flex items-center gap-2">
                Enriquecimento de leads com IA & Web Search
                <span className="inline-flex items-center px-2 py-0.5 rounded-full text-[10px] font-bold bg-indigo-50 text-indigo-600 border border-indigo-100 uppercase tracking-widest">
                  v2.0 Flash
                </span>
              </p>
            </div>
          </div>

          <div className="flex items-center gap-3">
            {data.length > 0 && (
              <>
                <button
                  onClick={triggerNewUpload}
                  className="flex items-center gap-2 px-6 py-3 bg-white hover:bg-slate-50 text-slate-700 font-bold rounded-2xl transition-all text-sm border border-slate-200 shadow-sm"
                >
                  <FileUp size={18} className="text-indigo-500" />
                  Trocar Planilha
                </button>
                {!isProcessing && (
                  <button
                    onClick={resetAll}
                    className="w-12 h-12 flex items-center justify-center bg-red-50 text-red-500 hover:bg-red-100 rounded-2xl transition-colors border border-red-100"
                    title="Limpar tudo"
                  >
                    <Trash2 size={20} />
                  </button>
                )}
              </>
            )}
          </div>
        </header>

        {data.length === 0 ? (
          /* Empty State */
          <div
            onClick={triggerNewUpload}
            className="group cursor-pointer glass-panel border-2 border-dashed border-indigo-200 hover:border-indigo-400 hover:bg-indigo-50/20 transition-all rounded-[2.5rem] p-24 flex flex-col items-center justify-center text-center space-y-8"
          >
            <div className="relative">
              <div className="absolute -inset-4 bg-indigo-100 rounded-full blur-2xl opacity-50 group-hover:opacity-100 transition-opacity" />
              <div className="relative p-10 bg-indigo-600 text-white rounded-[2rem] shadow-2xl shadow-indigo-200 group-hover:scale-110 transition-transform">
                <Upload size={56} />
              </div>
            </div>
            <div className="max-w-md space-y-3">
              <h3 className="text-3xl font-black text-slate-800 tracking-tight">Pronto para começar?</h3>
              <p className="text-slate-500 font-medium text-lg">Suba sua planilha de empresas (Excel/CSV) e deixe o agente pesquisar cada detalhe para você.</p>
            </div>
            <div className="flex items-center gap-3 text-indigo-600 font-bold text-sm bg-indigo-50 px-5 py-2 rounded-full border border-indigo-100">
              <Sparkles size={16} />
              Suporta XLSX, XLS e CSV
            </div>
          </div>
        ) : (
          <div className="grid grid-cols-1 lg:grid-cols-12 gap-8">
            {/* Sidebar Controls */}
            <div className="lg:col-span-4 space-y-6">
              <div className="glass-panel p-8 rounded-[2rem] space-y-8 sticky top-10 border-indigo-50">
                <div className="space-y-6">
                  <div className="flex items-center justify-between">
                    <h2 className="text-xs font-black text-slate-400 uppercase tracking-[0.2em] flex items-center gap-2">
                      <Filter size={14} className="text-indigo-500" />
                      Mapeamento
                    </h2>
                    {isProcessing && (
                      <span className="flex h-2 w-2 relative">
                        <span className="animate-ping absolute inline-flex h-full w-full rounded-full bg-indigo-400 opacity-75"></span>
                        <span className="relative inline-flex rounded-full h-2 w-2 bg-indigo-500"></span>
                      </span>
                    )}
                  </div>

                  <div className="space-y-4">
                    <div className="space-y-2">
                      <label className="text-xs font-bold text-slate-600 ml-1">Nome/Razão Social</label>
                      <select
                        value={selectedNameCol}
                        onChange={(e) => setSelectedNameCol(e.target.value)}
                        disabled={isProcessing}
                        className="w-full p-4 bg-slate-50/50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none disabled:opacity-50 font-semibold text-sm transition-all"
                      >
                        <option value={undefined}>Selecione a coluna...</option>
                        {headers.map(h => <option key={h} value={h}>{h}</option>)}
                      </select>
                    </div>

                    <div className="space-y-2">
                      <label className="text-xs font-bold text-slate-600 ml-1">CNPJ (Opcional)</label>
                      <select
                        value={selectedCnpjCol}
                        onChange={(e) => setSelectedCnpjCol(e.target.value)}
                        disabled={isProcessing}
                        className="w-full p-4 bg-slate-50/50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none disabled:opacity-50 font-semibold text-sm transition-all"
                      >
                        <option value={undefined}>Nenhuma coluna</option>
                        {headers.map(h => <option key={h} value={h}>{h}</option>)}
                      </select>
                    </div>
                  </div>
                </div>

                <div className="pt-2">
                  {!isFinished ? (
                    <button
                      onClick={startProcessing}
                      disabled={!selectedNameCol || isProcessing}
                      className="w-full group relative flex items-center justify-center gap-3 py-5 bg-indigo-600 hover:bg-indigo-700 disabled:bg-slate-200 text-white font-black rounded-2xl transition-all shadow-xl shadow-indigo-200 active:scale-[0.98] overflow-hidden"
                    >
                      <div className="absolute inset-x-0 bottom-0 h-1 bg-white/20 transform origin-left" style={{ width: isProcessing ? `${((stats.processed + stats.errors) / stats.total) * 100}%` : '0%' }} />
                      {isProcessing ? (
                        <>
                          <Loader2 className="animate-spin" size={20} />
                          Enriquecendo Base...
                        </>
                      ) : (
                        <>
                          <Play size={20} fill="currentColor" stroke="none" />
                          Iniciar Processamento
                          <ArrowRight size={18} className="group-hover:translate-x-1 transition-transform" />
                        </>
                      )}
                    </button>
                  ) : (
                    <div className="space-y-4 animate-fade-in-up">
                      <div className="bg-emerald-50 border border-emerald-100 p-5 rounded-2xl flex items-center gap-4">
                        <div className="w-10 h-10 bg-emerald-500 rounded-xl flex items-center justify-center text-white">
                          <CheckCircle2 size={24} />
                        </div>
                        <div>
                          <p className="text-emerald-900 font-black text-sm uppercase tracking-tight leading-none">Concluído!</p>
                          <p className="text-emerald-600 text-[11px] font-bold mt-1">Sua base foi enriquecida.</p>
                        </div>
                      </div>

                      <div className="grid grid-cols-2 gap-3">
                        <button
                          onClick={downloadXLSX}
                          className="flex flex-col items-center gap-2 p-4 bg-white border border-slate-200 hover:border-indigo-400 hover:text-indigo-600 font-bold rounded-2xl transition-all text-sm group"
                        >
                          <FileSpreadsheet size={24} className="text-emerald-500 group-hover:scale-110 transition-transform" />
                          Excel (.xlsx)
                        </button>
                        <button
                          onClick={downloadCSV}
                          className="flex flex-col items-center gap-2 p-4 bg-white border border-slate-200 hover:border-indigo-400 hover:text-indigo-600 font-bold rounded-2xl transition-all text-sm group"
                        >
                          <FileJson size={24} className="text-indigo-500 group-hover:scale-110 transition-transform" />
                          CSV (.csv)
                        </button>
                      </div>
                    </div>
                  )}
                </div>

                {stats.total > 0 && (
                  <div className="space-y-4">
                    <div className="flex justify-between items-end">
                      <div>
                        <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest leading-none">Status Geral</p>
                        <p className="text-lg font-black text-slate-800 mt-1">{Math.round(((stats.processed + stats.errors) / stats.total) * 100)}%</p>
                      </div>
                      <div className="text-right">
                        <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest leading-none">Restantes</p>
                        <p className="text-lg font-black text-slate-800 mt-1">{stats.total - (stats.processed + stats.errors)}</p>
                      </div>
                    </div>
                    <div className="w-full h-3 bg-slate-100 rounded-full overflow-hidden p-0.5">
                      <div
                        className={`h-full rounded-full transition-all duration-700 ${isFinished ? 'bg-emerald-500' : 'bg-gradient-to-r from-indigo-500 to-violet-500'}`}
                        style={{ width: `${((stats.processed + stats.errors) / stats.total) * 100}%` }}
                      />
                    </div>
                    <div className="grid grid-cols-2 gap-3">
                      <div className="p-4 bg-emerald-50/50 rounded-2xl border border-emerald-100 text-center">
                        <p className="text-[9px] font-black text-emerald-600 uppercase tracking-[0.1em]">Sucesso</p>
                        <p className="text-xl font-black text-emerald-700">{stats.processed}</p>
                      </div>
                      <div className="p-4 bg-red-50/50 rounded-2xl border border-red-100 text-center">
                        <p className="text-[9px] font-black text-red-600 uppercase tracking-[0.1em]">Erro</p>
                        <p className="text-xl font-black text-red-700">{stats.errors}</p>
                      </div>
                    </div>
                  </div>
                )}
              </div>
            </div>

            {/* Table Preview */}
            <div className="lg:col-span-8 flex flex-col h-[800px]">
              <div className="glass-panel rounded-[2rem] border-slate-200 overflow-hidden flex flex-col h-full premium-card">
                <div className="p-6 border-b border-slate-100 flex flex-col md:flex-row md:items-center justify-between gap-4 bg-white/50 sticky top-0 z-20">
                  <div className="flex items-center gap-3">
                    <div className="p-2.5 bg-indigo-50 text-indigo-600 rounded-xl">
                      <FileSpreadsheet size={20} />
                    </div>
                    <div>
                      <h2 className="text-base font-black text-slate-800 leading-tight">Empresas Cargadas</h2>
                      <p className="text-[10px] font-bold text-slate-500 uppercase tracking-widest">{data.length} Leads Disponíveis</p>
                    </div>
                  </div>

                  <div className="relative group flex-1 max-w-sm">
                    <Search className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-400 group-focus-within:text-indigo-500 transition-colors" size={18} />
                    <input
                      type="text"
                      placeholder="Pesquisar na lista..."
                      value={searchTerm}
                      onChange={(e) => setSearchTerm(e.target.value)}
                      className="w-full pl-11 pr-10 py-3 bg-slate-50 border border-slate-200 rounded-2xl focus:ring-2 focus:ring-indigo-500 focus:bg-white transition-all text-sm font-semibold outline-none"
                    />
                    {searchTerm && (
                      <button
                        onClick={() => setSearchTerm('')}
                        className="absolute right-3 top-1/2 -translate-y-1/2 p-1 text-slate-400 hover:text-slate-600"
                      >
                        <X size={16} />
                      </button>
                    )}
                  </div>
                </div>

                <div className="overflow-auto flex-1 scroll-smooth">
                  {filteredData.length > 0 ? (
                    <table className="w-full text-left border-separate border-spacing-0">
                      <thead className="sticky top-0 bg-white/80 backdrop-blur-md z-10">
                        <tr>
                          <th className="p-5 text-[10px] font-black text-slate-400 uppercase tracking-[0.15em] border-b border-slate-100 w-16 text-center">Status</th>
                          <th className="p-5 text-[10px] font-black text-slate-400 uppercase tracking-[0.15em] border-b border-slate-100">Razão Social / Dados</th>
                          <th className="p-5 text-[10px] font-black text-slate-400 uppercase tracking-[0.15em] border-b border-slate-100">Inteligência & Mercado</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-50">
                        {filteredData.map((row, idx) => (
                          <tr key={idx} className={`group transition-all ${row.__status === 'processing' ? 'bg-indigo-50/40' : 'hover:bg-slate-50/50'}`}>
                            <td className="p-5 align-top">
                              <div className="flex justify-center">
                                {row.__status === 'pending' && <div className="w-3 h-3 rounded-full bg-slate-200 border-2 border-white shadow-sm" />}
                                {row.__status === 'processing' && (
                                  <div className="relative">
                                    <div className="absolute inset-0 animate-ping bg-indigo-200 rounded-full" />
                                    <Loader2 className="animate-spin text-indigo-600 relative" size={20} />
                                  </div>
                                )}
                                {row.__status === 'done' && <div className="p-1 px-2.5 bg-emerald-100 text-emerald-600 rounded-lg text-[10px] font-black uppercase tracking-tighter shadow-sm border border-emerald-200">OK</div>}
                                {row.__status === 'error' && <AlertCircle className="text-red-500" size={20} />}
                              </div>
                            </td>
                            <td className="p-5 align-top w-1/3">
                              <div className="space-y-1">
                                <div className="font-bold text-slate-900 leading-tight text-[15px] group-hover:text-indigo-600 transition-colors">
                                  {String(row[selectedNameCol] || 'Nome não definido')}
                                </div>
                                {selectedCnpjCol && row[selectedCnpjCol] && (
                                  <div className="flex items-center gap-2">
                                    <span className="text-[10px] font-bold text-slate-400 uppercase tracking-widest bg-slate-100 px-2 py-0.5 rounded">CNPJ: {String(row[selectedCnpjCol])}</span>
                                  </div>
                                )}
                              </div>
                            </td>
                            <td className="p-5 align-top">
                              {row.__description ? (
                                <div className="space-y-4 animate-fade-in-up">
                                  <p className="text-sm text-slate-600 leading-relaxed font-medium">
                                    {row.__description}
                                  </p>
                                  {row.__sources && row.__sources.length > 0 && (
                                    <div className="flex flex-wrap gap-2 pt-1">
                                      {row.__sources.slice(0, 4).map((src, i) => (
                                        <a
                                          key={i}
                                          href={src}
                                          target="_blank"
                                          rel="noopener noreferrer"
                                          className="inline-flex items-center gap-2 text-[10px] bg-white text-slate-500 hover:text-indigo-600 hover:border-indigo-200 px-3 py-1.5 rounded-xl border border-slate-200 shadow-sm transition-all font-bold group/link"
                                        >
                                          <Globe size={12} className="text-slate-400 group-hover/link:text-indigo-500" />
                                          {getFriendlySourceName(src)}
                                          <ExternalLink size={10} className="opacity-0 group-hover/link:opacity-100 transition-opacity" />
                                        </a>
                                      ))}
                                    </div>
                                  )}
                                </div>
                              ) : (
                                <div className="py-2">
                                  {row.__status === 'processing' ? (
                                    <div className="flex items-center gap-4">
                                      <div className="flex gap-1.5">
                                        <div className="w-1.5 h-1.5 bg-indigo-500 rounded-full animate-bounce [animation-delay:-0.3s]" />
                                        <div className="w-1.5 h-1.5 bg-indigo-500 rounded-full animate-bounce [animation-delay:-0.15s]" />
                                        <div className="w-1.5 h-1.5 bg-indigo-500 rounded-full animate-bounce" />
                                      </div>
                                      <span className="text-[11px] text-indigo-500 font-black uppercase tracking-[0.2em] animate-pulse">Consultando Agente...</span>
                                    </div>
                                  ) : (
                                    <div className="flex items-center gap-2 text-slate-300">
                                      <span className="text-[10px] uppercase tracking-[0.2em] font-black">Aguardando Fila</span>
                                    </div>
                                  )}
                                </div>
                              )}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  ) : (
                    <div className="h-full flex flex-col items-center justify-center text-center p-10 space-y-4">
                      <div className="p-5 bg-slate-50 rounded-full text-slate-300">
                        <Search size={40} />
                      </div>
                      <div>
                        <p className="text-slate-800 font-black text-lg">Nenhum resultado encontrado</p>
                        <p className="text-slate-500 font-medium">Tente ajustar seus termos de pesquisa.</p>
                      </div>
                      <button
                        onClick={() => setSearchTerm('')}
                        className="text-indigo-600 font-bold hover:underline"
                      >
                        Limpar Filtros
                      </button>
                    </div>
                  )}
                </div>
              </div>
            </div>
          </div>
        )}
      </div>
    </div>
  );
};

export default App;
