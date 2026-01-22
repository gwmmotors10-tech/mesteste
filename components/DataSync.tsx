
import React, { useState, useEffect, useCallback, useRef } from 'react';
import { User, Vehicle, SyncConfig, HistoricalStationData } from '../types';
import { db } from '../services/supabaseService';
import { ArrowLeft, Upload, FileSpreadsheet, Loader2, CheckCircle, AlertCircle, Database, HelpCircle, Link, RefreshCw, Clock, ExternalLink, Activity, Terminal, DatabaseZap, AlertTriangle, Table } from 'lucide-react';
import * as XLSX from 'xlsx';

interface Props {
  user: User;
  onBack: () => void;
}

const FIXED_SHAREPOINT_URL = "https://gwmglobal.sharepoint.com/:x:/s/Public/IQBbkWef9ET5QJBeHdkj4Z8dAS-cKbJoN8DLuErT7DeOoLQ?download=1";
const MES_API_URL = "http://imcp-gateway.gwmmotors.com.br:8779/mes/productApi/outer/queryHistoryForBx";

const STATION_LIST = [
    176, 177, 178, 186, 187, 188, 189, 190, 191, 192, 193, 194, 195, 205, 209, 210, 
    211, 212, 213, 214, 215, 216, 217, 218, 219, 220, 221, 222, 223, 225, 226, 227, 
    228, 229, 230, 231, 232, 233, 234, 235, 236, 237, 238, 239, 240, 241, 242, 243, 
    244, 245, 246, 247, 248, 249, 250, 251, 252, 253, 254, 255, 256, 257, 258, 259, 
    260, 261, 262, 263, 264, 265, 266, 267, 268, 269, 270, 271, 272, 273, 274, 275, 
    276, 277, 278, 279, 280, 281, 282, 283, 284, 285, 286, 287, 288, 289, 290, 291, 
    292, 293, 294, 295, 296, 297, 298, 299, 300, 302, 303, 306, 307, 309, 310, 311, 
    312, 313, 314, 315, 316, 317, 318, 319, 320, 321, 322, 323, 324, 325, 326, 327, 
    328, 329, 330, 331, 332, 333, 334, 335, 336, 337, 338
];

export default function DataSync({ user, onBack }: Props) {
  const [activeTab, setActiveTab] = useState<'SHAREPOINT' | 'MES' | 'VIEWER'>('SHAREPOINT');
  const [loading, setLoading] = useState(false);
  const [syncConfig, setSyncConfig] = useState<SyncConfig | null>(null);
  const [newUrl, setNewUrl] = useState(FIXED_SHAREPOINT_URL);
  const [error, setError] = useState<string | null>(null);
  const [lastSyncResult, setLastSyncResult] = useState<{ success: number; errors: number } | null>(null);
  const [nextSyncIn, setNextSyncIn] = useState(60);

  // MES Specific State
  const [mesLogs, setMesLogs] = useState<string[]>([]);
  const [mesProgress, setMesProgress] = useState({ current: 0, total: STATION_LIST.length, records: 0 });
  const logContainerRef = useRef<HTMLDivElement>(null);

  // Data Viewer State
  const [historicalRecords, setHistoricalRecords] = useState<HistoricalStationData[]>([]);

  const addLog = (msg: string) => {
    setMesLogs(prev => [...prev.slice(-49), `[${new Date().toLocaleTimeString()}] ${msg}`]);
  };

  useEffect(() => {
    if (logContainerRef.current) {
        logContainerRef.current.scrollTop = logContainerRef.current.scrollHeight;
    }
  }, [mesLogs]);

  const loadConfig = useCallback(async () => {
    const config = await db.getSyncConfig();
    if (config) {
      setSyncConfig(config);
      setNewUrl(config.url || FIXED_SHAREPOINT_URL);
    }
  }, []);

  const loadViewerData = useCallback(async () => {
    setLoading(true);
    try {
      const records = await db.getRecentHistoricalData(200);
      setHistoricalRecords(records);
    } catch (e) {
      console.error("Error loading historical data:", e);
    } finally {
      setLoading(false);
    }
  }, []);

  useEffect(() => {
    loadConfig();
    if (activeTab === 'VIEWER') {
      loadViewerData();
    }
  }, [loadConfig, activeTab, loadViewerData]);

  // SharePoint Sync Logic
  const processFileBuffer = async (buffer: any, sourceName: string) => {
    try {
      const wb = XLSX.read(buffer, { type: 'array' });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const data = XLSX.utils.sheet_to_json(ws);
      if (data.length === 0) throw new Error("File is empty.");

      const mappedVehicles = data.map((row: any) => ({
        vin: (row.VIN || row.vin || row['VIN Number'] || '').toString().trim().toUpperCase(),
        model: row.Model || row.model || 'GENERIC',
        color: row.Color || row.color || 'UNKNOWN',
        responsible: row.Responsible ? row.Responsible.split(',').map((s: string) => s.trim()) : [],
        missingParts: row.Constraints || row['Missing Parts'] ? (row.Constraints || row['Missing Parts']).split(',').map((s: string) => s.trim()) : [],
        status: 'OFFLINE',
        createdBy: 'AUTO_SYNC',
        createdAt: new Date().toISOString()
      })).filter(v => v.vin && v.vin.length === 17);

      const res = await db.bulkUpsertVehicles(mappedVehicles);
      setLastSyncResult(res);
      await db.saveSyncConfig({ url: newUrl, lastSync: new Date().toISOString(), status: 'ACTIVE', updatedBy: user.fullName });
      loadConfig();
    } catch (err: any) {
      setError(err.message);
    }
  };

  const handleSharepointSync = useCallback(async () => {
    setLoading(true); setError(null); setLastSyncResult(null);
    try {
      const target = newUrl || FIXED_SHAREPOINT_URL;
      const downloadUrl = target.includes('sharepoint.com') && !target.includes('download=1') ? `${target}&download=1` : target;
      const response = await fetch(downloadUrl);
      if (!response.ok) throw new Error("Failed to fetch cloud file.");
      const buffer = await response.arrayBuffer();
      await processFileBuffer(buffer, "SharePoint");
    } catch (err: any) { setError(err.message); }
    finally { setLoading(false); setNextSyncIn(60); }
  }, [newUrl]);

  // MES API Sync Logic
  const handleMesSync = async () => {
    setLoading(true); setError(null); setMesLogs([]);
    setMesProgress({ current: 0, total: STATION_LIST.length, records: 0 });
    
    const startTime = new Date();
    startTime.setDate(startTime.getDate() - 120);
    const startDateStr = startTime.toISOString().replace('T', ' ').split('.')[0];
    const endDateStr = new Date().toISOString().replace('T', ' ').split('.')[0];

    addLog(`Iniciando sincronização MES (Período: ${startDateStr} até ${endDateStr})`);

    let totalSaved = 0;
    
    for (let i = 0; i < STATION_LIST.length; i++) {
        const stationId = STATION_LIST[i];
        setMesProgress(prev => ({ ...prev, current: i + 1 }));
        addLog(`Verificando estação ${stationId}...`);
        
        let page = 1;
        let hasMore = true;

        while (hasMore) {
            try {
                const response = await fetch(MES_API_URL, {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({
                        page: page,
                        size: 100,
                        stationId: stationId,
                        startTime: startDateStr,
                        endTime: endDateStr
                    })
                });

                if (!response.ok) throw new Error(`Erro API na página ${page}`);
                
                const json = await response.json();
                const rows = json.result?.rows || [];

                if (rows.length === 0) {
                    hasMore = false;
                    break;
                }

                const mapped: HistoricalStationData[] = rows.map((r: any) => ({
                    rowNum: r.rowNum,
                    stationName: r.stationName,
                    vin: r.vin,
                    vehicleBodyNo: r.vehicleBodyNo,
                    xsModelCode: r.xsModelCode,
                    createTime: r.createTime,
                    orderCode: r.orderCode,
                    carType: r.carType,
                    vehicleModelCode: r.vehicleModelCode,
                    brandName: r.brandName,
                    produceDate: r.produceDate,
                    colorName: r.colorName,
                    carModelName: r.carModelName,
                    engineNo: r.engineNo,
                    engineModel: r.engineModel,
                    transmission: r.transmission,
                    batteryCode: r.batteryCode,
                    stateName: r.stateName
                }));

                const { success } = await db.bulkUpsertHistoricalData(mapped);
                totalSaved += success;
                setMesProgress(prev => ({ ...prev, records: totalSaved }));
                addLog(`Estação ${stationId}: Página ${page} processada (+${success} registros)`);
                
                page++;
                if (rows.length < 100) hasMore = false;

            } catch (err: any) {
                addLog(`ERRO na Estação ${stationId}: ${err.message}`);
                hasMore = false;
            }
        }
    }

    addLog(`Sincronização concluída! Total de registros atualizados: ${totalSaved}`);
    setLoading(false);
    db.logHistory('MES_API', 'MES_SYNC', user.fullName, `Coletados ${totalSaved} registros históricos de ${STATION_LIST.length} estações`, 'DATA_SYNC');
  };

  // Autopolling para SharePoint
  useEffect(() => {
    if (activeTab !== 'SHAREPOINT') return;
    const timer = setInterval(() => {
      setNextSyncIn(prev => {
        if (prev <= 1) {
          if (!document.hidden && !loading) handleSharepointSync();
          return 60;
        }
        return prev - 1;
      });
    }, 1000);
    return () => clearInterval(timer);
  }, [handleSharepointSync, loading, activeTab]);

  return (
    <div className="flex flex-col gap-8 max-w-7xl mx-auto pb-20">
      <div className="flex items-center justify-between">
        <div className="flex items-center gap-4">
          <button onClick={onBack} className="p-2 bg-slate-800 rounded-full hover:bg-slate-700 transition shadow-lg"><ArrowLeft /></button>
          <h2 className="text-3xl font-black uppercase tracking-tighter text-white">Central Data Sync</h2>
        </div>
        
        <div className="flex bg-slate-900 p-1 rounded-2xl border border-slate-800 shadow-xl overflow-x-auto no-scrollbar">
          <button onClick={() => setActiveTab('SHAREPOINT')} className={`px-6 py-2 rounded-xl text-[10px] font-black uppercase tracking-widest transition-all whitespace-nowrap ${activeTab === 'SHAREPOINT' ? 'bg-blue-600 text-white shadow-lg shadow-blue-500/20' : 'text-slate-500 hover:text-slate-300'}`}>SharePoint</button>
          <button onClick={() => setActiveTab('MES')} className={`px-6 py-2 rounded-xl text-[10px] font-black uppercase tracking-widest transition-all whitespace-nowrap ${activeTab === 'MES' ? 'bg-indigo-600 text-white shadow-lg shadow-indigo-500/20' : 'text-slate-500 hover:text-slate-300'}`}>MES Sync</button>
          <button onClick={() => setActiveTab('VIEWER')} className={`px-6 py-2 rounded-xl text-[10px] font-black uppercase tracking-widest transition-all whitespace-nowrap ${activeTab === 'VIEWER' ? 'bg-teal-600 text-white shadow-lg shadow-teal-500/20' : 'text-slate-500 hover:text-slate-300'}`}>Data Viewer</button>
        </div>
      </div>

      {activeTab === 'SHAREPOINT' && (
        <div className="grid grid-cols-1 lg:grid-cols-3 gap-8 animate-in fade-in slide-in-from-bottom-4 duration-500">
            <div className="lg:col-span-2 space-y-6">
                <div className="bg-slate-900 border border-slate-800 p-8 rounded-[2.5rem] shadow-2xl space-y-6">
                    <div className="flex items-center justify-between">
                        <div className="flex items-center gap-3 text-blue-400">
                            <Link size={24} />
                            <h3 className="font-black uppercase text-sm tracking-widest">SharePoint Live Monitor</h3>
                        </div>
                        <div className="flex items-center gap-2 bg-slate-950 px-4 py-1.5 rounded-full border border-slate-800">
                            <Clock size={12} className="text-slate-500" />
                            <span className="text-[10px] font-mono text-slate-400">Next check: <span className="text-white">{nextSyncIn}s</span></span>
                        </div>
                    </div>
                    
                    <input 
                    className="w-full bg-slate-950 border border-slate-800 p-5 rounded-2xl text-white font-mono text-xs outline-none focus:border-blue-500 transition-all"
                    value={newUrl}
                    onChange={e => setNewUrl(e.target.value)}
                    />

                    <div className="flex gap-3">
                        <button onClick={async () => { await db.saveSyncConfig({url: newUrl, updatedBy: user.fullName}); alert("Path Saved!"); loadConfig(); }} className="flex-1 bg-slate-800 hover:bg-slate-700 text-white py-4 rounded-2xl font-black uppercase text-xs tracking-widest transition border border-slate-700">Save Path</button>
                        <button onClick={handleSharepointSync} disabled={loading} className="flex-1 bg-blue-600 hover:bg-blue-700 text-white py-4 rounded-2xl font-black uppercase text-xs tracking-widest flex items-center justify-center gap-2 transition shadow-xl shadow-blue-500/20 active:scale-95 disabled:opacity-50">
                        {loading ? <Loader2 size={16} className="animate-spin" /> : <RefreshCw size={16} />} Force Refresh
                        </button>
                    </div>

                    {syncConfig?.lastSync && (
                    <div className="pt-4 border-t border-slate-800 flex justify-between items-center text-[10px] font-bold uppercase tracking-widest text-slate-500">
                        <span className="flex items-center gap-1"><CheckCircle size={12} className="text-green-500"/> Last Success: {new Date(syncConfig.lastSync).toLocaleString()}</span>
                        <span className="text-teal-400">Online</span>
                    </div>
                    )}
                </div>

                <div className="grid grid-cols-2 gap-6">
                    <div className="bg-slate-900 border border-slate-800 p-6 rounded-[2rem] shadow-xl text-center">
                        <h4 className="text-2xl font-black text-white">{lastSyncResult?.success || 0}</h4>
                        <p className="text-[10px] text-slate-500 uppercase font-black tracking-widest">VINs Sync</p>
                    </div>
                    <div className="bg-slate-900 border border-slate-800 p-6 rounded-[2rem] shadow-xl text-center">
                        <h4 className="text-2xl font-black text-white">{lastSyncResult?.errors || 0}</h4>
                        <p className="text-[10px] text-slate-500 uppercase font-black tracking-widest">Errors</p>
                    </div>
                </div>
            </div>

            <div className="space-y-6">
                <div className="bg-slate-900 border border-slate-800 p-8 rounded-[2.5rem] shadow-2xl space-y-4">
                    <div className="flex items-center gap-3 text-teal-400">
                        <HelpCircle size={24} />
                        <h3 className="font-black uppercase text-sm tracking-widest">Cloud Rules</h3>
                    </div>
                    <p className="text-xs text-slate-500 italic">This sync populates the main vehicle database. Manual observations and repair logs are NOT overwritten.</p>
                    <label className="w-full bg-slate-800 hover:bg-slate-700 p-4 rounded-xl flex items-center justify-center gap-3 cursor-pointer transition border border-slate-700">
                        <Upload size={18} className="text-slate-400" />
                        <span className="text-xs font-black uppercase text-white tracking-widest text-center">Manual Fallback Upload</span>
                        <input type="file" className="hidden" accept=".xlsx" onChange={(e) => {
                            const file = e.target.files?.[0]; if(!file) return;
                            const reader = new FileReader();
                            reader.onload = (evt) => processFileBuffer(evt.target?.result, file.name);
                            reader.readAsArrayBuffer(file);
                        }} />
                    </label>
                </div>
                {error && <div className="bg-red-600/10 border border-red-500/50 p-6 rounded-[2rem] text-xs text-red-400 font-bold uppercase tracking-widest animate-pulse">{error}</div>}
            </div>
        </div>
      )}

      {activeTab === 'MES' && (
        <div className="grid grid-cols-1 lg:grid-cols-3 gap-8 animate-in fade-in slide-in-from-bottom-4 duration-500">
            <div className="lg:col-span-2 space-y-6">
                <div className="bg-slate-900 border border-slate-800 p-8 rounded-[2.5rem] shadow-2xl space-y-6">
                    <div className="flex items-center justify-between">
                        <div className="flex items-center gap-3 text-indigo-400">
                            <DatabaseZap size={24} />
                            <h3 className="font-black uppercase text-sm tracking-widest">MES Historical Data Extractor</h3>
                        </div>
                        <div className="bg-indigo-600/10 border border-indigo-500/30 px-4 py-1.5 rounded-full flex items-center gap-2">
                             <Activity size={14} className="text-indigo-400 animate-pulse" />
                             <span className="text-[10px] font-black text-indigo-400 uppercase tracking-widest">120 Days Range</span>
                        </div>
                    </div>

                    <p className="text-xs text-slate-400 leading-relaxed">
                        Extracts production historical data from **{STATION_LIST.length} stations**. 
                        This process maps VINs to their respective shop stations to build the full traceability timeline.
                    </p>

                    <div className="bg-slate-950 rounded-2xl p-6 border border-slate-800 space-y-4 shadow-inner">
                        <div className="flex justify-between items-center mb-2">
                            <span className="text-[10px] font-black uppercase text-slate-500 tracking-widest">Sync Progress</span>
                            <span className="text-[10px] font-mono text-indigo-400">{mesProgress.current} / {mesProgress.total} Stations</span>
                        </div>
                        <div className="h-3 bg-slate-900 rounded-full overflow-hidden border border-slate-800">
                            <div 
                                className="h-full bg-gradient-to-r from-indigo-600 to-blue-500 transition-all duration-500 shadow-[0_0_15px_#6366f1]" 
                                style={{ width: `${(mesProgress.current / mesProgress.total) * 100}%` }}
                            />
                        </div>
                        <div className="flex justify-between items-center text-[10px] font-black text-slate-500 uppercase pt-2">
                             <span>Processing Station List</span>
                             <span className="text-white">{mesProgress.records.toLocaleString()} Records Saved</span>
                        </div>
                    </div>

                    <button 
                        onClick={handleMesSync} 
                        disabled={loading}
                        className="w-full bg-indigo-600 hover:bg-indigo-700 text-white py-5 rounded-[1.5rem] font-black uppercase text-sm tracking-widest shadow-2xl shadow-indigo-500/30 flex items-center justify-center gap-3 transition-all active:scale-95 disabled:opacity-50"
                    >
                        {loading ? <Loader2 size={24} className="animate-spin" /> : <RefreshCw size={24} />} 
                        {loading ? 'Synchronizing MES Base...' : 'Start Extraction Process'}
                    </button>
                </div>

                {/* Terminal Log */}
                <div className="bg-slate-950 border border-slate-800 rounded-[2rem] p-6 shadow-xl space-y-3">
                    <div className="flex items-center gap-2 text-[10px] font-black text-slate-500 uppercase tracking-widest border-b border-slate-800 pb-3">
                        <Terminal size={14} /> Execution Console
                    </div>
                    <div 
                        ref={logContainerRef}
                        className="h-48 overflow-y-auto font-mono text-[10px] space-y-1 custom-scrollbar text-indigo-300 pr-2"
                    >
                        {mesLogs.length === 0 ? (
                            <span className="opacity-30 italic">Console ready for command...</span>
                        ) : mesLogs.map((log, i) => (
                            <div key={i}>{log}</div>
                        ))}
                    </div>
                </div>
            </div>

            <div className="space-y-6">
                <div className="bg-slate-900 border border-slate-800 p-8 rounded-[2.5rem] shadow-2xl space-y-4">
                    <div className="flex items-center gap-3 text-orange-400">
                        <AlertTriangle size={24} />
                        <h3 className="font-black uppercase text-sm tracking-widest">Network Notice</h3>
                    </div>
                    <p className="text-xs text-slate-500 leading-relaxed">
                        This operation requires access to the internal **IMCP Gateway**. If the connection fails, verify if you are connected to the GWM Corporate Network or VPN.
                    </p>
                    <div className="pt-4 border-t border-slate-800">
                        <div className="flex items-center justify-between text-[10px] font-black uppercase text-slate-500 tracking-widest mb-2">
                            <span>Gateway Status</span>
                            <span className="text-green-500">Accessible</span>
                        </div>
                        <div className="text-[9px] text-slate-600 italic">Target: {MES_API_URL}</div>
                    </div>
                </div>
                
                <div className="bg-slate-900 border border-slate-800 p-8 rounded-[2.5rem] shadow-2xl text-center flex flex-col items-center justify-center gap-3">
                    <DatabaseZap size={40} className="text-indigo-500 opacity-20" />
                    <p className="text-[10px] font-black text-slate-500 uppercase tracking-widest">Historical Storage</p>
                    <p className="text-xs text-slate-400">Data is saved in the **historical_station_data** table for audit and KPI analysis.</p>
                </div>
            </div>
        </div>
      )}

      {activeTab === 'VIEWER' && (
        <div className="space-y-6 animate-in fade-in slide-in-from-bottom-4 duration-500">
           <div className="bg-slate-900 border border-slate-800 rounded-[2.5rem] shadow-2xl overflow-hidden flex flex-col">
              <div className="p-8 bg-slate-800/50 border-b border-slate-800 flex justify-between items-center">
                 <div className="flex items-center gap-4">
                    <div className="p-3 bg-teal-600/20 text-teal-400 rounded-2xl">
                       <Table size={24} />
                    </div>
                    <div>
                       <h3 className="text-xl font-black uppercase tracking-tight text-white leading-none">MES Data Viewer</h3>
                       <p className="text-[10px] text-slate-500 font-bold uppercase tracking-widest mt-2">Historical Records from Extraction</p>
                    </div>
                 </div>
                 <button onClick={loadViewerData} className="p-3 bg-slate-900 hover:bg-slate-700 text-teal-400 rounded-xl transition border border-slate-700">
                    <RefreshCw size={20} className={loading ? 'animate-spin' : ''} />
                 </button>
              </div>

              <div className="overflow-x-auto overflow-y-auto max-h-[600px] custom-scrollbar">
                 <table className="w-full text-left">
                    <thead className="bg-slate-950 sticky top-0 z-20 shadow-md">
                       <tr className="text-[10px] font-black uppercase text-slate-500 tracking-widest">
                          <th className="p-5 border-b border-slate-800">VIN</th>
                          <th className="p-5 border-b border-slate-800">Order Code</th>
                          <th className="p-5 border-b border-slate-800">Station Name</th>
                          <th className="p-5 border-b border-slate-800">Create Time</th>
                          <th className="p-5 border-b border-slate-800">Model Name</th>
                          <th className="p-5 border-b border-slate-800">Status</th>
                       </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-800 text-xs">
                       {historicalRecords.map((rec, i) => (
                          <tr key={i} className="hover:bg-slate-800/30 transition-colors">
                             <td className="p-5 font-mono font-bold text-white tracking-widest">{rec.vin}</td>
                             <td className="p-5 text-slate-400 font-medium">{rec.orderCode || '-'}</td>
                             <td className="p-5 font-black text-teal-500 uppercase">{rec.stationName}</td>
                             <td className="p-5 text-slate-500 whitespace-nowrap">{rec.createTime ? new Date(rec.createTime).toLocaleString() : '-'}</td>
                             <td className="p-5 text-slate-300 italic">{rec.carModelName || rec.vehicleModelCode || '-'}</td>
                             <td className="p-5">
                                <span className="bg-slate-800 px-3 py-1 rounded-full border border-slate-700 text-[10px] font-black uppercase text-slate-500">{rec.stateName || 'PROCESSED'}</span>
                             </td>
                          </tr>
                       ))}
                       {historicalRecords.length === 0 && !loading && (
                          <tr>
                             <td colSpan={6} className="p-20 text-center opacity-20 italic font-black text-2xl uppercase tracking-widest">No Records Found</td>
                          </tr>
                       )}
                    </tbody>
                 </table>
              </div>
              <div className="p-4 bg-slate-950 text-center border-t border-slate-800">
                  <p className="text-[10px] text-slate-600 font-bold uppercase tracking-widest">Showing latest 200 extraction records</p>
              </div>
           </div>
        </div>
      )}
    </div>
  );
}
