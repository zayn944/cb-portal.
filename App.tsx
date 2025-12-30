
import React, { useState, useEffect, useCallback, useRef } from 'react';
import { 
  ShieldCheck, HardDrive, Wifi, RefreshCw, Zap, X, Terminal, 
  Building2, Calendar, Tag, CreditCard, Plane, Mail as MailIcon, 
  Settings as SettingsIcon, Cloud, ShieldAlert, Clock, Fingerprint, Activity,
  ArrowRightLeft,
  CheckCircle2,
  AlertTriangle,
  Info,
  ChevronRight,
  ShieldOff,
  LockOpen
} from 'lucide-react';
import { DropZone } from './components/DropZone';
import { ResultTable } from './components/ResultTable';
import { DashboardStats } from './components/DashboardStats';
import { StatusBubble } from './components/StatusBubble';
import { HistorySidebar } from './components/HistorySidebar';
import { HistoryArchive } from './components/HistoryArchive';
import { parseFile, normalizeData, parseOpayoData, parsePenairData } from './utils/excel';
import { findAnomalies, crossReferenceOpayo, crossReferencePenair } from './utils/comparator';
import { 
  saveReport, getSavedReports, deleteReport, renameReport, clearAllReports, 
  getCloudConfig, subscribeToChanges, restoreReport, getEmailConfig, saveEmailConfig 
} from './services/storageService';
import { fetchDriveFile, getDriveConfig, saveDriveConfig } from './services/googleDriveService';
import { DisputeRecord, SavedReport, DriveConfig, EmailConfig } from './types';

const PORTAL_ACCESS_KEY = "admin123"; 

type AuthStep = 'password' | 'email' | 'mfa';
type ViewMode = 'analysis' | 'archive';

function App() {
  const [isAuthenticated, setIsAuthenticated] = useState<boolean>(false);
  const [authStep, setAuthStep] = useState<AuthStep>('password');
  const [passwordInput, setPasswordInput] = useState("");
  const [emailInput, setEmailInput] = useState("");
  const [mfaInput, setMfaInput] = useState("");
  const [generatedCode, setGeneratedCode] = useState("");
  const [showVirtualInbox, setShowVirtualInbox] = useState(false);
  const [emailStatus, setEmailStatus] = useState<'idle' | 'sending' | 'success' | 'error'>('idle');
  const [authError, setAuthError] = useState(false);
  const [isSendingCode, setIsSendingCode] = useState(false);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [canBypass, setCanBypass] = useState(false);

  const [viewMode, setViewMode] = useState<ViewMode>('analysis');
  const [baseFile, setBaseFile] = useState<File | null>(null);
  const [newFile, setNewFile] = useState<File | null>(null);
  const [opayoFile, setOpayoFile] = useState<File | null>(null); 
  const [penairFile, setPenairFile] = useState<File | null>(null);
  const [isProcessing, setIsProcessing] = useState(false);
  const [anomalies, setAnomalies] = useState<DisputeRecord[]>([]);
  const [hasCompared, setHasCompared] = useState(false);
  const [showNoChange, setShowNoChange] = useState(false);
  const [showSwapNotice, setShowSwapNotice] = useState(false);
  
  const [isSidebarOpen, setIsSidebarOpen] = useState(false);
  const [savedReports, setSavedReports] = useState<SavedReport[]>([]);
  const [currentReportId, setCurrentReportId] = useState<string | null>(null);
  const [isCloudSync, setIsCloudSync] = useState(false);

  const [selectedRecord, setSelectedRecord] = useState<DisputeRecord | null>(null);

  const [driveConfig, setDriveConfig] = useState<DriveConfig>(getDriveConfig());
  const [emailConfig, setEmailConfig] = useState<EmailConfig>(getEmailConfig());
  const [showSyncSettings, setShowSyncSettings] = useState(false);
  const [settingsTab, setSettingsTab] = useState<'cloud' | 'security'>('cloud');
  const [isSyncing, setIsSyncing] = useState<{ [key: string]: boolean }>({});
  const [lastSyncTime, setLastSyncTime] = useState<string>('Never');

  const pollingRef = useRef<boolean>(false);

  const loadHistory = useCallback(async () => {
    const reports = await getSavedReports(true);
    setSavedReports(reports);
    const config = getCloudConfig();
    setIsCloudSync(!!(config && config.url && config.key));
  }, []);

  useEffect(() => {
    const session = localStorage.getItem('portal_session');
    if (session === btoa(PORTAL_ACCESS_KEY)) {
      setIsAuthenticated(true);
    }
    loadHistory();
  }, [loadHistory]);

  const handleLoginSuccess = () => {
    localStorage.setItem('portal_session', btoa(PORTAL_ACCESS_KEY));
    setIsAuthenticated(true);
    setErrorMessage(null);
  };

  const handleEmailSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setErrorMessage(null);
    setCanBypass(false);

    if (!emailInput.includes('@')) {
      setErrorMessage("Please enter a valid company email address.");
      return;
    }

    // Safety check: if config is completely empty, don't even try to fetch
    if (!emailConfig.publicKey || !emailConfig.serviceId || !emailConfig.templateId) {
      setErrorMessage("Email configuration is missing. You can enter via Management Bypass or fix credentials in System Setup.");
      setCanBypass(true);
      return;
    }

    setIsSendingCode(true);
    const code = Math.floor(100000 + Math.random() * 900000).toString();
    
    try {
      setEmailStatus('sending');
      const resp = await fetch('https://api.emailjs.com/api/v1.0/email/send', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          service_id: emailConfig.serviceId,
          template_id: emailConfig.templateId,
          user_id: emailConfig.publicKey,
          template_params: { 
            to_email: emailInput, 
            code: code, 
            timestamp: new Date().toLocaleString() 
          }
        })
      });
      
      setIsSendingCode(false);

      if (resp.ok) { 
        setEmailStatus('success'); 
        setGeneratedCode(code);
        setAuthStep('mfa');
        setShowVirtualInbox(true);
      } else {
        const errText = await resp.text();
        setEmailStatus('error'); 
        setErrorMessage(`Email Service Error: ${errText || resp.statusText}. Please check your Public Key in System Setup.`);
        setCanBypass(true); // Allow bypass on failure
      }
    } catch (e: any) { 
      setIsSendingCode(false);
      setEmailStatus('error'); 
      setErrorMessage(`Network Error: ${e.message}. The portal cannot reach the email dispatch server.`);
      setCanBypass(true); // Allow bypass on network error
    }
  };

  const performAnalysis = async (master: File, batch: File, opayo: File | null, penair: File | null) => {
    setIsProcessing(true); setHasCompared(false); setShowNoChange(false);
    try {
      const [baseRaw, newRaw] = await Promise.all([parseFile(master), parseFile(batch)]);
      const baseRecords = normalizeData(baseRaw);
      const newRecords = normalizeData(newRaw);
      let foundAnomalies = findAnomalies(baseRecords, newRecords);
      if (opayo) {
        const opayoRaw = await parseFile(opayo);
        foundAnomalies = crossReferenceOpayo(foundAnomalies, parseOpayoData(opayoRaw));
        if (penair) {
          const penairRaw = await parseFile(penair);
          foundAnomalies = crossReferencePenair(foundAnomalies, parsePenairData(penairRaw));
        }
      }
      setAnomalies(foundAnomalies); setHasCompared(true);
      
      if (foundAnomalies.length === 0) {
        setShowNoChange(true);
      } else {
        await saveReport(`Auto Scanner: ${batch.name}`, master.name, batch.name, foundAnomalies, null);
        loadHistory();
      }

      setTimeout(() => {
        setBaseFile(batch);
        setNewFile(null);
        setShowSwapNotice(true);
        setTimeout(() => setShowSwapNotice(false), 3000);
      }, 500);

    } catch (error) { 
      console.error("Analysis Error:", error); 
    } finally { 
      setIsProcessing(false); 
    }
  };

  const pollCloudFiles = useCallback(async () => {
    if (!driveConfig.autoSync || !isAuthenticated || pollingRef.current) return;
    pollingRef.current = true;

    try {
      let updatedFiles: { base?: File, batch?: File, opayo?: File } = {};
      let hasNewChanges = false;

      if (driveConfig.baseFileId) {
        setIsSyncing(prev => ({ ...prev, base: true }));
        try {
          const result = await fetchDriveFile(driveConfig.baseFileId, 'Master_Live.xlsx');
          if (result && result.timestamp !== driveConfig.lastBaseTimestamp) {
            updatedFiles.base = result.file;
            setBaseFile(result.file);
            hasNewChanges = true;
            setDriveConfig(prev => {
              const next = { ...prev, lastBaseTimestamp: result.timestamp };
              saveDriveConfig(next);
              return next;
            });
          }
        } catch (e) { console.warn("Master sync failed", e); }
        setIsSyncing(prev => ({ ...prev, base: false }));
      }

      if (driveConfig.batchBridgeUrl) {
        setIsSyncing(prev => ({ ...prev, batch: true }));
        try {
          const result = await fetchDriveFile(driveConfig.batchBridgeUrl, 'Batch_Live.xlsx');
          if (result && result.timestamp !== driveConfig.lastBatchTimestamp) {
            updatedFiles.batch = result.file;
            setNewFile(result.file);
            hasNewChanges = true;
            setDriveConfig(prev => {
              const next = { ...prev, lastBatchTimestamp: result.timestamp };
              saveDriveConfig(next);
              return next;
            });
          }
        } catch (e) { console.warn("Batch sync failed", e); }
        setIsSyncing(prev => ({ ...prev, batch: false }));
      }

      if (driveConfig.opayoBridgeUrl) {
        setIsSyncing(prev => ({ ...prev, opayo: true }));
        try {
          const result = await fetchDriveFile(driveConfig.opayoBridgeUrl, 'Opayo_Live.xlsx');
          if (result && result.timestamp !== driveConfig.lastOpayoTimestamp) {
            updatedFiles.opayo = result.file;
            setOpayoFile(result.file);
            hasNewChanges = true;
            setDriveConfig(prev => {
              const next = { ...prev, lastOpayoTimestamp: result.timestamp };
              saveDriveConfig(next);
              return next;
            });
          }
        } catch (e) { console.warn("Opayo sync failed", e); }
        setIsSyncing(prev => ({ ...prev, opayo: false }));
      }

      setLastSyncTime(new Date().toLocaleTimeString());

      if (hasNewChanges && driveConfig.autoProcess) {
        const activeMaster = updatedFiles.base || baseFile;
        const activeBatch = updatedFiles.batch || newFile;
        if (activeMaster && activeBatch) {
          performAnalysis(activeMaster, activeBatch, updatedFiles.opayo || opayoFile, penairFile);
        }
      }
    } finally {
      pollingRef.current = false;
    }
  }, [driveConfig, isAuthenticated, baseFile, newFile, opayoFile, penairFile]);

  useEffect(() => {
    if (!isAuthenticated) return;
    const interval = setInterval(pollCloudFiles, 60000); 
    pollCloudFiles();
    return () => clearInterval(interval);
  }, [pollCloudFiles, isAuthenticated]);

  if (!isAuthenticated) {
    return (
      <div className="min-h-screen bg-slate-900 flex items-center justify-center p-4 relative overflow-hidden text-slate-900">
        {showVirtualInbox && generatedCode && (
          <div className="fixed top-8 right-8 z-[100] w-80 glass-panel rounded-2xl p-6 shadow-2xl border border-indigo-500/30 animate-bounce-in">
            <div className="flex items-center justify-between mb-4">
               <div className="flex items-center gap-2 text-indigo-600">
                 <Terminal size={18} />
                 <span className="text-[10px] font-black uppercase tracking-widest">Security Terminal</span>
               </div>
               <button onClick={() => setShowVirtualInbox(false)} className="text-slate-400 hover:text-slate-900"><X size={16}/></button>
            </div>
            <div className="bg-slate-900 rounded-xl p-4 font-mono text-[10px] space-y-2 mb-4 text-emerald-400">
               <p className="text-white">&gt; Status: MFA_DISPATCH</p>
               <p className="text-indigo-400">&gt; Target: {emailInput}</p>
            </div>
            <div className="bg-indigo-50 border border-indigo-100 rounded-xl p-4 text-center">
               <p className="text-2xl font-black text-indigo-600 tracking-[0.2em]">{generatedCode}</p>
            </div>
          </div>
        )}

        <div className="bg-white p-10 rounded-[2.5rem] shadow-2xl border border-slate-100 w-full max-w-md animate-bounce-in">
          <div className="flex justify-center mb-8">
            <div className="bg-indigo-600 p-4 rounded-3xl shadow-xl">
              {authStep === 'password' ? <ShieldCheck className="text-white" size={32} /> : <Fingerprint className="text-white" size={32} />}
            </div>
          </div>
          <h1 className="text-3xl font-black text-slate-900 mb-2 text-center uppercase tracking-tight">Access Portal</h1>
          <div className="space-y-6">
            {errorMessage && (
              <div className="bg-red-50 border border-red-100 text-red-600 p-5 rounded-2xl text-[10px] font-black uppercase tracking-widest flex flex-col gap-3 animate-fade-in">
                <div className="flex items-center gap-3">
                  <AlertTriangle size={16} className="shrink-0" />
                  <span>{errorMessage}</span>
                </div>
                {canBypass && (
                  <button onClick={handleLoginSuccess} className="mt-2 py-3 bg-red-600 text-white rounded-xl flex items-center justify-center gap-2 hover:bg-red-700 transition-all shadow-lg">
                    <LockOpen size={14} /> Skip MFA & Entry via Bypass
                  </button>
                )}
              </div>
            )}

            {authStep === 'password' && (
              <div className="space-y-6">
                <div className="space-y-2">
                  <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest ml-1">Portal Authentication</label>
                  <input type="password" placeholder="Master Key" className={`w-full p-5 bg-slate-50 border ${authError ? 'border-red-500' : 'border-slate-200'} rounded-2xl font-mono text-center text-lg outline-none focus:border-indigo-500 transition-all text-slate-900`} value={passwordInput} onChange={(e) => { setPasswordInput(e.target.value); setAuthError(false); }} />
                </div>
                <button onClick={() => { if (passwordInput === PORTAL_ACCESS_KEY) { setAuthStep('email'); setAuthError(false); setErrorMessage(null); } else { setAuthError(true); setErrorMessage("Invalid Master Key"); } }} className="w-full py-5 bg-indigo-600 text-white rounded-2xl font-black uppercase tracking-widest text-xs hover:bg-indigo-700 shadow-xl transition-all">Verify Key</button>
                <button onClick={() => { if(passwordInput === PORTAL_ACCESS_KEY) { setShowSyncSettings(true); } else { setAuthError(true); setErrorMessage("Enter Master Key to access system settings."); } }} className="w-full py-4 bg-slate-50 text-slate-400 hover:text-indigo-600 border border-slate-100 rounded-2xl text-[10px] font-black uppercase tracking-widest flex items-center justify-center gap-2 transition-all">
                  <SettingsIcon size={14} /> System Setup & Bypass
                </button>
              </div>
            )}

            {authStep === 'email' && (
              <div className="space-y-6">
                <div className="p-4 bg-indigo-50/50 rounded-2xl border border-indigo-100 mb-2">
                   <div className="flex items-center gap-2 text-indigo-700 mb-1">
                      {emailConfig.enabled ? <ShieldCheck size={14}/> : <ShieldOff size={14}/>}
                      <span className="text-[10px] font-black uppercase tracking-widest">MFA Status</span>
                   </div>
                   <p className="text-[10px] font-bold text-indigo-500 leading-tight">
                     {emailConfig.enabled ? "Secure Email Dispatch Active" : "Security Service Disabled. Use direct dashboard entry."}
                   </p>
                </div>

                {emailConfig.enabled ? (
                  <form onSubmit={handleEmailSubmit} className="space-y-6">
                    <input type="email" placeholder="name@company.com" className="w-full p-5 bg-slate-50 border border-slate-200 rounded-2xl font-bold text-center text-sm outline-none focus:border-indigo-500 transition-all text-slate-900" value={emailInput} onChange={(e) => setEmailInput(e.target.value)} required />
                    <div className="flex gap-4">
                      <button type="button" onClick={() => setAuthStep('password')} className="flex-1 py-5 border-2 border-slate-100 text-slate-400 rounded-2xl font-black uppercase tracking-widest text-[10px] hover:bg-slate-50 transition-all">Back</button>
                      <button type="submit" disabled={isSendingCode} className="flex-[2] py-5 bg-indigo-600 text-white rounded-2xl font-black uppercase tracking-widest text-xs hover:bg-indigo-700 shadow-xl transition-all flex items-center justify-center gap-3">
                        {isSendingCode ? <RefreshCw className="animate-spin" size={18} /> : <>Send Code <Zap size={14}/></>}
                      </button>
                    </div>
                    {errorMessage && canBypass && (
                       <p className="text-[9px] text-center text-slate-400 font-bold uppercase tracking-widest">Email Setup Required? Fix it in System Setup above.</p>
                    )}
                  </form>
                ) : (
                  <div className="space-y-4">
                    <button onClick={handleLoginSuccess} className="w-full py-5 bg-emerald-600 text-white rounded-2xl font-black uppercase tracking-widest text-xs hover:bg-emerald-700 shadow-xl transition-all flex items-center justify-center gap-3">
                      Enter Dashboard Directly <ChevronRight size={18}/>
                    </button>
                    <button onClick={() => setAuthStep('password')} className="w-full py-4 text-slate-400 hover:text-slate-600 text-[10px] font-black uppercase tracking-widest">Cancel Login</button>
                  </div>
                )}
              </div>
            )}

            {authStep === 'mfa' && (
              <form onSubmit={(e) => { e.preventDefault(); if (mfaInput === generatedCode) { handleLoginSuccess(); } else { setAuthError(true); setErrorMessage("Incorrect MFA code entered."); } }} className="space-y-6">
                <input type="text" placeholder="000000" className={`w-full p-5 bg-slate-50 border ${authError ? 'border-red-500' : 'border-slate-200'} rounded-2xl font-black text-center text-2xl tracking-[0.5em] outline-none focus:border-indigo-500 transition-all text-slate-900`} value={mfaInput} onChange={(e) => setMfaInput(e.target.value.replace(/[^0-9]/g, '').slice(0,6))} required />
                <div className="flex gap-4">
                  <button type="button" onClick={() => setAuthStep('email')} className="flex-1 py-5 border-2 border-slate-100 text-slate-400 rounded-2xl font-black uppercase tracking-widest text-[10px] hover:bg-slate-50 transition-all">Resend</button>
                  <button type="submit" className="flex-[2] py-5 bg-indigo-600 text-white rounded-2xl font-black uppercase tracking-widest text-xs hover:bg-indigo-700 shadow-xl transition-all">Login</button>
                </div>
              </form>
            )}
          </div>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-slate-50 flex overflow-hidden">
      <HistorySidebar 
        isOpen={isSidebarOpen} toggleSidebar={() => setIsSidebarOpen(!isSidebarOpen)} reports={savedReports} currentReportId={currentReportId}
        onLoad={(report) => { setAnomalies(report.anomalies); setCurrentReportId(report.id); setHasCompared(true); setViewMode('analysis'); setIsSidebarOpen(false); }}
        onDelete={async (id) => { await deleteReport(id); loadHistory(); }}
        onRestoreReport={async (id) => { await restoreReport(id); loadHistory(); }}
        onRename={async (id, name) => { await renameReport(id, name); loadHistory(); }}
        onClearAll={async () => { if(confirm("Clear history?")) { await clearAllReports(); loadHistory(); } }}
        onLogout={() => { localStorage.removeItem('portal_session'); setIsAuthenticated(false); setAuthStep('password'); setPasswordInput(""); setErrorMessage(null); setCanBypass(false); }}
        onOpenArchive={() => setViewMode('archive')}
      />

      <div className="flex-1 ml-20 flex flex-col h-screen overflow-y-auto">
        {viewMode === 'archive' ? (
          <HistoryArchive reports={savedReports} isCloudActive={!!getCloudConfig()} onCardClick={(rec) => setSelectedRecord(rec)} />
        ) : (
          <div className="p-10 max-w-7xl mx-auto w-full space-y-10 pb-20">
            <header className="flex justify-between items-center mb-12">
              <div className="flex items-center gap-6">
                <div className="w-14 h-14 bg-indigo-600 rounded-2xl flex items-center justify-center text-white shadow-xl shadow-indigo-100">
                  <ShieldCheck size={32} />
                </div>
                <div>
                  <div className="flex items-center gap-3">
                    <h1 className="text-3xl font-black text-slate-900 tracking-tight uppercase leading-none">Dispute Delta <span className="text-indigo-600 italic">Portal</span></h1>
                  </div>
                  <div className="flex items-center gap-4 mt-2">
                    <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest">Watcher Status:</span>
                    <div className="flex items-center gap-1.5 px-3 py-1 bg-indigo-50 rounded-lg border border-indigo-100">
                       <Cloud size={12} className="text-indigo-600" />
                       <span className="text-[10px] font-black text-indigo-700 uppercase tracking-widest">Active</span>
                    </div>
                    <div className="flex items-center gap-1.5 px-3 py-1 bg-emerald-50 rounded-lg border border-emerald-100">
                       <Zap size={12} className="text-emerald-600" />
                       <span className="text-[10px] font-black text-emerald-700 uppercase tracking-widest">Autopilot</span>
                    </div>
                  </div>
                </div>
              </div>

              <div className="flex items-center gap-3">
                <div className="flex items-center gap-2.5 px-6 py-3 bg-emerald-50 text-emerald-700 border border-emerald-200 rounded-2xl shadow-sm">
                   <Wifi size={16} className="animate-pulse" />
                   <span className="text-[11px] font-black uppercase tracking-[0.15em]">Connected Live</span>
                </div>
                <button onClick={() => setShowSyncSettings(true)} className="p-4 bg-white border border-slate-200 rounded-2xl text-slate-400 hover:text-indigo-600 hover:border-indigo-200 shadow-sm transition-all"><SettingsIcon size={20} /></button>
              </div>
            </header>

            {showSwapNotice && (
              <div className="bg-indigo-600 text-white p-6 rounded-[2rem] flex items-center justify-between shadow-2xl shadow-indigo-200 animate-bounce-in">
                <div className="flex items-center gap-4">
                  <div className="p-3 bg-white/20 rounded-xl"><ArrowRightLeft size={24} /></div>
                  <div>
                    <p className="text-[10px] font-black uppercase tracking-widest opacity-80">Cycle Rotation Complete</p>
                    <h3 className="text-lg font-black tracking-tight">Latest Batch Promoted to Master Database</h3>
                  </div>
                </div>
                <CheckCircle2 size={32} className="opacity-40" />
              </div>
            )}

            <DashboardStats data={anomalies} />

            <div className="pt-10 border-t border-slate-200/60">
               <div className="flex items-center gap-3 mb-8 text-slate-400">
                  <HardDrive size={18} />
                  <h2 className="text-[11px] font-black uppercase tracking-[0.25em]">Automatic Data Enrichment</h2>
               </div>
               
               <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-8">
                <DropZone label="Master Database" file={baseFile} onFileSelect={setBaseFile} isDriveSynced={!!driveConfig.baseFileId} isSyncing={isSyncing.base} onOpenSettings={() => setShowSyncSettings(true)} />
                <DropZone label="New Chargebacks" file={newFile} onFileSelect={setNewFile} isDriveSynced={!!driveConfig.batchBridgeUrl} isSyncing={isSyncing.batch} onOpenSettings={() => setShowSyncSettings(true)} />
                <DropZone label="Opayo Bridge" file={opayoFile} onFileSelect={setOpayoFile} isSecondary isDriveSynced={!!driveConfig.opayoBridgeUrl} isSyncing={isSyncing.opayo} onOpenSettings={() => setShowSyncSettings(true)} />
                <DropZone label="Penair Hub" file={penairFile} onFileSelect={setPenairFile} isSecondary />
              </div>
            </div>

            <div className="flex justify-center pt-8">
              <button disabled={!baseFile || !newFile || isProcessing} onClick={() => performAnalysis(baseFile!, newFile!, opayoFile, penairFile)} className="group relative px-20 py-6 bg-slate-900 text-white rounded-[2rem] font-black text-[10px] uppercase tracking-[0.3em] shadow-2xl hover:bg-indigo-600 disabled:opacity-30 transition-all active:scale-95 flex items-center gap-4">
                {isProcessing ? <RefreshCw className="animate-spin" size={18} /> : <><Zap size={18} className="text-indigo-400" /> Initiate Delta Scan</>}
              </button>
            </div>

            {hasCompared && (
              <div className="animate-fade-in space-y-8 mt-12">
                {anomalies.length > 0 ? <ResultTable data={anomalies} onCaseRefClick={(rec) => setSelectedRecord(rec)} /> : <div className="bg-white rounded-[2rem] p-12 text-center border border-slate-100 shadow-xl"><p className="text-slate-400 font-black uppercase tracking-widest text-xs italic">No discrepancies found in current batch</p></div>}
              </div>
            )}
            <StatusBubble show={showNoChange} onDismiss={() => setShowNoChange(false)} />
          </div>
        )}
      </div>

      {showSyncSettings && (
        <div className="fixed inset-0 z-[200] flex items-center justify-center bg-slate-900/10 backdrop-blur-md animate-fade-in" onClick={() => setShowSyncSettings(false)}>
           <div className="w-full max-w-2xl bg-white rounded-[2.5rem] p-0 shadow-2xl border border-white animate-bounce-in overflow-hidden" onClick={e => e.stopPropagation()}>
              <div className="flex bg-slate-50 border-b border-slate-100">
                <button onClick={() => setSettingsTab('cloud')} className={`flex-1 py-5 text-[11px] font-black uppercase tracking-[0.2em] transition-all flex items-center justify-center gap-2 ${settingsTab === 'cloud' ? 'bg-white text-indigo-600 border-b-2 border-indigo-600' : 'text-slate-400 hover:text-slate-600'}`}><Cloud size={16} /> Cloud Folder Sync</button>
                <button onClick={() => setSettingsTab('security')} className={`flex-1 py-5 text-[11px] font-black uppercase tracking-[0.2em] transition-all flex items-center justify-center gap-2 ${settingsTab === 'security' ? 'bg-white text-indigo-600 border-b-2 border-indigo-600' : 'text-slate-400 hover:text-slate-600'}`}><ShieldAlert size={16} /> Security & MFA</button>
              </div>

              <div className="p-10 space-y-8">
                 {settingsTab === 'cloud' ? (
                   <div className="space-y-6 animate-fade-in">
                      <div className="grid grid-cols-2 gap-4">
                        <div className="col-span-2">
                          <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest block mb-2">Master Spreadsheet URL / Bridge</label>
                          <input type="text" value={driveConfig.baseFileId} onChange={e => setDriveConfig(prev => ({ ...prev, baseFileId: e.target.value }))} placeholder="Paste Bridge URL or Google Sheet Export" className="w-full px-5 py-3.5 bg-slate-50 border border-slate-200 rounded-2xl font-bold text-sm outline-none focus:border-indigo-600 focus:bg-white transition-all text-slate-900"/>
                        </div>
                        <div>
                          <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest block mb-2">Batch Folder Bridge</label>
                          <input type="text" value={driveConfig.batchBridgeUrl} onChange={e => setDriveConfig(prev => ({ ...prev, batchBridgeUrl: e.target.value }))} placeholder="Paste Bridge URL" className="w-full px-5 py-3.5 bg-slate-50 border border-slate-200 rounded-2xl font-bold text-sm outline-none focus:border-indigo-600 focus:bg-white transition-all text-slate-900"/>
                        </div>
                        <div>
                          <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest block mb-2">Opayo Folder Bridge</label>
                          <input type="text" value={driveConfig.opayoBridgeUrl} onChange={e => setDriveConfig(prev => ({ ...prev, opayoBridgeUrl: e.target.value }))} placeholder="Paste Bridge URL" className="w-full px-5 py-3.5 bg-slate-50 border border-slate-200 rounded-2xl font-bold text-sm outline-none focus:border-indigo-600 focus:bg-white transition-all text-slate-900"/>
                        </div>
                      </div>

                      <div className="space-y-3">
                         <div className="bg-indigo-50/50 p-5 rounded-2xl border border-indigo-100 flex items-center justify-between">
                            <div><p className="text-xs font-black text-indigo-700 uppercase tracking-tight">Background Polling</p><p className="text-[10px] text-indigo-500 font-medium">Watch for cloud updates every 60s</p></div>
                            <button onClick={() => setDriveConfig(prev => ({ ...prev, autoSync: !prev.autoSync }))} className={`w-14 h-8 rounded-full relative transition-all ${driveConfig.autoSync ? 'bg-indigo-600' : 'bg-slate-300'}`}><div className={`absolute top-1 w-6 h-6 bg-white rounded-full transition-all ${driveConfig.autoSync ? 'left-7' : 'left-1'}`} /></button>
                         </div>
                         <div className="bg-emerald-50/50 p-5 rounded-2xl border border-emerald-100 flex items-center justify-between">
                            <div><p className="text-xs font-black text-emerald-700 uppercase tracking-tight">Zero-Touch Analysis</p><p className="text-[10px] text-emerald-500 font-medium">Auto-compare when files are detected land</p></div>
                            <button onClick={() => setDriveConfig(prev => ({ ...prev, autoProcess: !prev.autoProcess }))} className={`w-14 h-8 rounded-full relative transition-all ${driveConfig.autoProcess ? 'bg-emerald-600' : 'bg-slate-300'}`}><div className={`absolute top-1 w-6 h-6 bg-white rounded-full transition-all ${driveConfig.autoProcess ? 'left-7' : 'left-1'}`} /></button>
                         </div>
                      </div>
                   </div>
                 ) : (
                   <div className="space-y-6 animate-fade-in">
                      <div className="bg-slate-50 rounded-2xl p-6 border border-slate-100 flex items-center gap-4 mb-4">
                         <div className="w-12 h-12 bg-indigo-600 rounded-xl flex items-center justify-center text-white"><MailIcon size={24}/></div>
                         <div><h3 className="text-sm font-black text-slate-900 uppercase">EmailJS Credentials</h3><p className="text-[10px] text-slate-500 font-medium">Enable real production MFA via email.</p></div>
                      </div>
                      <div className="space-y-4">
                         <div><label className="text-[10px] font-black text-slate-400 uppercase tracking-widest block mb-2">Service ID</label><input type="text" value={emailConfig.serviceId} onChange={e => setEmailConfig(prev => ({ ...prev, serviceId: e.target.value }))} placeholder="service_xxxxxx" className="w-full px-5 py-3.5 bg-slate-50 border border-slate-200 rounded-2xl font-bold text-sm outline-none focus:border-indigo-600 focus:bg-white transition-all text-slate-900"/></div>
                         <div><label className="text-[10px] font-black text-slate-400 uppercase tracking-widest block mb-2">Template ID</label><input type="text" value={emailConfig.templateId} onChange={e => setEmailConfig(prev => ({ ...prev, templateId: e.target.value }))} placeholder="template_xxxxxx" className="w-full px-5 py-3.5 bg-slate-50 border border-slate-200 rounded-2xl font-bold text-sm outline-none focus:border-indigo-600 focus:bg-white transition-all text-slate-900"/></div>
                         <div><label className="text-[10px] font-black text-slate-400 uppercase tracking-widest block mb-2">Public Key</label><input type="password" value={emailConfig.publicKey} onChange={e => setEmailConfig(prev => ({ ...prev, publicKey: e.target.value }))} placeholder="user_xxxxxx" className="w-full px-5 py-3.5 bg-slate-50 border border-slate-200 rounded-2xl font-bold text-sm outline-none focus:border-indigo-600 focus:bg-white transition-all text-slate-900"/></div>
                      </div>
                      <div className="bg-indigo-50/50 p-5 rounded-2xl border border-indigo-100 flex items-center justify-between">
                         <div><p className="text-xs font-black text-indigo-700 uppercase tracking-tight">Enable Live MFA</p><p className="text-[10px] text-indigo-500 font-medium">Send codes to verified user emails</p></div>
                         <button onClick={() => setEmailConfig(prev => ({ ...prev, enabled: !prev.enabled }))} className={`w-14 h-8 rounded-full relative transition-all ${emailConfig.enabled ? 'bg-indigo-600' : 'bg-slate-300'}`}><div className={`absolute top-1 w-6 h-6 bg-white rounded-full transition-all ${emailConfig.enabled ? 'left-7' : 'left-1'}`} /></button>
                      </div>
                   </div>
                 )}
                 <div className="flex gap-4 pt-4">
                    <button onClick={() => setShowSyncSettings(false)} className="flex-1 py-4 border-2 border-slate-100 text-slate-400 rounded-2xl font-black text-xs uppercase tracking-widest hover:bg-slate-50 transition-all">Cancel</button>
                    <button onClick={() => { saveDriveConfig(driveConfig); saveEmailConfig(emailConfig); setEmailConfig({ ...emailConfig }); setShowSyncSettings(false); pollCloudFiles(); }} className="flex-[2] py-4 bg-indigo-600 text-white rounded-2xl font-black text-xs uppercase tracking-widest hover:bg-indigo-700 shadow-xl transition-all flex items-center justify-center gap-3 text-white">Apply System Config <Zap size={18} /></button>
                 </div>
              </div>
           </div>
        </div>
      )}

      {selectedRecord && (
        <div className="fixed inset-0 z-[110] flex items-center justify-center p-4 bg-slate-900/60 backdrop-blur-md animate-fade-in" onClick={() => setSelectedRecord(null)}>
          <div className="w-full max-w-2xl bg-white rounded-[2.5rem] shadow-2xl border border-white overflow-hidden animate-bounce-in" onClick={(e) => e.stopPropagation()}>
            <div className="p-8 border-b border-slate-100 flex justify-between items-start">
              <div className="flex items-center gap-4">
                <div className="bg-indigo-600 p-3 rounded-2xl shadow-xl"><Building2 className="text-white" size={24} /></div>
                <div><span className="text-[10px] font-black text-indigo-500 uppercase tracking-widest">Global Record Detailed File</span><h2 className="text-2xl font-black text-slate-900 tracking-tight">{selectedRecord.merchant}</h2></div>
              </div>
              <button onClick={() => setSelectedRecord(null)} className="p-3 text-slate-400 hover:text-slate-900 bg-slate-50 rounded-xl"><X size={24} /></button>
            </div>
            <div className="p-8 space-y-6 max-h-[70vh] overflow-y-auto text-slate-900">
              <div className="grid grid-cols-2 gap-4 text-slate-900">
                <div className="bg-slate-50 p-4 rounded-2xl border border-slate-100"><p className="text-[10px] font-black text-slate-400 uppercase mb-1">Case Reference</p><p className="text-lg font-black text-indigo-600 font-mono">{selectedRecord.caseReference}</p></div>
                <div className="bg-slate-50 p-4 rounded-2xl border border-slate-100"><p className="text-[10px] font-black text-slate-400 uppercase mb-1">Total Impact</p><p className="text-lg font-black text-slate-900">£{selectedRecord.transactionAmount}</p></div>
              </div>
              <div className="grid grid-cols-3 gap-4 text-slate-900">
                 <div className="p-4 bg-white border border-slate-100 rounded-2xl"><div className="flex items-center gap-2 mb-2 text-indigo-500"><Calendar size={14}/><span className="text-[10px] font-black uppercase">Due Date</span></div><p className="text-sm font-bold">{selectedRecord.dueDate}</p></div>
                 <div className="p-4 bg-white border border-slate-100 rounded-2xl"><div className="flex items-center gap-2 mb-2 text-indigo-500"><Tag size={14}/><span className="text-[10px] font-black uppercase">Reason</span></div><p className="text-sm font-bold">{selectedRecord.reasonCode}</p></div>
                 <div className="p-4 bg-white border border-slate-100 rounded-2xl"><div className="flex items-center gap-2 mb-2 text-indigo-500"><CreditCard size={14}/><span className="text-[10px] font-black uppercase">Card 4</span></div><p className="text-sm font-bold">•••• {selectedRecord.cardLast4}</p></div>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

export default App;
