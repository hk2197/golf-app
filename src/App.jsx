import React, { useState, useEffect, useMemo, useRef } from 'react';
import { initializeApp } from 'firebase/app';
import { 
  getAuth, 
  signInAnonymously, 
  signInWithCustomToken,
  onAuthStateChanged
} from 'firebase/auth';
import { 
  getFirestore, 
  collection, 
  onSnapshot, 
  getDocs,
  doc,
  setDoc,
  writeBatch,
  deleteDoc
} from 'firebase/firestore';
import { 
  Trophy, 
  Search, 
  User, 
  ChevronRight, 
  Lock,
  Unlock,
  X,
  Grid,
  Save,
  RefreshCw,
  Plus,
  Upload,
  FileSpreadsheet,
  CheckCircle2,
  Trash2,
  AlertTriangle,
  Loader2,
  FileUp,
  MapPin,
  Settings,
  Ruler,
  Hash,
  Download
} from 'lucide-react';

// --- Firebase Configuration ---
const firebaseConfig = JSON.parse(__firebase_config);
const app = initializeApp(firebaseConfig);
const auth = getAuth(app);
const db = getFirestore(app);
const appId = typeof __app_id !== 'undefined' ? __app_id : 'default-app-id';

// --- Constants ---
const SCORER_PIN = "300126";
const ADMIN_PIN = "951753";
const HOLES = [1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18];

const DEFAULT_COURSE_DATA = {
    courseName: "75th Steel City Tournament",
    pars: [3, 5, 5, 4, 3, 4, 3, 4, 5, 3, 4, 5, 4, 4, 4, 5, 3, 4], // Default/Men's
    ladiesPars: [3, 5, 5, 4, 3, 4, 3, 4, 5, 3, 4, 5, 4, 4, 4, 5, 3, 4],
    indexes: [17, 9, 5, 15, 11, 3, 13, 1, 7, 18, 2, 14, 10, 8, 6, 4, 16, 12], // Default/Men's
    ladiesIndexes: [17, 9, 5, 15, 11, 3, 13, 1, 7, 18, 2, 14, 10, 8, 6, 4, 16, 12],
    mensYards: [185, 515, 480, 278, 172, 359, 171, 401, 472, 165, 407, 502, 402, 422, 415, 534, 188, 371], 
    ladiesYards: [150, 452, 427, 247, 123, 310, 148, 328, 412, 158, 332, 429, 341, 351, 355, 466, 149, 286] 
};

// --- Helper Functions ---
const loadXLSX = () => {
    return new Promise((resolve, reject) => {
        if (window.XLSX) return resolve(window.XLSX);
        const script = document.createElement('script');
        script.src = "https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js";
        script.onload = () => resolve(window.XLSX);
        script.onerror = reject;
        document.head.appendChild(script);
    });
};

const downloadTemplate = () => {
    const csvContent = "data:text/csv;charset=utf-8,Name,Handicap,ID,Tee\nTiger Woods,0,TW001,M\nRory McIlroy,-2,RM002,M\nNelly Korda,-1,NK003,F";
    const encodedUri = encodeURI(csvContent);
    const link = document.createElement("a");
    link.setAttribute("href", encodedUri);
    link.setAttribute("download", "player_template.csv");
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
};

// --- Components ---

// 1. Course Setup Modal
const CourseSetupModal = ({ config, onClose, onSave }) => {
    const [name, setName] = useState(config.courseName || DEFAULT_COURSE_DATA.courseName);
    
    // Men's Data
    const [mensPars, setMensPars] = useState(config.pars || DEFAULT_COURSE_DATA.pars);
    const [mensIndexes, setMensIndexes] = useState(config.indexes || DEFAULT_COURSE_DATA.indexes);
    const [mensYards, setMensYards] = useState(config.mensYards || DEFAULT_COURSE_DATA.mensYards);

    // Ladies' Data
    const [ladiesPars, setLadiesPars] = useState(config.ladiesPars || config.pars || DEFAULT_COURSE_DATA.ladiesPars);
    const [ladiesIndexes, setLadiesIndexes] = useState(config.ladiesIndexes || config.indexes || DEFAULT_COURSE_DATA.ladiesIndexes);
    const [ladiesYards, setLadiesYards] = useState(config.ladiesYards || DEFAULT_COURSE_DATA.ladiesYards);

    const handleArrayChange = (setter, currentArray, index, value) => {
        const newArray = [...currentArray];
        const val = parseInt(value);
        newArray[index] = isNaN(val) ? 0 : val;
        setter(newArray);
    };

    const handleSave = () => {
        onSave({ 
            courseName: name, 
            pars: mensPars, // Main pars used for calculation defaults
            indexes: mensIndexes, // Main indexes
            mensYards, 
            ladiesPars,
            ladiesIndexes,
            ladiesYards 
        });
        onClose();
    };

    const Section9 = ({ title, startIndex }) => {
        const range = HOLES.slice(startIndex, startIndex + 9);
        const indices = range.map((_, i) => startIndex + i);

        return (
            <div className="mb-8 border border-gray-300 rounded-lg overflow-hidden shadow-sm bg-white">
                <div className="bg-gray-800 text-white p-2 font-bold flex justify-between items-center">
                    <span>{title}</span>
                    <span className="text-xs font-normal text-gray-300">Holes {range[0]}-{range[8]}</span>
                </div>
                
                <div className="overflow-x-auto">
                    <table className="w-full text-center text-sm border-collapse">
                        <thead>
                            <tr className="bg-gray-100 text-xs text-gray-500 font-bold border-b border-gray-200">
                                <th className="p-2 text-left w-32 border-r">TEE / DATA</th>
                                {range.map(h => <th key={h} className="p-2 min-w-[40px] border-r">{h}</th>)}
                            </tr>
                        </thead>
                        <tbody>
                            {/* --- MEN'S BAR --- */}
                            <tr className="bg-blue-50/50">
                                <td colSpan={10} className="p-1 text-left text-xs font-black text-blue-800 uppercase tracking-wider pl-2 border-b border-blue-100">
                                    Men's Tee
                                </td>
                            </tr>
                            <tr className="border-b border-gray-100">
                                <td className="p-2 text-left font-semibold text-gray-600 text-xs border-r">Par</td>
                                {indices.map(i => (
                                    <td key={`mp-${i}`} className="p-1 border-r">
                                        <input 
                                            type="text" 
                                            inputMode="numeric"
                                            value={mensPars[i]} 
                                            onChange={(e) => handleArrayChange(setMensPars, mensPars, i, e.target.value)}
                                            className="w-full text-center p-1 rounded hover:bg-gray-50 focus:bg-blue-50 focus:ring-1 focus:ring-blue-500 outline-none font-bold text-gray-700"
                                        />
                                    </td>
                                ))}
                            </tr>
                            <tr className="border-b border-gray-100">
                                <td className="p-2 text-left font-semibold text-gray-600 text-xs border-r">Index</td>
                                {indices.map(i => (
                                    <td key={`mi-${i}`} className="p-1 border-r">
                                        <input 
                                            type="text" 
                                            inputMode="numeric"
                                            value={mensIndexes[i]} 
                                            onChange={(e) => handleArrayChange(setMensIndexes, mensIndexes, i, e.target.value)}
                                            className="w-full text-center p-1 rounded hover:bg-gray-50 focus:bg-blue-50 focus:ring-1 focus:ring-blue-500 outline-none text-gray-500"
                                        />
                                    </td>
                                ))}
                            </tr>
                            <tr className="border-b border-gray-200">
                                <td className="p-2 text-left font-semibold text-gray-600 text-xs border-r">Yardage</td>
                                {indices.map(i => (
                                    <td key={`my-${i}`} className="p-1 border-r">
                                        <input 
                                            type="text" 
                                            inputMode="numeric"
                                            value={mensYards[i]} 
                                            onChange={(e) => handleArrayChange(setMensYards, mensYards, i, e.target.value)}
                                            className="w-full text-center p-1 rounded hover:bg-gray-50 focus:bg-blue-50 focus:ring-1 focus:ring-blue-500 outline-none text-blue-600 font-medium"
                                        />
                                    </td>
                                ))}
                            </tr>

                            {/* --- LADIES BAR --- */}
                            <tr className="bg-pink-50/50">
                                <td colSpan={10} className="p-1 text-left text-xs font-black text-pink-800 uppercase tracking-wider pl-2 border-b border-pink-100 border-t border-gray-200">
                                    Ladies' Tee
                                </td>
                            </tr>
                            <tr className="border-b border-gray-100">
                                <td className="p-2 text-left font-semibold text-gray-600 text-xs border-r">Par</td>
                                {indices.map(i => (
                                    <td key={`lp-${i}`} className="p-1 border-r">
                                        <input 
                                            type="text" 
                                            inputMode="numeric"
                                            value={ladiesPars[i]} 
                                            onChange={(e) => handleArrayChange(setLadiesPars, ladiesPars, i, e.target.value)}
                                            className="w-full text-center p-1 rounded hover:bg-gray-50 focus:bg-pink-50 focus:ring-1 focus:ring-pink-500 outline-none font-bold text-gray-700"
                                        />
                                    </td>
                                ))}
                            </tr>
                            <tr className="border-b border-gray-100">
                                <td className="p-2 text-left font-semibold text-gray-600 text-xs border-r">Index</td>
                                {indices.map(i => (
                                    <td key={`li-${i}`} className="p-1 border-r">
                                        <input 
                                            type="text" 
                                            inputMode="numeric"
                                            value={ladiesIndexes[i]} 
                                            onChange={(e) => handleArrayChange(setLadiesIndexes, ladiesIndexes, i, e.target.value)}
                                            className="w-full text-center p-1 rounded hover:bg-gray-50 focus:bg-pink-50 focus:ring-1 focus:ring-pink-500 outline-none text-gray-500"
                                        />
                                    </td>
                                ))}
                            </tr>
                            <tr>
                                <td className="p-2 text-left font-semibold text-gray-600 text-xs border-r">Yardage</td>
                                {indices.map(i => (
                                    <td key={`ly-${i}`} className="p-1 border-r">
                                        <input 
                                            type="text" 
                                            inputMode="numeric"
                                            value={ladiesYards[i]} 
                                            onChange={(e) => handleArrayChange(setLadiesYards, ladiesYards, i, e.target.value)}
                                            className="w-full text-center p-1 rounded hover:bg-gray-50 focus:bg-pink-50 focus:ring-1 focus:ring-pink-500 outline-none text-pink-600 font-medium"
                                        />
                                    </td>
                                ))}
                            </tr>
                        </tbody>
                    </table>
                </div>
            </div>
        );
    };

    return (
        <div className="fixed inset-0 bg-black/50 backdrop-blur-sm z-[80] flex items-center justify-center p-4">
            <div className="bg-white w-full max-w-4xl rounded-2xl shadow-2xl overflow-hidden flex flex-col max-h-[90vh]">
                <div className="bg-gray-900 text-white p-4 flex justify-between items-center shrink-0">
                    <h3 className="font-bold flex items-center gap-2"><MapPin className="w-5 h-5" /> Course Setup</h3>
                    <button onClick={onClose} className="hover:bg-white/20 p-1 rounded-full"><X className="w-5 h-5"/></button>
                </div>
                <div className="p-6 overflow-y-auto flex-1">
                    <div className="mb-6 max-w-md">
                        <label className="block text-sm font-bold text-gray-700 mb-1">Course Name</label>
                        <input value={name} onChange={(e) => setName(e.target.value)} className="w-full border p-2 rounded-lg font-semibold text-lg focus:ring-2 focus:ring-green-500 outline-none" />
                    </div>

                    <Section9 title="Front 9" startIndex={0} />
                    <Section9 title="Back 9" startIndex={9} />
                </div>
                <div className="p-4 border-t bg-gray-50 flex justify-end gap-3 shrink-0">
                    <button onClick={onClose} className="px-4 py-2 text-gray-600 font-medium">Cancel</button>
                    <button onClick={handleSave} className="px-6 py-2 bg-green-600 hover:bg-green-700 text-white font-bold rounded-lg shadow-sm">Save Configuration</button>
                </div>
            </div>
        </div>
    );
};

// 2. Bulk Import Modal
const BulkImportModal = ({ onClose, onImport }) => {
    const [text, setText] = useState('');
    const [preview, setPreview] = useState([]);
    const [isLoadingFile, setIsLoadingFile] = useState(false);
    const fileInputRef = useRef(null);

    useEffect(() => {
        if (!text) { if (!isLoadingFile) setPreview([]); return; }
        const rows = text.trim().split(/\r\n|\n|\r/);
        const parsed = rows.map(row => {
            const cols = row.split('\t');
            if(!cols[0]) return null;
            // Name | Hcp | ID | Tee (M/F)
            const name = cols[0].trim();
            const hcp = parseInt(cols[1]) || 0;
            const playerId = cols[2]?.trim() || '';
            const teeRaw = cols[3]?.trim().toUpperCase();
            const tee = (teeRaw === 'F' || teeRaw === 'LADIES') ? 'F' : 'M';
            return { name, hcp, playerId, tee };
        }).filter(Boolean);
        setPreview(parsed);
    }, [text]);

    const handleFileChange = async (e) => {
        const file = e.target.files[0];
        if (!file) return;
        setIsLoadingFile(true);
        try {
            await loadXLSX();
            const reader = new FileReader();
            reader.onload = (evt) => {
                const wb = window.XLSX.read(evt.target.result, { type: 'binary' });
                const data = window.XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1 });
                const parsed = data.map(row => {
                    if (!row[0]) return null;
                    const name = String(row[0]).trim();
                    const hcp = parseInt(row[1]) || 0;
                    const playerId = row[2] ? String(row[2]).trim() : '';
                    // Try to guess tee from col 4
                    const teeRaw = row[3] ? String(row[3]).toUpperCase() : '';
                    const tee = (teeRaw === 'F' || teeRaw === 'LADIES') ? 'F' : 'M';
                    return { name, hcp, playerId, tee };
                }).filter(Boolean);
                setPreview(parsed); setIsLoadingFile(false); setText('');
            };
            reader.readAsBinaryString(file);
        } catch { setIsLoadingFile(false); }
    };

    return (
        <div className="fixed inset-0 bg-black/50 backdrop-blur-sm z-[60] flex items-center justify-center p-4">
            <div className="bg-white w-full max-w-lg rounded-2xl shadow-2xl overflow-hidden flex flex-col max-h-[90vh]">
                <div className="bg-blue-600 text-white p-4 flex justify-between items-center shrink-0">
                    <h3 className="font-bold flex items-center gap-2"><FileSpreadsheet className="w-5 h-5" /> Import Players</h3>
                    <button onClick={onClose} className="hover:bg-white/20 p-1 rounded-full"><X className="w-5 h-5"/></button>
                </div>
                <div className="p-6 overflow-y-auto flex-1 space-y-4">
                    <div onClick={() => fileInputRef.current?.click()} className="border-2 border-dashed border-blue-200 rounded-xl p-6 flex flex-col items-center justify-center text-center cursor-pointer hover:bg-blue-50 transition-colors group">
                        <input type="file" ref={fileInputRef} onChange={handleFileChange} accept=".xlsx, .xls, .csv" className="hidden" />
                        {isLoadingFile ? <div className="text-blue-600"><Loader2 className="w-8 h-8 animate-spin mb-2 mx-auto" /><span>Parsing...</span></div> : <><FileUp className="w-8 h-8 text-blue-600 mb-2 group-hover:scale-110 transition-transform" /><h4 className="font-bold text-gray-800">Upload Excel File</h4></>}
                    </div>

                    <div className="flex justify-center">
                        <button onClick={downloadTemplate} className="text-sm text-blue-600 hover:text-blue-800 flex items-center gap-1 font-medium bg-blue-50 px-3 py-1.5 rounded-lg border border-blue-200">
                            <Download className="w-4 h-4" /> Download Template
                        </button>
                    </div>

                    <div className="relative flex items-center py-2"><div className="flex-grow border-t border-gray-200"></div><span className="flex-shrink-0 mx-4 text-gray-400 text-xs uppercase font-bold">Or Copy Paste</span><div className="flex-grow border-t border-gray-200"></div></div>
                    
                    <textarea value={text} onChange={(e) => setText(e.target.value)} placeholder={`Tiger Woods\t0\tTW001\tM`} className="w-full h-32 p-3 border rounded-lg text-sm font-mono" />
                    {preview.length > 0 && <div className="border rounded-lg bg-white overflow-hidden"><div className="bg-gray-100 px-3 py-2 text-xs font-bold uppercase flex justify-between"><span>Preview ({preview.length})</span><span className="text-green-600 flex items-center gap-1"><CheckCircle2 className="w-3 h-3"/> Ready</span></div><div className="max-h-32 overflow-y-auto divide-y">{preview.map((p, i) => <div key={i} className="px-3 py-2 text-sm flex justify-between"><span>{p.name}</span><div className="flex gap-2"><span className="text-xs bg-gray-100 px-1 rounded">{p.tee}</span><span className="text-gray-500 text-xs">{p.hcp}</span></div></div>)}</div></div>}
                </div>
                <div className="p-4 border-t bg-gray-50 flex justify-end gap-3 shrink-0"><button onClick={onClose} className="px-4 py-2 text-gray-600 font-medium">Cancel</button><button onClick={() => onImport(preview)} disabled={preview.length === 0} className="px-6 py-2 bg-blue-600 hover:bg-blue-700 disabled:opacity-50 text-white font-bold rounded-lg">Import</button></div>
            </div>
        </div>
    );
};

// 3. Scorecard Modal
const ScorecardModal = ({ player, onClose, courseConfig }) => {
    if (!player) return null;

    // Select Pars based on player tee
    const isLadies = (player.tee || '').toUpperCase() === 'F';
    const pars = isLadies ? (courseConfig.ladiesPars || courseConfig.pars) : courseConfig.pars;
    const scores = player.scores;
    const calc = (arr, start, end) => arr.slice(start, end).reduce((a, b) => a + (parseInt(b) || 0), 0);

    const NineHoleTable = ({ title, startIndex }) => (
        <div className="border border-gray-300 rounded-lg overflow-hidden shadow-sm mb-6">
            <div className="bg-green-800 text-white text-xs font-bold px-3 py-2 flex justify-between">
                <span>{title}</span>
                <span>{startIndex === 0 ? "OUT" : "IN"}</span>
            </div>
            <div className="grid grid-cols-10 text-center text-sm border-collapse">
                {/* Headers */}
                <div className="bg-gray-100 p-2 font-bold text-gray-600 border-r border-b">Hole</div>
                {HOLES.slice(startIndex, startIndex + 9).map(h => (
                    <div key={h} className="bg-gray-50 p-2 font-bold text-gray-600 border-r border-b">{h}</div>
                ))}
                
                {/* Scores */}
                <div className="p-2 font-bold text-gray-800 border-r border-b bg-white flex items-center justify-center">Score</div>
                {HOLES.slice(startIndex, startIndex + 9).map((_, i) => {
                    const idx = startIndex + i;
                    const s = scores[idx];
                    const p = pars[idx];
                    let color = "text-gray-300";
                    if (s > 0) color = s < p ? "text-red-600 font-bold" : s > p ? "text-blue-600" : "text-gray-900";
                    return (
                        <div key={idx} className="p-2 border-r border-b bg-white font-medium text-lg flex items-center justify-center">
                            <span className={color}>{s || '-'}</span>
                        </div>
                    );
                })}
            </div>
            {/* Subtotal Row */}
            <div className="bg-green-50 p-2 flex justify-between items-center text-sm font-bold text-green-900 border-t border-gray-200">
                <span>{startIndex === 0 ? "Front 9" : "Back 9"} Total</span>
                <span className="text-xl">{calc(scores, startIndex, startIndex + 9)}</span>
            </div>
        </div>
    );

    return (
        <div className="fixed inset-0 bg-black/50 backdrop-blur-sm z-50 flex items-center justify-center p-4 animate-in fade-in duration-200">
            <div className="bg-white w-full max-w-md rounded-2xl shadow-2xl overflow-hidden flex flex-col max-h-[90vh]">
                {/* Header */}
                <div className="bg-green-900 text-white p-5 flex justify-between items-start shrink-0">
                    <div>
                        <h2 className="text-2xl font-bold flex items-center gap-2">
                            {player.playerName}
                            {player.playerId && <span className="text-xs bg-green-700 px-2 py-0.5 rounded text-green-100 font-normal">#{player.playerId}</span>}
                        </h2>
                        <div className="flex gap-4 text-green-100 text-xs mt-2 font-medium uppercase tracking-wide">
                            <span>Hcp: {player.handicap}</span>
                            <span>•</span>
                            <span>Net: {player.net}</span>
                            <span>•</span>
                            <span>Gross: {player.gross}</span>
                        </div>
                    </div>
                    <button onClick={onClose} className="p-1 hover:bg-white/10 rounded-full transition-colors"><X className="w-6 h-6" /></button>
                </div>
                
                {/* Scorecard Body */}
                <div className="p-4 overflow-y-auto flex-1 bg-gray-50">
                    <NineHoleTable title="Front 9" startIndex={0} />
                    <NineHoleTable title="Back 9" startIndex={9} />
                    
                    {/* Grand Total */}
                    <div className="bg-green-900 text-white rounded-xl p-4 flex justify-between items-center shadow-lg">
                        <span className="text-lg font-bold uppercase tracking-wider">Total Gross</span>
                        <span className="text-3xl font-black">{calc(scores, 0, 18)}</span>
                    </div>
                </div>
            </div>
        </div>
    );
};

// 4. Scorer Admin Spreadsheet
const ScorerSpreadsheet = ({ players, config, onUpdate, onAddPlayer, onBulkAdd, onDeletePlayer, onResetDatabase, onOpenSettings, onClose, authLevel }) => {
    const [localPlayers, setLocalPlayers] = useState(players);
    const [isSaving, setIsSaving] = useState(false);
    const [newPlayerName, setNewPlayerName] = useState("");
    const [newPlayerHcp, setNewPlayerHcp] = useState("");
    const [newPlayerId, setNewPlayerId] = useState("");
    const [newPlayerTee, setNewPlayerTee] = useState("M");
    const [showBulkImport, setShowBulkImport] = useState(false);
    const [adminSearch, setAdminSearch] = useState("");
    const [showResetConfirm, setShowResetConfirm] = useState(false);
    const [resetPin, setResetPin] = useState("");
    const activePars = config.pars || DEFAULT_COURSE_DATA.pars;

    const isAdmin = authLevel === 'ADMIN';

    useEffect(() => { setLocalPlayers(players); }, [players]);

    const handleScoreChange = (playerId, holeIndex, value) => {
        setLocalPlayers(prev => prev.map(p => {
            if (p.id !== playerId) return p;
            const newScores = [...p.scores];
            const val = value === '' ? 0 : parseInt(value);
            newScores[holeIndex] = isNaN(val) ? 0 : val;
            return { ...p, scores: newScores };
        }));
    };

    const handleMetaChange = (playerId, field, value) => {
        setLocalPlayers(prev => prev.map(p => p.id === playerId ? { ...p, [field]: value } : p));
    };

    const saveChanges = () => {
        setIsSaving(true);
        onUpdate(localPlayers);
        setTimeout(() => setIsSaving(false), 500);
    };

    const handleAdd = () => {
        if(!newPlayerName) return;
        onAddPlayer(newPlayerName, newPlayerHcp || 0, newPlayerId, newPlayerTee);
        setNewPlayerName(""); setNewPlayerHcp(""); setNewPlayerId(""); setNewPlayerTee("M");
    };

    const handleResetSubmit = () => {
        if (resetPin === ADMIN_PIN) { onResetDatabase(); setShowResetConfirm(false); setResetPin(""); } 
        else { alert("Incorrect PIN"); }
    };

    const filteredLocalPlayers = localPlayers.filter(p => 
        p.playerName.toLowerCase().includes(adminSearch.toLowerCase()) ||
        (p.playerId && String(p.playerId).toLowerCase().includes(adminSearch.toLowerCase()))
    );

    return (
        <div className="fixed inset-0 bg-white z-40 flex flex-col">
            {showBulkImport && <BulkImportModal onClose={() => setShowBulkImport(false)} onImport={(d) => {onBulkAdd(d); setShowBulkImport(false);}} />}
            
            {showResetConfirm && (
                <div className="fixed inset-0 bg-black/60 z-[70] flex items-center justify-center p-4 backdrop-blur-sm">
                    <div className="bg-white rounded-xl shadow-2xl p-6 max-w-sm w-full border-2 border-red-100">
                        <div className="flex items-center gap-2 text-red-600 font-bold text-lg mb-2"><AlertTriangle className="w-6 h-6" /><span>Delete All Data?</span></div>
                        <p className="text-gray-600 mb-4 text-sm">Permanently delete <strong>{localPlayers.length} players</strong>?</p>
                        <input type="password" value={resetPin} onChange={(e) => setResetPin(e.target.value)} placeholder="Enter PIN" className="w-full mb-4 border rounded p-2" />
                        <div className="flex gap-2"><button onClick={() => setShowResetConfirm(false)} className="flex-1 px-4 py-2 border rounded">Cancel</button><button onClick={handleResetSubmit} className="flex-1 px-4 py-2 bg-red-600 text-white rounded">DELETE</button></div>
                    </div>
                </div>
            )}

            {/* Clean Admin Toolbar */}
            <div className="bg-gray-900 text-white p-3 shadow-md flex flex-col md:flex-row justify-between items-center gap-3 shrink-0">
                <div className="flex items-center gap-4 w-full md:w-auto">
                    <h2 className="font-bold flex items-center gap-2 text-lg whitespace-nowrap text-green-400">
                        <Grid className="w-5 h-5" /> Scorer
                    </h2>
                    
                    <div className="relative flex-1 md:w-64">
                        <Search className="w-4 h-4 absolute left-3 top-1/2 -translate-y-1/2 text-gray-400" />
                        <input 
                            type="text" 
                            placeholder="Find Player..." 
                            value={adminSearch}
                            onChange={(e) => setAdminSearch(e.target.value)}
                            className="w-full bg-gray-800 border border-gray-700 text-sm rounded-md pl-9 pr-3 py-2 focus:ring-1 focus:ring-green-400 outline-none text-white placeholder-gray-500"
                        />
                    </div>
                </div>
                
                <div className="flex items-center gap-3 w-full md:w-auto overflow-x-auto pb-1 md:pb-0">
                    {/* ADMIN ONLY CONTROLS */}
                    {isAdmin && (
                        <div className="flex items-center bg-gray-800 rounded-lg p-1">
                            <button onClick={() => setShowBulkImport(true)} className="flex items-center gap-2 text-gray-300 hover:text-white hover:bg-gray-700 px-3 py-1.5 rounded-md text-sm transition-colors" title="Import from Excel">
                                <Upload className="w-4 h-4" /> <span className="hidden sm:inline">Import</span>
                            </button>
                            <div className="w-px h-4 bg-gray-700 mx-1"></div>
                            <button onClick={onOpenSettings} className="flex items-center gap-2 text-gray-300 hover:text-white hover:bg-gray-700 px-3 py-1.5 rounded-md text-sm transition-colors" title="Course Settings">
                                <Settings className="w-4 h-4" /> <span className="hidden sm:inline">Course</span>
                            </button>
                            <div className="w-px h-4 bg-gray-700 mx-1"></div>
                            <button onClick={() => setShowResetConfirm(true)} className="flex items-center gap-2 text-red-400 hover:text-red-300 hover:bg-red-900/30 px-3 py-1.5 rounded-md text-sm transition-colors" title="Reset All Data">
                                <Trash2 className="w-4 h-4" /> <span className="hidden sm:inline">Reset</span>
                            </button>
                        </div>
                    )}

                    <button onClick={saveChanges} className="flex items-center gap-2 bg-green-600 hover:bg-green-500 text-white px-4 py-2 rounded-lg text-sm font-bold shadow-lg shadow-green-900/20 transition-all active:scale-95 ml-auto md:ml-0">
                        <Save className="w-4 h-4" /> {isSaving ? 'Saving' : 'Save'}
                    </button>
                    
                    <button onClick={onClose} className="p-2 bg-gray-800 hover:bg-gray-700 rounded-full text-gray-400 hover:text-white transition-colors border border-gray-700"><X className="w-4 h-4" /></button>
                </div>
            </div>

            {/* Quick Add Bar - ADMIN ONLY */}
            {isAdmin && (
                <div className="bg-white border-b p-3 shrink-0 flex gap-2 items-center overflow-x-auto shadow-sm z-10">
                    <span className="text-xs font-bold text-gray-400 uppercase tracking-wider px-2">New Player</span>
                    <input placeholder="ID" value={newPlayerId} onChange={e=>setNewPlayerId(e.target.value)} className="w-20 px-3 py-1.5 rounded-md border border-gray-300 text-sm focus:ring-1 focus:ring-blue-500 outline-none" />
                    <input placeholder="Name" value={newPlayerName} onChange={e=>setNewPlayerName(e.target.value)} className="w-40 px-3 py-1.5 rounded-md border border-gray-300 text-sm focus:ring-1 focus:ring-blue-500 outline-none" />
                    <input placeholder="Hcp" type="number" value={newPlayerHcp} onChange={e=>setNewPlayerHcp(e.target.value)} className="w-16 px-3 py-1.5 rounded-md border border-gray-300 text-sm focus:ring-1 focus:ring-blue-500 outline-none" />
                    <input placeholder="M" value={newPlayerTee} onChange={e=>setNewPlayerTee(e.target.value.toUpperCase().slice(0,1))} className="w-12 px-3 py-1.5 rounded-md border border-gray-300 text-sm focus:ring-1 focus:ring-blue-500 outline-none text-center" />
                    <button onClick={handleAdd} className="bg-blue-600 hover:bg-blue-700 text-white px-4 py-1.5 rounded-md text-sm font-bold flex items-center gap-1 shadow-sm transition-colors"><Plus className="w-4 h-4" /> Add</button>
                </div>
            )}

            {/* Grid */}
            <div className="flex-1 overflow-auto bg-gray-50 p-4">
                <div className="bg-white shadow-sm inline-block min-w-full rounded-lg overflow-hidden border border-gray-200">
                    <table className="border-collapse w-full text-sm">
                        <thead className="bg-gray-100 sticky top-0 z-10 shadow-sm text-gray-600">
                            <tr>
                                <th className="border-b p-2 w-16 font-semibold bg-gray-100">ID</th>
                                <th className="border-b p-2 w-14 font-semibold bg-gray-100 text-center">Tee</th>
                                <th className="border-b p-2 text-left min-w-[180px] font-semibold bg-gray-100">Player</th>
                                <th className="border-b p-2 w-16 font-semibold bg-gray-100 text-center">Hcp</th>
                                {HOLES.map((h, i) => (
                                    <th key={h} className="border-b border-l p-2 min-w-[50px] w-14 text-center font-semibold bg-gray-50">
                                        <div className="flex flex-col">
                                            <span>{h}</span>
                                            <span className="text-[9px] text-gray-400 font-normal">P{activePars[i]}</span>
                                        </div>
                                    </th>
                                ))}
                                <th className="border-b p-2 w-10 bg-gray-100"></th>
                            </tr>
                        </thead>
                        <tbody className="divide-y divide-gray-100">
                            {filteredLocalPlayers.map((player) => (
                                <tr key={player.id} className="hover:bg-blue-50/50 transition-colors group">
                                    <td className="p-0"><input disabled={!isAdmin} className={`w-full h-full p-2 bg-transparent outline-none text-center font-mono text-xs ${!isAdmin ? 'text-gray-400' : 'text-gray-500'}`} value={player.playerId || ''} onChange={(e) => handleMetaChange(player.id, 'playerId', e.target.value)} placeholder="#" /></td>
                                    <td className="p-0">
                                        <input 
                                            disabled={!isAdmin}
                                            className={`w-full h-full p-2 bg-transparent outline-none text-center font-bold uppercase cursor-pointer ${!isAdmin ? 'text-gray-500' : 'text-gray-700'}`}
                                            value={player.tee || 'M'}
                                            onChange={(e) => handleMetaChange(player.id, 'tee', e.target.value.toUpperCase().slice(0, 1))}
                                            placeholder="M"
                                        />
                                    </td>
                                    <td className="p-0"><input disabled={!isAdmin} className={`w-full h-full p-2 bg-transparent outline-none font-medium ${!isAdmin ? 'text-gray-600' : 'text-gray-900'}`} value={player.playerName} onChange={(e) => handleMetaChange(player.id, 'playerName', e.target.value)} /></td>
                                    <td className="p-0">
                                        <input 
                                            disabled={!isAdmin}
                                            type="text" 
                                            inputMode="numeric" 
                                            pattern="[\-0-9]*"
                                            className={`w-full h-full p-2 text-center bg-transparent outline-none font-medium ${!isAdmin ? 'text-gray-400' : 'text-gray-500'}`} 
                                            value={player.handicap} 
                                            onChange={(e) => handleMetaChange(player.id, 'handicap', e.target.value === '' ? 0 : parseInt(e.target.value) || 0)} 
                                        />
                                    </td>
                                    {player.scores.map((score, hIdx) => (
                                        <td key={hIdx} className={`p-0 border-l ${score > 0 ? 'bg-green-50/50' : ''}`}>
                                            <input 
                                                type="text" 
                                                inputMode="numeric" 
                                                pattern="[0-9]*"
                                                className="w-full h-full p-1 text-center bg-transparent outline-none font-mono text-gray-800" 
                                                value={score === 0 ? '' : score} 
                                                onChange={(e) => handleScoreChange(player.id, hIdx, e.target.value)} 
                                            />
                                        </td>
                                    ))}
                                    {isAdmin && (
                                        <td className="p-0 text-center"><button onClick={() => onDeletePlayer(player.id)} className="text-gray-300 hover:text-red-500 p-2 opacity-0 group-hover:opacity-100 transition-opacity"><X className="w-3 h-3"/></button></td>
                                    )}
                                    {!isAdmin && <td className="p-0"></td>}
                                </tr>
                            ))}
                        </tbody>
                    </table>
                </div>
            </div>
        </div>
    );
};

// 5. Main Leaderboard Component - OPTIMIZED FOR MOBILE (Removed Gross)
const Leaderboard = ({ players, onSelectPlayer }) => {
    // Sort Logic: Net Score (Lowest is better)
    const sortedPlayers = useMemo(() => {
        return [...players].sort((a, b) => {
            if (a.holesPlayed === 0 && b.holesPlayed > 0) return 1;
            if (a.holesPlayed > 0 && b.holesPlayed === 0) return -1;
            if (a.holesPlayed === 0 && b.holesPlayed === 0) return 0;
            return a.net - b.net;
        });
    }, [players]);

    return (
        <div className="bg-white rounded-lg shadow-sm border border-gray-200 overflow-hidden">
            {/* Header - FORMAT: POS > PLAYER+HCP > TO PAR > NET > THRU */}
            <div className="grid grid-cols-12 bg-gray-50 border-b border-gray-200 text-[10px] sm:text-xs font-semibold text-gray-500 uppercase tracking-wider py-2 sm:py-3 px-2 sticky top-0 z-10">
                <div className="col-span-1 text-center">Pos</div>
                <div className="col-span-5 sm:col-span-5 text-left pl-1">Player + Hcp</div>
                <div className="col-span-2 text-center leading-tight">To Par</div>
                <div className="col-span-2 text-center leading-tight">Net</div>
                <div className="col-span-2 text-center">Thru</div>
            </div>
            
            <div className="divide-y divide-gray-100">
                {sortedPlayers.length === 0 ? (
                    <div className="text-center py-12 text-gray-400"><p>No active players found.</p></div>
                ) : (
                    sortedPlayers.map((p, idx) => {
                        let rank = '-';
                        if (p.holesPlayed > 0) {
                            let tieIndex = idx;
                            while (tieIndex > 0 && sortedPlayers[tieIndex - 1].net === p.net && sortedPlayers[tieIndex - 1].holesPlayed > 0) {
                                tieIndex--;
                            }
                            rank = tieIndex + 1;
                        }
                        
                        return (
                            <div key={p.id} onClick={() => onSelectPlayer(p)} className="grid grid-cols-12 items-center py-3 px-2 hover:bg-gray-50 transition-colors cursor-pointer group">
                                {/* POS */}
                                <div className="col-span-1 text-center font-bold text-gray-600 text-sm">{rank}</div>
                                
                                {/* PLAYER + HCP */}
                                <div className="col-span-5 sm:col-span-5 flex flex-col justify-center pl-1 min-w-0">
                                    <div className="flex items-baseline gap-1.5 truncate">
                                        <span className="font-bold text-gray-900 truncate leading-tight text-sm">{p.playerName}</span>
                                        <span className="text-[10px] text-gray-500 font-medium whitespace-nowrap">({p.handicap})</span>
                                    </div>
                                    <div className="text-[10px] text-gray-500 mt-0.5 flex flex-wrap gap-1 items-center truncate">
                                        {p.playerId && <span className="bg-gray-100 px-1 rounded hidden sm:inline text-gray-400">#{p.playerId}</span>}
                                        {p.tee === 'F' && <span className="text-pink-500 font-bold ml-1">L</span>}
                                    </div>
                                </div>

                                {/* TO PAR */}
                                <div className={`col-span-2 text-center font-bold text-sm ${p.holesPlayed === 0 ? 'text-gray-300' : p.toPar < 0 ? 'text-red-600' : p.toPar > 0 ? 'text-gray-900' : 'text-green-600'}`}>
                                    {p.toParString}
                                </div>

                                {/* NET (Highlighted) */}
                                <div className="col-span-2 text-center">
                                    <span className={`font-black text-lg ${p.holesPlayed > 0 ? 'text-green-700' : 'text-gray-300'}`}>{p.holesPlayed > 0 ? p.net : '-'}</span>
                                </div>

                                {/* THRU */}
                                <div className="col-span-2 text-center text-xs text-gray-500 font-medium">
                                    {p.holesPlayed === 18 ? <span className="text-green-600 font-bold">F</span> : (p.holesPlayed > 0 ? p.holesPlayed : '-')}
                                </div>
                            </div>
                        );
                    })
                )}
            </div>
        </div>
    );
};

// --- Main App ---
export default function TournamentApp() {
    const [user, setUser] = useState(null);
    const [rawPlayers, setRawPlayers] = useState([]);
    const [courseConfig, setCourseConfig] = useState(DEFAULT_COURSE_DATA);
    const [selectedPlayer, setSelectedPlayer] = useState(null);
    const [isAdminMode, setIsAdminMode] = useState(false);
    
    // Auth State: null = viewer, 'SCORER', 'ADMIN'
    const [authLevel, setAuthLevel] = useState(null); 
    const [showPinPad, setShowPinPad] = useState(false);
    const [pinInput, setPinInput] = useState('');
    const [showCourseSettings, setShowCourseSettings] = useState(false);

    useEffect(() => {
        const init = async () => {
            if (typeof __initial_auth_token !== 'undefined' && __initial_auth_token) await signInWithCustomToken(auth, __initial_auth_token);
            else await signInAnonymously(auth);
        };
        init();
        return onAuthStateChanged(auth, setUser);
    }, []);

    useEffect(() => {
        if (!user) return;
        const settingsRef = doc(db, 'artifacts', appId, 'public', 'data', 'course_settings', 'config');
        const unsubscribe = onSnapshot(settingsRef, (docSnap) => {
            if (docSnap.exists()) {
                const data = docSnap.data();
                setCourseConfig(prev => ({ ...prev, ...data }));
            }
        });
        return () => unsubscribe();
    }, [user]);

    useEffect(() => {
        if (!user) return;
        const q = collection(db, 'artifacts', appId, 'public', 'data', 'live_scores');
        const unsubscribe = onSnapshot(q, (snapshot) => {
            const loaded = snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() }));
            setRawPlayers(loaded);
        });
        return () => unsubscribe();
    }, [user]);

    const players = useMemo(() => {
        const mensPars = courseConfig.pars || DEFAULT_COURSE_DATA.pars;
        const ladiesPars = courseConfig.ladiesPars || mensPars;

        return rawPlayers.map(p => {
             const isLadies = (p.tee || '').toUpperCase() === 'F';
             const activePars = isLadies ? ladiesPars : mensPars;

             const holesPlayed = p.scores.filter(s => s > 0).length;
             const gross = p.scores.reduce((a, b) => a + (parseInt(b) || 0), 0);
             let parForHolesPlayed = 0;
             for(let i=0; i<18; i++) { if(p.scores[i] > 0) parForHolesPlayed += activePars[i]; }
             const toPar = gross - parForHolesPlayed;
             const toParString = holesPlayed === 0 ? 'E' : (toPar === 0 ? 'E' : (toPar > 0 ? `+${toPar}` : toPar));
             const net = gross - p.handicap; 
             return { ...p, holesPlayed, gross, toPar, toParString, net };
        });
    }, [rawPlayers, courseConfig]);

    const handleUpdatePlayers = async (updatedPlayers) => {
        if (!user) return;
        const batch = writeBatch(db);
        updatedPlayers.forEach(p => {
            const ref = doc(db, 'artifacts', appId, 'public', 'data', 'live_scores', p.id);
            const { holesPlayed, gross, net, toPar, toParString, ...sourceData } = p;
            batch.set(ref, sourceData);
        });
        await batch.commit();
    };

    const handleSaveCourseSettings = async (newConfig) => {
        if (!user) return;
        const settingsRef = doc(db, 'artifacts', appId, 'public', 'data', 'course_settings', 'config');
        await setDoc(settingsRef, newConfig);
    };

    const handleAddPlayer = async (name, hcp, playerId = "", tee = "M") => {
        if (!user) return;
        const newPlayer = { playerName: name, handicap: parseInt(hcp) || 0, playerId, tee, scores: Array(18).fill(0), timestamp: Date.now() };
        await setDoc(doc(collection(db, 'artifacts', appId, 'public', 'data', 'live_scores')), newPlayer);
    };

    const handleBulkAddPlayers = async (importedData) => {
        if (!user) return;
        const batch = writeBatch(db);
        const colRef = collection(db, 'artifacts', appId, 'public', 'data', 'live_scores');
        importedData.forEach(p => {
            const newDocRef = doc(colRef);
            const newPlayer = { playerName: p.name, handicap: p.hcp, playerId: p.playerId, tee: p.tee || 'M', scores: Array(18).fill(0), timestamp: Date.now() };
            batch.set(newDocRef, newPlayer);
        });
        await batch.commit();
    };

    const handleDeletePlayer = async (id) => {
        if(!user) return;
        await deleteDoc(doc(db, 'artifacts', appId, 'public', 'data', 'live_scores', id));
    };

    const handleResetDatabase = async () => {
        if (!user) return;
        try {
            const q = collection(db, 'artifacts', appId, 'public', 'data', 'live_scores');
            const snapshot = await getDocs(q);
            const CHUNK_SIZE = 450; 
            const chunks = [];
            for (let i = 0; i < snapshot.docs.length; i += CHUNK_SIZE) chunks.push(snapshot.docs.slice(i, i + CHUNK_SIZE));
            for (const chunk of chunks) { const batch = writeBatch(db); chunk.forEach(doc => batch.delete(doc.ref)); await batch.commit(); }
        } catch (e) { console.error("Error resetting DB:", e); alert("Error deleting data. Check console."); }
    };

    const handlePinCheck = () => {
        if (pinInput === ADMIN_PIN) {
            setAuthLevel('ADMIN');
            setShowPinPad(false);
            setPinInput('');
        } else if (pinInput === SCORER_PIN) {
            setAuthLevel('SCORER');
            setShowPinPad(false);
            setPinInput('');
        } else {
            alert('Wrong PIN');
        }
    };

    return (
        <div className="min-h-screen bg-gray-50 font-sans text-gray-900 pb-12">
            {authLevel === 'ADMIN' && showCourseSettings && <CourseSetupModal config={courseConfig} onSave={handleSaveCourseSettings} onClose={() => setShowCourseSettings(false)} />}
            
            {authLevel && !showCourseSettings && (
                <ScorerSpreadsheet 
                    players={players} 
                    config={courseConfig} 
                    onUpdate={handleUpdatePlayers} 
                    onAddPlayer={handleAddPlayer} 
                    onBulkAdd={handleBulkAddPlayers} 
                    onDeletePlayer={handleDeletePlayer} 
                    onResetDatabase={handleResetDatabase} 
                    onOpenSettings={() => setShowCourseSettings(true)} 
                    onClose={() => setAuthLevel(null)} 
                    authLevel={authLevel}
                />
            )}
            
            {selectedPlayer && <ScorecardModal player={selectedPlayer} courseConfig={courseConfig} onClose={() => setSelectedPlayer(null)} />}
            
            <div className="bg-white border-b border-gray-200 sticky top-0 z-20 shadow-sm">
                <div className="max-w-4xl mx-auto px-4 py-3 flex justify-between items-center">
                    <div>
                        <h1 className="text-xl font-bold text-gray-900 leading-none">{courseConfig.courseName}</h1>
                        <p className="text-xs text-gray-500 font-medium tracking-wide uppercase mt-1">Live Leaderboard</p>
                    </div>
                    
                    <div className="flex items-center gap-2">
                         {showPinPad ? (
                             <div className="flex items-center gap-2 animate-in slide-in-from-right duration-200">
                                 <input type="password" placeholder="PIN" value={pinInput} onChange={e=>setPinInput(e.target.value)} className="w-16 border rounded px-2 py-1 text-sm bg-gray-50" />
                                 <button onClick={handlePinCheck} className="bg-green-600 text-white px-3 py-1 rounded text-sm font-bold">Go</button>
                                 <button onClick={()=>setShowPinPad(false)} className="text-gray-400"><X className="w-4 h-4"/></button>
                             </div>
                         ) : (
                            <button onClick={() => setShowPinPad(true)} className="flex items-center gap-2 px-3 py-1.5 rounded-full text-xs font-semibold text-gray-500 hover:bg-gray-100 transition-colors">
                                <Lock className="w-3 h-3" /> Login
                            </button>
                         )}
                    </div>
                </div>
            </div>

            <div className="max-w-4xl mx-auto p-4 md:p-6">
                <Leaderboard players={players} onSelectPlayer={setSelectedPlayer} />
            </div>
        </div>
    );
}