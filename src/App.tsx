import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  BarChart3,
  Camera,
  CheckCircle2,
  ClipboardList,
  Database,
  Download,
  Edit3,
  ExternalLink,
  Filter,
  History,
  LogOut,
  PlusCircle,
  RefreshCw,
  Trash2,
  UploadCloud,
  X,
} from 'lucide-react';
import {
  Bar,
  BarChart,
  CartesianGrid,
  Cell,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from 'recharts';
import * as XLSX from 'xlsx';
import { MultiSelect } from './components/MultiSelect';
import { OfflineIndicator } from './components/OfflineIndicator';
import { PWAInstallButton } from './components/PWAInstallButton';
import {
  CITIES,
  DEFAULT_API_TOKEN,
  DEFAULT_APPS_SCRIPT_URL,
  DEFAULT_ISSUES,
  DEFAULT_LOCATIONS,
  DEFAULT_SPARES,
  INITIAL_SEED_RECORDS,
  SERVICE_TYPES,
  STORAGE_KEYS,
} from './data/ev91Data';
import { LocationMaster, ServiceRecord, ToastNotice } from './types/service';
import { compressImageFile, getTodayISO } from './utils/imageCompress';

type Tab = 'entry' | 'dashboard' | 'masters';

export default function App() {
  const [loggedInUser, setLoggedInUser] = useState<string>(() => {
    try {
      return localStorage.getItem(STORAGE_KEYS.AUTH_USER) || '';
    } catch {
      return '';
    }
  });
  const [emailInput, setEmailInput] = useState('');
  const [loginError, setLoginError] = useState('');

  const [scriptUrl, setScriptUrl] = useState<string>(() => {
    try {
      return (
        localStorage.getItem(STORAGE_KEYS.SCRIPT_URL) || DEFAULT_APPS_SCRIPT_URL
      );
    } catch {
      return DEFAULT_APPS_SCRIPT_URL;
    }
  });
  const [scriptToken, setScriptToken] = useState<string>(() => {
    try {
      return localStorage.getItem(STORAGE_KEYS.SCRIPT_TOKEN) || DEFAULT_API_TOKEN;
    } catch {
      return DEFAULT_API_TOKEN;
    }
  });

  const [activeTab, setActiveTab] = useState<Tab>('entry');
  const [records, setRecords] = useState<ServiceRecord[]>(() => {
    try {
      const saved = localStorage.getItem(STORAGE_KEYS.RECORDS);
      if (saved) return JSON.parse(saved) as ServiceRecord[];
    } catch {}
    return INITIAL_SEED_RECORDS;
  });
  const [issues, setIssues] = useState<string[]>(DEFAULT_ISSUES);
  const [spares, setSpares] = useState<string[]>(DEFAULT_SPARES);
  const [locations, setLocations] = useState<LocationMaster[]>(DEFAULT_LOCATIONS);

  const [syncState, setSyncState] = useState<
    'idle' | 'syncing' | 'connected' | 'disconnected' | 'error'
  >('idle');
  const [syncStatusText, setSyncStatusText] = useState('');
  const [lastSyncedAt, setLastSyncedAt] = useState('');
  const [submitting, setSubmitting] = useState(false);

  // Entry form state
  const [dateOfService, setDateOfService] = useState(getTodayISO);
  const [city, setCity] = useState<string>('Bangalore');
  const [vehicleNumber, setVehicleNumber] = useState('');
  const [serviceType, setServiceType] = useState<string>('Hub');
  const [selectedIssues, setSelectedIssues] = useState<string[]>([]);
  const [selectedSpares, setSelectedSpares] = useState<string[]>([]);
  const [odoMeter, setOdoMeter] = useState('');
  const [location, setLocation] = useState('');
  const [imageUrl, setImageUrl] = useState('');
  const [imageName, setImageName] = useState('');
  const [entryNotice, setEntryNotice] = useState<ToastNotice | null>(null);
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const [showAddLocation, setShowAddLocation] = useState(false);
  const [newLocationName, setNewLocationName] = useState('');

  // Modals
  const [historyVehicle, setHistoryVehicle] = useState<string | null>(null);
  const [lightboxImage, setLightboxImage] = useState<{
    src: string;
    title: string;
  } | null>(null);
  const [editingRecord, setEditingRecord] = useState<ServiceRecord | null>(null);

  // Dashboard filters
  const [filterDateFrom, setFilterDateFrom] = useState('');
  const [filterDateTo, setFilterDateTo] = useState('');
  const [filterCity, setFilterCity] = useState('All');
  const [filterType, setFilterType] = useState('All');
  const [searchVehicle, setSearchVehicle] = useState('');
  const [searchIssue, setSearchIssue] = useState('');
  const [searchSpare, setSearchSpare] = useState('');
  const [searchLocation, setSearchLocation] = useState('');
  const [searchUser, setSearchUser] = useState('');

  // Masters form state
  const [newMasterIssue, setNewMasterIssue] = useState('');
  const [newMasterSpare, setNewMasterSpare] = useState('');
  const [newMasterCity, setNewMasterCity] = useState('Bangalore');
  const [newMasterLocation, setNewMasterLocation] = useState('');

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.RECORDS, JSON.stringify(records));
    } catch {}
  }, [records]);

  const cityLocations = useMemo(
    () =>
      locations
        .filter((item) => item.city === city)
        .map((item) => item.location),
    [locations, city]
  );

  const nextSNo = useMemo(
    () =>
      records.reduce((max, rec) => Math.max(max, Number(rec.sNo) || 0), 0) + 1,
    [records]
  );

  const callAppsScript = async (
    payload: Record<string, unknown>,
    url = scriptUrl,
    token = scriptToken
  ) => {
    const cleanUrl = (url || '').trim();
    if (!cleanUrl) {
      return {
        ok: false,
        localOnly: true,
        error: 'Google Apps Script URL not configured.',
      };
    }
    const res = await fetch(cleanUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({ ...payload, token }),
    });
    const data = await res.json();
    if (!data.ok) {
      throw new Error(data.error || 'Apps Script returned an error.');
    }
    return data;
  };

  const syncSheet = async (url = scriptUrl, silent = false) => {
    const cleanUrl = (url || '').trim();
    if (!cleanUrl) {
      setSyncState('disconnected');
      if (!silent) {
        setSyncStatusText(
          'No Google Apps Script URL configured. Running in local mode.'
        );
      }
      return;
    }
    if (!silent) {
      setSyncState('syncing');
      setSyncStatusText('Syncing with Google Sheet...');
    }
    try {
      const res = await fetch(`${cleanUrl}?t=${Date.now()}`, {
        method: 'GET',
      });
      const data = await res.json();
      if (!data.ok) {
        throw new Error(data.error || 'Failed to read from Google Sheet.');
      }
      if (Array.isArray(data.records) && data.records.length > 0) {
        const parsed: ServiceRecord[] = data.records.map(
          (st: Record<string, unknown>, idx: number) => ({
            sNo: Number(st.sNo) || idx + 1,
            dateOfService: String(st.dateOfService || ''),
            city: String(st.city || 'Bangalore'),
            vehicleNumber: String(st.vehicleNumber || '')
              .toUpperCase()
              .trim(),
            serviceType: String(st.serviceType || 'Hub'),
            issueDetails: String(st.issueDetails || ''),
            sparesUsed: String(st.sparesUsed || ''),
            odoMeter: String(st.odoMeter ?? ''),
            location: String(st.location || ''),
            loggedInUser: String(st.loggedInUser || st.logged_in_user || ''),
            imageUrl: String(st.imageUrl || st.image_url || st.image || ''),
          })
        );
        setRecords(parsed);
      }
      if (Array.isArray(data.issues) && data.issues.length > 0) {
        setIssues((prev) => Array.from(new Set([...prev, ...data.issues])));
      }
      if (Array.isArray(data.spares) && data.spares.length > 0) {
        setSpares((prev) => Array.from(new Set([...prev, ...data.spares])));
      }
      if (Array.isArray(data.locations) && data.locations.length > 0) {
        setLocations((prev) => {
          const map = new Map<string, LocationMaster>();
          [...prev, ...data.locations].forEach((loc: LocationMaster) => {
            if (loc.city && loc.location) {
              map.set(
                `${loc.city.toLowerCase()}::${loc.location.toLowerCase()}`,
                { city: loc.city, location: loc.location }
              );
            }
          });
          return Array.from(map.values());
        });
      }
      setLastSyncedAt(new Date().toLocaleTimeString());
      setSyncState('connected');
      setSyncStatusText('Connected to EV91 Vehicle Service DB');
    } catch (err) {
      setSyncState('error');
      setSyncStatusText(
        err instanceof Error ? err.message : 'Could not reach Google Sheet.'
      );
    }
  };

  useEffect(() => {
    if (loggedInUser && scriptUrl) {
      syncSheet(scriptUrl, true);
    }
  }, [loggedInUser]); // eslint-disable-line react-hooks/exhaustive-deps

  const handleLogin = (e: React.FormEvent) => {
    e.preventDefault();
    const clean = emailInput.trim().toLowerCase();
    if (!clean || !clean.includes('@') || !clean.includes('.')) {
      setLoginError('Please enter a valid Email ID to sign in.');
      return;
    }
    setLoginError('');
    setLoggedInUser(clean);
    try {
      localStorage.setItem(STORAGE_KEYS.AUTH_USER, clean);
    } catch {}
  };

  const handleSignOut = () => {
    setLoggedInUser('');
    setEmailInput('');
    try {
      localStorage.removeItem(STORAGE_KEYS.AUTH_USER);
    } catch {}
  };

  const handleImagePick = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      setEntryNotice(null);
      const dataUrl = await compressImageFile(file, 1024, 0.78);
      setImageUrl(dataUrl);
      setImageName(file.name);
    } catch (err) {
      setEntryNotice({
        type: 'error',
        text: err instanceof Error ? err.message : 'Unable to process image.',
      });
    }
  };

  const clearImage = () => {
    setImageUrl('');
    setImageName('');
    if (fileInputRef.current) {
      fileInputRef.current.value = '';
    }
  };

  const addMasterIssue = async (val?: string) => {
    const clean = (typeof val === 'string' ? val : newMasterIssue).trim();
    if (!clean) return;
    if (!issues.some((x) => x.toLowerCase() === clean.toLowerCase())) {
      setIssues((prev) => [...prev, clean].sort((a, b) => a.localeCompare(b)));
    }
    if (typeof val !== 'string') setNewMasterIssue('');
    try {
      await callAppsScript({ action: 'ADD_MASTER', type: 'issue', value: clean });
    } catch {}
  };

  const addMasterSpare = async (val?: string) => {
    const clean = (typeof val === 'string' ? val : newMasterSpare).trim();
    if (!clean) return;
    if (!spares.some((x) => x.toLowerCase() === clean.toLowerCase())) {
      setSpares((prev) => [...prev, clean].sort((a, b) => a.localeCompare(b)));
    }
    if (typeof val !== 'string') setNewMasterSpare('');
    try {
      await callAppsScript({ action: 'ADD_MASTER', type: 'spare', value: clean });
    } catch {}
  };

  const addMasterLocation = async (targetCity?: string, targetLoc?: string) => {
    const cleanLoc = (targetLoc ?? newLocationName).trim();
    const cleanCity = targetCity || city;
    if (!cleanLoc || !cleanCity) return;
    if (
      !locations.some(
        (l) =>
          l.city.toLowerCase() === cleanCity.toLowerCase() &&
          l.location.toLowerCase() === cleanLoc.toLowerCase()
      )
    ) {
      setLocations((prev) => [
        ...prev,
        { city: cleanCity, location: cleanLoc },
      ]);
    }
    if (cleanCity === city) setLocation(cleanLoc);
    setNewLocationName('');
    setShowAddLocation(false);
    try {
      await callAppsScript({
        action: 'ADD_MASTER',
        type: 'location',
        city: cleanCity,
        value: cleanLoc,
      });
    } catch {}
  };

  const handleSubmitService = async (e: React.FormEvent) => {
    e.preventDefault();
    setEntryNotice(null);
    const cleanPlate = vehicleNumber.toUpperCase().replace(/\s+/g, '');
    if (
      !dateOfService ||
      !city ||
      !cleanPlate ||
      !serviceType ||
      !String(odoMeter).trim() ||
      !location
    ) {
      setEntryNotice({
        type: 'error',
        text: 'Please fill all required fields (*), including Vehicle Number, ODO Meter, and Location.',
      });
      return;
    }
    if (selectedIssues.length === 0) {
      setEntryNotice({
        type: 'error',
        text: 'Please select or enter at least one Issue Detail.',
      });
      return;
    }

    setSubmitting(true);
    const newRecord: ServiceRecord = {
      sNo: nextSNo,
      dateOfService,
      city,
      vehicleNumber: cleanPlate,
      serviceType,
      issueDetails: selectedIssues.join(', '),
      sparesUsed:
        selectedSpares.length > 0 ? selectedSpares.join(', ') : 'None',
      odoMeter: String(odoMeter).trim(),
      location,
      loggedInUser: loggedInUser || '',
      imageUrl: imageUrl || '',
    };

    try {
      const res = await callAppsScript({
        action: 'ADD_RECORD',
        record: newRecord,
        imageDataUrl: imageUrl || '',
        imageFileName: imageName || `${cleanPlate}_${nextSNo}.jpg`,
      });
      const finalRecord: ServiceRecord = {
        ...newRecord,
        sNo: res.sNo || newRecord.sNo,
        imageUrl: res.imageUrl || newRecord.imageUrl,
      };
      setRecords((prev) => [finalRecord, ...prev]);
      setVehicleNumber('');
      setSelectedIssues([]);
      setSelectedSpares([]);
      setOdoMeter('');
      setLocation('');
      clearImage();
      setEntryNotice({
        type: 'success',
        text: `Service Record #${finalRecord.sNo} (${finalRecord.vehicleNumber}) saved successfully!`,
      });
    } catch (err) {
      setRecords((prev) => [newRecord, ...prev]);
      setVehicleNumber('');
      setSelectedIssues([]);
      setSelectedSpares([]);
      setOdoMeter('');
      setLocation('');
      clearImage();
      setEntryNotice({
        type: 'warning',
        text: `Saved locally (#${newRecord.sNo}), but Google Sheet sync failed: ${
          err instanceof Error ? err.message : 'Network unavailable'
        }`,
      });
    } finally {
      setSubmitting(false);
    }
  };

  const handleDeleteRecord = async (rec: ServiceRecord) => {
    setRecords((prev) => prev.filter((item) => item.sNo !== rec.sNo));
    try {
      await callAppsScript({ action: 'DELETE_RECORD', sNo: rec.sNo });
    } catch {}
  };

  const handleSaveEdit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!editingRecord) return;
    const updated: ServiceRecord = {
      ...editingRecord,
      vehicleNumber: String(editingRecord.vehicleNumber || '')
        .toUpperCase()
        .trim(),
      loggedInUser: editingRecord.loggedInUser || loggedInUser || '',
      imageUrl: editingRecord.imageUrl || '',
    };
    setRecords((prev) =>
      prev.map((item) => (item.sNo === updated.sNo ? updated : item))
    );
    setEditingRecord(null);
    try {
      await callAppsScript({ action: 'UPDATE_RECORD', record: updated });
    } catch {}
  };

  const handleSaveSheetConfig = async (e: React.FormEvent) => {
    e.preventDefault();
    const cleanUrl = scriptUrl.trim();
    const cleanToken = scriptToken.trim() || DEFAULT_API_TOKEN;
    try {
      localStorage.setItem(STORAGE_KEYS.SCRIPT_URL, cleanUrl);
      localStorage.setItem(STORAGE_KEYS.SCRIPT_TOKEN, cleanToken);
    } catch {}
    await syncSheet(cleanUrl, false);
  };

  const handleSeedAll = async () => {
    setSyncState('syncing');
    setSyncStatusText(
      'Seeding 138 Bangalore records & masters to Google Sheet...'
    );
    try {
      await callAppsScript({
        action: 'SEED_ALL',
        records: INITIAL_SEED_RECORDS,
        issues,
        spares,
        locations,
      });
      await syncSheet(scriptUrl, false);
      setSyncStatusText(
        'Seeded initial records & masters to Google Sheet successfully!'
      );
    } catch (err) {
      setSyncState('error');
      setSyncStatusText(
        `Seed failed: ${err instanceof Error ? err.message : 'Unknown error'}`
      );
    }
  };

  const filteredRecords = useMemo(
    () =>
      records.filter((rec) => {
        if (filterDateFrom && rec.dateOfService && rec.dateOfService < filterDateFrom)
          return false;
        if (filterDateTo && rec.dateOfService && rec.dateOfService > filterDateTo)
          return false;
        if (filterCity !== 'All' && rec.city !== filterCity) return false;
        if (filterType !== 'All' && rec.serviceType !== filterType)
          return false;
        if (
          searchVehicle.trim() &&
          !String(rec.vehicleNumber || '')
            .toLowerCase()
            .includes(searchVehicle.trim().toLowerCase())
        )
          return false;
        if (
          searchIssue.trim() &&
          !String(rec.issueDetails || '')
            .toLowerCase()
            .includes(searchIssue.trim().toLowerCase())
        )
          return false;
        if (
          searchSpare.trim() &&
          !String(rec.sparesUsed || '')
            .toLowerCase()
            .includes(searchSpare.trim().toLowerCase())
        )
          return false;
        if (
          searchLocation.trim() &&
          !String(rec.location || '')
            .toLowerCase()
            .includes(searchLocation.trim().toLowerCase())
        )
          return false;
        if (
          searchUser.trim() &&
          !String(rec.loggedInUser || '')
            .toLowerCase()
            .includes(searchUser.trim().toLowerCase())
        )
          return false;
        return true;
      }),
    [
      records,
      filterDateFrom,
      filterDateTo,
      filterCity,
      filterType,
      searchVehicle,
      searchIssue,
      searchSpare,
      searchLocation,
      searchUser,
    ]
  );

  const stats = useMemo(() => {
    const total = filteredRecords.length;
    const hubCount = filteredRecords.filter(
      (r) => r.serviceType === 'Hub'
    ).length;
    const onroadCount = filteredRecords.filter(
      (r) => r.serviceType === 'Onroad'
    ).length;
    const uniqueVehicles = new Set(
      filteredRecords.map((r) => r.vehicleNumber).filter(Boolean)
    ).size;
    return { total, hubCount, onroadCount, uniqueVehicles };
  }, [filteredRecords]);

  const topIssuesData = useMemo(() => {
    const map = new Map<string, number>();
    filteredRecords.forEach((rec) => {
      String(rec.issueDetails || '')
        .split(',')
        .map((s) => s.trim())
        .filter(Boolean)
        .forEach((issue) => {
          map.set(issue, (map.get(issue) || 0) + 1);
        });
    });
    return Array.from(map.entries())
      .map(([name, count]) => ({ name, count }))
      .sort((a, b) => b.count - a.count)
      .slice(0, 8);
  }, [filteredRecords]);

  const vehicleHistoryList = useMemo(() => {
    if (!historyVehicle) return [];
    return records.filter(
      (r) =>
        String(r.vehicleNumber || '').toUpperCase() ===
        String(historyVehicle).toUpperCase()
    );
  }, [records, historyVehicle]);

  const handleExportExcel = () => {
    const rows = filteredRecords.map((rec) => ({
      'S.No': rec.sNo,
      'Date of Service': rec.dateOfService,
      City: rec.city,
      'Vehicle Number': rec.vehicleNumber,
      'Service Type': rec.serviceType,
      'Issue Details': rec.issueDetails,
      'Spares Used': rec.sparesUsed,
      'ODO Meter': rec.odoMeter,
      Location: rec.location,
      'Logged In User': rec.loggedInUser || '',
      Image: rec.imageUrl || '',
    }));
    const sheet = XLSX.utils.json_to_sheet(rows);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, sheet, 'Service Records');
    XLSX.writeFile(workbook, `EV91_Service_Records_${getTodayISO()}.xlsx`);
  };

  if (!loggedInUser) {
    return (
      <div className="min-h-screen bg-gradient-to-br from-orange-50 via-white to-slate-100 flex items-center justify-center p-4">
        <div className="w-full max-w-md space-y-4">
          <div className="w-full rounded-2xl bg-white shadow-xl border border-slate-200 overflow-hidden">
            <div className="bg-gradient-to-r from-orange-600 to-orange-500 px-6 py-6 text-white">
              <div className="flex items-center justify-between gap-3">
                <div className="flex items-center gap-3">
                  <img
                    src="/icon-192.png"
                    alt="EV91 Logo"
                    className="w-11 h-11 rounded-xl bg-white object-contain p-0.5 shrink-0"
                  />
                  <div>
                    <h1 className="text-xl font-bold leading-tight">
                      Vehicle Service Management
                    </h1>
                    <p className="text-xs text-orange-100 mt-0.5">
                      Centralized Fleet Maintenance & Google Sheets Portal
                    </p>
                  </div>
                </div>
              </div>
            </div>

            <form onSubmit={handleLogin} className="p-6 space-y-4">
              <div>
                <label className="block text-sm font-semibold text-slate-700 mb-1.5">
                  Email ID
                </label>
                <input
                  type="email"
                  required
                  value={emailInput}
                  onChange={(e) => setEmailInput(e.target.value)}
                  placeholder="name@ev91riderz.com"
                  className="w-full rounded-xl border border-slate-300 px-3.5 py-2.5 text-sm text-slate-800 outline-none focus:border-orange-500 focus:ring-2 focus:ring-orange-500/20"
                />
                {loginError && (
                  <p className="mt-1.5 text-xs text-red-600 font-medium">
                    {loginError}
                  </p>
                )}
              </div>

              <button
                type="submit"
                className="w-full rounded-xl bg-orange-600 hover:bg-orange-700 text-white font-semibold py-2.5 text-sm transition shadow-sm cursor-pointer"
              >
                Sign in to EV91 Service Portal
              </button>

              <div className="pt-2 border-t border-slate-100 flex items-center justify-between text-xs text-slate-500">
                <span>Database: Central Google Sheet</span>
                <span className="font-semibold text-emerald-600">
                  {records.length} BLR Records Loaded
                </span>
              </div>
            </form>
          </div>

          <PWAInstallButton variant="card" />
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-slate-50 text-slate-800 pb-16 sm:pb-0">
      <header className="sticky top-0 z-20 bg-white border-b border-slate-200 shadow-xs pt-safe">
        <div className="max-w-7xl mx-auto px-4 py-3 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-3">
            <img
              src="/icon-192.png"
              alt="EV91 Logo"
              className="w-10 h-10 rounded-xl bg-white border border-slate-200 object-contain p-0.5 shrink-0"
            />
            <div>
              <div className="flex items-center gap-2">
                <h1 className="text-base sm:text-lg font-bold text-slate-900">
                  Vehicle Service Management
                </h1>
              </div>
              <div className="flex items-center gap-1.5 text-xs">
                <span
                  className={`w-2 h-2 rounded-full ${
                    syncState === 'connected'
                      ? 'bg-emerald-500'
                      : syncState === 'syncing'
                        ? 'bg-amber-500 animate-pulse'
                        : 'bg-orange-500'
                  }`}
                />
                <span className="text-slate-600">
                  {syncState === 'connected'
                    ? `Google Sheet Connected${
                        lastSyncedAt ? ` (${lastSyncedAt})` : ''
                      }`
                    : syncStatusText ||
                      'Local Session (Connect Google Sheet in Masters tab)'}
                </span>
              </div>
            </div>
          </div>

          <nav className="hidden sm:flex items-center gap-1.5 bg-slate-100 p-1 rounded-xl">
            <button
              type="button"
              onClick={() => setActiveTab('entry')}
              className={`flex items-center gap-2 px-3.5 py-2 rounded-lg text-xs sm:text-sm font-semibold transition cursor-pointer ${
                activeTab === 'entry'
                  ? 'bg-orange-600 text-white shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <PlusCircle className="w-4 h-4" />
              <span>Service Entry</span>
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('dashboard')}
              className={`flex items-center gap-2 px-3.5 py-2 rounded-lg text-xs sm:text-sm font-semibold transition cursor-pointer ${
                activeTab === 'dashboard'
                  ? 'bg-orange-600 text-white shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <BarChart3 className="w-4 h-4" />
              <span>Dashboard & Records</span>
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('masters')}
              className={`flex items-center gap-2 px-3.5 py-2 rounded-lg text-xs sm:text-sm font-semibold transition cursor-pointer ${
                activeTab === 'masters'
                  ? 'bg-orange-600 text-white shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <Database className="w-4 h-4" />
              <span>Google Sheets & Masters</span>
            </button>
          </nav>

          <div className="flex items-center gap-2.5">
            <PWAInstallButton variant="compact" />
            <div className="text-right hidden sm:block">
              <div className="text-xs font-semibold text-slate-800">
                {loggedInUser}
              </div>
              <span className="inline-block rounded-full bg-amber-100 text-amber-800 text-[10px] font-semibold px-2 py-0.5">
                Active Session
              </span>
            </div>
            <button
              type="button"
              onClick={handleSignOut}
              title="Sign Out"
              className="p-2 rounded-xl border border-slate-200 text-slate-600 hover:bg-slate-100 hover:text-slate-900 transition cursor-pointer"
            >
              <LogOut className="w-4 h-4" />
            </button>
          </div>
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-4 py-6">
        {activeTab === 'entry' && (
          <div className="max-w-3xl mx-auto rounded-2xl bg-white border border-slate-200 shadow-sm overflow-hidden">
            <div className="bg-gradient-to-r from-orange-600 to-orange-500 px-6 py-4 text-white flex items-center justify-between">
              <div>
                <h2 className="text-lg font-bold">New Vehicle Service Entry</h2>
                <p className="text-xs text-orange-100">
                  Submit daily Hub or Onroad service details directly to the
                  central Google Sheet
                </p>
              </div>
              <span className="rounded-lg bg-white/15 px-3 py-1 text-xs font-bold shrink-0">
                Next S.No: #{nextSNo}
              </span>
            </div>

            <form onSubmit={handleSubmitService} className="p-6 space-y-5">
              {entryNotice && (
                <div
                  className={`rounded-xl p-3.5 text-sm flex items-start gap-2.5 border ${
                    entryNotice.type === 'success'
                      ? 'bg-emerald-50 border-emerald-200 text-emerald-800'
                      : entryNotice.type === 'warning'
                        ? 'bg-amber-50 border-amber-200 text-amber-800'
                        : 'bg-red-50 border-red-200 text-red-800'
                  }`}
                >
                  {entryNotice.type === 'success' ? (
                    <CheckCircle2 className="w-4 h-4 mt-0.5 shrink-0" />
                  ) : (
                    <AlertCircle className="w-4 h-4 mt-0.5 shrink-0" />
                  )}
                  <span>{entryNotice.text}</span>
                </div>
              )}

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                <div>
                  <label className="block text-sm font-semibold text-slate-700 mb-1.5">
                    1. Date of Service <span className="text-red-500">*</span>
                  </label>
                  <input
                    type="date"
                    required
                    value={dateOfService}
                    onChange={(e) => setDateOfService(e.target.value)}
                    className="w-full rounded-xl border border-slate-300 px-3.5 py-2.5 text-sm outline-none focus:border-orange-500 focus:ring-2 focus:ring-orange-500/20"
                  />
                </div>
                <div>
                  <label className="block text-sm font-semibold text-slate-700 mb-1.5">
                    2. City <span className="text-red-500">*</span>
                  </label>
                  <select
                    value={city}
                    onChange={(e) => {
                      setCity(e.target.value);
                      setLocation('');
                    }}
                    className="w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm outline-none focus:border-orange-500 focus:ring-2 focus:ring-orange-500/20"
                  >
                    {CITIES.map((c) => (
                      <option key={c} value={c}>
                        {c}
                      </option>
                    ))}
                  </select>
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                <div>
                  <label className="block text-sm font-semibold text-slate-700 mb-1.5">
                    3. Vehicle Number <span className="text-red-500">*</span>
                  </label>
                  <input
                    type="text"
                    required
                    value={vehicleNumber}
                    onChange={(e) =>
                      setVehicleNumber(e.target.value.toUpperCase())
                    }
                    placeholder="E.G. KA01AT5416"
                    className="w-full rounded-xl border border-slate-300 px-3.5 py-2.5 text-sm uppercase outline-none focus:border-orange-500 focus:ring-2 focus:ring-orange-500/20"
                  />
                </div>
                <div>
                  <label className="block text-sm font-semibold text-slate-700 mb-1.5">
                    4. Service Type <span className="text-red-500">*</span>
                  </label>
                  <select
                    value={serviceType}
                    onChange={(e) => setServiceType(e.target.value)}
                    className="w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm outline-none focus:border-orange-500 focus:ring-2 focus:ring-orange-500/20"
                  >
                    {SERVICE_TYPES.map((t) => (
                      <option key={t} value={t}>
                        {t}
                      </option>
                    ))}
                  </select>
                </div>
              </div>

              <MultiSelect
                label="5. Issue Details"
                required
                placeholder="Type a letter or enter custom issue..."
                options={issues}
                selected={selectedIssues}
                onChange={setSelectedIssues}
                onAddNewOption={(v) => addMasterIssue(v)}
                addNewLabel="+ Add custom issue"
              />

              <MultiSelect
                label="6. Spares Used"
                placeholder="Type a letter or enter custom spare part..."
                options={spares}
                selected={selectedSpares}
                onChange={setSelectedSpares}
                onAddNewOption={(v) => addMasterSpare(v)}
                addNewLabel="+ Add custom spare"
              />

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                <div>
                  <label className="block text-sm font-semibold text-slate-700 mb-1.5">
                    7. ODO Meter (KM) <span className="text-red-500">*</span>
                  </label>
                  <input
                    type="text"
                    required
                    value={odoMeter}
                    onChange={(e) => setOdoMeter(e.target.value)}
                    placeholder="e.g. 13614"
                    className="w-full rounded-xl border border-slate-300 px-3.5 py-2.5 text-sm outline-none focus:border-orange-500 focus:ring-2 focus:ring-orange-500/20"
                  />
                </div>

                <div>
                  <div className="flex items-center justify-between mb-1.5">
                    <label className="block text-sm font-semibold text-slate-700">
                      8. Location ({city}){' '}
                      <span className="text-red-500">*</span>
                    </label>
                    <button
                      type="button"
                      onClick={() => setShowAddLocation((prev) => !prev)}
                      className="text-xs font-semibold text-orange-600 hover:text-orange-700 cursor-pointer"
                    >
                      + Add new location
                    </button>
                  </div>
                  <select
                    required
                    value={location}
                    onChange={(e) => setLocation(e.target.value)}
                    className="w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm outline-none focus:border-orange-500 focus:ring-2 focus:ring-orange-500/20"
                  >
                    <option value="">Select {city} location...</option>
                    {cityLocations.map((loc) => (
                      <option key={loc} value={loc}>
                        {loc}
                      </option>
                    ))}
                  </select>
                  {showAddLocation && (
                    <div className="mt-2 flex items-center gap-2">
                      <input
                        type="text"
                        value={newLocationName}
                        onChange={(e) => setNewLocationName(e.target.value)}
                        placeholder={`New ${city} location...`}
                        className="flex-1 rounded-lg border border-slate-300 px-3 py-1.5 text-xs outline-none focus:border-orange-500"
                      />
                      <button
                        type="button"
                        onClick={() => addMasterLocation(city, newLocationName)}
                        className="rounded-lg bg-slate-900 text-white px-3 py-1.5 text-xs font-semibold hover:bg-slate-800 cursor-pointer"
                      >
                        Add
                      </button>
                    </div>
                  )}
                </div>
              </div>

              <div>
                <label className="block text-sm font-semibold text-slate-700 mb-1.5">
                  9. Upload Vehicle / Service Image
                </label>
                <div className="rounded-xl border border-dashed border-slate-300 bg-slate-50/70 p-4">
                  <div className="flex flex-wrap items-center justify-between gap-3">
                    <div className="flex items-center gap-3">
                      <input
                        ref={fileInputRef}
                        type="file"
                        accept="image/*"
                        onChange={handleImagePick}
                        className="hidden"
                        id="service-image-upload"
                      />
                      <label
                        htmlFor="service-image-upload"
                        className="inline-flex items-center gap-2 rounded-xl bg-white border border-slate-300 hover:border-orange-500 hover:text-orange-700 px-3.5 py-2 text-xs font-semibold text-slate-700 cursor-pointer transition shadow-2xs"
                      >
                        <Camera className="w-4 h-4 text-orange-600" />
                        <span>
                          {imageUrl ? 'Change Photo' : 'Take / Choose Photo'}
                        </span>
                      </label>
                      <span className="text-xs text-slate-500">
                        {imageName ||
                          'JPG, PNG, WEBP (auto-compressed for fast upload)'}
                      </span>
                    </div>
                    {imageUrl && (
                      <button
                        type="button"
                        onClick={clearImage}
                        className="inline-flex items-center gap-1 rounded-lg bg-red-50 text-red-700 hover:bg-red-100 px-2.5 py-1 text-xs font-semibold cursor-pointer"
                      >
                        <X className="w-3.5 h-3.5" />
                        <span>Remove</span>
                      </button>
                    )}
                  </div>
                  {imageUrl && (
                    <div className="mt-3 flex items-center gap-3">
                      <img
                        src={imageUrl}
                        alt="Uploaded vehicle preview"
                        onClick={() =>
                          setLightboxImage({
                            src: imageUrl,
                            title: vehicleNumber || 'Service Photo Preview',
                          })
                        }
                        className="w-24 h-24 rounded-xl object-cover border border-slate-200 cursor-pointer shadow-2xs"
                      />
                      <div className="text-xs text-slate-600">
                        Click thumbnail to view full size. Saved into the{' '}
                        <strong>IMAGE</strong> column next to{' '}
                        <strong>LOGGED IN USER</strong>.
                      </div>
                    </div>
                  )}
                </div>
              </div>

              <button
                type="submit"
                disabled={submitting}
                className="w-full rounded-xl bg-orange-600 hover:bg-orange-700 disabled:opacity-60 text-white font-semibold py-3 text-sm transition flex items-center justify-center gap-2 shadow-sm cursor-pointer"
              >
                <CheckCircle2 className="w-4 h-4" />
                <span>
                  {submitting ? 'Submitting...' : '10. Submit Service Record'}
                </span>
              </button>
            </form>
          </div>
        )}

        {activeTab === 'dashboard' && (
          <div className="space-y-6">
            <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
              <div className="rounded-2xl bg-white border border-slate-200 p-4 shadow-xs">
                <div className="text-xs font-semibold text-slate-500">
                  Total Service Records
                </div>
                <div className="text-2xl font-bold text-slate-900 mt-1">
                  {stats.total}
                </div>
              </div>
              <div className="rounded-2xl bg-white border border-slate-200 p-4 shadow-xs">
                <div className="text-xs font-semibold text-slate-500">
                  Hub Services
                </div>
                <div className="text-2xl font-bold text-emerald-700 mt-1">
                  {stats.hubCount}
                </div>
              </div>
              <div className="rounded-2xl bg-white border border-slate-200 p-4 shadow-xs">
                <div className="text-xs font-semibold text-slate-500">
                  Onroad Services
                </div>
                <div className="text-2xl font-bold text-amber-700 mt-1">
                  {stats.onroadCount}
                </div>
              </div>
              <div className="rounded-2xl bg-white border border-slate-200 p-4 shadow-xs">
                <div className="text-xs font-semibold text-slate-500">
                  Unique Vehicles
                </div>
                <div className="text-2xl font-bold text-orange-600 mt-1">
                  {stats.uniqueVehicles}
                </div>
              </div>
            </div>

            <div className="rounded-2xl bg-white border border-slate-200 p-5 shadow-xs">
              <div className="flex items-center justify-between mb-4">
                <div>
                  <h3 className="text-base font-bold text-slate-900">
                    Top Reported Issues
                  </h3>
                  <p className="text-xs text-slate-500">
                    Based on current filtered records
                  </p>
                </div>
                <button
                  type="button"
                  onClick={handleExportExcel}
                  className="inline-flex items-center gap-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white px-3.5 py-2 text-xs font-semibold transition cursor-pointer"
                >
                  <Download className="w-4 h-4" />
                  <span>Export Excel</span>
                </button>
              </div>
              <div className="h-64 w-full">
                <ResponsiveContainer width="100%" height="100%">
                  <BarChart
                    data={topIssuesData}
                    margin={{ top: 8, right: 16, left: 0, bottom: 24 }}
                  >
                    <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" />
                    <XAxis
                      dataKey="name"
                      tick={{ fontSize: 11, fill: '#475569' }}
                      interval={0}
                      angle={-15}
                      textAnchor="end"
                    />
                    <YAxis
                      tick={{ fontSize: 11, fill: '#475569' }}
                      allowDecimals={false}
                    />
                    <Tooltip />
                    <Bar dataKey="count" radius={[6, 6, 0, 0]}>
                      {topIssuesData.map((_, idx) => (
                        <Cell
                          key={idx}
                          fill={idx % 2 === 0 ? '#ea580c' : '#f97316'}
                        />
                      ))}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>

            <div className="rounded-2xl bg-white border border-slate-200 p-4 shadow-xs space-y-3">
              <div className="flex items-center justify-between">
                <div className="flex items-center gap-2 text-xs font-bold text-slate-700 uppercase tracking-wide">
                  <Filter className="w-3.5 h-3.5 text-orange-600" />
                  <span>Filters</span>
                </div>
                <button
                  type="button"
                  onClick={() => {
                    setFilterDateFrom('');
                    setFilterDateTo('');
                    setFilterCity('All');
                    setFilterType('All');
                    setSearchVehicle('');
                    setSearchIssue('');
                    setSearchSpare('');
                    setSearchLocation('');
                    setSearchUser('');
                  }}
                  className="text-xs font-semibold text-orange-600 hover:text-orange-700 cursor-pointer"
                >
                  Reset Filters
                </button>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
                <input
                  type="date"
                  value={filterDateFrom}
                  onChange={(e) => setFilterDateFrom(e.target.value)}
                  className="rounded-xl border border-slate-300 px-3 py-2 text-xs outline-none focus:border-orange-500"
                />
                <input
                  type="date"
                  value={filterDateTo}
                  onChange={(e) => setFilterDateTo(e.target.value)}
                  className="rounded-xl border border-slate-300 px-3 py-2 text-xs outline-none focus:border-orange-500"
                />
                <select
                  value={filterCity}
                  onChange={(e) => setFilterCity(e.target.value)}
                  className="rounded-xl border border-slate-300 bg-white px-3 py-2 text-xs outline-none focus:border-orange-500"
                >
                  <option value="All">All Cities</option>
                  {CITIES.map((c) => (
                    <option key={c} value={c}>
                      {c}
                    </option>
                  ))}
                </select>
                <select
                  value={filterType}
                  onChange={(e) => setFilterType(e.target.value)}
                  className="rounded-xl border border-slate-300 bg-white px-3 py-2 text-xs outline-none focus:border-orange-500"
                >
                  <option value="All">All Types</option>
                  {SERVICE_TYPES.map((t) => (
                    <option key={t} value={t}>
                      {t}
                    </option>
                  ))}
                </select>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3">
                <input
                  type="text"
                  value={searchVehicle}
                  onChange={(e) => setSearchVehicle(e.target.value)}
                  placeholder="Search vehicle..."
                  className="rounded-xl border border-slate-300 px-3 py-2 text-xs outline-none focus:border-orange-500"
                />
                <input
                  type="text"
                  value={searchIssue}
                  onChange={(e) => setSearchIssue(e.target.value)}
                  placeholder="Search issue..."
                  className="rounded-xl border border-slate-300 px-3 py-2 text-xs outline-none focus:border-orange-500"
                />
                <input
                  type="text"
                  value={searchSpare}
                  onChange={(e) => setSearchSpare(e.target.value)}
                  placeholder="Search spare..."
                  className="rounded-xl border border-slate-300 px-3 py-2 text-xs outline-none focus:border-orange-500"
                />
                <input
                  type="text"
                  value={searchLocation}
                  onChange={(e) => setSearchLocation(e.target.value)}
                  placeholder="Search location..."
                  className="rounded-xl border border-slate-300 px-3 py-2 text-xs outline-none focus:border-orange-500"
                />
                <input
                  type="text"
                  value={searchUser}
                  onChange={(e) => setSearchUser(e.target.value)}
                  placeholder="Search logged-in user..."
                  className="rounded-xl border border-slate-300 px-3 py-2 text-xs outline-none focus:border-orange-500"
                />
              </div>
            </div>

            <div className="rounded-2xl bg-white border border-slate-200 shadow-xs overflow-hidden">
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="bg-slate-50 border-b border-slate-200 text-[11px] font-bold text-slate-600 uppercase tracking-wider">
                      <th className="py-3 px-3.5">S.NO</th>
                      <th className="py-3 px-3.5">DATE</th>
                      <th className="py-3 px-3.5">CITY</th>
                      <th className="py-3 px-3.5">VEHICLE NUMBER</th>
                      <th className="py-3 px-3.5">TYPE</th>
                      <th className="py-3 px-3.5">ISSUE DETAILS</th>
                      <th className="py-3 px-3.5">SPARES USED</th>
                      <th className="py-3 px-3.5">ODO</th>
                      <th className="py-3 px-3.5">LOCATION</th>
                      <th className="py-3 px-3.5">LOGGED IN USER</th>
                      <th className="py-3 px-3.5">IMAGE</th>
                      <th className="py-3 px-3.5 text-right">ACTIONS</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 text-xs text-slate-700">
                    {filteredRecords.map((rec) => (
                      <tr key={rec.sNo} className="hover:bg-slate-50/80 transition">
                        <td className="py-3 px-3.5 font-semibold text-slate-900">
                          {rec.sNo}
                        </td>
                        <td className="py-3 px-3.5 whitespace-nowrap">
                          {rec.dateOfService}
                        </td>
                        <td className="py-3 px-3.5 whitespace-nowrap">
                          {rec.city}
                        </td>
                        <td className="py-3 px-3.5 whitespace-nowrap">
                          <button
                            type="button"
                            onClick={() => setHistoryVehicle(rec.vehicleNumber)}
                            className="inline-flex items-center gap-1 font-bold text-orange-700 hover:underline cursor-pointer"
                            title="View full vehicle service history"
                          >
                            <span>{rec.vehicleNumber}</span>
                            <History className="w-3.5 h-3.5" />
                          </button>
                        </td>
                        <td className="py-3 px-3.5 whitespace-nowrap">
                          <span
                            className={`inline-block rounded-full px-2.5 py-0.5 text-[11px] font-semibold ${
                              rec.serviceType === 'Hub'
                                ? 'bg-emerald-100 text-emerald-800'
                                : 'bg-amber-100 text-amber-800'
                            }`}
                          >
                            {rec.serviceType}
                          </span>
                        </td>
                        <td className="py-3 px-3.5 max-w-xs">
                          {rec.issueDetails}
                        </td>
                        <td className="py-3 px-3.5 max-w-xs">
                          {rec.sparesUsed ? (
                            rec.sparesUsed
                          ) : (
                            <span className="italic text-slate-400">None</span>
                          )}
                        </td>
                        <td className="py-3 px-3.5 whitespace-nowrap">
                          {rec.odoMeter}
                        </td>
                        <td className="py-3 px-3.5 whitespace-nowrap">
                          {rec.location}
                        </td>
                        <td className="py-3 px-3.5 whitespace-nowrap text-slate-600">
                          {rec.loggedInUser || '—'}
                        </td>
                        <td className="py-3 px-3.5 whitespace-nowrap">
                          {rec.imageUrl ? (
                            <button
                              type="button"
                              onClick={() =>
                                setLightboxImage({
                                  src: rec.imageUrl,
                                  title: `${rec.vehicleNumber} (#${rec.sNo})`,
                                })
                              }
                              className="inline-flex items-center gap-1.5 group cursor-pointer"
                              title="View uploaded image"
                            >
                              <img
                                src={rec.imageUrl}
                                alt={`${rec.vehicleNumber} service`}
                                className="w-10 h-10 rounded-lg object-cover border border-slate-200 group-hover:ring-2 group-hover:ring-orange-500"
                              />
                            </button>
                          ) : (
                            <span className="italic text-slate-400">—</span>
                          )}
                        </td>
                        <td className="py-3 px-3.5 whitespace-nowrap text-right">
                          <div className="inline-flex items-center gap-1.5">
                            <button
                              type="button"
                              onClick={() => setEditingRecord({ ...rec })}
                              className="p-1.5 rounded-lg text-slate-500 hover:bg-slate-100 hover:text-slate-800 cursor-pointer"
                              title="Edit record"
                            >
                              <Edit3 className="w-3.5 h-3.5" />
                            </button>
                            <button
                              type="button"
                              onClick={() => handleDeleteRecord(rec)}
                              className="p-1.5 rounded-lg text-slate-500 hover:bg-red-50 hover:text-red-600 cursor-pointer"
                              title="Delete record"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                            </button>
                          </div>
                        </td>
                      </tr>
                    ))}
                    {filteredRecords.length === 0 && (
                      <tr>
                        <td
                          colSpan={12}
                          className="py-8 text-center text-sm text-slate-500"
                        >
                          No matching service records found.
                        </td>
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}

        {activeTab === 'masters' && (
          <div className="space-y-6">
            <PWAInstallButton variant="card" />

            <div className="rounded-2xl bg-white border border-slate-200 p-6 shadow-xs space-y-4">
              <div className="flex flex-wrap items-center justify-between gap-3">
                <div>
                  <h2 className="text-base font-bold text-slate-900">
                    Google Sheet Connection (EV91 Vehicle Service DB)
                  </h2>
                  <p className="text-xs text-slate-500 mt-0.5">
                    Tabs: Service Records, Issue Master, Spare Master, Location
                    Master, Dashboard Data
                  </p>
                </div>
                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    onClick={() => syncSheet(scriptUrl, false)}
                    className="inline-flex items-center gap-1.5 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 px-3.5 py-2 text-xs font-semibold text-slate-700 cursor-pointer"
                  >
                    <RefreshCw className="w-3.5 h-3.5" />
                    <span>Sync Now</span>
                  </button>
                  <button
                    type="button"
                    onClick={handleSeedAll}
                    className="inline-flex items-center gap-1.5 rounded-xl bg-orange-600 hover:bg-orange-700 px-3.5 py-2 text-xs font-semibold text-white cursor-pointer"
                  >
                    <UploadCloud className="w-3.5 h-3.5" />
                    <span>Seed 138 BLR Records & Masters to Sheet</span>
                  </button>
                </div>
              </div>

              <form
                onSubmit={handleSaveSheetConfig}
                className="grid grid-cols-1 lg:grid-cols-3 gap-3"
              >
                <input
                  type="url"
                  value={scriptUrl}
                  onChange={(e) => setScriptUrl(e.target.value)}
                  placeholder="https://script.google.com/macros/s/.../exec"
                  className="lg:col-span-2 rounded-xl border border-slate-300 px-3.5 py-2.5 text-xs outline-none focus:border-orange-500"
                />
                <div className="flex items-center gap-2">
                  <input
                    type="text"
                    value={scriptToken}
                    onChange={(e) => setScriptToken(e.target.value)}
                    placeholder="API Token"
                    className="flex-1 rounded-xl border border-slate-300 px-3.5 py-2.5 text-xs outline-none focus:border-orange-500"
                  />
                  <button
                    type="submit"
                    className="rounded-xl bg-slate-900 hover:bg-slate-800 text-white px-4 py-2.5 text-xs font-semibold whitespace-nowrap cursor-pointer"
                  >
                    Save & Sync
                  </button>
                </div>
              </form>

              {syncStatusText && (
                <div className="text-xs font-medium text-slate-600 bg-slate-50 border border-slate-200 rounded-xl px-3.5 py-2.5">
                  {syncStatusText}
                </div>
              )}
            </div>

            <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
              <div className="rounded-2xl bg-white border border-slate-200 p-5 shadow-xs space-y-3">
                <h3 className="text-sm font-bold text-slate-900">
                  Issue Master ({issues.length})
                </h3>
                <div className="flex gap-2">
                  <input
                    type="text"
                    value={newMasterIssue}
                    onChange={(e) => setNewMasterIssue(e.target.value)}
                    placeholder="Add new issue..."
                    className="flex-1 rounded-xl border border-slate-300 px-3 py-2 text-xs outline-none focus:border-orange-500"
                  />
                  <button
                    type="button"
                    onClick={() => addMasterIssue()}
                    className="rounded-xl bg-orange-600 hover:bg-orange-700 text-white px-3 py-2 text-xs font-semibold cursor-pointer"
                  >
                    Add
                  </button>
                </div>
                <div className="max-h-60 overflow-y-auto divide-y divide-slate-100 text-xs">
                  {issues.map((item) => (
                    <div key={item} className="py-1.5 text-slate-700">
                      {item}
                    </div>
                  ))}
                </div>
              </div>

              <div className="rounded-2xl bg-white border border-slate-200 p-5 shadow-xs space-y-3">
                <h3 className="text-sm font-bold text-slate-900">
                  Spare Master ({spares.length})
                </h3>
                <div className="flex gap-2">
                  <input
                    type="text"
                    value={newMasterSpare}
                    onChange={(e) => setNewMasterSpare(e.target.value)}
                    placeholder="Add new spare..."
                    className="flex-1 rounded-xl border border-slate-300 px-3 py-2 text-xs outline-none focus:border-orange-500"
                  />
                  <button
                    type="button"
                    onClick={() => addMasterSpare()}
                    className="rounded-xl bg-orange-600 hover:bg-orange-700 text-white px-3 py-2 text-xs font-semibold cursor-pointer"
                  >
                    Add
                  </button>
                </div>
                <div className="max-h-60 overflow-y-auto divide-y divide-slate-100 text-xs">
                  {spares.map((item) => (
                    <div key={item} className="py-1.5 text-slate-700">
                      {item}
                    </div>
                  ))}
                </div>
              </div>

              <div className="rounded-2xl bg-white border border-slate-200 p-5 shadow-xs space-y-3">
                <h3 className="text-sm font-bold text-slate-900">
                  Location Master ({locations.length})
                </h3>
                <div className="flex gap-2">
                  <select
                    value={newMasterCity}
                    onChange={(e) => setNewMasterCity(e.target.value)}
                    className="rounded-xl border border-slate-300 bg-white px-2.5 py-2 text-xs outline-none focus:border-orange-500"
                  >
                    {CITIES.map((c) => (
                      <option key={c} value={c}>
                        {c}
                      </option>
                    ))}
                  </select>
                  <input
                    type="text"
                    value={newMasterLocation}
                    onChange={(e) => setNewMasterLocation(e.target.value)}
                    placeholder="Location name..."
                    className="flex-1 rounded-xl border border-slate-300 px-3 py-2 text-xs outline-none focus:border-orange-500"
                  />
                  <button
                    type="button"
                    onClick={() => {
                      addMasterLocation(newMasterCity, newMasterLocation);
                      setNewMasterLocation('');
                    }}
                    className="rounded-xl bg-orange-600 hover:bg-orange-700 text-white px-3 py-2 text-xs font-semibold cursor-pointer"
                  >
                    Add
                  </button>
                </div>
                <div className="max-h-60 overflow-y-auto divide-y divide-slate-100 text-xs">
                  {locations.map((loc, idx) => (
                    <div
                      key={`${loc.city}-${loc.location}-${idx}`}
                      className="py-1.5 flex justify-between"
                    >
                      <span className="text-slate-800 font-medium">
                        {loc.location}
                      </span>
                      <span className="text-slate-400">{loc.city}</span>
                    </div>
                  ))}
                </div>
              </div>
            </div>
          </div>
        )}
      </main>

      {/* Mobile Bottom Tab Navigation for easy installable-app thumb navigation */}
      <nav
        aria-label="Mobile Navigation"
        className="sm:hidden fixed bottom-0 left-0 right-0 z-20 bg-white/95 backdrop-blur-md border-t border-slate-200 pb-safe"
      >
        <div className="grid grid-cols-3 items-center h-14">
          <button
            type="button"
            onClick={() => setActiveTab('entry')}
            className={`h-full flex flex-col items-center justify-center gap-0.5 text-[11px] font-semibold ${
              activeTab === 'entry' ? 'text-orange-600' : 'text-slate-500'
            }`}
          >
            <PlusCircle className="w-4 h-4" />
            <span>Service Entry</span>
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('dashboard')}
            className={`h-full flex flex-col items-center justify-center gap-0.5 text-[11px] font-semibold ${
              activeTab === 'dashboard' ? 'text-orange-600' : 'text-slate-500'
            }`}
          >
            <ClipboardList className="w-4 h-4" />
            <span>Dashboard</span>
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('masters')}
            className={`h-full flex flex-col items-center justify-center gap-0.5 text-[11px] font-semibold ${
              activeTab === 'masters' ? 'text-orange-600' : 'text-slate-500'
            }`}
          >
            <Database className="w-4 h-4" />
            <span>Masters</span>
          </button>
        </div>
      </nav>

      <OfflineIndicator pendingCount={0} />

      {/* Lightbox Modal */}
      {lightboxImage && (
        <div
          onClick={() => setLightboxImage(null)}
          className="fixed inset-0 z-50 bg-slate-950/75 flex items-center justify-center p-4"
        >
          <div
            onClick={(e) => e.stopPropagation()}
            className="w-full max-w-2xl rounded-2xl bg-white shadow-2xl border border-slate-200 overflow-hidden"
          >
            <div className="px-5 py-3.5 bg-slate-900 text-white flex items-center justify-between gap-2">
              <h3 className="text-sm font-bold truncate">
                {lightboxImage.title}
              </h3>
              <div className="flex items-center gap-2">
                {lightboxImage.src.startsWith('http') && (
                  <a
                    href={lightboxImage.src}
                    target="_blank"
                    rel="noreferrer"
                    className="inline-flex items-center gap-1 rounded-lg bg-white/10 hover:bg-white/20 px-2.5 py-1 text-xs font-semibold"
                  >
                    <span>Open</span>
                    <ExternalLink className="w-3.5 h-3.5" />
                  </a>
                )}
                <button
                  type="button"
                  onClick={() => setLightboxImage(null)}
                  className="p-1.5 rounded-lg hover:bg-white/10 cursor-pointer"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
            </div>
            <div className="p-4 bg-slate-100 flex items-center justify-center max-h-[75vh] overflow-auto">
              <img
                src={lightboxImage.src}
                alt={lightboxImage.title}
                className="max-h-[68vh] w-auto rounded-xl object-contain shadow-sm"
              />
            </div>
          </div>
        </div>
      )}

      {/* Vehicle Service History Modal */}
      {historyVehicle && (
        <div className="fixed inset-0 z-40 bg-slate-900/50 flex items-center justify-center p-4">
          <div className="w-full max-w-3xl rounded-2xl bg-white shadow-xl border border-slate-200 overflow-hidden">
            <div className="px-5 py-4 bg-slate-900 text-white flex items-center justify-between">
              <div>
                <h3 className="text-base font-bold">
                  Service History — {historyVehicle}
                </h3>
                <p className="text-xs text-slate-300">
                  {vehicleHistoryList.length} total visits recorded
                </p>
              </div>
              <button
                type="button"
                onClick={() => setHistoryVehicle(null)}
                className="p-1.5 rounded-lg hover:bg-white/10 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="p-5 max-h-[70vh] overflow-y-auto space-y-3">
              {vehicleHistoryList.map((rec) => (
                <div
                  key={rec.sNo}
                  className="rounded-xl border border-slate-200 p-3.5 text-xs space-y-1.5 bg-slate-50/50"
                >
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <span className="font-bold text-slate-900">
                      #{rec.sNo} • {rec.dateOfService} • {rec.city} (
                      {rec.location})
                    </span>
                    <span className="font-semibold text-orange-700">
                      {rec.serviceType} | ODO: {rec.odoMeter || '—'} | User:{' '}
                      {rec.loggedInUser || '—'}
                    </span>
                  </div>
                  <div className="text-slate-700">
                    <strong>Issues:</strong> {rec.issueDetails || '—'}
                  </div>
                  <div className="text-slate-600">
                    <strong>Spares:</strong> {rec.sparesUsed || 'None'}
                  </div>
                  {rec.imageUrl && (
                    <div className="pt-1">
                      <img
                        src={rec.imageUrl}
                        alt={`${rec.vehicleNumber} visit`}
                        onClick={() =>
                          setLightboxImage({
                            src: rec.imageUrl,
                            title: `${rec.vehicleNumber} (#${rec.sNo})`,
                          })
                        }
                        className="w-20 h-20 rounded-lg object-cover border border-slate-200 cursor-pointer"
                      />
                    </div>
                  )}
                </div>
              ))}
            </div>
          </div>
        </div>
      )}

      {/* Edit Record Modal */}
      {editingRecord && (
        <div className="fixed inset-0 z-40 bg-slate-900/50 flex items-center justify-center p-4">
          <form
            onSubmit={handleSaveEdit}
            className="w-full max-w-xl rounded-2xl bg-white shadow-xl border border-slate-200 overflow-hidden"
          >
            <div className="px-5 py-4 bg-orange-600 text-white flex items-center justify-between">
              <h3 className="text-base font-bold">
                Edit Service Record #{editingRecord.sNo}
              </h3>
              <button
                type="button"
                onClick={() => setEditingRecord(null)}
                className="p-1.5 rounded-lg hover:bg-white/10 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="p-5 space-y-3 text-xs">
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">
                    Date of Service
                  </label>
                  <input
                    type="date"
                    value={editingRecord.dateOfService || ''}
                    onChange={(e) =>
                      setEditingRecord({
                        ...editingRecord,
                        dateOfService: e.target.value,
                      })
                    }
                    className="w-full rounded-xl border border-slate-300 px-3 py-2"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">
                    Vehicle Number
                  </label>
                  <input
                    type="text"
                    value={editingRecord.vehicleNumber || ''}
                    onChange={(e) =>
                      setEditingRecord({
                        ...editingRecord,
                        vehicleNumber: e.target.value.toUpperCase(),
                      })
                    }
                    className="w-full rounded-xl border border-slate-300 px-3 py-2 uppercase"
                  />
                </div>
              </div>
              <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">
                    City
                  </label>
                  <select
                    value={editingRecord.city || 'Bangalore'}
                    onChange={(e) =>
                      setEditingRecord({
                        ...editingRecord,
                        city: e.target.value,
                      })
                    }
                    className="w-full rounded-xl border border-slate-300 bg-white px-3 py-2"
                  >
                    {CITIES.map((c) => (
                      <option key={c} value={c}>
                        {c}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">
                    Service Type
                  </label>
                  <select
                    value={editingRecord.serviceType || 'Hub'}
                    onChange={(e) =>
                      setEditingRecord({
                        ...editingRecord,
                        serviceType: e.target.value,
                      })
                    }
                    className="w-full rounded-xl border border-slate-300 bg-white px-3 py-2"
                  >
                    {SERVICE_TYPES.map((t) => (
                      <option key={t} value={t}>
                        {t}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">
                    ODO Meter
                  </label>
                  <input
                    type="text"
                    value={editingRecord.odoMeter || ''}
                    onChange={(e) =>
                      setEditingRecord({
                        ...editingRecord,
                        odoMeter: e.target.value,
                      })
                    }
                    className="w-full rounded-xl border border-slate-300 px-3 py-2"
                  />
                </div>
              </div>
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">
                    Location
                  </label>
                  <input
                    type="text"
                    value={editingRecord.location || ''}
                    onChange={(e) =>
                      setEditingRecord({
                        ...editingRecord,
                        location: e.target.value,
                      })
                    }
                    className="w-full rounded-xl border border-slate-300 px-3 py-2"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-slate-700 mb-1">
                    Logged In User
                  </label>
                  <input
                    type="text"
                    value={editingRecord.loggedInUser || ''}
                    onChange={(e) =>
                      setEditingRecord({
                        ...editingRecord,
                        loggedInUser: e.target.value,
                      })
                    }
                    className="w-full rounded-xl border border-slate-300 px-3 py-2"
                  />
                </div>
              </div>
              <div>
                <label className="block font-semibold text-slate-700 mb-1">
                  Image URL
                </label>
                <input
                  type="text"
                  value={editingRecord.imageUrl || ''}
                  onChange={(e) =>
                    setEditingRecord({
                      ...editingRecord,
                      imageUrl: e.target.value,
                    })
                  }
                  placeholder="https://... or image link"
                  className="w-full rounded-xl border border-slate-300 px-3 py-2"
                />
              </div>
              <div>
                <label className="block font-semibold text-slate-700 mb-1">
                  Issue Details
                </label>
                <input
                  type="text"
                  value={editingRecord.issueDetails || ''}
                  onChange={(e) =>
                    setEditingRecord({
                      ...editingRecord,
                      issueDetails: e.target.value,
                    })
                  }
                  className="w-full rounded-xl border border-slate-300 px-3 py-2"
                />
              </div>
              <div>
                <label className="block font-semibold text-slate-700 mb-1">
                  Spares Used
                </label>
                <input
                  type="text"
                  value={editingRecord.sparesUsed || ''}
                  onChange={(e) =>
                    setEditingRecord({
                      ...editingRecord,
                      sparesUsed: e.target.value,
                    })
                  }
                  className="w-full rounded-xl border border-slate-300 px-3 py-2"
                />
              </div>
              <div className="pt-2 flex justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setEditingRecord(null)}
                  className="rounded-xl border border-slate-300 px-4 py-2 font-semibold text-slate-700 cursor-pointer"
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  className="rounded-xl bg-orange-600 hover:bg-orange-700 px-4 py-2 font-semibold text-white cursor-pointer"
                >
                  Save Changes
                </button>
              </div>
            </div>
          </form>
        </div>
      )}
    </div>
  );
}
