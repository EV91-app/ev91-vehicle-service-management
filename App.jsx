import React, { useEffect, useMemo, useState } from 'react';

const DEFAULT_SCRIPT_URL =
  import.meta.env.VITE_APPS_SCRIPT_URL ||
  'https://script.google.com/macros/s/AKfycbwVANgeLHCiUl9U4isJuzb9vWOVGWJEqhDRWZGHfmVMLTFpjvl4y_JVNBQ_jLNJk954_Q/exec';
const DEFAULT_API_TOKEN =
  import.meta.env.VITE_API_TOKEN || 'EV91_SERVICE_PORTAL_2026';

const STORAGE_KEYS = {
  USER_EMAIL: 'ev91_logged_in_user',
  CACHE_DATA: 'ev91_portal_cache_v1',
};

const TODAY_ISO = () => new Date().toISOString().slice(0, 10);

const EMPTY_FORM = {
  sNo: '',
  dateOfService: TODAY_ISO(),
  city: 'Bangalore',
  vehicleNumber: '',
  serviceType: 'Hub',
  issueDetails: '',
  sparesUsed: '',
  odoMeter: '',
  location: '',
  imageUrl: '',
};

function compressImageToDataUrl(file, maxWidth = 1280, quality = 0.78) {
  return new Promise((resolve, reject) => {
    if (!file) return resolve('');
    const reader = new FileReader();
    reader.onerror = () => reject(new Error('Failed to read selected image.'));
    reader.onload = () => {
      const img = new Image();
      img.onerror = () => reject(new Error('Invalid image file.'));
      img.onload = () => {
        const scale = Math.min(1, maxWidth / (img.width || maxWidth));
        const width = Math.round((img.width || maxWidth) * scale);
        const height = Math.round((img.height || maxWidth) * scale);

        const canvas = document.createElement('canvas');
        canvas.width = width;
        canvas.height = height;
        const ctx = canvas.getContext('2d');
        ctx.drawImage(img, 0, 0, width, height);
        resolve(canvas.toDataURL('image/jpeg', quality));
      };
      img.src = reader.result;
    };
    reader.readAsDataURL(file);
  });
}

function exportRecordsToExcelCsv(records) {
  const headers = [
    'S.No',
    'Date of Service',
    'City',
    'Vehicle Number',
    'Service Type',
    'Issue Details',
    'Spares Used',
    'ODO Meter',
    'Location',
    'Logged In User',
    'Image',
  ];

  const escapeCell = (val) => {
    const str = String(val ?? '');
    if (/[",\n\r]/.test(str)) {
      return `"${str.replace(/"/g, '""')}"`;
    }
    return str;
  };

  const lines = [
    headers.map(escapeCell).join(','),
    ...(records || []).map((r) =>
      [
        r.sNo,
        r.dateOfService,
        r.city,
        r.vehicleNumber,
        r.serviceType,
        r.issueDetails,
        r.sparesUsed,
        r.odoMeter,
        r.location,
        r.loggedInUser,
        r.imageUrl,
      ]
        .map(escapeCell)
        .join(',')
    ),
  ];

  const blob = new Blob(['\uFEFF' + lines.join('\n')], {
    type: 'text/csv;charset=utf-8;',
  });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.setAttribute('download', `EV91_Service_Records_${TODAY_ISO()}.csv`);
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}

export default function App() {
  const [userEmail, setUserEmail] = useState(
    () => localStorage.getItem(STORAGE_KEYS.USER_EMAIL) || ''
  );
  const [emailInput, setEmailInput] = useState(
    () => localStorage.getItem(STORAGE_KEYS.USER_EMAIL) || ''
  );

  const [activeTab, setActiveTab] = useState('entry');
  const [records, setRecords] = useState([]);
  const [issuesMaster, setIssuesMaster] = useState([]);
  const [sparesMaster, setSparesMaster] = useState([]);
  const [locationsMaster, setLocationsMaster] = useState([]);
  const [vehiclesMaster, setVehiclesMaster] = useState([]);

  const [form, setForm] = useState(EMPTY_FORM);
  const [editingSNo, setEditingSNo] = useState(null);
  const [selectedState, setSelectedState] = useState('');
  const [vehicleQuery, setVehicleQuery] = useState('');
  const [showVehicleSuggestions, setShowVehicleSuggestions] = useState(false);

  const [selectedIssues, setSelectedIssues] = useState([]);
  const [selectedSpares, setSelectedSpares] = useState([]);
  const [imageDataUrl, setImageDataUrl] = useState('');
  const [imageFileName, setImageFileName] = useState('');
  const [lightboxImage, setLightboxImage] = useState('');

  const [newMasterType, setNewMasterType] = useState('vehicle');
  const [newMasterValue, setNewMasterValue] = useState('');
  const [newMasterState, setNewMasterState] = useState('');
  const [newMasterCity, setNewMasterCity] = useState('Bangalore');

  const [searchText, setSearchText] = useState('');
  const [filterServiceType, setFilterServiceType] = useState('All');
  const [loading, setLoading] = useState(false);
  const [submitting, setSubmitting] = useState(false);
  const [statusMsg, setStatusMsg] = useState('');
  const [errorMsg, setErrorMsg] = useState('');
  const [logoFailed, setLogoFailed] = useState(false);

  useEffect(() => {
    if ('serviceWorker' in navigator) {
      navigator.serviceWorker.register('/sw.js').catch(() => {});
    }
  }, []);

  useEffect(() => {
    try {
      const cached = localStorage.getItem(STORAGE_KEYS.CACHE_DATA);
      if (cached) {
        const parsed = JSON.parse(cached);
        if (Array.isArray(parsed.records)) setRecords(parsed.records);
        if (Array.isArray(parsed.issues)) setIssuesMaster(parsed.issues);
        if (Array.isArray(parsed.spares)) setSparesMaster(parsed.spares);
        if (Array.isArray(parsed.locations)) setLocationsMaster(parsed.locations);
        if (Array.isArray(parsed.vehicles)) setVehiclesMaster(parsed.vehicles);
      }
    } catch {
      // Ignore invalid local cache
    }
  }, []);

  async function loadPortalData(showToast = false) {
    setLoading(true);
    setErrorMsg('');
    try {
      const res = await fetch(DEFAULT_SCRIPT_URL, { method: 'GET' });
      const data = await res.json();
      if (!data.ok) {
        throw new Error(data.error || 'Failed to load data from Google Sheets.');
      }

      const nextRecords = Array.isArray(data.records) ? data.records : [];
      const nextIssues = Array.isArray(data.issues) ? data.issues : [];
      const nextSpares = Array.isArray(data.spares) ? data.spares : [];
      const nextLocations = Array.isArray(data.locations) ? data.locations : [];
      const nextVehicles = Array.isArray(data.vehicles) ? data.vehicles : [];

      setRecords(nextRecords);
      setIssuesMaster(nextIssues);
      setSparesMaster(nextSpares);
      setLocationsMaster(nextLocations);
      setVehiclesMaster(nextVehicles);

      localStorage.setItem(
        STORAGE_KEYS.CACHE_DATA,
        JSON.stringify({
          records: nextRecords,
          issues: nextIssues,
          spares: nextSpares,
          locations: nextLocations,
          vehicles: nextVehicles,
        })
      );

      if (showToast) {
        setStatusMsg('Synced latest data from Google Sheets.');
      }
    } catch (err) {
      setErrorMsg(err.message || 'Unable to sync with backend.');
    } finally {
      setLoading(false);
    }
  }

  useEffect(() => {
    if (userEmail) {
      loadPortalData(false);
    }
  }, [userEmail]);

  async function postToScript(payload) {
    const res = await fetch(DEFAULT_SCRIPT_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({
        token: DEFAULT_API_TOKEN,
        ...payload,
      }),
    });
    const data = await res.json();
    if (!data.ok) {
      throw new Error(data.error || 'Apps Script request failed.');
    }
    return data;
  }

  const stateOptions = useMemo(() => {
    const states = (vehiclesMaster || [])
      .map((v) => String(v.state || '').trim())
      .filter(Boolean);
    return Array.from(new Set(states)).sort();
  }, [vehiclesMaster]);

  const normalizedVehicleQuery = useMemo(
    () => String(vehicleQuery || '').toUpperCase().replace(/[^A-Z0-9]/g, ''),
    [vehicleQuery]
  );

  const vehicleMatches = useMemo(() => {
    const pool = (vehiclesMaster || [])
      .filter((v) => v && v.vehicleNumber)
      .filter(
        (v) =>
          !selectedState ||
          String(v.state || '').toLowerCase() === selectedState.toLowerCase()
      )
      .map((v) => ({
        vehicleNumber: String(v.vehicleNumber).toUpperCase().trim(),
        state: String(v.state || '').trim(),
        compact: String(v.vehicleNumber).toUpperCase().replace(/[^A-Z0-9]/g, ''),
      }));

    if (!normalizedVehicleQuery) {
      return pool.slice(0, 12);
    }

    if (normalizedVehicleQuery.length >= 4) {
      const endMatches = pool.filter((item) =>
        item.compact.endsWith(normalizedVehicleQuery)
      );
      if (endMatches.length > 0) {
        return endMatches.slice(0, 12);
      }
    }

    return pool
      .filter((item) => item.compact.includes(normalizedVehicleQuery))
      .slice(0, 12);
  }, [vehiclesMaster, selectedState, normalizedVehicleQuery]);

  const cityLocations = useMemo(() => {
    const matches = (locationsMaster || [])
      .filter(
        (loc) =>
          !form.city ||
          String(loc.city || '').toLowerCase() === String(form.city || '').toLowerCase()
      )
      .map((loc) => loc.location);
    return Array.from(new Set(matches));
  }, [locationsMaster, form.city]);

  const filteredRecords = useMemo(() => {
    return (records || []).filter((r) => {
      const matchesType =
        filterServiceType === 'All' || r.serviceType === filterServiceType;
      const q = searchText.trim().toLowerCase();
      if (!q) return matchesType;
      const haystack = [
        r.vehicleNumber,
        r.city,
        r.location,
        r.issueDetails,
        r.sparesUsed,
        r.loggedInUser,
        r.dateOfService,
      ]
        .join(' ')
        .toLowerCase();
      return matchesType && haystack.includes(q);
    });
  }, [records, filterServiceType, searchText]);

  const stats = useMemo(() => {
    const total = records.length;
    const hub = records.filter((r) => r.serviceType === 'Hub').length;
    const onroad = records.filter((r) => r.serviceType === 'Onroad').length;
    const uniqueVehicles = new Set(
      records.map((r) => String(r.vehicleNumber || '').trim()).filter(Boolean)
    ).size;
    return { total, hub, onroad, uniqueVehicles };
  }, [records]);

  function handleLoginSubmit(e) {
    e.preventDefault();
    const cleanEmail = String(emailInput || '').trim().toLowerCase();
    if (!cleanEmail || !cleanEmail.includes('@')) {
      setErrorMsg('Please enter a valid Email ID.');
      return;
    }
    setErrorMsg('');
    setUserEmail(cleanEmail);
    localStorage.setItem(STORAGE_KEYS.USER_EMAIL, cleanEmail);
  }

  function handleLogout() {
    localStorage.removeItem(STORAGE_KEYS.USER_EMAIL);
    setUserEmail('');
  }

  function toggleMultiValue(list, value, setter) {
    const exists = list.includes(value);
    const next = exists ? list.filter((x) => x !== value) : [...list, value];
    setter(next);
    return next;
  }

  async function handleFileChange(e) {
    const file = e.target.files && e.target.files[0];
    if (!file) return;
    setErrorMsg('');
    try {
      const compressed = await compressImageToDataUrl(file);
      setImageDataUrl(compressed);
      setImageFileName(file.name || `ev91_${Date.now()}.jpg`);
    } catch (err) {
      setErrorMsg(err.message || 'Could not process image.');
    }
  }

  function resetForm() {
    setForm({ ...EMPTY_FORM, dateOfService: TODAY_ISO() });
    setEditingSNo(null);
    setSelectedState('');
    setVehicleQuery('');
    setSelectedIssues([]);
    setSelectedSpares([]);
    setImageDataUrl('');
    setImageFileName('');
  }

  function startEditRecord(rec) {
    setActiveTab('entry');
    setEditingSNo(rec.sNo);
    const matchedVeh = vehiclesMaster.find(
      (v) => v.vehicleNumber.toUpperCase() === String(rec.vehicleNumber || '').toUpperCase()
    );
    setSelectedState(matchedVeh?.state || '');
    setVehicleQuery(rec.vehicleNumber || '');
    setForm({
      sNo: rec.sNo,
      dateOfService: rec.dateOfService || TODAY_ISO(),
      city: rec.city || 'Bangalore',
      vehicleNumber: rec.vehicleNumber || '',
      serviceType: rec.serviceType || 'Hub',
      issueDetails: rec.issueDetails || '',
      sparesUsed: rec.sparesUsed || '',
      odoMeter: rec.odoMeter || '',
      location: rec.location || '',
      imageUrl: rec.imageUrl || '',
    });
    setSelectedIssues(
      rec.issueDetails
        ? rec.issueDetails.split(',').map((s) => s.trim()).filter(Boolean)
        : []
    );
    setSelectedSpares(
      rec.sparesUsed
        ? rec.sparesUsed.split(',').map((s) => s.trim()).filter(Boolean)
        : []
    );
    setImageDataUrl(rec.imageUrl || '');
    setImageFileName(`${rec.vehicleNumber || 'EV91'}_${rec.sNo}`);
  }

  async function handleRecordSubmit(e) {
    e.preventDefault();
    setErrorMsg('');
    setStatusMsg('');

    const finalVehicle = String(form.vehicleNumber || vehicleQuery || '')
      .toUpperCase()
      .trim();

    if (!finalVehicle) {
      setErrorMsg('Please select or enter a Vehicle Number.');
      return;
    }

    const issueText =
      selectedIssues.length > 0 ? selectedIssues.join(', ') : form.issueDetails.trim();
    const spareText =
      selectedSpares.length > 0 ? selectedSpares.join(', ') : form.sparesUsed.trim();

    const recordPayload = {
      sNo: editingSNo || '',
      dateOfService: form.dateOfService || TODAY_ISO(),
      city: form.city || 'Bangalore',
      vehicleNumber: finalVehicle,
      serviceType: form.serviceType || 'Hub',
      issueDetails: issueText,
      sparesUsed: spareText,
      odoMeter: form.odoMeter,
      location: form.location,
      loggedInUser: userEmail,
      imageUrl: imageDataUrl || form.imageUrl || '',
    };

    setSubmitting(true);
    try {
      await postToScript({
        action: editingSNo ? 'UPDATE_RECORD' : 'ADD_RECORD',
        record: recordPayload,
        imageDataUrl: imageDataUrl.startsWith('data:') ? imageDataUrl : '',
        imageFileName,
      });

      resetForm();
      await loadPortalData(false);
      setStatusMsg(
        editingSNo
          ? `Record #${recordPayload.sNo} updated in Google Sheets.`
          : `Service record for ${finalVehicle} saved with user ${userEmail}.`
      );
      setActiveTab('records');
    } catch (err) {
      setErrorMsg(err.message || 'Failed to save record.');
    } finally {
      setSubmitting(false);
    }
  }

  async function handleDeleteRecord(sNo) {
    if (!window.confirm(`Delete service record #${sNo}?`)) return;
    setErrorMsg('');
    setStatusMsg('');
    try {
      await postToScript({ action: 'DELETE_RECORD', sNo });
      await loadPortalData(false);
      setStatusMsg(`Record #${sNo} deleted.`);
    } catch (err) {
      setErrorMsg(err.message || 'Failed to delete record.');
    }
  }

  async function handleAddMaster(e) {
    e.preventDefault();
    if (!newMasterValue.trim()) return;
    setErrorMsg('');
    setStatusMsg('');
    try {
      await postToScript({
        action: 'ADD_MASTER',
        type: newMasterType,
        value: newMasterValue.trim(),
        state: newMasterState.trim(),
        city: newMasterCity.trim(),
      });
      setNewMasterValue('');
      setNewMasterState('');
      await loadPortalData(false);
      setStatusMsg('Master list updated in Google Sheets.');
    } catch (err) {
      setErrorMsg(err.message || 'Failed to add master item.');
    }
  }

  if (!userEmail) {
    return (
      <div className="min-h-screen bg-orange-50/60 flex items-center justify-center p-4">
        <div className="w-full max-w-md rounded-2xl bg-white shadow-lg overflow-hidden border border-orange-100">
          <div className="bg-orange-600 px-6 py-5 text-white flex items-center gap-3">
            {!logoFailed ? (
              <img
                src="/icon-192.png"
                alt="EV91 Logo"
                onError={() => setLogoFailed(true)}
                className="h-11 w-11 rounded-xl bg-white p-1 object-contain"
              />
            ) : (
              <div className="h-11 w-11 rounded-xl bg-white text-orange-600 font-bold flex items-center justify-center">
                EV91
              </div>
            )}
            <div>
              <h1 className="text-lg font-bold leading-tight">Vehicle Service Management</h1>
              <p className="text-xs text-orange-100">
                Centralized Fleet Maintenance & Google Sheets Portal
              </p>
            </div>
          </div>

          <form onSubmit={handleLoginSubmit} className="p-6 space-y-4">
            <div>
              <label className="block text-sm font-medium text-gray-700 mb-1">
                Email ID
              </label>
              <input
                type="email"
                required
                placeholder="name@example.com"
                value={emailInput}
                onChange={(e) => setEmailInput(e.target.value)}
                className="w-full rounded-lg border border-gray-300 px-3 py-2.5 text-sm focus:border-orange-500 focus:outline-none"
              />
            </div>

            {errorMsg && (
              <p className="text-sm text-red-600 bg-red-50 border border-red-200 rounded-lg px-3 py-2">
                {errorMsg}
              </p>
            )}

            <button
              type="submit"
              className="w-full rounded-lg bg-orange-600 hover:bg-orange-700 text-white font-semibold py-2.5 text-sm transition"
            >
              Sign In to EV91 Service Portal
            </button>

            <div className="pt-2 flex items-center justify-between text-xs text-gray-500">
              <span>Database: Central Google Sheet</span>
              <span>{records.length} Service Records Loaded</span>
            </div>
          </form>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-gray-50 text-gray-900">
      <header className="sticky top-0 z-30 bg-orange-600 text-white shadow">
        <div className="max-w-6xl mx-auto px-4 py-3 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-3">
            {!logoFailed ? (
              <img
                src="/icon-192.png"
                alt="EV91"
                onError={() => setLogoFailed(true)}
                className="h-9 w-9 rounded-lg bg-white p-0.5 object-contain"
              />
            ) : (
              <div className="h-9 w-9 rounded-lg bg-white text-orange-600 font-bold text-xs flex items-center justify-center">
                EV91
              </div>
            )}
            <div>
              <div className="font-bold text-base leading-tight">EV91 Service Portal</div>
              <div className="text-xs text-orange-100">{userEmail}</div>
            </div>
          </div>

          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => loadPortalData(true)}
              disabled={loading}
              className="rounded-lg bg-white/15 hover:bg-white/25 px-3 py-1.5 text-xs font-medium"
            >
              {loading ? 'Syncing...' : 'Sync Sheet'}
            </button>
            <button
              type="button"
              onClick={handleLogout}
              className="rounded-lg bg-black/20 hover:bg-black/30 px-3 py-1.5 text-xs font-medium"
            >
              Sign Out
            </button>
          </div>
        </div>

        <nav className="bg-orange-700">
          <div className="max-w-6xl mx-auto px-4 flex gap-2">
            {[
              { id: 'entry', label: editingSNo ? `Edit #${editingSNo}` : 'Service Entry' },
              { id: 'records', label: `Dashboard & Records (${records.length})` },
              { id: 'masters', label: 'Masters' },
            ].map((tab) => (
              <button
                key={tab.id}
                type="button"
                onClick={() => setActiveTab(tab.id)}
                className={`px-4 py-2.5 text-xs sm:text-sm font-medium border-b-2 transition ${
                  activeTab === tab.id
                    ? 'border-white text-white bg-orange-600/50'
                    : 'border-transparent text-orange-100 hover:text-white'
                }`}
              >
                {tab.label}
              </button>
            ))}
          </div>
        </nav>
      </header>

      <main className="max-w-6xl mx-auto p-4 space-y-4">
        {statusMsg && (
          <div className="rounded-lg bg-emerald-50 border border-emerald-200 text-emerald-800 px-4 py-2.5 text-sm flex justify-between items-center">
            <span>{statusMsg}</span>
            <button type="button" onClick={() => setStatusMsg('')} className="text-xs font-bold">
              ✕
            </button>
          </div>
        )}

        {errorMsg && (
          <div className="rounded-lg bg-red-50 border border-red-200 text-red-700 px-4 py-2.5 text-sm flex justify-between items-center">
            <span>{errorMsg}</span>
            <button type="button" onClick={() => setErrorMsg('')} className="text-xs font-bold">
              ✕
            </button>
          </div>
        )}

        {activeTab === 'entry' && (
          <form
            onSubmit={handleRecordSubmit}
            className="bg-white rounded-2xl shadow-sm border border-gray-200 p-5 space-y-5"
          >
            <div className="flex items-center justify-between border-b pb-3">
              <div>
                <h2 className="text-lg font-bold">
                  {editingSNo ? `Update Service Record #${editingSNo}` : 'New Vehicle Service Entry'}
                </h2>
                <p className="text-xs text-gray-500">
                  Type last 4 digits of a vehicle number to see matching full vehicle numbers and State.
                </p>
              </div>
              {editingSNo && (
                <button
                  type="button"
                  onClick={resetForm}
                  className="text-xs text-gray-600 underline"
                >
                  Cancel Edit
                </button>
              )}
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Date of Service
                </label>
                <input
                  type="date"
                  required
                  value={form.dateOfService}
                  onChange={(e) => setForm((prev) => ({ ...prev, dateOfService: e.target.value }))}
                  className="w-full rounded-lg border border-gray-300 px-3 py-2 text-sm"
                />
              </div>

              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  City
                </label>
                <input
                  type="text"
                  required
                  value={form.city}
                  onChange={(e) => setForm((prev) => ({ ...prev, city: e.target.value }))}
                  className="w-full rounded-lg border border-gray-300 px-3 py-2 text-sm"
                />
              </div>

              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Service Type
                </label>
                <select
                  value={form.serviceType}
                  onChange={(e) => setForm((prev) => ({ ...prev, serviceType: e.target.value }))}
                  className="w-full rounded-lg border border-gray-300 px-3 py-2 text-sm"
                >
                  <option value="Hub">Hub</option>
                  <option value="Onroad">Onroad</option>
                </select>
              </div>

              {stateOptions.length > 0 && (
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">
                    State Filter
                  </label>
                  <select
                    value={selectedState}
                    onChange={(e) => setSelectedState(e.target.value)}
                    className="w-full rounded-lg border border-gray-300 px-3 py-2 text-sm"
                  >
                    <option value="">All States</option>
                    {stateOptions.map((st) => (
                      <option key={st} value={st}>
                        {st}
                      </option>
                    ))}
                  </select>
                </div>
              )}

              <div className="relative">
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Vehicle Number (Last 4 digits or full)
                </label>
                <input
                  type="text"
                  required
                  value={vehicleQuery}
                  placeholder="Type e.g. 1234 or KA01AB1234"
                  onFocus={() => setShowVehicleSuggestions(true)}
                  onBlur={() => setTimeout(() => setShowVehicleSuggestions(false), 160)}
                  onChange={(e) => {
                    const upper = e.target.value.toUpperCase();
                    setVehicleQuery(upper);
                    setForm((prev) => ({ ...prev, vehicleNumber: upper }));
                    setShowVehicleSuggestions(true);
                  }}
                  className="w-full rounded-lg border border-gray-300 px-3 py-2 text-sm uppercase font-semibold"
                />

                {showVehicleSuggestions && vehicleMatches.length > 0 && (
                  <div className="absolute left-0 right-0 mt-1 max-h-56 overflow-y-auto rounded-xl border border-gray-200 bg-white shadow-lg z-20">
                    {vehicleMatches.map((item) => (
                      <button
                        key={`${item.vehicleNumber}-${item.state}`}
                        type="button"
                        onMouseDown={() => {
                          setVehicleQuery(item.vehicleNumber);
                          if (item.state) setSelectedState(item.state);
                          setForm((prev) => ({
                            ...prev,
                            vehicleNumber: item.vehicleNumber,
                          }));
                          setShowVehicleSuggestions(false);
                        }}
                        className="w-full px-3 py-2 text-left text-sm hover:bg-orange-50 flex items-center justify-between border-b last:border-b-0 border-gray-100"
                      >
                        <span className="font-bold text-gray-900">
                          {item.vehicleNumber}
                        </span>
                        <span className="text-xs font-medium text-orange-700 bg-orange-50 px-2 py-0.5 rounded">
                          {item.state || 'State N/A'}
                        </span>
                      </button>
                    ))}
                  </div>
                )}
              </div>

              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  ODO Meter
                </label>
                <input
                  type="text"
                  value={form.odoMeter}
                  placeholder="e.g. 18450"
                  onChange={(e) => setForm((prev) => ({ ...prev, odoMeter: e.target.value }))}
                  className="w-full rounded-lg border border-gray-300 px-3 py-2 text-sm"
                />
              </div>

              <div className="sm:col-span-2 lg:col-span-3">
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Location
                </label>
                {cityLocations.length > 0 ? (
                  <select
                    value={form.location}
                    onChange={(e) => setForm((prev) => ({ ...prev, location: e.target.value }))}
                    className="w-full rounded-lg border border-gray-300 px-3 py-2 text-sm"
                  >
                    <option value="">Select or enter location below</option>
                    {cityLocations.map((loc) => (
                      <option key={loc} value={loc}>
                        {loc}
                      </option>
                    ))}
                  </select>
                ) : (
                  <input
                    type="text"
                    value={form.location}
                    placeholder="Hub or breakdown location"
                    onChange={(e) => setForm((prev) => ({ ...prev, location: e.target.value }))}
                    className="w-full rounded-lg border border-gray-300 px-3 py-2 text-sm"
                  />
                )}
              </div>
            </div>

            {issuesMaster.length > 0 && (
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1.5">
                  Select Issues (Multi-select)
                </label>
                <div className="flex flex-wrap gap-2">
                  {issuesMaster.map((issue) => {
                    const active = selectedIssues.includes(issue);
                    return (
                      <button
                        key={issue}
                        type="button"
                        onClick={() => toggleMultiValue(selectedIssues, issue, setSelectedIssues)}
                        className={`px-3 py-1.5 rounded-full text-xs font-medium border transition ${
                          active
                            ? 'bg-orange-600 text-white border-orange-600'
                            : 'bg-gray-50 text-gray-700 border-gray-300 hover:bg-gray-100'
                        }`}
                      >
                        {issue}
                      </button>
                    );
                  })}
                </div>
              </div>
            )}

            <div>
              <label className="block text-sm font-medium text-gray-700 mb-1">
                Issue Details
              </label>
              <input
                type="text"
                value={selectedIssues.length > 0 ? selectedIssues.join(', ') : form.issueDetails}
                onChange={(e) => {
                  setSelectedIssues([]);
                  setForm((prev) => ({ ...prev, issueDetails: e.target.value }));
                }}
                placeholder="Describe issue details"
                className="w-full rounded-lg border border-gray-300 px-3 py-2 text-sm"
              />
            </div>

            {sparesMaster.length > 0 && (
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1.5">
                  Select Spares Used (Multi-select)
                </label>
                <div className="flex flex-wrap gap-2">
                  {sparesMaster.map((spare) => {
                    const active = selectedSpares.includes(spare);
                    return (
                      <button
                        key={spare}
                        type="button"
                        onClick={() => toggleMultiValue(selectedSpares, spare, setSelectedSpares)}
                        className={`px-3 py-1.5 rounded-full text-xs font-medium border transition ${
                          active
                            ? 'bg-orange-600 text-white border-orange-600'
                            : 'bg-gray-50 text-gray-700 border-gray-300 hover:bg-gray-100'
                        }`}
                      >
                        {spare}
                      </button>
                    );
                  })}
                </div>
              </div>
            )}

            <div>
              <label className="block text-sm font-medium text-gray-700 mb-1">
                Spares Used
              </label>
              <input
                type="text"
                value={selectedSpares.length > 0 ? selectedSpares.join(', ') : form.sparesUsed}
                onChange={(e) => {
                  setSelectedSpares([]);
                  setForm((prev) => ({ ...prev, sparesUsed: e.target.value }));
                }}
                placeholder="Enter spares used"
                className="w-full rounded-lg border border-gray-300 px-3 py-2 text-sm"
              />
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-4 items-center">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Service Photo (Saved to Drive → Column K)
                </label>
                <input
                  type="file"
                  accept="image/*"
                  onChange={handleFileChange}
                  className="block w-full text-sm text-gray-600 file:mr-3 file:rounded-lg file:border-0 file:bg-orange-50 file:px-3 file:py-2 file:text-xs file:font-semibold file:text-orange-700 hover:file:bg-orange-100"
                />
              </div>

              {imageDataUrl && (
                <div className="flex items-center gap-3">
                  <img
                    src={imageDataUrl}
                    alt="Preview"
                    className="h-16 w-16 rounded-lg object-cover border"
                  />
                  <button
                    type="button"
                    onClick={() => {
                      setImageDataUrl('');
                      setImageFileName('');
                      setForm((prev) => ({ ...prev, imageUrl: '' }));
                    }}
                    className="text-xs text-red-600 underline"
                  >
                    Remove Photo
                  </button>
                </div>
              )}
            </div>

            <div className="pt-2 flex items-center justify-between border-t">
              <span className="text-xs text-gray-500">
                Logged in as: <strong>{userEmail}</strong>
              </span>
              <button
                type="submit"
                disabled={submitting}
                className="rounded-lg bg-orange-600 hover:bg-orange-700 disabled:opacity-60 text-white font-semibold px-6 py-2.5 text-sm"
              >
                {submitting
                  ? 'Saving...'
                  : editingSNo
                  ? 'Update Service Record'
                  : 'Submit Service Record'}
              </button>
            </div>
          </form>
        )}

        {activeTab === 'records' && (
          <div className="space-y-4">
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
              {[
                { label: 'Total Records', value: stats.total },
                { label: 'Hub Services', value: stats.hub },
                { label: 'Onroad Services', value: stats.onroad },
                { label: 'Unique Vehicles', value: stats.uniqueVehicles },
              ].map((kpi) => (
                <div
                  key={kpi.label}
                  className="bg-white rounded-xl border border-gray-200 p-4 shadow-sm"
                >
                  <div className="text-xs text-gray-500">{kpi.label}</div>
                  <div className="text-2xl font-bold text-gray-900 mt-1">{kpi.value}</div>
                </div>
              ))}
            </div>

            <div className="bg-white rounded-2xl border border-gray-200 p-4 shadow-sm space-y-4">
              <div className="flex flex-wrap items-center justify-between gap-3">
                <div className="flex flex-wrap items-center gap-2">
                  <input
                    type="text"
                    value={searchText}
                    onChange={(e) => setSearchText(e.target.value)}
                    placeholder="Search vehicle, city, issue, user..."
                    className="rounded-lg border border-gray-300 px-3 py-1.5 text-sm"
                  />
                  <select
                    value={filterServiceType}
                    onChange={(e) => setFilterServiceType(e.target.value)}
                    className="rounded-lg border border-gray-300 px-3 py-1.5 text-sm"
                  >
                    <option value="All">All Types</option>
                    <option value="Hub">Hub</option>
                    <option value="Onroad">Onroad</option>
                  </select>
                </div>

                <button
                  type="button"
                  onClick={() => exportRecordsToExcelCsv(filteredRecords)}
                  className="rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white px-4 py-1.5 text-xs font-semibold"
                >
                  Export to Excel (CSV)
                </button>
              </div>

              <div className="overflow-x-auto">
                <table className="min-w-full text-left text-xs sm:text-sm border-collapse">
                  <thead>
                    <tr className="bg-gray-100 text-gray-700 border-b">
                      <th className="py-2.5 px-3">S.No</th>
                      <th className="py-2.5 px-3">Date</th>
                      <th className="py-2.5 px-3">Vehicle</th>
                      <th className="py-2.5 px-3">Type</th>
                      <th className="py-2.5 px-3">Issues</th>
                      <th className="py-2.5 px-3">Spares</th>
                      <th className="py-2.5 px-3">ODO</th>
                      <th className="py-2.5 px-3">Location</th>
                      <th className="py-2.5 px-3">Logged In User</th>
                      <th className="py-2.5 px-3">Image</th>
                      <th className="py-2.5 px-3">Actions</th>
                    </tr>
                  </thead>
                  <tbody>
                    {filteredRecords.map((rec) => (
                      <tr key={rec.sNo} className="border-b hover:bg-gray-50">
                        <td className="py-2.5 px-3 font-medium">{rec.sNo}</td>
                        <td className="py-2.5 px-3 whitespace-nowrap">{rec.dateOfService}</td>
                        <td className="py-2.5 px-3 font-semibold whitespace-nowrap">
                          {rec.vehicleNumber}
                        </td>
                        <td className="py-2.5 px-3">{rec.serviceType}</td>
                        <td className="py-2.5 px-3 max-w-xs">{rec.issueDetails}</td>
                        <td className="py-2.5 px-3 max-w-xs">{rec.sparesUsed}</td>
                        <td className="py-2.5 px-3">{rec.odoMeter}</td>
                        <td className="py-2.5 px-3">{rec.location}</td>
                        <td className="py-2.5 px-3 text-gray-600">{rec.loggedInUser}</td>
                        <td className="py-2.5 px-3">
                          {rec.imageUrl ? (
                            <button
                              type="button"
                              onClick={() => setLightboxImage(rec.imageUrl)}
                              className="inline-block"
                            >
                              <img
                                src={rec.imageUrl}
                                alt={`Service ${rec.vehicleNumber}`}
                                className="h-10 w-10 rounded object-cover border"
                              />
                            </button>
                          ) : (
                            <span className="text-gray-400">—</span>
                          )}
                        </td>
                        <td className="py-2.5 px-3 whitespace-nowrap space-x-2">
                          <button
                            type="button"
                            onClick={() => startEditRecord(rec)}
                            className="text-orange-600 hover:underline font-medium"
                          >
                            Edit
                          </button>
                          <button
                            type="button"
                            onClick={() => handleDeleteRecord(rec.sNo)}
                            className="text-red-600 hover:underline font-medium"
                          >
                            Delete
                          </button>
                        </td>
                      </tr>
                    ))}
                    {filteredRecords.length === 0 && (
                      <tr>
                        <td colSpan={11} className="py-6 text-center text-gray-500">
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
          <div className="bg-white rounded-2xl border border-gray-200 p-5 shadow-sm space-y-5">
            <h2 className="text-lg font-bold">Add Master Entry (Vehicle + State, Issues, Spares, Locations)</h2>

            <form onSubmit={handleAddMaster} className="grid grid-cols-1 sm:grid-cols-4 gap-3">
              <select
                value={newMasterType}
                onChange={(e) => setNewMasterType(e.target.value)}
                className="rounded-lg border border-gray-300 px-3 py-2 text-sm"
              >
                <option value="vehicle">Vehicle (Number + State)</option>
                <option value="issue">Issue</option>
                <option value="spare">Spare</option>
                <option value="location">Location</option>
              </select>

              <input
                type="text"
                required
                value={newMasterValue}
                onChange={(e) => setNewMasterValue(e.target.value)}
                placeholder={
                  newMasterType === 'vehicle' ? 'Vehicle Number (e.g. KA01AB1234)' : 'Master value'
                }
                className="rounded-lg border border-gray-300 px-3 py-2 text-sm"
              />

              {newMasterType === 'vehicle' && (
                <input
                  type="text"
                  value={newMasterState}
                  onChange={(e) => setNewMasterState(e.target.value)}
                  placeholder="State (e.g. Karnataka)"
                  className="rounded-lg border border-gray-300 px-3 py-2 text-sm"
                />
              )}

              {newMasterType === 'location' && (
                <input
                  type="text"
                  value={newMasterCity}
                  onChange={(e) => setNewMasterCity(e.target.value)}
                  placeholder="City (e.g. Bangalore)"
                  className="rounded-lg border border-gray-300 px-3 py-2 text-sm"
                />
              )}

              <button
                type="submit"
                className="rounded-lg bg-orange-600 hover:bg-orange-700 text-white font-semibold px-4 py-2 text-sm"
              >
                Add to Sheet
              </button>
            </form>

            <div className="text-xs text-gray-600">
              Loaded Vehicles: <strong>{vehiclesMaster.length}</strong> across{' '}
              <strong>{stateOptions.length}</strong> states.
            </div>
          </div>
        )}
      </main>

      {lightboxImage && (
        <div
          onClick={() => setLightboxImage('')}
          className="fixed inset-0 z-50 bg-black/80 flex items-center justify-center p-4"
        >
          <img
            src={lightboxImage}
            alt="Full service preview"
            className="max-h-[85vh] max-w-full rounded-xl shadow-2xl"
          />
        </div>
      )}
    </div>
  );
}