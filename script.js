
import React, { useState, useEffect, useMemo, useCallback } from 'https://esm.sh/react@^19.2.4';
import ReactDOM from 'https://esm.sh/react-dom@^19.2.4/client';
import * as XLSX from 'https://esm.sh/xlsx@^0.18.5';
import JSZip from 'https://esm.sh/jszip@^3.10.1';

// --- Constants ---
const STORAGE_KEY = 'sme_depot_v2_data';
const INITIAL_STATUSES = [
  { id: 's1', label: 'Présent', shortCode: 'P', color: '#22c55e' },
  { id: 's2', label: 'Absent', shortCode: 'A', color: '#ef4444' },
  { id: 's3', label: 'Congé', shortCode: 'C', color: '#eab308' },
  { id: 's4', label: 'Maladie', shortCode: 'M', color: '#f97316' },
];
const MONTH_NAMES = ["Janvier", "Février", "Mars", "Avril", "Mai", "Juin", "Juillet", "Août", "Septembre", "Octobre", "Novembre", "Décembre"];

// --- Utils ---
const exportToExcel = (data, exportYear, exportMonth) => {
  if (!data.employees.length) return alert("Aucun employé à exporter.");
  const now = new Date();
  const year = exportYear ?? now.getFullYear();
  const month = exportMonth ?? now.getMonth();
  const daysInMonth = new Date(year, month + 1, 0).getDate();
  const headers = ['Employé'];
  for (let d = 1; d <= daysInMonth; d++) headers.push(`${d}/${month + 1}`);
  data.statuses.forEach(s => headers.push(`Total ${s.label}`));
  const rows = data.employees.map(emp => {
    const row = [emp.name];
    const statusCounts = {};
    data.statuses.forEach(s => statusCounts[s.id] = 0);
    for (let d = 1; d <= daysInMonth; d++) {
      const dateStr = `${year}-${String(month + 1).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
      const record = data.records.find(r => r.date === dateStr && r.employeeId === emp.id);
      if (record) {
        const status = data.statuses.find(s => s.id === record.statusId);
        row.push(status ? status.shortCode : '');
        if (status) statusCounts[status.id]++;
      } else row.push('');
    }
    data.statuses.forEach(s => row.push(statusCounts[s.id]));
    return row;
  });
  const ws = XLSX.utils.aoa_to_sheet([headers, ...rows]);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Pointage Mensuel");
  XLSX.writeFile(wb, `Rapport_Pointage_SME_${year}_${month + 1}.xlsx`);
};

// --- Components ---
const MenuCard = ({ icon, title, subtitle, color, onClick }) => (
  <button onClick={onClick} className="bg-white p-5 rounded-custom shadow-md border border-slate-100 flex flex-col items-start text-left hover:shadow-lg transition-all active:scale-95">
    <div className={`w-12 h-12 ${color} rounded-2xl flex items-center justify-center text-white mb-4 shadow-inner`}>
      <i className={`fa-solid ${icon} text-xl`}></i>
    </div>
    <h3 className="font-bold text-slate-800 text-base">{title}</h3>
    <p className="text-[10px] text-slate-400 uppercase tracking-tighter">{subtitle}</p>
  </button>
);

const Dashboard = ({ onViewChange, data }) => (
  <div className="fade-in space-y-6 pt-4">
    <div className="grid grid-cols-2 gap-4">
      <MenuCard icon="fa-calendar-check" title="Pointage" subtitle="Saisie quotidienne" color="bg-blue-500" onClick={() => onViewChange('pointage')} />
      <MenuCard icon="fa-calendar-days" title="Calendrier" subtitle="Grille mensuelle" color="bg-emerald-500" onClick={() => onViewChange('grid')} />
      <MenuCard icon="fa-chart-simple" title="Analytique" subtitle="Performances" color="bg-purple-500" onClick={() => onViewChange('stats')} />
      <MenuCard icon="fa-file-excel" title="Excel" subtitle="Rapport global" color="bg-orange-500" onClick={() => exportToExcel(data)} />
      <MenuCard icon="fa-gear" title="Paramètres" subtitle="Configuration" color="bg-slate-600" onClick={() => onViewChange('config')} />
      <MenuCard icon="fa-circle-info" title="Aide" subtitle="Guide d'usage" color="bg-slate-400" onClick={() => alert("Application de pointage interne SME AGADIR.")} />
    </div>
  </div>
);

const Pointage = ({ data, onUpdateRecord }) => {
  const [selectedDate, setSelectedDate] = useState(new Date().toISOString().slice(0, 10));
  const getStatus = (empId) => {
    const record = data.records.find(r => r.date === selectedDate && r.employeeId === empId);
    return record ? data.statuses.find(s => s.id === record.statusId) : null;
  };
  return (
    <div className="fade-in space-y-6">
      <div className="flex items-center justify-between">
        <h2 className="text-xl font-bold primary-text">Pointage Quotidien</h2>
        <input type="date" value={selectedDate} onChange={(e) => setSelectedDate(e.target.value)} className="bg-white border border-slate-200 rounded-xl px-3 py-2 text-sm font-medium primary-text shadow-sm outline-none" />
      </div>
      <div className="space-y-4">
        {data.employees.map(emp => {
          const status = getStatus(emp.id);
          return (
            <div key={emp.id} className="bg-white p-5 rounded-custom shadow-sm border border-slate-100">
              <div className="flex justify-between items-center mb-4">
                <span className="font-bold text-slate-700">{emp.name}</span>
                {status && <span className="text-[10px] font-bold px-2 py-1 rounded-full text-white" style={{ backgroundColor: status.color }}>{status.label}</span>}
              </div>
              <div className="grid grid-cols-4 gap-2">
                {data.statuses.map(s => (
                  <button key={s.id} onClick={() => onUpdateRecord(selectedDate, emp.id, s.id)} className={`py-3 rounded-2xl border-2 ${status?.id === s.id ? 'shadow-md scale-105' : 'border-transparent bg-slate-50 opacity-60'}`} style={{ borderColor: status?.id === s.id ? s.color : 'transparent' }}>
                    <span className="text-lg font-bold" style={{ color: s.color }}>{s.shortCode}</span>
                  </button>
                ))}
              </div>
            </div>
          );
        })}
      </div>
    </div>
  );
};

const MonthlyGrid = ({ data }) => {
  const [year, setYear] = useState(new Date().getFullYear());
  const [month, setMonth] = useState(new Date().getMonth());
  const daysInMonth = new Date(year, month + 1, 0).getDate();
  const days = Array.from({ length: daysInMonth }, (_, i) => i + 1);
  return (
    <div className="fade-in space-y-6">
      <div className="bg-white p-4 rounded-custom flex gap-2">
        <select value={month} onChange={(e) => setMonth(parseInt(e.target.value))} className="flex-1 bg-slate-50 p-2 rounded-xl outline-none">
          {MONTH_NAMES.map((m, i) => <option key={i} value={i}>{m}</option>)}
        </select>
        <select value={year} onChange={(e) => setYear(parseInt(e.target.value))} className="w-24 bg-slate-50 p-2 rounded-xl outline-none">
          {[2024, 2025, 2026].map(y => <option key={y} value={y}>{y}</option>)}
        </select>
      </div>
      <div className="overflow-x-auto no-scrollbar rounded-custom shadow-xl border border-slate-100">
        <table className="w-full bg-white text-xs">
          <thead>
            <tr>
              <th className="p-3 text-left sticky left-0 bg-slate-50">Employé</th>
              {days.map(d => <th key={d} className="p-2 border-r border-slate-200">{d}</th>)}
            </tr>
          </thead>
          <tbody>
            {data.employees.map(emp => (
              <tr key={emp.id}>
                <td className="p-3 font-bold sticky left-0 bg-white shadow-sm">{emp.name}</td>
                {days.map(d => {
                  const dateStr = `${year}-${String(month + 1).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
                  const record = data.records.find(r => r.date === dateStr && r.employeeId === emp.id);
                  const status = record ? data.statuses.find(s => s.id === record.statusId) : null;
                  return <td key={d} className="text-center h-8" style={{ backgroundColor: status ? `${status.color}20` : 'transparent', color: status?.color }}>{status?.shortCode || ''}</td>;
                })}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
};

const Stats = ({ data }) => {
  const [month, setMonth] = useState(new Date().getMonth());
  const [year, setYear] = useState(new Date().getFullYear());
  const monthStr = `${year}-${String(month + 1).padStart(2, '0')}`;
  return (
    <div className="fade-in space-y-6">
      <div className="bg-white p-4 rounded-custom flex gap-2 shadow-sm">
        <select value={month} onChange={(e) => setMonth(parseInt(e.target.value))} className="flex-1 bg-slate-50 p-2 rounded-xl">{MONTH_NAMES.map((m, i) => <option key={i} value={i}>{m}</option>)}</select>
        <select value={year} onChange={(e) => setYear(parseInt(e.target.value))} className="w-24 bg-slate-50 p-2 rounded-xl">{[2024, 2025, 2026].map(y => <option key={y} value={y}>{y}</option>)}</select>
        <button onClick={() => exportToExcel(data, year, month)} className="bg-emerald-600 text-white p-2 rounded-xl"><i className="fa-solid fa-file-excel"></i></button>
      </div>
      {data.employees.map(emp => {
        const counts = {};
        data.statuses.forEach(s => counts[s.id] = data.records.filter(r => r.employeeId === emp.id && r.date.startsWith(monthStr) && r.statusId === s.id).length);
        return (
          <div key={emp.id} className="bg-white p-5 rounded-custom shadow-md border border-slate-100">
            <h3 className="font-bold text-slate-800 mb-4">{emp.name}</h3>
            <div className="grid grid-cols-2 gap-4">
              {data.statuses.map(s => (
                <div key={s.id} className="bg-slate-50 p-3 rounded-2xl flex justify-between items-center">
                  <span className="text-xs text-slate-500">{s.label}</span>
                  <span className="font-bold" style={{ color: s.color }}>{counts[s.id]}</span>
                </div>
              ))}
            </div>
          </div>
        );
      })}
    </div>
  );
};

const Config = ({ data, onAddEmployee, onDeleteEmployee, onAddStatus, onDeleteStatus }) => {
  const [empName, setEmpName] = useState('');
  return (
    <div className="fade-in space-y-8">
      <section className="bg-white p-6 rounded-custom shadow-md">
        <h2 className="text-lg font-bold mb-4">Gestion Employés</h2>
        <form onSubmit={(e) => { e.preventDefault(); onAddEmployee(empName); setEmpName(''); }} className="flex gap-2 mb-6">
          <input type="text" placeholder="Nom complet" value={empName} onChange={(e) => setEmpName(e.target.value)} className="flex-1 bg-slate-50 border border-slate-200 rounded-xl px-4 py-2" />
          <button type="submit" className="primary-bg text-white px-4 py-2 rounded-xl font-bold">Ajouter</button>
        </form>
        <div className="space-y-2">
          {data.employees.map(emp => (
            <div key={emp.id} className="flex justify-between items-center p-3 bg-slate-50 rounded-xl">
              <span>{emp.name}</span>
              <button onClick={() => onDeleteEmployee(emp.id)} className="text-red-400"><i className="fa-solid fa-trash-can"></i></button>
            </div>
          ))}
        </div>
      </section>
      <button onClick={() => { localStorage.clear(); window.location.reload(); }} className="w-full py-4 bg-red-100 text-red-600 rounded-2xl font-bold">Réinitialiser l'application</button>
    </div>
  );
};

const Layout = ({ children, currentView, onNavigate }) => {
  return (
    <div className="min-h-screen flex flex-col max-w-lg mx-auto bg-slate-50 shadow-2xl overflow-hidden relative">
      <header className="sticky top-0 z-50 primary-bg text-white px-4 py-5 flex items-center justify-between shadow-lg">
        <div className="flex items-center gap-2">
          {currentView !== 'dashboard' && <button onClick={() => onNavigate('dashboard')} className="w-10 h-10 rounded-full bg-white/10 flex items-center justify-center"><i className="fa-solid fa-arrow-left"></i></button>}
          <div><h1 className="font-bold text-lg">SME DEPOT</h1><p className="text-[10px] opacity-80">Gestion Pointage</p></div>
        </div>
        <button onClick={() => onNavigate('dashboard')} className="w-10 h-10 rounded-full bg-white/10 flex items-center justify-center"><i className="fa-solid fa-house"></i></button>
      </header>
      <main className="flex-1 p-4 overflow-y-auto no-scrollbar">{children}</main>
    </div>
  );
};

const App = () => {
  const [currentView, setCurrentView] = useState('dashboard');
  const [data, setData] = useState(() => JSON.parse(localStorage.getItem(STORAGE_KEY)) || { employees: [], statuses: INITIAL_STATUSES, records: [] });
  useEffect(() => localStorage.setItem(STORAGE_KEY, JSON.stringify(data)), [data]);

  const addEmployee = (name) => setData(prev => ({ ...prev, employees: [...prev.employees, { id: Date.now().toString(), name }] }));
  const deleteEmployee = (id) => setData(prev => ({ ...prev, employees: prev.employees.filter(e => e.id !== id), records: prev.records.filter(r => r.employeeId !== id) }));
  const updateRecord = (date, employeeId, statusId) => {
    setData(prev => {
      const records = prev.records.filter(r => !(r.date === date && r.employeeId === employeeId));
      if (prev.records.find(r => r.date === date && r.employeeId === employeeId && r.statusId === statusId)) return { ...prev, records };
      return { ...prev, records: [...records, { date, employeeId, statusId }] };
    });
  };

  const renderView = () => {
    switch(currentView) {
      case 'dashboard': return <Dashboard onViewChange={setCurrentView} data={data} />;
      case 'pointage': return <Pointage data={data} onUpdateRecord={updateRecord} />;
      case 'grid': return <MonthlyGrid data={data} />;
      case 'stats': return <Stats data={data} />;
      case 'config': return <Config data={data} onAddEmployee={addEmployee} onDeleteEmployee={deleteEmployee} />;
      default: return <Dashboard onViewChange={setCurrentView} data={data} />;
    }
  };

  return <Layout currentView={currentView} onNavigate={setCurrentView}>{renderView()}</Layout>;
};

ReactDOM.createRoot(document.getElementById('root')).render(React.createElement(App));
