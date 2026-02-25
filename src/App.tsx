/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useEffect, useMemo } from 'react';
import * as XLSX from 'xlsx';
import mammoth from 'mammoth';
import { GoogleGenAI, Type } from "@google/genai";
import { 
  LayoutDashboard, 
  Users, 
  FileUp, 
  AlertCircle, 
  CheckCircle2, 
  XCircle, 
  LogOut, 
  Calendar,
  Search,
  ChevronRight,
  ChevronLeft,
  Activity,
  Thermometer,
  Wind,
  Heart
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { 
  BarChart, 
  Bar, 
  XAxis, 
  YAxis, 
  CartesianGrid, 
  Tooltip, 
  ResponsiveContainer, 
  Cell 
} from 'recharts';

// --- Types ---

interface User {
  id: string;
  displayName: string;
  email: string;
}

interface Employee {
  id: string;
  name: string;
  department: string;
}

interface DailyLog {
  employee_id: string;
  check_type: 'pre' | 'post';
  pressure: string;
  pulse: number;
  temp: number;
  alcohol: number;
  timestamp: string;
}

interface ReportItem extends Employee {
  logs: DailyLog[];
}

interface ReportData {
  date: string;
  totalEmployees: number;
  checkedIn: number;
  data: ReportItem[];
}

// --- Constants ---

const THRESHOLDS = {
  PULSE_HIGH: 100,
  TEMP_HIGH: 37.2,
  ALCOHOL_POSITIVE: 0,
  PRESSURE_SYSTOLIC_HIGH: 140,
  PRESSURE_DIASTOLIC_HIGH: 90,
};

const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY || '' });

// --- Components ---

const StatCard = ({ title, value, icon: Icon, color, subtitle }: any) => (
  <div className="bg-white p-6 rounded-2xl shadow-sm border border-slate-100 flex items-start justify-between">
    <div>
      <p className="text-sm font-medium text-slate-500 uppercase tracking-wider mb-1">{title}</p>
      <h3 className="text-3xl font-bold text-slate-900">{value}</h3>
      {subtitle && <p className="text-xs text-slate-400 mt-1">{subtitle}</p>}
    </div>
    <div className={`p-3 rounded-xl ${color}`}>
      <Icon className="w-6 h-6 text-white" />
    </div>
  </div>
);

export default function App() {
  const [user, setUser] = useState<User | null>(null);
  const [loading, setLoading] = useState(true);
  const [activeTab, setActiveTab] = useState<'dashboard' | 'employees' | 'logs' | 'analysis'>('dashboard');
  const [selectedDate, setSelectedDate] = useState(new Date().toISOString().split('T')[0]);
  const [reportData, setReportData] = useState<ReportData | null>(null);
  const [searchTerm, setSearchTerm] = useState('');
  const [isParsing, setIsParsing] = useState(false);

  // --- Auth Logic ---

  useEffect(() => {
    fetchUser();
  }, []);

  const fetchUser = async () => {
    try {
      const res = await fetch('/api/user');
      const data = await res.json();
      setUser(data);
      if (data) fetchReport(selectedDate);
    } catch (e) {
      console.error(e);
    } finally {
      setLoading(false);
    }
  };

  const handleLogout = async () => {
    await fetch('/api/logout', { method: 'POST' });
    setUser(null);
  };

  // --- Data Logic ---

  const fetchReport = async (date: string) => {
    try {
      const res = await fetch(`/api/report?date=${date}`);
      const data = await res.json();
      setReportData(data);
    } catch (e) {
      console.error(e);
    }
  };

  useEffect(() => {
    if (user) fetchReport(selectedDate);
  }, [selectedDate, user]);

  const handleEmployeeUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setIsParsing(true);
    try {
      let employees: any[] = [];

      if (file.name.endsWith('.xlsx') || file.name.endsWith('.xls') || file.name.endsWith('.csv')) {
        const reader = new FileReader();
        const data = await new Promise<any[]>((resolve) => {
          reader.onload = (evt) => {
            const bstr = evt.target?.result;
            const wb = XLSX.read(bstr, { type: 'binary' });
            const ws = wb.Sheets[wb.SheetNames[0]];
            resolve(XLSX.utils.sheet_to_json(ws));
          };
          reader.readAsBinaryString(file);
        });

        employees = data.map(row => ({
          id: String(row.ID || row['Табельный номер'] || row['ID'] || ''),
          name: String(row.Name || row['ФИО'] || row['Name'] || ''),
          department: String(row.Department || row['Отдел'] || row['Department'] || ''),
        })).filter(e => e.id && e.name);
      } else {
        // PDF or Word - Use Gemini
        const base64 = await new Promise<string>((resolve) => {
          const reader = new FileReader();
          reader.onload = () => resolve((reader.result as string).split(',')[1]);
          reader.readAsDataURL(file);
        });

        const response = await ai.models.generateContent({
          model: "gemini-1.5-flash",
          contents: [
            {
              role: "user",
              parts: [
                { inlineData: { data: base64, mimeType: file.type || "application/pdf" } },
                { text: "Extract a list of employees from this document. Return a JSON array of objects with keys: id (string), name (string), department (string). Only return the JSON array." }
              ]
            }
          ],
          config: { responseMimeType: "application/json" }
        });

        employees = JSON.parse(response.text || '[]');
      }

      if (employees.length > 0) {
        await fetch('/api/employees/upload', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ employees }),
        });
        fetchReport(selectedDate);
        alert(`Список сотрудников обновлен (${employees.length} чел.)`);
      } else {
        alert('Не удалось найти данные в файле');
      }
    } catch (error) {
      console.error(error);
      alert('Ошибка при обработке файла');
    } finally {
      setIsParsing(false);
      e.target.value = '';
    }
  };

  const handleLogUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setIsParsing(true);
    try {
      let logs: any[] = [];

      if (file.name.endsWith('.xlsx') || file.name.endsWith('.xls') || file.name.endsWith('.csv')) {
        const reader = new FileReader();
        const data = await new Promise<any[]>((resolve) => {
          reader.onload = (evt) => {
            const bstr = evt.target?.result;
            const wb = XLSX.read(bstr, { type: 'binary' });
            const ws = wb.Sheets[wb.SheetNames[0]];
            resolve(XLSX.utils.sheet_to_json(ws));
          };
          reader.readAsBinaryString(file);
        });

        logs = data.map(row => ({
          employee_id: String(row.ID || row['Табельный номер'] || row['ID'] || ''),
          check_type: String(row.Type || row['Тип'] || 'pre').toLowerCase().includes('посл') ? 'post' : 'pre',
          pressure: String(row.Pressure || row['Давление'] || '120/80'),
          pulse: Number(row.Pulse || row['Пульс'] || 70),
          temp: Number(row.Temp || row['Температура'] || 36.6),
          alcohol: Number(row.Alcohol || row['Алкотест'] || 0),
        })).filter(l => l.employee_id);
      } else {
        // PDF or Word - Use Gemini
        const base64 = await new Promise<string>((resolve) => {
          const reader = new FileReader();
          reader.onload = () => resolve((reader.result as string).split(',')[1]);
          reader.readAsDataURL(file);
        });

        const response = await ai.models.generateContent({
          model: "gemini-1.5-flash",
          contents: [
            {
              role: "user",
              parts: [
                { inlineData: { data: base64, mimeType: file.type || "application/pdf" } },
                { text: "Extract medical check logs from this document. Return a JSON array of objects with keys: employee_id (string), check_type (string, either 'pre' or 'post'), pressure (string, e.g. '120/80'), pulse (number), temp (number), alcohol (number). Only return the JSON array." }
              ]
            }
          ],
          config: { responseMimeType: "application/json" }
        });

        logs = JSON.parse(response.text || '[]');
      }

      if (logs.length > 0) {
        await fetch('/api/logs/upload', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ logs, date: selectedDate }),
        });
        fetchReport(selectedDate);
        alert(`Журнал загружен (${logs.length} записей)`);
      } else {
        alert('Не удалось найти данные в файле');
      }
    } catch (error) {
      console.error(error);
      alert('Ошибка при обработке файла');
    } finally {
      setIsParsing(false);
      e.target.value = '';
    }
  };

  // --- Analysis Helpers ---

  const analysis = useMemo(() => {
    if (!reportData) return { missed: [], alerts: [] };
    
    const missed = reportData.data.filter(item => item.logs.length === 0);
    const alerts = reportData.data.flatMap(item => 
      item.logs.map(log => {
        const [sys, dia] = log.pressure.split('/').map(Number);
        const issues = [];
        if (log.pulse > THRESHOLDS.PULSE_HIGH) issues.push(`Пульс: ${log.pulse}`);
        if (log.temp > THRESHOLDS.TEMP_HIGH) issues.push(`Темп: ${log.temp}`);
        if (log.alcohol > THRESHOLDS.ALCOHOL_POSITIVE) issues.push(`Алкоголь: ${log.alcohol}`);
        if (sys > THRESHOLDS.PRESSURE_SYSTOLIC_HIGH || dia > THRESHOLDS.PRESSURE_DIASTOLIC_HIGH) issues.push(`Давление: ${log.pressure}`);
        
        return issues.length > 0 ? { ...item, log, issues } : null;
      }).filter(Boolean)
    );

    return { missed, alerts };
  }, [reportData]);

  const filteredData = useMemo(() => {
    if (!reportData) return [];
    return reportData.data.filter(item => 
      item.name.toLowerCase().includes(searchTerm.toLowerCase()) ||
      item.id.includes(searchTerm)
    );
  }, [reportData, searchTerm]);

  // --- UI Render ---

  if (loading) return (
    <div className="min-h-screen bg-slate-50 flex items-center justify-center">
      <div className="animate-spin rounded-full h-12 w-12 border-b-2 border-indigo-600"></div>
    </div>
  );

  return (
    <div className="min-h-screen bg-slate-50 flex">
      {/* Sidebar */}
      <aside className="w-64 bg-white border-r border-slate-200 flex flex-col">
        <div className="p-6 flex items-center gap-3">
          <div className="w-10 h-10 bg-indigo-600 rounded-xl flex items-center justify-center shadow-md shadow-indigo-100">
            <Activity className="w-6 h-6 text-white" />
          </div>
          <span className="font-bold text-xl text-slate-900">MedControl</span>
        </div>

        <nav className="flex-1 px-4 py-4 space-y-1">
          {[
            { id: 'dashboard', label: 'Дашборд', icon: LayoutDashboard },
            { id: 'employees', label: 'Сотрудники', icon: Users },
            { id: 'logs', label: 'Загрузка данных', icon: FileUp },
            { id: 'analysis', label: 'Анализ', icon: AlertCircle },
          ].map((item) => (
            <button
              key={item.id}
              onClick={() => setActiveTab(item.id as any)}
              className={`w-full flex items-center gap-3 px-4 py-3 rounded-xl text-sm font-medium transition-all ${
                activeTab === item.id 
                  ? 'bg-indigo-50 text-indigo-600 shadow-sm' 
                  : 'text-slate-500 hover:bg-slate-50 hover:text-slate-700'
              }`}
            >
              <item.icon className="w-5 h-5" />
              {item.label}
            </button>
          ))}
        </nav>

        <div className="p-4 border-t border-slate-100">
          <div className="flex items-center gap-3 px-2">
            <div className="w-8 h-8 rounded-full bg-slate-200 flex items-center justify-center text-xs font-bold text-slate-600">
              {user?.displayName?.[0] || 'A'}
            </div>
            <div className="flex-1 min-w-0">
              <p className="text-sm font-semibold text-slate-900 truncate">{user?.displayName}</p>
              <p className="text-xs text-slate-500 truncate">{user?.email}</p>
            </div>
          </div>
        </div>
      </aside>

      {/* Main Content */}
      <main className="flex-1 overflow-y-auto">
        <header className="bg-white border-bottom border-slate-200 px-8 py-4 flex items-center justify-between sticky top-0 z-10">
          <h2 className="text-xl font-bold text-slate-900 capitalize">
            {activeTab === 'dashboard' && 'Обзор состояния'}
            {activeTab === 'employees' && 'Список персонала'}
            {activeTab === 'logs' && 'Управление данными'}
            {activeTab === 'analysis' && 'Анализ отклонений'}
          </h2>
          
          <div className="flex items-center gap-4">
            <div className="relative">
              <Calendar className="absolute left-3 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-400" />
              <input 
                type="date" 
                value={selectedDate}
                onChange={(e) => setSelectedDate(e.target.value)}
                className="pl-10 pr-4 py-2 bg-slate-50 border border-slate-200 rounded-xl text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500/20 transition-all"
              />
            </div>
          </div>
        </header>

        <div className="p-8">
          <AnimatePresence mode="wait">
            {activeTab === 'dashboard' && (
              <motion.div 
                key="dashboard"
                initial={{ opacity: 0, y: 10 }}
                animate={{ opacity: 1, y: 0 }}
                exit={{ opacity: 0, y: -10 }}
                className="space-y-8"
              >
                <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-6">
                  <StatCard 
                    title="Всего сотрудников" 
                    value={reportData?.totalEmployees || 0} 
                    icon={Users} 
                    color="bg-blue-500"
                  />
                  <StatCard 
                    title="Прошли осмотр" 
                    value={reportData?.checkedIn || 0} 
                    icon={CheckCircle2} 
                    color="bg-emerald-500"
                    subtitle={`${Math.round((reportData?.checkedIn || 0) / (reportData?.totalEmployees || 1) * 100)}% от общего числа`}
                  />
                  <StatCard 
                    title="Не явились" 
                    value={analysis.missed.length} 
                    icon={XCircle} 
                    color="bg-rose-500"
                  />
                  <StatCard 
                    title="Отклонения" 
                    value={analysis.alerts.length} 
                    icon={AlertCircle} 
                    color="bg-amber-500"
                  />
                </div>

                <div className="grid grid-cols-1 lg:grid-cols-3 gap-8">
                  <div className="lg:col-span-2 bg-white p-6 rounded-2xl shadow-sm border border-slate-100">
                    <h3 className="text-lg font-bold text-slate-900 mb-6">Статистика по отделам</h3>
                    <div className="h-80">
                      <ResponsiveContainer width="100%" height="100%">
                        <BarChart data={
                          Object.entries(
                            reportData?.data.reduce((acc, curr) => {
                              acc[curr.department] = (acc[curr.department] || 0) + 1;
                              return acc;
                            }, {} as any) || {}
                          ).map(([name, value]) => ({ name, value }))
                        }>
                          <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                          <XAxis dataKey="name" axisLine={false} tickLine={false} tick={{ fill: '#64748b', fontSize: 12 }} />
                          <YAxis axisLine={false} tickLine={false} tick={{ fill: '#64748b', fontSize: 12 }} />
                          <Tooltip 
                            contentStyle={{ borderRadius: '12px', border: 'none', boxShadow: '0 10px 15px -3px rgb(0 0 0 / 0.1)' }}
                            cursor={{ fill: '#f8fafc' }}
                          />
                          <Bar dataKey="value" radius={[6, 6, 0, 0]}>
                            {
                              [0, 1, 2, 3, 4, 5].map((entry, index) => (
                                <Cell key={`cell-${index}`} fill={['#6366f1', '#8b5cf6', '#ec4899', '#f43f5e', '#f59e0b'][index % 5]} />
                              ))
                            }
                          </Bar>
                        </BarChart>
                      </ResponsiveContainer>
                    </div>
                  </div>

                  <div className="bg-white p-6 rounded-2xl shadow-sm border border-slate-100">
                    <h3 className="text-lg font-bold text-slate-900 mb-6">Последние отклонения</h3>
                    <div className="space-y-4">
                      {analysis.alerts.slice(0, 5).map((alert: any, idx) => (
                        <div key={idx} className="flex items-start gap-3 p-3 rounded-xl bg-slate-50 border border-slate-100">
                          <div className="p-2 bg-amber-100 rounded-lg">
                            <AlertCircle className="w-4 h-4 text-amber-600" />
                          </div>
                          <div>
                            <p className="text-sm font-bold text-slate-900">{alert.name}</p>
                            <p className="text-xs text-slate-500">{alert.issues.join(', ')}</p>
                          </div>
                        </div>
                      ))}
                      {analysis.alerts.length === 0 && (
                        <div className="text-center py-12">
                          <CheckCircle2 className="w-12 h-12 text-emerald-200 mx-auto mb-3" />
                          <p className="text-sm text-slate-400">Отклонений не обнаружено</p>
                        </div>
                      )}
                    </div>
                  </div>
                </div>
              </motion.div>
            )}

            {activeTab === 'employees' && (
              <motion.div 
                key="employees"
                initial={{ opacity: 0, y: 10 }}
                animate={{ opacity: 1, y: 0 }}
                exit={{ opacity: 0, y: -10 }}
                className="bg-white rounded-2xl shadow-sm border border-slate-100 overflow-hidden"
              >
                <div className="p-6 border-b border-slate-100 flex flex-col md:flex-row md:items-center justify-between gap-4">
                  <div className="relative flex-1 max-w-md">
                    <Search className="absolute left-3 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-400" />
                    <input 
                      type="text" 
                      placeholder="Поиск по имени или ID..."
                      value={searchTerm}
                      onChange={(e) => setSearchTerm(e.target.value)}
                      className="w-full pl-10 pr-4 py-2 bg-slate-50 border border-slate-200 rounded-xl text-sm focus:outline-none focus:ring-2 focus:ring-indigo-500/20 transition-all"
                    />
                  </div>
                </div>
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse">
                    <thead>
                      <tr className="bg-slate-50/50">
                        <th className="px-6 py-4 text-xs font-bold text-slate-500 uppercase tracking-wider">ID</th>
                        <th className="px-6 py-4 text-xs font-bold text-slate-500 uppercase tracking-wider">ФИО</th>
                        <th className="px-6 py-4 text-xs font-bold text-slate-500 uppercase tracking-wider">Отдел</th>
                        <th className="px-6 py-4 text-xs font-bold text-slate-500 uppercase tracking-wider">Статус сегодня</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {filteredData.map((emp) => (
                        <tr key={emp.id} className="hover:bg-slate-50 transition-colors">
                          <td className="px-6 py-4 text-sm font-medium text-slate-900">{emp.id}</td>
                          <td className="px-6 py-4 text-sm text-slate-700">{emp.name}</td>
                          <td className="px-6 py-4 text-sm text-slate-500">{emp.department}</td>
                          <td className="px-6 py-4">
                            {emp.logs.length > 0 ? (
                              <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full text-xs font-medium bg-emerald-100 text-emerald-700">
                                <CheckCircle2 className="w-3 h-3" />
                                Пройден
                              </span>
                            ) : (
                              <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full text-xs font-medium bg-rose-100 text-rose-700">
                                <XCircle className="w-3 h-3" />
                                Не явился
                              </span>
                            )}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </motion.div>
            )}

            {activeTab === 'logs' && (
              <motion.div 
                key="logs"
                initial={{ opacity: 0, y: 10 }}
                animate={{ opacity: 1, y: 0 }}
                exit={{ opacity: 0, y: -10 }}
                className="grid grid-cols-1 md:grid-cols-2 gap-8"
              >
                <div className="bg-white p-8 rounded-3xl shadow-sm border border-slate-100 text-center relative overflow-hidden">
                  {isParsing && (
                    <div className="absolute inset-0 bg-white/80 backdrop-blur-sm flex flex-col items-center justify-center z-20">
                      <div className="animate-spin rounded-full h-10 w-10 border-b-2 border-blue-600 mb-2"></div>
                      <p className="text-xs font-bold text-blue-600 uppercase tracking-widest">Обработка ИИ...</p>
                    </div>
                  )}
                  <div className="w-16 h-16 bg-blue-50 rounded-2xl flex items-center justify-center mx-auto mb-6">
                    <Users className="w-8 h-8 text-blue-600" />
                  </div>
                  <h3 className="text-xl font-bold text-slate-900 mb-2">Список сотрудников</h3>
                  <p className="text-slate-500 mb-8 text-sm">Поддерживаются форматы: Excel, Word, PDF. Загружайте раз в 15 дней.</p>
                  <label className="inline-flex items-center justify-center px-6 py-3 bg-blue-600 text-white font-bold rounded-xl cursor-pointer hover:bg-blue-700 transition-all shadow-lg shadow-blue-200">
                    <FileUp className="w-5 h-5 mr-2" />
                    Выбрать файл
                    <input type="file" className="hidden" accept=".xlsx,.xls,.csv,.pdf,.doc,.docx" onChange={handleEmployeeUpload} disabled={isParsing} />
                  </label>
                </div>

                <div className="bg-white p-8 rounded-3xl shadow-sm border border-slate-100 text-center relative overflow-hidden">
                  {isParsing && (
                    <div className="absolute inset-0 bg-white/80 backdrop-blur-sm flex flex-col items-center justify-center z-20">
                      <div className="animate-spin rounded-full h-10 w-10 border-b-2 border-indigo-600 mb-2"></div>
                      <p className="text-xs font-bold text-indigo-600 uppercase tracking-widest">Обработка ИИ...</p>
                    </div>
                  )}
                  <div className="w-16 h-16 bg-indigo-50 rounded-2xl flex items-center justify-center mx-auto mb-6">
                    <Activity className="w-8 h-8 text-indigo-600" />
                  </div>
                  <h3 className="text-xl font-bold text-slate-900 mb-2">Ежедневный журнал</h3>
                  <p className="text-slate-500 mb-8 text-sm">Поддерживаются форматы: Excel, Word, PDF. Загружайте данные за {selectedDate}.</p>
                  <label className="inline-flex items-center justify-center px-6 py-3 bg-indigo-600 text-white font-bold rounded-xl cursor-pointer hover:bg-indigo-700 transition-all shadow-lg shadow-indigo-200">
                    <FileUp className="w-5 h-5 mr-2" />
                    Загрузить журнал
                    <input type="file" className="hidden" accept=".xlsx,.xls,.csv,.pdf,.doc,.docx" onChange={handleLogUpload} disabled={isParsing} />
                  </label>
                </div>
              </motion.div>
            )}

            {activeTab === 'analysis' && (
              <motion.div 
                key="analysis"
                initial={{ opacity: 0, y: 10 }}
                animate={{ opacity: 1, y: 0 }}
                exit={{ opacity: 0, y: -10 }}
                className="space-y-8"
              >
                <div className="bg-white rounded-2xl shadow-sm border border-slate-100 overflow-hidden">
                  <div className="p-6 bg-rose-50 border-b border-rose-100">
                    <h3 className="text-lg font-bold text-rose-900 flex items-center gap-2">
                      <XCircle className="w-5 h-5" />
                      Не явились на медосмотр ({analysis.missed.length})
                    </h3>
                  </div>
                  <div className="overflow-x-auto">
                    <table className="w-full text-left border-collapse">
                      <thead>
                        <tr className="bg-slate-50/50">
                          <th className="px-6 py-4 text-xs font-bold text-slate-500 uppercase tracking-wider">ID</th>
                          <th className="px-6 py-4 text-xs font-bold text-slate-500 uppercase tracking-wider">ФИО</th>
                          <th className="px-6 py-4 text-xs font-bold text-slate-500 uppercase tracking-wider">Отдел</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {analysis.missed.map((emp) => (
                          <tr key={emp.id} className="hover:bg-slate-50 transition-colors">
                            <td className="px-6 py-4 text-sm font-medium text-slate-900">{emp.id}</td>
                            <td className="px-6 py-4 text-sm text-slate-700">{emp.name}</td>
                            <td className="px-6 py-4 text-sm text-slate-500">{emp.department}</td>
                          </tr>
                        ))}
                        {analysis.missed.length === 0 && (
                          <tr>
                            <td colSpan={3} className="px-6 py-12 text-center text-slate-400 text-sm">Все сотрудники прошли медосмотр</td>
                          </tr>
                        )}
                      </tbody>
                    </table>
                  </div>
                </div>

                <div className="bg-white rounded-2xl shadow-sm border border-slate-100 overflow-hidden">
                  <div className="p-6 bg-amber-50 border-b border-amber-100">
                    <h3 className="text-lg font-bold text-amber-900 flex items-center gap-2">
                      <AlertCircle className="w-5 h-5" />
                      Сотрудники с отклонениями ({analysis.alerts.length})
                    </h3>
                  </div>
                  <div className="overflow-x-auto">
                    <table className="w-full text-left border-collapse">
                      <thead>
                        <tr className="bg-slate-50/50">
                          <th className="px-6 py-4 text-xs font-bold text-slate-500 uppercase tracking-wider">Сотрудник</th>
                          <th className="px-6 py-4 text-xs font-bold text-slate-500 uppercase tracking-wider">Тип</th>
                          <th className="px-6 py-4 text-xs font-bold text-slate-500 uppercase tracking-wider">Показатели</th>
                          <th className="px-6 py-4 text-xs font-bold text-slate-500 uppercase tracking-wider">Выявленные проблемы</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {analysis.alerts.map((alert: any, idx) => (
                          <tr key={idx} className="hover:bg-slate-50 transition-colors">
                            <td className="px-6 py-4">
                              <p className="text-sm font-bold text-slate-900">{alert.name}</p>
                              <p className="text-xs text-slate-500">ID: {alert.id}</p>
                            </td>
                            <td className="px-6 py-4">
                              <span className={`inline-flex items-center px-2 py-1 rounded-md text-xs font-bold uppercase ${
                                alert.log.check_type === 'pre' ? 'bg-blue-100 text-blue-700' : 'bg-purple-100 text-purple-700'
                              }`}>
                                {alert.log.check_type === 'pre' ? 'Пред' : 'Посл'}
                              </span>
                            </td>
                            <td className="px-6 py-4">
                              <div className="flex gap-4 text-xs">
                                <span className="flex items-center gap-1 text-slate-600"><Heart className="w-3 h-3" /> {alert.log.pressure}</span>
                                <span className="flex items-center gap-1 text-slate-600"><Activity className="w-3 h-3" /> {alert.log.pulse}</span>
                                <span className="flex items-center gap-1 text-slate-600"><Thermometer className="w-3 h-3" /> {alert.log.temp}</span>
                                <span className="flex items-center gap-1 text-slate-600"><Wind className="w-3 h-3" /> {alert.log.alcohol}</span>
                              </div>
                            </td>
                            <td className="px-6 py-4">
                              <div className="flex flex-wrap gap-1">
                                {alert.issues.map((issue: string, i: number) => (
                                  <span key={i} className="px-2 py-0.5 bg-amber-100 text-amber-700 text-[10px] font-bold rounded uppercase">
                                    {issue}
                                  </span>
                                ))}
                              </div>
                            </td>
                          </tr>
                        ))}
                        {analysis.alerts.length === 0 && (
                          <tr>
                            <td colSpan={4} className="px-6 py-12 text-center text-slate-400 text-sm">Отклонений не обнаружено</td>
                          </tr>
                        )}
                      </tbody>
                    </table>
                  </div>
                </div>
              </motion.div>
            )}
          </AnimatePresence>
        </div>
      </main>
    </div>
  );
}
