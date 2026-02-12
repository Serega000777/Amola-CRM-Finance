import React, { useState, useEffect, useMemo } from 'react';
import { createRoot } from 'react-dom/client';
import jsPDF from 'jspdf';
import autoTable from 'jspdf-autotable';
import * as XLSX from 'xlsx';
import { 
  LayoutDashboard, 
  BarChart2, 
  Settings, 
  Plus, 
  ChevronLeft, 
  ChevronRight, 
  Check, 
  X, 
  Calendar as CalendarIcon, 
  Trash2, 
  LogOut, 
  Circle, 
  Clock, 
  TrendingUp, 
  Zap, 
  ChevronDown, 
  FileDown,
  Filter,
  Crown,
  MessageCircle,
  Star,
  Heart,
  Smartphone,
  Database,
  HardDrive,
  Moon,
  Sun
} from 'lucide-react';

// --- Types ---

type View = 'main' | 'detail' | 'analytics' | 'settings';
type AppScale = 'small' | 'medium' | 'large';
type AppTheme = 'light' | 'dark';

interface Vehicle { id: string; brand: string; number: string; }
interface Trip { id: string; vehicleId: string; address: string; price: number; comment: string; paid: boolean; date: string; }
interface Expense { id: string; vehicleId: string; category: string; value: number; date: string; unit: string; }

interface AppState {
  version: '16.3.0',
  isAuthenticated: boolean;
  vehicles: Vehicle[];
  trips: Trip[];
  expenses: Expense[];
  plans: { monthly: number; };
  profile: { name: string; };
  settings: {
    scale: AppScale;
    isPro: boolean;
    theme: AppTheme;
  };
}

type PeriodType = 'day' | 'week' | 'month' | 'halfYear' | 'year' | 'custom';
interface Period {
    type: PeriodType;
    start: Date;
    end: Date;
    label: string;
}

const INITIAL_STATE: AppState = {
  version: '16.3.0',
  isAuthenticated: true,
  vehicles: [],
  trips: [],
  expenses: [],
  plans: { monthly: 500000 },
  profile: { name: 'Александр' },
  settings: {
    scale: 'medium',
    isPro: false,
    theme: 'dark'
  }
};

// --- Helpers ---

const toLocalISOString = (date: Date) => {
  const y = date.getFullYear();
  const m = String(date.getMonth() + 1).padStart(2, '0');
  const d = String(date.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
};

const formatCurrency = (val: number) => new Intl.NumberFormat('ru-RU').format(val) + ' ₽';

const formatDateLabel = (dateStr: string) => {
  const date = new Date(dateStr);
  const months = ['ЯНВ.', 'ФЕВР.', 'МАРТА', 'АПР.', 'МАЯ', 'ИЮНЯ', 'ИЮЛЯ', 'АВГ.', 'СЕНТ.', 'ОКТ.', 'НОЯБ.', 'ДЕК.'];
  return `${date.getDate()} ${months[date.getMonth()]}`;
};

const getMonthName = (date = new Date()) => {
  const months = ['ЯНВАРЬ', 'ФЕВРАЛЬ', 'МАРТ', 'АПРЕЛЬ', 'МАЙ', 'ИЮНЬ', 'ИЮЛЬ', 'АВГУСТ', 'СЕНТЯБРЬ', 'ОКТЯБРЬ', 'НОЯБРЬ', 'ДЕКАБРЬ'];
  return months[date.getMonth()];
};

const isDateInRange = (dateStr: string, start: Date, end: Date) => {
    const d = new Date(dateStr);
    const s = new Date(start); s.setHours(0,0,0,0);
    const e = new Date(end); e.setHours(23,59,59,999);
    return d >= s && d <= e;
};

// Helper to convert ArrayBuffer to Base64
function arrayBufferToBase64(buffer: ArrayBuffer) {
  let binary = '';
  const bytes = new Uint8Array(buffer);
  const len = bytes.byteLength;
  for (let i = 0; i < len; i++) {
    binary += String.fromCharCode(bytes[i]);
  }
  return window.btoa(binary);
}

// --- Components ---

const Modal = ({ isOpen, onClose, title, children, variant = "default", large = false, noBorder = false }: { isOpen: boolean, onClose: () => void, title: string, children?: React.ReactNode, variant?: "default" | "vehicle" | "trip" | "calendar", large?: boolean, noBorder?: boolean }) => {
  if (!isOpen) return null;
  
  const offsetClass = variant === "vehicle" 
    ? "translate-y-[50px]" 
    : variant === "trip" 
      ? "translate-y-[0px]" 
      : "-translate-y-12";

  const widthClass = (variant === "calendar" || large)
    ? 'max-w-[385px]' 
    : 'max-w-[320px]';

  return (
    <div className="fixed inset-0 z-[600] bg-black/60 dark:bg-black/85 flex items-center justify-center p-4 backdrop-blur-md animate-fade-in">
      <div className={`bg-white dark:bg-[#1C1C1E]/95 w-full ${widthClass} rounded-[32px] p-5 ${noBorder ? '' : 'border border-black/5 dark:border-white/10'} shadow-2xl overflow-y-auto max-h-[85vh] transition-transform ${offsetClass}`}>
        <div className="flex justify-between items-center mb-5">
          <h2 className="text-[13px] font-black uppercase tracking-widest text-black/90 dark:text-white/90">{title}</h2>
          <button onClick={onClose} className="p-2 text-[#FF3B30] active:scale-90"><X size={18} /></button>
        </div>
        {children}
      </div>
    </div>
  );
};

const CalendarPicker = ({ selectedDate, onSelect, onClose, mode = 'single', rangeStart, rangeEnd }: any) => {
  const [viewDate, setViewDate] = useState(new Date(selectedDate || rangeStart || new Date()));
  const [pendingDate, setPendingDate] = useState(selectedDate);
  const [pendingRangeStart, setPendingRangeStart] = useState<string | null>(rangeStart || null);
  const [pendingRangeEnd, setPendingRangeEnd] = useState<string | null>(rangeEnd || null);

  const daysInMonth = useMemo(() => {
    const d = new Date(viewDate.getFullYear(), viewDate.getMonth(), 1);
    const days = [];
    while (d.getMonth() === viewDate.getMonth()) {
      days.push(new Date(d));
      d.setDate(d.getDate() + 1);
    }
    return days;
  }, [viewDate]);

  const blanks = useMemo(() => {
    const firstDay = new Date(viewDate.getFullYear(), viewDate.getMonth(), 1).getDay();
    return firstDay === 0 ? 6 : firstDay - 1;
  }, [viewDate]);

  const handleDateClick = (dStr: string) => {
    if (mode === 'single') {
        setPendingDate(dStr);
    } else if (mode === 'range') {
        if (!pendingRangeStart || (pendingRangeStart && pendingRangeEnd)) {
            setPendingRangeStart(dStr);
            setPendingRangeEnd(null);
        } else {
            const s = new Date(pendingRangeStart);
            const e = new Date(dStr);
            if (e < s) {
                setPendingRangeStart(dStr);
                setPendingRangeEnd(pendingRangeStart);
            } else {
                setPendingRangeEnd(dStr);
            }
        }
    }
  };

  const isSelected = (dStr: string) => {
      if (mode === 'single') return dStr === pendingDate;
      if (mode === 'range') {
          if (dStr === pendingRangeStart || dStr === pendingRangeEnd) return true;
          if (pendingRangeStart && pendingRangeEnd) {
              return dStr > pendingRangeStart && dStr < pendingRangeEnd;
          }
      }
      return false;
  };

  const isRangeBound = (dStr: string) => mode === 'range' && (dStr === pendingRangeStart || dStr === pendingRangeEnd);

  return (
    <div className="space-y-6">
      <div className="bg-gray-50 dark:bg-[#2C2C2E] p-4 rounded-[28px] border border-black/5 dark:border-white/5">
        <div className="flex justify-between items-center mb-5 px-1">
           <button onClick={() => setViewDate(new Date(viewDate.getFullYear(), viewDate.getMonth() - 1))} className="w-9 h-9 bg-black/5 dark:bg-white/5 rounded-full flex items-center justify-center text-black/80 dark:text-white/80"><ChevronLeft size={16}/></button>
           <span className="font-bold text-[12px] uppercase tracking-widest text-black dark:text-white">{viewDate.toLocaleDateString('ru-RU', { month: 'long', year: 'numeric' })}</span>
           <button onClick={() => setViewDate(new Date(viewDate.getFullYear(), viewDate.getMonth() + 1))} className="w-9 h-9 bg-black/5 dark:bg-white/5 rounded-full flex items-center justify-center text-black/80 dark:text-white/80"><ChevronRight size={16}/></button>
        </div>
        <div className="grid grid-cols-7 gap-y-3 text-center text-[11px]">
           {['Пн', 'Вт', 'Ср', 'Чт', 'Пт', 'Сб', 'Вс'].map(d => <div key={d} className="text-black/20 dark:text-white/20 font-black">{d}</div>)}
           {Array(blanks).fill(null).map((_, i) => <div key={i} />)}
           {daysInMonth.map(day => {
              const dStr = toLocalISOString(day);
              const selected = isSelected(dStr);
              const bound = isRangeBound(dStr);
              return (
                <button 
                  key={dStr} 
                  onClick={() => handleDateClick(dStr)} 
                  className={`aspect-square flex items-center justify-center font-black rounded-full transition-all text-base 
                    ${bound ? 'bg-[#FF3B30] text-white shadow-lg shadow-[#FF3B30]/30' : ''}
                    ${selected && !bound ? 'bg-[#FF3B30]/30 text-[#FF3B30] dark:text-white' : ''}
                    ${!selected && !bound ? 'hover:bg-black/5 dark:hover:bg-white/5 text-black/90 dark:text-white/90' : ''}
                  `}
                >
                  {day.getDate()}
                </button>
              );
           })}
        </div>
      </div>
      <button 
        onClick={() => {
          if (mode === 'single' && pendingDate) {
              onSelect(pendingDate);
              onClose();
          } else if (mode === 'range' && pendingRangeStart && pendingRangeEnd) {
              onSelect(pendingRangeStart, pendingRangeEnd);
              onClose();
          }
        }} 
        className="w-full bg-[#FF3B30] text-white font-black py-4 rounded-2xl text-[12px] uppercase tracking-[0.2em] shadow-xl shadow-[#FF3B30]/40 active:scale-95 transition-all disabled:opacity-50 disabled:active:scale-100"
        disabled={mode === 'range' && (!pendingRangeStart || !pendingRangeEnd)}
      >
        {mode === 'range' ? (pendingRangeStart && !pendingRangeEnd ? 'Выберите конец' : 'Выбрать период') : 'Выбрать'}
      </button>
    </div>
  );
};

// --- Views ---

const SettingsView = ({ state, setState }: { state: AppState, setState: React.Dispatch<React.SetStateAction<AppState>> }) => {
  const [modal, setModal] = useState<'profile' | 'reset' | 'import' | 'backup_menu' | 'pro' | null>(null);
  const [tempName, setTempName] = useState(state.profile.name);
  const [importFile, setImportFile] = useState<File | null>(null);

  const handleExport = () => {
    const dataStr = "data:text/json;charset=utf-8," + encodeURIComponent(JSON.stringify(state));
    const downloadAnchorNode = document.createElement('a');
    downloadAnchorNode.setAttribute("href", dataStr);
    downloadAnchorNode.setAttribute("download", `amola_backup_${toLocalISOString(new Date())}.json`);
    document.body.appendChild(downloadAnchorNode);
    downloadAnchorNode.click();
    downloadAnchorNode.remove();
  };

  const handleImport = () => {
    if (!importFile) return;
    const reader = new FileReader();
    reader.onload = (e) => {
        try {
            const json = JSON.parse(e.target?.result as string);
            if (json.version && json.vehicles) {
                setState(json);
                setModal(null);
                alert('Данные успешно восстановлены');
            } else {
                alert('Неверный формат файла');
            }
        } catch (err) {
            alert('Ошибка чтения файла');
        }
    };
    reader.readAsText(importFile);
  };

  const handleReset = () => {
      setState(INITIAL_STATE);
      setModal(null);
  };

  const handleDeleteVehicle = (id: string) => {
      if(confirm('Удалить машину и все её данные?')) {
          setState(prev => ({
              ...prev,
              vehicles: prev.vehicles.filter(v => v.id !== id),
              trips: prev.trips.filter(t => t.vehicleId !== id),
              expenses: prev.expenses.filter(e => e.vehicleId !== id)
          }));
      }
  };

  const openTelegram = () => {
      window.open('https://t.me/+79183777692', '_blank');
  };

  const stubAction = (msg: string) => {
      alert(msg);
  }

  const toggleTheme = () => {
      setState(prev => ({...prev, settings: {...prev.settings, theme: prev.settings.theme === 'light' ? 'dark' : 'light'}}));
  };

  return (
    <div className="p-6 space-y-8 animate-fade-in pb-32">
      <h1 className="text-3xl font-black tracking-tight text-black dark:text-white">Настройки</h1>

      {/* Profile Section - Moved to Top */}
      <section className="space-y-3">
        <h2 className="text-[10px] font-black uppercase text-black/30 dark:text-white/30 tracking-widest pl-4">Профиль</h2>
        <div onClick={() => setModal('profile')} className="bg-[#F2F2F7] dark:bg-[#1C1C1E] p-4 rounded-[20px] border border-black/5 dark:border-white/5 flex items-center gap-4 active:scale-[0.98] transition-all cursor-pointer">
            <div className="w-12 h-12 bg-white dark:bg-[#2C2C2E] rounded-full flex items-center justify-center font-black text-lg text-black dark:text-white shadow-sm">
                {state.profile.name[0]}
            </div>
            <div className="flex-1">
                <div className="font-bold text-base text-black dark:text-white">{state.profile.name}</div>
                <div className="text-[10px] text-black/40 dark:text-white/40">Нажмите для редактирования</div>
            </div>
            <ChevronRight size={16} className="text-black/20 dark:text-white/20"/>
        </div>
      </section>

      {/* PRO Block */}
      <div onClick={() => setModal('pro')} className="bg-gradient-to-r from-yellow-500 to-yellow-700 p-6 rounded-[24px] shadow-lg shadow-yellow-600/20 dark:shadow-yellow-900/40 relative overflow-hidden cursor-pointer active:scale-[0.98] transition-all">
          <div className="relative z-10 flex justify-between items-center">
             <div>
                <div className="flex items-center gap-2 mb-1">
                    <Crown size={20} className="text-white"/>
                    <span className="font-black text-white text-sm uppercase tracking-widest">Amola PRO</span>
                </div>
                <div className="text-[10px] text-white/80 font-medium max-w-[200px]">
                    Разблокируйте все возможности: безлимитный автопарк, AI аналитика и облачное хранение.
                </div>
             </div>
             <ChevronRight className="text-white"/>
          </div>
          <div className="absolute top-0 right-0 w-32 h-32 bg-white/10 rounded-full blur-2xl -translate-y-10 translate-x-10"></div>
      </div>

      {/* App Appearance */}
       <section className="space-y-3">
        <h2 className="text-[10px] font-black uppercase text-black/30 dark:text-white/30 tracking-widest pl-4">Внешний вид</h2>
        <div className="bg-[#F2F2F7] dark:bg-[#1C1C1E] p-4 rounded-[20px] border border-black/5 dark:border-white/5 flex flex-col gap-4">
            {/* Theme Toggle */}
            <div className="flex items-center justify-between">
                <div className="flex items-center gap-3">
                    {state.settings.theme === 'dark' ? <Moon size={18} className="text-black/60 dark:text-white/60" /> : <Sun size={18} className="text-black/60 dark:text-white/60" />}
                    <span className="text-sm font-bold text-black dark:text-white">Тема оформления</span>
                </div>
                <button onClick={toggleTheme} className={`w-14 h-8 rounded-full p-1 transition-colors ${state.settings.theme === 'dark' ? 'bg-[#FF3B30]' : 'bg-gray-300'}`}>
                    <div className={`w-6 h-6 rounded-full bg-white shadow-md transform transition-transform ${state.settings.theme === 'dark' ? 'translate-x-6' : 'translate-x-0'}`} />
                </button>
            </div>

            <div className="h-[1px] bg-black/5 dark:bg-white/5 w-full" />

            {/* Scale */}
            <div>
                <div className="flex items-center gap-3 mb-2">
                    <Smartphone size={18} className="text-black/60 dark:text-white/60" />
                    <span className="text-sm font-bold text-black dark:text-white">Масштаб интерфейса</span>
                </div>
                <div className="grid grid-cols-3 gap-2 bg-black/5 dark:bg-black/40 p-1 rounded-xl">
                    {(['small', 'medium', 'large'] as AppScale[]).map((s) => (
                        <button 
                            key={s}
                            onClick={() => setState(prev => ({...prev, settings: {...prev.settings, scale: s}}))}
                            className={`py-2 rounded-lg text-[10px] font-black uppercase transition-all ${state.settings.scale === s ? 'bg-white dark:bg-[#FF3B30] text-black dark:text-white shadow-sm' : 'text-black/40 dark:text-white/40 hover:text-black dark:hover:text-white'}`}
                        >
                            {s === 'small' ? 'Мелкий' : s === 'medium' ? 'Обычный' : 'Крупный'}
                        </button>
                    ))}
                </div>
            </div>
        </div>
      </section>

      {/* Vehicle Management */}
       <section className="space-y-3">
        <h2 className="text-[10px] font-black uppercase text-black/30 dark:text-white/30 tracking-widest pl-4">Управление парком</h2>
        <div className="bg-[#F2F2F7] dark:bg-[#1C1C1E] rounded-[20px] border border-black/5 dark:border-white/5 overflow-hidden">
            {state.vehicles.length === 0 ? 
                <div className="p-5 text-center text-black/20 dark:text-white/20 text-xs font-bold uppercase">Нет машин</div> :
                state.vehicles.map((v, i) => (
                    <div key={v.id} className={`p-4 flex items-center justify-between ${i !== state.vehicles.length - 1 ? 'border-b border-black/5 dark:border-white/5' : ''}`}>
                        <div>
                            <div className="font-bold text-black dark:text-white text-sm">{v.brand}</div>
                            <div className="text-[10px] font-mono text-black/40 dark:text-white/40">{v.number}</div>
                        </div>
                        <button onClick={() => handleDeleteVehicle(v.id)} className="p-2 text-black/20 dark:text-white/20 hover:text-red-500 transition-colors">
                            <Trash2 size={16} />
                        </button>
                    </div>
                ))
            }
        </div>
      </section>

      {/* Data & Support Group (iOS Style) */}
      <section className="space-y-3">
        <h2 className="text-[10px] font-black uppercase text-black/30 dark:text-white/30 tracking-widest pl-4">Данные и Поддержка</h2>
        <div className="bg-[#F2F2F7] dark:bg-[#1C1C1E] rounded-[20px] border border-black/5 dark:border-white/5 overflow-hidden">
             {/* Backup */}
            <div onClick={() => setModal('backup_menu')} className="p-4 flex items-center gap-3 active:bg-black/5 dark:active:bg-white/5 transition-colors cursor-pointer border-b border-black/5 dark:border-white/5">
                <div className="w-8 h-8 bg-blue-500/10 dark:bg-blue-500/20 rounded-lg flex items-center justify-center text-blue-600 dark:text-blue-500"><Database size={16}/></div>
                <div className="flex-1 font-bold text-sm text-black dark:text-white">Резервное копирование</div>
                <ChevronRight size={16} className="text-black/20 dark:text-white/20"/>
            </div>
            
            {/* Support */}
             <div onClick={openTelegram} className="p-4 flex items-center gap-3 active:bg-black/5 dark:active:bg-white/5 transition-colors cursor-pointer border-b border-black/5 dark:border-white/5">
                <div className="w-8 h-8 bg-blue-400/10 dark:bg-blue-400/20 rounded-lg flex items-center justify-center text-blue-500 dark:text-blue-400"><MessageCircle size={16}/></div>
                <div className="flex-1 font-bold text-sm text-black dark:text-white">Написать в поддержку</div>
                <ChevronRight size={16} className="text-black/20 dark:text-white/20"/>
            </div>

            {/* Rate */}
            <div onClick={() => stubAction("Спасибо! Функция оценки будет доступна после публикации в сторе.")} className="p-4 flex items-center gap-3 active:bg-black/5 dark:active:bg-white/5 transition-colors cursor-pointer border-b border-black/5 dark:border-white/5">
                <div className="w-8 h-8 bg-yellow-500/10 dark:bg-yellow-500/20 rounded-lg flex items-center justify-center text-yellow-600 dark:text-yellow-500"><Star size={16}/></div>
                <div className="flex-1 font-bold text-sm text-black dark:text-white">Оценить приложение</div>
                <ChevronRight size={16} className="text-black/20 dark:text-white/20"/>
            </div>

            {/* Donate */}
            <div onClick={() => stubAction("Страница донатов скоро появится!")} className="p-4 flex items-center gap-3 active:bg-black/5 dark:active:bg-white/5 transition-colors cursor-pointer">
                <div className="w-8 h-8 bg-pink-500/10 dark:bg-pink-500/20 rounded-lg flex items-center justify-center text-pink-600 dark:text-pink-500"><Heart size={16}/></div>
                <div className="flex-1 font-bold text-sm text-black dark:text-white">Поддержать автора</div>
                <ChevronRight size={16} className="text-black/20 dark:text-white/20"/>
            </div>
        </div>
      </section>

      {/* Danger Zone */}
      <section className="pt-4">
        <button onClick={() => setModal('reset')} className="w-full bg-[#F2F2F7] dark:bg-[#1C1C1E] p-4 rounded-2xl border border-black/5 dark:border-white/5 flex items-center justify-center gap-2 active:scale-95 transition-all text-red-500 hover:bg-red-500/10">
             <Trash2 size={16}/>
             <span className="text-[10px] font-black uppercase tracking-widest">Сбросить все данные</span>
        </button>
      </section>

      <div className="text-center text-[9px] font-black uppercase text-black/10 dark:text-white/10 tracking-[0.3em] pt-4">
          Amola CRM v{state.version}
      </div>

      {/* Modals */}
      <Modal isOpen={modal === 'profile'} onClose={() => setModal(null)} title="Редактировать профиль">
          <div className="space-y-4">
              <div className="space-y-1.5">
                  <label className="text-[9px] font-black text-black/20 dark:text-white/20 uppercase ml-3">ВАШЕ ИМЯ</label>
                  <input className="w-full bg-gray-50 dark:bg-[#2C2C2E] p-4 rounded-xl font-bold text-sm outline-none border border-black/5 dark:border-white/5 focus:border-[#FF3B30] text-black dark:text-white" value={tempName} onChange={e => setTempName(e.target.value)} />
              </div>
              <button onClick={() => {
                  setState(prev => ({...prev, profile: {...prev.profile, name: tempName}}));
                  setModal(null);
              }} className="w-full bg-[#FF3B30] text-white font-black py-4 rounded-xl uppercase tracking-widest text-[10px]">Сохранить</button>
          </div>
      </Modal>

      <Modal isOpen={modal === 'pro'} onClose={() => setModal(null)} title="AMOLA PRO" large={true}>
          <div className="space-y-6 text-center pt-4">
              <div className="w-20 h-20 bg-gradient-to-tr from-yellow-500 to-yellow-700 rounded-3xl flex items-center justify-center mx-auto shadow-xl shadow-yellow-500/30">
                  <Crown size={40} className="text-white" />
              </div>
              <div className="space-y-2">
                  <h3 className="text-xl font-black text-black dark:text-white uppercase tracking-tight">Преимущества подписки</h3>
                  <p className="text-xs text-black/50 dark:text-white/50 leading-relaxed px-4">
                      Получите полный контроль над вашим бизнесом с расширенными возможностями.
                  </p>
              </div>
              
              <div className="space-y-3 text-left px-2">
                  {[
                      "Безлимитное количество машин",
                      "Глубокая AI аналитика расходов",
                      "Приоритетная поддержка 24/7",
                      "Облачная синхронизация (Скоро)",
                      "Экспорт отчетов без водяных знаков"
                  ].map((feat, i) => (
                      <div key={i} className="flex items-center gap-3 bg-black/5 dark:bg-white/5 p-3 rounded-xl border border-black/5 dark:border-white/5">
                          <Check size={16} className="text-green-500" />
                          <span className="text-xs font-bold text-black/90 dark:text-white/90">{feat}</span>
                      </div>
                  ))}
              </div>

              <button onClick={() => stubAction("Покупки будут доступны в ближайшем обновлении.")} className="w-full bg-gradient-to-r from-yellow-500 to-yellow-700 text-white font-black py-4 rounded-xl uppercase tracking-widest text-xs shadow-lg shadow-yellow-600/30 active:scale-95 transition-all">
                  Купить PRO за 499 ₽/мес
              </button>
          </div>
      </Modal>

      <Modal isOpen={modal === 'backup_menu'} onClose={() => setModal(null)} title="Бэкап" variant="default">
          <div className="space-y-4">
               <div className="bg-gray-50 dark:bg-[#2C2C2E] p-4 rounded-xl text-center">
                   <HardDrive size={32} className="mx-auto text-black/20 dark:text-white/20 mb-2"/>
                   <p className="text-[10px] text-black/50 dark:text-white/50 leading-tight">
                       Сохраните файл бэкапа в надежном месте. При импорте текущие данные будут заменены.
                   </p>
               </div>
               <button onClick={handleExport} className="w-full bg-white dark:bg-[#1C1C1E] p-4 rounded-xl border border-black/5 dark:border-white/5 flex items-center justify-center gap-2 active:scale-95 transition-all shadow-sm">
                    <FileDown size={18} className="text-blue-500"/>
                    <span className="text-[10px] font-black uppercase tracking-widest text-black dark:text-white">Скачать файл</span>
                </button>
                <div onClick={() => setModal('import')} className="w-full bg-white dark:bg-[#1C1C1E] p-4 rounded-xl border border-black/5 dark:border-white/5 flex items-center justify-center gap-2 active:scale-95 transition-all cursor-pointer shadow-sm">
                    <FileDown size={18} className="text-green-500 rotate-180"/>
                    <span className="text-[10px] font-black uppercase tracking-widest text-black dark:text-white">Загрузить файл</span>
                </div>
          </div>
      </Modal>

      <Modal isOpen={modal === 'import'} onClose={() => setModal(null)} title="Импорт">
          <div className="space-y-4">
              <div className="bg-gray-50 dark:bg-[#2C2C2E] p-8 rounded-xl border-2 border-dashed border-black/10 dark:border-white/10 flex flex-col items-center justify-center text-center relative">
                  <input type="file" accept=".json" onChange={e => setImportFile(e.target.files?.[0] || null)} className="absolute inset-0 opacity-0 cursor-pointer" />
                  <FileDown size={32} className="text-black/20 dark:text-white/20 mb-2"/>
                  <span className="text-[10px] font-black uppercase text-black/40 dark:text-white/40">{importFile ? importFile.name : 'Нажмите чтобы выбрать файл'}</span>
              </div>
              <button onClick={handleImport} disabled={!importFile} className="w-full bg-[#FF3B30] text-white font-black py-4 rounded-xl uppercase tracking-widest text-[10px] disabled:opacity-50">Восстановить</button>
          </div>
      </Modal>

      <Modal isOpen={modal === 'reset'} onClose={() => setModal(null)} title="Сброс данных">
          <div className="space-y-4 text-center">
              <div className="w-16 h-16 bg-red-500/10 rounded-full flex items-center justify-center mx-auto text-red-500 mb-2">
                  <Trash2 size={32} />
              </div>
              <p className="text-sm font-bold text-black dark:text-white">Вы уверены? Все данные будут удалены безвозвратно.</p>
              <div className="grid grid-cols-2 gap-3 pt-2">
                  <button onClick={() => setModal(null)} className="bg-gray-100 dark:bg-[#2C2C2E] p-4 rounded-xl font-black text-[10px] uppercase tracking-widest text-black dark:text-white">Отмена</button>
                  <button onClick={handleReset} className="bg-red-500 p-4 rounded-xl font-black text-[10px] uppercase tracking-widest text-white shadow-lg shadow-red-500/20">Сбросить</button>
              </div>
          </div>
      </Modal>

    </div>
  );
};

const AnalyticsView = ({ state }: { state: AppState }) => {
  const [period, setPeriod] = useState<Period>(() => {
    const now = new Date();
    return {
        type: 'month',
        start: new Date(now.getFullYear(), now.getMonth(), 1),
        end: new Date(now.getFullYear(), now.getMonth() + 1, 0),
        label: now.toLocaleDateString('ru-RU', { month: 'long', year: 'numeric' })
    };
  });

  const [selectedVehId, setSelectedVehId] = useState('all');
  const [analysisActive, setAnalysisActive] = useState(false);
  const [showPeriodMenu, setShowPeriodMenu] = useState(false);
  const [pickerMode, setPickerMode] = useState<PeriodType | null>(null);
  const [showExpensesList, setShowExpensesList] = useState(false);
  const [isPdfExporting, setIsPdfExporting] = useState(false);
  const [isExcelExporting, setIsExcelExporting] = useState(false);

  // Picker States
  const [pickerYear, setPickerYear] = useState(new Date().getFullYear());
  
  const currentTrips = useMemo(() => {
    let list = state.trips.filter(t => isDateInRange(t.date, period.start, period.end));
    if (selectedVehId !== 'all') list = list.filter(t => t.vehicleId === selectedVehId);
    return list;
  }, [state.trips, selectedVehId, period]);

  const currentExpenses = useMemo(() => {
    let list = state.expenses.filter(e => isDateInRange(e.date, period.start, period.end));
    if (selectedVehId !== 'all') list = list.filter(e => e.vehicleId === selectedVehId);
    return list;
  }, [state.expenses, selectedVehId, period]);

  const rev = currentTrips.filter(t => t.paid).reduce((a, t) => a + t.price, 0);
  const exp = currentExpenses.reduce((a, e) => a + e.value, 0);
  const prof = rev - exp;
  const km = currentExpenses.filter(e => e.category === 'prober').reduce((a, e) => a + e.value, 0);
  
  // Plan is approximate based on month fraction if needed, currently fixed
  const planProgress = Math.min((rev / state.plans.monthly) * 100, 100);

  const vehLabel = selectedVehId === 'all' ? 'Весь парк' : state.vehicles.find(v => v.id === selectedVehId)?.brand + ' ' + state.vehicles.find(v => v.id === selectedVehId)?.number;

  const handlePeriodSelect = (type: PeriodType, pStart: Date, pEnd: Date, label: string) => {
      setPeriod({ type, start: pStart, end: pEnd, label });
      setPickerMode(null);
      setShowPeriodMenu(false);
  };

  const handleExportPDF = async () => {
    try {
      setIsPdfExporting(true);
      const doc = new jsPDF();
      
      const fontUrl = "https://cdnjs.cloudflare.com/ajax/libs/pdfmake/0.1.66/fonts/Roboto/Roboto-Regular.ttf";
      const fontBytes = await fetch(fontUrl).then(res => res.arrayBuffer());
      const fontBase64 = arrayBufferToBase64(fontBytes);
      
      doc.addFileToVFS("Roboto-Regular.ttf", fontBase64);
      doc.addFont("Roboto-Regular.ttf", "Roboto", "normal");
      doc.setFont("Roboto");

      const formatPdfNum = (val: number) => new Intl.NumberFormat('ru-RU').format(val).replace(/\u00A0/g, ' ');

      // Header
      doc.setFontSize(18);
      doc.text("ОТЧЕТ AMOLA CRM", 14, 20);
      
      doc.setFontSize(10);
      doc.setTextColor(100);
      doc.text(`Сформирован: ${new Date().toLocaleDateString('ru-RU')} ${new Date().toLocaleTimeString('ru-RU')}`, 14, 26);
      
      doc.setFontSize(12);
      doc.setTextColor(0);
      doc.text(`Автомобиль: ${vehLabel}`, 14, 35);
      doc.text(`Период: ${period.label}`, 14, 42);

      // Summary
      doc.setFillColor(240, 240, 240);
      doc.rect(14, 50, 180, 25, 'F');
      
      doc.setFontSize(10);
      doc.text("ВЫРУЧКА", 20, 58);
      doc.text("РАСХОДЫ", 70, 58);
      doc.text("ПРИБЫЛЬ", 120, 58);
      doc.text("ПРОБЕГ", 160, 58);

      doc.setFontSize(14);
      doc.setFont("Roboto", "bold");
      doc.text(formatPdfNum(rev) + ' руб.', 20, 68);
      doc.text(formatPdfNum(exp) + ' руб.', 70, 68);
      doc.setTextColor(prof >= 0 ? 0 : 200, prof >= 0 ? 150 : 0, 0); 
      doc.text(formatPdfNum(prof) + ' руб.', 120, 68);
      doc.setTextColor(0);
      doc.text(`${km} км`, 160, 68);
      doc.setFont("Roboto", "normal");

      let finalY = 85;

      // Income Table
      doc.setFontSize(12);
      doc.text("Детализация доходов", 14, finalY);
      finalY += 5;

      const incomeData = currentTrips.map(t => {
        const v = state.vehicles.find(v => v.id === t.vehicleId);
        return [
          t.date,
          `${v?.brand} ${v?.number}`,
          t.address,
          formatPdfNum(t.price) + ' руб.',
          t.paid ? 'Оплачено' : 'Не оплачено'
        ];
      });

      autoTable(doc, {
        startY: finalY,
        head: [['Дата', 'Авто', 'Маршрут', 'Сумма', 'Статус']],
        body: incomeData,
        styles: { font: "Roboto", fontSize: 8 },
        headStyles: { fillColor: [40, 40, 40] }
      });

      // @ts-ignore
      finalY = doc.lastAutoTable.finalY + 15;

      // Expenses Table
      doc.setFontSize(12);
      doc.text("Детализация расходов", 14, finalY);
      finalY += 5;

      const expenseData = currentExpenses.map(e => {
        const v = state.vehicles.find(v => v.id === e.vehicleId);
        const catName = e.category === 'prober' ? 'Пробег' : e.category === 'fuel' ? 'Топливо' : e.category === 'parts' ? 'Запчасти' : e.category === 'salary' ? 'Зарплата' : e.category;
        return [
          e.date,
          `${v?.brand} ${v?.number}`,
          catName,
          `${formatPdfNum(e.value)} ${e.unit === 'РУБ' ? 'руб.' : e.unit}`
        ];
      });

      autoTable(doc, {
        startY: finalY,
        head: [['Дата', 'Авто', 'Категория', 'Сумма']],
        body: expenseData,
        styles: { font: "Roboto", fontSize: 8 },
        headStyles: { fillColor: [40, 40, 40] }
      });

      doc.save(`Amola_Report_${toLocalISOString(new Date())}.pdf`);
    } catch (e) {
      console.error(e);
      alert("Ошибка создания PDF. Проверьте интернет (шрифт).");
    } finally {
      setIsPdfExporting(false);
    }
  };

  const handleExportExcel = () => {
    setIsExcelExporting(true);
    const wb = XLSX.utils.book_new();
    const data: any[][] = [];
    
    // Header
    data.push(["ОТЧЕТ AMOLA CRM"]);
    data.push([`Дата формирования: ${new Date().toLocaleDateString('ru-RU')}`]);
    data.push([]);
    data.push(["Автомобиль", vehLabel]);
    data.push(["Период", period.label]);
    data.push([]);
    
    // Summary
    data.push(["СВОДКА"]);
    data.push(["Выручка", rev]);
    data.push(["Расходы", exp]);
    data.push(["Чистая прибыль", prof]);
    data.push(["Пробег (км)", km]);
    data.push([]);

    // Income
    data.push(["ДЕТАЛИЗАЦИЯ ДОХОДОВ"]);
    data.push(["Дата", "Авто", "Маршрут", "Сумма", "Статус"]);
    currentTrips.forEach(t => {
       const v = state.vehicles.find(v => v.id === t.vehicleId);
       data.push([
         t.date,
         `${v?.brand} ${v?.number}`,
         t.address,
         t.price,
         t.paid ? 'Оплачено' : 'Не оплачено'
       ]);
    });
    data.push([]);

    // Expenses
    data.push(["ДЕТАЛИЗАЦИЯ РАСХОДОВ"]);
    data.push(["Дата", "Авто", "Категория", "Сумма", "Ед. изм."]);
    currentExpenses.forEach(e => {
       const v = state.vehicles.find(v => v.id === e.vehicleId);
       const catName = e.category === 'prober' ? 'Пробег' : e.category === 'fuel' ? 'Топливо' : e.category === 'parts' ? 'Запчасти' : e.category === 'salary' ? 'Зарплата' : e.category;
       data.push([
         e.date,
         `${v?.brand} ${v?.number}`,
         catName,
         e.value,
         e.unit
       ]);
    });

    const ws = XLSX.utils.aoa_to_sheet(data);
    ws['!cols'] = [{wch:15}, {wch:20}, {wch:25}, {wch:15}, {wch:15}];

    XLSX.utils.book_append_sheet(wb, ws, "Отчет");
    XLSX.writeFile(wb, `Amola_Report_${toLocalISOString(new Date())}.xlsx`);
    setIsExcelExporting(false);
  };

  const renderPickerContent = () => {
      if (pickerMode === 'day') {
          return <CalendarPicker selectedDate={toLocalISOString(period.start)} onSelect={(d: string) => {
             const date = new Date(d);
             handlePeriodSelect('day', date, date, date.toLocaleDateString('ru-RU'));
          }} onClose={() => setPickerMode(null)} />;
      }
      if (pickerMode === 'week') {
         return (
             <div className="space-y-4">
                 <div className="text-center text-[10px] uppercase text-black/50 dark:text-white/50 font-black mb-2">Выберите любой день недели</div>
                 <CalendarPicker selectedDate={toLocalISOString(period.start)} onSelect={(d: string) => {
                     const date = new Date(d);
                     const day = date.getDay();
                     const diff = date.getDate() - day + (day === 0 ? -6 : 1); 
                     const monday = new Date(date.setDate(diff));
                     const sunday = new Date(monday); sunday.setDate(monday.getDate() + 6);
                     handlePeriodSelect('week', monday, sunday, `${formatDateLabel(toLocalISOString(monday))} - ${formatDateLabel(toLocalISOString(sunday))}`);
                 }} onClose={() => setPickerMode(null)} />
             </div>
         );
      }
      if (pickerMode === 'month') {
          return (
              <div className="space-y-4">
                  <div className="flex justify-between items-center bg-gray-50 dark:bg-[#2C2C2E] p-3 rounded-2xl border border-black/5 dark:border-white/5">
                      <button onClick={() => setPickerYear(y => y - 1)} className="p-2 text-black dark:text-white"><ChevronLeft size={16}/></button>
                      <span className="font-black text-black dark:text-white">{pickerYear}</span>
                      <button onClick={() => setPickerYear(y => y + 1)} className="p-2 text-black dark:text-white"><ChevronRight size={16}/></button>
                  </div>
                  <div className="grid grid-cols-3 gap-2">
                      {Array.from({length: 12}, (_, i) => {
                          const date = new Date(pickerYear, i, 1);
                          return (
                              <button key={i} onClick={() => {
                                  const end = new Date(pickerYear, i + 1, 0);
                                  handlePeriodSelect('month', date, end, date.toLocaleDateString('ru-RU', { month: 'long', year: 'numeric' }));
                              }} className="p-4 bg-white dark:bg-white/5 rounded-xl text-[10px] font-black uppercase hover:bg-gray-100 dark:hover:bg-white/10 text-black dark:text-white shadow-sm border border-black/5 dark:border-white/5">
                                  {getMonthName(date)}
                              </button>
                          )
                      })}
                  </div>
              </div>
          );
      }
      if (pickerMode === 'year') {
          return (
              <div className="grid grid-cols-3 gap-3">
                  {[2024, 2025, 2026, 2027, 2028, 2029].map(y => (
                      <button key={y} onClick={() => {
                          handlePeriodSelect('year', new Date(y, 0, 1), new Date(y, 11, 31), `${y} год`);
                      }} className="p-5 bg-white dark:bg-white/5 rounded-2xl font-black text-black dark:text-white hover:bg-gray-100 dark:hover:bg-white/10 shadow-sm border border-black/5 dark:border-white/5">
                          {y}
                      </button>
                  ))}
              </div>
          );
      }
      if (pickerMode === 'halfYear') {
        const ranges = [
            { startM: 0, endM: 6, label: 'ЯНВ-ИЮЛ' },
            { startM: 1, endM: 7, label: 'ФЕВ-АВГ' },
            { startM: 2, endM: 8, label: 'МАР-СЕН' },
            { startM: 3, endM: 9, label: 'АПР-ОКТ' },
            { startM: 4, endM: 10, label: 'МАЙ-НОЯ' },
            { startM: 5, endM: 11, label: 'ИЮН-ДЕК' },
        ];
        return (
            <div className="space-y-5">
                 <div className="flex justify-between items-center bg-gray-50 dark:bg-[#2C2C2E] p-3 rounded-2xl border border-black/5 dark:border-white/5">
                      <button onClick={() => setPickerYear(y => y - 1)} className="p-2 text-black dark:text-white"><ChevronLeft size={16}/></button>
                      <span className="font-black text-black dark:text-white">{pickerYear}</span>
                      <button onClick={() => setPickerYear(y => y + 1)} className="p-2 text-black dark:text-white"><ChevronRight size={16}/></button>
                  </div>
                  <div className="grid grid-cols-3 gap-3">
                      {ranges.map(r => (
                          <button key={r.label} onClick={() => {
                              const s = new Date(pickerYear, r.startM, 1);
                              const e = new Date(pickerYear, r.endM + 1, 0);
                              handlePeriodSelect('halfYear', s, e, `${r.label} ${pickerYear}`);
                          }} className="aspect-square bg-white dark:bg-white/5 rounded-2xl flex items-center justify-center font-black text-[10px] uppercase text-black dark:text-white hover:bg-gray-100 dark:hover:bg-white/10 border border-black/5 dark:border-white/5 shadow-sm">
                              {r.label}
                          </button>
                      ))}
                  </div>
            </div>
        )
      }
      if (pickerMode === 'custom') {
          return <CalendarPicker 
            mode="range" 
            onSelect={(s: string, e: string) => {
                handlePeriodSelect('custom', new Date(s), new Date(e), `${formatDateLabel(s)} - ${formatDateLabel(e)}`);
            }} 
            onClose={() => setPickerMode(null)} 
          />;
      }
      return null;
  };

  return (
    <div className="p-5 space-y-5 pb-28 animate-fade-in overflow-y-auto no-scrollbar">
      <div className="flex justify-between items-center">
        <h1 className="text-2xl font-black tracking-tight text-black dark:text-white">Аналитика</h1>
        <button 
            onClick={() => setShowPeriodMenu(true)}
            className="bg-[#F2F2F7] dark:bg-[#1C1C1E] px-3 py-1.5 rounded-lg border border-black/5 dark:border-white/5 text-[9px] font-black uppercase flex items-center gap-2 text-black dark:text-white hover:bg-black/5 dark:hover:bg-white/5 transition-colors"
        >
           <span>{period.label}</span>
           <ChevronDown size={10}/>
        </button>
      </div>

      <div className="bg-transparent p-4 rounded-[20px] border border-black/5 dark:border-white/10">
         <select className="bg-transparent w-full outline-none font-bold text-sm appearance-none text-black dark:text-white" value={selectedVehId} onChange={e => setSelectedVehId(e.target.value)}>
            <option value="all">Все машины</option>
            {state.vehicles.map(v => <option key={v.id} value={v.id}>{v.brand} {v.number}</option>)}
         </select>
      </div>

      <div className="bg-white dark:bg-transparent p-6 rounded-[32px] border border-black/5 dark:border-white/10 relative overflow-hidden shadow-xl dark:shadow-2xl h-80 flex flex-col justify-center">
         <svg className="absolute bottom-0 right-0 w-full h-32 opacity-10 pointer-events-none" viewBox="0 0 400 100">
            <path d="M0,80 Q50,20 100,70 T200,30 T300,80 T400,20" fill="none" stroke="#FF3B30" strokeWidth="3"/>
         </svg>
         <div className="relative z-10 space-y-8">
            <div className="flex justify-between items-end">
               <div className="space-y-2">
                  <div className="text-black/30 dark:text-white/30 text-[9px] font-black uppercase tracking-[0.2em] flex items-center gap-1.5"><TrendingUp size={12}/> ВЫРУЧКА / ПЛАН</div>
                  <div className="text-4xl font-black text-black dark:text-white tracking-tighter">{formatCurrency(rev)}</div>
                  <div className="text-black/30 dark:text-white/20 text-xs font-medium uppercase tracking-widest">Цель: {formatCurrency(state.plans.monthly)}</div>
               </div>
               <div className="text-[#FF3B30] font-black text-xl">{Math.round(planProgress)}%</div>
            </div>
            <div className="h-3 bg-black/5 dark:bg-white/5 rounded-full overflow-hidden">
               <div className="bg-[#FF3B30] h-full transition-all duration-1000 shadow-[0_0_12px_rgba(255,59,48,0.5)]" style={{ width: `${planProgress}%` }} />
            </div>
         </div>
      </div>

      <div className="grid grid-cols-2 gap-3">
         <div onClick={() => setShowExpensesList(true)} className="bg-white dark:bg-transparent p-6 rounded-[24px] border border-black/5 dark:border-white/10 cursor-pointer active:scale-95 transition-all hover:bg-gray-50 dark:hover:bg-white/5 shadow-sm dark:shadow-none">
            <div className="text-black/40 dark:text-white/40 text-[9px] font-black uppercase tracking-widest mb-2">Расходы</div>
            <div className="text-xl font-black text-black dark:text-white">{formatCurrency(exp)}</div>
         </div>
         <div className="bg-white dark:bg-transparent p-6 rounded-[24px] border border-black/5 dark:border-white/10 shadow-sm dark:shadow-none">
            <div className="text-black/40 dark:text-white/40 text-[9px] font-black uppercase tracking-widest mb-2">Прибыль</div>
            <div className="text-xl font-black text-black dark:text-white">{formatCurrency(prof)}</div>
         </div>
      </div>

      <div className="bg-white dark:bg-transparent p-6 rounded-[32px] border border-black/5 dark:border-white/10 relative overflow-hidden shadow-xl">
        <div className="absolute top-2 right-2 text-red-500 opacity-5"><Zap size={100} /></div>
        <div className="flex items-center gap-2 mb-4 text-black dark:text-white">
          <div className="w-6 h-6 bg-red-500/20 rounded flex items-center justify-center text-red-500"><Zap size={14}/></div>
          <h3 className="font-black text-sm uppercase tracking-widest">AI Анализ</h3>
        </div>
        <div className="text-black/50 dark:text-white/40 text-[10px] leading-relaxed mb-6 font-medium">
          {analysisActive ? `Эффективность парка: ${(rev/km || 0).toFixed(1)} ₽/км. Высокие затраты на ГСМ (35% выручки). Совет: Оптимизируйте маршруты и уменьшите простои в ожидании заказов.` : "Данные за период готовы к полному анализу."}
        </div>
        <div className="flex justify-between items-center">
           <div className="bg-gray-100 dark:bg-white/5 px-3 py-1.5 rounded-lg text-[8px] font-black text-black/40 dark:text-white/30 uppercase flex items-center gap-1.5 tracking-tighter">
              <Zap size={10} className="text-yellow-500"/> {km} КМ ПРОБЕГ
           </div>
           <button onClick={() => setAnalysisActive(true)} className="bg-[#FF3B30] text-white px-5 py-2.5 rounded-xl font-black text-[9px] uppercase tracking-widest active:scale-95 transition-all shadow-lg shadow-[#FF3B30]/30">
              Провести анализ
           </button>
        </div>
      </div>

      <div className="grid grid-cols-2 gap-3">
         <button onClick={handleExportPDF} disabled={isPdfExporting} className="bg-white dark:bg-transparent p-4 rounded-xl flex items-center justify-center gap-3 font-black text-[9px] uppercase tracking-widest border border-black/5 dark:border-white/10 active:scale-95 transition-all text-black/80 dark:text-white/80 hover:bg-gray-50 dark:hover:bg-white/5 disabled:opacity-50 shadow-sm dark:shadow-none">
            <FileDown size={14} className="text-[#FF3B30]"/> {isPdfExporting ? 'Создание...' : 'PDF Экспорт'}
         </button>
         <button onClick={handleExportExcel} disabled={isExcelExporting} className="bg-white dark:bg-transparent p-4 rounded-xl flex items-center justify-center gap-3 font-black text-[9px] uppercase tracking-widest border border-black/5 dark:border-white/10 active:scale-95 transition-all text-black/80 dark:text-white/80 hover:bg-gray-50 dark:hover:bg-white/5 disabled:opacity-50 shadow-sm dark:shadow-none">
            <FileDown size={14} className="text-[#FF3B30]"/> {isExcelExporting ? 'Создание...' : 'Excel Экспорт'}
         </button>
      </div>

      <Modal isOpen={showPeriodMenu} onClose={() => setShowPeriodMenu(false)} title="Выберите период" noBorder={true} large={true}>
         <div className="grid grid-cols-2 gap-3">
             {[
                 { id: 'day', label: 'День' },
                 { id: 'week', label: 'Неделя' },
                 { id: 'month', label: 'Месяц' },
                 { id: 'halfYear', label: 'Полгода' },
                 { id: 'year', label: 'Год' },
                 { id: 'custom', label: 'Свой период' },
             ].map(opt => (
                 <button key={opt.id} onClick={() => { setShowPeriodMenu(false); setPickerMode(opt.id as PeriodType); }} className="p-5 bg-white dark:bg-white/5 rounded-2xl font-black text-[11px] uppercase text-black dark:text-white hover:bg-gray-100 dark:hover:bg-white/10 border border-black/5 dark:border-white/5 shadow-sm">
                     {opt.label}
                 </button>
             ))}
         </div>
      </Modal>

      <Modal isOpen={!!pickerMode} onClose={() => setPickerMode(null)} title="Выберите дату" variant="calendar">
          {renderPickerContent()}
      </Modal>

      <Modal isOpen={showExpensesList} onClose={() => setShowExpensesList(false)} title={`РАСХОДЫ: ${period.label}`} large={true} noBorder={true}>
         <div className="space-y-1">
             <div className="grid grid-cols-[1fr_1fr_1fr] px-2 mb-2 text-[8px] font-black uppercase text-black/30 dark:text-white/30 tracking-widest">
                 <div>Дата / Авто</div>
                 <div>Категория</div>
                 <div className="text-right">Сумма</div>
             </div>
             {currentExpenses.length === 0 ? <div className="text-center py-10 opacity-20 font-bold uppercase text-[10px] text-black dark:text-white">Нет расходов</div> : 
              currentExpenses.map(e => {
                  const v = state.vehicles.find(v => v.id === e.vehicleId);
                  return (
                      <div key={e.id} className="bg-white dark:bg-white/5 p-4 rounded-xl flex items-center justify-between border border-black/5 dark:border-white/5 shadow-sm dark:shadow-none">
                           <div className="flex flex-col w-1/3">
                               <span className="text-[10px] font-bold text-black dark:text-white">{formatDateLabel(e.date)}</span>
                               <span className="text-[8px] font-black uppercase text-black/30 dark:text-white/30 truncate">{v?.brand} {v?.number}</span>
                           </div>
                           <div className="w-1/3 text-[10px] font-black uppercase text-black/70 dark:text-white/70 truncate px-1">
                               {e.category === 'prober' ? 'Пробег' : e.category === 'fuel' ? 'Топливо' : e.category === 'parts' ? 'Запчасти' : e.category === 'salary' ? 'Зарплата' : e.category}
                           </div>
                           <div className="w-1/3 text-right text-sm font-black text-black dark:text-white">{e.value} {e.unit === 'РУБ' ? '₽' : e.unit}</div>
                      </div>
                  )
              })
             }
         </div>
      </Modal>
    </div>
  );
};

const MainView = ({ state, setState, onSelectVeh, onAddVeh }: any) => {
  const [showTripsModal, setShowTripsModal] = useState(false);
  const currentMonth = new Date().getMonth();
  const monthlyTrips = state.trips.filter(t => new Date(t.date).getMonth() === currentMonth);
  const monthlyRev = monthlyTrips.filter(t => t.paid).reduce((a, t) => a + t.price, 0);

  return (
    <div className="p-6 space-y-10 animate-fade-in overflow-y-auto no-scrollbar scale-110 origin-top transform">
      <header className="flex justify-between items-center">
        <h1 className="text-3xl font-black tracking-tight text-black dark:text-white">Главная</h1>
        <div className="w-9 h-9 rounded-lg bg-[#FF3B30] flex items-center justify-center font-black text-xs shadow-lg shadow-[#FF3B30]/20 text-white">A</div>
      </header>

      <div className="flex items-center relative py-5">
         <div className="flex-1 px-4 space-y-1">
            <div className="text-black/30 dark:text-white/20 text-[9px] font-black uppercase tracking-widest">Выручка</div>
            <div className="text-2xl font-black tracking-tighter text-black dark:text-white">{formatCurrency(monthlyRev)}</div>
         </div>
         
         <div className="w-[1px] h-12 bg-black/10 dark:bg-white/10 shrink-0" />
         
         <div className="flex-1 px-4 space-y-1 cursor-pointer active:opacity-60 transition-opacity" onClick={() => setShowTripsModal(true)}>
            <div className="text-black/30 dark:text-white/20 text-[9px] font-black uppercase tracking-widest">Ходки</div>
            <div className="text-2xl font-black flex items-center gap-2 tracking-tighter text-black dark:text-white">
               {monthlyTrips.length} 
               <ChevronRight size={18} className="text-[#FF3B30] ml-auto"/>
            </div>
         </div>
      </div>

      <section className="space-y-6 pt-4">
        <div className="flex justify-between items-center px-1 text-black dark:text-white">
          <h2 className="text-[11px] font-black uppercase text-black/30 dark:text-white/20 tracking-[0.25em]">ВАША ТЕХНИКА</h2>
          <button onClick={onAddVeh} className="w-9 h-9 bg-white dark:bg-[#1C1C1E] rounded-full flex items-center justify-center border border-black/5 dark:border-white/5 active:scale-90 shadow-md dark:shadow-black"><Plus size={18}/></button>
        </div>
        
        <div className="space-y-4">
          {state.vehicles.map((v) => (
            <div 
              key={v.id} 
              onClick={() => onSelectVeh(v.id)} 
              className="bg-white dark:bg-transparent p-6 flex items-center gap-6 active:scale-[0.98] transition-all cursor-pointer rounded-[32px] border border-black/5 dark:border-white/5 shadow-lg dark:shadow-none"
            >
              <div className="w-14 h-14 bg-gray-50 dark:bg-white/5 rounded-[20px] flex items-center justify-center text-[#FF3B30]"><LayoutDashboard size={28}/></div>
              <div className="flex-1">
                 <div className="font-black text-xl text-black dark:text-white">{v.brand}</div>
                 <div className="text-[10px] font-mono text-black/30 dark:text-white/30 uppercase tracking-widest mt-1">{v.number}</div>
              </div>
              <ChevronRight size={20} className="text-black/10 dark:text-white/10"/>
            </div>
          ))}
        </div>
      </section>

      <Modal isOpen={showTripsModal} onClose={() => setShowTripsModal(false)} title={`ХОДКИ ЗА МЕСЯЦ`} large={true} noBorder={true}>
         <div className="space-y-3">
            {monthlyTrips.length === 0 ? <div className="text-center py-10 opacity-20 font-bold uppercase text-[10px] text-black dark:text-white">Ходок пока нет</div> :
              monthlyTrips.map(t => {
                const vehicle = state.vehicles.find(v => v.id === t.vehicleId);
                return (
                  <div key={t.id} className="bg-white dark:bg-white/5 p-4 rounded-2xl flex flex-col border border-black/5 dark:border-white/5 shadow-md">
                     <div className="flex justify-between items-start mb-2">
                       <div className="text-[8px] text-black/30 dark:text-white/30 font-black uppercase tracking-widest">
                          {formatDateLabel(t.date)} — {vehicle?.brand} {vehicle?.number}
                       </div>
                       <button onClick={(e) => {
                         e.stopPropagation();
                         setState((p: any) => ({ ...p, trips: p.trips.map((tr: any) => tr.id === t.id ? {...tr, paid: !tr.paid} : tr) }));
                       }} className="flex items-center gap-1">
                         <span className="text-[8px] font-black text-black/20 dark:text-white/20 uppercase">{t.paid ? 'ОПЛАЧЕНО' : 'НЕ ОПЛАЧЕНО'}</span>
                         {t.paid ? <Check className="text-green-500" size={16} strokeWidth={4}/> : <Circle className="text-black/10 dark:text-white/10" size={16}/>}
                       </button>
                     </div>
                     <div className="flex justify-between items-end">
                        <div className="font-bold text-[11px] leading-tight text-black/80 dark:text-white/80">{t.address}</div>
                        <div className="font-black text-green-500 text-[12px] shrink-0">{formatCurrency(t.price)}</div>
                     </div>
                  </div>
                );
              })
            }
         </div>
      </Modal>
    </div>
  );
};

const DetailView = ({ state, setState, vehicleId, onBack }: any) => {
  const [currentDate, setCurrentDate] = useState(toLocalISOString(new Date()));
  const [showCalendar, setShowCalendar] = useState(false);
  const [modal, setModal] = useState<string | null>(null);
  
  const vehicle = state.vehicles.find((v: any) => v.id === vehicleId);
  const trips = state.trips.filter((t: any) => t.vehicleId === vehicleId && t.date === currentDate);
  const expensesForDate = state.expenses.filter((e: any) => e.vehicleId === vehicleId && e.date === currentDate);
  const [newTrip, setNewTrip] = useState({ address: '', price: '', comment: '' });
  const [newExp, setNewExp] = useState({ category: '', value: '' });

  if (!vehicle) return null;

  const handleExpenseChange = (catId: string, valueStr: string) => {
    const val = Number(valueStr);
    const updatedExp: Expense = { id: Math.random().toString(), vehicleId, category: catId, value: val, date: currentDate, unit: '' };
    setState((p: any) => ({
      ...p,
      expenses: [...p.expenses.filter((e: any) => !(e.date === currentDate && e.category === catId && e.vehicleId === vehicleId)), updatedExp]
    }));
  };

  const defaultCategories = [
    { id: 'prober', label: 'ПРОБЕГ', unit: 'КМ' },
    { id: 'fuel', label: 'ТОПЛИВО', unit: 'РУБ' },
    { id: 'parts', label: 'ЗАПЧАСТИ', unit: 'РУБ' },
    { id: 'salary', label: 'ЗАРПЛАТА', unit: 'РУБ' }
  ];

  const customExpenses = expensesForDate.filter(e => !defaultCategories.find(d => d.id === e.category));

  const allExpenses = [
    ...defaultCategories.map(cat => ({
      id: cat.id,
      label: cat.label,
      value: expensesForDate.find(e => e.category === cat.id)?.value || '',
      unit: cat.unit,
      isCustom: false,
      categoryKey: cat.id 
    })),
    ...customExpenses.map(exp => ({
      id: exp.id,
      label: exp.category,
      value: exp.value || '',
      unit: 'РУБ',
      isCustom: true,
      categoryKey: exp.category
    }))
  ];

  return (
    <div className="flex flex-col h-full bg-white dark:bg-black pb-28 animate-fade-in">
      <header className="p-4 flex items-center justify-between">
        <button onClick={onBack} className="w-9 h-9 bg-gray-100 dark:bg-[#1C1C1E] rounded-full flex items-center justify-center active:scale-90"><ChevronLeft size={18} className="text-black dark:text-white"/></button>
        <div className="text-center">
          <h1 className="text-lg font-black tracking-tight uppercase text-black dark:text-white">{vehicle.brand}</h1>
          <div className="bg-gray-100 dark:bg-[#1C1C1E] px-2 py-0.5 rounded text-[8px] font-mono text-black/30 dark:text-white/30 uppercase tracking-widest mt-0.5">{vehicle.number}</div>
        </div>
        <div className="w-9" />
      </header>

      <div className="flex justify-center items-center gap-4 py-2">
        <button onClick={() => { const d = new Date(currentDate); d.setDate(d.getDate()-1); setCurrentDate(toLocalISOString(d)); }} className="p-2 text-black/10 dark:text-white/10"><ChevronLeft size={20}/></button>
        <div onClick={() => setShowCalendar(true)} className="flex items-center gap-2 cursor-pointer bg-transparent px-5 py-2.5 active:scale-95 transition-all">
           <CalendarIcon size={14} className="text-[#FF3B30]"/>
           <span className="text-base font-black uppercase tracking-tight text-black dark:text-white">{formatDateLabel(currentDate)}</span>
        </div>
        <button onClick={() => { const d = new Date(currentDate); d.setDate(d.getDate()+1); setCurrentDate(toLocalISOString(d)); }} className="p-2 text-black/10 dark:text-white/10"><ChevronRight size={20}/></button>
      </div>

      <div className="px-5 space-y-7 mt-4 overflow-y-auto no-scrollbar">
        <section className="space-y-4">
           <div className="flex justify-between items-center text-black/20 dark:text-white/20 text-[9px] font-black uppercase tracking-[0.2em] px-1">
              <span>ХОДКИ</span>
           </div>
           
           <div className="space-y-0">
              {trips.length === 0 ? (
                <div className="py-10 flex flex-col items-center justify-center opacity-10">
                   <Clock size={28} className="text-black dark:text-white" />
                   <div className="text-[9px] font-black uppercase mt-1.5 text-black dark:text-white">Пусто за день</div>
                </div>
              ) : trips.map((t: any) => (
                 <div key={t.id} className="bg-transparent py-5 border-b border-gray-100 dark:border-[#2C2C2E] flex items-center justify-between transition-colors">
                    <div className="flex-1 pr-4">
                       <div className="font-black text-sm mb-0.5 text-black dark:text-white">{t.address}</div>
                       {t.comment && <div className="text-[10px] text-black/30 dark:text-white/30 mt-1 italic leading-tight">"{t.comment}"</div>}
                    </div>
                    <div className="flex items-center gap-3 shrink-0">
                       <div className="font-black text-green-500 text-[12px]">{formatCurrency(t.price)}</div>
                       <button onClick={() => setState((p:any)=>({...p, trips: p.trips.map((tr:any)=>tr.id===t.id ? {...tr, paid: !tr.paid}:tr)}))}>
                          {t.paid ? <Check className="text-green-500" size={22} strokeWidth={4}/> : <Circle className="text-black/10 dark:text-white/10" size={22}/>}
                       </button>
                       <button onClick={() => setState((p:any)=>({...p, trips: p.trips.filter((tr:any)=>tr.id!==t.id)}))} className="text-black/5 dark:text-white/5 active:text-red-500 ml-1"><Trash2 size={16}/></button>
                    </div>
                 </div>
              ))}
              <div className="flex justify-center pt-6">
                 <button onClick={() => setModal('trip')} className="w-14 h-14 bg-[#FF3B30] rounded-2xl flex items-center justify-center shadow-lg shadow-[#FF3B30]/30 active:scale-90 transition-transform"><Plus size={32} className="text-white"/></button>
              </div>
           </div>
        </section>

        <section className="space-y-4 pb-16">
           <div className="flex justify-between items-center text-black dark:text-white text-[9px] font-black uppercase tracking-[0.2em] px-1">
              <span>РАСХОДЫ</span>
              <button onClick={() => setModal('exp')} className="p-1 text-black dark:text-white active:scale-90 transition-transform">
                <Plus size={20} />
              </button>
           </div>
           <div className="grid grid-cols-2">
              {allExpenses.map((item, index) => {
                const isLeftCol = index % 2 === 0;
                const currentRow = Math.floor(index / 2);
                const totalRows = Math.ceil(allExpenses.length / 2);
                const isLastRow = currentRow === totalRows - 1;

                return (
                 <div 
                   key={item.id} 
                   className={`
                      p-5 flex flex-col justify-between aspect-[1.3/1] relative bg-transparent
                      ${isLeftCol ? 'border-r border-black/10 dark:border-white' : ''}
                      ${!isLastRow ? 'border-b border-black/10 dark:border-white' : ''}
                   `}
                 >
                    {item.isCustom && (
                      <button 
                        onClick={() => setState((p:any)=>({...p, expenses: p.expenses.filter((e:any)=>e.id!==item.id)}))}
                        className="absolute top-3 right-3 text-black/20 dark:text-white/50 active:text-[#FF3B30]"
                      >
                        <X size={14}/>
                      </button>
                    )}
                    <div className="text-black dark:text-white text-[9px] font-black uppercase tracking-[0.15em] mb-1 truncate pr-6">{item.label}</div>
                    <input 
                      type="number" 
                      inputMode="numeric" 
                      placeholder="0"
                      className="bg-transparent border-none outline-none text-3xl font-black w-full text-black dark:text-white placeholder-black/10 dark:placeholder-white/20 p-0"
                      value={item.value}
                      onChange={(e) => handleExpenseChange(item.categoryKey, e.target.value)}
                    />
                    <div className="text-black dark:text-white text-[9px] font-black uppercase self-end tracking-widest">{item.unit}</div>
                 </div>
                );
              })}
           </div>
        </section>
      </div>

      <Modal isOpen={showCalendar} onClose={() => setShowCalendar(false)} title="Календарь" variant="calendar">
         <CalendarPicker selectedDate={currentDate} onSelect={(d: string) => setCurrentDate(d)} onClose={() => setShowCalendar(false)} />
      </Modal>

      <Modal isOpen={modal === 'trip'} onClose={() => setModal(null)} title="Новая ходка" variant="trip">
         <div className="space-y-5">
            <div className="space-y-1.5">
               <label className="text-[9px] font-black text-black/20 dark:text-white/20 uppercase ml-3">ОБЪЕКТ / АДРЕС *</label>
               <input required className="w-full bg-gray-100 dark:bg-[#2C2C2E] p-4 rounded-xl font-bold text-sm outline-none border border-black/5 dark:border-white/5 focus:border-[#FF3B30] text-black dark:text-white" placeholder="Введите адрес" value={newTrip.address} onChange={e => setNewTrip({...newTrip, address: e.target.value})} />
            </div>
            <div className="space-y-1.5">
               <label className="text-[9px] font-black text-black/20 dark:text-white/20 uppercase ml-3">СТОИМОСТЬ ₽ *</label>
               <input required type="number" inputMode="numeric" className="w-full bg-gray-100 dark:bg-[#2C2C2E] p-4 rounded-xl font-black text-xl outline-none border border-black/5 dark:border-white/5 focus:border-[#FF3B30] text-black dark:text-white" placeholder="0" value={newTrip.price} onChange={e => setNewTrip({...newTrip, price: e.target.value})} />
            </div>
            <div className="space-y-1.5">
               <label className="text-[9px] font-black text-black/20 dark:text-white/20 uppercase ml-3">КОММЕНТАРИЙ</label>
               <textarea className="w-full bg-gray-100 dark:bg-[#2C2C2E] p-4 rounded-xl font-bold text-xs h-20 outline-none border border-black/5 dark:border-white/5 text-black dark:text-white" placeholder="Детали..." value={newTrip.comment} onChange={e => setNewTrip({...newTrip, comment: e.target.value})} />
            </div>
            <button className="w-full bg-[#FF3B30] text-white font-black py-4 rounded-xl uppercase tracking-widest text-[10px] shadow-lg shadow-[#FF3B30]/20 active:scale-95 transition-all" onClick={() => {
               if (!newTrip.address || !newTrip.price) return;
               const trip: Trip = { ...newTrip, id: Math.random().toString(), vehicleId, date: currentDate, price: Number(newTrip.price), paid: false };
               setState((p: any) => ({ ...p, trips: [...p.trips, trip] }));
               setModal(null);
               setNewTrip({ address: '', price: '', comment: '' });
            }}>Добавить ходку</button>
         </div>
      </Modal>

      <Modal isOpen={modal === 'exp'} onClose={() => setModal(null)} title="Статья расходов" variant="default">
         <div className="space-y-5">
            <div className="space-y-1.5">
               <label className="text-[9px] font-black text-black/20 dark:text-white/20 uppercase ml-3">НАЗВАНИЕ *</label>
               <input className="w-full bg-gray-100 dark:bg-[#2C2C2E] p-4 rounded-xl font-bold text-sm outline-none border border-black/5 dark:border-white/5 focus:border-[#FF3B30] text-black dark:text-white" placeholder="Напр. Обед" value={newExp.category} onChange={e => setNewExp({...newExp, category: e.target.value})} />
            </div>
            <div className="space-y-1.5">
               <label className="text-[9px] font-black text-black/20 dark:text-white/20 uppercase ml-3">СУММА ₽ *</label>
               <input type="number" inputMode="numeric" className="w-full bg-gray-100 dark:bg-[#2C2C2E] p-4 rounded-xl font-black text-xl outline-none border border-black/5 dark:border-white/5 focus:border-[#FF3B30] text-black dark:text-white" placeholder="0" value={newExp.value} onChange={e => setNewExp({...newExp, value: e.target.value})} />
            </div>
            <button className="w-full bg-[#FF3B30] text-white font-black py-4 rounded-xl uppercase tracking-widest text-[10px]" onClick={() => {
               if (!newExp.category || !newExp.value) return;
               const exp: Expense = { id: Math.random().toString(), vehicleId, category: newExp.category, value: Number(newExp.value), date: currentDate, unit: 'РУБ' };
               setState((p: any) => ({ ...p, expenses: [...p.expenses, exp] }));
               setModal(null);
               setNewExp({ category: '', value: '' });
            }}>Добавить расход</button>
         </div>
      </Modal>
    </div>
  );
};

const App = () => {
  const [state, setState] = useState<AppState>(INITIAL_STATE);
  const [view, setView] = useState<View>('main');
  const [selectedVehId, setSelectedVehId] = useState<string | null>(null);
  const [modal, setModal] = useState<string | null>(null);
  const [tempVeh, setTempVeh] = useState({ brand: '', number: '' });

  useEffect(() => {
    const saved = localStorage.getItem('amola_v16');
    if (saved) {
      const parsed = JSON.parse(saved);
      if(!parsed.settings) parsed.settings = { scale: 'medium', isPro: false, theme: 'dark' };
      setState(parsed);
    }
  }, []);

  useEffect(() => {
    localStorage.setItem('amola_v16', JSON.stringify(state));
  }, [state]);

  const scaleStyle = useMemo(() => {
      const s = state.settings?.scale || 'medium';
      if (s === 'small') return { zoom: 0.9 };
      if (s === 'large') return { zoom: 1.1 };
      return { zoom: 1 };
  }, [state.settings?.scale]);

  return (
    <div className={`h-full flex flex-col overflow-hidden selection:bg-[#FF3B30] ${state.settings.theme}`}>
      <div className="flex-1 overflow-y-auto no-scrollbar pb-safe-area scroll-container bg-white dark:bg-black transition-colors duration-300" style={scaleStyle as any}>
        {view === 'main' && <MainView state={state} setState={setState} onSelectVeh={(id: string) => { setSelectedVehId(id); setView('detail'); }} onAddVeh={() => setModal('veh')} />}
        {view === 'detail' && selectedVehId && <DetailView state={state} setState={setState} vehicleId={selectedVehId} onBack={() => setView('main')} />}
        {view === 'analytics' && <AnalyticsView state={state} />}
        {view === 'settings' && <SettingsView state={state} setState={setState} />}
      </div>

      {/* Floating Menu Bar */}
      <nav className="fixed bottom-6 left-1/2 transform -translate-x-1/2 w-[90%] max-w-[360px] bg-white/90 dark:bg-[#1C1C1E]/90 backdrop-blur-2xl border border-black/5 dark:border-white/5 rounded-full px-6 py-2 flex justify-between items-center shadow-2xl shadow-black/10 z-[500] transition-colors duration-300">
        {[
          { id: 'main', icon: LayoutDashboard, label: 'ГЛАВНАЯ' },
          { id: 'analytics', icon: BarChart2, label: 'ОТЧЕТЫ' },
          { id: 'settings', icon: Settings, label: 'МЕНЮ' }
        ].map(item => {
            const isActive = view === item.id;
            return (
                <button key={item.id} onClick={() => setView(item.id as any)} className="flex flex-col items-center gap-1 w-16 group">
                    <div className={`h-9 w-14 flex items-center justify-center rounded-full transition-all duration-300 ${isActive ? 'bg-[#FF3B30] text-white shadow-lg shadow-[#FF3B30]/30' : 'text-gray-400 dark:text-white/40 group-active:scale-95'}`}>
                        <item.icon size={20} strokeWidth={2.5} />
                    </div>
                    <span className={`text-[8px] font-bold uppercase tracking-wide transition-colors duration-300 ${isActive ? 'text-[#FF3B30]' : 'text-gray-400 dark:text-white/40'}`}>{item.label}</span>
                </button>
            )
        })}
      </nav>

      <Modal isOpen={modal === 'veh'} onClose={() => setModal(null)} title="Новая техника" variant="vehicle">
         <div className="space-y-6 pt-2">
            <div className="space-y-1.5">
               <label className="text-[9px] font-black text-black/20 dark:text-white/20 uppercase tracking-[0.2em] ml-4">МАРКА / МОДЕЛЬ</label>
               <input className="w-full bg-gray-100 dark:bg-[#2C2C2E] p-4 rounded-xl font-bold text-sm outline-none border border-black/5 dark:border-white/5 focus:border-[#FF3B30] transition-colors text-black dark:text-white" placeholder="Volvo FH12" value={tempVeh.brand} onChange={e => setTempVeh({...tempVeh, brand: e.target.value})} />
            </div>
            <div className="space-y-1.5">
               <label className="text-[9px] font-black text-black/20 dark:text-white/20 uppercase tracking-[0.2em] ml-4">ГОСНОМЕР</label>
               <input className="w-full bg-gray-100 dark:bg-[#2C2C2E] p-5 rounded-xl font-black text-3xl text-center uppercase font-mono tracking-widest outline-none border border-black/5 dark:border-white/5 text-black dark:text-white" placeholder="A 000 AA 00" value={tempVeh.number} onChange={e => setTempVeh({...tempVeh, number: e.target.value})} />
            </div>
            <button className="w-full bg-[#FF3B30] text-white font-black py-4 rounded-2xl text-[10px] uppercase tracking-widest shadow-xl shadow-[#FF3B30]/30 active:scale-95 transition-all" onClick={() => {
               if (!tempVeh.brand || !tempVeh.number) return;
               const newV = { id: Math.random().toString(36).substr(2, 9), ...tempVeh };
               setState(p => ({ ...p, vehicles: [...p.vehicles, newV] }));
               setModal(null);
               setTempVeh({ brand: '', number: '' });
            }}>Принять в парк</button>
         </div>
      </Modal>
    </div>
  );
};

const root = createRoot(document.getElementById('root')!);
root.render(<App />);