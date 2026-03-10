# -*- coding: utf-8 -*-
"""
Personel Mesai Analiz Uygulaması
Excel'den giriş-çıkış verilerini okuyup her personelin beklenen mesainin yüzde kaçını
şirkette geçirdiğini bar grafikle gösterir. Hafta sonu çalışılmaz.
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import pandas as pd
from datetime import datetime, date
from calendar import monthrange
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure
import matplotlib
matplotlib.use('TkAgg')

# Profesyonel grafik stili
plt.rcParams.update({
    'font.family': 'sans-serif',
    'font.sans-serif': ['Segoe UI', 'DejaVu Sans', 'Arial'],
    'font.size': 10,
    'axes.titlesize': 11,
    'axes.labelsize': 10,
    'axes.facecolor': '#fafbfc',
    'figure.facecolor': '#ffffff',
    'axes.spines.top': False,
    'axes.spines.right': False,
    'axes.grid': True,
    'grid.alpha': 0.3,
})


def get_working_days_in_month(year: int, month: int) -> int:
    """Ay içindeki hafta sonu hariç iş günü sayısını döndürür (Pazartesi=0, Pazar=6)."""
    count = 0
    _, last_day = monthrange(year, month)
    for day in range(1, last_day + 1):
        d = datetime(year, month, day)
        if d.weekday() < 5:  # 0-4 = Pazartesi-Cuma
            count += 1
    return count


def get_working_dates_in_month(year: int, month: int) -> list:
    """Ay içindeki iş günü tarihlerini (date) listeler."""
    dates = []
    _, last_day = monthrange(year, month)
    for day in range(1, last_day + 1):
        d = datetime(year, month, day)
        if d.weekday() < 5:
            dates.append(d.date())
    return dates


def decimal_to_time_str(h: float) -> str:
    """Ondalık saati HH:MM string'e çevirir."""
    if h is None:
        return ""
    h = float(h)
    ih, m = int(h), int(round((h - int(h)) * 60))
    if m >= 60:
        ih += 1
        m = 0
    return f"{ih:02d}:{m:02d}"


def parse_time(s) -> float:
    """Saat string'ini (HH:MM) ondalık saate çevirir."""
    if pd.isna(s):
        return 0.0
    s = str(s).strip()
    if ':' in s:
        parts = s.split(':')
        h = int(parts[0]) if parts[0].isdigit() else 0
        m = int(parts[1][:2]) if len(parts) > 1 and parts[1][:2].isdigit() else 0
        return h + m / 60.0
    return 0.0


def parse_date(s, year: int, month: int):
    """Tarih string'ini veya datetime'ı date'e çevirir. M/D/YYYY veya benzeri."""
    if pd.isna(s):
        return None
    try:
        if hasattr(s, 'date'):
            return s.date()
        if isinstance(s, datetime):
            return s.date()
        s = str(s).strip()
        parts = s.replace('-', '/').split('/')
        if len(parts) >= 3:
            m, d, y = int(float(parts[0])), int(float(parts[1])), int(float(parts[2]))
            return datetime(y, m, d).date()
        if len(parts) == 2:
            m, d = int(float(parts[0])), int(float(parts[1]))
            return datetime(year, m, d).date()
    except Exception:
        pass
    return None


def load_and_analyze(excel_path: str, hours_per_day: float = 9.0):
    """
    Excel dosyasını okuyup personel bazında analiz yapar.
    Returns: (df_summary, year, month, notes_dict) veya hata durumunda None.
    """
    try:
        df = pd.read_excel(excel_path, engine='openpyxl')
    except Exception as e:
        raise ValueError(f"Excel okunamadı: {e}")

    # Sütun adlarını standartlaştır (büyük/küçük harf, boşluk)
    df.columns = [str(c).strip() for c in df.columns]
    required = {'Personel', 'Tarih', 'Saat', 'Durum'}
    missing = required - set(df.columns)
    if missing:
        raise ValueError(f"Eksik sütunlar: {missing}. Gerekli: Personel, Tarih, Saat, Durum.")

    # Veri temizliği
    df = df.dropna(subset=['Personel', 'Tarih', 'Saat', 'Durum'])
    df['Personel'] = df['Personel'].astype(str).str.strip()

    # Ay/yıl: ilk geçerli tarihten al
    first_date = None
    for _, row in df.iterrows():
        d = parse_date(row['Tarih'], 2026, 1)
        if d:
            first_date = d
            break
    if not first_date:
        raise ValueError("Geçerli tarih bulunamadı.")
    year, month = first_date.year, first_date.month

    # Tarih ve saat kolonları
    df['_date'] = df['Tarih'].apply(lambda x: parse_date(x, year, month))
    df['_time_decimal'] = df['Saat'].apply(parse_time)
    df = df[df['_date'].notna()]

    working_days = get_working_days_in_month(year, month)
    expected_hours_total = working_days * hours_per_day
    working_dates = set(get_working_dates_in_month(year, month))

    # Tüm personellerin katıldığı günler (en az bir kayıt olan günler)
    all_attended_dates = set()
    # Personel bazında gerçek çalışma saatleri ve gelinmeyen günler
    person_stats = {}
    notes_dict = {}       # şirket tatili hariç gelinmeyen (evden çalışma seçimi için)
    notes_dict_full = {}  # gelmediği tüm günler (şirket tatili dahil, listede gösterilecek)
    # Her personel için her gün giriş/çıkış saati (ondalık saat) — günlük bar grafik için
    person_day_times = {}  # person -> { date: (giris_decimal, cikis_decimal) }

    for person, group in df.groupby('Personel'):
        group = group.sort_values(['_date', '_time_decimal'])
        actual_hours = 0.0
        attended_dates = set()
        person_day_times[person] = {}

        for _date, day_group in group.groupby('_date'):
            day_group = day_group.sort_values('_time_decimal')
            durum_lower = day_group['Durum'].astype(str).str.strip().str.lower()
            ent_times = day_group[durum_lower == 'giriş']['_time_decimal'].tolist()
            ext_times = day_group[durum_lower == 'çıkış']['_time_decimal'].tolist()
            for i in range(min(len(ent_times), len(ext_times))):
                if ext_times[i] > ent_times[i]:
                    actual_hours += ext_times[i] - ent_times[i]
            if len(ent_times) > 0 or len(ext_times) > 0:
                attended_dates.add(_date)
                all_attended_dates.add(_date)
                first_ent = min(ent_times) if ent_times else None
                last_ext = max(ext_times) if ext_times else None
                if first_ent is not None and last_ext is not None:
                    person_day_times[person][_date] = (first_ent, last_ext)

        missed_dates = sorted(working_dates - attended_dates)
        notes_dict_full[person] = missed_dates

        pct = (actual_hours / expected_hours_total * 100) if expected_hours_total else 0
        person_stats[person] = {
            'actual_hours': actual_hours,
            'expected_hours': expected_hours_total,
            'pct': min(100.0, pct),
            'working_days': working_days,
            'attended_days': len(attended_dates),
        }
        notes_dict[person] = missed_dates

    # Hiç kimsenin gelmediği günler = şirket geneli tatili (tek seferde gösterilecek)
    company_holidays = sorted(working_dates - all_attended_dates)
    # Personel bazında sadece şirket tatili olmayan gelinmeyen günler (evden çalışma seçimi için)
    for person in notes_dict:
        notes_dict[person] = sorted(set(notes_dict[person]) - set(company_holidays))

    # Beklenen mesai: şirket tatil günleri dahil edilmez (o günler işe gelmedi sayılmaz)
    effective_working_days = working_days - len(company_holidays)
    expected_hours_total = effective_working_days * hours_per_day if effective_working_days > 0 else 0

    for p, s in person_stats.items():
        s['expected_hours'] = expected_hours_total
        s['pct'] = min(100.0, (s['actual_hours'] / expected_hours_total * 100)) if expected_hours_total else 0

    person_actual_hours = {p: s['actual_hours'] for p, s in person_stats.items()}

    df_summary = pd.DataFrame([
        {
            'Personel': p,
            'Gerçek Saat': s['actual_hours'],
            'Beklenen Saat': s['expected_hours'],
            'Mesai %': round(s['pct'], 1),
        }
        for p, s in person_stats.items()
    ])

    return df_summary, year, month, notes_dict, working_days, company_holidays, person_actual_hours, notes_dict_full, effective_working_days, person_day_times


def _week_key(d: date):
    """Tarihin (yıl, hafta) anahtarını döndürür (haftada 1 evden çalışma için)."""
    iso = d.isocalendar()
    return (iso[0], iso[1])


class MesaiAnalizApp:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("Personel Mesai Analizi")
        self.root.geometry("1100x750")
        self.root.minsize(900, 550)
        self.root.configure(bg='#f0f2f5')
        self._setup_styles()

        self.df_summary = None
        self.year = self.month = None
        self.notes_dict = {}
        self.working_days = 0
        self.company_holidays = []
        self.notes_dict_full = {}  # her personel için gelmediği tüm günler (liste için)
        self.person_actual_hours = {}
        self.expected_hours = 9.0 * 22
        self.effective_working_days = 22  # şirket tatili hariç iş günü (yüklendiğinde güncellenir)
        self.evden_calisma = {}  # person -> set of date (evden çalışma seçilen günler)
        self.canvas_widget = None

        self._build_ui()

    def _setup_styles(self):
        style = ttk.Style()
        try:
            style.theme_use('clam')
        except tk.TclError:
            pass
        style.configure('Header.TFrame', background='#f0f2f5')
        style.configure('Accent.TButton', padding=(14, 8), font=('Segoe UI', 10))
        style.configure('Card.TLabelframe', background='#ffffff', relief='flat')
        style.configure('Card.TLabelframe.Label', background='#ffffff', foreground='#1a1a2e', font=('Segoe UI', 10, 'bold'))

    def _build_ui(self):
        top = ttk.Frame(self.root, padding=12, style='Header.TFrame')
        top.pack(fill=tk.X)

        btn = ttk.Button(top, text="Excel Dosyası Seç", command=self._open_file, style='Accent.TButton')
        btn.pack(side=tk.LEFT, padx=(0, 12))
        self.label_file = ttk.Label(top, text="Dosya seçilmedi", foreground="#6c757d", font=('Segoe UI', 9))
        self.label_file.pack(side=tk.LEFT)

        # Kaydırılabilir ana alan (grafik + evden çalışma + notlar hepsi görünsün)
        self.canvas_container = ttk.Frame(self.root, padding=8)
        self.canvas_container.pack(fill=tk.BOTH, expand=True)
        self.scroll_canvas = tk.Canvas(self.canvas_container, highlightthickness=0, bg='#f0f2f5')
        scrollbar = ttk.Scrollbar(self.canvas_container, orient=tk.VERTICAL, command=self.scroll_canvas.yview)
        self.scroll_frame = ttk.Frame(self.scroll_canvas)
        self.scroll_frame.bind("<Configure>", lambda e: self.scroll_canvas.configure(scrollregion=self.scroll_canvas.bbox("all")))
        self.scroll_canvas.create_window((0, 0), window=self.scroll_frame, anchor=tk.NW)
        self.scroll_canvas.configure(yscrollcommand=scrollbar.set)
        self.scroll_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.scroll_canvas.bind_all("<MouseWheel>", self._on_mousewheel)

        # Grafik alanı
        frame_chart = ttk.LabelFrame(self.scroll_frame, text="Mesai Yüzdesi", padding=12)
        frame_chart.pack(fill=tk.BOTH, expand=True, padx=6, pady=6)
        self.frame_plot = ttk.Frame(frame_chart)
        self.frame_plot.pack(fill=tk.BOTH, expand=True)

        # Evden çalışma seçimi (haftada en fazla 1 gün)
        frame_evden = ttk.LabelFrame(self.scroll_frame, text="Evden çalışma (haftada en fazla 1 gün seçin)", padding=10)
        frame_evden.pack(fill=tk.X, padx=6, pady=6)
        self.frame_evden_inner = ttk.Frame(frame_evden)
        self.frame_evden_inner.pack(fill=tk.X)
        self.evden_vars = {}
        self.evden_checks = {}

        # Günlük giriş-çıkış barları (her personel için ayın her günü)
        frame_daily = ttk.LabelFrame(self.scroll_frame, text="Günlük giriş-çıkış saatleri", padding=10)
        frame_daily.pack(fill=tk.BOTH, expand=True, padx=6, pady=6)
        row_sel = ttk.Frame(frame_daily)
        row_sel.pack(fill=tk.X, pady=(0, 5))
        ttk.Label(row_sel, text="Personel:").pack(side=tk.LEFT, padx=(0, 5))
        self.person_combo = ttk.Combobox(row_sel, state="readonly", width=30)
        self.person_combo.pack(side=tk.LEFT, padx=(0, 5))
        self.person_combo.bind("<<ComboboxSelected>>", lambda e: self._on_person_selected())
        self.frame_day_plot = ttk.Frame(frame_daily)
        self.frame_day_plot.pack(fill=tk.BOTH, expand=True)
        self.canvas_day_widget = None

        # Notlar alanı
        frame_notes = ttk.LabelFrame(self.scroll_frame, text="Notlar", padding=10)
        frame_notes.pack(fill=tk.BOTH, expand=True, padx=6, pady=6)
        self.notes_text = scrolledtext.ScrolledText(frame_notes, height=10, wrap=tk.WORD, state=tk.DISABLED,
                                                    font=('Segoe UI', 9), bg='#fafbfc', fg='#2d3748', relief=tk.FLAT, padx=8, pady=8)
        self.notes_text.pack(fill=tk.BOTH, expand=True)

    def _on_mousewheel(self, event):
        # Windows: delta 120 = aşağı kaydır, -120 = yukarı
        self.scroll_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

    def _open_file(self):
        path = filedialog.askopenfilename(
            title="Excel dosyası seçin",
            filetypes=[("Excel", "*.xlsx *.xls"), ("Tüm dosyalar", "*.*")]
        )
        if not path:
            return
        try:
            (self.df_summary, self.year, self.month, self.notes_dict, self.working_days,
             self.company_holidays, self.person_actual_hours, self.notes_dict_full,
             self.effective_working_days, self.person_day_times) = load_and_analyze(path)
            self.expected_hours = self.effective_working_days * 9.0
            self.evden_calisma = {p: set() for p in self.notes_dict}
            self._build_evden_section()
            self._draw_chart()
            self._fill_notes()
            persons = self.df_summary['Personel'].tolist() if self.df_summary is not None else []
            self.person_combo['values'] = persons
            if persons:
                self.person_combo.current(0)
                self._draw_day_bars(persons[0])
            else:
                self._draw_day_bars(None)
        except Exception as e:
            messagebox.showerror("Hata", str(e))
            self.label_file.config(text="Dosya seçilmedi", foreground="gray")

    def _on_person_selected(self):
        sel = self.person_combo.get()
        if sel:
            self._draw_day_bars(sel)

    def _draw_day_bars(self, person):
        for w in self.frame_day_plot.winfo_children():
            w.destroy()
        if self.canvas_day_widget:
            self.canvas_day_widget.get_tk_widget().destroy()
            self.canvas_day_widget = None
        year = getattr(self, 'year', None)
        month = getattr(self, 'month', None)
        if not person or year is None or month is None:
            ttk.Label(self.frame_day_plot, text="Personel seçin ve Excel dosyası yükleyin.").pack(pady=20)
            return
        person_day_times = getattr(self, 'person_day_times', {})
        day_data = person_day_times.get(person, {})
        # Ayın tüm iş günleri (gelmediği günler dahil)
        all_working_dates = sorted(get_working_dates_in_month(year, month))
        n = len(all_working_dates)
        if n == 0:
            ttk.Label(self.frame_day_plot, text="Bu ay için iş günü yok.").pack(pady=20)
            return
        giris_list = []
        cikis_list = []
        has_data = []
        for d in all_working_dates:
            if d in day_data:
                g, c = day_data[d]
                giris_list.append(g)
                cikis_list.append(c)
                has_data.append(True)
            else:
                giris_list.append(None)
                cikis_list.append(None)
                has_data.append(False)
        fig = Figure(figsize=(10, max(4, n * 0.38)), dpi=100, facecolor='#ffffff')
        ax = fig.add_subplot(111)
        ax.set_facecolor('#fafbfc')
        y_pos = list(range(n))
        # Giriş/çıkış olan günler: modern mavi
        lefts_ok = [giris_list[i] for i in range(n) if has_data[i]]
        widths_ok = [cikis_list[i] - giris_list[i] for i in range(n) if has_data[i]]
        y_ok = [i for i in range(n) if has_data[i]]
        if y_ok:
            ax.barh(y_ok, widths_ok, left=lefts_ok, height=0.72, color='#3b82f6', edgecolor='none', alpha=0.9)
        # Gelmediği günler: açık gri + "Gelmedi" etiketi
        y_missing = [i for i in range(n) if not has_data[i]]
        if y_missing:
            ax.barh(y_missing, [1.0] * len(y_missing), left=[0] * len(y_missing), height=0.72, color='#e5e7eb', edgecolor='none')
            for i in y_missing:
                ax.text(1.3, i, "Gelmedi", va='center', ha='left', fontsize=8, color='#9ca3af', style='italic')
        ax.set_yticks(y_pos)
        ax.set_yticklabels([d.strftime("%d.%m") for d in all_working_dates], fontsize=9, color='#4b5563')
        ax.set_ylabel("Tarih", fontsize=10, color='#4b5563')
        ax.set_xlabel("Saat (giriş → çıkış)", fontsize=10, color='#4b5563')
        giris_num = [g for g in giris_list if g is not None]
        cikis_num = [c for c in cikis_list if c is not None]
        x_min = 0
        x_max = 24
        if giris_num and cikis_num:
            x_min = max(0, min(giris_num) - 1.5)
            x_max = min(24, max(cikis_num) + 1.5)
        ax.set_xlim(x_min, x_max)
        ax.set_xticks(range(int(x_min), int(x_max) + 1))
        ax.set_xticklabels([f"{h:02d}:00" for h in range(int(x_min), int(x_max) + 1)], fontsize=8, color='#6b7280')
        ax.set_title(f"{person} — Günlük giriş/çıkış saatleri", fontsize=11, color='#1f2937', pad=10)
        ax.grid(axis='x', alpha=0.25, color='#d1d5db')
        ax.tick_params(colors='#6b7280')
        for spine in ax.spines.values():
            spine.set_visible(False)
        ax.invert_yaxis()
        for i in range(n):
            if has_data[i]:
                ax.text(giris_list[i] - 0.2, i, decimal_to_time_str(giris_list[i]), va='center', ha='right', fontsize=7, color='#374151')
                ax.text(giris_list[i] + (cikis_list[i] - giris_list[i]) + 0.2, i, decimal_to_time_str(cikis_list[i]), va='center', ha='left', fontsize=7, color='#374151')
        fig.tight_layout()
        self.canvas_day_widget = FigureCanvasTkAgg(fig, master=self.frame_day_plot)
        self.canvas_day_widget.draw()
        self.canvas_day_widget.get_tk_widget().pack(fill=tk.BOTH, expand=True)

    def _build_evden_section(self):
        for w in self.frame_evden_inner.winfo_children():
            w.destroy()
        self.evden_vars.clear()
        self.evden_checks.clear()
        if not self.notes_dict:
            return
        for person, missed in self.notes_dict.items():
            if not missed:
                continue
            row = ttk.Frame(self.frame_evden_inner)
            row.pack(fill=tk.X, pady=2)
            ttk.Label(row, text=f"{person}:", width=20, anchor=tk.W).pack(side=tk.LEFT, padx=(0, 5))
            for d in missed:
                var = tk.BooleanVar(value=d in self.evden_calisma.get(person, set()))
                cb = ttk.Checkbutton(
                    row, text=d.strftime("%d.%m"), variable=var,
                    command=lambda p=person, dt=d, v=var: self._on_evden_toggle(p, dt, v)
                )
                cb.pack(side=tk.LEFT, padx=2)
                self.evden_vars[(person, d)] = var
                self.evden_checks[(person, d)] = cb

    def _on_evden_toggle(self, person: str, dt: date, var: tk.BooleanVar):
        if not var.get():
            if person in self.evden_calisma:
                self.evden_calisma[person].discard(dt)
            self._draw_chart()
            self._fill_notes()
            return
        wk = _week_key(dt)
        current = self.evden_calisma.get(person, set())
        for other in list(current):
            if _week_key(other) == wk and other != dt:
                self.evden_vars[(person, other)].set(False)
                current.discard(other)
        self.evden_calisma.setdefault(person, set()).add(dt)
        self._draw_chart()
        self._fill_notes()

    def _draw_chart(self):
        for w in self.frame_plot.winfo_children():
            w.destroy()
        if self.canvas_widget:
            self.canvas_widget.get_tk_widget().destroy()
            self.canvas_widget = None

        if self.df_summary is None or len(self.df_summary) == 0:
            return

        # Evden çalışma günleri dahil etkili mesai yüzdesi ve saatler
        persons = self.df_summary['Personel'].tolist()
        pcts = []
        actual_hours_list = []
        expected_h = self.expected_hours
        for p in persons:
            actual = self.person_actual_hours.get(p, 0.0) + 9.0 * len(self.evden_calisma.get(p, set()))
            pct = min(100.0, (actual / expected_h * 100)) if expected_h else 0
            pcts.append(round(pct, 1))
            actual_hours_list.append(round(actual, 1))

        fig = Figure(figsize=(10, 5.5), dpi=100, facecolor='#ffffff')
        ax = fig.add_subplot(111)
        ax.set_facecolor('#fafbfc')
        # Modern renk paleti: yeşil (iyi), amber (orta), kırmızı (düşük)
        colors = ['#059669' if p >= 80 else '#d97706' if p >= 50 else '#dc2626' for p in pcts]
        bars = ax.barh(persons, pcts, color=colors, height=0.65, edgecolor='none')
        ax.set_xlim(0, 108)
        ax.set_xlabel("Mesai % ( saate göre)", fontsize=10, color='#4b5563')
        title = f"{self.month}/{self.year} — {getattr(self, 'effective_working_days', self.working_days)} iş günü (şirket tatili hariç, günde 9 saat)"
        ax.set_title(title, fontsize=11, color='#1f2937', pad=10)
        ax.axvline(100, color='#9ca3af', linestyle='--', alpha=0.6, linewidth=1)
        ax.tick_params(colors='#6b7280', labelsize=9)
        for spine in ax.spines.values():
            spine.set_visible(False)
        for i, (bar, pct, actual_h) in enumerate(zip(bars, pcts, actual_hours_list)):
            ax.text(pct + 1.5, bar.get_y() + bar.get_height() / 2,
                    f'%{pct}  ({actual_h:.0f}/{expected_h:.0f} saat)', va='center', fontsize=8, color='#374151')
        total_expected = expected_h * len(persons)
        total_actual = sum(actual_hours_list)
        fig.text(0.5, 0.98, f"Toplam beklenen: {total_expected:.0f} saat  ·  Toplam bulunulan: {total_actual:.0f} saat",
                 ha='center', va='top', fontsize=10, color='#4b5563', transform=fig.transFigure)
        fig.tight_layout(rect=[0, 0, 1, 0.92])

        self.canvas_widget = FigureCanvasTkAgg(fig, master=self.frame_plot)
        self.canvas_widget.draw()
        self.canvas_widget.get_tk_widget().pack(fill=tk.BOTH, expand=True)

    def _fill_notes(self):
        self.notes_text.config(state=tk.NORMAL)
        self.notes_text.delete(1.0, tk.END)
        # Önce şirket geneli tatil günleri (herkesin gelmediği günler) tek seferde
        if getattr(self, 'company_holidays', None) and self.company_holidays:
            dates_str = ", ".join(d.strftime("%d.%m.%Y") for d in self.company_holidays)
            self.notes_text.insert(tk.END, f"Şirket geneli tatil günleri: {dates_str}\n\n")
        if not self.notes_dict:
            self.notes_text.insert(tk.END, "Tüm personel tüm iş günlerinde kayıtlı veya veri yok.")
        else:
            persons = self.df_summary['Personel'].tolist() if self.df_summary is not None else sorted(self.notes_dict.keys())
            for person in persons:
                missed = self.notes_dict.get(person, [])
                evden = self.evden_calisma.get(person, set())
                if evden:
                    evden_str = ", ".join(d.strftime("%d.%m.%Y") for d in sorted(evden))
                    self.notes_text.insert(tk.END, f"• {person}: Evden çalışma — {evden_str}\n")
                if missed:
                    dates_str = ", ".join(d.strftime("%d.%m.%Y") for d in missed)
                    self.notes_text.insert(tk.END, f"• {person}: İşe gelinmeyen günler — {dates_str}\n")
                if not evden and not missed:
                    self.notes_text.insert(tk.END, f"• {person}: Tüm iş günlerinde kayıtlı.\n")
        self.notes_text.config(state=tk.DISABLED)

    def run(self):
        self.root.mainloop()


if __name__ == "__main__":
    app = MesaiAnalizApp()
    app.run()
