# ============================================================
# ROVENMA ÜRETİM TAKİP SİSTEMİ v24 (DARK / GPT STYLE)
# - Koyu gri (GPT) tema
# - Giriş: "Developed by Muhammet Koçoğlu x ChatGPT"
# - Üst barda canlı saat & tarih + giriş yapan kullanıcı
# - Sayfalar: Panel, Veri Girişi, Veri Tabanı (şifreli), Geçmiş/Arama (şifreli sil),
#             Üretim Planı (v19 mantığı: 51 takım/ürün varsayılan, tır=17 takım)
# - Tek dosya, mevcut rovenma.db ile uyumlu (veri kaybı olmaz)
# ============================================================

import os, math
from datetime import datetime
import tkinter as tk
from tkinter import ttk, messagebox, simpledialog, filedialog

from sqlmodel import SQLModel, Field, Session, create_engine, select
from sqlalchemy import func, and_, or_

# ---- Opsiyonel modüller (panel grafikleri + export) ----
try:
    from matplotlib.figure import Figure
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    MATPLOT_OK = True
except Exception:
    MATPLOT_OK = False

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    OPENPYXL_OK = True
except Exception:
    OPENPYXL_OK = False

try:
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas
    from reportlab.lib.units import cm
    REPORTLAB_OK = True
except Exception:
    REPORTLAB_OK = False

# ------------------------------------------------------------
# SABİTLER / AYARLAR
# ------------------------------------------------------------
DB_FILE = "rovenma.db"
DB_URL = f"sqlite:///{DB_FILE}"
DB_PASSWORD = "1999"
engine = create_engine(DB_URL, echo=False)

DEFAULT_HAFTALIK_TAKIM = 51
DEFAULT_TOPLAM_TIR = 34
TEAMS_PER_TRUCK = 17  # 17 takım = 1 tır

current_user = {"name": ""}

# ------------------------------------------------------------
# MODELLER
# ------------------------------------------------------------
class StokKalemi(SQLModel, table=True):
    id: int | None = Field(default=None, primary_key=True)
    kod: str
    toplam_adet: int
    adet_per_takim: int
    kalinlik_mm: float
    sac_cinsi: str
    proses: str                # Lazer | Punch | Fason
    last_tir: int = 0          # ürün bazlı tamamlanan son tır

class IslemLog(SQLModel, table=True):
    id: int | None = Field(default=None, primary_key=True)
    tarih: str
    kod: str
    girilen_adet: int
    kalan_adet: int
    proses: str
    aciklama: str
    kullanici: str

class AktifIs(SQLModel, table=True):
    id: int | None = Field(default=None, primary_key=True)
    kod: str
    adet: int
    proses: str
    tarih: str
    durum: str = "Bekliyor"

class UretimPlan(SQLModel, table=True):
    id: int | None = Field(default=None, primary_key=True)
    kod: str
    proses: str
    tir_basla: int
    tir_bitir: int
    takim_sayisi: int
    adet: int
    durum: str = "Bekleyen"  # Bekleyen | İşleme Alındı | Tamamlandı
    olusturma_tarih: str

class PlanParam(SQLModel, table=True):
    id: int | None = Field(default=None, primary_key=True)
    toplam_tir: int
    haftalik_takim: int

SQLModel.metadata.create_all(engine)

# ------------------------------------------------------------
# TKINTER TEMEL KURULUM (GPT DARK)
# ------------------------------------------------------------
root = tk.Tk()
root.title("ROVENMA ÜRETİM TAKİP SİSTEMİ v24")
root.state('zoomed')
root.configure(bg="#1E1E1E")

style = ttk.Style()
style.theme_use("default")
# Treeview
style.configure("Treeview",
    background="#2B2B2B",
    foreground="#E0E0E0",
    fieldbackground="#2B2B2B",
    rowheight=28,
    font=("Segoe UI", 10)
)
style.configure("Treeview.Heading",
    background="#3B3B3B",
    foreground="#FFFFFF",
    font=("Segoe UI", 10, "bold")
)
style.map("Treeview",
    background=[("selected", "#3B82F6")],
    foreground=[("selected", "#FFFFFF")]
)
# Notebook
style.configure("TNotebook", background="#1E1E1E", borderwidth=0)
style.configure("TNotebook.Tab", background="#2B2B2B", foreground="#E0E0E0", padding=(12,6))
style.map("TNotebook.Tab", background=[("selected","#3B3B3B")])

def btn_style(widget):
    widget.configure(bg="#3B3B3B", fg="#E0E0E0", activebackground="#4B4B4B",
                     activeforeground="#FFFFFF", relief="flat", font=("Segoe UI", 10, "bold"))

# ------------------------------------------------------------
# GİRİŞ EKRANI
# ------------------------------------------------------------
login_frame = tk.Frame(root, bg="#1E1E1E")
app_frame   = tk.Frame(root, bg="#1E1E1E")

def show_login():
    app_frame.pack_forget()
    login_frame.pack(fill="both", expand=True)

def show_app():
    login_frame.pack_forget()
    app_frame.pack(fill="both", expand=True)

tk.Label(login_frame, text="ROVENMA ÜRETİM TAKİP SİSTEMİ",
         fg="#3B82F6", bg="#1E1E1E", font=("Segoe UI", 26, "bold")).pack(pady=40)

frm_login = tk.Frame(login_frame, bg="#2B2B2B")
frm_login.pack(pady=24)

tk.Label(frm_login, text="Kim Giriş Yapıyor?",
         bg="#2B2B2B", fg="#E0E0E0", font=("Segoe UI", 12)).grid(row=0, column=0, padx=10, pady=10, sticky="e")
entry_user = tk.Entry(frm_login, width=30, font=("Segoe UI", 12))
entry_user.grid(row=0, column=1, padx=10, pady=10, sticky="w")

login_status = tk.StringVar(value="")
tk.Label(login_frame, textvariable=login_status,
         fg="#E0E0E0", bg="#1E1E1E", font=("Segoe UI", 10)).pack(pady=10)

def plan_param_get_or_create():
    with Session(engine) as s:
        rec = s.exec(select(PlanParam)).first()
        if not rec:
            rec = PlanParam(toplam_tir=DEFAULT_TOPLAM_TIR, haftalik_takim=DEFAULT_HAFTALIK_TAKIM)
            s.add(rec); s.commit(); s.refresh(rec)
        return rec

def initial_load():
    plan_param_yukle()
    stok_tablo_yenile()
    aktif_tablo_yenile()
    log_tablo_yenile()
    plan_tablo_yenile()
    if MATPLOT_OK:
        panel_auto_refresh()

def login_start():
    name = entry_user.get().strip()
    if not name:
        login_status.set("⚠️ Please enter your name.")
        return
    current_user["name"] = name
    lbl_user.set(f"👤 {name}")
    show_app()
    initial_load()

btn_login = tk.Button(frm_login, text="Login", command=login_start)
btn_style(btn_login)
btn_login.grid(row=1, column=0, columnspan=2, pady=14, ipadx=24, ipady=6)

tk.Label(login_frame,
         text="Developed by Muhammet Koçoğlu x ChatGPT",
         bg="#1E1E1E", fg="#888", font=("Segoe UI", 10, "italic")).pack(side="bottom", pady=20)

# ------------------------------------------------------------
# ÜST BAR (kullanıcı + saat/tarih)
# ------------------------------------------------------------
topbar = tk.Frame(app_frame, bg="#2B2B2B")
topbar.pack(fill="x")

tk.Label(topbar, text="ROVENMA ÜRETİM TAKİP SİSTEMİ",
         fg="#3B82F6", bg="#2B2B2B", font=("Segoe UI", 16, "bold")).pack(side="left", padx=20)

lbl_user = tk.StringVar(value="👤 -")
tk.Label(topbar, textvariable=lbl_user,
         fg="#E0E0E0", bg="#2B2B2B", font=("Segoe UI", 11)).pack(side="right", padx=20)

clock_label = tk.Label(topbar, fg="#A5B4FC", bg="#2B2B2B", font=("Segoe UI", 11))
clock_label.pack(side="right", padx=20)
def update_clock():
    now = datetime.now().strftime("%H:%M:%S  |  %d.%m.%Y")
    clock_label.config(text=now)
    root.after(1000, update_clock)
update_clock()

# ------------------------------------------------------------
# NOTEBOOK SEKMELERİ
# ------------------------------------------------------------
notebook = ttk.Notebook(app_frame)
notebook.pack(fill="both", expand=True, padx=10, pady=10)

# ============================================================
# 1) PANEL (Grafikler)
# ============================================================
tab_panel = tk.Frame(notebook, bg="#1E1E1E")
notebook.add(tab_panel, text="📊 Panel")

stats_var = tk.StringVar(value="Veriler yükleniyor...")
tk.Label(tab_panel, textvariable=stats_var, bg="#1E1E1E", fg="#E0E0E0",
         font=("Segoe UI", 11)).pack(anchor="w", padx=10, pady=(10, 0))

if MATPLOT_OK:
    fig = Figure(figsize=(8, 4), dpi=100)
    ax_bar = fig.add_subplot(121)
    ax_pie = fig.add_subplot(122)
    canvas_mpl = FigureCanvasTkAgg(fig, master=tab_panel)
    canvas_mpl.get_tk_widget().pack(fill="both", expand=True, padx=10, pady=10)
else:
    tk.Label(tab_panel, text="Grafikler için matplotlib gerekli (opsiyonel).",
             bg="#1E1E1E", fg="#EF4444").pack(pady=20)

def panel_hesapla_ve_ciz():
    if not MATPLOT_OK: return
    with Session(engine) as s:
        rows = s.exec(select(IslemLog.proses, func.sum(IslemLog.girilen_adet)).group_by(IslemLog.proses)).all()
    toplamlar = {"Lazer":0, "Punch":0, "Fason":0}
    for p, t in rows:
        toplamlar[p] = int(t or 0)
    pros = list(toplamlar.keys())
    vals = [toplamlar[k] for k in pros]
    ax_bar.clear(); ax_bar.bar(pros, vals); ax_bar.set_title("Toplam Üretim (adet)"); ax_bar.grid(True, axis="y", alpha=0.3)
    ax_pie.clear(); toplam_adet = sum(vals)
    if toplam_adet > 0:
        ax_pie.pie(vals, labels=pros, autopct="%1.0f%%")
    ax_pie.set_title("Proses Dağılımı")
    stats_var.set(f"Lazer: {toplamlar.get('Lazer',0)}   |   Punch: {toplamlar.get('Punch',0)}   |   Fason: {toplamlar.get('Fason',0)}   |   Toplam: {toplam_adet}")
    canvas_mpl.draw()

def panel_auto_refresh():
    try:
        panel_hesapla_ve_ciz()
    except Exception as e:
        stats_var.set(f"Hata: {e}")
    tab_panel.after(5000, panel_auto_refresh)

# ============================================================
# 2) VERİ GİRİŞİ (Kuyruk + Hemen Düş + İş Emri No)
# ============================================================
tab_giris = tk.Frame(notebook, bg="#1E1E1E")
notebook.add(tab_giris, text="✍️ Veri Girişi")

frm_giris = tk.LabelFrame(tab_giris, text="Kesim Girişi", fg="#E0E0E0", bg="#1E1E1E", font=("Segoe UI", 10, "bold"))
frm_giris.pack(fill="x", padx=10, pady=10)

def _label(parent, t, r, c): 
    tk.Label(parent, text=t, bg="#1E1E1E", fg="#E0E0E0").grid(row=r, column=c, padx=8, pady=8, sticky="e")
def _entry(parent, w, r, c):
    e = tk.Entry(parent, width=w, font=("Segoe UI", 10)); e.grid(row=r, column=c, padx=8, pady=8, sticky="w"); return e

_label(frm_giris, "Kod:", 0, 0)
entry_kod = _entry(frm_giris, 28, 0, 1)

_label(frm_giris, "Adet:", 1, 0)
entry_adet = _entry(frm_giris, 28, 1, 1)

_label(frm_giris, "Proses:", 0, 2)
proses_var = tk.StringVar(value="Lazer")
cmb_proses = ttk.Combobox(frm_giris, textvariable=proses_var, state="readonly",
                          values=["Lazer","Punch","Fason"], width=25)
cmb_proses.grid(row=0, column=3, padx=8, pady=8, sticky="w")

# 🔹 Yeni alan: İş Emri No
_label(frm_giris, "İş Emri No:", 1, 2)
entry_isemri = _entry(frm_giris, 25, 1, 3)

status_giris = tk.StringVar(value="Hazır.")
tk.Label(tab_giris, textvariable=status_giris, anchor="w",
         bg="#2B2B2B", fg="#E0E0E0", padx=10).pack(fill="x", padx=10, pady=(0, 10))
def set_status_giris(msg): status_giris.set(msg)

def _parse_pos_int(s):
    try: v=int(s); return v if v>0 else None
    except: return None

def _clear_inputs():
    entry_kod.delete(0, tk.END)
    entry_adet.delete(0, tk.END)
    entry_isemri.delete(0, tk.END)
    cmb_proses.current(0)

def stok_getir(kod: str):
    with Session(engine) as s:
        return s.exec(select(StokKalemi).where(StokKalemi.kod == kod)).first()

# Veritabanına yeni sütun ekleme (mevcut DB'yi koruyarak)
with Session(engine) as s:
    try:
        s.exec("ALTER TABLE IslemLog ADD COLUMN isemri_no TEXT")
    except:
        pass
    try:
        s.exec("ALTER TABLE AktifIs ADD COLUMN isemri_no TEXT")
    except:
        pass
    s.commit()

def log_kaydet(kod, girilen, kalan, proses, aciklama, isemri_no=None):
    with Session(engine) as s:
        s.add(IslemLog(
            tarih=datetime.now().isoformat(sep=" ", timespec="seconds"),
            kod=kod,
            girilen_adet=girilen,
            kalan_adet=kalan,
            proses=proses,
            aciklama=aciklama,
            kullanici=current_user["name"],
            isemri_no=isemri_no
        ))
        s.commit()

def siraya_al():
    kod = entry_kod.get().strip().upper()
    adet = _parse_pos_int(entry_adet.get())
    proses = proses_var.get()
    isemri_no = entry_isemri.get().strip().upper() or "-"
    if not kod or adet is None: return set_status_giris("❌ Kod ve/veya adet geçersiz.")
    if not stok_getir(kod): return set_status_giris(f"❌ {kod} veri tabanında yok.")
    with Session(engine) as s:
        s.add(AktifIs(
            kod=kod,
            adet=adet,
            proses=proses,
            tarih=datetime.now().isoformat(" ", "seconds"),
            isemri_no=isemri_no
        ))
        s.commit()
    _clear_inputs()
    set_status_giris(f"🧾 {kod} | {adet} | {proses} | İş Emri: {isemri_no} → sıraya alındı.")
    aktif_tablo_yenile()

def stoktan_dus_hemen():
    kod = entry_kod.get().strip().upper()
    adet = _parse_pos_int(entry_adet.get())
    proses = proses_var.get()
    isemri_no = entry_isemri.get().strip().upper() or "-"
    if not kod or adet is None: return set_status_giris("❌ Kod veya adet hatalı.")
    kayit = stok_getir(kod)
    if not kayit: return set_status_giris(f"❌ {kod} stokta yok.")
    with Session(engine) as s:
        stok = s.get(StokKalemi, kayit.id)
        dus = min(adet, stok.toplam_adet)
        stok.toplam_adet -= dus
        s.add(stok); s.commit(); s.refresh(stok)
        kalan = stok.toplam_adet
    log_kaydet(kod, dus, kalan, proses, "Stoktan düş (hemen)", isemri_no)
    _clear_inputs()
    set_status_giris(f"✅ {kod}: {dus} düşüldü. (İş Emri: {isemri_no})  Kalan hedef: {kalan}")
    stok_tablo_yenile()
    if MATPLOT_OK: panel_hesapla_ve_ciz()

btn1 = tk.Button(frm_giris, text="Sıraya Al", command=siraya_al); btn_style(btn1)
btn1.grid(row=2, column=1, padx=8, pady=8, sticky="we")

btn2 = tk.Button(frm_giris, text="Stoktan Düş (Hemen)", command=stoktan_dus_hemen); btn_style(btn2)
btn2.grid(row=2, column=3, padx=8, pady=8, sticky="we")

# ------------------------------------------------------------
# AKTİF İŞLER TABLOSU
# ------------------------------------------------------------
frm_aktif = tk.LabelFrame(tab_giris, text="Aktif İşler (Kuyruk)", bg="#1E1E1E", fg="#E0E0E0", font=("Segoe UI", 10, "bold"))
frm_aktif.pack(fill="both", expand=True, padx=10, pady=(0, 10))
aktif_cols = ("id", "Kod", "Adet", "Proses", "İş Emri No", "Tarih", "Durum")
tree_aktif = ttk.Treeview(frm_aktif, columns=aktif_cols, show="headings", height=12)
for i, c in enumerate(aktif_cols):
    tree_aktif.heading(c, text=c)
    tree_aktif.column(c, width=(60,180,100,100,120,180,100)[i], anchor="center")
tree_aktif.pack(side="left", fill="both", expand=True, padx=(6, 0), pady=6)
ttk.Scrollbar(frm_aktif, orient="vertical", command=tree_aktif.yview).pack(side="right", fill="y", padx=(0,6), pady=6)

def aktif_isleri_listele():
    with Session(engine) as s:
        return s.exec(select(AktifIs).order_by(AktifIs.tarih.desc())).all()

def aktif_tablo_yenile():
    for r in tree_aktif.get_children(): tree_aktif.delete(r)
    for j in aktif_isleri_listele():
        tree_aktif.insert("", tk.END, values=(j.id, j.kod, j.adet, j.proses, getattr(j, "isemri_no", "-"), j.tarih, j.durum))

def aktif_bitti():
    sel = tree_aktif.selection()
    if not sel: return set_status_giris("ℹ️ Bitirmek için iş seç.")
    rec_id, kod, adet, proses, isemri_no, *_ = tree_aktif.item(sel[0])["values"]
    kayit = stok_getir(kod)
    if not kayit: return set_status_giris(f"❌ {kod} stokta yok.")
    with Session(engine) as s:
        stok = s.get(StokKalemi, kayit.id)
        job  = s.get(AktifIs, rec_id)
        if not job: return aktif_tablo_yenile()
        dus = min(job.adet, stok.toplam_adet)
        stok.toplam_adet -= dus
        s.add(stok); s.commit(); s.refresh(stok)
        kalan = stok.toplam_adet
        log_kaydet(kod, dus, kalan, proses, f"Kuyruk bitti → stoktan düş (İş Emri: {isemri_no})", isemri_no)
        s.delete(job); s.commit()
    aktif_tablo_yenile(); stok_tablo_yenile()
    set_status_giris(f"✅ {kod}: {dus} düşüldü. (İş Emri: {isemri_no})  Kalan hedef: {kalan}")
    if MATPLOT_OK: panel_hesapla_ve_ciz()

def aktif_sil():
    sel = tree_aktif.selection()
    if not sel: return set_status_giris("ℹ️ Silmek için iş seç.")
    rec_id = tree_aktif.item(sel[0])["values"][0]
    with Session(engine) as s:
        job = s.get(AktifIs, rec_id)
        if job: s.delete(job); s.commit()
    aktif_tablo_yenile(); set_status_giris("🗑️ İş kuyruktan silindi (stok etkilenmedi).")

frm_btns = tk.Frame(tab_giris, bg="#1E1E1E"); frm_btns.pack(fill="x", padx=10, pady=(0,10))
b0 = tk.Button(frm_btns, text="Yenile", command=aktif_tablo_yenile); btn_style(b0); b0.pack(side="left", padx=6)
b1 = tk.Button(frm_btns, text="Bitti → Otomatik Düş", command=aktif_bitti); btn_style(b1); b1.pack(side="left", padx=6)
b2 = tk.Button(frm_btns, text="Kuyruktan Sil", command=aktif_sil); btn_style(b2); b2.pack(side="left", padx=6)

# ============================================================
# 3) VERİ TABANI (Şifreli) — Sabit 1200 Takım + Excel/PDF Aktarım
# ============================================================
import pandas as pd
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle

SABIT_TAKIM_SAYISI = 1200  # proje başına sabit takım sayısı

tab_db = tk.Frame(notebook, bg="#1E1E1E")
notebook.add(tab_db, text="📦 Veri Tabanı (Şifreli)")

db_unlocked = {"ok": False}
status_db = tk.StringVar(value="🔒 Şifre gereklidir. (1999)")
tk.Label(tab_db, textvariable=status_db, bg="#2B2B2B", fg="#E0E0E0", anchor="w", padx=10
        ).pack(fill="x", padx=10, pady=(4, 6))
def set_status_db(msg): status_db.set(msg)

def on_tab_changed(event):
    tabtxt = event.widget.tab(event.widget.select(), "text")
    if "Veri Tabanı" in tabtxt and not db_unlocked["ok"]:
        pwd = simpledialog.askstring("Şifre", "Veri Tabanı sekmesi için şifre:", show="*")
        if pwd == DB_PASSWORD:
            db_unlocked["ok"] = True; status_db.set("🔓 Erişim verildi."); stok_tablo_yenile()
        else:
            status_db.set("❌ Hatalı şifre."); notebook.select(0)
notebook.bind("<<NotebookTabChanged>>", on_tab_changed)

# ------------------------------------------------------------
# Form
# ------------------------------------------------------------
frm_db = tk.LabelFrame(tab_db, text="Yeni / Güncelle (1200 Takım sabit)", bg="#1E1E1E", fg="#E0E0E0")
frm_db.pack(fill="x", padx=10, pady=8)

def _mk_l(p,t,r,c): tk.Label(p,text=t,bg="#1E1E1E",fg="#E0E0E0").grid(row=r,column=c,padx=4,pady=4,sticky="e")
def _mk_e(p,w,r,c): e=tk.Entry(p,width=w);e.grid(row=r,column=c,padx=4,pady=4,sticky="w");return e

_mk_l(frm_db,"Kod:",0,0); db_kod=_mk_e(frm_db,20,0,1)
_mk_l(frm_db,"Takım Başına Adet:",0,2); db_per=_mk_e(frm_db,10,0,3)
_mk_l(frm_db,"Kalınlık (mm):",1,0); db_kalin=_mk_e(frm_db,10,1,1)
_mk_l(frm_db,"Sac Cinsi:",1,2)
db_sac=ttk.Combobox(frm_db,values=["DKP","HRP","Paslanmaz","Galvaniz","Alüminyum","Diğer"],
                    width=14,state="readonly");db_sac.grid(row=1,column=3,padx=4,pady=4,sticky="w");db_sac.current(0)
_mk_l(frm_db,"Proses:",2,0)
db_proses=ttk.Combobox(frm_db,values=["Lazer","Punch","Fason"],width=14,state="readonly")
db_proses.grid(row=2,column=1,padx=4,pady=4,sticky="w");db_proses.current(0)
_mk_l(frm_db,"Son Tır:",2,2); db_last_tir=_mk_e(frm_db,10,2,3); db_last_tir.insert(0,"0")

edit_state={"stok_id":None}

def _p_int(v): 
    try:return int(v)
    except:return 0
def _p_float(v):
    try:return float(v)
    except:return 0.0

def get_total_produced(kod):
    with Session(engine) as s:
        val=s.exec(select(func.sum(IslemLog.girilen_adet)).where(IslemLog.kod==kod)).first()
        return int(val or 0)

def db_ekle_guncelle():
    if not db_unlocked["ok"]: return set_status_db("🔒 Erişim yok.")
    kod=db_kod.get().strip().upper()
    per=_p_int(db_per.get()); kalin=_p_float(db_kalin.get())
    sac=db_sac.get(); proses=db_proses.get(); lt=_p_int(db_last_tir.get())
    if not kod or per<=0: return set_status_db("❌ Kod ve takım adeti zorunlu.")
    toplam_hedef = SABIT_TAKIM_SAYISI * per
    with Session(engine) as s:
        rec=s.exec(select(StokKalemi).where(StokKalemi.kod==kod)).first()
        if rec:
            rec.adet_per_takim=per; rec.kalinlik_mm=kalin; rec.sac_cinsi=sac
            rec.proses=proses; rec.last_tir=lt; rec.toplam_adet=toplam_hedef
            s.add(rec); s.commit()
            set_status_db(f"✏️ {kod} güncellendi → Toplam üretilecek: {toplam_hedef}")
        else:
            s.add(StokKalemi(kod=kod,toplam_adet=toplam_hedef,adet_per_takim=per,
                             kalinlik_mm=kalin,sac_cinsi=sac,proses=proses,last_tir=lt))
            s.commit(); set_status_db(f"✅ {kod} eklendi → Üretilecek: {toplam_hedef}")
    for e in (db_kod,db_per,db_kalin,db_last_tir): e.delete(0,tk.END)
    db_last_tir.insert(0,"0"); stok_tablo_yenile()

def db_duzenle_sec():
    sel=tree_stok.selection()
    if not sel:return set_status_db("ℹ️ Satır seçin.")
    rec=tree_stok.item(sel[0])["values"]
    db_kod.delete(0,tk.END); db_kod.insert(0,rec[0])
    db_per.delete(0,tk.END); db_per.insert(0,rec[4])
    db_kalin.delete(0,tk.END); db_kalin.insert(0,rec[5])
    db_sac.set(rec[6]); db_proses.set(rec[7])
    set_status_db(f"✏️ Düzenleme: {rec[0]}")

def db_sil_sec():
    sel=tree_stok.selection()
    if not sel:return set_status_db("ℹ️ Silmek için kayıt seçin.")
    kod=tree_stok.item(sel[0])["values"][0]
    if not messagebox.askyesno("Onay",f"{kod} silinsin mi?"):return
    with Session(engine) as s:
        rec=s.exec(select(StokKalemi).where(StokKalemi.kod==kod)).first()
        if rec:s.delete(rec);s.commit()
    stok_tablo_yenile(); set_status_db(f"🗑️ {kod} silindi.")

# ------------------------------------------------------------
# Butonlar
# ------------------------------------------------------------
frm_btn=tk.Frame(tab_db,bg="#1E1E1E");frm_btn.pack(fill="x",padx=10,pady=(0,6))
for txt,cmd in [("➕ Ekle / Güncelle",db_ekle_guncelle),
                ("✏️ Seçiliyi Düzenle",db_duzenle_sec),
                ("🗑️ Seçiliyi Sil",db_sil_sec)]:
    b=tk.Button(frm_btn,text=txt,command=cmd,bg="#3B3B3B",fg="#E0E0E0",activebackground="#4B4B4B",
                relief="flat",font=("Segoe UI",10,"bold"));b.pack(side="left",padx=6,ipadx=6,ipady=3)

# ------------------------------------------------------------
# Tablo
# ------------------------------------------------------------
frm_stok=tk.LabelFrame(tab_db,text="Stok Listesi + Üretim Özeti (1200 Takım bazlı)",bg="#1E1E1E",fg="#E0E0E0")
frm_stok.pack(fill="both",expand=True,padx=10,pady=(0,6))
stok_cols=("Kod","Toplam Üretilecek","Üretilen","Kalan","Adet/Takım","Kalınlık(mm)","Sac Cinsi","Proses")
tree_stok=ttk.Treeview(frm_stok,columns=stok_cols,show="headings",height=15)
widths=(140,160,140,120,110,110,140,120)
for i,c in enumerate(stok_cols):
    tree_stok.heading(c,text=c); tree_stok.column(c,width=widths[i],anchor="center")
tree_stok.pack(fill="both",expand=True,padx=6,pady=6)

stok_info_var=tk.StringVar(value="")
tk.Label(tab_db,textvariable=stok_info_var,bg="#1E1E1E",fg="#E0E0E0").pack(anchor="e",padx=16,pady=(0,8))

# ------------------------------------------------------------
# GELİŞMİŞ EXCEL / PDF AKTARIM FONKSİYONLARI
# ------------------------------------------------------------
from tkinter import filedialog
from reportlab.platypus import Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet

def export_to_excel():
    rows = [tree_stok.item(i)["values"] for i in tree_stok.get_children()]
    if not rows:
        return messagebox.showinfo("Bilgi", "Tablo boş, aktarım yapılmadı.")
    
    df = pd.DataFrame(rows, columns=stok_cols)
    fname = filedialog.asksaveasfilename(
        defaultextension=".xlsx",
        filetypes=[("Excel Dosyası", "*.xlsx")],
        initialfile=f"stok_listesi_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    )
    if not fname:
        return

    try:
        with pd.ExcelWriter(fname, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="StokVerileri")
            ws = writer.sheets["StokVerileri"]
            # Otomatik sütun genişliği
            for col in ws.columns:
                max_len = max(len(str(cell.value)) if cell.value else 0 for cell in col)
                ws.column_dimensions[col[0].column_letter].width = max_len + 4
        messagebox.showinfo("Excel", f"✅ Excel dosyası oluşturuldu:\n{fname}")
    except Exception as e:
        messagebox.showerror("Hata", f"Excel oluşturulamadı:\n{e}")

def export_to_pdf():
    rows = [tree_stok.item(i)["values"] for i in tree_stok.get_children()]
    if not rows:
        return messagebox.showinfo("Bilgi", "Tablo boş, aktarım yapılmadı.")
    
    fname = filedialog.asksaveasfilename(
        defaultextension=".pdf",
        filetypes=[("PDF Dosyası", "*.pdf")],
        initialfile=f"stok_listesi_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf"
    )
    if not fname:
        return

    try:
        data = [stok_cols] + rows
        pdf = SimpleDocTemplate(fname, pagesize=landscape(A4))
        styles = getSampleStyleSheet()
        title = Paragraph(
            f"<b>ROVENMA ÜRETİM TAKİP SİSTEMİ</b><br/>{datetime.now().strftime('%d.%m.%Y %H:%M')}",
            styles["Title"]
        )
        table = Table(data)
        style = TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.darkgray),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.whitesmoke),
            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.gray),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.whitesmoke, colors.lightgrey]),
        ])
        table.setStyle(style)
        pdf.build([title, Spacer(1, 12), table])
        messagebox.showinfo("PDF", f"✅ PDF dosyası oluşturuldu:\n{fname}")
    except Exception as e:
        messagebox.showerror("Hata", f"PDF oluşturulamadı:\n{e}")


# ------------------------------------------------------------
# Tablo Yenileme
# ------------------------------------------------------------
def stok_tablo_yenile():
    for r in tree_stok.get_children(): tree_stok.delete(r)
    with Session(engine) as s:
        rows=s.exec(select(StokKalemi)).all()
        for rec in rows:
            uretilen=get_total_produced(rec.kod)
            toplam_uretilecek=SABIT_TAKIM_SAYISI*rec.adet_per_takim
            kalan=max(toplam_uretilecek-uretilen,0)
            tree_stok.insert("",tk.END,values=(
                rec.kod,toplam_uretilecek,uretilen,kalan,
                rec.adet_per_takim,rec.kalinlik_mm,rec.sac_cinsi,rec.proses))
    stok_info_var.set(f"Toplam kayıt: {len(rows)} | Sabit Takım: {SABIT_TAKIM_SAYISI}")

# ============================================================
# 4) GEÇMİŞ / ARAMA — Filtre + Sıralama + Şifreyle Sil + İş Emri No
# ============================================================
tab_log = tk.Frame(notebook, bg="#1E1E1E")
notebook.add(tab_log, text="🕘 Geçmiş / Arama")

frm_ara = tk.Frame(tab_log, bg="#1E1E1E"); frm_ara.pack(fill="x", padx=10, pady=10)
def _flbl(t,r,c): tk.Label(frm_ara, text=t, bg="#1E1E1E", fg="#E0E0E0").grid(row=r, column=c, padx=6, pady=4, sticky="e")
def _fent(var, w, r, c):
    e = tk.Entry(frm_ara, textvariable=var, width=w); e.grid(row=r, column=c, padx=6, pady=4, sticky="w"); return e

log_kod_var = tk.StringVar(value="");   _flbl("Kod:", 0, 0); _fent(log_kod_var, 18, 0, 1)
_flbl("Proses:", 0, 2); log_proses_var = tk.StringVar(value="")
ttk.Combobox(frm_ara, textvariable=log_proses_var, values=["","Lazer","Punch","Fason"], width=16, state="readonly"
            ).grid(row=0, column=3, padx=6, pady=4, sticky="w")
log_user_var = tk.StringVar(value="");  _flbl("Kullanıcı:", 0, 4); _fent(log_user_var, 18, 0, 5)

# 🔹 Yeni filtre: İş Emri No
log_isemri_var = tk.StringVar(value=""); _flbl("İş Emri No:", 1, 0); _fent(log_isemri_var, 18, 1, 1)

log_date_from = tk.StringVar(value=""); _flbl("Tarih (Başlangıç YYYY-MM-DD):", 1, 2); _fent(log_date_from, 18, 1, 3)
log_date_to   = tk.StringVar(value=""); _flbl("Tarih (Bitiş YYYY-MM-DD):",      1, 4); _fent(log_date_to,   18, 1, 5)

def parse_date_prefix(s: str):
    s = s.strip()
    if not s: return None
    return s

log_cols=("Tarih","Kod","Girilen Adet","Kalan Adet","Proses","İş Emri No","Açıklama","Kullanıcı")
log_sort_state = {"col":"Tarih", "asc":False}
tree_log = ttk.Treeview(tab_log, columns=log_cols, show="headings", height=16)
for c in log_cols:
    tree_log.heading(c, text=c, command=lambda col=c: log_toggle_sort(col))
    tree_log.column(c, width=150, anchor="center")
tree_log.pack(fill="both", expand=True, padx=10, pady=(6,6))

log_info_var = tk.StringVar(value="")
tk.Label(tab_log, textvariable=log_info_var, bg="#1E1E1E", fg="#E0E0E0").pack(anchor="e", padx=16, pady=(0,8))

def build_log_query():
    kod = log_kod_var.get().strip().lower()
    prs = log_proses_var.get().strip()
    usr = log_user_var.get().strip().lower()
    isemri = log_isemri_var.get().strip().lower()
    d1 = parse_date_prefix(log_date_from.get())
    d2 = parse_date_prefix(log_date_to.get())

    with Session(engine) as s:
        q = select(IslemLog)
        if kod: q = q.where(func.lower(IslemLog.kod).like(f"%{kod}%"))
        if prs: q = q.where(IslemLog.proses == prs)
        if usr: q = q.where(func.lower(IslemLog.kullanici).like(f"%{usr}%"))
        if isemri: q = q.where(func.lower(IslemLog.isemri_no).like(f"%{isemri}%"))
        if d1:  q = q.where(IslemLog.tarih >= d1)
        if d2:  q = q.where(IslemLog.tarih <= d2 + " 23:59:59")
        colmap = {
            "Tarih": IslemLog.tarih,
            "Kod": IslemLog.kod,
            "Girilen Adet": IslemLog.girilen_adet,
            "Kalan Adet": IslemLog.kalan_adet,
            "Proses": IslemLog.proses,
            "İş Emri No": IslemLog.isemri_no,
            "Açıklama": IslemLog.aciklama,
            "Kullanıcı": IslemLog.kullanici
        }
        order_col = colmap.get(log_sort_state["col"], IslemLog.tarih)
        q = q.order_by(order_col.asc() if log_sort_state["asc"] else order_col.desc())
        return s.exec(q).all()

def log_tablo_yenile():
    rows = build_log_query()
    for r in tree_log.get_children(): tree_log.delete(r)
    for rec in rows:
        tree_log.insert("", tk.END, values=(
            rec.tarih, rec.kod, rec.girilen_adet, rec.kalan_adet,
            rec.proses, getattr(rec, "isemri_no", "-"), rec.aciklama, rec.kullanici
        ))
    log_info_var.set(f"Kayıt: {len(rows)}  |  Sıralama: {log_sort_state['col']} ({'↑' if log_sort_state['asc'] else '↓'})")

def log_toggle_sort(col:str):
    if log_sort_state["col"] == col:
        log_sort_state["asc"] = not log_sort_state["asc"]
    else:
        log_sort_state["col"] = col
        log_sort_state["asc"] = True if col!="Tarih" else False
    log_tablo_yenile()

def log_clear():
    log_kod_var.set(""); log_proses_var.set(""); log_user_var.set("")
    log_isemri_var.set(""); log_date_from.set(""); log_date_to.set("")
    log_tablo_yenile()

def log_sil_secili():
    pwd = simpledialog.askstring("Yetki", "Log silme şifresi:", show="*")
    if pwd != DB_PASSWORD:
        return messagebox.showwarning("Yetki", "Hatalı şifre.")
    sel = tree_log.selection()
    if not sel: return messagebox.showinfo("Bilgi","Silmek için satır seçin.")
    if not messagebox.askyesno("Onay","Seçili log kayıtları silinsin mi?"): return
    with Session(engine) as s:
        for iid in sel:
            val = tree_log.item(iid)["values"]
            tarih, kod, gir, kal, prs, isemri, ack, usr = val
            rec = s.exec(select(IslemLog).where(
                and_(
                    IslemLog.tarih==tarih, IslemLog.kod==kod,
                    IslemLog.girilen_adet==gir, IslemLog.kalan_adet==kal,
                    IslemLog.proses==prs, IslemLog.kullanici==usr,
                    func.coalesce(IslemLog.isemri_no,"-")==isemri
                )
            )).first()
            if rec: s.delete(rec)
        s.commit()
    log_tablo_yenile()
    messagebox.showinfo("Tamam","Seçili loglar silindi.")

frm_ara_btn = tk.Frame(tab_log, bg="#1E1E1E"); frm_ara_btn.pack(fill="x", padx=10, pady=(0,10))
b_srch = tk.Button(frm_ara_btn, text="Ara/Filtrele", command=log_tablo_yenile); btn_style(b_srch); b_srch.pack(side="left", padx=6)
b_clr  = tk.Button(frm_ara_btn, text="Temizle", command=log_clear); btn_style(b_clr); b_clr.pack(side="left", padx=6)
b_del  = tk.Button(frm_ara_btn, text="Seçili Logları Sil (Şifreli)", command=log_sil_secili); btn_style(b_del); b_del.pack(side="right", padx=6)

# ============================================================
# 5) ÜRETİM PLANI (v27) — Doğru Tır İlerlemesi + Çakışma Önleme
# ============================================================
tab_plan = tk.Frame(notebook, bg="#1E1E1E")
notebook.add(tab_plan, text="🧭 Üretim Planı")

# -----------------------------
# Üst Parametre Formu
# -----------------------------
frm_top = tk.LabelFrame(tab_plan, text="Plan Parametreleri", bg="#1E1E1E", fg="#E0E0E0")
frm_top.pack(fill="x", padx=10, pady=10)

tk.Label(frm_top, text="Proses:", bg="#1E1E1E", fg="#E0E0E0").grid(row=0, column=0, padx=8, pady=6, sticky="e")
plan_proses_var = tk.StringVar(value="Lazer")
ttk.Combobox(
    frm_top, textvariable=plan_proses_var, state="readonly",
    values=["Lazer", "Punch", "Fason"], width=18
).grid(row=0, column=1, padx=8, pady=6, sticky="w")

tk.Label(frm_top, text="Haftalık Takım (her ürün):", bg="#1E1E1E", fg="#E0E0E0").grid(row=0, column=2, padx=8, pady=6, sticky="e")
entry_haftalik_takim = tk.Entry(frm_top, width=10)
entry_haftalik_takim.grid(row=0, column=3, padx=8, pady=6, sticky="w")

tk.Label(frm_top, text="Toplam Tır:", bg="#1E1E1E", fg="#E0E0E0").grid(row=0, column=4, padx=8, pady=6, sticky="e")
entry_toplam_tir = tk.Entry(frm_top, width=10)
entry_toplam_tir.grid(row=0, column=5, padx=8, pady=6, sticky="w")

plan_status = tk.StringVar(value="Hazır.")
tk.Label(
    tab_plan, textvariable=plan_status, bg="#2B2B2B", fg="#E0E0E0",
    anchor="w", padx=10
).pack(fill="x", padx=10, pady=(0, 8))
def set_plan_status(m): plan_status.set(m)

# -----------------------------
# Plan Tablosu
# -----------------------------
frm_plan = tk.LabelFrame(tab_plan, text="Bu Haftanın Planı (Bekleyenler)", bg="#1E1E1E", fg="#E0E0E0")
frm_plan.pack(fill="both", expand=True, padx=10, pady=(0,10))

plan_cols = ("id","Kod","Adet","Takım","Tırlar","Proses","Durum")
tree_plan = ttk.Treeview(frm_plan, columns=plan_cols, show="headings", height=14)
for i, c in enumerate(plan_cols):
    tree_plan.heading(c, text=c)
    tree_plan.column(c, width=(60,200,140,100,160,120,140)[i], anchor="center")
tree_plan.pack(fill="both", expand=True, padx=6, pady=6)

# -----------------------------
# Yardımcılar
# -----------------------------
def _int_or(val, default):
    try: return int(val)
    except: return default

def _tir_sayisi_from_takim(takim: int) -> int:
    return max(1, math.ceil(takim / TEAMS_PER_TRUCK))

def plan_param_guncelle(toplam_tir=None, haftalik_takim=None):
    with Session(engine) as s:
        rec = s.exec(select(PlanParam)).first()
        if not rec:
            rec = PlanParam(
                toplam_tir = toplam_tir if toplam_tir is not None else DEFAULT_TOPLAM_TAKIM,
                haftalik_takim = haftalik_takim if haftalik_takim is not None else DEFAULT_HAFTALIK_TAKIM
            )
            s.add(rec); s.commit(); return
        if toplam_tir is not None:   rec.toplam_tir = toplam_tir
        if haftalik_takim is not None: rec.haftalik_takim = haftalik_takim
        s.add(rec); s.commit()

def plan_param_yukle():
    pp = plan_param_get_or_create()
    entry_haftalik_takim.delete(0, tk.END); entry_haftalik_takim.insert(0, str(pp.haftalik_takim))
    entry_toplam_tir.delete(0, tk.END); entry_toplam_tir.insert(0, str(pp.toplam_tir))

def stoklari_listele():
    with Session(engine) as s:
        return s.exec(select(StokKalemi).order_by(StokKalemi.kod)).all()

def bekleyen_planlari_listele():
    with Session(engine) as s:
        q = select(UretimPlan).where(UretimPlan.durum == "Bekleyen").order_by(UretimPlan.id.desc())
        return s.exec(q).all()

def plan_kaydi_get(pid: int):
    with Session(engine) as s:
        return s.get(UretimPlan, pid)

def plan_tablo_yenile():
    for r in tree_plan.get_children(): tree_plan.delete(r)
    for r in bekleyen_planlari_listele():
        tirlar = f"{r.tir_basla}-{r.tir_bitir}" if r.tir_basla != r.tir_bitir else f"{r.tir_basla}"
        tree_plan.insert("", tk.END, values=(r.id, r.kod, r.adet, r.takim_sayisi, tirlar, r.proses, r.durum))

def plan_param_kaydet_btn():
    haftalik = _int_or(entry_haftalik_takim.get().strip(), DEFAULT_HAFTALIK_TAKIM)
    toplam  = _int_or(entry_toplam_tir.get().strip(), DEFAULT_TOPLAM_TIR)
    plan_param_guncelle(toplam_tir=toplam, haftalik_takim=haftalik)
    set_plan_status("✅ Parametreler kaydedildi.")

# ------------------------------------------------------------
# KOD BAŞINA EN SON KULLANILAN TIR'I GÜVENLİ HESAPLA
# (Stok.last_tir ve TÜM planlardaki max(tir_bitir) dikkate alınır)
# ------------------------------------------------------------
def get_effective_last_tir(kod: str) -> int:
    last_tir_stok = 0
    last_tir_plan = 0
    with Session(engine) as s:
        rec = s.exec(select(StokKalemi).where(StokKalemi.kod == kod)).first()
        if rec and isinstance(rec.last_tir, int):
            last_tir_stok = rec.last_tir or 0
        # Tüm planlar (Bekleyen, İşleme Alındı, Tamamlandı) dahil — tekrar kullanım engellenir
        last_val = s.exec(select(func.max(UretimPlan.tir_bitir)).where(UretimPlan.kod == kod)).first()
        last_tir_plan = int(last_val or 0)
    return max(last_tir_stok, last_tir_plan)

# ------------------------------------------------------------
# PLAN OLUŞTUR (Çakışma yok, tır aralığı doğru, eksik/kalan tırda wrap YOK)
# ------------------------------------------------------------
def plan_olustur():
    pp = plan_param_get_or_create()
    proses     = plan_proses_var.get()
    haftalik   = _int_or(entry_haftalik_takim.get().strip(), pp.haftalik_takim)
    toplam_tir = _int_or(entry_toplam_tir.get().strip(), pp.toplam_tir)

    stok_list = [rec for rec in stoklari_listele() if rec.proses == proses and rec.adet_per_takim > 0]
    if not stok_list:
        return set_plan_status(f"❌ Bu proses için stokta kod yok: {proses}")

    created = 0
    with Session(engine) as s:
        for rec in stok_list:
            # Aynı kod+proses için BEKLEYEN plan varsa tekrar oluşturma
            mevcut = s.exec(
                select(UretimPlan).where(
                    UretimPlan.kod == rec.kod,
                    UretimPlan.proses == proses,
                    UretimPlan.durum == "Bekleyen"
                )
            ).first()
            if mevcut:
                continue

            eff_last = get_effective_last_tir(rec.kod)   # en son kullanılan tır
            tir_basla = eff_last + 1
            if tir_basla > toplam_tir:
                # Tır kapasitesi dolu — yeni plan yazma
                continue

            takim = haftalik
            adet = takim * rec.adet_per_takim
            tir_sayisi = _tir_sayisi_from_takim(takim)
            tir_bitir  = min(tir_basla + tir_sayisi - 1, toplam_tir)

            s.add(UretimPlan(
                kod=rec.kod, proses=proses,
                tir_basla=tir_basla, tir_bitir=tir_bitir,
                takim_sayisi=takim, adet=adet,
                durum="Bekleyen",
                olusturma_tarih=datetime.now().isoformat(" ", "seconds")
            ))
            created += 1

        s.commit()

    if created == 0:
        set_plan_status("ℹ️ Yeni plan oluşmadı (uygun tır aralığı yok veya bekleyen plan zaten var).")
    else:
        set_plan_status(f"✅ {proses} için {created} yeni plan oluşturuldu (her ürün {haftalik} takım).")

    plan_tablo_yenile()

# ------------------------------------------------------------
# PLAN → KUYRUĞA AT (last_tir ARTIRMA!)
# Not: last_tir YALNIZCA TAMAMLAMADA güncellenir.
# ------------------------------------------------------------
def plan_isleme_al():
    sel = tree_plan.selection()
    if not sel: return set_plan_status("ℹ️ Kuyruğa atmak için plan satırı seçin.")
    moved = 0
    with Session(engine) as s:
        for iid in sel:
            pid, kod, adet, takim, tirlar, proses, durum = tree_plan.item(iid)["values"]
            r = s.get(UretimPlan, pid)
            if not r or r.durum != "Bekleyen": 
                continue
            # Kuyruğa ekle
            s.add(AktifIs(
                kod=kod, adet=int(adet), proses=r.proses,
                tarih=datetime.now().isoformat(" ", "seconds"),
                durum="Bekliyor"
            ))
            # last_tir'i burada GÜNCELLEME — yalnızca TAMAMLANINCA güncellenecek
            r.durum = "İşleme Alındı"
            s.add(r)
            moved += 1
        s.commit()
    plan_tablo_yenile(); aktif_tablo_yenile()
    set_plan_status(f"🧾 Kuyruğa atıldı: {moved} satır (tır ilerlemesi tamamlama anında güncellenecek).")

# ------------------------------------------------------------
# PLAN TAMAMLAMA (stoktan düş + doğru son_tır)
# ------------------------------------------------------------
def plan_tamamla():
    sel = tree_plan.selection()
    if not sel: return set_plan_status("ℹ️ Tamamlamak için plan satırı seçin.")
    done = 0
    with Session(engine) as s:
        for iid in sel:
            pid, kod, adet, takim, tirlar, proses, durum = tree_plan.item(iid)["values"]
            r = s.get(UretimPlan, pid)
            if not r or r.durum == "Tamamlandı": 
                continue

            stok = s.exec(select(StokKalemi).where(StokKalemi.kod == kod)).first()
            if not stok:
                continue

            dus = min(int(adet), stok.toplam_adet)
            stok.toplam_adet = max(0, stok.toplam_adet - dus)

            # 🔒 SON TIR: sadece TAMAMLAMADA kesinleşir
            stok.last_tir = max(int(stok.last_tir or 0), int(r.tir_bitir or 0))

            s.add(stok); s.commit(); s.refresh(stok)
            kalan = stok.toplam_adet

            # Log
            with Session(engine) as s2:
                s2.add(IslemLog(
                    tarih=datetime.now().isoformat(" ", "seconds"),
                    kod=kod, girilen_adet=dus, kalan_adet=kalan,
                    proses=r.proses,
                    aciklama=f"Plan tamamlandı (Tırlar {r.tir_basla}-{r.tir_bitir})",
                    kullanici=current_user["name"]
                ))
                s2.commit()

            r.durum = "Tamamlandı"
            s.add(r); s.commit()
            done += 1

    stok_tablo_yenile(); plan_tablo_yenile(); log_tablo_yenile()
    set_plan_status(f"✅ Tamamlandı ve stok düşüldü: {done} satır.")
    if MATPLOT_OK:
        try: panel_hesapla_ve_ciz()
        except: pass

# ------------------------------------------------------------
# Sil / Hepsini Temizle
# ------------------------------------------------------------
def plan_sil():
    sel = tree_plan.selection()
    if not sel: return set_plan_status("ℹ️ Silmek için plan satırı seçin.")
    silinen = 0
    atlanan = 0
    with Session(engine) as s:
        for iid in sel:
            pid, *_ = tree_plan.item(iid)["values"]
            r = s.get(UretimPlan, pid)
            if not r:
                continue
            if r.durum == "Tamamlandı":
                atlanan += 1
                continue
            s.delete(r); silinen += 1
        s.commit()
    plan_tablo_yenile()
    msg = f"🗑️ Silindi: {silinen}"
    if atlanan: msg += f" | Tamamlandı olduğu için silinmedi: {atlanan}"
    set_plan_status(msg)

def plan_clear_all():
    if not messagebox.askyesno("Onay", "TÜM plan satırları silinsin mi? (Tamamlananlar da dahil)"):
        return
    with Session(engine) as s:
        rows = s.exec(select(UretimPlan)).all()
        for r in rows: s.delete(r)
        s.commit()
    plan_tablo_yenile()
    set_plan_status("🧹 Tüm plan listesi temizlendi.")

# ------------------------------------------------------------
# Çift tık ile adet/tır düzenleme
# ------------------------------------------------------------
def _plan_edit_adet(plan_id: int):
    r = plan_kaydi_get(plan_id)
    if not r:  return set_plan_status("❌ Plan kaydı bulunamadı.")
    if r.durum == "Tamamlandı": 
        return set_plan_status("ℹ️ Tamamlanan planda değişiklik yapılamaz.")

    rec = None
    with Session(engine) as s:
        rec = s.exec(select(StokKalemi).where(StokKalemi.kod == r.kod)).first()
    if not rec or rec.adet_per_takim <= 0:
        return set_plan_status("❌ Stok kaydı/adet_per_takim geçersiz.")

    yeni = simpledialog.askstring("Adet Düzenle", f"{r.kod} için yeni adet (eski: {r.adet}):")
    if yeni is None: return
    try:
        yeni_adet = int(yeni)
        if yeni_adet <= 0: raise ValueError()
    except:
        return set_plan_status("❌ Geçersiz adet.")

    yeni_takim      = max(1, math.ceil(yeni_adet / rec.adet_per_takim))
    yeni_tir_sayisi = max(1, math.ceil(yeni_takim / TEAMS_PER_TRUCK))
    pp              = plan_param_get_or_create()

    # Başlangıç tırı değişmiyor — bitiş tırını kapasiteye göre güncelle
    yeni_tir_bitir  = min(r.tir_basla + yeni_tir_sayisi - 1, pp.toplam_tir)

    with Session(engine) as s:
        rr = s.get(UretimPlan, r.id)
        if not rr: return
        rr.adet = yeni_adet
        rr.takim_sayisi = yeni_takim
        rr.tir_bitir = yeni_tir_bitir
        s.add(rr); s.commit()

    plan_tablo_yenile()
    set_plan_status(f"✏️ {r.kod} güncellendi → Adet: {yeni_adet}, Takım: {yeni_takim}, Tırlar: {r.tir_basla}-{yeni_tir_bitir}")

def on_plan_dblclick(event):
    item = tree_plan.identify_row(event.y)
    if not item: return
    vals = tree_plan.item(item)["values"]
    if not vals: return
    _plan_edit_adet(int(vals[0]))
tree_plan.bind("<Double-1>", on_plan_dblclick)

# ------------------------------------------------------------
# Export (Excel / PDF)
# ------------------------------------------------------------
def export_plan_to_excel():
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    except Exception:
        return messagebox.showwarning("Eksik Modül","openpyxl kurulu değil.")

    children = tree_plan.get_children()
    if not children:
        messagebox.showinfo("Bilgi", "Listede veri yok."); return

    wb = Workbook(); ws = wb.active; ws.title = "Uretim Plani"
    ws.merge_cells("A1:G1"); ws["A1"] = "ROVENMA ÜRETİM TAKİP SİSTEMİ – ÜRETİM PLANI"
    ws["A1"].font = Font(bold=True, size=14); ws["A1"].alignment = Alignment(horizontal="center")
    headers = ["ID", "Kod", "Adet", "Takım", "Tırlar", "Proses", "Durum"]; ws.append(headers)
    header_fill = PatternFill("solid", fgColor="2B2B2B")
    thin = Side(style="thin", color="888888")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=2, column=col_idx)
        cell.value = h
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")
        cell.border = border

    row_idx = 3
    for iid in children:
        vals = tree_plan.item(iid)["values"]
        ws.append(vals)
        for c in range(1, 7+1):
            ws.cell(row=row_idx, column=c).border = border
            ws.cell(row=row_idx, column=c).alignment = Alignment(horizontal="center")
        row_idx += 1

    for col in range(1, 7+1):
        ws.column_dimensions[chr(64+col)].width = 18

    fname = filedialog.asksaveasfilename(
        defaultextension=".xlsx",
        filetypes=[("Excel Workbook","*.xlsx")],
        initialfile=f"uretim_plani_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    )
    if not fname: return
    wb.save(fname)
    messagebox.showinfo("Tamam", f"Excel kaydedildi:\n{fname}")

def export_plan_to_pdf():
    try:
        from reportlab.pdfgen import canvas
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.units import cm
    except Exception:
        return messagebox.showwarning("Eksik Modül","reportlab kurulu değil.")

    children = tree_plan.get_children()
    if not children:
        messagebox.showinfo("Bilgi", "Listede veri yok."); return

    fname = filedialog.asksaveasfilename(
        defaultextension=".pdf",
        filetypes=[("PDF","*.pdf")],
        initialfile=f"uretim_plani_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf"
    )
    if not fname: return

    c = canvas.Canvas(fname, pagesize=A4)
    width, height = A4
    c.setFont("Helvetica-Bold", 14); c.drawString(2*cm, height-2*cm, "ROVENMA ÜRETİM TAKİP SİSTEMİ")
    c.setFont("Helvetica", 11); c.drawString(2*cm, height-2.6*cm, f"Haftalık Üretim Planı – {datetime.now().strftime('%d/%m/%Y %H:%M')}")
    c.drawString(2*cm, height-3.1*cm, f"Hazırlayan: {current_user['name']}")

    col_titles = ["ID","Kod","Adet","Takım","Tırlar","Proses","Durum"]
    col_x = [1.5*cm, 3.5*cm, 6.0*cm, 8.0*cm, 10.5*cm, 13.0*cm, 15.5*cm]
    y = height - 4*cm
    c.setFont("Helvetica-Bold", 10)
    for i, t in enumerate(col_titles): c.drawString(col_x[i], y, t)
    c.line(1.3*cm, y-0.2*cm, width-1.3*cm, y-0.2*cm)

    c.setFont("Helvetica", 10); y -= 0.7*cm
    for iid in children:
        vals = tree_plan.item(iid)["values"]
        for i, v in enumerate(vals): c.drawString(col_x[i], y, str(v))
        y -= 0.6*cm
        if y < 2*cm:
            c.showPage()
            c.setFont("Helvetica-Bold", 14); c.drawString(2*cm, height-2*cm, "ROVENMA ÜRETİM TAKİP SİSTEMİ")
            c.setFont("Helvetica", 11); c.drawString(2*cm, height-2.6*cm, f"Haftalık Üretim Planı – {datetime.now().strftime('%d/%m/%Y %H:%M')}")
            c.drawString(2*cm, height-3.1*cm, f"Hazırlayan: {current_user['name']}")
            c.setFont("Helvetica-Bold", 10); y = height - 4*cm
            for i, t in enumerate(col_titles): c.drawString(col_x[i], y, t)
            c.line(1.3*cm, y-0.2*cm, width-1.3*cm, y-0.2*cm); y -= 0.7*cm

    c.save()
    messagebox.showinfo("Tamam", f"PDF oluşturuldu:\n{fname}")

# -----------------------------
# Alt Butonlar (Eksiksiz)
# -----------------------------
frm_btn = tk.Frame(tab_plan, bg="#1E1E1E")
frm_btn.pack(fill="x", padx=10, pady=(0,10))

for txt, cmd in [
    ("Parametreleri Yükle", plan_param_yukle),
    ("Parametreleri Kaydet", plan_param_kaydet_btn),
    ("Planı Oluştur", plan_olustur),
    ("İşleme Al (Kuyruğa At)", plan_isleme_al),
    ("Tamamlandı (Stoktan Düş)", plan_tamamla),
    ("Sil", plan_sil),
    ("🧹 Tüm Planı Temizle", plan_clear_all),
]:
    b = tk.Button(frm_btn, text=txt, command=cmd); btn_style(b); b.pack(side="left", padx=6)

bE = tk.Button(frm_btn, text="💾 Excel’e Aktar", command=export_plan_to_excel); btn_style(bE); bE.pack(side="right", padx=6)
bP = tk.Button(frm_btn, text="📑 PDF Oluştur", command=export_plan_to_pdf); btn_style(bP); bP.pack(side="right", padx=6)


# ------------------------------------------------------------
# FOOTER / İMZA
# ------------------------------------------------------------
footer = tk.Frame(app_frame, bg="#1E1E1E")
footer.pack(fill="x", side="bottom")
tk.Label(footer, text="© Developed by Muhammet Koçoğlu x ChatGPT",
         bg="#1E1E1E", fg="#888", font=("Segoe UI", 9, "italic")).pack(pady=6)

# ------------------------------------------------------------
# BAŞLAT
# ------------------------------------------------------------
show_login()
root.mainloop()
