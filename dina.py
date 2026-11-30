import io
import math
import os
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime

try:
    from PIL import Image, ImageDraw, ImageFont, ImageTk
    HAS_PIL = True
except ImportError:
    HAS_PIL = False

try:
    from docx import Document
    from docx.shared import Pt, Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

try:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfgen import canvas
    from reportlab.pdfbase.pdfmetrics import stringWidth
    HAS_PDF = True
except ImportError:
    HAS_PDF = False

PAL = {
    "bg": "#FFF9FC", "surf": "#FFFFFF", "paper": "#FFFEFD", "ink": "#4A352F",
    "soft": "#7A5E54", "line": "#E5D6DE", "foc": "#C49A7C",
    "dots": ["#FAD0E2", "#C8E1FF", "#E2D4FF", "#FFF1B8", "#EBD3C4"],
    "r1": "#F5B5D0", "r2": "#CDB9FF",
    "spark": "#FFD670", "mint": "#9EC5FF", "peach": "#C8E1FF",
    "p1": "#FFF1B8", "p2": "#E8DFFF", "p3": "#E6F0FF",
    "sig_bg": "#FFE6F0", "sig_line": "#F2C2D6",
    "b1": ("#C8E1FF", "#A9CFFF"),
    "b2": ("#D4E6FF", "#B6D4FF"),
    "b3": ("#FAD0E2", "#F3B2CE"),
    "b4": ("#E2D4FF", "#CBB7FF"),
    "b5": ("#EBD3C4", "#DCBA9F"),
}

LETTER_SPECS = {
    "Surat Izin Kuliah": ("izin tidak mengikuti perkuliahan", "Waktu / Sesi", "Mata Kuliah", "Alasan pengajuan izin", "Setelah keperluan selesai, saya akan mengejar materi dan tugas perkuliahan yang tertinggal."),
    "Surat Izin Pinjam Ruangan": ("izin peminjaman ruangan", "Hari / Tanggal", "Ruangan", "Tujuan / alasan peminjaman", "Kami berkomitmen menjaga kebersihan, ketertiban, dan fasilitas ruangan selama kegiatan berlangsung."),
    "Surat Undangan Rapat": ("undangan rapat", "Waktu", "Tempat", "Agenda / alasan rapat", "Kami sangat mengharapkan kehadiran tepat waktu demi kelancaran jalannya rapat."),
    "Surat Dispensasi Kegiatan": ("dispensasi kegiatan", "Waktu", "Lokasi", "Uraian / alasan dispensasi", ""),
    "Surat Peminjaman Alat": ("peminjaman alat/perlengkapan", "Waktu Pinjam", "Lokasi Guna", "Keperluan / alasan peminjaman", "Alat akan dijaga dan dikembalikan dalam kondisi baik sesuai kesepakatan."),
    "Surat Izin Tidak Masuk Kerja / Magang": ("izin tidak masuk kerja/magang", "Waktu", "Unit / Lokasi", "Alasan tidak masuk", ""),
}

FONT_PATHS = [
    r"C:\Windows\Fonts\times.ttf", r"C:\Windows\Fonts\Times.ttf",
    "/usr/share/fonts/truetype/msttcorefonts/Times_New_Roman.ttf",
    "/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf",
    "/System/Library/Fonts/Supplemental/Times New Roman.ttf",
]

FAIRY_FONT_FAMILIES = [
    "Lucida Calligraphy",
    "Monotype Corsiva",
    "Gabriola",
    "Segoe Script",
    "Freestyle Script",
    "Edwardian Script ITC",
    "Palatino Linotype",
    "Book Antiqua",
    "Georgia",
    "Times New Roman",
]


def pick_fairy_font(root, size=22):
    try:
        import tkinter.font as tkfont
        available = {f.lower(): f for f in tkfont.families(root)}
        for fam in FAIRY_FONT_FAMILIES:
            if fam.lower() in available:
                chosen = available[fam.lower()]
                slant = "roman" if any(k in chosen.lower() for k in ("script", "calligraphy", "corsiva", "gabriola")) else "italic"
                return (chosen, size, f"bold {slant}".strip())
    except Exception:
        pass
    return ("Georgia", size, "bold italic")


def lerp_hex(c1, c2, t):
    return "#" + "".join(
        f"{int(int(c1[i:i+2], 16) + (int(c2[i:i+2], 16) - int(c1[i:i+2], 16)) * t):02x}"
        for i in (1, 3, 5)
    )


def pick(d, k, fb):
    return d.get(k, "").strip() or fb


def img_to_buf(img):
    if not img or not HAS_PIL:
        return None
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return buf


def bubble_box(cv, x1, y1, x2, y2, r, fill, outline, tag="bbl", width=1):
    cv.delete(tag)
    r = max(2, min(r, (x2 - x1) // 2, (y2 - y1) // 2))
    pts = [
        x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r,
        x2, y2 - r, x2, y2, x2 - r, y2, x1 + r, y2,
        x1, y2, x1, y2 - r, x1, y1 + r, x1, y1,
    ]
    cv.create_polygon(pts, smooth=True, fill=fill, outline=outline, width=width, tags=tag)


def build_paragraphs(d):
    n, nim, inst, ktk = pick(d, "nama", "[Nama Lengkap]"), pick(d, "nim_id", "[NIM / ID]"), pick(d, "instansi", "[Prodi / Divisi]"), pick(d, "kontak", "[Kontak]")
    kota, tgl, tuj = pick(d, "kota", "[Kota]"), pick(d, "tanggal", datetime.now().strftime("%d %B %Y")), pick(d, "tujuan", "[Penerima]")
    wkt, lok, als = pick(d, "detail_waktu", "[Hari, Tanggal & Jam]"), pick(d, "detail_lokasi", "[Ruangan / Tempat]"), pick(d, "alasan", "[Alasan / Keperluan]")
    cat, j = d.get("catatan", "").strip(), d["jenis_surat"]
    aksi, lw, ll, la, penutup = LETTER_SPECS.get(j, LETTER_SPECS["Surat Izin Kuliah"])

    ident = [("left", x) for x in (f"Nama : {n}", f"NIM / ID : {nim}", f"Prodi / Unit : {inst}", f"Kontak : {ktk}")]
    head = [("right", f"{kota}, {tgl}"), ("left", f"Kepada Yth.\n{tuj}\ndi Tempat"), ("left", "Dengan hormat,")]
    if j == "Surat Undangan Rapat":
        body = [("justify", f"Kami dari {inst} ({n} - {ktk}) mengundang Bapak/Ibu/Saudara/i untuk hadir pada {aksi}:"), ("left", f"{lw} : {wkt}"), ("left", f"{ll} : {lok}"), ("justify", f"{la}: {als}")]
    else:
        body = [("justify", "Saya yang bertanda tangan di bawah ini:" if j != "Surat Izin Pinjam Ruangan" else "Sehubungan dengan agenda kegiatan, saya/kami:"), *ident, ("justify", f"Mengajukan {aksi} pada:" if any(k in j for k in ("Pinjam", "Dispensasi", "Peminjaman")) else f"Menyampaikan/mengajukan {aksi} pada:"), ("left", f"{lw} : {wkt}"), ("left", f"{ll} : {lok}"), ("justify", f"{la}: {als}")]
    if penutup:
        body.append(("justify", penutup))
    foot = [("justify", "Demikian surat ini kami sampaikan. Atas perhatian dan kerja sama yang diberikan, kami ucapkan terima kasih.")]
    if cat:
        foot.append(("justify", f"Catatan tambahan: {cat}"))
    foot.append(("left", f"Hormat kami,\n\n\n{n}\n{nim} | {inst}\nKontak: {ktk}"))
    return head + body + foot


def wrap_lines(para, measure, max_w):
    out = []
    for raw in (para.splitlines() or [""]):
        words = raw.split()
        if not words:
            out.append("")
            continue
        cur = words[0]
        for w in words[1:]:
            if measure(f"{cur} {w}") <= max_w:
                cur = f"{cur} {w}"
            else:
                out.append(cur)
                cur = w
        out.append(cur)
    return out


def load_font(size):
    if not HAS_PIL:
        return None
    for p in FONT_PATHS:
        if os.path.exists(p):
            try:
                return ImageFont.truetype(p, size=size)
            except OSError:
                pass
    return ImageFont.load_default()


class AutoLetterApp:
    def __init__(self, root):
        self.root = root
        self.fields, self.hover_jobs, self.paragraphs = {}, {}, []
        self.last_pos, self.has_sig = None, False
        self.today_str = datetime.now().strftime("%d %B %Y")
        self.logo_img = self.logo_tk = None
        self.title_font = pick_fairy_font(root, size=21)
        self.welcome_font = pick_fairy_font(root, size=30)
        self.welcome_job = None
        self.welcome_phase = 0.0
        self._half_sync_scheduled = False

        root.title("Auto Letter by dina")
        root.geometry("1120x680")
        root.minsize(880, 560)
        root.configure(bg=PAL["bg"])

        self.clear_sig_img()
        style = ttk.Style(root)
        style.theme_use("clam")
        style.configure("Smooth.TCombobox", fieldbackground=PAL["p2"], background=PAL["b4"][0], foreground=PAL["ink"], bordercolor=PAL["line"], arrowcolor=PAL["ink"], padding=8)
        self.build_ui()
        self.update_preview()
        self.show_welcome()

    def clear_sig_img(self):
        if HAS_PIL:
            self.sig_img = Image.new("RGBA", (360, 120), (255, 255, 255, 0))
            self.sig_draw = ImageDraw.Draw(self.sig_img)
        else:
            self.sig_img = self.sig_draw = None

    def bubble_card(self, parent, r=24, fill=PAL["surf"], outline=PAL["line"], pad_x=16, pad_y=14, expand_fill=False):
        cv = tk.Canvas(parent, bg=PAL["bg"], highlightthickness=0)
        inner = tk.Frame(cv, bg=fill)
        win = cv.create_window((pad_x, pad_y), window=inner, anchor="nw")

        def sync(ev=None):
            w = ev.width if (ev and ev.width > 2) else cv.winfo_width()
            if expand_fill:
                h = ev.height if (ev and ev.height > 2) else cv.winfo_height()
                if w > 2 and h > 2:
                    bubble_box(cv, 2, 2, w - 2, h - 2, r, fill, outline, "card")
                    cv.lower("card")
                    cv.itemconfig(win, width=max(10, w - pad_x * 2), height=max(10, h - pad_y * 2))
            else:
                ih = inner.winfo_reqheight()
                h = max(ih + pad_y * 2, 40)
                if w > 2 and h > 2:
                    cv.configure(height=h)
                    bubble_box(cv, 2, 2, w - 2, h - 2, r, fill, outline, "card")
                    cv.lower("card")
                    cv.itemconfig(win, width=max(10, w - pad_x * 2), height=max(10, ih))

        cv.bind("<Configure>", sync)
        if not expand_fill:
            inner.bind("<Configure>", lambda _e: sync())
        return cv, inner

    def btn(self, parent, label, colors, cmd, pady=6, px=10, font=("Segoe UI", 8, "bold"), r=15, width=None):
        cb, ch = colors
        btn_h = pady * 2 + 18
        init_w = width or (len(label) * 8 + px * 2)
        cv = tk.Canvas(parent, width=init_w, height=btn_h, bg=parent.cget("bg"), highlightthickness=0, cursor="hand2")
        cur_bg = [cb]

        def paint(w=None):
            cw = w or cv.winfo_width() or init_w
            ch_px = cv.winfo_height() or btn_h
            bubble_box(cv, 1, 1, cw - 1, ch_px - 1, r, cur_bg[0], PAL["line"], "bshape")
            cv.delete("blbl")
            cv.create_text(cw // 2, ch_px // 2, text=label, font=font, fill=PAL["ink"], tags="blbl")

        cv.bind("<Configure>", lambda e: paint(e.width))

        def anim(target, step=0):
            k = str(cv)
            if k in self.hover_jobs:
                self.root.after_cancel(self.hover_jobs[k])
            t = min(1.0, (step + 1) / 6)
            cur_bg[0] = lerp_hex(cur_bg[0], target, t)
            paint()
            if step + 1 < 6:
                self.hover_jobs[k] = self.root.after(16, lambda: anim(target, step + 1))

        cv.bind("<Enter>", lambda _e: anim(ch))
        cv.bind("<Leave>", lambda _e: anim(cb))
        cv.bind("<Button-1>", lambda _e: cmd())
        paint()
        return cv

    def draw_sparkle(self, canvas, cx, cy, size, fill, outline="", tag="orn"):
        pts = [
            cx, cy - size,
            cx + size * 0.28, cy - size * 0.28,
            cx + size, cy,
            cx + size * 0.28, cy + size * 0.28,
            cx, cy + size,
            cx - size * 0.28, cy + size * 0.28,
            cx - size, cy,
            cx - size * 0.28, cy - size * 0.28,
        ]
        canvas.create_polygon(pts, smooth=True, fill=fill, outline=outline, width=1 if outline else 0, tags=tag)

    def draw_heart(self, canvas, cx, cy, s, fill, tag="orn"):
        canvas.create_oval(cx - s, cy - s * 0.7, cx, cy + s * 0.25, fill=fill, outline="", tags=tag)
        canvas.create_oval(cx, cy - s * 0.7, cx + s, cy + s * 0.25, fill=fill, outline="", tags=tag)
        canvas.create_polygon(cx - s * 0.92, cy + s * 0.05, cx + s * 0.92, cy + s * 0.05, cx, cy + s * 1.1, fill=fill, outline="", smooth=True, tags=tag)

    def draw_ribbon(self, cx, cy, col):
        c = self.bg_canvas
        for dx in (-1, 1):
            c.create_polygon(cx + dx * 24, cy - 12, cx + dx * 4, cy, cx + dx * 24, cy + 12, fill=col, outline="", smooth=True, tags="pat")
            c.create_line(cx + dx * 3, cy + 6, cx + dx * 12, cy + 20, fill=col, width=3, capstyle=tk.ROUND, tags="pat")
        c.create_oval(cx - 6, cy - 6, cx + 6, cy + 6, fill=PAL["surf"], outline=col, width=2, tags="pat")
        self.draw_sparkle(c, cx + 34, cy - 14, 7, PAL["spark"], tag="pat")

    def draw_bg(self):
        w, h = self.bg_canvas.winfo_width(), self.bg_canvas.winfo_height()
        if w <= 1 or h <= 1:
            return
        self.bg_canvas.delete("pat")
        idx = 0
        for y in range(14, h, 36):
            shift = 18 if ((y // 36) % 2 == 1) else 0
            for x in range(14 + shift, w, 36):
                mod = idx % 15
                if mod == 4:
                    self.draw_sparkle(self.bg_canvas, x, y, 6, PAL["spark"], tag="pat")
                elif mod == 9:
                    self.draw_heart(self.bg_canvas, x, y, 4.5, PAL["r1"], tag="pat")
                else:
                    r = 5 if idx % 3 == 0 else 4
                    self.bg_canvas.create_oval(x - r, y - r, x + r, y + r, fill=PAL["dots"][idx % len(PAL["dots"])], outline="", tags="pat")
                idx += 1
        self.bg_canvas.create_oval(-85, -85, 200, 180, fill=PAL["p1"], outline="", tags="pat")
        self.bg_canvas.create_oval(w - 205, h - 165, w + 85, h + 85, fill=PAL["p2"], outline="", tags="pat")
        self.bg_canvas.create_oval(w // 2 - 90, -50, w // 2 + 90, 90, fill=PAL["p3"], outline="", tags="pat")
        self.draw_ribbon(w - 64, 46, PAL["r1"])
        self.draw_ribbon(64, h - 46, PAL["r2"])
        self.draw_sparkle(self.bg_canvas, 92, 118, 9, PAL["r2"], tag="pat")
        self.draw_heart(self.bg_canvas, w - 96, h - 108, 6.5, PAL["b3"][0], tag="pat")
        self.bg_canvas.lower("pat")

    def bind_wheel(self, widget, target):
        def on_wheel(ev):
            d = int(-1 * (ev.delta / 120)) if ev.delta else (-1 if ev.num == 4 else 1)
            target.yview_scroll(d, "units")
        for ev in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            widget.bind(ev, on_wheel, add="+")

    def choose_logo(self):
        if not HAS_PIL:
            return messagebox.showerror("Pustaka Belum Ada", "Jalankan: pip install pillow")
        path = filedialog.askopenfilename(title="Pilih Logo", filetypes=[("Gambar Logo", "*.png *.jpg *.jpeg *.webp"), ("Semua Berkas", "*.*")])
        if path:
            try:
                self.logo_img = Image.open(path).convert("RGBA")
                self.logo_label.config(text=os.path.basename(path))
                self.update_preview()
            except Exception as err:
                messagebox.showerror("Gagal Memuat Logo", str(err))

    def clear_logo(self):
        self.logo_img = self.logo_tk = None
        if hasattr(self, "logo_label"):
            self.logo_label.config(text="Belum dipilih")
        self.update_preview()

    def build_header_pill(self, parent):
        wrap = tk.Frame(parent, bg=PAL["bg"])
        wrap.grid(row=0, column=0, sticky="ew", padx=16, pady=(8, 3))
        wrap.columnconfigure(0, weight=1)

        left_pill = tk.Frame(wrap, bg=PAL["bg"])
        left_pill.grid(row=0, column=0, sticky="w")
        cv = tk.Canvas(left_pill, height=40, bg=PAL["bg"], highlightthickness=0)
        cv.pack(side=tk.LEFT)

        lbl_id = cv.create_text(32, 20, text="Auto Letter", font=self.title_font, fill=PAL["ink"], anchor="w")

        def paint_pill(_ev=None):
            cv.delete("pill_bg", "pill_orn")
            bb = cv.bbox(lbl_id)
            text_w = (bb[2] - bb[0]) if bb else 125
            total_w = max(175, text_w + 54)
            cv.configure(width=total_w + 16)
            bubble_box(cv, 2, 2, total_w, 38, 18, PAL["surf"], PAL["line"], "pill_bg", width=1.5)
            cv.lower("pill_bg")
            self.draw_sparkle(cv, 17, 20, 6, PAL["spark"], PAL["foc"], tag="pill_orn")
            self.draw_heart(cv, total_w - 16, 15, 4, PAL["b3"][0], tag="pill_orn")
            cv.create_oval(total_w - 8, 26, total_w - 3, 31, fill=PAL["r2"], outline="", tags="pill_orn")

        cv.bind("<Configure>", paint_pill)
        paint_pill()

        self.btn(left_pill, "Welcome", PAL["b3"], self.show_welcome, pady=5, px=12, font=("Segoe UI", 8, "bold"), r=15, width=82).pack(side=tk.LEFT, padx=(10, 0), pady=4)

    def build_welcome_screen(self, parent):
        self.welcome_frame = tk.Frame(parent, bg=PAL["bg"])
        self.welcome_frame.columnconfigure(0, weight=1)
        self.welcome_frame.rowconfigure(0, weight=1)

        holder = tk.Frame(self.welcome_frame, bg=PAL["bg"])
        holder.grid(row=0, column=0)

        card_cv, card = self.bubble_card(holder, r=30, fill=PAL["surf"], outline=PAL["line"], pad_x=36, pad_y=24)
        card_cv.grid(row=0, column=0, sticky="ew")
        card.columnconfigure(0, weight=1)

        self.lottie_cv = tk.Canvas(card, width=360, height=130, bg=PAL["surf"], highlightthickness=0)
        self.lottie_cv.grid(row=0, column=0, pady=(0, 6))
        self.lottie_cv.bind("<Configure>", lambda _e: self._render_welcome_lottie())

        tk.Label(card, text="Welcome", font=self.welcome_font, bg=PAL["surf"], fg=PAL["ink"]).grid(row=1, column=0, pady=(0, 14))

        self.btn(
            card,
            "Create a Letter",
            PAL["b1"],
            self.show_editor,
            pady=8,
            px=22,
            font=("Segoe UI", 10, "bold"),
            r=18,
            width=165,
        ).grid(row=2, column=0, pady=(0, 2))

    def _render_welcome_lottie(self):
        c = self.lottie_cv
        c.delete("all")
        w = max(c.winfo_width() or 360, 240)
        h = max(c.winfo_height() or 130, 110)
        cx, cy = w // 2, h // 2
        t = self.welcome_phase

        orb_r = 38 + math.sin(t * 2.2) * 3
        c.create_oval(cx - orb_r, cy - orb_r, cx + orb_r, cy + orb_r, fill=PAL["p2"], outline=PAL["r2"], width=2)
        inner_r = 24 + math.cos(t * 2.6) * 2
        c.create_oval(cx - inner_r, cy - inner_r, cx + inner_r, cy + inner_r, fill=PAL["sig_bg"], outline=PAL["r1"], width=2)

        orbit_colors = [PAL["b1"][1], PAL["r1"], PAL["r2"], PAL["spark"], PAL["b5"][1]]
        for i, col in enumerate(orbit_colors):
            ang = t * 1.4 + i * (2 * math.pi / len(orbit_colors))
            ox = cx + math.cos(ang) * 62
            oy = cy + math.sin(ang) * 28
            rad = 5.5 + math.sin(t * 3 + i) * 1.2
            c.create_oval(ox - rad, oy - rad, ox + rad, oy + rad, fill=col, outline="")

        float_y1 = cy - 18 + math.sin(t * 2.5) * 5
        float_y2 = cy + 16 + math.cos(t * 2.5) * 5
        self.draw_sparkle(c, cx - 102, float_y1, 10 + math.sin(t * 3) * 1.5, PAL["spark"], PAL["foc"], tag="w_orn")
        self.draw_heart(c, cx + 102, float_y2, 8.5 + math.cos(t * 3) * 1.2, PAL["r1"], tag="w_orn")

        self.draw_sparkle(c, cx, cy, 13 + math.sin(t * 3.5) * 2, PAL["spark"], PAL["ink"], tag="w_center")

    def _tick_welcome_lottie(self):
        self.welcome_phase += 0.08
        if self.welcome_frame.winfo_ismapped():
            self._render_welcome_lottie()
        self.welcome_job = self.root.after(35, self._tick_welcome_lottie)

    def show_welcome(self):
        self.editor_frame.grid_remove()
        self.welcome_frame.grid(row=0, column=0, sticky="nsew")
        self._render_welcome_lottie()
        if not self.welcome_job:
            self._tick_welcome_lottie()

    def show_editor(self):
        if self.welcome_job:
            self.root.after_cancel(self.welcome_job)
            self.welcome_job = None
        self.welcome_frame.grid_remove()
        self.editor_frame.grid(row=0, column=0, sticky="nsew")
        self.root.after(20, self._sync_half_split)

    def _sync_half_split(self, _ev=None):
        if self._half_sync_scheduled:
            return
        self._half_sync_scheduled = True

        def apply():
            self._half_sync_scheduled = False
            if hasattr(self, "paned") and self.paned.winfo_ismapped():
                total_w = self.paned.winfo_width()
                if total_w > 200:
                    half = max(360, total_w // 2)
                    self.paned.paneconfigure(self.left_cv, width=half)

        self.root.after_idle(apply)

    def build_ui(self):
        self.bg_canvas = tk.Canvas(self.root, bg=PAL["bg"], highlightthickness=0)
        self.bg_canvas.pack(fill=tk.BOTH, expand=True)
        cont = tk.Frame(self.bg_canvas, bg=PAL["bg"])
        win = self.bg_canvas.create_window((0, 0), window=cont, anchor="nw")
        self.bg_canvas.bind("<Configure>", lambda e: (self.bg_canvas.itemconfig(win, width=e.width, height=e.height), self.draw_bg()))
        cont.columnconfigure(0, weight=1)
        cont.rowconfigure(0, weight=1)

        self.build_welcome_screen(cont)

        self.editor_frame = tk.Frame(cont, bg=PAL["bg"])
        self.editor_frame.columnconfigure(0, weight=1)
        self.editor_frame.rowconfigure(1, weight=1)

        self.build_header_pill(self.editor_frame)

        self.paned = tk.PanedWindow(self.editor_frame, orient=tk.HORIZONTAL, sashrelief=tk.FLAT, sashwidth=10, bg=PAL["bg"])
        self.paned.grid(row=1, column=0, sticky="nsew", padx=16, pady=(1, 10))
        self.paned.bind("<Configure>", self._sync_half_split)

        self.left_cv, left = self.bubble_card(self.paned, r=26, fill=PAL["surf"], outline=PAL["line"], pad_x=8, pad_y=6, expand_fill=True)
        left.columnconfigure(0, weight=1)
        left.rowconfigure(0, weight=1)
        form_cv = tk.Canvas(left, bg=PAL["surf"], highlightthickness=0)
        sb = ttk.Scrollbar(left, orient="vertical", command=form_cv.yview)
        self.form = tk.Frame(form_cv, bg=PAL["surf"], padx=10, pady=8)
        self.form.columnconfigure(1, weight=1)
        self.form.bind("<Configure>", lambda _e: form_cv.configure(scrollregion=form_cv.bbox("all")))
        fw = form_cv.create_window((0, 0), window=self.form, anchor="nw")
        form_cv.bind("<Configure>", lambda e: form_cv.itemconfig(fw, width=e.width))
        form_cv.configure(yscrollcommand=sb.set)
        form_cv.grid(row=0, column=0, sticky="nsew")
        sb.grid(row=0, column=1, sticky="ns")
        self.bind_wheel(form_cv, form_cv)
        self.bind_wheel(self.form, form_cv)
        self.populate_form(form_cv)
        self.paned.add(self.left_cv, minsize=360, width=540)

        right_cv, right = self.bubble_card(self.paned, r=26, fill=PAL["surf"], outline=PAL["line"], pad_x=12, pad_y=6, expand_fill=True)
        right.columnconfigure(0, weight=1)
        right.rowconfigure(0, weight=0)
        right.rowconfigure(1, weight=1)
        right.rowconfigure(2, weight=0)
        right.rowconfigure(3, weight=0)

        p_head = tk.Frame(right, bg=PAL["surf"])
        p_head.grid(row=0, column=0, sticky="ew", pady=(0, 3))
        p_head.columnconfigure(0, weight=1)

        title_row = tk.Frame(p_head, bg=PAL["surf"])
        title_row.grid(row=0, column=0, sticky="w")
        tk.Label(title_row, text="Pratinjau Surat", font=("Segoe UI", 11, "bold"), bg=PAL["surf"], fg=PAL["ink"]).pack(side=tk.LEFT)
        orn_p = tk.Canvas(title_row, width=44, height=20, bg=PAL["surf"], highlightthickness=0)
        orn_p.pack(side=tk.LEFT, padx=(4, 0))
        self.draw_sparkle(orn_p, 11, 10, 5, PAL["spark"], tag="p_orn")
        self.draw_heart(orn_p, 29, 8, 3.8, PAL["r1"], tag="p_orn")

        chip_cv = tk.Canvas(p_head, width=190, height=26, bg=PAL["surf"], highlightthickness=0)
        chip_cv.grid(row=0, column=1, sticky="e")
        bubble_box(chip_cv, 1, 1, 189, 25, 12, PAL["p2"], PAL["line"], "chip_bbl")
        chip_text = chip_cv.create_text(95, 13, text="", font=("Segoe UI", 8, "bold"), fill=PAL["ink"])
        self._set_chip = lambda txt: (chip_cv.itemconfig(chip_text, text=txt), chip_cv.configure(width=max(110, len(txt) * 7 + 28)), bubble_box(chip_cv, 1, 1, max(110, len(txt) * 7 + 28) - 1, 25, 12, PAL["p2"], PAL["line"], "chip_bbl"), chip_cv.coords(chip_text, max(110, len(txt) * 7 + 28) // 2, 13))

        paper_cv, paper = self.bubble_card(right, r=20, fill=PAL["paper"], outline=PAL["line"], pad_x=12, pad_y=4, expand_fill=True)
        paper_cv.grid(row=1, column=0, sticky="nsew")
        paper.columnconfigure(0, weight=1)
        paper.rowconfigure(0, weight=1)
        self.preview_txt = tk.Text(paper, height=6, wrap=tk.WORD, font=("Times New Roman", 11), bg=PAL["paper"], fg=PAL["ink"], relief=tk.FLAT, padx=8, pady=4, spacing3=4)
        for al in ("justify", "left", "right"):
            self.preview_txt.tag_configure(f"p_{al}", justify=tk.RIGHT if al == "right" else tk.LEFT)
        p_sb = ttk.Scrollbar(paper, orient="vertical", command=self.preview_txt.yview)
        self.preview_txt.configure(yscrollcommand=p_sb.set)
        self.preview_txt.grid(row=0, column=0, sticky="nsew")
        p_sb.grid(row=0, column=1, sticky="ns")

        sig_cv_box, sig_box = self.bubble_card(right, r=15, fill=PAL["sig_bg"], outline=PAL["sig_line"], pad_x=8, pad_y=3)
        sig_cv_box.grid(row=2, column=0, sticky="ew", pady=(3, 0))
        sig_box.columnconfigure(0, weight=1)
        sig_top = tk.Frame(sig_box, bg=PAL["sig_bg"])
        sig_top.grid(row=0, column=0, sticky="ew", pady=(0, 2))
        sig_top.columnconfigure(0, weight=1)

        sig_lbl_wrap = tk.Frame(sig_top, bg=PAL["sig_bg"])
        sig_lbl_wrap.grid(row=0, column=0, sticky="w")
        tk.Label(sig_lbl_wrap, text="Tanda Tangan", font=("Segoe UI", 9, "bold"), bg=PAL["sig_bg"], fg=PAL["ink"]).pack(side=tk.LEFT)
        sig_orn = tk.Canvas(sig_lbl_wrap, width=22, height=15, bg=PAL["sig_bg"], highlightthickness=0)
        sig_orn.pack(side=tk.LEFT, padx=(4, 0))
        self.draw_heart(sig_orn, 10, 8, 4, PAL["r1"], tag="s_orn")

        self.btn(sig_top, "Hapus TTD", PAL["b5"], self.clear_sig, pady=2, px=8, font=("Segoe UI", 8, "bold"), r=10).grid(row=0, column=1, sticky="e")

        self.sig_cv = tk.Canvas(sig_box, height=100, bg=PAL["sig_bg"], highlightthickness=0, cursor="pencil")
        self.sig_cv.grid(row=1, column=0, sticky="ew")
        self.sig_cv.bind("<Configure>", self._paint_sig_pad)
        self.sig_cv.bind("<ButtonPress-1>", lambda e: setattr(self, "last_pos", (e.x, e.y)))
        self.sig_cv.bind("<B1-Motion>", self.on_draw_sig)
        self.sig_cv.bind("<ButtonRelease-1>", lambda _e: setattr(self, "last_pos", None))

        btns = tk.Frame(right, bg=PAL["surf"])
        btns.grid(row=3, column=0, sticky="ew", pady=(4, 2))
        action_btns = [
            ("Save Image PNG", PAL["b1"], self.export_png),
            ("PDF", PAL["b2"], self.export_pdf),
            ("Word", PAL["b3"], self.export_docx),
            ("Refresh", PAL["b4"], self.update_preview),
            ("Reset", PAL["b5"], self.reset_form),
        ]
        for i, (lbl, col, fn) in enumerate(action_btns):
            btns.columnconfigure(i, weight=1)
            self.btn(btns, lbl, col, fn, pady=5, px=6, r=14).grid(
                row=0, column=i, sticky="ew", padx=(0 if i == 0 else 3, 0 if i == len(action_btns) - 1 else 3)
            )

        self.paned.add(right_cv, minsize=360)

    def _paint_sig_pad(self, e):
        bubble_box(self.sig_cv, 1, 1, e.width - 1, e.height - 1, 12, "#FFFFFF", PAL["sig_line"], "sig_pad")
        self.sig_cv.lower("sig_pad")
        self.sig_cv.delete("guide", "sig_orn")
        self.sig_cv.create_line(20, e.height - 14, max(80, e.width - 20), e.height - 14, fill="#F5C9DC", dash=(4, 4), tags="guide")
        self.draw_sparkle(self.sig_cv, e.width - 16, 12, 4, PAL["spark"], tag="sig_orn")
        self.draw_heart(self.sig_cv, 16, 12, 3.2, PAL["r1"], tag="sig_orn")

    def on_draw_sig(self, e):
        if not self.last_pos:
            return
        x1, y1, (x2, y2) = *self.last_pos, (e.x, e.y)
        self.sig_cv.create_line(x1, y1, x2, y2, fill="#4A352F", width=3, capstyle=tk.ROUND, smooth=True, tags="ink")
        if self.sig_draw:
            cw, ch = max(self.sig_cv.winfo_width(), 1), max(self.sig_cv.winfo_height(), 1)
            self.sig_draw.line([(x1 * 360 / cw, y1 * 120 / ch), (x2 * 360 / cw, y2 * 120 / ch)], fill=(74, 53, 47, 255), width=4)
        self.has_sig, self.last_pos = True, (x2, y2)

    def clear_sig(self):
        self.sig_cv.delete("ink")
        self.has_sig = False
        self.clear_sig_img()

    def add_banner(self, row, text, bg, accent):
        cv = tk.Canvas(self.form, height=34, bg=PAL["surf"], highlightthickness=0)
        cv.grid(row=row, column=0, columnspan=2, sticky="ew", pady=(12 if row > 0 else 2, 6))
        lbl = cv.create_text(30, 17, text=text, font=("Segoe UI", 9, "bold"), fill=PAL["ink"], anchor="w")

        def paint_ban(e):
            bubble_box(cv, 1, 1, e.width - 1, e.height - 1, 16, bg, PAL["line"], "ban")
            cv.lower("ban")
            cv.delete("ban_orn")
            cy = e.height // 2
            cv.coords(lbl, 30, cy)
            self.draw_sparkle(cv, 16, cy, 5.5, accent, tag="ban_orn")
            self.draw_heart(cv, e.width - 18, cy - 1, 4, PAL["r1"], tag="ban_orn")

        cv.bind("<Configure>", paint_ban)

    def add_field(self, row, key, label, initial="", multi=False, scv=None):
        tk.Label(self.form, text=label, font=("Segoe UI", 9), bg=PAL["surf"], fg=PAL["ink"], anchor="nw" if multi else "w").grid(
            row=row, column=0, sticky="nw" if multi else "w", pady=5, padx=(0, 10)
        )
        box_h = 68 if multi else 36
        rad = 18 if multi else 17
        cv = tk.Canvas(self.form, height=box_h, bg=PAL["surf"], highlightthickness=0)
        cv.grid(row=row, column=1, sticky="ew", pady=5)
        st = {"fill": PAL["bg"], "outline": PAL["line"]}

        def paint(ev=None):
            w_px = ev.width if ev else cv.winfo_width()
            if w_px > 2:
                bubble_box(cv, 1, 1, w_px - 1, box_h - 1, rad, st["fill"], st["outline"], "rbox")
                cv.lower("rbox")

        w = tk.Text(cv, height=3, wrap=tk.WORD, font=("Segoe UI", 9), bg=PAL["bg"], fg=PAL["ink"], insertbackground=PAL["ink"], relief=tk.FLAT, bd=0) if multi else tk.Entry(
            cv, font=("Segoe UI", 9), bg=PAL["bg"], fg=PAL["ink"], insertbackground=PAL["ink"], relief=tk.FLAT, bd=0
        )
        if initial:
            w.insert("1.0" if multi else 0, initial)
        win_item = cv.create_window(14, 8 if multi else 9, window=w, anchor="nw")
        cv.bind("<Configure>", lambda e: (paint(e), cv.itemconfig(win_item, width=max(10, e.width - 28))))

        def focus_st(active):
            st["fill"], st["outline"] = (PAL["surf"], PAL["foc"]) if active else (PAL["bg"], PAL["line"])
            w.configure(bg=st["fill"])
            paint()

        w.bind("<FocusIn>", lambda _e: focus_st(True))
        w.bind("<FocusOut>", lambda _e: focus_st(False))
        w.bind("<KeyRelease>", lambda _e: self.update_preview())
        if scv and not multi:
            self.bind_wheel(w, scv)
        self.fields[key] = w

    def populate_form(self, scv):
        self.add_banner(0, "Jenis Surat", PAL["p2"], PAL["r2"])
        tk.Label(self.form, text="Pilih Jenis", font=("Segoe UI", 9), bg=PAL["surf"], fg=PAL["ink"]).grid(row=1, column=0, sticky="w", pady=5, padx=(0, 10))
        self.combo = ttk.Combobox(self.form, values=list(LETTER_SPECS.keys()), state="readonly", style="Smooth.TCombobox", font=("Segoe UI", 9))
        self.combo.current(0)
        self.combo.grid(row=1, column=1, sticky="ew", pady=5)
        self.combo.bind("<<ComboboxSelected>>", lambda _e: self.update_preview())

        tk.Label(self.form, text="Logo Surat", font=("Segoe UI", 9), bg=PAL["surf"], fg=PAL["ink"]).grid(row=2, column=0, sticky="w", pady=5, padx=(0, 10))
        lr = tk.Frame(self.form, bg=PAL["surf"])
        lr.grid(row=2, column=1, sticky="ew", pady=5)
        self.btn(lr, "Pilih Logo", PAL["b4"], self.choose_logo, pady=5, px=10, font=("Segoe UI", 8, "bold"), r=14, width=82).pack(side=tk.LEFT)
        self.btn(lr, "Hapus Logo", PAL["b5"], self.clear_logo, pady=5, px=10, font=("Segoe UI", 8, "bold"), r=14, width=88).pack(side=tk.LEFT, padx=(6, 8))
        self.logo_label = tk.Label(lr, text="Belum dipilih", font=("Segoe UI", 8), bg=PAL["surf"], fg=PAL["soft"], anchor="w")
        self.logo_label.pack(side=tk.LEFT, fill=tk.X, expand=True)

        self.add_banner(3, "Data Diri", PAL["p3"], PAL["mint"])
        for r, (k, l, init) in enumerate([
            ("nama", "Nama Lengkap", ""), ("nim_id", "NIM / No. ID", ""), ("instansi", "Prodi / Divisi", ""),
            ("kontak", "Kontak", ""), ("kota", "Kota", ""), ("tanggal", "Tanggal", self.today_str),
        ], 4):
            self.add_field(r, k, l, initial=init, scv=scv)

        self.add_banner(10, "Tujuan, Waktu & Alasan", PAL["p1"], PAL["spark"])
        for r, (k, l, m) in enumerate([
            ("tujuan", "Kepada Yth.", False), ("detail_waktu", "Waktu / Jadwal", False),
            ("detail_lokasi", "Ruang / Matkul", False), ("alasan", "Alasan", True), ("catatan", "Catatan", False),
        ], 11):
            self.add_field(r, k, l, multi=m, scv=scv)

    def collect_data(self):
        return {"jenis_surat": self.combo.get()} | {
            k: (w.get("1.0", tk.END) if isinstance(w, tk.Text) else w.get()).strip()
            for k, w in self.fields.items()
        }

    def update_preview(self):
        self._set_chip(self.combo.get())
        self.paragraphs = build_paragraphs(self.collect_data())
        self.preview_txt.delete("1.0", tk.END)
        if self.logo_img and HAS_PIL:
            thumb = self.logo_img.copy()
            thumb.thumbnail((72, 72))
            self.logo_tk = ImageTk.PhotoImage(thumb)
            self.preview_txt.image_create(tk.END, image=self.logo_tk)
            self.preview_txt.insert(tk.END, "\n\n", "p_left")
        for i, (al, txt) in enumerate(self.paragraphs):
            self.preview_txt.insert(tk.END, txt + ("\n\n" if i < len(self.paragraphs) - 1 else ""), f"p_{al}")

    def reset_form(self):
        for k, w in self.fields.items():
            w.delete("1.0" if isinstance(w, tk.Text) else 0, tk.END)
            if k == "tanggal":
                w.insert(0, self.today_str)
        self.clear_sig()
        self.clear_logo()
        self.update_preview()

    def ask_path(self, ext):
        name = self.combo.get().lower().replace(" ", "_").replace("/", "_") + f".{ext}"
        return filedialog.asksaveasfilename(defaultextension=f".{ext}", initialfile=name, filetypes=[(ext.upper(), f"*.{ext}")])

    def _draw_justified(self, line, x0, y, mw, measure, draw_word):
        ws = line.split()
        gap = (mw - sum(measure(w) for w in ws)) / (len(ws) - 1)
        cx = float(x0)
        for w in ws:
            draw_word(w, cx, y)
            cx += measure(w) + gap

    def export_pdf(self):
        if not HAS_PDF:
            return messagebox.showerror("Pustaka Belum Ada", "Jalankan: pip install reportlab pillow")
        path = self.ask_path("pdf")
        if not path:
            return
        c = canvas.Canvas(path, pagesize=A4)
        w, h = A4
        mx, fs = 64, 12.0
        mw, step, y = w - 2 * mx, fs * 1.15, h - 68
        c.setFont("Times-Roman", fs)
        meas = lambda s: stringWidth(s, "Times-Roman", fs)

        def chk(cy):
            if cy < 68:
                c.showPage()
                c.setFont("Times-Roman", fs)
                return h - 68
            return cy

        lb = img_to_buf(self.logo_img)
        if lb:
            y = chk(y - 54)
            c.drawImage(ImageReader(lb), mx, y, width=54, height=54, mask="auto")
            y -= step * 0.6

        for al, para in self.paragraphs:
            lines = wrap_lines(para, meas, mw)
            for li, ln in enumerate(lines):
                y = chk(y)
                if al == "right":
                    c.drawRightString(w - mx, y, ln)
                elif al == "justify" and li < len(lines) - 1 and len(ln.split()) > 1:
                    self._draw_justified(ln, mx, y, mw, meas, lambda word, cx, cy: c.drawString(cx, cy, word))
                else:
                    c.drawString(mx, y, ln)
                y -= step
            y -= step * 0.45

        sb = img_to_buf(self.sig_img) if self.has_sig else None
        if sb:
            y = chk(y - 10)
            c.drawString(mx, y, "Tanda Tangan:")
            y = chk(y - 68)
            c.drawImage(ImageReader(sb), mx, y, width=165, height=55, mask="auto")
        c.save()
        messagebox.showinfo("Berhasil", f"Surat berhasil disimpan sebagai PDF:\n{path}")

    def export_docx(self):
        if not HAS_DOCX:
            return messagebox.showerror("Pustaka Belum Ada", "Jalankan: pip install python-docx pillow")
        path = self.ask_path("docx")
        if not path:
            return
        doc = Document()
        ns = doc.styles["Normal"]
        ns.font.name, ns.font.size = "Times New Roman", Pt(12)
        ns.paragraph_format.line_spacing, ns.paragraph_format.space_after = 1.0, Pt(4)
        lb = img_to_buf(self.logo_img)
        if lb:
            doc.add_picture(lb, width=Inches(0.75))
        amap = {"justify": WD_ALIGN_PARAGRAPH.JUSTIFY, "right": WD_ALIGN_PARAGRAPH.RIGHT, "left": WD_ALIGN_PARAGRAPH.LEFT}
        for al, para in self.paragraphs:
            p = doc.add_paragraph(para)
            p.alignment, p.paragraph_format.line_spacing = amap[al], 1.0
        sb = img_to_buf(self.sig_img) if self.has_sig else None
        if sb:
            pt = doc.add_paragraph("Tanda Tangan:")
            pt.paragraph_format.line_spacing = 1.0
            doc.add_picture(sb, width=Inches(2.2))
        doc.save(path)
        messagebox.showinfo("Berhasil", f"Surat berhasil disimpan sebagai Word:\n{path}")

    def export_png(self):
        if not HAS_PIL:
            return messagebox.showerror("Pustaka Belum Ada", "Jalankan: pip install pillow")
        path = self.ask_path("png")
        if not path:
            return

        w, h = 1240, 1754
        mx, my = 110, 110
        mw = w - 2 * mx
        fs = 24
        step = int(fs * 1.35)
        font = load_font(fs)

        img = Image.new("RGB", (w, h), (255, 255, 255))
        draw = ImageDraw.Draw(img)

        def meas(s):
            bbox = draw.textbbox((0, 0), s, font=font)
            return bbox[2] - bbox[0]

        y = my

        if self.logo_img:
            logo = self.logo_img.copy()
            logo.thumbnail((110, 110))
            img.paste(logo, (mx, y), logo if logo.mode == "RGBA" else None)
            y += logo.height + 24

        for al, para in self.paragraphs:
            lines = wrap_lines(para, meas, mw)
            for li, ln in enumerate(lines):
                if y + step > h - my:
                    break
                if al == "right":
                    x = w - mx - meas(ln)
                    draw.text((x, y), ln, font=font, fill=(74, 53, 47))
                elif al == "justify" and li < len(lines) - 1 and len(ln.split()) > 1:
                    self._draw_justified(
                        ln,
                        mx,
                        y,
                        mw,
                        meas,
                        lambda word, cx, cy: draw.text((cx, cy), word, font=font, fill=(74, 53, 47)),
                    )
                else:
                    draw.text((mx, y), ln, font=font, fill=(74, 53, 47))
                y += step
            y += int(step * 0.45)

        if self.has_sig and self.sig_img and y + 140 < h - my:
            y += 12
            draw.text((mx, y), "Tanda Tangan:", font=font, fill=(74, 53, 47))
            y += step
            sig = self.sig_img.copy().resize((330, 110), Image.Resampling.LANCZOS)
            img.paste(sig, (mx, y), sig)

        img.save(path, format="PNG")
        messagebox.showinfo("Berhasil", f"Surat berhasil disimpan sebagai PNG:\n{path}")


if __name__ == "__main__":
    root = tk.Tk()
    app = AutoLetterApp(root)
    root.mainloop()