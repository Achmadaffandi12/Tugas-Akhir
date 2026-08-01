import copy
import math
import random
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from openpyxl import load_workbook, Workbook
import matplotlib.pyplot as plt

hasil_olah = []
hasil_cluster = []          # dipakai saat mode "tanpa" / "normalisasi" saja
hasil_cluster_tanpa = []    # dipakai saat mode "bandingkan"
hasil_cluster_norm = []     # dipakai saat mode "bandingkan"
mode_terakhir = "tanpa"     # menyimpan metode yang terakhir dijalankan

centroid_single = (None, None)   # (c1_orig, c2_orig) untuk mode tunggal
centroid_tanpa = (None, None)    # (c1_orig, c2_orig) untuk mode bandingkan
centroid_norm = (None, None)     # (c1_orig, c2_orig) untuk mode bandingkan

# ---------------------------------------------------------------------------
# DETEKSI KOLOM OTOMATIS BERDASARKAN NAMA HEADER
# ---------------------------------------------------------------------------
# Setiap field target punya daftar kata kunci (dari yang paling spesifik ke
# paling umum). Pencarian dilakukan case-insensitive dan berbasis "substring",
# jadi header seperti "Nomor Part (SAP)" tetap terdeteksi sebagai kolom part,
# dan urutan/kolom tambahan pada file Excel tidak akan mengganggu.
KEYWORDS_TANGGAL = ["tanggal transaksi", "tanggal", "tgl", "date"]
KEYWORDS_PART = [
    "number part", "part number", "no. part", "no part", "kode part",
    "nama part", "spare part", "sparepart", "part"
]
KEYWORDS_JUMLAH_KELUAR = [
    "jumlah keluar", "qty keluar", "total keluar", "jumlah pemakaian",
    "jumlah", "qty", "quantity"
]
KEYWORDS_FREKUENSI = ["frekuensi", "frequency", "freq"]
KEYWORDS_TOTAL_KELUAR = [
    "total keluar", "total pemakaian", "total qty", "total", "jumlah keluar", "jumlah"
]


def _ke_angka(nilai):
    """
    Mengonversi nilai sel Excel menjadi angka (int/float) dengan aman.
    Menangani kasus umum: angka yang tersimpan sebagai teks (mis. "10"),
    ada spasi di pinggir (" 17 "), atau memakai koma sebagai pemisah desimal
    (mis. "1,5"). Mengembalikan None jika nilai memang bukan angka.
    """
    if isinstance(nilai, (int, float)):
        return nilai
    if isinstance(nilai, str):
        teks = nilai.strip().replace(",", ".")
        if teks == "":
            return None
        try:
            angka = float(teks)
            return int(angka) if angka.is_integer() else angka
        except ValueError:
            return None
    return None


def cari_kolom(header_row, daftar_kandidat_keywords):
    header_lower = [str(h).strip().lower() if h is not None else "" for h in header_row]

    hasil = []
    idx_terpakai = set()

    for kandidat in daftar_kandidat_keywords:
        idx_found = None
        for kw in kandidat:
            for i, h in enumerate(header_lower):
                if i in idx_terpakai:
                    continue
                if kw in h:
                    idx_found = i
                    break
            if idx_found is not None:
                break
        if idx_found is not None:
            idx_terpakai.add(idx_found)
        hasil.append(idx_found)

    return hasil


def baca_header(ws):
    for row in ws.iter_rows(min_row=1, max_row=1, values_only=True):
        return list(row)
    return []


def tampilkan_error_kolom(nama_field_gagal):
    messagebox.showerror(
        "Kolom Tidak Ditemukan",
        "Sistem tidak dapat mendeteksi kolom berikut secara otomatis dari header "
        "(baris pertama) file Excel:\n\n- " + "\n- ".join(nama_field_gagal) +
        "\n\nPastikan file memiliki baris header pada baris pertama dan nama "
        "kolom mengandung kata kunci yang sesuai (mis. 'Sparepart', "
        "'Jumlah'/'Qty', 'Frekuensi', 'Total Keluar')."
    )


BG = "#14141f"
CARD = "#1f2030"
CARD_ALT = "#252638"
ACCENT = "#6c5ce7"
ACCENT_HOVER = "#5849c4"
ACCENT_GREEN = "#00d68f"
ACCENT_RED = "#ff6b81"
TEXT_PRIMARY = "#f1f1f6"
TEXT_SECONDARY = "#9a9ab0"
BORDER = "#33344a"

FONT_TITLE = ("Segoe UI", 18, "bold")
FONT_SUB = ("Segoe UI", 10)
FONT_BODY = ("Segoe UI", 10)
FONT_BODY_BOLD = ("Segoe UI", 10, "bold")
FONT_STAT_NUM = ("Segoe UI", 20, "bold")
FONT_STAT_LABEL = ("Segoe UI", 9)

root = tk.Tk()
root.title("Analisis Sparepart Fast / Slow Moving — K-Means")
root.geometry("1080x740")
root.configure(bg=BG)
root.minsize(880, 620)

style = ttk.Style()
style.theme_use("clam")

style.configure(
    "TNotebook",
    background=BG,
    borderwidth=0,
    tabmargins=(12, 8, 12, 0)
)
style.configure(
    "TNotebook.Tab",
    background=CARD,
    foreground=TEXT_SECONDARY,
    font=("Segoe UI", 10, "bold"),
    padding=(18, 10),
    borderwidth=0
)
style.map(
    "TNotebook.Tab",
    background=[("selected", ACCENT)],
    foreground=[("selected", "#ffffff")],
    expand=[("selected", (0, 0, 0, 0))]
)

style.configure("Tab.TFrame", background=BG)
style.configure("Card.TFrame", background=CARD)

style.configure(
    "Accent.TButton",
    background=ACCENT,
    foreground="#ffffff",
    font=FONT_BODY_BOLD,
    padding=(14, 9),
    borderwidth=0,
    focusthickness=0,
    relief="flat"
)
style.map(
    "Accent.TButton",
    background=[("active", ACCENT_HOVER), ("pressed", ACCENT_HOVER)]
)

style.configure(
    "Secondary.TButton",
    background=CARD_ALT,
    foreground=TEXT_PRIMARY,
    font=FONT_BODY_BOLD,
    padding=(14, 9),
    borderwidth=1,
    relief="flat"
)
style.map(
    "Secondary.TButton",
    background=[("active", BORDER)]
)

style.configure(
    "Treeview",
    background=CARD,
    fieldbackground=CARD,
    foreground=TEXT_PRIMARY,
    rowheight=30,
    borderwidth=0,
    font=FONT_BODY
)
style.configure(
    "Treeview.Heading",
    background=CARD_ALT,
    foreground=TEXT_SECONDARY,
    font=("Segoe UI", 10, "bold"),
    borderwidth=0,
    relief="flat",
    padding=(8, 8)
)
style.map(
    "Treeview",
    background=[("selected", ACCENT)],
    foreground=[("selected", "#ffffff")]
)
style.layout("Treeview", [("Treeview.treearea", {"sticky": "nswe"})])

style.configure(
    "Vertical.TScrollbar",
    background=CARD_ALT,
    troughcolor=BG,
    borderwidth=0,
    arrowsize=12
)

style.configure(
    "TRadiobutton",
    background=BG,
    foreground=TEXT_PRIMARY,
    font=FONT_BODY,
    focuscolor=BG
)
style.map(
    "TRadiobutton",
    background=[("active", BG)],
    foreground=[("selected", ACCENT)]
)

style.configure(
    "TCombobox",
    fieldbackground=CARD_ALT,
    background=CARD_ALT,
    foreground=TEXT_PRIMARY,
    arrowcolor=TEXT_PRIMARY,
    bordercolor=BORDER,
    lightcolor=CARD_ALT,
    darkcolor=CARD_ALT,
    selectbackground=CARD_ALT,
    selectforeground=TEXT_PRIMARY,
    padding=(8, 6)
)
style.map(
    "TCombobox",
    fieldbackground=[("readonly", CARD_ALT)],
    foreground=[("readonly", TEXT_PRIMARY)],
    background=[("readonly", CARD_ALT)]
)
root.option_add("*TCombobox*Listbox.background", CARD_ALT)
root.option_add("*TCombobox*Listbox.foreground", TEXT_PRIMARY)
root.option_add("*TCombobox*Listbox.selectBackground", ACCENT)
root.option_add("*TCombobox*Listbox.selectForeground", "#ffffff")


def styled_tree(parent, columns_def):
    container = tk.Frame(parent, bg=CARD)

    tree = ttk.Treeview(
        container,
        columns=[c for c, _, _ in columns_def],
        show="headings"
    )
    for col, label, width in columns_def:
        tree.heading(col, text=label, anchor="w")
        tree.column(col, width=width, anchor="w")

    tree.tag_configure("odd", background=CARD)
    tree.tag_configure("even", background=CARD_ALT)

    vsb = ttk.Scrollbar(container, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=vsb.set)

    tree.grid(row=0, column=0, sticky="nsew")
    vsb.grid(row=0, column=1, sticky="ns")
    container.grid_rowconfigure(0, weight=1)
    container.grid_columnconfigure(0, weight=1)

    return container, tree


def insert_row(tree, values):
    idx = len(tree.get_children())
    tag = "even" if idx % 2 == 0 else "odd"
    tree.insert("", "end", values=values, tags=(tag,))


def card(parent, **pack_kwargs):
    outer = tk.Frame(parent, bg=BORDER)
    outer.pack(**pack_kwargs)
    inner = tk.Frame(outer, bg=CARD)
    inner.pack(fill="both", expand=True, padx=1, pady=1)
    return inner


def olah_data():
    global hasil_olah

    file_path = filedialog.askopenfilename(
        filetypes=[("Excel Files", "*.xlsx")]
    )

    if not file_path:
        return

    wb = load_workbook(file_path)
    ws = wb.active

    header_row = baca_header(ws)
    if not header_row:
        messagebox.showerror("Error", "File Excel kosong atau tidak memiliki baris header.")
        return

    idx_part, idx_jumlah = cari_kolom(header_row, [KEYWORDS_PART, KEYWORDS_JUMLAH_KELUAR])

    gagal = []
    if idx_part is None:
        gagal.append("Sparepart")
    if idx_jumlah is None:
        gagal.append("Jumlah/Qty Keluar")
    if gagal:
        tampilkan_error_kolom(gagal)
        return

    data_olah = {}
    baris_dilewati = 0

    for row in ws.iter_rows(min_row=2, values_only=True):
        if idx_part >= len(row) or idx_jumlah >= len(row):
            continue

        number_part = row[idx_part]
        jumlah = _ke_angka(row[idx_jumlah])

        if number_part is None or jumlah is None:
            if number_part is not None and row[idx_jumlah] is not None:
                baris_dilewati += 1
            continue

        if number_part not in data_olah:
            data_olah[number_part] = {
                "frekuensi": 1,
                "total": jumlah
            }
        else:
            data_olah[number_part]["frekuensi"] += 1
            data_olah[number_part]["total"] += jumlah

    for item in tabel_olah.get_children():
        tabel_olah.delete(item)

    hasil_olah = []

    for part, nilai in data_olah.items():
        insert_row(tabel_olah, (part, nilai["frekuensi"], nilai["total"]))
        hasil_olah.append([part, nilai["frekuensi"], nilai["total"]])

    status_olah.config(text=f"{len(hasil_olah)} number part ditemukan", fg=ACCENT_GREEN)
    if baris_dilewati:
        messagebox.showwarning(
            "Peringatan",
            f"{baris_dilewati} baris dilewati karena nilai Jumlah/Qty tidak dapat dibaca "
            "sebagai angka. Data lainnya tetap berhasil diolah."
        )
    messagebox.showinfo("Informasi", "Data berhasil diolah")


def simpan_olah():
    if not hasil_olah:
        messagebox.showerror("Error", "Belum ada data")
        return

    wb = Workbook()
    ws = wb.active

    ws.append(["Sparepart", "Frekuensi", "Total Keluar"])

    for row in hasil_olah:
        ws.append(row)

    save_path = filedialog.asksaveasfilename(
        defaultextension=".xlsx",
        filetypes=[("Excel Files", "*.xlsx")]
    )
    if not save_path:
        return

    try:
        wb.save(save_path)
        messagebox.showinfo("Informasi", "Data berhasil disimpan")
    except PermissionError:
        messagebox.showerror(
            "Gagal Menyimpan",
            "File tidak bisa disimpan karena sedang terbuka di Excel/aplikasi lain, "
            "atau lokasinya terkunci (mis. sedang disinkronkan OneDrive).\n\n"
            "Silakan tutup dulu file tersebut jika sedang terbuka, lalu coba simpan lagi "
            "(atau simpan dengan nama file yang berbeda)."
        )
    except Exception as e:
        messagebox.showerror("Gagal Menyimpan", f"Terjadi kesalahan saat menyimpan file:\n{e}")


def normalisasi_minmax(data):
    frek_vals = [d["frek"] for d in data]
    total_vals = [d["total"] for d in data]

    f_min, f_max = min(frek_vals), max(frek_vals)
    t_min, t_max = min(total_vals), max(total_vals)

    f_range = (f_max - f_min) or 1
    t_range = (t_max - t_min) or 1

    for d in data:
        d["x"] = (d["frek"] - f_min) / f_range
        d["y"] = (d["total"] - t_min) / t_range

    skala = (f_min, f_range, t_min, t_range)
    return data, skala


data_terakhir = []
elbow_data = {"ks": [], "sse": [], "silhouette": [], "k_opt": None, "jelas": None}
scenario_results = []
scenarios_all_k = []  # skenario K-Means untuk setiap k (dipakai grafik sebaran semua k)
final_result = None
centroid_single = []
hasil_cluster = []
mode_terakhir = "flowchart"

AMBANG_SIGNIFIKAN = 0.05
AMBANG_RASIO_ELBOW = 0.75
RANDOM_SEED_CENTROID = 42

CENTROID_METHOD_LABELS = {
    "acak_konsisten": "Acak - Konsisten (Direkomendasikan)",
    "acak_setiap_run": "Acak - Berbeda Tiap Run",
    "sebar_merata": "Sebar Merata (Linear Min-Max)",
}


REKOMENDASI_KATEGORI = {
    "Fast-Moving": (
        "Permintaan tinggi. Jaga stok pengaman (safety stock) yang cukup, naikkan reorder "
        "point, dan prioritaskan sparepart ini dalam perencanaan pembelian agar tidak terjadi "
        "stockout yang mengganggu operasional."
    ),
    "Medium-Moving": (
        "Permintaan sedang. Pantau tren pemakaian secara berkala dan sesuaikan jumlah stok "
        "mengikuti pola musiman atau proyek yang sedang berjalan."
    ),
    "Slow-Moving": (
        "Permintaan rendah. Kurangi jumlah stok, lakukan pemesanan berdasarkan kebutuhan "
        "(just-in-time), dan evaluasi apakah sparepart ini masih perlu disimpan atau dapat "
        "dipertimbangkan untuk dihentikan (discontinue) jika tidak terpakai dalam jangka "
        "waktu lama."
    ),
}


def rekomendasi_item(kategori):
    return REKOMENDASI_KATEGORI.get(kategori, "-")


def buat_ringkasan_rekomendasi(s):
    total = s["fast"] + s["medium"] + s["slow"]
    if total == 0:
        return "Tidak ada data yang dapat dianalisis untuk memberikan rekomendasi."

    pct_fast = s["fast"] / total * 100
    pct_medium = (s["medium"] / total * 100) if s["medium"] else 0
    pct_slow = s["slow"] / total * 100

    ringkasan = (
        f"Dari {total} sparepart, {s['fast']} ({pct_fast:.1f}%) Fast-Moving, "
        + (f"{s['medium']} ({pct_medium:.1f}%) Medium-Moving, " if s["medium"] else "")
        + f"dan {s['slow']} ({pct_slow:.1f}%) Slow-Moving."
    )

    if pct_slow >= 50:
        saran = (
            "Proporsi Slow-Moving cukup besar → disarankan melakukan audit stok menyeluruh "
            "untuk mengidentifikasi sparepart berisiko menjadi dead stock, serta meninjau "
            "kembali kebijakan pembelian agar modal kerja tidak tertahan pada sparepart yang "
            "jarang terpakai."
        )
    elif pct_fast >= 50:
        saran = (
            "Proporsi Fast-Moving cukup besar → disarankan memperkuat kerja sama dengan "
            "pemasok untuk sparepart kategori ini guna menjaga lead time pengadaan tetap "
            "singkat dan menghindari risiko kehabisan stok."
        )
    else:
        saran = (
            "Distribusi kategori cukup merata → disarankan menerapkan kebijakan stok berbeda "
            "untuk tiap kategori (differentiated inventory policy) alih-alih kebijakan stok "
            "yang seragam untuk semua sparepart."
        )

    catatan_kualitas = ""
    if s["silhouette"] < 0.25:
        catatan_kualitas = (
            " Catatan: Silhouette Score tergolong rendah, artinya batas antar cluster kurang "
            "tegas — hasil kategori sebaiknya dikombinasikan dengan pertimbangan bisnis lain "
            "(mis. kekritisan sparepart terhadap operasional) sebelum dijadikan keputusan akhir."
        )

    return f"{ringkasan} {saran}{catatan_kualitas}"


def buat_ringkasan_cluster(s):
    """
    Membuat ringkasan per-cluster (bukan per kategori) yang berisi: jumlah
    sparepart anggota, rata-rata frekuensi, rata-rata total keluar, dan
    karakteristik singkat (intensitas pemakaian). Digunakan untuk tabel
    ringkasan cluster di UI dan Excel.
    Return: list of dict dengan key cluster, jumlah, rata_frek, rata_total, karakteristik, kategori
    """
    k = s["k"]
    ringkasan = []

    # urutkan cluster berdasarkan rata-rata (frek+total)/2 menurun agar
    # karakteristik "tinggi -> rendah" konsisten dengan urutan kategori
    sementara = []
    for i in range(1, k + 1):
        anggota = [r for r in s["hasil"] if r[4] == i]
        if not anggota:
            continue
        n_anggota = len(anggota)
        rata_frek = sum(r[2] for r in anggota) / n_anggota
        rata_total = sum(r[3] for r in anggota) / n_anggota
        kategori = anggota[0][5]
        sementara.append({
            "cluster": i,
            "jumlah": n_anggota,
            "rata_frek": rata_frek,
            "rata_total": rata_total,
            "kategori": kategori,
        })

    if not sementara:
        return ringkasan

    skor = [(item["rata_frek"] + item["rata_total"]) for item in sementara]
    skor_max = max(skor) or 1
    skor_min = min(skor)

    for item, sk in zip(sementara, skor):
        if len(sementara) == 1:
            karakteristik = "Intensitas pemakaian tunggal"
        elif sk == skor_max:
            karakteristik = "Intensitas pemakaian tinggi"
        elif sk == skor_min:
            karakteristik = "Intensitas pemakaian rendah"
        else:
            karakteristik = "Intensitas pemakaian sedang"

        item["karakteristik"] = karakteristik
        ringkasan.append(item)

    return ringkasan


def buat_interpretasi_cluster(s):
    k = s["k"]
    baris = []

    total_data = len(s["hasil"])
    baris.append(
        f"Analisis dilakukan pada {total_data} sparepart dan menghasilkan {k} cluster "
        f"menggunakan metode K-Means, dengan Silhouette Score sebesar {s['silhouette']:.3f} "
        f"({'kualitas pemisahan cluster cukup baik' if s['silhouette'] >= 0.5 else 'kualitas pemisahan cluster sedang' if s['silhouette'] >= 0.25 else 'kualitas pemisahan cluster tergolong lemah'})."
    )

    for i in range(1, k + 1):
        anggota = [r for r in s["hasil"] if r[4] == i]
        if not anggota:
            continue
        n_anggota = len(anggota)
        rata_frek = sum(r[2] for r in anggota) / n_anggota
        rata_total = sum(r[3] for r in anggota) / n_anggota
        kategori = anggota[0][5]
        contoh = ", ".join(str(r[1]) for r in anggota[:3])
        sisa = n_anggota - 3

        baris.append(
            f"Cluster {i} ({kategori}) beranggotakan {n_anggota} sparepart dengan rata-rata "
            f"frekuensi transaksi {rata_frek:.1f} kali dan rata-rata total keluar {rata_total:.1f} unit. "
            f"Contoh sparepart pada cluster ini: {contoh}"
            + (f", dan {sisa} sparepart lainnya." if sisa > 0 else ".")
            + f" {rekomendasi_item(kategori)}"
        )

    baris.append(buat_ringkasan_rekomendasi(s))
    return baris


def _jarak(a, b):
    return math.sqrt((a[0] - b[0]) ** 2 + (a[1] - b[1]) ** 2)


def silhouette_score_manual(points, labels):
    n = len(points)
    unique_labels = set(labels)
    if n < 2 or len(unique_labels) < 2:
        return 0.0, [0.0] * n

    s_vals = []
    for i in range(n):
        same = [points[j] for j in range(n) if labels[j] == labels[i] and j != i]
        a_i = sum(_jarak(points[i], p) for p in same) / len(same) if same else 0.0

        b_i = None
        for lbl in unique_labels:
            if lbl == labels[i]:
                continue
            other = [points[j] for j in range(n) if labels[j] == lbl]
            if not other:
                continue
            d_other = sum(_jarak(points[i], p) for p in other) / len(other)
            if b_i is None or d_other < b_i:
                b_i = d_other

        if b_i is None:
            s_vals.append(0.0)
        else:
            denom = max(a_i, b_i)
            s_vals.append((b_i - a_i) / denom if denom > 0 else 0.0)

    return sum(s_vals) / len(s_vals), s_vals


def buat_skema_label(k):
    if k <= 1:
        return {0: "Fast-Moving"}
    if k == 2:
        return {0: "Fast-Moving", 1: "Slow-Moving"}
    if k == 3:
        return {0: "Fast-Moving", 1: "Medium-Moving", 2: "Slow-Moving"}

    skema = {}
    for i in range(k):
        frac = i / (k - 1)
        if frac < 1 / 3:
            skema[i] = "Fast-Moving"
        elif frac < 2 / 3:
            skema[i] = "Medium-Moving"
        else:
            skema[i] = "Slow-Moving"
    return skema


def format_centroid_text(s):
    if s["use_norm"]:
        return "  |  ".join(
            f"C{i+1}=({c[0]:.6f}, {c[1]:.6f})" for i, c in enumerate(s["centroids"])
        )
    return "  |  ".join(
        f"C{i+1}=({c[0]:.4f}, {c[1]:.4f})" for i, c in enumerate(s["centroids_orig"])
    )


def format_centroid_awal_text(s):
    parts = s.get("centroids_awal_part")
    if parts:
        return "  |  ".join(
            f"C{i+1}=({c[0]:.6f}, {c[1]:.6f}) [{parts[i]}]"
            for i, c in enumerate(s["centroids_awal"])
        )
    return "  |  ".join(
        f"C{i+1}=({c[0]:.6f}, {c[1]:.6f})" for i, c in enumerate(s["centroids_awal"])
    )


def kmeans_generic(data_raw, k, use_norm, metode_centroid="acak_konsisten", max_iter=100):
    data = copy.deepcopy(data_raw)
    skala = None

    if use_norm:
        data, skala = normalisasi_minmax(data)
    else:
        for d in data:
            d["x"] = d["frek"]
            d["y"] = d["total"]

    n = len(data)
    k = max(1, min(k, n))

    centroid_awal_part = None  # nama sparepart yang dipakai sbg centroid awal (jika metode berbasis titik data)

    if metode_centroid == "sebar_merata":
        x_min = min(d["x"] for d in data)
        x_max = max(d["x"] for d in data)
        y_min = min(d["y"] for d in data)
        y_max = max(d["y"] for d in data)
        if k == 1:
            centroids = [[
                sum(d["x"] for d in data) / n,
                sum(d["y"] for d in data) / n,
            ]]
        else:
            centroids = []
            for i in range(k):
                t = i / (k - 1)
                centroids.append([
                    x_min + t * (x_max - x_min),
                    y_min + t * (y_max - y_min),
                ])
    elif metode_centroid == "acak_setiap_run":
        rng = random.Random()
        titik_terpilih = rng.sample(range(n), k)
        centroids = [[data[i]["x"], data[i]["y"]] for i in titik_terpilih]
        centroid_awal_part = [data[i]["part"] for i in titik_terpilih]
    else:
        rng = random.Random(RANDOM_SEED_CENTROID)
        titik_terpilih = rng.sample(range(n), k)
        centroids = [[data[i]["x"], data[i]["y"]] for i in titik_terpilih]
        centroid_awal_part = [data[i]["part"] for i in titik_terpilih]

    print(f"Centroid awal ({metode_centroid}): {centroids}")
    centroids_awal = copy.deepcopy(centroids)
    labels_lama = None
    iterasi = 0
    clusters = [[] for _ in range(k)]

    for _ in range(max_iter):
        iterasi += 1
        clusters = [[] for _ in range(k)]
        labels_baru = []

        for d in data:
            jaraks = [_jarak([d["x"], d["y"]], c) for c in centroids]
            lbl = jaraks.index(min(jaraks))
            d["cluster"] = lbl
            clusters[lbl].append(d)
            labels_baru.append(lbl)

        if labels_baru == labels_lama:
            iterasi -= 1
            break
        labels_lama = labels_baru

        centroids = [
            [sum(d["x"] for d in c) / len(c), sum(d["y"] for d in c) / len(c)]
            if c else centroids[i]
            for i, c in enumerate(clusters)
        ]

    sse = sum(
        min(_jarak([d["x"], d["y"]], c) ** 2 for c in centroids) for d in data
    )

    points = [(d["x"], d["y"]) for d in data]
    labels = [d["cluster"] for d in data]
    silhouette, s_vals = silhouette_score_manual(points, labels)

    cluster_avg = []
    for i in range(k):
        anggota = [d for d in data if d["cluster"] == i]
        if anggota:
            avg = (
                sum(d["frek"] for d in anggota) / len(anggota) +
                sum(d["total"] for d in anggota) / len(anggota)
            ) / 2
        else:
            avg = 0
        cluster_avg.append((i, avg))

    ranked = sorted(cluster_avg, key=lambda t: -t[1])
    skema_label = buat_skema_label(k)
    label_map = {}
    for rank_pos, (cluster_idx, _avg) in enumerate(ranked):
        label_map[cluster_idx] = skema_label[rank_pos]

    hasil = []
    hasil_tampil = []
    for no, d in enumerate(data, start=1):
        kategori = label_map[d["cluster"]]
        rekom = rekomendasi_item(kategori)
        hasil.append([no, d["part"], d["frek"], d["total"], d["cluster"] + 1, kategori, rekom])
        hasil_tampil.append([no, d["part"], d["frek"], d["total"], d["cluster"] + 1, kategori, rekom])

    kategori_counts = {}
    for r in hasil:
        kategori_counts[r[5]] = kategori_counts.get(r[5], 0) + 1

    fast = kategori_counts.get("Fast-Moving", 0)
    medium = kategori_counts.get("Medium-Moving", 0)
    slow = kategori_counts.get("Slow-Moving", 0)

    if use_norm:
        f_min, f_range, t_min, t_range = skala
        centroids_orig = [[c[0] * f_range + f_min, c[1] * t_range + t_min] for c in centroids]
    else:
        centroids_orig = [list(c) for c in centroids]

    hasil_dict = {
        "k": k,
        "use_norm": use_norm,
        "hasil": hasil,
        "hasil_tampil": hasil_tampil,
        "iterasi": iterasi,
        "centroids_awal": centroids_awal,
        "centroids_awal_part": centroid_awal_part,
        "centroids": centroids,
        "centroids_orig": centroids_orig,
        "sse": sse,
        "silhouette": silhouette,
        "silhouette_vals": s_vals,
        "fast": fast,
        "medium": medium,
        "slow": slow,
        "kategori_counts": kategori_counts,
    }
    hasil_dict["ringkasan_rekomendasi"] = buat_ringkasan_rekomendasi(hasil_dict)
    return hasil_dict


def deteksi_k_optimal(sse_list):
    ks = list(range(1, len(sse_list) + 1))
    if len(sse_list) < 3:
        return ks[-1], False, []

    x1, y1 = ks[0], sse_list[0]
    x2, y2 = ks[-1], sse_list[-1]
    denom = math.sqrt((y2 - y1) ** 2 + (x2 - x1) ** 2)

    distances = []
    for x, y in zip(ks, sse_list):
        if denom == 0:
            distances.append(0)
            continue
        numer = abs((y2 - y1) * x - (x2 - x1) * y + x2 * y1 - y2 * x1)
        distances.append(numer / denom)

    k_opt = ks[distances.index(max(distances))]
    urut = sorted(distances, reverse=True)
    jelas = True
    if len(urut) > 1 and urut[0] > 0:
        rasio = urut[1] / urut[0]
        jelas = rasio < AMBANG_RASIO_ELBOW

    return k_opt, jelas, distances


def clear_frame(frame):
    for w in frame.winfo_children():
        w.destroy()


def tampilan_awal():
    clear_frame(stats_row)
    clear_frame(result_area)

    stat_box(stats_row, "FAST-MOVING", "0", ACCENT_GREEN)
    stat_box(stats_row, "SLOW-MOVING", "0", ACCENT_RED)
    stat_box(stats_row, "SILHOUETTE SCORE", "-", ACCENT)

    info_outer = tk.Frame(stats_row, bg=BORDER)
    info_outer.pack(side="left", fill="both", expand=True)
    info_box = tk.Frame(info_outer, bg=CARD)
    info_box.pack(fill="both", expand=True, padx=1, pady=1)

    tk.Label(
        info_box, text="Belum ada analisis dijalankan",
        bg=CARD, fg=TEXT_PRIMARY, font=FONT_BODY_BOLD
    ).pack(anchor="w", padx=16, pady=(12, 2))
    tk.Label(
        info_box,
        text=("Klik 'Jalankan Analisis' untuk memulai alur: Pra-Pemrosesan -> Elbow Method -> "
              "Penentuan k Optimal -> K-Means -> Evaluasi Silhouette Score -> "
              "Interpretasi Fast/Slow Moving."),
        bg=CARD, fg=TEXT_SECONDARY, font=FONT_SUB, wraplength=460, justify="left"
    ).pack(anchor="w", padx=16, pady=(0, 12))


def tampilkan_hasil_flowchart(keterangan_k, alasan):
    clear_frame(stats_row)
    clear_frame(result_area)

    stat_box(stats_row, "FAST-MOVING", str(final_result["fast"]), ACCENT_GREEN)
    if final_result["medium"] > 0:
        stat_box(stats_row, "MEDIUM-MOVING", str(final_result["medium"]), "#FFD54F")
    stat_box(stats_row, "SLOW-MOVING", str(final_result["slow"]), ACCENT_RED)
    stat_box(stats_row, "SILHOUETTE SCORE", f"{final_result['silhouette']:.3f}", ACCENT)

    info_outer = tk.Frame(stats_row, bg=BORDER)
    info_outer.pack(side="left", fill="both", expand=True)
    info_box = tk.Frame(info_outer, bg=CARD)
    info_box.pack(fill="both", expand=True, padx=1, pady=1)

    tk.Label(
        info_box, text=f"Skenario: {final_result['nama_skenario']}",
        bg=CARD, fg=TEXT_PRIMARY, font=FONT_BODY_BOLD
    ).pack(anchor="w", padx=16, pady=(10, 2))
    tk.Label(
        info_box, text=keterangan_k,
        bg=CARD, fg=TEXT_SECONDARY, font=FONT_SUB, wraplength=460, justify="left"
    ).pack(anchor="w", padx=16)
    tk.Label(
        info_box, text=alasan,
        bg=CARD, fg=TEXT_SECONDARY, font=FONT_SUB, wraplength=460, justify="left"
    ).pack(anchor="w", padx=16, pady=(0, 4))

    centroid_txt_awal = format_centroid_awal_text(final_result)
    tk.Label(
        info_box,
        text=f"Centroid Awal (data ternormalisasi): {centroid_txt_awal}",
        bg=CARD, fg=TEXT_SECONDARY, font=FONT_SUB, wraplength=460, justify="left"
    ).pack(anchor="w", padx=16, pady=(0, 2))

    centroid_txt_final = format_centroid_text(final_result)
    tk.Label(
        info_box,
        text=f"Konvergen pada iterasi ke-{final_result['iterasi']}  |  Centroid Akhir: {centroid_txt_final}",
        bg=CARD, fg=ACCENT, font=FONT_SUB, wraplength=460, justify="left"
    ).pack(anchor="w", padx=16, pady=(0, 4))

    tk.Label(
        info_box, text="Rekomendasi Analisis:",
        bg=CARD, fg=TEXT_PRIMARY, font=FONT_BODY_BOLD
    ).pack(anchor="w", padx=16, pady=(4, 2))
    tk.Label(
        info_box, text=final_result["ringkasan_rekomendasi"],
        bg=CARD, fg=TEXT_SECONDARY, font=FONT_SUB, wraplength=460, justify="left"
    ).pack(anchor="w", padx=16, pady=(0, 10))

    # ------------------------------------------------------------------
    # TABEL PERBANDINGAN k (SSE vs Silhouette Score untuk setiap k)
    # ------------------------------------------------------------------
    if elbow_data.get("silhouette"):
        tk.Label(
            result_area, text="📊 Perbandingan Nilai k — SSE & Silhouette Score",
            bg=BG, fg=TEXT_PRIMARY, font=FONT_BODY_BOLD
        ).pack(anchor="w", pady=(10, 4))

        card_cmp = card(result_area, fill="x")
        cmp_container, cmp_tree = styled_tree(card_cmp, [
            ("k", "k (Cluster)", 100),
            ("sse", "SSE", 140),
            ("silhouette", "Silhouette Score", 160),
            ("keterangan", "Keterangan", 260),
        ])
        cmp_container.pack(fill="x", padx=14, pady=14)
        cmp_tree.configure(height=min(8, len(elbow_data["ks"])))

        for ki, sse_v, sil_v in zip(
            elbow_data["ks"], elbow_data["sse"], elbow_data["silhouette"]
        ):
            ket_parts = []
            if ki == elbow_data["k_opt"]:
                ket_parts.append("★ k Optimal")
            if sil_v >= 0.5:
                ket_parts.append("Pemisahan Baik")
            elif sil_v >= 0.25:
                ket_parts.append("Pemisahan Sedang")
            elif ki == 1:
                ket_parts.append("Tidak dapat dihitung (k=1)")
            else:
                ket_parts.append("Pemisahan Lemah")
            insert_row(cmp_tree, (ki, f"{sse_v:.4f}", f"{sil_v:.4f}", "  |  ".join(ket_parts)))

    # ------------------------------------------------------------------
    # RINGKASAN PER CLUSTER (tabel: Cluster | Jumlah Sparepart |
    # Rata-rata Frekuensi | Rata-rata Total Keluar | Karakteristik)
    # ------------------------------------------------------------------
    tk.Label(
        result_area, text="📋 Ringkasan Per Cluster",
        bg=BG, fg=TEXT_PRIMARY, font=FONT_BODY_BOLD
    ).pack(anchor="w", pady=(10, 4))

    s = final_result

    card_ringkasan = card(result_area, fill="x")
    ringkasan_container, ringkasan_tree = styled_tree(card_ringkasan, [
        ("cluster", "Cluster", 90),
        ("jumlah", "Jumlah Sparepart", 150),
        ("rata_frek", "Rata-rata Frekuensi", 170),
        ("rata_total", "Rata-rata Total Keluar", 180),
        ("karakteristik", "Karakteristik", 220),
    ])
    ringkasan_container.pack(fill="x", padx=14, pady=14)
    ringkasan_tree.configure(height=min(6, max(2, s["k"])))

    for item in buat_ringkasan_cluster(s):
        insert_row(ringkasan_tree, (
            f"C{item['cluster']}",
            item["jumlah"],
            f"{item['rata_frek']:.1f}",
            f"{item['rata_total']:.1f}",
            item["karakteristik"],
        ))

    tk.Label(
        result_area, text="Hasil Clustering (Berdasarkan k Optimal)",
        bg=BG, fg=TEXT_PRIMARY, font=FONT_BODY_BOLD
    ).pack(anchor="w", pady=(10, 4))

    info_scn = tk.Label(
        result_area,
        text=(f"k={s['k']}  |  Normalisasi: {'Ya' if s['use_norm'] else 'Tidak'}  |  "
              f"SSE: {s['sse']:.2f}  |  Silhouette Score: {s['silhouette']:.3f}  |  "
              f"Fast-Moving: {s['fast']}"
              + (f"  |  Medium-Moving: {s['medium']}" if s["medium"] else "")
              + f"  |  Slow-Moving: {s['slow']}"),
        bg=BG, fg=TEXT_SECONDARY, font=FONT_SUB, wraplength=1000, justify="left"
    )
    info_scn.pack(anchor="w", padx=4, pady=(4, 2))

    btn_action_frame = tk.Frame(result_area, bg=BG)
    btn_action_frame.pack(anchor="w", padx=4, pady=(0, 8))

    ttk.Button(
        btn_action_frame,
        text="📊  Lihat Sebaran Data",
        style="Secondary.TButton",
        command=lambda s=s: tampilkan_grafik_scenario(s)
    ).pack(side="left")

    ttk.Button(
        btn_action_frame,
        text="✨  Lihat Grafik Silhouette",
        style="Secondary.TButton",
        command=lambda s=s: tampilkan_grafik_silhouette(s)
    ).pack(side="left", padx=(10, 0))

    label_freq = "Frekuensi"
    label_total = "Total Keluar"

    card_scn = card(result_area, fill="both", expand=True)
    scn_container, scn_tree = styled_tree(card_scn, [
        ("no", "No", 50),
        ("part", "Sparepart", 200),
        ("freq", label_freq, 110),
        ("total", label_total, 130),
        ("clus", "Cluster", 80),
        ("kat", "Kategori", 150),
        ("rekom", "Rekomendasi", 420),
    ])
    scn_container.pack(fill="both", expand=True, padx=14, pady=14)
    scn_tree.configure(height=15)

    for row in s["hasil_tampil"]:
        insert_row(scn_tree, row)

    if s["use_norm"]:
        tk.Label(
            result_area,
            text=("ℹ️ Catatan: proses clustering dilakukan pada data yang dinormalisasi (skala 0-1) "
                  "agar frekuensi dan total keluar setara bobotnya, namun tabel di atas menampilkan "
                  "nilai frekuensi & total keluar dalam skala ASLI (sudah didenormalisasi) agar mudah dibaca."),
            bg=BG, fg=TEXT_SECONDARY, font=FONT_SUB, wraplength=1000, justify="left"
        ).pack(anchor="w", padx=4, pady=(2, 10))

    tk.Label(
        result_area, text="📝 Interpretasi Hasil Clustering",
        bg=BG, fg=TEXT_PRIMARY, font=FONT_BODY_BOLD
    ).pack(anchor="w", pady=(6, 4))

    card_interp = card(result_area, fill="x")
    interp_box = tk.Frame(card_interp, bg=CARD)
    interp_box.pack(fill="both", expand=True, padx=16, pady=14)

    for baris in buat_interpretasi_cluster(s):
        tk.Label(
            interp_box, text=baris,
            bg=CARD, fg=TEXT_SECONDARY, font=FONT_SUB, wraplength=980, justify="left"
        ).pack(anchor="w", pady=(0, 6))


def jalankan_flowchart():
    global data_terakhir, elbow_data, scenario_results, final_result
    global hasil_cluster, centroid_single, mode_terakhir, scenarios_all_k

    file_path = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx")])
    if not file_path:
        return

    wb = load_workbook(file_path)
    ws = wb.active

    header_row = baca_header(ws)
    if not header_row:
        messagebox.showerror("Error", "File Excel kosong atau tidak memiliki baris header.")
        return

    idx_part, idx_frek, idx_total = cari_kolom(
        header_row, [KEYWORDS_PART, KEYWORDS_FREKUENSI, KEYWORDS_TOTAL_KELUAR]
    )

    gagal = []
    if idx_part is None:
        gagal.append("Sparepart")
    if idx_frek is None:
        gagal.append("Frekuensi")
    if idx_total is None:
        gagal.append("Total Keluar")

    if gagal:
        idx_part_raw, idx_jumlah_raw = cari_kolom(header_row, [KEYWORDS_PART, KEYWORDS_JUMLAH_KELUAR])
        if idx_part_raw is not None and idx_jumlah_raw is not None:
            agregat = {}
            baris_dilewati = 0
            for row in ws.iter_rows(min_row=2, values_only=True):
                if idx_part_raw >= len(row) or idx_jumlah_raw >= len(row):
                    continue
                part_val = row[idx_part_raw]
                jumlah_val = _ke_angka(row[idx_jumlah_raw])
                if part_val is None or jumlah_val is None:
                    if part_val is not None and row[idx_jumlah_raw] is not None:
                        baris_dilewati += 1
                    continue
                if part_val not in agregat:
                    agregat[part_val] = {"frekuensi": 1, "total": jumlah_val}
                else:
                    agregat[part_val]["frekuensi"] += 1
                    agregat[part_val]["total"] += jumlah_val

            data_raw = [
                {"part": part, "frek": nilai["frekuensi"], "total": nilai["total"], "cluster": None}
                for part, nilai in agregat.items()
            ]
        else:
            tampilkan_error_kolom(gagal)
            return
    else:
        data_raw = []
        baris_dilewati = 0
        for row in ws.iter_rows(min_row=2, values_only=True):
            if idx_part >= len(row) or idx_frek >= len(row) or idx_total >= len(row):
                continue
            part = row[idx_part]
            frek = _ke_angka(row[idx_frek])
            total = _ke_angka(row[idx_total])
            if part is None or frek is None or total is None:
                if part is not None and (row[idx_frek] is not None or row[idx_total] is not None):
                    baris_dilewati += 1
                continue
            data_raw.append({"part": part, "frek": frek, "total": total, "cluster": None})

    if len(data_raw) < 4:
        messagebox.showerror("Error", "Data terlalu sedikit untuk analisis (minimal 4 baris).")
        return

    if baris_dilewati:
        messagebox.showwarning(
            "Peringatan",
            f"{baris_dilewati} baris dilewati karena nilai Frekuensi/Jumlah/Total Keluar "
            "tidak dapat dibaca sebagai angka (mis. berisi teks atau format tidak valid). "
            "Analisis tetap dilanjutkan menggunakan baris yang datanya valid."
        )

    data_terakhir = data_raw

    metode_centroid = centroid_method_var.get()

    k_max = min(8, len(data_raw) - 1)
    sse_list = []
    for k in range(1, k_max + 1):
        res_k = kmeans_generic(data_raw, k, use_norm=False, metode_centroid=metode_centroid)
        sse_list.append(res_k["sse"])

    # Hitung silhouette score & simpan skenario untuk setiap k (dengan normalisasi,
    # konsisten dengan hasil akhir agar perbandingan adil)
    silhouette_list = []
    scenarios_all_k_list = []
    for k in range(1, k_max + 1):
        res_k_norm = kmeans_generic(data_raw, k, use_norm=True, metode_centroid=metode_centroid)
        res_k_norm["nama_skenario"] = f"k={k}, Normalisasi Min-Max"
        silhouette_list.append(res_k_norm["silhouette"])
        scenarios_all_k_list.append(res_k_norm)

    k_opt, jelas, _ = deteksi_k_optimal(sse_list)
    elbow_data = {
        "ks": list(range(1, k_max + 1)),
        "sse": sse_list,
        "silhouette": silhouette_list,
        "k_opt": k_opt,
        "jelas": jelas,
    }
    scenarios_all_k = scenarios_all_k_list

    if jelas:
        keterangan_k = (
            f"Titik elbow teridentifikasi dengan jelas pada k={k_opt}. "
            f"Analisis dilanjutkan menggunakan k={k_opt} (hasil Elbow Method) tanpa pengujian skenario lain."
        )
    else:
        keterangan_k = (
            f"Titik elbow tidak teridentifikasi dengan jelas (dilakukan analisis tambahan "
            f"terhadap perubahan SSE). Analisis tetap dilanjutkan menggunakan k={k_opt} "
            f"(hasil Elbow Method) tanpa pengujian skenario lain."
        )

    res_norm = kmeans_generic(data_raw, k_opt, True, metode_centroid=metode_centroid)
    res_norm["nama_skenario"] = f"k={k_opt} (Optimal), Normalisasi Min-Max"

    scenario_results = [res_norm]

    final = res_norm
    label_metode = CENTROID_METHOD_LABELS.get(metode_centroid, metode_centroid)
    alasan = (
        f"Digunakan k optimal hasil Elbow Method (k={k_opt}) dengan normalisasi Min-Max dan "
        f"centroid awal metode '{label_metode}', "
        f"Silhouette Score: {final['silhouette']:.3f}."
    )

    final_result = final
    hasil_cluster = final["hasil"]
    centroid_single = final["centroids_orig"]
    mode_terakhir = "flowchart"

    tampilkan_hasil_flowchart(keterangan_k, alasan)
    messagebox.showinfo("Informasi", "Analisis berdasarkan k optimal selesai")


def simpan_cluster():
    if not final_result:
        messagebox.showerror("Error", "Belum ada hasil. Jalankan analisis terlebih dahulu.")
        return

    wb = Workbook()

    ws1 = wb.active
    ws1.title = "Elbow Method"
    ws1.append(["k", "SSE"])
    for k, sse in zip(elbow_data["ks"], elbow_data["sse"]):
        ws1.append([k, sse])
    ws1.append([])
    ws1.append(["k Optimal", elbow_data["k_opt"]])
    ws1.append(["Titik Elbow Jelas", "Ya" if elbow_data["jelas"] else "Tidak"])

    ws2 = wb.create_sheet("Ringkasan Cluster")
    ws2.append(["Cluster", "Jumlah Sparepart", "Rata-rata Frekuensi", "Rata-rata Total Keluar", "Karakteristik"])
    for item in buat_ringkasan_cluster(final_result):
        ws2.append([
            f"C{item['cluster']}",
            item["jumlah"],
            round(item["rata_frek"], 1),
            round(item["rata_total"], 1),
            item["karakteristik"],
        ])

    ws3 = wb.create_sheet("Hasil Akhir")
    label_freq_final = "Frekuensi"
    label_total_final = "Total Keluar"
    ws3.append([f"Skenario: {final_result['nama_skenario']}"])
    ws3.append([f"Centroid Awal (data ternormalisasi): {format_centroid_awal_text(final_result)}"])
    ws3.append([f"Centroid Akhir (konvergen pada iterasi ke-{final_result['iterasi']}): {format_centroid_text(final_result)}"])
    ws3.append([f"Rekomendasi Analisis: {final_result['ringkasan_rekomendasi']}"])
    if final_result["use_norm"]:
        ws3.append(["Catatan: nilai Frekuensi & Total Keluar di bawah adalah nilai ASLI "
                    "(sudah didenormalisasi); proses clustering internal memakai data ternormalisasi."])
    ws3.append([])
    ws3.append(["No", "Sparepart", label_freq_final, label_total_final, "Cluster", "Kategori", "Rekomendasi"])
    for row in final_result["hasil_tampil"]:
        ws3.append(row)

    ws4 = wb.create_sheet("Interpretasi")
    for baris in buat_interpretasi_cluster(final_result):
        ws4.append([baris])

    save_path = filedialog.asksaveasfilename(
        defaultextension=".xlsx",
        filetypes=[("Excel Files", "*.xlsx")]
    )
    if not save_path:
        return

    try:
        wb.save(save_path)
        messagebox.showinfo(
            "Informasi",
            "Hasil berhasil disimpan (sheet: Elbow Method, Ringkasan Cluster, Hasil Akhir, Interpretasi)"
        )
    except PermissionError:
        messagebox.showerror(
            "Gagal Menyimpan",
            "File tidak bisa disimpan karena sedang terbuka di Excel/aplikasi lain, "
            "atau lokasinya terkunci (mis. sedang disinkronkan OneDrive).\n\n"
            "Silakan tutup dulu file tersebut jika sedang terbuka, lalu coba simpan lagi "
            "(atau simpan dengan nama file yang berbeda)."
        )
    except Exception as e:
        messagebox.showerror("Gagal Menyimpan", f"Terjadi kesalahan saat menyimpan file:\n{e}")


def _plot_ke_axis(ax, hasil, judul, centroid_list=None):
    fast_x, fast_y = [], []
    medium_x, medium_y = [], []
    slow_x, slow_y = [], []

    for row in hasil:
        frek, total, kategori = row[2], row[3], row[5]
        if kategori == "Fast-Moving":
            fast_x.append(frek)
            fast_y.append(total)
        elif kategori == "Medium-Moving":
            medium_x.append(frek)
            medium_y.append(total)
        else:
            slow_x.append(frek)
            slow_y.append(total)

    ax.set_facecolor(CARD)
    ax.scatter(fast_x, fast_y, label="Fast-Moving", color=ACCENT_GREEN, edgecolors="white", s=60, zorder=2)
    if medium_x:
        ax.scatter(medium_x, medium_y, label="Medium-Moving", color="#FFD54F", edgecolors="white", s=60, zorder=2)
    ax.scatter(slow_x, slow_y, label="Slow-Moving", color=ACCENT_RED, edgecolors="white", s=60, zorder=2)

    if centroid_list:
        cx = [c[0] for c in centroid_list]
        cy = [c[1] for c in centroid_list]
        ax.scatter(
            cx, cy,
            label="Centroid",
            color="#FFD54F",
            marker="X",
            s=220,
            edgecolors="black",
            linewidths=1.2,
            zorder=3
        )
        for i, (px, py) in enumerate(zip(cx, cy), start=1):
            ax.annotate(
                f"C{i}",
                (px, py),
                textcoords="offset points",
                xytext=(8, 8),
                color="#FFD54F",
                fontsize=9,
                fontweight="bold"
            )

    ax.set_xlabel("Frekuensi", color=TEXT_PRIMARY)
    ax.set_ylabel("Total Keluar", color=TEXT_PRIMARY)
    ax.set_title(judul, color=TEXT_PRIMARY, fontsize=12, fontweight="bold")
    ax.tick_params(colors=TEXT_SECONDARY)
    ax.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT_PRIMARY)
    ax.grid(True, color=BORDER, linewidth=0.5)


def tampilkan_grafik():
    if not final_result:
        messagebox.showerror("Error", "Belum ada hasil clustering. Jalankan analisis terlebih dahulu.")
        return

    plt.style.use("dark_background")
    fig, ax = plt.subplots(figsize=(8, 6))
    fig.patch.set_facecolor(BG)
    _plot_ke_axis(
        ax, final_result["hasil"],
        f"Hasil Clustering K-Means ({final_result['nama_skenario']})",
        final_result["centroids_orig"]
    )
    plt.tight_layout()
    plt.show()


def tampilkan_grafik_scenario(s):
    plt.style.use("dark_background")
    fig, ax = plt.subplots(figsize=(8, 6))
    fig.patch.set_facecolor(BG)
    _plot_ke_axis(
        ax, s["hasil"],
        f"Sebaran Data Hasil Clustering ({s['nama_skenario']})",
        s["centroids_orig"]
    )
    plt.tight_layout()
    plt.show()


def tampilkan_grafik_silhouette(s=None):
    target = s if s is not None else final_result
    if not target:
        messagebox.showerror("Error", "Belum ada hasil clustering. Jalankan analisis terlebih dahulu.")
        return

    plt.style.use("dark_background")
    fig, ax = plt.subplots(figsize=(8, 6))
    fig.patch.set_facecolor(BG)
    ax.set_facecolor(CARD)

    s_vals = target["silhouette_vals"]
    labels = [row[4] - 1 for row in target["hasil"]]
    k = target["k"]
    avg_score = target["silhouette"]

    y_lower = 10
    colors = [ACCENT_GREEN, "#FFD54F", ACCENT_RED, "#6c5ce7", "#00cec9", "#e84393", "#fdcb6e", "#e17055"]

    for i in range(k):
        cluster_s_vals = [s_vals[j] for j in range(len(s_vals)) if labels[j] == i]
        cluster_s_vals.sort(reverse=True)

        size_cluster_i = len(cluster_s_vals)
        y_upper = y_lower + size_cluster_i

        color = colors[i % len(colors)]
        ax.fill_betweenx(
            range(y_lower, y_upper),
            0,
            cluster_s_vals,
            facecolor=color,
            edgecolor=color,
            alpha=0.7,
            label=f"Cluster {i+1} (n={size_cluster_i})"
        )

        ax.text(-0.05, y_lower + 0.5 * size_cluster_i, f"C{i+1}", color=TEXT_PRIMARY, fontweight="bold", ha="right", va="center")
        y_lower = y_upper + 10

    ax.set_title(f"Silhouette Plot — {target['nama_skenario']}", color=TEXT_PRIMARY, fontsize=12, fontweight="bold")
    ax.set_xlabel("Koefisien Silhouette", color=TEXT_PRIMARY)
    ax.set_ylabel("Cluster", color=TEXT_PRIMARY)

    ax.axvline(x=avg_score, color=ACCENT, linestyle="--", linewidth=2, label=f"Rata-rata ({avg_score:.3f})")

    ax.set_yticks([])
    ax.set_xlim([-0.1, 1.0])
    ax.tick_params(colors=TEXT_SECONDARY)
    ax.grid(True, color=BORDER, linewidth=0.5, linestyle=":")
    ax.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT_PRIMARY)

    plt.tight_layout()
    plt.show()


def tampilkan_grafik_silhouette_per_k():
    """Menampilkan grafik gabungan: Elbow (SSE) dan Silhouette Score untuk setiap k."""
    if not elbow_data["ks"] or not elbow_data.get("silhouette"):
        messagebox.showerror("Error", "Belum ada data. Jalankan analisis terlebih dahulu.")
        return

    plt.style.use("dark_background")
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(14, 5))
    fig.patch.set_facecolor(BG)

    ks = elbow_data["ks"]

    # --- Kiri: Elbow (SSE) ---
    ax1.set_facecolor(CARD)
    ax1.plot(ks, elbow_data["sse"], marker="o", color=ACCENT, linewidth=2, zorder=2)
    if elbow_data["k_opt"]:
        idx = elbow_data["k_opt"] - 1
        ax1.scatter(
            [ks[idx]], [elbow_data["sse"][idx]],
            color=ACCENT_RED, s=140, zorder=5,
            label=f"k Optimal ({elbow_data['k_opt']})"
        )
        ax1.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT_PRIMARY)
    ax1.set_xlabel("Jumlah Cluster (k)", color=TEXT_PRIMARY)
    ax1.set_ylabel("SSE (Sum of Squared Errors)", color=TEXT_PRIMARY)
    ax1.set_title("Elbow Method — SSE per k", color=TEXT_PRIMARY, fontsize=12, fontweight="bold")
    ax1.tick_params(colors=TEXT_SECONDARY)
    ax1.set_xticks(ks)
    ax1.grid(True, color=BORDER, linewidth=0.5)

    # --- Kanan: Silhouette Score per k ---
    ax2.set_facecolor(CARD)
    s_vals = elbow_data["silhouette"]
    bar_colors = [ACCENT_GREEN if k == elbow_data["k_opt"] else ACCENT for k in ks]
    bars = ax2.bar(ks, s_vals, color=bar_colors, edgecolor=BORDER, linewidth=0.8, zorder=2)

    # Label nilai di atas setiap bar
    for bar, val in zip(bars, s_vals):
        if val > 0.005:
            ax2.text(
                bar.get_x() + bar.get_width() / 2,
                bar.get_height() + 0.012,
                f"{val:.3f}",
                ha="center", va="bottom",
                color=TEXT_PRIMARY, fontsize=8.5, fontweight="bold"
            )

    if elbow_data["k_opt"]:
        ax2.axvline(
            x=elbow_data["k_opt"], color=ACCENT_RED,
            linestyle="--", linewidth=1.5,
            label=f"k Optimal ({elbow_data['k_opt']})"
        )
        ax2.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT_PRIMARY)

    ax2.set_xlabel("Jumlah Cluster (k)", color=TEXT_PRIMARY)
    ax2.set_ylabel("Silhouette Score", color=TEXT_PRIMARY)
    ax2.set_title("Silhouette Score per k", color=TEXT_PRIMARY, fontsize=12, fontweight="bold")
    ax2.tick_params(colors=TEXT_SECONDARY)
    ax2.set_xticks(ks)
    ax2.set_ylim(0, min(1.08, max(s_vals) + 0.18) if any(v > 0 for v in s_vals) else 1)
    ax2.grid(True, color=BORDER, linewidth=0.5, axis="y")

    plt.suptitle(
        "Perbandingan SSE & Silhouette Score untuk Setiap Nilai k",
        color=TEXT_PRIMARY, fontsize=13, fontweight="bold"
    )
    plt.tight_layout()
    plt.show()


def tampilkan_sebaran_semua_k():
    """Menampilkan grid scatter plot hasil clustering untuk setiap nilai k."""
    if not scenarios_all_k:
        messagebox.showerror("Error", "Belum ada data. Jalankan analisis terlebih dahulu.")
        return

    n = len(scenarios_all_k)
    cols = min(3, n)
    rows = math.ceil(n / cols)

    plt.style.use("dark_background")
    fig, axes = plt.subplots(rows, cols, figsize=(cols * 5 + 1, rows * 4 + 1))
    fig.patch.set_facecolor(BG)

    # Normalisasi axes menjadi list 1-D
    if n == 1:
        axes_flat = [axes]
    elif rows == 1:
        axes_flat = list(axes)
    else:
        axes_flat = [ax for row_axes in axes for ax in row_axes]

    for i, s in enumerate(scenarios_all_k):
        ax = axes_flat[i]
        k = s["k"]
        is_optimal = (k == elbow_data.get("k_opt"))
        judul = f"{'★ ' if is_optimal else ''}k={k}  |  Silhouette: {s['silhouette']:.3f}"
        _plot_ke_axis(ax, s["hasil"], judul, s["centroids_orig"])
        if is_optimal:
            ax.set_title(judul, color=ACCENT_GREEN, fontsize=10, fontweight="bold")
        ax.tick_params(labelsize=8)

    # Sembunyikan subplot yang tidak terpakai
    for j in range(n, len(axes_flat)):
        axes_flat[j].set_visible(False)

    plt.suptitle(
        "Sebaran Data Clustering untuk Setiap Nilai k  (★ = k Optimal)",
        color=TEXT_PRIMARY, fontsize=13, fontweight="bold"
    )
    plt.tight_layout()
    plt.show()


def tampilkan_grafik_elbow():
    if not elbow_data["ks"]:
        messagebox.showerror("Error", "Belum ada data elbow. Jalankan analisis terlebih dahulu.")
        return

    plt.style.use("dark_background")
    fig, ax = plt.subplots(figsize=(7, 5))
    fig.patch.set_facecolor(BG)
    ax.set_facecolor(CARD)

    ax.plot(elbow_data["ks"], elbow_data["sse"], marker="o", color=ACCENT, linewidth=2)

    if elbow_data["k_opt"]:
        idx = elbow_data["k_opt"] - 1
        ax.scatter(
            [elbow_data["ks"][idx]], [elbow_data["sse"][idx]],
            color=ACCENT_RED, s=140, zorder=5,
            label=f"Titik Elbow (k={elbow_data['k_opt']})"
        )
        ax.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT_PRIMARY)

    status_txt = "jelas" if elbow_data["jelas"] else " (analisis tambahan)"
    ax.set_xlabel("Jumlah Cluster (k)", color=TEXT_PRIMARY)
    ax.set_ylabel("SSE (Sum of Squared Errors)", color=TEXT_PRIMARY)
    ax.set_title(f"Grafik Elbow Method — titik {status_txt}", color=TEXT_PRIMARY, fontsize=12, fontweight="bold")
    ax.tick_params(colors=TEXT_SECONDARY)
    ax.grid(True, color=BORDER, linewidth=0.5)

    plt.tight_layout()
    plt.show()

header = tk.Frame(root, bg=BG)
header.pack(fill="x", padx=24, pady=(20, 10))

tk.Label(
    header,
    text="Analisis Sparepart Fast & Slow Moving",
    bg=BG,
    fg=TEXT_PRIMARY,
    font=FONT_TITLE
).pack(anchor="w")

tk.Label(
    header,
    text="Segmentasi sparepart berdasarkan frekuensi & total pengeluaran menggunakan algoritma K-Means",
    bg=BG,
    fg=TEXT_SECONDARY,
    font=FONT_SUB
).pack(anchor="w", pady=(2, 0))

tab_control = ttk.Notebook(root)
tab_control.pack(expand=1, fill="both", padx=20, pady=(4, 16))

tab1 = ttk.Frame(tab_control, style="Tab.TFrame")
tab2 = ttk.Frame(tab_control, style="Tab.TFrame")

tab_control.add(tab1, text="  1.  Pra-Pemrosesan  ")
tab_control.add(tab2, text="  2.  Clustering  ")

tab1_content = tk.Frame(tab1, bg=BG)
tab1_content.pack(fill="both", expand=True, padx=4, pady=4)

toolbar1 = tk.Frame(tab1_content, bg=BG)
toolbar1.pack(fill="x", pady=(8, 12))

ttk.Button(
    toolbar1,
    text="📂  Pilih File & Olah Data",
    style="Accent.TButton",
    command=olah_data
).pack(side="left")

ttk.Button(
    toolbar1,
    text="💾  Simpan Hasil Olah",
    style="Secondary.TButton",
    command=simpan_olah
).pack(side="left", padx=(10, 0))

status_olah = tk.Label(
    toolbar1, text="Belum ada data diproses",
    bg=BG, fg=TEXT_SECONDARY, font=FONT_SUB
)
status_olah.pack(side="left", padx=16)

card1 = card(tab1_content, fill="both", expand=True)
olah_container, tabel_olah = styled_tree(
    card1,
    [
        ("part", "Sparepart", 260),
        ("freq", "Frekuensi", 160),
        ("total", "Total Keluar", 160),
    ]
)
olah_container.pack(fill="both", expand=True, padx=14, pady=14)

tab2_content = tk.Frame(tab2, bg=BG)
tab2_content.pack(fill="both", expand=True, padx=4, pady=4)

alur_label = tk.Label(
    tab2_content,
    text=("Alur: Elbow Method (SSE) -> Penentuan k Optimal -> "
          "K-Means -> Silhouette Score -> Interpretasi Fast/Slow Moving"),
    bg=BG, fg=TEXT_SECONDARY, font=FONT_SUB, wraplength=1000, justify="left"
)
alur_label.pack(anchor="w", pady=(8, 4))

centroid_option_row = tk.Frame(tab2_content, bg=BG)
centroid_option_row.pack(fill="x", pady=(0, 8))

tk.Label(
    centroid_option_row, text="Metode Centroid Awal:",
    bg=BG, fg=TEXT_PRIMARY, font=FONT_BODY_BOLD
).pack(side="left")

centroid_method_var = tk.StringVar(value="acak_konsisten")
centroid_method_display = tk.StringVar(value=CENTROID_METHOD_LABELS["acak_konsisten"])
_centroid_label_to_key = {v: k for k, v in CENTROID_METHOD_LABELS.items()}


def _on_centroid_method_change(event=None):
    dipilih = centroid_method_display.get()
    centroid_method_var.set(_centroid_label_to_key.get(dipilih, "acak_konsisten"))


centroid_combo = ttk.Combobox(
    centroid_option_row,
    textvariable=centroid_method_display,
    values=list(CENTROID_METHOD_LABELS.values()),
    state="readonly",
    width=32,
    font=FONT_BODY
)
centroid_combo.pack(side="left", padx=(8, 0))
centroid_combo.bind("<<ComboboxSelected>>", _on_centroid_method_change)

tk.Label(
    centroid_option_row,
    text="💡 Rekomendasi: 'Acak - Konsisten' — hasil clustering tetap sama tiap dijalankan ulang.",
    bg=BG, fg=TEXT_SECONDARY, font=FONT_SUB
).pack(side="left", padx=(12, 0))

toolbar2 = tk.Frame(tab2_content, bg=BG)
toolbar2.pack(fill="x", pady=(4, 12))

ttk.Button(
    toolbar2,
    text="🚀  Jalankan Analisis",
    style="Accent.TButton",
    command=jalankan_flowchart
).pack(side="left")

ttk.Button(
    toolbar2,
    text="📉  Grafik Elbow",
    style="Secondary.TButton",
    command=tampilkan_grafik_elbow
).pack(side="left", padx=(10, 0))

ttk.Button(
    toolbar2,
    text="📊  Grafik Cluster",
    style="Secondary.TButton",
    command=tampilkan_grafik
).pack(side="left", padx=(10, 0))

ttk.Button(
    toolbar2,
    text="✨  Grafik Silhouette",
    style="Secondary.TButton",
    command=tampilkan_grafik_silhouette
).pack(side="left", padx=(10, 0))

ttk.Button(
    toolbar2,
    text="💾  Simpan Hasil",
    style="Secondary.TButton",
    command=simpan_cluster
).pack(side="left", padx=(10, 0))

ttk.Button(
    toolbar2,
    text="📈  Silhouette per k",
    style="Secondary.TButton",
    command=tampilkan_grafik_silhouette_per_k
).pack(side="left", padx=(10, 0))

ttk.Button(
    toolbar2,
    text="🗂️  Sebaran Semua k",
    style="Secondary.TButton",
    command=tampilkan_sebaran_semua_k
).pack(side="left", padx=(10, 0))

scroll_wrap = tk.Frame(tab2_content, bg=BG)
scroll_wrap.pack(fill="both", expand=True)

scroll_canvas = tk.Canvas(scroll_wrap, bg=BG, highlightthickness=0)
scroll_vsb = ttk.Scrollbar(scroll_wrap, orient="vertical", command=scroll_canvas.yview, style="Vertical.TScrollbar")
scroll_canvas.configure(yscrollcommand=scroll_vsb.set)
scroll_canvas.pack(side="left", fill="both", expand=True)
scroll_vsb.pack(side="right", fill="y")

scroll_frame = tk.Frame(scroll_canvas, bg=BG)
scroll_window = scroll_canvas.create_window((0, 0), window=scroll_frame, anchor="nw")


def _on_scroll_frame_configure(event):
    scroll_canvas.configure(scrollregion=scroll_canvas.bbox("all"))


def _on_scroll_canvas_configure(event):
    scroll_canvas.itemconfig(scroll_window, width=event.width)


def _on_mousewheel(event):
    scroll_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")


scroll_frame.bind("<Configure>", _on_scroll_frame_configure)
scroll_canvas.bind("<Configure>", _on_scroll_canvas_configure)
scroll_canvas.bind_all("<MouseWheel>", _on_mousewheel)

stats_row = tk.Frame(scroll_frame, bg=BG)
stats_row.pack(fill="x", pady=(0, 14))


def stat_box(parent, label_text, value_text, color):
    box_outer = tk.Frame(parent, bg=BORDER)
    box_outer.pack(side="left", fill="both", expand=True, padx=(0, 10))
    box = tk.Frame(box_outer, bg=CARD)
    box.pack(fill="both", expand=True, padx=1, pady=1)

    num = tk.Label(box, text=value_text, bg=CARD, fg=color, font=FONT_STAT_NUM)
    num.pack(anchor="w", padx=16, pady=(12, 0))
    tk.Label(box, text=label_text, bg=CARD, fg=TEXT_SECONDARY, font=FONT_STAT_LABEL).pack(
        anchor="w", padx=16, pady=(0, 12)
    )
    return num


result_area = tk.Frame(scroll_frame, bg=BG)
result_area.pack(fill="both", expand=True)

tampilan_awal()

root.mainloop()