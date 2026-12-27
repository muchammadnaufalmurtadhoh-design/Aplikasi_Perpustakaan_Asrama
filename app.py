from datetime import date, timedelta
from io import BytesIO
from pathlib import Path

import pandas as pd
import streamlit as st
from openpyxl.styles import Border, Font, PatternFill, Side

# 1. Konfigurasi
st.set_page_config(page_title="Perpustakaan Asrama R", page_icon="📚", layout="wide")

FOLDER = Path("data")
FILE_BUKU = FOLDER / "buku.csv"
FILE_PINJAM = FOLDER / "peminjaman.csv"
KOLOM_BUKU = ["kode", "judul", "penulis", "stok"]
KOLOM_PINJAM = ["id", "nama", "kamar", "id_yayasan", "kode", "judul",
                "tgl_pinjam", "jatuh_tempo", "tgl_kembali", "denda"]
LABEL = {
    "id": "No", "nama": "Nama", "kamar": "Kamar", "id_yayasan": "ID Yayasan",
    "kode": "Kode Buku", "judul": "Judul", "penulis": "Penulis", "stok": "Stok",
    "tgl_pinjam": "Tanggal Pinjam", "jatuh_tempo": "Jatuh Tempo",
    "tgl_kembali": "Tanggal Kembali", "denda": "Denda (Rp)",
}

LAMA_PINJAM = 5
LAMA_PINJAM = 5
DENDA_PER_HARI = 1000
USERNAME = st.secrets["USERNAME"]
PASSWORD = st.secrets["PASSWORD"]

# 2. Fungsi data
def baca(file, kolom):
    FOLDER.mkdir(exist_ok=True)
    if not file.exists():
        pd.DataFrame(columns=kolom).to_csv(file, index=False)
    return pd.read_csv(file, dtype=str).fillna("").reindex(columns=kolom, fill_value="")

def baca_buku():
    data = baca(FILE_BUKU, KOLOM_BUKU)
    data["stok"] = data["stok"].astype(int)
    return data

def simpan(data, file):
    data.to_csv(file, index=False)

def ke_excel(data, judul):
    """Membuat file Excel: header tebal, bergaris, lebar kolom menyesuaikan."""
    hasil = BytesIO()
    with pd.ExcelWriter(hasil, engine="openpyxl") as penulis:
        data.to_excel(penulis, index=False, sheet_name=judul)
        lembar = penulis.sheets[judul]
        lembar.freeze_panes = "A2"
        lembar.auto_filter.ref = lembar.dimensions
        garis = Side(style="thin")
        for kolom in lembar.columns:
            lebar = max(len(str(sel.value or "")) for sel in kolom)
            lembar.column_dimensions[kolom[0].column_letter].width = lebar + 4
            for sel in kolom:
                sel.border = Border(left=garis, right=garis, top=garis, bottom=garis)
                if isinstance(sel.value, str):
                    sel.data_type = "s"  # teks tidak dibaca sebagai rumus
            kolom[0].font = Font(bold=True)
            kolom[0].fill = PatternFill("solid", fgColor="BDD7EE")
    return hasil.getvalue()

def selesai(pesan):
    st.session_state.pesan = pesan
    st.rerun()

# 3. Hak akses: pengunjung hanya melihat, admin mengelola
admin = st.session_state.get("login", False)
if admin:
    menu = st.sidebar.radio(
        "Menu", ["Dashboard", "Data Buku", "Peminjaman", "Pengembalian", "Unduh Data"])
    if st.sidebar.button("Logout"):
        st.session_state.clear()
        st.rerun()
    st.title(f"📚 {menu}")
else:
    menu = st.sidebar.radio(
        "Navigasi",
        ["Beranda", "Daftar Buku", "Daftar Peminjaman", "Pengembalian", "Login Admin"])
    if menu == "Beranda":
        st.title("📚 Selamat Datang di Perpustakaan Asrama R")
        st.write("Silakan pilih menu pada navigasi di samping.")
    else:
        st.title(f"📚 {menu}")
if "pesan" in st.session_state:
    st.success(st.session_state.pop("pesan"))

buku = baca_buku()
pinjam = baca(FILE_PINJAM, KOLOM_PINJAM)
aktif = pinjam[pinjam["tgl_kembali"] == ""]

# Halaman publik (tanpa login), lalu berhenti
if not admin:
    if menu == "Daftar Buku":
        cari = st.text_input("Cari judul atau penulis").strip()
        cocok = (buku["judul"].str.contains(cari, case=False, regex=False)
                 | buku["penulis"].str.contains(cari, case=False, regex=False))
        st.dataframe(buku[cocok], hide_index=True)
    elif menu in ["Daftar Peminjaman", "Pengembalian"]:
        # ID Yayasan disamarkan agar tidak tersebar lewat link
        publik = pinjam.assign(
            id_yayasan=pinjam["id_yayasan"].map(lambda x: "****" + x[-3:]))
        if menu == "Pengembalian":
            st.info("Serahkan buku ke admin. Pengembalian dicatat setelah admin login.")
            cari = st.text_input("Cari nama peminjam").strip()
            publik = publik[(publik["tgl_kembali"] == "")
                            & publik["nama"].str.contains(cari, case=False, regex=False)]
        st.dataframe(publik.iloc[::-1], hide_index=True)
    elif menu == "Login Admin":
        with st.form("form_login"):
            user = st.text_input("Username")
            sandi = st.text_input("Password", type="password")
            masuk = st.form_submit_button("Masuk")
        if masuk:
            if not user.strip() or not sandi:
                st.error("Username dan password wajib diisi.")
            elif user.strip() == USERNAME and sandi == PASSWORD:
                st.session_state.login = True
                st.rerun()
            else:
                st.error("Username atau password salah.")
    st.stop()

# 4. Dashboard
if menu == "Dashboard":
    k1, k2, k3 = st.columns(3)
    k1.metric("Jumlah judul", len(buku))
    k2.metric("Stok tersedia", int(buku["stok"].sum()))
    k3.metric("Sedang dipinjam", len(aktif))
    st.subheader("Riwayat Peminjaman")
    st.dataframe(pinjam.iloc[::-1], hide_index=True)

# 5. Data Buku
elif menu == "Data Buku":
    lihat, tambah, ubah = st.tabs(["Lihat & Cari", "Tambah", "Ubah / Hapus"])

    with lihat:
        cari = st.text_input("Cari kode, judul, atau penulis").strip()
        hasil = buku
        if cari:
            cocok = pd.Series(False, index=buku.index)
            for k in ["kode", "judul", "penulis"]:
                cocok |= buku[k].str.contains(cari, case=False, regex=False)
            hasil = buku[cocok]
        st.dataframe(hasil, hide_index=True)

    with tambah:
        with st.form("form_tambah", clear_on_submit=False):
            kode = st.text_input("Kode buku").strip().upper()
            judul = st.text_input("Judul").strip()
            penulis = st.text_input("Penulis").strip()
            stok = st.text_input("Stok").strip()
            kirim = st.form_submit_button("Simpan")
        if kirim:
            if not all([kode, judul, penulis, stok]):
                st.error("Semua isian wajib diisi.")
            elif not stok.isdecimal():
                st.error("Stok harus berupa angka bulat (0 atau lebih).")
            elif kode in buku["kode"].str.upper().values:
                st.error("Kode buku sudah dipakai.")
            else:
                baru = pd.DataFrame([[kode, judul, penulis, int(stok)]], columns=KOLOM_BUKU)
                simpan(pd.concat([buku, baru], ignore_index=True), FILE_BUKU)
                selesai("Buku berhasil ditambahkan.")

    with ubah:
        if buku.empty:
            st.info("Belum ada buku.")
        else:
            pilih = st.selectbox("Pilih kode buku", buku["kode"])
            lama = buku[buku["kode"] == pilih].iloc[0]
            with st.form(f"form_ubah_{pilih}"):
                judul = st.text_input("Judul", lama["judul"]).strip()
                penulis = st.text_input("Penulis", lama["penulis"]).strip()
                stok = st.text_input("Stok tersedia", str(lama["stok"])).strip()
                update = st.form_submit_button("Simpan Perubahan")
            if update:
                if not all([judul, penulis, stok]):
                    st.error("Semua isian wajib diisi.")
                elif not stok.isdecimal():
                    st.error("Stok harus berupa angka bulat (0 atau lebih).")
                else:
                    buku.loc[buku["kode"] == pilih, ["judul", "penulis"]] = [judul, penulis]
                    buku.loc[buku["kode"] == pilih, "stok"] = int(stok)
                    simpan(buku, FILE_BUKU)
                    selesai("Data buku berhasil diubah.")

            yakin = st.checkbox("Saya yakin ingin menghapus buku ini", key=f"yakin_{pilih}")
            if st.button("Hapus Buku", disabled=not yakin):
                if pilih in aktif["kode"].values:
                    st.error("Buku sedang dipinjam, tidak boleh dihapus.")
                else:
                    simpan(buku[buku["kode"] != pilih], FILE_BUKU)
                    selesai("Buku berhasil dihapus.")

# 6. Peminjaman
elif menu == "Peminjaman":
    st.subheader("Data Peminjaman")

    # Form tambah peminjaman
    if buku.empty:
        st.info("Tambahkan buku terlebih dahulu di menu Data Buku.")
    else:
        label = {
            r.kode: f"{r.kode} - {r.judul} (stok {r.stok})"
            for r in buku.itertuples()
        }

        with st.form("form_pinjam"):
            nama = st.text_input("Nama peminjam").strip()
            kamar = st.text_input("Kamar").strip()
            id_yayasan = st.text_input("ID Yayasan").strip()
            kode = st.selectbox(
                "Buku", list(label), format_func=label.get
            )
            tgl = st.date_input(
                "Tanggal pinjam", date.today(),
                max_value=date.today()
            )
            kirim = st.form_submit_button("Simpan")

        if kirim:
            if not nama or not kamar or not id_yayasan:
                st.error("Nama, Kamar, dan ID Yayasan wajib diisi.")
            elif buku.loc[buku["kode"] == kode, "stok"].iloc[0] <= 0:
                st.error("Stok buku habis, tidak bisa dipinjam.")
            else:
                nomor = pd.to_numeric(pinjam["id"]).max()
                nomor = 1 if pd.isna(nomor) else int(nomor) + 1
                tempo = tgl + timedelta(days=LAMA_PINJAM)
                judul = buku.loc[
                    buku["kode"] == kode, "judul"
                ].iloc[0]

                baru = pd.DataFrame(
                    [[str(nomor), nama, kamar, id_yayasan, kode,
                      judul, str(tgl), str(tempo), "", ""]],
                    columns=KOLOM_PINJAM
                )

                buku.loc[buku["kode"] == kode, "stok"] -= 1
                pinjam = pd.concat(
                    [pinjam, baru], ignore_index=True
                )

                simpan(pinjam, FILE_PINJAM)
                simpan(buku, FILE_BUKU)
                selesai(f"Peminjaman disimpan. Jatuh tempo: {tempo:%d-%m-%Y}.")

    # Tampilkan data peminjaman
    st.divider()
    st.subheader("Daftar Peminjaman")
    st.dataframe(pinjam.iloc[::-1], hide_index=True)

    # Fitur hapus peminjaman
    st.divider()
    st.subheader("Hapus Data Peminjaman")

    if pinjam.empty:
        st.info("Belum ada data peminjaman.")
    else:
        pilihan = {
            r.id: f"ID {r.id} - {r.nama} - {r.judul}"
            for r in pinjam.itertuples()
        }

        pilih = st.selectbox(
            "Pilih data yang ingin dihapus",
            list(pilihan),
            format_func=pilihan.get
        )

        yakin = st.checkbox(
            "Saya yakin ingin menghapus data ini",
            key="konfirmasi_hapus_pinjam"
        )

        if st.button("🗑️ Hapus Data Peminjaman", disabled=not yakin):
            data = pinjam[pinjam["id"] == pilih].iloc[0]

            # Kembalikan stok hanya jika buku belum dikembalikan
            if data["tgl_kembali"] == "":
                buku.loc[
                    buku["kode"] == data["kode"], "stok"
                ] += 1
                simpan(buku, FILE_BUKU)

            pinjam = pinjam[pinjam["id"] != pilih]
            simpan(pinjam, FILE_PINJAM)

            selesai("Data peminjaman berhasil dihapus.")

# 7. Pengembalian
elif menu == "Pengembalian":
    cari = st.text_input("Cari nama peminjam").strip()
    hasil = aktif[aktif["nama"].str.contains(cari, case=False, regex=False)]
    if hasil.empty:
        st.info("Tidak ada pinjaman aktif yang cocok.")
    else:
        label = {r.id: f"{r.nama} ({r.id_yayasan}) - {r.judul}" for r in hasil.itertuples()}
        pilih = st.selectbox("Pilih pinjaman", list(label), format_func=label.get)
        data = hasil[hasil["id"] == pilih].iloc[0]
        telat = max((date.today() - date.fromisoformat(data["jatuh_tempo"])).days, 0)
        denda = telat * DENDA_PER_HARI
        st.write("Jatuh tempo:", data["jatuh_tempo"])
        st.write(f"Terlambat: {telat} hari | Denda: Rp{denda:,}".replace(",", "."))
        if st.button("Kembalikan Buku"):
            pinjam.loc[pinjam["id"] == pilih, ["tgl_kembali", "denda"]] = [
                str(date.today()), str(denda)]
            buku.loc[buku["kode"] == data["kode"], "stok"] += 1
            simpan(pinjam, FILE_PINJAM)
            simpan(buku, FILE_BUKU)
            selesai("Buku sudah dikembalikan.")

# 8. Unduh data
else:
    for nama_file, data in [("Data Buku", buku), ("Peminjaman", pinjam)]:
        st.subheader(nama_file)
        st.dataframe(data, hide_index=True)
        st.download_button(
            f"Unduh {nama_file} (Excel)", ke_excel(data, nama_file),
            file_name=f"{nama_file}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        st.download_button(
            f"Unduh {nama_file} (CSV)",
            data.to_csv(index=False, sep=";").encode("utf-8-sig"),
            file_name=f"{nama_file}.csv", mime="text/csv")