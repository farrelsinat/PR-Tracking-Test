from collections.abc import Mapping
from datetime import datetime, timedelta, timezone
import hmac
import io
import re
import time
from zoneinfo import ZoneInfo

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import requests
import streamlit as st

try:
  TZ_WIB = ZoneInfo("Asia/Jakarta")
except Exception:
  TZ_WIB = timezone(timedelta(hours=7))

st.set_page_config(
    page_title="Tracking Jadwal PR & Asset Planning",
    page_icon="📋",
    layout="wide",
)

# --- KONFIGURASI KEAMANAN & VALIDASI ---
MAX_PIN_ATTEMPTS = 3
LOCKOUT_SECONDS = 60
SESSION_TIMEOUT_SECONDS = 3600  # 1 jam
MAX_EXCEL_SIZE_MB = 10
MAX_EXCEL_SIZE_BYTES = MAX_EXCEL_SIZE_MB * 1024 * 1024
MAX_EXCEL_SHEETS = 15
MAX_EXCEL_ROWS = 10000
RE_USERNAME_VALID = re.compile(r"^[A-Za-z0-9 ._-]{2,60}$")

st.markdown(
    """
    <style>
      .stApp {
        background-color: #f8fafc;
      }
      div[data-testid="stMetric"] {
        background-color: #ffffff;
        border: 1px solid #e2e8f0;
        border-top: 4px solid #2563eb;
        border-radius: 10px;
        padding: 0.65rem 0.75rem;
        box-shadow: 0 2px 6px rgba(15, 23, 42, 0.04);
      }
      [data-testid="stMetricValue"] > div {
        white-space: normal !important;
        overflow: visible !important;
        text-overflow: clip !important;
        font-size: clamp(1rem, 1.5vw, 1.35rem) !important;
        line-height: 1.2 !important;
      }
      [data-testid="stMetricLabel"] > div,
      div[data-testid="stMetricLabel"] p {
        white-space: normal !important;
        overflow: visible !important;
        text-overflow: clip !important;
        line-height: 1.2 !important;
      }
      div[data-testid="stMetricDelta"] {
        font-size: 0.78rem !important;
      }
    </style>
    """,
    unsafe_allow_html=True,
)

# ===========================================================================
# HELPER LOGGING KE GOOGLE SHEET VIA APPS SCRIPT WEB APP
# Urutan Kolom: WAKTU WIB | EMAIL USER | EVENT | STATUS | NAMA FILE |
#               UKURAN | JUMLAH PR DIPILIH | DAFTAR PR | KETERANGAN
# ===========================================================================
for k_def, v_def in [
    ("pin_valid", False),
    ("user_name", ""),
    ("login_at", 0.0),
    ("failed_pin_attempts", 0),
    ("pin_lock_until", 0.0),
    ("uploader_key", 0),
    ("logged_dedup_keys", set()),
    ("session_expired_notice", False),
]:
  if k_def not in st.session_state:
    st.session_state[k_def] = v_def


def _normalize_username(raw_val: str) -> str:
  cleaned = re.sub(r"\s+", " ", (raw_val or "").strip().lower())
  cleaned = re.sub(r"\.{2,}", ".", cleaned).strip(" .")
  return cleaned


def _kirim_log_sheet(
    event: str,
    status: str = "OK",
    username: str = "",
    nama_file: str = "",
    ukuran_kb: float | str = "",
    jumlah_pr: int | str = "",
    daftar_pr: str = "",
    keterangan: str = "",
    dedup_key: str | None = None,
):
  """Mengirim 1 baris log ke Google Sheet tanpa mengganggu jalannya aplikasi."""
  webhook_url = str(st.secrets.get("LOG_WEBHOOK_URL", "")).strip()
  webhook_token = str(st.secrets.get("LOG_WEBHOOK_TOKEN", "")).strip()
  if not webhook_url or not webhook_token:
    return

  if dedup_key:
    logged_set = st.session_state.get("logged_dedup_keys", set())
    if dedup_key in logged_set:
      return
    logged_set.add(dedup_key)
    st.session_state["logged_dedup_keys"] = logged_set

  user_aktif = (username or st.session_state.get("user_name", "")).strip().lower()
  ukuran_val = (
      round(float(ukuran_kb), 2)
      if isinstance(ukuran_kb, (int, float))
      else ukuran_kb
  )

  payload = {
      "token": webhook_token,
      "waktu_wib": datetime.now(TZ_WIB).strftime("%Y-%m-%d %H:%M:%S WIB"),
      "email": user_aktif,
      "event": event,
      "status": status,
      "nama_file": nama_file,
      "ukuran_kb": ukuran_val,
      "jumlah_pr": jumlah_pr,
      "daftar_pr": daftar_pr,
      "keterangan": keterangan,
  }

  try:
    requests.post(webhook_url, json=payload, timeout=5)
  except Exception:
    pass


# ===========================================================================
# BLOK PENGECEKAN USERNAME & PIN DENGAN BATASAN 3x PERCOBAAN
# ===========================================================================
def _clear_uploaded_data():
  """Menghapus file unggahan & filter PR dari state sesi aktif."""
  st.session_state.uploader_key += 1
  if "multiselect_nomor_pr" in st.session_state:
    del st.session_state["multiselect_nomor_pr"]


def _logout_session():
  """Mengunci ulang sesi dan membersihkan data unggahan dari memori sesi."""
  _kirim_log_sheet(
      event="LOGOUT",
      status="OK",
      keterangan="User melakukan logout manual",
  )
  _clear_uploaded_data()
  st.session_state.pin_valid = False
  st.session_state.user_name = ""
  st.session_state.login_at = 0.0
  st.session_state.logged_dedup_keys = set()


def _get_allowed_user_pins() -> dict[str, str]:
  """Mengambil mapping {nama_ternormalisasi: pin} dari st.secrets['user_pins']."""
  raw_map = st.secrets.get("user_pins", {})
  allowed: dict[str, str] = {}
  if isinstance(raw_map, Mapping):
    for raw_user, raw_pin in raw_map.items():
      norm_user = _normalize_username(str(raw_user))
      pin_str = str(raw_pin) if raw_pin is not None else ""
      if norm_user and pin_str:
        allowed[norm_user] = pin_str
  return allowed


def _verify_user_pin(
    username_bersih: str, input_pin: str, allowed_pins: dict[str, str]
) -> bool:
  """Memeriksa apakah username terdaftar dan PIN-nya cocok secara constant-time."""
  if not input_pin or username_bersih not in allowed_pins:
    return False
  expected_pin = allowed_pins[username_bersih]
  return hmac.compare_digest(
      input_pin.encode("utf-8"), expected_pin.encode("utf-8")
  )


def _is_session_expired(current_ts: float) -> bool:
  """Mengembalikan True jika sesi aktif sudah melewati batas waktu 1 jam."""
  if not st.session_state.get("pin_valid", False):
    return False
  login_at = float(st.session_state.get("login_at", 0.0) or 0.0)
  if login_at <= 0.0:
    return False
  return (current_ts - login_at) >= SESSION_TIMEOUT_SECONDS


now_ts = time.time()

if _is_session_expired(now_ts):
  expired_user = st.session_state.user_name
  _kirim_log_sheet(
      event="SESSION_EXPIRED",
      status="EXPIRED",
      username=expired_user,
      keterangan="Sesi berakhir otomatis setelah 1 jam",
  )
  _clear_uploaded_data()
  st.session_state.pin_valid = False
  st.session_state.user_name = ""
  st.session_state.login_at = 0.0
  st.session_state.logged_dedup_keys = set()
  st.session_state.session_expired_notice = True
  st.rerun()

if not st.session_state.pin_valid:
  _, col_mid, _ = st.columns([1, 1.3, 1])
  with col_mid:
    with st.container(border=True):
      st.subheader("🔒 Verifikasi Akses")

      if st.session_state.get("session_expired_notice", False):
        st.info(
            "Sesi Anda telah berakhir setelah 1 jam. Silakan login kembali."
        )
        st.session_state.session_expired_notice = False

      if now_ts < st.session_state.pin_lock_until:
        sisa_detik = max(1, int(st.session_state.pin_lock_until - now_ts))
        st.error(
            f"Terlalu banyak percobaan PIN gagal (maksimal {MAX_PIN_ATTEMPTS}x). "
            f"Silakan tunggu **{sisa_detik} detik** sebelum mencoba lagi."
        )
        st.stop()

      st.caption(
          f"Masukkan Nama dan PIN untuk membuka aplikasi Tracking Jadwal PR "
          f"(maksimal {MAX_PIN_ATTEMPTS}x percobaan)."
      )
      input_username = st.text_input(
          "Nama",
          value=st.session_state.user_name,
          placeholder="contoh: Budi Santoso",
      )
      input_pin = st.text_input(
          "PIN Akses", type="password", placeholder="PIN.."
      )
      if st.button("Masuk", type="primary", use_container_width=True):
        username_bersih = _normalize_username(input_username)
        allowed_pins = _get_allowed_user_pins()

        if not username_bersih or not RE_USERNAME_VALID.match(username_bersih):
          st.error(
              "Masukkan Nama yang valid (minimal 2 karakter; huruf, angka,"
              " spasi, titik, underscore, atau tanda hubung)."
          )
        elif not allowed_pins:
          st.error(
              "Konfigurasi daftar user & PIN (`[user_pins]`) belum diatur di"
              " server."
          )
        elif _verify_user_pin(username_bersih, input_pin, allowed_pins):
          st.session_state.pin_valid = True
          st.session_state.user_name = username_bersih
          st.session_state.login_at = time.time()
          st.session_state.failed_pin_attempts = 0
          st.session_state.pin_lock_until = 0.0
          st.session_state.logged_dedup_keys = set()
          st.session_state.session_expired_notice = False

          _kirim_log_sheet(
              event="LOGIN_PIN",
              status="BERHASIL",
              username=username_bersih,
              keterangan="Verifikasi user terdaftar & PIN berhasil",
          )
          st.rerun()
        else:
          st.session_state.failed_pin_attempts += 1
          alasan_gagal = (
              "Nama tidak terdaftar"
              if username_bersih not in allowed_pins
              else "PIN salah"
          )
          if st.session_state.failed_pin_attempts >= MAX_PIN_ATTEMPTS:
            st.session_state.pin_lock_until = time.time() + LOCKOUT_SECONDS
            st.session_state.failed_pin_attempts = 0
            _kirim_log_sheet(
                event="LOGIN_PIN",
                status="LOCKOUT",
                username=username_bersih,
                keterangan=(
                    f"{alasan_gagal} ({MAX_PIN_ATTEMPTS}x gagal berturut-turut,"
                    f" terkunci {LOCKOUT_SECONDS} detik)"
                ),
            )
            st.rerun()
          else:
            sisa_percobaan = (
                MAX_PIN_ATTEMPTS - st.session_state.failed_pin_attempts
            )
            _kirim_log_sheet(
                event="LOGIN_PIN",
                status="GAGAL",
                username=username_bersih,
                keterangan=(
                    f"{alasan_gagal} (percobaan"
                    f" ke-{st.session_state.failed_pin_attempts})"
                ),
            )
            st.error(
                "Nama atau PIN tidak sesuai. Sisa kesempatan percobaan:"
                f" **{sisa_percobaan} kali**."
            )
  st.stop()

# --- HEADER UTAMA ---
with st.container(border=True):
  st.markdown("### INVESTASI NON BUSINESS DEVELOPMENT")
  st.caption(
      "Tracking Timeline Pengadaan, Mata Anggaran & Risk Matriks • Asset Management"
  )

# ===========================================================================
# KONSTANTA REGEX & KAMUS REKOMENDASI BERBASIS 22 TAHAPAN, SINYAL & HISTORI
# ===========================================================================
RE_PRA_TENDER = r"pra\s*tender"
RE_PENERBITAN_PO = r"t_penerbitan\s*po|penerbitan\s*po|no\s*po"
RE_DELIVERY = r"u_delivery|u_delivered|21_delivered|delivery\s*time"
RE_GOODS_RECEIPT = r"v_goods\s*receipt|goods\s*receipt"
RE_FAC_CODE = r"^FAC\d+$"
RE_PURPOSE_PDSI = re.compile(r"pdsi\s*#[^.\s]+\.([1-4])\b", re.IGNORECASE)
RE_PURPOSE_TOKEN = re.compile(r"(#\d+\.\d+)")
RE_NATURAL_SPLIT = re.compile(r"(\d+)")

STAGE_ACTION_LEXICON: dict[str, str] = {
    "a_pra tender (**)": (
        "verifikasi kelengkapan PR, spesifikasi teknis, dan persetujuan awal"
        " serta evaluasi opsi FAC bila paket belum siap"
    ),
    "b_revisi boq": (
        "pembatasan ruang lingkup revisi BOQ agar tidak melebar dan tidak"
        " memperpanjang jadwal ke Goods Receipt"
    ),
    "c_pembuatan doc tender & pengundangan": (
        "finalisasi RKS, syarat teknis, dan pengumuman tender agar meminimalkan"
        " klarifikasi berulang"
    ),
    "d_aanwijzing (pre-bid)": (
        "pencatatan pertanyaan peserta dan penerbitan addendum resmi tepat"
        " waktu"
    ),
    "e_pemasukan doc pengadaan": (
        "pemantauan partisipasi penawar dan mitigasi dini risiko gagal kuorum"
        " atau Re Tender"
    ),
    "f_pembukaan sampul i": (
        "pelaksanaan pembukaan Sampul I dan pencatatan kelengkapan dokumen"
        " administrasi serta teknis"
    ),
    "g_evaluasi dokumen administrasi & teknis": (
        "percepatan evaluasi administrasi dan teknis bersama tim fungsi terkait"
        " sejak awal"
    ),
    "h_klarifikasi teknis": (
        "pengiriman pertanyaan klarifikasi teknis yang terukur dengan batas"
        " waktu respons ketat"
    ),
    "i_evaluasi dokumen administrasi & teknis setelah klarifikasi teknis": (
        "penetapan hasil evaluasi teknis pascaklarifikasi dan penilaian dini"
        " potensi Re Tender atau FAC"
    ),
    "j_pengumuman lulus sampul i": (
        "penerbitan pengumuman kelulusan Sampul I dan kejelasan jadwal"
        " pembukaan penawaran harga"
    ),
    "k_oe": (
        "validasi dan persetujuan Owner Estimate (OE) terkini sebelum"
        " pembukaan penawaran komersial"
    ),
    "l_pembukaan penawaran komersial doc sampul ii": (
        "pembukaan penawaran Sampul II dan pembandingan harga terhadap OE serta"
        " alokasi Mata Anggaran"
    ),
    "m_evaluasi harga penawaran": (
        "evaluasi kewajaran harga dan kelengkapan penawaran terhadap OE agar"
        " negosiasi segera berjalan"
    ),
    "n_negosiasi harga penawaran 1 & 2": (
        "percepatan negosiasi harga putaran 1 dan 2 dalam batas pagu dan target"
        " waktu"
    ),
    "o_memo kaji ulang": (
        "penyelesaian justifikasi dan kelengkapan dokumen Memo Kaji Ulang"
        " dengan expediting harian"
    ),
    "p_kirim re oe*": (
        "percepatan penyusunan dan persetujuan Revised OE (RE OE) bersama"
        " fungsi terkait"
    ),
    "q_laporan hasil pengadaan": (
        "finalisasi Laporan Hasil Pengadaan (LHP) lengkap dengan dasar"
        " penetapan pemenang"
    ),
    "r_pengumuman pemenang": (
        "penerbitan pengumuman pemenang tepat waktu dan pengawalan masa sanggah"
    ),
    "s_sppl": (
        "penerbitan SPPL dan konfirmasi kesanggupan penyedia beserta"
        " kelengkapan dokumen"
    ),
    "t_penerbitan po / no po": (
        "pengawalan pembuatan dan persetujuan PO di sistem hingga nomor PO"
        " terbit serta penguncian baseline delivery dan GR"
    ),
    "u_delivery time sesuai po": (
        "expediting berkala ke vendor (manufaktur, inspeksi/FAT, pengiriman) dan"
        " evaluasi mitigasi atau FAC bila melewati target"
    ),
    "v_goods receipt": (
        "koordinasi kedatangan barang, pemeriksaan fisik/kualitas, dan"
        " pencatatan Goods Receipt secara real-time"
    ),
}

SIGNAL_LEXICON: dict[str, str] = {
    "fac": "penyelarasan PR pengganti pada Jadwal Penyesuaian",
    "hold": "penyelesaian status Hold dan kepastian kelanjutan paket",
    "resend": "percepatan kelengkapan dan pengiriman ulang Memo DP3",
    "re_tender": "mitigasi risiko pengulangan tender (Re Tender)",
    "delay": "pemulihan keterlambatan jadwal",
    "tight_gr": "pengamanan sisa waktu menuju target Goods Receipt",
    "high_value": "pengawalan ketat paket strategis bernilai tinggi (> USD 1 juta)",
}


# ===========================================================================
# FUNGSI HELPER, VALIDASI & PEMROSESAN DATA
# ===========================================================================
def _natural_sort_key(val: str) -> tuple:
  """Mengurutkan string berdasarkan karakter dan urutan angka secara natural."""
  s = " ".join(str(val or "").split()).strip().lower()
  return tuple(
      (0, int(tok)) if tok.isdigit() else (1, tok)
      for tok in RE_NATURAL_SPLIT.split(s)
      if tok
  )


def _get_purpose_bar_color(purpose_name: str) -> str:
  """Menentukan warna batang grafik berdasarkan kode PDSI #xx.1..4 pada Purpose."""
  match = RE_PURPOSE_PDSI.search(str(purpose_name).strip())
  if match:
    code = match.group(1)
    color_map = {
        "1": "#eab308",  # Kuning
        "2": "#16a34a",  # Hijau
        "3": "#2563eb",  # Biru
        "4": "#dc2626",  # Merah
    }
    return color_map.get(code, "#78350f")
  return "#78350f"  # Coklat untuk selain PDSI #xx.1 - .4


def _format_purpose_axis_label(purpose_name: str) -> str:
  """Mengambil token '#XX.Y' saja jika sesuai pola PDSI #XX.Y/..."""
  clean_val = " ".join(str(purpose_name or "").split()).strip()
  match = RE_PURPOSE_TOKEN.search(clean_val)
  return match.group(1) if match else clean_val


def _clean_text_str(val, max_len: int = 250) -> str:
  """Membersihkan karakter kontrol/spasi berlebih tanpa melakukan HTML-escape ganda."""
  if pd.isna(val):
    return ""
  s = re.sub(r"[\x00-\x1f\x7f]", "", str(val))
  s = " ".join(s.split()).strip()
  if s.lower() in ("", "nan", "none", "nat", "-"):
    return ""
  if len(s) > max_len:
    return s[:max_len].rstrip() + "..."
  return s


def _clean_text_series(series: pd.Series, max_len: int = 250) -> pd.Series:
  s = (
      series.fillna("")
      .astype(str)
      .str.replace(r"[\x00-\x1f\x7f]", "", regex=True)
      .str.replace(r"\s+", " ", regex=True)
      .str.strip()
  )
  s = s.where(~s.str.lower().isin(["", "nan", "none", "nat", "-"]), "")
  return s.str.slice(0, max_len)


def _match_stage_action(stage_desc: str) -> str:
  clean_stage = _clean_text_str(stage_desc, max_len=180)
  stage_key = clean_stage.lower()
  if stage_key in STAGE_ACTION_LEXICON:
    return STAGE_ACTION_LEXICON[stage_key]
  for k, v in STAGE_ACTION_LEXICON.items():
    if k in stage_key:
      return v
  return f"pengawalan penyelesaian tahap {clean_stage or 'proses berjalan'}"


def compose_stage_recommendation(
    stage_desc: str,
    risk_score: int,
    status_pr: str = "",
    proses_tender: str = "",
    sign_fac: str = "",
    sumber_jadwal: str = "utama",
    max_delay: float = 0.0,
    sisa_hari: float = 999.0,
    gr_done: bool = False,
    missing_hist_stages: str = "",
    impact_level: int = 1,
) -> str:
  clean_stage = _clean_text_str(stage_desc, max_len=180)
  gaps_clean = _clean_text_str(missing_hist_stages, max_len=250)
  stage_label = f"[{clean_stage}] " if clean_stage else ""

  if gr_done and not gaps_clean:
    return (
        f"{stage_label}Prioritas rendah: proses pengadaan hingga Goods Receipt"
        " telah terealisasi lengkap."
    )

  if gr_done and gaps_clean:
    return (
        f"{stage_label}Prioritas rendah (validasi data): terdapat"
        " inkonsistensi pencatatan histori tanggal pada proses pengadaan"
        f" dimana pada tahapan {gaps_clean} terdapat histori yang tidak"
        " tercatat."
    )

  aksi_tahap = _match_stage_action(clean_stage)
  st_low = (status_pr or "").lower()
  pt_low = (proses_tender or "").lower()
  sign_up = (sign_fac or "").strip().upper()
  is_fac_origin = sign_up.startswith("FAC") and sumber_jadwal == "utama"

  pemicu: list[str] = []
  if gaps_clean:
    pemicu.append(
        "kroscek & lengkapi inkonsistensi histori tanggal pada tahapan"
        f" {gaps_clean}"
    )
  if is_fac_origin:
    pemicu.append(SIGNAL_LEXICON["fac"])
  if "hold" in st_low:
    pemicu.append(SIGNAL_LEXICON["hold"])
  if "resend" in st_low:
    pemicu.append(SIGNAL_LEXICON["resend"])
  if "re tender" in pt_low or "re-tender" in pt_low:
    pemicu.append(SIGNAL_LEXICON["re_tender"])
  if pd.notna(max_delay) and float(max_delay) > 0:
    pemicu.append(f"{SIGNAL_LEXICON['delay']} (+{int(max_delay)} hari)")
  if pd.notna(sisa_hari) and float(sisa_hari) < 90:
    pemicu.append(f"{SIGNAL_LEXICON['tight_gr']} (sisa {int(sisa_hari)} hari)")
  if int(impact_level) == 5 and not pemicu:
    pemicu.append(SIGNAL_LEXICON["high_value"])

  pemicu_unik = list(dict.fromkeys(pemicu))
  fokus_str = (
      f" dengan fokus pada {', '.join(pemicu_unik)}" if pemicu_unik else ""
  )

  if int(risk_score) >= 15 or is_fac_origin:
    prefix = f"{stage_label}Prioritas tinggi: lakukan"
  elif int(risk_score) >= 8:
    prefix = f"{stage_label}Prioritas sedang: tingkatkan"
  else:
    prefix = f"{stage_label}Prioritas rendah: lanjutkan"

  return f"{prefix} {aksi_tahap}{fokus_str}."


def _parse_tanggal_fleksibel(series: pd.Series) -> pd.Series:
  s_clean = series.astype(str).str.strip()
  mask_invalid = (
      series.isna()
      | s_clean.eq("")
      | s_clean.str.lower().isin(["none", "nan", "nat"])
  )
  cleaned = series.where(~mask_invalid, other=np.nan)
  return pd.to_datetime(cleaned, errors="coerce")


def _format_bulan_tahun_en(period_obj) -> str:
  return period_obj.strftime("%B %Y") if pd.notna(period_obj) else ""


def _clean_id_str(val) -> str:
  if pd.isna(val) or str(val).strip() == "":
    return ""
  num_val = pd.to_numeric(val, errors="coerce")
  if pd.notna(num_val) and np.isfinite(num_val):
    return str(int(round(num_val)))
  s = _clean_text_str(val, max_len=64)
  return s[:-2] if s.endswith(".0") else s


def _format_usd(val) -> str:
  num_val = pd.to_numeric(val, errors="coerce")
  return f"USD {num_val:,.2f}" if pd.notna(num_val) else ""


def _is_none_text(val) -> bool:
  return False if pd.isna(val) else str(val).strip().lower() == "none"


def _is_fac_sign(sign_str: str) -> bool:
  return str(sign_str).strip().upper().startswith("FAC")


def _validate_excel_upload(uploaded_file):
  """Memvalidasi ukuran, nama ekstensi, dan signature file Excel."""
  file_size = getattr(uploaded_file, "size", 0)
  if file_size <= 0:
    raise ValueError("File Excel kosong (0 byte).")
  if file_size > MAX_EXCEL_SIZE_BYTES:
    size_mb = file_size / (1024 * 1024)
    raise ValueError(
        f"Ukuran file ({size_mb:.2f} MB) melebihi batas maksimal {MAX_EXCEL_SIZE_MB} MB."
    )

  file_name = str(getattr(uploaded_file, "name", "")).lower()
  if not file_name.endswith((".xlsx", ".xls")):
    raise ValueError("Format file tidak didukung. Gunakan file .xlsx atau .xls.")

  uploaded_file.seek(0)
  header_bytes = uploaded_file.read(4)
  uploaded_file.seek(0)
  is_xlsx_sig = header_bytes == b"PK\x03\x04"
  is_xls_sig = header_bytes == b"\xd0\xcf\x11\xe0"
  if not (is_xlsx_sig or is_xls_sig):
    raise ValueError("Isi file tidak valid sebagai dokumen Excel (.xlsx/.xls).")


def _parse_pr_info_sheet(xls: pd.ExcelFile, sheet_name: str | None) -> dict:
  pr_info_map = {}
  if sheet_name is None:
    return pr_info_map

  df_pr = pd.read_excel(
      xls,
      sheet_name=sheet_name,
      keep_default_na=False,
      nrows=MAX_EXCEL_ROWS + 1,
  )
  if len(df_pr) > MAX_EXCEL_ROWS:
    raise ValueError(
        f"Jumlah baris pada sheet '{sheet_name}' melebihi batas maksimal {MAX_EXCEL_ROWS:,}."
    )

  df_pr.columns = df_pr.columns.astype(str).str.strip()
  if "Nomor PR" not in df_pr.columns:
    return pr_info_map

  col_map = {c.lower(): c for c in df_pr.columns}
  header_col = col_map.get("header")
  sign_col = col_map.get("sign")
  status_col = col_map.get("status")
  proses_col = col_map.get("proses tender")
  buyer_col = col_map.get("buyer")
  boq_col = col_map.get("status boq") or col_map.get("boq")
  dp3_col = col_map.get("memo dp3")
  plan_dt_col = col_map.get("plan dt")
  hari_pr_col = col_map.get("hari")
  ket_col = next((c for c in df_pr.columns if "keterangan" in c.lower()), None)

  for _, r in df_pr.iterrows():
    k = _clean_id_str(r.get("Nomor PR"))
    if k and k != "0":
      n_pr = pd.to_numeric(r.get("Nilai PR"), errors="coerce")
      n_po = pd.to_numeric(r.get("Nilai PO"), errors="coerce")
      pr_info_map[k] = {
          "sign": _clean_text_str(r.get(sign_col) if sign_col else "", 64),
          "header": _clean_text_str(
              r.get(header_col) if header_col else "", 200
          ),
          "status_pr": _clean_text_str(
              r.get(status_col) if status_col else "", 100
          ),
          "proses_tender": _clean_text_str(
              r.get(proses_col) if proses_col else "", 120
          ),
          "buyer": _clean_text_str(r.get(buyer_col) if buyer_col else "", 120),
          "status_boq": _clean_text_str(
              r.get(boq_col) if boq_col else "", 100
          ),
          "memo_dp3": _clean_text_str(r.get(dp3_col) if dp3_col else "", 120),
          "plan_dt": _clean_text_str(
              r.get(plan_dt_col) if plan_dt_col else "", 80
          ),
          "hari_pr": _clean_text_str(
              r.get(hari_pr_col) if hari_pr_col else "", 40
          ),
          "keterangan_pr": _clean_text_str(
              r.get(ket_col) if ket_col else "", 250
          ),
          "no_po": _clean_id_str(r.get("Nomor PO")),
          "nilai_pr": _format_usd(n_pr),
          "nilai_po": _format_usd(n_po),
          "nilai_pr_num": float(n_pr) if pd.notna(n_pr) else 0.0,
          "nilai_po_num": float(n_po) if pd.notna(n_po) else 0.0,
      }
  return pr_info_map


def _parse_list_investasi_sheet(
    xls: pd.ExcelFile, sheet_name: str | None
) -> pd.DataFrame:
  """Membaca dan menormalkan sheet List Investasi."""
  if sheet_name is None:
    return pd.DataFrame()

  df_inv = pd.read_excel(
      xls,
      sheet_name=sheet_name,
      keep_default_na=False,
      nrows=MAX_EXCEL_ROWS + 1,
  )
  if len(df_inv) > MAX_EXCEL_ROWS:
    raise ValueError(
        f"Jumlah baris pada sheet '{sheet_name}' melebihi batas maksimal {MAX_EXCEL_ROWS:,}."
    )

  df_inv.columns = df_inv.columns.astype(str).str.strip()
  if df_inv.empty or "Nomor PR" not in df_inv.columns:
    return pd.DataFrame()

  df_inv["Nomor PR"] = df_inv["Nomor PR"].apply(_clean_id_str)
  df_inv = df_inv[
      (df_inv["Nomor PR"] != "")
      & (df_inv["Nomor PR"] != "0")
      & (~df_inv["Nomor PR"].str.lower().str.startswith("total"))
  ].copy()
  if df_inv.empty:
    return pd.DataFrame()

  val_col = next(
      (
          c
          for c in df_inv.columns
          if c.strip().lower()
          in ("sub total pr (usd)", "sub total pr", "grand total")
      ),
      None,
  )
  if val_col is None:
    return pd.DataFrame()

  df_inv["Sub Total PR (USD)"] = pd.to_numeric(
      df_inv[val_col], errors="coerce"
  ).fillna(0.0)

  kat_col = next(
      (
          c
          for c in df_inv.columns
          if c.strip().lower()
          in ("kategori", "nama barang", "deskripsi", "uraian", "item", "header")
      ),
      None,
  )
  df_inv["Kategori"] = (
      _clean_text_series(df_inv[kat_col], 150).replace("", "Tidak Terdefinisi")
      if kat_col is not None
      else "Tidak Terdefinisi"
  )

  for dim_col in ("Mata Anggaran", "Fungsi", "Purpose"):
    if dim_col in df_inv.columns:
      df_inv[dim_col] = _clean_text_series(df_inv[dim_col], 150).replace(
          "", "Tidak Terdefinisi"
      )
    else:
      df_inv[dim_col] = "Tidak Terdefinisi"

  return df_inv[
      [
          "Nomor PR",
          "Mata Anggaran",
          "Fungsi",
          "Purpose",
          "Kategori",
          "Sub Total PR (USD)",
      ]
  ].reset_index(drop=True)


def _build_investasi_pivot(
    df_inv: pd.DataFrame, dim_col: str, total_col: str = "Total Nilai PR (USD)"
) -> tuple[pd.DataFrame, list[str]]:
  """Membentuk tabel pivot Nomor PR x Kategori Dimensi + Total Nilai PR (USD)."""
  if df_inv.empty or dim_col not in df_inv.columns:
    return pd.DataFrame(), []

  piv = df_inv.pivot_table(
      index="Nomor PR",
      columns=dim_col,
      values="Sub Total PR (USD)",
      aggfunc="sum",
      fill_value=0.0,
  )
  cat_cols = list(piv.columns)
  piv[total_col] = piv[cat_cols].sum(axis=1)
  return piv.reset_index(), cat_cols


def _render_investasi_expanders(
    df_inv_filtered: pd.DataFrame,
    dim_col: str,
    pr_header_map: dict,
    expand_all: bool = False,
) -> None:
  """Menampilkan rincian investasi dalam kotak expand-collapse (1 baris per Nomor PR unik)."""
  df_valid = df_inv_filtered[df_inv_filtered["Sub Total PR (USD)"] > 0].copy()
  if df_valid.empty:
    st.info("Tidak ada rincian nilai PR (> USD 0) pada filter yang dipilih.")
    return

  if pr_header_map:
    mapped_hdr = df_valid["Nomor PR"].map(pr_header_map).fillna("")
    mask_empty_kat = (
        df_valid["Kategori"].isin(["", "Tidak Terdefinisi"]) & mapped_hdr.ne("")
    )
    df_valid.loc[mask_empty_kat, "Kategori"] = mapped_hdr[mask_empty_kat]

  dim_totals = df_valid.groupby(dim_col)["Sub Total PR (USD)"].sum()
  if dim_col == "Mata Anggaran":
    dim_totals = dim_totals.sort_values(ascending=False)
  else:
    dim_totals = dim_totals.reindex(
        sorted(df_valid[dim_col].unique(), key=_natural_sort_key)
    )

  grouped_dim = {k: grp for k, grp in df_valid.groupby(dim_col, sort=False)}

  for item_name, item_val in dim_totals.items():
    grp_item = grouped_dim[item_name]
    jml_pr_item = grp_item["Nomor PR"].nunique()
    with st.expander(
        f"{item_name} — {_format_usd(item_val)} ({jml_pr_item} PR)",
        expanded=expand_all,
    ):
      pr_agg = (
          grp_item.groupby("Nomor PR", sort=False, as_index=False)
          .agg(
              Nilai=("Sub Total PR (USD)", "sum"),
              Kategori=(
                  "Kategori",
                  lambda s: ", ".join(
                      dict.fromkeys(str(x).strip() for x in s if str(x).strip())
                  ),
              ),
          )
          .sort_values("Nilai", ascending=False)
      )
      block_lines = [
          f"PR nomor **{pr_num}** dengan nilai **{_format_usd(nilai)}** untuk"
          f" **{kat}**."
          for pr_num, nilai, kat in zip(
              pr_agg["Nomor PR"], pr_agg["Nilai"], pr_agg["Kategori"]
          )
      ]
      st.markdown("  \n".join(block_lines))


def _process_jadwal_sheet(
    xls: pd.ExcelFile,
    sheet_name: str | None,
    pr_info_map: dict,
    sumber_label: str = "utama",
    fallback_date: str | None = None,
) -> pd.DataFrame:
  if sheet_name is None:
    return pd.DataFrame()

  df = pd.read_excel(
      xls,
      sheet_name=sheet_name,
      keep_default_na=False,
      nrows=MAX_EXCEL_ROWS + 1,
  )
  if len(df) > MAX_EXCEL_ROWS:
    raise ValueError(
        f"Jumlah baris pada sheet '{sheet_name}' melebihi batas maksimal {MAX_EXCEL_ROWS:,}."
    )

  df.columns = df.columns.astype(str).str.strip()
  valid_cols = [
      c
      for c in df.columns
      if not c.lower().startswith("unnamed")
      and "warna kuning" not in c.lower()
  ]
  df = df[valid_cols].copy()
  if df.empty:
    return pd.DataFrame()

  col_rules = [
      (("sign",), "Sign_Input"),
      (("realisasi", "actual", "aktual"), "Realisasi_Input"),
      (("pr", "nomor"), "Nomor PR"),
      (("deskripsi", "tahapan"), "Deskripsi"),
      (("hari", "duration"), "Hari"),
      (("plan", "tanggal", "mulai"), "Plan_Input"),
      (("keterangan",), "Keterangan_Jadwal"),
  ]
  rename_map = {}
  for col in df.columns:
    col_low = col.lower()
    for keys, target in col_rules:
      if any(k in col_low for k in keys) and target not in rename_map.values():
        rename_map[col] = target
        break

  df = df.rename(columns=rename_map)
  if "Nomor PR" not in df.columns or "Deskripsi" not in df.columns:
    return pd.DataFrame()

  for col_def, val_def in [
      ("Realisasi_Input", ""),
      ("Sign_Input", ""),
      ("Keterangan_Jadwal", ""),
      ("Hari", 1),
      ("Plan_Input", pd.NaT),
  ]:
    if col_def not in df.columns:
      df[col_def] = val_def

  df["Nomor PR"] = df["Nomor PR"].apply(_clean_id_str)
  df = df[(df["Nomor PR"] != "") & (df["Nomor PR"] != "0")].copy()
  if df.empty:
    return pd.DataFrame()

  df["Sign_Input"] = _clean_text_series(df["Sign_Input"], 64)
  df["Keterangan_Jadwal"] = _clean_text_series(df["Keterangan_Jadwal"], 250)
  df["Deskripsi"] = _clean_text_series(df["Deskripsi"], 180)

  df["Hari"] = pd.to_numeric(df["Hari"], errors="coerce").fillna(1).astype(int)
  df["Plan_Input"] = _parse_tanggal_fleksibel(df["Plan_Input"])
  df["Realisasi_Is_None"] = df["Realisasi_Input"].apply(_is_none_text)
  df["Realisasi_Tgl"] = _parse_tanggal_fleksibel(df["Realisasi_Input"])

  default_ts = pd.to_datetime(
      pd.to_datetime(fallback_date)
      if fallback_date and str(fallback_date).strip()
      else pd.Timestamp.now(tz=TZ_WIB).tz_localize(None).normalize()
  )
  processed_groups = []

  for pr_num, group in df.groupby("Nomor PR", sort=False):
    df_grp = group.reset_index(drop=True).copy()
    desc_low = df_grp["Deskripsi"].str.lower()

    pra_mask = desc_low.str.contains(RE_PRA_TENDER, regex=True, na=False)
    pra_valid = df_grp.loc[pra_mask, "Plan_Input"].dropna()
    plan_a_pra_tender = (
        pra_valid.iloc[0] if not pra_valid.empty else df_grp.loc[0, "Plan_Input"]
    )
    anchor_start = (
        plan_a_pra_tender if pd.notna(plan_a_pra_tender) else default_ts
    )

    cum_days = df_grp["Hari"].cumsum()
    df_grp["Plan_A_Pra_Tender"] = plan_a_pra_tender
    df_grp["Selesai"] = anchor_start + pd.to_timedelta(cum_days, unit="D")
    df_grp["Plan"] = df_grp["Selesai"] - pd.to_timedelta(
        df_grp["Hari"], unit="D"
    )

    cond_milestone = [
        desc_low.str.contains(RE_DELIVERY, regex=True, na=False),
        desc_low.str.contains(RE_GOODS_RECEIPT, regex=True, na=False),
        df_grp.index == 0,
    ]
    choice_milestone = [
        "📦 Delivery Time PO",
        "📥 Goods Receipt (GR)",
        "🏁 Mulai (Pra Tender)",
    ]
    df_grp["Milestone"] = np.select(
        cond_milestone, choice_milestone, default="⏳ Berjalan"
    )

    real_tgl = df_grp["Realisasi_Tgl"]
    has_real = real_tgl.notna()
    df_grp["Posisi_Realisasi"] = np.select(
        [
            has_real & (real_tgl < df_grp["Plan"]),
            has_real & (real_tgl > df_grp["Selesai"]),
            has_real,
        ],
        [
            "Di Luar Bar (Lebih Awal / Kiri)",
            "Di Luar Bar (Lewat / Kanan)",
            "Di Dalam Bar Plan",
        ],
        default="-",
    )
    df_grp["Status_Posisi_Bar"] = np.select(
        [has_real & (real_tgl > df_grp["Selesai"]), has_real],
        ["merah", "hijau"],
        default=None,
    )

    po_mask = desc_low.str.contains(RE_PENERBITAN_PO, regex=True, na=False)
    if po_mask.any():
      po_row = df_grp.loc[po_mask].iloc[-1]
      tgl_plan_po = (
          po_row["Plan_Input"]
          if pd.notna(po_row["Plan_Input"])
          else po_row["Plan"]
      )
      tgl_akhir_po = po_row["Selesai"]
      tgl_real_po = po_row["Realisasi_Tgl"]
      tgl_target_po = tgl_real_po if pd.notna(tgl_real_po) else tgl_akhir_po
    else:
      tgl_plan_po = tgl_akhir_po = tgl_real_po = tgl_target_po = pd.NaT

    if pd.notna(tgl_plan_po):
      diff_po = (tgl_plan_po - real_tgl).dt.days
      df_grp["Durasi_Hover_Text"] = np.where(
          real_tgl.isna(),
          "-",
          np.where(
              diff_po >= 0,
              "Durasi ke Rencana Penerbitan PO adalah "
              + diff_po.fillna(0).astype(int).astype(str)
              + " hari.",
              "Durasi dari Penerbitan PO sudah lewat "
              + (-diff_po.fillna(0)).astype(int).astype(str)
              + " hari.",
          ),
      )
    else:
      df_grp["Durasi_Hover_Text"] = "-"

    df_grp["Realisasi_Tgl_Str"] = real_tgl.dt.strftime("%d %b %Y").fillna("")
    df_grp["Plan_PO_Str"] = (
        tgl_plan_po.strftime("%d %b %Y")
        if pd.notna(tgl_plan_po)
        else "Belum ada Plan PO"
    )

    info_pr = pr_info_map.get(str(pr_num).strip(), {})
    jadwal_signs = df_grp.loc[df_grp["Sign_Input"] != "", "Sign_Input"]
    effective_sign = (
        jadwal_signs.iloc[0] if not jadwal_signs.empty else info_pr.get("sign", "")
    )

    df_grp["Sign_FAC"] = effective_sign
    df_grp["Is_FAC"] = _is_fac_sign(effective_sign)
    df_grp["Sumber_Jadwal"] = sumber_label
    df_grp["Header_PR"] = info_pr.get("header", "")
    df_grp["Status_PR"] = info_pr.get("status_pr", "")
    df_grp["Proses_Tender"] = info_pr.get("proses_tender", "")
    df_grp["Buyer"] = info_pr.get("buyer", "")
    df_grp["Status_BOQ"] = info_pr.get("status_boq", "")
    df_grp["Memo_DP3"] = info_pr.get("memo_dp3", "")
    df_grp["Plan_DT"] = info_pr.get("plan_dt", "")
    df_grp["Hari_PR"] = info_pr.get("hari_pr", "")
    df_grp["Keterangan_PR"] = info_pr.get("keterangan_pr", "")
    df_grp["Tgl_Plan_PO"] = tgl_plan_po
    df_grp["Tgl_Akhir_PO"] = tgl_akhir_po
    df_grp["Tgl_Real_PO"] = tgl_real_po
    df_grp["Tgl_Target_PO"] = tgl_target_po
    df_grp["Nomor_PO_Terbit"] = info_pr.get("no_po", "")
    df_grp["Nilai_PR_USD"] = info_pr.get("nilai_pr", "")
    df_grp["Nilai_PO_USD"] = info_pr.get("nilai_po", "")
    df_grp["Nilai_PR_Num"] = info_pr.get("nilai_pr_num", 0.0)
    df_grp["Nilai_PO_Num"] = info_pr.get("nilai_po_num", 0.0)
    processed_groups.append(df_grp)

  return (
      pd.concat(processed_groups, ignore_index=True)
      if processed_groups
      else pd.DataFrame()
  )


def hitung_progres_pr(df_pr_single: pd.DataFrame):
  grp_reset = df_pr_single.reset_index(drop=True)
  total_tahapan = len(grp_reset)
  if total_tahapan == 0:
    return 0, 0, 0.0
  last_valid_idx = grp_reset["Realisasi_Tgl"].last_valid_index()
  if last_valid_idx is None:
    return 0, total_tahapan, 0.0
  tahapan_tercapai = int(last_valid_idx) + 1
  return (
      tahapan_tercapai,
      total_tahapan,
      (tahapan_tercapai / total_tahapan) * 100.0,
  )


def _summarize_pr_schedule_metrics(grp_all: pd.DataFrame) -> dict:
  grp = grp_all.reset_index(drop=True)
  last_valid_idx = grp["Realisasi_Tgl"].last_valid_index()
  n_realized = int(grp["Realisasi_Tgl"].notna().sum())
  delays = (grp["Realisasi_Tgl"] - grp["Selesai"]).dt.days
  max_delay = float(delays.max()) if delays.notna().any() else 0.0
  has_sign_jd = bool(
      grp["Sign_FAC"].fillna("").astype(str).str.strip().ne("").any()
  )

  gr_mask = (
      grp["Deskripsi"]
      .str.lower()
      .str.contains(RE_GOODS_RECEIPT, regex=True, na=False)
  )
  gr_rows = grp[gr_mask]
  gr_done = bool(not gr_rows.empty and gr_rows["Realisasi_Tgl"].notna().any())
  tgl_gr = gr_rows["Selesai"].fillna(gr_rows["Plan"]).dropna()
  plan_gr_dt = tgl_gr.iloc[-1] if not tgl_gr.empty else pd.NaT

  start_after = int(last_valid_idx) + 1 if last_valid_idx is not None else 0
  after_rows = grp.iloc[start_after:]
  is_none_after = after_rows.get(
      "Realisasi_Is_None", pd.Series(False, index=after_rows.index)
  )
  pending_after = after_rows[
      after_rows["Realisasi_Tgl"].isna() & (~is_none_after)
  ]

  if not pending_after.empty:
    tahap_aktif = str(pending_after.iloc[0]["Deskripsi"]).strip()
  else:
    tahap_aktif = str(grp.iloc[-1]["Deskripsi"]).strip()

  missing_gaps = []
  if last_valid_idx is not None:
    prior_rows = grp.iloc[: int(last_valid_idx)]
    is_none_prior = prior_rows.get(
        "Realisasi_Is_None", pd.Series(False, index=prior_rows.index)
    )
    missing_gaps = [
        str(d).strip()
        for d, r_dt, is_none in zip(
            prior_rows["Deskripsi"], prior_rows["Realisasi_Tgl"], is_none_prior
        )
        if pd.isna(r_dt) and (not bool(is_none)) and str(d).strip()
    ]

  return {
      "n_realized": n_realized,
      "max_delay": max_delay,
      "has_sign_jd": has_sign_jd,
      "gr_done": gr_done,
      "plan_gr_dt": plan_gr_dt,
      "tahap_aktif": tahap_aktif,
      "missing_hist_stages": ", ".join(dict.fromkeys(missing_gaps)),
  }


def _evaluasi_10_aturan_pr(
    df_rm: pd.DataFrame, pr_progres_map: dict
) -> pd.DataFrame:
  """Pembobotan aktivitas mitigasi untuk prosentase kesiapan proses."""
  rows = []
  for _, r in df_rm.iterrows():
    pr_str = _clean_id_str(r.get("Nomor PR", ""))

    s1 = 1.0 if (pr_str != "" and re.fullmatch(r"\d+", pr_str)) else 0.0
    boq_low = _clean_text_str(r.get("Status_BOQ", "")).lower()
    s2 = 1.0 if boq_low == "done" else 0.0
    plan_dt_ok = _clean_text_str(r.get("Plan_DT", "")) != ""
    hari_pr_ok = _clean_text_str(r.get("Hari_PR", "")) != ""
    s3 = 1.0 if (plan_dt_ok and hari_pr_ok) else 0.0
    s4 = 1.0 if _clean_text_str(r.get("Memo_DP3", "")) != "" else 0.0
    s5 = 1.0 if _clean_text_str(r.get("Header_PR", "")) != "" else 0.0

    st_low = _clean_text_str(r.get("Status_PR", "")).lower()
    if "proses" in st_low:
      s6 = 1.0
    elif "hold" in st_low:
      s6 = 0.5
    elif "resend" in st_low:
      s6 = 0.25
    elif "cancel" in st_low:
      s6 = 0.0
    else:
      s6 = 0.0

    _, _, pct_tab2 = pr_progres_map.get(pr_str, (0, 0, 0.0))
    s7 = round(min(max(float(pct_tab2) / 100.0, 0.0), 1.0), 2)
    s8 = 1.0 if _clean_text_str(r.get("Buyer", "")) != "" else 0.0

    sign_up = _clean_text_str(r.get("Sign_Clean", "")).upper()
    if sign_up == "":
      s9 = 1.0
    elif "FAC" in sign_up:
      s9 = 0.5
    else:
      s9 = 1.0

    s10 = 1.0 if _clean_text_str(r.get("Nomor_PO_Terbit", "")) != "" else 0.0

    skor_total = s1 + s2 + s3 + s4 + s5 + s6 + s7 + s8 + s9 + s10
    pct_kesiapan = round((skor_total / 10.0) * 100.0, 1)

    rows.append({
        "R1_NoPR": s1,
        "R2_BOQ": s2,
        "R3_PlanDT_Hari": s3,
        "R4_MemoDP3": s4,
        "R5_Header": s5,
        "R6_Status": s6,
        "R7_Progres_Gantt": round(s7, 2),
        "R8_Buyer": s8,
        "R9_Sign": s9,
        "R10_NoPO": s10,
        "Skor_10_Aturan": round(skor_total, 2),
        "Pct_Kesiapan_Proses": pct_kesiapan,
    })

  return pd.DataFrame(rows, index=df_rm.index)


def _build_risk_matrix_df(
    df_source: pd.DataFrame,
    df_investasi: pd.DataFrame,
    ref_ts: pd.Timestamp,
    pr_progres_map: dict,
) -> pd.DataFrame:
  if df_source is None or df_source.empty:
    return pd.DataFrame()

  pr_base = df_source.drop_duplicates(subset=["Nomor PR"], keep="first").copy()
  metrics_rows = [
      {"Nomor PR": pr_key, **_summarize_pr_schedule_metrics(grp_all)}
      for pr_key, grp_all in df_source.groupby("Nomor PR", sort=False)
  ]
  jadwal_grp = pd.DataFrame(metrics_rows)

  if df_investasi is not None and not df_investasi.empty:
    ma_valid = df_investasi[df_investasi["Sub Total PR (USD)"] > 0]
    ma_map = (
        ma_valid.groupby("Nomor PR")["Mata Anggaran"]
        .agg(lambda s: ", ".join(dict.fromkeys(s)))
        .to_dict()
    )
  else:
    ma_map = {}

  df_rm = pr_base.merge(jadwal_grp, on="Nomor PR", how="left")
  df_rm["Nilai_PR_Num"] = pd.to_numeric(
      df_rm["Nilai_PR_Num"], errors="coerce"
  ).fillna(0.0)
  df_rm["Nilai_PO_Num"] = pd.to_numeric(
      df_rm["Nilai_PO_Num"], errors="coerce"
  ).fillna(0.0)
  df_rm["max_delay"] = pd.to_numeric(
      df_rm["max_delay"], errors="coerce"
  ).fillna(0.0)
  df_rm["n_realized"] = df_rm["n_realized"].fillna(0).astype(int)
  df_rm["gr_done"] = df_rm["gr_done"].fillna(False).astype(bool)
  df_rm["tahap_aktif"] = df_rm["tahap_aktif"].fillna("V_Goods Receipt")
  df_rm["missing_hist_stages"] = df_rm["missing_hist_stages"].fillna("")
  df_rm["Sign_Clean"] = (
      df_rm["Sign_FAC"].fillna("").astype(str).str.strip().str.upper()
  )
  df_rm["Mata_Anggaran"] = df_rm["Nomor PR"].map(ma_map).fillna("-")

  tgl_gr_ser = pd.to_datetime(df_rm["plan_gr_dt"], errors="coerce")
  df_rm["Plan_GR_Tgl"] = tgl_gr_ser
  sisa_hari = (tgl_gr_ser - ref_ts).dt.days.fillna(365)
  df_rm["Sisa_Hari_GR"] = sisa_hari

  impact_bins = [-np.inf, 200_000.0, 400_000.0, 800_000.0, 1_000_000.0, np.inf]
  df_rm["Impact"] = pd.cut(
      df_rm["Nilai_PR_Num"],
      bins=impact_bins,
      labels=[1, 2, 3, 4, 5],
      right=True,
      include_lowest=True,
  ).astype(int)

  st_low = df_rm["Status_PR"].fillna("").astype(str).str.strip().str.lower()
  pt_low = df_rm["Proses_Tender"].fillna("").astype(str).str.strip().str.lower()
  has_gaps = df_rm["missing_hist_stages"].str.strip().ne("")
  gr_clean_done = df_rm["gr_done"] & (~has_gaps)
  gr_with_gaps = df_rm["gr_done"] & has_gaps
  has_po_issued = (
      df_rm["Nomor_PO_Terbit"].fillna("").astype(str).str.strip().ne("")
  ) | (df_rm["Nilai_PO_Num"] > 0)

  is_fac_origin = (
      df_rm["Sign_Clean"].str.startswith("FAC")
      | df_rm["has_sign_jd"].fillna(False)
  ) & (df_rm["Sumber_Jadwal"] == "utama")

  is_level_5 = st_low.str.contains("hold") | is_fac_origin
  is_level_4 = (
      pt_low.str.contains("re tender")
      | st_low.str.contains("resend")
      | (df_rm["max_delay"] > 30)
      | (sisa_hari < 90)
  )

  lh = np.select(
      [
          gr_clean_done,
          gr_with_gaps,
          is_level_5,
          is_level_4,
          has_po_issued,
          (df_rm["max_delay"] > 0)
          | pt_low.str.contains("evtek|re oe|negosiasi|pratender"),
          (sisa_hari > 240) & (df_rm["max_delay"] <= 0),
      ],
      [1, 2, 5, 4, 2, 3, 1],
      default=2,
  )

  mask_impact5_open = (df_rm["Impact"] == 5) & (~df_rm["gr_done"])
  lh = np.where(mask_impact5_open, np.maximum(lh, 3), lh)

  df_rm["Likelihood"] = lh.astype(int)
  df_rm["Risk_Score"] = df_rm["Impact"] * df_rm["Likelihood"]

  df_rules = _evaluasi_10_aturan_pr(df_rm, pr_progres_map)
  df_rm = pd.concat([df_rm, df_rules], axis=1)

  df_rm["Zona"] = np.where(
      df_rm["Risk_Score"] >= 15,
      "High (Merah)",
      np.where(df_rm["Risk_Score"] >= 8, "Medium (Kuning)", "Low (Hijau)"),
  )

  df_rm["Rekomendasi"] = [
      compose_stage_recommendation(
          stage_desc=tahap,
          risk_score=skor,
          status_pr=st_val,
          proses_tender=pt_val,
          sign_fac=sign_val,
          sumber_jadwal=sumber_val,
          max_delay=delay_val,
          sisa_hari=sisa_val,
          gr_done=gr_flag,
          missing_hist_stages=gaps_str,
          impact_level=imp_val,
      )
      for tahap, skor, st_val, pt_val, sign_val, sumber_val, delay_val, sisa_val, gr_flag, gaps_str, imp_val in zip(
          df_rm["tahap_aktif"],
          df_rm["Risk_Score"],
          df_rm["Status_PR"],
          df_rm["Proses_Tender"],
          df_rm["Sign_Clean"],
          df_rm["Sumber_Jadwal"],
          df_rm["max_delay"],
          df_rm["Sisa_Hari_GR"],
          df_rm["gr_done"],
          df_rm["missing_hist_stages"],
          df_rm["Impact"],
      )
  ]
  return df_rm


@st.cache_data(show_spinner=False)
def _load_schedule_from_bytes(file_bytes: bytes, ref_date_str: str):
  bio = io.BytesIO(file_bytes)
  xls = pd.ExcelFile(bio)
  if len(xls.sheet_names) > MAX_EXCEL_SHEETS:
    raise ValueError(
        f"Jumlah sheet ({len(xls.sheet_names)}) melebihi batas maksimal {MAX_EXCEL_SHEETS} sheet."
    )

  sheet_lookup = {s.strip().lower(): s for s in xls.sheet_names}
  jadwal_sheet = sheet_lookup.get("jadwal", xls.sheet_names[0])
  pr_sheet = sheet_lookup.get("nomor pr")
  jadwal_adj_sheet = sheet_lookup.get("jadwal penyesuaian")
  pr_adj_sheet = sheet_lookup.get("nomor pr penyesuaian")
  investasi_sheet = sheet_lookup.get("list investasi") or next(
      (s for s in xls.sheet_names if "investasi" in s.strip().lower()), None
  )

  pr_info_utama = _parse_pr_info_sheet(xls, pr_sheet)
  pr_info_adj = _parse_pr_info_sheet(xls, pr_adj_sheet)

  df_utama = _process_jadwal_sheet(
      xls, jadwal_sheet, pr_info_utama, "utama", fallback_date=ref_date_str
  )
  df_adj = _process_jadwal_sheet(
      xls,
      jadwal_adj_sheet,
      pr_info_adj,
      "penyesuaian",
      fallback_date=ref_date_str,
  )
  df_investasi = _parse_list_investasi_sheet(xls, investasi_sheet)

  if not df_utama.empty and not df_adj.empty:
    fac_rows = df_utama[df_utama["Is_FAC"]].drop_duplicates(
        subset=["Nomor PR"]
    )
    fac_header_map = {
        str(r["Sign_FAC"]).strip().upper(): str(r["Header_PR"]).strip()
        for _, r in fac_rows.iterrows()
        if str(r["Sign_FAC"]).strip() and str(r["Header_PR"]).strip()
    }
    if fac_header_map:
      empty_hdr = df_adj["Header_PR"].str.strip() == ""
      mapped_hdr = (
          df_adj["Sign_FAC"].str.strip().str.upper().map(fac_header_map)
      )
      df_adj.loc[empty_hdr & mapped_hdr.notna(), "Header_PR"] = mapped_hdr[
          empty_hdr & mapped_hdr.notna()
      ]

  df_combined = (
      pd.concat([df_utama, df_adj], ignore_index=True)
      if not df_adj.empty
      else df_utama.copy()
  )

  df_utama_sign_clean = (
      df_utama["Sign_FAC"].fillna("").astype(str).str.strip().str.upper()
  )
  fac_code_set = set(
      df_utama_sign_clean[df_utama_sign_clean.str.match(RE_FAC_CODE)]
  )
  fac_pr_set = set(
      df_utama.loc[df_utama_sign_clean.isin(fac_code_set), "Nomor PR"]
  )
  has_fac = bool(fac_code_set) and bool(fac_pr_set)

  if has_fac and not df_adj.empty:
    df_utama_non_fac = df_utama[~df_utama["Nomor PR"].isin(fac_pr_set)]
    df_adj_sign_clean = (
        df_adj["Sign_FAC"].fillna("").astype(str).str.strip().str.upper()
    )
    df_adj_matched = df_adj[df_adj_sign_clean.isin(fac_code_set)].copy()
    df_active_merged = pd.concat(
        [df_utama_non_fac, df_adj_matched], ignore_index=True
    )
  else:
    df_adj_matched = pd.DataFrame(columns=df_utama.columns)
    df_active_merged = df_utama.copy()

  pr_progres_map = {}
  created_pr_count = pr_terbit_po_count = pr_adj_terbit_po_count = drafted_pr_count = 0
  created_progres_sum = total_pr_created = total_po_created = (
      total_pr_drafted
  ) = 0.0

  for pr_key, grp_all in df_utama.groupby("Nomor PR", sort=False):
    grp_reset = grp_all.reset_index(drop=True)
    t_capai, t_total, pct_single = hitung_progres_pr(grp_reset)
    pr_progres_map[pr_key] = (t_capai, t_total, pct_single)

    first_row = grp_reset.iloc[0]
    n_pr = float(first_row.get("Nilai_PR_Num", 0.0) or 0.0)
    n_po = float(first_row.get("Nilai_PO_Num", 0.0) or 0.0)
    has_po = bool(str(first_row.get("Nomor_PO_Terbit", "")).strip())

    if str(pr_key).strip().isdigit():
      created_pr_count += 1
      created_progres_sum += pct_single
      total_pr_created += n_pr
      if has_po:
        pr_terbit_po_count += 1
        total_po_created += n_po
    else:
      drafted_pr_count += 1
      total_pr_drafted += n_pr

  if not df_adj.empty:
    for pr_key_adj, grp_adj in df_adj.groupby("Nomor PR", sort=False):
      grp_adj_reset = grp_adj.reset_index(drop=True)
      pr_progres_map[pr_key_adj] = hitung_progres_pr(grp_adj_reset)
      first_row_adj = grp_adj_reset.iloc[0]
      has_po_adj = bool(str(first_row_adj.get("Nomor_PO_Terbit", "")).strip())
      if str(pr_key_adj).strip().isdigit() and has_po_adj:
        pr_adj_terbit_po_count += 1

  resume_stats = {
      "created_pr_count": created_pr_count,
      "overall_progres_created_pct": (
          created_progres_sum / created_pr_count
          if created_pr_count > 0
          else 0.0
      ),
      "pr_terbit_po_count": pr_terbit_po_count,
      "pr_adj_terbit_po_count": pr_adj_terbit_po_count,
      "total_pr_created": total_pr_created,
      "total_po_created": total_po_created,
      "drafted_pr_count": drafted_pr_count,
      "total_pr_drafted": total_pr_drafted,
  }

  df_prio = (
      df_combined.drop_duplicates(subset=["Nomor PR"], keep="first")
      .sort_values("Nilai_PR_Num", ascending=False)
      .reset_index(drop=True)
  )
  total_prio = float(df_prio["Nilai_PR_Num"].sum())
  if total_prio > 0 and not df_prio.empty:
    df_prio["Peringkat"] = range(1, len(df_prio) + 1)
    kontribusi = (df_prio["Nilai_PR_Num"] / total_prio) * 100.0
    kumulatif = kontribusi.cumsum()
    df_prio_tbl = pd.DataFrame({
        "Peringkat": df_prio["Peringkat"],
        "Nomor PR": df_prio["Nomor PR"],
        "Header": df_prio["Header_PR"],
        "Nilai PR (USD)": df_prio["Nilai_PR_Num"].apply(_format_usd),
        "Kontribusi (%)": kontribusi.map(lambda x: f"{x:.2f}%"),
        "Kumulatif (%)": kumulatif.map(lambda x: f"{x:.2f}%"),
    })
  else:
    df_prio_tbl = pd.DataFrame()

  ref_ts = pd.to_datetime(ref_date_str)
  df_risk_matrix = _build_risk_matrix_df(
      df_active_merged, df_investasi, ref_ts, pr_progres_map
  )

  fac_bundle = {
      "has_fac": has_fac,
      "fac_code_set": fac_code_set,
      "fac_pr_set": fac_pr_set,
      "df_adj_matched": df_adj_matched,
      "df_active_merged": df_active_merged,
  }

  pr_header_map = {
      k: v["header"]
      for k, v in {**pr_info_utama, **pr_info_adj}.items()
      if v.get("header")
  }

  if not df_investasi.empty and "Purpose" in df_investasi.columns:
    purp_clean = df_investasi["Purpose"].fillna("").astype(str).str.strip()
    df_purp_valid = df_investasi[
        purp_clean.ne("") & purp_clean.str.lower().ne("tidak terdefinisi")
    ]
    po_purpose_map = (
        df_purp_valid.groupby("Nomor PR")["Purpose"]
        .agg(
            lambda s: ", ".join(
                dict.fromkeys(str(x).strip() for x in s if str(x).strip())
            )
        )
        .to_dict()
    )
  else:
    po_purpose_map = {}

  daftar_pr = sorted(
      (
          p
          for p in df_combined["Nomor PR"].unique()
          if str(p).strip() not in ("", "0")
      ),
      key=_natural_sort_key,
  )
  daftar_header = sorted(
      (
          h
          for h in df_combined["Header_PR"].unique()
          if str(h).strip() != ""
      ),
      key=_natural_sort_key,
  )
  df_pr_hdr_pairs = df_combined[["Nomor PR", "Header_PR"]].drop_duplicates(
      subset=["Nomor PR"], keep="first"
  )
  pr_to_header_tab3 = {
      str(p).strip(): str(h).strip()
      for p, h in zip(
          df_pr_hdr_pairs["Nomor PR"], df_pr_hdr_pairs["Header_PR"]
      )
      if str(p).strip() not in ("", "0")
  }
  header_to_prs_tab3 = {
      h: sorted(
          (
              p
              for p in grp["Nomor PR"].unique()
              if str(p).strip() not in ("", "0")
          ),
          key=_natural_sort_key,
      )
      for h, grp in df_pr_hdr_pairs.groupby("Header_PR", sort=False)
      if str(h).strip() != ""
  }

  tab3_nav_bundle = {
      "daftar_pr": daftar_pr,
      "daftar_header": daftar_header,
      "pr_to_header": pr_to_header_tab3,
      "header_to_prs": header_to_prs_tab3,
  }

  return (
      df_utama,
      df_adj,
      df_combined,
      df_investasi,
      pr_progres_map,
      resume_stats,
      df_prio_tbl,
      df_risk_matrix,
      fac_bundle,
      pr_header_map,
      po_purpose_map,
      tab3_nav_bundle,
  )


def load_schedule_data(uploaded_file, ref_date_str: str):
  _validate_excel_upload(uploaded_file)
  uploaded_file.seek(0)
  file_bytes = uploaded_file.read()
  uploaded_file.seek(0)
  return _load_schedule_from_bytes(file_bytes, ref_date_str)


# ===========================================================================
# SIDEBAR: UPLOAD & FILTER PR
# ===========================================================================
with st.sidebar:
  st.header("📂 Data Source")
  st.caption("Asset Management")
  if st.session_state.user_name:
    st.caption(f"👤 User: **{st.session_state.user_name}**")

    sisa_sesi_menit = max(
        1,
        int(
            (SESSION_TIMEOUT_SECONDS - (time.time() - st.session_state.login_at))
            // 60
        ),
    )
    st.caption(f"⏱️ Sisa sesi: ~{sisa_sesi_menit} menit")

  uploaded_file = st.file_uploader(
      f"Upload File Excel - Jadwal (Maks. {MAX_EXCEL_SIZE_MB} MB)",
      type=["xlsx", "xls"],
      key=f"excel_uploader_{st.session_state.uploader_key}",
  )
  if uploaded_file is not None:
    if st.button("🧹 Bersihkan Data Unggahan", use_container_width=True):
      _kirim_log_sheet(
          event="CLEAR_UPLOAD",
          status="OK",
          nama_file=uploaded_file.name,
          ukuran_kb=uploaded_file.size / 1024,
          keterangan="Data unggahan dibersihkan oleh user",
      )
      _clear_uploaded_data()
      st.rerun()

  st.divider()
  if st.button("🚪 Kunci / Logout PIN", use_container_width=True):
    _logout_session()
    st.rerun()

if uploaded_file is not None:
  try:
    hari_ini = pd.Timestamp.now(tz=TZ_WIB).tz_localize(None).normalize()
    (
        df_all,
        df_adj_all,
        df_combined_view,
        df_investasi,
        pr_progres_map,
        resume_stats,
        df_prio_tbl,
        df_risk_matrix,
        fac_bundle,
        pr_header_map,
        po_purpose_map,
        tab3_nav_bundle,
    ) = load_schedule_data(uploaded_file, hari_ini.strftime("%Y-%m-%d"))

    daftar_pr_nav = tab3_nav_bundle["daftar_pr"]
    daftar_header_nav = tab3_nav_bundle["daftar_header"]
    pr_to_header_tab3 = tab3_nav_bundle["pr_to_header"]
    header_to_prs_tab3 = tab3_nav_bundle["header_to_prs"]

    daftar_pr = sorted(
        (
            p
            for p in df_combined_view["Nomor PR"].unique()
            if str(p).strip() not in ("", "0")
        ),
        key=_natural_sort_key,
    )
    _kirim_log_sheet(
        event="UPLOAD_EXCEL",
        status="BERHASIL",
        nama_file=uploaded_file.name,
        ukuran_kb=uploaded_file.size / 1024,
        jumlah_pr=len(daftar_pr),
        keterangan=f"Berhasil memuat {len(daftar_pr)} Nomor PR",
        dedup_key=(
            f"upload:{st.session_state.uploader_key}:{uploaded_file.name}:{uploaded_file.size}"
        ),
    )

    selected_pr = st.sidebar.multiselect(
        "Pilih Nomor PR:",
        options=daftar_pr,
        default=daftar_pr[:1] if daftar_pr else [],
        key="multiselect_nomor_pr",
    )

    if selected_pr:
      pr_joined = ", ".join(selected_pr[:15])
      if len(selected_pr) > 15:
        pr_joined += f" (+{len(selected_pr) - 15} PR lainnya)"
      _kirim_log_sheet(
          event="FILTER_PR",
          status="OK",
          nama_file=uploaded_file.name,
          ukuran_kb=uploaded_file.size / 1024,
          jumlah_pr=len(selected_pr),
          daftar_pr=pr_joined,
          keterangan="Memilih filter Nomor PR",
          dedup_key=(
              f"filter:{st.session_state.uploader_key}:{uploaded_file.name}:{','.join(selected_pr)}"
          ),
      )

      df_filtered = df_combined_view[
          df_combined_view["Nomor PR"].isin(selected_pr)
      ].copy()

      (
          tab_mata_anggaran,
          tab_risk_matriks,
          tab_aktivitas,
          tab_gr_kurva,
          tab_analisis,
          tab_tabel,
      ) = st.tabs([
          "Mata Anggaran",
          "Risk Matriks",
          "Jadwal Aktivitas",
          "Plan vs Realisasi Goods Receipt",
          "Analisa Proses",
          "Tabel Prioritas dan Jadwal",
      ])

      # =======================================================================
      # TAB 1: MATA ANGGARAN / LIST INVESTASI
      # =======================================================================
      with tab_mata_anggaran:
        st.markdown("### Mata Anggaran")

        if df_investasi.empty:
          st.info(
              "Data sheet 'List Investasi' tidak ditemukan atau belum terisi."
          )
        else:
          opsi_daftar = {
              "Daftar Mata Anggaran": "Mata Anggaran",
              "Daftar Fungsi": "Fungsi",
              "Daftar Purpose": "Purpose",
          }

          col_opt, col_cb = st.columns([2, 1])
          pilihan_daftar = col_opt.radio(
              "Pilih Daftar Data:",
              options=list(opsi_daftar.keys()),
              horizontal=True,
              key="radio_pilihan_list_investasi",
          )
          filter_ma_sidebar = col_cb.checkbox(
              "Filter sesuai Nomor PR yang dipilih di sidebar",
              value=False,
              key="cb_filter_ma_sidebar",
          )

          dim_col = opsi_daftar[pilihan_daftar]
          total_col = "Total Nilai PR (USD)"

          df_inv_filtered = (
              df_investasi[df_investasi["Nomor PR"].isin(selected_pr)]
              if filter_ma_sidebar
              else df_investasi
          )

          df_piv_view, cat_cols = _build_investasi_pivot(
              df_inv_filtered, dim_col, total_col
          )

          if df_piv_view.empty or not cat_cols:
            st.warning(
                "Nomor PR yang dipilih di sidebar tidak ditemukan pada sheet"
                " List Investasi."
            )
          else:
            total_inv_usd = float(df_piv_view[total_col].sum())
            col_sums = df_piv_view[cat_cols].sum().sort_values(ascending=False)

            m1, m2, m3 = st.columns(3, border=True)
            m1.metric(
                total_col,
                f"USD {total_inv_usd:,.2f}",
            )
            m2.metric("Jumlah Nomor PR Tercatat", f"{len(df_piv_view)} PR")
            m3.metric(f"Jumlah {dim_col}", f"{len(cat_cols)}")

            df_bar = (
                col_sums[col_sums > 0]
                .reset_index()
                .rename(columns={"index": dim_col, 0: total_col})
                .sort_values(total_col, ascending=False)
                .reset_index(drop=True)
            )
            if not df_bar.empty:
              if dim_col == "Purpose":
                df_bar["Purpose_Asli"] = df_bar[dim_col]
                df_bar["Label_Sumbu_X"] = df_bar[dim_col].apply(
                    _format_purpose_axis_label
                )
                df_bar["Warna_Batang"] = df_bar[dim_col].apply(
                    _get_purpose_bar_color
                )

                df_bar_plot = (
                    df_bar.groupby("Label_Sumbu_X", sort=False, as_index=False)
                    .agg(
                        **{
                            total_col: (total_col, "sum"),
                            "Warna_Batang": ("Warna_Batang", "first"),
                            "Purpose_Asli": (
                                "Purpose_Asli",
                                lambda s: ", ".join(dict.fromkeys(s)),
                            ),
                        }
                    )
                    .sort_values(total_col, ascending=False)
                    .reset_index(drop=True)
                )

                fig_inv = px.bar(
                    df_bar_plot,
                    x="Label_Sumbu_X",
                    y=total_col,
                    text=df_bar_plot[total_col].map(lambda v: f"{v:,.0f}"),
                    title=f"{total_col} berdasarkan {dim_col}",
                    labels={"Label_Sumbu_X": "Purpose"},
                )
                max_inv_val = max(float(df_bar_plot[total_col].max()), 1.0)
                fig_inv.update_traces(
                    marker_color=df_bar_plot["Warna_Batang"].tolist(),
                    textposition="outside",
                    customdata=df_bar_plot[["Purpose_Asli"]].to_numpy(),
                    hovertemplate=(
                        "<b>Kode Purpose:</b> %{x}<br>"
                        "<b>Purpose:</b> %{customdata[0]}<br>"
                        f"<b>{total_col}:</b> USD %{{y:,.2f}}"
                        "<extra></extra>"
                    ),
                )
                fig_inv.update_xaxes(
                    type="category",
                    categoryorder="array",
                    categoryarray=df_bar_plot["Label_Sumbu_X"].tolist(),
                    showgrid=False,
                    tickangle=-35,
                )
              else:
                fig_inv = px.bar(
                    df_bar,
                    x=dim_col,
                    y=total_col,
                    text=df_bar[total_col].map(lambda v: f"{v:,.0f}"),
                    title=f"{total_col} berdasarkan {dim_col}",
                )
                max_inv_val = max(float(df_bar[total_col].max()), 1.0)
                fig_inv.update_traces(
                    marker_color="#2563eb",
                    textposition="outside",
                    hovertemplate=(
                        f"<b>{dim_col}:</b> %{{x}}<br>"
                        f"<b>{total_col}:</b> USD %{{y:,.2f}}"
                        "<extra></extra>"
                    ),
                )
                fig_inv.update_xaxes(
                    type="category",
                    categoryorder="array",
                    categoryarray=df_bar[dim_col].tolist(),
                    showgrid=False,
                    tickangle=-25,
                )

              fig_inv.update_layout(
                  plot_bgcolor="white",
                  yaxis=dict(
                      tickprefix="USD ",
                      tickformat=",.0f",
                      showgrid=True,
                      gridcolor="#e2e8f0",
                      range=[0, max_inv_val * 1.15],
                  ),
                  margin=dict(t=50, b=70),
              )
              st.plotly_chart(
                  fig_inv,
                  use_container_width=True,
                  key=f"chart_list_investasi_{dim_col}",
              )

            st.subheader(pilihan_daftar)
            display_cols = ["Nomor PR"] + cat_cols + [total_col]
            df_tbl = df_piv_view[display_cols].copy()

            total_row_dict = {"Nomor PR": f"Total {dim_col}"}
            for c in cat_cols + [total_col]:
              val_sum = float(df_tbl[c].sum())
              total_row_dict[c] = _format_usd(val_sum) if val_sum > 0 else "-"
              df_tbl[c] = df_tbl[c].apply(
                  lambda v: _format_usd(v) if v > 0 else "-"
              )

            df_tbl = df_tbl.reset_index(drop=True)
            df_tbl.index = range(1, len(df_tbl) + 1)
            df_tbl_final = pd.concat(
                [df_tbl, pd.DataFrame([total_row_dict], index=["Total"])]
            )

            st.dataframe(
                df_tbl_final,
                use_container_width=True,
                key=f"tabel_list_investasi_{dim_col}",
            )

            st.subheader(f"Rincian {pilihan_daftar}")
            expand_state_key = f"expand_all_inv_{dim_col}"
            if expand_state_key not in st.session_state:
              st.session_state[expand_state_key] = False

            col_b1, col_b2, _ = st.columns([1, 1, 5])
            if col_b1.button(
                "Buka Semua",
                key=f"btn_expand_all_{dim_col}",
                use_container_width=True,
            ):
              st.session_state[expand_state_key] = True
            if col_b2.button(
                "Tutup Semua",
                key=f"btn_collapse_all_{dim_col}",
                use_container_width=True,
            ):
              st.session_state[expand_state_key] = False

            _render_investasi_expanders(
                df_inv_filtered,
                dim_col,
                pr_header_map,
                expand_all=st.session_state[expand_state_key],
            )

      # =======================================================================
      # TAB 2: RISK MATRIKS & REKOMENDASI KEPUTUSAN
      # =======================================================================
      with tab_risk_matriks:
        st.markdown(
            "### Risk Matriks Eksposur Nilai PR & Rekomendasi Keputusan"
        )

        if df_risk_matrix.empty:
          st.info("Data PR & Jadwal belum tersedia untuk menyusun Risk Matriks.")
        else:
          total_pr_rm = float(df_risk_matrix["Nilai_PR_Num"].sum())
          if total_pr_rm > 0:
            w_avg_kesiapan = float(
                (
                    df_risk_matrix["Pct_Kesiapan_Proses"]
                    * df_risk_matrix["Nilai_PR_Num"]
                ).sum()
                / total_pr_rm
            )
          else:
            w_avg_kesiapan = float(df_risk_matrix["Pct_Kesiapan_Proses"].mean())

          high_df = df_risk_matrix[df_risk_matrix["Zona"] == "High (Merah)"]
          k1, k2, k3 = st.columns(3, border=True)
          k1.metric(
              "Eksposur Risiko Tinggi (Merah)",
              f"USD {high_df['Nilai_PR_Num'].sum():,.0f}",
              f"{len(high_df)} PR",
          )
          k2.metric(
              "Prosentase **Jumlah Item PR** Siap Proses",
              f"{df_risk_matrix['Pct_Kesiapan_Proses'].mean():.1f}%",
          )
          k3.metric(
              "Prosentase **Nilai PR (USD)** Siap Proses",
              f"{w_avg_kesiapan:.1f}%",
          )

          y_levels, x_levels = [1, 2, 3, 4, 5], [1, 2, 3, 4, 5]
          piv_val = (
              df_risk_matrix.pivot_table(
                  index="Likelihood",
                  columns="Impact",
                  values="Nilai_PR_Num",
                  aggfunc="sum",
                  fill_value=0.0,
              )
              .reindex(index=y_levels, columns=x_levels, fill_value=0.0)
          )
          piv_cnt = (
              df_risk_matrix.pivot_table(
                  index="Likelihood",
                  columns="Impact",
                  values="Nomor PR",
                  aggfunc="count",
                  fill_value=0,
              )
              .reindex(index=y_levels, columns=x_levels, fill_value=0)
          )
          piv_pr = (
              df_risk_matrix.assign(
                  _pr_clean=df_risk_matrix["Nomor PR"].astype(str).str.strip()
              )
              .groupby(["Likelihood", "Impact"])["_pr_clean"]
              .apply(lambda s: ", ".join(dict.fromkeys(x for x in s if x)))
              .unstack(fill_value="-")
              .reindex(index=y_levels, columns=x_levels, fill_value="-")
          )

          custom_hover_data = [
              [piv_pr.loc[l, i] for i in x_levels] for l in y_levels
          ]

          fig_rm = go.Figure(
              data=go.Heatmap(
                  z=[[l * i for i in x_levels] for l in y_levels],
                  x=[
                      "Impact 1<br>(≤ $200k)",
                      "Impact 2<br>($200k–$400k)",
                      "Impact 3<br>($400k–$800k)",
                      "Impact 4<br>($800k–$1M)",
                      "Impact 5<br>(> $1M)",
                  ],
                  y=[f"Likelihood {l}" for l in y_levels],
                  text=[
                      [
                          f"Skor {l*i}<br><b>USD {piv_val.loc[l, i]:,.0f}</b><br>({piv_cnt.loc[l, i]} PR)"
                          if piv_cnt.loc[l, i] > 0
                          else "Tidak ada PR"
                          for i in x_levels
                      ]
                      for l in y_levels
                  ],
                  texttemplate="%{text}",
                  textfont=dict(size=11, color="#0f172a"),
                  customdata=custom_hover_data,
                  colorscale=[
                      [0.0, "#bbf7d0"],
                      [0.27, "#bbf7d0"],
                      [0.28, "#fef08a"],
                      [0.56, "#fef08a"],
                      [0.57, "#fecaca"],
                      [1.0, "#ff3c3c"],
                  ],
                  zmin=1,
                  zmax=25,
                  showscale=False,
                  xgap=3,
                  ygap=3,
                  hovertemplate=(
                      "<b>Nomor PR:</b> %{customdata}<extra></extra>"
                  ),
              )
          )
          fig_rm.update_layout(
              xaxis_title="Dampak Nilai PR (Impact 1–5)",
              yaxis_title="Kemungkinan Gagal / Terlambat GR (Likelihood 1–5)",
              plot_bgcolor="white",
              height=450,
              margin=dict(t=30, b=50),
          )
          st.plotly_chart(
              fig_rm, use_container_width=True, key="chart_risk_matrix_tab6"
          )

          col_f1, col_f2 = st.columns([1, 2])
          zona_opt = ["Semua", "High (Merah)", "Medium (Kuning)", "Low (Hijau)"]
          zona_pilih = col_f1.selectbox(
              "Filter Zona Risiko", zona_opt, index=0, key="rm_zona_filter"
          )
          filter_rm_sidebar = col_f2.checkbox(
              "Tampilkan tabel rekomendasi hanya untuk Nomor PR yang dipilih di sidebar",
              value=False,
              key="cb_rm_sidebar",
          )

          df_rm_view = df_risk_matrix.copy()
          if zona_pilih != "Semua":
            df_rm_view = df_rm_view[df_rm_view["Zona"] == zona_pilih]
          if filter_rm_sidebar:
            df_rm_view = df_rm_view[df_rm_view["Nomor PR"].isin(selected_pr)]

          st.subheader("Rekomendasi Tindakan & Prosentase Kesiapan Proses")
          if df_rm_view.empty:
            st.info("Tidak ada Nomor PR pada kombinasi filter yang dipilih.")
          else:
            df_rm_sorted = df_rm_view.sort_values(
                ["Risk_Score", "Nilai_PR_Num"], ascending=[False, False]
            ).reset_index(drop=True)

            tbl_rm = pd.DataFrame({
                "Nomor PR": df_rm_sorted["Nomor PR"],
                "Header": df_rm_sorted["Header_PR"],
                "Mata Anggaran": df_rm_sorted["Mata_Anggaran"],
                "Nilai PR": df_rm_sorted["Nilai_PR_Num"].apply(_format_usd),
                "Tahap Aktif": df_rm_sorted["tahap_aktif"],
                "Status": df_rm_sorted["Status_PR"].replace("", "-"),
                "Proses Tender": df_rm_sorted["Proses_Tender"].replace("", "-"),
                "Impact": df_rm_sorted["Impact"],
                "Likelihood": df_rm_sorted["Likelihood"],
                "Skor Risiko": df_rm_sorted["Risk_Score"],
                "Prosentase Kesiapan Proses": df_rm_sorted["Pct_Kesiapan_Proses"].map(
                    lambda p: f"{p:.1f}%"
                ),
                "Zona Risiko": df_rm_sorted["Zona"],
                "Rekomendasi Tindakan": df_rm_sorted["Rekomendasi"],
            })
            st.dataframe(
                tbl_rm,
                use_container_width=True,
                hide_index=True,
                key="tabel_risk_matrix_tab6",
            )

            with st.expander(
                "Rincian Skor 10 Aturan per Nomor PR",
                expanded=False,
            ):
              tbl_rincian = pd.DataFrame({
                  "Nomor PR": df_rm_sorted["Nomor PR"],
                  "1. No PR": df_rm_sorted["R1_NoPR"],
                  "2. BOQ": df_rm_sorted["R2_BOQ"],
                  "3. Plan DT & Hari": df_rm_sorted["R3_PlanDT_Hari"],
                  "4. Memo DP3": df_rm_sorted["R4_MemoDP3"],
                  "5. Header": df_rm_sorted["R5_Header"],
                  "6. Status": df_rm_sorted["R6_Status"],
                  "7. Progres Gantt": df_rm_sorted["R7_Progres_Gantt"],
                  "8. Buyer": df_rm_sorted["R8_Buyer"],
                  "9. Sign": df_rm_sorted["R9_Sign"],
                  "10. No PO": df_rm_sorted["R10_NoPO"],
                  "Total Skor (Maks 10)": df_rm_sorted["Skor_10_Aturan"],
                  "Prosentase Kesiapan Proses (%)": df_rm_sorted["Pct_Kesiapan_Proses"],
              })
              st.dataframe(
                  tbl_rincian,
                  use_container_width=True,
                  hide_index=True,
                  key="tabel_rincian_10_aturan_tab6",
              )

      # =======================================================================
      # TAB 3: JADWAL AKTIVITAS (2 SELECTBOX SINKRON KANAN-KIRI, GANTT & RINGKASAN)
      # =======================================================================
      with tab_aktivitas:
        st.markdown("### Gantt Chart Proses Pra Tender - Goods Receipt")

        @st.fragment
        def _render_tab3_fragment():
          pr_state_key = "tab3_selected_pr"
          hdr_state_key = "tab3_selected_header"

          if st.session_state.get(pr_state_key, "") not in ([""] + daftar_pr_nav):
            st.session_state[pr_state_key] = ""
          if st.session_state.get(hdr_state_key, "") not in (
              [""] + daftar_header_nav
          ):
            st.session_state[hdr_state_key] = ""

          def _on_pr_change_tab3():
            pr_val = st.session_state.get(pr_state_key, "")
            if pr_val:
              mapped_hdr = pr_to_header_tab3.get(pr_val, "")
              st.session_state[hdr_state_key] = (
                  mapped_hdr if mapped_hdr in daftar_header_nav else ""
              )
            else:
              st.session_state[hdr_state_key] = ""

          def _on_header_change_tab3():
            hdr_val = st.session_state.get(hdr_state_key, "")
            if hdr_val:
              prs_in_hdr = header_to_prs_tab3.get(hdr_val, [])
              if st.session_state.get(pr_state_key, "") not in prs_in_hdr:
                st.session_state[pr_state_key] = (
                    prs_in_hdr[0] if prs_in_hdr else ""
                )
            else:
              st.session_state[pr_state_key] = ""

          col_sb1, col_sb2 = st.columns(2)
          selected_pr_tab3 = col_sb1.selectbox(
              " ",
              options=[""] + daftar_pr_nav,
              key=pr_state_key,
              on_change=_on_pr_change_tab3,
              label_visibility="collapsed",
              format_func=lambda x: (
                  "— Semua Nomor PR —" if x == "" else str(x)
              ),
          )
          selected_header_tab3 = col_sb2.selectbox(
              " ",
              options=[""] + daftar_header_nav,
              key=hdr_state_key,
              on_change=_on_header_change_tab3,
              label_visibility="collapsed",
              format_func=lambda x: (
                  "— Semua Header —" if x == "" else str(x)
              ),
          )

          if selected_pr_tab3:
            target_pr_list = [selected_pr_tab3]
          elif selected_header_tab3:
            target_pr_list = header_to_prs_tab3.get(selected_header_tab3, [])
          else:
            target_pr_list = daftar_pr_nav

          df_filtered_tab3 = (
              df_combined_view[
                  df_combined_view["Nomor PR"].isin(target_pr_list)
              ]
              if target_pr_list
              else pd.DataFrame(columns=df_combined_view.columns)
          )

          if df_filtered_tab3.empty:
            st.warning("Tidak ada data jadwal untuk filter yang dipilih.")
          else:
            fig = px.timeline(
                df_filtered_tab3,
                x_start="Plan",
                x_end="Selesai",
                y="Deskripsi",
                color="Milestone",
                color_discrete_map={
                    "🏁 Mulai (Pra Tender)": "#01831d",
                    "⏳ Berjalan": "#afb41f",
                    "📦 Delivery Time PO": "#dc2626",
                    "📥 Goods Receipt (GR)": "#2563eb",
                },
                hover_data={
                    "Nomor PR": True,
                    "Hari": True,
                    "Plan": "|%d %b %Y",
                    "Selesai": "|%d %b %Y",
                    "Milestone": False,
                },
                labels={
                    "Deskripsi": "Tahapan Pekerjaan",
                    "Plan": "Tanggal Mulai",
                    "Selesai": "Tanggal Selesai",
                },
            )

            df_markers = df_filtered_tab3[
                df_filtered_tab3["Realisasi_Tgl"].notna()
            ].copy()
            if not df_markers.empty:
              df_markers["Tgl_Str"] = df_markers["Realisasi_Tgl"].dt.strftime(
                  "%d %b %Y"
              )
              df_markers["PO_Str"] = df_markers["Tgl_Plan_PO"].apply(
                  lambda d: (
                      d.strftime("%d %b %Y")
                      if pd.notna(d)
                      else "Belum ada Plan PO"
                  )
              )

              jml_hijau = int((df_markers["Status_Posisi_Bar"] == "hijau").sum())
              jml_merah = int((df_markers["Status_Posisi_Bar"] == "merah").sum())
              total_hm = jml_hijau + jml_merah
              pct_hijau = (
                  (jml_hijau / total_hm * 100.0) if total_hm > 0 else 0.0
              )
              pct_merah = (
                  (jml_merah / total_hm * 100.0) if total_hm > 0 else 0.0
              )

              for status_key, name_lbl, clr, hover_title in [
                  (
                      "hijau",
                      f"Realisasi (Lebih Awal atau Tepat) — {pct_hijau:.2f}%",
                      "#16a34a",
                      "Titik Realisasi (On Track / Lebih Awal)",
                  ),
                  (
                      "merah",
                      f"Realisasi (Lebih Lambat) — {pct_merah:.2f}%",
                      "#dc2626",
                      "Titik Realisasi (Lewat Bar Plan)",
                  ),
              ]:
                df_sub = df_markers[df_markers["Status_Posisi_Bar"] == status_key]
                if not df_sub.empty:
                  fig.add_trace(
                      go.Scatter(
                          x=df_sub["Realisasi_Tgl"],
                          y=df_sub["Deskripsi"],
                          mode="markers",
                          name=name_lbl,
                          marker=dict(
                              color=clr,
                              size=7,
                              line=dict(color="black", width=0.5),
                          ),
                          customdata=list(
                              zip(
                                  df_sub["Nomor PR"],
                                  df_sub["Tgl_Str"],
                                  df_sub["Durasi_Hover_Text"],
                                  df_sub["PO_Str"],
                              )
                          ),
                          hovertemplate=(
                              f"<b>{hover_title}</b><br>"
                              "Nomor PR: %{customdata[0]}<br>"
                              "Tahapan: %{y}<br>"
                              "Tanggal: <b>%{customdata[1]}</b><br>"
                              "<b>%{customdata[2]}</b> (Plan PO:"
                              " %{customdata[3]})<extra></extra>"
                          ),
                      )
                  )

            urutan_deskripsi = (
                df_filtered_tab3["Deskripsi"].drop_duplicates().tolist()
            )
            fig.update_yaxes(
                categoryorder="array",
                categoryarray=urutan_deskripsi,
                autorange="reversed",
            )
            fig.update_layout(
                plot_bgcolor="white",
                font=dict(size=11),
                margin=dict(t=15, b=110, l=15, r=15),
                xaxis=dict(
                    showgrid=True, gridcolor="#e2e8f0", tickformat="%d %b %Y"
                ),
                legend=dict(
                    title="Status Milestone & Realisasi",
                    orientation="h",
                    x=0,
                    y=-0.22,
                    xanchor="left",
                    yanchor="top",
                ),
            )
            st.plotly_chart(
                fig,
                use_container_width=True,
                key=(
                    "gantt_jadwal_aktivitas_"
                    f"{selected_pr_tab3 or 'ALL'}_{selected_header_tab3 or 'ALL'}"
                ),
            )

            st.markdown("### 📌 Informasi Ringkasan Proses Pengadaan")

            if resume_stats.get("pr_adj_terbit_po_count", 0) > 0:
              po_terbit_resume_line = (
                  f"• **Terdapat {resume_stats['pr_terbit_po_count']} nomor PR &"
                  f" {resume_stats['pr_adj_terbit_po_count']} Nomor PR"
                  " Penyesuaian yang sudah terbit PO.**"
              )
            else:
              po_terbit_resume_line = (
                  f"• **Terdapat {resume_stats['pr_terbit_po_count']} nomor PR"
                  " yang sudah terbit menjadi PO.**"
              )

            resume_lines = [
                "**RESUME**",
                "**PR Created**",
                (
                    "• **Overall progress dari total"
                    f" {resume_stats['created_pr_count']} nomor PR dalam proses:"
                    f" {resume_stats['overall_progres_created_pct']:.2f}%**"
                ),
                po_terbit_resume_line,
                (
                    "• **Total PR created: USD"
                    f" {resume_stats['total_pr_created']:,.2f}**"
                ),
                (
                    "• **Total PO created: USD"
                    f" {resume_stats['total_po_created']:,.2f}**"
                ),
            ]
            if resume_stats["drafted_pr_count"] > 0:
              resume_lines.extend([
                  "",
                  "**PR Drafted**",
                  (
                      "• **Plan create PR sejumlah"
                      f" {resume_stats['drafted_pr_count']} nomor PR.**"
                  ),
                  (
                      "• **Total nilai plan create PR: USD"
                      f" {resume_stats['total_pr_drafted']:,.2f}**"
                  ),
              ])
            st.success("  \n".join(resume_lines))

            for pr in target_pr_list:
              df_pr_group = df_filtered_tab3[
                  df_filtered_tab3["Nomor PR"] == pr
              ].reset_index(drop=True)
              if df_pr_group.empty:
                continue

              first_row = df_pr_group.iloc[0]
              last_row = df_pr_group.iloc[-1]
              tgl_mulai_dt = first_row["Plan"]
              tgl_mulai_total = (
                  tgl_mulai_dt.strftime("%d %B %Y")
                  if pd.notna(tgl_mulai_dt)
                  else "-"
              )
              tgl_selesai_total = (
                  last_row["Selesai"].strftime("%d %B %Y")
                  if pd.notna(last_row["Selesai"])
                  else "-"
              )

              header_pr_str = first_row["Header_PR"]
              sign_fac_str = first_row["Sign_FAC"]
              sumber_jadwal_str = first_row["Sumber_Jadwal"]
              ket_pr_str = first_row["Keterangan_PR"]
              tgl_plan_po = first_row["Tgl_Plan_PO"]
              tgl_po_plan = first_row["Tgl_Akhir_PO"]
              tgl_po_real = first_row["Tgl_Real_PO"]
              no_po_terbit = first_row["Nomor_PO_Terbit"]
              nilai_pr_str = first_row["Nilai_PR_USD"]
              nilai_po_str = first_row["Nilai_PO_USD"]

              ref_end_dt = (
                  tgl_po_plan if pd.notna(tgl_po_plan) else last_row["Selesai"]
              )
              total_hari = (
                  int((ref_end_dt - tgl_mulai_dt).days)
                  if pd.notna(ref_end_dt) and pd.notna(tgl_mulai_dt)
                  else 0
              )

              if pd.notna(tgl_po_real):
                tgl_po_str = (
                    f"**Real Terbit PO: {tgl_po_real.strftime('%d %B %Y')}**"
                    f" (Plan: {tgl_po_plan.strftime('%d %B %Y')})"
                    if pd.notna(tgl_po_plan)
                    else f"**Real Terbit PO: {tgl_po_real.strftime('%d %B %Y')}**"
                )
              elif pd.notna(tgl_po_plan):
                tgl_po_str = (
                    f"Plan Terbit PO: {tgl_po_plan.strftime('%d %B %Y')} (Belum"
                    " Realisasi)"
                )
              else:
                tgl_po_str = "Tahapan T_Penerbitan PO / No PO tidak ditemukan"

              delivery_mask = (
                  df_pr_group["Deskripsi"]
                  .str.lower()
                  .str.contains(RE_DELIVERY, regex=True, na=False)
              )
              if delivery_mask.any():
                tgl_real_del = df_pr_group.loc[
                    delivery_mask, "Realisasi_Tgl"
                ].iloc[-1]
                tgl_real_delivery_str = (
                    tgl_real_del.strftime("%d %B %Y")
                    if pd.notna(tgl_real_del)
                    else "Masih On Progres Proses Pengadaan"
                )
              else:
                tgl_real_delivery_str = (
                    "Baris U_Delivery Time Sesuai PO tidak ada"
                )

              gr_mask = (
                  df_pr_group["Deskripsi"]
                  .str.lower()
                  .str.contains(RE_GOODS_RECEIPT, regex=True, na=False)
              )
              if gr_mask.any():
                tgl_real_gr = df_pr_group.loc[gr_mask, "Realisasi_Tgl"].iloc[-1]
                tgl_real_gr_str = (
                    tgl_real_gr.strftime("%d %B %Y")
                    if pd.notna(tgl_real_gr)
                    else "Belum Goods Receipt"
                )
              else:
                tgl_real_gr_str = "Baris V_Goods Receipt tidak ada"

              tahapan_tercapai_seri, total_tahapan_pr, persen_progres_pr = (
                  pr_progres_map.get(pr, hitung_progres_pr(df_pr_group))
              )
              last_valid_idx = df_pr_group["Realisasi_Tgl"].last_valid_index()

              if tahapan_tercapai_seri > 0 and total_tahapan_pr > 0:
                status_progres_line = (
                    "**Status Progres dari Pra Tender sampai Goods Receipt :"
                    f" {persen_progres_pr:.2f}%** ({tahapan_tercapai_seri} dari"
                    f" {total_tahapan_pr} tahapan)"
                )
              else:
                status_progres_line = (
                    "**Status Progres 0.00%** (Belum ada tanggal realisasi"
                    " diinput)"
                )

              po_sudah_terbit = pd.notna(tgl_po_real) or (
                  persen_progres_pr >= 90.0 and bool(no_po_terbit)
              )

              label_sumber = (
                  " (Jadwal Penyesuaian)"
                  if sumber_jadwal_str == "penyesuaian"
                  else ""
              )
              baris_info = [f"**Nomor PR: {pr}{label_sumber}**"]
              if sign_fac_str:
                status_fac_ket = (
                    "PR Pengganti / Penyesuaian"
                    if sumber_jadwal_str == "penyesuaian"
                    else "Tidak Dilanjutkan (Diganti PR Penyesuaian)"
                )
                baris_info.append(f"**Sign: {sign_fac_str} ({status_fac_ket})**")
              if header_pr_str:
                baris_info.append(f"**Header: {header_pr_str}**")
              if nilai_pr_str:
                baris_info.append(f"**Nilai PR (USD): {nilai_pr_str}**")

              baris_info.extend([
                  status_progres_line,
                  (
                      "• Tanggal Mulai Proses (Pra Tender):"
                      f" **{tgl_mulai_total}**"
                  ),
                  (
                      "• Tanggal Target Plan Goods Receipt:"
                      f" **{tgl_selesai_total}**"
                  ),
                  (
                      "• Planned Durasi Proses (Pra Tender - Terbit PO):"
                      f" **{total_hari}** hari"
                  ),
              ])

              if (
                  po_sudah_terbit
                  and pd.notna(tgl_po_real)
                  and pd.notna(tgl_mulai_dt)
              ):
                total_hari_real = int((tgl_po_real - tgl_mulai_dt).days)
                baris_info.append(
                    "• Realisasi Durasi Proses (Pra Tender - Terbit PO):"
                    f" **{total_hari_real}** hari"
                )

              if persen_progres_pr >= 90.0 and no_po_terbit:
                baris_info.append(f"**Nomor PO: {no_po_terbit}**")
                baris_info.append(
                    "**Nilai PO (USD):"
                    f" {nilai_po_str or 'Nilai PO belum diinput'}**"
                )

              baris_info.extend([
                  f"• {tgl_po_str}",
                  f"• **Delivery Time Sesuai PO: {tgl_real_delivery_str}**",
                  f"• **Goods Receipt (V_Goods Receipt): {tgl_real_gr_str}**",
              ])

              (st.success if po_sudah_terbit else st.info)(
                  "  \n".join(baris_info)
              )

              catatan_ket_lines = []
              if ket_pr_str:
                catatan_ket_lines.append(f"• **Keterangan PR:** {ket_pr_str}")
              ket_rows = df_pr_group[df_pr_group["Keterangan_Jadwal"] != ""]
              catatan_ket_lines.extend(
                  f"• **{d}:** {k}"
                  for d, k in zip(
                      ket_rows["Deskripsi"], ket_rows["Keterangan_Jadwal"]
                  )
              )
              if catatan_ket_lines:
                st.warning(
                    f"**Catatan Keterangan (Nomor PR: {pr})**  \n"
                    + "  \n".join(catatan_ket_lines)
                )

              is_none_mask = df_pr_group["Realisasi_Is_None"]
              sudah_terlewati_mask = (
                  df_pr_group.index < int(last_valid_idx)
                  if last_valid_idx is not None
                  else pd.Series(False, index=df_pr_group.index)
              )
              df_pr_warn = df_pr_group[~(is_none_mask | sudah_terlewati_mask)]

              plan_a_dt = first_row["Plan_A_Pra_Tender"]
              plan_a_norm = (
                  plan_a_dt.normalize() if pd.notna(plan_a_dt) else pd.NaT
              )
              selisih_hari_a = (
                  int((hari_ini - plan_a_norm).days)
                  if pd.notna(plan_a_norm)
                  else None
              )

              belum_real_df = df_pr_warn[
                  df_pr_warn["Realisasi_Tgl"].isna()
                  & df_pr_warn["Plan"].notna()
                  & (df_pr_warn["Plan"].dt.normalize() <= hari_ini)
              ]
              tahapan_belum_muncul = [
                  f"{desc} (Plan: {p_dt.strftime('%d %b %Y')})"
                  for desc, p_dt in zip(
                      belum_real_df["Deskripsi"], belum_real_df["Plan"]
                  )
                  if desc
              ]

              warning_lines = []
              if (
                  pd.notna(plan_a_norm)
                  and selisih_hari_a is not None
                  and selisih_hari_a >= 0
              ):
                warning_lines.append(
                    "• Selisih tanggal hari ini"
                    f" ({hari_ini.strftime('%d %b %Y')}) terhadap Plan A_Pra"
                    f" Tender: **{selisih_hari_a} hari**"
                )
                if tahapan_belum_muncul:
                  warning_lines.append(
                      "• Tahapan yang belum terealisasi sampai hari ini"
                      " (dibandingkan tanggal Plan): **"
                      + ", ".join(tahapan_belum_muncul)
                      + "**"
                  )

              if pd.notna(tgl_po_real) and pd.notna(tgl_plan_po):
                selisih_po = int((tgl_po_real - tgl_plan_po).days)
                if selisih_po > 0:
                  warning_lines.append(
                      "• Selisih Realisasi PO terhadap Plan PO:"
                      f" **+{selisih_po} hari** (lewat dari Plan PO)"
                  )

              if warning_lines:
                st.error("  \n".join(warning_lines))

        _render_tab3_fragment()

      # =======================================================================
      # TAB 4: GRAFIK AKUMULASI PLAN VS REALISASI V_GOODS RECEIPT
      # =======================================================================
      with tab_gr_kurva:
        st.markdown("### Plan GR berdasarkan Nilai PR vs Realisasi Nilai PO")

        def _extract_gr_df(df_src: pd.DataFrame) -> pd.DataFrame:
          df_out = (
              df_src[
                  df_src["Deskripsi"]
                  .str.lower()
                  .str.contains(RE_GOODS_RECEIPT, regex=True, na=False)
              ]
              .drop_duplicates(subset=["Nomor PR"], keep="last")
              .copy()
          )
          if not df_out.empty:
            df_out["Tgl_Plan_GR"] = df_out["Selesai"].fillna(df_out["Plan"])
          return df_out

        def _calc_total_pr(df_src: pd.DataFrame) -> float:
          return float(
              df_src.drop_duplicates(subset=["Nomor PR"], keep="first")[
                  "Nilai_PR_Num"
              ].sum()
          )

        has_fac = fac_bundle["has_fac"]
        fac_code_set = fac_bundle["fac_code_set"]
        fac_pr_set = fac_bundle["fac_pr_set"]
        df_adj_matched = fac_bundle["df_adj_matched"]
        df_active_merged = fac_bundle["df_active_merged"]

        df_gr_all = _extract_gr_df(df_all)
        total_nilai_pr_all = _calc_total_pr(df_all)
        df_gr_active = _extract_gr_df(df_active_merged)
        total_nilai_pr_active = _calc_total_pr(df_active_merged)

        if df_gr_all.empty or total_nilai_pr_all <= 0:
          st.info(
              "Data V_Goods Receipt atau Nilai PR belum tersedia untuk"
              " menampilkan grafik akumulasi."
          )
        else:

          def _valid_period_df(df_in: pd.DataFrame, date_col: str) -> pd.DataFrame:
            df_v = df_in.dropna(subset=[date_col]).copy()
            df_v["Bulan_Period"] = df_v[date_col].dt.to_period("M")
            return df_v

          df_gr_plan_valid = _valid_period_df(df_gr_all, "Tgl_Plan_GR")
          df_gr_real_valid = _valid_period_df(df_gr_all, "Realisasi_Tgl")
          df_gr_active_plan_valid = _valid_period_df(
              df_gr_active, "Tgl_Plan_GR"
          )

          all_periods = (
              df_gr_plan_valid["Bulan_Period"].tolist()
              + df_gr_real_valid["Bulan_Period"].tolist()
              + df_gr_active_plan_valid["Bulan_Period"].tolist()
          )

          if not all_periods:
            st.info(
                "Tanggal Plan maupun Realisasi V_Goods Receipt belum terisi."
            )
          else:
            period_range = pd.period_range(
                start=min(all_periods), end=max(all_periods), freq="M"
            )
            bulan_labels = [_format_bulan_tahun_en(p) for p in period_range]

            def _agg_monthly(df_v: pd.DataFrame, val_col: str):
              m_ser = (
                  df_v.groupby("Bulan_Period")[val_col]
                  .sum()
                  .reindex(period_range, fill_value=0.0)
              )
              return m_ser, m_ser.cumsum()

            plan_monthly, plan_cum = _agg_monthly(
                df_gr_plan_valid, "Nilai_PR_Num"
            )
            plan_cum_vals = plan_cum.astype(float).tolist()
            plan_pct_vals = [
                (v / total_nilai_pr_all) * 100.0 for v in plan_cum_vals
            ]

            if total_nilai_pr_active > 0:
              adj_plan_monthly, adj_cum = _agg_monthly(
                  df_gr_active_plan_valid, "Nilai_PR_Num"
              )
              adj_cum_vals = adj_cum.astype(float).tolist()
              adj_pct_vals = [
                  (v / total_nilai_pr_active) * 100.0 for v in adj_cum_vals
              ]
            else:
              adj_plan_monthly = pd.Series(0.0, index=period_range)
              adj_cum_vals = [0.0] * len(period_range)
              adj_pct_vals = [0.0] * len(period_range)

            pr_adj_vs_orig_pct = (
                (total_nilai_pr_active / total_nilai_pr_all) * 100.0
                if total_nilai_pr_all > 0
                else 0.0
            )

            real_monthly, real_cum = _agg_monthly(
                df_gr_real_valid, "Nilai_PO_Num"
            )
            max_real_period = (
                df_gr_real_valid["Bulan_Period"].max()
                if not df_gr_real_valid.empty
                else None
            )
            real_cum_vals = [
                float(real_cum.loc[p])
                if (max_real_period is not None and p <= max_real_period)
                else None
                for p in period_range
            ]
            denom_pr_adj = (
                total_nilai_pr_active
                if total_nilai_pr_active > 0
                else total_nilai_pr_all
            )
            real_pct_vals = [
                (v / total_nilai_pr_all) * 100.0 if v is not None else None
                for v in real_cum_vals
            ]
            real_pct_adj_vals = [
                (v / denom_pr_adj) * 100.0 if v is not None else None
                for v in real_cum_vals
            ]

            is_changed_pts = [
                abs(adj_cum_vals[i] - plan_cum_vals[i]) > 1e-6
                for i in range(len(period_range))
            ]

            fig_gr = go.Figure()

            fig_gr.add_trace(
                go.Scatter(
                    x=bulan_labels,
                    y=plan_cum_vals,
                    mode="lines+markers+text",
                    name="Plan V_Goods Receipt (Akumulasi Nilai PR)",
                    line=dict(color="#2563eb", width=3),
                    marker=dict(color="#2563eb", size=8),
                    text=[f"{pct:.1f}%" for pct in plan_pct_vals],
                    textposition="top center",
                    customdata=list(
                        zip(plan_monthly.tolist(), plan_pct_vals)
                    ),
                    hovertemplate=(
                        "<b>Plan V_Goods Receipt (Awal)</b><br>"
                        "Bulan: %{x}<br>"
                        "Nilai PR Bulan Ini: <b>USD %{customdata[0]:,.2f}</b><br>"
                        "Akumulasi Nilai PR: <b>USD %{y:,.2f}</b><br>"
                        "Persentase dengan Total PR Awal: <b>%{customdata[1]:.2f}%</b>"
                        "<extra></extra>"
                    ),
                )
            )

            for i in range(len(bulan_labels) - 1):
              seg_changed = is_changed_pts[i] or is_changed_pts[i + 1]
              fig_gr.add_trace(
                  go.Scatter(
                      x=[bulan_labels[i], bulan_labels[i + 1]],
                      y=[adj_cum_vals[i], adj_cum_vals[i + 1]],
                      mode="lines",
                      name="Plan V_Goods Receipt Penyesuaian (FAC)",
                      legendgroup="fac_adj",
                      showlegend=False,
                      line=dict(
                          color="#dc2626" if seg_changed else "#2563eb",
                          width=3,
                          dash="solid" if has_fac else "dot",
                      ),
                      hoverinfo="skip",
                  )
              )

            fig_gr.add_trace(
                go.Scatter(
                    x=bulan_labels,
                    y=adj_cum_vals,
                    mode="markers+text",
                    name="Plan V_Goods Receipt Penyesuaian (FAC)",
                    legendgroup="fac_adj",
                    showlegend=False,
                    marker=dict(
                        color=[
                            "#dc2626" if chg else "#2563eb"
                            for chg in is_changed_pts
                        ],
                        size=8,
                    ),
                    text=[f"{pct:.1f}%" for pct in adj_pct_vals],
                    textposition="bottom right",
                    customdata=list(
                        zip(
                            adj_plan_monthly.tolist(),
                            adj_pct_vals,
                            [pr_adj_vs_orig_pct] * len(bulan_labels),
                        )
                    ),
                    hovertemplate=(
                        "<b>Plan V_Goods Receipt Penyesuaian (FAC)</b><br>"
                        "Bulan: %{x}<br>"
                        "Nilai PR Bulan Ini: <b>USD %{customdata[0]:,.2f}</b><br>"
                        "Akumulasi Nilai PR Penyesuaian: <b>USD %{y:,.2f}</b><br>"
                        "Persentase dengan PR Penyesuaian: <b>%{customdata[1]:.2f}%</b><br>"
                        "<br>"
                        "PR Penyesuaian vs PR Original: <b>%{customdata[2]:.2f}%</b>"
                        "<extra></extra>"
                    ),
                )
            )

            fig_gr.add_trace(
                go.Scatter(
                    x=[None],
                    y=[None],
                    mode="lines+markers",
                    name="Plan V_Goods Receipt Penyesuaian (FAC)",
                    legendgroup="fac_adj",
                    showlegend=True,
                    line=dict(
                        color="#dc2626",
                        width=3,
                        dash="solid" if has_fac else "dot",
                    ),
                    marker=dict(color="#dc2626", size=8),
                    hoverinfo="skip",
                )
            )

            fig_gr.add_trace(
                go.Scatter(
                    x=bulan_labels,
                    y=real_cum_vals,
                    mode="lines+markers+text",
                    name="Realisasi V_Goods Receipt (Akumulasi Nilai PO)",
                    line=dict(color="#16a34a", width=3),
                    marker=dict(size=8),
                    connectgaps=False,
                    text=[
                        f"{pct:.1f}%" if pct is not None else ""
                        for pct in real_pct_vals
                    ],
                    textposition="bottom center",
                    customdata=list(
                        zip(
                            real_monthly.tolist(),
                            [p if p is not None else 0.0 for p in real_pct_vals],
                            [
                                p if p is not None else 0.0
                                for p in real_pct_adj_vals
                            ],
                        )
                    ),
                    hovertemplate=(
                        "<b>Realisasi V_Goods Receipt</b><br>"
                        "Bulan: %{x}<br>"
                        "Nilai PO Bulan Ini: <b>USD %{customdata[0]:,.2f}</b><br>"
                        "Akumulasi Nilai PO: <b>USD %{y:,.2f}</b><br>"
                        "% Realisasi Nilai PO vs Total PR Original: <b>%{customdata[1]:.2f}%</b><br>"
                        "% Realisasi Nilai PO vs Total PR Penyesuaian: <b>%{customdata[2]:.2f}%</b>"
                        "<extra></extra>"
                    ),
                )
            )

            fig_gr.update_layout(
                xaxis_title=" ",
                yaxis_title="Akumulasi Nilai (USD)",
                yaxis=dict(
                    tickprefix="USD ",
                    tickformat=",.0f",
                    showgrid=True,
                    gridcolor="#e2e8f0",
                ),
                xaxis=dict(showgrid=True, gridcolor="#e2e8f0"),
                plot_bgcolor="white",
                hovermode="x unified",
                legend=dict(
                    orientation="h",
                    yanchor="bottom",
                    y=1.02,
                    xanchor="right",
                    x=1,
                ),
                margin=dict(t=80, b=50),
            )
            st.plotly_chart(
                fig_gr, use_container_width=True, key="chart_akumulasi_gr"
            )

            if has_fac:
              fac_info_lines = [
                  "**Aktivasi FAC (Fail And Continue) terhadap Penyesuaian PR**",
                  f"• Sign FAC aktif: **{', '.join(sorted(fac_code_set))}**",
                  (
                      "• PR tidak memenuhi representasi periode GR:"
                      f" **{', '.join(sorted(fac_pr_set)) or '-'}**"
                  ),
              ]
              if not df_adj_matched.empty:
                for _, r_adj in df_adj_matched.drop_duplicates(
                    subset=["Nomor PR"], keep="first"
                ).iterrows():
                  ket_hdr = (
                      f" ({r_adj['Header_PR']})" if r_adj["Header_PR"] else ""
                  )
                  fac_info_lines.append(
                      f"• PR Penyesuaian pengganti [{r_adj['Sign_FAC']}]:"
                      f" Nomor PR **{r_adj['Nomor PR']}**{ket_hdr} — Nilai PR:"
                      f" **{r_adj['Nilai_PR_USD']}**"
                  )
              st.warning("  \n".join(fac_info_lines))

            def _build_monthly_list(
                header_title, df_items, row_formatter, empty_msg=None
            ):
              lines = [header_title]
              has_any = False
              for p, lbl_bln in zip(period_range, bulan_labels):
                sub = df_items[df_items["Bulan_Period"] == p]
                if not sub.empty:
                  has_any = True
                  lines.extend(["", f"**{lbl_bln}**"])
                  for idx_item, (_, r_item) in enumerate(
                      sub.iterrows(), start=1
                  ):
                    lines.append(row_formatter(idx_item, r_item))
              if not has_any and empty_msg:
                lines.extend(["", empty_msg])
              return "  \n".join(lines)

            st.info(
                _build_monthly_list(
                    "**Daftar Plan Goods Receipt**",
                    df_gr_plan_valid,
                    lambda idx, r: (
                        f"{idx}. Nomor PR {r['Nomor PR']} pengadaan"
                        f" {r['Header_PR'] or '(Judul tidak tersedia)'}"
                        + (
                            f" [Sign: {r['Sign_FAC']} - Tidak Dilanjutkan]"
                            if r["Sign_FAC"]
                            else ""
                        )
                    ),
                )
            )

            po_col_clean = (
                df_combined_view["Nomor_PO_Terbit"]
                .fillna("")
                .astype(str)
                .str.strip()
            )
            df_po_terbit_src = df_combined_view[
                po_col_clean.ne("")
            ].drop_duplicates(subset=["Nomor_PO_Terbit"], keep="first")

            po_terbit_lines = ["**Daftar PO terbit:**"]
            if df_po_terbit_src.empty:
              po_terbit_lines.append("Belum ada Nomor PO yang terbit.")
            else:
              for no_po_raw, pr_raw, hdr_raw in zip(
                  df_po_terbit_src["Nomor_PO_Terbit"],
                  df_po_terbit_src["Nomor PR"],
                  df_po_terbit_src["Header_PR"],
              ):
                no_po_val = str(no_po_raw).strip()
                pr_po_val = str(pr_raw).strip()
                hdr_po_val = (
                    str(hdr_raw).strip()
                    or pr_header_map.get(pr_po_val, "")
                    or "(Judul tidak tersedia)"
                )
                purp_po_val = (
                    po_purpose_map.get(pr_po_val, "")
                    or "(Purpose tidak tersedia)"
                )
                po_terbit_lines.append(
                    f"{no_po_val} telah terbit dengan judul {hdr_po_val}"
                    f" untuk purpose {purp_po_val}"
                )
            st.warning("  \n".join(po_terbit_lines))

            st.success(
                _build_monthly_list(
                    "**Realisasi Goods Receipt per hari ini tanggal"
                    f" {hari_ini.strftime('%d %B %Y')}**",
                    df_gr_real_valid,
                    lambda idx, r: (
                        f"{idx}. Nomor PO {r['Nomor_PO_Terbit'] or '-'} atas Nomor PR"
                        f" {r['Nomor PR']} pengadaan"
                        f" {r['Header_PR'] or '(Judul tidak tersedia)'}"
                    ),
                    empty_msg="Belum ada Nomor PO yang terealisasi Goods Receipt.",
                )
            )

      # =======================================================================
      # TAB 5: ANALISA PROSES (MARKER MERAH & RATA-RATA DELAY PER TAHAPAN)
      # =======================================================================
      with tab_analisis:
        st.markdown(
            "### Analisa Delay yang Ditunjukkan Marker Merah pada Gantt Chart"
        )

        df_markers_all = df_combined_view[
            df_combined_view["Status_Posisi_Bar"].isin(["hijau", "merah"])
        ]

        if df_markers_all.empty:
          st.info(
              "Belum ada data Realisasi (marker hijau/merah) untuk dihitung."
          )
        else:
          total_m = len(df_markers_all)
          jml_m_merah = int(
              (df_markers_all["Status_Posisi_Bar"] == "merah").sum()
          )
          jml_m_hijau = total_m - jml_m_merah
          pct_m_merah = (jml_m_merah / total_m) * 100.0 if total_m > 0 else 0.0

          c1, c2, c3 = st.columns(3, border=True)
          c1.metric("Jumlah Marker Merah", f"{jml_m_merah} titik")
          c2.metric("Persentase Marker Merah", f"{pct_m_merah:.2f}%")
          c3.metric(
              "Total Marker", f"{total_m} titik (Hijau: {jml_m_hijau} titik)"
          )

          df_red_only = df_markers_all[
              df_markers_all["Status_Posisi_Bar"] == "merah"
          ].copy()
          if df_red_only.empty:
            st.success(
                "Tidak ada marker warna merah (tidak ada keterlambatan"
                " yang melewati akhir bar Plan)."
            )
          else:
            df_red_only["Delay_Hari"] = (
                df_red_only["Realisasi_Tgl"] - df_red_only["Selesai"]
            ).dt.days

            pr_list_per_stage = (
                df_red_only.groupby("Deskripsi")["Nomor PR"]
                .apply(
                    lambda s: ", ".join(
                        dict.fromkeys(x for x in s if x != "")
                    )
                )
                .rename("Daftar_PR")
            )

            delay_summary = (
                df_red_only.groupby("Deskripsi", as_index=False)["Delay_Hari"]
                .agg(
                    Jumlah_Marker_Merah="count",
                    Rata2_Delay_Hari="mean",
                    Median_Delay_Hari="median",
                    Max_Delay_Hari="max",
                )
                .merge(pr_list_per_stage, on="Deskripsi", how="left")
                .sort_values(
                    by=["Rata2_Delay_Hari", "Jumlah_Marker_Merah"],
                    ascending=[False, False],
                )
                .reset_index(drop=True)
            )
            delay_summary["Urutan"] = range(1, len(delay_summary) + 1)
            delay_summary["Daftar_PR"] = delay_summary["Daftar_PR"].fillna("-")

            df_delay_plot = delay_summary.iloc[::-1]
            fig_delay = px.bar(
                df_delay_plot,
                x="Rata2_Delay_Hari",
                y="Deskripsi",
                orientation="h",
                text=df_delay_plot["Rata2_Delay_Hari"].map(
                    lambda d: f"{d:.1f} hari"
                ),
                labels={
                    "Rata2_Delay_Hari": "Rata-Rata Delay (Hari)",
                    "Deskripsi": "Tahapan Pekerjaan",
                },
                title="Rata-Rata Delay Pada Setiap Tahapan",
            )
            max_delay_val = max(
                float(df_delay_plot["Rata2_Delay_Hari"].max()), 1.0
            )
            fig_delay.update_traces(
                marker_color="#dc2626",
                textposition="outside",
                customdata=df_delay_plot[[
                    "Jumlah_Marker_Merah",
                    "Median_Delay_Hari",
                    "Max_Delay_Hari",
                    "Daftar_PR",
                ]].to_numpy(),
                hovertemplate=(
                    "<b>%{y}</b><br>"
                    "Jumlah Marker Merah: <b>%{customdata[0]}</b><br>"
                    "Nomor PR: <b>%{customdata[3]}</b><extra></extra>"
                ),
            )
            fig_delay.update_layout(
                autosize=True,
                plot_bgcolor="white",
                xaxis=dict(
                    showgrid=True,
                    gridcolor="#e2e8f0",
                    range=[0, max_delay_val * 1.18],
                ),
                margin=dict(l=40, r=80, t=60, b=40),
            )
            st.plotly_chart(
                fig_delay, use_container_width=True, key="chart_delay_merah"
            )

            delay_tbl = pd.DataFrame({
                "Urutan": delay_summary["Urutan"],
                "Tahapan Pekerjaan": delay_summary["Deskripsi"],
                "Jml Marker Merah": delay_summary["Jumlah_Marker_Merah"],
                "Rata-Rata Delay (Hari)": delay_summary["Rata2_Delay_Hari"].map(
                    lambda x: f"{x:.2f}"
                ),
                "Median Delay (Hari)": delay_summary["Median_Delay_Hari"].map(
                    lambda x: f"{x:.1f}"
                ),
                "Maks Delay (Hari)": delay_summary["Max_Delay_Hari"].map(
                    lambda x: f"{int(x)}"
                ),
            })
            st.dataframe(
                delay_tbl,
                use_container_width=True,
                hide_index=True,
                key="tabel_delay_merah",
            )

      # =======================================================================
      # TAB 6: TABEL PRIORITAS DAN JADWAL
      # =======================================================================
      with tab_tabel:
        st.markdown("### Tabel Prioritas Pengadaan Berdasarkan Nilai PR")
        if not df_prio_tbl.empty:
          st.dataframe(
              df_prio_tbl,
              use_container_width=True,
              hide_index=True,
              key="tabel_prioritas_bawah_delay",
          )
        else:
          st.info("Data Nilai PR belum tersedia untuk tabel prioritas.")

        st.divider()

        st.markdown("Detail Jadwal Tahapan untuk PR")
        df_display = df_filtered[[
            "Nomor PR",
            "Deskripsi",
            "Hari",
            "Plan",
            "Selesai",
            "Realisasi_Tgl",
            "Posisi_Realisasi",
            "Durasi_Hover_Text",
            "Milestone",
        ]].reset_index(drop=True)
        df_display.index = range(1, len(df_display) + 1)

        for col_tgl in ("Plan", "Selesai", "Realisasi_Tgl"):
          df_display[col_tgl] = (
              pd.to_datetime(df_display[col_tgl], errors="coerce")
              .dt.strftime("%d %b %Y")
              .fillna("-")
          )

        st.dataframe(
            df_display, use_container_width=True, key="tabel_detail_pr"
        )

    else:
      st.warning(
          "Silakan pilih minimal satu Nomor PR di panel sebelah kiri untuk"
          " memulai monitoring."
      )

  except ValueError as ve:
    _kirim_log_sheet(
        event="UPLOAD_EXCEL",
        status="GAGAL_VALIDASI",
        nama_file=uploaded_file.name,
        ukuran_kb=uploaded_file.size / 1024,
        keterangan=str(ve),
        dedup_key=(
            f"err_val:{st.session_state.uploader_key}:{uploaded_file.name}:{ve}"
        ),
    )
    st.error(f"Validasi file gagal: {ve}")
  except Exception as e:
    _kirim_log_sheet(
        event="UPLOAD_EXCEL",
        status="ERROR",
        nama_file=uploaded_file.name,
        ukuran_kb=uploaded_file.size / 1024,
        keterangan=str(e),
        dedup_key=(
            f"err_exc:{st.session_state.uploader_key}:{uploaded_file.name}:{e}"
        ),
    )
    st.error(f"Terjadi kesalahan saat memproses file jadwal: {e}")
else:
  st.info(
      "Silakan upload file Excel Jadwal pada panel sebelah kiri untuk memulai."
  )