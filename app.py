import io
import re
import zipfile
import xml.etree.ElementTree as ET
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime

import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

st.set_page_config(
    page_title="Aylık KDV Denetimi Modülü",
    page_icon="📊",
    layout="wide",
)

# =========================================================
# GİRİŞ / ŞİFRE KORUMASI (ŞİFRE: 1903)
# =========================================================
GIRIS_SIFRESI = "1903"

if "auth_ok" not in st.session_state:
    st.session_state.auth_ok = False

if not st.session_state.auth_ok:
    st.markdown("## Aylık KDV Denetimi Modülü")
    st.caption("Devam etmek için modül erişim şifresini girin.")

    _, mid_col, _ = st.columns([1, 1.4, 1])
    with mid_col:
        with st.form("login_form", clear_on_submit=False):
            sifre_girisi = st.text_input("Şifre", type="password", placeholder="Şifreyi girin")
            giris_butonu = st.form_submit_button("Giriş Yap", type="primary", use_container_width=True)

        if giris_butonu:
            if sifre_girisi == GIRIS_SIFRESI:
                st.session_state.auth_ok = True
                st.rerun()
            else:
                st.error("Hatalı şifre. Lütfen tekrar deneyin.")

    st.stop()


# =========================================================
# 1. MUAVİN EXCEL AYIRICI + TEK SATIRDA BİRLEŞTİRME & KDV ORANLARI
# =========================================================
def _format_oran_label(acc_str):
    if not acc_str:
        return ""
    m_rate = re.search(r"%(\d{1,2})", str(acc_str))
    if m_rate:
        return f"%{int(m_rate.group(1))}"
    m_tevk = re.search(r"(\d/\d+)\s*TEVK", str(acc_str), flags=re.IGNORECASE)
    if m_tevk:
        return f"Tevkifat {m_tevk.group(1)}"
    return str(acc_str).strip()


def parse_muavin_excel_bytes(file_bytes, filename, zorunlu_yon):
    xls = pd.ExcelFile(io.BytesIO(file_bytes))
    df = pd.read_excel(io.BytesIO(file_bytes), sheet_name=xls.sheet_names[0])

    records = []
    current_acc = None

    for row in df.itertuples(index=False):
        c0 = str(row[0]).strip() if len(row) > 0 and pd.notna(row[0]) else ""
        c1 = str(row[1]).strip() if len(row) > 1 and pd.notna(row[1]) else ""
        c2 = str(row[2]).strip() if len(row) > 2 and pd.notna(row[2]) else ""
        c3 = str(row[3]).strip() if len(row) > 3 and pd.notna(row[3]) else ""
        borc = pd.to_numeric(row[4], errors="coerce") if len(row) > 4 else None
        alacak = pd.to_numeric(row[5], errors="coerce") if len(row) > 5 else None

        if re.match(r"^(191|391)\.\d+", c0):
            current_acc = c0
            continue

        if len(row) > 0 and pd.notna(row[0]) and hasattr(row[0], "year"):
            parts = c3.split("-", 2)
            ft_tarih = parts[0].strip() if len(parts) >= 1 else ""
            ft_no = parts[1].strip() if len(parts) >= 2 else ""
            unvan = parts[2].strip() if len(parts) >= 3 else ""

            m_rate = re.search(r"%(\d{1,2})", str(current_acc))
            kdv_oran_sayi = int(m_rate.group(1)) if m_rate else None
            kdv_oran_katsayi = (kdv_oran_sayi / 100.0) if kdv_oran_sayi else None
            oran_etiket = _format_oran_label(current_acc)

            borc_val = 0.0 if pd.isna(borc) else float(borc)
            alacak_val = 0.0 if pd.isna(alacak) else float(alacak)

            if zorunlu_yon == "391_Muavin" or str(current_acc).startswith("391"):
                net_kdv = round(alacak_val - borc_val, 2)
            else:
                net_kdv = round(borc_val - alacak_val, 2)

            tahmini_matrah = (
                round(net_kdv / kdv_oran_katsayi, 2)
                if (kdv_oran_katsayi and kdv_oran_katsayi > 0)
                else 0.0
            )

            records.append({
                "Kaynak": zorunlu_yon,
                "Dosya": filename,
                "Hesap_Kodu": current_acc,
                "KDV_Orani_Etiket": oran_etiket,
                "Yevmiye_Tarihi": row[0].strftime("%Y-%m-%d"),
                "Fis_Tipi": c1,
                "Fis_No": c2,
                "Fatura_Tarihi": ft_tarih,
                "Fatura_No": ft_no,
                "Fatura_No_Norm": re.sub(r"[^A-Z0-9]", "", ft_no.upper()),
                "Unvan": unvan,
                "Muavin_KDV": net_kdv,
                "Muavin_Tahmini_Matrah": tahmini_matrah,
                "Borc": round(borc_val, 2),
                "Alacak": round(alacak_val, 2),
                "Aciklama": c3,
            })

    return records


def birlestir_muavin_tek_satir(detay_df, yon_etiket):
    if detay_df.empty:
        return pd.DataFrame(columns=[
            "Kaynak", "Fatura_No_Norm", "Fatura_No", "Fatura_Tarihi",
            "Unvan", "KDV_Oranlari", "Hesap_Kodlari", "Satir_Sayisi",
            "Muavin_KDV", "Muavin_Tahmini_Matrah", "Borc", "Alacak"
        ])

    def _join_unique(series):
        seen = []
        for x in series:
            s = str(x).strip()
            if s and s not in seen:
                seen.append(s)
        return ", ".join(seen)

    birlesik = detay_df.groupby("Fatura_No_Norm", as_index=False).agg(
        Kaynak=("Kaynak", "first"),
        Fatura_No=("Fatura_No", "first"),
        Fatura_Tarihi=("Fatura_Tarihi", "first"),
        Unvan=("Unvan", _join_unique),
        KDV_Oranlari=("KDV_Orani_Etiket", _join_unique),
        Hesap_Kodlari=("Hesap_Kodu", _join_unique),
        Satir_Sayisi=("Fatura_No", "count"),
        Muavin_KDV=("Muavin_KDV", "sum"),
        Muavin_Tahmini_Matrah=("Muavin_Tahmini_Matrah", "sum"),
        Borc=("Borc", "sum"),
        Alacak=("Alacak", "sum"),
    )
    birlesik["Kaynak"] = yon_etiket
    birlesik["Muavin_KDV"] = birlesik["Muavin_KDV"].round(2)
    birlesik["Muavin_Tahmini_Matrah"] = birlesik["Muavin_Tahmini_Matrah"].round(2)
    birlesik["Borc"] = birlesik["Borc"].round(2)
    birlesik["Alacak"] = birlesik["Alacak"].round(2)
    return birlesik


@st.cache_data(show_spinner=False)
def islenmis_muavin_verisi(files_tuple, yon_etiket):
    rows = []
    for fname, content in files_tuple:
        rows.extend(parse_muavin_excel_bytes(content, fname, yon_etiket))
    detay_df = pd.DataFrame(rows)
    birlesik_df = birlestir_muavin_tek_satir(detay_df, yon_etiket)
    return detay_df, birlesik_df


# =========================================================
# 2. HIZLI UBL-TR XML AYIRICI (ÖZET + HER MAL/MİKTAR İÇİN AYRI SATIR)
# =========================================================
def _local(tag):
    return tag.split("}")[-1] if tag else ""


def _to_float(val, default=0.0):
    if val is None:
        return default
    s = str(val).strip().replace(" ", "").replace(",", ".")
    if not s:
        return default
    try:
        return float(s)
    except ValueError:
        return default


def _direct_child_text(parent, local_names):
    for child in parent:
        if _local(child.tag) in local_names and child.text and child.text.strip():
            return child.text.strip()
    return ""


def _extract_party_info(party_parent):
    unvan = ""
    vkn_tckn = ""
    fallback_id = ""
    for elem in party_parent.iter():
        lname = _local(elem.tag)
        txt = (elem.text or "").strip()
        if lname == "Name" and not unvan and txt:
            unvan = txt
        elif lname == "ID" and txt:
            scheme = (elem.attrib.get("schemeID") or "").upper()
            if scheme in {"VKN", "TCKN"} and not vkn_tckn:
                vkn_tckn = txt
            elif not fallback_id and txt.isdigit() and len(txt) in {10, 11}:
                fallback_id = txt
    return unvan, (vkn_tckn or fallback_id)


def parse_single_xml_full(rel_path, xml_bytes, tip_etiket):
    try:
        root = ET.fromstring(xml_bytes)
    except Exception as e:
        return None, [], {"Dosya": rel_path, "Durum": "XML_PARSE_HATASI", "Detay": str(e)}

    ft_no = _direct_child_text(root, {"ID"})
    ft_tarih = _direct_child_text(root, {"IssueDate"})
    ft_tip_kodu = _direct_child_text(root, {"InvoiceTypeCode"})

    satici_unvan, satici_vkn = "", ""
    alici_unvan, alici_vkn = "", ""
    xml_matrah = 0.0
    xml_kdv = 0.0
    xml_toplam = 0.0
    oran_listesi = []
    invoice_line_elems = []

    for child in root:
        lname = _local(child.tag)
        if lname == "AccountingSupplierParty":
            satici_unvan, satici_vkn = _extract_party_info(child)
        elif lname == "AccountingCustomerParty":
            alici_unvan, alici_vkn = _extract_party_info(child)
        elif lname == "LegalMonetaryTotal":
            xml_matrah = _to_float(_direct_child_text(child, {"LineExtensionAmount"}), xml_matrah)
            xml_toplam = _to_float(_direct_child_text(child, {"PayableAmount"}), xml_toplam)
        elif lname == "TaxTotal":
            t_amt = _to_float(_direct_child_text(child, {"TaxAmount"}))
            if t_amt != 0.0:
                xml_kdv = t_amt
            for sub in child.iter():
                if _local(sub.tag) == "TaxSubtotal":
                    p_val, s_mat, s_kdv = 0.0, 0.0, 0.0
                    for s_el in sub.iter():
                        sl = _local(s_el.tag)
                        st = (s_el.text or "").strip()
                        if sl == "Percent" and st:
                            p_val = _to_float(st)
                        elif sl == "TaxableAmount" and st:
                            s_mat = _to_float(st)
                        elif sl == "TaxAmount" and st:
                            s_kdv = _to_float(st)
                    if p_val > 0 or s_kdv != 0:
                        oran_listesi.append(f"%{p_val:g}")
                    if xml_matrah == 0.0 and s_mat != 0.0:
                        xml_matrah += s_mat
        elif lname == "InvoiceLine":
            invoice_line_elems.append(child)

    if not ft_no:
        for el in root.iter():
            if _local(el.tag) == "ID" and (el.text or "").strip():
                ft_no = el.text.strip()
                break
    if not ft_tarih:
        for el in root.iter():
            if _local(el.tag) == "IssueDate" and (el.text or "").strip():
                ft_tarih = el.text.strip()
                break

    karsi_unvan = satici_unvan if tip_etiket == "Alis_XML" else alici_unvan
    karsi_vkn = satici_vkn if tip_etiket == "Alis_XML" else alici_vkn
    norm_no = re.sub(r"[^A-Z0-9]", "", ft_no.upper())

    kalem_satirlari = []
    line_oran_labels = []

    for idx, line_el in enumerate(invoice_line_elems, start=1):
        kalem_no = _direct_child_text(line_el, {"ID"}) or str(idx)
        mal_hizmet_adi = ""
        miktar = 0.0
        birim = ""
        birim_fiyat = 0.0
        kalem_matrah = _to_float(_direct_child_text(line_el, {"LineExtensionAmount"}))
        kalem_kdv = 0.0
        kdv_oran = 0.0

        for sub in line_el.iter():
            sl = _local(sub.tag)
            st = (sub.text or "").strip()
            if sl in {"Name", "Description"} and not mal_hizmet_adi and st:
                mal_hizmet_adi = st
            elif sl == "InvoicedQuantity" and st:
                miktar = _to_float(st)
                birim = sub.attrib.get("unitCode", birim)
            elif sl == "PriceAmount" and st:
                birim_fiyat = _to_float(st)
            elif sl == "TaxAmount" and st:
                kalem_kdv = _to_float(st)
            elif sl == "Percent" and st:
                kdv_oran = _to_float(st)

        if kdv_oran > 0:
            line_oran_labels.append(f"%{kdv_oran:g}")

        is_kdv_line = bool(re.search(r"\bkdv\b", mal_hizmet_adi, flags=re.IGNORECASE))

        kalem_satirlari.append({
            "Fatura_Tipi": tip_etiket,
            "KDV_Turu": "İndirilecek KDV (Alış)" if tip_etiket == "Alis_XML" else "Hesaplanan KDV (Satış)",
            "Fatura_Tarihi": ft_tarih,
            "Fatura_No": ft_no,
            "Fatura_No_Norm": norm_no,
            "Karsi_Taraf_Unvan": karsi_unvan,
            "Karsi_Taraf_VKN": karsi_vkn,
            "Kalem_No": kalem_no,
            "Kalem_Turu": "KDV_Satiri" if is_kdv_line else "Mal_veya_Hizmet",
            "Mal_veya_Hizmet_Adi": mal_hizmet_adi,
            "Mal_Miktari": round(miktar, 4),
            "Birim": birim,
            "Birim_Fiyat": round(birim_fiyat, 4),
            "Kalem_Matrah": round(kalem_matrah, 2),
            "KDV_Orani_Pct": round(kdv_oran, 2),
            "Kalem_KDV": round(kalem_kdv, 2),
            "XML_Dosya": rel_path,
        })

    tum_oranlar = ", ".join(dict.fromkeys(oran_listesi + line_oran_labels))

    fatura_ozet = {
        "Fatura_Tipi": tip_etiket,
        "KDV_Turu": "İndirilecek KDV (Alış)" if tip_etiket == "Alis_XML" else "Hesaplanan KDV (Satış)",
        "Fatura_Tarihi": ft_tarih,
        "Fatura_No": ft_no,
        "Fatura_No_Norm": norm_no,
        "Belge_Turu": ft_tip_kodu,
        "Karsi_Taraf_Unvan": karsi_unvan,
        "Karsi_Taraf_VKN": karsi_vkn,
        "KDV_Oranlari": tum_oranlar,
        "XML_Matrah": round(xml_matrah, 2),
        "XML_KDV": round(xml_kdv, 2),
        "Indirilecek_KDV_XML": round(xml_kdv, 2) if tip_etiket == "Alis_XML" else 0.0,
        "Hesaplanan_KDV_XML": round(xml_kdv, 2) if tip_etiket == "Satis_XML" else 0.0,
        "XML_Genel_Toplam": round(xml_toplam, 2),
        "Kalem_Sayisi": len(invoice_line_elems),
        "XML_Dosya": rel_path,
    }

    log_entry = None
    if not ft_no:
        log_entry = {
            "Dosya": rel_path,
            "Durum": "FT_NO_BOS",
            "Detay": f"Satici={satici_unvan} ({satici_vkn}) | Alici={alici_unvan} ({alici_vkn})"
        }

    return fatura_ozet, kalem_satirlari, log_entry


def _collect_xmls_from_zip(zip_bytes, prefix, out_list, log_rows):
    try:
        with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
            for info in zf.infolist():
                if info.is_dir():
                    continue
                name = info.filename
                data = zf.read(name)
                rel_p = f"{prefix}::{name}"
                if name.lower().endswith(".zip"):
                    _collect_xmls_from_zip(data, rel_p, out_list, log_rows)
                elif name.lower().endswith(".xml"):
                    out_list.append((rel_p, data))
    except Exception as e:
        log_rows.append({"Dosya": prefix, "Durum": "ZIP_HATASI", "Detay": str(e)})


@st.cache_data(show_spinner=False)
def islenmis_xml_verisi(files_tuple, tip_etiket):
    raw_xmls = []
    log_rows = []
    for fname, content in files_tuple:
        low = fname.lower()
        if low.endswith(".zip"):
            _collect_xmls_from_zip(content, fname, raw_xmls, log_rows)
        elif low.endswith(".xml"):
            raw_xmls.append((fname, content))
        else:
            log_rows.append({"Dosya": fname, "Durum": "DESTEKLENMEYEN_DOSYA", "Detay": fname})

    ozet_rows, kalem_rows = [], []
    if raw_xmls:
        with ThreadPoolExecutor(max_workers=8) as pool:
            futs = [pool.submit(parse_single_xml_full, rp, bd, tip_etiket) for rp, bd in raw_xmls]
            for fut in futs:
                oz, kl, lg = fut.result()
                if oz is not None:
                    ozet_rows.append(oz)
                kalem_rows.extend(kl)
                if lg is not None:
                    log_rows.append(lg)

    return pd.DataFrame(ozet_rows), pd.DataFrame(kalem_rows), pd.DataFrame(log_rows)


# =========================================================
# 3. KARŞILAŞTIRMA & BEYANNAME PDF OKUYUCU
# =========================================================
def _norm_date_str(d_str):
    if not d_str:
        return ""
    s = str(d_str).strip()[:10]
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d.%m.%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return s


def karsilastir_birlesik(muavin_birlesik_df, xml_ozet_df, kanal_adi, kdv_tol=0.05, matrah_tol=1.00):
    if not muavin_birlesik_df.empty:
        m_sub = muavin_birlesik_df[[
            "Fatura_No_Norm", "Fatura_No", "Fatura_Tarihi", "Unvan",
            "KDV_Oranlari", "Satir_Sayisi", "Muavin_KDV", "Muavin_Tahmini_Matrah"
        ]].rename(columns={
            "Fatura_No": "Muavin_Ft_No",
            "Fatura_Tarihi": "Muavin_Tarih",
            "Unvan": "Muavin_Unvan",
            "KDV_Oranlari": "Muavin_KDV_Oranlari",
            "Satir_Sayisi": "Muavin_Satir_Sayisi",
        })
    else:
        m_sub = pd.DataFrame(columns=[
            "Fatura_No_Norm", "Muavin_Ft_No", "Muavin_Tarih", "Muavin_Unvan",
            "Muavin_KDV_Oranlari", "Muavin_Satir_Sayisi", "Muavin_KDV", "Muavin_Tahmini_Matrah"
        ])

    if not xml_ozet_df.empty:
        x_grp = xml_ozet_df.groupby("Fatura_No_Norm", as_index=False).agg(
            XML_Ft_No=("Fatura_No", "first"),
            XML_Tarih=("Fatura_Tarihi", "first"),
            XML_Unvan=("Karsi_Taraf_Unvan", "first"),
            XML_VKN=("Karsi_Taraf_VKN", "first"),
            XML_KDV_Oranlari=("KDV_Oranlari", lambda s: ", ".join(dict.fromkeys(x for x in s if x))),
            XML_Matrah=("XML_Matrah", "sum"),
            XML_KDV=("XML_KDV", "sum"),
            XML_Dosyalar=("XML_Dosya", lambda s: " | ".join(s)),
        )
    else:
        x_grp = pd.DataFrame(columns=[
            "Fatura_No_Norm", "XML_Ft_No", "XML_Tarih", "XML_Unvan", "XML_VKN",
            "XML_KDV_Oranlari", "XML_Matrah", "XML_KDV", "XML_Dosyalar"
        ])

    df = pd.merge(m_sub, x_grp, on="Fatura_No_Norm", how="outer")
    df["Kanal"] = kanal_adi
    df["Muavin_KDV"] = df["Muavin_KDV"].fillna(0.0).round(2)
    df["XML_KDV"] = df["XML_KDV"].fillna(0.0).round(2)
    df["XML_Matrah"] = df["XML_Matrah"].fillna(0.0).round(2)
    df["Muavin_Tahmini_Matrah"] = df["Muavin_Tahmini_Matrah"].fillna(0.0).round(2)
    df["KDV_Farki"] = (df["Muavin_KDV"] - df["XML_KDV"]).round(2)
    df["Matrah_Farki"] = (df["Muavin_Tahmini_Matrah"] - df["XML_Matrah"]).round(2)
    df["Tarih_Uyumu"] = df.apply(
        lambda r: (
            "Eşleşti"
            if (_norm_date_str(r.get("Muavin_Tarih")) and _norm_date_str(r.get("XML_Tarih")) and _norm_date_str(r.get("Muavin_Tarih")) == _norm_date_str(r.get("XML_Tarih")))
            else ("Eksik Tarih" if not (r.get("Muavin_Tarih") and r.get("XML_Tarih")) else "Tarih Farklı")
        ),
        axis=1,
    )

    def durum(r):
        if r["Muavin_KDV"] == 0 and r["XML_KDV"] != 0:
            return "XML Var / Muavinde Yok"
        if r["XML_KDV"] == 0 and r["Muavin_KDV"] != 0:
            return "Muavin Var / XML Yok"
        if abs(r["KDV_Farki"]) > kdv_tol:
            return "KDV Farkı Var"
        if abs(r["Matrah_Farki"]) > matrah_tol:
            return "Matrah Farkı Kontrol Et"
        if r["Tarih_Uyumu"] == "Tarih Farklı":
            return "Tarih Farkı Var"
        return "Uyumlu"

    df["Durum"] = df.apply(durum, axis=1)
    return df


def _tr_to_float(val_str):
    if not val_str:
        return 0.0
    s = str(val_str).strip().replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


@st.cache_data(show_spinner=False)
def parse_beyanname_pdf(pdf_bytes):
    metin = ""
    try:
        import pypdf
        reader = pypdf.PdfReader(io.BytesIO(pdf_bytes))
        metin = "\n".join((p.extract_text() or "") for p in reader.pages)
    except Exception:
        try:
            import fitz
            doc = fitz.open(stream=pdf_bytes, filetype="pdf")
            metin = "\n".join(page.get_text("text") for page in doc)
        except Exception:
            metin = pdf_bytes.decode("latin-1", errors="ignore")

    def bul_ilk_tutar(kalip_listesi):
        for kalip in kalip_listesi:
            m = re.search(kalip, metin, flags=re.IGNORECASE | re.DOTALL)
            if m:
                sayilar = re.findall(r"\d{1,3}(?:\.\d{3})*,\d{2}", m.group(1))
                if sayilar:
                    return _tr_to_float(sayilar[0])
        return 0.0

    ozet_dict = {
        "Beyanname_Matrah": round(bul_ilk_tutar([
            r"Toplam\s+Matrah\s*\|\s*([0-9.,]+)",
            r"Teslim ve Hizmetlerin\s+Karşılığını Teşkil Eden\s+Bedel[^\n]*\n[^\n]*\n\s*([0-9.,]+)",
        ]), 2),
        "Beyanname_Hesaplanan_KDV": round(bul_ilk_tutar([
            r"Hesaplanan\s+KDV\s*\|\s*([0-9.,]+)",
        ]), 2),
        "Beyanname_108_Yurtici_Ind_KDV": round(bul_ilk_tutar([
            r"108\s*-\s*Yurtiçi Alımlara İlişkin KDV[^\n]*\n[^\n]*\n\s*([0-9.,]+)",
        ]), 2),
        "Beyanname_109_Sorumlu_KDV": round(bul_ilk_tutar([
            r"109-\s*Sorumlu Sıfatıyla Beyan Edilerek Ödenen KDV[^\n]*\n[^\n]*\n\s*([0-9.,]+)",
        ]), 2),
        "Beyanname_Onceki_Devreden": round(bul_ilk_tutar([
            r"Önceki dönemden devreden KDV\s*\n[^\n]*\n\s*([0-9.,]+)",
        ]), 2),
        "Beyanname_Indirimler_Toplam": round(bul_ilk_tutar([
            r"İndirimler\s+Toplamı\s*\n([0-9.,]+)",
        ]), 2),
        "Beyanname_Sonraki_Devreden": round(bul_ilk_tutar([
            r"Sonraki Döneme Devreden\s+KDV\s*\n([0-9.,]+)",
        ]), 2),
    }

    aday_satirlar = []
    for line in metin.splitlines():
        nums = re.findall(r"\d{1,3}(?:\.\d{3})*,\d{2}", line)
        if nums:
            aday_satirlar.append({
                "Satir_Metni": re.sub(r"\s+", " ", line).strip()[:120],
                "Tutarlar": " | ".join(nums),
            })

    return ozet_dict, pd.DataFrame(aday_satirlar)


# =========================================================
# 4. EXCEL OLUŞTURMA VE BİÇİMLENDİRME (BELLEKTE BUFFER)
# =========================================================
def build_styled_excel_bytes(sheets_dict):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for sheet_name, df in sheets_dict.items():
            if df is not None and not df.empty:
                df.to_excel(writer, sheet_name=sheet_name[:31], index=False)

    buf.seek(0)
    wb = load_workbook(buf)

    sayisal_kolonlar = {
        "Muavin_KDV", "Muavin_Tahmini_Matrah", "Borc", "Alacak",
        "XML_Matrah", "XML_KDV", "Indirilecek_KDV_XML", "Hesaplanan_KDV_XML",
        "XML_Genel_Toplam", "Mal_Miktari", "Birim_Fiyat", "Kalem_Matrah",
        "KDV_Orani_Pct", "Kalem_KDV", "KDV_Farki", "Matrah_Farki",
        "Muavin_Toplam", "XML_Toplam", "Fark", "Satir_Sayisi",
        "Muavin_Satir_Sayisi", "Kalem_Sayisi", "Muavin", "XML_Fatura",
        "Beyanname_PDF", "Fark_Muavin_vs_Beyan", "Fark_XML_vs_Beyan",
        "Toplam_Miktar", "Toplam_Matrah", "Toplam_KDV"
    }

    baslik_dolgu = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    zebra_dolgu = PatternFill(start_color="F4F7FA", end_color="F4F7FA", fill_type="solid")
    toplam_dolgu = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

    baslik_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    govde_font = Font(name="Calibri", size=10, bold=False, color="111111")
    toplam_font = Font(name="Calibri", size=10, bold=True, color="1F4E78")

    ince = Side(border_style="thin", color="D0D7DE")
    ust_kalin = Side(border_style="thin", color="1F4E78")
    alt_cift = Side(border_style="double", color="1F4E78")

    hucre_kenar = Border(left=ince, right=ince, top=ince, bottom=ince)
    toplam_kenar = Border(left=ince, right=ince, top=ust_kalin, bottom=alt_cift)

    for ws in wb.worksheets:
        max_r = ws.max_row
        max_c = ws.max_column
        if max_r < 1 or max_c < 1:
            continue

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(max_c)}{max_r}"

        kolon_adlari = {}
        for c in range(1, max_c + 1):
            ad = str(ws.cell(1, c).value or "").strip()
            kolon_adlari[c] = ad
            hucre = ws.cell(1, c)
            hucre.fill = baslik_dolgu
            hucre.font = baslik_font
            hucre.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            hucre.border = hucre_kenar
        ws.row_dimensions[1].height = 26

        for r in range(2, max_r + 1):
            ws.row_dimensions[r].height = 20
            satir_dolgu = zebra_dolgu if r % 2 == 1 else None
            for c in range(1, max_c + 1):
                hucre = ws.cell(r, c)
                hucre.font = govde_font
                hucre.border = hucre_kenar
                if satir_dolgu:
                    hucre.fill = satir_dolgu
                if kolon_adlari[c] in sayisal_kolonlar and isinstance(hucre.value, (int, float)):
                    hucre.number_format = "#,##0.00"
                    hucre.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    hucre.alignment = Alignment(horizontal="left", vertical="center")

        toplanacak_kolonlar = [
            c for c, ad in kolon_adlari.items()
            if ad in sayisal_kolonlar and ad not in {
                "KDV_Orani_Pct", "Fark", "Mal_Miktari", "Birim_Fiyat",
                "Fark_Muavin_vs_Beyan", "Fark_XML_vs_Beyan", "Toplam_Miktar"
            }
        ]
        if max_r >= 2 and toplanacak_kolonlar:
            tot_r = max_r + 1
            ws.row_dimensions[tot_r].height = 22
            ws.cell(tot_r, 1, "TOPLAM")
            for c in range(1, max_c + 1):
                th = ws.cell(tot_r, c)
                th.font = toplam_font
                th.fill = toplam_dolgu
                th.border = toplam_kenar
                if c in toplanacak_kolonlar:
                    col_ltr = get_column_letter(c)
                    th.value = f"=SUM({col_ltr}2:{col_ltr}{max_r})"
                    th.number_format = "#,##0.00"
                    th.alignment = Alignment(horizontal="right", vertical="center")
                elif c == 1:
                    th.alignment = Alignment(horizontal="left", vertical="center")
            max_r = tot_r

        for c in range(1, max_c + 1):
            col_ltr = get_column_letter(c)
            genislik = len(str(ws.cell(1, c).value or ""))
            for r in range(2, max_r + 1):
                v = ws.cell(r, c).value
                if v is not None and not str(v).startswith("="):
                    v_str = f"{v:,.2f}" if isinstance(v, float) else str(v)
                    genislik = max(genislik, len(v_str))
            ws.column_dimensions[col_ltr].width = min(max(genislik + 4, 12), 55)

    out_buf = io.BytesIO()
    wb.save(out_buf)
    out_buf.seek(0)
    return out_buf.getvalue()


# =========================================================
# 5. ANA UYGULAMA ARAYÜZÜ
# =========================================================
st.title("Aylık KDV Denetimi Modülü")
st.caption("191 / 391 Muavin birleştirme, Alış / Satış XML mal & hizmet kalem ayrıştırma ve KDV mutabakatı")

with st.sidebar:
    st.header("Denetim Ayarları")
    kdv_tol = st.number_input("KDV Fark Toleransı (TL)", min_value=0.0, value=0.05, step=0.01)
    matrah_tol = st.number_input("Matrah Fark Toleransı (TL)", min_value=0.0, value=1.00, step=0.50)
    st.info("Çok sayıda alış/satış XML faturasını tek bir **.zip** dosyası halinde yüklemek hız kazandırır.")
    if st.button("Oturumu Kilitle", use_container_width=True):
        st.session_state.auth_ok = False
        st.rerun()

col1, col2 = st.columns(2)
with col1:
    u_191 = st.file_uploader("1. Muavin Excel — 191 İndirilecek KDV", type=["xlsx", "xls"], accept_multiple_files=True, key="m191")
    u_alis = st.file_uploader("3. Alış Faturaları — XML / Toplu ZIP", type=["xml", "zip"], accept_multiple_files=True, key="alis")
with col2:
    u_391 = st.file_uploader("2. Muavin Excel — 391 Hesaplanan KDV", type=["xlsx", "xls"], accept_multiple_files=True, key="m391")
    u_satis = st.file_uploader("4. Satış Faturaları — XML / ZIP", type=["xml", "zip"], accept_multiple_files=True, key="satis")

u_beyan = st.file_uploader("5. İsteğe Bağlı: KDV Beyannamesi Taslak / Tahakkuk PDF", type=["pdf"], accept_multiple_files=False, key="beyan")

if not any([u_191, u_391, u_alis, u_satis, u_beyan]):
    st.warning("Başlamak için yukarıdaki alanlardan en az birini yükleyin.")
    st.stop()

with st.spinner("Dosyalar ayrıştırılıyor ve mutabakat hesaplanıyor..."):
    t_191 = tuple((f.name, f.getvalue()) for f in (u_191 or []))
    t_391 = tuple((f.name, f.getvalue()) for f in (u_391 or []))
    t_alis = tuple((f.name, f.getvalue()) for f in (u_alis or []))
    t_satis = tuple((f.name, f.getvalue()) for f in (u_satis or []))

    m191_detay_df, m191_birlesik_df = islenmis_muavin_verisi(t_191, "191_Muavin")
    m391_detay_df, m391_birlesik_df = islenmis_muavin_verisi(t_391, "391_Muavin")
    alis_ozet_df, alis_kalem_df, alis_log_df = islenmis_xml_verisi(t_alis, "Alis_XML")
    satis_ozet_df, satis_kalem_df, satis_log_df = islenmis_xml_verisi(t_satis, "Satis_XML")

    beyan_dict, beyan_aday_df = (None, pd.DataFrame())
    if u_beyan is not None:
        beyan_dict, beyan_aday_df = parse_beyanname_pdf(u_beyan.getvalue())

    xml_log_df = pd.concat([alis_log_df, satis_log_df], ignore_index=True)

    alis_kars = karsilastir_birlesik(m191_birlesik_df, alis_ozet_df, "ALIS (191 vs Alis XML)", kdv_tol, matrah_tol)
    satis_kars = karsilastir_birlesik(m391_birlesik_df, satis_ozet_df, "SATIS (391 vs Satis XML)", kdv_tol, matrah_tol)
    tum_kars = pd.concat([alis_kars, satis_kars], ignore_index=True)

    alis_mal_hizmet_df = (
        alis_kalem_df[alis_kalem_df["Kalem_Turu"] == "Mal_veya_Hizmet"].copy()
        if not alis_kalem_df.empty else pd.DataFrame()
    )
    alis_mal_ozet_df = (
        alis_mal_hizmet_df.groupby(["Mal_veya_Hizmet_Adi", "Birim"], as_index=False).agg(
            Fatura_Adedi=("Fatura_No", "nunique"),
            Toplam_Miktar=("Mal_Miktari", "sum"),
            Toplam_Matrah=("Kalem_Matrah", "sum"),
            Toplam_KDV=("Kalem_KDV", "sum"),
        ).sort_values("Toplam_Matrah", ascending=False)
        if not alis_mal_hizmet_df.empty else pd.DataFrame()
    )

    ind_kdv_muavin = round(float(m191_birlesik_df["Muavin_KDV"].sum()), 2) if not m191_birlesik_df.empty else 0.0
    hes_kdv_muavin = round(float(m391_birlesik_df["Muavin_KDV"].sum()), 2) if not m391_birlesik_df.empty else 0.0
    ind_kdv_xml = round(float(alis_ozet_df["XML_KDV"].sum()), 2) if not alis_ozet_df.empty else 0.0
    hes_kdv_xml = round(float(satis_ozet_df["XML_KDV"].sum()), 2) if not satis_ozet_df.empty else 0.0
    alis_xml_matrah = round(float(alis_ozet_df["XML_Matrah"].sum()), 2) if not alis_ozet_df.empty else 0.0
    satis_xml_matrah = round(float(satis_ozet_df["XML_Matrah"].sum()), 2) if not satis_ozet_df.empty else 0.0
    m191_tahmini_matrah = round(float(m191_birlesik_df["Muavin_Tahmini_Matrah"].sum()), 2) if not m191_birlesik_df.empty else 0.0
    m391_tahmini_matrah = round(float(m391_birlesik_df["Muavin_Tahmini_Matrah"].sum()), 2) if not m391_birlesik_df.empty else 0.0

    muavin_vs_ozet = pd.DataFrame([
        {
            "Kalem": "İndirilecek KDV (191 Muavin vs Alış XML)",
            "Muavin_Toplam": ind_kdv_muavin,
            "XML_Toplam": ind_kdv_xml,
            "Fark": round(ind_kdv_muavin - ind_kdv_xml, 2),
        },
        {
            "Kalem": "Hesaplanan KDV (391 Muavin vs Satış XML)",
            "Muavin_Toplam": hes_kdv_muavin,
            "XML_Toplam": hes_kdv_xml,
            "Fark": round(hes_kdv_muavin - hes_kdv_xml, 2),
        },
        {
            "Kalem": "Alış Matrah (191 Tahmini vs Alış XML Matrah)",
            "Muavin_Toplam": m191_tahmini_matrah,
            "XML_Toplam": alis_xml_matrah,
            "Fark": round(m191_tahmini_matrah - alis_xml_matrah, 2),
        },
        {
            "Kalem": "Satış Matrah (391 Tahmini vs Satış XML Matrah)",
            "Muavin_Toplam": m391_tahmini_matrah,
            "XML_Toplam": satis_xml_matrah,
            "Fark": round(m391_tahmini_matrah - satis_xml_matrah, 2),
        },
    ])

    uclu_mutabakat_df = pd.DataFrame()
    if beyan_dict is not None:
        m191_108_muavin = (
            round(float(m191_detay_df[m191_detay_df["Hesap_Kodu"].astype(str).str.startswith("191.01")]["Muavin_KDV"].sum()), 2)
            if not m191_detay_df.empty else ind_kdv_muavin
        )
        uclu_mutabakat_df = pd.DataFrame([
            {
                "Kontrol_Kalemi": "Hesaplanan KDV (391 vs Satış XML vs Beyanname)",
                "Muavin": hes_kdv_muavin,
                "XML_Fatura": hes_kdv_xml,
                "Beyanname_PDF": beyan_dict["Beyanname_Hesaplanan_KDV"],
                "Fark_Muavin_vs_Beyan": round(hes_kdv_muavin - beyan_dict["Beyanname_Hesaplanan_KDV"], 2),
                "Fark_XML_vs_Beyan": round(hes_kdv_xml - beyan_dict["Beyanname_Hesaplanan_KDV"], 2),
            },
            {
                "Kontrol_Kalemi": "Yurtiçi İndirilecek KDV 108 (191.01 vs Alış XML vs Beyanname 108)",
                "Muavin": m191_108_muavin,
                "XML_Fatura": ind_kdv_xml,
                "Beyanname_PDF": beyan_dict["Beyanname_108_Yurtici_Ind_KDV"],
                "Fark_Muavin_vs_Beyan": round(m191_108_muavin - beyan_dict["Beyanname_108_Yurtici_Ind_KDV"], 2),
                "Fark_XML_vs_Beyan": round(ind_kdv_xml - beyan_dict["Beyanname_108_Yurtici_Ind_KDV"], 2),
            },
            {
                "Kontrol_Kalemi": "Toplam İndirilecek KDV (191 Tüm Muavin vs Beyanname İndirimler)",
                "Muavin": ind_kdv_muavin,
                "XML_Fatura": ind_kdv_xml,
                "Beyanname_PDF": beyan_dict["Beyanname_Indirimler_Toplam"],
                "Fark_Muavin_vs_Beyan": round(ind_kdv_muavin - beyan_dict["Beyanname_Indirimler_Toplam"], 2),
                "Fark_XML_vs_Beyan": round(ind_kdv_xml - beyan_dict["Beyanname_Indirimler_Toplam"], 2),
            },
        ])

    excel_sheets = {
        "0_Muavin_vs_XML_Ozet": muavin_vs_ozet,
        "0B_Uclu_Mutabakat": uclu_mutabakat_df,
        "1_Muavin_191_Birlesik": m191_birlesik_df,
        "2_Muavin_391_Birlesik": m391_birlesik_df,
        "3_Alis_Mal_ve_Hizmet": alis_mal_hizmet_df,
        "3B_Alis_Mal_Ozet": alis_mal_ozet_df,
        "4_Satis_Mal_ve_Hizmet": satis_kalem_df,
        "5_Alis_XML_FaturaOzet": alis_ozet_df,
        "6_Satis_XML_FaturaOzet": satis_ozet_df,
        "7_Alis_Karsilastirma": alis_kars,
        "8_Satis_Karsilastirma": satis_kars,
        "9_Farkli_Kayitlar": tum_kars[tum_kars["Durum"] != "Uyumlu"] if not tum_kars.empty else pd.DataFrame(),
        "10_Muavin_191_HamDetay": m191_detay_df,
        "11_Muavin_391_HamDetay": m391_detay_df,
        "12_XML_Log": xml_log_df,
        "13_Beyanname_PDF_Satir": beyan_aday_df,
    }
    excel_bytes = build_styled_excel_bytes(excel_sheets)

m1, m2, m3, m4 = st.columns(4)
m1.metric("191 Muavin İnd. KDV", f"{ind_kdv_muavin:,.2f} TL", f"Fark: {ind_kdv_muavin - ind_kdv_xml:,.2f} TL")
m2.metric("Alış XML İnd. KDV", f"{ind_kdv_xml:,.2f} TL", f"{len(alis_ozet_df)} fatura")
m3.metric("391 Muavin Hes. KDV", f"{hes_kdv_muavin:,.2f} TL", f"Fark: {hes_kdv_muavin - hes_kdv_xml:,.2f} TL")
m4.metric("Satış XML Hes. KDV", f"{hes_kdv_xml:,.2f} TL", f"{len(satis_ozet_df)} fatura")

st.download_button(
    label="Denetim Excel Raporunu İndir (.xlsx)",
    data=excel_bytes,
    file_name="aylik_kdv_denetimi_rapor.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    type="primary",
)

tabs = st.tabs([
    "Genel Özet & Mutabakat",
    "191 & 391 Birleşik Muavin",
    "Alış Mal / Hizmet İçeriği",
    "Satış Mal / Hizmet İçeriği",
    "Farklı Kayıtlar & Karşılaştırma",
    "Beyanname PDF & Log",
])

with tabs[0]:
    st.subheader("Muavin ↔ XML Fatura Karşılaştırma Özeti")
    st.dataframe(muavin_vs_ozet, use_container_width=True)
    if not uclu_mutabakat_df.empty:
        st.subheader("Muavin ↔ XML Fatura ↔ Beyanname PDF Üçlü Mutabakat")
        st.dataframe(uclu_mutabakat_df, use_container_width=True)

with tabs[1]:
    st.subheader("191 İndirilecek KDV — Tek Satır Birleşik Muavin")
    st.dataframe(m191_birlesik_df, use_container_width=True)
    st.subheader("391 Hesaplanan KDV — Tek Satır Birleşik Muavin")
    st.dataframe(m391_birlesik_df, use_container_width=True)

with tabs[2]:
    st.subheader("Alış Faturaları — Mal veya Hizmet Özet")
    st.dataframe(alis_mal_ozet_df, use_container_width=True)
    st.subheader("Alış Faturaları — Tüm Mal ve Hizmet Satırları")
    st.dataframe(alis_mal_hizmet_df, use_container_width=True)

with tabs[3]:
    st.subheader("Satış Faturaları — Mal ve Hizmet Satırları")
    st.dataframe(satis_kalem_df, use_container_width=True)
    st.subheader("Satış Faturaları — Fatura Özeti")
    st.dataframe(satis_ozet_df, use_container_width=True)

with tabs[4]:
    fark_df = tum_kars[tum_kars["Durum"] != "Uyumlu"] if not tum_kars.empty else pd.DataFrame()
    st.subheader(f"Uyuşmayan / Kontrol Gerektiren Kayıtlar ({len(fark_df)} adet)")
    st.dataframe(fark_df, use_container_width=True)
    st.subheader("Tüm Alış Karşılaştırması")
    st.dataframe(alis_kars, use_container_width=True)
    st.subheader("Tüm Satış Karşılaştırması")
    st.dataframe(satis_kars, use_container_width=True)

with tabs[5]:
    if not beyan_aday_df.empty:
        st.subheader("Beyanname PDF'den Yakalanan Satırlar")
        st.dataframe(beyan_aday_df, use_container_width=True)
    if not xml_log_df.empty:
        st.subheader("XML İşlem / Uyarı Logları")
        st.dataframe(xml_log_df, use_container_width=True)
    if beyan_aday_df.empty and xml_log_df.empty:
        st.info("Beyanname PDF yüklenmedi veya XML uyarı logu oluşmadı.")
