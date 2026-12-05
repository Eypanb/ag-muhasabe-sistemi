import streamlit as st
import pandas as pd
from datetime import date, datetime, timedelta
from io import BytesIO
import urllib.request
import json
import gspread
import time
import ast

# PDF Üretimi için ReportLab Kütüphanesi
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors

st.set_page_config(
    page_title="Atölye Finans & Google Sheets Cari Defteri",
    page_icon="💼",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ==============================================================================
# GOOGLE SHEETS BAGLANTISI (st.secrets + YEDEK credentials.json)
# ==============================================================================
@st.cache_resource
def get_gsheet_client():
    max_deneme = 3
    for deneme in range(max_deneme):
        try:
            if "gcp_service_account" in st.secrets:
                gc = gspread.service_account_from_dict(dict(st.secrets["gcp_service_account"]))
            else:
                gc = gspread.service_account(filename="credentials.json")
            sh = gc.open("AtolyeDB")
            return sh
        except Exception as e:
            if deneme == max_deneme - 1:
                st.error(
                    f"Google Sheets bağlantı hatası: {e}\n"
                    "Lütfen Streamlit Cloud Secrets / .streamlit/secrets.toml ayarını, "
                    "'AtolyeDB' tablo adını ve servis hesabı paylaşım yetkisini kontrol edin."
                )
                return None
            time.sleep(1)

sh = get_gsheet_client()

# Tablodan Güvenli Veri Çekme Fonksiyonu
def verileri_yukle(sayfa_adi):
    if sh is None:
        return pd.DataFrame()
    for _ in range(3):
        try:
            worksheet = sh.worksheet(sayfa_adi)
            data = worksheet.get_all_records()
            return pd.DataFrame(data)
        except Exception:
            time.sleep(1)
    return pd.DataFrame()

# Tabloya Güvenli Veri Kaydetme / Güncelleme Fonksiyonu
def verileri_kaydet(sayfa_adi, df):
    if sh is not None:
        for _ in range(3):
            try:
                worksheet = sh.worksheet(sayfa_adi)
                worksheet.clear()
                if not df.empty:
                    worksheet.update([df.columns.values.tolist()] + df.astype(str).values.tolist())
                return True
            except Exception:
                time.sleep(1)
        st.error(f"Veri kaydedilemedi ({sayfa_adi}). Lütfen internet bağlantınızı kontrol edin.")
    return False

# İlk Açılışta Verileri Yükle
db_musteriler_df = verileri_yukle("musteri")
db_hareketler_df = verileri_yukle("hareket")
db_gider_df = verileri_yukle("gider")
db_silinenler_df = verileri_yukle("silinenler")

# Tip ve Format Düzeltmeleri
if not db_hareketler_df.empty:
    db_hareketler_df["tutar_tl"] = pd.to_numeric(db_hareketler_df["tutar_tl"], errors="coerce").fillna(0.0)
    db_hareketler_df["doviz_tutar"] = pd.to_numeric(db_hareketler_df["doviz_tutar"], errors="coerce").fillna(0.0)
    db_hareketler_df["kur"] = pd.to_numeric(db_hareketler_df["kur"], errors="coerce").fillna(1.0)
    db_hareketler_df["musteri_id"] = pd.to_numeric(db_hareketler_df["musteri_id"], errors="coerce").fillna(0).astype(int)
    db_hareketler_df["id"] = pd.to_numeric(db_hareketler_df["id"], errors="coerce").fillna(0).astype(int)

if not db_gider_df.empty:
    db_gider_df["Tutar (₺)"] = pd.to_numeric(db_gider_df["Tutar (₺)"], errors="coerce").fillna(0.0)
    db_gider_df["ID"] = pd.to_numeric(db_gider_df["ID"], errors="coerce").fillna(0).astype(int)

if not db_musteriler_df.empty:
    db_musteriler_df["id"] = pd.to_numeric(db_musteriler_df["id"], errors="coerce").fillna(0).astype(int)

if not db_silinenler_df.empty:
    db_silinenler_df["id"] = range(1, len(db_silinenler_df) + 1)

# Varsayılan Kategoriler
MUTS_KATEGORILER = ["Usta Hakedişi / Maaş", "Atölye Elektrik / Su", "Kira", "Hammadde / Malzeme", "Nakliye & Lojistik"]
if not db_gider_df.empty and "Kategori" in db_gider_df.columns:
    MUTS_KATEGORILER = list(set(MUTS_KATEGORILER + db_gider_df["Kategori"].dropna().unique().tolist()))

# ==============================================================================
# OTOMATİK ANLIK KUR ÇEKME FONKSİYONU
# ==============================================================================
def anlik_kur_getir(doviz_cinsi):
    if doviz_cinsi == "TL":
        return 1.0
    try:
        url = "https://open.er-api.com/v6/latest/EUR" if doviz_cinsi == "EUR" else "https://open.er-api.com/v6/latest/USD"
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=3) as response:
            data = json.loads(response.read().decode())
            kur_tl = data["rates"]["TRY"]
            return round(float(kur_tl), 4)
    except Exception:
        return 38.50 if doviz_cinsi == "EUR" else 36.00

# ==============================================================================
# TÜRKÇE KARAKTER DÜZELTME FONKSİYONU (PDF İÇİN)
# ==============================================================================
def tr_fix(text):
    if not isinstance(text, str):
        return str(text)
    mapping = {
        "ç": "c", "Ç": "C", "ğ": "g", "Ğ": "G", "ı": "i", "İ": "I",
        "ö": "o", "Ö": "O", "ş": "s", "Ş": "S", "ü": "u", "Ü": "U",
        "â": "a", "Â": "A", "î": "i", "Î": "I", "û": "u", "Û": "U"
    }
    for k, v in mapping.items():
        text = text.replace(k, v)
    return text

# ==============================================================================
# PDF EKSTRE ÜRETİCİ FONKSİYON
# ==============================================================================
def pdf_ekstre_olustur(musteri_bilgi, hareketler_df, net_bakiye):
    buffer = BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, rightMargin=30, leftMargin=30, topMargin=30, bottomMargin=30)
    story = []

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle("Title", parent=styles["Heading1"], fontSize=18, textColor=colors.HexColor("#1e3a8a"), spaceAfter=6)
    sub_style = ParagraphStyle("Sub", parent=styles["Normal"], fontSize=10, textColor=colors.HexColor("#475569"), spaceAfter=12)

    story.append(Paragraph(tr_fix("<b>ATOLYE CARI HESAP EKSTRESI (GOOGLE SHEETS)</b>"), title_style))
    story.append(Paragraph(tr_fix(f"<b>Müşteri:</b> {musteri_bilgi['ad']} | <b>Tarih:</b> {date.today().strftime('%d.%m.%Y')}"), sub_style))
    story.append(Spacer(1, 10))

    table_data = [[tr_fix("Tarih"), tr_fix("İşlem Yönü"), tr_fix("Açıklama"), tr_fix("Döviz Tutar"), tr_fix("TL Tutar"), tr_fix("Bakiye (TL)")]]
    for _, r in hareketler_df.iterrows():
        yon = "Mal Satisi (+)" if "+" in str(r["islem_turu"]) else "Odeme Alindi (-)"
        doviz_str = f"{float(r.get('doviz_tutar', r['tutar_tl'])):,.2f} {r.get('doviz_cinsi', 'TL')}"
        table_data.append([
            str(r["tarih"]),
            tr_fix(yon),
            tr_fix(str(r["aciklama"])),
            doviz_str,
            f"{float(r['tutar_tl']):,.2f}",
            f"{float(r['Güncel Bakiye (₺)']):,.2f}"
        ])

    t = Table(table_data, colWidths=[65, 95, 140, 75, 75, 75])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1e3a8a")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.whitesmoke),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 8),
        ("BOTTOMPADDING", (0, 0), (-1, 0), 6),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#cbd5e1")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f8fafc")]),
        ("FONTSIZE", (0, 1), (-1, -1), 8),
    ]))
    story.append(t)
    story.append(Spacer(1, 15))

    durum_text = "Musterinin Kalan Borcu" if net_bakiye > 0 else "Hesap Kapali / Alacakli"
    story.append(Paragraph(tr_fix(f"<b>TOPLAM GENEL BAKİYE: {net_bakiye:,.2f} TL</b> ({durum_text})"), ParagraphStyle("Bakiye", parent=styles["Heading2"], textColor=colors.HexColor("#0f172a"))))

    doc.build(story)
    buffer.seek(0)
    return buffer

# ==============================================================================
# SOL MENÜ VE MOBİL GÖRÜNÜM AYARI
# ==============================================================================
with st.sidebar:
    st.title("💼 Atölye Finans")
    st.caption("🟢 Google Sheets Bağlantılı")
    mobil_mod = st.toggle("📱 Telefona Özel Sade Görünüm", value=False)
    st.markdown("---")

    sayfa = st.radio(
        "Modül Seçiniz:",
        [
            "👥 Müşteriler & Cari Ekstreler",
            "💸 Atölye Giderleri & Maliyet",
            "📊 Genel Finans Özet",
            f"🗑️ Silinenler ({len(db_silinenler_df)})"
        ]
    )

    if mobil_mod:
        st.markdown("---")
        with st.expander("📲 Ana Ekrana Ekle"):
            st.write("iPhone (Safari): Alttaki Paylaş tuşuna basıp 'Ana Ekrana Ekle' seçin.")
            st.write("Android (Chrome): Sağ üstteki üç noktaya basıp 'Ana ekrana ekle' seçin.")

# ==============================================================================
# 1. MODÜL: MÜŞTERİLER & DETAYLI CARİ EKSTRE
# ==============================================================================
if sayfa == "👥 Müşteriler & Cari Ekstreler":
    st.title("👥 Müşteri Defteri ve Otomatik Kur Cari Yönetimi")
    st.markdown("---")

    if "aktif_musteri_detay" not in st.session_state:
        st.session_state.aktif_musteri_detay = None

    if st.session_state.aktif_musteri_detay:
        secilen_m_id = st.session_state.aktif_musteri_detay
        secilen_musteri_row = db_musteriler_df[db_musteriler_df["id"] == secilen_m_id]

        if not secilen_musteri_row.empty:
            secilen_musteri = secilen_musteri_row.iloc[0].to_dict()

            if st.button("⬅️ Müşteriler Listesine Dön", type="secondary"):
                st.session_state.aktif_musteri_detay = None
                st.rerun()

            st.markdown("---")
            st.subheader(f"🔍 Müşteri Detayı ve Hesap Akışı: {secilen_musteri['ad']}")

            m_id = int(secilen_musteri["id"])
            m_hareketler = db_hareketler_df[db_hareketler_df["musteri_id"] == m_id].copy() if not db_hareketler_df.empty else pd.DataFrame()

            if not m_hareketler.empty:
                m_hareketler["tarih"] = pd.to_datetime(m_hareketler["tarih"])
                m_hareketler = m_hareketler.sort_values(by="tarih", ascending=True).reset_index(drop=True)
                m_hareketler["tarih"] = m_hareketler["tarih"].dt.strftime("%Y-%m-%d")

                bakiyeler = []
                anlik_bakiye = 0.0
                for _, row in m_hareketler.iterrows():
                    if "+" in str(row["islem_turu"]):
                        anlik_bakiye += float(row["tutar_tl"])
                    else:
                        anlik_bakiye -= float(row["tutar_tl"])
                    bakiyeler.append(anlik_bakiye)
                m_hareketler["Güncel Bakiye (₺)"] = bakiyeler

            toplam_satis = m_hareketler[m_hareketler["islem_turu"].astype(str).str.contains(r"\+")]["tutar_tl"].sum() if not m_hareketler.empty else 0.0
            toplam_odeme = m_hareketler[m_hareketler["islem_turu"].astype(str).str.contains("-")]["tutar_tl"].sum() if not m_hareketler.empty else 0.0
            net_bakiye = toplam_satis - toplam_odeme

            if mobil_mod:
                c1, c2 = st.columns(2)
                c1.metric("Verilen (+)", f"{toplam_satis:,.2f} ₺")
                c2.metric("Alınan (-)", f"{toplam_odeme:,.2f} ₺")
                st.metric("Kalan Borç", f"{net_bakiye:,.2f} ₺")
            else:
                c1, c2, c3 = st.columns(3)
                c1.metric("Verilen Mal / Hizmet (+)", f"{toplam_satis:,.2f} ₺")
                c2.metric("Alınan Ödeme (-)", f"{toplam_odeme:,.2f} ₺")
                c3.metric("Kalan Borç (Bakiye)", f"{net_bakiye:,.2f} ₺", delta="Borçlu" if net_bakiye > 0 else "Ödendi", delta_color="inverse")

            st.markdown("<br>", unsafe_allow_html=True)
            st.markdown(f"##### 📅 {secilen_musteri['ad']} - Zaman Sıralı Cari Ekstre")

            if not m_hareketler.empty:
                if mobil_mod:
                    secilen_satirlar = []
                    for _, row in m_hareketler.iterrows():
                        yon_isaret = "+" if "+" in str(row["islem_turu"]) else "-"
                        m_sol, m_sag = st.columns([3.5, 1.5])
                        m_sol.write(f"**{row['tarih']}** | {yon_isaret}{float(row['tutar_tl']):,.2f} ₺\n\n{row['aciklama']}")
                        if m_sag.checkbox("PDF", key=f"m_chk_{row['id']}"):
                            secilen_satirlar.append(row)
                        st.markdown("<hr style='margin: 4px 0; opacity: 0.15;'>", unsafe_allow_html=True)

                    if secilen_satirlar:
                        secilen_df = pd.DataFrame(secilen_satirlar)
                        pdf_data = pdf_ekstre_olustur(secilen_musteri, secilen_df, net_bakiye)
                        st.download_button(
                            label=f"📄 {len(secilen_satirlar)} Kalem PDF İndir",
                            data=pdf_data,
                            file_name=f"{secilen_musteri['ad']}_Secilen_Ekstre.pdf",
                            mime="application/pdf",
                            type="primary",
                            use_container_width=True
                        )

                    st.markdown("---")
                    hareket_secenek = {
                        f"#{int(r['id'])} | {r['tarih']} | {float(r['tutar_tl']):,.2f} ₺ | {r['aciklama']}": int(r["id"])
                        for _, r in m_hareketler.iterrows()
                    }
                    sil_h_sec = st.selectbox("Silinecek hareketi seçin", options=list(hareket_secenek.keys()))
                    if st.button("🗑️ Seçili Hareketi Sil", key="m_del_h_btn"):
                        sil_hid = hareket_secenek[sil_h_sec]
                        sil_row = db_hareketler_df[db_hareketler_df["id"] == sil_hid].iloc[0]
                        yeni_cop = {
                            "Silinme Zamanı": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                            "Modül": "Hareket",
                            "Orijinal ID": sil_row["id"],
                            "Açıklama / Taraf": f"{secilen_musteri['ad']} - {sil_row['aciklama']}",
                            "Tutar (₺)": sil_row["tutar_tl"],
                            "Tüm Veri": str(sil_row.to_dict())
                        }
                        guncel_cop_df = pd.concat([db_silinenler_df, pd.DataFrame([yeni_cop])], ignore_index=True)
                        verileri_kaydet("silinenler", guncel_cop_df)
                        guncel_h_df = db_hareketler_df[db_hareketler_df["id"] != sil_hid]
                        verileri_kaydet("hareket", guncel_h_df)
                        st.rerun()
                else:
                    th0, th1, th2, th3, th4, th5, th6 = st.columns([0.5, 1.2, 2.0, 1.8, 1.4, 1.4, 0.6])
                    th0.markdown("**Seç**")
                    th1.markdown("**Tarih**")
                    th2.markdown("**İşlem Yönü**")
                    th3.markdown("**Açıklama / Döviz**")
                    th4.markdown("**TL Tutar**")
                    th5.markdown("**Kalan Borç**")
                    th6.markdown("**Sil**")
                    st.markdown("---")

                    secilen_satirlar = []
                    for _, row in m_hareketler.iterrows():
                        r0, r1, r2, r3, r4, r5, r6 = st.columns([0.5, 1.2, 2.0, 1.8, 1.4, 1.4, 0.6])

                        is_checked = r0.checkbox("Seç", key=f"chk_{row['id']}", label_visibility="collapsed")
                        if is_checked:
                            secilen_satirlar.append(row)

                        r1.write(str(row["tarih"]))
                        if "+" in str(row["islem_turu"]):
                            r2.markdown("➕ **Mal Satışı (Borç)**")
                        else:
                            r2.markdown("➖ **Ödeme Alındı**")

                        d_cinsi = row.get("doviz_cinsi", "TL")
                        d_tutar = float(row.get("doviz_tutar", row["tutar_tl"]))
                        kur_degeri = float(row.get("kur", 1.0))

                        if d_cinsi != "TL":
                            r3.write(f"{row['aciklama']} ({d_tutar:,.2f} {d_cinsi} @ {kur_degeri} TL)")
                        else:
                            r3.write(str(row["aciklama"]))

                        if "+" in str(row["islem_turu"]):
                            r4.markdown(f"+{float(row['tutar_tl']):,.2f} ₺")
                        else:
                            r4.markdown(f"-{float(row['tutar_tl']):,.2f} ₺")

                        r5.write(f"**{float(row['Güncel Bakiye (₺)']):,.2f} ₺**")

                        if r6.button("🗑️", key=f"del_h_{row['id']}"):
                            yeni_cop = {
                                "Silinme Zamanı": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                "Modül": "Hareket",
                                "Orijinal ID": row["id"],
                                "Açıklama / Taraf": f"{secilen_musteri['ad']} - {row['aciklama']}",
                                "Tutar (₺)": row["tutar_tl"],
                                "Tüm Veri": str(row.to_dict())
                            }
                            guncel_cop_df = pd.concat([db_silinenler_df, pd.DataFrame([yeni_cop])], ignore_index=True)
                            verileri_kaydet("silinenler", guncel_cop_df)

                            guncel_h_df = db_hareketler_df[db_hareketler_df["id"] != row["id"]]
                            verileri_kaydet("hareket", guncel_h_df)
                            st.rerun()
                        st.markdown("<hr style='margin: 4px 0; opacity: 0.15;'>", unsafe_allow_html=True)

                    st.markdown("<br>", unsafe_allow_html=True)

                    if secilen_satirlar:
                        secilen_df = pd.DataFrame(secilen_satirlar)
                        pdf_data = pdf_ekstre_olustur(secilen_musteri, secilen_df, net_bakiye)
                        st.download_button(
                            label=f"📄 İşaretlenen {len(secilen_satirlar)} Kalemi PDF Ekstre Olarak İndir",
                            data=pdf_data,
                            file_name=f"{secilen_musteri['ad']}_Secilen_Ekstre.pdf",
                            mime="application/pdf",
                            type="primary"
                        )
                    else:
                        st.info("💡 PDF çıktısı almak için yukarıdaki listeden en az bir satır işaretleyin.")
            else:
                st.info("Bu müşteriye ait hareket bulunmuyor.")

            st.markdown("<br>", unsafe_allow_html=True)

            with st.expander(f"➕ {secilen_musteri['ad']} Hesabına Otomatik Kurlu Yeni Hareket İşle", expanded=not mobil_mod):
                with st.form("form_yeni_hareket", clear_on_submit=False):
                    if mobil_mod:
                        h_tarih = st.date_input("Tarih", value=date.today())
                        h_tur = st.selectbox("İşlem Yönü", ["Mal / Hizmet Satışı (+ Borç Yazıldı)", "Ödeme Alındı (- Borç Düşüldü)"])
                        h_doviz_cinsi = st.selectbox("Para Birimi", ["TL", "EUR", "USD"])
                        anlik_kur = anlik_kur_getir(h_doviz_cinsi)
                        h_doviz_tutar = st.number_input("Döviz / İşlem Tutarı", min_value=0.0, step=100.0)
                        h_kur = st.number_input("Anlık Kur (1 Birim = ? TL)", value=anlik_kur, step=0.01)
                        h_aciklama = st.text_input("Açıklama / Teklif Detayı")
                    else:
                        hc1, hc2, hc3, hc4 = st.columns(4)
                        with hc1:
                            h_tarih = st.date_input("Tarih", value=date.today())
                            h_tur = st.selectbox("İşlem Yönü", ["Mal / Hizmet Satışı (+ Borç Yazıldı)", "Ödeme Alındı (- Borç Düşüldü)"])
                        with hc2:
                            h_doviz_cinsi = st.selectbox("Para Birimi", ["TL", "EUR", "USD"])
                        with hc3:
                            anlik_kur = anlik_kur_getir(h_doviz_cinsi)
                            h_doviz_tutar = st.number_input("Döviz / İşlem Tutarı", min_value=0.0, step=100.0)
                            h_kur = st.number_input("Anlık Kur (1 Birim = ? TL)", value=anlik_kur, step=0.01)
                        with hc4:
                            h_aciklama = st.text_input("Açıklama / Teklif Detayı")

                    kaydet_butonu = st.form_submit_button("💾 Otomatik Kurlu Kaydet", type="primary")
                    if kaydet_butonu:
                        if h_doviz_tutar > 0:
                            gercek_kur = 1.0 if h_doviz_cinsi == "TL" else h_kur
                            hesaplanan_tl = h_doviz_tutar * gercek_kur

                            yeni_hid = int(db_hareketler_df["id"].max() + 1) if not db_hareketler_df.empty else 101
                            yeni_h = {
                                "id": yeni_hid,
                                "musteri_id": m_id,
                                "tarih": str(h_tarih),
                                "islem_turu": h_tur,
                                "tutar_tl": hesaplanan_tl,
                                "doviz_cinsi": h_doviz_cinsi,
                                "doviz_tutar": h_doviz_tutar,
                                "kur": gercek_kur,
                                "aciklama": h_aciklama
                            }
                            guncel_h_df = pd.concat([db_hareketler_df, pd.DataFrame([yeni_h])], ignore_index=True)
                            verileri_kaydet("hareket", guncel_h_df)
                            st.success(f"İşlem eklendi! Otomatik Kur: {gercek_kur} TL | Toplam Karşılık: {hesaplanan_tl:,.2f} TL")
                            st.rerun()

    else:
        st.subheader("📋 Müşteri Genel Durum Listesi")

        with st.form("form_yeni_m_satir", clear_on_submit=True):
            if mobil_mod:
                y_ad = st.text_input("Müşteri Firma Adı", placeholder="Firma Adı", label_visibility="collapsed")
                y_tel = st.text_input("Telefon", placeholder="Telefon", label_visibility="collapsed")
                y_adres = st.text_input("Adres", placeholder="Adres", label_visibility="collapsed")
                ekle_m_basildi = st.form_submit_button("➕ Müşteri Ekle", type="primary", use_container_width=True)
            else:
                mc1, mc2, mc3, mc4 = st.columns([2, 1.5, 2.5, 1])
                with mc1:
                    y_ad = st.text_input("Müşteri Firma Adı", placeholder="Firma Adı", label_visibility="collapsed")
                with mc2:
                    y_tel = st.text_input("Telefon", placeholder="Telefon", label_visibility="collapsed")
                with mc3:
                    y_adres = st.text_input("Adres", placeholder="Adres", label_visibility="collapsed")
                with mc4:
                    ekle_m_basildi = st.form_submit_button("➕ Müşteri Ekle", type="primary")

            if ekle_m_basildi:
                if y_ad:
                    yeni_id = int(db_musteriler_df["id"].max() + 1) if not db_musteriler_df.empty else 1
                    yeni_m = {"id": yeni_id, "ad": y_ad, "telefon": y_tel, "adres": y_adres}
                    guncel_m_df = pd.concat([db_musteriler_df, pd.DataFrame([yeni_m])], ignore_index=True)
                    verileri_kaydet("musteri", guncel_m_df)
                    st.success("Müşteri eklendi!")
                    st.rerun()
                else:
                    st.warning("Lütfen müşteri firma adını girin.")

        st.markdown("---")

        if db_musteriler_df.empty:
            st.info("Henüz kayıtlı müşteri bulunmuyor.")
        else:
            musteri_listesi = db_musteriler_df.to_dict("records")

            if mobil_mod:
                for m in musteri_listesi:
                    m_id = int(m["id"])
                    m_hareketleri = db_hareketler_df[db_hareketler_df["musteri_id"] == m_id] if not db_hareketler_df.empty else pd.DataFrame()
                    toplam_satis = 0.0
                    toplam_odeme = 0.0
                    if not m_hareketleri.empty:
                        for _, row in m_hareketleri.iterrows():
                            if "+" in str(row["islem_turu"]):
                                toplam_satis += float(row["tutar_tl"])
                            else:
                                toplam_odeme += float(row["tutar_tl"])
                    bakiye = toplam_satis - toplam_odeme

                    m_sol, m_sag = st.columns([3.5, 1.5])
                    m_sol.write(f"**{m['ad']}**\n\nKalan: **{bakiye:,.0f} ₺**")
                    if m_sag.button("Detay", key=f"m_detay_m_{m_id}"):
                        st.session_state.aktif_musteri_detay = m_id
                        st.rerun()
                    st.markdown("<hr style='margin: 4px 0; opacity: 0.15;'>", unsafe_allow_html=True)

                st.markdown("---")
                musteri_secenek = {f"#{int(m['id'])} - {m['ad']}": int(m["id"]) for m in musteri_listesi}
                sil_m_sec = st.selectbox("Silinecek müşteriyi seçin", options=list(musteri_secenek.keys()))
                if st.button("🗑️ Seçili Müşteriyi Arşive Taşı", key="m_del_m_btn"):
                    sil_mid = musteri_secenek[sil_m_sec]
                    sil_m = db_musteriler_df[db_musteriler_df["id"] == sil_mid].iloc[0].to_dict()
                    m_h = db_hareketler_df[db_hareketler_df["musteri_id"] == sil_mid] if not db_hareketler_df.empty else pd.DataFrame()
                    s_t = m_h[m_h["islem_turu"].astype(str).str.contains(r"\+")]["tutar_tl"].sum() if not m_h.empty else 0.0
                    o_t = m_h[m_h["islem_turu"].astype(str).str.contains("-")]["tutar_tl"].sum() if not m_h.empty else 0.0
                    yeni_cop = {
                        "Silinme Zamanı": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        "Modül": "Müşteri",
                        "Orijinal ID": sil_mid,
                        "Açıklama / Taraf": f"{sil_m['ad']} (Müşteri)",
                        "Tutar (₺)": s_t - o_t,
                        "Tüm Veri": str(sil_m)
                    }
                    guncel_cop_df = pd.concat([db_silinenler_df, pd.DataFrame([yeni_cop])], ignore_index=True)
                    verileri_kaydet("silinenler", guncel_cop_df)
                    guncel_m_df = db_musteriler_df[db_musteriler_df["id"] != sil_mid]
                    verileri_kaydet("musteri", guncel_m_df)
                    st.rerun()
            else:
                m_th1, m_th2, m_th3, m_th4, m_th5, m_th6, m_th7, m_th8 = st.columns([0.8, 2.2, 1.5, 1.8, 1.2, 1.2, 0.6, 0.6])
                m_th1.markdown("**ID**")
                m_th2.markdown("**Müşteri Firma Adı**")
                m_th3.markdown("**Telefon**")
                m_th4.markdown("**Adres**")
                m_th5.markdown("**Toplam Satış**")
                m_th6.markdown("**Kalan Borç**")
                m_th7.markdown("**Detay**")
                m_th8.markdown("**Sil**")
                st.markdown("---")

                for m in musteri_listesi:
                    m_id = int(m["id"])
                    m_hareketleri = db_hareketler_df[db_hareketler_df["musteri_id"] == m_id] if not db_hareketler_df.empty else pd.DataFrame()

                    toplam_satis = 0.0
                    toplam_odeme = 0.0
                    if not m_hareketleri.empty:
                        for _, row in m_hareketleri.iterrows():
                            if "+" in str(row["islem_turu"]):
                                toplam_satis += float(row["tutar_tl"])
                            else:
                                toplam_odeme += float(row["tutar_tl"])
                    bakiye = toplam_satis - toplam_odeme

                    m_r1, m_r2, m_r3, m_r4, m_r5, m_r6, m_r7, m_r8 = st.columns([0.8, 2.2, 1.5, 1.8, 1.2, 1.2, 0.6, 0.6])
                    m_r1.write(str(m_id))
                    m_r2.write(f"**{m['ad']}**")
                    m_r3.write(str(m["telefon"]))
                    m_r4.write(str(m["adres"]))
                    m_r5.write(f"{toplam_satis:,.0f} ₺")
                    m_r6.write(f"{bakiye:,.0f} ₺")

                    if m_r7.button("🔍", key=f"detay_m_{m_id}", help=f"'{m['ad']}' detayını aç"):
                        st.session_state.aktif_musteri_detay = m_id
                        st.rerun()

                    if m_r8.button("🗑️", key=f"del_m_{m_id}", help="Müşteriyi sil ve çöp kutusuna taşı"):
                        yeni_cop = {
                            "Silinme Zamanı": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                            "Modül": "Müşteri",
                            "Orijinal ID": m_id,
                            "Açıklama / Taraf": f"{m['ad']} (Müşteri)",
                            "Tutar (₺)": bakiye,
                            "Tüm Veri": str(m)
                        }
                        guncel_cop_df = pd.concat([db_silinenler_df, pd.DataFrame([yeni_cop])], ignore_index=True)
                        verileri_kaydet("silinenler", guncel_cop_df)

                        guncel_m_df = db_musteriler_df[db_musteriler_df["id"] != m_id]
                        verileri_kaydet("musteri", guncel_m_df)

                        st.success(f"'{m['ad']}' arşive kaldırıldı!")
                        st.rerun()
                    st.markdown("<hr style='margin: 4px 0; opacity: 0.15;'>", unsafe_allow_html=True)

# ==============================================================================
# 2. MODÜL: 💸 ATÖLYE GİDERLERİ & KATEGORİ YÖNETİMİ
# ==============================================================================
elif sayfa == "💸 Atölye Giderleri & Maliyet":
    st.title("💸 Atölye Giderleri ve Kategori Yönetimi")
    st.markdown("---")

    if "aktif_kategori_detay" not in st.session_state:
        st.session_state.aktif_kategori_detay = None

    if st.session_state.aktif_kategori_detay:
        secilen_kategori = st.session_state.aktif_kategori_detay

        if st.button("⬅️ Kategoriler Listesine Dön", type="secondary"):
            st.session_state.aktif_kategori_detay = None
            st.rerun()

        st.markdown("---")
        st.subheader(f"📂 Kategori Detayı: {secilen_kategori}")

        secilen_kat_giderleri = db_gider_df[db_gider_df["Kategori"] == secilen_kategori].copy() if not db_gider_df.empty else pd.DataFrame()

        if not secilen_kat_giderleri.empty:
            if mobil_mod:
                for _, r in secilen_kat_giderleri.iterrows():
                    st.write(f"**{r['Tarih']}** | **{float(r['Tutar (₺)']):,.2f} ₺**\n\n{r['Açıklama']}")
                    st.markdown("<hr style='margin: 4px 0; opacity: 0.15;'>", unsafe_allow_html=True)

                gider_secenek = {
                    f"#{int(r['ID'])} | {r['Tarih']} | {float(r['Tutar (₺)']):,.2f} ₺ | {r['Açıklama']}": int(r["ID"])
                    for _, r in secilen_kat_giderleri.iterrows()
                }
                sil_g_sec = st.selectbox("Silinecek harcamayı seçin", options=list(gider_secenek.keys()))
                if st.button("🗑️ Seçili Harcamayı Sil", key="m_del_g_btn"):
                    sil_gid = gider_secenek[sil_g_sec]
                    sil_r = db_gider_df[db_gider_df["ID"] == sil_gid].iloc[0]
                    yeni_cop = {
                        "Silinme Zamanı": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        "Modül": "Gider",
                        "Orijinal ID": sil_r["ID"],
                        "Açıklama / Taraf": f"{sil_r['Kategori']} - {sil_r['Açıklama']}",
                        "Tutar (₺)": sil_r["Tutar (₺)"],
                        "Tüm Veri": str(sil_r.to_dict())
                    }
                    guncel_cop_df = pd.concat([db_silinenler_df, pd.DataFrame([yeni_cop])], ignore_index=True)
                    verileri_kaydet("silinenler", guncel_cop_df)
                    guncel_g_df = db_gider_df[db_gider_df["ID"] != sil_gid]
                    verileri_kaydet("gider", guncel_g_df)
                    st.rerun()
            else:
                th1, th2, th3, th4, th5 = st.columns([1, 1.5, 2.5, 1.5, 0.8])
                th1.markdown("**ID**")
                th2.markdown("**Tarih**")
                th3.markdown("**Açıklama**")
                th4.markdown("**Tutar (₺)**")
                th5.markdown("**Sil**")
                st.markdown("---")

                for _, r in secilen_kat_giderleri.iterrows():
                    r1, r2, r3, r4, r5 = st.columns([1, 1.5, 2.5, 1.5, 0.8])
                    r1.write(str(r["ID"]))
                    r2.write(str(r["Tarih"]))
                    r3.write(str(r["Açıklama"]))
                    r4.write(f"**{float(r['Tutar (₺)']):,.2f} ₺**")

                    if r5.button("🗑️", key=f"del_g_{r['ID']}"):
                        yeni_cop = {
                            "Silinme Zamanı": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                            "Modül": "Gider",
                            "Orijinal ID": r["ID"],
                            "Açıklama / Taraf": f"{r['Kategori']} - {r['Açıklama']}",
                            "Tutar (₺)": r["Tutar (₺)"],
                            "Tüm Veri": str(r.to_dict())
                        }
                        guncel_cop_df = pd.concat([db_silinenler_df, pd.DataFrame([yeni_cop])], ignore_index=True)
                        verileri_kaydet("silinenler", guncel_cop_df)

                        guncel_g_df = db_gider_df[db_gider_df["ID"] != r["ID"]]
                        verileri_kaydet("gider", guncel_g_df)
                        st.rerun()
                    st.markdown("<hr style='margin: 4px 0; opacity: 0.15;'>", unsafe_allow_html=True)
        else:
            st.info(f"'{secilen_kategori}' kategorisine ait henüz kayıtlı bir gider bulunmuyor.")

        st.markdown("<br>", unsafe_allow_html=True)

        with st.expander(f"➕ '{secilen_kategori}' Kategorisine Yeni Harcama Ekle", expanded=True):
            with st.form(f"form_gider_{secilen_kategori}", clear_on_submit=True):
                if mobil_mod:
                    g_tarih = st.date_input("Harcama Tarihi", value=date.today())
                    g_tutar = st.number_input("Tutar (₺)", min_value=0.0, step=100.0)
                    g_aciklama = st.text_input("Açıklama / Fatura Detayı")
                else:
                    gc1, gc2, gc3 = st.columns(3)
                    with gc1:
                        g_tarih = st.date_input("Harcama Tarihi", value=date.today())
                    with gc2:
                        g_tutar = st.number_input("Tutar (₺)", min_value=0.0, step=100.0)
                    with gc3:
                        g_aciklama = st.text_input("Açıklama / Fatura Detayı")

                if st.form_submit_button("💾 Gideri Kaydet", type="primary"):
                    if g_tutar > 0:
                        yeni_gid_id = int(db_gider_df["ID"].max() + 1) if not db_gider_df.empty else 1
                        yeni_gider_kayit = {
                            "ID": yeni_gid_id,
                            "Tarih": str(g_tarih),
                            "Kategori": secilen_kategori,
                            "Tutar (₺)": g_tutar,
                            "Açıklama": g_aciklama
                        }
                        guncel_g_df = pd.concat([db_gider_df, pd.DataFrame([yeni_gider_kayit])], ignore_index=True)
                        verileri_kaydet("gider", guncel_g_df)
                        st.success("Harcama eklendi!")
                        st.rerun()

    else:
        st.subheader("📂 Gider Kategorileri ve Toplam Harcamalar")

        with st.form("form_yeni_kategori_satir", clear_on_submit=True):
            if mobil_mod:
                yeni_kat_ad = st.text_input("Yeni Kategori Adı", placeholder="Örn: Atölye Bakım, Sigorta vb.", label_visibility="collapsed")
                ekle_basildi = st.form_submit_button("➕ Kategori Ekle", type="primary", use_container_width=True)
            else:
                kc1, kc2 = st.columns([4, 1])
                with kc1:
                    yeni_kat_ad = st.text_input("Yeni Kategori Adı", placeholder="Örn: Atölye Bakım, Sigorta vb.", label_visibility="collapsed")
                with kc2:
                    ekle_basildi = st.form_submit_button("➕ Kategori Ekle", type="primary")

            if ekle_basildi:
                if yeni_kat_ad and yeni_kat_ad not in MUTS_KATEGORILER:
                    MUTS_KATEGORILER.append(yeni_kat_ad)
                    st.success(f"'{yeni_kat_ad}' kategorisi eklendi!")
                    st.rerun()
                elif not yeni_kat_ad:
                    st.warning("Lütfen bir kategori adı girin.")
                else:
                    st.warning("Bu kategori zaten mevcut.")

        st.markdown("---")

        if mobil_mod:
            for kat in MUTS_KATEGORILER:
                kat_harcamalari = db_gider_df[db_gider_df["Kategori"] == kat] if not db_gider_df.empty else pd.DataFrame()
                kat_toplam = kat_harcamalari["Tutar (₺)"].sum() if not kat_harcamalari.empty else 0.0

                k_sol, k_sag = st.columns([3.5, 1.5])
                k_sol.write(f"**{kat}**\n\nToplam: **{kat_toplam:,.2f} ₺**")
                if k_sag.button("Detay", key=f"m_detay_kat_{kat}"):
                    st.session_state.aktif_kategori_detay = kat
                    st.rerun()
                st.markdown("<hr style='margin: 4px 0; opacity: 0.15;'>", unsafe_allow_html=True)

            st.markdown("---")
            sil_k_sec = st.selectbox("Silinecek kategoriyi seçin", options=MUTS_KATEGORILER)
            if st.button("🗑️ Seçili Kategoriyi Sil", key="m_del_k_btn"):
                kat_harcamalari = db_gider_df[db_gider_df["Kategori"] == sil_k_sec] if not db_gider_df.empty else pd.DataFrame()
                if not kat_harcamalari.empty:
                    yeni_copler = []
                    for _, r in kat_harcamalari.iterrows():
                        yeni_copler.append({
                            "Silinme Zamanı": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                            "Modül": "Gider (Silinen Kategori)",
                            "Orijinal ID": r["ID"],
                            "Açıklama / Taraf": f"{r['Kategori']} - {r['Açıklama']}",
                            "Tutar (₺)": r["Tutar (₺)"],
                            "Tüm Veri": str(r.to_dict())
                        })
                    guncel_cop_df = pd.concat([db_silinenler_df, pd.DataFrame(yeni_copler)], ignore_index=True)
                    verileri_kaydet("silinenler", guncel_cop_df)
                    guncel_g_df = db_gider_df[db_gider_df["Kategori"] != sil_k_sec]
                    verileri_kaydet("gider", guncel_g_df)
                MUTS_KATEGORILER.remove(sil_k_sec)
                st.rerun()
        else:
            kt_h1, kt_h2, kt_h3, kt_h4 = st.columns([2.5, 1.5, 0.8, 0.8])
            kt_h1.markdown("**Kategori Adı**")
            kt_h2.markdown("**Toplam Harcama**")
            kt_h3.markdown("**Detay**")
            kt_h4.markdown("**Sil**")
            st.markdown("---")

            for kat in MUTS_KATEGORILER:
                kat_harcamalari = db_gider_df[db_gider_df["Kategori"] == kat] if not db_gider_df.empty else pd.DataFrame()
                kat_toplam = kat_harcamalari["Tutar (₺)"].sum() if not kat_harcamalari.empty else 0.0

                kr1, kr2, kr3, kr4 = st.columns([2.5, 1.5, 0.8, 0.8])
                kr1.write(f"**{kat}**")
                kr2.write(f"{kat_toplam:,.2f} ₺")

                if kr3.button("🔍", key=f"detay_kat_{kat}", help=f"'{kat}' detayını aç"):
                    st.session_state.aktif_kategori_detay = kat
                    st.rerun()

                if kr4.button("🗑️", key=f"del_kat_{kat}", help=f"'{kat}' kategorisini sil"):
                    if not kat_harcamalari.empty:
                        yeni_copler = []
                        for _, r in kat_harcamalari.iterrows():
                            yeni_copler.append({
                                "Silinme Zamanı": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                "Modül": "Gider (Silinen Kategori)",
                                "Orijinal ID": r["ID"],
                                "Açıklama / Taraf": f"{r['Kategori']} - {r['Açıklama']}",
                                "Tutar (₺)": r["Tutar (₺)"],
                                "Tüm Veri": str(r.to_dict())
                            })
                        guncel_cop_df = pd.concat([db_silinenler_df, pd.DataFrame(yeni_copler)], ignore_index=True)
                        verileri_kaydet("silinenler", guncel_cop_df)

                        guncel_g_df = db_gider_df[db_gider_df["Kategori"] != kat]
                        verileri_kaydet("gider", guncel_g_df)

                    MUTS_KATEGORILER.remove(kat)
                    st.success(f"'{kat}' kategorisi silindi!")
                    st.rerun()
                st.markdown("<hr style='margin: 4px 0; opacity: 0.15;'>", unsafe_allow_html=True)

# ==============================================================================
# 3. MODÜL: 📊 GELİŞMİŞ GENEL FİNANS ÖZETİ VE FİLTRELEME
# ==============================================================================
elif sayfa == "📊 Genel Finans Özet":
    st.title("📊 Genel İşletme Finans Özet & Raporlama")
    st.markdown("---")

    st.subheader("📅 Tarih Aralığı Süzgeci")
    f_col1, f_col2, f_col3 = st.columns([1.5, 1.5, 2])

    with f_col1:
        filtre_turu = st.selectbox("Hızlı Tarih Seçimi:", ["Tüm Zamanlar", "Bu Ay", "Geçen Ay", "Son 30 Gün", "Özel Tarih Aralığı"])

    bugun = date.today()
    if filtre_turu == "Tüm Zamanlar":
        bas_tarih = date(2020, 1, 1)
        bit_tarih = bugun
    elif filtre_turu == "Bu Ay":
        bas_tarih = date(bugun.year, bugun.month, 1)
        bit_tarih = bugun
    elif filtre_turu == "Geçen Ay":
        ilk_gun = date(bugun.year, bugun.month, 1)
        gecen_ay_son = ilk_gun - timedelta(days=1)
        bas_tarih = date(gecen_ay_son.year, gecen_ay_son.month, 1)
        bit_tarih = gecen_ay_son
    elif filtre_turu == "Son 30 Gün":
        bas_tarih = bugun - timedelta(days=30)
        bit_tarih = bugun
    else:
        with f_col2:
            bas_tarih = st.date_input("Başlangıç Tarihi", value=bugun - timedelta(days=30))
        with f_col3:
            bit_tarih = st.date_input("Bitiş Tarihi", value=bugun)

    st.markdown("---")

    f_hareketler = db_hareketler_df.copy() if not db_hareketler_df.empty else pd.DataFrame()
    if not f_hareketler.empty:
        f_hareketler["tarih_dt"] = pd.to_datetime(f_hareketler["tarih"], errors="coerce").dt.date
        f_hareketler = f_hareketler[(f_hareketler["tarih_dt"] >= bas_tarih) & (f_hareketler["tarih_dt"] <= bit_tarih)]

    f_giderler = db_gider_df.copy() if not db_gider_df.empty else pd.DataFrame()
    if not f_giderler.empty:
        f_giderler["tarih_dt"] = pd.to_datetime(f_giderler["Tarih"], errors="coerce").dt.date
        f_giderler = f_giderler[(f_giderler["tarih_dt"] >= bas_tarih) & (f_giderler["tarih_dt"] <= bit_tarih)]

    toplam_satis = f_hareketler[f_hareketler["islem_turu"].astype(str).str.contains(r"\+")]["tutar_tl"].sum() if not f_hareketler.empty else 0.0
    toplam_tahsilat = f_hareketler[f_hareketler["islem_turu"].astype(str).str.contains("-")]["tutar_tl"].sum() if not f_hareketler.empty else 0.0
    toplam_gider = f_giderler["Tutar (₺)"].sum() if not f_giderler.empty else 0.0

    genel_borc_tum = db_hareketler_df[db_hareketler_df["islem_turu"].astype(str).str.contains(r"\+")]["tutar_tl"].sum() if not db_hareketler_df.empty else 0.0
    genel_tahsilat_tum = db_hareketler_df[db_hareketler_df["islem_turu"].astype(str).str.contains("-")]["tutar_tl"].sum() if not db_hareketler_df.empty else 0.0
    toplam_alacak = genel_borc_tum - genel_tahsilat_tum
    net_nakit_akisi = toplam_tahsilat - toplam_gider

    if mobil_mod:
        m1, m2 = st.columns(2)
        m1.metric("Satış (+)", f"{toplam_satis:,.2f} ₺")
        m2.metric("Tahsilat (-)", f"{toplam_tahsilat:,.2f} ₺")
        m3, m4 = st.columns(2)
        m3.metric("Gider", f"{toplam_gider:,.2f} ₺")
        m4.metric("Net Nakit", f"{net_nakit_akisi:,.2f} ₺")
        st.metric("Toplam Alacak", f"{toplam_alacak:,.2f} ₺")
    else:
        m1, m2, m3, m4, m5 = st.columns(5)
        m1.metric("Verilen Mal/Hizmet", f"{toplam_satis:,.2f} ₺")
        m2.metric("Tahsil Edilen Tutar", f"{toplam_tahsilat:,.2f} ₺")
        m3.metric("Yapılan Harcama (Gider)", f"{toplam_gider:,.2f} ₺")
        m4.metric("Dönem Net Nakit Akışı", f"{net_nakit_akisi:,.2f} ₺", delta="Pozitif" if net_nakit_akisi >= 0 else "Negatif")
        m5.metric("Piyasadaki Toplam Alacak", f"{toplam_alacak:,.2f} ₺")

    st.markdown("---")

    g_col1, g_col2 = st.columns(2)

    with g_col1:
        st.subheader("📊 Kategori Bazlı Gider Dağılımı")
        if not f_giderler.empty:
            gider_kat_summary = f_giderler.groupby("Kategori")["Tutar (₺)"].sum().reset_index()
            st.bar_chart(data=gider_kat_summary, x="Kategori", y="Tutar (₺)", color="#ef4444")
        else:
            st.info("Seçilen tarih aralığında gider kaydı bulunmuyor.")

    with g_col2:
        st.subheader("💵 Döviz Cinsine Göre İşlem Hacimleri")
        if not f_hareketler.empty:
            doviz_summary = f_hareketler.groupby("doviz_cinsi")["doviz_tutar"].sum().reset_index()
            st.bar_chart(data=doviz_summary, x="doviz_cinsi", y="doviz_tutar", color="#3b82f6")
        else:
            st.info("Seçilen tarih aralığında işlem kaydı bulunmuyor.")

    st.markdown("---")

    d_col1, d_col2 = st.columns(2)

    with d_col1:
        st.subheader("🚨 En Yüksek Borcu Olan Müşteriler (Risk Yönetimi)")
        if not db_musteriler_df.empty:
            alacak_listesi = []
            for _, m in db_musteriler_df.iterrows():
                m_id = int(m["id"])
                m_h = db_hareketler_df[db_hareketler_df["musteri_id"] == m_id] if not db_hareketler_df.empty else pd.DataFrame()

                satis = m_h[m_h["islem_turu"].astype(str).str.contains(r"\+")]["tutar_tl"].sum() if not m_h.empty else 0.0
                odeme = m_h[m_h["islem_turu"].astype(str).str.contains("-")]["tutar_tl"].sum() if not m_h.empty else 0.0
                bakiye = satis - odeme
                if bakiye > 0:
                    alacak_listesi.append({"Müşteri Adı": m["ad"], "Kalan Borç (₺)": bakiye})

            if alacak_listesi:
                df_alacak = pd.DataFrame(alacak_listesi).sort_values(by="Kalan Borç (₺)", ascending=False).head(5)
                st.dataframe(df_alacak, use_container_width=True, hide_index=True)
            else:
                st.success("Tebrikler! Dışarıda alacağınız bulunan müşteri yok.")
        else:
            st.info("Kayıtlı müşteri bulunmuyor.")

    with d_col2:
        st.subheader("📋 Seçilen Dönemin Tüm Hareket Özeti")
        if not f_hareketler.empty:
            ozet_tablo = f_hareketler[["tarih", "islem_turu", "aciklama", "tutar_tl"]].copy()
            ozet_tablo.columns = ["Tarih", "İşlem Türü", "Açıklama", "Tutar (₺)"]
            st.dataframe(ozet_tablo, use_container_width=True, hide_index=True)
        else:
            st.info("Seçilen dönemde hareket bulunmuyor.")

# ==============================================================================
# 4. MODÜL: 🗑️ SİLİNENLER (GERİ DÖNÜŞÜM KUTUSU)
# ==============================================================================
else:
    st.title("🗑️ Silinen Kayıtlar (Geri Dönüşüm Kutusu)")
    st.markdown("---")

    if db_silinenler_df.empty:
        st.success("🎉 Geri dönüşüm kutusu tertemiz! Silinen hiçbir kayıt yok.")
    elif mobil_mod:
        cop_secenek = {
            f"{c_row.get('Modül', '')} | {float(c_row.get('Tutar (₺)', 0)):,.2f} ₺ | {c_row.get('Açıklama / Taraf', '')}": idx
            for idx, c_row in db_silinenler_df.iterrows()
        }
        for etiket in cop_secenek.keys():
            st.write(f"• {etiket}")

        st.markdown("---")
        secili_cop_etiket = st.selectbox("İşlem yapılacak kaydı seçin", options=list(cop_secenek.keys()))
        secili_idx = cop_secenek[secili_cop_etiket]
        row_data = db_silinenler_df.loc[secili_idx]

        if st.button("♻️ Seçileni Geri Yükle", type="primary", use_container_width=True):
            modul = str(row_data.get("Modül", ""))
            tum_veri_str = str(row_data.get("Tüm Veri", "{}"))
            try:
                veri_dict = ast.literal_eval(tum_veri_str)
            except Exception:
                veri_dict = {}

            if modul == "Müşteri" and veri_dict:
                db_musteriler_df = pd.concat([db_musteriler_df, pd.DataFrame([veri_dict])], ignore_index=True)
                verileri_kaydet("musteri", db_musteriler_df)
            elif modul == "Hareket" and veri_dict:
                db_hareketler_df = pd.concat([db_hareketler_df, pd.DataFrame([veri_dict])], ignore_index=True)
                verileri_kaydet("hareket", db_hareketler_df)
            elif modul == "Gider" and veri_dict:
                db_gider_df = pd.concat([db_gider_df, pd.DataFrame([veri_dict])], ignore_index=True)
                verileri_kaydet("gider", db_gider_df)

            kalan_cop_df = db_silinenler_df.drop(index=secili_idx)
            verileri_kaydet("silinenler", kalan_cop_df)
            st.rerun()

        if st.button("🔥 Seçileni Kalıcı Sil", type="secondary", use_container_width=True):
            kalan_cop_df = db_silinenler_df.drop(index=secili_idx)
            verileri_kaydet("silinenler", kalan_cop_df)
            st.rerun()
    else:
        st.info("💡 Tablodan satırları işaretleyerek **seçtiklerinizi kalıcı olarak silebilir** veya **eski yerine geri yükleyebilirsiniz**.")

        cth0, cth1, cth2, cth3, cth4 = st.columns([0.5, 1.5, 1.2, 3, 1.5])
        cth0.markdown("**Seç**")
        cth1.markdown("**Silinme Zamanı**")
        cth2.markdown("**Tür**")
        cth3.markdown("**Açıklama / Detay**")
        cth4.markdown("**Tutar**")
        st.markdown("---")

        secilen_cop_satirlar = []
        for idx, c_row in db_silinenler_df.iterrows():
            cr0, cr1, cr2, cr3, cr4 = st.columns([0.5, 1.5, 1.2, 3, 1.5])
            is_checked = cr0.checkbox("Seç", key=f"cop_chk_{c_row.get('id', idx)}", label_visibility="collapsed")
            if is_checked:
                secilen_cop_satirlar.append(c_row)

            cr1.write(str(c_row.get("Silinme Zamanı", "")))
            cr2.write(f"**{c_row.get('Modül', '')}**")
            cr3.write(str(c_row.get("Açıklama / Taraf", "")))
            cr4.write(f"{float(c_row.get('Tutar (₺)', 0)):,.2f} ₺")
            st.markdown("<hr style='margin: 4px 0; opacity: 0.15;'>", unsafe_allow_html=True)

        st.markdown("<br>", unsafe_allow_html=True)

        col_b1, col_b2, col_b3 = st.columns([1.5, 1.5, 2])

        with col_b1:
            if st.button("♻️ Seçilenleri Geri Yükle", type="primary"):
                if secilen_cop_satirlar:
                    kalan_cop_df = db_silinenler_df.copy()

                    for row_data in secilen_cop_satirlar:
                        modul = str(row_data.get("Modül", ""))
                        tum_veri_str = str(row_data.get("Tüm Veri", "{}"))

                        try:
                            veri_dict = ast.literal_eval(tum_veri_str)
                        except Exception:
                            veri_dict = {}

                        if modul == "Müşteri" and veri_dict:
                            db_musteriler_df = pd.concat([db_musteriler_df, pd.DataFrame([veri_dict])], ignore_index=True)
                            verileri_kaydet("musteri", db_musteriler_df)
                        elif modul == "Hareket" and veri_dict:
                            db_hareketler_df = pd.concat([db_hareketler_df, pd.DataFrame([veri_dict])], ignore_index=True)
                            verileri_kaydet("hareket", db_hareketler_df)
                        elif modul == "Gider" and veri_dict:
                            db_gider_df = pd.concat([db_gider_df, pd.DataFrame([veri_dict])], ignore_index=True)
                            verileri_kaydet("gider", db_gider_df)

                        kalan_cop_df = kalan_cop_df[kalan_cop_df.index != row_data.name]

                    verileri_kaydet("silinenler", kalan_cop_df)
                    st.success("Seçilen kayıtlar başarıyla eski yerlerine geri yüklendi!")
                    st.rerun()
                else:
                    st.warning("Lütfen geri yüklemek için en az bir satır işaretleyin.")

        with col_b2:
            if st.button("🔥 Seçilenleri Kalıcı Olarak Sil", type="secondary"):
                if secilen_cop_satirlar:
                    kalan_cop_df = db_silinenler_df.copy()
                    for row_data in secilen_cop_satirlar:
                        kalan_cop_df = kalan_cop_df[kalan_cop_df.index != row_data.name]
                    verileri_kaydet("silinenler", kalan_cop_df)
                    st.success("Seçilen kayıtlar kalıcı olarak silindi.")
                    st.rerun()
                else:
                    st.warning("Lütfen silmek için en az bir satır işaretleyin.")

        with col_b3:
            if st.button("🔥 Çöpü Tamamen Temizle", type="secondary"):
                verileri_kaydet("silinenler", pd.DataFrame())
                st.success("Çöp kutusu tamamen boşaltıldı.")
                st.rerun()