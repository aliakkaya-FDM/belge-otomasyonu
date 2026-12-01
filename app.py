import os
import re
import zipfile
import tempfile
from io import BytesIO

import pandas as pd
import streamlit as st
from docx import Document


st.set_page_config(
    page_title="Word + Excel Belge Otomasyonu v2",
    page_icon="📄",
    layout="centered",
)

st.title("Word + Excel Belge Otomasyonu")
st.write(
    "Excel verilerini birden fazla Word şablonundaki `<<Etiket>>` alanlarına yerleştirir; "
    "değeri 0, boş veya '-' olan ödeme/metin satırlarını belgeden siler."
)

if "excel_key" not in st.session_state:
    st.session_state.excel_key = 0

if "word_key" not in st.session_state:
    st.session_state.word_key = 0


col1, col2, col3 = st.columns(3)

with col1:
    if st.button("Excel’i Temizle"):
        st.session_state.excel_key += 1
        st.rerun()

with col2:
    if st.button("Word Şablonlarını Temizle"):
        st.session_state.word_key += 1
        st.rerun()

with col3:
    if st.button("Tümünü Temizle"):
        st.session_state.excel_key += 1
        st.session_state.word_key += 1
        st.rerun()


def temiz_dosya_adi(value):
    value = str(value).strip()
    value = re.sub(r'[\\/*?:"<>|]', "-", value)
    value = re.sub(r"\s+", "_", value)
    return value or "belge"


def metin_normalize(text):
    """Büyük/küçük harf ve fazla boşluk farklarını ortadan kaldırır."""
    s = str(text).strip()
    s = re.sub(r"\s+", " ", s)
    # Türkçe karakter duyarlı küçültme
    s = s.replace("İ", "i").replace("I", "ı").lower()
    return s


def hucre_degerini_duzenle(value):
    if pd.isna(value):
        return ""

    if isinstance(value, pd.Timestamp):
        return value.strftime("%d.%m.%Y")

    if isinstance(value, float) and value.is_integer():
        return str(int(value))

    return str(value).strip()


def sifir_veya_bos_veya_tire_mi(val, sadece_sifir=False):
    if val is None:
        return not sadece_sifir

    s = str(val).strip()
    if s == "":
        return not sadece_sifir

    if s in {"-", "–", "—"}:
        return True

    temiz = re.sub(r"[^\d,.-]", "", s)
    if temiz in {"", "-", ",", "."}:
        return not sadece_sifir

    if "," in temiz and "." in temiz:
        temiz = temiz.replace(".", "").replace(",", ".")
    elif "," in temiz:
        temiz = temiz.replace(",", ".")

    try:
        return float(temiz) == 0.0
    except ValueError:
        return False


def paragraf_metnini_guncelle(paragraph, new_text):
    if paragraph.runs:
        paragraph.runs[0].text = new_text
        for run in paragraph.runs[1:]:
            run.text = ""
    else:
        paragraph.add_run(new_text)


def paragrafta_degistir(paragraph, norm_replacements, sadece_sifir=False, tablo_icinde=False):
    original_text = paragraph.text
    if not original_text or "<<" not in original_text:
        return

    # Paragraftaki tüm <<Etiket>> kalıplarını bul
    etiketler = re.findall(r"<<(.*?)>>", original_text)
    if not etiketler:
        return

    full_text = original_text

    # Eğer tablo içinde DEĞİLSE (normal metin satırıysa) ve satırda tek bir etiket varsa:
    # Etiket değeri 0/boş/'-' ise ve satırda etiketin başlığı dışında uzun bir cümle yoksa satırı sil
    if not tablo_icinde and len(etiketler) == 1:
        raw_tag_inner = etiketler[0]
        norm_key = metin_normalize(raw_tag_inner)

        if norm_key in norm_replacements:
            val = norm_replacements[norm_key]
            if sifir_veya_bos_veya_tire_mi(val, sadece_sifir=sadece_sifir):
                tag_full = f"<<{raw_tag_inner}>>"
                kalan = full_text.replace(tag_full, "").strip()
                # Örn: "İhbar Tazminatı : " veya sadece etiket varsa
                kalan_temiz = re.sub(r"[:\-–—\s]+$", "", kalan).strip()
                if kalan_temiz == "" or (":" in kalan and len(kalan_temiz) < 45):
                    p_element = paragraph._element
                    parent = p_element.getparent()
                    if parent is not None:
                        parent.remove(p_element)
                    return

    # Normal değiştirme işlemi (hem normal metin hem tablo hücreleri için)
    for raw_tag_inner in etiketler:
        tag_full = f"<<{raw_tag_inner}>>"
        norm_key = metin_normalize(raw_tag_inner)

        if norm_key in norm_replacements:
            val = norm_replacements[norm_key]
            if sifir_veya_bos_veya_tire_mi(val, sadece_sifir=sadece_sifir):
                full_text = full_text.replace(tag_full, "")
            else:
                full_text = full_text.replace(tag_full, str(val))

    if original_text != full_text:
        paragraf_metnini_guncelle(paragraph, full_text)


def tabloda_degistir(table, norm_replacements, sadece_sifir=False):
    # Tablo satırlarını ASLA silmiyoruz; böylece imza blokları ve taraf tabloları bozulmaz.
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                paragrafta_degistir(
                    paragraph,
                    norm_replacements,
                    sadece_sifir=sadece_sifir,
                    tablo_icinde=True,
                )

            for nested_table in cell.tables:
                tabloda_degistir(nested_table, norm_replacements, sadece_sifir=sadece_sifir)


def belgeyi_doldur(template_path, output_path, norm_replacements, sadece_sifir=False):
    doc = Document(template_path)

    for paragraph in doc.paragraphs:
        paragrafta_degistir(
            paragraph, norm_replacements, sadece_sifir=sadece_sifir, tablo_icinde=False
        )

    for table in doc.tables:
        tabloda_degistir(table, norm_replacements, sadece_sifir=sadece_sifir)

    for section in doc.sections:
        for paragraph in section.header.paragraphs:
            paragrafta_degistir(
                paragraph, norm_replacements, sadece_sifir=sadece_sifir, tablo_icinde=False
            )

        for table in section.header.tables:
            tabloda_degistir(table, norm_replacements, sadece_sifir=sadece_sifir)

        for paragraph in section.footer.paragraphs:
            paragrafta_degistir(
                paragraph, norm_replacements, sadece_sifir=sadece_sifir, tablo_icinde=False
            )

        for table in section.footer.tables:
            tabloda_degistir(table, norm_replacements, sadece_sifir=sadece_sifir)

    doc.save(output_path)


st.subheader("1. Excel Dosyasını Yükle")
excel_file = st.file_uploader(
    "Excel dosyasını yükle",
    type=["xlsx"],
    key=f"excel_uploader_{st.session_state.excel_key}",
)

st.subheader("2. Word Şablonlarını Yükle")
word_files = st.file_uploader(
    "Word şablonlarını yükle - birden fazla Word seçebilirsin",
    type=["docx"],
    accept_multiple_files=True,
    key=f"word_uploader_{st.session_state.word_key}",
)

st.subheader("3. Satır Silme Kuralı")
silme_modu = st.radio(
    "Etiket değeri 0 ise satır silme davranışı:",
    options=[
        "0, boş veya '-' (boş ve '-' hücreler de sıfır gibi işlenir)",
        "Yalnızca 0 / '-' (boş hücreler boş bırakılır, satır silinmez)",
    ],
    index=0,
)
sadece_sifir = silme_modu.startswith("Yalnızca")

st.info(
    "Word içinde etiketleri şu şekilde yaz: `<<Personel Adı>>`. "
    "Küçük/büyük harf ve baş-son boşluk farkları otomatik eşleştirilir."
)


if excel_file and word_files:
    try:
        df = pd.read_excel(excel_file)

        st.subheader("Excel Önizleme")
        st.dataframe(df.head())

        st.subheader("Excel Sütunları")
        st.write(list(df.columns))

        st.subheader("Yüklenen Word Şablonları")
        for file in word_files:
            st.write(f"- {file.name}")

        file_name_column = st.selectbox(
            "Personel klasör adında hangi Excel sütunu kullanılsın?",
            options=df.columns,
        )

        total_files = len(df) * len(word_files)
        st.write(f"Toplam oluşturulacak dosya sayısı: **{total_files}**")

        if total_files > 1000:
            st.warning(
                "1000’den fazla dosya üretilecek. Çalışır ama biraz uzun sürebilir."
            )

        if st.button("Belgeleri Oluştur"):
            zip_buffer = BytesIO()

            progress_bar = st.progress(0)
            status_text = st.empty()

            created_count = 0

            with tempfile.TemporaryDirectory() as temp_dir:
                templates_dir = os.path.join(temp_dir, "templates")
                outputs_dir = os.path.join(temp_dir, "outputs")

                os.makedirs(templates_dir, exist_ok=True)
                os.makedirs(outputs_dir, exist_ok=True)

                template_paths = []

                for word_file in word_files:
                    template_path = os.path.join(templates_dir, word_file.name)

                    with open(template_path, "wb") as f:
                        f.write(word_file.getbuffer())

                    template_paths.append(template_path)

                with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
                    for _, row in df.iterrows():
                        # Hem orijinal sütun adlarını hem de normalize edilmiş hallerini sakla
                        norm_replacements = {}
                        for column in df.columns:
                            norm_col = metin_normalize(column)
                            norm_replacements[norm_col] = hucre_degerini_duzenle(row[column])

                        personel_klasor_adi = temiz_dosya_adi(row[file_name_column])

                        for template_path in template_paths:
                            template_name = os.path.basename(template_path)
                            template_name_without_ext = os.path.splitext(template_name)[0]

                            output_file_name = (
                                f"{temiz_dosya_adi(template_name_without_ext)}.docx"
                            )

                            personel_folder = os.path.join(outputs_dir, personel_klasor_adi)
                            os.makedirs(personel_folder, exist_ok=True)

                            output_path = os.path.join(personel_folder, output_file_name)

                            belgeyi_doldur(
                                template_path=template_path,
                                output_path=output_path,
                                norm_replacements=norm_replacements,
                                sadece_sifir=sadece_sifir,
                            )

                            zip_path = os.path.join(personel_klasor_adi, output_file_name)
                            zip_file.write(output_path, zip_path)

                            created_count += 1
                            progress_bar.progress(created_count / total_files)
                            status_text.write(
                                f"{created_count} / {total_files} dosya oluşturuldu"
                            )

            zip_buffer.seek(0)

            st.success("Belgeler başarıyla oluşturuldu.")

            st.download_button(
                label="ZIP olarak indir",
                data=zip_buffer,
                file_name="olusturulan_belgeler.zip",
                mime="application/zip",
            )

    except Exception as e:
        st.error("Bir hata oluştu.")
        st.code(str(e))

else:
    st.warning("Devam etmek için 1 Excel dosyası ve en az 1 Word şablonu yükle.")
