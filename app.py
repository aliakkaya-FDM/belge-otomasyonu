import os
import re
import zipfile
import tempfile
from io import BytesIO

import pandas as pd
import streamlit as st
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


st.set_page_config(
    page_title="Word + Excel Belge Otomasyonu",
    page_icon="📄",
    layout="centered",
)

st.title("Word + Excel Belge Otomasyonu")

st.write(
    "Tek Excel dosyasındaki verileri birden fazla Word şablonundaki "
    "<<Etiket>> alanlarına otomatik yerleştirir."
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


def hucre_degerini_duzenle(value):
    if pd.isna(value):
        return ""

    if isinstance(value, pd.Timestamp):
        return value.strftime("%d.%m.%Y")

    if isinstance(value, float) and value.is_integer():
        return str(int(value))

    return str(value).strip()


def silinecek_deger_mi(val, sadece_sifir=False):
    if val is None:
        return not sadece_sifir

    s = str(val).strip()
    if s == "":
        return not sadece_sifir

    if s in {"-", "–", "—"}:
        return True

    temiz = s.replace("TL", "").replace("tl", "").strip()
    if "," in temiz and "." in temiz:
        temiz = temiz.replace(".", "").replace(",", ".")
    elif "," in temiz:
        temiz = temiz.replace(",", ".")

    try:
        return float(temiz) == 0.0
    except ValueError:
        return False


def satir_bolunmesini_engelle(row):
    tr_pr = row._tr.get_or_add_trPr()
    if tr_pr.find(qn("w:cantSplit")) is None:
        tr_pr.append(OxmlElement("w:cantSplit"))


def paragraf_metnini_tek_seferde_yaz(paragraph, new_text):
    if paragraph.runs:
        paragraph.runs[0].text = new_text
        for run in paragraph.runs[1:]:
            run.text = ""
    else:
        paragraph.add_run(new_text)


def cumle_icinde_silinecek_etiket_var_mi(cumle, replacements, sadece_sifir=False):
    for m in re.finditer(r"<<(.*?)>>", cumle):
        raw_key = m.group(1).strip()
        if raw_key in replacements and silinecek_deger_mi(
            replacements[raw_key], sadece_sifir=sadece_sifir
        ):
            return True
    return False


def metindeki_etiketleri_doldur(metin, replacements, sadece_sifir=False):
    sonuc_parcalari = []
    son_indeks = 0
    for m in re.finditer(r"<<(.*?)>>", metin):
        sonuc_parcalari.append(metin[son_indeks : m.start()])
        raw_key = m.group(1).strip()
        if raw_key in replacements:
            val = replacements[raw_key]
            if silinecek_deger_mi(val, sadece_sifir=sadece_sifir):
                sonuc_parcalari.append("")
            else:
                sonuc_parcalari.append(str(val))
        else:
            sonuc_parcalari.append(m.group(0))
        son_indeks = m.end()
    sonuc_parcalari.append(metin[son_indeks:])
    return "".join(sonuc_parcalari)


def paragrafta_degistir(paragraph, replacements, sadece_sifir=False, tablo_icinde=False):
    original_text = paragraph.text
    if not original_text or "<<" not in original_text:
        return

    etiket_eslesmeleri = list(re.finditer(r"<<(.*?)>>", original_text))
    if not etiket_eslesmeleri:
        return

    # 1) Tablo dışındaki tek etiketli kalem satırlarını (ör. "İhbar Tazminatı : <<...>>") tamamen sil
    if not tablo_icinde and len(etiket_eslesmeleri) == 1:
        m = etiket_eslesmeleri[0]
        raw_key = m.group(1).strip()
        if raw_key in replacements and silinecek_deger_mi(
            replacements[raw_key], sadece_sifir=sadece_sifir
        ):
            kalan = (original_text[: m.start()] + original_text[m.end() :]).strip()
            kalan_temiz = re.sub(r"[:\-–—\s]+$", "", kalan).strip()
            if (
                kalan == ""
                or kalan_temiz == ""
                or re.fullmatch(r"[^<<>>\n\r]+:\s*", kalan)
            ):
                p_element = paragraph._element
                parent = p_element.getparent()
                if parent is not None:
                    parent.remove(p_element)
                return

    # 2) Tablo dışında çok cümleli paragraflarda, içinde sıfır/boş/'-' etiket geçen cümleyi sil
    if not tablo_icinde:
        # Nokta/ünlem/soru işaretinden sonra boşluk gelen yerlerden cümlelere ayır
        # (Tarihlerdeki 31.12.2026 gibi bitişik noktaları bölmez)
        cumleler = re.split(r"(?<=[.!?])\s+", original_text)
        kalan_cumleler = []
        cumle_silindi = False

        for cumle in cumleler:
            if "<<" in cumle and cumle_icinde_silinecek_etiket_var_mi(
                cumle, replacements, sadece_sifir=sadece_sifir
            ):
                cumle_silindi = True
                continue
            dolu_cumle = metindeki_etiketleri_doldur(
                cumle, replacements, sadece_sifir=sadece_sifir
            )
            if dolu_cumle.strip():
                kalan_cumleler.append(dolu_cumle)

        if cumle_silindi:
            if not kalan_cumleler:
                p_element = paragraph._element
                parent = p_element.getparent()
                if parent is not None:
                    parent.remove(p_element)
                return

            yeni_metin = " ".join(kalan_cumleler)
            if yeni_metin != original_text:
                paragraf_metnini_tek_seferde_yaz(paragraph, yeni_metin)
            return

    # 3) Tablo içi veya cümle silinmeyen durumlarda normal etiket değişimi
    yeni_metin = metindeki_etiketleri_doldur(
        original_text, replacements, sadece_sifir=sadece_sifir
    )
    if yeni_metin != original_text:
        paragraf_metnini_tek_seferde_yaz(paragraph, yeni_metin)


def tabloda_degistir(table, replacements, sadece_sifir=False):
    for row in table.rows:
        satir_bolunmesini_engelle(row)
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                paragrafta_degistir(
                    paragraph,
                    replacements,
                    sadece_sifir=sadece_sifir,
                    tablo_icinde=True,
                )

            for nested_table in cell.tables:
                tabloda_degistir(nested_table, replacements, sadece_sifir=sadece_sifir)


def belgeyi_doldur(template_path, output_path, replacements, sadece_sifir=False):
    doc = Document(template_path)

    for paragraph in doc.paragraphs:
        paragrafta_degistir(
            paragraph,
            replacements,
            sadece_sifir=sadece_sifir,
            tablo_icinde=False,
        )

    for table in doc.tables:
        tabloda_degistir(table, replacements, sadece_sifir=sadece_sifir)

    for section in doc.sections:
        for paragraph in section.header.paragraphs:
            paragrafta_degistir(
                paragraph,
                replacements,
                sadece_sifir=sadece_sifir,
                tablo_icinde=False,
            )

        for table in section.header.tables:
            tabloda_degistir(table, replacements, sadece_sifir=sadece_sifir)

        for paragraph in section.footer.paragraphs:
            paragrafta_degistir(
                paragraph,
                replacements,
                sadece_sifir=sadece_sifir,
                tablo_icinde=False,
            )

        for table in section.footer.tables:
            tabloda_degistir(table, replacements, sadece_sifir=sadece_sifir)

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

st.subheader("3. Satır ve Cümle Silme Kuralı")

silme_modu = st.radio(
    "Etiket değeri 0, boş veya '-' ise silme davranışı:",
    options=[
        "0, boş veya '-' (boş ve '-' hücreler de sıfır gibi işlenir)",
        "Yalnızca 0 / '-' (boş hücreler boş bırakılır, cümle/satır silinmez)",
    ],
    index=0,
)
sadece_sifir = silme_modu.startswith("Yalnızca")

st.info(
    "Word içinde etiketleri şu şekilde yaz: <<Personel Adı>>. "
    "Excel sütun adı da birebir Personel Adı olmalı."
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
                        replacements = {}
                        for column in df.columns:
                            replacements[str(column).strip()] = hucre_degerini_duzenle(
                                row[column]
                            )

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
                                replacements=replacements,
                                sadece_sifir=sadece_sifir,
                            )

                            zip_path = os.path.join(
                                personel_klasor_adi,
                                output_file_name,
                            )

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
