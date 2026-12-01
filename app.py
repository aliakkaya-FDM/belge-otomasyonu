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
    "değeri sıfır (0) veya boş olan etiketleri kuralına göre işler."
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

    return str(value)


def sifir_veya_bos_mu(val, sadece_sifir=False):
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


def paragrafta_sayfa_kirilmasi_var_mi(paragraph):
    if paragraph.paragraph_format.page_break_before:
        return True
    p_elem = paragraph._element
    breaks = p_elem.findall(
        ".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}br"
    )
    for br in breaks:
        if br.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}type") == "page":
            return True
    return False


def paragraf_metnini_yaz(paragraph, new_text):
    if paragraph.runs:
        paragraph.runs[0].text = new_text
        for r in paragraph.runs[1:]:
            r.text = ""
    else:
        paragraph.add_run(new_text)


def paragrafta_degistir(
    paragraph, replacements, sadece_sifir=False, sayfa_duzeni_koru=True
):
    p_elem = paragraph._element
    original_text = paragraph.text
    if not original_text or "<<" not in original_text:
        return

    has_page_break = paragrafta_sayfa_kirilmasi_var_mi(paragraph)
    has_soft_break = (
        len(
            p_elem.findall(
                ".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}br"
            )
        )
        > 0
    )

    # Bu paragrafta geçen etiketlerden sıfır/boş olanları bul
    matched_zero_tags = []
    for key, value in replacements.items():
        tag = f"<<{key}>>"
        if tag in original_text and sifir_veya_bos_mu(value, sadece_sifir=sadece_sifir):
            matched_zero_tags.append(tag)

    tum_etiketler = re.findall(r"<<.*?>>", original_text)
    baska_etiket_var = any(t not in matched_zero_tags for t in tum_etiketler)

    # Paragrafta tek bir sıfır/boş etiket varsa ve başka etiket yoksa satır silme/temizleme kontrolü
    if len(matched_zero_tags) == 1 and not has_soft_break and not baska_etiket_var:
        hedef_tag = matched_zero_tags[0]
        kalan = original_text.replace(hedef_tag, "")
        kalan_temiz = re.sub(r"[:\-–—\s]+$", "", kalan).strip()
        sadece_baslik = kalan_temiz == "" or re.fullmatch(
            r"[^<<>>\n\r]+:\s*", kalan.strip()
        )

        if sadece_baslik:
            if not sayfa_duzeni_koru and not has_page_break:
                parent = p_elem.getparent()
                if parent is not None:
                    parent.remove(p_elem)
                    return
            else:
                paragraf_metnini_yaz(paragraph, "")
                return

    # Tek geçişte etiketleri değiştir (asla ikinci kez tarama)
    updated_text = original_text
    for key, value in replacements.items():
        tag = f"<<{key}>>"
        if tag in updated_text:
            if sifir_veya_bos_mu(value, sadece_sifir=sadece_sifir):
                updated_text = updated_text.replace(tag, "")
            else:
                updated_text = updated_text.replace(tag, str(value))

    if updated_text != original_text:
        paragraf_metnini_yaz(paragraph, updated_text)


def tabloda_degistir(
    table, replacements, sadece_sifir=False, sayfa_duzeni_koru=True
):
    for row in reversed(table.rows):
        row_text = " ".join(cell.text for cell in row.cells)
        row_etiketleri = re.findall(r"<<.*?>>", row_text)

        satiri_sil = False
        if len(row_etiketleri) == 1:
            tek_etiket = row_etiketleri[0]
            for key, value in replacements.items():
                if f"<<{key}>>" == tek_etiket and sifir_veya_bos_mu(
                    value, sadece_sifir=sadece_sifir
                ):
                    satiri_sil = True
                    break

        if satiri_sil and not sayfa_duzeni_koru:
            tr_element = row._element
            tr_element.getparent().remove(tr_element)
            continue

        for cell in row.cells:
            for paragraph in cell.paragraphs:
                paragrafta_degistir(
                    paragraph,
                    replacements,
                    sadece_sifir=sadece_sifir,
                    sayfa_duzeni_koru=sayfa_duzeni_koru,
                )

            for nested_table in cell.tables:
                tabloda_degistir(
                    nested_table,
                    replacements,
                    sadece_sifir=sadece_sifir,
                    sayfa_duzeni_koru=sayfa_duzeni_koru,
                )


def belgeyi_doldur(
    template_path, output_path, replacements, sadece_sifir=False, sayfa_duzeni_koru=True
):
    doc = Document(template_path)

    for paragraph in doc.paragraphs:
        paragrafta_degistir(
            paragraph,
            replacements,
            sadece_sifir=sadece_sifir,
            sayfa_duzeni_koru=sayfa_duzeni_koru,
        )

    for table in doc.tables:
        tabloda_degistir(
            table,
            replacements,
            sadece_sifir=sadece_sifir,
            sayfa_duzeni_koru=sayfa_duzeni_koru,
        )

    for section in doc.sections:
        for paragraph in section.header.paragraphs:
            paragrafta_degistir(
                paragraph,
                replacements,
                sadece_sifir=sadece_sifir,
                sayfa_duzeni_koru=sayfa_duzeni_koru,
            )

        for table in section.header.tables:
            tabloda_degistir(
                table,
                replacements,
                sadece_sifir=sadece_sifir,
                sayfa_duzeni_koru=sayfa_duzeni_koru,
            )

        for paragraph in section.footer.paragraphs:
            paragrafta_degistir(
                paragraph,
                replacements,
                sadece_sifir=sadece_sifir,
                sayfa_duzeni_koru=sayfa_duzeni_koru,
            )

        for table in section.footer.tables:
            tabloda_degistir(
                table,
                replacements,
                sadece_sifir=sadece_sifir,
                sayfa_duzeni_koru=sayfa_duzeni_koru,
            )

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

st.subheader("3. Satır Silme ve Sayfa Düzeni Ayarları")
silme_modu = st.radio(
    "Etiket değeri 0 ise ne kabul edilsin?",
    options=[
        "0 veya boş (boş hücreler de sıfır gibi işlenir)",
        "Yalnızca 0 (boş hücreler boş bırakılır)",
    ],
    index=0,
)
sadece_sifir = silme_modu.startswith("Yalnızca 0")

duzen_modu = st.radio(
    "Satır temizleme davranışı:",
    options=[
        "Sayfa düzenini koru (satırı/etiketi boşalt, sayfa kaydırma)",
        "Satırı tamamen belgeden sil (sayfa kaymasına yol açabilir)",
    ],
    index=0,
)
sayfa_duzeni_koru = duzen_modu.startswith("Sayfa düzenini koru")

st.info(
    "Word içinde etiketleri şu şekilde yaz: `<<Personel Adı>>`. "
    "Excel sütun adı da birebir `Personel Adı` olmalı."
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
                        replacements = {
                            column: hucre_degerini_duzenle(row[column])
                            for column in df.columns
                        }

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
                                sayfa_duzeni_koru=sayfa_duzeni_koru,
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
