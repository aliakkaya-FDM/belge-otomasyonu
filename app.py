import os
import re
import zipfile
import tempfile
from io import BytesIO

import pandas as pd
import streamlit as st
from docx import Document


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

    return str(value)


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


def sayfa_kirilmasi_var_mi(paragraph):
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


def run_biçimini_koruyarak_degistir(paragraph, degisimler):
    """
    degisimler: [(tag, yeni_deger), ...]
    Önce tek run içinde geçen etiketleri biçimini bozmadan değiştirir;
    run'lara bölünmüş etiket varsa birleştirerek günceller.
    """
    if not paragraph.runs:
        return

    # 1. Tek run içinde tam olarak bulunan etiketleri kendi run'ında değiştir
    for run in paragraph.runs:
        if "<<" not in run.text:
            continue
        txt = run.text
        for tag, yeni_deger in degisimler:
            if tag in txt:
                txt = txt.replace(tag, yeni_deger)
        run.text = txt

    # 2. Birden fazla run'a bölünmüş etiket kaldıysa birleştir
    full_text = "".join(r.text for r in paragraph.runs)
    if "<<" in full_text:
        updated = full_text
        for tag, yeni_deger in degisimler:
            if tag in updated:
                updated = updated.replace(tag, yeni_deger)
        if updated != full_text:
            paragraph.runs[0].text = updated
            for r in paragraph.runs[1:]:
                r.text = ""


def paragrafta_degistir(
    paragraph, replacements, sadece_sifir=False, tablo_icinde=False, sayfa_kaydirma=True
):
    original_text = paragraph.text
    if not original_text or "<<" not in original_text:
        return

    full_text = original_text
    degisimler = []

    for key, value in replacements.items():
        tag = f"<<{key}>>"
        if tag not in full_text:
            continue

        if silinecek_deger_mi(value, sadece_sifir=sadece_sifir):
            kalan = full_text.replace(tag, "").strip()
            kalan_temiz = re.sub(r"[:\-–—\s]+$", "", kalan).strip()
            baska_etiket_var = bool(re.search(r"<<.*?>>", kalan))

            # Satırda başka etiket yoksa ve sadece etiket ya da başlık+etiket varsa
            if not tablo_icinde and not baska_etiket_var and (
                kalan == "" or kalan_temiz == "" or re.fullmatch(r"[^<<>>\n\r]+:\s*", kalan)
            ):
                if sayfa_kaydirma or sayfa_kirilmasi_var_mi(paragraph):
                    # Paragrafı silmeyip metnini boşaltır; satır yüksekliği ve sayfa düzeni korunur
                    for run in paragraph.runs:
                        run.text = ""
                    return
                else:
                    p_element = paragraph._element
                    parent = p_element.getparent()
                    if parent is not None:
                        parent.remove(p_element)
                    return

            degisimler.append((tag, ""))
            full_text = full_text.replace(tag, "")
        else:
            degisimler.append((tag, value))
            full_text = full_text.replace(tag, value)

    if degisimler:
        run_biçimini_koruyarak_degistir(paragraph, degisimler)


def tabloda_degistir(table, replacements, sadece_sifir=False, sayfa_kaydirma=True):
    for row in reversed(table.rows):
        dolu_hucre_metinleri = []
        for cell in row.cells:
            txt = cell.text.strip()
            if txt and txt not in dolu_hucre_metinleri:
                dolu_hucre_metinleri.append(txt)

        row_text = " ".join(dolu_hucre_metinleri)
        satir_etiketleri = re.findall(r"<<.*?>>", row_text)

        satiri_sil = False
        if len(dolu_hucre_metinleri) <= 2 and len(satir_etiketleri) == 1:
            for key, value in replacements.items():
                tag = f"<<{key}>>"
                if tag in row_text and silinecek_deger_mi(value, sadece_sifir=sadece_sifir):
                    satiri_sil = True
                    break

        if satiri_sil and not sayfa_kaydirma:
            tr_element = row._element
            parent = tr_element.getparent()
            if parent is not None:
                parent.remove(tr_element)
            continue

        for cell in row.cells:
            for paragraph in cell.paragraphs:
                paragrafta_degistir(
                    paragraph,
                    replacements,
                    sadece_sifir=sadece_sifir,
                    tablo_icinde=True,
                    sayfa_kaydirma=sayfa_kaydirma,
                )

            for nested_table in cell.tables:
                tabloda_degistir(
                    nested_table,
                    replacements,
                    sadece_sifir=sadece_sifir,
                    sayfa_kaydirma=sayfa_kaydirma,
                )


def belgeyi_doldur(
    template_path, output_path, replacements, sadece_sifir=False, sayfa_kaydirma=True
):
    doc = Document(template_path)

    for paragraph in doc.paragraphs:
        paragrafta_degistir(
            paragraph,
            replacements,
            sadece_sifir=sadece_sifir,
            tablo_icinde=False,
            sayfa_kaydirma=sayfa_kaydirma,
        )

    for table in doc.tables:
        tabloda_degistir(
            table,
            replacements,
            sadece_sifir=sadece_sifir,
            sayfa_kaydirma=sayfa_kaydirma,
        )

    for section in doc.sections:
        for paragraph in section.header.paragraphs:
            paragrafta_degistir(
                paragraph,
                replacements,
                sadece_sifir=sadece_sifir,
                tablo_icinde=False,
                sayfa_kaydirma=sayfa_kaydirma,
            )

        for table in section.header.tables:
            tabloda_degistir(
                table,
                replacements,
                sadece_sifir=sadece_sifir,
                sayfa_kaydirma=sayfa_kaydirma,
            )

        for paragraph in section.footer.paragraphs:
            paragrafta_degistir(
                paragraph,
                replacements,
                sadece_sifir=sadece_sifir,
                tablo_icinde=False,
                sayfa_kaydirma=sayfa_kaydirma,
            )

        for table in section.footer.tables:
            tabloda_degistir(
                table,
                replacements,
                sadece_sifir=sadece_sifir,
                sayfa_kaydirma=sayfa_kaydirma,
            )

    doc.save(output_path)


st.subheader("1. Excel Dosyasını Yükle")

excel_file = st.file_uploader(
    "Excel dosyasını yükle",
    type=["xlsx"],
    key=f"excel_uploader_{st.session_state.excel_key}"
)

st.subheader("2. Word Şablonlarını Yükle")

word_files = st.file_uploader(
    "Word şablonlarını yükle - birden fazla Word seçebilirsin",
    type=["docx"],
    accept_multiple_files=True,
    key=f"word_uploader_{st.session_state.word_key}"
)

st.subheader("3. Satır Silme ve Sayfa Düzeni")

silme_modu = st.radio(
    "Etiket değeri 0, boş veya '-' ise:",
    options=[
        "0, boş veya '-' (boş ve '-' hücreler de sıfır gibi işlenir)",
        "Yalnızca 0 / '-' (boş hücreler boş bırakılır)",
    ],
    index=0,
)
sadece_sifir = silme_modu.startswith("Yalnızca")

duzen_modu = st.radio(
    "Sayfa düzeni davranışı:",
    options=[
        "Sayfaları kaydırma (satır içeriğini temizle, satır yüksekliğini koru)",
        "Satırı tamamen kaldır (alttaki metinler yukarı kayabilir)",
    ],
    index=0,
)
sayfa_kaydirma = duzen_modu.startswith("Sayfaları kaydırma")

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
            options=df.columns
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
                    for index, row in df.iterrows():
                        replacements = {}

                        for column in df.columns:
                            replacements[column] = hucre_degerini_duzenle(row[column])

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
                                sayfa_kaydirma=sayfa_kaydirma,
                            )

                            zip_path = os.path.join(
                                personel_klasor_adi,
                                output_file_name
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
                mime="application/zip"
            )

    except Exception as e:
        st.error("Bir hata oluştu.")
        st.code(str(e))

else:
    st.warning("Devam etmek için 1 Excel dosyası ve en az 1 Word şablonu yükle.")
