import streamlit as st
import tempfile
from pathlib import Path

from processors.nfcr_lcr import process_lcr


st.set_page_config(
    page_title="LCR Classification Tool",
    page_icon="📊",
    layout="wide"
)

st.title("📊 LCR Classification Tool")
st.caption("Klasifikasi dana stabil dan tidak stabil berdasarkan data LCR.")

st.divider()

st.subheader("1. Upload file input")

col1, col2 = st.columns(2)

with col1:
    file_data = st.file_uploader(
        "File Data (TXT / CSV)",
        type=["txt", "csv"],
        key="data"
    )
    file_lps = st.file_uploader(
        "File LPS (TXT / CSV)",
        type=["txt", "csv"],
        key="lps"
    )

with col2:
    file_m5re = st.file_uploader(
        "File M5RE (XLS / XLSX)",
        type=["xls", "xlsx"],
        key="m5re"
    )
    file_m4cu = st.file_uploader(
        "File M4CU (XLS / XLSX)",
        type=["xls", "xlsx"],
        key="m4cu"
    )

st.info(
    "Pastikan urutan dan nama kolom pada file input sesuai dengan format "
    "yang digunakan oleh script sumber."
)

st.divider()

if st.button("🚀 PROSES LCR", type="primary", use_container_width=True):
    uploaded = {
        "Data": file_data,
        "LPS": file_lps,
        "M5RE": file_m5re,
        "M4CU": file_m4cu,
    }

    missing = [name for name, file in uploaded.items() if file is None]

    if missing:
        st.error("File berikut belum di-upload: " + ", ".join(missing))
    else:
        try:
            with st.spinner("Sedang memproses klasifikasi LCR. Mohon tunggu..."):
                with tempfile.TemporaryDirectory() as temp_dir:
                    temp_path = Path(temp_dir)
                    input_paths = {}

                    for key, uploaded_file in uploaded.items():
                        original_name = Path(uploaded_file.name).name
                        target = temp_path / original_name
                        target.write_bytes(uploaded_file.getvalue())
                        input_paths[key] = target

                    output_dir = temp_path / "output"
                    output_dir.mkdir(parents=True, exist_ok=True)

                    output_file = process_lcr(
                        file_data=input_paths["Data"],
                        file_lps=input_paths["LPS"],
                        file_m5re=input_paths["M5RE"],
                        file_m4cu=input_paths["M4CU"],
                        output_dir=output_dir,
                    )

                    if output_file is None or not Path(output_file).exists():
                        raise FileNotFoundError(
                            "Proses selesai tetapi file output tidak ditemukan."
                        )

                    output_file = Path(output_file)
                    output_bytes = output_file.read_bytes()
                    output_name = output_file.name

            st.success("Proses LCR selesai. File output berhasil dibuat.")

            st.download_button(
                label="⬇️ Download Hasil LCR",
                data=output_bytes,
                file_name=output_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

        except Exception as e:
            st.error(f"Terjadi kesalahan saat proses LCR: {e}")
            st.exception(e)

st.divider()
st.caption("LCR Tool – Internal Use")
