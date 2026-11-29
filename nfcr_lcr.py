import pandas as pd
from datetime import datetime
import os
import re

# ======================================================
# KONSTANTA & HELPER
# ======================================================
BATAS_STABIL = 2_000_000_000
MAX_EXCEL_ROW = 1_000_000

ILLEGAL_CHARS_RE = re.compile(r"[\x00-\x08\x0B\x0C\x0E-\x1F]")

def clean_excel_text(val):
    if isinstance(val, str):
        return ILLEGAL_CHARS_RE.sub("", val)
    return val

def write_df_split(writer, df, sheet_base):
    if len(df) == 0:
        return
    for i in range(0, len(df), MAX_EXCEL_ROW):
        sheet_name = f"{sheet_base}_{i//MAX_EXCEL_ROW + 1}"
        df.iloc[i:i+MAX_EXCEL_ROW].to_excel(
            writer, sheet_name=sheet_name, index=False
        )

def safe_output_path(base_path):
    if not os.path.exists(base_path):
        return base_path
    name, ext = os.path.splitext(base_path)
    i = 1
    while True:
        p = f"{name}_v{i}{ext}"
        if not os.path.exists(p):
            return p
        i += 1

def process_lcr(file_data, file_lps, file_m5re, file_m4cu, output_dir):
    try:
        # ================= LOAD FILE =================
        df = pd.read_csv(str(file_data), sep=";", dtype=str, low_memory=False)
        #df = pd.read_csv(
        #str(file_data),
        #sep=None,
        #engine="python",
        #dtype=str,
        #on_bad_lines="skip"
    #)

        lps = pd.read_csv(str(file_lps), sep=";", dtype=str)
        m5re = pd.read_excel(str(file_m5re), dtype=str, engine="xlrd")
        m4cu = pd.read_excel(str(file_m4cu), dtype=str, engine="xlrd")

        data_filename = os.path.splitext(
            os.path.basename(str(file_data))
        )[0]

        for x in [df, lps, m5re, m4cu]:
            x.columns = x.columns.astype(str).str.strip()

        # ================= NORMALISASI =================
        num_cols = [
            "jumlahbulanlaporan",
            "sukubungapersentaseimbalanbulanlaporan",
            "isfacility",
            
        ]
        for c in num_cols:
            df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)

        df["jenisvaluta"] = df["jenisvaluta"].astype(str).str.upper().str.strip()
        df["valuta_norm"] = "VALAS"
        df.loc[df["jenisvaluta"].isin(["IDR","RUPIAH","RP"]), "valuta_norm"] = "RUPIAH"

        # df["tanggaljatuhtempo"] = pd.to_datetime(df["tanggaljatuhtempo"])
        # df["periodedata"] = pd.to_datetime(df["periodedata"])

        df["periodedata"] = pd.to_datetime(
            df["periodedata"],
            dayfirst=True,
            format="mixed",
            errors="coerce"
        )

        # selisih_hari = (df["tanggaljatuhtempo"] - df["periodedata"]).dt.days


        # ================= RATE LPS =================
        TODAY = pd.to_datetime(df["periodedata"], dayfirst=True, errors="coerce").dropna().iloc[0]

        lps["Rate"] = pd.to_numeric(lps["Rate"], errors="coerce")
        lps["PeriodeAwal"] = pd.to_datetime(lps["PeriodeAwal"], dayfirst=True, errors="coerce")
        lps["PeriodeAkhir"] = pd.to_datetime(lps["PeriodeAkhir"], dayfirst=True, errors="coerce")

        lps_aktif = lps[(lps["PeriodeAwal"] <= TODAY) & (lps["PeriodeAkhir"] >= TODAY)]

        rate_rp = lps_aktif.loc[
            lps_aktif["MataUang"].str.upper().isin(["IDR","RUPIAH"]),
            "Rate"
        ].max()

        rate_vs = lps_aktif.loc[
            lps_aktif["MataUang"].str.upper().isin(["VALAS"]),
            "Rate"
        ].max()

        # fallback jika periode tidak match
        if pd.isna(rate_rp):
            rate_rp = lps.loc[
                lps["MataUang"].str.upper().isin(["IDR","RUPIAH"]),
                "Rate"
            ].max()

        if pd.isna(rate_vs):
            rate_vs = lps.loc[
                lps["MataUang"].str.upper().isin(["VALAS"]),
                "Rate"
            ].max()

        df["Rate_LPS"] = 0.0
        df.loc[df["valuta_norm"]=="RUPIAH","Rate_LPS"] = rate_rp
        df.loc[df["valuta_norm"]=="VALAS","Rate_LPS"] = rate_vs

        # ================= JOIN M4CU =================
        m4cu["CUINCO"] = m4cu["CUINCO"].astype(str).str.strip()
        df = df.merge(
            m4cu[["CUCODE","CUNAME","CUINCO"]],
            left_on="idpihaklawan",
            right_on="CUCODE",
            how="left"
        )

        # ====== FIX CUINCO HASIL MERGE (WAJIB) ======
        if "CUINCO_y" in df.columns:
            df["CUINCO"] = df["CUINCO_y"]

        if "CUINCO" not in df.columns:
            raise ValueError("❌ Kolom CUINCO tidak ada setelah merge M4CU")

        # ================= FLAG M5RE =================
        m5re.columns = m5re.columns.astype(str).str.upper().str.strip()
        kol_rek = next(c for c in m5re.columns if "RECODE" in c or "RECODE" in c)
        df["FLAG_M5RE"] = df["nomorrekening"].astype(str).isin(
            set(m5re[kol_rek].astype(str))
        )

        # ================= MASK DASAR =================
        # pastikan string
        nomor = df["nomorrekening"].astype(str)

        # MASK DEPO
        # - panjang < 10
        # - boleh campuran huruf & angka (A121314 ✔)
        # - tidak boleh simbol
        mask_depo = (
            nomor.str.len() < 10
        ) & (
            nomor.str.fullmatch(r"[A-Za-z0-9]+", na=False)
        )

        # MASK 10
        # - tepat 10 digit
        # - angka saja
        mask_10 = nomor.str.fullmatch(r"\d{10}", na=False)


        mask_perorangan = (

                df["golonganpihaklawan"].isin(["S14"]) |
                df["golonganpihaklawan"].str.startswith("S24",na=False)

        )

        #mask_perorangan_depo = (
         #   mask_depo &
          #  (
            #    df["golonganpihaklawan"].isin(["S14"]) |
             #   df["golonganpihaklawan"].str.startswith("S24", na=False)
           # )

        #)

        mask_umkm = (
            df["golonganpihaklawan"].str.startswith("S11", na=False) &
            df["CUINCO"].isin(["3","K","Y","L"])
        )

        mask_korp_op = (
            df["golonganpihaklawan"].str.startswith(("S11","S12","S13","S15"), na=False) & (~df["FLAG_M5RE"]) &
            (~mask_umkm)
        )


        mask_le2m = df["jumlahbulanlaporan"] <= BATAS_STABIL
        mask_gt2m = df["jumlahbulanlaporan"] > BATAS_STABIL
        mask_rate_low = df["sukubungapersentaseimbalanbulanlaporan"] <= df["Rate_LPS"]
        mask_rate_high = df["sukubungapersentaseimbalanbulanlaporan"] > df["Rate_LPS"]
       
      
        df["periodedata"] = pd.to_datetime(
            df["periodedata"], dayfirst=True, errors="coerce"
        )

        if "tanggaljatuhtempo" in df.columns:
            df["tanggaljatuhtempo"] = pd.to_datetime(
                df["tanggaljatuhtempo"], dayfirst=True, errors="coerce"
            )
            selisih_hari = (df["tanggaljatuhtempo"] - df["periodedata"]).dt.days
        else:
            # ❗ TIDAK ADA KOLOM → ON CALL → MASUK BUCKET 1
            selisih_hari = pd.Series(-1, index=df.index)


        # fallback NaN → bucket 1
        mask_bucket1 = (selisih_hari < 180) | selisih_hari.isna()
        mask_bucket2 = (selisih_hari >= 180) & (selisih_hari < 365)
        mask_bucket3 = selisih_hari >= 365

        mask_nonkeuangan = df["golonganpihaklawan"].str.startswith("S11001",na=False) | df["golonganpihaklawan"].str.startswith("S11002",na=False)
        mask_pemerintah = df["golonganpihaklawan"].str.startswith("S13",na=False)
        mask_pemerintah_negaralain = df["golonganpihaklawan"].isin(["S23AL","S23BL"])
        mask_public = df["golonganpihaklawan"].str.startswith("S150020",na=False) | df["golonganpihaklawan"].isin(["S1500299L"])
        mask_bank_multi = df["golonganpihaklawan"].str.startswith("S2LAL",na=False)
        mask_bi = df["golonganpihaklawan"].isin(["S121"])
        mask_banksentral_asing = df["golonganpihaklawan"].isin(["S221L"])

        # ================= RESET OUTPUT =================
        out_cols = [
            "JumlahStabilPerorangan","JumlahTidakStabilPerorangan",
            "JumlahStabilUMKM","JumlahTidakStabilUMKM",
            "JumlahStabilKorporasiOperasional","JumlahTidakStabilKorporasiOperasional",
            "JumlahStabilKorporasiNonOperasional","JumlahTidakStabilKorporasiNonOperasional"
        ]
        df[out_cols] = 0.0

        # ================= SEGMENT FINAL =================
        df["SEGMENT_FINAL"] = "KORP_NON_OPERASIONAL"
        #df.loc[mask_korp_op_depo, "SEGMENT_FINAL"] = "KORP_OPERASIONAL"
        df.loc[mask_korp_op, "SEGMENT_FINAL"] = "KORP_OPERASIONAL"
        #df.loc[mask_umkm_depo,"SEGMENT_FINAL"] = "UMKM"
        #df.loc[mask_haji_umkm, "SEGMENT_FINAL"] = "UMKM"
        df.loc[mask_umkm, "SEGMENT_FINAL"] = "UMKM"
        #df.loc[mask_perorangan_depo,"SEGMENT_FINAL"] = "PERORANGAN"
        #df.loc[mask_haji,"SEGMENT_FINAL"] = "PERORANGAN"
        df.loc[mask_perorangan, "SEGMENT_FINAL"] = "PERORANGAN"


        # ================= HITUNG NOMINAL =================
        # PERORANGAN
        #dibawah rate lps, dana dibawah 2m, bukan tabungan haji, bukan deposito = stabil
        df.loc[(df["SEGMENT_FINAL"]=="PERORANGAN") & mask_le2m & mask_rate_low & mask_10 & (~df["FLAG_M5RE"]) & mask_bucket1,
               "JumlahStabilPerorangan"] = df["jumlahbulanlaporan"]
        #dibawah rate lps tapi dana diatas 2m , bukan tabungan haji dan deposito = stabil 2m , sisa tidak stabil
        df.loc[(df["SEGMENT_FINAL"]=="PERORANGAN") & mask_gt2m & mask_rate_low & mask_10 & (~df["FLAG_M5RE"]) & mask_bucket1,
               "JumlahStabilPerorangan"] = BATAS_STABIL
        df.loc[(df["SEGMENT_FINAL"]=="PERORANGAN") & mask_gt2m & mask_rate_low & mask_10 & (~df["FLAG_M5RE"]) & mask_bucket1,
               "JumlahTidakStabilPerorangan"] = df["jumlahbulanlaporan"] - BATAS_STABIL
        #rate tinggi tapi dana dibawah 2m atau diatas 2m ada pinjaman atau tidak - tidak dijamin lps  = bukan dana stabil
        #bukan deposito dan bukan haji
        df.loc[(df["SEGMENT_FINAL"]=="PERORANGAN") & mask_rate_high & mask_10 & (~df["FLAG_M5RE"]) & mask_bucket1,
               "JumlahTidakStabilPerorangan"] = df ["jumlahbulanlaporan"]
        #haji dianggap stabil jika ada fasilitas
        df.loc[(df["SEGMENT_FINAL"]=="PERORANGAN") & (df["isfacility"]==1) & (df["FLAG_M5RE"]) & mask_bucket1,
               "JumlahStabilPerorangan"] = df["jumlahbulanlaporan"]
        #haji tidak ada pinjaman = tidak stabil
        df.loc[(df["SEGMENT_FINAL"]=="PERORANGAN") & (df["isfacility"]==0) & (df["FLAG_M5RE"]) & mask_bucket1,
               "JumlahTidakStabilPerorangan"] = df["jumlahbulanlaporan"]
        #deposito rate dibawah lps, nominal diabwah 2 m dan ada pinjaman = stabil, bukcet 1 
        df.loc[(df["SEGMENT_FINAL"]=="PERORANGAN") & mask_depo & mask_rate_low & mask_le2m &
            (df["isfacility"]==1) & (~df["FLAG_M5RE"]) & mask_bucket1,
             "JumlahStabilPerorangan"] = df["jumlahbulanlaporan"]
        #bukcet2
        df.loc[(df["SEGMENT_FINAL"]=="PERORANGAN") & mask_depo & mask_rate_low & mask_le2m &
            (df["isfacility"]==1) & (~df["FLAG_M5RE"]) & mask_bucket2,
             "JumlahStabilPerorangan"] = df["jumlahbulanlaporan"]
        #bucket3
        df.loc[(df["SEGMENT_FINAL"]=="PERORANGAN") & mask_depo & mask_rate_low & mask_le2m &
            (df["isfacility"]==1) & (~df["FLAG_M5RE"]) & mask_bucket3,
             "JumlahStabilPerorangan"] = df["jumlahbulanlaporan"]
        
        df.loc[(df["SEGMENT_FINAL"]=="PERORANGAN") & mask_depo & (df["isfacility"]==0) & mask_rate_low & mask_le2m 
            & (~df["FLAG_M5RE"]) & mask_bucket1,
             "JumlahStabilPerorangan"] = df["jumlahbulanlaporan"]
        df.loc[(df["SEGMENT_FINAL"]=="PERORANGAN") & mask_depo & (df["isfacility"]==0) & mask_rate_low & mask_le2m 
            & (~df["FLAG_M5RE"]) & mask_bucket2,
             "JumlahStabilPerorangan"] = df["jumlahbulanlaporan"]
        df.loc[(df["SEGMENT_FINAL"]=="PERORANGAN") & mask_depo & (df["isfacility"]==0) & mask_rate_low & mask_le2m 
            & (~df["FLAG_M5RE"]) & mask_bucket3,
             "JumlahStabilPerorangan"] = df["jumlahbulanlaporan"]
        
                # non pinjaman, rate rendah, nominal > 2M
        df.loc[
            (df["SEGMENT_FINAL"] == "PERORANGAN")
            & (~mask_10)
            & mask_rate_low
            & mask_gt2m
            & (~df["FLAG_M5RE"]) & mask_bucket1,
            "JumlahStabilPerorangan"
        ] = BATAS_STABIL

        df.loc[
            (df["SEGMENT_FINAL"] == "PERORANGAN")
            & (~mask_10)
            & mask_rate_low
            & mask_gt2m
            & (~df["FLAG_M5RE"]) & mask_bucket1,
            "JumlahTidakStabilPerorangan"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
            (df["SEGMENT_FINAL"] == "PERORANGAN")
            & (~mask_10)
            & mask_rate_low
            & mask_gt2m
            & (~df["FLAG_M5RE"]) & mask_bucket2,
            "JumlahStabilPerorangan"
        ] = BATAS_STABIL

        df.loc[
            (df["SEGMENT_FINAL"] == "PERORANGAN")
            & (~mask_10)
            & mask_rate_low
            & mask_gt2m
            & (~df["FLAG_M5RE"]) & mask_bucket2,
            "JumlahTidakStabilPerorangan"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
            (df["SEGMENT_FINAL"] == "PERORANGAN")
            & (~mask_10)
            & mask_rate_low
            & mask_gt2m
            & (~df["FLAG_M5RE"]) & mask_bucket3,
            "JumlahStabilPerorangan"
        ] = BATAS_STABIL

        df.loc[
            (df["SEGMENT_FINAL"] == "PERORANGAN")
            & (~mask_10)
            & mask_rate_low
            & mask_gt2m
            & (~df["FLAG_M5RE"]) & mask_bucket3,
            "JumlahTidakStabilPerorangan"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL



        
        #deposito rate dibawah lps, nominal diatas 2 m dan ada pinjaman = stabil bucket 1
        df.loc[(df["SEGMENT_FINAL"]=="PERORANGAN") & mask_depo & mask_rate_low & mask_gt2m &
            (df["isfacility"]==1) & (~df["FLAG_M5RE"]) & mask_bucket1,
             "JumlahStabilPerorangan"] = BATAS_STABIL
        df.loc[(df["SEGMENT_FINAL"]=="PERORANGAN") & mask_depo & mask_rate_low & mask_gt2m &
            (df["isfacility"]==1) & (~df["FLAG_M5RE"]) & mask_bucket1,
             "JumlahTidakStabilPerorangan"] = df["jumlahbulanlaporan"] - BATAS_STABIL
        #bucket2
        df.loc[(df["SEGMENT_FINAL"]=="PERORANGAN") & mask_depo & mask_rate_low & mask_gt2m &
            (df["isfacility"]==1) & (~df["FLAG_M5RE"]) & mask_bucket2,
             "JumlahStabilPerorangan"] = BATAS_STABIL
        df.loc[(df["SEGMENT_FINAL"]=="PERORANGAN") & mask_depo & mask_rate_low & mask_gt2m &
            (df["isfacility"]==1) & (~df["FLAG_M5RE"]) & mask_bucket2,
             "JumlahTidakStabilPerorangan"] = df["jumlahbulanlaporan"] - BATAS_STABIL
        #bucket3
        df.loc[(df["SEGMENT_FINAL"]=="PERORANGAN") & mask_depo & mask_rate_low & mask_gt2m &
            (df["isfacility"]==1) & (~df["FLAG_M5RE"]) & mask_bucket3,
             "JumlahStabilPerorangan"] = BATAS_STABIL
        df.loc[(df["SEGMENT_FINAL"]=="PERORANGAN") & mask_depo & mask_rate_low & mask_gt2m &
            (df["isfacility"]==1) & (~df["FLAG_M5RE"]) & mask_bucket3,
             "JumlahTidakStabilPerorangan"] = df["jumlahbulanlaporan"] - BATAS_STABIL
        #deposito selain diatas dan rate tinggi = tidak stabil bucket 1
        df.loc[(df["SEGMENT_FINAL"]=="PERORANGAN") & mask_depo & mask_rate_high
            & (~df["FLAG_M5RE"]) & mask_bucket1,
             "JumlahTidakStabilPerorangan"] = df["jumlahbulanlaporan"]
        
        #bucket2
        df.loc[(df["SEGMENT_FINAL"]=="PERORANGAN") & mask_depo & mask_rate_high
            & (~df["FLAG_M5RE"]) & mask_bucket2,
             "JumlahTidakStabilPerorangan"] = df["jumlahbulanlaporan"]
        
        #bucket 3
        df.loc[(df["SEGMENT_FINAL"]=="PERORANGAN") & mask_depo & mask_rate_high
            & (~df["FLAG_M5RE"]) & mask_bucket3,
             "JumlahTidakStabilPerorangan"] = df["jumlahbulanlaporan"]
        
        
        # ======================================================
        # CATCH-ALL PERORANGAN (ANTI BOCOR)
        # ======================================================
        mask_stabil_umum = (
                (df["SEGMENT_FINAL"] == "PERORANGAN")
                & mask_le2m
                & mask_rate_low
                & mask_10
                & (~df["FLAG_M5RE"])
            )

        df.loc[
                mask_stabil_umum
                & (df["JumlahStabilPerorangan"] == 0)
                & (df["JumlahTidakStabilPerorangan"] == 0),
                "JumlahStabilPerorangan"
            ] = df["jumlahbulanlaporan"]
        
    

        # UMKM
                # UMKM
        #dibawah rate lps, dana dibawah 2m, bukan tabungan haji, bukan deposito = stabil
        df.loc[(df["SEGMENT_FINAL"]=="UMKM") & mask_le2m & mask_rate_low & mask_10 & (~df["FLAG_M5RE"]) & mask_bucket1,
               "JumlahStabilUMKM"] = df["jumlahbulanlaporan"]
        #dibawah rate lps tapi dana diatas 2m , bukan tabungan haji dan deposito = stabil 2m , sisa tidak stabil
        df.loc[(df["SEGMENT_FINAL"]=="UMKM") & mask_gt2m & mask_rate_low & mask_10 & (~df["FLAG_M5RE"]) & mask_bucket1,
               "JumlahStabilUMKM"] = BATAS_STABIL
        df.loc[(df["SEGMENT_FINAL"]=="UMKM") & mask_gt2m & mask_rate_low & mask_10 & (~df["FLAG_M5RE"]) & mask_bucket1,
               "JumlahTidakStabilUMKM"] = df["jumlahbulanlaporan"] - BATAS_STABIL
        #rate tinggi tapi dana dibawah 2m atau diatas 2m ada pinjaman atau tidak - tidak dijamin lps  = bukan dana stabil
        #bukan deposito dan bukan haji
        df.loc[(df["SEGMENT_FINAL"]=="UMKM") & mask_rate_high & mask_10 & (~df["FLAG_M5RE"]) & mask_bucket1,
               "JumlahTidakStabilUMKM"] = df ["jumlahbulanlaporan"]
        #haji dianggap stabil jika ada fasilitas
        df.loc[(df["SEGMENT_FINAL"]=="UMKM") & (df["isfacility"]==1) & (df["FLAG_M5RE"]) & mask_bucket1,
               "JumlahStabilUMKM"] = df["jumlahbulanlaporan"]
        #haji tidak ada pinjaman = tidak stabil
        df.loc[(df["SEGMENT_FINAL"]=="UMKM") & (df["isfacility"]==0) & (df["FLAG_M5RE"]) & mask_bucket1,
               "JumlahTidakStabilUMKM"] = df["jumlahbulanlaporan"]
        #deposito rate dibawah lps, nominal diabwah 2 m dan ada pinjaman = stabil
        #bucket1
        df.loc[(df["SEGMENT_FINAL"]=="UMKM") & mask_depo & mask_rate_low & mask_le2m &
            (df["isfacility"]==1) & (~df["FLAG_M5RE"]) & mask_bucket1,
             "JumlahStabilUMKM"] = df["jumlahbulanlaporan"]
        #bucket2
        df.loc[(df["SEGMENT_FINAL"]=="UMKM") & mask_depo & mask_rate_low & mask_le2m &
            (df["isfacility"]==1) & (~df["FLAG_M5RE"]) & mask_bucket2,
             "JumlahStabilUMKM"] = df["jumlahbulanlaporan"]
        #bucket3
        df.loc[(df["SEGMENT_FINAL"]=="UMKM") & mask_depo & mask_rate_low & mask_le2m &
            (df["isfacility"]==1) & (~df["FLAG_M5RE"]) & mask_bucket3,
             "JumlahStabilUMKM"] = df["jumlahbulanlaporan"]
        
        df.loc[(df["SEGMENT_FINAL"]=="UMKM") & mask_depo & (df["isfacility"]==0) & mask_rate_low & mask_le2m
            & (~df["FLAG_M5RE"]) & mask_bucket1,
             "JumlahStabilUMKM"] = df["jumlahbulanlaporan"]
        df.loc[(df["SEGMENT_FINAL"]=="UMKM") & mask_depo & (df["isfacility"]==0) & mask_rate_low & mask_le2m
            & (~df["FLAG_M5RE"]) & mask_bucket2,
             "JumlahStabilUMKM"] = df["jumlahbulanlaporan"]
        df.loc[(df["SEGMENT_FINAL"]=="UMKM") & mask_depo & (df["isfacility"]==0) & mask_rate_low & mask_le2m
            & (~df["FLAG_M5RE"]) & mask_bucket3,
             "JumlahStabilUMKM"] = df["jumlahbulanlaporan"]
        
        df.loc[
            (df["SEGMENT_FINAL"] == "UMKM")
            & (~mask_10)
            & mask_rate_low
            & mask_gt2m
            & (~df["FLAG_M5RE"]) & mask_bucket1,
            "JumlahStabilUMKM"
        ] = BATAS_STABIL

        df.loc[
            (df["SEGMENT_FINAL"] == "UMKM")
            & (~mask_10)
            & mask_rate_low
            & mask_gt2m
            & (~df["FLAG_M5RE"]) & mask_bucket1,
            "JumlahTidakStabilUMKM"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
            (df["SEGMENT_FINAL"] == "UMKM")
            & (~mask_10)
            & mask_rate_low
            & mask_gt2m
            & (~df["FLAG_M5RE"]) & mask_bucket2,
            "JumlahStabilUMKM"
        ] = BATAS_STABIL

        df.loc[
            (df["SEGMENT_FINAL"] == "UMKM")
            & (~mask_10)
            & mask_rate_low
            & mask_gt2m
            & (~df["FLAG_M5RE"]) & mask_bucket2,
            "JumlahTidakStabilUMKM"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
            (df["SEGMENT_FINAL"] == "UMKM")
            & (~mask_10)
            & mask_rate_low
            & mask_gt2m
            & (~df["FLAG_M5RE"]) & mask_bucket3,
            "JumlahStabilUMKM"
        ] = BATAS_STABIL

        df.loc[
            (df["SEGMENT_FINAL"] == "UMKM")
            & (~mask_10)
            & mask_rate_low
            & mask_gt2m
            & (~df["FLAG_M5RE"]) & mask_bucket3,
            "JumlahTidakStabilUMKM"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        #deposito rate dibawah lps, nominal diatas 2 m dan ada pinjaman = stabil
        #bucket1
        df.loc[(df["SEGMENT_FINAL"]=="UMKM") & mask_depo & mask_rate_low & mask_gt2m &
            (df["isfacility"]==1) & (~df["FLAG_M5RE"]) & mask_bucket1,
             "JumlahStabilUMKM"] = BATAS_STABIL
        df.loc[(df["SEGMENT_FINAL"]=="UMKM") & mask_depo & mask_rate_low & mask_gt2m &
            (df["isfacility"]==1) & (~df["FLAG_M5RE"]) & mask_bucket1,
             "JumlahTidakStabilUMKM"] = df["jumlahbulanlaporan"] - BATAS_STABIL
        #bucket2
        df.loc[(df["SEGMENT_FINAL"]=="UMKM") & mask_depo & mask_rate_low & mask_gt2m &
            (df["isfacility"]==1) & (~df["FLAG_M5RE"]) & mask_bucket2,
             "JumlahStabilUMKM"] = BATAS_STABIL
        df.loc[(df["SEGMENT_FINAL"]=="UMKM") & mask_depo & mask_rate_low & mask_gt2m &
            (df["isfacility"]==1) & (~df["FLAG_M5RE"]) & mask_bucket2,
             "JumlahTidakStabilUMKM"] = df["jumlahbulanlaporan"] - BATAS_STABIL
        #bucket3
        df.loc[(df["SEGMENT_FINAL"]=="UMKM") & mask_depo & mask_rate_low & mask_gt2m &
            (df["isfacility"]==1) & (~df["FLAG_M5RE"]) & mask_bucket3,
             "JumlahStabilUMKM"] = BATAS_STABIL
        df.loc[(df["SEGMENT_FINAL"]=="UMKM") & mask_depo & mask_rate_low & mask_gt2m &
            (df["isfacility"]==1) & (~df["FLAG_M5RE"]) & mask_bucket3,
             "JumlahTidakStabilUMKM"] = df["jumlahbulanlaporan"] - BATAS_STABIL
        #deposito selain diatas dan rate tinggi = tidak stabil
        #bucket1
        df.loc[(df["SEGMENT_FINAL"]=="UMKM") & mask_depo & mask_rate_high
            & (~df["FLAG_M5RE"]) & mask_bucket1,
             "JumlahTidakStabilUMKM"] = df["jumlahbulanlaporan"]
       
        #bucket2
        df.loc[(df["SEGMENT_FINAL"]=="UMKM") & mask_depo & mask_rate_high
            & (~df["FLAG_M5RE"]) & mask_bucket2,
             "JumlahTidakStabilUMKM"] = df["jumlahbulanlaporan"]
        
        #bucket3
        df.loc[(df["SEGMENT_FINAL"]=="UMKM") & mask_depo & mask_rate_high
            & (~df["FLAG_M5RE"]) & mask_bucket3,
             "JumlahTidakStabilUMKM"] = df["jumlahbulanlaporan"]
        
        
        mask_stabil_umum_umkm = (
                (df["SEGMENT_FINAL"] == "UMKM")
                & mask_le2m
                & mask_rate_low
                & mask_10
                & (~df["FLAG_M5RE"])
            )

        df.loc[
                mask_stabil_umum_umkm
                & (df["JumlahStabilUMKM"] == 0)
                & (df["JumlahTidakStabilUMKM"] == 0),
                "JumlahStabilUMKM"
            ] = df["jumlahbulanlaporan"]


        # KORP OPERASIONAL

        #bukan umkm, giro dan tabungan, rate dibawah lps, dan nominal dibawah 2m = stabil
        df.loc[(df["SEGMENT_FINAL"]=="KORP_OPERASIONAL") & mask_10 & mask_rate_low & mask_le2m
               &(~df["FLAG_M5RE"]) & mask_bucket1,
               "JumlahStabilKorporasiOperasional"] = df["jumlahbulanlaporan"]
        #bukan umkm, giro dan tabungan, bukan tabngan haji atau depo rate dibawah tapi nominal diatas 2m = stabil
        # 2m sisanya tidak stabil
        df.loc[(df["SEGMENT_FINAL"]=="KORP_OPERASIONAL") & mask_rate_low & mask_gt2m & mask_10 &
               (~df["FLAG_M5RE"]) & mask_bucket1,
               "JumlahStabilKorporasiOperasional"] = BATAS_STABIL
        df.loc[(df["SEGMENT_FINAL"]=="KORP_OPERASIONAL") & mask_rate_low & mask_gt2m & mask_10 &
               (~df["FLAG_M5RE"]) & mask_bucket1,
               "JumlahTidakStabilKorporasiOperasional"] = df["jumlahbulanlaporan"] - BATAS_STABIL
        #rate tinggi tabungan dan giro = tidak stabil
        df.loc[(df["SEGMENT_FINAL"]=="KORP_OPERASIONAL") & mask_rate_high & mask_10 & (~df["FLAG_M5RE"]) & mask_bucket1,
              # & (df["isfacility"]==1)
               "JumlahTidakStabilKorporasiOperasional"] = df ["jumlahbulanlaporan"]
         #bukan umkm, haji, rate dibawah lps, dan nominal dibawah 2m = stabil - non operasional
        df.loc[(df["SEGMENT_FINAL"]=="KORP_OPERASIONAL") & mask_10 & mask_rate_low & mask_le2m
               &(df["FLAG_M5RE"]) & mask_bucket1,
               "JumlahStabilKorporasiNonOperasional"] = df["jumlahbulanlaporan"]
        #bukan umkm, giro dan tabungan, bukan tabngan haji atau depo rate dibawah tapi nominal diatas 2m = stabil
        # 2m sisanya tidak stabil
        df.loc[(df["SEGMENT_FINAL"]=="KORP_OPERASIONAL") & mask_rate_low & mask_gt2m & mask_10 &
               (df["FLAG_M5RE"]) & mask_bucket1,
               "JumlahStabilKorporasiNonOperasional"] = BATAS_STABIL
        df.loc[(df["SEGMENT_FINAL"]=="KORP_OPERASIONAL") & mask_rate_low & mask_gt2m & mask_10 &
               (df["FLAG_M5RE"]),
               "JumlahTidakStabilKorporasiNonOperasional"] = df["jumlahbulanlaporan"] - BATAS_STABIL
         #bukan umkm, deposito , rate dibawah lps, dan nominal dibawah 2m = stabil non operasional
         #bucket1
        df.loc[(df["SEGMENT_FINAL"]=="KORP_OPERASIONAL") & mask_depo & mask_rate_low & mask_le2m
               &(~df["FLAG_M5RE"]) & mask_bucket1,
               "JumlahStabilKorporasiNonOperasional"] = df["jumlahbulanlaporan"]
        #bucket2
        df.loc[(df["SEGMENT_FINAL"]=="KORP_OPERASIONAL") & mask_depo & mask_rate_low & mask_le2m
               &(~df["FLAG_M5RE"]) & mask_bucket2,
               "JumlahStabilKorporasiNonOperasional"] = df["jumlahbulanlaporan"]
        #bucket3
        df.loc[(df["SEGMENT_FINAL"]=="KORP_OPERASIONAL") & mask_depo & mask_rate_low & mask_le2m
               &(~df["FLAG_M5RE"]) & mask_bucket3,
               "JumlahStabilKorporasiNonOperasional"] = df["jumlahbulanlaporan"]
        #bukan umkm, depo bukan tabngan haji atau depo rate dibawah tapi nominal diatas 2m = stabil
        # 2m sisanya tidak stabil
        #bucket1
        df.loc[(df["SEGMENT_FINAL"]=="KORP_OPERASIONAL") & mask_rate_low & mask_gt2m & mask_depo &
               (~df["FLAG_M5RE"]) & mask_bucket1,
               "JumlahStabilKorporasiNonOperasional"] = BATAS_STABIL
        df.loc[(df["SEGMENT_FINAL"]=="KORP_OPERASIONAL") & mask_rate_low & mask_gt2m & mask_depo &
               (~df["FLAG_M5RE"]) & mask_bucket1,
               "JumlahTidakStabilKorporasiNonOperasional"] = df["jumlahbulanlaporan"] - BATAS_STABIL
        df.loc[(df["SEGMENT_FINAL"]=="KORP_OPERASIONAL") & mask_rate_high & mask_depo & (~df["FLAG_M5RE"]) & mask_bucket1,
              # & (df["isfacility"]==1)
               "JumlahTidakStabilKorporasiNonOperasional"] = df ["jumlahbulanlaporan"]
          #bucket2
        df.loc[(df["SEGMENT_FINAL"]=="KORP_OPERASIONAL") & mask_rate_low & mask_gt2m & mask_depo &
               (~df["FLAG_M5RE"]) & mask_bucket2,
               "JumlahStabilKorporasiNonOperasional"] = BATAS_STABIL
        df.loc[(df["SEGMENT_FINAL"]=="KORP_OPERASIONAL") & mask_rate_low & mask_gt2m & mask_depo &
               (~df["FLAG_M5RE"]) & mask_bucket2,
               "JumlahTidakStabilKorporasiNonOperasional"] = df["jumlahbulanlaporan"] - BATAS_STABIL
        df.loc[(df["SEGMENT_FINAL"]=="KORP_OPERASIONAL") & mask_rate_high & mask_depo & (~df["FLAG_M5RE"]) & mask_bucket2,
              # & (df["isfacility"]==1)
               "JumlahTidakStabilKorporasiNonOperasional"] = df ["jumlahbulanlaporan"]
          #bucket3
        df.loc[(df["SEGMENT_FINAL"]=="KORP_OPERASIONAL") & mask_rate_low & mask_gt2m & mask_depo &
               (~df["FLAG_M5RE"]) & mask_bucket3,
               "JumlahStabilKorporasiNonOperasional"] = BATAS_STABIL
        df.loc[(df["SEGMENT_FINAL"]=="KORP_OPERASIONAL") & mask_rate_low & mask_gt2m & mask_depo &
               (~df["FLAG_M5RE"]) & mask_bucket3,
               "JumlahTidakStabilKorporasiNonOperasional"] = df["jumlahbulanlaporan"] - BATAS_STABIL
        df.loc[(df["SEGMENT_FINAL"]=="KORP_OPERASIONAL") & mask_rate_high & mask_depo & (~df["FLAG_M5RE"]) & mask_bucket3,
              # & (df["isfacility"]==1)
               "JumlahTidakStabilKorporasiNonOperasional"] = df ["jumlahbulanlaporan"]
        
        mask_stabil_umum_korp_operasional = (
                (df["SEGMENT_FINAL"] == "KORP_OPERASIONAL")
                & mask_le2m
                & mask_rate_low
                & mask_10
                & (~df["FLAG_M5RE"])
            )

        df.loc[
                mask_stabil_umum_korp_operasional
                & (df["JumlahStabilKorporasiOperasional"] == 0)
                & (df["JumlahTidakStabilKorporasiOperasional"] == 0),
                "JumlahStabilKorporasiOperasional"
            ] = df["jumlahbulanlaporan"]

        mask_non_op = df["SEGMENT_FINAL"] == "KORP_NON_OPERASIONAL"

        df.loc[mask_non_op, [
            "JumlahStabilKorporasiOperasional",
            "JumlahTidakStabilKorporasiOperasional"
        ]] = 0.0

        # fallback NaN → bucket 1

        mask_nonkeuangan = df["golonganpihaklawan"].str.startswith("S11001",na=False) | df["golonganpihaklawan"].str.startswith("S11002",na=False)
        mask_pemerintah = df["golonganpihaklawan"].str.startswith("S13",na=False)
        mask_pemerintah_negaralain = df["golonganpihaklawan"].isin(["S23AL","S23BL"])
        mask_public = df["golonganpihaklawan"].str.startswith("S150020",na=False) | df["golonganpihaklawan"].isin(["S1500299L"])
        mask_bank_multi = df["golonganpihaklawan"].str.startswith("S2LAL",na=False)
        mask_bi = df["golonganpihaklawan"].isin(["S121"])
        mask_banksentral_asing = df["golonganpihaklawan"].isin(["S221L"])
        mask_known = (
        mask_nonkeuangan
        | mask_pemerintah
        | mask_pemerintah_negaralain
        | mask_public
        | mask_bank_multi
        | mask_bi
        | mask_banksentral_asing
    )
        mask_lain = ~mask_known


        # KORP NON OPERASIONAL (fallback otomatis)
            # STABIL KORP NON OPERASIONAL (<= 2M) DEPOSITO BUKAN HAJI = STABIL
        #bucket1
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low &
        mask_le2m & mask_bucket1 & mask_nonkeuangan,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low &
        mask_le2m & mask_bucket1 & mask_pemerintah,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low &
        mask_le2m & mask_bucket1 & mask_pemerintah_negaralain,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low &
        mask_le2m & mask_bucket1 & mask_public,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low &
        mask_le2m & mask_bucket1 & mask_bank_multi,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low &
        mask_le2m & mask_bucket1 & mask_bi,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low &
        mask_le2m & mask_bucket1 & mask_banksentral_asing,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        #bucket2
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low &
        mask_le2m & mask_bucket2 & mask_nonkeuangan,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low &
        mask_le2m & mask_bucket2 & mask_pemerintah,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low &
        mask_le2m & mask_bucket2 & mask_pemerintah_negaralain,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low &
        mask_le2m & mask_bucket2 & mask_public,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low &
        mask_le2m & mask_bucket2 & mask_bank_multi,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low &
        mask_le2m & mask_bucket2 & mask_bi,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low &
        mask_le2m & mask_bucket2 & mask_banksentral_asing,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        #bucket3
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low &
        mask_le2m & mask_bucket3 & mask_nonkeuangan,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low &
        mask_le2m & mask_bucket3 & mask_pemerintah,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low &
        mask_le2m & mask_bucket3 & mask_pemerintah_negaralain,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low &
        mask_le2m & mask_bucket3 & mask_public,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low &
        mask_le2m & mask_bucket3 & mask_bank_multi,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low &
        mask_le2m & mask_bucket3 & mask_bi,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low &
        mask_le2m & mask_bucket3 & mask_banksentral_asing,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        #lainnya

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low &
        mask_le2m & mask_bucket1 & mask_lain,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low &
        mask_le2m & mask_bucket2 & mask_lain,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low &
        mask_le2m & mask_bucket3 & mask_lain,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]


        # 🔥 STABIL KORP NON OPERASIONAL (> 2M, RATE AMAN) DEPOSITO BUKAN HAJI = STABIL 2 M SISA TIDAK STABIL
        #bucket1
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket1 & mask_nonkeuangan,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket1 & mask_nonkeuangan,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket1 & mask_pemerintah,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket1 & mask_pemerintah,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket1 & mask_pemerintah_negaralain,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket1 & mask_pemerintah_negaralain,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket1 & mask_public,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket1 & mask_public,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket1 & mask_bank_multi,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket1 & mask_bank_multi,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket1 & mask_bi,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket1 & mask_bi,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket1 & mask_banksentral_asing,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket1 & mask_banksentral_asing,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL


         #bucket2
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket2 & mask_nonkeuangan,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket2 & mask_nonkeuangan,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket2 & mask_pemerintah,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket2 & mask_pemerintah,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket2 & mask_pemerintah_negaralain,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket2 & mask_pemerintah_negaralain,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket2 & mask_public,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket2 & mask_public,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket2 & mask_bank_multi,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket2 & mask_bank_multi,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket2 & mask_bi,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket2 & mask_bi,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket2 & mask_banksentral_asing,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket2 & mask_banksentral_asing,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL


         #bucket3
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket3 & mask_nonkeuangan,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket3 & mask_nonkeuangan,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket3 & mask_pemerintah,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket3 & mask_pemerintah,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket3 & mask_pemerintah_negaralain,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket3 & mask_pemerintah_negaralain,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket3 & mask_public,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket3 & mask_public,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket3 & mask_bank_multi,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket3 & mask_bank_multi,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket3 & mask_bi,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket3 & mask_bi,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket3 & mask_banksentral_asing,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket3 & mask_banksentral_asing,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        #lainnya
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket1 & mask_lain,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket1 & mask_lain,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket2 & mask_lain,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket2 & mask_lain,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket3 & mask_lain,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_depo & mask_rate_low
        & mask_gt2m & mask_bucket3 & mask_lain,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL



    #TABUNGAN HAJI DIBAWAH RATE DAN 2 M (SELALU DIBAWAH 2 M DAN RATE SIH) = STABIL
    #bucket1
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (df["FLAG_M5RE"]) &
        mask_le2m & mask_rate_low & mask_bucket1 & mask_nonkeuangan,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (df["FLAG_M5RE"]) &
        mask_le2m & mask_rate_low & mask_bucket1 & mask_pemerintah,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (df["FLAG_M5RE"]) &
        mask_le2m & mask_rate_low & mask_bucket1 & mask_pemerintah_negaralain,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (df["FLAG_M5RE"]) &
        mask_le2m & mask_rate_low & mask_bucket1 & mask_public,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (df["FLAG_M5RE"]) &
        mask_le2m & mask_rate_low & mask_bucket1 & mask_bank_multi,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (df["FLAG_M5RE"]) &
        mask_le2m & mask_rate_low & mask_bucket1 & mask_bi,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (df["FLAG_M5RE"]) &
        mask_le2m & mask_rate_low & mask_bucket1 & mask_banksentral_asing,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (df["FLAG_M5RE"]) &
        mask_le2m & mask_rate_low & mask_bucket1 & mask_lain,
         "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        

        # 🔥 STABIL KORP NON OPERASIONAL (> 2M, RATE AMAN) DEPOSITO BUKAN HAJI = STABIL 2 M SISA TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (df["FLAG_M5RE"]) & mask_rate_low &
        mask_gt2m & mask_bucket1 & mask_nonkeuangan,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL

        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_10 & (df["FLAG_M5RE"]) & mask_rate_low &
        mask_gt2m & mask_bucket1 & mask_nonkeuangan,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (df["FLAG_M5RE"]) & mask_rate_low &
        mask_gt2m & mask_bucket1 & mask_pemerintah,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL

        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_10 & (df["FLAG_M5RE"]) & mask_rate_low &
        mask_gt2m & mask_bucket1 & mask_pemerintah,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (df["FLAG_M5RE"]) & mask_rate_low &
        mask_gt2m & mask_bucket1 & mask_pemerintah_negaralain,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL

        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_10 & (df["FLAG_M5RE"]) & mask_rate_low &
        mask_gt2m & mask_bucket1 & mask_pemerintah_negaralain,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL


        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (df["FLAG_M5RE"]) & mask_rate_low &
        mask_gt2m & mask_bucket1 & mask_public,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL

        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_10 & (df["FLAG_M5RE"]) & mask_rate_low &
        mask_gt2m & mask_bucket1 & mask_public,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL


        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (df["FLAG_M5RE"]) & mask_rate_low &
        mask_gt2m & mask_bucket1 & mask_bank_multi,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL

        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_10 & (df["FLAG_M5RE"]) & mask_rate_low &
        mask_gt2m & mask_bucket1 & mask_bank_multi,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (df["FLAG_M5RE"]) & mask_rate_low &
        mask_gt2m & mask_bucket1 & mask_bi,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL

        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_10 & (df["FLAG_M5RE"]) & mask_rate_low &
        mask_gt2m & mask_bucket1 & mask_bi,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (df["FLAG_M5RE"]) & mask_rate_low &
        mask_gt2m & mask_bucket1 & mask_banksentral_asing,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL

        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_10 & (df["FLAG_M5RE"]) & mask_rate_low &
        mask_gt2m & mask_bucket1 & mask_banksentral_asing,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL


        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (df["FLAG_M5RE"]) & mask_rate_low &
        mask_gt2m & mask_bucket1 & mask_lain,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL

        # TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_10 & (df["FLAG_M5RE"]) & mask_rate_low &
        mask_gt2m & mask_bucket1 & mask_lain,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL



        # KORP NON OPERASIONAL BERAPAPUN NOMINALNYA DEPO  TAPI RATE TIDAK AMAN → TIDAK STABIL
        #bukcet 1
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_depo &
        mask_rate_high & mask_bucket1 & mask_nonkeuangan,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_depo &
        mask_rate_high & mask_bucket1 & mask_pemerintah,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_depo &
        mask_rate_high & mask_bucket1 & mask_pemerintah_negaralain,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_depo &
        mask_rate_high & mask_bucket1 & mask_public,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_depo &
        mask_rate_high & mask_bucket1 & mask_bank_multi,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_depo &
        mask_rate_high & mask_bucket1 & mask_bi,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]


        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_depo &
        mask_rate_high & mask_bucket1 & mask_banksentral_asing,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]


     #bukcet 2
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_depo &
        mask_rate_high & mask_bucket2 & mask_nonkeuangan,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_depo &
        mask_rate_high & mask_bucket2 & mask_pemerintah,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_depo &
        mask_rate_high & mask_bucket2 & mask_pemerintah_negaralain,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_depo &
        mask_rate_high & mask_bucket2 & mask_public,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_depo &
        mask_rate_high & mask_bucket2 & mask_bank_multi,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_depo &
        mask_rate_high & mask_bucket2 & mask_bi,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]


        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_depo &
        mask_rate_high & mask_bucket2 & mask_banksentral_asing,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

         #bukcet 3
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_depo &
        mask_rate_high & mask_bucket3 & mask_nonkeuangan,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_depo &
        mask_rate_high & mask_bucket3 & mask_pemerintah,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_depo &
        mask_rate_high & mask_bucket3 & mask_pemerintah_negaralain,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_depo &
        mask_rate_high & mask_bucket3 & mask_public,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_depo &
        mask_rate_high & mask_bucket3 & mask_bank_multi,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_depo &
        mask_rate_high & mask_bucket3 & mask_bi,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]


        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_depo &
        mask_rate_high & mask_bucket3 & mask_banksentral_asing,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_depo &
        mask_rate_high & mask_bucket1 & mask_lain,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_depo &
        mask_rate_high & mask_bucket2 & mask_lain,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_depo &
        mask_rate_high & mask_bucket3 & mask_lain,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        

        # KORP NON OPERASIONAL BERAPAPUN NOMINALNYA DEPO  TAPI RATE TIDAK AMAN → TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_10 & (df["FLAG_M5RE"]) &
        mask_rate_high & mask_bucket1 & mask_nonkeuangan,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_10 & (df["FLAG_M5RE"]) &
        mask_rate_high & mask_bucket1 & mask_pemerintah,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_10 & (df["FLAG_M5RE"]) &
        mask_rate_high & mask_bucket1 & mask_pemerintah_negaralain,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_10 & (df["FLAG_M5RE"]) &
        mask_rate_high & mask_bucket1 & mask_public,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_10 & (df["FLAG_M5RE"]) &
        mask_rate_high & mask_bucket1 & mask_bank_multi,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_10 & (df["FLAG_M5RE"]) &
        mask_rate_high & mask_bucket1 & mask_bi,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_10 & (df["FLAG_M5RE"]) &
        mask_rate_high & mask_bucket1 & mask_banksentral_asing,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") &  mask_10 & (df["FLAG_M5RE"]) &
        mask_rate_high & mask_bucket1 & mask_lain,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]


        # KORP NON OPERASIONAL GIRO/TABUNGAN NON-HAJI <=2M RATE LOW → STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_le2m & mask_rate_low & mask_bucket1
        & mask_nonkeuangan,
        "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_le2m & mask_rate_low & mask_bucket1
        & mask_pemerintah,
        "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_le2m & mask_rate_low & mask_bucket1
        & mask_pemerintah_negaralain,
        "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_le2m & mask_rate_low & mask_bucket1
        & mask_public,
        "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_le2m & mask_rate_low & mask_bucket1
        & mask_bank_multi,
        "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_le2m & mask_rate_low & mask_bucket1
        & mask_bi,
        "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]


        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_le2m & mask_rate_low & mask_bucket1
        & mask_banksentral_asing,
        "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]


        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_le2m & mask_rate_low & mask_bucket1
        & mask_lain,
        "JumlahStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        # KORP NON OPERASIONAL GIRO/TABUNGAN NON-HAJI >2M RATE LOW → STABIL 2M, SISA TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_gt2m & mask_rate_low
        & mask_bucket1 & mask_nonkeuangan,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_gt2m & mask_rate_low
        & mask_bucket1 & mask_nonkeuangan,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_gt2m & mask_rate_low
        & mask_bucket1 & mask_pemerintah,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_gt2m & mask_rate_low
        & mask_bucket1 & mask_pemerintah,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_gt2m & mask_rate_low
        & mask_bucket1 & mask_pemerintah_negaralain,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_gt2m & mask_rate_low
        & mask_bucket1 & mask_pemerintah_negaralain,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL


        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_gt2m & mask_rate_low
        & mask_bucket1 & mask_public,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_gt2m & mask_rate_low
        & mask_bucket1 & mask_public,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_gt2m & mask_rate_low
        & mask_bucket1 & mask_bank_multi,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_gt2m & mask_rate_low
        & mask_bucket1 & mask_bank_multi,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_gt2m & mask_rate_low
        & mask_bucket1 & mask_bi,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_gt2m & mask_rate_low
        & mask_bucket1 & mask_bi,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_gt2m & mask_rate_low
        & mask_bucket1 & mask_banksentral_asing,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_gt2m & mask_rate_low
        & mask_bucket1 & mask_banksentral_asing,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL


        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_gt2m & mask_rate_low
        & mask_bucket1 & mask_lain,
        "JumlahStabilKorporasiNonOperasional"
        ] = BATAS_STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_gt2m & mask_rate_low
        & mask_bucket1 & mask_lain,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"] - BATAS_STABIL

        # KORP NON OPERASIONAL GIRO/TABUNGAN NON-HAJI RATE HIGH → TIDAK STABIL
        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_rate_high & mask_bucket1 & mask_nonkeuangan,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_rate_high & mask_bucket1 & mask_pemerintah,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_rate_high & mask_bucket1 & mask_pemerintah_negaralain,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_rate_high & mask_bucket1 & mask_public,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_rate_high & mask_bucket1 & mask_bank_multi,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_rate_high & mask_bucket1 & mask_bi,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        df.loc[
        (df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL") & mask_10 & (~df["FLAG_M5RE"]) & mask_rate_high & mask_bucket1 & mask_lain,
        "JumlahTidakStabilKorporasiNonOperasional"
        ] = df["jumlahbulanlaporan"]

        mask_stabil_umum_korp_non_operasional = (
                (df["SEGMENT_FINAL"] == "KORP_NON_OPERASIONAL")
                & mask_le2m
                & mask_rate_low
                & mask_10
                & (~df["FLAG_M5RE"])
            )

        df.loc[
                mask_stabil_umum_korp_non_operasional
                & (df["JumlahStabilKorporasiNonOperasional"] == 0)
                & (df["JumlahTidakStabilKorporasiNonOperasional"] == 0),
                "JumlahStabilKorporasiNonOperasional"
            ] = df["jumlahbulanlaporan"]

    

# ======================================================
# 🔍 DEBUG BARIS BOCOR (TIDAK MENGUBAH LOGIKA)
# ======================================================

        # total yang sudah dialokasikan ke kolom stabil/tidak stabil
        df["_TOTAL_HITUNG"] = df[out_cols].sum(axis=1)

# ambil baris yang nilainya tidak utuh teralokasi
        df_bocor = df.loc[
        df["_TOTAL_HITUNG"] != df["jumlahbulanlaporan"],
        [
        "nomorrekening",
        "SEGMENT_FINAL",
        "golonganpihaklawan",
        "FLAG_M5RE",
        "jumlahbulanlaporan",
        "_TOTAL_HITUNG",
        "sukubungapersentaseimbalanbulanlaporan",
        "Rate_LPS"
        ] + out_cols
        ].copy()

        print("===================================")
        print("JUMLAH BARIS BOCOR :", len(df_bocor))
        print(
            "TOTAL NOMINAL BOCOR:",
        (df["jumlahbulanlaporan"] - df["_TOTAL_HITUNG"]).sum()
        )
        print("===================================")

# flag kondisi (HANYA UNTUK ANALISIS)
        df_bocor["_le2m"] = df_bocor["jumlahbulanlaporan"] <= BATAS_STABIL
        df_bocor["_rate_low"] = (
        df_bocor["sukubungapersentaseimbalanbulanlaporan"]
        <= df_bocor["Rate_LPS"]
        )

        # ringkasan pola kebocoran
        print("\n=== RINGKASAN POLA BARIS BOCOR ===")
        print(
         df_bocor
        .groupby(["SEGMENT_FINAL", "_le2m", "_rate_low"])
        ["jumlahbulanlaporan"]
        .sum()
        )

        # contoh baris bocor (biar kelihatan konkret)
        print("\n=== CONTOH BARIS BOCOR (5 TERATAS) ===")
        print(df_bocor[["nomorrekening", "SEGMENT_FINAL", "golonganpihaklawan", "FLAG_M5RE", "jumlahbulanlaporan", "_TOTAL_HITUNG", "sukubungapersentaseimbalanbulanlaporan", "Rate_LPS", "_le2m", "_rate_low"]].head(5).to_string(index=False))

        # Debug specific columns for leaking rows
        print("\n=== DEBUG LEAKING ROWS ===")
        for idx, row in df_bocor.head(5).iterrows():
            print(f"Row {idx}: nomorrekening={row['nomorrekening']}, golonganpihaklawan={row['golonganpihaklawan']}, FLAG_M5RE={row['FLAG_M5RE']}, mask_10={not bool(row['nomorrekening'].isalnum() and any(c.isalpha() for c in str(row['nomorrekening'])))}")

        


        # ================= EXPORT =================
        obj_cols = df.select_dtypes(include="object").columns
        df[obj_cols] = df[obj_cols].apply(lambda s: s.str.replace(ILLEGAL_CHARS_RE, "", regex=True))
        def sum_bucket(df, kolom, bucket_mask):
            return df.loc[bucket_mask, kolom].sum()
        
        def sum_bucket_non(df, kolom, bucket_mask, kategori_mask):
            return df.loc[
            bucket_mask & kategori_mask,
            kolom
        ].sum()




        tanggal = (
            df["periodedata"]
            .dropna()
            .iloc[0]
            .strftime("%Y%m%d")
        )

        os.makedirs(output_dir, exist_ok=True)
        out_base = os.path.join(output_dir, f"{data_filename}_{tanggal}.xlsx")
        out_file = safe_output_path(out_base)

        with pd.ExcelWriter(out_file, engine="openpyxl") as writer:

            summary = pd.DataFrame({
            "Kategori": [
                "Perorangan",
                "UMKM",
                "Korp Operasional",
                "Korp Non Operasional"
            ],

            # ================= STABIL =================
            "Stabil Bucket 1 (<180)": [
                sum_bucket(df, "JumlahStabilPerorangan", mask_bucket1),
                sum_bucket(df, "JumlahStabilUMKM", mask_bucket1),
                sum_bucket(df, "JumlahStabilKorporasiOperasional", mask_bucket1),
                sum_bucket(df, "JumlahStabilKorporasiNonOperasional", mask_bucket1)
                

            ],
            "Stabil Bucket 2 (180-364)": [
                sum_bucket(df, "JumlahStabilPerorangan", mask_bucket2),
                sum_bucket(df, "JumlahStabilUMKM", mask_bucket2),
                sum_bucket(df, "JumlahStabilKorporasiOperasional", mask_bucket2),
                sum_bucket(df, "JumlahStabilKorporasiNonOperasional", mask_bucket2)
                
            ],
            "Stabil Bucket 3 (>=365)": [
                sum_bucket(df, "JumlahStabilPerorangan", mask_bucket3),
                sum_bucket(df, "JumlahStabilUMKM", mask_bucket3),
                sum_bucket(df, "JumlahStabilKorporasiOperasional", mask_bucket3),
                sum_bucket(df, "JumlahStabilKorporasiNonOperasional", mask_bucket3)
            ],

            # ================= TIDAK STABIL =================
            "Tidak Stabil Bucket 1 (<180)": [
                sum_bucket(df, "JumlahTidakStabilPerorangan", mask_bucket1),
                sum_bucket(df, "JumlahTidakStabilUMKM", mask_bucket1),
                sum_bucket(df, "JumlahTidakStabilKorporasiOperasional", mask_bucket1),
                sum_bucket(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket1)
              
            ],
            "Tidak Stabil Bucket 2 (180-364)": [
                sum_bucket(df, "JumlahTidakStabilPerorangan", mask_bucket2),
                sum_bucket(df, "JumlahTidakStabilUMKM", mask_bucket2),
                sum_bucket(df, "JumlahTidakStabilKorporasiOperasional", mask_bucket2),
                sum_bucket(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket2)
            ],
            "Tidak Stabil Bucket 3 (>=365)": [
                sum_bucket(df, "JumlahTidakStabilPerorangan", mask_bucket3),
                sum_bucket(df, "JumlahTidakStabilUMKM", mask_bucket3),
                sum_bucket(df, "JumlahTidakStabilKorporasiOperasional", mask_bucket3),
                sum_bucket(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket3)
            ]
            })

            summary.to_excel(writer, sheet_name="Summary Bucket", index=False)

            summary_nonop = pd.DataFrame({
            "Kategori": [
                "Non Keuangan",
                "Pemerintah",
                "Pemerintah LN",
                "Public",
                "Bank Multilateral",
                "BI",
                "Bank Sentral Asing",
                "Lainnya"
            ],
            "Stabil Bucket 1": [
                sum_bucket_non(df, "JumlahStabilKorporasiNonOperasional", mask_bucket1, mask_nonkeuangan),
                sum_bucket_non(df, "JumlahStabilKorporasiNonOperasional", mask_bucket1, mask_pemerintah),
                sum_bucket_non(df, "JumlahStabilKorporasiNonOperasional", mask_bucket1, mask_pemerintah_negaralain),
                sum_bucket_non(df, "JumlahStabilKorporasiNonOperasional", mask_bucket1, mask_public),
                sum_bucket_non(df, "JumlahStabilKorporasiNonOperasional", mask_bucket1, mask_bank_multi),
                sum_bucket_non(df, "JumlahStabilKorporasiNonOperasional", mask_bucket1, mask_bi),
                sum_bucket_non(df, "JumlahStabilKorporasiNonOperasional", mask_bucket1, mask_banksentral_asing),
                sum_bucket_non(df, "JumlahStabilKorporasiNonOperasional", mask_bucket1, mask_lain),
            ],

            "Stabil Bucket 2": [
                sum_bucket_non(df, "JumlahStabilKorporasiNonOperasional", mask_bucket2, mask_nonkeuangan),
                sum_bucket_non(df, "JumlahStabilKorporasiNonOperasional", mask_bucket2, mask_pemerintah),
                sum_bucket_non(df, "JumlahStabilKorporasiNonOperasional", mask_bucket2, mask_pemerintah_negaralain),
                sum_bucket_non(df, "JumlahStabilKorporasiNonOperasional", mask_bucket2, mask_public),
                sum_bucket_non(df, "JumlahStabilKorporasiNonOperasional", mask_bucket2, mask_bank_multi),
                sum_bucket_non(df, "JumlahStabilKorporasiNonOperasional", mask_bucket2, mask_bi),
                sum_bucket_non(df, "JumlahStabilKorporasiNonOperasional", mask_bucket2, mask_banksentral_asing),
                sum_bucket_non(df, "JumlahStabilKorporasiNonOperasional", mask_bucket2, mask_lain),
            ],

            "Stabil Bucket 3": [
                sum_bucket_non(df, "JumlahStabilKorporasiNonOperasional", mask_bucket3, mask_nonkeuangan),
                sum_bucket_non(df, "JumlahStabilKorporasiNonOperasional", mask_bucket3, mask_pemerintah),
                sum_bucket_non(df, "JumlahStabilKorporasiNonOperasional", mask_bucket3, mask_pemerintah_negaralain),
                sum_bucket_non(df, "JumlahStabilKorporasiNonOperasional", mask_bucket3, mask_public),
                sum_bucket_non(df, "JumlahStabilKorporasiNonOperasional", mask_bucket3, mask_bank_multi),
                sum_bucket_non(df, "JumlahStabilKorporasiNonOperasional", mask_bucket3, mask_bi),
                sum_bucket_non(df, "JumlahStabilKorporasiNonOperasional", mask_bucket3, mask_banksentral_asing),
                sum_bucket_non(df, "JumlahStabilKorporasiNonOperasional", mask_bucket3, mask_lain),
            ],

            "Tidak Stabil Bucket 1": [
                sum_bucket_non(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket1, mask_nonkeuangan),
                sum_bucket_non(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket1, mask_pemerintah),
                sum_bucket_non(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket1, mask_pemerintah_negaralain),
                sum_bucket_non(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket1, mask_public),
                sum_bucket_non(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket1, mask_bank_multi),
                sum_bucket_non(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket1, mask_bi),
                sum_bucket_non(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket1, mask_banksentral_asing),
                sum_bucket_non(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket1, mask_lain),
            ],

            "Tidak Stabil Bucket 2": [
                sum_bucket_non(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket2, mask_nonkeuangan),
                sum_bucket_non(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket2, mask_pemerintah),
                sum_bucket_non(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket2, mask_pemerintah_negaralain),
                sum_bucket_non(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket2, mask_public),
                sum_bucket_non(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket2, mask_bank_multi),
                sum_bucket_non(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket2, mask_bi),
                sum_bucket_non(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket2, mask_banksentral_asing),
                sum_bucket_non(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket2, mask_lain),
            ],

            "Tidak Stabil Bucket 3": [
                sum_bucket_non(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket3, mask_nonkeuangan),
                sum_bucket_non(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket3, mask_pemerintah),
                sum_bucket_non(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket3, mask_pemerintah_negaralain),
                sum_bucket_non(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket3, mask_public),
                sum_bucket_non(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket3, mask_bank_multi),
                sum_bucket_non(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket3, mask_bi),
                sum_bucket_non(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket3, mask_banksentral_asing),
                sum_bucket_non(df, "JumlahTidakStabilKorporasiNonOperasional", mask_bucket3, mask_lain),
            ]

        })
            
            summary_nonop.to_excel(writer, sheet_name="Summary Bucket Non Operasional", index=False)


            #write_df_split(writer, df[df["SEGMENT_FINAL"]=="PERORANGAN"], "PERORANGAN")
           #write_df_split(writer, df[df["SEGMENT_FINAL"]=="DEPOSITO_PERORANGAN"], "DEPOSITO_PERORANGAN")
            #write_df_split(writer, df[df["SEGMENT_FINAL"]=="UMKM"], "UMKM")
            #write_df_split(writer, df[df["SEGMENT_FINAL"]=="DEPOSITO_UMKM"], "DEPOSITO_UMKM")
            #write_df_split(writer, df[df["SEGMENT_FINAL"]=="KORP_OPERASIONAL"], "KORP_OP")
            #write_df_split(writer, df[df["SEGMENT_FINAL"]=="KORP_NON_OPERASIONAL"], "KORP_NOP_OP")
           # write_df_split(writer, df[df["SEGMENT_FINAL"]=="DEPOSITO_KORP_OP"], "DEPOSITO_KORP_OP")

        print(f"File berhasil dibuat:\n{out_file}")
        return out_file

    except Exception:
        raise
