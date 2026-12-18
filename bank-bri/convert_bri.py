import os
import uuid
import pandas as pd
from parser7_bri import parse_bri


def convert_bri(pdf_files, output_dir: str = "outputs") -> str:

    rows = []

    # =============================
    # LOOP SEMUA FILE PDF
    # =============================
    for pdf_path in pdf_files:

        data = parse_bri(pdf_path)

        entitas = data.get("entitas", "")
        saldo_awal = data.get("saldo_awal", 0)
        transactions = data.get("transactions", [])

        # =============================
        # HEADER PER FILE
        # =============================
        rows.append(
            {
                "entitas": entitas,
                "tanggal": "",
                "uraian_transaksi": "",
                "saldo_awal": saldo_awal,
                "debit": "",
                "credit": "",
                "saldo": saldo_awal,  # ← fix: saldo_awal juga masuk kolom saldo
            }
        )

        # =============================
        # TRANSAKSI
        # =============================
        for trx in transactions:

            rows.append(
                {
                    "entitas": "",
                    "tanggal": trx.get("tanggal", ""),
                    "uraian_transaksi": trx.get("uraian_transaksi", ""),
                    "saldo_awal": "",
                    "debit": trx.get("debit", ""),
                    "credit": trx.get("credit", ""),
                    "saldo": trx.get("saldo", ""),
                }
            )

    # =============================
    # DATAFRAME
    # =============================
    df = pd.DataFrame(
        rows,
        columns=[
            "entitas",
            "tanggal",
            "uraian_transaksi",
            "saldo_awal",
            "debit",
            "credit",
            "saldo",
        ],
    )

    # =============================
    # BUAT FOLDER OUTPUT
    # =============================
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)

    # =============================
    # UNIQUE FILE NAME
    # =============================
    unique_id = uuid.uuid4().hex[:10]

    output_file = os.path.join(output_dir, f"mutasi_bri_{unique_id}.xlsx")

    # =============================
    # SAVE EXCEL
    # =============================
    df.to_excel(output_file, index=False)

    return output_file
