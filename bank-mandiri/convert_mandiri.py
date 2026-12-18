from openpyxl import Workbook


def generate_excel(data_list: list, output_path: str):

    if not isinstance(data_list, list):
        raise ValueError("Data harus berupa list hasil multi file")

    wb = Workbook()
    ws = wb.active
    ws.title = "Mutasi Mandiri"

    # Header kolom global (sekali saja di paling atas)
    ws.append(
        [
            "account_no",
            "account_name",
            "posting_date",
            "remark",
            "opening_balance",
            "debit",
            "credit",
            "balance",
        ]
    )

    if not data_list:
        wb.save(output_path)
        return

    # ================= LOOP SETIAP FILE =================
    for index, data in enumerate(data_list):

        account_no = data.get("account_no", "")
        account_name = data.get("account_name", "")
        opening_balance = data.get("opening_balance", 0)
        transactions = data.get("transactions", [])

        # -------- OPENING BALANCE --------
        ws.append(
            [
                account_no,
                account_name,
                "",
                "",
                opening_balance,
                "",
                "",
                opening_balance,
            ]
        )

        # -------- TRANSAKSI --------
        for trx in transactions:
            ws.append(
                [
                    account_no,
                    account_name,
                    trx.get("posting_date", ""),
                    trx.get("remark", ""),
                    "",
                    trx.get("debit", 0),
                    trx.get("credit", 0),
                    trx.get("balance", 0),
                ]
            )

    wb.save(output_path)
