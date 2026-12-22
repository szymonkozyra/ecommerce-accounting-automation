"""Generate a fictional przychody.xlsx sample workbook matching real Allegro exports."""

from pathlib import Path

import pandas as pd

OUTPUT_PATH = Path(__file__).resolve().parent / "przychody.xlsx"
FORMULA_PREFIXES = ("=", "+", "-", "@")

rows = [
    {
        "data": "05.03.2026 14:20",
        "data zaksięgowania": None,
        "identyfikator": "11111111-2222-3333-4444-555555555555",
        "operacja": "wpłata",
        "operator": "PayU",
        "kupujący": "Client:10000001;Jan Kowalski;Przykładowa 1/2;00-001 Warszawa",
        "oferta": "1000000001;Wireless USB Mouse Black;2 szt.",
        "dostawa": "10.95 zł",
        "kwota": "99.99 zł",
        "saldo": "99.99 zł",
        "szczegóły operacji": None,
    },
    {
        "data": "06.03.2026 10:19",
        "data zaksięgowania": None,
        "identyfikator": "22222222-3333-4444-5555-666666666666",
        "operacja": "wpłata",
        "operator": "Przelewy24",
        "kupujący": "Client:10000002;Anna Nowak;Testowa 5;30-001 Kraków",
        "oferta": (
            "1000000002;USB-C Braided Cable 2m;8 szt."
            "|1000000002;USB-C Braided Cable 2m;2 szt."
        ),
        "dostawa": "0.00 zł",
        "kwota": "200.00 zł",
        "saldo": "299.99 zł",
        "szczegóły operacji": None,
    },
    {
        "data": "17.03.2026 15:56",
        "data zaksięgowania": None,
        "identyfikator": "33333333-4444-5555-6666-777777777777",
        "operacja": "wpłata",
        "operator": "Przelewy24",
        "kupujący": "demo_seller;Demo Seller;Magazynowa 1;00-002 Warszawa",
        "oferta": (
            "aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee;"
            "Supplement for refund of payment 11111111-2222-3333-4444-555555555555;1 szt."
        ),
        "dostawa": "-",
        "kwota": "49.99 zł",
        "saldo": "250.00 zł",
        "szczegóły operacji": None,
    },
    {
        "data": "18.03.2026 19:45",
        "data zaksięgowania": None,
        "identyfikator": "bbbbbbbb-cccc-dddd-eeee-ffffffffffff",
        "operacja": "wpłata",
        "operator": "PayU",
        "kupujący": "=SUM(1,2)_buyer;Test User;Nowa 3;20-001 Lublin",
        "oferta": "abcdef12-3456-7890-abcd-ef1234567890;Desk Lamp;1 szt.",
        "dostawa": "9.99 zł",
        "kwota": "129.99 zł",
        "saldo": "379.99 zł",
        "szczegóły operacji": None,
    },
]


def main() -> None:
    OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(OUTPUT_PATH, engine="openpyxl") as writer:
        pd.DataFrame(rows).to_excel(writer, sheet_name="operacje", index=False)
        worksheet = writer.sheets["operacje"]
        for row in worksheet.iter_rows(min_row=2):
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith(FORMULA_PREFIXES):
                    # Keep formula-like test strings literal so pandas (data_only=True) reads them.
                    cell.data_type = "s"
                    cell.number_format = "@"

    print(f"Created sample workbook: {OUTPUT_PATH.resolve()}")


if __name__ == "__main__":
    main()