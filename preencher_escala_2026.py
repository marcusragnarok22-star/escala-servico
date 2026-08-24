from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import load_workbook


BASE = Path(__file__).resolve().parent
DB = BASE / "banco_escala_trabalho.xlsx"
SENIORITY = [
    "Luiz Flores",
    "Alex Ribeiro",
    "Marcus Araujo",
    "Antonio",
    "Caique",
    "Elias",
    "Guilherme",
    "Luis Frazão",
    "Jordan",
    "Patrick",
]
START = date(2026, 8, 24)
END = date(2026, 12, 31)
EMBALAR_START = [
    ["Alex Ribeiro", "Marcus Araujo"],
    ["Marcus Araujo", "Luiz Flores"],
    ["Antonio", "Caique"],
]


def main():
    wb = load_workbook(DB)
    people_ws = wb["Pessoas"]
    tasks_ws = wb["Tarefas"]
    people = {
        str(row[1].value): int(row[0].value)
        for row in people_ws.iter_rows(min_row=3, max_col=3)
        if row[0].value and row[2].value != "Não"
    }
    missing = [name for name in SENIORITY if name not in people]
    if missing:
        raise ValueError(f"Funcionários não encontrados: {', '.join(missing)}")

    tasks = {
        str(row[1].value): int(row[0].value)
        for row in tasks_ws.iter_rows(min_row=3, max_col=5)
        if row[0].value and row[4].value != "Não"
    }
    slots = (
        [tasks["Puxe"]]
        + [tasks["Embalar cargas"]] * 2
        + [tasks["Pequenos Volumes"]] * 6
        + [tasks["Dolly"]]
    )

    rows = []
    escala_id = 1
    period = 0
    current = START
    while current <= END:
        puxe = SENIORITY[period % len(SENIORITY)]
        dolly_order = list(reversed(SENIORITY))
        dolly = dolly_order[period % len(dolly_order)]
        if period < len(EMBALAR_START):
            embalar = EMBALAR_START[period]
        else:
            embalar = [
                name
                for name in SENIORITY
                if name not in {puxe, dolly}
            ][:2]
        assigned = [puxe, *embalar]
        remaining = [name for name in SENIORITY if name not in assigned and name != dolly]
        people_by_slot = assigned + remaining + [dolly]
        for workday in (current, current + timedelta(days=1)):
            for slot, task_id in enumerate(slots):
                person_id = people[people_by_slot[slot]]
                rows.append(
                    (
                        escala_id,
                        datetime.combine(workday, datetime.min.time()),
                        person_id,
                        task_id,
                    )
                )
                escala_id += 1
        period += 1
        current += timedelta(days=4)

    ws = wb["Escala"]
    if ws.max_row >= 3:
        ws.delete_rows(3, ws.max_row - 2)
    for row_number, row in enumerate(rows, 3):
        for column, value in enumerate(row, 1):
            ws.cell(row_number, column, value)
    wb.save(DB)
    print(f"Gerados {len(rows)} registros em {period} períodos de trabalho.")


if __name__ == "__main__":
    main()