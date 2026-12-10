import shutil
from datetime import date

MONTHS = ["ene", "feb", "mar", "abr", "may", "jun",
          "jul", "ago", "sep", "oct", "nov", "dic"]


def backup_path(day: date) -> str:
    return f"respaldos/control-mensajeros-{MONTHS[day.month - 1]}-{day.day}.xlsx"


def new_file():
    shutil.copy2("control-mensajeros-base.xlsx", backup_path(date.today()))


if __name__ == "__main__":
    new_file()