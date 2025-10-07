import requests
import pandas as pd
from datetime import datetime
import calendar
import os
from dotenv import load_dotenv

load_dotenv()

JIRA_URL = os.getenv("JIRA_URL")
JIRA_USER = os.getenv("JIRA_USER")
JIRA_TOKEN = os.getenv("JIRA_TOKEN")
REPORT_MONTH = os.getenv("REPORT_MONTH")  # формат YYYY-MM или пусто
USER_NAME = os.getenv("USER_NAME", "___ФИО___")

# Читаем порядок сортировки и фильтры из .env
STATUS_ORDER = [s.strip() for s in os.getenv("STATUS_ORDER", "").split(",") if s.strip()]
EXCLUDE_STATUSES = [s.strip() for s in os.getenv("EXCLUDE_STATUSES", "").split(",") if s.strip()]


def get_target_month():
    """Определяет месяц отчета (из .env или прошлый месяц)."""
    if REPORT_MONTH:
        year, month = map(int, REPORT_MONTH.split("-"))
    else:
        today = datetime.today()
        first_day_this_month = datetime(today.year, today.month, 1)
        last_day_last_month = first_day_this_month - pd.Timedelta(days=1)
        year, month = last_day_last_month.year, last_day_last_month.month
    month_name = calendar.month_name[month]
    return year, month, month_name


def build_jql(year, month):
    """Строит JQL для выбранного месяца (учитывает конец последнего дня)."""
    start_date = datetime(year, month, 1).strftime("%Y-%m-%d")
    _, last_day = calendar.monthrange(year, month)
    end_date = datetime(year, month, last_day).strftime("%Y-%m-%d 23:59")

    jql = f'assignee = currentUser() AND updated >= "{start_date}" AND updated <= "{end_date}"'

    return jql



def fetch_jira_issues(jql):
    """Получает задачи из Jira."""
    url = f"{JIRA_URL}/rest/api/2/search"
    params = {
        "jql": jql,
        "maxResults": 1000,
        "fields": "summary,status,worklog"
    }
    headers = {"Accept": "application/json"}

    # Логируем полный URI (с параметрами)
    full_url = f"{url}?jql={params['jql']}&maxResults={params['maxResults']}&fields={params['fields']}"
    print(f"[INFO] Запрос в Jira: {full_url}")

    response = requests.get(url, headers=headers, params=params, auth=(JIRA_USER, JIRA_TOKEN))
    if response.status_code != 200:
        raise Exception(f"Ошибка {response.status_code}: {response.text}")

    return response.json().get("issues", [])


def author_matches_me(author: dict, me: str) -> bool:
    """Сверяем автора по name"""
    if not author:
        return False
    return author.get("name") == me


def process_work_logs(work_logs: list, me: str, start_dt: pd.Timestamp, end_dt: pd.Timestamp):
    """
    Фильтрует worklog'и:
    - оставляет только мои (author == me)
    - и только в диапазоне по дате started: [start_dt, end_dt]
    Возвращает (есть_ли_мои_логи, сумма_часов_за_период).
    """
    total_seconds = 0
    mine_found = False

    for w in work_logs or []:
        if not author_matches_me(w.get("author"), me):
            continue

        started_raw = w.get("started")
        if not started_raw:
            continue

        ts = pd.to_datetime(started_raw, utc=True, errors="coerce")
        if pd.isna(ts):
            continue
        # в naive для простого сравнения
        ts = ts.tz_convert(None) if ts.tzinfo is not None else ts

        if start_dt <= ts <= end_dt:
            mine_found = True
            total_seconds += int(w.get("timeSpentSeconds") or 0)

    return mine_found, total_seconds / 3600.0


def process_issues(issues, me, start_dt, end_dt):
    """Формирует DataFrame: фильтрует, сортирует, считает часы."""
    rows = []
    for issue in issues:
        status = issue["fields"]["status"]["name"]
        if status in EXCLUDE_STATUSES:  # фильтр по статусам
            continue
        
        work_logs = issue["fields"]["worklog"]["worklogs"]
        is_my_work_log, hours = process_work_logs(work_logs, me, start_dt, end_dt)

        key = issue.get("key")
        if not is_my_work_log:
            continue

        rows.append([
            None,
            issue["fields"]["summary"],
            status,
            issue["key"],
            hours  # <- сумма моих часов за месяц
        ])

    df = pd.DataFrame(rows, columns=[
        "№ п/п", "Наименование работ", "Статус выполнения", "Номер задачи в Jira", "Количество часов"
    ])

    if df.empty:
        return df

    # Сортировка по STATUS_ORDER
    if STATUS_ORDER:
        df["sort_key"] = df["Статус выполнения"].apply(
            lambda x: STATUS_ORDER.index(x) if x in STATUS_ORDER else len(STATUS_ORDER)
        )
        df = df.sort_values(by="sort_key").drop(columns=["sort_key"]).reset_index(drop=True)

    # Проставляем № п/п
    df["№ п/п"] = range(1, len(df) + 1)

    # Добавляем итог
    total_hours = df["Количество часов"].sum()
    df.loc[len(df)] = ["", "", "", "Итого:", total_hours]

    return df


def save_report(df, year, month, month_name):
    """Сохраняет Excel-отчет с заголовком."""
    os.makedirs("reports", exist_ok=True)

    month_short = month_name[:3].capitalize()
    header1 = f"{month_short}-{str(year)[-2:]}"
    header3 = f"Задание на {month_name.lower()} м‑ц {year} г. ____ {USER_NAME} работает с Портал"

    filename = f"reports/jira_report_{year}_{month}.xlsx"
    with pd.ExcelWriter(filename, engine="openpyxl") as writer:
        pd.DataFrame([[], [], []]).to_excel(writer, sheet_name="отчет", header=False, index=False)
        if not df.empty:
            df.to_excel(writer, sheet_name="отчет", index=False, startrow=3)
        ws = writer.sheets["отчет"]
        ws["A1"] = header1
        ws["B3"] = header3

    print(f"Отчет сохранен: {filename}")


def main():
    year, month, month_name = get_target_month()
    print(f"Формируем отчет за {month_name} {year}")

    jql = build_jql(year, month)
    issues = fetch_jira_issues(jql)

    start_dt = pd.Timestamp(f"{year:04d}-{month:02d}-01 00:00:00")
    last_day = calendar.monthrange(year, month)[1]
    end_dt = pd.Timestamp(f"{year:04d}-{month:02d}-{last_day} 23:59:59")

    df = process_issues(issues, JIRA_USER, start_dt, end_dt)
    if df.empty:
        print("Нет задач после применения фильтров.")
        return

    save_report(df, year, month, month_name)


if __name__ == "__main__":
    main()
