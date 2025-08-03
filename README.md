# Jira Report Generator

Скрипт для формирования ежемесячного отчёта из Jira в Excel.

## 📌 Подготовка

1. Установите Python 3.10+  
   Проверить:

   ```bash
   python3 --version
   ```

2. Клонируйте репозиторий:

```bash
git clone https://github.com/yourname/jira-report.git
cd jira-report
```

3. Создайте виртуальное окружение:

```bash
python3 -m venv venv
source venv/bin/activate   # Linux/Mac
venv\Scripts\activate      # Windows
```

4. Установите зависимости:

```bash
pip install -r requirements.txt
```

5. Создайте или редактируйте файл .env (можно скопировать из примера):

```bash
JIRA_URL=https://jira.adamants.kz
JIRA_USER=your_login
JIRA_TOKEN=your_password_or_token

# Формат YYYY-MM, если пусто — отчёт за прошлый месяц
REPORT_MONTH=

# ФИО для заголовка
USER_NAME=Ваше ФИО

# Порядок сортировки статусов через запятую
STATUS_ORDER=Готово,Надо сделать,Тест завершен,Отмена

# Статусы, которые нужно исключить
EXCLUDE_STATUSES=Отмена
```

6. 📌 Запуск

```bash
python jira_report.py
```

Настройки (в .env)

````bash
REPORT_MONTH
Формат YYYY-MM. Если пусто — отчёт за прошлый месяц.

USER_NAME
ФИО для заголовка.

STATUS_ORDER
Порядок сортировки статусов через запятую.

EXCLUDE_STATUSES
Статусы, которые нужно исключить (через запятую).

EXTRA_DATES (опционально, если будет добавлено)
Дополнительные даты для включения в отчёт, формат: YYYY-MM-DD,YYYY-MM-DD.```
````
