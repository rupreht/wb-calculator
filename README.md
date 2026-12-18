# excel-tools

Проект для работы с Excel-файлами (`.xlsx`) на Python: чтение, запись, просмотр структуры книги + CLI.

## Стек

- Python 3.9+ (проверено на 3.15; `.venv` уже создан)
- pandas — табличные данные
- openpyxl — чтение/запись книг, метаданные

## Установка

### 1. Python

Проверьте версию:

```bash
python3 --version
```

Нужен Python 3.9 или новее. Если Python не установлен (или версия старше 3.9):

- **macOS (Homebrew):**
  ```bash
  brew install python@3.15
  ```
- **Windows:** скачайте установщик с [python.org](https://www.python.org/downloads/) или используйте:
  ```powershell
  winget install Python.Python.3.15
  ```
- **Linux (Debian/Ubuntu):**
  ```bash
  sudo apt update && sudo apt install python3 python3-venv python3-pip
  ```

### 2. Виртуальное окружение `.venv`

В корне проекта:

```bash
# создать окружение (если ещё не создано)
python3 -m venv .venv

# активировать — macOS / Linux
source .venv/bin/activate

# активировать — Windows (PowerShell)
.venv\Scripts\Activate.ps1
# или Windows (cmd)
.venv\Scripts\activate.bat
```

После активации в начале приглашения появится `(.venv)`. Проверить, что используется нужный Python:

```bash
python --version
which python   # Windows: where python
```

### 3. Зависимости

```bash
pip install --upgrade pip
pip install -e ".[dev]"
```

Выйти из окружения: `deactivate`.

> Если `.venv` уже существует в проекте, шаг 2 (создание) можно пропустить — сразу активируйте окружение.

## CLI

```bash
# структура книги: листы, размеры, колонки
excel info data/example.xlsx

# прочитать лист в консоль (или JSON)
excel read data/example.xlsx --sheet Данные --limit 5
excel read data/example.xlsx --json

# записать CSV/JSON/XLSX в новый (или существующий с --append) файл
excel write input.csv out.xlsx --sheet Данные
excel write input.csv out.xlsx --sheet Ещё --append
```

## Из Python

```python
from excel_tools import list_sheets, read_sheet, workbook_info, write_sheet

df = read_sheet("data/example.xlsx", sheet="Данные")
df["total"] = df["amount"] * 2
write_sheet(df, "data/result.xlsx", sheet="Данные")
```

## Скрипты

### Перечисления по артикулам продавца

`scripts/aggregate_payments.py` считает сумму перечислений и количество проданного по артикулам продавца из отчёта поставщика WB и сохраняет результат в новый `.xlsx` без лишних колонок.

```bash
source .venv/bin/activate
python scripts/aggregate_payments.py \
  data/supplier-goods-230156-2026-12-01-2026-12-18-hcecmcwon.XLSX \
  data/payments-by-article.xlsx
```

Что делает скрипт:

- читает лист отчёта напрямую из XML (в таких отчётах бывает некорректный `dimension="A1"`, и openpyxl/pandas видят только одну строку);
- находит строку заголовков по колонке «Артикул продавца»;
- группирует строки по «Артикул продавца»;
- суммирует «К перечислению за товар, руб.» → **Сумма перечислений, руб.**;
- суммирует «Выкупили, шт.» → **Количество проданного, шт.**;
- сортирует по артикулу и записывает только три колонки:
  `Артикул продавца | Количество проданного, шт. | Сумма перечислений, руб.`

Второй аргумент (выходной файл) необязателен, по умолчанию `data/payments-by-article.xlsx`.

## Тесты

```bash
pytest -q
```
