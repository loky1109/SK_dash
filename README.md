# Дашборд телефонии

Конвейер: отчёты платформы -> макрос Excel -> CSV -> Hugging Face -> (GitHub Actions + DuckDB) -> Parquet-звезда -> Streamlit.

## Что где живёт

| Где | Что |
|---|---|
| Этот репозиторий | Код пайплайна, словари (`dictionaries.csv`), настройка автообновления |
| Датасет Hugging Face, папка `raw/` | Исходные CSV за каждый день (`incoming_ГГГГ-ММ-ДД.csv`, `accepted_ГГГГ-ММ-ДД.csv`) — продукция макроса Excel |
| Датасет Hugging Face, папка `data/` | Готовые Parquet-таблицы (звёздная схема), их читает дашборд |
| Streamlit Community Cloud | Сам дашборд |

## Ежедневная работа (для ответственного за данные)

1. Получить от платформы два отчёта xlsx, прогнать через макрос Excel:
   «1. Импорт» -> «2. Конвертация» -> «3. Экспорт CSV» (на листе «Ошибки»
   не должно остаться незакрытых значений; новые — сначала внести в
   `dictionaries.csv` в этом репозитории, затем перезапустить «2. Конвертацию»).
2. Загрузить два полученных CSV в датасет Hugging Face: **Files and versions ->
   Add file -> Upload files**, выбрать папку `raw/` (создать при первой загрузке).
3. Запустить обработку: вкладка **Actions** -> «Обновление данных» ->
   **Run workflow**. Либо ничего не делать: обработка запускается сама
   каждое утро (~07:00 МСК) и собирает всё загруженное за сутки.
4. Проверить статус: зелёный значок — данные в `data/` обновлены.

## Формат raw CSV

Разделитель `;`, кодировка UTF-8, даты `ГГГГ-ММ-ДД ЧЧ:ММ:СС`, дробная
часть через точку. Текстовых значений в fact-таблицах нет — только
числовые id, расшифровка в `dictionaries.csv` и Parquet-измерениях.

## dictionaries.csv

Один файл на все справочники. Формат строки: `тег;id;ключ;атрибут`.
Теги: `projects, session_flags, results, transfers, lines, districts,
operators`. Ключ — значение из отчёта (для операторов — логин),
атрибут: для `districts` — округ, для `operators` — ФИО.
Комментарии — строки с `#`. Правится через веб-редактор GitHub
(карандаш на странице файла). Старые id не переиспользовать.

## Первая настройка (один раз)

1. Создать этот репозиторий на GitHub и загрузить в него файлы проекта.
2. Завести аккаунт на huggingface.co, создать **Dataset** (тип «dataset»,
   публичный, имя латиницей, напр. `telephony-data`).
3. Там же: Settings -> Access Tokens -> New token (роль **Write**) —
   скопировать токен.
4. В репозитории GitHub: Settings -> Secrets and variables -> Actions ->
   New repository secret, имя `HF_TOKEN`, значение — токен из п. 3.
5. Заменить два плейсхолдера `ВАШ_АККАУНТ` в `.github/workflows/update.yml`
   (аккаунт Hugging Face и адрес этого репозитория).
6. В модуле макроса Excel (`DICT_URL`) прописать адрес
   `https://raw.githubusercontent.com/ВАШ_АККАУНТ/ВАШ_РЕПО/main/dictionaries.csv`.

## Пайплайн (pipeline/build.py)

Читает все `raw/*.csv`, дедуплицирует по паре (проект, родительская сессия)
оставляя самый поздний звонок, присоединяет принятые к поступившим по
`call_id`, собирает измерения из `dictionaries.csv` (+ календарь) и публикует
Parquet в `data/`. Звёздная схема: `fact_calls` + `dim_project`,
`dim_session_flag`, `dim_result`, `dim_transfer`, `dim_line`, `dim_district`,
`dim_operator`, `dim_date`.

Локальная проверка без Hugging Face:

```
MODE=local RAW_DIR=папка_с_CSV DICT_PATH=dictionaries.csv OUT_DIR=out python pipeline/build.py
```
