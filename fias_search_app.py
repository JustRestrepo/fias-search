#!/usr/bin/env python3
"""Графическая и консольная программа поиска строк по идентификаторам ФИАС."""

from argparse import ArgumentParser
import codecs
import csv
from datetime import datetime
import gzip
import io
from itertools import chain
import json
import os
from pathlib import Path
import queue
import re
import sys
import tarfile
import tempfile
import threading
import time
import zipfile

from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.workbook.properties import CalcProperties

APP_TITLE = "Поиск по ФИАС"
APP_VERSION = "5.1.0"
FIAS_HEADER = "Глобальный уникальный идентификатор дома по ФИАС"
SUPPORTED_SUFFIXES = {".zip", ".xlsx", ".csv", ".tgz", ".gz"}
INSTRUCTION_TEXT = """Поиск по ФИАС
Подробная инструкция по использованию программы · версия 5.1

Назначение программы
Программа создана для обработки выгрузок из ГИС ЖКХ сотрудниками Жилищного отдела МКУ «УЖКХ» Ворошиловского района города Ростова-на-Дону.
Она помогает быстро находить сведения об объектах жилищного фонда по списку глобальных уникальных идентификаторов домов по ФИАС и объединять найденные строки из нескольких таблиц в один файл Excel.
Программа предназначена для подготовки сводных данных, проверки наличия домов в выгрузке, сопоставления объектов и последующего анализа информации. Она не заменяет ГИС ЖКХ, не изменяет сведения в самой системе и не проверяет актуальность исходных данных: результат зависит от содержимого предоставленных выгрузок.

Что делает программа
• Читает таблицу с перечнем необходимых идентификаторов ФИАС.
• Обрабатывает одну или несколько выгрузок ГИС ЖКХ, включая архивы ZIP, TAR.GZ, TGZ и GZ.
• Находит все строки, в которых значение столбца ФИАС совпадает с одним из идентификаторов из перечня.
• Автоматически определяет столбец по слову «ФИАС» в названии или по идентификаторам в содержимом.
• Позволяет вручную указать точное название столбца ФИАС в исходных выгрузках.
• Сохраняет найденные строки в общую таблицу Excel с исходными столбцами.
• Позволяет сразу открыть основной результат кнопкой «Открыть результат».
• Отдельно показывает идентификаторы, для которых не найдено ни одной строки.
• Продолжает работу после ошибки в отдельном файле, сразу показывает текст ошибки и формирует отчёт о таких файлах.
• Сохраняет подробный журнал, позволяющий проверить порядок и результат обработки.
Повторяющиеся строки выгрузки сохраняются в результате, если они содержат нужный идентификатор. Сравнение идентификаторов выполняется без учёта регистра букв и пробелов в начале и конце значения.

1. Подготовка к работе
Для запуска нужны:
• файл FIAS_Search_v5_1.exe;
• одна или несколько выгрузок ГИС ЖКХ в поддерживаемом формате;
• таблица XLSX или CSV с перечнем идентификаторов ФИАС;
• папка, в которую будут сохранены результаты.
Установка программы и Python не требуется. Программу можно хранить в любой доступной папке на компьютере. Рекомендуется перед началом работы убедиться, что на диске достаточно свободного места для итоговых таблиц и временной обработки XLSX-файлов.

2. Требования к исходным таблицам
В каждой обрабатываемой таблице должна быть строка заголовков и столбец с идентификаторами ФИАС. Точное название «Глобальный уникальный идентификатор дома по ФИАС» больше не обязательно: программа находит столбец по слову «ФИАС» в заголовке или по значениям в данных. При неоднозначном определении название можно указать вручную.
Названия и порядок столбцов во всех исходных таблицах должны совпадать. Это необходимо для корректного объединения строк в один результат. Если структура отличается, такая таблица будет пропущена, а причина появится в отчёте об ошибках.
Для файлов XLSX обрабатывается активный лист. Перед запуском убедитесь, что нужный лист открыт и сохранён как активный. Таблица ФИАС также должна быть сохранена в формате XLSX или CSV.
Поддерживаются ZIP, TAR.GZ, TGZ, GZ, XLSX и CSV. Форматы XLS, RAR и 7Z не поддерживаются: их необходимо предварительно преобразовать в поддерживаемый формат.

3. Запуск программы
Откройте FIAS_Search_v5_1.exe двойным щелчком. Номер версии указан в заголовке окна и в нижней части программы.
Если Windows покажет предупреждение о неизвестном издателе, нажмите «Подробнее» → «Выполнить в любом случае». Такое предупреждение связано с отсутствием цифровой подписи у EXE-файла.
Главное окно разделено на три области: архивы с данными, настройки идентификаторов и результата, ход поиска с журналом. Кнопка «Инструкция» и клавиша F1 открывают этот текст.

4. Добавление выгрузок ГИС ЖКХ
В разделе «1. Архивы с данными» нажмите «Добавить архив» и выберите один или несколько файлов. Несмотря на название кнопки, можно добавлять не только архивы, но и отдельные таблицы XLSX или CSV.
Файлы также можно перетащить мышью непосредственно в список. Повторно добавить один и тот же файл не требуется: дубликаты в список не добавляются.
Поддерживаемые источники:
• ZIP — архив с таблицами XLSX или CSV; распаковка вручную не нужна.
• TAR.GZ и TGZ — архивы, обрабатываемые последовательно за один проход.
• GZ — один сжатый CSV или XLSX, имя которого должно заканчиваться, например, на .csv.gz или .xlsx.gz.
• XLSX — обычная таблица Excel.
• CSV — таблица в формате CSV.
CSV читаются непосредственно из архивов. XLSX при необходимости временно извлекаются в папку результатов во время обработки.
Если файл добавлен ошибочно, выделите его в списке и нажмите «Удалить». Для удаления всех источников используйте «Очистить». Эти действия изменяют только список в программе и не удаляют файлы с компьютера.

5. Выбор CSV внутри архивов
Перед поиском нажмите «Выбрать CSV в архивах». Программа просканирует добавленные архивы и покажет перечень CSV с галочками.
Отметьте только те файлы, которые необходимо проверять, и нажмите «Применить выбор». «Выделить все» и «Снять все» позволяют быстро изменить весь список. Если галочки не настраивать, обрабатываются все найденные CSV.
Галочки применяются только к CSV. Файлы XLSX обрабатываются независимо от этого окна.
Для TAR.GZ и TGZ получение перечня требует отдельного прохода по архиву. Сканирование выполняется в фоне и у больших файлов может занять заметное время. Не закрывайте программу до завершения сканирования или дождитесь отмены текущей операции.
После применения под списком архивов отображается количество выбранных CSV. Этот выбор сохраняется вместе с настройками последнего поиска.

6. Выбор перечня идентификаторов и столбца ФИАС
В разделе «2. Идентификаторы и результат» нажмите «Обзор» рядом с полем таблицы ФИАС и выберите XLSX или CSV.
В активном листе должен находиться столбец с идентификаторами домов. Его название должно содержать слово «ФИАС», либо значения должны быть записаны в формате UUID, например 00112233-4455-6677-8899-aabbccddeeff.
Пустые значения в этом столбце пропускаются. Повторяющиеся идентификаторы используются как один уникальный идентификатор при поиске. Если в таблице нет ни одного заполненного идентификатора, поиск не запускается.
Столбец ФИАС в исходных выгрузках определяется автоматически в следующем порядке:
• Сначала программа ищет точное стандартное название, затем заголовок, содержащий отдельное слово «ФИАС» без учёта регистра.
• Если такого заголовка нет, программа проверяет до 200 первых строк и ищет значения из перечня или идентификаторы в формате UUID.
• Если подходят несколько столбцов, программа не выбирает наугад, а сообщает об этом и просит указать название вручную.
Для ручного выбора введите точное название столбца в поле «Столбец ФИАС в выгрузках». Регистр и количество пробелов между словами значения не имеют. Это поле применяется только к исходным выгрузкам и не влияет на чтение отдельной таблицы с перечнем идентификаторов. Если поле оставить пустым, будет использовано автоматическое определение.
После обработки каждой таблицы в журнал записывается выбранный столбец и способ его определения: по названию, по содержимому или вручную.

7. Выбор папки результатов
Нажмите «Изменить» рядом с полем папки и выберите место для сохранения итоговых файлов. По умолчанию предлагается папка «Документы».
Рекомендуется использовать отдельную папку для каждой значимой обработки, чтобы случайно не перезаписать предыдущий результат. Папка должна быть доступна для записи.
Имя результата содержит дату и время формирования с точностью до минуты. Если совпадающий файл уже существует, программа запросит подтверждение перезаписи. Перед подтверждением закройте этот файл в Excel или выберите другую папку.

8. Запуск и контроль поиска
Проверьте источники, галочки CSV, таблицу ФИАС и папку результатов, затем нажмите «Начать поиск».
В блоке «Ход поиска» отображаются:
• общий процент обработанного объёма;
• обработанный и общий объём данных;
• номер текущего источника и его название;
• текущая таблица и этап работы;
• количество просмотренных строк;
• количество найденных совпадений;
• примерное оставшееся время.
Процент рассчитывается по объёму источников, поэтому скорость его изменения может быть неравномерной: таблицы отличаются по размеру и структуре. Оценка оставшегося времени приблизительная и уточняется по мере обработки.
Журнал в нижней части окна показывает открытые источники, обработанные таблицы, количество совпадений и ошибки. Он также автоматически сохраняется в папку результатов.
После успешного завершения становится активной кнопка «Открыть результат». Она открывает основной XLSX-файл с найденными строками в Excel или другой программе, назначенной для файлов XLSX в Windows. При новом запуске кнопка отключается до формирования нового результата. Если файл был перемещён или удалён, программа покажет предупреждение.
Для досрочного завершения нажмите «Остановить». Остановка происходит после завершения текущего блока, поэтому может занять некоторое время. При остановленном поиске итоговые таблицы могут не быть сформированы.

9. Повторный поиск и сохранение настроек
После запуска программа сохраняет источники, таблицу ФИАС, папку результатов и галочки CSV.
Кнопка «Повторить последний поиск» восстанавливает эти настройки и сразу начинает обработку. Используйте её, если нужно повторить ту же операцию после обновления или исправления исходных файлов.
Если какой-либо источник был перемещён или удалён, повторный поиск будет недоступен. В этом случае добавьте файлы заново и проверьте настройки вручную.

10. Состав и имена результатов
После завершения в выбранной папке появляются файлы:
• «имя исходной таблицы — Вор. р-н. — ДД.ММ.ГГГГ ЧЧ-ММ.xlsx» — все найденные строки с сохранением исходных столбцов. Это основной результат для дальнейшей работы.
• «то же имя — ФИАС без совпадений.xlsx» — идентификаторы, для которых в обработанных источниках не найдено ни одной строки.
• «то же имя — Ошибки обработки.xlsx» — источник, таблица, причина пропуска и рекомендация по исправлению. Если ошибок нет, файл содержит только заголовки.
• Журнал_поиска_дата_время.txt — хронология обработки с датой и временем событий.
Для одного источника используется его имя без расширения. Для нескольких однотипных файлов программа берёт общую часть их названий, например «Сведения по ОЖФ Ростовская обл на 23-12-2026». Если общего названия нет, к имени первого источника добавляются слова «и другие». Дата и время указываются по часам компьютера в момент запуска поиска.
Наличие идентификатора в файле без совпадений не обязательно означает отсутствие дома в ГИС ЖКХ. Возможно, нужный объект отсутствует именно в выбранных выгрузках, соответствующий CSV был отключён галочкой либо таблица была пропущена из-за ошибки. Проверьте состав источников и отчёт об ошибках.

11. Работа при ошибках в отдельных файлах
Если одна таблица повреждена, имеет другую структуру или не содержит нужный столбец, программа пропускает её и продолжает обрабатывать остальные файлы.
При ошибке сразу появляется отдельное сообщение с названием источника, таблицы, полным текстом ошибки и рекомендацией по исправлению. Этот текст одновременно остаётся в журнале. Закройте сообщение после чтения: обработка остальных файлов продолжается.
После завершения итоговое предупреждение также содержит список ошибок. Отчёт «Ошибки обработки.xlsx» сохраняется как резервная копия для последующей проверки; открывать его, чтобы просто узнать причину ошибки, не требуется.
Ошибка в таблице перечня ФИАС является критической: без корректного перечня идентификаторов поиск невозможен. Исправьте эту таблицу и повторите запуск.

12. Рекомендации для больших выгрузок
• По возможности размещайте источники и папку результатов на локальном диске: это обычно быстрее и надёжнее сетевого расположения.
• Не изменяйте и не перемещайте исходные файлы во время поиска.
• Не закрывайте программу, если индикатор продолжает обновляться. Для TAR.GZ и TGZ длительное сканирование перед выбором CSV является нормальным.
• Оставляйте достаточно свободного места на диске для итоговых таблиц и временного извлечения XLSX.
• Если обрабатывается только часть выгрузки, заранее отключите ненужные CSV: это сокращает объём работы.
• Если результат превышает ограничение строк листа Excel, разделите перечень ФИАС или исходные данные на несколько отдельных поисков.

13. Безопасность и сохранность данных
Обработка выполняется локально на компьютере. Программа не отправляет исходные таблицы, идентификаторы или результаты в интернет.
Исходные файлы не перезаписываются. Добавление, удаление и очистка списка влияют только на настройки программы и не удаляют данные с диска.
Результаты содержат сведения из исходных выгрузок, поэтому храните и передавайте их в соответствии с порядком работы, принятым в вашей организации.

14. Типичные ситуации и решения
«Не удалось автоматически определить столбец ФИАС» — проверьте первую строку таблицы и введите точное название нужного столбца в поле «Столбец ФИАС в выгрузках». Если подходят несколько столбцов, выберите вручную тот, который относится именно к дому.
«Отличаются заголовки столбцов» — приведите названия и порядок столбцов к структуре остальных таблиц или обработайте такой файл отдельно.
«Не удалось определить кодировку CSV» — сохраните CSV в UTF-8, CP1251 или UTF-16 и повторите поиск.
«CSV в архиве не найдены» — убедитесь, что архив содержит файлы с расширением .csv, а не только вложенные архивы или другие документы.
«GZ не поддерживается» — проверьте имя файла: перед .gz должно быть расширение .csv или .xlsx, например data.csv.gz.
«Файл занят или не удаётся сохранить результат» — закройте итоговые XLSX в Excel, проверьте доступ к папке и повторите сохранение.
«Найдено меньше строк, чем ожидалось» — проверьте галочки CSV, полноту исходной выгрузки и отчёт об ошибках.
«Поиск завершился без результата» — убедитесь, что перечень ФИАС заполнен, выбраны правильные источники и идентификаторы соответствуют нужным домам.

Краткая памятка
1. Добавьте выгрузки ГИС ЖКХ.
2. При необходимости выберите CSV галочками.
3. Укажите таблицу с идентификаторами ФИАС.
4. Оставьте поле столбца пустым для автоопределения или введите название вручную.
5. Выберите отдельную папку для результатов.
6. Нажмите «Начать поиск» и дождитесь завершения.
7. Нажмите «Открыть результат» и проверьте найденные строки, перечень без совпадений и сообщения об ошибках.
8. Сохраните или передайте результаты в установленном порядке.

Эту инструкцию можно в любой момент открыть кнопкой «Инструкция» или клавишей F1.
"""
MAX_EXCEL_ROWS = 1_048_576
MAX_CELL_TEXT = 32_767

_csv_limit = sys.maxsize
while True:
    try:
        csv.field_size_limit(_csv_limit)
        break
    except OverflowError:
        _csv_limit //= 10


class SearchCancelled(Exception):
    pass


def as_text(value):
    return "" if value is None else str(value)


def normalize_header(value):
    return "".join(as_text(value).split()).casefold()


def normalize_fias(value):
    return as_text(value).strip().casefold()


def get_source_type(path):
    name = path.name.casefold()
    if name.endswith((".tar.gz", ".tgz")):
        return "tar.gz"
    if name.endswith(".gz"):
        return "gz"
    suffix = path.suffix.lower()
    if suffix in SUPPORTED_SUFFIXES:
        return suffix[1:]
    return None


def settings_file():
    override = os.environ.get("FIAS_SEARCH_CONFIG_DIR")
    if override:
        directory = Path(override)
    else:
        directory = Path(os.environ.get("APPDATA", Path.home())) / "FIAS_Search"
    return directory / "settings.json"


def load_settings():
    try:
        with settings_file().open("r", encoding="utf-8") as source:
            data = json.load(source)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError, TypeError):
        return {}


def save_settings(data):
    path = settings_file()
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_suffix(".tmp")
    with temporary.open("w", encoding="utf-8") as output:
        json.dump(data, output, ensure_ascii=False, indent=2)
    os.replace(temporary, path)


def format_bytes(value):
    value = max(0, float(value))
    for unit in ("Б", "КБ", "МБ", "ГБ", "ТБ"):
        if value < 1024 or unit == "ТБ":
            return f"{value:.1f} {unit}" if unit != "Б" else f"{int(value)} Б"
        value /= 1024


def format_duration(seconds):
    seconds = max(0, int(seconds))
    hours, remainder = divmod(seconds, 3600)
    minutes, seconds = divmod(remainder, 60)
    if hours:
        return f"{hours} ч {minutes:02d} мин"
    if minutes:
        return f"{minutes} мин {seconds:02d} с"
    return f"{seconds} с"


class SearchProgress:
    def __init__(self, sources, callback, fraction_callback):
        self.sources = sources
        self.callback = callback or (lambda _message: None)
        self.fraction_callback = fraction_callback or (lambda _value: None)
        self.total_bytes = sum(max(1, path.stat().st_size) for path in sources)
        self.completed_bytes = 0
        self.source_size = 0
        self.source_fraction = 0.0
        self.source_number = 0
        self.source_name = ""
        self.stage_text = "Подготовка..."
        self.started = time.monotonic()
        self.last_emit = 0.0
        self.total_viewed = 0
        self.total_found = 0
        self.last_viewed = 0
        self.last_found = 0
        self.finished = False

    def start_source(self, number, source):
        self.source_number = number
        self.source_name = source.name
        self.source_size = max(1, source.stat().st_size)
        self.source_fraction = 0.0
        self.stage_text = "Открытие источника..."
        self.emit(force=True)

    def update_position(self, position):
        if self.source_size:
            self.update_fraction(position / self.source_size)

    def update_fraction(self, fraction):
        self.source_fraction = min(1.0, max(self.source_fraction, fraction))
        self.emit()

    def start_table(self, name):
        self.last_viewed = 0
        self.last_found = 0
        self.stage_text = f"Таблица: {Path(name).name}"
        self.emit(force=True)

    def rows(self, viewed, found):
        self.total_viewed += max(0, viewed - self.last_viewed)
        self.total_found += max(0, found - self.last_found)
        self.last_viewed = viewed
        self.last_found = found
        self.emit()

    def stage(self, message):
        self.stage_text = str(message)
        self.emit(force=True)

    def finish_source(self):
        self.completed_bytes += self.source_size
        self.source_size = 0
        self.source_fraction = 0.0
        self.stage_text = "Источник обработан"
        self.emit(force=True)

    def complete(self):
        self.finished = True
        self.stage_text = "Поиск завершён"
        self.emit(force=True)

    def emit(self, force=False):
        now = time.monotonic()
        if not force and now - self.last_emit < 0.2:
            return
        self.last_emit = now
        current = self.source_size * self.source_fraction
        processed = min(self.total_bytes, self.completed_bytes + current)
        fraction = processed / self.total_bytes if self.total_bytes else 1.0
        if not self.finished:
            fraction = min(0.99, fraction)
        elapsed = max(0.001, now - self.started)
        speed = processed / elapsed
        remaining = (self.total_bytes - processed) / speed if speed > 0 else 0
        message = (
            f"Общий прогресс: {fraction:.1%} — {format_bytes(processed)} из "
            f"{format_bytes(self.total_bytes)} | Источник {self.source_number} из "
            f"{len(self.sources)}: {self.source_name} | {self.stage_text} | "
            f"Строк: {self.total_viewed:,}; совпадений: {self.total_found:,} | "
            f"Скорость: {format_bytes(speed)}/с"
        ).replace(",", " ")
        if 0.001 < fraction < 0.99 and remaining >= 1:
            message += f" | Осталось примерно: {format_duration(remaining)}"
        self.callback(message)
        self.fraction_callback(fraction)


FIAS_WORD_RE = re.compile(r"(?<![0-9A-Za-zА-Яа-яЁё])фиас(?![0-9A-Za-zА-Яа-яЁё])", re.IGNORECASE)
FIAS_UUID_RE = re.compile(
    r"^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$",
    re.IGNORECASE,
)


def available_headers(headers, limit=8):
    names = [as_text(header).strip() for header in headers if as_text(header).strip()]
    shown = ", ".join(f"«{name}»" for name in names[:limit])
    if len(names) > limit:
        shown += f" и ещё {len(names) - limit}"
    return shown or "заголовки отсутствуют"


def find_fias_header_column(headers):
    exact_target = normalize_header(FIAS_HEADER)
    for index, header in enumerate(headers):
        if normalize_header(header) == exact_target:
            return index
    candidates = [
        index for index, header in enumerate(headers)
        if FIAS_WORD_RE.search(as_text(header))
    ]
    if len(candidates) > 1:
        names = ", ".join(f"«{headers[index]}»" for index in candidates)
        raise ValueError(
            f"Найдено несколько столбцов со словом «ФИАС»: {names}. "
            "Укажите нужное название столбца вручную."
        )
    return candidates[0] if candidates else None


def find_column(headers, required_header=FIAS_HEADER):
    if normalize_header(required_header) == normalize_header(FIAS_HEADER):
        column = find_fias_header_column(headers)
        if column is not None:
            return column
    else:
        target = normalize_header(required_header)
        for index, header in enumerate(headers):
            if normalize_header(header) == target:
                return index
    raise ValueError(
        f"Не найден столбец: {required_header}. "
        f"Доступные столбцы: {available_headers(headers)}."
    )


def detect_content_column(headers, sample_rows, identifiers=None):
    matches = [0] * len(headers)
    uuid_values = [0] * len(headers)
    for row in sample_rows:
        for index in range(min(len(row), len(headers))):
            value = as_text(row[index]).strip()
            if not value:
                continue
            identifier = normalize_fias(value)
            if identifiers and identifier in identifiers:
                matches[index] += 1
            if FIAS_UUID_RE.fullmatch(value):
                uuid_values[index] += 1
    scores = matches if identifiers and any(matches) else uuid_values
    best_score = max(scores, default=0)
    if not best_score:
        raise ValueError("По содержимому первых строк столбец ФИАС также не найден")
    candidates = [index for index, score in enumerate(scores) if score == best_score]
    if len(candidates) > 1:
        names = ", ".join(f"«{headers[index]}»" for index in candidates)
        raise ValueError(
            f"По содержимому подходит несколько столбцов: {names}. "
            "Укажите нужное название столбца вручную."
        )
    return candidates[0]


def resolve_fias_column(headers, rows, identifiers=None, manual_header=None, sample_size=200):
    manual_header = as_text(manual_header).strip()
    if manual_header:
        return find_column(headers, manual_header), rows, "указан вручную"
    try:
        return find_column(headers), rows, "определён по названию"
    except ValueError as exc:
        if "несколько столбцов" in str(exc):
            raise
    sample_rows = []
    for _ in range(sample_size):
        try:
            sample_rows.append(next(rows))
        except StopIteration:
            break
    rows = chain(sample_rows, rows)
    try:
        column = detect_content_column(headers, sample_rows, identifiers)
    except ValueError as exc:
        raise ValueError(
            "Не удалось автоматически определить столбец ФИАС. "
            "Название столбца должно содержать слово «ФИАС», либо в данных должны быть "
            f"идентификаторы в формате UUID. {exc}. "
            "Укажите название столбца вручную в настройках программы. "
            f"Доступные столбцы: {available_headers(headers)}."
        ) from exc
    return column, rows, "определён по содержимому"


def format_error_details(errors, limit=5):
    lines = [
        f"• {source} — {table}: {message}"
        for source, table, message in errors[:limit]
    ]
    if len(errors) > limit:
        lines.append(f"… и ещё {len(errors) - limit}. Полный список — в журнале и отчёте.")
    return "\n".join(lines)


def detect_utf16_without_bom(raw):
    le_markers = sum(
        raw.count(marker)
        for marker in (b",\x00", b";\x00", b"|\x00", b"\t\x00", b"\n\x00", b"\r\x00")
    )
    be_markers = sum(
        raw.count(marker)
        for marker in (b"\x00,", b"\x00;", b"\x00|", b"\x00\t", b"\x00\n", b"\x00\r")
    )
    if le_markers >= 2 and le_markers > be_markers:
        return "utf-16-le"
    if be_markers >= 2 and be_markers > le_markers:
        return "utf-16-be"

    even_zeros = raw[0::2].count(0)
    odd_zeros = raw[1::2].count(0)
    if odd_zeros >= 8 and odd_zeros >= max(8, even_zeros * 4):
        return "utf-16-le"
    if even_zeros >= 8 and even_zeros >= max(8, odd_zeros * 4):
        return "utf-16-be"
    return None


def detect_delimiter(text):
    lines = text.splitlines()
    if not lines:
        return ","
    sample_lines = lines[:31]
    best_delimiter = ","
    best_score = (0, 0.0, 0)
    for delimiter in ",;\t|":
        try:
            rows = list(csv.reader(sample_lines, delimiter=delimiter, quotechar='"'))
        except csv.Error:
            continue
        if not rows:
            continue
        header_width = len(rows[0])
        data_rows = [row for row in rows[1:] if row]
        if data_rows:
            consistency = sum(
                len(row) == header_width for row in data_rows
            ) / len(data_rows)
        else:
            consistency = 1.0
        score = (header_width, consistency, lines[0].count(delimiter))
        if score > best_score:
            best_score = score
            best_delimiter = delimiter
    return best_delimiter


def detect_csv_data(raw, source_name):
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        candidates = ("utf-16",)
    else:
        utf16_encoding = detect_utf16_without_bom(raw)
        if utf16_encoding is not None:
            candidates = (utf16_encoding, "utf-8-sig", "cp1251")
        else:
            candidates = ("utf-8-sig", "cp1251")

    text = None
    encoding = None
    for candidate in candidates:
        try:
            decoder = codecs.getincrementaldecoder(candidate)(errors="strict")
            text = decoder.decode(raw, final=False)
            encoding = candidate
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        raise ValueError(
            f"Не удалось определить кодировку CSV: {source_name}. "
            "Поддерживаются UTF-8, CP1251 и UTF-16"
        )
    delimiter = detect_delimiter(text)
    return encoding, delimiter


def detect_csv(path):
    with path.open("rb") as source:
        raw = source.read(65536)
    return detect_csv_data(raw, path)


class PrependReader(io.RawIOBase):
    """Возвращает уже прочитанный образец, затем продолжает чтение потока."""

    def __init__(self, prefix, stream):
        super().__init__()
        self.prefix = memoryview(prefix)
        self.offset = 0
        self.stream = stream

    def readable(self):
        return True

    def readinto(self, buffer):
        if self.offset < len(self.prefix):
            size = min(len(buffer), len(self.prefix) - self.offset)
            buffer[:size] = self.prefix[self.offset:self.offset + size]
            self.offset += size
            return size
        data = self.stream.read(len(buffer))
        if data is None:
            return None
        size = len(data)
        buffer[:size] = data
        return size

    def close(self):
        try:
            self.stream.close()
        finally:
            super().close()


class PositionReader:
    """Передаёт текущую позицию файла для расчёта общего прогресса."""

    def __init__(self, stream, on_position=None):
        self.stream = stream
        self.on_position = on_position

    def _notify(self):
        if self.on_position is not None:
            self.on_position(self.stream.tell())

    def read(self, size=-1):
        data = self.stream.read(size)
        self._notify()
        return data

    def readinto(self, buffer):
        size = self.stream.readinto(buffer)
        self._notify()
        return size

    def seek(self, offset, whence=0):
        position = self.stream.seek(offset, whence)
        self._notify()
        return position

    def tell(self):
        return self.stream.tell()

    def close(self):
        return self.stream.close()

    @property
    def closed(self):
        return self.stream.closed

    def readable(self):
        return True

    def seekable(self):
        return self.stream.seekable()

    def __getattr__(self, name):
        return getattr(self.stream, name)


class ReadCounter:
    """Считает байты, прочитанные из элемента ZIP-архива."""

    def __init__(self, stream, on_read):
        self.stream = stream
        self.on_read = on_read

    def read(self, size=-1):
        data = self.stream.read(size)
        self.on_read(len(data))
        return data

    def readinto(self, buffer):
        size = self.stream.readinto(buffer)
        if size:
            self.on_read(size)
        return size

    def close(self):
        return self.stream.close()

    def __getattr__(self, name):
        return getattr(self.stream, name)


def scan_csv_members(path, cancel_event=None, progress=None):
    """Возвращает полные имена CSV в архиве без извлечения таблиц."""
    path = Path(path)
    source_type = get_source_type(path)
    progress = progress or (lambda _message: None)
    names = []
    if source_type == "zip":
        progress(f"{path.name}: чтение списка файлов...")
        with zipfile.ZipFile(path) as archive:
            for member in archive.infolist():
                check_cancelled(cancel_event)
                if (
                    not member.is_dir()
                    and Path(member.filename).suffix.lower() == ".csv"
                    and not Path(member.filename).parts[0].startswith("__MACOSX")
                ):
                    names.append(member.filename)
    elif source_type == "tar.gz":
        last_update = [0.0]

        def report_position(position):
            now = time.monotonic()
            if now - last_update[0] >= 0.2:
                last_update[0] = now
                percent = min(100.0, position / max(1, path.stat().st_size) * 100)
                progress(
                    f"{path.name}: сканирование {percent:.1f}%, CSV найдено: {len(names)}"
                )

        with path.open("rb") as raw:
            monitored = PositionReader(raw, report_position)
            with tarfile.open(fileobj=monitored, mode="r|gz") as archive:
                for member in archive:
                    check_cancelled(cancel_event)
                    if (
                        member.isfile()
                        and Path(member.name).suffix.lower() == ".csv"
                        and not Path(member.name).parts[0].startswith("__MACOSX")
                    ):
                        names.append(member.name)
    elif source_type == "gz" and path.name[:-3].lower().endswith(".csv"):
        names.append(path.name[:-3])
    elif source_type == "csv":
        names.append(path.name)
    return names


def csv_is_selected(selected_csv, source, member_name):
    if not selected_csv:
        return True
    key = str(source)
    return key not in selected_csv or member_name in selected_csv[key]


def iter_csv_stream(stream, source_name):
    raw = stream.read(65536)
    encoding, delimiter = detect_csv_data(raw, source_name)
    binary = io.BufferedReader(PrependReader(raw, stream))
    text = io.TextIOWrapper(binary, encoding=encoding, newline="")
    try:
        yield from csv.reader(text, delimiter=delimiter, quotechar='"')
    finally:
        text.close()


def iter_table_rows(path, on_position=None):
    suffix = path.suffix.lower()
    raw = path.open("rb")
    source = PositionReader(raw, on_position) if on_position else raw
    try:
        if suffix == ".csv":
            yield from iter_csv_stream(source, path)
            return
        if suffix == ".xlsx":
            workbook = load_workbook(source, read_only=True, data_only=True)
            try:
                yield from workbook.active.iter_rows(values_only=True)
            finally:
                workbook.close()
            return
        raise ValueError(f"Неподдерживаемый формат таблицы: {path}")
    finally:
        source.close()


def read_identifiers(path, manual_header=None):
    rows = iter_table_rows(path)
    source_rows = rows
    try:
        try:
            headers = next(rows)
        except StopIteration as exc:
            raise ValueError(f"Пустой файл идентификаторов: {path}") from exc
        column, rows, _method = resolve_fias_column(
            headers, rows, manual_header=manual_header
        )
        identifiers = set()
        total = 0
        blanks = 0
        for row in rows:
            value = row[column] if column < len(row) else None
            identifier = normalize_fias(value)
            if not identifier:
                blanks += 1
                continue
            total += 1
            identifiers.add(identifier)
        if not identifiers:
            raise ValueError("В таблице нет ни одного идентификатора ФИАС")
        return identifiers, total, blanks
    finally:
        source_rows.close()


def check_cancelled(cancel_event):
    if cancel_event is not None and cancel_event.is_set():
        raise SearchCancelled()


def text_cell(sheet, value):
    cleaned = ILLEGAL_CHARACTERS_RE.sub("", value)
    if len(cleaned) > MAX_CELL_TEXT:
        raise ValueError(f"Текст в ячейке длиннее {MAX_CELL_TEXT} символов")
    cell = WriteOnlyCell(sheet, value=cleaned)
    cell.data_type = "s"
    return cell


def styled_header(sheet, headers):
    cells = []
    for header in headers:
        cell = text_cell(sheet, as_text(header))
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(vertical="center", wrap_text=True)
        cells.append(cell)
    return cells


def new_write_only_workbook(sheet_name):
    workbook = Workbook(write_only=True)
    workbook.calculation = CalcProperties(
        calcMode="auto", fullCalcOnLoad=True, forceFullCalc=True
    )
    sheet = workbook.create_sheet(sheet_name)
    sheet.freeze_panes = "A2"
    return workbook, sheet


def source_table_stem(path):
    name = Path(path).name
    lowered = name.casefold()
    for suffix in (".tar.gz", ".tgz", ".gz", ".xlsx", ".csv", ".zip"):
        if lowered.endswith(suffix):
            return name[: -len(suffix)]
    return Path(name).stem


def safe_file_part(value):
    value = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", as_text(value))
    value = re.sub(r"\s+", " ", value).strip(" .")
    return value[:120].rstrip(" .") or "Результат по ФИАС"


def build_result_base_name(sources, created_at=None):
    stems = [source_table_stem(source) for source in sources]
    if not stems:
        base = "Результат по ФИАС"
    elif len(stems) == 1:
        base = stems[0]
    else:
        common = os.path.commonprefix(stems)
        common = re.sub(r"[\s_\-—(]*\d*$", "", common).rstrip(" _-—(")
        base = common if len(common) >= 8 else f"{stems[0]} и другие"
    created_at = created_at or datetime.now()
    timestamp = created_at.strftime("%d.%m.%Y %H-%M")
    return f"{safe_file_part(base)} — Вор. р-н. — {timestamp}"


def result_file_paths(output_dir, result_base_name):
    result_path = Path(output_dir) / f"{result_base_name}.xlsx"
    return {"matched": result_path, "missing": result_path, "errors": result_path}


class ResultWriter:
    def __init__(self, output_dir, result_base_name="Строки_по_ФИАС"):
        self.output_dir = output_dir
        paths = result_file_paths(output_dir, result_base_name)
        self.matched_path = paths["matched"]
        self.missing_path = self.matched_path
        self.matched_temp = self.matched_path.with_name(self.matched_path.stem + ".tmp.xlsx")
        self.matched_book, self.matched_sheet = new_write_only_workbook(
            "Найденные строки"
        )
        self.missing_sheet = self.matched_book.create_sheet("Без совпадений")
        self.missing_sheet.freeze_panes = "A2"
        self.error_sheet = self.matched_book.create_sheet("Ошибки обработки")
        self.error_sheet.freeze_panes = "A2"
        self.missing_sheet.append(styled_header(self.missing_sheet, [FIAS_HEADER]))
        self.missing_sheet.column_dimensions["A"].width = 52
        error_headers = ["Источник", "Таблица", "Ошибка", "Рекомендация"]
        self.error_sheet.append(styled_header(self.error_sheet, error_headers))
        for column, width in zip(("A", "B", "C", "D"), (45, 45, 70, 70)):
            self.error_sheet.column_dimensions[column].width = width
        self.headers = None
        self.count = 0

    def set_headers(self, headers):
        self.headers = tuple(as_text(value) for value in headers)
        for index, header in enumerate(self.headers, start=1):
            width = min(max(len(header) + 2, 12), 50)
            self.matched_sheet.column_dimensions[
                get_column_letter(index)
            ].width = width
        self.matched_sheet.append(styled_header(self.matched_sheet, self.headers))

    def check_headers(self, headers):
        candidate = tuple(as_text(value) for value in headers)
        if self.headers is None:
            self.set_headers(headers)
        elif candidate != self.headers:
            raise ValueError("В исходных таблицах отличаются заголовки столбцов")

    def write_row(self, row):
        if self.headers is None:
            raise RuntimeError("Заголовки результата не заданы")
        if self.count + 2 > MAX_EXCEL_ROWS:
            raise ValueError("Результат превышает ограничение строк листа Excel")
        values = list(row[: len(self.headers)])
        values.extend([None] * (len(self.headers) - len(values)))
        output = []
        for value in values:
            if isinstance(value, str):
                output.append(text_cell(self.matched_sheet, value))
            else:
                output.append(value)
        self.matched_sheet.append(output)
        self.count += 1

    def save(self, missing, errors):
        if self.headers is not None:
            last_column = get_column_letter(len(self.headers))
            self.matched_sheet.auto_filter.ref = f"A1:{last_column}{self.count + 1}"
        self.missing_sheet.auto_filter.ref = f"A1:A{len(missing) + 1}"
        for identifier in sorted(missing):
            self.missing_sheet.append([text_cell(self.missing_sheet, identifier)])
        for source, table, message in errors:
            self.error_sheet.append([
                text_cell(self.error_sheet, str(source)),
                text_cell(self.error_sheet, str(table)),
                text_cell(self.error_sheet, str(message)),
                text_cell(self.error_sheet, error_recommendation(message)),
            ])
        self.error_sheet.auto_filter.ref = f"A1:D{len(errors) + 1}"
        self.matched_book.save(self.matched_temp)
        os.replace(self.matched_temp, self.matched_path)
        return self.matched_path, self.matched_path

    def abort(self):
        for sheet in (self.matched_sheet, self.missing_sheet, self.error_sheet):
            try:
                sheet.close()
            except Exception:
                pass

    def __del__(self):
        self.abort()


def error_recommendation(message):
    text = str(message).casefold()
    if "не найден столбец" in text or "определить столбец" in text or "несколько столбцов" in text:
        return "Проверьте заголовок или введите точное название нужного столбца в поле «Столбец ФИАС в выгрузках»."
    if "заголовки" in text:
        return "Приведите названия и порядок столбцов к структуре остальных таблиц."
    if "кодиров" in text:
        return "Сохраните CSV в кодировке UTF-8, CP1251 или UTF-16 и повторите поиск."
    if "архив" in text or "zip" in text or "tar" in text or "gzip" in text:
        return "Проверьте целостность архива; при необходимости сформируйте его заново."
    if "превышает ограничение" in text:
        return "Разделите исходные данные на несколько поисковых операций."
    return "Проверьте доступность и структуру файла, затем повторите обработку этого файла."


def process_rows(
    rows,
    display_name,
    identifiers,
    writer,
    found,
    log,
    cancel_event,
    progress=None,
    row_progress=None,
    fias_column=None,
):
    progress = progress or (lambda _message: None)
    row_progress = row_progress or (lambda _viewed, _found: None)
    source_rows = rows
    name = Path(display_name).name
    log(f"  Таблица: {name}")
    progress(f"{name}: подготовка к обработке...")
    try:
        try:
            headers = next(rows)
        except StopIteration as exc:
            raise ValueError(f"Пустая таблица: {display_name}") from exc
        column, rows, detection_method = resolve_fias_column(
            headers, rows, identifiers=identifiers, manual_header=fias_column
        )
        log(f"    Столбец ФИАС: {headers[column]} ({detection_method})")
        writer.check_headers(headers)
        matches = 0
        for row_number, row in enumerate(rows, start=2):
            if row_number % 1000 == 0:
                check_cancelled(cancel_event)
                row_progress(row_number - 1, matches)
            if row_number % 25_000 == 0:
                viewed = f"{row_number - 1:,}".replace(",", " ")
                found_text = f"{matches:,}".replace(",", " ")
                progress(f"{name}: просмотрено {viewed} строк; найдено {found_text}")
            if row_number % 250_000 == 0:
                log(f"    Просмотрено {row_number - 1:,}; найдено {matches}")
            value = row[column] if column < len(row) else None
            identifier = normalize_fias(value)
            if identifier not in identifiers:
                continue
            writer.write_row(row)
            found.add(identifier)
            matches += 1
        row_progress(row_number - 1 if "row_number" in locals() else 0, matches)
        log(f"    Совпадений: {matches}")
        progress(f"{name}: обработка завершена; совпадений {matches}")
        return matches
    finally:
        source_rows.close()


def process_table(
    path,
    identifiers,
    writer,
    found,
    log,
    cancel_event,
    progress=None,
    row_progress=None,
    on_position=None,
    fias_column=None,
):
    rows = iter_table_rows(path, on_position=on_position)
    return process_rows(
        rows,
        path.name,
        identifiers,
        writer,
        found,
        log,
        cancel_event,
        progress,
        row_progress,
        fias_column,
    )


def process_csv_stream(
    stream,
    display_name,
    identifiers,
    writer,
    found,
    log,
    cancel_event,
    progress=None,
    row_progress=None,
    fias_column=None,
):
    rows = iter_csv_stream(stream, display_name)
    return process_rows(
        rows,
        display_name,
        identifiers,
        writer,
        found,
        log,
        cancel_event,
        progress,
        row_progress,
        fias_column,
    )


def search_fias(
    sources,
    ids_path,
    output_dir,
    log=print,
    step=None,
    cancel_event=None,
    progress=None,
    overall_progress=None,
    selected_csv=None,
    fias_column=None,
    on_error=None,
    result_base_name=None,
):
    sources = [Path(item) for item in sources]
    ids_path = Path(ids_path)
    output_dir = Path(output_dir)
    if not sources:
        raise ValueError("Не выбраны файлы или архивы для поиска")
    for source in sources:
        if not source.is_file():
            raise FileNotFoundError(f"Файл не найден: {source}")
        if get_source_type(source) is None:
            raise ValueError(f"Неподдерживаемый формат: {source.name}")
    if not ids_path.is_file():
        raise FileNotFoundError(f"Таблица ФИАС не найдена: {ids_path}")
    if ids_path.suffix.lower() not in {".xlsx", ".csv"}:
        raise ValueError("Таблица ФИАС должна быть в формате XLSX или CSV")
    output_dir.mkdir(parents=True, exist_ok=True)
    selected_csv = {
        str(Path(key)): set(values) for key, values in (selected_csv or {}).items()
    }

    progress = progress or (lambda _message: None)
    overall_progress = overall_progress or (lambda _value: None)
    overall_progress(0.0)
    progress("Чтение таблицы идентификаторов ФИАС...")
    identifiers, total_ids, blank_ids = read_identifiers(ids_path)
    log(f"Уникальных идентификаторов: {len(identifiers)}")
    log(f"Заполненных значений в списке: {total_ids}; пустых: {blank_ids}")
    tracker = SearchProgress(sources, progress, overall_progress)
    result_base_name = result_base_name or build_result_base_name(sources)
    writer = ResultWriter(output_dir, result_base_name)
    found = set()
    errors = []
    step = step or (lambda: None)
    on_error = on_error or (lambda _error: None)

    def record_error(source_name, table_name, exc):
        message = str(exc)
        errors.append((source_name, table_name, message))
        log(f"  ОШИБКА в {table_name}: {message}. Файл пропущен, поиск продолжен.")
        on_error({
            "source": source_name,
            "table": table_name,
            "message": message,
            "recommendation": error_recommendation(message),
        })

    try:
        for source_number, source in enumerate(sources, start=1):
            check_cancelled(cancel_event)
            log(f"Источник: {source.name}")
            tracker.start_source(source_number, source)
            source_type = get_source_type(source)
            try:
                if source_type == "zip":
                    with zipfile.ZipFile(source) as archive:
                        all_members = [
                            item
                            for item in archive.infolist()
                            if not item.is_dir()
                            and Path(item.filename).suffix.lower() in {".xlsx", ".csv"}
                            and not Path(item.filename).parts[0].startswith("__MACOSX")
                        ]
                        skipped_csv = sum(
                            Path(item.filename).suffix.lower() == ".csv"
                            and not csv_is_selected(selected_csv, source, item.filename)
                            for item in all_members
                        )
                        members = [
                            item for item in all_members
                            if Path(item.filename).suffix.lower() == ".xlsx"
                            or csv_is_selected(selected_csv, source, item.filename)
                        ]
                        if skipped_csv:
                            log(f"  CSV пропущено по выбору пользователя: {skipped_csv}")
                        if not all_members:
                            log("  В архиве нет файлов XLSX или CSV")
                        elif not members:
                            log("  В архиве не выбраны таблицы для обработки")
                        total_member_bytes = sum(max(0, item.file_size) for item in members)
                        completed = 0
                        with tempfile.TemporaryDirectory(
                            prefix="fias_search_", dir=output_dir
                        ) as temporary_dir:
                            for member in members:
                                check_cancelled(cancel_event)
                                name = Path(member.filename).name
                                tracker.start_table(name)
                                current_read = [0]

                                def on_read(size):
                                    current_read[0] += size
                                    if total_member_bytes:
                                        tracker.update_fraction(
                                            (completed + current_read[0]) / total_member_bytes
                                        )

                                try:
                                    with archive.open(member) as extracted:
                                        counted = ReadCounter(extracted, on_read)
                                        if Path(name).suffix.lower() == ".csv":
                                            process_csv_stream(
                                                counted, name, identifiers, writer, found,
                                                log, cancel_event, tracker.stage, tracker.rows, fias_column=fias_column
                                            )
                                        else:
                                            target = Path(temporary_dir) / name
                                            tracker.stage(f"Временное извлечение XLSX: {name}")
                                            with target.open("wb") as out:
                                                while chunk := counted.read(8 * 1024 * 1024):
                                                    out.write(chunk)
                                            process_table(
                                                target, identifiers, writer, found, log,
                                                cancel_event, tracker.stage, tracker.rows, fias_column=fias_column
                                            )
                                except SearchCancelled:
                                    raise
                                except Exception as exc:
                                    record_error(source.name, name, exc)
                                finally:
                                    completed += max(0, member.file_size)
                                    if total_member_bytes:
                                        tracker.update_fraction(completed / total_member_bytes)
                elif source_type == "tar.gz":
                    tables_found = 0
                    skipped_csv = 0
                    with source.open("rb") as raw:
                        monitored = PositionReader(raw, tracker.update_position)
                        with tarfile.open(fileobj=monitored, mode="r|gz") as archive:
                            with tempfile.TemporaryDirectory(
                                prefix="fias_search_", dir=output_dir
                            ) as temporary_dir:
                                for member in archive:
                                    if (
                                        not member.isfile()
                                        or Path(member.name).suffix.lower() not in {".xlsx", ".csv"}
                                        or Path(member.name).parts[0].startswith("__MACOSX")
                                    ):
                                        continue
                                    check_cancelled(cancel_event)
                                    name = Path(member.name).name
                                    tables_found += 1
                                    if (
                                        Path(name).suffix.lower() == ".csv"
                                        and not csv_is_selected(selected_csv, source, member.name)
                                    ):
                                        skipped_csv += 1
                                        continue
                                    tracker.start_table(name)
                                    try:
                                        extracted = archive.extractfile(member)
                                        if extracted is None:
                                            raise ValueError("Не удалось прочитать файл в архиве")
                                        with extracted:
                                            if Path(name).suffix.lower() == ".csv":
                                                process_csv_stream(
                                                    extracted, name, identifiers, writer, found,
                                                    log, cancel_event, tracker.stage, tracker.rows, fias_column=fias_column
                                                )
                                            else:
                                                target = Path(temporary_dir) / name
                                                tracker.stage(f"Временное извлечение XLSX: {name}")
                                                with target.open("wb") as out:
                                                    while chunk := extracted.read(8 * 1024 * 1024):
                                                        out.write(chunk)
                                                process_table(
                                                    target, identifiers, writer, found, log,
                                                    cancel_event, tracker.stage, tracker.rows, fias_column=fias_column
                                                )
                                    except SearchCancelled:
                                        raise
                                    except Exception as exc:
                                        record_error(source.name, name, exc)
                    if not tables_found:
                        log("  В архиве нет файлов XLSX или CSV")
                    if skipped_csv:
                        log(f"  CSV пропущено по выбору пользователя: {skipped_csv}")
                    if tables_found and skipped_csv == tables_found:
                        log("  В архиве не выбраны таблицы для обработки")
                elif source_type == "gz":
                    inner_name = source.name[:-3]
                    if Path(inner_name).suffix.lower() not in {".xlsx", ".csv"}:
                        raise ValueError(
                            f"GZ должен содержать файл CSV или XLSX: {source.name}"
                        )
                    if (
                        Path(inner_name).suffix.lower() == ".csv"
                        and not csv_is_selected(selected_csv, source, inner_name)
                    ):
                        log("  CSV пропущен по выбору пользователя")
                    else:
                        tracker.start_table(inner_name)
                        with source.open("rb") as raw:
                            monitored = PositionReader(raw, tracker.update_position)
                            with gzip.GzipFile(fileobj=monitored, mode="rb") as extracted:
                                if Path(inner_name).suffix.lower() == ".csv":
                                    process_csv_stream(
                                        extracted, inner_name, identifiers, writer, found,
                                        log, cancel_event, tracker.stage, tracker.rows, fias_column=fias_column
                                    )
                                else:
                                    with tempfile.TemporaryDirectory(
                                        prefix="fias_search_", dir=output_dir
                                    ) as temporary_dir:
                                        target = Path(temporary_dir) / inner_name
                                        tracker.stage(f"Временное извлечение XLSX: {inner_name}")
                                        with target.open("wb") as out:
                                            while chunk := extracted.read(8 * 1024 * 1024):
                                                out.write(chunk)
                                        process_table(
                                            target, identifiers, writer, found, log,
                                            cancel_event, tracker.stage, tracker.rows, fias_column=fias_column
                                        )
                else:
                    tracker.start_table(source.name)
                    process_table(
                        source, identifiers, writer, found, log, cancel_event,
                        tracker.stage, tracker.rows, tracker.update_position, fias_column
                    )
            except SearchCancelled:
                raise
            except Exception as exc:
                record_error(source.name, source.name, exc)
            finally:
                tracker.finish_source()
            step()

        check_cancelled(cancel_event)
        if writer.headers is None:
            error_path, _ = writer.save([], errors)
            details = format_error_details(errors)
            raise ValueError(
                "Не удалось обработать ни одной таблицы с данными."
                + (f"\n\nОшибки:\n{details}" if details else "")
                + f"\n\nФайл с листом ошибок сохранён: {error_path}"
            )
        missing = identifiers - found
        tracker.stage("Сохранение итогового файла Excel...")
        matched_path, missing_path = writer.save(missing, errors)
        error_path = matched_path
        tracker.complete()
        log("ГОТОВО")
        log(f"Найдено строк: {writer.count}")
        log(f"Уникальных ФИАС найдено: {len(found)}")
        log(f"ФИАС без совпадений: {len(missing)}")
        log(f"Файлов с ошибками: {len(errors)}")
        log(f"Результат: {matched_path}")
        log("Листы: Найденные строки; Без совпадений; Ошибки обработки")
        return {
            "rows": writer.count,
            "found": len(found),
            "missing": len(missing),
            "errors": len(errors),
            "error_details": format_error_details(errors),
            "matched_path": matched_path,
            "missing_path": missing_path,
            "error_path": error_path,
        }
    finally:
        writer.abort()


def cli_main():
    parser = ArgumentParser(description="Поиск строк по идентификаторам ФИАС")
    parser.add_argument("sources", nargs="+", help="ZIP, TAR.GZ, TGZ, GZ, XLSX или CSV для поиска")
    parser.add_argument("--ids", required=True, help="Таблица XLSX/CSV с ФИАС")
    parser.add_argument("--output-dir", required=True, help="Папка результатов")
    parser.add_argument(
        "--fias-column",
        default=None,
        help="Точное название столбца ФИАС; без параметра столбец определяется автоматически",
    )
    args = parser.parse_args(sys.argv[2:])
    try:
        search_fias(args.sources, args.ids, args.output_dir, fias_column=args.fias_column)
        return 0
    except SearchCancelled:
        return 130
    except Exception as exc:
        print(f"ОШИБКА: {exc}", file=sys.stderr)
        return 1


def gui_main(smoke_test=False):
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
    from tkinterdnd2 import DND_FILES, TkinterDnD

    if smoke_test:
        os.environ["FIAS_SEARCH_CONFIG_DIR"] = str(
            Path.cwd() / "exe_test" / "gui_settings"
        )

    class SearchGUI:
        def __init__(self, root):
            self.root = root
            self.root.title(f"{APP_TITLE} {APP_VERSION}")
            self.root.geometry("1200x860")
            self.root.minsize(1040, 740)
            self.events = queue.Queue()
            self.cancel_event = threading.Event()
            self.worker = None
            self.last_result_path = None
            self.instruction_window = None
            self.scan_worker = None
            self.scan_token = 0
            self.scan_cancel_event = threading.Event()
            self.csv_window = None
            self.csv_checks = []
            self.csv_scan_total = 0
            self.settings = load_settings()
            self.csv_selection = {
                str(key): set(values)
                for key, values in self.settings.get("csv_selection", {}).items()
            }
            self.csv_selection_status = tk.StringVar(
                value=(
                    "CSV в архивах: применён сохранённый выбор"
                    if self.csv_selection else "CSV в архивах: все"
                )
            )
            self.ids_path = tk.StringVar(value=self.settings.get("ids_path", ""))
            self.fias_column = tk.StringVar(value=self.settings.get("fias_column", ""))
            self.output_dir = tk.StringVar(
                value=self.settings.get(
                    "output_dir", str(Path.home() / "Documents")
                )
            )
            self.status = tk.StringVar(value="Выберите файлы и таблицу ФИАС")
            self.progress_summary = tk.StringVar(value="Всё готово к началу поиска")
            self.progress_percent = tk.StringVar(value="0%")
            self.source_count = tk.StringVar(value="0 файлов")
            self.metric_volume = tk.StringVar(value="—")
            self.metric_rows = tk.StringVar(value="—")
            self.metric_matches = tk.StringVar(value="—")
            self.metric_time = tk.StringVar(value="—")

            self.build_ui()
            self.root.protocol("WM_DELETE_WINDOW", self.on_close)
            self.root.bind("<F1>", lambda _event: self.show_instruction())
            self.root.after(100, self.poll_events)

        def build_ui(self):
            bg = "#F3F6F7"
            card_bg = "#FFFFFF"
            text = "#17212B"
            muted = "#64748B"
            accent = "#0F766E"
            border = "#DDE5E8"

            self.root.configure(background=bg)
            style = ttk.Style(self.root)
            if "clam" in style.theme_names():
                style.theme_use("clam")
            style.configure(".", font=("Segoe UI", 10), background=bg, foreground=text)
            style.configure("Fias.App.TFrame", background=bg)
            style.configure("Fias.Card.TFrame", background=card_bg)
            style.configure(
                "Fias.Title.TLabel", background=bg, foreground=text,
                font=("Segoe UI", 20, "bold"),
            )
            style.configure(
                "Fias.Subtitle.TLabel", background=bg, foreground=muted,
                font=("Segoe UI", 10),
            )
            style.configure(
                "Fias.Section.TLabel", background=card_bg, foreground=text,
                font=("Segoe UI", 13, "bold"),
            )
            style.configure(
                "Fias.Body.TLabel", background=card_bg, foreground=text,
                font=("Segoe UI", 10),
            )
            style.configure(
                "Fias.Muted.TLabel", background=card_bg, foreground=muted,
                font=("Segoe UI", 9),
            )
            style.configure(
                "Fias.Accent.TLabel", background=card_bg, foreground=accent,
                font=("Segoe UI", 10, "bold"),
            )
            style.configure(
                "Fias.Badge.TLabel", background="#E7F5F3", foreground=accent,
                font=("Segoe UI", 9, "bold"), padding=(10, 5),
            )
            style.configure(
                "Fias.Percent.TLabel", background=card_bg, foreground=accent,
                font=("Segoe UI", 24, "bold"),
            )
            style.configure(
                "Fias.MetricName.TLabel", background=card_bg, foreground=muted,
                font=("Segoe UI", 9),
            )
            style.configure(
                "Fias.MetricValue.TLabel", background=card_bg, foreground=text,
                font=("Segoe UI", 14, "bold"),
            )
            style.configure(
                "Fias.TEntry", fieldbackground="#FFFFFF", foreground=text,
                bordercolor="#CBD8DD", lightcolor="#CBD8DD", darkcolor="#CBD8DD",
                insertcolor=text, padding=(10, 8),
            )
            style.map(
                "Fias.TEntry", bordercolor=[("focus", accent)],
                lightcolor=[("focus", accent)], darkcolor=[("focus", accent)],
            )
            style.configure(
                "Fias.Primary.TButton", background=accent, foreground="#FFFFFF",
                bordercolor=accent, darkcolor=accent, lightcolor=accent,
                font=("Segoe UI", 11, "bold"), padding=(18, 12), relief="flat",
            )
            style.map(
                "Fias.Primary.TButton",
                background=[("disabled", "#A9C4C1"), ("active", "#0B665F"), ("pressed", "#0B665F")],
                foreground=[("disabled", "#EEF5F4"), ("active", "#FFFFFF")],
                bordercolor=[("active", "#0B665F")],
            )
            style.configure(
                "Fias.Secondary.TButton", background="#FFFFFF", foreground="#40515D",
                bordercolor="#C6D2D8", darkcolor="#C6D2D8", lightcolor="#C6D2D8",
                font=("Segoe UI", 9), padding=(12, 8), relief="flat",
            )
            style.map(
                "Fias.Secondary.TButton",
                background=[("disabled", "#F3F6F7"), ("active", "#EDF4F3")],
                foreground=[("disabled", "#9AA8B1"), ("active", accent)],
                bordercolor=[("active", "#8EBCB6")],
            )
            style.configure(
                "Fias.Soft.TButton", background="#E7F5F3", foreground=accent,
                bordercolor="#B8D9D4", darkcolor="#B8D9D4", lightcolor="#B8D9D4",
                font=("Segoe UI", 10, "bold"), padding=(14, 10), relief="flat",
            )
            style.map(
                "Fias.Soft.TButton",
                background=[("disabled", "#EDF3F2"), ("active", "#D5EEEA")],
                foreground=[("disabled", "#8AA7A3"), ("active", "#0B665F")],
            )
            style.configure(
                "Fias.Horizontal.TProgressbar", troughcolor="#E2E8E8",
                background=accent, bordercolor="#E2E8E8", lightcolor=accent,
                darkcolor=accent, thickness=12,
            )
            style.configure(
                "Fias.Activity.Horizontal.TProgressbar", troughcolor="#E7F5F3",
                background="#27A398", bordercolor="#E7F5F3", thickness=5,
            )
            style.configure(
                "Fias.TCheckbutton", background=card_bg, foreground=text,
                font=("Segoe UI", 10), padding=(4, 4),
            )
            style.map("Fias.TCheckbutton", background=[("active", card_bg)])

            main = ttk.Frame(self.root, style="Fias.App.TFrame", padding=(24, 16, 24, 12))
            main.pack(fill="both", expand=True)
            main.columnconfigure(0, weight=1)
            main.rowconfigure(2, weight=1)

            header = ttk.Frame(main, style="Fias.App.TFrame")
            header.grid(row=0, column=0, sticky="ew")
            header.columnconfigure(1, weight=1)
            logo = tk.Frame(header, background=accent, width=44, height=44)
            logo.grid(row=0, column=0, rowspan=2, sticky="nw", padx=(0, 12))
            logo.pack_propagate(False)
            tk.Label(
                logo, text="Ф", background=accent, foreground="#FFFFFF",
                font=("Segoe UI", 18, "bold"),
            ).pack(expand=True)
            ttk.Label(header, text=APP_TITLE, style="Fias.Title.TLabel").grid(
                row=0, column=1, sticky="w"
            )
            ttk.Label(
                header, text="Локальная обработка данных · исходные файлы не изменяются",
                style="Fias.Subtitle.TLabel",
            ).grid(row=1, column=1, sticky="w")
            ttk.Button(
                header, text="Инструкция  (F1)", command=self.show_instruction,
                style="Fias.Secondary.TButton",
            ).grid(row=0, column=2, rowspan=2, sticky="e")

            top = ttk.Frame(main, style="Fias.App.TFrame")
            top.grid(row=1, column=0, sticky="nsew", pady=(18, 14))
            top.columnconfigure(0, weight=11, uniform="settings")
            top.columnconfigure(1, weight=13, uniform="settings")

            sources_card = tk.Frame(
                top, background=card_bg, highlightbackground=border, highlightthickness=1,
            )
            sources_card.grid(row=0, column=0, sticky="nsew", padx=(0, 7))
            sources = ttk.Frame(sources_card, style="Fias.Card.TFrame", padding=18)
            sources.pack(fill="both", expand=True)
            sources.columnconfigure(0, weight=1)
            title_row = ttk.Frame(sources, style="Fias.Card.TFrame")
            title_row.grid(row=0, column=0, sticky="ew")
            title_row.columnconfigure(0, weight=1)
            ttk.Label(title_row, text="1. Архивы с данными", style="Fias.Section.TLabel").grid(
                row=0, column=0, sticky="w"
            )
            ttk.Label(title_row, textvariable=self.source_count, style="Fias.Badge.TLabel").grid(
                row=0, column=1, sticky="e"
            )
            ttk.Label(
                sources, text="ZIP · TAR.GZ · TGZ · GZ · XLSX · CSV",
                style="Fias.Muted.TLabel",
            ).grid(row=1, column=0, sticky="w", pady=(5, 10))

            list_frame = ttk.Frame(sources, style="Fias.Card.TFrame")
            list_frame.grid(row=2, column=0, sticky="nsew")
            list_frame.columnconfigure(0, weight=1)
            list_frame.rowconfigure(0, weight=1)
            self.source_list = tk.Listbox(
                list_frame, height=7, selectmode="extended", activestyle="none",
                background="#F8FAFC", foreground=text, selectbackground="#CDEBE6",
                selectforeground="#0B5D57", font=("Segoe UI", 10), relief="flat",
                highlightthickness=1, highlightbackground="#D8E2E6",
                highlightcolor=accent, borderwidth=0,
            )
            self.source_list.grid(row=0, column=0, sticky="nsew")
            scroll = ttk.Scrollbar(list_frame, orient="vertical", command=self.source_list.yview)
            scroll.grid(row=0, column=1, sticky="ns")
            self.source_list.configure(yscrollcommand=scroll.set)
            self.source_list.drop_target_register(DND_FILES)
            self.source_list.dnd_bind("<<Drop>>", self.drop_sources)
            ttk.Label(
                sources, text="Можно перетащить архивы и таблицы в список",
                style="Fias.Muted.TLabel",
            ).grid(row=3, column=0, sticky="w", pady=(5, 8))

            source_buttons = ttk.Frame(sources, style="Fias.Card.TFrame")
            source_buttons.grid(row=4, column=0, sticky="ew")
            source_buttons.columnconfigure(0, weight=2)
            source_buttons.columnconfigure(1, weight=2)
            source_buttons.columnconfigure(2, weight=1)
            ttk.Button(
                source_buttons, text="＋ Добавить архив", command=self.add_sources,
                style="Fias.Secondary.TButton",
            ).grid(row=0, column=0, sticky="ew", padx=(0, 5))
            ttk.Button(
                source_buttons, text="Удалить", command=self.remove_sources,
                style="Fias.Secondary.TButton",
            ).grid(row=0, column=1, sticky="ew", padx=5)
            ttk.Button(
                source_buttons, text="Очистить", command=self.clear_sources,
                style="Fias.Secondary.TButton",
            ).grid(row=0, column=2, sticky="ew", padx=(5, 0))
            self.select_csv_button = ttk.Button(
                sources, text="Выбрать CSV в архивах", command=self.show_csv_selector,
                style="Fias.Soft.TButton",
            )
            self.select_csv_button.grid(row=5, column=0, sticky="ew", pady=(10, 6))
            ttk.Label(
                sources, textvariable=self.csv_selection_status, style="Fias.Accent.TLabel",
            ).grid(row=6, column=0, sticky="w")

            settings_card = tk.Frame(
                top, background=card_bg, highlightbackground=border, highlightthickness=1,
            )
            settings_card.grid(row=0, column=1, sticky="nsew", padx=(7, 0))
            settings = ttk.Frame(settings_card, style="Fias.Card.TFrame", padding=18)
            settings.pack(fill="both", expand=True)
            settings.columnconfigure(0, weight=1)
            ttk.Label(
                settings, text="2. Идентификаторы и результат", style="Fias.Section.TLabel",
            ).grid(row=0, column=0, sticky="w")
            ttk.Label(
                settings, text="Таблица с идентификаторами ФИАС", style="Fias.Muted.TLabel",
            ).grid(row=1, column=0, sticky="w", pady=(12, 5))
            ids_frame = ttk.Frame(settings, style="Fias.Card.TFrame")
            ids_frame.grid(row=2, column=0, sticky="ew")
            ids_frame.columnconfigure(0, weight=1)
            ttk.Entry(
                ids_frame, textvariable=self.ids_path, style="Fias.TEntry",
            ).grid(row=0, column=0, sticky="ew")
            ttk.Button(
                ids_frame, text="Обзор", command=self.choose_ids,
                style="Fias.Secondary.TButton",
            ).grid(row=0, column=1, padx=(8, 0))
            ttk.Label(
                settings, text="В активном листе нужен столбец с глобальным идентификатором дома",
                style="Fias.Muted.TLabel",
            ).grid(row=3, column=0, sticky="w", pady=(5, 10))
            ttk.Label(
                settings, text="Столбец ФИАС в выгрузках (необязательно)", style="Fias.Muted.TLabel",
            ).grid(row=4, column=0, sticky="w", pady=(0, 5))
            ttk.Entry(
                settings, textvariable=self.fias_column, style="Fias.TEntry",
            ).grid(row=5, column=0, sticky="ew")
            ttk.Label(
                settings,
                text="Пусто — автоматически по слову «ФИАС» в названии или по содержимому",
                style="Fias.Muted.TLabel",
            ).grid(row=6, column=0, sticky="w", pady=(5, 10))
            ttk.Label(
                settings, text="Папка для сохранения результата", style="Fias.Muted.TLabel",
            ).grid(row=7, column=0, sticky="w", pady=(0, 5))
            output_frame = ttk.Frame(settings, style="Fias.Card.TFrame")
            output_frame.grid(row=8, column=0, sticky="ew")
            output_frame.columnconfigure(0, weight=1)
            ttk.Entry(
                output_frame, textvariable=self.output_dir, style="Fias.TEntry",
            ).grid(row=0, column=0, sticky="ew")
            ttk.Button(
                output_frame, text="Изменить", command=self.choose_output,
                style="Fias.Secondary.TButton",
            ).grid(row=0, column=1, padx=(8, 0))
            ttk.Label(
                settings,
                text="Результат: найденные строки, ФИАС без совпадений, ошибки и журнал",
                style="Fias.Muted.TLabel",
            ).grid(row=9, column=0, sticky="w", pady=(5, 12))

            actions = ttk.Frame(settings, style="Fias.Card.TFrame")
            actions.grid(row=10, column=0, sticky="ew")
            actions.columnconfigure(0, weight=1)
            self.start_button = ttk.Button(
                actions, text="▶  Начать поиск", command=self.start,
                style="Fias.Primary.TButton",
            )
            self.start_button.grid(row=0, column=0, sticky="ew")
            self.cancel_button = ttk.Button(
                actions, text="Остановить", command=self.cancel, state="disabled",
                style="Fias.Secondary.TButton",
            )
            self.cancel_button.grid(row=0, column=1, padx=(8, 0))
            self.repeat_button = ttk.Button(
                settings, text="Повторить последний поиск", command=self.repeat_last,
                state="normal" if self.settings.get("sources") else "disabled",
                style="Fias.Secondary.TButton",
            )
            self.repeat_button.grid(row=11, column=0, sticky="ew", pady=(8, 0))
            self.open_result_button = ttk.Button(
                settings, text="Открыть результат", command=self.open_result,
                state="disabled", style="Fias.Soft.TButton",
            )
            self.open_result_button.grid(row=12, column=0, sticky="ew", pady=(8, 0))

            progress_card = tk.Frame(
                main, background=card_bg, highlightbackground=border, highlightthickness=1,
            )
            progress_card.grid(row=2, column=0, sticky="nsew")
            progress_box = ttk.Frame(progress_card, style="Fias.Card.TFrame", padding=18)
            progress_box.pack(fill="both", expand=True)
            progress_box.columnconfigure(0, weight=1)
            progress_box.rowconfigure(6, weight=1)
            progress_title = ttk.Frame(progress_box, style="Fias.Card.TFrame")
            progress_title.grid(row=0, column=0, sticky="ew")
            progress_title.columnconfigure(0, weight=1)
            ttk.Label(progress_title, text="Ход поиска", style="Fias.Section.TLabel").grid(
                row=0, column=0, sticky="w"
            )
            ttk.Label(
                progress_title, textvariable=self.progress_percent, style="Fias.Percent.TLabel",
            ).grid(row=0, column=1, sticky="e")
            summary_label = ttk.Label(
                progress_box, textvariable=self.progress_summary, style="Fias.Muted.TLabel",
            )
            summary_label.grid(row=1, column=0, sticky="ew", pady=(4, 8))
            summary_label.bind(
                "<Configure>",
                lambda event: summary_label.configure(wraplength=max(300, event.width - 8)),
            )
            self.progress = ttk.Progressbar(
                progress_box, mode="determinate", maximum=1000,
                style="Fias.Horizontal.TProgressbar",
            )
            self.progress.grid(row=2, column=0, sticky="ew", pady=(0, 12))
            self.activity = ttk.Progressbar(
                progress_box, mode="indeterminate", style="Fias.Activity.Horizontal.TProgressbar",
            )

            metrics = ttk.Frame(progress_box, style="Fias.Card.TFrame")
            metrics.grid(row=3, column=0, sticky="ew", pady=(0, 12))
            for column in range(4):
                metrics.columnconfigure(column, weight=1, uniform="metric")
            metric_data = [
                ("Обработано", self.metric_volume),
                ("Проверено строк", self.metric_rows),
                ("Совпадений", self.metric_matches),
                ("Осталось", self.metric_time),
            ]
            for column, (name, variable) in enumerate(metric_data):
                item = ttk.Frame(metrics, style="Fias.Card.TFrame", padding=(10, 0))
                item.grid(row=0, column=column, sticky="ew")
                ttk.Label(item, text=name, style="Fias.MetricName.TLabel").pack(anchor="w")
                ttk.Label(item, textvariable=variable, style="Fias.MetricValue.TLabel").pack(
                    anchor="w", pady=(2, 0)
                )
            ttk.Separator(progress_box, orient="horizontal").grid(
                row=4, column=0, sticky="ew", pady=(0, 8)
            )
            ttk.Label(progress_box, text="Журнал обработки", style="Fias.Muted.TLabel").grid(
                row=5, column=0, sticky="w", pady=(0, 5)
            )
            log_frame = ttk.Frame(progress_box, style="Fias.Card.TFrame")
            log_frame.grid(row=6, column=0, sticky="nsew")
            log_frame.columnconfigure(0, weight=1)
            log_frame.rowconfigure(0, weight=1)
            self.log_text = tk.Text(
                log_frame, height=6, state="disabled", wrap="word", relief="flat",
                background="#F8FAFC", foreground="#40515D", font=("Consolas", 9),
                highlightthickness=1, highlightbackground="#E1E8EB", padx=10, pady=8,
                insertbackground=text,
            )
            self.log_text.grid(row=0, column=0, sticky="nsew")
            log_scroll = ttk.Scrollbar(log_frame, orient="vertical", command=self.log_text.yview)
            log_scroll.grid(row=0, column=1, sticky="ns")
            self.log_text.configure(yscrollcommand=log_scroll.set)

            ttk.Label(
                main,
                text=f"Версия {APP_VERSION}  ·  Настройки и журнал сохраняются автоматически  ·  F1 — инструкция",
                style="Fias.Subtitle.TLabel",
            ).grid(row=3, column=0, sticky="w", pady=(8, 0))

        def refresh_source_count(self):
            count = self.source_list.size()
            if count == 1:
                label = "1 файл"
            elif 2 <= count % 10 <= 4 and not 12 <= count % 100 <= 14:
                label = f"{count} файла"
            else:
                label = f"{count} файлов"
            self.source_count.set(label)

        def update_progress_details(self, message):
            parts = [part.strip() for part in str(message).split("|")]
            if len(parts) >= 2 and "—" in parts[0]:
                self.metric_volume.set(parts[0].split("—", 1)[1].strip())
                self.progress_summary.set(" · ".join(parts[1:3]))
            else:
                self.progress_summary.set(str(message))
            for part in parts:
                if part.startswith("Строк:"):
                    values = part[len("Строк:"):].split(";")
                    self.metric_rows.set(values[0].strip())
                    if len(values) > 1:
                        self.metric_matches.set(values[1].split(":", 1)[-1].strip())
                elif part.startswith("Осталось примерно:"):
                    self.metric_time.set("≈ " + part.split(":", 1)[1].strip())

        def show_csv_selector(self):
            if self.worker is not None:
                messagebox.showwarning(
                    APP_TITLE, "Дождитесь завершения текущего поиска"
                )
                return
            archives = [
                path for path in self.source_list.get(0, "end")
                if get_source_type(Path(path)) in {"zip", "tar.gz", "gz"}
            ]
            if not archives:
                messagebox.showinfo(
                    APP_TITLE, "Сначала добавьте ZIP, TAR.GZ, TGZ или GZ-архив"
                )
                return
            if self.csv_window is not None and self.csv_window.winfo_exists():
                self.csv_window.deiconify()
                self.csv_window.lift()
                self.csv_window.focus_set()
                return

            self.scan_cancel_event.clear()
            self.scan_token += 1
            scan_token = self.scan_token
            self.csv_scan_sources = archives
            window = tk.Toplevel(self.root)
            window.title("Выбор CSV файлов в архивах")
            window.geometry("900x650")
            window.minsize(650, 450)
            window.transient(self.root)
            window.configure(background="#F3F6F7")
            self.csv_window = window
            self.csv_checks = []
            self.csv_scan_failed = False

            frame = ttk.Frame(window, style="Fias.App.TFrame", padding=20)
            frame.pack(fill="both", expand=True)
            ttk.Label(
                frame,
                text="Выберите CSV для проверки",
                font=("Segoe UI", 16, "bold"),
                foreground="#17212B",
                background="#F3F6F7",
            ).pack(anchor="w")
            ttk.Label(
                frame,
                text="Отметьте только нужные файлы. XLSX обрабатываются независимо от этого списка.",
                style="Fias.Subtitle.TLabel",
            ).pack(anchor="w", pady=(4, 4))
            ttk.Label(
                frame,
                text="Сканирование TAR.GZ выполняется в фоне и может занять заметное время.",
                style="Fias.Subtitle.TLabel",
            ).pack(anchor="w", pady=(0, 12))
            self.csv_scan_status = tk.StringVar(value="Подготовка к сканированию...")
            ttk.Label(frame, textvariable=self.csv_scan_status).pack(
                anchor="w", pady=(0, 5)
            )
            self.csv_scan_activity = ttk.Progressbar(
                frame, mode="indeterminate", style="Fias.Activity.Horizontal.TProgressbar"
            )
            self.csv_scan_activity.pack(fill="x", pady=(0, 8))

            buttons = ttk.Frame(frame, style="Fias.App.TFrame")
            buttons.pack(side="bottom", fill="x", pady=(12, 0))
            ttk.Button(
                buttons, text="Выделить все", command=lambda: self.set_all_csv(True),
                style="Fias.Secondary.TButton",
            ).pack(side="left")
            ttk.Button(
                buttons, text="Снять все", command=lambda: self.set_all_csv(False),
                style="Fias.Secondary.TButton",
            ).pack(side="left", padx=6)
            ttk.Button(
                buttons, text="Применить выбор", command=self.apply_csv_selection,
                style="Fias.Primary.TButton",
            ).pack(side="right")
            ttk.Button(
                buttons, text="Закрыть", command=self.close_csv_selector,
                style="Fias.Secondary.TButton",
            ).pack(side="right", padx=(0, 6))

            container = tk.Frame(
                frame, background="#FFFFFF", highlightbackground="#DDE5E8", highlightthickness=1
            )
            container.pack(fill="both", expand=True)
            self.csv_canvas = tk.Canvas(
                container, highlightthickness=0, background="#FFFFFF"
            )
            scroll = ttk.Scrollbar(
                container, orient="vertical", command=self.csv_canvas.yview
            )
            self.csv_canvas.configure(yscrollcommand=scroll.set)
            self.csv_canvas.pack(side="left", fill="both", expand=True)
            scroll.pack(side="right", fill="y")
            self.csv_checks_frame = ttk.Frame(
                self.csv_canvas, style="Fias.Card.TFrame", padding=(10, 8)
            )
            self.csv_canvas_window = self.csv_canvas.create_window(
                (0, 0), window=self.csv_checks_frame, anchor="nw"
            )
            self.csv_checks_frame.bind(
                "<Configure>",
                lambda _event: self.csv_canvas.configure(
                    scrollregion=self.csv_canvas.bbox("all")
                ),
            )
            self.csv_canvas.bind(
                "<Configure>",
                lambda event: self.csv_canvas.itemconfigure(
                    self.csv_canvas_window, width=event.width
                ),
            )
            self.csv_canvas.bind(
                "<Enter>",
                lambda _event: self.csv_canvas.bind_all(
                    "<MouseWheel>", self.scroll_csv_list
                ),
            )
            self.csv_canvas.bind(
                "<Leave>",
                lambda _event: self.csv_canvas.unbind_all("<MouseWheel>"),
            )

            window.protocol("WM_DELETE_WINDOW", self.close_csv_selector)
            self.csv_scan_activity.start(12)
            self.scan_worker = threading.Thread(
                target=self.run_csv_scan,
                args=(archives, scan_token),
                daemon=True,
            )
            self.scan_worker.start()

        def scroll_csv_list(self, event):
            self.csv_canvas.yview_scroll(int(-event.delta / 120), "units")

        def run_csv_scan(self, archives, scan_token):
            results = {}
            try:
                for number, value in enumerate(archives, start=1):
                    check_cancelled(self.scan_cancel_event)
                    source = Path(value)
                    self.events.put(
                        (
                            "csv_scan_progress",
                            (
                                scan_token,
                                f"Архив {number} из {len(archives)}: {source.name}",
                            ),
                        )
                    )
                    results[str(source)] = scan_csv_members(
                        source,
                        cancel_event=self.scan_cancel_event,
                        progress=lambda message: self.events.put(
                            ("csv_scan_progress", (scan_token, message))
                        ),
                    )
                self.events.put(("csv_scan_done", (scan_token, results)))
            except SearchCancelled:
                self.events.put(("csv_scan_cancelled", (scan_token, None)))
            except Exception as exc:
                self.events.put(("csv_scan_error", (scan_token, str(exc))))

        def populate_csv_selector(self, results):
            if self.csv_window is None or not self.csv_window.winfo_exists():
                return
            for child in self.csv_checks_frame.winfo_children():
                child.destroy()
            self.csv_checks = []
            self.csv_scan_total = 0
            for source, names in results.items():
                if not names:
                    continue
                ttk.Label(
                    self.csv_checks_frame,
                    text=f"{Path(source).name} — CSV: {len(names)}",
                    font=("Segoe UI", 10, "bold"),
                    foreground="#315C68",
                ).pack(anchor="w", pady=(10, 3))
                previous = self.csv_selection.get(source)
                for name in names:
                    variable = tk.BooleanVar(
                        value=previous is None or name in previous
                    )
                    ttk.Checkbutton(
                        self.csv_checks_frame,
                        text=name,
                        variable=variable,
                        style="Fias.TCheckbutton",
                    ).pack(anchor="w", padx=(16, 4), pady=1)
                    self.csv_checks.append((source, name, variable))
                    self.csv_scan_total += 1
            if not self.csv_scan_total:
                ttk.Label(
                    self.csv_checks_frame,
                    text="CSV файлы в выбранных архивах не найдены.",
                ).pack(anchor="w", pady=15)
            self.csv_scan_activity.stop()
            self.scan_worker = None
            self.csv_scan_status.set(
                f"Сканирование завершено. Найдено CSV: {self.csv_scan_total}"
            )

        def set_all_csv(self, value):
            for _source, _name, variable in self.csv_checks:
                variable.set(value)

        def apply_csv_selection(self):
            if self.scan_worker is not None:
                messagebox.showinfo(
                    APP_TITLE, "Дождитесь завершения сканирования архивов"
                )
                return
            if self.csv_scan_failed:
                messagebox.showwarning(
                    APP_TITLE, "Исправьте ошибку сканирования и откройте список заново"
                )
                return
            selection = {source: set() for source in self.csv_scan_sources}
            for source, name, variable in self.csv_checks:
                if variable.get():
                    selection[source].add(name)
            self.csv_selection = selection
            selected = sum(len(values) for values in selection.values())
            self.csv_selection_status.set(
                f"CSV выбрано: {selected} из {self.csv_scan_total}; XLSX — все"
            )
            self.log(f"Выбрано CSV для поиска: {selected} из {self.csv_scan_total}")
            self.close_csv_selector()

        def close_csv_selector(self):
            self.scan_cancel_event.set()
            self.scan_token += 1
            if self.csv_window is not None and self.csv_window.winfo_exists():
                self.csv_scan_activity.stop()
                self.csv_window.destroy()
            self.csv_window = None
            self.csv_checks = []
            self.scan_worker = None

        def show_instruction(self):
            if self.instruction_window is not None and self.instruction_window.winfo_exists():
                self.instruction_window.deiconify()
                self.instruction_window.lift()
                self.instruction_window.focus_set()
                return self.instruction_window

            window = tk.Toplevel(self.root)
            window.title("Инструкция — Поиск по ФИАС")
            window.geometry("820x700")
            window.minsize(620, 480)
            window.transient(self.root)
            window.configure(background="#F3F6F7")
            self.instruction_window = window

            frame = ttk.Frame(window, style="Fias.App.TFrame", padding=16)
            frame.pack(fill="both", expand=True)
            text_frame = ttk.Frame(frame)
            text_frame.pack(fill="both", expand=True)
            text_frame.columnconfigure(0, weight=1)
            text_frame.rowconfigure(0, weight=1)

            text = tk.Text(
                text_frame,
                wrap="word",
                font=("Segoe UI", 10),
                padx=12,
                pady=10,
                relief="flat",
                background="#FAFCFC",
                foreground="#20343B",
            )
            text.grid(row=0, column=0, sticky="nsew")
            scroll = ttk.Scrollbar(text_frame, orient="vertical", command=text.yview)
            scroll.grid(row=0, column=1, sticky="ns")
            text.configure(yscrollcommand=scroll.set)

            text.tag_configure(
                "title",
                font=("Segoe UI", 18, "bold"),
                foreground="#20343B",
                spacing3=4,
            )
            text.tag_configure(
                "subtitle",
                font=("Segoe UI", 11),
                foreground="#64767C",
                spacing3=12,
            )
            text.tag_configure(
                "heading",
                font=("Segoe UI", 12, "bold"),
                foreground="#315C68",
                spacing1=12,
                spacing3=5,
            )
            text.tag_configure("body", spacing3=6)
            text.tag_configure(
                "bullet", lmargin1=18, lmargin2=36, spacing3=5
            )

            headings = {
                "Назначение программы", "Что делает программа",
                "Краткая памятка", "Важные требования", "Если возникла ошибка",
            }
            numbered_headings = tuple(f"{number}. " for number in range(1, 15))
            for line_number, line in enumerate(INSTRUCTION_TEXT.splitlines(), start=1):
                if line_number == 1:
                    tag = "title"
                elif line_number == 2:
                    tag = "subtitle"
                elif line.startswith(numbered_headings) or line in headings:
                    tag = "heading"
                elif line.startswith("• "):
                    tag = "bullet"
                else:
                    tag = "body"
                text.insert("end", line + "\n", tag)
            text.configure(state="disabled")

            ttk.Button(
                frame, text="Закрыть", command=self.close_instruction,
                style="Fias.Primary.TButton",
            ).pack(pady=(10, 0))
            window.protocol("WM_DELETE_WINDOW", self.close_instruction)
            window.bind("<Escape>", lambda _event: self.close_instruction())
            text.focus_set()
            return window

        def close_instruction(self):
            if self.instruction_window is not None and self.instruction_window.winfo_exists():
                self.instruction_window.destroy()
            self.instruction_window = None

        def log(self, message):
            self.log_text.configure(state="normal")
            self.log_text.insert("end", str(message) + "\n")
            self.log_text.see("end")
            self.log_text.configure(state="disabled")

        def add_source_paths(self, paths):
            existing = set(self.source_list.get(0, "end"))
            for value in paths:
                path = str(Path(value))
                if path in existing:
                    continue
                if get_source_type(Path(path)) is None:
                    self.log(f"Пропущен неподдерживаемый файл: {path}")
                    continue
                self.source_list.insert("end", path)
                existing.add(path)
            self.refresh_source_count()

        def drop_sources(self, event):
            self.add_source_paths(self.root.tk.splitlist(event.data))

        def add_sources(self):
            paths = filedialog.askopenfilenames(
                title="Выберите архивы или таблицы",
                filetypes=[
                    ("Поддерживаемые файлы", "*.zip *.tar.gz *.tgz *.gz *.xlsx *.csv"),
                    ("ZIP-архивы", "*.zip"),
                    ("TAR.GZ, TGZ и GZ-архивы", "*.tar.gz *.tgz *.gz"),
                    ("Таблицы Excel", "*.xlsx"),
                    ("CSV", "*.csv"),
                ],
            )
            self.add_source_paths(paths)

        def repeat_last(self):
            sources = self.settings.get("sources", [])
            ids_path = self.settings.get("ids_path", "")
            output_dir = self.settings.get("output_dir", "")
            missing = [path for path in sources if not Path(path).is_file()]
            if not sources or not ids_path or not output_dir or missing:
                messagebox.showwarning(
                    APP_TITLE,
                    "Прошлый поиск недоступен: проверьте исходные файлы и настройки.",
                )
                return
            self.source_list.delete(0, "end")
            self.add_source_paths(sources)
            self.csv_selection = {
                str(key): set(values)
                for key, values in self.settings.get("csv_selection", {}).items()
            }
            self.csv_selection_status.set(
                "CSV в архивах: применён сохранённый выбор"
                if self.csv_selection else "CSV в архивах: все"
            )
            self.ids_path.set(ids_path)
            self.fias_column.set(self.settings.get("fias_column", ""))
            self.output_dir.set(output_dir)
            self.start()

        def remove_sources(self):
            for index in reversed(self.source_list.curselection()):
                self.source_list.delete(index)
            self.refresh_source_count()
            remaining = set(self.source_list.get(0, "end"))
            self.csv_selection = {
                key: values for key, values in self.csv_selection.items()
                if key in remaining
            }
            if not self.csv_selection:
                self.csv_selection_status.set("CSV в архивах: все")

        def clear_sources(self):
            self.source_list.delete(0, "end")
            self.refresh_source_count()
            self.csv_selection = {}
            self.csv_selection_status.set("CSV в архивах: все")

        def choose_ids(self):
            path = filedialog.askopenfilename(
                title="Выберите таблицу ФИАС",
                filetypes=[("Таблицы", "*.xlsx *.csv")],
            )
            if path:
                self.ids_path.set(path)

        def choose_output(self):
            path = filedialog.askdirectory(title="Выберите папку результатов")
            if path:
                self.output_dir.set(path)

        def open_result(self):
            path = self.last_result_path
            if path is None or not path.is_file():
                messagebox.showwarning(
                    APP_TITLE,
                    "Файл результата не найден. Выполните поиск или проверьте папку сохранения.",
                )
                self.open_result_button.configure(state="disabled")
                return
            try:
                os.startfile(str(path))
            except OSError as exc:
                messagebox.showerror(
                    APP_TITLE,
                    f"Не удалось открыть результат:\n{path}\n\nОшибка: {exc}",
                )

        def start(self):
            if self.csv_window is not None and self.csv_window.winfo_exists():
                messagebox.showinfo(
                    APP_TITLE,
                    "Сначала примените выбор CSV или закройте окно выбора",
                )
                return
            sources = list(self.source_list.get(0, "end"))
            ids_path = self.ids_path.get().strip()
            fias_column = self.fias_column.get().strip()
            output_dir = self.output_dir.get().strip()
            if not sources:
                messagebox.showwarning(APP_TITLE, "Добавьте архивы или таблицы для поиска")
                return
            if not ids_path:
                messagebox.showwarning(APP_TITLE, "Выберите таблицу с идентификаторами ФИАС")
                return
            if not output_dir:
                messagebox.showwarning(APP_TITLE, "Выберите папку для результатов")
                return
            result_base_name = build_result_base_name(sources)
            paths = result_file_paths(output_dir, result_base_name)
            outputs = [paths["matched"]]
            if any(path.exists() for path in outputs):
                if not messagebox.askyesno(
                    APP_TITLE,
                    "Файлы результатов с такими именами уже существуют. Перезаписать их?\n\n"
                    + "\n".join(path.name for path in outputs if path.exists()),
                ):
                    return
            self.last_result_path = None
            self.open_result_button.configure(state="disabled")
            self.csv_selection = {
                key: values for key, values in self.csv_selection.items()
                if key in sources
            }
            self.settings = {
                "sources": sources,
                "ids_path": ids_path,
                "fias_column": fias_column,
                "output_dir": output_dir,
                "csv_selection": {
                    key: sorted(values) for key, values in self.csv_selection.items()
                },
            }
            try:
                save_settings(self.settings)
                self.repeat_button.configure(state="normal")
            except OSError as exc:
                self.log(f"Не удалось сохранить настройки: {exc}")
            self.log_text.configure(state="normal")
            self.log_text.delete("1.0", "end")
            self.log_text.configure(state="disabled")
            self.cancel_event.clear()
            self.progress.configure(maximum=1000, value=0)
            self.progress_percent.set("0%")
            self.metric_volume.set("—")
            self.metric_rows.set("0")
            self.metric_matches.set("0")
            self.metric_time.set("—")
            self.activity.start(12)
            self.start_button.configure(state="disabled")
            self.repeat_button.configure(state="disabled")
            self.select_csv_button.configure(state="disabled")
            self.cancel_button.configure(state="normal")
            self.status.set("Выполняется поиск...")
            self.progress_summary.set("Подготовка данных и запуск обработки...")
            self.worker = threading.Thread(
                target=self.run_worker,
                args=(sources, ids_path, output_dir, fias_column, result_base_name),
                daemon=True,
            )
            self.worker.start()

        def run_worker(
            self, sources, ids_path, output_dir, fias_column=None, result_base_name=None
        ):
            try:
                output_path = Path(output_dir)
                output_path.mkdir(parents=True, exist_ok=True)
                log_path = output_path / (
                    "Журнал_поиска_" + datetime.now().strftime("%Y%m%d_%H%M%S") + ".txt"
                )
                with log_path.open("w", encoding="utf-8-sig") as journal:
                    def write_log(message):
                        journal.write(
                            f"{datetime.now():%Y-%m-%d %H:%M:%S} {message}\n"
                        )
                        journal.flush()
                        self.events.put(("log", message))

                    try:
                        write_log(f"Версия программы: {APP_VERSION}")
                        result = search_fias(
                            sources,
                            ids_path,
                            output_dir,
                            log=write_log,
                            progress=lambda message: self.events.put(("progress", message)),
                            overall_progress=lambda value: self.events.put(
                                ("overall", value)
                            ),
                            cancel_event=self.cancel_event,
                            selected_csv=self.csv_selection,
                            fias_column=fias_column,
                            on_error=lambda error: self.events.put(("processing_error", error)),
                            result_base_name=result_base_name,
                        )
                        result["log_path"] = log_path
                        write_log(f"Журнал: {log_path}")
                        self.events.put(("done", result))
                    except SearchCancelled:
                        write_log("Поиск остановлен пользователем")
                        self.events.put(("cancelled", None))
                    except Exception as exc:
                        write_log(f"ОШИБКА: {exc}")
                        self.events.put(("error", str(exc)))
            except Exception as exc:
                self.events.put(("error", f"Не удалось создать журнал: {exc}"))

        def cancel(self):
            self.cancel_event.set()
            self.status.set("Остановка после текущего блока...")
            self.progress_summary.set("Остановка после текущего блока...")

        def finish(self):
            self.activity.stop()
            self.start_button.configure(state="normal")
            self.repeat_button.configure(
                state="normal" if self.settings.get("sources") else "disabled"
            )
            self.select_csv_button.configure(state="normal")
            self.cancel_button.configure(state="disabled")
            self.worker = None

        def poll_events(self):
            try:
                while True:
                    event, payload = self.events.get_nowait()
                    if event.startswith("csv_scan_"):
                        scan_token, payload = payload
                        if scan_token != self.scan_token:
                            continue
                    if event == "csv_scan_progress":
                        if self.csv_window is not None and self.csv_window.winfo_exists():
                            self.csv_scan_status.set(payload)
                    elif event == "csv_scan_done":
                        if self.csv_window is not None and self.csv_window.winfo_exists():
                            self.populate_csv_selector(payload)
                    elif event == "csv_scan_cancelled":
                        self.scan_worker = None
                    elif event == "csv_scan_error":
                        self.scan_worker = None
                        self.csv_scan_failed = True
                        if self.csv_window is not None and self.csv_window.winfo_exists():
                            self.csv_scan_activity.stop()
                            self.csv_scan_status.set(f"Ошибка сканирования: {payload}")
                            self.log(f"Ошибка сканирования CSV: {payload}")
                            messagebox.showerror(
                                APP_TITLE,
                                f"Не удалось получить список CSV:\n{payload}",
                                parent=self.csv_window,
                            )
                    elif event == "log":
                        self.log(payload)
                    elif event == "progress":
                        self.status.set(payload)
                        self.update_progress_details(payload)
                    elif event == "overall":
                        value = max(0.0, min(1.0, float(payload)))
                        self.progress["value"] = value * 1000
                        self.progress_percent.set(f"{value:.0%}")
                    elif event == "step":
                        pass
                    elif event == "processing_error":
                        self.status.set(f"Ошибка в {payload['table']}; поиск продолжен")
                        messagebox.showerror(
                            "Ошибка обработки — файл пропущен",
                            f"Источник: {payload['source']}\n"
                            f"Таблица: {payload['table']}\n\n"
                            f"Ошибка: {payload['message']}\n\n"
                            f"Что сделать: {payload['recommendation']}\n\n"
                            "Поиск продолжен. Этот текст также сохранён в журнале и отчёте.",
                            parent=self.root,
                        )
                    elif event == "done":
                        self.finish()
                        self.last_result_path = Path(payload["matched_path"])
                        self.open_result_button.configure(state="normal")
                        self.progress["value"] = 1000
                        self.progress_percent.set("100%")
                        self.metric_time.set("0 с")
                        self.status.set("Поиск завершён")
                        self.progress_summary.set(
                            f"Готово: найдено строк {payload['rows']:,}; уникальных ФИАС {payload['found']:,}".replace(",", " ")
                        )
                        message = (
                            f"Найдено строк: {payload['rows']}\n"
                            f"Уникальных ФИАС: {payload['found']}\n"
                            f"Без совпадений: {payload['missing']}\n"
                            f"Файлов с ошибками: {payload['errors']}\n\n"
                            f"Файлы сохранены в:\n{payload['matched_path'].parent}\n\n"
                            f"Журнал:\n{payload['log_path']}"
                        )
                        if payload["errors"]:
                            message += "\n\nОшибки:\n" + payload.get("error_details", "")
                            messagebox.showwarning(
                                APP_TITLE,
                                "Готово, но некоторые файлы пропущены.\n\n" + message,
                            )
                        else:
                            messagebox.showinfo(APP_TITLE, "Готово!\n\n" + message)
                    elif event == "cancelled":
                        self.finish()
                        self.status.set("Поиск остановлен")
                        self.progress_summary.set("Поиск остановлен пользователем")
                        self.log("Поиск остановлен пользователем")
                    elif event == "error":
                        self.finish()
                        self.status.set("Ошибка")
                        self.progress_summary.set("Поиск остановлен из-за ошибки. Подробности — в сообщении и журнале.")
                        messagebox.showerror(APP_TITLE, payload)
            except queue.Empty:
                pass
            self.root.after(100, self.poll_events)

        def on_close(self):
            if self.worker is not None and not messagebox.askyesno(
                APP_TITLE, "Поиск ещё выполняется. Закрыть программу?"
            ):
                return
            self.cancel_event.set()
            self.scan_cancel_event.set()
            self.root.destroy()

    root = TkinterDnD.Tk()
    if smoke_test:
        root.withdraw()
        app = SearchGUI(root)
        app.activity.start(12)
        app.events.put(("progress", "Проверка индикатора"))
        app.events.put(("overall", 0.5))
        app.poll_events()
        if app.status.get() != "Проверка индикатора":
            raise RuntimeError("Индикатор прогресса не обновляет статус")
        if app.progress["value"] != 500:
            raise RuntimeError("Общий процент прогресса не обновляется")
        if APP_VERSION not in root.title():
            raise RuntimeError("Версия программы не отображается")
        shown_errors = []
        original_showerror = messagebox.showerror
        messagebox.showerror = lambda *args, **kwargs: shown_errors.append(args)
        app.events.put(("processing_error", {
            "source": "test.zip",
            "table": "bad.csv",
            "message": "Тестовая ошибка столбца",
            "recommendation": "Укажите столбец вручную",
        }))
        app.poll_events()
        messagebox.showerror = original_showerror
        if not shown_errors or "Тестовая ошибка столбца" not in shown_errors[0][1]:
            raise RuntimeError("Текст ошибки обработки не показан в окне")
        mixed_archive = Path.cwd() / "exe_test" / "mixed_archive.tar.gz"
        app.add_source_paths([mixed_archive])
        if app.source_list.size() != 1:
            raise RuntimeError("Добавление файлов в список не работает")
        app.activity.stop()
        help_window = app.show_instruction()
        root.update()

        def find_text(widget):
            if isinstance(widget, tk.Text):
                return widget
            for child in widget.winfo_children():
                found = find_text(child)
                if found is not None:
                    return found
            return None

        help_text = find_text(help_window)
        if help_text is None or "Глобальный уникальный идентификатор дома по ФИАС" not in help_text.get("1.0", "end"):
            raise RuntimeError("Встроенная инструкция не открылась")
        app.close_instruction()
        root.update()

        app.show_csv_selector()
        deadline = time.monotonic() + 20
        while app.scan_worker is not None and time.monotonic() < deadline:
            root.update()
            app.poll_events()
            time.sleep(0.02)
        app.poll_events()
        if app.csv_window is None or app.csv_scan_total != 2:
            raise RuntimeError("Окно выбора не получило список CSV")
        for _source, name, variable in app.csv_checks:
            variable.set(name == "mixed/data.csv")
        app.apply_csv_selection()
        expected_selection = {str(mixed_archive): {"mixed/data.csv"}}
        if app.csv_selection != expected_selection:
            raise RuntimeError(f"Выбор CSV не применился: {app.csv_selection}")

        output_dir = Path.cwd() / "exe_test" / "gui_smoke_output"
        app.run_worker(
            [str(mixed_archive)],
            str(Path.cwd() / "exe_test" / "ids.xlsx"),
            str(output_dir),
        )
        worker_events = []
        while not app.events.empty():
            worker_events.append(app.events.get_nowait())
        done = [payload for event, payload in worker_events if event == "done"]
        if not done:
            raise RuntimeError(f"Фоновая обработка не завершилась: {worker_events}")
        if done[0]["rows"] != 4 or done[0]["errors"] != 0:
            raise RuntimeError(f"Выбор CSV не применился к поиску: {done[0]}")
        log_path = done[0]["log_path"]
        if not log_path.is_file() or APP_VERSION not in log_path.read_text(encoding="utf-8-sig"):
            raise RuntimeError("Журнал поиска не сохранился")
        overall_values = [payload for event, payload in worker_events if event == "overall"]
        if not overall_values or overall_values[-1] != 1.0:
            raise RuntimeError("Общий прогресс не достиг 100 %")
        original_showinfo = messagebox.showinfo
        messagebox.showinfo = lambda *args, **kwargs: None
        app.events.put(("done", done[0]))
        app.poll_events()
        messagebox.showinfo = original_showinfo
        if str(app.open_result_button["state"]) != "normal":
            raise RuntimeError(
                f"Кнопка открытия результата не активировалась: {app.open_result_button['state']!r}"
            )
        opened_paths = []
        original_startfile = os.startfile
        os.startfile = lambda path: opened_paths.append(path)
        try:
            app.open_result()
        finally:
            os.startfile = original_startfile
        if opened_paths != [str(done[0]["matched_path"])]:
            raise RuntimeError(f"Открыт неверный результат: {opened_paths}")
        test_settings = {
            "sources": [str(mixed_archive)],
            "ids_path": str(Path.cwd() / "exe_test" / "ids.xlsx"),
            "output_dir": str(output_dir),
            "csv_selection": {str(mixed_archive): ["mixed/data.csv"]},
        }
        save_settings(test_settings)
        if load_settings() != test_settings:
            raise RuntimeError("Настройки последнего поиска не сохранились")
        root.destroy()
        return
    SearchGUI(root)
    root.mainloop()


def main():
    if "--smoke-test" in sys.argv:
        gui_main(smoke_test=True)
        return 0
    if "--cli" in sys.argv:
        return cli_main()
    gui_main()
    return 0


if __name__ == "__main__":
    sys.exit(main())
