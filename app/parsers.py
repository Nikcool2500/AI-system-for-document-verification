# Рабочая версия DOCX
from docx import Document
import re
import json
from typing import List, Dict, Optional, Literal, Tuple, Any
from docx.table import Table
from docx.text.paragraph import Paragraph
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from openpyxl.comments import Comment
from pathlib import Path

_SECTION_RE = re.compile(r'^\s*(\d+(?:\.\d+)*)[\.\)]?\s+(.*)$')

def _norm(s: Optional[str]) -> str:
    # заменяем все пробельные символы (новые строки, табы) на один пробел и тримим
    return re.sub(r'\s+', ' ', (s or "")).strip()

def iter_block_items(doc):
    """Возвращает list блоков документа в исходном порядке (Paragraph или Table)."""
    blocks = []
    for child in doc.element.body.iterchildren():
        tag = getattr(child, "tag", "")
        if tag.endswith('}p'):  # paragraph
            blocks.append(Paragraph(child, doc))
        elif tag.endswith('}tbl'):  # table
            blocks.append(Table(child, doc))
    return blocks

def get_block_text(block):
    """Возвращает нормализованный текст блока: параграфа или таблицы (таблицу — как строки с табами)."""
    if isinstance(block, Paragraph):
        return _norm(block.text)
    if isinstance(block, Table):
        rows = []
        for r in block.rows:
            cells = [ _norm(c.text) for c in r.cells ]
            rows.append("\t".join(cells))
        return "\n".join(rows)
    return ""

def parse_docx_into_sections(path: str) -> List[Dict]:

    doc = Document(path)
    blocks = iter_block_items(doc)
    n = len(blocks)
    
    # 1) найти TOC (слово "содержание"/"оглавление")
    toc_start = None
    for i, p in enumerate(blocks):
        t = get_block_text(p).lower()
        if "содержание" in t or "оглавление" in t:
            toc_start = i
            break

    # print(toc_start)
    toc_entries = []
    toc_end = -1
    if toc_start is not None:
        blanks = 0
        for j in range(toc_start + 1, min(n, toc_start + 800)):
            line = get_block_text(blocks[j])
            if not line:
                blanks += 1
                if blanks >= 2:
                    toc_end = j
                    break
                continue
            # print(line)
            # input()
            blanks = 0
            # убираем номер страницы в конце
            line_no_page = re.sub(r'\s+\d{1,4}\s*$', '', line) #???????
            ln = line_no_page
            # 1) основной шаблон: "4.4. Title" или "4.4 Title"
            m = re.match(r'^\s*(\d+(?:\.\d+)*)(?:[\.\)\-:\s]+)(.+)$', ln)
            if m:
                toc_entries.append({"num": m.group(1), "title": m.group(2).strip()})
                toc_end = j
                continue
            # 2) если таблица с табами: "4.4\tTitle\t44"
            parts = re.split(r'\t+', line_no_page)
            if len(parts) >= 2 and re.match(r'^\s*\d+(\.\d+)*\s*$', parts[0]):
                num_part = parts[0].strip()
                title_part = parts[1].strip()
                toc_entries.append({"num": num_part, "title": title_part})
                toc_end = j
                continue
            # 3) если нет числа, но строка выглядит как заголовок — сохранить без номера
            if re.search(r'[А-ЯЁA-Яа-яёA-Za-z]', ln) and len(ln) < 200:
                # удаляем ведущие табы/пункты вида "№.\t"
                ln_clean = re.sub(r'^\s*\d+[\.\)]?\s*', '', ln)
                toc_entries.append({"num": None, "title": ln_clean})
                toc_end = j
        if toc_end == -1:
            toc_end = min(n - 1, toc_start + 300)


    # print(toc_entries)
    # 2) найти реальные заголовки в теле (предпочтительно после TOC)
    def para_is_heading(p):
        txt = get_block_text(p)
        if not txt:
            return False
        style = ""
        try:
            if isinstance(p, Paragraph):
                style = (p.style.name or "").lower()
        except Exception:
            style = ""
        if style.startswith("heading"):
            return True
        if _SECTION_RE.match(txt):
            return True
        # bold/size check only for Paragraph
        try:
            if isinstance(p, Paragraph):
                if p.runs and getattr(p.runs[0].font, "bold", False):
                    return True
                sz = getattr(p.runs[0].font, "size", None)
                if sz is not None:
                    try:
                        pt = float(sz.pt)
                        if pt >= 14:
                            return True
                    except Exception:
                        pass
        except Exception:
            pass
        return False


    # ----------------- improved headers search (TOC-aware, monotonic) -----------------
    headers = []
    search_from = toc_end + 1 if toc_end >= 0 else 0
    last_found = search_from - 1

    for entry in toc_entries:
        num = entry.get("num")
        title = (entry.get("title") or "").strip()
        # короткий сниппет для поиска
        title_snip = " ".join(re.sub(r'^\s*\d+[\.\)]?\s*', '', title).split()[:6]).strip()

        found_idx = None
        # 1) forward search — начиная сразу после последнего найденного заголовка
        start_i = max(search_from, last_found + 1)
        for i in range(start_i, n):
            # не трогаем параграфы TOC
            if toc_start is not None and toc_start <= i <= toc_end:
                continue
            ptxt = get_block_text(blocks[i])
            if not ptxt:
                continue
            # точное совпадение номера в начале параграфа
            if num and re.match(r'^\s*' + re.escape(num) + r'([\.\)\s\t:-]|$)', ptxt):
                found_idx = i
                break
            # match по сниппету в начале абзаца или в первых 100 символах
            if title_snip:
                low = ptxt.lower()
                s = title_snip.lower()
                if low.startswith(s) or (s in low and low.find(s) < 100):
                    found_idx = i
                    break
            # эвристика: если параграф выглядит как заголовок и содержит первые слова заголовка
            if para_is_heading(blocks[i]):
                first_word = (title.split()[0] if title.split() else "").lower()
                if first_word and first_word in ptxt.lower()[:80]:
                    found_idx = i
                    break

        # 2) если не нашли вперёд — попытка найти раньше (короткий backward scan)
        if found_idx is None and search_from > 0:
            for i in range(search_from - 1, -1, -1):
                if toc_start is not None and toc_start <= i <= toc_end:
                    continue
                ptxt = get_block_text(blocks[i])
                if not ptxt:
                    continue
                if num and re.match(r'^\s*' + re.escape(num) + r'([\.\)\s\t:-]|$)', ptxt):
                    found_idx = i
                    break
                if title_snip and title_snip.lower() in ptxt.lower():
                    found_idx = i
                    break

        if found_idx is not None:
            # взять реальную строку из тела и извлечь оттуда номер/заголовок, если они там есть
            pt = get_block_text(blocks[found_idx])
            m_hdr = _SECTION_RE.match(pt)
            real_num = m_hdr.group(1) if m_hdr else None
            real_title = m_hdr.group(2).strip() if m_hdr and m_hdr.group(2) else pt
            # предпочитаем номер из тела, если он есть; иначе используем num из TOC
            final_num = real_num or num
            # чистим заголовок от ведущих цифр/точек/скобок
            final_title = re.sub(r'^\s*\d+[\.\)]?\s*', '', real_title).strip()
            headers.append({"idx": found_idx, "num": final_num, "title": final_title})
            last_found = found_idx

    # remove duplicates and sort by position (keep first occurrence)
    seen_idx = set()
    headers = [h for h in sorted(headers, key=lambda x: x["idx"]) if (h["idx"] not in seen_idx and not seen_idx.add(h["idx"]))]

    # print(headers)
    # fallback: если по TOC ничего не нашлось — старый эвристический проход по всему документу
    if not headers:
        for i in range(0, n):
            if toc_start is not None and toc_start <= i <= toc_end:
                continue
            p = blocks[i]
            if para_is_heading(p):
                txt = get_block_text(p)
                m = _SECTION_RE.match(txt)
                if m:
                    num = m.group(1)
                    title_raw = m.group(2).strip()
                else:
                    num = None
                    title_raw = txt
                # ещё раз проверить сам параграф на реальное num/title и почистить
                pt = get_block_text(blocks[i])
                m_hdr = _SECTION_RE.match(pt)
                real_num = m_hdr.group(1) if m_hdr else None
                real_title = m_hdr.group(2).strip() if m_hdr and m_hdr.group(2) else pt
                final_num = real_num or num
                final_title = re.sub(r'^\s*\d+[\.\)]?\s*', '', real_title).strip()
                headers.append({"idx": i, "num": final_num, "title": final_title})



    # 3) если есть TOC entries but headers empty, попробуем сопоставлять TOC->тело по title
    if not headers and toc_entries:
        print("Не нашлись заголовки")
        title_map = { (e["title"].split()[0] if e["title"] else ""): e for e in toc_entries }
        for i in range(search_from, n):
            txt = get_block_text(blocks[i])
            for e in toc_entries:
                key = e["title"].split()[0] if e["title"] else ""
                if key and key.lower() in txt.lower():
                    headers.append({"idx": i, "num": e["num"], "title": e["title"]})
                    break

    # 4) если заголовков нет совсем — вернуть весь документ как одна секцию (без TOC)
    if not headers:
        body_parts = [ get_block_text(blocks[i]) for i in range(0, n) if get_block_text(blocks[i]) ]
        full_text = "\n".join(body_parts)
        return [{"file": path, "num": None, "title": None, "level": 1, "start_par_idx": 0, "end_par_idx": n-1, "text": full_text}]

    # 5) собрать секции по headers
    sections = []
    for k, h in enumerate(headers):
        start = h["idx"]
        end = headers[k + 1]["idx"] - 1 if k + 1 < len(headers) else (n - 1)
        # гарантии
        if start < 0:
            start = 0
        if end < start:
            end = start
        # собираем текст, пропуская параграфы из блока TOC (если есть)
        text_parts = []
        text_parts = []
        # добавляем текст самого заголовочного параграфа (без номера), если есть
        hdr_text = get_block_text(blocks[start])
        m_hdr = _SECTION_RE.match(hdr_text)
        if m_hdr:
            hdr_tail = m_hdr.group(2).strip()
            if hdr_tail:
                text_parts.append(hdr_tail)
        else:
            # если заголовок не содержит номера, добавим его как часть текста (иногда полезно)
            if hdr_text:
                text_parts.append(hdr_text)
        # затем тело секции
        for pi in range(start + 1, end + 1):
            if toc_start is not None and pi <= toc_end:
                continue
            blk = blocks[pi]
            t = get_block_text(blk)
            if t:
                # если это таблица — пометим её, чтобы было видно, что это таблица
                if isinstance(blk, Table):
                    text_parts.append("[TABLE]")
                    text_parts.append(t)   # таб-делим строки для читаемости
                    text_parts.append("[/TABLE]")
                else:
                    text_parts.append(t)


        text_joined = "\n".join(text_parts).strip()
        sections.append({
            "file": path,
            "num": h.get("num"),
            "title": h.get("title"),
            "level": (h.get("num").count(".") + 1) if h.get("num") else 1,
            "start_par_idx": start,
            "end_par_idx": end,
            "text": text_joined
        })

    return sections


# Рабочая версия XLSX
INDEX_CELL_RE = re.compile(r"^\d+(\s*=\s*[\d+\-*/\s]+)?$")
NUMERIC_RE = re.compile(r"^[\d\s\.,\-]+$")  # простая проверка на число-like (включая запятые/точки)

def is_numeric_like(v):
    """
    True для int/float/date или строк, которые выглядят как число (например '1 077,09', '130.00').
    """
    if v is None:
        return False
    if isinstance(v, (int, float)):
        return True
    # даты уже форматируем в 'DD.MM.YYYY' -> считаем датой не числом
    s = str(v).strip()
    # чисто цифровые с запятыми/точками/пробелами
    if NUMERIC_RE.match(s):
        # исключаем строки, которые состоят только из пробелов/тире
        s_clean = s.replace(" ", "").replace(",", ".")
        try:
            float(s_clean)
            return True
        except Exception:
            return False
    return False

def is_data_row(values, data_ratio_threshold=0.5):
    """
    Эвристика: строка считается 'данными', если >= data_ratio_threshold непустых ячеек выглядят как числа/даты.
    """
    non_empty = [v for v in values if v not in (None, "", " ")]
    if not non_empty:
        return False
    numeric_like = sum(1 for v in non_empty if is_numeric_like(v))
    # также считаем дату-like (в формате DD.MM.YYYY) как numeric-like? можно учесть отдельно:
    date_like = sum(1 for v in non_empty if isinstance(v, str) and re.match(r"\d{2}\.\d{2}\.\d{4}", v))
    score = (numeric_like + date_like) / len(non_empty)
    return score >= data_ratio_threshold

def detect_header_rows_with_fallback(ws, max_scan_rows=50, data_ratio_threshold=0.5):
    """
    Попытка найти индексную строку; если нет — найти первую строку данных и вернуть header_end = first_data_row - 1.
    Возвращает: header_rows_end (int or None). (1-based index of last header row)
    """
    # 1) сначала как раньше — искать явную индексную строку
    for r in range(1, min(ws.max_row, max_scan_rows) + 1):
        row_vals = [format_cell_value(ws.cell(row=r, column=c).value) for c in range(1, ws.max_column + 1)]
        if is_index_header_row(row_vals):
            return r  # last header row is this index-row

    # 2) если нет — ищем первую строку данных
    for r in range(1, min(ws.max_row, max_scan_rows) + 1):
        row_vals = [format_cell_value(ws.cell(row=r, column=c).value) for c in range(1, ws.max_column + 1)]
        if is_data_row(row_vals, data_ratio_threshold=data_ratio_threshold):
            # считаем, что все выше — заголовки
            return max(1, r - 1)

    # 3) fallback: если не нашлось ничего — попробуем взять первые 3 непустые строки как заголовки
    header_count = 0
    for r in range(1, min(ws.max_row, max_scan_rows) + 1):
        row_vals = [format_cell_value(ws.cell(row=r, column=c).value) for c in range(1, ws.max_column + 1)]
        if any(v not in (None, "", " ") for v in row_vals):
            header_count += 1
        if header_count >= 3:
            return r
    return None


def is_index_header_row(values, min_ratio=0.6):
    non_empty = [v for v in values if v not in (None, "", " ")]
    if len(non_empty) < 3:
        return False

    index_like = sum(
        1 for v in non_empty
        if INDEX_CELL_RE.match(str(v).strip())
    )

    # 1) большинство индексы
    if index_like / len(non_empty) < min_ratio:
        return False

    # 2) есть хотя бы три последовательных номера
    nums = []
    for v in non_empty:
        s = str(v).strip()
        if s.isdigit():
            nums.append(int(s))

    nums = sorted(nums)
    consec = 1
    for i in range(1, len(nums)):
        if nums[i] == nums[i-1] + 1:
            consec += 1
            if consec >= 3:
                return True
        else:
            consec = 1

    return False


from datetime import datetime, date

def format_cell_value(v):
    """
    Преобразует значение ячейки в строку:
    - даты -> 'DD.MM.YYYY'
    - числа, строки -> читаемая строка
    - None -> None (чтобы отличать пустую ячейку)
    """
    if v is None:
        return None
    # datetime.date также покрывается
    if isinstance(v, (datetime, date)):
        return v.strftime("%d.%m.%Y")
    # если openpyxl вернул числовой тип (например индекс), представим как целое, если возможно
    if isinstance(v, float):
        if v.is_integer():
            return str(int(v))
        else:
            return str(v)
    # остальные типы — строка, уберём лишние пробелы
    return str(v).strip()


def is_real_header_row(row, min_fill_ratio=0.3):
    non_empty = [v for v in row if v not in (None, "", " ")]
    return len(non_empty) / len(row) >= min_fill_ratio

def detect_header_rows(ws, max_scan_rows=20):
    """
    Возвращает номер последней строки заголовков (1-based)
    """
    for r in range(1, min(ws.max_row, max_scan_rows) + 1):
        row_vals = [format_cell_value(ws.cell(row=r, column=c).value) for c in range(1, ws.max_column + 1)]
        # print(row_vals)
        if is_index_header_row(row_vals):
            # print(row_vals)
            return r
    return None

def is_main_title_row(values, empty_threshold=0.1, max_non_empty=2):
    non_empty = [v for v in values if v not in (None, "", " ")]
    if not non_empty:
        return False

    empty_ratio = 1 - len(non_empty) / len(values)
    return empty_ratio > empty_threshold and len(non_empty) <= max_non_empty

def is_table_title_row(values, min_non_empty=1, max_non_empty=2):
    non_empty = [v for v in values if v not in (None, "", " ")]
    return 0 < len(non_empty) <= max_non_empty


def forward_fill_row(row):
    """
    Протягивает значения слева направо (для merged header'ов)
    """
    filled = []
    last = None
    for v in row:
        if v not in (None, "", " "):
            last = str(v).strip()
            filled.append(last)
        else:
            filled.append(last)
    return filled

def forward_fill_top_level(row):
    filled = []
    last = None
    for v in row:
        if v not in (None, "", " "):
            last = str(v).strip()
            filled.append(last)
        else:
            filled.append(last)
    return filled


def detect_excel_headers(ws, max_scan_rows=30):
    """
    Возвращает:
    - header_rows: список строк-заголовков (без основного title)
    - index_row: строка с цифрами колонок
    - data_start_row: номер строки начала данных (1-based)
    """
    rows = []
    index_row = None
    main_title_skipped = False

    for r in range(1, min(ws.max_row, max_scan_rows) + 1):
        values = [format_cell_value(ws.cell(row=r, column=c).value) for c in range(1, ws.max_column + 1)]
        # сразу после получения values
        if is_table_title_row(values):
            continue

        # 1. ищем и пропускаем основной заголовок
        if not main_title_skipped:
            if is_main_title_row(values):
                main_title_skipped = True
                continue

        # 2. проверяем индексную строку
        if is_index_header_row(values):
            index_row = values
            data_start_row = r + 1
            break

        # 3. обычная строка заголовков
        rows.append(values)

    if not index_row:
        raise ValueError("Не найдена строка с индексами столбцов")

    return rows, index_row, data_start_row

def normalize(v):
    if v is None:
        return ""
    # если вдруг сюда попал datetime/date
    if isinstance(v, (datetime, date)):
        return v.strftime("%d.%m.%Y")
    return str(v).strip()

def build_final_headers(header_rows, index_row):
    # определяем реальные колонки по index_row
    valid_cols = [i for i, v in enumerate(index_row) if v not in (None, "", " ")]
    max_col = max(valid_cols) + 1

    header_rows = [row[:max_col] for row in header_rows]
    index_row = index_row[:max_col]

    # оставляем только осмысленные строки заголовков
    header_rows = [
        r for r in header_rows
        if sum(v not in (None, "", " ") for v in r) / len(r) >= 0.3
    ]

    if not header_rows:
        raise ValueError("Нет заголовков")

    # первый уровень — можно протянуть
    top_level = forward_fill_top_level(header_rows[0])

    # остальные уровни — БЕЗ forward-fill
    other_levels = header_rows[1:]

    headers = []
    for col in range(max_col):
        parts = []

        # верхний уровень
        if top_level[col]:
            parts.append(top_level[col])

        # нижние уровни — только если ЯВНО есть значение
        for row in other_levels:
            val = row[col]
            if val not in (None, "", " "):
                sval = str(val).strip()
                if sval not in parts:
                    parts.append(sval)

        header_text = " ".join(parts)
        idx = normalize(index_row[col])
        if idx:
            header_text = f"{header_text} ({idx})"

        headers.append(header_text)

    return headers


def parse_excel_to_tsv(path: str, max_header_scan: int = 20) -> Dict:
    wb = load_workbook(path, data_only=True)
    result = {}

    for sheet_name in wb.sheetnames:
        # print(sheet_name)
        ws = wb[sheet_name]

        # --- 1. Читаем header rows
        header_end = detect_header_rows_with_fallback(ws, max_scan_rows=max_header_scan, data_ratio_threshold=0.5)
        if not header_end:
            raise ValueError(f"Не удалось определить заголовки в листе {sheet_name}")

        # читаем raw headers (до header_end)
        raw_headers = []
        for r in range(1, header_end + 1):
            raw_headers.append([format_cell_value(ws.cell(row=r, column=c).value) for c in range(1, ws.max_column + 1)])

        # далее: попытка получить header_rows и index_row
        # если в пределах header_end есть явная index_row — используем detect_excel_headers (как раньше),
        # иначе формируем header_rows = raw_headers, и index_row = None (и data_start = header_end + 1)
        try:
            header_rows, index_row, data_start = detect_excel_headers(ws)
        except ValueError:
            # no explicit index row: treat all raw_headers as header rows
            header_rows = raw_headers
            index_row = None
            data_start = header_end + 1

        # если index_row is None — создаём synthetic index (строки "1","2",...) или оставляем None
        if index_row is None:
            # генерируем числовые индексы как строки (без модификации заголовков),
            # это упростит downstream логику, но можно и оставить None.
            num_cols = sum(1 for v in header_rows[0] if v not in (None, "", " "))
            if num_cols == 0:
                num_cols = ws.max_column
            index_row = [str(i+1) for i in range(num_cols)]
        else:
            # index_row уже строковые, форматируем
            index_row = [format_cell_value(v) for v in index_row]

        # теперь строим headers (build_final_headers должен корректно работать и с synthetic index_row)
        headers = build_final_headers(header_rows, index_row)
        rows = []
        for r in range(data_start, ws.max_row + 1):
            row = []
            empty = True
            for c in range(1, len(headers) + 1):
                raw_v = ws.cell(row=r, column=c).value
                v = format_cell_value(raw_v)
                if v not in (None, ""):
                    empty = False
                row.append("" if v is None else v)
            if not empty:
                rows.append((r, row))

        # --- 4. Формируем TSV
        # tsv_headers = ["\t".join(headers)]
        tsv_lines = []
        for _, row in rows:
            tsv_lines.append("\t".join(row))

        start_row_idx = rows[0][0] if rows else None
        end_row_idx = rows[-1][0] if rows else None

        result[sheet_name] = [{
            "file": path,
            "suffix": ".xlsx",
            "sheet": sheet_name,
            "table_id": sheet_name,
            "headers": headers,
            "lines": tsv_lines,
            "start_row_idx": start_row_idx,
            "end_row_idx": end_row_idx
        }]

    return result


def process_and_split_excel(
    path: str, 
    split_mode: Literal['sheet', 'rows'] = 'sheet', 
    chunk_size: int = 10
) -> List[str]:
    """
    Парсит Excel файл и разбивает его на текстовые блоки.
    
    :param path: Путь к файлу .xlsx
    :param split_mode: Режим разбивки:
        - 'sheet': Один лист = один элемент списка (подходит для небольших таблиц).
        - 'rows': Таблицы разбиваются на чанки по chunk_size строк (подходит для длинных реестров).
    :param chunk_size: Количество строк данных в одном чанке (только для режима 'rows').
    :return: Список строк, где каждая строка - это отформатированная часть таблицы.
    """
    
    # 1. Используем вашу существующую функцию для базового парсинга
    # Она уже находит заголовки и отделяет их от данных
    try:
        parsed_data = parse_excel_to_tsv(path)
    except Exception as e:
        print(f"Ошибка при чтении файла {path}: {e}")
        return []

    result_chunks = []

    # parsed_data имеет структуру: { "SheetName": [ {table_info}, ... ] }
    for sheet_name, tables in parsed_data.items():
        for table in tables:
            headers = table.get("headers", [])
            lines = table.get("lines", []) # Это список строк уже в формате TSV (значения через \t)
            
            # Формируем заголовок таблицы для текстового представления
            
            if split_mode == 'sheet':
                # Формируем Markdown-таблицу
                if headers:
                    md_header = "| " + " | ".join(headers) + " |"
                    md_separator = "|" + " --- |" * len(headers)
                    md_rows = []
                    for line in lines:
                        md_rows.append("| " + line.replace("\t", " | ") + " |")
                    table_md = "\n".join([md_header, md_separator] + md_rows)
                else:
                    table_md = "(таблица без заголовков)"
                
                chunk_text = (
                    f"Файл: {table['file']}\n"
                    f"Лист: {sheet_name}\n\n"
                    f"{table_md}\n"
                )
                result_chunks.append(chunk_text)

            elif split_mode == 'rows':
                total_lines = len(lines)
                
                if total_lines == 0:
                    if headers:
                        md_header = "| " + " | ".join(headers) + " |"
                        md_separator = "|" + " --- |" * len(headers)
                        table_md = "\n".join([md_header, md_separator])
                    else:
                        table_md = "(пустая таблица)"
                    chunk_text = (
                        f"Файл: {table['file']}\n"
                        f"Лист: {sheet_name} (Пустой)\n\n"
                        f"{table_md}\n"
                    )
                    result_chunks.append(chunk_text)
                    continue

                for i in range(0, total_lines, chunk_size):
                    chunk_lines = lines[i : i + chunk_size]
                    start_idx = i + 1
                    end_idx = i + len(chunk_lines)
                    
                    if headers:
                        md_header = "| " + " | ".join(headers) + " |"
                        md_separator = "|" + " --- |" * len(headers)
                        md_rows = []
                        for line in chunk_lines:
                            md_rows.append("| " + line.replace("\t", " | ") + " |")
                        table_md = "\n".join([md_header, md_separator] + md_rows)
                    else:
                        table_md = "(таблица без заголовков)"
                    
                    chunk_text = (
                        f"Файл: {table['file']}\n"
                        f"Лист: {sheet_name} (Строки {start_idx}-{end_idx})\n\n"
                        f"{table_md}\n"
                    )
                    result_chunks.append(chunk_text)
            
            else:
                raise ValueError(f"Неизвестный режим split_mode: {split_mode}")

    return result_chunks


# ==========================================
# 1. Функция валидации структуры документа
# ==========================================

def validate_methodic_structure(doc_path: str) -> bool:
    """
    Проверяет, подходит ли документ по структуре.
    Критерии:
    1. Наличие заголовка, содержащего "Правила проверки отчета".
    2. Наличие ключевых слов, указывающих на списки разделов или документов.
    """
    doc = Document(doc_path)
    full_text = "\n".join([p.text for p in doc.paragraphs])
    
    # Проверка на наличие ключевого заголовка
    if "правила проверки отчета" not in full_text.lower():
        return False

    # Проверка на наличие подписей разделов (эвристика: ищем "Раздел X" или "Документы для")
    has_sections = bool(re.search(r"раздел\s+\d+", full_text.lower()))
    has_doc_list = "документы для анализа" in full_text.lower()

    return has_sections and has_doc_list


# === Вспомогательная функция ===
def clean_sheet_name(text: str, known_filenames: list) -> str:
    """Очищает строку от названий файлов, инструкций и стрелок, оставляя только Лист"""
    # ДОБАВЛЕНО \b вокруг предлогов и фраз
    text = re.sub(r"\b(проверяется из|извлечь из|файл|взять из|в|на)\b", "", text, flags=re.IGNORECASE)
    
    # Остальная часть функции без изменений...
    text = re.sub(r"[\w\-]+\.(xlsx|docx|pdf)", "", text, flags=re.IGNORECASE)
    text = text.replace('«', '').replace('»', '').replace('"', '').strip()
    
    for fn in known_filenames:
        fn_simple = fn.split('.')[0]
        if len(fn_simple) > 5:
            text = text.replace(fn_simple, "")
            
    return text.strip(" ,.->")

def get_real_filename(alias: str, file_map: Dict[str, str]) -> str:
    """
    Ищет наиболее подходящее имя файла из списка известных файлов (file_map).
    Пример: alias="Программа оптимизации" -> returns "Программа_оптимизации_ХГУ_2024_2026.docx"
    """
    alias_clean = alias.lower().strip().replace('_', ' ')
    
    # 1. Точное или частичное совпадение ключа
    for key, fname in file_map.items():
        if key in alias_clean:
            return fname
            
    # 2. Поиск по части названия файла
    for fname in file_map.values():
        fname_clean = fname.lower().replace('_', ' ')
        if alias_clean in fname_clean:
            return fname
            
    # 3. Если ничего не нашли, возвращаем как есть + расширение по умолчанию, если понятно из контекста
    return alias

def parse_methodic_document(docx_path: str) -> Tuple[List[Dict], str]:
    document = Document(docx_path)
    full_text = []
    
    # Словарь известных файлов: { "упрощенное имя": "полное_имя.расширение" }
    known_files = {}
    
    # Флаги состояний
    is_files_section = False
    is_rules_section = False
    
    all_sections_rules = []      # Итоговый список списков
    current_section_rules = []   # Буфер для текущего раздела
    current_section_seen = set()
    is_rules_started = False     # Флаг, что мы зашли в первый раздел
    rules_text_lines = []

    # Регулярки
    re_docx = re.compile(r"([\w\-\.\s]+\.docx)", re.IGNORECASE)
    re_xlsx = re.compile(r"([\w\-\.\s]+\.xlsx)", re.IGNORECASE)
    
    # 1. Сначала проходим по документу, чтобы собрать список файлов и найти начало правил
    for para in document.paragraphs:
        text = para.text.strip()
        if not text:
            continue
            
        full_text.append(text)

        # --- Блок сбора файлов ---
        if "документы для анализа" in text.lower():
            is_files_section = True
            continue
        
        # Если встретили заголовок следующего раздела, выходим из секции файлов
        if is_files_section and (text.lower().startswith("на выходе") or "правила проверки" in text.lower()):
            is_files_section = False

        if is_files_section:
            # Ищем файлы .docx и .xlsx
            found = re_docx.search(text) or re_xlsx.search(text)
            if found:
                full_name = found.group(1).strip()
                # Ключи для поиска: "программа оптимизации", "приложение 14" и т.д.
                # Берем имя файла без расширения и заменяем _ на пробел
                simple_name = full_name.rsplit('.', 1)[0].replace('_', ' ').lower()
                known_files[simple_name] = full_name
                # Добавляем частичные ключи (первые 2-3 слова)
                parts = simple_name.split()
                if len(parts) > 1:
                    known_files[" ".join(parts[:2])] = full_name
                    known_files[" ".join(parts[:3])] = full_name

        # --- Блок правил ---
        if "правила проверки отчета" in text.lower():
            is_rules_section = True
            rules_text_lines.append(text)
            continue
            
        if is_rules_section:
            rules_text_lines.append(text)
            
            # --- НОВЫЙ БЛОК: Отсечка нового раздела ---
            if re.match(r"^Раздел\s+\d+", text, re.IGNORECASE):
                if is_rules_started:
                    all_sections_rules.append(current_section_rules)
                current_section_rules = []
                current_section_seen = set() 
                is_rules_started = True
                continue 
            # ------------------------------------------
            
            # Пропускаем заголовки разделов самого отчета (Раздел 1, Раздел 2...)
            if re.match(r"^Раздел\s+\d+", text, re.IGNORECASE):
                continue
            
            # Ищем разделитель " – " или " - "
            if '–' in text:
                parts = text.split('–', 1)
            elif ' - ' in text:
                parts = text.split(' - ', 1)
            else:
                continue # Не похоже на правило
                
            param_name = parts[0].strip()
            instruction = parts[1].strip()

            # Пропускаем "не проверяется" / "вычислением" / "логикой"
            if any(x in instruction.lower() for x in ["не проверяется", "вычислением", "логикой"]):
                continue

            # === ЛОГИКА ПАРСИНГА ИСТОЧНИКОВ ===
            
            rule = {
                "kind": None,
                "filename": None,
                "title": None,
                "sheet": None,
                "section_num": None,
                "row_key": None,
                # "column": None
            }

            # 1. ПРОВЕРКА НА DOCX (Разделы, заголовки) 
            # Пример: "...из Программы оптимизации - р. 4.4. Расчет суммы..."
            docx_section_match = re.search(r"р\.\s*([\d\.]+)\.?\s*(.*)", instruction)
            
            if docx_section_match:
                rule["kind"] = "docx"
                rule["section_num"] = docx_section_match.group(1).strip().rstrip('.')
                rule["title"] = docx_section_match.group(2).strip()
                
                # Ищем имя файла в левой части инструкции (до " - р.")
                # Если явно не указано, ищем упоминание "программы"
                possible_filename_part = instruction.split('-')[0]
                if "програм" in possible_filename_part.lower():
                    rule["filename"] = get_real_filename("программа оптимизации", known_files)
                else:
                    # Пытаемся найти любое известное имя файла в строке
                    for k, v in known_files.items():
                        if k in instruction.lower():
                            rule["filename"] = v
                            break

            # 2. ПРОВЕРКА НА EXCEL / СЛОЖНЫЕ ССЫЛКИ [cite: 8, 17]
            # Пример: "Приложение 14 свод, файл «Приложение к КПО ХГУ 2024-2026», графа 1"
            else:
                # Ищем явное указание файла в кавычках: файл «...»
                file_quote_match = re.search(r"файл\s*[«\"]([^»\"]+)[»\"]", instruction)
                
                # Ищем графу
                col_match = re.search(r"(?:графа|столбец)\s*(\d+)", instruction, re.IGNORECASE)
                if col_match:
                    # rule["column"] = int(col_match.group(1))
                    rule["kind"] = "excel" # Если есть графа, скорее всего excel
                
                # Ищем строку (если есть)
                row_match = re.search(r"строка\s*[«\"]?([^»\";]+)[»\"]?", instruction, re.IGNORECASE)
                if row_match:
                    # Исключаем слово "строка" если оно попало в группу (хотя regex должен отсечь)
                    pass 
                
                # ОПРЕДЕЛЕНИЕ ИМЕНИ ФАЙЛА
                if file_quote_match:
                    # Если нашли файл в кавычках
                    fname_raw = file_quote_match.group(1)
                    # Пробуем найти его в известных файлах, чтобы получить расширение
                    real_name = get_real_filename(fname_raw, known_files)
                    
                    # Если get_real_filename вернул то же самое (не нашел match),
                    # добавляем расширение .docx или .xlsx вручную, если его нет
                    if real_name == fname_raw:
                        # Если в названии есть "КПО" или "Программа", и нет графы -> docx, иначе xlsx
                        if "программа" in real_name.lower():
                             real_name += ".docx" if not real_name.endswith(".docx") else ""
                             rule["kind"] = "docx"
                        else:
                             # По умолчанию для КПО с графами
                             real_name += ".xlsx" if not real_name.endswith(".xlsx") else ""
                             rule["kind"] = "excel"
                    
                    rule["filename"] = real_name

                # Если файла в кавычках нет, ищем по ключевым словам ("Приложение 14" и т.д.)
                elif not rule["filename"]:
                    instruction_clean = instruction.split('->')[0] # Берем первую часть до стрелок
                    real_name = get_real_filename(instruction_clean, known_files)
                    if real_name != instruction_clean: # Нашли совпадение
                        rule["filename"] = real_name
                        if real_name.endswith(".xlsx"):
                            rule["kind"] = "excel"
                        elif real_name.endswith(".docx"):
                            rule["kind"] = "docx"

                # ОПРЕДЕЛЕНИЕ ЛИСТА (SHEET)
                # Если это Excel, всё что не файл и не графа - скорее всего лист
                # Разбиваем инструкцию на сегменты по стрелочке
                segments = [s.strip() for s in re.split(r'->|,', instruction)]

                if rule["kind"] == "excel" or any(x in instruction.lower() for x in ["графа", "столбец", "лист"]):
                    rule["kind"] = "excel"
                    
                    # # 1. Поиск графы
                    # col_match = re.search(r"(?:графа|столбец)\s*(\d+)", instruction, re.IGNORECASE)
                    # if col_match:
                    #     rule["column"] = int(col_match.group(1))

                    # 2. Поиск Row Key (строка)
                    row_match = re.search(r"строка\s*[«\"]?([^»\",]+)[»\"]?", instruction, re.IGNORECASE)
                    if row_match:
                        rule["row_key"] = row_match.group(1).strip()

                    # 3. ЛОГИКА ОПРЕДЕЛЕНИЯ ЛИСТА (Sheet)
                    
                    # ИЗМЕНЕНИЕ: Определяем разделитель.
                    # Если есть стрелки, используем ТОЛЬКО их, чтобы запятые внутри названий строк (например "строка А, Б") не ломали логику.
                    if '->' in instruction:
                        segments = [s.strip() for s in instruction.split('->')]
                        using_arrows = True
                    else:
                        segments = [s.strip() for s in instruction.split(',')]
                        using_arrows = False

                    potential_sheets = []
                    
                    for seg in segments:
                        # 1. Если сегмент явно содержит расширение файла, это источник, а не лист -> пропускаем
                        if re.search(r"\.(xlsx|docx|pdf)", seg, re.IGNORECASE):
                            continue

                        # 2. ИЗМЕНЕНИЕ: Если мы делим по стрелкам, то сегменты "строка ..." или "графа ..." 
                        # являются функциональными блоками, а не листами. Пропускаем их целиком.
                        # Это решает проблему "строка Итого, от всех...", так как слово "строка" есть в сегменте.
                        if using_arrows and re.search(r"(строка|графа|столбец)", seg, re.IGNORECASE):
                            continue

                        # Очищаем сегмент от того, что уже нашли (файл и графу), чтобы остался только Лист
                        # (Этот блок нужен в основном для случая с запятыми, но не повредит и тут)
                        temp_seg = seg
                        
                        if file_quote_match:
                            temp_seg = temp_seg.replace(file_quote_match.group(0), "")
                        
                        # Удаляем упоминание графы (на случай смешанного форматирования)
                        temp_seg = re.sub(r"(?:графа|столбец)\s*\d+", "", temp_seg, flags=re.IGNORECASE)
                        
                        # Удаляем упоминание строки
                        temp_seg = re.sub(r"строка\s*[«\"]?[^»\",]+[»\"]?", "", temp_seg, flags=re.IGNORECASE)

                        # Очищаем от мусора
                        cleaned = clean_sheet_name(temp_seg, list(known_files.values()))
                        
                        if cleaned and len(cleaned) > 2:
                            potential_sheets.append(cleaned)
                    
                    if potential_sheets:
                        # ЛОГИКА ВЫБОРА:
                        if using_arrows:
                            # Если структура Файл -> Лист -> Графа, берем последний найденный кандидат
                            # (так как файл и строка/графа отсеялись выше)
                            rule["sheet"] = potential_sheets[-1]
                        else:
                            # Если перечисление через запятую (Лист, Файл, Графа), берем первый.
                            rule["sheet"] = potential_sheets[0]

            # Добавляем если нашли хоть что-то полезное
            # Вместо parsed_rules.append(rule)
            if rule["filename"] or rule["title"] or rule["sheet"]:
                # Преобразуем правило в неизменяемое представление для проверки уникальности
                rule_items = frozenset(rule.items())
                
                # Добавляем только если такого правила еще нет в текущем разделе
                if rule_items not in current_section_seen:
                    current_section_seen.add(rule_items)
                    current_section_rules.append(rule)

    # Добавляем последний раздел, если он не пустой
    if current_section_rules:
        all_sections_rules.append(current_section_rules)

    rules = []
    rule = ''
    first_section = False
    for line in rules_text_lines:
        if "раздел" in line.lower():
            if first_section:
                rules.append(rule)
            else:
                first_section = True
            rule = line + "\n"
        elif rule:
            rule += line + "\n"
    return all_sections_rules, rules

def simple_parse_methodic_document(docx_path: str):
    doc = Document(docx_path)
    methodic = ""
    for block in iter_block_items(doc):
        methodic += get_block_text(block) + "\n"
    return methodic


def extract_keys_from_sheet_text(sheet_text: str, text_word_count: int = 3) -> List[str]:
    """
    Извлекает ключи для поиска из текстового представления листа Excel.
    
    Логика:
    1. Если строка начинается с цифр (формат 1, 1.1, 1.1.1.), берется этот номер.
       - Убирает завершающую точку (например, "1." -> "1"), чтобы унифицировать ключи.
    2. Если цифр в начале нет, берутся первые `text_word_count` слов.
    
    Args:
        sheet_text: Содержимое листа одной строкой (разделенное \n).
        text_word_count: Количество слов для извлечения, если нет номера.
        
    Returns:
        Список строк-ключей (row_keys).
    """
    extracted_keys = []
    
    # Регулярка для поиска нумерации в начале строки.
    # ^ - начало строки
    # \d+ - одна или более цифр
    # (?:\.\d+)* - необязательные группы (.цифры), повторяющиеся 0 или более раз
    # \.? - необязательная точка в конце (чтобы поймать "1." или "1.1.")
    number_pattern = re.compile(r'^(\d+(?:\.\d+)*\.?)')
    
    if not sheet_text:
        return []

    lines = sheet_text.split('\n')
    
    for line in lines:
        clean_line = line.strip()
        if not clean_line:
            continue
            
        # 1. Проверяем наличие номера
        match = number_pattern.match(clean_line)
        
        if match:
            key = match.group(1)
            # Если ключ заканчивается точкой (и это не единственная цифра типа "1" без точки),
            # часто лучше эту точку убрать для чистоты поиска (чтобы "1." и "1" считались одним ключом).
            # Но если у вас в базе ключи хранятся с точкой, уберите .rstrip('.')
            if key.endswith('.'):
                key = key.rstrip('.')
            
            extracted_keys.append(key)
        else:
            if text_word_count != 0:
                # 2. Если номера нет, берем первые N слов
                words = clean_line.split()
                if words:
                    # Берем срез и склеиваем обратно пробелами
                    text_key = " ".join(words[:text_word_count])
                    extracted_keys.append(text_key)
                
    return extracted_keys


def _clean_json_text(s: str) -> str:
    # 1. Заменяем одинарные кавычки на двойные (только если это не внутри слова)
    s = re.sub(r"(?<!\\)'", '"', s)
    # 2. Убираем висячие запятые
    s = re.sub(r",\s*([\]\}])", r"\1", s)
    # 3. Убираем двойные скобки (частая ошибка LLM)
    s = s.replace("{{", "{").replace("}}", "}")
    return s

def extract_jsons_from_prompt(text: str) -> List[Any]:
    results = []
    i = 0
    n = len(text)
    while i < n:
        if text[i] not in '[{':
            i += 1
            continue
        
        start = i
        stack = []
        in_string = False
        escape = False
        
        for j in range(i, n):
            ch = text[j]
            if ch == '"' and not escape:
                in_string = not in_string
            elif not in_string:
                if ch in '[{':
                    stack.append(ch)
                elif ch in ']}':
                    if stack:
                        stack.pop()
                    if not stack:
                        candidate = text[start:j+1]
                        # Пробуем распарсить
                        try:
                            results.append(json.loads(candidate))
                        except:
                            try:
                                # Если не вышло, чистим и пробуем снова
                                cleaned = _clean_json_text(candidate)
                                results.append(json.loads(cleaned))
                            except:
                                pass
                        i = j # Передвигаем указатель
                        break
            
            if ch == '\\': escape = not escape
            else: escape = False
        i += 1
    return results


# Редакт отчета
YELLOW_FILL = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

def _parse_coordinate_string(coord: str) -> Tuple[str, str]:
    """
    Разбить координату вида "'Столбец1', 'Строка1'" или "Столбец1, Строка1" -> (col_id, row_id)
    Обрезает кавычки и пробелы.
    """
    if not coord:
        return ("", "")
    # split by comma, but только по первой запятой (на случай, если в названии есть запятая)
    parts = [p.strip().strip("'\"") for p in coord.split(",", 1)]
    if len(parts) == 1:
        return (parts[0], "")
    return (parts[0], parts[1])

def _find_column_by_header(ws, headers: List[str], col_query: str) -> Optional[int]:
    """
    Попытаться сопоставить col_query с одним из headers.
    Возвращает 1-based индекс столбца в листе (целевой физический столбец).
    Поддерживает:
      - точное совпадение (strip, lower)
      - подстроковое совпадение (в обе стороны)
      - если col_query — число -> вернуть этот столбец по номеру
    """
    if not col_query:
        return None
    s = str(col_query).strip()
    # если указали цифру
    digits = re.findall(r"\d+", s)
    if digits and s.isdigit():
        n = int(s)
        if 1 <= n <= len(headers):
            return n
    s_low = s.lower()
    # exact / contains matching
    # ищем наиболее короткий distance: лучший первый exact, затем contains
    for i, h in enumerate(headers, start=1):
        if h and h.strip().lower() == s_low:
            return i
    for i, h in enumerate(headers, start=1):
        if h and s_low in h.strip().lower():
            return i
    for i, h in enumerate(headers, start=1):
        if h and h.strip().lower() in s_low:
            return i
    return None

def _find_row_by_identifier(ws, data_start_row: int, data_end_row: int, row_query: str) -> Optional[int]:
    """
    Найти строку по идентификатору:
     - если row_query — цифровая строка -> воспринимаем как абсолютный номер строки листа
     - иначе ищем в колонке индексов (первый столбец таблицы, т.е. колонка 1), сравнивая format_cell_value
     - если не нашли, ищем по вхождению строки в любую ячейку строки (приблизительный поиск)
    Возвращает 1-based row номер листа.
    """
    if not row_query:
        return None
    s = str(row_query).strip()
    # число -> абсолютная строка
    if re.fullmatch(r"\d+", s):
        rnum = int(s)
        if 1 <= rnum <= ws.max_row:
            return rnum

    # 1) поиск в первой колонке таблицы (index column) между data_start_row и data_end_row
    for r in range(data_start_row, data_end_row + 1):
        v = format_cell_value(ws.cell(row=r, column=1).value)
        if v is None:
            continue
        if v.strip().lower() == s.lower():
            return r
        # иногда в index колонке содержится "1." или "1 = ..." -> сравним только цифры/начало
        if v.strip().lower().startswith(s.lower()):
            return r

    # 2) поиск по вхождению во всех ячейках строки (более дорого) — возьмём первое совпадение
    for r in range(data_start_row, data_end_row + 1):
        for c in range(1, ws.max_column + 1):
            v = format_cell_value(ws.cell(row=r, column=c).value)
            if v and s.lower() in v.lower():
                return r

    return None


def annotate_excel_with_errors(
    input_xlsx_path: str,
    # Вход: Список кортежей (СловарьОшибок, ИндексЛиста)
    errors_collection: List[Tuple[Dict, int]], 
    errors_path: Optional[str] = None,
    fixed_path: Optional[str] = None
) -> Dict:
    
    # 1. Загружаем ДВЕ независимые копии книги
    wb_report = load_workbook(input_xlsx_path)
    wb_fix = load_workbook(input_xlsx_path)
    
    # Преобразуем список задач в удобный словарь: {index_листа: данные_ошибок}
    # Это позволит быстро проверять, нужно ли обрабатывать лист
    tasks_map = {idx: err_data for err_data, idx in errors_collection}
    
    results = []

    # Проходим по ВСЕМ листам книги
    for i, sheet_name in enumerate(wb_report.sheetnames):
        # Если для этого индекса листа нет задач в tasks_map, пропускаем его
        if i not in tasks_map:
            continue
        
        # Берем данные ошибок для текущего листа
        current_errors_json = tasks_map[i]

        # Получаем объекты листов
        ws = wb_report[sheet_name]
        ws_fix = wb_fix[sheet_name]

        # --- Логика определения границ (используем ws из отчета) ---
        try:
            header_end = detect_header_rows_with_fallback(ws, max_scan_rows=50, data_ratio_threshold=0.5)
        except Exception:
            header_end = None

        if header_end is None:
            header_end = 0
            data_start = 1
        else:
            data_start = header_end + 1

        raw_headers = []
        for r in range(1, header_end + 1):
            raw_headers.append([format_cell_value(ws.cell(row=r, column=c).value) for c in range(1, ws.max_column + 1)])
        
        try:
            header_rows, index_row, data_start_detected = detect_excel_headers(ws)
            if index_row is None:
                index_row = None
            else:
                index_row = [format_cell_value(v) for v in index_row]
            data_start = data_start_detected
        except Exception:
            header_rows = raw_headers
            if header_rows:
                num_cols = sum(1 for v in header_rows[0] if v not in (None, "", " "))
                if num_cols == 0:
                    num_cols = ws.max_column
            else:
                num_cols = ws.max_column
            index_row = [str(k+1) for k in range(num_cols)]

        try:
            headers = build_final_headers(header_rows, index_row)
        except Exception:
            headers = []
            for c in range(1, ws.max_column + 1):
                v = format_cell_value(ws.cell(row=1, column=c).value)
                headers.append("" if v is None else v)

        data_end = data_start
        for r in range(data_start, ws.max_row + 1):
            any_nonempty = any(format_cell_value(ws.cell(row=r, column=c).value) not in (None, "") for c in range(1, len(headers) + 1))
            if any_nonempty:
                data_end = r
        if data_end < data_start:
            data_end = data_start

        # --- Нормализация списка ошибок (подготовка данных) ---
        # Работаем с current_errors_json, который мы достали из tasks_map
        if isinstance(current_errors_json, dict):
            errors_list = current_errors_json.get("errors", [])
        elif isinstance(current_errors_json, list) and any(isinstance(current_errors_json[k], list) for k in range(len(current_errors_json))):
            errors_list = sum([[item] if isinstance(item, dict) else item for item in current_errors_json], [])
        else:
            errors_list = current_errors_json
            
        # --- Обработка конкретных ошибок на листе ---
        for err in errors_list:
            # coord_raw = err.get("coordinates", "")
            col_q = err.get("column", "")
            row_q = err.get("row", "")
            comment_text = err.get("comment", "")
            right_value = err.get("right_value", None) 
            
            # col_q, row_q = _parse_coordinate_string(coord_raw)

            found = False
            found_col = None
            found_row = None

            col_idx = _find_column_by_header(ws, headers, col_q)
            row_idx = _find_row_by_identifier(ws, data_start, data_end, row_q)

            if col_idx is None:
                m = re.fullmatch(r"([A-Za-z]+)", str(col_q).strip())
                if m:
                    letters = m.group(1).upper()
                    idx = 0
                    for ch in letters:
                        idx = idx * 26 + (ord(ch) - ord('A') + 1)
                    if 1 <= idx <= ws.max_column:
                        col_idx = idx
                else:
                    digits = re.findall(r"\d+", str(col_q))
                    if digits:
                        n = int(digits[0])
                        if 1 <= n <= ws.max_column:
                            col_idx = n

            if col_idx and row_idx:
                found = True
                found_col = col_idx
                found_row = row_idx
            else:
                # Fallback поиск по содержимому
                if col_q and row_q:
                    s_col = str(col_q).strip().lower()
                    s_row = str(row_q).strip().lower()
                    for r in range(data_start, data_end + 1):
                        row_matches = False
                        for c in range(1, ws.max_column + 1):
                            v = format_cell_value(ws.cell(row=r, column=c).value)
                            if v and s_row in v.lower():
                                row_matches = True
                                break
                        if not row_matches:
                            continue
                        for c in range(1, len(headers) + 1):
                            h = headers[c-1] if c-1 < len(headers) else ""
                            if h and s_col in h.lower():
                                found = True
                                found_col = c
                                found_row = r
                                break
                        if found:
                            break

            if found and found_col and found_row:
                # -------------------------------
                # ДЕЙСТВИЕ 1: РЕДАКТИРОВАНИЕ ОТЧЕТА (wb_report)
                # -------------------------------
                target_cell = ws.cell(row=found_row, column=found_col)
                # Используем глобальную переменную YELLOW_FILL или определяем её
                target_cell.fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

                table_right_edge = max(len(headers), found_col)
                comment_col = None
                for c in range(table_right_edge + 1, ws.max_column + 2): # +2 запас
                    v = format_cell_value(ws.cell(row=found_row, column=c).value)
                    if v in (None, ""):
                        comment_col = c
                        break
                
                ws.cell(row=found_row, column=comment_col).value = comment_text
                
                try:
                    target_cell.comment = Comment(text=comment_text, author="")
                except Exception:
                    pass

                # -------------------------------
                # ДЕЙСТВИЕ 2: ИСПРАВЛЕНИЕ ЗНАЧЕНИЯ (wb_fix)
                # -------------------------------
                if right_value is not None:
                    ws_fix.cell(row=found_row, column=found_col).value = right_value

                results.append({
                    # "input_coordinates": coord_raw,
                    "column": col_q,
                    "row": row_q,
                    "sheet_index": i, # Добавляем индекс листа в отчет
                    "sheet_name": sheet_name,
                    "found": True,
                    "row": found_row,
                    "col": found_col,
                    "fixed": True if right_value is not None else False
                })
            else:
                results.append({
                    # "input_coordinates": coord_raw,
                    "column": col_q,
                    "row": row_q,
                    "sheet_index": i,
                    "sheet_name": sheet_name,
                    "found": False,
                    "reason": "Не удалось сопоставить координату"
                })

    # Сохранение файлов
    if not errors_path:
        if input_xlsx_path.lower().endswith(".xlsx"):
            errors_path = input_xlsx_path[:-5] + "_errors.xlsx"
    wb_report.save(errors_path)

    if not fixed_path:
        if input_xlsx_path.lower().endswith(".xlsx"):
            fixed_path = input_xlsx_path[:-5] + "_fixed.xlsx"
    wb_fix.save(fixed_path)

    return {
        "report_path": errors_path, 
        "fixed_path": fixed_path, 
        "results": results
    }
