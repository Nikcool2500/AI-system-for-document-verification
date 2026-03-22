from pathlib import Path
from typing import List
from app.parsers import *
from app.load_db import *
from app.bootstrap import llm, generate
from app.prompts import *
import time

import os
import re

def is_subset_match(name1, name2):
    """
    Проверяет, содержатся ли ключевые слова одного имени в другом.
    """
    def get_keywords(name):
        base = os.path.splitext(name)[0].lower()
        # Убираем предлоги и оставляем только значимые слова (не короче 2 букв)
        words = re.findall(r'\b[a-zа-я]{2,}\b', base)
        stop_words = {'к', 'для', 'приложение', 'приложения'}  # Добавляем сюда все варианты
        return set([w for w in words if w not in stop_words])
    
    set1 = get_keywords(name1)
    set2 = get_keywords(name2)
    
    # Одно множество является подмножеством другого?
    return set1.issubset(set2) or set2.issubset(set1)


def check_report(method_paths: Path,
                 report_path: Path,
                 attachments_dir: Path,
                 output_dir: Path,
                 task_id: str):
    """
    1) распарсить методички (docx -> текст/чанки)
    2) распарсить приложения (xlsx -> lines tables)
    3) распарсить сам отчёт (xlsx -> df / таблицы)
    4) построить RAG / индекс (если нужно)
    5) сформировать список проверок и выполнить их
    6) сохранить:
        - output_dir/errors.xlsx  (файл с ошибками)
        - output_dir/fixed.xlsx   (исправленный отчет)
    """
    start = time.time()

    parsed_docx = {}
    parsed_excel = {}

    OTHER = attachments_dir
    METHODICS = method_paths
    TO_CHECK = report_path
    for file_path in OTHER.iterdir():
        if file_path.is_file() and file_path.suffix.lower() in ['.docx', '.doc']:
            parsed_docx[file_path.name] = parse_docx_into_sections(str(file_path))
            continue

        elif file_path.is_file() and file_path.suffix.lower() == '.xlsx':
            parsed_excel[file_path.name] = parse_excel_to_tsv(str(file_path))
        
    docs = list(parsed_excel.keys()) + list(parsed_docx.keys())
    rag, docx_maps, excel_map, excel_table_map = build_index_from_parsed(parsed_docx, parsed_excel)
    print("LOG: index was built")
    full_methodics = []
    sources = []
    rules_str = []
    sources_for_methodics = []
    print("LOG: methodology parsing")
    file_path = TO_CHECK
    if file_path.suffix.lower() == '.xlsx':
        sheets = process_and_split_excel(file_path, split_mode='sheet')

    METHODICS = Path(METHODICS)
    for file_path in METHODICS.iterdir():
        if file_path.is_file() and file_path.suffix.lower() == '.docx':
            if validate_methodic_structure(str(file_path)):
                print("Документ подошел по структуре")
                _sources, _rules = parse_methodic_document(str(file_path))
                sources += _sources
                rules_str += _rules
            else:
                print("Документ НЕ подошел по структуре")
                # Название должно быть "...для таблиц(ы) X отчета..."
                pattern = r'для таблиц[ы]?\s+(\d+)\s+отчета'
                match = re.search(pattern, file_path.name, re.IGNORECASE)
                if match:
                    index_of_sheet = int(match.group(1)) - 1
                    methodic = simple_parse_methodic_document(str(file_path))
                    full_methodics.append(str(match) + methodic)
                    sheet = sheets[index_of_sheet]
                    search_prompt = get_search_prompt(methodic, docs, sheet)
                    print("Поиск источников с помощью ллм...")
                    response = generate(llm, search_prompt)
                    # response = ''
                    sources_for_methodics += extract_jsons_from_prompt(response)

    # Функция поиска по спаршенным JSON и составления источников
    def search_for_source(queries: str, docs: List[str]):
        queries = sum([[item] if isinstance(item, dict) else item for item in queries], [])
        # print(queries[:100])
        queries.sort(key=lambda x: x.get('filename', -1))
        sources = []
        used_prefix = set()
        for json in queries:
            # print("json['filename']:", json['filename'])
            is_in_docs = False
            for doc in docs:
                if is_subset_match(json['filename'], doc):
                    json['filename'] = doc
                    is_in_docs = True
                    # print(doc)
                    break
            # print(is_in_docs)
            if (json.get('kind') in 'xlsxexcel' and not json.get('sheet') and not json.get('row_key')) or not is_in_docs: # Заменить на правильный filename
                continue

            try:
                results = search(json, rag, docx_maps, excel_map, excel_table_map, top_k=10 if json['row_key'] else 3)
            except Exception as e:
                print("Exception:", e)
                continue

            if results["status"] == "not_found":
                continue

            if "found_by_vector" in results["reason"]:
                results = results["items"]
            else:
                results = [results["items"][0]]

            for result in results:
                meta = result["meta"]
                if meta['source'] in "docx":
                    text = '\n'.join([meta["file"], meta["section_num"] + meta["section_title"], result["text"]])
                    sources.append(text)
                else:
                    if 'headers' in meta.keys():
                        headers = '| ' + ' | '.join(meta['headers']) + ' |\n|' + ' --- |' * len(meta['headers'])
                    else:
                        headers = ""

                    prefix = '\n'.join([meta["file"], meta["sheet"], headers])
                    if prefix not in used_prefix:
                            used_prefix.add(prefix)
                    else:
                        prefix = ""
                    
                    text = prefix + '\n| ' + result["text"].replace('\t', " | ") + " |"
                    sources.append(text)
        return sources
    print("LOG: start checking")
    NUM_OF_ROWS = 2
    file_path = TO_CHECK
    if file_path.suffix.lower() == '.xlsx':
        sheets_to_check = process_and_split_excel(file_path, split_mode='rows', chunk_size=NUM_OF_ROWS)

    all_sources = sources + sources_for_methodics
    rules_and_methodics = rules_str + sorted(full_methodics)
    all_errors = []
    print(f"Всего правил: {len(rules_and_methodics)}")
    print(f"Всего листов: {len(sheets_to_check)}")
    for i, rule_or_methodic in enumerate(rules_and_methodics):
        pattern = r"Раздел (\d+), столбцы:"
        section = re.search(pattern, rule_or_methodic)
        if section:
            section = int(section.group(1))
            for ii, sheet in enumerate(sheets_to_check):
                index_of_sheet = re.search(r"Лист:\s*(\d+)", sheet)
                if not index_of_sheet or index_of_sheet and int(index_of_sheet.group(1)) != section:
                    continue
                
                print(f"Итерация {i}.{ii}")
                keys_str = extract_keys_from_sheet_text(sheet, 0)
                _sources = all_sources[i]
                for j in range(len(_sources)):
                    if _sources[j]['kind'] in 'xlsxexcel':
                        if _sources[j]['row_key']:
                            _sources[j]['row_key'] += ' ' + ' '.join(keys_str)
                        else:
                            _sources[j]['row_key'] = ' '.join(keys_str)
                _sources = search_for_source(_sources, docs)
                prompt = get_checking_prompt(rule_or_methodic, _sources, sheet)
                response = generate(llm, prompt, max_tokens=32768, top_p=0.9, top_k=30)
                # response = ''
                all_errors += extract_jsons_from_prompt(response)
        else:
            section = rule_or_methodic[0]
            for sheet in sheets_to_check:
                index_of_sheet = re.search(r"Индекс листа:\s*(\d+)", sheet)
                if not index_of_sheet or index_of_sheet and int(match.group(1)) != section - 1:
                    continue
                sources = all_sources[i]
                prompt = get_checking_prompt(rule_or_methodic, sources, sheet)
                response = generate(llm, prompt, max_tokens=32768, top_p=0.9, top_k=30)
                all_errors += extract_jsons_from_prompt(response)
    print("LOG: marking errors")
    final_errors = []
    errors_path = Path(output_dir) / "errors.xlsx"
    fixed_path = Path(output_dir) / "fixed.xlsx"
    file_path = TO_CHECK
    if file_path.suffix.lower() == '.xlsx':
        [final_errors.append((error, i)) for i, error in enumerate(all_errors)]
        print(final_errors)
        out = annotate_excel_with_errors(str(file_path), final_errors, errors_path=str(errors_path), fixed_path=str(fixed_path))
    print("Done!")
    end = time.time()
    elapsed = end - start
    hours = int(elapsed // 3600)
    minutes = int((elapsed % 3600) // 60)
    seconds = int(elapsed % 60)
    print(f"Время выполнения: {hours:02d}:{minutes:02d}:{seconds:02d}")
    return out
