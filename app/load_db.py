# Загрузка файлов в бд
import re
from typing import List, Dict, Any, Optional, Tuple
import faiss
import numpy as np
from langchain_experimental.text_splitter import SemanticChunker
import os
import unicodedata
import fnmatch
try:
    from rapidfuzz import fuzz
    _HAS_RAPIDFUZZ = True
except Exception:
    _HAS_RAPIDFUZZ = False
from app.bootstrap import sentence_transformer
# --------------------------------------------------------------------------
# Simple RAG builder (embeddings + FAISS) — хранит тексты и метаданные
# --------------------------------------------------------------------------
class RAGIndex:
    def __init__(self):
        self.embedder = sentence_transformer
        self.dim = self.embedder.get_sentence_embedding_dimension()
        self.index = None
        self.texts: List[str] = []
        self.metadatas: List[Dict[str, Any]] = []

    def build(self, passages: List[str], metadatas: List[Dict[str, Any]]):
        assert len(passages) == len(metadatas)
        self.texts = passages
        self.metadatas = metadatas
        embs = self.embedder.encode(passages, convert_to_numpy=True, normalize_embeddings=True, show_progress_bar=True)
        # IP with normalized vectors == cosine similarity
        self.index = faiss.IndexFlatIP(self.dim)
        self.index.add(embs.astype(np.float32))

    def retrieve(self, query: str, top_k: int = 5) -> List[Dict[str, Any]]:
        """
        Возвращает список словарей {"text","meta","score"}.
        score - косинусная близость (float).
        """
        if self.index is None or len(self.texts) == 0:
            return []
        q_emb = self.embedder.encode([query], convert_to_numpy=True, normalize_embeddings=True)
        D, I = self.index.search(q_emb.astype(np.float32), top_k)
        results = []
        for rank_idx, idx in enumerate(I[0]):
            if idx < 0 or idx >= len(self.texts):
                continue
            score = float(D[0][rank_idx])  # similarity (IP on normalized vectors)
            results.append({
                "text": self.texts[idx],
                "meta": self.metadatas[idx],
                "score": score
            })
        return results


def rerank_candidates_by_query(rag: RAGIndex, candidates: List[Dict], query: str,
                               exact_idxs: Optional[set] = None, exact_boost: float = 0.25) -> List[Dict]:
    """
    Пересчитывает cosine similarity между query и candidate['text'].
    exact_idxs — индексы (positions in rag.texts) которые являются 'точными' совпадениями; им будет добавлен boost.
    Возвращает кандидаты, отсортированные по итоговому score (больше = лучше) со вставленным полем 'score'.
    """
    if not candidates:
        return []

    texts = [c["text"] for c in candidates]
    idxs = [rag.texts.index(t) if t in rag.texts else None for t in texts]
    # compute embeddings for query and texts
    q_emb = rag.embedder.encode([query], convert_to_numpy=True, normalize_embeddings=True)
    t_embs = rag.embedder.encode(texts, convert_to_numpy=True, normalize_embeddings=True)
    # cosine similarity (dot product since normalized)
    sims = (t_embs * q_emb).sum(axis=1)
    results = []
    for i, c in enumerate(candidates):
        base_score = float(sims[i])
        idx = idxs[i]
        boost = exact_boost if (exact_idxs and idx in exact_idxs) else 0.0
        final_score = base_score + boost
        entry = c.copy()
        entry["score"] = float(final_score)
        results.append(entry)
    # sort desc
    results_sorted = sorted(results, key=lambda x: x["score"], reverse=True)
    return results_sorted

def normalize_name(s: Optional[str]) -> str:
    """Lowercase, strip extension, remove diacritics, collapse spaces."""
    if not s:
        return ""
    s = str(s).lower().strip()
    # remove extension
    s = os.path.splitext(s)[0]
    # normalize unicode
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    # collapse whitespace
    s = re.sub(r'\s+', ' ', s)
    return s


def normalize_text(s: Optional[str]) -> str:
    if not s:
        return ""
    s = str(s).lower().strip()
    s = os.path.splitext(s)[0]
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = re.sub(r'\s+', ' ', s)
    return s


# --------------------------------------------------------------------------
# Build passages from parsed docx & excel structures
# Input formats (as in твоём сообщении):
#   parsed_docx: dict filename -> list of sections (each section is dict with keys 'num','title','text',...)
#   parsed_excel: dict filename -> dict sheet_name -> list of tables (each table has 'lines' list and metadata)
# --------------------------------------------------------------------------
def build_index_from_parsed(parsed_docx: Dict[str, List[Dict]],
                            parsed_excel: Dict[str, Dict[str, List[Dict]]],
                            semantic_chunker=None) -> Tuple[RAGIndex, Dict, Dict]:
    """
    Построение RAG индекса. Если semantic_chunker передан (объект с методом split_text или split),
    то используется он для чанкинга секций docx; иначе используется RecursiveCharacterTextSplitter.
    Возвращает (rag, docx_maps, excel_map)
    """
    passages = []
    metas = []
    docx_exact_map = {}
    docx_title_map = {}
    excel_exact_map = {}

    # подготовить splitter fallback
    from langchain_text_splitters import RecursiveCharacterTextSplitter
    fallback_splitter = RecursiveCharacterTextSplitter(
        chunk_size=800, chunk_overlap=100,
        length_function=len,
        separators=["\n## ", "\n### ", "\n#### ", "\n\n", "\n", ". ", "! ", "? "]
    )

    # ---- process docx sections (semantic chunking if available) ----
    for fname, sections in parsed_docx.items():
        for sec in sections:
            sec_text = sec.get("text", "") or ""
            # выбираем метод чанкинга
            if semantic_chunker is not None and hasattr(semantic_chunker, "split_text"):
                try:
                    chunks = semantic_chunker.split_text(sec_text)
                except Exception:
                    # если интерфейс другой - пробуем split
                    chunks = semantic_chunker.split(sec_text) if hasattr(semantic_chunker, "split") else fallback_splitter.split_text(sec_text)
            elif semantic_chunker is not None and hasattr(semantic_chunker, "split"):
                chunks = semantic_chunker.split(sec_text)
            else:
                chunks = fallback_splitter.split_text(sec_text)

            for i, ch in enumerate(chunks):
                meta = {
                    "source": "docx",
                    "file": fname,
                    "section_num": sec.get("num"),
                    "section_title": sec.get("title"),
                    "section_start_par_idx": sec.get("start_par_idx"),
                    "chunk_index": i
                }
                metas.append(meta)
                passages.append(ch)
                idx = len(passages) - 1
                num = sec.get("num")
                if num:
                    docx_exact_map.setdefault(num, []).append(idx)
                title = (sec.get("title") or "").strip().lower()
                if title:
                    docx_title_map.setdefault(title, []).append(idx)

    excel_table_map = {}  # (filename, sheet) -> list of passage idxs (для возврата всей таблицы)
    # ---- process excel rows (как раньше) ----
    for fname, sheets in parsed_excel.items():
        for sheet_name, tables in sheets.items():
            for tbl in tables:
                lines = tbl.get("lines", [])
                headers = tbl.get("headers", [])
                table_id = tbl.get("table_id") or sheet_name
                start_row_idx = tbl.get("start_row_idx", 0)
                # Precompute indices list for this table
                table_idx_list = []
                for local_row_idx, line in enumerate(lines):
                    row_text = str(line)
                    m = re.match(r'^\s*([0-9]+(?:\.[0-9]+)*)\.?(?=\s|\t|$)', row_text)
                    row_prefix = m.group(1) if m else None
                    meta = {
                        "source": "excel",
                        "file": fname,
                        "file_norm": normalize_name(fname),
                        "sheet": sheet_name,
                        "sheet_norm": normalize_name(sheet_name),
                        "table_id": table_id,
                        "headers": headers,
                        "row_idx_in_table": local_row_idx,
                        "row_prefix": row_prefix,
                        "start_row_idx": start_row_idx
                    }

                    metas.append(meta)
                    passages.append(row_text)
                    idx = len(passages) - 1
                    table_idx_list.append(idx)
                    if row_prefix:
                        excel_exact_map.setdefault((fname, sheet_name, row_prefix), []).append(idx)
                        excel_exact_map.setdefault((sheet_name, row_prefix), []).append(idx)
                # store mapping for whole table
                excel_table_map[(fname, sheet_name)] = table_idx_list


    # ---- build RAG index ----
    rag = RAGIndex()
    rag.build(passages, metas)
    return rag, {"num_map": docx_exact_map, "title_map": docx_title_map}, excel_exact_map, excel_table_map

# Функции поиска
# --- row prefix helpers ---
def normalize_row_prefix(s: Optional[str]) -> str:
    """Нормализуем префикс строки: убираем пробелы, точку в конце, нормализуем unicode."""
    if s is None:
        return ""
    s = str(s).strip()
    # remove trailing dot if any: "1.1.2." -> "1.1.2"
    if s.endswith('.'):
        s = s[:-1]
    # collapse spaces
    s = re.sub(r'\s+', '', s)
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return s

def is_row_prefix_exact(meta_prefix: Optional[str], query: str) -> bool:
    """
    Строгое сравнение: несколько уровней:
      1) прямое равенство (строка == query)
      2) нормализованное равенство (normalize_row_prefix)
      3) числовой эквивалент: сравниваем элементы разделённые '.' (удаляем пустые)
    """
    if meta_prefix is None:
        return False
    if str(meta_prefix) == str(query):
        return True
    if normalize_row_prefix(meta_prefix) == normalize_row_prefix(query):
        return True
    # numeric token compare: '01' == '1'
    a_tokens = [t.lstrip('0') or '0' for t in re.split(r'\.', str(meta_prefix)) if t != ""]
    b_tokens = [t.lstrip('0') or '0' for t in re.split(r'\.', str(query)) if t != ""]
    return a_tokens == b_tokens

def find_exact_triple_variants(excel_map: Dict, file: str, sheet: str, row_key: str) -> List[int]:
    """
    Ищем полноценный triple key в excel_map с нормализациями:
      - direct (file,sheet,row_key)
      - normalized strings
      - keys where normalize_row_prefix(key_row) == normalize_row_prefix(row_key)
    Возвращаем список индексов (может быть несколько).
    """
    results = []
    # 1) direct
    t = (file, sheet, row_key)
    if t in excel_map:
        results.extend(excel_map[t])
    # 2) normalized traverse
    n_file = normalize_text(file)
    n_sheet = normalize_text(sheet)
    n_row = normalize_row_prefix(row_key)
    for k, idxs in excel_map.items():
        if len(k) != 3:
            continue
        kf, ks, kr = k
        if normalize_text(kf) == n_file and normalize_text(ks) == n_sheet and normalize_row_prefix(kr) == n_row:
            results.extend(idxs)
    return results

# Функции поиска
def best_sheet_match(rag: RAGIndex, sheet_query: str, filename: Optional[str] = None,
                     excel_table_map: Optional[Dict] = None, top_n: int = 10,
                     threshold: float = 0.35) -> Tuple[Optional[str], float, Optional[Tuple[str,str]]]:
    """
    Ищет лучший sheet_name. Возвращает (best_sheet_name, score, best_key=(file,sheet)).
    - Если wildcard/underscore в запросе и fnmatch совпадает — даём очень высокий score.
    - Иначе используем rapidfuzz.partial_ratio (если доступен) + token overlap + partial substring.
    """
    if not sheet_query:
        return None, 0.0, None

    q_raw = sheet_query.strip()
    # prepare wildcard pattern: treat '_' as '*' and trim
    q_pattern = q_raw.replace('_', '*')
    q_norm_for_match = normalize_text(q_pattern)

    # collect candidates: if filename specified, prefer sheets from that file
    candidates = {}
    if filename and excel_table_map:
        for (f, s) in excel_table_map.keys():
            if normalize_text(f) == normalize_text(filename):
                candidates[(f, s)] = s
    if not candidates:
        for m in rag.metadatas:
            if m.get("source") != "excel":
                continue
            key = (m.get("file"), m.get("sheet"))
            candidates[key] = m.get("sheet")

    best_key = None
    best_sheet = None
    best_score = 0.0

    for key, sheet_name in candidates.items():
        s_norm = normalize_text(sheet_name)

        # 1) pattern match (fnmatch) -> very high score
        try:
            if fnmatch.fnmatch(s_norm, q_norm_for_match):
                score = 0.95
                if score > best_score:
                    best_score = score
                    best_key = key
                    best_sheet = sheet_name
                continue
        except Exception:
            pass

        # 2) fuzzy via rapidfuzz
        score = 0.0
        if _HAS_RAPIDFUZZ:
            try:
                score = fuzz.partial_ratio(normalize_text(q_raw), s_norm) / 100.0
            except Exception:
                score = 0.0

        # 3) fallback combination
        # token overlap
        a_tokens = set(s_norm.split())
        b_tokens = set(normalize_text(q_raw).split())
        to = len(a_tokens & b_tokens) / max(1, len(b_tokens)) if b_tokens else 0.0

        # partial substring
        ps = 0.0
        if normalize_text(q_raw) in s_norm:
            ps = 1.0
        else:
            words = normalize_text(q_raw).split()
            best_sub = 0.0
            for L in range(len(words), 0, -1):
                for i in range(0, len(words)-L+1):
                    part = " ".join(words[i:i+L])
                    if part and part in s_norm:
                        score_p = len(part) / max(1, len(normalize_text(q_raw)))
                        if score_p > best_sub:
                            best_sub = score_p
            ps = best_sub

        combined = max(score, 0.6 * to + 0.4 * ps)

        if combined > best_score:
            best_score = combined
            best_key = key
            best_sheet = sheet_name

    if best_score >= threshold:
        return best_sheet, float(best_score), best_key
    return None, float(best_score), None



def sheet_matches(sheet_meta: Optional[str], sheet_query: Optional[str], fuzzy_threshold: float = 0.45) -> bool:
    """
    Гибкое сравнение имен листа.
    - '_' в запросе трактуем как wildcard -> заменяем на '*'.
    - сначала пробуем fnmatch (жёсткий и быстрый): если true -> считаем совпадением.
    - иначе используем rapidfuzz.partial_ratio (если доступен) или token_overlap + partial_substring.
    Возвращает True если достаточно схоже.
    """
    if not sheet_query:
        return True
    if not sheet_meta:
        return False

    meta = normalize_text(sheet_meta)
    q = sheet_query.strip()

    # treat '_' as wildcard and also '...' endings
    q_for_match = q
    if '_' in q_for_match:
        q_for_match = q_for_match.replace('_', '*')
    # if user ended with '_' but didn't include wildcard, allow startswith
    if q_for_match.endswith('_') and '*' not in q_for_match:
        q_for_match = q_for_match[:-1] + '*'
    # if user provided partial ending like '202_' we convert to wildcard pattern
    # normalize pattern for fnmatch
    q_pattern = normalize_text(q_for_match)

    # 1) fnmatch (fast, exact on pattern)
    try:
        if fnmatch.fnmatch(meta, q_pattern):
            return True
    except Exception:
        pass

    # 2) fuzzy scoring
    q_norm = normalize_text(q)
    s_norm = meta

    # rapidfuzz if available
    if _HAS_RAPIDFUZZ:
        try:
            score = fuzz.partial_ratio(q_norm, s_norm) / 100.0
            if score >= fuzzy_threshold:
                return True
        except Exception:
            pass

    # fallback heuristics: token overlap + partial substring
    def token_overlap_score(a: str, b: str) -> float:
        a_tokens = set(a.split())
        b_tokens = set(b.split())
        if not b_tokens:
            return 0.0
        return len(a_tokens & b_tokens) / max(1, len(b_tokens))

    def partial_substring_score(a: str, b: str) -> float:
        if not b or not a:
            return 0.0
        if b in a:
            return 1.0
        words = b.split()
        best = 0.0
        for L in range(len(words), 0, -1):
            for i in range(0, len(words)-L+1):
                part = " ".join(words[i:i+L])
                if part in a:
                    score = len(part) / max(1, len(b))
                    if score > best:
                        best = score
        return best

    to = token_overlap_score(s_norm, q_norm)
    ps = partial_substring_score(s_norm, q_norm)
    combined = 0.6 * to + 0.4 * ps

    return combined >= fuzzy_threshold



def filename_matches(target: str, query: str) -> bool:
    """
    Простое правило совпадения: exact normalized contains.
    Можно расширить до token-overlap или fuzzy.
    """
    t = normalize_name(target)
    q = normalize_name(query)
    if not q:
        return False
    # exact equal
    if t == q:
        return True
    # substring
    if q in t:
        return True
    # token overlap (>=50%)
    t_tokens = set(t.split())
    q_tokens = set(q.split())
    if not q_tokens:
        return False
    overlap = len(t_tokens & q_tokens) / max(1, len(q_tokens))
    return overlap >= 0.5


# --------------------------------------------------------------------------
# Search helpers
# --------------------------------------------------------------------------
def find_docx_section(rag: RAGIndex,
                      docx_maps: Dict,
                      section_num: Optional[str] = None,
                      title: Optional[str] = None,
                      query: Optional[str] = None,
                      top_k: int = 5,
                      score_threshold: float = 0.15,
                      exact_boost: float = 0.4) -> Dict[str, Any]:
    """
    Поведение:
      - если section_num задан: сначала строгий exact -> возвращаем (и при наличии query — rerank среди этих exact, но все они остаются приоритетными)
      - если нет exact: ищем по title exact/substr
      - если нет: делаем vector search по query; если есть сильный hit (>= threshold) — возвращаем чанки
      - иначе: пытаемся вернуть полный файл/docx, относящийся к наиболее вероятному разделу; если не удаётся — not_found
    """
    results = []
    num_map = docx_maps.get("num_map", {})
    title_map = docx_maps.get("title_map", {})

    # 1) strict exact by section_num
    if section_num:
        exact_idxs = num_map.get(section_num)
        if exact_idxs:
            candidates = [{"text": rag.texts[i], "meta": rag.metadatas[i]} for i in exact_idxs]
            # если есть query, rerank только среди exact candidates (but exact candidates get boost)
            if query:
                reranked = rerank_candidates_by_query(rag, candidates, query, exact_idxs=set(exact_idxs), exact_boost=exact_boost)
                return {"found": True, "results": reranked[:top_k], "reason": f"found_by_num_exact_reranked {section_num}"}
            else:
                return {"found": True, "results": candidates[:top_k], "reason": f"found_by_num_exact {section_num}"}

    # 2) title exact / substring
    if title:
        title_l = title.strip().lower()
        if title_l in title_map:
            exact_idxs = title_map[title_l]
            candidates = [{"text": rag.texts[i], "meta": rag.metadatas[i]} for i in exact_idxs]
            if query:
                reranked = rerank_candidates_by_query(rag, candidates, query, exact_idxs=set(exact_idxs), exact_boost=exact_boost)
                return {"found": True, "results": reranked[:top_k], "reason": f"found_by_title_exact_reranked {title}"}
            return {"found": True, "results": candidates[:top_k], "reason": f"found_by_title_exact {title}"}
        # substring titles
        for t, idxs in title_map.items():
            if title_l in t:
                candidates = [{"text": rag.texts[i], "meta": rag.metadatas[i]} for i in idxs]
                if query:
                    reranked = rerank_candidates_by_query(rag, candidates, query, exact_idxs=set(idxs), exact_boost=exact_boost)
                    return {"found": True, "results": reranked[:top_k], "reason": f"found_by_title_substring_reranked {title}"}
                return {"found": True, "results": candidates[:top_k], "reason": f"found_by_title_substring {title}"}

    # 3) vector fallback restricted to docx (if query provided)
    if query:
        candidates = rag.retrieve(query, top_k=top_k*3)
        filtered = [c for c in candidates if c["meta"].get("source") == "docx"]
        if filtered:
            # rerank filtered and return top chunks if score above threshold
            # NOTE: rag.retrieve already provides score; but we recompute to ensure normalization and to apply exact boost if applicable
            # collect exact idxs for boosting if they match num/title
            exact_idxs_set = set()
            if section_num and section_num in num_map:
                exact_idxs_set.update(num_map[section_num])
            # also consider title exact matches
            if title and title.strip().lower() in title_map:
                exact_idxs_set.update(title_map[title.strip().lower()])
            reranked = rerank_candidates_by_query(rag, filtered, query, exact_idxs=exact_idxs_set, exact_boost=exact_boost)
            if reranked and reranked[0]["score"] >= score_threshold:
                return {"found": True, "results": reranked[:top_k], "reason": "found_by_vector_docx_best_chunks_reranked"}
        # if no strong hits, fallback to file-level full text for the most likely file:
        # try to infer most likely file from top candidates (even if weak)
        if candidates:
            top_file = candidates[0]["meta"].get("file")
            if top_file:
                # gather all chunks of that file
                all_chunks = []
                for i, m in enumerate(rag.metadatas):
                    if m.get("source") == "docx" and m.get("file") == top_file:
                        all_chunks.append({"text": rag.texts[i], "meta": rag.metadatas[i]})
                full_text = "\n\n".join([c["text"] for c in all_chunks])
                return {"found": True, "results": [{"text": full_text, "meta": {"source": "docx", "file": top_file, "full_document": True}}], "reason": f"fallback_return_full_docx_file_{top_file}"}
        # else final fallback: concat all docx
        all_docx_text = []
        for i, m in enumerate(rag.metadatas):
            if m.get("source") == "docx":
                all_docx_text.append(rag.texts[i])
        if all_docx_text:
            full = "\n\n".join(all_docx_text)
            return {"found": True, "results": [{"text": full[:1000], "meta": {"source": "docx", "full_document": True}}], "reason": "fallback_return_full_docx_global"}

    # 4) if no query and no exact: return children by prefix (4.4 -> 4.4.1 etc.)
    if section_num:
        child_idxs = []
        prefix = section_num + "."
        for key in num_map.keys():
            if key.startswith(prefix):
                child_idxs.extend(num_map[key])
        if child_idxs:
            candidates = [{"text": rag.texts[i], "meta": rag.metadatas[i]} for i in child_idxs]
            return {"found": True, "results": candidates[:top_k], "reason": f"found_children_by_prefix_of_{section_num}"}

    return {"found": False, "results": [], "reason": "not_found"}


def find_excel_row(rag: RAGIndex,
                   excel_map: Dict,
                   filename: Optional[str] = None,
                   sheet: Optional[str] = None,
                   row_key: Optional[str] = None,
                   query: Optional[str] = None,
                   top_k: int = 5) -> Dict[str, Any]:
    """
    Уточнённый поиск по excel:
      1) проверяем exact (filename, sheet, row_key)
      2) exact (sheet, row_key)
      3) точная проверка row_key == meta.row_prefix (в пределах указанного sheet)
      4) проверка дочерних (regex ^row_key(\.|$)) в указанном sheet
      5) префиксные совпадения только с границей (row_key + '.') в sheet
      6) vector fallback с фильтрацией по sheet (если указан)
    """
    # helper to collect results from list of idxs while ensuring sheet filter
    def collect_from_idxs(idxs):
        out = []
        for i in idxs[:top_k]:
            meta = rag.metadatas[i]
            # enforce sheet filtering if sheet provided
            if sheet and not sheet_matches(meta.get("sheet"), sheet):
                continue
            out.append({"text": rag.texts[i], "meta": meta})
        return out

    # If row_key provided, do deterministic exact checks first
    if row_key:
        # 1) exact with filename + sheet
        if filename and sheet and (filename, sheet, row_key) in excel_map:
            idxs = excel_map[(filename, sheet, row_key)]
            out = collect_from_idxs(idxs)
            if out:
                return {"found": True, "results": out, "reason": "found_by_exact_filename_sheet_row"}

        # 2) exact with sheet (no filename)
        if sheet and (sheet, row_key) in excel_map:
            idxs = excel_map[(sheet, row_key)]
            out = collect_from_idxs(idxs)
            if out:
                return {"found": True, "results": out, "reason": "found_by_exact_sheet_row"}

        # 3) exact match of row_prefix in metas (strict equality) but ensure sheet matches
        exact_matches = []
        for i, m in enumerate(rag.metadatas):
            if m.get("source") != "excel":
                continue
            rp = m.get("row_prefix")
            if is_row_prefix_exact(rp, row_key) or m.get("row_prefix") == str(row_key):
                if sheet and not sheet_matches(m.get("sheet"), sheet):
                    continue
                exact_matches.append({"text": rag.texts[i], "meta": m})
        if exact_matches:
            return {"found": True, "results": exact_matches[:top_k], "reason": "found_by_exact_meta_row_prefix"}

        # 4) children/dotted match: ^row_key(\.|$) e.g. '4.4' matches '4.4' and '4.4.1' but not '14.4'
        child_matches = []
        pattern = re.compile(rf'^{re.escape(row_key)}(\.|$)')
        for i, m in enumerate(rag.metadatas):
            if m.get("source") != "excel":
                continue
            rp = m.get("row_prefix") or ""
            if pattern.match(str(rp)):
                if sheet and not sheet_matches(m.get("sheet"), sheet):
                    continue
                child_matches.append({"text": rag.texts[i], "meta": m})
        if child_matches:
            return {"found": True, "results": child_matches[:top_k], "reason": "found_by_child_regex_in_sheet"}

        # 5) prefix matches but only when boundary (row_key + '.') — to avoid suffix issues
        prefix_matches = []
        for k in list(excel_map.keys()):
            if isinstance(k, tuple):
                key_row = k[-1]
                if isinstance(key_row, str) and (key_row == row_key or key_row.startswith(row_key + ".")):
                    # ensure sheet filter if k has sheet
                    key_sheet = k[1] if len(k) >= 2 else None
                    if sheet and not sheet_matches(key_sheet, sheet):
                        continue
                    for i in excel_map[k][:top_k]:
                        prefix_matches.append({"text": rag.texts[i], "meta": rag.metadatas[i]})
        if prefix_matches:
            return {"found": True, "results": prefix_matches[:top_k], "reason": "found_by_prefix_with_boundary"}
        
        # 6) Text match: поиск по первым словам (игнорируя регистр и нумерацию)
        # Это позволяет найти строки вида "Итого по разделу", если row_key="Итого"
        # или "1.2. Заработная плата", если row_key="Заработная плата"
        text_matches = []
        clean_key = str(row_key).strip().lower()
        
        # Регулярка: ищет row_key в начале строки (^) ИЛИ после цифр с точками и пробела (^[\d\.]+\s+)
        # Это позволяет найти "Мероприятие" даже если в ячейке написано "1. Мероприятие"
        text_pattern = re.compile(r'(?:^|^[\d\.]+\s+)' + re.escape(clean_key))

        for i, m in enumerate(rag.metadatas):
            if m.get("source") != "excel":
                continue
            
            # Если указан sheet, строго проверяем совпадение
            if sheet and not sheet_matches(m.get("sheet"), sheet):
                continue
            
            # Если указан filename, можно добавить проверку (опционально, зависит от вашей логики)
            # if filename and m.get("filename") != filename: continue

            # Берем полный текст строки из базы
            row_text = rag.texts[i].strip().lower()
            
            # Проверяем совпадение
            if text_pattern.search(row_text):
                 text_matches.append({"text": rag.texts[i], "meta": m})
        if text_matches:
             return {"found": True, "results": text_matches[:top_k], "reason": "found_by_text_start_match"}
        
        # если sheet задан, но не нашлось совпадений — попробуем подобрать наиболее похожий лист в том же файле (если filename указан),
        # либо глобально — и повторить поиск (строгость: сначала exact в новом листе)
        if sheet and filename:
            best_sheet, score, best_key = best_sheet_match(rag, sheet_query=sheet, filename=filename, excel_table_map=excel_map, threshold=0.0)
            if best_sheet and score >= 0.35 and best_key:
                # попробуем exact (best_key, row_key)
                if row_key and best_key in excel_map and (best_key[0], best_key[1], row_key) in excel_map:
                    idxs = excel_map[(best_key[0], best_key[1], row_key)]
                    out = collect_from_idxs(idxs)
                    if out:
                        return {"found": True, "results": out, "reason": f"found_by_exact_after_best_sheet score={score}"}
                # затем попробуем children regex in that sheet
                pattern = re.compile(rf'^{re.escape(row_key)}(\.|$)')
                child_matches = []
                for i, m in enumerate(rag.metadatas):
                    if m.get("source") != "excel":
                        continue
                    if m.get("file") != best_key[0] or m.get("sheet") != best_key[1]:
                        continue
                    rp = m.get("row_prefix") or ""
                    if pattern.match(str(rp)):
                        child_matches.append({"text": rag.texts[i], "meta": m})
                if child_matches:
                    return {"found": True, "results": child_matches[:top_k], "reason": f"found_children_in_best_sheet score={score}"}


    # Vector fallback (semantic) — filter by sheet if provided
    if query:
        candidates = rag.retrieve(query, top_k=top_k*3)
        filtered = []
        for c in candidates:
            meta = c["meta"]
            if meta.get("source") != "excel":
                continue
            if sheet and not sheet_matches(meta.get("sheet"), sheet):
                continue
            filtered.append(c)
        if filtered:
            return {"found": True, "results": filtered[:top_k], "reason": "found_by_vector_excel_filtered_by_sheet"}

    return {"found": False, "results": [], "reason": "not_found"}



def find_excel_by_filename(rag: RAGIndex,
                           excel_map: Dict,            # mapping (file,sheet,row_key) -> [idxs]
                           excel_table_map: Dict,      # mapping (file,sheet) -> [idxs]
                           filename_query: str,
                           sheet: Optional[str] = None,
                           row_key: Optional[str] = None,
                           top_k: int = 5,
                           sheet_score_threshold: float = 0.35) -> Dict[str, Any]:
    """
    Оптимизированный и робастный поиск по имени файла -> при наличии sheet и row_key ищет строку в sheet.
    Возвращает diagnostic info в 'reason' и 'meta' для отладки.
    Алгоритм:
      1) Найти candidate (file,sheet) пары по filename (быстрее — из excel_table_map ключей).
      2) Если sheet указан — попытаться найти exact sheet среди кандидатов (normalize-aware).
      3) Среди candidate sheets: сначала собрать все exact_hits (трёхключевые совпадения + normalized variants + мета exact),
         если exact_hits есть — вернуть их.
         Иначе — собрать child_hits (регекс ^row_key(\.|$)) по всем candidate sheets и вернуть их.
      4) Если candidate sheets пусты -> попытка best_sheet_match (фаззи подбор листа) и повтор поиска внутри best_key.
      5) Фолбэк — вернуть первую найденную таблицу (полный лист).
    """
    if not filename_query:
        return {"found": False, "results": [], "reason": "no_filename_query"}

    # helpers localize for speed
    n_filename_q = normalize_text(filename_query)
    n_sheet_q = normalize_text(sheet) if sheet else None
    n_row_q = normalize_row_prefix(row_key) if row_key else None

    # 1) collect candidate (file,sheet) keys by fast scan over excel_table_map keys
    candidate_keys = []
    for (f, s) in excel_table_map.keys():
        if filename_matches(f, filename_query) or normalize_text(f) == n_filename_q:
            candidate_keys.append((f, s))

    # If no candidate_keys found by exact/substring filename -> try more permissive via normalized file tokens
    if not candidate_keys:
        for (f, s) in excel_table_map.keys():
            if normalize_text(f).find(n_filename_q) != -1:
                candidate_keys.append((f, s))

    # If we have candidates and a sheet was supplied, prefer exact/normalized sheet matches first
    if candidate_keys and sheet:
        # try exact sheet match (prefer exact string), then normalized equality
        exact_sheet_keys = [k for k in candidate_keys if k[1] == sheet]
        if not exact_sheet_keys:
            exact_sheet_keys = [k for k in candidate_keys if normalize_text(k[1]) == n_sheet_q]
        if exact_sheet_keys:
            # put exact matches first
            # reorder candidate_keys to have exact_sheet_keys first (preserve others after)
            seen = set(exact_sheet_keys)
            candidate_keys = exact_sheet_keys + [k for k in candidate_keys if k not in seen]

    # 2) Search row_key among candidate_keys
    if row_key and candidate_keys:
        exact_hits = []
        child_hits = []
        pat = re.compile(rf'^{re.escape(row_key)}(\.|$)')

        # Fast path: check triple key direct & normalized triple variants using helper find_exact_triple_variants
        for (f, s) in candidate_keys:
            # direct triple
            t = (f, s, row_key)
            if t in excel_map:
                for ii in excel_map[t][:top_k]:
                    exact_hits.append({"text": rag.texts[ii], "meta": rag.metadatas[ii]})
                # continue scanning other candidates to collect all exacts
                continue
            # normalized triple variants (this helper returns list of idxs)
            norm_idxs = find_exact_triple_variants(excel_map, f, s, row_key)
            if norm_idxs:
                for ii in norm_idxs[:top_k]:
                    exact_hits.append({"text": rag.texts[ii], "meta": rag.metadatas[ii]})
                continue
            # inspect metadatas for exact or children
            table_idxs = excel_table_map.get((f, s), [])
            for ii in table_idxs:
                mm = rag.metadatas[ii]
                rp = mm.get("row_prefix")
                # exact (use robust comparator)
                if is_row_prefix_exact(rp, row_key):
                    exact_hits.append({"text": rag.texts[ii], "meta": mm})
                else:
                    # children match
                    if rp and pat.match(str(rp)):
                        child_hits.append({"text": rag.texts[ii], "meta": mm})

        # priority: exact -> children
        if exact_hits:
            # deduplicate by (file,sheet,row_prefix) keeping first appearance
            seen = set(); uniq = []
            for r in exact_hits:
                keyt = (r['meta'].get('file'), r['meta'].get('sheet'), normalize_row_prefix(r['meta'].get('row_prefix')))
                if keyt in seen:
                    continue
                seen.add(keyt); uniq.append(r)
            return {"found": True, "results": uniq[:top_k], "reason": "exact_found_across_candidate_sheets"}

        if child_hits:
            # dedup children similar way
            seen = set(); uniq = []
            for r in child_hits:
                keyt = (r['meta'].get('file'), r['meta'].get('sheet'), normalize_row_prefix(r['meta'].get('row_prefix')))
                if keyt in seen:
                    continue
                seen.add(keyt); uniq.append(r)
            return {"found": True, "results": uniq[:top_k], "reason": "children_found_across_candidate_sheets"}

        # no row found among candidates -> return first sheet (fallback) below

    # 3) If we have candidates but either no row_key or no matches for row -> return first matched sheet (or try best_sheet)
    if candidate_keys:
        # if sheet was given but no candidate had an exact sheet, try best_sheet among file candidate_keys
        if sheet and not any((k[1] == sheet or normalize_text(k[1]) == n_sheet_q) for k in candidate_keys):
            # try to pick best sheet from the file (if filename was matched)
            best_sheet, score, best_key = best_sheet_match(rag, sheet_query=sheet, filename=filename_query, excel_table_map=excel_table_map, threshold=0.0)
            if best_key and score >= sheet_score_threshold:
                # try to find rows inside best_key if row_key provided
                if row_key:
                    idxs = find_exact_triple_variants(excel_map, best_key[0], best_key[1], row_key)
                    if idxs:
                        results = [{"text": rag.texts[ii], "meta": rag.metadatas[ii]} for ii in idxs[:top_k]]
                        return {"found": True, "results": results, "reason": f"exact_found_in_best_sheet score={score}"}
                    # children inside best_key
                    pat = re.compile(rf'^{re.escape(row_key)}(\.|$)')
                    child_hits = []
                    for ii in excel_table_map.get(best_key, []):
                        mm = rag.metadatas[ii]
                        rp = mm.get("row_prefix") or ""
                        if rp and pat.match(str(rp)):
                            child_hits.append({"text": rag.texts[ii], "meta": mm})
                    if child_hits:
                        return {"found": True, "results": child_hits[:top_k], "reason": f"children_found_in_best_sheet score={score}"}
                # otherwise return full best_key sheet
                idxs_full = excel_table_map.get(best_key, [])
                rows = [rag.texts[ii] for ii in idxs_full]
                return {"found": True, "results": [{"text": "\n".join(rows), "meta": {"source": "excel", "file": best_key[0], "sheet": best_key[1], "table_full": True, "matched_sheet_score": score}}], "reason": f"best_sheet_match_within_file score={score}"}

        # simply return the first candidate sheet (full) as fallback
        first_key = candidate_keys[0]
        idxs_full = excel_table_map.get(first_key, [])
        rows = [rag.texts[ii] for ii in idxs_full]
        return {"found": True, "results": [{"text": "\n".join(rows), "meta": {"source": "excel", "file": first_key[0], "sheet": first_key[1], "table_full": True}}], "reason": "file_matched_but_row_not_found_return_first_sheet"}

    # 4) No candidate_keys at all -> try best_sheet_match globally
    if sheet:
        best_sheet, score, best_key = best_sheet_match(rag, sheet_query=sheet, filename=filename_query, excel_table_map=excel_table_map, threshold=0.0)
        if best_key:
            if row_key:
                idxs = find_exact_triple_variants(excel_map, best_key[0], best_key[1], row_key)
                if idxs:
                    results = [{"text": rag.texts[ii], "meta": rag.metadatas[ii]} for ii in idxs[:top_k]]
                    return {"found": True, "results": results, "reason": f"exact_found_in_global_best_sheet score={score}"}
                # children in global best
                pat = re.compile(rf'^{re.escape(row_key)}(\.|$)')
                child_hits = []
                for ii in excel_table_map.get(best_key, []):
                    mm = rag.metadatas[ii]
                    rp = mm.get("row_prefix") or ""
                    if rp and pat.match(str(rp)):
                        child_hits.append({"text": rag.texts[ii], "meta": mm})
                if child_hits:
                    return {"found": True, "results": child_hits[:top_k], "reason": f"children_found_in_global_best_sheet score={score}"}
            # else return full best_key
            idxs_full = excel_table_map.get(best_key, [])
            rows = [rag.texts[ii] for ii in idxs_full]
            return {"found": True, "results": [{"text": "\n".join(rows), "meta": {"source": "excel", "file": best_key[0], "sheet": best_key[1], "table_full": True, "matched_sheet_score": score}}], "reason": f"best_sheet_match_global_return_full score={score}"}

    # final fallback
    return {"found": False, "results": [], "reason": "not_found_by_filename_or_sheet"}


# --- helper: parse multiple row keys from a string like "1.1, 2.3 4.5;6" ---
def parse_row_keys(row_key_str: Optional[str]) -> List[str]:
    """
    Парсит входную строку row_key_str на список отдельных ключей.
    Разделители: запятая, точка с запятой, пробельные символы.
    Сохраняет порядок и убирает пустые элементы.
    Пример: "1.1, 2.3 4.5;6" -> ["1.1", "2.3", "4.5", "6"]
    """
    if not row_key_str:
        return []
    # split on commas, semicolons or whitespace
    parts = re.split(r'[,\;\s]+', row_key_str.strip())
    parts = [p for p in parts if p != ""]
    return parts


def find_excel_application(rag: RAGIndex,
                           excel_map: Dict,
                           excel_table_map: Dict,
                           filename: Optional[str] = None,
                           sheet: Optional[str] = None,
                           table_id: Optional[str] = None,
                           header_contains: Optional[str] = None,
                           row_key: Optional[str] = None,
                           query: Optional[str] = None,
                           top_k: int = 5,
                           score_threshold: float = 0.35) -> Dict[str, Any]:
    """
    Поиск по 'приложениям' (excel):
      - сначала точный поиск по (filename, sheet) -> вернём всю таблицу (concatenated) или первые top_k строк
      - затем поиск по table_id (если задан)
      - затем поиск по header_contains (подстрока в заголовках)
      - затем поиск по row_key (как раньше)
      - затем vector fallback (семантический поиск по строкам), результат ранжируется и возвращается
    Возвращает {'found':bool, 'results':[{'text','meta','score'?}], 'reason': str}
    """
    filename_query = filename or table_id or header_contains or None

    # NEW (fixed): aggregate multiple row keys, GROUP BY normalized (file,sheet)
    # returns one result per actual table (file, sheet) even if variants of names exist
    if row_key:
        row_keys = parse_row_keys(row_key)
        if len(row_keys) > 1:
            table_groups = {}   # key: (file_norm, sheet_norm) -> {"orig": (file, sheet), "rows": [...], "headers": ...}
            seen_rows = set()   # dedupe by (file_norm, sheet_norm, row_prefix_norm, snippet)
            found_any = False

            for rk in row_keys:
                # reuse existing row-level logic
                res = find_excel_row(rag, excel_map,
                                     filename=filename,
                                     sheet=sheet,
                                     row_key=rk,
                                     query=None,
                                     top_k=top_k)
                if not res.get("found"):
                    continue
                found_any = True
                for item in res["results"]:
                    meta = item.get("meta") or {}
                    file_m = meta.get("file") or ""
                    sheet_m = meta.get("sheet") or ""
                    file_norm = normalize_text(file_m)
                    sheet_norm = normalize_text(sheet_m)
                    key_norm = (file_norm, sheet_norm)

                    rp_raw = meta.get("row_prefix") or ""
                    rp_norm = normalize_row_prefix(rp_raw)
                    snippet = (item.get("text") or "")[:300]

                    dedup_key = (file_norm, sheet_norm, rp_norm, snippet)
                    if dedup_key in seen_rows:
                        continue
                    seen_rows.add(dedup_key)

                    if key_norm not in table_groups:
                        table_groups[key_norm] = {
                            "orig": (file_m, sheet_m),
                            "rows": [],
                            "headers": meta.get("headers")  # may be None; we'll keep first seen
                        }
                    # append row preserving its original meta (for potential future use)
                    table_groups[key_norm]["rows"].append({
                        "row_prefix": rp_raw,
                        "text": item.get("text", ""),
                        "meta": meta
                    })
                    # if headers not set yet, try to take from this meta
                    if not table_groups[key_norm].get("headers"):
                        table_groups[key_norm]["headers"] = meta.get("headers")

            if found_any:
                combined_results = []
                # produce one combined result per normalized table key (preserve first-seen original names)
                for (file_norm, sheet_norm), info in table_groups.items():
                    orig_file, orig_sheet = info["orig"]
                    headers = info.get("headers")
                    texts = [r["text"] for r in info["rows"]]
                    combined_text = "\n".join(texts)
                    combined_meta = {
                        "source": "excel",
                        "file": orig_file,
                        "file_norm": file_norm,
                        "sheet": orig_sheet,
                        "sheet_norm": sheet_norm,
                        "headers": headers,
                        "combined_row_keys": row_keys,
                        "combined": True
                    }
                    combined_results.append({"text": combined_text, "meta": combined_meta})
                return {"found": True, "results": combined_results, "reason": "found_multiple_row_keys_combined"}
        # try previous exact keys in excel_map
        if filename and (filename, sheet, row_key) in excel_map:
            idxs = excel_map[(filename, sheet, row_key)]
            results = [{"text": rag.texts[i], "meta": rag.metadatas[i]} for i in idxs[:top_k]]
            return {"found": True, "results": results, "reason": "found_by_exact_filename_sheet_row"}
        if (sheet, row_key) in excel_map:
            idxs = excel_map[(sheet, row_key)]
            results = [{"text": rag.texts[i], "meta": rag.metadatas[i]} for i in idxs[:top_k]]
            return {"found": True, "results": results, "reason": "found_by_exact_sheet_row"}
        
        # 3) Уточненный поиск через find_excel_row (включает regex, чистку текста и векторный поиск)
        res = find_excel_row(
            rag, 
            excel_map, 
            filename=filename, 
            sheet=sheet, 
            row_key=row_key, 
            query=row_key,  # Передаем row_key как запрос для векторного поиска, если методы по ключам не сработают
            top_k=top_k
        )
        if res.get("found"):
            return res
        
        # prefix matches
        prefix_matches = []
        for k in list(excel_map.keys()):
            if isinstance(k, tuple) and len(k) >= 2:
                key_row = k[-1]
                if isinstance(key_row, str) and key_row.startswith(row_key):
                    for i in excel_map[k][:top_k]:
                        prefix_matches.append({"text": rag.texts[i], "meta": rag.metadatas[i]})
        if prefix_matches:
            return {"found": True, "results": prefix_matches[:top_k], "reason": "found_by_prefix"}


    # ---- existing logic follows unchanged ----

    # сначала строго filename + sheet
    if filename and sheet and (filename, sheet) not in excel_table_map:
        best_sheet, score, best_key = best_sheet_match(rag, sheet_query=sheet, filename=filename, excel_table_map=excel_table_map, threshold=0.0)
        if row_key:
            target = normalize_row_prefix(row_key)

            exact_hits = []
            child_hits = []

            # берём только строки этого листа
            idxs = excel_table_map.get(best_key, [])

            for ii in idxs:
                mm = rag.metadatas[ii]
                rp = mm.get("row_prefix")
                if not rp:
                    continue

                rp_norm = normalize_row_prefix(rp)

                # 1) СТРОГОЕ совпадение
                if rp_norm == target:
                    exact_hits.append({
                        "text": rag.texts[ii],
                        "meta": mm
                    })

                # 2) дочерние пункты (4.4.1, 4.4.2...)
                elif rp_norm.startswith(target + "."):
                    child_hits.append({
                        "text": rag.texts[ii],
                        "meta": mm
                    })

            # ---- приоритет exact ----
            if exact_hits:
                return {
                    "found": True,
                    "results": exact_hits[:top_k],
                    "reason": f"row_found_in_best_sheet_exact score={score}"
                }

            if child_hits:
                return {
                    "found": True,
                    "results": child_hits[:top_k],
                    "reason": f"row_children_found_in_best_sheet score={score}"
                }
        
        if best_sheet and score >= score_threshold and best_key:
            idxs = excel_table_map.get(best_key, [])
            rows = [rag.texts[i] for i in idxs]
            full_text = "\n".join(rows)
            meta = {"source": "excel", "file": best_key[0], "sheet": best_key[1], "table_full": True, "matched_sheet_score": score}
            return {"found": True, "results": [{"text": full_text, "meta": meta}], "reason": f"best_sheet_match_within_file score={score}"}




    # потом просто filename
    if filename_query:
        by_file = find_excel_by_filename(rag, excel_map, excel_table_map, filename_query, sheet=sheet, row_key=row_key, top_k=top_k)
        if by_file.get("found"):
            return by_file


    # print(sheet)
    # 1) exact table-level by filename+sheet
    if filename and sheet and (filename, sheet) in excel_table_map:
        idxs = excel_table_map[(filename, sheet)]
        # assemble whole table text
        rows = [rag.texts[i] for i in idxs]
        full_text = "\n".join(rows)
        meta = {"source": "excel", "file": filename, "sheet": sheet, "table_full": True}
        return {"found": True, "results": [{"text": full_text, "meta": meta}], "reason": "found_table_by_filename_sheet"}

    # 2) by table_id (match table_id field stored in metas)
    if table_id:
        candidates = []
        for i, m in enumerate(rag.metadatas):
            if m.get("source") == "excel" and (m.get("table_id") == table_id or m.get("table_id", "").lower() == str(table_id).lower()):
                candidates.append({"text": rag.texts[i], "meta": rag.metadatas[i]})
        if candidates:
            # group indices by table (file,sheet) and return full table(s)
            seen_tables = {}
            for c in candidates:
                mf = c["meta"].get("file"); ms = c["meta"].get("sheet")
                key = (mf, ms)
                if key not in seen_tables:
                    idxs = excel_table_map.get(key, [])
                    rows = [rag.texts[j] for j in idxs]
                    full_text = "\n".join(rows)
                    seen_tables[key] = {"text": full_text, "meta": {"source": "excel", "file": mf, "sheet": ms, "table_full": True}}
            return {"found": True, "results": list(seen_tables.values()), "reason": "found_by_table_id"}

    # 3) header_contains substring (case-insensitive)
    if header_contains:
        hc = header_contains.strip().lower()
        tables_found = {}
        for i, m in enumerate(rag.metadatas):
            if m.get("source") != "excel":
                continue
            headers = m.get("headers") or []
            # join headers to single string and do substring match
            headers_join = " ".join(headers).lower()
            if hc in headers_join:
                key = (m.get("file"), m.get("sheet"))
                if key not in tables_found:
                    idxs = excel_table_map.get(key, [])
                    rows = [rag.texts[j] for j in idxs]
                    full_text = "\n".join(rows)
                    tables_found[key] = {"text": full_text, "meta": {"source": "excel", "file": key[0], "sheet": key[1], "table_full": True}}
        if tables_found:
            return {"found": True, "results": list(tables_found.values()), "reason": "found_by_header_contains"}

    # 4) fallback to row_key (reuse existing exact/prefix logic)



    # 5) vector fallback (semantic search across excel rows), filtered by sheet if provided
    if query:
        candidates = rag.retrieve(query, top_k=top_k*3)
        filtered = []
        for c in candidates:
            if c["meta"].get("source") != "excel":
                continue
            if sheet and c["meta"].get("sheet") != sheet:
                continue
            filtered.append(c)
        if filtered:
            return {"found": True, "results": filtered[:top_k], "reason": "found_by_vector_excel"}
    return {"found": False, "results": [], "reason": "not_found"}



# --------------------------------------------------------------------------
# Human-friendly fallback response creator
# --------------------------------------------------------------------------
def search(query_params: Dict[str, Any], rag_index: RAGIndex,
                          docx_maps: Dict, excel_map: Dict, excel_table_map, top_k=3) -> Dict[str, Any]:
    """
    query_params keys:
      - kind: "docx"/"xlsx"/None excel
      - section_num, title, filename, sheet, row_key, free_text_query
    Для free_text_query: возвращаем самый релевантный chunk; если релевантных chunk'ов нет -> возвращаем полный документ (fallback).
    """
    kind = query_params.get("kind")
    free_q = query_params.get("free_text_query")

    if kind == "docx":
        res = find_docx_section(rag_index, docx_maps,
                                section_num=query_params.get("section_num"),
                                title=query_params.get("title"),
                                query=free_q,
                                top_k=top_k)
        if res["found"]:
            return {"status": "ok", "where": "docx", "reason": res["reason"], "items": res["results"]}
        else:
            return {"status": "not_found", "where": "docx", "reason": res["reason"],
                    "message": "Не найдено."}

    
    if kind == "xlsx":
        # Попытаемся найти приложение/таблицу целиком или по заголовкам/строке
        res = find_excel_application(rag_index, excel_map, excel_table_map,
                                     filename=query_params.get("filename"),
                                     sheet=query_params.get("sheet"),
                                     table_id=query_params.get("table_id"),
                                     header_contains=query_params.get("header_contains"),
                                     row_key=query_params.get("row_key"),
                                     query=free_q,
                                     top_k=top_k)
        if res["found"]:
            return {"status": "ok", "where": "xlsx", "reason": res["reason"], "items": res["results"]}
        else:
            return {"status": "not_found", "where": "xlsx", "reason": res["reason"],
                    "message": "Не найдено."}

    else:
        # try docx first (prefer docx for section lookups)
        r1 = find_docx_section(rag_index, docx_maps,
                               section_num=query_params.get("section_num"),
                               title=query_params.get("title"),
                               query=free_q,
                               top_k=top_k)
        if r1["found"]:
            return {"status": "ok", "where": "docx", "reason": r1["reason"], "items": r1["results"]}
        # then xlsx
        r2 = find_excel_application(rag_index, excel_map, excel_table_map,
                                    filename=query_params.get("filename"),
                                    sheet=query_params.get("sheet"),
                                    table_id=query_params.get("table_id"),
                                    header_contains=query_params.get("header_contains"),
                                    row_key=query_params.get("row_key"),
                                    query=free_q,
                                    top_k=top_k)
        if r2["found"]:
            return {"status": "ok", "where": "xlsx", "reason": r2["reason"], "items": r2["results"]}

        return {"status": "not_found", "where": "both", "message": "Не найдено."}

