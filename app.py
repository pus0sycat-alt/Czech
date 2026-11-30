from io import StringIO
import os
import random
import re
from urllib.parse import quote

from bs4 import BeautifulSoup
from flask import Flask, jsonify, render_template, request
import pandas as pd
import requests

app = Flask(__name__)

BASE_URL = "https://prirucka.ujc.cas.cz"
BASE_EXCEL_NAME = "rzeczowniki.xlsx"
HTTP_HEADERS = {
    "User-Agent": "Mozilla/5.0 (X11; Linux x86_64) DeklinaceTrainer/1.0"
}

CASES_LABELS = [
    "1. pád (N)",
    "2. pád (G)",
    "3. pád (D)",
    "4. pád (A)",
    "5. pád (V)",
    "6. pád (L)",
    "7. pád (I)",
]

NUMBERS_LABELS = ["J.č.", "Mn.č."]

STATE = {
    "word_list": [],
    "translations": {},
}


def normalize_form(s: str) -> str:
    s = str(s)
    s = re.sub(r"\d+$", "", s)
    s = s.strip().lower()
    s = re.sub(r"\s+", " ", s)
    return s


def _parse_excel_words_and_translations(excel_source):
    df = pd.read_excel(excel_source)
    if df.empty:
        return [], {}

    first_col = df.columns[0]
    has_second_col = len(df.columns) >= 2
    second_col = df.columns[1] if has_second_col else None

    words = []
    translations = {}

    for _, row in df.iterrows():
        raw_word = row[first_col]
        if pd.isna(raw_word):
            continue
        word = str(raw_word).strip()
        if not word:
            continue

        words.append(word)
        if has_second_col:
            raw_tr = row[second_col]
            if pd.notna(raw_tr):
                tr = str(raw_tr).strip()
                if tr:
                    translations[normalize_form(word)] = tr

    return words, translations


def load_default_excel():
    script_dir = os.path.dirname(os.path.abspath(__file__))
    path = os.path.join(script_dir, BASE_EXCEL_NAME)
    if not os.path.exists(path):
        return [], {}
    try:
        return _parse_excel_words_and_translations(path)
    except Exception as e:
        print(f"[BŁĄD] Nie udało się wczytać {BASE_EXCEL_NAME}: {e}")
        return [], {}


words_init, tr_init = load_default_excel()
STATE["word_list"] = words_init
STATE["translations"] = tr_init


def translate_cs_to_pl(text: str) -> str:
    """Najpierw szuka tłumaczenia w pliku Excel, a jeśli go nie ma — próbuje API."""
    clean = re.sub(r"\s+", " ", str(text or "")).strip()
    if not clean:
        return ""

    norm = normalize_form(clean)
    if norm in STATE["translations"]:
        return STATE["translations"][norm]

    try:
        resp = requests.get(
            "https://api.mymemory.translated.net/get",
            params={"q": clean[:400], "langpair": "cs|pl"},
            headers=HTTP_HEADERS,
            timeout=6,
        )
        resp.raise_for_status()
        payload = resp.json()
        translated = (
            payload.get("responseData", {}).get("translatedText", "") or ""
        ).strip()
        if translated and "MYMEMORY WARNING" not in translated.upper():
            return translated
    except Exception:
        pass

    return ""


def split_variants(cell: str) -> list[str]:
    cell = str(cell)
    cell = re.sub(r"\d+$", "", cell).strip()
    if not cell:
        return []
    parts = [normalize_form(p) for p in cell.split(",")]
    return [p for p in parts if p]


def _find_declension_table(tables):
    for df in tables:
        if df.shape[1] < 3:
            continue
        for _, row in df.iterrows():
            first_col = str(row.iloc[0])
            if re.match(r"\s*(\d+)\.\s*pád", first_col):
                return df
    return None


def _parse_declension_df(df_decl) -> dict[str, list[str]]:
    forms: dict[str, list[str]] = {}
    for _, row in df_decl.iterrows():
        first_col = str(row.iloc[0])
        m = re.match(r"\s*(\d+)\.\s*pád", first_col)
        if not m:
            continue
        case_idx = int(m.group(1)) - 1
        forms[f"{case_idx}:0"] = split_variants(row.iloc[1])
        forms[f"{case_idx}:1"] = split_variants(row.iloc[2])
    return forms


def _extract_variants(html: str, lemma: str) -> list[dict[str, str]]:
    soup = BeautifulSoup(html, "lxml")
    variants = []
    norm_lemma = normalize_form(lemma)

    for a in soup.find_all("a", href=True):
        href = a["href"]
        base_text = a.get_text(" ", strip=True)
        if not base_text:
            continue

        label = base_text
        for sib in a.next_siblings:
            if getattr(sib, "name", None) == "a":
                break
            t = sib.get_text(" ", strip=True) if hasattr(sib, "get_text") else str(sib).strip()
            if t:
                if not label.endswith(" "):
                    label += " "
                label += t

        label = label.strip()
        if not normalize_form(label).startswith(norm_lemma):
            continue
        if "slovo=" not in href and "id=" not in href:
            continue

        full_url = href if href.startswith("http") else BASE_URL.rstrip("/") + "/" + href.lstrip("/")
        variants.append({"title": label, "url": full_url})

    uniq = []
    seen = set()
    for item in variants:
        key = (item["title"], item["url"])
        if key not in seen:
            seen.add(key)
            uniq.append(item)
    return uniq


def fetch_declension_or_variants(lemma: str):
    url = f"{BASE_URL}/?slovo={quote(lemma)}"
    resp = requests.get(url, headers=HTTP_HEADERS, timeout=45)
    resp.raise_for_status()
    html = resp.text

    try:
        tables = pd.read_html(StringIO(html))
    except ValueError:
        tables = []

    df_decl = _find_declension_table(tables)
    if df_decl is not None:
        forms = _parse_declension_df(df_decl)
        if forms:
            return forms, [], url

    variants = _extract_variants(html, lemma)
    if variants:
        return None, variants, url

    raise ValueError("Nie znaleziono ani tabeli z odmianą, ani wariantów hasła.")


def fetch_declension_from_url(url: str) -> dict[str, list[str]]:
    resp = requests.get(url, headers=HTTP_HEADERS, timeout=45)
    resp.raise_for_status()
    html = resp.text

    try:
        tables = pd.read_html(StringIO(html))
    except ValueError:
        tables = []

    df_decl = _find_declension_table(tables)
    if df_decl is None:
        raise ValueError("Nie znaleziono tabeli z odmianą dla tego wariantu.")

    forms = _parse_declension_df(df_decl)
    if not forms:
        raise ValueError("Nie udało się wyłuskać form z tabeli tego wariantu.")
    return forms


@app.route("/")
def index():
    return render_template(
        "index.html",
        indexed_cases=list(enumerate(CASES_LABELS)),
        numbers=NUMBERS_LABELS,
        word_count=len(STATE["word_list"]),
    )


@app.route("/api/fetch", methods=["POST"])
def api_fetch():
    data = request.get_json(silent=True) or {}
    lemma = str(data.get("lemma", "")).strip()
    if not lemma:
        return jsonify({"error": "Wpisz najpierw czeskie hasło."}), 400

    try:
        forms, variants, url = fetch_declension_or_variants(lemma)
    except Exception as e:
        return jsonify({"error": f"Nie udało się pobrać odmiany: {e}"}), 500

    if forms is not None:
        translation = translate_cs_to_pl(lemma)
        return jsonify({
            "status": "ok",
            "title": lemma,
            "translation": translation,
            "source_url": url,
            "forms": forms,
        })

    return jsonify({"status": "variants", "lemma": lemma, "variants": variants})


@app.route("/api/fetch_variant", methods=["POST"])
def api_fetch_variant():
    data = request.get_json(silent=True) or {}
    url = str(data.get("url", "")).strip()
    title = str(data.get("title", "")).strip()
    if not url:
        return jsonify({"error": "Brak adresu wariantu."}), 400

    try:
        forms = fetch_declension_from_url(url)
    except Exception as e:
        return jsonify({"error": f"Nie udało się pobrać odmiany wariantu: {e}"}), 500

    base_word = title.split(",")[0].strip() if title else ""
    translation = translate_cs_to_pl(base_word or title)
    return jsonify({
        "status": "ok",
        "title": title or url,
        "translation": translation,
        "source_url": url,
        "forms": forms,
    })


@app.route("/api/translate", methods=["POST"])
def api_translate():
    data = request.get_json(silent=True) or {}
    text = str(data.get("text", "")).strip()
    if not text:
        return jsonify({"translation": ""})
    return jsonify({"translation": translate_cs_to_pl(text)})


@app.route("/api/upload_excel", methods=["POST"])
def api_upload_excel():
    if "file" not in request.files:
        return jsonify({"error": "Nie przesłano pliku."}), 400

    f = request.files["file"]
    if not f.filename:
        return jsonify({"error": "Pusta nazwa pliku."}), 400

    try:
        words, translations = _parse_excel_words_and_translations(f)
        STATE["word_list"] = words
        STATE["translations"] = translations
    except Exception as e:
        return jsonify({"error": f"Nie udało się wczytać pliku Excel: {e}"}), 400

    return jsonify({
        "count": len(STATE["word_list"]),
        "translations_count": len(STATE["translations"]),
    })


@app.route("/api/random_word", methods=["GET"])
def api_random_word():
    if not STATE["word_list"]:
        return jsonify({"error": "Najpierw wczytaj plik Excela z rzeczownikami."}), 400
    return jsonify({"word": random.choice(STATE["word_list"])})


@app.route("/api/check", methods=["POST"])
def api_check():
    data = request.get_json(silent=True) or {}
    answers = data.get("answers", {})
    forms = data.get("forms", {})
    variant_title = data.get("variant_title")

    if not forms:
        return jsonify({"error": "Najpierw pobierz odmianę hasła z příručky."}), 400

    total = 0
    correct = 0
    results = {}
    error_lines = []

    for case_idx in range(7):
        for num_idx in range(2):
            key = f"{case_idx}:{num_idx}"
            variants = forms.get(key, [])
            raw_val = str(answers.get(key, ""))

            if not variants:
                results[key] = {"state": "empty", "variants": []}
                continue

            total += 1
            norm_val = normalize_form(raw_val)

            if norm_val and norm_val in variants:
                correct += 1
                results[key] = {
                    "state": "ok",
                    "variants": variants,
                }
            else:
                results[key] = {
                    "state": "err",
                    "variants": variants,
                }
                error_lines.append(
                    f"{CASES_LABELS[case_idx]}, {NUMBERS_LABELS[num_idx]}: "
                    f"wpisałeś „{raw_val}”, poprawne: {', '.join(variants)}"
                )

    pct = int(round(correct / total * 100)) if total > 0 else 0
    summary = f"Poprawnych: {correct} / {total} ({pct}%)" if total > 0 else "Brak danych do sprawdzenia."

    return jsonify({
        "summary": summary,
        "variant_title": variant_title,
        "results": results,
        "errors": error_lines,
    })


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)
