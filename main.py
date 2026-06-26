"""
Analizator TikToka - pobiera filmy wg hashtagów, analizuje komentarze i generuje raport Excel.
"""

import os
import json
import time
import logging
import re
from datetime import datetime
from pathlib import Path

import requests
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter
from dotenv import load_dotenv
from tqdm import tqdm
import anthropic

# --- Konfiguracja ---

load_dotenv()

APIFY_TOKEN = os.getenv("APIFY_API_TOKEN", "")
ANTHROPIC_KEY = os.getenv("ANTHROPIC_API_KEY", "")
HASHTAG_1 = os.getenv("HASHTAG_1", "")
HASHTAG_2 = os.getenv("HASHTAG_2", "")
MAX_VIDEOS = int(os.getenv("MAX_VIDEOS", "100"))
MAX_COMMENTS = int(os.getenv("MAX_COMMENTS_PER_VIDEO", "50"))

APIFY_BASE = "https://api.apify.com/v2"
CLAUDE_MODEL = "claude-haiku-4-5-20251001"

CACHE_VIDEOS = "videos_cache.json"
CACHE_COMMENTS = "comments_cache.json"
LOG_FILE = "tiktok_scraper.log"

# Konfiguracja logowania
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler(),
    ],
)
log = logging.getLogger(__name__)


# ---------------------------------------------------------------------------
# KROK 1 - Pobieranie filmów z Apify
# ---------------------------------------------------------------------------

def run_apify_actor(actor_id: str, input_data: dict, timeout: int = 300) -> list:
    """Uruchamia aktora Apify i czeka na wyniki."""
    # Apify wymaga ~ zamiast / w nazwie aktora w URL
    actor_id_url = actor_id.replace("/", "~")
    url = f"{APIFY_BASE}/acts/{actor_id_url}/runs?token={APIFY_TOKEN}"
    resp = requests.post(url, json=input_data, timeout=60)
    resp.raise_for_status()
    run_id = resp.json()["data"]["id"]
    log.info(f"Aktor {actor_id} uruchomiony, run_id={run_id}")

    # Czekanie na zakończenie runa
    deadline = time.time() + timeout
    while time.time() < deadline:
        time.sleep(5)
        status_url = f"{APIFY_BASE}/actor-runs/{run_id}?token={APIFY_TOKEN}"
        status_resp = requests.get(status_url, timeout=30)
        status_resp.raise_for_status()
        data = status_resp.json()["data"]
        status = data["status"]
        if status in ("SUCCEEDED", "FAILED", "ABORTED", "TIMED-OUT"):
            log.info(f"Run {run_id} zakończony ze statusem: {status}")
            break
    else:
        log.warning(f"Timeout czekania na run {run_id}")

    # Pobieranie wyników z datasetu
    dataset_id = data.get("defaultDatasetId")
    if not dataset_id:
        log.error("Brak dataset_id w odpowiedzi Apify")
        return []

    items_url = (
        f"{APIFY_BASE}/datasets/{dataset_id}/items"
        f"?token={APIFY_TOKEN}&clean=true&limit=1000"
    )
    items_resp = requests.get(items_url, timeout=60)
    items_resp.raise_for_status()
    return items_resp.json()


def _pobierz_i_filtruj(szukany: str, wymagany: str) -> dict:
    """
    Pobiera filmy z #szukany, zwraca tylko te które mają też #wymagany.
    Zwraca słownik {video_id: film_dict}.
    """
    log.info(f"Pobieranie #{szukany}, filtrowanie po #{wymagany}...")
    input_data = {
        "hashtags": [szukany],
        "resultsPerPage": MAX_VIDEOS,
        "maxItems": MAX_VIDEOS,
    }
    try:
        wyniki = run_apify_actor("f1ZeP0K58iwlqG2pY", input_data)
    except Exception as e:
        log.error(f"Błąd pobierania #{szukany}: {e}")
        return {}

    print(f"      #{szukany}: Apify zwrócił {len(wyniki)} filmów, filtruję po #{wymagany}...")

    znalezione = {}
    for item in wyniki:
        raw_hashtags = item.get("hashtags", [])
        tagi = [h.get("name", "").lower() for h in raw_hashtags] if isinstance(raw_hashtags, list) else []

        if wymagany not in tagi:
            continue

        video_id = str(item.get("id") or str(item.get("webVideoUrl", "")).split("/")[-1].split("?")[0])
        znalezione[video_id] = {
            "video_id": video_id,
            "url": item.get("webVideoUrl") or "",
            "author_username": item.get("authorMeta", {}).get("name", ""),
            "description": item.get("text") or "",
            "views": int(item.get("playCount") or 0),
            "likes": int(item.get("diggCount") or 0),
            "shares": int(item.get("shareCount") or 0),
            "comments_count": int(item.get("commentCount") or 0),
            "date_posted": item.get("createTimeISO") or "",
            "hashtags": ",".join(tagi),
            "hashtag_source": f"#{szukany} + #{wymagany}",
        }

    log.info(f"  → znaleziono {len(znalezione)} filmów z oboma hashtagami")
    return znalezione


def pobierz_wszystkie_filmy() -> list:
    """
    Szuka filmów z OBOMA hashtagami w obu kierunkach (unia wyników).
    Kierunek 1: pobierz #h1, filtruj po #h2.
    Kierunek 2: pobierz #h2, filtruj po #h1.
    Duplikaty są automatycznie usuwane przez scalenie słowników.
    Używa cache jeśli istnieje.
    """
    if Path(CACHE_VIDEOS).exists():
        log.info(f"Wczytuję filmy z cache: {CACHE_VIDEOS}")
        with open(CACHE_VIDEOS, encoding="utf-8") as f:
            return json.load(f)

    h1 = HASHTAG_1.lstrip("#").lower()
    h2 = HASHTAG_2.lstrip("#").lower()

    wyniki_1 = _pobierz_i_filtruj(h1, h2)
    wyniki_2 = _pobierz_i_filtruj(h2, h1)

    # Unia — scalamy oba słowniki (duplikaty nadpisywane, co jest OK)
    polaczone = {**wyniki_1, **wyniki_2}
    filmy = list(polaczone.values())

    print(f"      Kierunek #{h1}→#{h2}: {len(wyniki_1)} | Kierunek #{h2}→#{h1}: {len(wyniki_2)} | Łącznie unikalnych: {len(filmy)}")
    log.info(f"Łącznie unikalnych filmów z oboma hashtagami: {len(filmy)}")

    if not filmy:
        log.warning(f"Brak filmów z oboma hashtagami. Spróbuj zwiększyć MAX_VIDEOS w .env.")

    with open(CACHE_VIDEOS, "w", encoding="utf-8") as f:
        json.dump(filmy, f, ensure_ascii=False, indent=2)

    return filmy


# ---------------------------------------------------------------------------
# KROK 2 - Pobieranie komentarzy
# ---------------------------------------------------------------------------

def pobierz_komentarze_dla_filmu(video_url: str, video_id: str) -> list:
    """Pobiera komentarze do konkretnego filmu."""
    input_data = {
        "postURLs": [video_url],
        "maxComments": MAX_COMMENTS,
    }

    try:
        wyniki = run_apify_actor("BDec00yAmCm1QbMEI", input_data)
    except Exception as e:
        log.error(f"Błąd pobierania komentarzy dla {video_id}: {e}")
        return []

    komentarze = []
    for item in wyniki:
        komentarze.append({
            "video_id": video_id,
            "comment_id": str(item.get("id") or item.get("cid") or ""),
            "text": item.get("text") or item.get("comment") or "",
            "likes": int(item.get("diggCount") or item.get("likes") or 0),
            "author": (
                item.get("user", {}).get("uniqueId")
                or item.get("author", "")
            ),
            "date": item.get("createTimeISO") or item.get("createTime") or "",
            # Pola sentymentu uzupełniane później
            "sentiment": "",
            "score": None,
            "uzasadnienie": "",
        })

    return komentarze


def pobierz_wszystkie_komentarze(filmy: list) -> dict:
    """
    Pobiera komentarze dla wszystkich filmów.
    Zwraca słownik {video_id: [komentarze]}.
    Używa cache jeśli istnieje.
    """
    if Path(CACHE_COMMENTS).exists():
        log.info(f"Wczytuję komentarze z cache: {CACHE_COMMENTS}")
        with open(CACHE_COMMENTS, encoding="utf-8") as f:
            return json.load(f)

    wszystkie_komentarze: dict[str, list] = {}
    bledy = 0

    for film in tqdm(filmy, desc="Pobieranie komentarzy"):
        vid = film["video_id"]
        url = film["url"]
        if not url:
            log.warning(f"Brak URL dla video_id={vid}, pomijam")
            continue

        komentarze = pobierz_komentarze_dla_filmu(url, vid)
        wszystkie_komentarze[vid] = komentarze

        if not komentarze:
            bledy += 1

        time.sleep(2)  # Rate limiting

    log.info(
        f"Pobrano komentarze dla {len(wszystkie_komentarze)} filmów, błędów: {bledy}"
    )

    with open(CACHE_COMMENTS, "w", encoding="utf-8") as f:
        json.dump(wszystkie_komentarze, f, ensure_ascii=False, indent=2)

    return wszystkie_komentarze


# ---------------------------------------------------------------------------
# KROK 3 - Analiza sentymentu przez Claude
# ---------------------------------------------------------------------------

def analizuj_batch_komentarzy(klient: anthropic.Anthropic, komentarze: list) -> list:
    """
    Wysyła batch komentarzy do Claude i zwraca wyniki sentymentu.
    Retry logic - 3 próby.
    """
    teksty = [k["text"] for k in komentarze if k["text"].strip()]
    if not teksty:
        return komentarze

    prompt = (
        "Przeanalizuj poniższe komentarze z TikToka i dla każdego podaj: "
        "sentyment (pozytywny/neutralny/negatywny), score od -1.0 do 1.0, "
        "oraz jednozdaniowe uzasadnienie. "
        "Odpowiedz WYŁĄCZNIE w formacie JSON jako lista obiektów, np.:\n"
        '[{"sentiment":"pozytywny","score":0.8,"uzasadnienie":"..."}]\n'
        "Liczba obiektów musi być równa liczbie komentarzy.\n\n"
        "Komentarze:\n"
        + "\n".join(f"{i+1}. {t}" for i, t in enumerate(teksty))
    )

    for proba in range(1, 4):
        try:
            message = klient.messages.create(
                model=CLAUDE_MODEL,
                max_tokens=2000,
                messages=[{"role": "user", "content": prompt}],
            )
            tresc = message.content[0].text.strip()

            # Wyciąganie JSON z odpowiedzi
            match = re.search(r"\[.*\]", tresc, re.DOTALL)
            if match:
                wyniki = json.loads(match.group())
            else:
                wyniki = json.loads(tresc)

            # Uzupełnianie komentarzy wynikami
            idx = 0
            for kom in komentarze:
                if kom["text"].strip() and idx < len(wyniki):
                    w = wyniki[idx]
                    kom["sentiment"] = w.get("sentiment", "neutralny")
                    kom["score"] = float(w.get("score", 0.0))
                    kom["uzasadnienie"] = w.get("uzasadnienie", "")
                    idx += 1
                else:
                    kom["sentiment"] = "neutralny"
                    kom["score"] = 0.0
                    kom["uzasadnienie"] = ""

            return komentarze

        except (json.JSONDecodeError, KeyError, IndexError) as e:
            log.warning(f"Próba {proba}/3 - błąd parsowania odpowiedzi Claude: {e}")
        except anthropic.APIError as e:
            log.warning(f"Próba {proba}/3 - błąd API Claude: {e}")
            time.sleep(5 * proba)

    # Po 3 nieudanych próbach oznaczamy jako błąd
    for kom in komentarze:
        kom["sentiment"] = "błąd analizy"
        kom["score"] = 0.0
        kom["uzasadnienie"] = "Nie udało się przeanalizować"

    return komentarze


def analizuj_sentyment(komentarze_dict: dict) -> tuple[dict, list]:
    """
    Analizuje sentyment dla wszystkich komentarzy.
    Zwraca (zaktualizowany słownik, spłaszczona lista komentarzy).
    """
    klient = anthropic.Anthropic(api_key=ANTHROPIC_KEY)
    BATCH_SIZE = 20

    wszystkie_flat: list[dict] = []
    bledy_analizy = 0

    for video_id, komentarze in tqdm(
        komentarze_dict.items(), desc="Analiza sentymentu"
    ):
        if not komentarze:
            continue

        # Przetwarzanie w batchach po 20
        for i in range(0, len(komentarze), BATCH_SIZE):
            batch = komentarze[i : i + BATCH_SIZE]
            batch = analizuj_batch_komentarzy(klient, batch)
            bledy_analizy += sum(
                1 for k in batch if k["sentiment"] == "błąd analizy"
            )

        komentarze_dict[video_id] = komentarze
        wszystkie_flat.extend(komentarze)

    log.info(
        f"Analiza sentymentu zakończona. Błędów: {bledy_analizy}/{len(wszystkie_flat)}"
    )
    return komentarze_dict, wszystkie_flat


def oblicz_statystyki_sentymentu(komentarze: list) -> dict:
    """Oblicza statystyki sentymentu dla listy komentarzy."""
    if not komentarze:
        return {
            "avg_sentiment_score": 0.0,
            "positive_pct": 0.0,
            "neutral_pct": 0.0,
            "negative_pct": 0.0,
            "total_comments": 0,
        }

    scores = [k["score"] for k in komentarze if k["score"] is not None]
    sentymenty = [k["sentiment"] for k in komentarze]

    n = len(sentymenty)
    return {
        "avg_sentiment_score": round(sum(scores) / len(scores), 4) if scores else 0.0,
        "positive_pct": round(sentymenty.count("pozytywny") / n * 100, 1),
        "neutral_pct": round(sentymenty.count("neutralny") / n * 100, 1),
        "negative_pct": round(sentymenty.count("negatywny") / n * 100, 1),
        "total_comments": n,
    }


# ---------------------------------------------------------------------------
# KROK 4 - Generowanie raportu Excel
# ---------------------------------------------------------------------------

# Stałe kolorów
KOLOR_NAGLOWEK = "1A1A2E"        # Ciemny granat
KOLOR_POZYTYWNY = "C6EFCE"       # Zielony jasny
KOLOR_NEUTRALNY = "D9D9D9"       # Szary
KOLOR_NEGATYWNY = "FFC7CE"       # Czerwony jasny
KOLOR_ACCENT = "16213E"          # Ciemniejszy granat dla sekcji


def styl_naglowka(ws, wiersz: int, kolumny: list):
    """Ustawia styl nagłówka (ciemne tło, biały tekst, pogrubienie)."""
    fill = PatternFill("solid", fgColor=KOLOR_NAGLOWEK)
    font = Font(bold=True, color="FFFFFF")
    alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for col_idx, _ in enumerate(kolumny, start=1):
        cell = ws.cell(row=wiersz, column=col_idx)
        cell.fill = fill
        cell.font = font
        cell.alignment = alignment


def auto_szerokosc(ws):
    """Ustawia automatyczną szerokość kolumn."""
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        # Ograniczenie szerokości do rozsądnego zakresu
        ws.column_dimensions[col_letter].width = min(max(max_len + 2, 10), 60)


def kolor_sentymentu(sentiment: str) -> str:
    """Zwraca kod koloru dla danego sentymentu."""
    mapa = {
        "pozytywny": KOLOR_POZYTYWNY,
        "neutralny": KOLOR_NEUTRALNY,
        "negatywny": KOLOR_NEGATYWNY,
    }
    return mapa.get(sentiment, "FFFFFF")


def zapisz_zakladke_podsumowanie(ws, filmy_df: pd.DataFrame, komentarze_flat: list):
    """Tworzy zakładkę z podsumowaniem analizy."""
    # Nagłówek sekcji
    def sekcja(wiersz: int, tekst: str):
        cell = ws.cell(row=wiersz, column=1, value=tekst)
        cell.fill = PatternFill("solid", fgColor=KOLOR_ACCENT)
        cell.font = Font(bold=True, color="FFFFFF", size=12)
        ws.merge_cells(f"A{wiersz}:D{wiersz}")

    row = 1
    sekcja(row, "PODSUMOWANIE ANALIZY TIKTOKA")
    row += 2

    # Ogólne statystyki
    ws.cell(row=row, column=1, value="Łączna liczba filmów:")
    ws.cell(row=row, column=2, value=len(filmy_df))
    row += 1
    ws.cell(row=row, column=1, value="Łączny zasięg (suma views):")
    ws.cell(row=row, column=2, value=int(filmy_df["views"].sum()))
    row += 1
    ws.cell(row=row, column=1, value="Średni zasięg (views):")
    ws.cell(row=row, column=2, value=round(filmy_df["views"].mean(), 0))
    row += 1
    ws.cell(row=row, column=1, value="Łączna liczba komentarzy przeanalizowanych:")
    ws.cell(row=row, column=2, value=len(komentarze_flat))
    row += 2

    # Top 5 filmów
    sekcja(row, "TOP 5 FILMÓW WG VIEWS")
    row += 1
    top5_cols = ["rank", "author_username", "views", "likes", "avg_sentiment_score", "url"]
    top5_labels = ["Rank", "Autor", "Views", "Likes", "Avg Sentiment", "URL"]
    for i, label in enumerate(top5_labels, start=1):
        cell = ws.cell(row=row, column=i, value=label)
        cell.fill = PatternFill("solid", fgColor=KOLOR_NAGLOWEK)
        cell.font = Font(bold=True, color="FFFFFF")

    row += 1
    top5 = filmy_df.nlargest(5, "views").reset_index(drop=True)
    for i, film_row in top5.iterrows():
        ws.cell(row=row, column=1, value=i + 1)
        ws.cell(row=row, column=2, value=film_row.get("author_username", ""))
        ws.cell(row=row, column=3, value=int(film_row.get("views", 0)))
        ws.cell(row=row, column=4, value=int(film_row.get("likes", 0)))
        ws.cell(row=row, column=5, value=film_row.get("avg_sentiment_score", 0.0))
        ws.cell(row=row, column=6, value=film_row.get("url", ""))
        row += 1

    row += 1

    # Porównanie hashtagów
    sekcja(row, "PORÓWNANIE HASHTAGÓW")
    row += 1
    hashtagi = [HASHTAG_1, HASHTAG_2]
    compare_cols = ["Hashtag", "Liczba filmów", "Suma views", "Śr. views", "Śr. sentiment"]
    for i, label in enumerate(compare_cols, start=1):
        cell = ws.cell(row=row, column=i, value=label)
        cell.fill = PatternFill("solid", fgColor=KOLOR_NAGLOWEK)
        cell.font = Font(bold=True, color="FFFFFF")
    row += 1

    for htag in hashtagi:
        htag_clean = htag.lstrip("#")
        subset = filmy_df[filmy_df["hashtag_source"].str.contains(htag_clean, na=False)]
        ws.cell(row=row, column=1, value=f"#{htag_clean}")
        ws.cell(row=row, column=2, value=len(subset))
        ws.cell(row=row, column=3, value=int(subset["views"].sum()))
        ws.cell(row=row, column=4, value=round(subset["views"].mean(), 0) if len(subset) > 0 else 0)
        ws.cell(row=row, column=5, value=round(subset["avg_sentiment_score"].mean(), 4) if len(subset) > 0 else 0)
        row += 1

    row += 1

    # Rozkład sentymentu
    sekcja(row, "ROZKŁAD SENTYMENTU (cały zbiór)")
    row += 1
    sentymenty = [k["sentiment"] for k in komentarze_flat]
    n = len(sentymenty) if sentymenty else 1
    for label, kolor, wartosc in [
        ("Pozytywne", KOLOR_POZYTYWNY, sentymenty.count("pozytywny")),
        ("Neutralne", KOLOR_NEUTRALNY, sentymenty.count("neutralny")),
        ("Negatywne", KOLOR_NEGATYWNY, sentymenty.count("negatywny")),
    ]:
        cell_label = ws.cell(row=row, column=1, value=label)
        cell_label.fill = PatternFill("solid", fgColor=kolor)
        ws.cell(row=row, column=2, value=wartosc)
        ws.cell(row=row, column=3, value=f"{round(wartosc/n*100,1)}%")
        row += 1

    auto_szerokosc(ws)


def zapisz_zakladke_filmy(ws, filmy_df: pd.DataFrame):
    """Tworzy zakładkę ze wszystkimi filmami."""
    kolumny = [
        "rank", "video_id", "url", "author_username", "description",
        "hashtag_source", "views", "likes", "shares", "comments_count",
        "avg_sentiment_score", "positive_pct", "neutral_pct", "negative_pct",
        "date_posted",
    ]
    etykiety = [
        "Rank", "Video ID", "URL", "Autor", "Opis",
        "Źródło hashtagu", "Views", "Likes", "Shares", "Komentarze",
        "Śr. Sentiment", "% Pozytywne", "% Neutralne", "% Negatywne",
        "Data publikacji",
    ]

    for i, label in enumerate(etykiety, start=1):
        ws.cell(row=1, column=i, value=label)
    styl_naglowka(ws, 1, etykiety)
    ws.freeze_panes = "A2"

    for row_idx, (_, row_data) in enumerate(filmy_df.iterrows(), start=2):
        for col_idx, col in enumerate(kolumny, start=1):
            val = row_data.get(col, "")
            if pd.isna(val):
                val = ""
            ws.cell(row=row_idx, column=col_idx, value=val)

        # Kolorowanie sentymentu (kolumna 11)
        score = row_data.get("avg_sentiment_score", 0.0) or 0.0
        if score > 0.1:
            kolor = KOLOR_POZYTYWNY
        elif score < -0.1:
            kolor = KOLOR_NEGATYWNY
        else:
            kolor = KOLOR_NEUTRALNY
        ws.cell(row=row_idx, column=11).fill = PatternFill("solid", fgColor=kolor)

    auto_szerokosc(ws)


def zapisz_zakladke_komentarze(ws, komentarze_flat: list, url_map: dict):
    """Tworzy zakładkę ze wszystkimi komentarzami (link do TikToka zamiast video_id)."""
    etykiety = ["Link do TikToka", "Autor", "Treść komentarza", "Sentyment", "Score", "Uzasadnienie"]

    for i, label in enumerate(etykiety, start=1):
        ws.cell(row=1, column=i, value=label)
    styl_naglowka(ws, 1, etykiety)
    ws.freeze_panes = "A2"

    from openpyxl.styles import colors
    from openpyxl.styles.fonts import Font as XFont

    for row_idx, kom in enumerate(komentarze_flat, start=2):
        url = url_map.get(kom.get("video_id", ""), "")
        # Klikalny hiperlink w Excelu
        cell_url = ws.cell(row=row_idx, column=1, value=url)
        if url:
            cell_url.hyperlink = url
            cell_url.font = XFont(color="0563C1", underline="single")

        ws.cell(row=row_idx, column=2, value=kom.get("author", ""))
        ws.cell(row=row_idx, column=3, value=kom.get("text", ""))
        ws.cell(row=row_idx, column=4, value=kom.get("sentiment", ""))
        ws.cell(row=row_idx, column=5, value=kom.get("score", ""))
        ws.cell(row=row_idx, column=6, value=kom.get("uzasadnienie", ""))

        # Kolorowanie kolumny sentymentu (kolumna 4)
        kolor = kolor_sentymentu(kom.get("sentiment", ""))
        ws.cell(row=row_idx, column=4).fill = PatternFill("solid", fgColor=kolor)

    auto_szerokosc(ws)


def zapisz_zakladke_hashtag(ws, filmy_df: pd.DataFrame, hashtag: str):
    """Tworzy zakładkę ze statystykami dla konkretnego hashtagu."""
    hashtag_clean = hashtag.lstrip("#")
    subset = filmy_df[filmy_df["hashtag_source"].str.contains(hashtag_clean, na=False)].copy()
    subset = subset.reset_index(drop=True)

    # Nagłówek
    ws.cell(row=1, column=1, value=f"Statystyki dla hashtagu: #{hashtag_clean}")
    ws.cell(row=1, column=1).font = Font(bold=True, size=14)

    ws.cell(row=2, column=1, value="Liczba filmów:")
    ws.cell(row=2, column=2, value=len(subset))
    ws.cell(row=3, column=1, value="Łączne views:")
    ws.cell(row=3, column=2, value=int(subset["views"].sum()))
    ws.cell(row=4, column=1, value="Średnie views:")
    ws.cell(row=4, column=2, value=round(subset["views"].mean(), 0) if len(subset) > 0 else 0)
    ws.cell(row=5, column=1, value="Łączne likes:")
    ws.cell(row=5, column=2, value=int(subset["likes"].sum()))
    ws.cell(row=6, column=1, value="Średni sentiment:")
    ws.cell(row=6, column=2, value=round(subset["avg_sentiment_score"].mean(), 4) if len(subset) > 0 else 0)

    # Tabela z filmami
    row_start = 8
    kolumny = [
        "rank", "author_username", "views", "likes", "shares",
        "avg_sentiment_score", "positive_pct", "neutral_pct", "negative_pct",
        "date_posted", "url",
    ]
    etykiety = [
        "Rank", "Autor", "Views", "Likes", "Shares",
        "Śr. Sentiment", "% Poz.", "% Neu.", "% Neg.",
        "Data", "URL",
    ]

    for i, label in enumerate(etykiety, start=1):
        ws.cell(row=row_start, column=i, value=label)
    styl_naglowka(ws, row_start, etykiety)
    ws.freeze_panes = f"A{row_start + 1}"

    for row_idx, (_, row_data) in enumerate(subset.iterrows(), start=row_start + 1):
        for col_idx, col in enumerate(kolumny, start=1):
            val = row_data.get(col, "")
            if pd.isna(val):
                val = ""
            ws.cell(row=row_idx, column=col_idx, value=val)

    auto_szerokosc(ws)


def generuj_raport_excel(filmy: list, komentarze_dict: dict, komentarze_flat: list):
    """Generuje kompletny raport Excel z wieloma zakładkami."""
    # Obliczanie statystyk sentymentu dla każdego filmu
    for film in filmy:
        vid = film["video_id"]
        koms = komentarze_dict.get(vid, [])
        stats = oblicz_statystyki_sentymentu(koms)
        film.update(stats)

    filmy_df = pd.DataFrame(filmy)
    filmy_df = filmy_df.sort_values("views", ascending=False).reset_index(drop=True)
    filmy_df["rank"] = filmy_df.index + 1

    # Uzupełnienie brakujących kolumn
    for col in ["avg_sentiment_score", "positive_pct", "neutral_pct", "negative_pct"]:
        if col not in filmy_df.columns:
            filmy_df[col] = 0.0

    nazwa_pliku = f"tiktok_analysis_{datetime.now().strftime('%Y-%m-%d')}.xlsx"

    wb = Workbook()
    wb.remove(wb.active)  # Usuwamy domyślny pusty arkusz

    # Tworzenie zakładek
    ws_summary = wb.create_sheet("Podsumowanie")
    zapisz_zakladke_podsumowanie(ws_summary, filmy_df, komentarze_flat)

    ws_filmy = wb.create_sheet("Wszystkie filmy")
    zapisz_zakladke_filmy(ws_filmy, filmy_df)

    url_map = {f["video_id"]: f["url"] for f in filmy}
    ws_koms = wb.create_sheet("Komentarze")
    zapisz_zakladke_komentarze(ws_koms, komentarze_flat, url_map)

    wb.save(nazwa_pliku)
    log.info(f"Raport Excel zapisany: {nazwa_pliku}")
    return nazwa_pliku, filmy_df


def generuj_raport_html(filmy_df: pd.DataFrame, komentarze_flat: list, filmy: list) -> str:
    """Generuje interaktywny raport HTML z wykresami Plotly."""
    import plotly.graph_objects as go
    import plotly.io as pio
    from collections import Counter
    import html as html_lib

    nazwa = f"tiktok_report_{datetime.now().strftime('%Y-%m-%d')}.html"
    h1 = HASHTAG_1.lstrip("#")
    h2 = HASHTAG_2.lstrip("#")
    url_map = {f["video_id"]: f["url"] for f in filmy}

    # --- KPI ---
    total_views = int(filmy_df["views"].sum())
    total_films = len(filmy_df)
    total_comments = len(komentarze_flat)
    avg_sent = round(filmy_df["avg_sentiment_score"].mean(), 3) if total_films > 0 else 0

    # --- Wykres 1: Top 20 filmów wg views (poziomy słupkowy) ---
    top20 = filmy_df.nlargest(20, "views")
    labels = [f"@{a[:20]}" for a in top20["author_username"]]
    fig_bar = go.Figure(go.Bar(
        x=top20["views"].tolist(),
        y=labels,
        orientation="h",
        marker_color="#4f8ef7",
        text=[f"{v:,}" for v in top20["views"]],
        textposition="outside",
    ))
    fig_bar.update_layout(
        title="Top 20 filmów wg wyświetleń",
        xaxis_title="Views",
        yaxis={"autorange": "reversed"},
        height=550,
        margin=dict(l=150, r=80, t=50, b=40),
        plot_bgcolor="#f8f9fa",
        paper_bgcolor="#ffffff",
    )

    # --- Wykres 2: Rozkład sentymentu (pie) ---
    sentymenty = [k["sentiment"] for k in komentarze_flat]
    cnt = Counter(sentymenty)
    fig_pie = go.Figure(go.Pie(
        labels=["Pozytywny", "Neutralny", "Negatywny"],
        values=[cnt.get("pozytywny", 0), cnt.get("neutralny", 0), cnt.get("negatywny", 0)],
        marker_colors=["#2ecc71", "#95a5a6", "#e74c3c"],
        hole=0.4,
    ))
    fig_pie.update_layout(
        title="Rozkład sentymentu komentarzy",
        height=400,
        paper_bgcolor="#ffffff",
    )

    # --- Wykres 3: Scatter views vs sentiment ---
    fig_scatter = go.Figure(go.Scatter(
        x=filmy_df["views"].tolist(),
        y=filmy_df["avg_sentiment_score"].tolist(),
        mode="markers",
        marker=dict(
            size=10,
            color=filmy_df["avg_sentiment_score"].tolist(),
            colorscale=[[0, "#e74c3c"], [0.5, "#95a5a6"], [1, "#2ecc71"]],
            showscale=True,
            colorbar=dict(title="Sentiment"),
        ),
        text=[f"@{a}" for a in filmy_df["author_username"]],
        hovertemplate="<b>%{text}</b><br>Views: %{x:,}<br>Sentiment: %{y:.2f}<extra></extra>",
    ))
    fig_scatter.update_layout(
        title="Views vs Sentiment",
        xaxis_title="Wyświetlenia",
        yaxis_title="Avg Sentiment Score",
        height=420,
        plot_bgcolor="#f8f9fa",
        paper_bgcolor="#ffffff",
    )

    # --- Wykres 4: Timeline publikacji ---
    if "date_posted" in filmy_df.columns and filmy_df["date_posted"].str.strip().any():
        dates = pd.to_datetime(filmy_df["date_posted"], errors="coerce").dropna()
        if not dates.empty:
            date_counts = dates.dt.date.value_counts().sort_index()
            fig_time = go.Figure(go.Bar(
                x=[str(d) for d in date_counts.index],
                y=date_counts.values.tolist(),
                marker_color="#a29bfe",
            ))
            fig_time.update_layout(
                title="Liczba filmów wg daty publikacji",
                xaxis_title="Data",
                yaxis_title="Liczba filmów",
                height=350,
                plot_bgcolor="#f8f9fa",
                paper_bgcolor="#ffffff",
            )
            chart_time = pio.to_html(fig_time, full_html=False, include_plotlyjs=False)
        else:
            chart_time = "<p style='color:#999'>Brak danych o datach publikacji.</p>"
    else:
        chart_time = "<p style='color:#999'>Brak danych o datach publikacji.</p>"

    # --- Tabela filmów ---
    def sentiment_badge(score):
        if score > 0.1:
            return f'<span style="background:#2ecc71;color:#fff;padding:2px 8px;border-radius:12px;font-size:12px">{score:.2f}</span>'
        elif score < -0.1:
            return f'<span style="background:#e74c3c;color:#fff;padding:2px 8px;border-radius:12px;font-size:12px">{score:.2f}</span>'
        return f'<span style="background:#95a5a6;color:#fff;padding:2px 8px;border-radius:12px;font-size:12px">{score:.2f}</span>'

    rows_filmy = ""
    for _, r in filmy_df.iterrows():
        url = html_lib.escape(r.get("url", ""))
        author = html_lib.escape(str(r.get("author_username", "")))
        desc = html_lib.escape(str(r.get("description", ""))[:80])
        rows_filmy += f"""
        <tr>
            <td>{int(r.get('rank', 0))}</td>
            <td><a href="{url}" target="_blank">@{author}</a></td>
            <td style="font-size:12px;color:#555">{desc}</td>
            <td style="text-align:right">{int(r.get('views', 0)):,}</td>
            <td style="text-align:right">{int(r.get('likes', 0)):,}</td>
            <td style="text-align:right">{int(r.get('comments_count', 0)):,}</td>
            <td style="text-align:center">{sentiment_badge(float(r.get('avg_sentiment_score', 0) or 0))}</td>
            <td style="text-align:right">{r.get('positive_pct', 0):.1f}%</td>
            <td style="text-align:right">{r.get('negative_pct', 0):.1f}%</td>
        </tr>"""

    # --- Tabela komentarzy ---
    rows_koms = ""
    for kom in komentarze_flat[:500]:  # max 500 w HTML żeby nie był za ciężki
        vid = kom.get("video_id", "")
        url = html_lib.escape(url_map.get(vid, ""))
        author = html_lib.escape(str(kom.get("author", "")))
        text = html_lib.escape(str(kom.get("text", ""))[:200])
        sent = kom.get("sentiment", "")
        score = kom.get("score", 0) or 0
        uzas = html_lib.escape(str(kom.get("uzasadnienie", "")))
        if sent == "pozytywny":
            sent_html = f'<span style="color:#2ecc71;font-weight:bold">{sent}</span>'
        elif sent == "negatywny":
            sent_html = f'<span style="color:#e74c3c;font-weight:bold">{sent}</span>'
        else:
            sent_html = f'<span style="color:#95a5a6">{sent}</span>'
        rows_koms += f"""
        <tr>
            <td><a href="{url}" target="_blank" style="font-size:12px">🔗 TikTok</a></td>
            <td style="font-size:12px">@{author}</td>
            <td style="font-size:12px">{text}</td>
            <td style="text-align:center">{sent_html}</td>
            <td style="text-align:center;font-size:12px">{score:.2f}</td>
            <td style="font-size:11px;color:#777">{uzas}</td>
        </tr>"""

    chart_bar = pio.to_html(fig_bar, full_html=False, include_plotlyjs=False)
    chart_pie = pio.to_html(fig_pie, full_html=False, include_plotlyjs=False)
    chart_scatter = pio.to_html(fig_scatter, full_html=False, include_plotlyjs=False)

    sentiment_color = "#2ecc71" if avg_sent > 0.1 else ("#e74c3c" if avg_sent < -0.1 else "#95a5a6")

    html = f"""<!DOCTYPE html>
<html lang="pl">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>TikTok Analysis: #{h1} + #{h2}</title>
<script src="https://cdn.plot.ly/plotly-2.27.0.min.js"></script>
<script>
  document.addEventListener('DOMContentLoaded', function() {{
    const _newPlot = Plotly.newPlot.bind(Plotly);
    Plotly.newPlot = function(el, data, layout, config) {{
      layout = layout || {{}};
      layout.font = Object.assign({{ family: 'Figtree, sans-serif', size: 13, color: '#333' }}, layout.font || {{}});
      if (layout.title && typeof layout.title === 'object') layout.title.font = Object.assign({{ family: 'Figtree, sans-serif', size: 15, color: '#1a1a2e' }}, layout.title.font || {{}});
      if (layout.xaxis) layout.xaxis.tickfont = Object.assign({{ family: 'Figtree, sans-serif' }}, layout.xaxis.tickfont || {{}});
      if (layout.yaxis) layout.yaxis.tickfont = Object.assign({{ family: 'Figtree, sans-serif' }}, layout.yaxis.tickfont || {{}});
      return _newPlot(el, data, layout, config);
    }};
  }});
</script>
<style>
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{ font-family: 'Figtree', sans-serif; background: #f5f3ef; color: #111; }}
  .header {{ background: #111; color: white; padding: 32px 40px; }}
  .header h1 {{ font-size: 28px; font-weight: 700; letter-spacing: -0.5px; }}
  .header p {{ opacity: 0.5; margin-top: 6px; font-size: 14px; }}
  .container {{ max-width: 1400px; margin: 0 auto; padding: 30px 20px; }}
  .kpi-grid {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 16px; margin-bottom: 28px; }}
  .kpi {{ border-radius: 14px; padding: 22px 24px; }}
  .kpi:nth-child(1) {{ background: #dbeafe; }}
  .kpi:nth-child(2) {{ background: #ede9fe; }}
  .kpi:nth-child(3) {{ background: #d1fae5; }}
  .kpi:nth-child(4) {{ background: #fef9c3; }}
  .kpi .label {{ font-size: 11px; color: #444; text-transform: uppercase; letter-spacing: .8px; font-weight: 600; }}
  .kpi .value {{ font-family: 'Figtree', sans-serif; font-size: 32px; font-weight: 700; margin-top: 8px; color: #111; }}
  .charts-row {{ display: grid; grid-template-columns: 1fr 1fr; gap: 20px; margin-bottom: 24px; }}
  .chart-full {{ margin-bottom: 24px; }}
  .card {{ background: white; border-radius: 14px; padding: 24px; box-shadow: 0 1px 4px rgba(0,0,0,.06); }}
  .section-title {{ font-size: 15px; font-weight: 700; margin-bottom: 16px; color: #111; letter-spacing: -0.2px; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 13px; }}
  th {{ background: #111; color: white; padding: 10px 12px; text-align: left; font-weight: 600; position: sticky; top: 0; font-size: 11px; letter-spacing: .4px; text-transform: uppercase; }}
  td {{ padding: 9px 12px; border-bottom: 1px solid #f0ede8; vertical-align: middle; }}
  tr:hover td {{ background: #faf8f5; }}
  a {{ color: #2563eb; text-decoration: none; }}
  a:hover {{ text-decoration: underline; }}
  .table-wrap {{ overflow-x: auto; border-radius: 10px; overflow-y: auto; max-height: 500px; border: 1px solid #ede9e3; }}
  @media (max-width: 768px) {{ .kpi-grid {{ grid-template-columns: 1fr 1fr; }} .charts-row {{ grid-template-columns: 1fr; }} }}
</style>
</head>
<body>
<div class="header">
  <h1>📊 TikTok Analysis: #{h1} + #{h2}</h1>
  <p>Wygenerowano: {datetime.now().strftime('%d.%m.%Y %H:%M')} &nbsp;|&nbsp; Filmy zawierające oba hashtagi jednocześnie</p>
</div>
<div class="container">

  <!-- KPI -->
  <div class="kpi-grid">
    <div class="kpi">
      <div class="label">Liczba filmów</div>
      <div class="value" style="color:#4f8ef7">{total_films}</div>
    </div>
    <div class="kpi">
      <div class="label">Łączny zasięg</div>
      <div class="value" style="color:#6c5ce7">{total_views:,}</div>
    </div>
    <div class="kpi">
      <div class="label">Przeanalizowane komentarze</div>
      <div class="value" style="color:#00b894">{total_comments:,}</div>
    </div>
    <div class="kpi">
      <div class="label">Średni sentiment</div>
      <div class="value" style="color:{sentiment_color}">{avg_sent:+.3f}</div>
    </div>
  </div>

  <!-- Wykresy row 1 -->
  <div class="charts-row">
    <div class="card">{chart_pie}</div>
    <div class="card">{chart_scatter}</div>
  </div>

  <!-- Top 20 -->
  <div class="card chart-full">{chart_bar}</div>

  <!-- Timeline -->
  <div class="card chart-full">{chart_time}</div>

  <!-- Tabela filmów -->
  <div class="card" style="margin-bottom:24px">
    <div class="section-title">Wszystkie filmy</div>
    <div class="table-wrap">
      <table>
        <thead><tr>
          <th>#</th><th>Autor</th><th>Opis</th>
          <th>Views</th><th>Likes</th><th>Komentarze</th>
          <th>Sentiment</th><th>% Poz.</th><th>% Neg.</th>
        </tr></thead>
        <tbody>{rows_filmy}</tbody>
      </table>
    </div>
  </div>

  <!-- Tabela komentarzy -->
  <div class="card">
    <div class="section-title">Komentarze (pierwsze {min(500, total_comments)})</div>
    <div class="table-wrap">
      <table>
        <thead><tr>
          <th>Link</th><th>Autor</th><th>Treść</th>
          <th>Sentyment</th><th>Score</th><th>Uzasadnienie</th>
        </tr></thead>
        <tbody>{rows_koms}</tbody>
      </table>
    </div>
  </div>

</div>
</body>
</html>"""

    with open(nazwa, "w", encoding="utf-8") as f:
        f.write(html)
    log.info(f"Raport HTML zapisany: {nazwa}")
    return nazwa


def generuj_csv(filmy_df: pd.DataFrame):
    """Eksportuje dane filmów do CSV."""
    nazwa = f"tiktok_videos_{datetime.now().strftime('%Y-%m-%d')}.csv"
    filmy_df.to_csv(nazwa, index=False, encoding="utf-8-sig")
    log.info(f"Plik CSV zapisany: {nazwa}")
    return nazwa


# ---------------------------------------------------------------------------
# GŁÓWNA FUNKCJA
# ---------------------------------------------------------------------------

def main():
    log.info("=" * 60)
    log.info("TIKTOK ANALYZER - START")
    log.info(f"Hashtag 1: {HASHTAG_1}")
    log.info(f"Hashtag 2: {HASHTAG_2}")
    log.info(f"Max filmów: {MAX_VIDEOS}, Max komentarzy/film: {MAX_COMMENTS}")
    log.info("=" * 60)

    # Walidacja konfiguracji
    bledy_config = []
    if not APIFY_TOKEN:
        bledy_config.append("APIFY_API_TOKEN nie jest ustawiony w .env")
    if not ANTHROPIC_KEY:
        bledy_config.append("ANTHROPIC_API_KEY nie jest ustawiony w .env")
    if not HASHTAG_1:
        bledy_config.append("HASHTAG_1 nie jest ustawiony w .env")
    if not HASHTAG_2:
        bledy_config.append("HASHTAG_2 nie jest ustawiony w .env")

    if bledy_config:
        print("\nBŁĘDY KONFIGURACJI:")
        for b in bledy_config:
            print(f"  - {b}")
        print("\nUzupełnij plik .env i uruchom ponownie.")
        return

    licznik = {"filmy": 0, "komentarze": 0, "bledy": 0}

    # Krok 1 - Filmy
    print("\n[1/4] Pobieranie filmów z TikToka...")
    filmy = pobierz_wszystkie_filmy()
    licznik["filmy"] = len(filmy)
    print(f"      Pobrano {len(filmy)} unikalnych filmów")

    if not filmy:
        print("Brak filmów do analizy. Sprawdź konfigurację i logi.")
        return

    # Krok 2 - Komentarze
    print("\n[2/4] Pobieranie komentarzy...")
    komentarze_dict = pobierz_wszystkie_komentarze(filmy)
    licznik["komentarze"] = sum(len(v) for v in komentarze_dict.values())
    print(f"      Pobrano {licznik['komentarze']} komentarzy")

    # Krok 3 - Sentyment
    print("\n[3/4] Analiza sentymentu komentarzy przez Claude AI...")
    komentarze_dict, komentarze_flat = analizuj_sentyment(komentarze_dict)
    bledy_sent = sum(1 for k in komentarze_flat if k["sentiment"] == "błąd analizy")
    licznik["bledy"] = bledy_sent
    print(f"      Przeanalizowano {len(komentarze_flat)} komentarzy, błędów: {bledy_sent}")

    # Aktualizacja cache po analizie
    with open(CACHE_COMMENTS, "w", encoding="utf-8") as f:
        json.dump(komentarze_dict, f, ensure_ascii=False, indent=2)

    # Krok 4 - Raporty
    print("\n[4/4] Generowanie raportów...")
    nazwa_excel, filmy_df = generuj_raport_excel(filmy, komentarze_dict, komentarze_flat)
    nazwa_html = generuj_raport_html(filmy_df, komentarze_flat, filmy)
    nazwa_csv = generuj_csv(filmy_df)

    # Podsumowanie końcowe
    print("\n" + "=" * 60)
    print("PODSUMOWANIE")
    print("=" * 60)
    print(f"  Filmów pobranych:          {licznik['filmy']}")
    print(f"  Komentarzy pobranych:       {licznik['komentarze']}")
    print(f"  Błędów analizy sentymentu:  {licznik['bledy']}")
    print(f"\n  Raport Excel: {Path(nazwa_excel).absolute()}")
    print(f"  Raport HTML:  {Path(nazwa_html).absolute()}")
    print(f"  Plik CSV:     {Path(nazwa_csv).absolute()}")
    print("=" * 60)


if __name__ == "__main__":
    main()
