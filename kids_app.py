"""
kids_app.py — Дитячий тренажер читання
========================================
Запуск:   streamlit run kids_app.py
Дані:     data/reading_kids.xlsx

Мови:  ru (Русский), uk (Українська), es (Español)
Типи:  letters (букви), syllables (склади), words (слова)

Кроки: 1. Слухай і повторюй  2. Послухай і знайди
       3. З'єднай/Прочитай   → 🎉 Завершення
"""

import asyncio
import base64
import hashlib
import json
import random
import time
from pathlib import Path

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

# ── Шляхи ─────────────────────────────────────────────────────────────────
ROOT      = Path(__file__).parent
DATA_PATH = ROOT / "data" / "reading_kids.xlsx"
CACHE_DIR = ROOT / "audio_cache"
CACHE_DIR.mkdir(parents=True, exist_ok=True)

# ── TTS ────────────────────────────────────────────────────────────────────
TTS_VOICES = {
    "ru": "ru-RU-SvetlanaNeural",
    "uk": "uk-UA-PolinaNeural",
    "es": "es-ES-ElviraNeural",
}
GTTS_LANG = {
    "ru": "ru", "uk": "uk", "es": "es", "ko": "ko",
    "en": "en", "fr": "fr", "de": "de", "pt": "pt",
    "it": "it", "pl": "pl", "ja": "ja", "zh": "zh",
}
LANG_LABELS = {
    "ru": "🇷🇺 Русский",
    "uk": "🇺🇦 Українська",
    "es": "🇪🇸 Español",
    "ko": "🇰🇷 한국어",
    "en": "🇬🇧 English",
    "fr": "🇫🇷 Français",
    "de": "🇩🇪 Deutsch",
    "pt": "🇵🇹 Português",
    "it": "🇮🇹 Italiano",
    "pl": "🇵🇱 Polski",
    "ja": "🇯🇵 日本語",
    "zh": "🇨🇳 中文",
}
SUPPORTED_LANGS = {"ru", "uk", "es", "ko", "en", "fr", "de", "pt", "it", "pl", "ja", "zh"}

LANG_COLORS = {
    "ru": "#D32F2F", "uk": "#1565C0", "es": "#2E7D32", "ko": "#6A1B9A",
    "en": "#00695C", "fr": "#0D47A1", "de": "#4A148C", "pt": "#E65100",
    "it": "#BF360C", "pl": "#880E4F", "ja": "#B71C1C", "zh": "#F57F17",
}

# sheet name, main col, second col (for letters)
# Excel: one sheet per lang, columns: lesson_id | type | item1 | item2
SHEET_MAP = {
    ("ru","letters"):   ("ru", "item1", "item2"),
    ("ru","syllables"): ("ru", "item1", None),
    ("ru","words"):     ("ru", "item1", None),
    ("uk","letters"):   ("uk", "item1", "item2"),
    ("uk","syllables"): ("uk", "item1", None),
    ("uk","words"):     ("uk", "item1", None),
    ("es","letters"):   ("es", "item1", "item2"),
    ("es","syllables"): ("es", "item1", None),
    ("es","words"):     ("es", "item1", None),
}

THEMES = {
    "bugs":      {"label":"🐛 Комахи",    "color":"#2E7D32","light":"#E8F5E9","mascot":"🐛","win":"🦋"},
    "robots":    {"label":"🤖 Роботи",    "color":"#1565C0","light":"#E3F2FD","mascot":"🤖","win":"⭐"},
    "minecraft": {"label":"🧱 Minecraft", "color":"#4E342E","light":"#EFEBE9","mascot":"⛏️","win":"💎"},
    "fairies":   {"label":"🧚 Феї",       "color":"#7B1FA2","light":"#F3E5F5","mascot":"🧚","win":"✨"},
    "dinosaurs": {"label":"🦕 Динозаври", "color":"#E65100","light":"#FFF3E0","mascot":"🦕","win":"🥚"},
    "space":     {"label":"🚀 Космос",    "color":"#283593","light":"#E8EAF6","mascot":"🚀","win":"🌟"},
    "police":    {"label":"🚔 Поліція",   "color":"#1A237E","light":"#E3F2FD","mascot":"🚔","win":"🏅"},
}

# ══════════════════════════════════════════════════════════════════════════
# TTS helpers
# ══════════════════════════════════════════════════════════════════════════

def _run_async(coro):
    try:
        loop = asyncio.get_event_loop()
        if loop.is_running():
            import concurrent.futures
            with concurrent.futures.ThreadPoolExecutor(1) as pool:
                return pool.submit(asyncio.run, coro).result()
        return loop.run_until_complete(coro)
    except RuntimeError:
        return asyncio.run(coro)

def _edge_ok():
    try: import edge_tts; return True
    except ImportError: return False

def _gtts_ok():
    try: from gtts import gTTS; return True
    except ImportError: return False

# Голосні кирилиці (укр + рос)
_VOWELS_CYR = set("аеиоуыэюяієї")

# Таблиця фонетичних замін для TTS (використовується тільки якщо IPA не доступна)
_TTS_SYLLABLE_MAP: dict = {}

# IPA для Russian syllables — запобігає редукції (о→а, е→і)
_RU_CONS_IPA = {
    'б':'b','в':'v','г':'ɡ','д':'d','ж':'ʒ','з':'z',
    'к':'k','л':'l','м':'m','н':'n','п':'p','р':'r',
    'с':'s','т':'t','ф':'f','х':'x','ц':'ts','ч':'tɕ',
    'ш':'ʃ','щ':'ɕ',
}
_RU_VOWEL_IPA = {
    'а':'a','о':'o','у':'u','е':'je','и':'i',
    'э':'e','ю':'ju','я':'ja','ё':'jo',
}

def _ru_syllable_ipa(text: str) -> "str | None":
    """CV або V → IPA рядок. Повертає None якщо не вдалося."""
    t = text.strip()
    if len(t) == 1 and t in _RU_VOWEL_IPA:
        return _RU_VOWEL_IPA[t]
    if len(t) == 2 and t[0] in _RU_CONS_IPA and t[1] in _RU_VOWEL_IPA:
        return _RU_CONS_IPA[t[0]] + _RU_VOWEL_IPA[t[1]]
    return None

def _clean(text: str, remove_signs: bool = False) -> str:
    """Прибирає дефіси і переводить у нижній регістр для TTS.
    remove_signs=True (для складів): прибирає ь/ъ ТІЛЬКИ якщо в складі
    немає жодного голосного (тобто чисто «сь», «ть», але НЕ «зьо», «зю»).
    """
    t = text.replace("-","").replace("–","").strip().lower()
    if remove_signs:
        has_vowel = any(c in _VOWELS_CYR for c in t)
        if not has_vowel:
            # «сь» → «с», «зь» → «з» — прибираємо знаки наприкінці
            t = t.rstrip("ьъ\’")
        else:
            # Є голосна — застосовуємо таблицю фонетичних замін
            t2 = _TTS_SYLLABLE_MAP.get(t)
            if t2: t = t2
    return t

# ── Phoneme pre-recorded files ────────────────────────────────────────────
PHONEMES_DIR = ROOT / "phonemes"

# Маппінг Russian → Ukrainian phoneme file
# (використовується коли немає окремої ru/ папки)
_RU_TO_UK_PHONEME = {
    "Г": "Ґ",   # г → ґ (дзвінкий)
    "И": "І",   # и → і
    "Ы": "И",   # ы → и
    "Э": "Е",   # е (рос) → е (укр)
    "Е": "Є",   # е → є
    # решта букв збігаються з українськими
}

def get_phoneme_path(letter: str, lang: str) -> "Path | None":
    """Шукає записаний файл для окремої букви.
    es → phonemes/en/a.mp3, phonemes/en/rr.ogg  тощо
    uk → phonemes/uk/А.ogg, phonemes/uk/ДЖ.ogg  тощо
    ru → маппінг на phonemes/uk/ через _RU_TO_UK_PHONEME, решта теж uk
    """
    ltr = letter.strip()
    if lang == "es":
        up = ltr.upper()
        # Голосні та деякі букви — через TTS (не з файлів)
        _ES_TTS_ONLY = {"A","E","I","O","U","H","Z","L"}
        if up in _ES_TTS_ONLY:
            return None
        # Спеціальні маппінги → Ukrainian phonemes
        if up == "R":
            p = PHONEMES_DIR / "uk" / "Р.ogg"
            if p.exists(): return p
        if up == "J":
            p = PHONEMES_DIR / "uk" / "Х.ogg"
            if p.exists(): return p
        if up == "Y":
            p = PHONEMES_DIR / "uk" / "Й.ogg"
            if p.exists(): return p
        # Решта — з en/ phonemes
        d = PHONEMES_DIR / "en"
        for ext in ("mp3", "ogg"):
            p = d / f"{ltr.lower()}.{ext}"
            if p.exists(): return p
    elif lang == "uk":
        d = PHONEMES_DIR / "uk"
        for ext in ("ogg", "mp3"):
            p = d / f"{ltr.upper()}.{ext}"
            if p.exists(): return p
    elif lang == "ru":
        d = PHONEMES_DIR / "uk"
        uk_ltr = _RU_TO_UK_PHONEME.get(ltr.upper(), ltr.upper())
        for ext in ("ogg", "mp3"):
            p = d / f"{uk_ltr}.{ext}"
            if p.exists(): return p
    return None

def get_audio_for_item(item: str, lang: str, type_: str) -> "Path | None":
    """Розумний диспетчер аудіо:
    - Букви: pre-recorded phoneme → TTS
    - Склади: TTS без ь/ъ (щоб 'сь' не читалось як 'ес мягкий знак')
    - Слова: TTS звичайний
    """
    if type_ == "letters":
        p = get_phoneme_path(item, lang)
        if p: return p
    return get_audio(item, lang, remove_signs=(type_ == "syllables"))

def get_audio(text: str, lang: str, remove_signs: bool = False) -> "Path | None":
    clean = _clean(text, remove_signs=remove_signs)
    if not clean: return None
    key  = hashlib.md5(f"{lang}::{clean}".encode()).hexdigest()
    path = CACHE_DIR / f"{key}.mp3"
    if path.exists() and path.stat().st_size > 500:
        return path
    # Для Russian syllables — gTTS (Google не редукує голосні в ізольованих складах)
    if lang == "ru" and remove_signs and _gtts_ok():
        try:
            from gtts import gTTS
            gTTS(text=clean, lang="ru", slow=True).save(str(path))
            if path.exists() and path.stat().st_size > 500: return path
        except Exception as e:
            print(f"[gTTS-ru-syl] {clean!r}: {e}")
        path.unlink(missing_ok=True)
    voice = TTS_VOICES.get(lang, "ru-RU-SvetlanaNeural")
    if _edge_ok():
        async def _do(t,p,v):
            import edge_tts
            await edge_tts.Communicate(t, v, rate="-15%").save(str(p))
        try:
            _run_async(_do(tts_text, path, voice))
            if path.exists() and path.stat().st_size > 500: return path
            path.unlink(missing_ok=True)
        except Exception as e:
            print(f"[edge-tts] {clean!r}: {e}"); path.unlink(missing_ok=True)
    if _gtts_ok():
        try:
            from gtts import gTTS
            gTTS(text=clean, lang=GTTS_LANG.get(lang,"ru"), slow=True).save(str(path))
            if path.exists() and path.stat().st_size > 500: return path
        except Exception as e:
            print(f"[gTTS] {clean!r}: {e}")
    return None

def audio_tag(path: "Path | None", autoplay: bool = False) -> str:
    if not path or not path.exists(): return ""
    with open(path,"rb") as f: b64 = base64.b64encode(f.read()).decode()
    auto = "autoplay" if autoplay else ""
    nonce = hashlib.md5(str(time.time_ns()).encode()).hexdigest()[:8]
    ext = Path(path).suffix.lower().lstrip(".")
    mime = "audio/ogg" if ext == "ogg" else "audio/mpeg"
    return (f'<audio {auto} controls data-n="{nonce}" '
            f'style="width:100%;border-radius:14px;margin:6px 0">'
            f'<source src="data:{mime};base64,{b64}" type="{mime}"></audio>')

def play_inline(path: "Path | None", autoplay: bool = False):
    html = audio_tag(path, autoplay)
    if html: st.markdown(html, unsafe_allow_html=True)
    else: st.caption("⚠️ Аудіо недоступне — встанови edge-tts або gTTS")

# ══════════════════════════════════════════════════════════════════════════
# Data
# ══════════════════════════════════════════════════════════════════════════

@st.cache_data
def load_data(lang: str, type_: str) -> pd.DataFrame:
    info = SHEET_MAP.get((lang, type_))
    if not info: return pd.DataFrame()
    sheet, col1, _ = info
    try:
        df = pd.read_excel(DATA_PATH, sheet_name=sheet, engine="openpyxl")
        df["lesson_id"] = pd.to_numeric(df["lesson_id"], errors="coerce").fillna(0).astype(int)
        if "type" in df.columns:
            df = df[df["type"] == type_]
        return df[df["lesson_id"] > 0].reset_index(drop=True)
    except Exception as e:
        st.error(f"Помилка читання Excel: {e}"); return pd.DataFrame()

def get_items(df: pd.DataFrame, lang: str, type_: str) -> list:
    info = SHEET_MAP.get((lang, type_))
    if not info: return []
    _, col1, _ = info
    if col1 not in df.columns:
        col1 = df.columns[1] if len(df.columns) > 1 else df.columns[0]
    return [str(v).strip() for v in df[col1] if str(v).strip() not in ("nan","","None")]

def get_pairs(df: pd.DataFrame, lang: str) -> list:
    """(uppercase, lowercase) пари для букв."""
    info = SHEET_MAP.get((lang,"letters"))
    if not info: return []
    _, col1, col2 = info
    pairs = []
    for _, r in df.iterrows():
        up = str(r.get(col1,"")).strip()
        lo = str(r.get(col2,"")).strip() if col2 else ""
        if up not in ("nan","") and lo not in ("nan",""):
            pairs.append((up, lo))
    return pairs

# ══════════════════════════════════════════════════════════════════════════
# Theme + CSS
# ══════════════════════════════════════════════════════════════════════════

def T() -> dict:
    return THEMES.get(st.session_state.get("theme","bugs"), THEMES["bugs"])

def inject_css():
    t = T()
    st.markdown(f"""<style>
@import url('https://fonts.googleapis.com/css2?family=Nunito:wght@400;700;800;900&display=swap');
html,body,[class*="css"]{{font-family:'Nunito',sans-serif!important;background:{t['light']}!important;}}
.stApp{{background:{t['light']}!important;}}
#MainMenu,footer{{visibility:hidden;}}
header{{background:transparent!important;}}
header [data-testid="stDecoration"]{{display:none;}}
.stButton>button{{border-radius:16px!important;font-family:'Nunito',sans-serif!important;
  font-weight:800!important;font-size:1.15rem!important;padding:10px 18px!important;
  transition:transform .12s,box-shadow .12s!important;}}
.stButton>button:hover{{transform:translateY(-2px)!important;box-shadow:0 6px 16px rgba(0,0,0,.18)!important;}}
.stButton>button[kind="primary"]{{background:{t['color']}!important;color:white!important;
  border:none!important;box-shadow:0 4px 12px rgba(0,0,0,.2)!important;}}
.stButton>button[kind="secondary"]{{background:white!important;color:{t['color']}!important;
  border:2px solid {t['color']}!important;}}
.kid-card{{background:white;border-radius:22px;padding:22px 18px;text-align:center;
  box-shadow:0 4px 18px rgba(0,0,0,.09);margin:8px 0;border:3px solid {t['color']};}}
.kid-title{{font-size:2.2rem;font-weight:900;color:{t['color']};margin:0;line-height:1.2;}}
.step-bar{{background:#E0E0E0;border-radius:10px;height:10px;margin:6px 0 14px;overflow:hidden;}}
.step-fill{{height:10px;background:linear-gradient(90deg,{t['color']},#66BB6A);
  border-radius:10px;transition:width .4s ease;}}
.big-choice button{{font-size:2rem!important;min-height:80px!important;padding:16px!important;}}
@keyframes pop{{0%{{transform:scale(.5);opacity:0}}70%{{transform:scale(1.12)}}100%{{transform:scale(1);opacity:1}}}}
.celebrate{{animation:pop .4s ease forwards;}}
</style>""", unsafe_allow_html=True)

# ══════════════════════════════════════════════════════════════════════════
# Autoplaylist HTML/JS (Крок 1)
# ══════════════════════════════════════════════════════════════════════════

def _theme_step1(theme_name: str, t: dict) -> dict:
    """Returns theme-specific visual config for Step 1 autoplaylist."""
    configs = {
        "minecraft": {
            "bg": "linear-gradient(160deg,#1a0e00 0%,#3b2407 60%,#1a0e00 100%)",
            "wrap_extra": "border:4px solid #8B6914;box-shadow:0 0 24px rgba(255,200,50,.25);",
            "card_default": "background:#3b2c15;border:3px solid #6B4F1A;color:#FFD54F;border-radius:6px;",
            "card_active":  "background:#5D4037;border-color:#FFD700;color:#FFD700;transform:scale(1.12);box-shadow:0 0 18px rgba(255,200,0,.6);",
            "card_done":    "background:#33691E;border-color:#8BC34A;color:#F1F8E9;",
            "mascot_html":  '<div style="font-size:2.5rem;margin-bottom:6px">⛏️ 🧱 🐢</div>',
            "btn_extra":    "border-radius:4px;letter-spacing:1px;text-shadow:1px 1px 2px #000;",
            "font_color":   "#FFD54F",
        },
        "bugs": {
            "bg": "linear-gradient(160deg,#1B5E20 0%,#388E3C 50%,#1B5E20 100%)",
            "wrap_extra": "border:3px solid #4CAF50;",
            "card_default": "background:#F1F8E9;border:3px solid #A5D6A7;color:#1B5E20;border-radius:18px;",
            "card_active":  "background:#CCFF90;border-color:#64DD17;color:#1B5E20;transform:scale(1.12);box-shadow:0 0 14px rgba(100,220,20,.5);",
            "card_done":    "background:#B9F6CA;border-color:#69F0AE;color:#1B5E20;",
            "mascot_html":  '<div style="font-size:2.5rem;margin-bottom:6px">🐛 🐝 🦋</div>',
            "btn_extra":    "border-radius:20px;",
            "font_color":   "#E8F5E9",
        },
        "robots": {
            "bg": "linear-gradient(160deg,#0D1B2A 0%,#1565C0 60%,#0D1B2A 100%)",
            "wrap_extra": "border:3px solid #42A5F5;box-shadow:0 0 20px rgba(66,165,245,.3);",
            "card_default": "background:#0D2137;border:2px solid #1565C0;color:#90CAF9;border-radius:10px;",
            "card_active":  "background:#1565C0;border-color:#42A5F5;color:white;transform:scale(1.12);box-shadow:0 0 18px rgba(66,165,245,.7);",
            "card_done":    "background:#1B3A5C;border-color:#42A5F5;color:#B3E5FC;",
            "mascot_html":  '<div style="font-size:2.5rem;margin-bottom:6px">🤖 ⚙️ 🔩</div>',
            "btn_extra":    "border-radius:8px;letter-spacing:2px;",
            "font_color":   "#90CAF9",
        },
        "fairies": {
            "bg": "linear-gradient(160deg,#4A148C 0%,#880E4F 50%,#4A148C 100%)",
            "wrap_extra": "border:3px solid #CE93D8;box-shadow:0 0 20px rgba(206,147,216,.4);",
            "card_default": "background:#F3E5F5;border:3px solid #CE93D8;color:#6A1B9A;border-radius:24px;",
            "card_active":  "background:#E040FB;border-color:#F8BBD0;color:white;transform:scale(1.12);box-shadow:0 0 18px rgba(240,64,251,.6);",
            "card_done":    "background:#F8BBD0;border-color:#F48FB1;color:#880E4F;",
            "mascot_html":  '<div style="font-size:2.5rem;margin-bottom:6px">🧚 ✨ 🌸</div>',
            "btn_extra":    "border-radius:24px;",
            "font_color":   "#F3E5F5",
        },
        "dinosaurs": {
            "bg": "linear-gradient(160deg,#1B0000 0%,#5D4037 50%,#2E7D32 100%)",
            "wrap_extra": "border:4px solid #FF8F00;",
            "card_default": "background:#FFF8E1;border:3px solid #FFB300;color:#BF360C;border-radius:14px;",
            "card_active":  "background:#FF8F00;border-color:#FF6D00;color:white;transform:scale(1.12);box-shadow:0 0 16px rgba(255,111,0,.6);",
            "card_done":    "background:#DCEDC8;border-color:#8BC34A;color:#1B5E20;",
            "mascot_html":  '<div style="font-size:2.5rem;margin-bottom:6px">🦕 🦖 🥚</div>',
            "btn_extra":    "border-radius:10px;",
            "font_color":   "#FFE082",
        },
        "space": {
            "bg": "radial-gradient(ellipse at 50% 0%,#1A237E 0%,#000051 60%,#000020 100%)",
            "wrap_extra": "border:2px solid #5C6BC0;box-shadow:0 0 30px rgba(92,107,192,.4);",
            "card_default": "background:#0D1440;border:2px solid #3949AB;color:#C5CAE9;border-radius:50%;min-width:90px;min-height:90px;display:flex;align-items:center;justify-content:center;",
            "card_active":  "background:#283593;border-color:#7986CB;color:white;transform:scale(1.15);box-shadow:0 0 22px rgba(121,134,203,.8);border-radius:50%;min-width:90px;min-height:90px;display:flex;align-items:center;justify-content:center;",
            "card_done":    "background:#311B92;border-color:#9575CD;color:#EDE7F6;border-radius:50%;min-width:90px;min-height:90px;display:flex;align-items:center;justify-content:center;",
            "mascot_html":  '<div style="font-size:2.5rem;margin-bottom:6px">🚀 🌍 ⭐</div>',
            "btn_extra":    "border-radius:20px;letter-spacing:1px;",
            "font_color":   "#C5CAE9",
        },
        "police": {
            "bg": "linear-gradient(160deg,#0D1B45 0%,#1A237E 60%,#0D1B45 100%)",
            "wrap_extra": "border:3px solid #FFD600;box-shadow:0 0 20px rgba(255,214,0,.25);",
            "card_default": "background:#1A237E;border:3px solid #FFD600;color:#FFD600;border-radius:8px;",
            "card_active":  "background:#FFD600;border-color:#FF1744;color:#0D1B45;transform:scale(1.12);box-shadow:0 0 18px rgba(255,214,0,.8);",
            "card_done":    "background:#004D40;border-color:#1DE9B6;color:#E0F2F1;border-radius:8px;",
            "mascot_html":  '<div style="font-size:2.5rem;margin-bottom:6px">🚔 🚨 🏅</div>',
            "btn_extra":    "border-radius:6px;letter-spacing:2px;",
            "font_color":   "#FFD600",
        },
    }
    return configs.get(theme_name, configs["bugs"])

def _build_srcs(paths: list) -> list:
    """Конвертує список Path → список base64 audio src рядків."""
    srcs = []
    for p in paths:
        if p and Path(p).exists():
            with open(p,"rb") as f:
                ext = Path(p).suffix.lower().lstrip(".")
                mime = "audio/ogg" if ext=="ogg" else "audio/mpeg"
                srcs.append(f"data:{mime};base64,"+base64.b64encode(f.read()).decode())
        else:
            srcs.append("")
    return srcs

_THEME_BG_IMG = {
    "minecraft": "mc_ocean.jpg",
    "bugs":      "bugs_underground.jpg",
    "robots":    "robots_workshop.png",
    "fairies":   "fairies_garden.jpg",
    "dinosaurs": "dino_meadow.png",
    "space":     "space_bg.jpg",
    "police":    "police_bg.jpg",
}

def _get_theme_bg_src(theme_name: str) -> str:
    """Base64 data URI фонового зображення для теми."""
    img_file = _THEME_BG_IMG.get(theme_name, "bugs_underground.jpg")
    img_path = ROOT / "themes" / "img" / img_file
    if not img_path.exists():
        # fallback: перший png/jpg в папці img
        for f in (ROOT / "themes" / "img").glob("*.jpg"):
            img_path = f; break
    if not img_path.exists():
        return ""
    ext  = img_path.suffix.lower().lstrip(".")
    mime = "image/jpeg" if ext in ("jpg","jpeg") else "image/png"
    b64  = base64.b64encode(img_path.read_bytes()).decode()
    return f"data:{mime};base64,{b64}"


def _embed_bg_images(html: str, fallback: str = "") -> str:
    """Replace url("img/xxx") with base64 data URI for Streamlit iframe."""
    import re as _re
    img_dir = ROOT / "themes" / "img"
    _mime = {"jpg":"image/jpeg","jpeg":"image/jpeg","png":"image/png",
             "gif":"image/gif","webp":"image/webp"}
    def _replace(m: "_re.Match") -> str:
        filename = m.group(1).split("/")[-1]
        path = img_dir / filename
        if not path.exists() and fallback:
            path = img_dir / fallback
        if path.exists():
            ext = path.suffix.lower().lstrip(".")
            mime = _mime.get(ext, "image/jpeg")
            b64 = __import__("base64").b64encode(path.read_bytes()).decode()
            return f'url("data:{mime};base64,{b64}")'
        return m.group(0)
    return _re.sub(r'url\("(img/[^"]+)"\)', _replace, html)

def _minecraft_step1_html(items: list, paths: list, uid: str, pause_ms: int) -> str:
    """Крок 1 Minecraft. Шаблон: reading_minecraft_step1_template_v2.html"""
    tmpl_path = ROOT / "themes" / "reading_minecraft_step1_template_v2.html"
    tmpl = tmpl_path.read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="minecraft.png")
    srcs = _build_srcs(paths)
    tmpl = tmpl.replace("{uid}", uid)
    tmpl = tmpl.replace("{srcs_js}",  json.dumps(srcs))
    tmpl = tmpl.replace("{items_js}", json.dumps(items))
    tmpl = tmpl.replace("{pause_ms}", str(pause_ms))
    return tmpl

def _minecraft_step2_audio_html(path: "Path | None") -> str:
    """Крок 2 Minecraft. Шаблон: reading_minecraft_step2_template_v2.html"""
    tmpl_path = ROOT / "themes" / "reading_minecraft_step2_template_v2.html"
    tmpl = tmpl_path.read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="minecraft.png")
    # Підставляємо аудіо
    if path and Path(path).exists():
        with open(path,"rb") as f: b64=base64.b64encode(f.read()).decode()
        ext = Path(path).suffix.lower().lstrip(".")
        mime = "audio/ogg" if ext=="ogg" else "audio/mpeg"
        audio_src = f"data:{mime};base64,{b64}"
    else:
        audio_src = ""
    tmpl = tmpl.replace("'{audio_b64_src}'", f"'{audio_src}'")
    # Приховуємо hotbar (кнопки вибору — у Streamlit зовні)
    tmpl = tmpl.replace(
        '<div class="sp2-choices"></div>',
        '<div class="sp2-choices" style="display:none"></div>')
    # Заглушки для choices/target (не використовуються без hotbar)
    tmpl = tmpl.replace("{choices_js}", '[]').replace("'{target}'", "''")
    return tmpl

# Моби для яєць призиву — циклічно по індексу пари
_MINECRAFT_MOBS = ["🐱","🐺","🐄","🐷","🐔","🐑","🐸","🐰","🐼","🦊","🐯","🐮"]

def _minecraft_step3a_html(pairs: list) -> str:
    """Крок 3А Minecraft. Шаблон: reading_minecraft_step3a_template_v2.html"""
    tmpl_path = ROOT / "themes" / "reading_minecraft_step3a_template_v2.html"
    tmpl = tmpl_path.read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="minecraft.png")
    pairs_js = json.dumps(pairs)
    tmpl = tmpl.replace("{pairs_js}", pairs_js)
    return tmpl

def _minecraft_step3_html(items: list, paths: list) -> str:
    """Крок 3Б Minecraft. Шаблон: reading_minecraft_step3b_template_v2.html"""
    tmpl_path = ROOT / "themes" / "reading_minecraft_step3b_template_v2.html"
    tmpl = tmpl_path.read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="minecraft.png")
    srcs = _build_srcs(paths)
    tmpl = tmpl.replace("{items_js}", json.dumps(items))
    tmpl = tmpl.replace("{srcs_js}",  json.dumps(srcs))
    return tmpl

def _bugs_step2_audio_html(path: "Path | None") -> str:
    """Крок 2 Bugs. Шаблон: reading_bugs_step2_template_v2.html"""
    tmpl_path = ROOT / "themes" / "reading_bugs_step2_template_v2.html"
    tmpl = tmpl_path.read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="bugs.png")
    if path and Path(path).exists():
        with open(path, "rb") as f: b64 = base64.b64encode(f.read()).decode()
        ext = Path(path).suffix.lower().lstrip(".")
        mime = "audio/ogg" if ext == "ogg" else "audio/mpeg"
        audio_src = f"data:{mime};base64,{b64}"
    else:
        audio_src = ""
    tmpl = tmpl.replace("'{audio_b64_src}'", f"'{audio_src}'")
    # Приховуємо choices-контейнер (вибір робиться через Streamlit)
    tmpl = tmpl.replace('<div class="sp2-choices"></div>',
                        '<div class="sp2-choices" style="display:none"></div>')
    tmpl = tmpl.replace("{choices_js}", "[]").replace("'{target}'", "''")
    return tmpl

_BUGS_INSECTS = ["🦋","🐝","🐞","🦗","🪲","🪳","🦟","🐛","🐜","🪰","🪱","🦂"]

def _bugs_step3a_html(pairs: list) -> str:
    """Крок 3А Bugs. Шаблон: reading_bugs_step3a_template_v2.html"""
    tmpl_path = ROOT / "themes" / "reading_bugs_step3a_template_v2.html"
    tmpl = tmpl_path.read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="bugs.png")
    tmpl = tmpl.replace("{pairs_js}", json.dumps(pairs))
    return tmpl
def _bugs_step3b_html(items: list, paths: list) -> str:
    """Крок 3Б Bugs. Шаблон: reading_bugs_step3b_template_v2.html"""
    tmpl_path = ROOT / "themes" / "reading_bugs_step3b_template_v2.html"
    tmpl = tmpl_path.read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="bugs.png")
    srcs = _build_srcs(paths)
    tmpl = tmpl.replace("{items_js}", json.dumps(items))
    tmpl = tmpl.replace("{srcs_js}",  json.dumps(srcs))
    return tmpl

def _bugs_step1_html(items: list, paths: list, uid: str, pause_ms: int) -> str:
    """Крок 1 Bugs. Шаблон: reading_bugs_step1_template_v2.html"""
    tmpl_path = ROOT / "themes" / "reading_bugs_step1_template_v2.html"
    tmpl = tmpl_path.read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="bugs.png")
    srcs = _build_srcs(paths)
    # {uid} зустрічається і в HTML id і в JS
    tmpl = tmpl.replace("{uid}", uid)
    tmpl = tmpl.replace("{srcs_js}",   json.dumps(srcs))
    tmpl = tmpl.replace("{items_js}",  json.dumps(items))
    tmpl = tmpl.replace("{pause_ms}",  str(pause_ms))
    return tmpl

_ROBOTS_ICONS = ["🤖","⚙️","🦾","🔧","💡","🛸","🔩","🖥️","📡","🎮","🔋","🪛"]

def _robots_step1_html(items: list, paths: list, uid: str, pause_ms: int) -> str:
    """Крок 1 Robots. Шаблон: reading_robots_step1_template_v2.html"""
    tmpl_path = ROOT / "themes" / "reading_robots_step1_template_v2.html"
    tmpl = tmpl_path.read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="robots.png")
    srcs = _build_srcs(paths)
    tmpl = tmpl.replace("{uid}", uid)
    tmpl = tmpl.replace("{srcs_js}",   json.dumps(srcs))
    tmpl = tmpl.replace("{items_js}",  json.dumps(items))
    tmpl = tmpl.replace("{pause_ms}",  str(pause_ms))
    return tmpl

def _robots_step2_audio_html(path: "Path | None") -> str:
    """Крок 2 Robots. Шаблон: reading_robots_step2_template_v2.html"""
    tmpl_path = ROOT / "themes" / "reading_robots_step2_template_v2.html"
    tmpl = tmpl_path.read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="robots.png")
    if path and Path(path).exists():
        with open(path, "rb") as f: b64 = base64.b64encode(f.read()).decode()
        ext = Path(path).suffix.lower().lstrip(".")
        mime = "audio/ogg" if ext == "ogg" else "audio/mpeg"
        audio_src = f"data:{mime};base64,{b64}"
    else:
        audio_src = ""
    tmpl = tmpl.replace("'{audio_b64_src}'", f"'{audio_src}'")
    tmpl = tmpl.replace('<div class="rob2-choices"></div>',
                        '<div class="rob2-choices" style="display:none"></div>')
    tmpl = tmpl.replace("{choices_js}", "[]").replace("'{target}'", "''")
    return tmpl

def _robots_step3a_html(pairs: list) -> str:
    """Крок 3А Robots. Шаблон: reading_robots_step3a_template_v2.html"""
    tmpl_path = ROOT / "themes" / "reading_robots_step3a_template_v2.html"
    tmpl = tmpl_path.read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="robots.png")
    tmpl = tmpl.replace("{pairs_js}", json.dumps(pairs))
    return tmpl

def _robots_step3b_html(items: list, paths: list) -> str:
    """Крок 3Б Robots. Шаблон: reading_robots_step3b_template_v2.html"""
    tmpl_path = ROOT / "themes" / "reading_robots_step3b_template_v2.html"
    tmpl = tmpl_path.read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="robots.png")
    srcs = _build_srcs(paths)
    tmpl = tmpl.replace("{items_js}", json.dumps(items))
    tmpl = tmpl.replace("{srcs_js}",  json.dumps(srcs))
    return tmpl

_FAIRIES_ICONS = ["🧚","✨","🌸","🦋","💫","🌙","🌺","🍄","🌈","💜","🔮","🪄"]

def _fairies_step1_html(items: list, paths: list, uid: str, pause_ms: int) -> str:
    """Крок 1 Fairies. Шаблон: reading_fairies_step1_template_v2.html"""
    tmpl_path = ROOT / "themes" / "reading_fairies_step1_template_v2.html"
    tmpl = tmpl_path.read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="fairies.png")
    srcs = _build_srcs(paths)
    tmpl = tmpl.replace("{uid}", uid)
    tmpl = tmpl.replace("{srcs_js}",   json.dumps(srcs))
    tmpl = tmpl.replace("{items_js}",  json.dumps(items))
    tmpl = tmpl.replace("{pause_ms}",  str(pause_ms))
    return tmpl

def _fairies_step2_audio_html(path: "Path | None") -> str:
    """Крок 2 Fairies. Шаблон: reading_fairies_step2_template_v2.html"""
    tmpl_path = ROOT / "themes" / "reading_fairies_step2_template_v2.html"
    tmpl = tmpl_path.read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="fairies.png")
    if path and Path(path).exists():
        with open(path, "rb") as f: b64 = base64.b64encode(f.read()).decode()
        ext = Path(path).suffix.lower().lstrip(".")
        mime = "audio/ogg" if ext == "ogg" else "audio/mpeg"
        audio_src = f"data:{mime};base64,{b64}"
    else:
        audio_src = ""
    tmpl = tmpl.replace("'{audio_b64_src}'", f"'{audio_src}'")
    tmpl = tmpl.replace('<div class="fae2-choices"></div>',
                        '<div class="fae2-choices" style="display:none"></div>')
    tmpl = tmpl.replace("{choices_js}", "[]").replace("'{target}'", "''")
    return tmpl

def _fairies_step3a_html(pairs: list) -> str:
    """Крок 3А Fairies. Шаблон: reading_fairies_step3a_template_v2.html"""
    tmpl_path = ROOT / "themes" / "reading_fairies_step3a_template_v2.html"
    tmpl = tmpl_path.read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="fairies.png")
    tmpl = tmpl.replace("{pairs_js}", json.dumps(pairs))
    return tmpl

def _fairies_step3b_html(items: list, paths: list) -> str:
    """Крок 3Б Fairies. Шаблон: reading_fairies_step3b_template_v2.html"""
    tmpl_path = ROOT / "themes" / "reading_fairies_step3b_template_v2.html"
    tmpl = tmpl_path.read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="fairies.png")
    srcs = _build_srcs(paths)
    tmpl = tmpl.replace("{items_js}", json.dumps(items))
    tmpl = tmpl.replace("{srcs_js}",  json.dumps(srcs))
    return tmpl

_DINOS_ICONS = ["🦕","🦖","🐊","🦎","🐉","🦴","🥚","🌿","🌋","🪨","🦷","🐾"]

def _dinosaurs_step1_html(items: list, paths: list, uid: str, pause_ms: int) -> str:
    """Крок 1 Dinosaurs. Шаблон: reading_dino_step1_template_v2.html"""
    tmpl_path = ROOT / "themes" / "reading_dino_step1_template_v2.html"
    tmpl = tmpl_path.read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="dinosaurs.png")
    srcs = _build_srcs(paths)
    tmpl = tmpl.replace("{uid}", uid)
    tmpl = tmpl.replace("{srcs_js}",   json.dumps(srcs))
    tmpl = tmpl.replace("{items_js}",  json.dumps(items))
    tmpl = tmpl.replace("{pause_ms}",  str(pause_ms))
    return tmpl

def _dinosaurs_step2_audio_html(path: "Path | None") -> str:
    """Крок 2 Dinosaurs. Шаблон: reading_dino_step2_template_v2.html"""
    tmpl_path = ROOT / "themes" / "reading_dino_step2_template_v2.html"
    tmpl = tmpl_path.read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="dinosaurs.png")
    if path and Path(path).exists():
        with open(path, "rb") as f: b64 = base64.b64encode(f.read()).decode()
        ext = Path(path).suffix.lower().lstrip(".")
        mime = "audio/ogg" if ext == "ogg" else "audio/mpeg"
        audio_src = f"data:{mime};base64,{b64}"
    else:
        audio_src = ""
    tmpl = tmpl.replace("'{audio_b64_src}'", f"'{audio_src}'")
    tmpl = tmpl.replace('<div class="dn2-choices"></div>',
                        '<div class="dn2-choices" style="display:none"></div>')
    tmpl = tmpl.replace("{choices_js}", "[]").replace("'{target}'", "''")
    return tmpl

def _dinosaurs_step3a_html(pairs: list) -> str:
    """Крок 3А Dinosaurs. Шаблон: reading_dino_step3a_template_v2.html"""
    tmpl_path = ROOT / "themes" / "reading_dino_step3a_template_v2.html"
    tmpl = tmpl_path.read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="dinosaurs.png")
    tmpl = tmpl.replace("{pairs_js}", json.dumps(pairs))
    return tmpl

def _dinosaurs_step3b_html(items: list, paths: list) -> str:
    """Крок 3Б Dinosaurs. Шаблон: reading_dino_step3b_template_v2.html"""
    tmpl_path = ROOT / "themes" / "reading_dino_step3b_template_v2.html"
    tmpl = tmpl_path.read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="dinosaurs.png")
    srcs = _build_srcs(paths)
    tmpl = tmpl.replace("{items_js}", json.dumps(items))
    tmpl = tmpl.replace("{srcs_js}",  json.dumps(srcs))
    return tmpl

_SPACE_SHIP_COLORS = ["#E53935","#1E88E5","#43A047","#FB8C00","#8E24AA","#00ACC1","#F4511E","#6D4C41"]

def _space_step1_html(items: list, paths: list, uid: str, pause_ms: int) -> str:
    """Крок 1 Space. Шаблон: reading_space_step1_template_v2.html"""
    tmpl_path = ROOT / "themes" / "reading_space_step1_template_v2.html"
    tmpl = tmpl_path.read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="space.png")
    srcs = _build_srcs(paths)
    tmpl = tmpl.replace("{uid}", uid)
    tmpl = tmpl.replace("{srcs_js}",   json.dumps(srcs))
    tmpl = tmpl.replace("{items_js}",  json.dumps(items))
    tmpl = tmpl.replace("{pause_ms}",  str(pause_ms))
    return tmpl

def _space_step2_audio_html(path: "Path | None") -> str:
    """Крок 2 Space. Шаблон: reading_space_step2_template_v2.html"""
    tmpl_path = ROOT / "themes" / "reading_space_step2_template_v2.html"
    tmpl = tmpl_path.read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="space.png")
    if path and Path(path).exists():
        with open(path, "rb") as f: b64 = base64.b64encode(f.read()).decode()
        ext = Path(path).suffix.lower().lstrip(".")
        mime = "audio/ogg" if ext == "ogg" else "audio/mpeg"
        audio_src = f"data:{mime};base64,{b64}"
    else:
        audio_src = ""
    tmpl = tmpl.replace("'{audio_b64_src}'", f"'{audio_src}'")
    tmpl = tmpl.replace('<div class="sp2-choices"></div>',
                        '<div class="sp2-choices" style="display:none"></div>')
    tmpl = tmpl.replace("{choices_js}", "[]").replace("'{target}'", "''")
    return tmpl

def _space_step3a_html(pairs: list) -> str:
    """Крок 3А Space. Шаблон: reading_space_step3a_template_v2.html"""
    tmpl_path = ROOT / "themes" / "reading_space_step3a_template_v2.html"
    tmpl = tmpl_path.read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="space.png")
    tmpl = tmpl.replace("{pairs_js}", json.dumps(pairs))
    return tmpl

def _space_step3b_html(items: list, paths: list) -> str:
    """Крок 3Б Space. Шаблон: reading_space_step3b_template_v2.html"""
    tmpl_path = ROOT / "themes" / "reading_space_step3b_template_v2.html"
    tmpl = tmpl_path.read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="space.png")
    srcs = _build_srcs(paths)
    tmpl = tmpl.replace("{items_js}", json.dumps(items))
    tmpl = tmpl.replace("{srcs_js}",  json.dumps(srcs))
    return tmpl

_POLICE_BADGES = ["🚔","🚨","👮","🏅","⭐","🔒","📻","🦺","🔦","🛡️","📋","🚧"]

def _police_step1_html(items: list, paths: list, uid: str, pause_ms: int) -> str:
    """Крок 1 Police. Шаблон: reading_police_step1_template_v2.html"""
    tmpl = (ROOT/"themes"/"reading_police_step1_template_v2.html").read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="police.png")
    srcs = _build_srcs(paths)
    tmpl = tmpl.replace("{uid}", uid)
    tmpl = tmpl.replace("{srcs_js}",   json.dumps(srcs))
    tmpl = tmpl.replace("{items_js}",  json.dumps(items))
    tmpl = tmpl.replace("{pause_ms}",  str(pause_ms))
    return tmpl

def _police_step2_audio_html(path: "Path | None") -> str:
    """Крок 2 Police. Шаблон: reading_police_step2_template_v2.html"""
    tmpl = (ROOT/"themes"/"reading_police_step2_template_v2.html").read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="police.png")
    if path and Path(path).exists():
        with open(path, "rb") as f: b64 = base64.b64encode(f.read()).decode()
        ext = Path(path).suffix.lower().lstrip(".")
        mime = "audio/ogg" if ext == "ogg" else "audio/mpeg"
        audio_src = f"data:{mime};base64,{b64}"
    else:
        audio_src = ""
    tmpl = tmpl.replace("'{{audio_b64_src}}'", f"'{audio_src}'")
    tmpl = tmpl.replace('<div class="pl2-choices"></div>',
                        '<div class="pl2-choices" style="display:none"></div>')
    tmpl = tmpl.replace("{choices_js}", "[]").replace("'{{target}}'", "''")
    return tmpl

def _police_step3a_html(pairs: list) -> str:
    """Крок 3А Police. Шаблон: reading_police_step3a_template_v2.html"""
    tmpl = (ROOT/"themes"/"reading_police_step3a_template_v2.html").read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="police.png")
    tmpl = tmpl.replace("{pairs_js}", json.dumps(pairs))
    return tmpl

def _police_step3b_html(items: list, paths: list) -> str:
    """Крок 3Б Police. Шаблон: reading_police_step3b_template_v2.html"""
    tmpl = (ROOT/"themes"/"reading_police_step3b_template_v2.html").read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    tmpl = _embed_bg_images(tmpl, fallback="police.png")
    srcs = _build_srcs(paths)
    tmpl = tmpl.replace("{items_js}", json.dumps(items))
    tmpl = tmpl.replace("{srcs_js}",  json.dumps(srcs))
    return tmpl

def _inject_minecraft_hotbar_css():
    """Minecraft-стиль для кнопок вибору (Крок 2). Глобальний inject."""
    st.markdown("""<style>
/* Minecraft choice buttons — кам'яний блок */
div[data-testid="stHorizontalBlock"] div[data-testid="stButton"] > button,
div[data-testid="stHorizontalBlock"] div[data-testid="stButton"] > button:focus {
    background: linear-gradient(160deg, #7C7C7C 0%, #575757 60%, #484848 100%) !important;
    color: #FFD54F !important;
    font-size: 2rem !important;
    font-family: 'Courier New', monospace !important;
    font-weight: 900 !important;
    border-radius: 3px !important;
    border: 2px solid #2a2a2a !important;
    box-shadow:
        inset 3px 3px 0 rgba(255,255,255,.22),
        inset -3px -3px 0 rgba(0,0,0,.50),
        0 6px 0 #1a1a1a !important;
    min-height: 80px !important;
    padding: 12px 8px !important;
    text-shadow: 2px 2px 0 #000, 0 0 8px rgba(255,213,79,.4) !important;
    letter-spacing: 1px !important;
    transition: none !important;
    image-rendering: pixelated !important;
}
div[data-testid="stHorizontalBlock"] div[data-testid="stButton"] > button:hover {
    background: linear-gradient(160deg, #9A9A9A 0%, #6F6F6F 60%, #5A5A5A 100%) !important;
    box-shadow:
        inset 3px 3px 0 rgba(255,255,255,.3),
        inset -3px -3px 0 rgba(0,0,0,.35),
        0 0 0 3px #FFD700,
        0 6px 0 #1a1a1a !important;
    color: #FFF176 !important;
}
div[data-testid="stHorizontalBlock"] div[data-testid="stButton"] > button:active {
    box-shadow:
        inset -3px -3px 0 rgba(255,255,255,.1),
        inset 3px 3px 0 rgba(0,0,0,.4),
        0 2px 0 #1a1a1a !important;
    transform: translateY(4px) !important;
    background: linear-gradient(160deg, #575757 0%, #484848 100%) !important;
}
</style>""", unsafe_allow_html=True)

def autoplaylist_html(items: list, paths: list, uid: str = "pl", pause_ms: int = 1400) -> str:
    theme_name = st.session_state.get("theme","bugs")

    # ── Тематичні HTML шаблони ──────────────────────────────────────────
    if theme_name == "minecraft" and (ROOT/"themes"/"minecraft_step1.html").exists():
        return _minecraft_step1_html(items, paths, uid, pause_ms)

    if theme_name == "bugs" and (ROOT/"themes"/"bugs_step1.html").exists():
        return _bugs_step1_html(items, paths, uid, pause_ms)
    if theme_name == "robots" and (ROOT/"themes"/"robots_step1.html").exists():
        return _robots_step1_html(items, paths, uid, pause_ms)
    if theme_name == "fairies" and (ROOT/"themes"/"fairies_step1.html").exists():
        return _fairies_step1_html(items, paths, uid, pause_ms)
    if theme_name == "dinosaurs" and (ROOT/"themes"/"reading_dino_step1_template_v2.html").exists():
        return _dinosaurs_step1_html(items, paths, uid, pause_ms)
    if theme_name == "space" and (ROOT/"themes"/"space_step1.html").exists():
        return _space_step1_html(items, paths, uid, pause_ms)
    if theme_name == "police" and (ROOT/"themes"/"police_step1.html").exists():
        return _police_step1_html(items, paths, uid, pause_ms)

    # ── Fallback: CSS-тема з _theme_step1 ──────────────────────────────
    srcs = _build_srcs(paths)
    t = T()
    tc = _theme_step1(theme_name, t)
    srcs_js, items_js = json.dumps(srcs), json.dumps(items)
    return f"""
<html><head>
<style>
  @import url('https://fonts.googleapis.com/css2?family=Nunito:wght@700;800;900&display=swap');
  body{{margin:0;padding:14px;background:{tc['bg']};font-family:Nunito,sans-serif;border-radius:18px;}}
  .wrapper{{border-radius:18px;padding:18px 14px;{tc['wrap_extra']}}}
  .mascot{{text-align:center;margin-bottom:8px;}}
  .stat{{color:{tc['font_color']};font-size:1.1rem;font-weight:700;font-family:Nunito,sans-serif;}}
  .grid{{display:flex;flex-wrap:wrap;gap:12px;justify-content:center;margin-top:14px;}}
  .card{{padding:14px 22px;font-size:2.8rem;font-weight:900;font-family:Nunito,sans-serif;
          cursor:default;transition:all .25s;user-select:none;text-align:center;
          {tc['card_default']}}}
  .card.active{{{tc['card_active']}}}
  .card.done{{{tc['card_done']}}}
</style>
</head><body>
<div class="wrapper">
  <div class="mascot">{tc['mascot_html']}</div>
  <div style="display:flex;align-items:center;gap:14px;flex-wrap:wrap;">
    <button id="btn-{uid}" onclick="toggle_{uid}()"
      style="background:{t['color']};color:white;border:none;
             padding:14px 30px;font-size:1.4rem;cursor:pointer;
             font-family:Nunito,sans-serif;font-weight:800;
             box-shadow:0 4px 10px rgba(0,0,0,.3);{tc['btn_extra']}">▶ Грати!</button>
    <span id="stat-{uid}" class="stat"></span>
  </div>
  <div class="grid" id="words-{uid}"></div>
</div>
<script>
(function(){{
  const srcs={srcs_js},items={items_js},uid='{uid}',ms={pause_ms},n=srcs.length;
  let cur=-1,playing=false,aud=null,tmr=null;
  const wd=document.getElementById('words-'+uid);
  items.forEach((w,i)=>{{
    const d=document.createElement('div');
    d.className='card';d.id='w-'+uid+'-'+i;d.textContent=w;
    wd.appendChild(d);
  }});
  function hl(i,s){{
    const d=document.getElementById('w-'+uid+'-'+i); if(!d) return;
    d.className='card'+(s==='active'?' active':s==='done'?' done':'');
  }}
  function stop(){{
    if(aud){{try{{aud.pause();}}catch(e){{}}}}
    if(tmr){{clearTimeout(tmr);tmr=null;}}
    playing=false;cur=-1;
    document.getElementById('btn-'+uid).textContent='▶ Грати!';
    document.getElementById('stat-'+uid).textContent='';
  }}
  function playIdx(i){{
    if(i>=n){{stop();document.getElementById('stat-'+uid).textContent='✓ Готово!';for(let j=0;j<n;j++)hl(j,'done');return;}}
    cur=i;playing=true;
    for(let j=0;j<i;j++)hl(j,'done');hl(i,'active');
    document.getElementById('stat-'+uid).textContent=(i+1)+' / '+n;
    if(!srcs[i]){{tmr=setTimeout(()=>playIdx(i+1),ms);return;}}
    aud.src=srcs[i];
    const p=aud.play();
    if(p&&p.catch)p.catch(()=>{{tmr=setTimeout(()=>playIdx(i+1),300);}});
  }}
  window['toggle_'+uid]=function(){{
    if(!aud){{
      aud=new Audio();aud.preload='auto';
      aud.addEventListener('ended',()=>{{hl(cur,'done');tmr=setTimeout(()=>playIdx(cur+1),ms);}});
      aud.addEventListener('error',()=>{{tmr=setTimeout(()=>playIdx(cur+1),300);}});
    }}
    if(playing){{stop();}}
    else{{document.getElementById('btn-'+uid).textContent='■ Стоп';playIdx(0);}}
  }};
}})();
</script>
</body></html>"""

def preload_audio(items: list, lang: str, type_: str, ck: str) -> list:
    if ck in st.session_state:
        return [Path(p) if p else None for p in st.session_state[ck]]
    with st.spinner("🎵 Готуємо аудіо..."):
        paths = [get_audio_for_item(it, lang, type_) for it in items]
    st.session_state[ck] = [str(p) if p else None for p in paths]
    return paths

# ══════════════════════════════════════════════════════════════════════════
# Екран: Головна
# ══════════════════════════════════════════════════════════════════════════


# ══════════════════════════════════════════════════════════════════════════
# Екран 1: Вибір мови
# ══════════════════════════════════════════════════════════════════════════

def screen_lang():
    t = T()
    lang = st.session_state.get("lang", "")

    st.markdown(
        f'<div style="text-align:center;padding:16px 0 8px">'
        f'<div style="font-size:5rem">{t["mascot"]}</div>'
        f'<h1 class="kid-title">Вчимося читати!</h1>'
        f'<p style="color:#888;font-size:1rem;margin:4px 0 0">'
        f'Крок 1 — оберіть мову навчання</p>'
        f'</div>', unsafe_allow_html=True)

    st.markdown("### 🌍 Оберіть мову")

    lang_items = list(LANG_LABELS.items())
    N = 4
    for row_start in range(0, len(lang_items), N):
        row = lang_items[row_start:row_start + N]
        cols = st.columns(N)
        for ci, (k, label) in enumerate(row):
            color = LANG_COLORS.get(k, "#455A64")
            with cols[ci]:
                sel = (lang == k)
                uid = f"lang-{k}"
                st.markdown(
                    f'<style>.cb-{uid}>div>button{{'
                    f'border-radius:14px!important;width:100%!important;'
                    f'font-family:Nunito,sans-serif!important;font-weight:800!important;'
                    f'font-size:.95rem!important;padding:14px 4px!important;'
                    f'{"background:"+color+"!important;color:white!important;border:2.5px solid "+color+"!important;box-shadow:0 4px 14px rgba(0,0,0,.22)!important;transform:translateY(-2px)!important;" if sel else "background:white!important;color:#333!important;border:2px solid "+color+"!important;"}'
                    f'}}</style><div class="cb-{uid}">',
                    unsafe_allow_html=True)
                if st.button(label, key=f"lang_{k}", use_container_width=True):
                    st.session_state["lang"] = k
                    st.rerun()
                st.markdown('</div>', unsafe_allow_html=True)

    st.markdown("<div style='height:16px'></div>", unsafe_allow_html=True)
    if lang:
        chosen = LANG_LABELS.get(lang, lang)
        if st.button(f"Далі: {chosen}  →", type="primary",
                     use_container_width=True, key="lang_next"):
            st.session_state["screen"] = "setup"
            st.rerun()

# ══════════════════════════════════════════════════════════════════════════
# Екран 2: Що вивчаємо + Тема
# ══════════════════════════════════════════════════════════════════════════

def screen_setup():
    lang  = st.session_state.get("lang", "ru")
    type_ = st.session_state.get("type", "")
    theme = st.session_state.get("theme", "bugs")

    if st.button("← Змінити мову", key="back_lang"):
        st.session_state["screen"] = "home"; st.rerun()

    chosen_lang = LANG_LABELS.get(lang, lang)
    st.markdown(
        f'<p style="text-align:center;color:#888;margin:4px 0 18px">'
        f'Мова: <b>{chosen_lang}</b> &nbsp;|&nbsp; Крок 2 — що вивчаємо</p>',
        unsafe_allow_html=True)

    st.markdown("### 📚 Що вивчаємо?")
    type_configs = {
        "letters":   ("🔤", "Букви\nАлфавіт",   "#7B1FA2"),
        "syllables": ("🔠", "Склади\nЗлиття",    "#E65100"),
        "words":     ("📝", "Слова\nЧитання",    "#1565C0"),
    }
    cols2 = st.columns(3)
    for i, (k, (ico, label, color)) in enumerate(type_configs.items()):
        with cols2[i]:
            sel = (type_ == k)
            uid = f"type-{k}"
            st.markdown(
                f'<style>.cb-{uid}>div>button{{'
                f'border-radius:14px!important;width:100%!important;'
                f'font-family:Nunito,sans-serif!important;font-weight:800!important;'
                f'font-size:.95rem!important;padding:16px 8px!important;'
                f'white-space:pre-wrap!important;line-height:1.4!important;'
                f'{"background:"+color+"!important;color:white!important;border:2.5px solid "+color+"!important;box-shadow:0 4px 14px rgba(0,0,0,.22)!important;transform:translateY(-2px)!important;" if sel else "background:white!important;color:#333!important;border:2px solid "+color+"!important;"}'
                f'}}</style><div class="cb-{uid}">',
                unsafe_allow_html=True)
            if st.button(f"{ico}  {label}", key=f"type_{k}", use_container_width=True):
                st.session_state["type"] = k; st.rerun()
            st.markdown('</div>', unsafe_allow_html=True)

    st.markdown("### 🎨 Тема")
    theme_list = list(THEMES.items())
    N_TH = 4
    for row_start in range(0, len(theme_list), N_TH):
        row = theme_list[row_start:row_start + N_TH]
        cols = st.columns(N_TH)
        for ci, (k, td) in enumerate(row):
            with cols[ci]:
                sel = (theme == k)
                color = td["color"]
                uid = f"th-{k}"
                name = td["label"].split(" ", 1)[-1]
                st.markdown(
                    f'<style>.cb-{uid}>div>button{{'
                    f'border-radius:14px!important;width:100%!important;'
                    f'font-family:Nunito,sans-serif!important;font-weight:800!important;'
                    f'font-size:.85rem!important;padding:12px 4px!important;'
                    f'white-space:pre-wrap!important;line-height:1.4!important;'
                    f'{"background:"+color+"!important;color:white!important;border:2.5px solid "+color+"!important;box-shadow:0 4px 14px rgba(0,0,0,.22)!important;transform:translateY(-2px)!important;" if sel else "background:white!important;color:#333!important;border:2px solid "+color+"!important;"}'
                    f'}}</style><div class="cb-{uid}">',
                    unsafe_allow_html=True)
                if st.button(f'{td["mascot"]}\n{name}', key=f"th_{k}", use_container_width=True):
                    st.session_state["theme"] = k; st.rerun()
                st.markdown('</div>', unsafe_allow_html=True)

    st.markdown("<div style='height:16px'></div>", unsafe_allow_html=True)
    if type_:
        if st.button("▶  Обрати урок!", type="primary",
                     use_container_width=True, key="go_picker"):
            st.session_state["screen"] = "picker"; st.rerun()
    else:
        st.info("👆 Оберіть, що вивчаємо, щоб продовжити.")


# ══════════════════════════════════════════════════════════════════════════
# Екран: Вибір уроку
# ══════════════════════════════════════════════════════════════════════════

def screen_picker():
    lang  = st.session_state.get("lang","ru")
    type_ = st.session_state.get("type","letters")
    t     = T()

    df = load_data(lang, type_)
    if df.empty:
        st.error("❌ Дані не знайдено. Перевір файл data/reading_kids.xlsx")
        if st.button("← Назад"): st.session_state["screen"]="setup"; st.rerun()
        return

    lessons   = sorted(df["lesson_id"].unique())
    type_name = {"letters":"Букви","syllables":"Склади","words":"Слова"}.get(type_,"")
    completed = st.session_state.get("completed_lessons",set())

    st.markdown(f'<h2 class="kid-title">{LANG_LABELS[lang]} · {type_name}</h2>'
                f'<p style="color:#888;font-size:1rem;margin:2px 0 14px">'
                f'Обери урок {t["mascot"]}</p>', unsafe_allow_html=True)

    per_row = 5
    for start in range(0,len(lessons),per_row):
        chunk = lessons[start:start+per_row]
        cols  = st.columns(len(chunk))
        for j,lid in enumerate(chunk):
            with cols[j]:
                done  = lid in completed
                label = f"{t['win']}\n{lid}" if done else str(lid)
                if st.button(label,key=f"lid_{lid}",use_container_width=True,type="primary"):
                    rows = df[df["lesson_id"]==lid].reset_index(drop=True)
                    for k in list(st.session_state.keys()):
                        if k.startswith(("s1_","s2_","s3_","apl_")):
                            del st.session_state[k]
                    st.session_state.update({
                        "screen":"lesson","lesson_id":lid,
                        "lesson_rows":rows,"step":1,"stars":0
                    })
                    st.rerun()

    st.markdown("---")
    if st.button("← Назад",key="picker_back"):
        st.session_state["screen"]="setup"; st.rerun()

# ══════════════════════════════════════════════════════════════════════════
# Крок 3: Гра «Знайди однакові картки» (Memory)
# ══════════════════════════════════════════════════════════════════════════

def _memory_game_html(top_cards: list, bot_cards: list, srcs_dict: dict,
                      theme_color: str, theme_mascot: str) -> str:
    """Рендерить шаблон memory_game.html."""
    tmpl_path = ROOT / "themes" / "memory_game.html"
    tmpl = tmpl_path.read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")

    all_texts = [c["text"] for c in top_cards + bot_cards]
    max_len = max((len(t) for t in all_texts), default=1)
    if max_len <= 2:
        font_size = "2.2rem"
    elif max_len <= 5:
        font_size = "1.5rem"
    else:
        font_size = "1.1rem"

    n_pairs  = len(top_cards)
    row_cols = str(min(n_pairs, 4))
    theme_name = st.session_state.get("theme", "bugs")
    bg_src   = _get_theme_bg_src(theme_name)

    tmpl = tmpl.replace("{top_js}",      json.dumps(top_cards, ensure_ascii=False))
    tmpl = tmpl.replace("{bot_js}",      json.dumps(bot_cards, ensure_ascii=False))
    tmpl = tmpl.replace("{srcs_js}",     json.dumps(srcs_dict))
    tmpl = tmpl.replace("{n_pairs}",     str(n_pairs))
    tmpl = tmpl.replace("{row_cols}",    row_cols)
    tmpl = tmpl.replace("{theme_color}", theme_color)
    tmpl = tmpl.replace("{theme_mascot}",theme_mascot)
    tmpl = tmpl.replace("{font_size}",   font_size)
    tmpl = tmpl.replace("{bg_src}",      bg_src)
    return tmpl


def do_memory_game() -> bool:
    """Крок 4: Memory-гра «З'єднай пари».
    Зверху — всі фрази уроку (видимі), знизу — ті ж фрази перемішані.
    Повертає True коли гравець натиснув «Далі».
    """
    lang   = st.session_state["lang"]
    type_  = st.session_state["type"]
    rows   = st.session_state["lesson_rows"]

    td          = THEMES.get(st.session_state.get("theme", "bugs"), THEMES["bugs"])
    theme_color = td.get("color", "#6A1B9A")
    mascot      = td.get("mascot", "🎮")

    MAX_PAIRS = 8
    import random as _rnd

    # стабільні seed-и за ключем уроку
    seed_base = f"mem_seed_{st.session_state.get('lesson_id','')}"
    if seed_base not in st.session_state:
        st.session_state[seed_base] = _rnd.randint(0, 9999)
    seed = st.session_state[seed_base]

    # ── підготовка карток ─────────────────────────────────────────────
    if type_ == "letters":
        pairs  = get_pairs(rows, lang)[:MAX_PAIRS]
        items_top = [p[0] for p in pairs]   # верхній регістр (зверху)
        items_bot = [p[1] for p in pairs]   # нижній регістр (знизу)
        # аудіо — для верхнього регістру (pid = індекс пари)
        ck    = f"mem_audio_{lang}_{''.join(items_top[:4])}"
        paths = preload_audio(items_top, lang, type_, ck)
    else:
        items = get_items(rows, lang, type_)[:MAX_PAIRS]
        items_top = items[:]
        items_bot = items[:]
        ck    = f"mem_audio_{lang}_{''.join(items[:4])}"
        paths = preload_audio(items, lang, type_, ck)

    if not items_top:
        return True

    srcs   = _build_srcs(paths)
    srcs_d = {i: srcs[i] for i in range(len(srcs))}

    # top — перемішуємо seed
    _rnd.seed(seed)
    top_order = list(range(len(items_top)))
    _rnd.shuffle(top_order)
    top_cards = [{"text": items_top[i], "pid": i} for i in top_order]

    # bot — перемішуємо seed+1 (інший порядок)
    _rnd.seed(seed + 1)
    bot_order = list(range(len(items_bot)))
    _rnd.shuffle(bot_order)
    bot_cards = [{"text": items_bot[i], "pid": i} for i in bot_order]

    html   = _memory_game_html(top_cards, bot_cards, srcs_d, theme_color, mascot)
    n_rows = ((len(top_cards) + 3) // 4) * 2   # два розділи
    height = max(400, n_rows * 120 + 160)
    components.html(html, height=height, scrolling=False)

    if st.button("✅ Знайшов усі пари! Далі →",
                 type="primary", use_container_width=True, key="mem_done"):
        if not st.session_state.get("mem_stars_given"):
            st.session_state["stars"] = st.session_state.get("stars", 0) + 2
            st.session_state["mem_stars_given"] = True
        return True
    return False


# ══════════════════════════════════════════════════════════════════════════
# Крок 1: Слухай і повторюй
# ══════════════════════════════════════════════════════════════════════════

def do_step1() -> bool:
    lang  = st.session_state["lang"]
    type_ = st.session_state["type"]
    rows  = st.session_state["lesson_rows"]

    items = get_items(rows, lang, type_)
    if not items: return True

    ck    = f"apl_{lang}_{type_}_{''.join(items[:3])}"
    paths = preload_audio(items, lang, type_, ck)

    st.markdown('<div class="kid-card">'
                '<div style="font-size:2rem">🎧 Listen & repeat!</div>'
                '<div style="color:#888;font-size:1rem;margin-top:6px">'
                'Press ▶ Play · listen · repeat aloud 🗣</div>'
                '</div>', unsafe_allow_html=True)

    theme_name = st.session_state.get("theme", "bugs")
    themed = theme_name in ("minecraft", "bugs", "robots", "fairies", "dinosaurs", "space", "police")
    height = 640 if themed else min(220 + len(items)*68, 650)
    components.html(autoplaylist_html(items, paths, uid="s1pl", pause_ms=1300),
                    height=height, scrolling=not themed)

    st.markdown('<div style="height:8px"></div>', unsafe_allow_html=True)
    if st.button("✅ Done! Next →",type="primary",use_container_width=True,key="s1_done"):
        st.session_state["stars"] = st.session_state.get("stars",0)+1
        return True
    return False

# ══════════════════════════════════════════════════════════════════════════
# Крок 2: Послухай і знайди
# ══════════════════════════════════════════════════════════════════════════

def do_step2() -> bool:
    lang  = st.session_state["lang"]
    type_ = st.session_state["type"]
    rows  = st.session_state["lesson_rows"]
    t     = T()

    items   = get_items(rows, lang, type_)

    if "s2_queue" not in st.session_state:
        q = list(items); random.shuffle(q)
        st.session_state.update({"s2_queue":q,"s2_ptr":0,"s2_score":0,"s2_last":None})

    queue = st.session_state["s2_queue"]
    ptr   = st.session_state["s2_ptr"]
    score = st.session_state["s2_score"]
    last  = st.session_state["s2_last"]

    # ── Всі питання пройдено ──
    if ptr >= len(queue):
        pct   = round(score/len(queue)*100) if queue else 100
        emoji = "🎉" if pct>=70 else "👍"
        st.markdown(f'<div class="kid-card celebrate">'
                    f'<div style="font-size:3rem">{emoji}</div>'
                    f'<div style="font-size:2.5rem;font-weight:800">{score}/{len(queue)} correct!</div>'
                    f'<div style="font-size:1.5rem;color:{t["color"]};margin-top:6px">{pct}%</div>'
                    f'</div>', unsafe_allow_html=True)
        if not st.session_state.get("s2_bdone"):
            bonus = 2 if pct>=70 else 1
            st.session_state["stars"] = st.session_state.get("stars",0)+bonus
            st.session_state["s2_bdone"] = True
        st.markdown(f'<div style="text-align:center;font-size:2rem">{"⭐"*st.session_state.get("stars",0)}</div>',
                    unsafe_allow_html=True)
        if st.button("✅ Next →",type="primary",use_container_width=True,key="s2_done"):
            return True
        return False

    target = queue[ptr]

    # Кешуємо варіанти
    ck = f"s2_ch_{ptr}"
    if ck not in st.session_state:
        dist = [x for x in items if x.strip()!=target.strip()]
        random.shuffle(dist)
        ch = list(dict.fromkeys(dist[:3]+[target]))  # до 4, без дублів
        random.shuffle(ch)
        st.session_state[ck] = ch
    choices = st.session_state[ck]

    # Аудіо
    ak = f"s2_au_{ptr}"
    if ak not in st.session_state:
        st.session_state[ak] = get_audio_for_item(target, lang, type_)
    path = st.session_state[ak]

    st.markdown(f'<div class="kid-card">'
                f'<div style="font-size:1.5rem">🎯 Listen & find!</div>'
                f'<div style="color:{t["color"]};font-size:1.2rem;font-weight:800;margin-top:4px">'
                f'{ptr+1} / {len(queue)}</div></div>', unsafe_allow_html=True)

    if last:
        status,prev = last
        if status=="correct": st.success(f"✓ Correct! {t['win']}")
        else: st.error(f"✗ Wrong. Answer: **{prev}**")
        st.session_state["s2_last"]=None

    theme_name = st.session_state.get("theme","bugs")

    # ── Аудіо ────────────────────────────────────────────────────────────
    if theme_name == "minecraft" and (ROOT/"themes"/"minecraft_step2.html").exists():
        # Minecraft: chest + диск-програвач
        components.html(_minecraft_step2_audio_html(path), height=640)
        _inject_minecraft_hotbar_css()
        cols = st.columns(len(choices))
        for i,ch in enumerate(choices):
            with cols[i]:
                if st.button(ch, key=f"s2_ch_{ptr}_{i}", use_container_width=True):
                    ok = ch.strip()==target.strip()
                    st.session_state["s2_score"] = score+(1 if ok else 0)
                    st.session_state["s2_ptr"]   = ptr+1
                    st.session_state["s2_last"]  = ("correct" if ok else "wrong", target)
                    st.rerun()
    elif theme_name == "bugs" and (ROOT/"themes"/"bugs_step2.html").exists():
        # Bugs: квітка + бджілка + стільникова кнопка
        components.html(_bugs_step2_audio_html(path), height=640)
        cols = st.columns(len(choices))
        for i,ch in enumerate(choices):
            with cols[i]:
                if st.button(ch, key=f"s2_ch_{ptr}_{i}", use_container_width=True):
                    ok = ch.strip()==target.strip()
                    st.session_state["s2_score"] = score+(1 if ok else 0)
                    st.session_state["s2_ptr"]   = ptr+1
                    st.session_state["s2_last"]  = ("correct" if ok else "wrong", target)
                    st.rerun()
    elif theme_name == "robots" and (ROOT/"themes"/"robots_step2.html").exists():
        # Robots: монітор-еквалайзер + термінали
        components.html(_robots_step2_audio_html(path), height=640)
        cols = st.columns(len(choices))
        for i,ch in enumerate(choices):
            with cols[i]:
                if st.button(ch, key=f"s2_ch_{ptr}_{i}", use_container_width=True):
                    ok = ch.strip()==target.strip()
                    st.session_state["s2_score"] = score+(1 if ok else 0)
                    st.session_state["s2_ptr"]   = ptr+1
                    st.session_state["s2_last"]  = ("correct" if ok else "wrong", target)
                    st.rerun()
    elif theme_name == "fairies" and (ROOT/"themes"/"fairies_step2.html").exists():
        # Fairies: чарівна квітка + фея
        components.html(_fairies_step2_audio_html(path), height=640)
        cols = st.columns(len(choices))
        for i,ch in enumerate(choices):
            with cols[i]:
                if st.button(ch, key=f"s2_ch_{ptr}_{i}", use_container_width=True):
                    ok = ch.strip()==target.strip()
                    st.session_state["s2_score"] = score+(1 if ok else 0)
                    st.session_state["s2_ptr"]   = ptr+1
                    st.session_state["s2_last"]  = ("correct" if ok else "wrong", target)
                    st.rerun()
    elif theme_name == "dinosaurs" and (ROOT/"themes"/"reading_dino_step2_template_v2.html").exists():
        components.html(_dinosaurs_step2_audio_html(path), height=640)
        cols = st.columns(len(choices))
        for i,ch in enumerate(choices):
            with cols[i]:
                if st.button(ch, key=f"s2_ch_{ptr}_{i}", use_container_width=True):
                    ok = ch.strip()==target.strip()
                    st.session_state["s2_score"] = score+(1 if ok else 0)
                    st.session_state["s2_ptr"]   = ptr+1
                    st.session_state["s2_last"]  = ("correct" if ok else "wrong", target)
                    st.rerun()
    elif theme_name == "space" and (ROOT/"themes"/"space_step2.html").exists():
        components.html(_space_step2_audio_html(path), height=640)
        cols = st.columns(len(choices))
        for i,ch in enumerate(choices):
            with cols[i]:
                if st.button(ch, key=f"s2_ch_{ptr}_{i}", use_container_width=True):
                    ok = ch.strip()==target.strip()
                    st.session_state["s2_score"] = score+(1 if ok else 0)
                    st.session_state["s2_ptr"]   = ptr+1
                    st.session_state["s2_last"]  = ("correct" if ok else "wrong", target)
                    st.rerun()
    elif theme_name == "police" and (ROOT/"themes"/"police_step2.html").exists():
        components.html(_police_step2_audio_html(path), height=640)
        cols = st.columns(len(choices))
        for i,ch in enumerate(choices):
            with cols[i]:
                if st.button(ch, key=f"s2_ch_{ptr}_{i}", use_container_width=True):
                    ok = ch.strip()==target.strip()
                    st.session_state["s2_score"] = score+(1 if ok else 0)
                    st.session_state["s2_ptr"]   = ptr+1
                    st.session_state["s2_last"]  = ("correct" if ok else "wrong", target)
                    st.rerun()
    else:
        # Стандартний аудіо iframe
        if path and Path(path).exists():
            with open(path,"rb") as f: b64=base64.b64encode(f.read()).decode()
            ext=Path(path).suffix.lower().lstrip(".")
            mime="audio/ogg" if ext=="ogg" else "audio/mpeg"
            components.html(f"""
<div style="font-family:Nunito,sans-serif;text-align:center;padding:6px 0">
  <audio id="s2aud" autoplay>
    <source src="data:{mime};base64,{b64}" type="{mime}">
  </audio>
  <button onclick="var a=document.getElementById('s2aud');a.currentTime=0;a.play();"
    style="background:{t['color']};color:white;border:none;border-radius:14px;
           padding:12px 30px;font-size:1.2rem;cursor:pointer;
           font-family:Nunito,sans-serif;font-weight:800;
           box-shadow:0 4px 10px rgba(0,0,0,.2)">
    🔊 Ще раз
  </button>
</div>""", height=85)
        else:
            st.caption("⚠️ Аудіо недоступне")

        st.markdown('<div style="height:8px"></div>', unsafe_allow_html=True)
        cols = st.columns(2)
        for i,ch in enumerate(choices):
            with cols[i%2]:
                st.markdown('<div class="big-choice">',unsafe_allow_html=True)
                if st.button(ch,key=f"s2_ch_{ptr}_{i}",use_container_width=True):
                    ok = ch.strip()==target.strip()
                    st.session_state["s2_score"] = score+(1 if ok else 0)
                    st.session_state["s2_ptr"]   = ptr+1
                    st.session_state["s2_last"]  = ("correct" if ok else "wrong", target)
                    st.rerun()
                st.markdown('</div>',unsafe_allow_html=True)

    return False

# ══════════════════════════════════════════════════════════════════════════
# Крок 3А: З'єднай велику і малу літеру
# ══════════════════════════════════════════════════════════════════════════

def do_step3_letters() -> bool:
    lang    = st.session_state["lang"]
    rows    = st.session_state["lesson_rows"]
    t       = T()
    pairs   = get_pairs(rows, lang)
    matched = st.session_state.get("s3_matched",{})
    theme_name = st.session_state.get("theme","bugs")

    # ── Minecraft: повноцінний HTML компонент ─────────────────────────────
    if theme_name == "minecraft" and (ROOT/"themes"/"minecraft_step3a.html").exists():
        # Компонент сам відображає весь процес з'єднання.
        # postMessage({done:true}) з iframe Streamlit не ловить —
        # тому даємо кнопку «Далі» одразу, гравець натискає після completion banner.
        if not st.session_state.get("s3a_mc_shown"):
            st.session_state["s3a_mc_shown"] = True
        pair_list = [[u, l] for u, l in pairs]
        components.html(_minecraft_step3a_html(pair_list), height=660, scrolling=False)
        if st.button("✅ Done! Next →", type="primary",
                     use_container_width=True, key="s3_done"):
            if not st.session_state.get("s3_bdone"):
                st.session_state["stars"] = st.session_state.get("stars",0)+2
                st.session_state["s3_bdone"] = True
            return True
        return False

    if theme_name == "bugs" and (ROOT/"themes"/"bugs_step3.html").exists():
        pair_list = [[u, l] for u, l in pairs]
        components.html(_bugs_step3a_html(pair_list), height=660, scrolling=False)
        if st.button("✅ Done! Next →", type="primary",
                     use_container_width=True, key="s3_done"):
            if not st.session_state.get("s3_bdone"):
                st.session_state["stars"] = st.session_state.get("stars",0)+2
                st.session_state["s3_bdone"] = True
            return True
        return False

    if theme_name == "robots" and (ROOT/"themes"/"robots_step3a.html").exists():
        pair_list = [[u, l] for u, l in pairs]
        components.html(_robots_step3a_html(pair_list), height=660, scrolling=False)
        if st.button("✅ З'єднав усі пари! Далі →", type="primary",
                     use_container_width=True, key="s3_done"):
            if not st.session_state.get("s3_bdone"):
                st.session_state["stars"] = st.session_state.get("stars",0)+2
                st.session_state["s3_bdone"] = True
            return True
        return False

    if theme_name == "fairies" and (ROOT/"themes"/"fairies_step3a.html").exists():
        pair_list = [[u, l] for u, l in pairs]
        components.html(_fairies_step3a_html(pair_list), height=660, scrolling=False)
        if st.button("✅ З'єднала всі пари! Далі →", type="primary",
                     use_container_width=True, key="s3_done"):
            if not st.session_state.get("s3_bdone"):
                st.session_state["stars"] = st.session_state.get("stars",0)+2
                st.session_state["s3_bdone"] = True
            return True
        return False

    if theme_name == "dinosaurs" and (ROOT/"themes"/"reading_dino_step3a_template_v2.html").exists():
        pair_list = [[u, l] for u, l in pairs]
        components.html(_dinosaurs_step3a_html(pair_list), height=660, scrolling=False)
        if st.button("✅ З'єднав усі пари! Далі →", type="primary",
                     use_container_width=True, key="s3_done"):
            if not st.session_state.get("s3_bdone"):
                st.session_state["stars"] = st.session_state.get("stars",0)+2
                st.session_state["s3_bdone"] = True
            return True
        return False

    if theme_name == "space" and (ROOT/"themes"/"space_step3a.html").exists():
        pair_list = [[u, l] for u, l in pairs]
        components.html(_space_step3a_html(pair_list), height=660, scrolling=False)
        if st.button("✅ З'єднав усі пари! Далі →", type="primary",
                     use_container_width=True, key="s3_done"):
            if not st.session_state.get("s3_bdone"):
                st.session_state["stars"] = st.session_state.get("stars",0)+2
                st.session_state["s3_bdone"] = True
            return True
        return False
    if theme_name == "police" and (ROOT/"themes"/"police_step3a.html").exists():
        pair_list = [[u, l] for u, l in pairs]
        components.html(_police_step3a_html(pair_list), height=660, scrolling=False)
        if st.button("✅ Done! Next →", type="primary",
                     use_container_width=True, key="s3_done"):
            if not st.session_state.get("s3_bdone"):
                st.session_state["stars"] = st.session_state.get("stars",0)+2
                st.session_state["s3_bdone"] = True
            return True
        return False

    if len(matched)>=len(pairs):
        st.markdown('<div class="kid-card celebrate">'
                    '<div style="font-size:3.5rem">🎉</div>'
                    '<div style="font-size:2.5rem;font-weight:800">All pairs matched!</div>'
                    '</div>', unsafe_allow_html=True)
        if not st.session_state.get("s3_bdone"):
            st.session_state["stars"]=st.session_state.get("stars",0)+2
            st.session_state["s3_bdone"]=True
        st.markdown(f'<div style="text-align:center;font-size:2rem">{"⭐"*st.session_state.get("stars",0)}</div>',
                    unsafe_allow_html=True)
        if st.button("✅ Next →",type="primary",use_container_width=True,key="s3_done"):
            return True
        return False

    selected = st.session_state.get("s3_sel")

    if "s3_ups" not in st.session_state:
        ups=[p[0] for p in pairs]; los=[p[1] for p in pairs]
        random.shuffle(ups); random.shuffle(los)
        st.session_state["s3_ups"]=ups; st.session_state["s3_los"]=los

    uppers   = st.session_state["s3_ups"]
    lowers   = st.session_state["s3_los"]
    pair_map = {up:lo for up,lo in pairs}

    st.markdown('<div class="kid-card">'
                '<div style="font-size:1.5rem">🔗 Match pairs!</div>'
                '<div style="color:#888;font-size:1rem;margin-top:4px">'
                'Tap uppercase, then tap lowercase</div>'
                '</div>', unsafe_allow_html=True)

    if matched:
        html="".join(f'<span style="background:#E8F5E9;border:2px solid #4CAF50;'
                     f'border-radius:12px;padding:8px 16px;font-size:2rem;font-weight:800;'
                     f'margin:4px;display:inline-block">{u}↔{l} ✓</span>'
                     for u,l in matched.items())
        st.markdown(f'<div style="text-align:center;margin:8px 0;flex-wrap:wrap">{html}</div>',
                    unsafe_allow_html=True)

    rem_up = [u for u in uppers if u not in matched]
    rem_lo = [l for l in lowers if l not in matched.values()]

    if selected: st.info(f"Selected: **{selected}** → tap lowercase!")

    st.markdown("**🔠 Uppercase:**")
    n=len(rem_up)
    if n:
        cols=st.columns(min(n,6))
        for i,up in enumerate(rem_up):
            with cols[i%min(n,6)]:
                is_sel=selected==up
                if st.button(up,key=f"s3u_{up}",use_container_width=True,
                             type="primary" if is_sel else "secondary"):
                    st.session_state["s3_sel"]=None if is_sel else up; st.rerun()

    st.markdown("**🔡 Lowercase:**")
    m=len(rem_lo)
    if m:
        cols=st.columns(min(m,6))
        for i,lo in enumerate(rem_lo):
            with cols[i%min(m,6)]:
                if st.button(lo,key=f"s3l_{lo}",use_container_width=True):
                    if not selected:
                        st.warning("Tap an uppercase letter first!")
                    elif lo==pair_map.get(selected):
                        matched[selected]=lo
                        st.session_state["s3_matched"]=matched
                        st.session_state.pop("s3_sel",None)
                        p=get_audio_for_item(selected,lang,'letters')
                        if p: st.markdown(audio_tag(p,autoplay=True),unsafe_allow_html=True)
                        st.success(f"✓ {selected} ↔ {lo}")
                        time.sleep(0.4)
                    else:
                        st.session_state.pop("s3_sel",None)
                        st.error("✗ Try again!")
                        time.sleep(0.4)
                    st.rerun()

    return False

# ══════════════════════════════════════════════════════════════════════════
# Крок 3Б: Прочитай сам (склади і слова)
# ══════════════════════════════════════════════════════════════════════════

def _theme_step3(theme_name: str, t: dict) -> dict:
    """Returns theme-specific visual config for Step 3B read-grid."""
    configs = {
        "minecraft": {
            "body_bg":    "linear-gradient(160deg,#1a0e00,#2d1a00)",
            "card_idle":  "background:#3b2c15;border:4px solid #6B4F1A;border-radius:4px;color:#FFD54F;",
            "card_hover": "background:#5D4037;border-color:#FFD700;box-shadow:0 0 14px rgba(255,200,0,.6);",
            "card_done":  "background:#33691E;border-color:#8BC34A;color:#CCFF90;cursor:default;",
            "word_color": "#FFD54F",
            "check_color":"#8BC34A",
            "cnt_color":  "#FFD700",
            "cnt_done":   "💎 Всі прочитані!",
            "cnt_left":   "🧱 Залишилось: ",
        },
        "bugs": {
            "body_bg":    "linear-gradient(160deg,#1B5E20,#2E7D32)",
            "card_idle":  "background:#F1F8E9;border:3px solid #A5D6A7;border-radius:20px;color:#1B5E20;",
            "card_hover": "background:#CCFF90;border-color:#64DD17;box-shadow:0 0 12px rgba(100,220,20,.4);",
            "card_done":  "background:#B9F6CA;border-color:#69F0AE;color:#1B5E20;cursor:default;",
            "word_color": "#1B5E20",
            "check_color":"#00C853",
            "cnt_color":  "#CCFF90",
            "cnt_done":   "🦋 Всі прочитані!",
            "cnt_left":   "🐛 Залишилось: ",
        },
        "robots": {
            "body_bg":    "linear-gradient(160deg,#0D1B2A,#1565C0)",
            "card_idle":  "background:#0D2137;border:2px solid #1565C0;border-radius:10px;color:#90CAF9;",
            "card_hover": "background:#1565C0;border-color:#42A5F5;box-shadow:0 0 16px rgba(66,165,245,.6);",
            "card_done":  "background:#1B3A5C;border-color:#42A5F5;color:#B3E5FC;cursor:default;",
            "word_color": "#90CAF9",
            "check_color":"#40C4FF",
            "cnt_color":  "#90CAF9",
            "cnt_done":   "⭐ Всі прочитані!",
            "cnt_left":   "🤖 Залишилось: ",
        },
        "fairies": {
            "body_bg":    "linear-gradient(160deg,#4A148C,#880E4F)",
            "card_idle":  "background:#F3E5F5;border:3px solid #CE93D8;border-radius:30px;color:#6A1B9A;",
            "card_hover": "background:#EE82EE;border-color:#F06292;box-shadow:0 0 14px rgba(240,98,146,.5);",
            "card_done":  "background:#F8BBD0;border-color:#F48FB1;color:#880E4F;cursor:default;",
            "word_color": "#6A1B9A",
            "check_color":"#E91E63",
            "cnt_color":  "#F8BBD0",
            "cnt_done":   "✨ Всі прочитані!",
            "cnt_left":   "🧚 Залишилось: ",
        },
        "dinosaurs": {
            "body_bg":    "linear-gradient(160deg,#1B0000,#5D4037 50%,#1B5E20)",
            "card_idle":  "background:#FFF8E1;border:3px solid #FFB300;border-radius:14px;color:#BF360C;",
            "card_hover": "background:#FF8F00;border-color:#FF6D00;box-shadow:0 0 14px rgba(255,111,0,.5);",
            "card_done":  "background:#DCEDC8;border-color:#8BC34A;color:#1B5E20;cursor:default;",
            "word_color": "#BF360C",
            "check_color":"#8BC34A",
            "cnt_color":  "#FFE082",
            "cnt_done":   "🥚 Всі прочитані!",
            "cnt_left":   "🦕 Залишилось: ",
        },
        "space": {
            "body_bg":    "radial-gradient(ellipse at 50% 0%,#1A237E,#000051 60%,#000020)",
            "card_idle":  "background:#0D1440;border:2px solid #3949AB;border-radius:50%;min-width:90px;min-height:90px;display:flex;align-items:center;justify-content:center;color:#C5CAE9;",
            "card_hover": "background:#283593;border-color:#7986CB;box-shadow:0 0 20px rgba(121,134,203,.7);border-radius:50%;min-width:90px;min-height:90px;display:flex;align-items:center;justify-content:center;",
            "card_done":  "background:#311B92;border-color:#9575CD;color:#EDE7F6;cursor:default;border-radius:50%;min-width:90px;min-height:90px;display:flex;align-items:center;justify-content:center;",
            "word_color": "#C5CAE9",
            "check_color":"#B39DDB",
            "cnt_color":  "#C5CAE9",
            "cnt_done":   "🌟 Всі прочитані!",
            "cnt_left":   "🚀 Залишилось: ",
        },
        "police": {
            "body_bg":    "linear-gradient(160deg,#0D1B45,#1A237E)",
            "card_idle":  "background:#1A237E;border:3px solid #FFD600;border-radius:8px;color:#FFD600;",
            "card_hover": "background:#FFD600;border-color:#FF1744;color:#0D1B45;box-shadow:0 0 16px rgba(255,214,0,.7);",
            "card_done":  "background:#004D40;border-color:#1DE9B6;color:#E0F2F1;cursor:default;border-radius:8px;",
            "word_color": "#FFD600",
            "check_color":"#1DE9B6",
            "cnt_color":  "#FFD600",
            "cnt_done":   "🏅 Всі прочитані!",
            "cnt_left":   "🚔 Залишилось: ",
        },
    }
    return configs.get(theme_name, configs["bugs"])

def _step3_grid_html(items: list, paths: list, t: dict) -> str:
    """Самодостатній HTML компонент: картки + аудіо + лічильник.
    Всередині iframe — клік на картку грає аудіо і фарбує зеленим."""
    import json as _json
    srcs = []
    for p in paths:
        pp = Path(p) if p else None
        if pp and pp.exists():
            with open(pp,"rb") as f: b64=base64.b64encode(f.read()).decode()
            ext = pp.suffix.lower().lstrip(".")
            mime="audio/ogg" if ext=="ogg" else "audio/mpeg"
            srcs.append(f"data:{mime};base64,{b64}")
        else:
            srcs.append("")
    items_js = _json.dumps(items)
    srcs_js  = _json.dumps(srcs)
    theme_name = st.session_state.get("theme","bugs")
    tc = _theme_step3(theme_name, t)
    cnt_done_js = _json.dumps(tc["cnt_done"])
    cnt_left_js = _json.dumps(tc["cnt_left"])
    return f"""
<html><head>
<style>
  @import url('https://fonts.googleapis.com/css2?family=Nunito:wght@700;800;900&display=swap');
  body{{margin:0;padding:14px;background:{tc['body_bg']};font-family:Nunito,sans-serif;}}
  .grid{{display:flex;flex-wrap:wrap;gap:14px;justify-content:center;}}
  .card{{padding:20px 16px;text-align:center;cursor:pointer;
         transition:all .2s;min-width:90px;{tc['card_idle']}}}
  .card:not(.done):hover{{{tc['card_hover']}transform:scale(1.07);}}
  .card.done{{{tc['card_done']}}}
  .word{{font-size:2.4rem;font-weight:900;color:{tc['word_color']};}}
  .card.done .word{{color:inherit;}}
  .check{{font-size:1.3rem;color:{tc['check_color']};font-weight:800;min-height:26px;}}
  .counter{{text-align:center;font-size:1.2rem;font-weight:800;
            color:{tc['cnt_color']};margin-top:14px;text-shadow:0 1px 4px rgba(0,0,0,.4);}}
</style>
</head><body>
<div class="grid" id="grid"></div>
<div class="counter" id="cnt"></div>
<script>
const items={items_js}, srcs={srcs_js};
const n=items.length;
let done=0;
const aud=new Audio();
const cntDone={cnt_done_js}, cntLeft={cnt_left_js};

items.forEach((w,i)=>{{
  const card=document.createElement('div');
  card.className='card';
  card.innerHTML='<div class="word">'+w+'</div><div class="check" id="ck'+i+'"></div>';
  card.addEventListener('click',()=>{{
    if(card.classList.contains('done')) return;
    if(srcs[i]){{ aud.src=srcs[i]; aud.currentTime=0; aud.play().catch(()=>{{}}); }}
    card.classList.add('done');
    document.getElementById('ck'+i).textContent='✓';
    done++;
    upd();
  }});
  document.getElementById('grid').appendChild(card);
}});

function upd(){{
  document.getElementById('cnt').textContent=
    done>=n ? cntDone : cntLeft+(n-done);
}}
upd();
</script>
</body></html>"""

def do_step3_read() -> bool:
    lang  = st.session_state["lang"]
    type_ = st.session_state["type"]
    rows  = st.session_state["lesson_rows"]
    t     = T()

    items = get_items(rows, lang, type_)
    if not items: return True

    ck    = f"s3_paths_{lang}_{type_}_{''.join(items[:3])}"
    paths = preload_audio(items, lang, type_, ck)

    theme_name = st.session_state.get("theme","bugs")

    if theme_name == "minecraft" and (ROOT/"themes"/"minecraft_step3.html").exists():
        # Minecraft: Стів стрибає по блоках
        components.html(_minecraft_step3_html(items, paths), height=640, scrolling=False)
    elif theme_name == "bugs" and (ROOT/"themes"/"bugs_step3b.html").exists():
        # Bugs: гусінь збирає листочки
        components.html(_bugs_step3b_html(items, paths), height=640, scrolling=False)
    elif theme_name == "robots" and (ROOT/"themes"/"robots_step3b.html").exists():
        # Robots: Болт сканує ящики з деталями
        components.html(_robots_step3b_html(items, paths), height=640, scrolling=False)
    elif theme_name == "fairies" and (ROOT/"themes"/"fairies_step3b.html").exists():
        # Fairies: фея збирає зорі
        components.html(_fairies_step3b_html(items, paths), height=640, scrolling=False)
    elif theme_name == "dinosaurs" and (ROOT/"themes"/"reading_dino_step3b_template_v2.html").exists():
        components.html(_dinosaurs_step3b_html(items, paths), height=640, scrolling=False)
    elif theme_name == "space" and (ROOT/"themes"/"space_step3b.html").exists():
        components.html(_space_step3b_html(items, paths), height=640, scrolling=False)
    elif theme_name == "police" and (ROOT/"themes"/"police_step3b.html").exists():
        components.html(_police_step3b_html(items, paths), height=640, scrolling=False)
    else:
        # Стандартний CSS-грід
        st.markdown(
            f'<div class="kid-card">'
            f'<div style="font-size:1.5rem">📖 Read aloud!</div>'
            f'<div style="color:#888;font-size:1rem;margin-top:4px">'
            f'Tap a card to hear the sound. Read aloud!</div>'
            f'</div>',
            unsafe_allow_html=True,
        )
        height = min(160 + (len(items) // 4 + 1) * 130, 500)
        components.html(_step3_grid_html(items, paths, t), height=height, scrolling=False)

    if st.button("✅ Done! Next →", type="primary",
                 use_container_width=True, key="s3_done"):
        if not st.session_state.get("s3_bdone"):
            st.session_state["stars"] = st.session_state.get("stars",0)+2
            st.session_state["s3_bdone"] = True
        return True
    return False


# ══════════════════════════════════════════════════════════════════════════
# Крок 5: Гра «Зупини слово» (Ticker)
# ══════════════════════════════════════════════════════════════════════════

def _ticker_game_html(items: list, srcs: list,
                      theme_color: str, theme_mascot: str) -> str:
    """Рендерить шаблон ticker_game.html."""
    tmpl_path = ROOT / "themes" / "ticker_game.html"
    tmpl = tmpl_path.read_text(encoding="utf-8")
    tmpl = tmpl.replace("{{", "{").replace("}}", "}")
    theme_name = st.session_state.get("theme", "bugs")
    bg_src     = _get_theme_bg_src(theme_name)
    tmpl = tmpl.replace("{items_js}",     json.dumps(items, ensure_ascii=False))
    tmpl = tmpl.replace("{srcs_js}",      json.dumps(srcs))
    tmpl = tmpl.replace("{n_items}",      str(len(items)))
    tmpl = tmpl.replace("{theme_color}",  theme_color)
    tmpl = tmpl.replace("{theme_mascot}", theme_mascot)
    tmpl = tmpl.replace("{bg_src}",       bg_src)
    return tmpl


def do_ticker_game() -> bool:
    """Крок 5: Ticker-гра. Повертає True після натискання «Далі»."""
    lang  = st.session_state["lang"]
    type_ = st.session_state["type"]
    rows  = st.session_state["lesson_rows"]

    td          = THEMES.get(st.session_state.get("theme", "bugs"), THEMES["bugs"])
    theme_color = td.get("color", "#1565C0")
    mascot      = td.get("mascot", "🎮")

    items = get_items(rows, lang, type_)[:10]
    if not items:
        return True

    ck    = f"tg_audio_{lang}_{type_}_{''.join(items[:3])}"
    paths = preload_audio(items, lang, type_, ck)
    srcs  = _build_srcs(paths)

    html   = _ticker_game_html(items, srcs, theme_color, mascot)
    height = 420
    components.html(html, height=height, scrolling=False)

    if st.button("✅ Знайшов усі слова! Далі →",
                 type="primary", use_container_width=True, key="tg_done"):
        if not st.session_state.get("tg_stars_given"):
            st.session_state["stars"] = st.session_state.get("stars", 0) + 2
            st.session_state["tg_stars_given"] = True
        return True
    return False


def do_step3() -> bool:
    return do_step3_letters() if st.session_state.get("type")=="letters" else do_step3_read()



# ══════════════════════════════════════════════════════════════════════════
# Екран: Урок (5 кроків + фініш)
# ══════════════════════════════════════════════════════════════════════════

def screen_lesson():
    t     = T()
    step  = st.session_state.get("step", 1)
    stars = st.session_state.get("stars", 0)
    lang  = st.session_state.get("lang", "ru")
    type_ = st.session_state.get("type", "letters")
    lid   = st.session_state.get("lesson_id", "")

    inject_css()

    # ── header ──────────────────────────────────────────────────────────
    type_label = {"letters":"Букви","syllables":"Склади","words":"Слова"}.get(type_,"")
    st.markdown(
        f'<div style="display:flex;align-items:center;justify-content:space-between;'
        f'padding:4px 0 10px">'
        f'<span style="font-size:1.3rem">{T()["mascot"]} Урок {lid} · {type_label}</span>'
        f'<span style="font-size:1.3rem">{"⭐"*stars}</span>'
        f'</div>', unsafe_allow_html=True)

    TOTAL = 5
    step_labels = {
        1: "1. Слухай і повторюй",
        2: "2. Слухай і знайди",
        3: "3. З'єднай / Читай",
        4: "4. Знайди пари (Memory)",
        5: "5. Зупини слово",
    }
    st.markdown(
        f'<div class="kid-card" style="margin-bottom:8px">'
        f'<b style="font-size:1.1rem">{step_labels.get(step,"")}</b>'
        f'<span style="float:right;color:#888;font-size:.85rem">Крок {min(step,TOTAL)} / {TOTAL}</span>'
        f'</div>', unsafe_allow_html=True)

    # ── steps ────────────────────────────────────────────────────────────
    if step == 1:
        if do_step1():
            for k in list(st.session_state.keys()):
                if k.startswith(("s1_","s2_")): del st.session_state[k]
            st.session_state["step"] = 2; st.rerun()

    elif step == 2:
        if do_step2():
            for k in list(st.session_state.keys()):
                if k.startswith(("s3_","s3a_")): del st.session_state[k]
            st.session_state["step"] = 3; st.rerun()

    elif step == 3:
        if do_step3():
            for k in list(st.session_state.keys()):
                if k.startswith(("mem_","mem_seed_")): del st.session_state[k]
            st.session_state["step"] = 4; st.rerun()

    elif step == 4:
        if do_memory_game():
            for k in list(st.session_state.keys()):
                if k.startswith(("tg_",)): del st.session_state[k]
            st.session_state["step"] = 5; st.rerun()

    elif step == 5:
        if do_ticker_game():
            completed = st.session_state.get("completed_lessons", set())
            completed.add(lid)
            st.session_state["completed_lessons"] = completed
            st.session_state["step"] = 6; st.rerun()

    elif step >= 6:
        # ── finish ───────────────────────────────────────────────────────
        final_stars = st.session_state.get("stars", 0)
        t2 = T()
        st.markdown(
            f'<div class="kid-card" style="text-align:center;padding:30px">'
            f'<div style="font-size:4rem">{t2["win"]}</div>'
            f'<h2 style="margin:8px 0">Урок завершено!</h2>'
            f'<div style="font-size:2rem">{"⭐"*final_stars}</div>'
            f'</div>', unsafe_allow_html=True)
        c1, c2 = st.columns(2)
        with c1:
            if st.button("🔄 Ще раз", use_container_width=True, key="fin_again"):
                for k in list(st.session_state.keys()):
                    if k.startswith(("s1_","s2_","s3_","s3a_","mem_","tg_","apl_")):
                        del st.session_state[k]
                # Скидаємо прапорці зірок — щоб можна було заробити знову
                for flag in ("s2_bdone","s3_bdone","mem_stars_given","tg_stars_given"):
                    st.session_state.pop(flag, None)
                st.session_state.update({"step":1,"stars":0}); st.rerun()
        with c2:
            if st.button("📚 До уроків", use_container_width=True,
                         type="primary", key="fin_picker"):
                st.session_state["screen"] = "picker"; st.rerun()

    # ── back ─────────────────────────────────────────────────────────────
    if step <= 5:
        st.markdown("---")
        if st.button("← Назад до уроків", key="lesson_back"):
            st.session_state["screen"] = "picker"; st.rerun()


# ══════════════════════════════════════════════════════════════════════════
# Головний роутер
# ══════════════════════════════════════════════════════════════════════════

def main():
    screen = st.session_state.get("screen", "home")
    if screen == "home":
        screen_lang()
    elif screen == "setup":
        screen_setup()
    elif screen == "picker":
        screen_picker()
    elif screen == "lesson":
        screen_lesson()
    else:
        screen_lang()


if __name__ == "__main__":
    main()
