import random
from collections import Counter
from pathlib import Path
from datetime import date, datetime
import sqlite3

from flask import Flask, render_template, jsonify, request, redirect, url_for, session
from openpyxl import load_workbook


BASE_DIR = Path(__file__).resolve().parent
DB_PATH = BASE_DIR / "loto.db"
FILE_649 = BASE_DIR / "Arhiva 6 din 49.xlsm"
FILE_JOKER = BASE_DIR / "Arhiva joker.xlsx"
FILE_540 = BASE_DIR / "Arhiva 5 din 40.xlsx"
USER_649_FILE = BASE_DIR / "user_649.csv"
USER_JOKER_FILE = BASE_DIR / "user_joker.csv"
USER_540_FILE = BASE_DIR / "user_540.csv"


app = Flask(__name__)
app.secret_key = "change_this_secret_key_later"

LOGIN_PASSWORD = "janluke71!"


def get_db_connection():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def normalize_excel_date(value) -> str:
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        return value.strftime("%d/%m/%Y")
    text = str(value).strip()
    # If already looks like dd/mm/yyyy, keep it
    parts = text.split("/")
    if len(parts) == 3 and all(p.isdigit() for p in parts):
        return text
    return text


def parse_ro_date(text: str) -> str:
    """Convert 'Jo, 13 noiembrie 2025' -> '13/11/2025' if possible."""
    if not text:
        return ""
    # Remove weekday prefix up to comma
    parts = text.split(",", 1)
    if len(parts) == 2:
        text = parts[1].strip()
    tokens = text.split()
    if len(tokens) < 3:
        return text
    day = tokens[0]
    month_name = tokens[1].lower()
    year_token = tokens[-1]
    # strip commas or other non-digits from year
    year = "".join(ch for ch in year_token if ch.isdigit())
    month_map = {
        "ianuarie": 1,
        "februarie": 2,
        "martie": 3,
        "aprilie": 4,
        "mai": 5,
        "iunie": 6,
        "iulie": 7,
        "august": 8,
        "septembrie": 9,
        "octombrie": 10,
        "noiembrie": 11,
        "decembrie": 12,
    }
    month = month_map.get(month_name)
    if month is None:
        return text
    try:
        d = int(day)
        y = int(year)
    except ValueError:
        return text
    return f"{d:02d}/{month:02d}/{y:04d}"


def load_649_draws():
    """Load all 6/49 draws from SQLite database instead of Excel/CSV."""
    if not DB_PATH.exists():
        return [], None, None
    conn = get_db_connection()
    cur = conn.cursor()
    cur.execute(
        "SELECT game_date, n1, n2, n3, n4, n5, n6 FROM draws_649 ORDER BY id"
    )
    rows = cur.fetchall()
    conn.close()

    draws: list[tuple[int, int, int, int, int, int]] = []
    last_date = None
    last_nums = None
    for r in rows:
        nums = (r[1], r[2], r[3], r[4], r[5], r[6])
        draws.append(tuple(int(n) for n in nums))
        last_date = normalize_excel_date(r[0])
        last_nums = tuple(int(n) for n in nums)
    return draws, last_date, last_nums


def load_joker_draws():
    """Load all Joker draws from SQLite database instead of Excel/CSV."""
    if not DB_PATH.exists():
        return [], None, None
    conn = get_db_connection()
    cur = conn.cursor()
    cur.execute(
        "SELECT game_date, n1, n2, n3, n4, n5, joker FROM draws_joker ORDER BY id"
    )
    rows = cur.fetchall()
    conn.close()

    draws = []
    last_date = None
    last_nums = None
    for r in rows:
        main = (r[1], r[2], r[3], r[4], r[5])
        jv = r[6]
        combo = tuple(int(n) for n in main)
        jv_int = int(jv)
        # filtrează rânduri invalide, la fel ca înainte
        if any(n < 1 or n > 45 for n in combo) or jv_int < 1 or jv_int > 20:
            continue
        draws.append((combo, jv_int))
        last_date = normalize_excel_date(r[0])
        last_nums = (combo, jv_int)
    return draws, last_date, last_nums


DRAWS_649, LAST_649_DATE, LAST_649_NUMS = load_649_draws()


def load_user_649_draws():
    """Deprecated: 6/49 user draws are now stored in SQLite. Keep for compatibility, but return empty."""
    return []


USER_DRAWS_649 = load_user_649_draws()
DRAWS_649.extend(USER_DRAWS_649)
FREQ_649 = Counter(n for draw in DRAWS_649 for n in draw)


JOKER_DRAWS, LAST_JOKER_DATE, LAST_JOKER_NUMS = load_joker_draws()


def load_user_joker_draws():
    """Deprecated: Joker user draws are now stored in SQLite. Keep for compatibility, but return empty."""
    return []


USER_JOKER_DRAWS = load_user_joker_draws()
JOKER_DRAWS.extend(USER_JOKER_DRAWS)
FREQ_JOKER_MAIN = Counter(n for draw, _ in JOKER_DRAWS for n in draw)
FREQ_JOKER_JOKER = Counter(j for _, j in JOKER_DRAWS)


def load_540_draws():
    """Load all 5/40 draws from SQLite database instead of Excel/CSV."""
    if not DB_PATH.exists():
        return [], None, None
    conn = get_db_connection()
    cur = conn.cursor()
    cur.execute(
        "SELECT game_date, n1, n2, n3, n4, n5, n6 FROM draws_540 ORDER BY id"
    )
    rows = cur.fetchall()
    conn.close()

    draws = []
    last_date = None
    last_nums = None
    last_key = None
    for r in rows:
        nums = (r[1], r[2], r[3], r[4], r[5], r[6])
        combo = tuple(int(n) for n in nums)
        draws.append(combo)

        date_str = normalize_excel_date(r[0])
        parts = date_str.split("/") if date_str else []
        if len(parts) == 3 and all(p.isdigit() for p in parts):
            d, m, y = map(int, parts)
            key = (y, m, d)
            if last_key is None or key > last_key:
                last_key = key
                last_date = date_str
                last_nums = combo

    return draws, last_date, last_nums


DRAWS_540, LAST_540_DATE, LAST_540_NUMS = load_540_draws()


def load_user_540_draws():
    """Deprecated: 5/40 user draws are now stored in SQLite. Keep for compatibility, but return empty."""
    return [], None, None


USER_DRAWS_540, USER_LAST_540_DATE, USER_LAST_540_NUMS = load_user_540_draws()
if USER_DRAWS_540:
    DRAWS_540.extend(USER_DRAWS_540)
    LAST_540_DATE = USER_LAST_540_DATE or LAST_540_DATE
    LAST_540_NUMS = USER_LAST_540_NUMS or LAST_540_NUMS

FREQ_540 = Counter(n for draw in DRAWS_540 for n in draw)


def generate_649_popular():
    ranked = sorted(range(1, 50), key=lambda n: FREQ_649.get(n, 0), reverse=True)
    numbers = sorted(ranked[:6])
    return numbers


def generate_649_unseen(max_tries: int = 10000):
    seen = {tuple(sorted(d)) for d in DRAWS_649}
    for _ in range(max_tries):
        nums = sorted(random.sample(range(1, 50), 6))
        if tuple(nums) not in seen:
            return nums
    return sorted(random.sample(range(1, 50), 6))


def generate_649_smart():
    ranked = sorted(range(1, 50), key=lambda n: FREQ_649.get(n, 0), reverse=True)
    top = ranked[:15]
    mid = ranked[15:35]
    low = ranked[35:]
    nums = set()
    while len(nums) < 3 and top:
        nums.add(random.choice(top))
    while len(nums) < 5 and mid:
        nums.add(random.choice(mid))
    while len(nums) < 6:
        choice_pool = low or ranked
        nums.add(random.choice(choice_pool))
    nums = sorted(nums)
    evens = sum(1 for n in nums if n % 2 == 0)
    odds = 6 - evens
    if evens == 0 or odds == 0:
        return generate_649_smart()
    decades = {n // 10 for n in nums}
    if len(decades) < 3:
        return generate_649_smart()
    return nums


def _most_common_zone_pattern(draws, zones, last_n: int):
    """Return most common distribution of counts per zone over last_n draws."""
    if not draws:
        return None
    from collections import Counter as C

    subset = draws[-last_n:] if last_n and len(draws) > last_n else draws
    patterns = C()
    for draw in subset:
        counts = []
        for start, end in zones:
            c = sum(1 for n in draw if start <= n <= end)
            counts.append(c)
        if sum(counts) == len(draw):
            patterns[tuple(counts)] += 1
    if not patterns:
        return None
    return patterns.most_common(1)[0][0]


def generate_649_pattern():
    """Variantă inteligentă bazată pe distribuția ultimelor trageri (pe zone)."""
    zones = [(1, 9), (10, 19), (20, 29), (30, 39), (40, 49)]
    pattern = _most_common_zone_pattern(DRAWS_649, zones, last_n=52)
    if not pattern:
        return generate_649_smart()

    ranked = sorted(range(1, 50), key=lambda n: FREQ_649.get(n, 0), reverse=True)
    nums = set()
    for (start, end), count in zip(zones, pattern):
        if count <= 0:
            continue
        zone_ranked = [n for n in ranked if start <= n <= end and n not in nums]
        if not zone_ranked:
            continue
        top_pool = zone_ranked[: max(count * 2, count)]
        chosen = random.sample(top_pool, k=min(count, len(top_pool)))
        nums.update(chosen)
        if len(nums) >= 6:
            break
    while len(nums) < 6:
        nums.add(random.randint(1, 49))
    return sorted(nums)


def _gauss_sum_interval(k, N, sigma_mult=1.5):
    """Intervalul de sumă bazat pe distribuția normală (Gauss/Laplace).

    Pentru k numere alese fără repetiție din {1,...,N}:
      μ = k * (N+1) / 2
      σ² = k * (N+1) * (N-k) / 12   [distribuție hipergeometrică]
    Returneaza (lo, hi) = (μ - sigma_mult*σ, μ + sigma_mult*σ)
    """
    import math
    mu = k * (N + 1) / 2
    var = k * (N + 1) * (N - k) / 12
    sigma = math.sqrt(var)
    return max(k, int(mu - sigma_mult * sigma)), int(mu + sigma_mult * sigma)


def _build_template_freq(draws, groups):
    """Construiește tabelul de frecvență al template-urilor (Renato Gianella, 2014).

    Fiecare combinație este caracterizată de câte numere are în fiecare grupă.
    Template-urile frecvente din istoric sunt mai probabile statistic.
    Returneaza: Counter {template_tuple: count}
    """
    freq = Counter()
    for draw in draws:
        template = tuple(
            sum(1 for n in draw if start <= n <= end)
            for start, end in groups
        )
        freq[template] += 1
    return freq


def _ai_score_combo(combo, ideal_sum, template_freq=None, groups=None):
    """Scor pentru a selecta cea mai bună combinație din cele valide.
    Scor mai mic = combinație mai bună.

    Criterii:
    1. Apropierea sumei de media Gaussiană
    2. Diversitatea decadelor
    3. Spread-ul (distribuția în intervalul complet)
    4. Scor template Gianella (template frecvent în istoric = mai bun)
    """
    n = len(combo)
    sum_score     = abs(sum(combo) - ideal_sum) / max(ideal_sum, 1)
    decades       = [x // 10 for x in combo]
    decade_score  = 1.0 - len(set(decades)) / n
    spread_score  = 1.0 - (max(combo) - min(combo)) / (max(combo) + 1)
    template_score = 0.0
    if template_freq and groups:
        total = sum(template_freq.values())
        if total > 0:
            tmpl = tuple(
                sum(1 for x in combo if s <= x <= e)
                for s, e in groups
            )
            freq = template_freq.get(tmpl, 0)
            # template rar → penalizare mai mare; template frecvent → scor mic
            template_score = 1.0 - freq / total
    return sum_score + decade_score + spread_score + template_score


def _make_seed(draws):
    """Seed determinist bazat pe datele istorice.
    Același rezultat câtă vreme nu apar trageri noi.
    """
    if not draws:
        return 42
    last = draws[-1]
    flat = tuple(last) if hasattr(last, '__iter__') else (last,)
    return abs(hash((len(draws),) + flat)) % (2 ** 31)


def _diverse_top_n(pool, n, score_fn, min_diff=2):
    """Selectează n combinații diverse din pool, ordonate după scor.

    Prima alegere: cea mai bună după scor.
    Fiecare alegere ulterioară trebuie să difere prin cel puțin min_diff
    numere față de toate combinațiile deja selectate.
    Dacă nu se găsesc suficiente diverse, completează cu cele mai bune rămase.
    """
    if not pool:
        return []
    scored = sorted(pool, key=score_fn)
    selected = [scored[0]]
    for combo in scored[1:]:
        if len(selected) >= n:
            break
        if all(len(set(combo) - set(s)) >= min_diff for s in selected):
            selected.append(combo)
    for combo in scored:
        if len(selected) >= n:
            break
        if combo not in selected:
            selected.append(combo)
    return selected


def generate_649_ai():
    """Varianta AI avansată pentru 6/49 — returnează 3 combinații diverse.

    Teorii matematice aplicate:
    - Gauss/Laplace: intervalul sumei calculat exact (μ=150, σ≈32.8 → [102,198])
    - Gianella (2014): template-urile frecvente din istoric sunt preferate
    - Echilibru Low/High: 2-4 numere mici (1-24), 2-4 numere mari (25-49)
    - Paritate 2:4 / 3:3 / 4:2, terminații max 2 identice, fără modele umane
    Determinism: seed derivat din numărul și ultimele date istorice.
    """
    import random

    rng = random.Random(_make_seed(DRAWS_649))

    if not DRAWS_649 or not FREQ_649:
        return [sorted(rng.sample(range(1, 50), 6)) for _ in range(3)]

    main_draws = DRAWS_649
    sum_lo, sum_hi = _gauss_sum_interval(6, 49, sigma_mult=1.5)
    mu_649 = 6 * 50 / 2
    groups_649 = [(1, 9), (10, 19), (20, 29), (30, 39), (40, 49)]
    template_freq = _build_template_freq(main_draws, groups_649)

    ranked_main    = sorted(range(1, 50), key=lambda n: (-FREQ_649.get(n, 0), n))
    hot_numbers    = ranked_main[:12]
    cold_numbers   = ranked_main[-12:]
    medium_numbers = ranked_main[18:32]

    recent_draws = main_draws[-50:] if len(main_draws) >= 50 else main_draws
    recent_freq  = Counter(n for draw in recent_draws for n in draw)
    recent_hot   = sorted(
        [n for n in range(1, 50) if recent_freq.get(n, 0) >= 3],
        key=lambda n: -recent_freq.get(n, 0)
    )[:8]

    seen_combinations = {tuple(sorted(draw)) for draw in main_draws}
    valid_combinations = []

    for _ in range(50000):
        if len(valid_combinations) >= 50:
            break
        recent_selected = []
        strategy = rng.choice([
            'balanced', 'hot_heavy', 'cold_heavy', 'medium_heavy', 'recent_heavy'
        ])

        if strategy == 'balanced':
            combination = rng.sample(hot_numbers, 3) + rng.sample(cold_numbers, 3)
        elif strategy == 'hot_heavy':
            combination = rng.sample(hot_numbers, 4) + rng.sample(cold_numbers, 2)
        elif strategy == 'cold_heavy':
            combination = rng.sample(cold_numbers, 4) + rng.sample(hot_numbers, 2)
        elif strategy == 'medium_heavy':
            combination = (rng.sample(hot_numbers, 2) +
                           rng.sample(cold_numbers, 2) +
                           rng.sample(medium_numbers, 2))
        else:  # recent_heavy
            if recent_hot:
                recent_selected = rng.sample(recent_hot, min(3, len(recent_hot)))
            combination = recent_selected + rng.sample(hot_numbers, 2) + rng.sample(cold_numbers, 1)

        combination = sorted(set(combination))
        while len(combination) > 6:
            combination.pop(rng.randint(0, len(combination) - 1))
        while len(combination) < 6:
            combination.append(rng.choice([n for n in range(1, 50) if n not in combination]))
        combination.sort()

        if tuple(combination) in seen_combinations:
            continue
        if not (sum_lo <= sum(combination) <= sum_hi):
            continue
        e = sum(1 for n in combination if n % 2 == 0)
        if not (2 <= e <= 4):
            continue
        low_cnt = sum(1 for n in combination if n <= 24)
        if not (2 <= low_cnt <= 4):
            continue
        if all(combination[i] + 1 == combination[i + 1] for i in range(5)):
            continue
        if len({n // 10 for n in combination}) == 1:
            continue
        if any(all(n % d == 0 for n in combination) for d in range(2, 10)):
            continue
        term_cnt = {}
        bad_term = False
        for t in [n % 10 for n in combination]:
            term_cnt[t] = term_cnt.get(t, 0) + 1
            if term_cnt[t] > 2:
                bad_term = True
                break
        if bad_term:
            continue
        if combination not in valid_combinations:
            valid_combinations.append(combination)

    if not valid_combinations:
        return [sorted(rng.sample(range(1, 50), 6)) for _ in range(3)]

    score_fn = lambda c: _ai_score_combo(c, mu_649, template_freq, groups_649)
    return _diverse_top_n(valid_combinations, 3, score_fn, min_diff=3)

def generate_joker_popular():
    ranked_main = sorted(range(1, 46), key=lambda n: FREQ_JOKER_MAIN.get(n, 0), reverse=True)
    ranked_joker = sorted(range(1, 21), key=lambda n: FREQ_JOKER_JOKER.get(n, 0), reverse=True)
    main = sorted(ranked_main[:5])
    joker = ranked_joker[0] if ranked_joker else random.randint(1, 20)
    return main, joker


def generate_joker_rare():
    ranked_main = sorted(range(1, 46), key=lambda n: FREQ_JOKER_MAIN.get(n, 0))
    ranked_joker = sorted(range(1, 21), key=lambda n: FREQ_JOKER_JOKER.get(n, 0))
    main_pool = ranked_main[:15] if len(ranked_main) >= 15 else ranked_main
    main = sorted(random.sample(main_pool, 5)) if len(main_pool) >= 5 else sorted(main_pool)
    joker_pool = ranked_joker[:5] if len(ranked_joker) >= 5 else ranked_joker
    joker = random.choice(joker_pool) if joker_pool else random.randint(1, 20)
    return main, joker


def generate_joker_smart():
    ranked_main = sorted(range(1, 46), key=lambda n: FREQ_JOKER_MAIN.get(n, 0), reverse=True)
    top = ranked_main[:15]
    mid = ranked_main[15:35]
    low = ranked_main[35:]
    nums = set()
    while len(nums) < 2 and top:
        nums.add(random.choice(top))
    while len(nums) < 4 and mid:
        nums.add(random.choice(mid))
    while len(nums) < 5:
        choice_pool = low or ranked_main
        nums.add(random.choice(choice_pool))
    nums = sorted(nums)
    ranked_joker = sorted(range(1, 21), key=lambda n: FREQ_JOKER_JOKER.get(n, 0), reverse=True)
    if ranked_joker:
        mid_start = max(0, len(ranked_joker) // 3)
        mid_end = max(mid_start + 1, 2 * len(ranked_joker) // 3)
        pool = ranked_joker[mid_start:mid_end] or ranked_joker
        joker = random.choice(pool)
    else:
        joker = random.randint(1, 20)
    return nums, joker


def generate_joker_pattern():
    """Variantă inteligentă pentru Joker bazată pe distribuția zonelor în ultimele trageri."""
    zones_main = [(1, 9), (10, 19), (20, 29), (30, 39), (40, 45)]
    main_draws = [draw for draw, _ in JOKER_DRAWS]
    pattern = _most_common_zone_pattern(main_draws, zones_main, last_n=52)
    if not pattern:
        return generate_joker_smart()

    ranked_main = sorted(range(1, 46), key=lambda n: FREQ_JOKER_MAIN.get(n, 0), reverse=True)
    nums = set()
    for (start, end), count in zip(zones_main, pattern):
        if count <= 0:
            continue
        zone_ranked = [n for n in ranked_main if start <= n <= end and n not in nums]
        if not zone_ranked:
            continue
        top_pool = zone_ranked[: max(count * 2, count)]
        chosen = random.sample(top_pool, k=min(count, len(top_pool)))
        nums.update(chosen)
        if len(nums) >= 5:
            break
    while len(nums) < 5:
        nums.add(random.randint(1, 45))
    main_nums = sorted(nums)

    # Joker-ul propriu-zis: folosim tot frecvențele, dar putem privilegia valorile mai frecvente
    ranked_joker = sorted(range(1, 21), key=lambda n: FREQ_JOKER_JOKER.get(n, 0), reverse=True)
    if ranked_joker:
        top_pool = ranked_joker[: max(6, len(ranked_joker) // 3)]
        joker = random.choice(top_pool)
    else:
        joker = random.randint(1, 20)
    return main_nums, joker


def generate_joker_ai():
    """Varianta AI avansată pentru Joker — returnează 4 perechi (main, joker) diverse.

    Teorii matematice aplicate:
    - Gauss/Laplace: intervalul sumei calculat exact (μ=115, σ≈27.7 → [74,156])
    - Gianella (2014): template-urile frecvente din istoric sunt preferate
    - Echilibru Low/High: 2-3 numere mici (1-22), 2-3 numere mari (23-45)
    - Paritate 2:3 / 3:2, terminații max 2 identice, fără modele umane
    Determinism: seed derivat din date istorice.
    """
    import random

    rng = random.Random(_make_seed([d for d, _ in JOKER_DRAWS] if JOKER_DRAWS else []))

    if not JOKER_DRAWS or not FREQ_JOKER_MAIN:
        return [(sorted(rng.sample(range(1, 46), 5)), rng.randint(1, 20)) for _ in range(4)]

    main_draws  = [draw for draw, _ in JOKER_DRAWS]
    joker_draws = [j for _, j in JOKER_DRAWS]

    sum_lo, sum_hi = _gauss_sum_interval(5, 45, sigma_mult=1.5)
    mu_joker = 5 * 46 / 2
    groups_joker = [(1, 9), (10, 18), (19, 27), (28, 36), (37, 45)]
    template_freq = _build_template_freq(main_draws, groups_joker)

    ranked_main    = sorted(range(1, 46), key=lambda n: (-FREQ_JOKER_MAIN.get(n, 0), n))
    hot_numbers    = ranked_main[:12]
    cold_numbers   = ranked_main[-12:]
    medium_numbers = ranked_main[16:30]

    recent_draws = main_draws[-50:] if len(main_draws) >= 50 else main_draws
    recent_freq  = Counter(n for draw in recent_draws for n in draw)
    recent_hot   = sorted(
        [n for n in range(1, 46) if recent_freq.get(n, 0) >= 2],
        key=lambda n: -recent_freq.get(n, 0)
    )[:6]

    seen_combinations = {tuple(sorted(draw)) for draw in main_draws}
    valid_combinations = []

    for _ in range(50000):
        if len(valid_combinations) >= 50:
            break
        recent_selected = []
        strategy = rng.choice([
            'balanced', 'hot_heavy', 'cold_heavy', 'medium_heavy', 'recent_heavy'
        ])

        if strategy == 'balanced':
            combination = rng.sample(hot_numbers, 3) + rng.sample(cold_numbers, 2)
        elif strategy == 'hot_heavy':
            combination = rng.sample(hot_numbers, 4) + rng.sample(cold_numbers, 1)
        elif strategy == 'cold_heavy':
            combination = rng.sample(cold_numbers, 3) + rng.sample(hot_numbers, 2)
        elif strategy == 'medium_heavy':
            combination = (rng.sample(hot_numbers, 2) +
                           rng.sample(cold_numbers, 1) +
                           rng.sample(medium_numbers, 2))
        else:  # recent_heavy
            if recent_hot:
                recent_selected = rng.sample(recent_hot, min(2, len(recent_hot)))
            combination = recent_selected + rng.sample(hot_numbers, 2) + rng.sample(cold_numbers, 1)

        combination = sorted(set(combination))
        while len(combination) > 5:
            combination.pop(rng.randint(0, len(combination) - 1))
        while len(combination) < 5:
            combination.append(rng.choice([n for n in range(1, 46) if n not in combination]))
        combination.sort()

        if tuple(combination) in seen_combinations:
            continue
        if not (sum_lo <= sum(combination) <= sum_hi):
            continue
        e = sum(1 for n in combination if n % 2 == 0)
        if e not in (2, 3):
            continue
        low_cnt = sum(1 for n in combination if n <= 22)
        if not (2 <= low_cnt <= 3):
            continue
        if all(combination[i] + 1 == combination[i + 1] for i in range(4)):
            continue
        if len({n // 10 for n in combination}) == 1:
            continue
        if any(all(n % d == 0 for n in combination) for d in range(2, 10)):
            continue
        term_cnt = {}
        bad_term = False
        for t in [n % 10 for n in combination]:
            term_cnt[t] = term_cnt.get(t, 0) + 1
            if term_cnt[t] > 2:
                bad_term = True
                break
        if bad_term:
            continue
        if combination not in valid_combinations:
            valid_combinations.append(combination)

    if not valid_combinations:
        valid_combinations = [sorted(rng.sample(range(1, 46), 5)) for _ in range(4)]

    score_fn = lambda c: _ai_score_combo(c, mu_joker, template_freq, groups_joker)
    best_mains = _diverse_top_n(valid_combinations, 4, score_fn, min_diff=2)

    # --- Alegerea Joker-ului (deterministic, câte unul distinct per variantă) ---
    joker_delay = {}
    for j in range(1, 21):
        delay = 0
        for jv in reversed(joker_draws):
            delay += 1
            if jv == j:
                break
        else:
            delay = len(joker_draws)
        joker_delay[j] = delay

    most_delayed = max(range(1, 21), key=lambda j: joker_delay[j])
    recent_jokers = joker_draws[-30:] if len(joker_draws) >= 30 else joker_draws
    recent_jfreq  = Counter(recent_jokers)
    most_active   = max(recent_jfreq, key=recent_jfreq.get) if recent_jfreq else 1
    all_jfreq     = Counter(joker_draws)
    freq_sorted   = sorted(all_jfreq.items(), key=lambda x: x[1])
    mid_freq      = [num for num, _ in freq_sorted[7:13]]
    top_delayed   = sorted(range(1, 21), key=lambda j: joker_delay[j], reverse=True)

    # Pool ordonat: întârziate > active > frecvență medie
    joker_pool = list(dict.fromkeys(top_delayed[:8] + [most_active] + mid_freq))
    while len(joker_pool) < 4:
        for j in range(1, 21):
            if j not in joker_pool:
                joker_pool.append(j)
                break

    result = []
    used_jokers = []
    for i, main in enumerate(best_mains):
        # Alegem joker distinct față de cele deja folosite
        j = next((x for x in joker_pool if x not in used_jokers), joker_pool[i % len(joker_pool)])
        used_jokers.append(j)
        result.append((main, j))
    return result

def generate_540_popular():
    ranked = sorted(range(1, 41), key=lambda n: FREQ_540.get(n, 0), reverse=True)
    numbers = sorted(ranked[:5])
    return numbers


def generate_540_unseen(max_tries: int = 10000):
    # Considerăm combinații de 5 numere pentru joc, chiar dacă la extragere sunt 6
    seen = {tuple(sorted(draw[:5])) for draw in DRAWS_540}
    for _ in range(max_tries):
        nums = sorted(random.sample(range(1, 41), 5))
        if tuple(nums) not in seen:
            return nums
    return sorted(random.sample(range(1, 41), 5))


def generate_540_smart():
    ranked = sorted(range(1, 41), key=lambda n: FREQ_540.get(n, 0), reverse=True)
    top = ranked[:12]
    mid = ranked[12:28]
    low = ranked[28:]
    nums = set()
    while len(nums) < 2 and top:
        nums.add(random.choice(top))
    while len(nums) < 4 and mid:
        nums.add(random.choice(mid))
    while len(nums) < 5:
        choice_pool = low or ranked
        nums.add(random.choice(choice_pool))
    nums = sorted(nums)
    evens = sum(1 for n in nums if n % 2 == 0)
    odds = 5 - evens
    if evens == 0 or odds == 0:
        return generate_540_smart()
    decades = {n // 10 for n in nums}
    if len(decades) < 2:
        return generate_540_smart()
    return nums


def generate_540_pattern():
    """Variantă inteligentă 5/40 bazată pe distribuția celor 6 numere extrase în ultimele trageri.

    Se respectă modelul de zone, dar se generează 5 numere pentru bilet.
    """
    zones = [(1, 9), (10, 19), (20, 29), (30, 40)]
    pattern = _most_common_zone_pattern(DRAWS_540, zones, last_n=52)
    if not pattern:
        return generate_540_smart()

    ranked = sorted(range(1, 41), key=lambda n: FREQ_540.get(n, 0), reverse=True)
    nums = set()
    for (start, end), count in zip(zones, pattern):
        if count <= 0:
            continue
        zone_ranked = [n for n in ranked if start <= n <= end and n not in nums]
        if not zone_ranked:
            continue
        top_pool = zone_ranked[: max(count * 2, count)]
        # pentru 5 numere pe bilet, ne oprim când avem 5
        remaining = max(0, 5 - len(nums))
        if remaining == 0:
            break
        k = min(count, remaining, len(top_pool))
        if k <= 0:
            continue
        chosen = random.sample(top_pool, k=k)
        nums.update(chosen)
        if len(nums) >= 5:
            break
    while len(nums) < 5:
        nums.add(random.randint(1, 40))
    return sorted(nums)


def generate_540_ai():
    """Varianta AI avansată pentru 5/40 cu fundament matematic.

    Teorii matematice aplicate:
    - Gauss/Laplace: intervalul sumei calculat exact (μ=102.5, σ≈24.4 → [66,139])
    - Gianella (2014): template-urile frecvente din istoric sunt preferate
    - Echilibru Low/High: 2-3 numere mici (1-20), 2-3 numere mari (21-40)
    - Paritate 2:3 / 3:2, terminații max 2 identice, fără modele umane
    - seen_combinations construit corect din subseturi de 5 ale draw-urilor de 6
    """
    import random
    from itertools import combinations as _combns

    if not DRAWS_540 or not FREQ_540:
        return sorted(random.sample(range(1, 41), 5))

    main_draws = DRAWS_540

    # --- Parametri matematici ---
    sum_lo, sum_hi = _gauss_sum_interval(5, 40, sigma_mult=1.5)  # ~[66, 139]
    mu_540 = 5 * 41 / 2  # 102.5

    # Grupe Gianella pentru 5/40 (4 zone de câte 10)
    groups_540 = [(1, 10), (11, 20), (21, 30), (31, 40)]
    template_freq = _build_template_freq(main_draws, groups_540)

    # --- Subset-uri Hot/Cold ---
    ranked_main    = sorted(range(1, 41), key=lambda n: (-FREQ_540.get(n, 0), n))
    hot_numbers    = ranked_main[:10]
    cold_numbers   = ranked_main[-10:]
    medium_numbers = ranked_main[15:25]

    # Analiză recentă
    recent_draws = main_draws[-40:] if len(main_draws) >= 40 else main_draws
    recent_freq  = Counter(n for draw in recent_draws for n in draw)
    recent_hot   = sorted(
        [n for n in range(1, 41) if recent_freq.get(n, 0) >= 2],
        key=lambda n: -recent_freq.get(n, 0)
    )[:6]

    # Modele de zonă valide (sumă exactă 5)
    all_zone_patterns = [
        (2, 1, 1, 1), (1, 2, 1, 1), (1, 1, 2, 1), (1, 1, 1, 2),
        (2, 2, 1, 0), (2, 1, 2, 0), (2, 1, 0, 2), (1, 2, 2, 0),
        (1, 2, 0, 2), (1, 0, 2, 2), (0, 2, 2, 1), (0, 2, 1, 2),
        (0, 1, 2, 2), (2, 0, 1, 2), (2, 0, 2, 1),
    ]

    # seen_combinations: toate subseturile de 5 din fiecare draw de 6
    seen_combinations = set()
    for draw in main_draws:
        for sub in _combns(sorted(draw), 5):
            seen_combinations.add(sub)

    def _is_valid(combo):
        if tuple(combo) in seen_combinations:
            return False
        # Gauss: suma în intervalul statistic corect
        if not (sum_lo <= sum(combo) <= sum_hi):
            return False
        # Paritate 2:3 / 3:2
        e = sum(1 for n in combo if n % 2 == 0)
        if e not in (2, 3):
            return False
        # Low/High echilibru (1-20 vs 21-40) → 2-3 din fiecare
        low_cnt = sum(1 for n in combo if n <= 20)
        if not (2 <= low_cnt <= 3):
            return False
        # Fără 5 consecutive
        if all(combo[i] + 1 == combo[i + 1] for i in range(4)):
            return False
        # Fără toate din aceeași decadă
        if len({n // 10 for n in combo}) == 1:
            return False
        # Fără multipli comuni
        if any(all(n % d == 0 for n in combo) for d in range(2, 10)):
            return False
        # Terminații max 2 identice
        term_cnt = {}
        for t in [n % 10 for n in combo]:
            term_cnt[t] = term_cnt.get(t, 0) + 1
            if term_cnt[t] > 2:
                return False
        return True

    import random as _random
    rng = _random.Random(_make_seed(main_draws))
    valid_combinations = []

    for _ in range(50000):
        if len(valid_combinations) >= 50:
            break
        recent_selected = []
        strategy = rng.choice([
            'balanced', 'hot_heavy', 'cold_heavy',
            'medium_heavy', 'zone_based', 'recent_heavy'
        ])

        if strategy == 'balanced':
            combination = rng.sample(hot_numbers, 3) + rng.sample(cold_numbers, 2)
        elif strategy == 'hot_heavy':
            combination = rng.sample(hot_numbers, 4) + rng.sample(cold_numbers, 1)
        elif strategy == 'cold_heavy':
            combination = rng.sample(cold_numbers, 3) + rng.sample(hot_numbers, 2)
        elif strategy == 'medium_heavy':
            combination = (rng.sample(hot_numbers, 2) +
                           rng.sample(cold_numbers, 1) +
                           rng.sample(medium_numbers, 2))
        elif strategy == 'zone_based':
            pattern = rng.choice(all_zone_patterns)
            combination = []
            for (start, end), cnt in zip(groups_540, pattern):
                if cnt > 0:
                    pool = [n for n in range(start, end + 1) if n not in combination]
                    combination.extend(rng.sample(pool, min(cnt, len(pool))))
        else:  # recent_heavy
            if recent_hot:
                recent_selected = rng.sample(recent_hot, min(2, len(recent_hot)))
            combination = recent_selected + rng.sample(hot_numbers, 2) + rng.sample(cold_numbers, 1)

        combination = sorted(set(combination))
        while len(combination) > 5:
            combination.pop(rng.randint(0, len(combination) - 1))
        while len(combination) < 5:
            combination.append(rng.choice([n for n in range(1, 41) if n not in combination]))
        combination.sort()

        if _is_valid(combination) and combination not in valid_combinations:
            valid_combinations.append(combination)

    if not valid_combinations:
        return [sorted(_random.sample(range(1, 41), 5)) for _ in range(4)]

    score_fn = lambda c: _ai_score_combo(c, mu_540, template_freq, groups_540)
    return _diverse_top_n(valid_combinations, 4, score_fn, min_diff=2)


@app.before_request
def require_login():
    allowed_paths = {"/login", "/static/style.css"}
    if request.path.startswith("/static/"):
        return
    if request.path in allowed_paths:
        return
    if request.endpoint in {"login"}:
        return
    if not session.get("logged_in"):
        return redirect(url_for("login"))


@app.route("/login", methods=["GET", "POST"])
def login():
    error = None
    if request.method == "POST":
        pwd = request.form.get("password", "")
        if pwd == LOGIN_PASSWORD:
            session["logged_in"] = True
            return redirect(url_for("index"))
        error = "Parola este greșită."
    return render_template("login.html", error=error)


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/stats")
def stats():
    # 6/49 stats
    top_649 = sorted(FREQ_649.items(), key=lambda kv: (-kv[1], kv[0]))
    rare_649 = sorted(FREQ_649.items(), key=lambda kv: (kv[1], kv[0]))
    total_649 = len(DRAWS_649) if DRAWS_649 else 0

    # Joker stats (main numbers and joker separately)
    top_joker_main = sorted(FREQ_JOKER_MAIN.items(), key=lambda kv: (-kv[1], kv[0]))
    rare_joker_main = sorted(FREQ_JOKER_MAIN.items(), key=lambda kv: (kv[1], kv[0]))
    top_joker_joker = sorted(FREQ_JOKER_JOKER.items(), key=lambda kv: (-kv[1], kv[0]))
    rare_joker_joker = sorted(FREQ_JOKER_JOKER.items(), key=lambda kv: (kv[1], kv[0]))
    total_joker = len(JOKER_DRAWS) if JOKER_DRAWS else 0

    # 5/40 stats (folosim toate cele 6 numere extrase pentru frecvență)
    top_540 = sorted(FREQ_540.items(), key=lambda kv: (-kv[1], kv[0]))
    rare_540 = sorted(FREQ_540.items(), key=lambda kv: (kv[1], kv[0]))
    total_540 = len(DRAWS_540) if DRAWS_540 else 0

    # limităm la un număr rezonabil de rânduri pentru afișare
    limit = 20

    context = {
        "top_649": top_649[:limit],
        "rare_649": rare_649[:limit],
        "total_649": total_649,
        "top_joker_main": top_joker_main[:limit],
        "rare_joker_main": rare_joker_main[:limit],
        "top_joker_joker": top_joker_joker[:limit],
        "rare_joker_joker": rare_joker_joker[:limit],
        "total_joker": total_joker,
        "top_540": top_540[:limit],
        "rare_540": rare_540[:limit],
        "total_540": total_540,
    }
    return render_template("stats.html", **context)


@app.route("/admin")
def admin():
    return render_template("admin.html")


def _get_last_draws(game: str, limit: int = 5):
    conn = get_db_connection()
    cur = conn.cursor()
    if game == "649":
        cur.execute(
            "SELECT id, game_date, n1, n2, n3, n4, n5, n6 FROM draws_649 ORDER BY id DESC LIMIT ?",
            (limit,),
        )
    elif game == "joker":
        cur.execute(
            "SELECT id, game_date, n1, n2, n3, n4, n5, joker FROM draws_joker ORDER BY id DESC LIMIT ?",
            (limit,),
        )
    elif game == "540":
        cur.execute(
            "SELECT id, game_date, n1, n2, n3, n4, n5, n6 FROM draws_540 ORDER BY id DESC LIMIT ?",
            (limit,),
        )
    else:
        conn.close()
        return []
    rows = cur.fetchall()
    conn.close()
    result = []
    for r in rows:
        rid = r[0]
        date_str = normalize_excel_date(r[1])
        nums = [int(x) for x in r[2:]]
        entry = {"id": rid, "date": date_str, "numbers": nums}
        if game == "joker":
            entry["main"] = nums[:-1]
            entry["joker"] = nums[-1]
        result.append(entry)
    return result


def _reload_game_data(game: str):
    global DRAWS_649, LAST_649_DATE, LAST_649_NUMS, FREQ_649
    global JOKER_DRAWS, LAST_JOKER_DATE, LAST_JOKER_NUMS, FREQ_JOKER_MAIN, FREQ_JOKER_JOKER
    global DRAWS_540, LAST_540_DATE, LAST_540_NUMS, FREQ_540

    if game == "649":
        DRAWS_649, LAST_649_DATE, LAST_649_NUMS = load_649_draws()
        FREQ_649 = Counter(n for draw in DRAWS_649 for n in draw)
    elif game == "joker":
        JOKER_DRAWS, LAST_JOKER_DATE, LAST_JOKER_NUMS = load_joker_draws()
        FREQ_JOKER_MAIN = Counter(n for draw, _ in JOKER_DRAWS for n in draw)
        FREQ_JOKER_JOKER = Counter(j for _, j in JOKER_DRAWS)
    elif game == "540":
        DRAWS_540, LAST_540_DATE, LAST_540_NUMS = load_540_draws()
        FREQ_540 = Counter(n for draw in DRAWS_540 for n in draw)


@app.route("/api/admin/last/<game>")
def admin_last_draws(game: str):
    game = game.lower()
    if game not in {"649", "joker", "540"}:
        return jsonify({"error": "Joc necunoscut"}), 400
    data = _get_last_draws(game)
    return jsonify({"draws": data})


@app.route("/api/admin/delete/<game>", methods=["POST"])
def admin_delete_draw(game: str):
    game = game.lower()
    if game not in {"649", "joker", "540"}:
        return jsonify({"error": "Joc necunoscut"}), 400
    payload = request.get_json(silent=True) or {}
    draw_id = payload.get("id")
    try:
        draw_id = int(draw_id)
    except (TypeError, ValueError):
        return jsonify({"error": "ID invalid"}), 400

    table = {
        "649": "draws_649",
        "joker": "draws_joker",
        "540": "draws_540",
    }[game]

    conn = get_db_connection()
    cur = conn.cursor()
    cur.execute(f"DELETE FROM {table} WHERE id = ?", (draw_id,))
    conn.commit()
    conn.close()

    _reload_game_data(game)
    return jsonify({"status": "ok"})


@app.route("/api/generate/649/<mode>")
def generate_649(mode: str):
    mode = mode.lower()
    if mode == "popular":
        numbers = generate_649_popular()
    elif mode == "unseen":
        numbers = generate_649_unseen()
    elif mode == "smart":
        numbers = generate_649_smart()
    elif mode == "pattern":
        numbers = generate_649_pattern()
    elif mode == "ai":
        variants = generate_649_ai()
        return jsonify({"game": "6/49", "mode": mode, "variants": variants})
    else:
        return jsonify({"error": "Mod necunoscut"}), 400
    return jsonify({"game": "6/49", "mode": mode, "numbers": numbers})


@app.route("/api/generate/joker/<mode>")
def generate_joker(mode: str):
    mode = mode.lower()
    if mode == "popular":
        numbers, joker = generate_joker_popular()
    elif mode == "rare":
        numbers, joker = generate_joker_rare()
    elif mode == "smart":
        numbers, joker = generate_joker_smart()
    elif mode == "pattern":
        numbers, joker = generate_joker_pattern()
    elif mode == "ai":
        variants = generate_joker_ai()
        return jsonify({"game": "joker", "mode": mode, "variants": [{"numbers": m, "joker": j} for m, j in variants]})
    else:
        return jsonify({"error": "Mod necunoscut"}), 400
    return jsonify({"game": "joker", "mode": mode, "numbers": numbers, "joker": joker})


@app.route("/api/add/649", methods=["POST"])
def add_649():
    global LAST_649_DATE, LAST_649_NUMS
    data = request.get_json(silent=True) or {}
    numbers = data.get("numbers")
    date_str = data.get("date") or ""
    if not isinstance(numbers, list) or len(numbers) != 6:
        return jsonify({"error": "Trebuie 6 numere"}), 400
    try:
        nums = [int(n) for n in numbers]
    except ValueError:
        return jsonify({"error": "Numere invalide"}), 400
    if len(set(nums)) != 6 or any(n < 1 or n > 49 for n in nums):
        return jsonify({"error": "Numerele trebuie să fie distincte între 1 și 49"}), 400
    nums_sorted = tuple(sorted(nums))
    DRAWS_649.append(nums_sorted)
    FREQ_649.update(nums_sorted)

    if date_str:
        # acceptă fie format deja zz/ll/aaaa, fie text de tip "Jo, 13 noiembrie 2025"
        date_norm = normalize_excel_date(parse_ro_date(str(date_str)))
    else:
        date_norm = ""
    if date_norm:
        LAST_649_DATE = date_norm
    LAST_649_NUMS = nums_sorted

    # Persistăm și în baza de date SQLite
    if DB_PATH.exists():
        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO draws_649 (game_date,n1,n2,n3,n4,n5,n6) VALUES (?,?,?,?,?,?,?)",
            [date_norm] + list(nums_sorted),
        )
        conn.commit()
        conn.close()

    return jsonify({"status": "ok", "date": date_norm, "numbers": list(nums_sorted)})


@app.route("/api/add/joker", methods=["POST"])
def add_joker_draw():
    global LAST_JOKER_DATE, LAST_JOKER_NUMS
    data = request.get_json(silent=True) or {}
    numbers = data.get("numbers")
    joker = data.get("joker")
    date_str = data.get("date") or ""
    if not isinstance(numbers, list) or len(numbers) != 5:
        return jsonify({"error": "Trebuie 5 numere principale"}), 400
    try:
        main_nums = [int(n) for n in numbers]
        joker_val = int(joker)
    except (TypeError, ValueError):
        return jsonify({"error": "Numere invalide"}), 400
    if len(set(main_nums)) != 5 or any(n < 1 or n > 45 for n in main_nums):
        return jsonify({"error": "Numerele principale trebuie să fie distincte între 1 și 45"}), 400
    if joker_val < 1 or joker_val > 20:
        return jsonify({"error": "Jokerul trebuie între 1 și 20"}), 400
    main_sorted = tuple(sorted(main_nums))
    JOKER_DRAWS.append((main_sorted, joker_val))
    FREQ_JOKER_MAIN.update(main_sorted)
    FREQ_JOKER_JOKER.update([joker_val])

    if date_str:
        date_norm = normalize_excel_date(parse_ro_date(str(date_str)))
    else:
        date_norm = ""
    if date_norm:
        LAST_JOKER_DATE = date_norm
    LAST_JOKER_NUMS = (main_sorted, joker_val)

    # Persistăm și în baza de date SQLite
    if DB_PATH.exists():
        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO draws_joker (game_date,n1,n2,n3,n4,n5,joker) VALUES (?,?,?,?,?,?,?)",
            [date_norm] + list(main_sorted) + [joker_val],
        )
        conn.commit()
        conn.close()
    return jsonify({"status": "ok", "date": date_norm, "numbers": list(main_sorted), "joker": joker_val})


@app.route("/api/last/649")
def last_649():
    return jsonify(
        {
            "date": normalize_excel_date(LAST_649_DATE),
            "numbers": list(LAST_649_NUMS) if LAST_649_NUMS else [],
        }
    )


@app.route("/api/last/joker")
def last_joker():
    nums, jv = (LAST_JOKER_NUMS or (None, None))
    return jsonify(
        {
            "date": normalize_excel_date(LAST_JOKER_DATE),
            "numbers": list(nums) if nums else [],
            "joker": jv,
        }
    )


@app.route("/api/generate/540/<mode>")
def generate_540(mode: str):
    mode = mode.lower()
    if mode == "popular":
        numbers = generate_540_popular()
    elif mode == "unseen":
        numbers = generate_540_unseen()
    elif mode == "smart":
        numbers = generate_540_smart()
    elif mode == "pattern":
        numbers = generate_540_pattern()
    elif mode == "ai":
        variants = generate_540_ai()
        return jsonify({"game": "5/40", "mode": mode, "variants": variants})
    else:
        return jsonify({"error": "Mod necunoscut"}), 400
    return jsonify({"game": "5/40", "mode": mode, "numbers": numbers})


@app.route("/api/add/540", methods=["POST"])
def add_540():
    global LAST_540_DATE, LAST_540_NUMS
    data = request.get_json(silent=True) or {}
    numbers = data.get("numbers")
    date_str = data.get("date") or ""
    if not isinstance(numbers, list) or len(numbers) != 6:
        return jsonify({"error": "Trebuie 6 numere"}), 400
    try:
        nums = [int(n) for n in numbers]
    except ValueError:
        return jsonify({"error": "Numere invalide"}), 400
    if len(set(nums)) != 6 or any(n < 1 or n > 40 for n in nums):
        return jsonify({"error": "Numerele trebuie să fie distincte între 1 și 40"}), 400
    nums_sorted = tuple(sorted(nums))
    DRAWS_540.append(nums_sorted)
    FREQ_540.update(nums_sorted)
    if date_str:
        date_norm = normalize_excel_date(parse_ro_date(str(date_str)))
    else:
        date_norm = ""
    LAST_540_DATE = date_norm
    LAST_540_NUMS = nums_sorted

    # Persistăm și în baza de date SQLite
    if DB_PATH.exists():
        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO draws_540 (game_date,n1,n2,n3,n4,n5,n6) VALUES (?,?,?,?,?,?,?)",
            [date_norm] + list(nums_sorted),
        )
        conn.commit()
        conn.close()
    return jsonify({"status": "ok", "date": date_norm, "numbers": list(nums_sorted)})


@app.route("/api/last/540")
def last_540():
    return jsonify({
        "date": LAST_540_DATE,
        "numbers": list(LAST_540_NUMS) if LAST_540_NUMS else [],
    })


if __name__ == "__main__":
    import os
    port = int(os.environ.get("PORT", 7150))
    debug = os.environ.get("FLASK_ENV") != "production"
    app.run(host="0.0.0.0", port=port, debug=debug)
