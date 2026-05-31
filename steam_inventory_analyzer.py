"""
Steam Inventory Analyzer
------------------------

Небольшой учебный проект: собирает публичные профили участников Steam-группы,
фильтрует их по простым признакам и считает примерную стоимость найденных кейсов CS.

Идея осталась от первой версии скрипта, но код немного приведён в порядок для GitHub:
- нейтральные названия переменных;
- конфиг в начале файла;
- аккуратная работа с файлами;
- ThreadPoolExecutor вместо ручного контроля потоков;
- сохранение результата в Excel.

Важно: скрипт работает только с публично доступными страницами и не пытается обходить
ограничения Steam/сторонних сайтов. Для больших запусков лучше увеличивать задержки.
"""

from __future__ import annotations

import os
import time
import warnings
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from typing import Iterable

import bs4
import openpyxl
import requests
import steammarket as sm
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By

warnings.filterwarnings("ignore", category=DeprecationWarning)

# -----------------------------
# Базовые настройки
# -----------------------------

CHROME_DRIVER_PATH = "chromedriver.exe"
VALIDS_FILE = Path("profiles_cache.txt")
OUTPUT_FILE = Path("steam_inventory_report.xlsx")
OUTPUT_SHEET = "data"

DEFAULT_MAX_CS_HOURS = 1000
DEFAULT_PROFILE_THREADS = 50
DEFAULT_INVENTORY_THREADS = 5
REQUEST_TIMEOUT = 15
REQUEST_DELAY_SECONDS = 0.2

USER_AGENT = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/99.0.4844.82 Safari/537.36"
    )
}

# Кейсы, у которых Selenium иногда приводит название не совсем так, как ожидает steammarket.
RARE_CASE_NAMES = ['CS:GO Weapon Case',
 'eSports 2013 Case',
 'CS:GO Weapon Case 2',
 'eSports 2013 Winter Case',
 'CS:GO Weapon Case 3',
 'CS:GO Weapon Case 3',
 'CS20 Case']

# Скины из дешёвых/служебных коллекций. В старой версии использовались как фильтр,
# чтобы не считать такой профиль интересным при включённом strict-filter.
EXCLUDED_SKIN_NAMES = ['DUAL BERETTAS | TWIN TURBO',
 'AK-47 | SAFETY NET',
 'P250 | VINO PRIMO',
 'MP7 | FADE',
 'USP-S | CHECK ENGINE',
 'M4A4 | CONVERTER',
 'SSG 08 | HAND BRAKE',
 'SAWED-OFF | BRAKE LIGHT',
 'GLOCK-18 | HIGH BEAM',
 'R8 REVOLVER | NITRO',
 'MAC-10 | CALF SKIN',
 'PP-BIZON | CANDY APPLE',
 'MP5-SD | DIRT DROP',
 'MP9 | SLIDE',
 'AUG | SWEEPER',
 'UMP-45 | MUDDER',
 'MAG-7 | RUST COAT',
 'M4A1-S | CONTROL PANEL',
 'TEC-9 | REMOTE CONTROL',
 'GLOCK-18 | NUCLEAR GARDEN',
 'MAG-7 | CORE BREACH',
 'AUG | RANDOM ACCESS',
 'P250 | EXCHANGER',
 'AWP | ACHERON',
 'MP5-SD | CO-PROCESSOR',
 'P90 | FACILITY NEGATIVE',
 'GALIL AR | COLD FUSION',
 'MP7 | MOTHERBOARD',
 'NEGEV | BULKHEAD',
 'M4A4 | MAINFRAME',
 'FIVE-SEVEN | COOLANT',
 'NOVA | MANDREL',
 'UMP-45 | FACILITY DARK',
 'P250 | FACILITY DRAFT',
 'PP-BIZON | FACILITY SKETCH',
 'P250 | FRANKLIN',
 'CZ75-AUTO | TUXEDO',
 'AK-47 | EMERALD PINSTRIPE',
 'DESERT EAGLE | METEORITE',
 'GALIL AR | TUXEDO',
 'G3SG1 | GREEN APPLE',
 'GLOCK-18 | DEATH RATTLE',
 'NOVA | CAGED STEEL',
 'MAC-10 | SILVER',
 'MP-45 | CARBON FIBER',
 'MP7 | FOREST DDPAT',
 'R8 REVOLVER | BONE MASK',
 'SAWED-OFF | FOREST DDPAT',
 'TEC-9 | URBAN DDPAT',
 'NEGEV | ARMY SHEEN',
 'SG 553 | ARMY SHEEN',
 'R8 REVOLVER | AMBER FADE',
 'P2000 | AMBER FADE',
 'M4A1-S | VARICAMO',
 'SG 553 | DAMASCUS STEEL',
 'PP-BIZON | BRASS',
 'SAWED-OFF | SNAKE CAMO',
 'FIVE-SEVEN | ORANGE PEEL',
 'TEC-9 | VARICAMO',
 'AK-47 | SAFARI MESH',
 'MAC-10 | PALM',
 'P250 | SAND DUNE',
 'SCAR-20 | SAND MESH',
 'NOVA | PREDATOR',
 'G3SG1 | DESERT STORM',
 'MP9 | SAND DASHED',
 'P90 | SAND SPRAY',
 'SAWED-OFF | AMBER FADE',
 'TEC-9 | RED QUARTZ',
 '250 | METALLIC DDPAT',
 'DESERT EAGLE | URBAN RUBBLE',
 'CAR-20 | CARBON FIBER',
 'MAG-7 | METALLIC DDPAT',
 'M4A4 | URBAN DDPAT',
 'MAC-10 | CANDY APPLE',
 'P90 | ASH WOOD',
 'NOVA | POLAR MESH',
 'UMP-45 | URBAN DDPAT',
 'FIVE-SEVEN | FOREST NIGHT',
 'DUAL BERETTAS | COLONY',
 'G3SG1 | POLAR CAMO',
 'PP-BIZON | URBAN DASHED',
 'M4A1-S | NITRO',
 'FIVE-SEVEN | SILVER QUARTZ',
 'FAMAS | TEARDOWN',
 'SSG 08 | ACID FADE',
 'USP-S | FOREST LEAVES',
 'AUG | CONDEMNED',
 'M249 | GATOR MESH',
 'G3SG1 | VARICAMO',
 'GALIL AR | VARICAMO',
 'MP9 | ORANGE PEEL',
 'SCAR-20 | CONTRACTOR',
 'TEC-9 | ARMY MESH',
 'DUAL BERETTAS | CONTRACTOR',
 'SSG 08 | BLUE SPRUCE',
 'MP7 | ARMY RECON',
 'DUAL BERETTAS | COBALT QUARTZ',
 'USP-S | NIGHT OPS',
 'SG 553 | ANODIZED NAVY',
 'P90 | TEARDOWN',
 'AWP | SAFARI MESH',
 'XM1014 | BLUE STEEL',
 'DESERT EAGLE | MUDDER',
 'FAMAS | CYANOSPATTER',
 'PP-BIZON | NIGHT OPS',
 'AUG | STORM',
 'P250 | BOREAL FOREST',
 'XM1014 | BLUE SPRUCE',
 'G3SG1 | JUNGLE DASHED',
 'GALIL AR | SAGE SPRAY',
 'SG 553 | WAVES PERFORATED',
 'AWP | PIT VIPER',
 'SAWED-OFF | FULL STOP',
 'GLOCK-18 | CANDY APPLE',
 'MP7 | ANODIZED NAVY',
 'M4A1-S | BOREAL FOREST',
 'NOVA | CANDY APPLE',
 'UMP-45 | GUNSMOKE',
 'XM1014 | CALICAMO',
 'DUAL BERETTAS | STAINED',
 'P2000 | GRANITE MARBLEIZED',
 'NOVA | SAND DUNE',
 'TEC-9 | GROUNDWATER',
 'AUG | CONTRACTOR',
 'PP-BIZON | SAND DASHED',
 'FAMAS | COLONY']

price_cache: dict[str, float] = {}


class EmptyResultError(Exception):
    """Ни один профиль не прошёл фильтр."""


class TemporaryBlockError(Exception):
    """Сайт временно не отдал данные. Обычно помогает пауза и меньшая частота запросов."""


def ask_int(prompt: str, default: int | None = None) -> int:
    """Читаем число из консоли, но не падаем от пустого ввода."""
    suffix = f" [{default}]" if default is not None else ""
    value = input(f"{prompt}{suffix} >>> ").strip()
    if not value and default is not None:
        return default
    return int(value)


def ask_bool(prompt: str, default: bool = False) -> bool:
    suffix = " [y/N]" if not default else " [Y/n]"
    value = input(f"{prompt}{suffix} >>> ").strip().lower()
    if not value:
        return default
    return value in {"1", "y", "yes", "д", "да"}


def ensure_output_file(path: Path = OUTPUT_FILE) -> None:
    """Создаём Excel-файл с шапкой, если его ещё нет."""
    if path.exists():
        return

    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = OUTPUT_SHEET
    sheet.append([
        "Steam profile",
        "Estimated case value, RUB",
        "Cases amount",
        "Best case value, RUB",
        "CS hours",
    ])
    workbook.save(path)


def save_profiles_cache(settings: list[str], profiles: Iterable[str]) -> None:
    """Сохраняем настройки и список профилей, чтобы можно было продолжить позже."""
    with VALIDS_FILE.open("w", encoding="utf-8") as file:
        for item in settings:
            file.write(str(item) + "\n")
        for profile in profiles:
            file.write(profile + "\n")


def load_profiles_cache() -> tuple[dict[str, str], list[str]]:
    """Загружаем прошлый запуск."""
    with VALIDS_FILE.open("r", encoding="utf-8") as file:
        lines = [line.strip() for line in file.readlines() if line.strip()]

    settings = {
        "profiles_count": lines[0],
        "group_url": lines[1],
        "page_start": lines[2],
        "inventory_threads": lines[3],
        "ignore_hours": lines[4],
    }
    profiles = lines[5:]
    return settings, profiles


def parse_group_name(group_url: str) -> str:
    """Получаем короткое имя группы из URL Steam."""
    cleaned = group_url.strip().rstrip("/")
    if "/groups/" in cleaned:
        return cleaned.split("/groups/", 1)[1].split("/", 1)[0]
    return cleaned.split("/")[-1]


def build_profile_url(steam_id64: str) -> str:
    return f"https://steamcommunity.com/profiles/{steam_id64}"


def get_group_members(
    group_url: str,
    profiles_count: int,
    page_start: int,
    session: requests.Session,
) -> list[str]:
    """Собираем ссылки на публичные профили участников группы."""
    group_name = parse_group_name(group_url)
    profiles: list[str] = []
    last_page = profiles_count // 1000 + page_start + 1

    print("Собираю профили участников группы...")
    for page in range(page_start, last_page):
        print(f"Страница {page}/{last_page - 1}")
        url = f"https://steamcommunity.com/groups/{group_name}/memberslistxml?xml=1&p={page}"

        try:
            response = session.get(url, headers=USER_AGENT, timeout=REQUEST_TIMEOUT)
            response.raise_for_status()
        except requests.RequestException as error:
            print(f"Не удалось загрузить страницу {page}: {error}")
            break

        soup = bs4.BeautifulSoup(response.content, features="xml")
        steam_ids = [tag.get_text(strip=True) for tag in soup.find_all("steamID64")]

        for steam_id in steam_ids:
            if len(profiles) >= profiles_count:
                break
            if steam_id:
                profiles.append(build_profile_url(steam_id))

        if len(profiles) >= profiles_count:
            break
        time.sleep(REQUEST_DELAY_SECONDS)

    profiles = sorted(set(profiles))
    print(f"Профилей собрано: {len(profiles)}")
    return profiles


def parse_cs_hours(profile_soup: bs4.BeautifulSoup) -> float | None:
    """Ищем часы в CS в блоке recent games."""
    games = profile_soup.find_all("div", class_="recent_game_content")
    cs_names = {"Counter-Strike: Global Offensive", "Counter-Strike 2"}

    for game in games:
        game_link = game.find("a", class_="whiteLink")
        hours_block = game.find("div", class_="game_info_details")
        if not game_link or not hours_block:
            continue

        game_name = game_link.get_text(strip=True)
        if game_name not in cs_names:
            continue

        raw_hours = hours_block.get_text(" ", strip=True).split(" ")[0]
        raw_hours = raw_hours.replace(",", "").replace("\u00a0", "")
        try:
            return float(raw_hours)
        except ValueError:
            return None

    return None


def profile_passes_filter(
    profile_url: str,
    max_cs_hours: int,
    ignore_hours: bool,
    session: requests.Session,
) -> tuple[str, float] | None:
    """Проверяем профиль по уровню Steam и часам в CS."""
    try:
        response = session.get(profile_url, headers=USER_AGENT, timeout=REQUEST_TIMEOUT)
        response.raise_for_status()
    except requests.RequestException:
        return None

    soup = bs4.BeautifulSoup(response.content, "html.parser")

    level = 1
    level_tag = soup.find("span", {"class": "friendPlayerLevelNum"})
    if level_tag:
        try:
            level = int(level_tag.get_text(strip=True))
        except ValueError:
            level = 1

    if level != 0:
        return None

    if ignore_hours:
        return profile_url, 999.0

    cs_hours = parse_cs_hours(soup)
    if cs_hours is not None and cs_hours <= max_cs_hours:
        return profile_url, cs_hours

    return None


def filter_profiles(
    profiles: list[str],
    max_cs_hours: int,
    ignore_hours: bool,
    profile_threads: int = DEFAULT_PROFILE_THREADS,
) -> dict[str, float]:
    """Фильтруем профили параллельно."""
    ready_profiles: dict[str, float] = {}
    checked = 0
    started_at = time.time()

    print("Проверяю профили...")
    with requests.Session() as session:
        with ThreadPoolExecutor(max_workers=profile_threads) as executor:
            futures = [
                executor.submit(profile_passes_filter, profile, max_cs_hours, ignore_hours, session)
                for profile in profiles
            ]
            for future in as_completed(futures):
                checked += 1
                result = future.result()
                if result:
                    profile_url, hours = result
                    ready_profiles[profile_url] = hours

                if checked % 100 == 0 or checked == len(profiles):
                    progress = round(checked / len(profiles) * 100, 2) if profiles else 100
                    print(f"{progress}% | проверено {checked}/{len(profiles)} | найдено {len(ready_profiles)}")

    print(f"Фильтрация закончена за {round(time.time() - started_at)} сек.")
    return ready_profiles


def normalize_case_name(case_name: str) -> str:
    """Приводим название кейса к виду, который нормально ищется в steammarket."""
    normalized = case_name.lower().title()
    for rare_case in RARE_CASE_NAMES:
        if rare_case.lower() == normalized.lower():
            return rare_case
    return normalized


def get_case_price(case_name: str) -> float:
    """Получаем медианную цену кейса через steammarket и кешируем результат."""
    if case_name in price_cache:
        return price_cache[case_name]

    try:
        item = sm.get_csgo_item(case_name, currency="RUB")
        price = float(item["median_price"].split(" ")[0].replace(",", "."))
    except Exception:
        print(f"Не смог получить цену для: {case_name}")
        price = 0.0

    price_cache[case_name] = price
    return price


def get_cases_from_inventory(profile_url: str, strict_skin_filter: bool = False) -> list[str]:
    """Собираем кейсы из страницы профиля на SteamAnalyst."""
    options = webdriver.ChromeOptions()
    options.add_argument("--headless=new")
    options.add_argument("--disable-gpu")
    options.add_argument("--log-level=3")

    profile_id = profile_url.rstrip("/").split("/")[-1]
    driver = webdriver.Chrome(service=Service(CHROME_DRIVER_PATH), options=options)

    try:
        driver.get(f"https://csgo.steamanalyst.com/users/{profile_id}/")
        time.sleep(2)
        links = driver.find_elements(by=By.TAG_NAME, value="a")

        found_cases: list[str] = []
        profile_has_only_expected_items = True

        for link in links:
            text = link.text.strip()
            if not text:
                continue

            if "CASE" in text.upper():
                found_cases.append(normalize_case_name(text))
                continue

            if strict_skin_filter and "|" in text and "GRAFFITI" not in text.upper():
                if text.upper() not in EXCLUDED_SKIN_NAMES:
                    profile_has_only_expected_items = False
                    break

        if strict_skin_filter and not profile_has_only_expected_items:
            return []
        return found_cases
    finally:
        driver.quit()


def analyze_profile_inventory(profile_url: str, cs_hours: float, strict_skin_filter: bool) -> list[object] | None:
    """Считаем метрики по найденным кейсам."""
    cases = get_cases_from_inventory(profile_url, strict_skin_filter=strict_skin_filter)
    if not cases:
        return None

    prices = [get_case_price(case) for case in cases]
    total_value = round(sum(prices), 2)
    best_case_value = round(max(prices), 2) if prices else 0.0

    return [profile_url, total_value, len(cases), best_case_value, cs_hours]


def analyze_inventories(
    ready_profiles: dict[str, float],
    inventory_threads: int,
    strict_skin_filter: bool,
) -> list[list[object]]:
    """Проверяем инвентари и собираем строки для Excel."""
    rows: list[list[object]] = []
    checked = 0

    print("Проверяю инвентари...")
    with ThreadPoolExecutor(max_workers=inventory_threads) as executor:
        futures = [
            executor.submit(analyze_profile_inventory, profile, hours, strict_skin_filter)
            for profile, hours in ready_profiles.items()
        ]

        for future in as_completed(futures):
            checked += 1
            result = future.result()
            if result:
                rows.append(result)

            progress = round(checked / len(ready_profiles) * 100, 2) if ready_profiles else 100
            print(f"{progress}% | инвентарей проверено {checked}/{len(ready_profiles)}", end="\r")

    print("\nПроверка инвентарей завершена.")
    rows.sort(key=lambda row: row[1], reverse=True)
    return rows


def append_rows_to_excel(rows: list[list[object]], path: Path = OUTPUT_FILE) -> None:
    """Добавляем результат в Excel."""
    ensure_output_file(path)
    workbook = openpyxl.load_workbook(path)
    sheet = workbook[OUTPUT_SHEET]

    for row in rows:
        sheet.append(row)

    workbook.save(path)
    workbook.close()
    print(f"Отчёт сохранён: {path.resolve()}")


def main() -> None:
    ensure_output_file()

    continue_previous = ask_bool("Продолжить с предыдущего места?", default=False)
    strict_skin_filter = ask_bool("Включить строгий фильтр по скинам?", default=False)

    if continue_previous and VALIDS_FILE.exists():
        settings, profiles = load_profiles_cache()
        inventory_threads = int(settings["inventory_threads"])
        ignore_hours = bool(int(settings["ignore_hours"]))
        max_cs_hours = DEFAULT_MAX_CS_HOURS
    else:
        profiles_count = ask_int("Сколько профилей собрать", default=1000)
        group_url = input("Ссылка на Steam-группу >>> ").strip()
        page_start = ask_int("С какой страницы начать", default=1)
        inventory_threads = ask_int("Потоков для инвентарей, максимум 5", default=DEFAULT_INVENTORY_THREADS)
        inventory_threads = max(1, min(inventory_threads, DEFAULT_INVENTORY_THREADS))
        ignore_hours = ask_bool("Игнорировать часы в CS?", default=False)
        max_cs_hours = ask_int("Максимум часов в CS", default=DEFAULT_MAX_CS_HOURS)

        with requests.Session() as session:
            profiles = get_group_members(group_url, profiles_count, page_start, session)

        save_profiles_cache(
            [profiles_count, group_url, page_start, inventory_threads, int(ignore_hours)],
            profiles,
        )

    if not profiles:
        raise EmptyResultError("Не удалось собрать профили для анализа.")

    ready_profiles = filter_profiles(
        profiles,
        max_cs_hours=max_cs_hours,
        ignore_hours=ignore_hours,
    )
    if not ready_profiles:
        raise EmptyResultError("Ни один профиль не прошёл фильтр.")

    rows = analyze_inventories(
        ready_profiles,
        inventory_threads=inventory_threads,
        strict_skin_filter=strict_skin_filter,
    )
    append_rows_to_excel(rows)


if __name__ == "__main__":
    main()
