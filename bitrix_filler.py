"""
Bitrix24 — автозаполнение "Информация для документов" v14
Исправлено:
  - После клика ИЗМЕНИТЬ ищем ВЛОЖЕННЫЙ iframe sign.legal.form
  - Поля ищем по data-tag (UF_LEGAL_*) — надёжный атрибут Bitrix24
  - Убран хрупкий парсинг строк
  - Правильная обработка дат (формат ДД.ММ.ГГГГ)
"""
import argparse
import os
import sys
import time
from pathlib import Path
from datetime import datetime
import openpyxl
from playwright.sync_api import sync_playwright, Frame

# Windows-консоль часто в cp1251 — переключаем вывод на UTF-8, чтобы эмодзи в логах не роняли скрипт
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

# Маппинг: нормализованное имя колонки Excel → data-cid блока в Bitrix24 entity-editor.
# Значения сверены с form_dump (профиль 9472): паспорт/бизнес-карта — кастомные поля
# UF_USER_LEGAL_<timestamp>, остальные — системные UF_LEGAL_*.
FIELD_MAP = {
    "снилс":                                    "UF_LEGAL_SNILS",
    "адрес":                                    "UF_LEGAL_ADDRESS",
    "инн":                                      "UF_LEGAL_INN",
    "номер телефона":                           "UF_USER_LEGAL_1731454357238",
    "наименование структурного подразделения":  "UF_USER_LEGAL_1731595275595",
    "серия паспорта":                           "UF_USER_LEGAL_1779180698107",
    "номер паспорта":                           "UF_USER_LEGAL_1779181514328",
    "кем выдан":                                "UF_USER_LEGAL_1779181574898",
    "дата выдачи":                              "UF_USER_LEGAL_1779181597683",
    "код подразделения":                        "UF_USER_LEGAL_1779181809880",
    "номер бизнес карты":                       "UF_USER_LEGAL_1779181928366",
    "дата выдачи бизнес карты":                 "UF_USER_LEGAL_1779181944089",
}

# data-cid полей-дат (ожидают формат ДД.ММ.ГГГГ)
DATE_TAGS = {"UF_USER_LEGAL_1779181597683", "UF_USER_LEGAL_1779181944089"}


def normalize_date(value: str) -> str:
    """Приводит дату к формату ДД.ММ.ГГГГ. Если не дата — возвращает как есть."""
    v = str(value).strip()
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d.%m.%Y", "%d.%m.%y", "%m/%d/%Y"):
        try:
            return datetime.strptime(v, fmt).strftime("%d.%m.%Y")
        except ValueError:
            continue
    return v


class Logger:
    def __init__(self, log_path: str):
        self.log_path = log_path
        Path(log_path).write_text(
            f"=== Bitrix24 Filler Log — {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} ===\n\n",
            encoding="utf-8"
        )

    def log(self, msg: str):
        try:
            print(msg)
        except UnicodeEncodeError:
            print(msg.encode("ascii", "replace").decode("ascii"))
        with open(self.log_path, "a", encoding="utf-8") as f:
            f.write(msg + "\n")


LOG = None


def log(msg: str):
    if LOG:
        LOG.log(msg)
    else:
        print(msg)


def load_env(env_path: str = ".env") -> dict:
    env = {}
    path = Path(env_path)
    if not path.exists():
        return env
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        k, _, v = line.partition("=")
        env[k.strip()] = v.strip().strip('"').strip("'")
    return env


def read_excel(filepath: str) -> list:
    wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        wb.close()
        return []
    headers = [str(h).strip().lower().replace("\xa0", " ") if h is not None else "" for h in rows[0]]
    records = []
    for row in rows[1:]:
        if all(v is None for v in row):
            continue
        rec = {}
        for h, v in zip(headers, row):
            if h and v is not None:
                rec[h] = str(v).strip()
        if rec.get("id"):
            records.append(rec)
    wb.close()
    return records


def login(page, base_url: str, login_: str, password: str):
    log("[INFO] Авторизация — открываю браузер...")
    try:
        page.goto(f"{base_url}/", wait_until="domcontentloaded", timeout=30000)
    except Exception as e:
        log(f"[WARN] goto timeout/error: {e} — продолжаю...")

    time.sleep(2)
    cur = page.url
    log(f"[INFO] Текущий URL после открытия: {cur}")

    if base_url in cur and "login" not in cur and "auth" not in cur:
        log(f"[INFO] Уже авторизован: {cur}")
        return

    log("[INFO] Нужна авторизация, заполняю форму...")
    try:
        email_field = page.locator('input[type="email"], input[autocomplete="username"], input[name="USER_LOGIN"]').first
        email_field.wait_for(state="visible", timeout=15000)
        email_field.fill(login_)
        log("[INFO] Email введён")
        time.sleep(0.5)

        page.locator('button:has-text("Продолжить"), button[type="submit"]').first.click()
        log("[INFO] Кнопка 'Продолжить' нажата")
        time.sleep(2)

        pwd_field = page.locator('input[type="password"]').first
        pwd_field.wait_for(state="visible", timeout=10000)
        pwd_field.fill(password)
        log("[INFO] Пароль введён")
        time.sleep(0.5)

        page.locator('button:has-text("Продолжить"), button[type="submit"]').first.click()
        log("[INFO] Отправляю пароль...")

        try:
            page.wait_for_url(f"{base_url}/**", timeout=25000)
        except Exception:
            page.wait_for_load_state("domcontentloaded", timeout=25000)

        time.sleep(3)
        log(f"[INFO] ✅ Авторизован успешно: {page.url}")
    except Exception as e:
        log(f"[ERROR] Ошибка авторизации: {e}")
        try:
            page.screenshot(path="error_login.png")
            log("[ERROR] Скриншот: error_login.png")
        except Exception:
            pass
        sys.exit(1)


def wait_for_frame_by_url(page, url_part: str, timeout: float = 15) -> Frame | None:
    """Ждёт появления iframe, в URL которого есть url_part."""
    deadline = time.time() + timeout
    while time.time() < deadline:
        for fr in page.frames:
            if url_part in (fr.url or ""):
                return fr
        time.sleep(0.3)
    return None


def get_slider_frame(page, timeout: float = 10) -> Frame | None:
    """Находит iframe боковой панели профиля (SIDE_SLIDER)."""
    fr = wait_for_frame_by_url(page, "IFRAME_TYPE=SIDE_SLIDER", timeout)
    if not fr:
        fr = wait_for_frame_by_url(page, "?IFRAME=Y", timeout=5)
    return fr


def get_legal_form_frame(page, timeout: float = 15) -> Frame | None:
    """
    Находит ВЛОЖЕННЫЙ iframe формы 'Информация для документов'.
    Он появляется ПОСЛЕ клика ИЗМЕНИТЬ и содержит sign.legal.form в URL.
    """
    log("[INFO] Ожидаю iframe формы документов (sign.legal.form)...")
    fr = wait_for_frame_by_url(page, "sign.legal.form", timeout)
    if fr:
        log(f"[INFO] ✅ Iframe формы найден: {fr.url[:100]}")
    return fr


def enter_edit_mode(form_fr, timeout: float = 15) -> bool:
    """
    Включает режим правки entity-editor кликом по ссылке 'Изменить'
    в шапке (span.ui-entity-editor-header-edit-lnk) и ждёт появления input'ов.
    Делает несколько попыток клика — ссылка появляется не сразу после загрузки формы.
    """
    inputs_sel = (
        ".ui-entity-editor-content-block input:not([type='hidden']):visible, "
        ".ui-entity-editor-content-block textarea:visible"
    )
    deadline = time.time() + timeout
    clicked = False
    while time.time() < deadline:
        # уже в режиме правки?
        try:
            if form_fr.locator(inputs_sel).count() > 0:
                return True
        except Exception:
            pass
        # кликаем ссылку 'Изменить'
        try:
            lnk = form_fr.locator("span.ui-entity-editor-header-edit-lnk").first
            if lnk.is_visible(timeout=1500):
                lnk.scroll_into_view_if_needed()
                lnk.click()
                if not clicked:
                    log("[INFO] Ссылка 'Изменить' нажата.")
                    clicked = True
        except Exception:
            pass
        time.sleep(0.6)
    return False


def fill_block(form_fr, data_cid: str, value: str, dry_run: bool) -> bool:
    """Заполняет поле по name=data_cid (доступно после enter_edit_mode)."""
    try:
        el = form_fr.locator(
            f"input[name='{data_cid}']:not([type='hidden']), textarea[name='{data_cid}']"
        ).first
        el.wait_for(state="visible", timeout=4000)
        el.scroll_into_view_if_needed()
    except Exception:
        return False

    if dry_run:
        return True

    try:
        el.fill("")
        el.fill(str(value))
        time.sleep(0.1)
        el.evaluate(
            "e => { e.dispatchEvent(new Event('input', {bubbles:true}));"
            " e.dispatchEvent(new Event('change', {bubbles:true}));"
            " e.blur(); }"
        )
        return True
    except Exception as e:
        log(f"      [WARN] не удалось заполнить: {e}")
        return False


def fill_user(page, base_url: str, user_id: str, fields: dict, dry_run: bool):
    url = f"{base_url}/company/personal/user/{user_id}/"
    log(f"\n{'='*60}")
    log(f"[USER {user_id}] Открываю {url}")
    page.goto(url, wait_until="domcontentloaded")
    try:
        page.wait_for_load_state("networkidle", timeout=12000)
    except Exception:
        pass
    time.sleep(1.5)

    # ── Шаг 1: Находим iframe боковой панели профиля ──────────────────────
    log(f"[USER {user_id}] Шаг 1 — ищу iframe боковой панели...")
    slider_fr = get_slider_frame(page, timeout=10)
    if not slider_fr:
        log(f"[USER {user_id}] [ERROR] Iframe боковой панели не найден — пропуск")
        return

    log(f"[USER {user_id}] ✅ Slider iframe: {slider_fr.url[:80]}")

    # ── Шаг 2+3: Кликаем ИЗМЕНИТЬ и ждём iframe формы; при флаке — повторный клик ──
    log(f"[USER {user_id}] Шаг 2 — нажимаю ИЗМЕНИТЬ и жду iframe формы...")

    btn_selectors = [
        "#legal_info_form_container .ui-btn-round:has-text('ИЗМЕНИТЬ')",
        "#legal_info_form_container button:has-text('ИЗМЕНИТЬ')",
        "button.ui-btn-round:has-text('ИЗМЕНИТЬ')",
        "button:has-text('ИЗМЕНИТЬ')",
        "a.ui-btn:has-text('ИЗМЕНИТЬ')",
    ]

    def click_edit_btn() -> bool:
        for sel in btn_selectors:
            try:
                btn = slider_fr.locator(sel).first
                if btn.is_visible(timeout=2000):
                    btn.scroll_into_view_if_needed()
                    time.sleep(0.3)
                    btn.click()
                    return True
            except Exception:
                continue
        return False

    form_fr = None
    for attempt in range(1, 4):  # до 3 попыток клика
        if not click_edit_btn():
            log(f"[USER {user_id}] [ERROR] Кнопка ИЗМЕНИТЬ не найдена (попытка {attempt})")
            try:
                page.screenshot(path=f"error_no_btn_{user_id}.png")
            except Exception:
                pass
            return
        log(f"[USER {user_id}] ✅ ИЗМЕНИТЬ нажата (попытка {attempt}), жду форму...")
        form_fr = get_legal_form_frame(page, timeout=12)
        if form_fr:
            break
        log(f"[USER {user_id}] iframe формы не появился — повторяю клик...")
        time.sleep(1)

    if not form_fr:
        log(f"[USER {user_id}] [ERROR] iframe формы (sign.legal.form) не найден за 3 попытки — пропуск")
        try:
            page.screenshot(path=f"error_no_form_{user_id}.png")
        except Exception:
            pass
        return

    filled = []
    skipped = []

    # Включаем режим правки (после этого появляются input[name=...])
    if not enter_edit_mode(form_fr, timeout=15):
        log(f"[USER {user_id}] [ERROR] Не удалось включить режим правки формы.")
        try:
            Path(f"form_dump_{user_id}.html").write_text(form_fr.content(), encoding="utf-8")
            page.screenshot(path=f"debug_form_{user_id}.png")
        except Exception:
            pass
        return
    log(f"[USER {user_id}] ✅ Режим правки включён.")

    # ── Шаг 4: Заполняем поля по FIELD_MAP (input[name=data_cid]) ─────────
    log(f"[USER {user_id}] Шаг 4 — заполняю поля ({len(fields)} из Excel)...")
    for col_name, value in fields.items():
        data_cid = FIELD_MAP.get(col_name.strip().lower())
        if not data_cid:
            skipped.append(f"{col_name} (нет в FIELD_MAP)")
            continue
        if data_cid in DATE_TAGS:
            value = normalize_date(value)
        log(f"  • {col_name} [{data_cid}] = '{value}'")
        if fill_block(form_fr, data_cid, value, dry_run):
            filled.append(data_cid)
        else:
            skipped.append(f"{col_name} → {data_cid} (поле не открылось)")

    if not filled:
        try:
            Path(f"form_dump_{user_id}.html").write_text(form_fr.content(), encoding="utf-8")
            log(f"[USER {user_id}] Ни одно поле не открылось — HTML сохранён: form_dump_{user_id}.html")
        except Exception:
            pass

    try:
        page.screenshot(path=f"debug_form_{user_id}.png")
    except Exception:
        pass

    # ── Шаг 5: Сохранение ────────────────────────────────────────────────
    if not dry_run and filled:
        log(f"[USER {user_id}] Шаг 5 — сохраняю ({len(filled)} полей)...")
        save_selectors = [
            "button.ui-btn-success:has-text('СОХРАНИТЬ')",
            "button.ui-btn-success",
            "button:has-text('СОХРАНИТЬ')",
            "button:has-text('Сохранить')",
        ]
        saved = False
        for fr in [form_fr, slider_fr]:
            for sel in save_selectors:
                try:
                    btn = fr.locator(sel).first
                    if btn.is_visible(timeout=2000):
                        btn.click()
                        time.sleep(2)
                        log(f"[USER {user_id}] ✅ СОХРАНЕНО: {filled}")
                        saved = True
                        break
                except Exception:
                    continue
            if saved:
                break

        if not saved:
            log(f"[USER {user_id}] [ERROR] Кнопка СОХРАНИТЬ не найдена")
            try:
                page.screenshot(path=f"error_no_save_{user_id}.png")
            except Exception:
                pass
    elif dry_run:
        log(f"[USER {user_id}] [DRY-RUN] Заполнено бы: {filled}")
    else:
        log(f"[USER {user_id}] Нечего сохранять")

    if skipped:
        log(f"[USER {user_id}] ⚠️  Пропущены: {skipped}")


def main():
    global LOG

    parser = argparse.ArgumentParser(
        description="Bitrix24 — автозаполнение Информации для документов v14"
    )
    parser.add_argument("--file", required=True, help="Excel-файл с данными сотрудников")
    parser.add_argument("--env", default=".env", help="Путь к .env файлу")
    parser.add_argument("--headless", action="store_true", help="Запуск без окна браузера")
    parser.add_argument("--dry-run", action="store_true", help="Тест без сохранения")
    parser.add_argument("--delay", type=float, default=1.5, help="Задержка между пользователями (сек)")
    parser.add_argument("--user-id", help="Обработать только одного пользователя по ID")
    args = parser.parse_args()

    log_path = f"log_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
    LOG = Logger(log_path)
    log(f"[INFO] Лог сохраняется в: {log_path}")
    if args.dry_run:
        log("[INFO] *** РЕЖИМ DRY-RUN — изменения НЕ сохраняются ***")

    # Загружаем настройки
    env = load_env(args.env)
    login_ = env.get("BITRIX_LOGIN") or os.environ.get("BITRIX_LOGIN")
    password = env.get("BITRIX_PASSWORD") or os.environ.get("BITRIX_PASSWORD")
    base_url = (env.get("BITRIX_URL") or os.environ.get("BITRIX_URL", "")).rstrip("/")

    if not all([login_, password, base_url]):
        log("[ERROR] Не заданы BITRIX_LOGIN / BITRIX_PASSWORD / BITRIX_URL в .env")
        sys.exit(1)

    # Читаем Excel
    records = read_excel(args.file)
    log(f"[INFO] Записей в файле: {len(records)}")

    if args.user_id:
        records = [r for r in records if str(r.get("id", "")).strip() == str(args.user_id).strip()]
        log(f"[INFO] После фильтра --user-id={args.user_id}: {len(records)} записей")

    if not records:
        log("[WARN] Нет записей для обработки")
        sys.exit(0)

    # Запускаем браузер
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=args.headless, slow_mo=80)
        context = browser.new_context(viewport={"width": 1400, "height": 900})
        page = context.new_page()

        login(page, base_url, login_, password)

        ok_count = 0
        err_count = 0

        for i, record in enumerate(records, 1):
            user_id = record.pop("id")
            fields = {k: v for k, v in record.items() if v and str(v).strip()}

            log(f"\n[PROGRESS] {i}/{len(records)} — пользователь ID={user_id}")

            if not fields:
                log(f"[USER {user_id}] Нет данных для заполнения, пропуск")
                continue

            try:
                fill_user(page, base_url, user_id, fields, dry_run=args.dry_run)
                ok_count += 1
            except Exception as e:
                log(f"[USER {user_id}] [CRITICAL ERROR] {e}")
                err_count += 1
                try:
                    page.screenshot(path=f"error_critical_{user_id}.png")
                except Exception:
                    pass

            if i < len(records):
                time.sleep(args.delay)

        browser.close()

    log(f"\n{'='*60}")
    log(f"[ИТОГ] Обработано: {ok_count + err_count}, успешно: {ok_count}, ошибок: {err_count}")
    log(f"[INFO] Лог: {log_path}")


if __name__ == "__main__":
    main()
