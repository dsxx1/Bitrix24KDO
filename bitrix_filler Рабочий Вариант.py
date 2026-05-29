"""
Bitrix24 — Диагностическая версия v2 (Исправленный клик)
"""
import argparse
import os
import sys
import time
from pathlib import Path
from datetime import datetime
import openpyxl
from playwright.sync_api import sync_playwright

FIELD_MAP = {
    "снилс": "UF_LEGAL_SNILS",
    "серия паспорта": "UF_LEGAL_PASSPORT_SERIES",
    "номер паспорта": "UF_LEGAL_PASSPORT_NUMBER",
    "кем выдан": "UF_LEGAL_PASSPORT_ISSUED_BY",
    "дата выдачи": "UF_LEGAL_PASSPORT_DATE",
    "код подразделения": "UF_LEGAL_PASSPORT_DIVISION",
    "номер бизнес карты": "UF_LEGAL_BCARD_NUMBER",
    "дата выдачи бизнес карты": "UF_LEGAL_BCARD_DATE",
}

class Logger:
    def __init__(self, log_path: str):
        self.log_path = log_path
        Path(log_path).write_text(f"=== Bitrix24 Diagnostic Log — {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} ===\n\n", encoding="utf-8")
    
    def log(self, msg: str):
        print(msg)
        with open(self.log_path, "a", encoding="utf-8") as f:
            f.write(msg + "\n")

LOG = None

def log(msg):
    if LOG:
        LOG.log(msg)
    else:
        print(msg)

def load_env(env_path: str = ".env") -> dict:
    env = {}
    path = Path(env_path)
    if not path.exists():
        log(f"[WARN] .env файл не найден: {env_path}")
        return env
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, _, val = line.partition("=")
        env[key.strip()] = val.strip().strip('"').strip("'")
    return env

def login(page, base_url: str, login_: str, password: str):
    log(f"[INFO] Авторизация на {base_url} ...")
    page.goto(f"{base_url}/", wait_until="domcontentloaded")
    time.sleep(2)
    
    current = page.url
    if "auth2.bitrix24.net" not in current and "/login" not in current and "oauth" not in current:
        if base_url in current:
            log(f"[INFO] Уже авторизован: {current}")
            return

    log(f"[INFO] Страница логина: {current}")
    email_input = page.locator('input[type="email"], input[name="USER_LOGIN"], input[autocomplete="username"]').first
    email_input.wait_for(state="visible", timeout=10000)
    email_input.fill(login_)
    time.sleep(0.5)
    page.locator('button:has-text("Продолжить"), button[type="submit"]').first.click()
    time.sleep(2)

    password_input = page.locator('input[type="password"]').first
    password_input.wait_for(state="visible", timeout=10000)
    password_input.fill(password)
    time.sleep(0.5)
    page.locator('button:has-text("Продолжить"), button[type="submit"]').first.click()

    try:
        page.wait_for_url(f"{base_url}/**", timeout=20000)
    except Exception:
        page.wait_for_load_state("domcontentloaded", timeout=20000)
    time.sleep(3)
    log(f"[INFO] После логина URL: {page.url}")

def get_legal_form_frame(page, timeout: int = 10000):
    """
    Находит КОНКРЕТНЫЙ iframe с формой документов (sign.legal.form),
    а не первый попавшийся SIDE_SLIDER.
    """
    log("[INFO] Поиск iframe с формой документов (sign.legal.form)...")
    
    start = time.time()
    while time.time() - start < timeout:
        for frame in page.frames:
            url = frame.url or ""
            # Ищем именно компонент формы документов
            if "sign.legal.form" in url and "IFRAME_TYPE=SIDE_SLIDER" in url:
                try:
                    frame.locator("body").wait_for(state="attached", timeout=2000)
                    log(f"[INFO] ✅ Найден iframe формы: {url[:100]}...")
                    return frame  # Возвращаем Frame, а не FrameLocator!
                except:
                    continue
        time.sleep(0.3)
    
    log("[ERROR] ❌ Iframe с формой не найден")
    return None

def diagnose_page(page, user_id: str):
    url = f"https://sks-portal.bitrix24.ru/company/personal/user/{user_id}/"
    log(f"\n[DIAGNOSTIC] Открываю {url}")
    page.goto(url, wait_until="domcontentloaded")
    time.sleep(5)
    
    page.screenshot(path=f"diagnostic_full_{user_id}.png", full_page=True)
    log(f"[DIAGNOSTIC] Скриншот всей страницы: diagnostic_full_{user_id}.png")
    
    # ── КЛЮЧЕВОЙ МОМЕНТ: Получаем iframe ──
    profile_frame = get_profile_frame(page)
    
    if not profile_frame:
        log("[ERROR] Не удалось получить доступ к iframe.")
        return

    log("\n[DIAGNOSTIC] --- РАБОТАЕМ ВНУТРИ IFRAME ---")

    # ---------------------------------------------------------
    # НОВАЯ ЛОГИКА: Ищем КОНКРЕТНУЮ кнопку, а не все подряд
    # ---------------------------------------------------------
    
    log(f"\n[DIAGNOSTIC] Ищем ГЛАВНУЮ кнопку 'ИЗМЕНИТЬ' (с классом ui-btn-round):")
    
    # Этот селектор ищет кнопку, у которой есть класс 'ui-btn-round' и текст 'ИЗМЕНИТЬ'
    # Это исключает мелкие ссылки "изменить" внутри текстовых блоков
    correct_btn_selector = "button.ui-btn-round:has-text('ИЗМЕНИТЬ')"
    
    try:
        edit_btn = profile_frame.locator(correct_btn_selector).first
        
        # Ждем появления (иногда кнопка грузится с задержкой)
        edit_btn.wait_for(state="visible", timeout=5000)
        
        btn_text = edit_btn.inner_text().strip()
        btn_class = edit_btn.get_attribute("class")
        
        log(f"[DIAGNOSTIC] ✅ Найдена правильная кнопка!")
        log(f"  Текст: '{btn_text}'")
        log(f"  Класс: '{btn_class}'")
        
        # Клик
        edit_btn.scroll_into_view_if_needed()
        time.sleep(0.5)
        log(f"  >>> НАЖИМАЮ КНОПКУ...")
        edit_btn.click()
        
        # Ждем открытия окна редактирования (проверяем, появились ли input-ы)
        time.sleep(2)
        
        log(f"\n[DIAGNOSTIC] Проверяю, открылся ли режим редактирования...")
        # Ищем любое поле ввода, которое должно появиться после нажатия
        test_input = profile_frame.locator("input[data-tag='UF_LEGAL_SNILS'], input[data-tag]").first
        
        try:
            test_input.wait_for(state="visible", timeout=5000)
            log(f"[DIAGNOSTIC] ✅✅✅ УСПЕХ! Поля редактирования видны!")
            
            # Выводим первые 5 найденных полей
            inputs = profile_frame.locator("input[data-tag], textarea[data-tag]").all()
            log(f"[DIAGNOSTIC] Найдено полей: {len(inputs)}")
            for i, inp in enumerate(inputs[:5]):
                tag = inp.get_attribute("data-tag")
                log(f"  Поле {i}: data-tag='{tag}'")
                
        except:
            log(f"[DIAGNOSTIC] ⚠️ Поля не появились. Возможно, открылось другое окно.")

    except Exception as e:
        log(f"[DIAGNOSTIC] ❌ Ошибка при поиске или клике по главной кнопке: {e}")

    # ---------------------------------------------------------
    # Старый код (просто для информации, если кнопка не нашлась)
    # ---------------------------------------------------------
    log(f"\n[DIAGNOSTIC] --- Список ВСЕХ полей ввода (на всякий случай) ---")
    try:
        inputs = profile_frame.locator("input[data-tag], textarea[data-tag]").all()
        if not inputs:
            log("  (Полей с data-tag не найдено)")
        else:
            for inp in inputs:
                try:
                    data_tag = inp.get_attribute("data-tag") or ""
                    visible = inp.is_visible()
                    log(f"  data-tag='{data_tag}' visible={visible}")
                except:
                    pass
    except Exception as e:
        log(f"  Ошибка чтения полей: {e}")

def main():
    global LOG
    parser = argparse.ArgumentParser()
    parser.add_argument("--user-id", required=True)
    args = parser.parse_args()
    
    log_path = f"diagnostic_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
    LOG = Logger(log_path)
    log(f"[INFO] Лог: {log_path}")
    
    env = load_env(".env")
    login_ = env.get("BITRIX_LOGIN") or os.environ.get("BITRIX_LOGIN")
    password = env.get("BITRIX_PASSWORD") or os.environ.get("BITRIX_PASSWORD")
    base_url = (env.get("BITRIX_URL") or os.environ.get("BITRIX_URL", "")).rstrip("/")
    
    if not all([login_, password, base_url]):
        log("[ERROR] Не заданы BITRIX_LOGIN, BITRIX_PASSWORD или BITRIX_URL")
        sys.exit(1)
    
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False, slow_mo=100)  
        context = browser.new_context(viewport={"width": 1400, "height": 900})
        page = context.new_page()
        
        login(page, base_url, login_, password)
        diagnose_page(page, args.user_id)
        
        input("\n[INFO] Нажмите Enter для завершения...")
        browser.close()

if __name__ == "__main__":
    main()