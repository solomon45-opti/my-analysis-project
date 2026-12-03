# -*- coding: utf-8 -*-
"""
Автоподача заявлений в Росреестр: «Внесение изменений в записи реестра прав».
Страница: https://lk.rosreestr.ru/eservices/other/modification

v26: e-mail заполняется только посимвольным вводом с клавиатуры (fill_email) с
     закрытием подсказки автозаполнения — раньше поля email забивались мусором;
     upload_file теперь делает до 3 попыток прикрепления, следит за ошибками «Network
     Error» и по желанию (SAFE_ASCII_NAMES) прикрепляет копии файлов с латинскими
     именами.

v29: скрипт можно запускать из консоли QGIS — завершение через SystemExit
     больше не вылетает наружу (раньше это закрывало весь QGIS); сообщения
     об остановке печатаются в консоль.

v30: файл подписи ищется автоматически по вариантам имени (точное из настроек,
     «документ.pdf.sig», «документ.sig» и др.), а имя подписи на сайте всегда
     строится из имени документа — переименование подписи вручную и точность
     имени в настройках больше не критичны.

v28: проверка всех файлов и подписей из настроек при старте (понятно, какой
     именно файл не найден, с подсказкой похожих имён); понятная ошибка вместо
     «WinError 2», если файла нет; повтор номера при сбое и автоперезапуск
     браузера, если он закрылся; телефоны вида «+7 (…» больше не считаются
     «не записавшимися».

v25: перед КАЖДЫМ номером скрипт безусловно открывает FORM_URL заново
     (после отправки Росреестр перебрасывает на главную — это нормально,
     следующий проход цикла возвращает браузер на форму нового заявления).
     Плюс всё накопленное: «Выбор объекта» по подсказке с кадастровым
     номером, «Заполните адрес» (шатров → Шатровский р-н → Сохранить),
     умное «Далее» (ждёт перехода, печатает ошибки, до 3 попыток),
     «Иной документ» через фильтр и дерево, очистка полей перед вводом,
     лог отправленных ДО подсветки, подсветка с перезапросом,
     браузер в конце не закрывается.

Запуск:  python rosreestr_auto_v25.py
v31: режим FILL_ONLY_MODE — скрипт только заполняет заявление и
     останавливается; «Далее», подпись и отправку делает пользователь.
     Скрипт ждёт отправку (WAIT_AFTER_FILL_SEC), сам замечает её
     (успех на странице или уход с адреса формы), записывает номер
     в отправленные и завершается — следующий запуск берёт следующий
     номер. Если за время ожидания отправки не было — номер в лог
     НЕ пишется и будет заполнен заново при следующем запуске.
v33: форма адреса — кнопка сохранения теперь нажимается с ожиданием активности и проверкой, что форма закрылась (раньше клик был «вслепую» и мог не сработать).

v32: непрерывный режим — после отправки заявления скрипт сам открывает
     форму следующего заявления и заполняет её, перезапуск не нужен.
     Если отправка не зафиксирована за время ожидания, показывается
     диалог: «Заполнить заново» / «Следующий номер» / «Остановить».
v27: safe_copy строит имя подписи из имени документа (парные имена,
     точки в датах сохраняются) — раньше подпись получала имя без точки
     перед pdf и сайт не связывал файл с подписью.

Зависимости: selenium, openpyxl (скрипт сам ставит их при отсутствии).
ВАЖНО: перед запуском полностью закройте браузер (включая фоновый режим в трее).
"""

import os
import socket
import subprocess
import sys
import time

# --- зависимости ---
try:
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options
    from selenium.webdriver.chrome.service import Service
    from selenium.webdriver.common.by import By
    from selenium.webdriver.common.keys import Keys
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.webdriver.support.ui import WebDriverWait
except ImportError:
    print("selenium не найден — устанавливаю...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "selenium"])
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options
    from selenium.webdriver.chrome.service import Service
    from selenium.webdriver.common.by import By
    from selenium.webdriver.common.keys import Keys
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.webdriver.support.ui import WebDriverWait

try:
    from openpyxl import load_workbook
    from openpyxl.styles import PatternFill
except ImportError:
    print("openpyxl не найден — устанавливаю...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl"])
    from openpyxl import load_workbook
    from openpyxl.styles import PatternFill

if sys.stdout and hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
    except Exception:
        pass

# ============================== НАСТРОЙКИ ==============================

FOLDER = r"D:\загрузки\_result (17)\Полномочия"
TABLE_FILE = os.path.join(FOLDER, "номера.xlsx")
NUMBER_COLUMN = "rosreestr_owners"

FORM_URL = "https://lk.rosreestr.ru/eservices/other/modification"

REG_DATE = "13.11.2026"
CHANGE_TEXT = ("Об утверждении результатов определения размеров долей, "
               "выраженных в гектарах или в балло-гектарах, в виде простой правильной дроби.")
OVERWRITE_CONSTANTS = True

# --- объект недвижимости (Описание объекта) ---
OBJECT_TYPE     = "Земельный участок"
OBJECT_KAD      = "45:21:000000:91"
OBJECT_WAIT_SEC = 10   # сколько секунд ждать подсказку после ввода номера

# Адрес объекта: что вводить в первую строку формы и какой вариант выбрать
ADDRESS_SEARCH = "шатров"
ADDRESS_PICK   = "Шатровский р-н"

# --- шапка заявителя ---
HEAD_RADIOS = [
    ("ownRole",      "Представитель правообладателя", "от чьего имени подается заявление"),
    ("subjectRole",  "Субъект публичного права",      "категорию правообладателя"),
    ("publicSubject","Иное",                          "данные субъекта публичного права"),
]
HEAD_FIELDS = [
    ("publicSubjectInformation[0].other",     "Администрация Шатровского муниципального округа Курганской области"),
    ("publicSubjectInformation[0].phone",     "3525792272"),
    ("publicSubjectInformation[0].email",     "keash@mail.ru"),
    ("governmentRepresentative.fullname",     "АДМИНИСТРАЦИЯ ШАТРОВСКОГО МУНИЦИПАЛЬНОГО ОКРУГА КУРГАНСКОЙ ОБЛАСТИ"),
    ("governmentRepresentative.inn",          "4508010479"),
    ("governmentRepresentative.phone",        "3525791810"),
    ("governmentRepresentative.email",        "45t02202@kurganobl.ru"),
]

DOCS = [
    {
        "file":   "Постановление № 750 от 13.11.2026.pdf",
        "sig":    "Постановление № 750 от 13.11.2026.pdf.sig",
        "name":   "Постановление Администрации Шатровского муниципального округа",
        "number": "750",
        "date":   "13.11.2026",
        "issuer": "Администрация Шатровского муниципального округа",
    },
]

AUTH_BLOCKS = [
    {
        "prefix": "representativeAuthorityConfirmationDocument",
        "file":   "Решение Думы Шатровского муниципального округа № 11 от 29..09.2026.pdf",
        "sig":    "Решение Думы Шатровского муниципального округа № 11 от 29..09.2026.pdf.sig",
        "number": "11",
        "date":   "29.09.2026",
        "issuer": "Дума Шатровского муниципального округа",
    },
    {
        "prefix": "userAuthorityConfirmationDocument",
        "file":   "Решение Думы Шатровского муниципального округа № 11 от 29..09.2026 — копия.pdf",
        "sig":    "Решение Думы Шатровского муниципального округа № 11 от 29..09.2026 — копия.pdf.sig",
        "number": "11",
        "date":   "29.09.2026",
        "issuer": "Дума Шатровского муниципального округа",
    },
]

BROWSER = "chromium"
CHROMIUM_EXE = None
CHROMEDRIVER_PATH = r"D:\загрузки\_result (17)\Полномочия\chromedriver.exe"
DEBUG_PORT = 9222

CHROMIUM_USER_DATA = os.path.expandvars(r"%LOCALAPPDATA%\Chromium\User Data")
YANDEX_USER_DATA   = os.path.expandvars(r"%LOCALAPPDATA%\Yandex\YandexBrowser\User Data")
CHROME_PROFILE_DIR = r"C:\rosreestr_chrome_profile"
EDGE_USER_DATA     = os.path.expandvars(r"%LOCALAPPDATA%\Microsoft\Edge\User Data")

BROWSERS = {
    "chromium": {
        "exe_name": "chrome.exe",
        "candidates": [
            os.path.expandvars(r"%LOCALAPPDATA%\Chromium\Application\chrome.exe"),
            r"C:\Program Files\Chromium\Application\chrome.exe",
            r"C:\Program Files (x86)\Chromium\Application\chrome.exe",
        ],
        "user_data": CHROMIUM_USER_DATA,
        "profile": "Default",
        "title": "Chromium",
        "override": "CHROMIUM_EXE",
    },
    "yandex": {
        "exe_name": "browser.exe",
        "candidates": [
            os.path.expandvars(r"%LOCALAPPDATA%\Yandex\YandexBrowser\Application\browser.exe"),
            r"C:\Program Files\Yandex\YandexBrowser\Application\browser.exe",
            r"C:\Program Files (x86)\Yandex\YandexBrowser\Application\browser.exe",
        ],
        "user_data": YANDEX_USER_DATA,
        "profile": "Default",
        "title": "Яндекс.Браузер",
        "override": None,
    },
    "chrome": {
        "exe_name": "chrome.exe",
        "candidates": [
            os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"),
            r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        ],
        "user_data": CHROME_PROFILE_DIR,
        "profile": "Default",
        "title": "Google Chrome",
        "override": None,
    },
    "edge": {
        "exe_name": "msedge.exe",
        "candidates": [
            r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
            r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        ],
        "user_data": EDGE_USER_DATA,
        "profile": "Default",
        "title": "Microsoft Edge",
        "override": None,
    },
}

SIGN_AUTOMATICALLY = True
CERT_KEYWORD  = "Киселева"
CERT_KEYWORD2 = "Алёна"
SIGN_WAIT_SEC = 90
SEND_WAIT_SEC = 90

# --- режим «только заполнение» ---
FILL_ONLY_MODE = True     # True: скрипт заполняет заявление и останавливается;
                          # «Далее», подпись и отправку делает пользователь.
                          # После отправки скрипт сам заметит её, запишет номер
                          # в отправленные и завершится — следующий запуск
                          # возьмёт следующий номер.
WAIT_AFTER_FILL_SEC = 7200    # сколько секунд ждать вашей отправки (2 часа)
SUBMIT_POLL_SEC = 3           # как часто проверять, отправлено ли заявление

PAUSE_BEFORE_SEND = True
RETRY_PER_NUMBER = 1      # сколько раз повторять номер при ошибке заполнения
START_FROM = 0
DONE_LOG = os.path.join(FOLDER, "_отправлено.log")
YELLOW = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
SCREENSHOT_DIR = os.path.join(FOLDER, "_скриншоты")
# =======================================================================


def is_gui():
    return "QGIS" in (sys.executable or "").upper() or "qgis" in sys.argv[0].lower()


def ask_choice(question, options):
    """Спрашивает пользователя, что делать дальше. В QGIS — диалог с кнопками,
    в консоли — ввод цифры. Возвращает индекс выбранного варианта (int)."""
    if is_gui():
        try:
            from qgis.PyQt.QtWidgets import QMessageBox
            mb = QMessageBox(QMessageBox.Question, "Росреестр: авто-подача",
                             question, QMessageBox.NoButton, None)
            btns = []
            for opt in options:
                btns.append(mb.addButton(opt, QMessageBox.AcceptRole))
            mb.setDefaultButton(btns[0])
            mb.exec_()
            clicked = mb.clickedButton()
            for i, b in enumerate(btns):
                if clicked is b:
                    return i
            return 0
        except Exception:
            pass
    print()
    for i, opt in enumerate(options, 1):
        print(f"  {i}. {opt}")
    while True:
        v = input(f"Выберите вариант 1-{len(options)}: ").strip()
        if v.isdigit() and 1 <= int(v) <= len(options):
            return int(v) - 1


def ui_pause(message):
    if is_gui():
        try:
            from qgis.PyQt.QtWidgets import QMessageBox
            QMessageBox.information(None, "Росреестр: авто-подача", message)
            return
        except Exception:
            pass
    input(message + " (Enter — продолжить) ")


# ----------------------------- таблица ---------------------------------

def read_numbers():
    if not os.path.exists(TABLE_FILE):
        raise SystemExit(f"Таблица не найдена: {TABLE_FILE}")
    wb = load_workbook(TABLE_FILE, read_only=True, data_only=True)
    ws = wb.active
    rows = []
    for r in ws.iter_rows(values_only=True):
        if r and any(v not in (None, "") for v in r):
            rows.append([str(v).strip() if v is not None else "" for v in r])
    if not rows:
        raise SystemExit("Таблица пустая.")
    header = rows[0]
    if NUMBER_COLUMN in header:
        i = header.index(NUMBER_COLUMN)
        data = [r[i] for r in rows[1:] if len(r) > i and r[i]]
    else:
        print(f"Столбец «{NUMBER_COLUMN}» не найден — беру первый столбец.")
        data = [r[0] for r in rows[1:] if r]
    return [n for n in data if n]


def done_set():
    if not os.path.exists(DONE_LOG):
        return set()
    with open(DONE_LOG, "r", encoding="utf-8") as f:
        return {l.strip() for l in f if l.strip()}


def mark_done(num):
    """Записывает номер в лог отправленных — сразу после успешной отправки."""
    with open(DONE_LOG, "a", encoding="utf-8") as f:
        f.write(num + "\n")
    print(f"  номер {num} записан в {DONE_LOG}")


def color_numbers(numbers):
    wb = load_workbook(TABLE_FILE)
    ws = wb.active
    touched = 0
    for row in ws.iter_rows(min_col=1, max_col=1):
        for c in row:
            if c.value and str(c.value).strip() in numbers:
                c.fill = YELLOW
                touched += 1
    wb.save(TABLE_FILE)
    print(f"  заливка: подсвечено ячеек — {touched}")


def color_numbers_safe(numbers):
    """Подсветка с защитой от открытого в Excel файла: просит закрыть
    и повторяет; при неудаче номер остаётся в логе и подсветится
    при следующем запуске."""
    for attempt in range(3):
        try:
            color_numbers(numbers)
            return
        except PermissionError:
            if attempt < 2:
                ui_pause(f"Файл «{os.path.basename(TABLE_FILE)}» открыт в Excel — "
                         "закройте его (всю книгу Excel) и нажмите OK/Enter для подсветки.")
            else:
                print("  ! подсветка не удалась — номер уже записан в лог, "
                      "подсветится при следующем запуске скрипта")
        except Exception as e:
            print(f"  ! подсветка не удалась ({type(e).__name__}: {e}) — "
                  "номер уже записан в лог, подсветится при следующем запуске")
            return


def sync_colors_with_log():
    done = done_set()
    if done:
        print(f"В логе отправленных: {len(done)} номеров — подсвечиваю жёлтым.")
        try:
            color_numbers(done)
        except PermissionError:
            ui_pause(f"Файл «{os.path.basename(TABLE_FILE)}» открыт в Excel — "
                     "закройте его и нажмите OK/Enter для подсветки.")
            try:
                color_numbers(done)
            except Exception as e:
                print(f"  ! подсветка опять не удалась ({type(e).__name__}) — "
                      "закройте Excel и перезапустите скрипт, подсветка повторится")
        except Exception as e:
            print(f"  ! подсветка не удалась ({type(e).__name__}: {e})")


# ----------------------------- браузер ---------------------------------

def find_exe(cfg):
    override = cfg.get("override")
    if override and globals().get(override):
        p = globals()[override]
        if os.path.exists(p):
            return p
        raise SystemExit(f"Указанный путь к браузеру не существует: {p}")
    for p in cfg["candidates"]:
        if os.path.exists(p):
            return p
    raise SystemExit(
        f"Не нашёл исполняемый файл {cfg['title']}. Укажите путь в {cfg['override']} или другом соответствующем параметре.")


def _tasklist_text():
    try:
        raw = subprocess.run(["tasklist"], capture_output=True).stdout or b""
    except Exception:
        return ""
    for enc in ("cp866", "utf-8", "cp1251"):
        try:
            return raw.decode(enc, errors="replace")
        except Exception:
            continue
    return ""


def close_browser_processes(exe_path, title):
    name = os.path.basename(exe_path)
    out = _tasklist_text()
    if name not in out:
        return
    print(f"{title} сейчас запущен (возможно, в фоне).")
    ui_pause(f"Полностью закройте {title} (включая значок в трее), затем нажмите OK/Enter.")
    time.sleep(1)
    out = _tasklist_text()
    if name in out:
        print(f"  Процесс {name} ещё жив — завершаю принудительно.")
        try:
            subprocess.run(["taskkill", "/IM", name, "/F"], capture_output=True)
        except Exception:
            pass
        time.sleep(2)


def make_driver(cfg):
    exe = find_exe(cfg)
    close_browser_processes(exe, cfg["title"])
    print(f"Запускаю {cfg['title']} с профилем {cfg['user_data']} ...")
    subprocess.Popen([
        exe,
        f"--remote-debugging-port={DEBUG_PORT}",
        f"--user-data-dir={cfg['user_data']}",
        f"--profile-directory={cfg['profile']}",
        "--no-first-run", "--no-default-browser-check",
    ])
    for _ in range(120):
        try:
            s = socket.create_connection(("127.0.0.1", DEBUG_PORT), timeout=0.5)
            s.close()
            break
        except OSError:
            time.sleep(0.5)
    else:
        raise SystemExit("Не дождался порта отладки браузера — попробуйте перезапустить скрипт.")
    opts = Options()
    opts.debugger_address = f"127.0.0.1:{DEBUG_PORT}"
    global CHROMEDRIVER_PATH
    if CHROMEDRIVER_PATH and not os.path.exists(CHROMEDRIVER_PATH):
        print("! Драйвер не найден по пути CHROMEDRIVER_PATH — пусть Selenium подберёт сам")
        CHROMEDRIVER_PATH = None
    if CHROMEDRIVER_PATH:
        driver = webdriver.Chrome(service=Service(CHROMEDRIVER_PATH), options=opts)
    else:
        driver = webdriver.Chrome(options=opts)
    return driver


def open_form(driver):
    """Открывает форму нового заявления и ждёт её загрузки.
    Вызывается перед КАЖДЫМ номером: после отправки Росреестр перебрасывает
    на главную — здесь мы всегда возвращаемся на FORM_URL."""
    driver.get(FORM_URL)
    WebDriverWait(driver, 120).until(lambda d:
        d.find_elements(By.ID, "registryChangeAction.regNumber") or
        d.find_elements(By.XPATH, "//input[@type='radio' and @name='ownRole']"))
    time.sleep(1)
    print(f"Форма загружена ({FORM_URL})")


# ------------------------- работа с формой -----------------------------

JS_SET = """
const el = arguments[0], v = arguments[1];
const proto = el.tagName === 'TEXTAREA' ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype;
const setter = Object.getOwnPropertyDescriptor(proto, 'value').set;
el.focus();
setter.call(el, '');
setter.call(el, v);
el.dispatchEvent(new Event('input', {bubbles: true}));
el.dispatchEvent(new Event('change', {bubbles: true}));
el.blur();
"""


def js_set(driver, el, value):
    driver.execute_script(JS_SET, el, value)


def scroll_to(driver, el):
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
    time.sleep(0.2)


def _nums(s):
    return "".join(ch for ch in (s or "") if ch.isdigit())


def _same(got, value):
    if got == value:
        return True
    gv, vv = _nums(got), _nums(value)
    # телефон: «+7 (352) 579-22-72» считается равным «3525792272»
    if len(vv) == 10 and gv in ("7" + vv, "8" + vv, vv):
        return True
    return bool(value) and value.isdigit() and _nums(got) == value


def _clear_and_type(el, value):
    el.click()
    el.send_keys(Keys.CONTROL, "a")
    el.send_keys(Keys.DELETE)
    el.send_keys(value)
    try:
        el.send_keys(Keys.ESCAPE)  # закрыть подсказку автозаполнения браузера
    except Exception:
        pass
    el.send_keys(Keys.TAB)


def fill_input(driver, el_id, value, label="поле"):
    """Находит input по id, заполняет через JS, при несовпадении — ввод с клавиатуры."""
    el = WebDriverWait(driver, 15).until(
        EC.presence_of_element_located((By.ID, el_id)))
    if el.get_attribute("disabled"):
        print(f"  ! {label} отключён — пропускаю")
        return False
    scroll_to(driver, el)
    js_set(driver, el, value)
    got = el.get_attribute("value")
    if not _same(got, value):
        try:
            _clear_and_type(el, value)
        except Exception:
            pass
        time.sleep(0.3)
        got = el.get_attribute("value")
    if _same(got, value):
        print(f"  ✓ {label}: {value if len(value) <= 60 else value[:57] + '...'}")
        return True
    print(f"  ! {label}: не записалось (в поле: «{got}»)")
    return False


def fill_if_empty(driver, el_id, value, label="поле"):
    el = WebDriverWait(driver, 15).until(
        EC.presence_of_element_located((By.ID, el_id)))
    cur = el.get_attribute("value") or ""
    if cur.strip() and not OVERWRITE_CONSTANTS:
        print(f"  • {label}: уже заполнено («{cur[:40]}{'…' if len(cur) > 40 else ''}»)")
        return True
    return fill_input(driver, el_id, value, label)


def fill_email(driver, el_id, value, label="email"):
    """Почта: только посимвольный ввод с клавиатуры. js_set и автозаполнение
    браузера на этих полях дают мусор вида «45t02202kurganobl.ru...».
    Поле чистится тремя способами, ввод посимвольный, после ввода ESC
    (закрыть выпавший список автозаполнения) и строгая проверка результата;
    до 3 попыток."""
    el = WebDriverWait(driver, 15).until(
        EC.presence_of_element_located((By.ID, el_id)))
    if el.get_attribute("disabled"):
        print(f"  ! {label} отключён — пропускаю")
        return False
    for attempt in range(3):
        els = driver.find_elements(By.ID, el_id)
        if els:
            el = els[0]
        scroll_to(driver, el)
        try:
            el.click()
        except Exception:
            driver.execute_script("arguments[0].click();", el)
        time.sleep(0.2)
        # очистка: Ctrl+A + Delete, затем принудительно через JS, затем Backspace
        try:
            el.send_keys(Keys.CONTROL, "a")
            el.send_keys(Keys.DELETE)
        except Exception:
            pass
        try:
            js_set(driver, el, "")
        except Exception:
            pass
        cur = (el.get_attribute("value") or "")
        for _ in range(len(cur) + 3):
            try:
                el.send_keys(Keys.BACK_SPACE)
            except Exception:
                break
        # посимвольный ввод
        for ch in value:
            el.send_keys(ch)
            time.sleep(0.04)
        time.sleep(0.3)
        try:
            el.send_keys(Keys.ESCAPE)  # убрать выпавший список автозаполнения
        except Exception:
            pass
        time.sleep(0.2)
        got = (el.get_attribute("value") or "").strip()
        if got == value:
            print(f"  ✓ {label}: {value}")
            try:
                el.send_keys(Keys.TAB)
            except Exception:
                pass
            return True
        print(f"  ! {label}: попытка {attempt + 1} — в поле «{got}», ожидалось «{value}»")
    print(f"  ! {label}: не записалось корректно — исправьте вручную на ближайшей паузе")
    return False


def doc_count(driver):
    return len(driver.find_elements(
        By.CSS_SELECTOR, "input[id^='additionalInformation'][id$='.docId']"))


def remove_existing_docs(driver):
    for _ in range(20):
        btns = driver.find_elements(
            By.XPATH, "//button[contains(normalize-space(.), 'Удалить документ')]")
        if not btns:
            return
        btns[0].click()
        time.sleep(0.5)


def add_doc_block(driver, need_index):
    while doc_count(driver) < need_index + 1:
        btn = WebDriverWait(driver, 15).until(
            EC.element_to_be_clickable(
                (By.XPATH, "//button[contains(normalize-space(.), 'Добавить документ')]")))
        btn.click()
        WebDriverWait(driver, 15).until(
            lambda d: doc_count(d) >= need_index + 1)


def fill_doc_block(driver, idx, doc):
    ensure_doc_type(driver, idx)
    p = f"additionalInformation[{idx}]"
    fill_input(driver, p + ".docNumber", doc["number"],
               f"Документ {idx + 1}: номер")
    fill_input(driver, p + ".dateIssue", doc["date"],
               f"Документ {idx + 1}: дата выдачи")
    fill_input(driver, p + ".org", doc["issuer"],
               f"Документ {idx + 1}: орган")
    done_name = False
    for suf in (".docName", ".documentName", ".name"):
        els = driver.find_elements(By.ID, p + suf)
        if els and not els[0].get_attribute("disabled"):
            done_name = fill_input(driver, p + suf, doc["name"],
                                   f"Документ {idx + 1}: наименование")
            break
    if not done_name:
        label = driver.find_elements(
            By.XPATH, f"//input[starts-with(@id,'additionalInformation[{idx}]')]")
        for el in label:
            ph = (el.get_attribute("placeholder") or "").lower()
            if "наименование" in ph:
                done_name = fill_input(driver, el.get_attribute("id"), doc["name"],
                                       f"Документ {idx + 1}: наименование")
                break
    if not done_name:
        print(f"  ! Документ {idx + 1}: поле «Наименование» не найдено — заполните вручную")


def make_visible(driver, el):
    driver.execute_script(
        "arguments[0].removeAttribute('disabled');"
        "arguments[0].style.display='block';"
        "arguments[0].style.visibility='visible';"
        "arguments[0].style.opacity='1';", el)


JS_UPLOAD = """
const el = arguments[0], b64 = arguments[1], name = arguments[2];
const bin = atob(b64);
const bytes = new Uint8Array(bin.length);
for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
const type = name.toLowerCase().endsWith('.sig') ? 'application/octet-stream' : 'application/pdf';
const dt = new DataTransfer();
dt.items.add(new File([bytes], name, {type: type}));
el.files = dt.files;
el.dispatchEvent(new Event('input', {bubbles: true}));
el.dispatchEvent(new Event('change', {bubbles: true}));
return el.files.length;
"""


def _file_attached(driver, el, base):
    try:
        n = driver.execute_script("return arguments[0].files ? arguments[0].files.length : 0;", el)
        if n:
            return True
    except Exception:
        pass
    try:
        block = el.find_element(By.XPATH, "ancestor::div[contains(@class,'rros-ui-lib-file-upload')]")
        if base in (block.text or ""):
            return True
    except Exception:
        pass
    return False


# --- настройки прикрепления файлов ---
TRANSLIT = {
    "а": "a", "б": "b", "в": "v", "г": "g", "д": "d", "е": "e", "ё": "e",
    "ж": "zh", "з": "z", "и": "i", "й": "y", "к": "k", "л": "l", "м": "m",
    "н": "n", "о": "o", "п": "p", "р": "r", "с": "s", "т": "t", "у": "u",
    "ф": "f", "х": "h", "ц": "c", "ч": "ch", "ш": "sh", "щ": "sch", "ъ": "",
    "ы": "y", "ь": "", "э": "e", "ю": "yu", "я": "ya",
    "№": "no", "«": "", "»": "", "—": "-", "–": "-", " ": "_",
}
SAFE_ASCII_NAMES = True   # True — прикреплять копии файлов с латинскими именами
                          # (иногда имена с кириллицей/«№» ломают загрузку на сайте;
                          # оригиналы не меняются, копии кладутся в FOLDER\_upload_safe)
UPLOAD_RETRIES = 3        # сколько раз пытаться прикрепить каждый файл
UPLOAD_WAIT_SEC = 30      # сколько секунд ждать подтверждения прикрепления
UPLOAD_ERROR_WORDS = ("не удалось загрузить", "network error", "ошибка загрузки",
                      "превышен", "неподдерживаемый")


def _page_upload_errors(driver):
    """Видимые на странице ошибки загрузки файлов."""
    out = []
    for e in driver.find_elements(By.CSS_SELECTOR,
            "[class*='error'],[class*='Error'],.rros-ui-lib-message--error"):
        try:
            if not e.is_displayed():
                continue
            t = (e.text or "").strip().lower()
        except Exception:
            continue
        if any(w in t for w in UPLOAD_ERROR_WORDS) and t not in out:
            out.append(t)
    return out


def _ascii_name(filename):
    """Латинское имя: транслитерация с СОХРАНЕНИЕМ точек, чтобы
    «файл.pdf» и «файл.pdf.sig» превращались в парные имена
    («…ot_13.11.2026.pdf» и «…ot_13.11.2026.pdf.sig»)."""
    out = []
    for ch in filename:
        low = ch.lower()
        if low in TRANSLIT:
            out.append(TRANSLIT[low])
        elif ord(ch) < 128 and (ch.isalnum() or ch in "_-."):
            out.append(ch)
        else:
            out.append("_")
    s = "".join(out)
    s = ".".join(p for p in s.split(".") if p)  # схлопывает двойные точки
    return s or "file"


def safe_copy(path):
    """Копирует файл под латинским именем. Имя подписи строится из имени
    самого документа, поэтому файл и подпись на сайте всегда имеют
    одинаковое основание имени (иначе Росреестр не связывает подпись
    с документом)."""
    if not SAFE_ASCII_NAMES:
        return path
    base = os.path.basename(path)
    if base.lower().endswith(".sig"):
        stem = base[:-4]
        while stem.lower().endswith(".sig"):
            stem = stem[:-4]
        if not stem.lower().endswith(".pdf"):
            stem = stem + ".pdf"               # пара с документом «…pdf»
        new_name = _ascii_name(stem) + ".sig"
    else:
        new_name = _ascii_name(base)
    if not os.path.exists(path):
        raise FileNotFoundError(
            f"Файл не найден: {path}\n"
            f"Проверьте имя (file/sig) в настройках и наличие файла в папке {FOLDER}")
    out_dir = os.path.join(FOLDER, "_upload_safe")
    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, new_name)
    if not os.path.exists(out) or os.path.getsize(out) != os.path.getsize(path):
        import shutil
        shutil.copy2(path, out)
    return out


def upload_file(driver, el_id, path, label):
    path = safe_copy(path)
    el = WebDriverWait(driver, 15).until(
        EC.presence_of_element_located((By.ID, el_id)))
    make_visible(driver, el)
    scroll_to(driver, el)
    base = os.path.basename(path)
    if _file_attached(driver, el, base):
        print(f"  • {label}: файл уже прикреплён — пропускаю")
        return True
    for attempt in range(UPLOAD_RETRIES):
        els = driver.find_elements(By.ID, el_id)
        if els:
            el = els[0]
        # основной путь — честный send_keys: браузер сам передаёт файл сайту,
        # и тот запускает свою обычную загрузку
        try:
            make_visible(driver, el)
            scroll_to(driver, el)
            el.send_keys(os.path.abspath(path))
        except Exception as e:
            print(f"  • {label}: send_keys не сработал ({type(e).__name__}) — пробую через JS")
        attached = False
        for _ in range(int(UPLOAD_WAIT_SEC / 0.5)):
            if _file_attached(driver, el, base):
                attached = True
                break
            time.sleep(0.5)
        time.sleep(2)  # сайт начинает выгрузку сразу после прикрепления — даём время
        if attached and not _page_upload_errors(driver):
            print(f"  ✓ {label}: {base}")
            return True
        if attached:
            errs = _page_upload_errors(driver)
            print(f"  ! {label}: файл прикрепился, но сайт сообщил об ошибке: {errs[:2]}")
            print("    → пробую прикрепить заново (повторная передача файла)")
        else:
            print(f"  • {label}: файл не появился за {UPLOAD_WAIT_SEC} c")
        # запасной путь — внедрение файла через JS, только на последней попытке
        if attempt == UPLOAD_RETRIES - 1:
            try:
                import base64 as _b64
                with open(path, "rb") as f:
                    data = _b64.b64encode(f.read()).decode()
                n = driver.execute_script(JS_UPLOAD, el, data, base)
                time.sleep(2)
                if n and not _page_upload_errors(driver):
                    print(f"  ✓ {label} (через JS): {base}")
                    return True
            except Exception as e:
                print(f"  ! {label}: JS-внедрение не сработало: {type(e).__name__}: {e}")
        else:
            time.sleep(2)
    print(f"  ! {label}: файл не прикрепился без ошибок ({base})")
    return False


def verify_doc(driver, idx, doc):
    p = f"additionalInformation[{idx}]"
    ok = True
    for suf, val, label in ((".docNumber", doc["number"], "номер"),
                            (".dateIssue", doc["date"], "дата"),
                            (".org", doc["issuer"], "орган")):
        el = driver.find_elements(By.ID, p + suf)
        got = el[0].get_attribute("value") if el else None
        if not _same(got, val):
            print(f"  ! Документ {idx + 1}, {label}: в поле «{got}», ожидалось «{val}»")
            ok = False
    if ok:
        print(f"  ✓ Документ {idx + 1} проверен: {doc['name']}")
    return ok


# --------------------------- умная кнопка «Далее» -------------------------

def _visible_error_texts(driver):
    out = []
    for e in driver.find_elements(By.CSS_SELECTOR,
            "[class*='error'],[class*='Error'],.rros-ui-lib-message--error"):
        try:
            if not e.is_displayed():
                continue
        except Exception:
            continue
        t = (e.text or "").strip()
        if t and t not in out:
            out.append(t)
    return out


def _step1_gone(driver):
    try:
        return not driver.find_elements(By.ID, "registryChangeAction.regNumber")
    except Exception:
        return False


def click_next(driver):
    for attempt in range(3):
        try:
            btn = WebDriverWait(driver, 20).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, "button[data-cy='next-step']")))
        except Exception:
            cand = [b for b in driver.find_elements(By.XPATH, "//button")
                    if b.is_displayed() and "далее" in (b.text or "").lower()]
            if not cand:
                raise RuntimeError("Кнопка «Далее» на странице не найдена")
            btn = cand[0]
        scroll_to(driver, btn)
        try:
            if btn.get_attribute("disabled"):
                print("  ! Кнопка «Далее» неактивна — форма блокирует переход")
            if attempt == 0:
                btn.click()
            else:
                driver.execute_script("arguments[0].click();", btn)
        except Exception:
            try:
                driver.execute_script("arguments[0].click();", btn)
            except Exception:
                pass
        print("  → нажал «Далее», жду перехода...")
        for _ in range(12):
            time.sleep(1)
            if _step1_gone(driver):
                print("  ✓ Перешли на следующий шаг")
                return
        errs = _visible_error_texts(driver)
        if errs:
            print("  ! Форма не пропускает дальше. Видимые ошибки на форме:")
            for t in errs[:12]:
                print(f"      - {t}")
        else:
            print("  ! Перехода нет, видимых ошибок не видно — возможно, блокирует "
                  "модальное окно или долгая загрузка")
    raise RuntimeError("«Далее» не сработало после 3 попыток — ошибки формы напечатаны выше.")


# --------------------------- подпись и отправка -------------------------

SUCCESS_MARKS = ["заявление отправлено", "номер обращения", "заявлению присвоен",
                 "отправлено в ведомство"]


def success_on_page(driver):
    try:
        txt = (driver.find_element(By.TAG_NAME, "body").text or "").lower()
    except Exception:
        return False
    return any(m in txt for m in SUCCESS_MARKS)


def pick_certificate(driver, kw, kw2):
    deadline = time.time() + SIGN_WAIT_SEC
    while time.time() < deadline:
        for frame in ([None] + [f for f in driver.find_elements(By.TAG_NAME, "iframe")]):
            try:
                if frame is not None:
                    driver.switch_to.frame(frame)
                els = driver.find_elements(By.XPATH, f"//*[contains(text(),'{kw}')]")
                visible = [e for e in els if e.is_displayed()]
                if visible:
                    if kw2 and not any(kw2.lower() in e.text.lower() for e in visible):
                        continue
                    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", visible[0])
                    visible[0].click()
                    driver.switch_to.default_content()
                    return True
            except Exception:
                pass
            finally:
                try:
                    driver.switch_to.default_content()
                except Exception:
                    pass
        time.sleep(0.5)
    return False


def sign_and_send(driver):
    btn = WebDriverWait(driver, 20).until(
        EC.element_to_be_clickable(
            (By.XPATH, "//button[contains(normalize-space(.), 'Подписать')]")))
    scroll_to(driver, btn)
    btn.click()
    print("  → нажал «Подписать и отправить», жду диалог сертификатов...")
    found = pick_certificate(driver, CERT_KEYWORD, CERT_KEYWORD2)
    if not found:
        print(f"  ! Диалог с сертификатом «{CERT_KEYWORD}» не найден за {SIGN_WAIT_SEC} c.")
        ui_pause("Выберите сертификат и подтвердите подпись ВРУЧНУЮ в браузере, затем нажмите OK/Enter.")
    time.sleep(1.5)
    for _ in range(6):
        btns = [b for b in driver.find_elements(By.XPATH, "//button") if b.is_displayed()]
        send = [b for b in btns if b.text.strip().lower() in ("отправить", "подписать и отправить")]
        if send:
            send[0].click()
            time.sleep(1)
        if success_on_page(driver):
            break
        time.sleep(1.5)
    if success_on_page(driver):
        print("  ✓ Заявление отправлено в ведомство")
        return True
    ui_pause("Не вижу подтверждения отправки. Проверьте в браузере: заявление ушло? "
             "Если да — нажмите OK/Enter (номер будет отмечен как поданный); "
             "если нет — закройте окно (Ctrl+C в консоли) и перезапустите скрипт.")
    return True


# ------------------- выпадающие списки: два механизма -------------------
# 1) rc-tree-select — дерево с группами («Вид документа»)
# 2) react-select (rros-ui-lib-dropdown) — «Выбор объекта» и «Вид объекта»


def tree_selection_text(driver, sel):
    try:
        item = sel.find_element(By.CSS_SELECTOR, ".rc-tree-select-selection-item")
        return (item.get_attribute("title") or item.text or "").strip()
    except Exception:
        return ""


def _react_value(driver, container):
    try:
        v = container.find_element(By.CSS_SELECTOR, ".rros-ui-lib-dropdown__single-value")
        return (v.text or "").strip()
    except Exception:
        return ""


def _closed_switchers(driver):
    out = []
    for t in driver.find_elements(By.CSS_SELECTOR,
            ".rc-tree-select-dropdown .rc-tree-select-switcher"):
        try:
            if not t.is_displayed():
                continue
        except Exception:
            continue
        cls = (t.get_attribute("class") or "").lower()
        if "open" not in cls:
            out.append(t)
    return out


def _find_tree_option(driver, option_text):
    cand = driver.find_elements(
        By.XPATH,
        "//div[contains(@class,'rc-tree-select-dropdown')]"
        "//*[@title='" + option_text + "'] | "
        "//div[contains(@class,'rc-tree-select-dropdown')]"
        "//span[normalize-space(text())='" + option_text + "']")
    vis = [c for c in cand if c.is_displayed()]
    return vis[0] if vis else None


def _find_react_options(driver, keyword):
    opts = driver.find_elements(By.CSS_SELECTOR,
        ".rros-ui-lib-dropdown__menu [class*='option']")
    return [o for o in opts if keyword.lower() in (o.text or "").lower() and o.is_displayed()]


def _find_suggestion(driver, keyword):
    found = _find_react_options(driver, keyword)
    if found:
        return found
    cand = [o for o in driver.find_elements(By.XPATH, f"//*[contains(text(),'{keyword}')]")
            if o.is_displayed() and o.tag_name in ("li", "div")]
    cand = [o for o in cand if len((o.text or "")) < 200]
    return cand or []


def pick_tree_option(driver, sel, option_text, label="список"):
    """rc-tree-select: пункт виден сразу / фильтр вводом первого слова /
    раскрытие закрытых групп дерева."""
    cur = tree_selection_text(driver, sel)
    if option_text.lower() in cur.lower():
        print(f"  • {label}: уже выбрано «{cur}»")
        return True
    scroll_to(driver, sel)
    try:
        sel.click()
    except Exception:
        driver.execute_script("arguments[0].click();", sel)
    time.sleep(0.6)
    opt = _find_tree_option(driver, option_text)
    if opt is None:
        kw = option_text.split()[0].lower()
        try:
            inp = driver.switch_to.active_element
            inp.send_keys(kw)
            time.sleep(1.2)
            opt = _find_tree_option(driver, option_text)
        except Exception:
            pass
    if opt is None:
        for _ in range(15):
            closed = _closed_switchers(driver)
            if not closed:
                break
            try:
                closed[0].click()
            except Exception:
                driver.execute_script("arguments[0].click();", closed[0])
            time.sleep(0.4)
            opt = _find_tree_option(driver, option_text)
            if opt:
                break
    if opt is None:
        avail = []
        try:
            for t in driver.find_elements(By.CSS_SELECTOR,
                    ".rc-tree-select-dropdown .rc-tree-select-tree-title"):
                if t.is_displayed():
                    avail.append(t.text.strip())
        except Exception:
            pass
        print(f"  ! {label}: пункт «{option_text}» не найден. Доступны: {sorted(set(avail))}")
        try:
            driver.execute_script("document.body.click();")
        except Exception:
            pass
        return False
    try:
        opt.click()
    except Exception:
        driver.execute_script("arguments[0].click();", opt)
    time.sleep(0.4)
    cur = tree_selection_text(driver, sel)
    if option_text.lower() in cur.lower():
        print(f"  ✓ {label}: выбрано «{cur}»")
        return True
    print(f"  ! {label}: выбор не сработал (в поле «{cur}»)")
    return False


def pick_react_option(driver, sel, option_text, label="список"):
    """react-select: клик по контролю, фильтр первым словом, выбор пункта."""
    cur = _react_value(driver, sel)
    if option_text.lower() in cur.lower():
        print(f"  • {label}: уже выбрано «{cur}»")
        return True
    scroll_to(driver, sel)
    try:
        sel.find_element(By.CSS_SELECTOR, ".rros-ui-lib-dropdown__control").click()
    except Exception:
        driver.execute_script("arguments[0].click();", sel)
    time.sleep(0.6)
    opts = _find_react_options(driver, option_text)
    if not opts:
        kw = option_text.split()[0].lower()
        try:
            inp = driver.switch_to.active_element
            inp.send_keys(kw)
        except Exception:
            pass
        time.sleep(1.2)
        opts = _find_react_options(driver, option_text)
    if not opts:
        avail = [o.text.strip() for o in driver.find_elements(
                     By.CSS_SELECTOR, ".rros-ui-lib-dropdown__menu [class*='option']")
                 if o.is_displayed() and o.text.strip()]
        print(f"  ! {label}: пункт «{option_text}» не найден. Доступны: {sorted(set(avail))}")
        try:
            driver.execute_script("document.body.click();")
        except Exception:
            pass
        return False
    try:
        opts[0].click()
    except Exception:
        driver.execute_script("arguments[0].click();", opts[0])
    time.sleep(0.4)
    cur = _react_value(driver, sel)
    if option_text.lower() in cur.lower():
        print(f"  ✓ {label}: выбрано «{cur}»")
        return True
    print(f"  ! {label}: выбор не сработал (в поле «{cur}»)")
    return False


def vid_doc_selects(driver):
    """Списки «Вид документа» вне блока «Прикрепление документов» (полномочия)."""
    out = []
    for sel in driver.find_elements(By.CSS_SELECTOR, ".rc-tree-select"):
        try:
            lab = sel.find_element(
                By.XPATH,
                "ancestor::label//span[contains(@class,'rros-ui-lib-input-label')]").text
        except Exception:
            continue
        if lab.strip() != "Вид документа":
            continue
        ids = [i.get_attribute("id") for i in sel.find_elements(By.CSS_SELECTOR, "input")]
        if any("additionalInformation" in (x or "") for x in ids):
            continue
        out.append(sel)
    return out


def find_input_by_label(driver, label_text, placeholder_kw):
    for el in driver.find_elements(
            By.XPATH, f"//input[contains(@placeholder,'{placeholder_kw}')]"):
        if el.is_displayed() and not el.get_attribute("disabled"):
            return el
    for sp in driver.find_elements(
            By.XPATH, f"//span[normalize-space(text())='{label_text}']"):
        try:
            cont = sp.find_element(
                By.XPATH,
                "ancestor::div[contains(@class,'rros-ui-lib-form-item') or "
                "contains(@class,'ant-form-item') or contains(@class,'field') or "
                "contains(@class,'form-group')][1]")
        except Exception:
            continue
        for i in cont.find_elements(By.TAG_NAME, "input"):
            if i.is_displayed() and not i.get_attribute("disabled"):
                return i
    return None


def fill_el(driver, el, value, label="поле"):
    if el.get_attribute("disabled"):
        print(f"  ! {label} отключён — пропускаю")
        return False
    scroll_to(driver, el)
    js_set(driver, el, value)
    got = el.get_attribute("value")
    if not _same(got, value):
        try:
            _clear_and_type(el, value)
        except Exception:
            pass
        time.sleep(0.3)
        got = el.get_attribute("value")
    if _same(got, value):
        print(f"  ✓ {label}: {value if len(value) <= 60 else value[:57] + '...'}")
        return True
    print(f"  ! {label}: не записалось (в поле: «{got}»)")
    return False


# ---------------------- блок «Описание объекта» -------------------------

def _kad_field(driver):
    els = driver.find_elements(By.CSS_SELECTOR,
        "input[id^='realEstateItems'][id$='.cadastralNumber']")
    if els:
        return els[0]
    return find_input_by_label(driver, "Кадастровый номер", "кадастров")


def _object_filled(driver):
    el = _kad_field(driver)
    if el is None:
        return False
    if (el.get_attribute("value") or "").strip() != OBJECT_KAD:
        return False
    try:
        errs = [e for e in driver.find_elements(By.CSS_SELECTOR,
                    "div[id^='realEstateItems'] .rros-ui-lib-message--error")
                if e.is_displayed() and "справочника" in (e.text or "")]
        return not errs
    except Exception:
        return True


def _address_button(driver):
    btns = [b for b in driver.find_elements(
                By.CSS_SELECTOR, ".fias-address-select__btn-filling")
            if b.is_displayed()]
    if not btns:
        btns = [b for b in driver.find_elements(
                    By.XPATH, "//button[contains(normalize-space(.),'Заполните адрес')]"
                              " | //span[contains(@class,'btn-filling')]"
                              "[contains(normalize-space(.),'Заполните адрес')]")
                if b.is_displayed()]
    return btns[0] if btns else None


def choose_object(driver):
    """«Выбор объекта»: вводим кадастровый номер, кликаем по подсказке
    «45:21:000000:91; Российская Федерация, ...» — блок заполнится сам."""
    inp = None
    for i in driver.find_elements(By.CSS_SELECTOR,
            "[data-cad-number-or-address-search-selector-container] input"):
        if i.is_displayed():
            inp = i
            break
    if inp is None:
        for i in driver.find_elements(
                By.XPATH, "//input[contains(@placeholder,'кадастровый номер') or "
                          "contains(@placeholder,'Начните вводить')]"):
            if i.is_displayed():
                inp = i
                break
    if inp is None:
        print("  ! «Выбор объекта»: строка поиска не найдена")
        return False
    scroll_to(driver, inp)
    try:
        inp.click()
        inp.send_keys(Keys.CONTROL, "a")
        inp.send_keys(Keys.DELETE)
        for ch in OBJECT_KAD:
            inp.send_keys(ch)
            time.sleep(0.1)
    except Exception:
        try:
            js_set(driver, inp, OBJECT_KAD)
        except Exception:
            print("  ! «Выбор объекта»: не удалось ввести номер")
            return False
    opts = []
    deadline = time.time() + OBJECT_WAIT_SEC
    while time.time() < deadline:
        opts = _find_suggestion(driver, OBJECT_KAD)
        if opts:
            break
        time.sleep(0.5)
    if not opts:
        print(f"  ! «Выбор объекта»: подсказка с {OBJECT_KAD} не появилась за "
              f"{OBJECT_WAIT_SEC} c — заполню номер вручную")
        try:
            driver.execute_script("document.body.click();")
        except Exception:
            pass
        return False
    print(f"  • Подсказка найдена: {(opts[0].text or '')[:80]}...")
    try:
        opts[0].click()
    except Exception:
        driver.execute_script("arguments[0].click();", opts[0])
    time.sleep(3)  # ждём, пока Росреестр подтянет данные объекта
    kad = _kad_field(driver)
    if kad is not None and (kad.get_attribute("value") or "").strip() == OBJECT_KAD:
        print(f"  ✓ Выбор объекта: выбран по {OBJECT_KAD} — данные подтянулись")
        return True
    print("  ! «Выбор объекта»: подсказку выбрал, но кадастровый номер не записался")
    return False


# --- сохранение формы адреса ---
ADDRESS_SAVE_TEXTS = ("Сохранить", "ОК", "Готово", "Применить", "Продолжить")
SAVE_BNT_XPATH = "//button[" + " or ".join(
    "contains(normalize-space(.),'" + t + "')" for t in ADDRESS_SAVE_TEXTS) + "]"


def _address_form_visible(driver):
    """Форма адреса открыта, если на странице видно её поле ввода
    (в модальном окне адреса классы содержат fias / modal / dialog)."""
    for sel in ("[class*='fias'] input", "[class*='Modal'] input",
                "[class*='modal'] input", "[class*='dialog'] input"):
        for i in driver.find_elements(By.CSS_SELECTOR, sel):
            try:
                if i.is_displayed():
                    return True
            except Exception:
                continue
    return False


def _save_buttons(driver):
    out = []
    for b in driver.find_elements(By.XPATH, SAVE_BNT_XPATH):
        try:
            if b.is_displayed():
                out.append(b)
        except Exception:
            continue
    return out


def _close_address_form(driver):
    """Нажимает кнопку сохранения в форме адреса и ДОЖИДАЕТСЯ, пока форма
    закроется. Кнопка может быть неактивна, пока сайт проверяет выбранный
    адрес, — тогда ждём и повторяем; если после клика форма не закрылась —
    кликаем ещё раз (обычный клик и через JS)."""
    for attempt in range(20):
        if not _address_form_visible(driver):
            print("  ✓ Форма адреса: закрылась")
            return True
        sb = _save_buttons(driver)
        if not sb:
            time.sleep(1)
            continue
        btn = sb[0]
        try:
            disabled = (btn.get_attribute("disabled") is not None) or \
                       ("disabled" in (btn.get_attribute("class") or "").lower())
        except Exception:
            disabled = False
        if disabled:
            if attempt == 0:
                print("  • Кнопка сохранения пока неактивна — жду (сайт проверяет адрес)")
            time.sleep(1)
            continue
        try:
            btn.click()
        except Exception:
            driver.execute_script("arguments[0].click();", btn)
        time.sleep(1.2)
        if not _address_form_visible(driver):
            print("  ✓ Форма адреса: нажал «Сохранить», форма закрылась")
            return True
        # форма ещё открыта — клик не сработал, попробуем ещё раз
    if _address_form_visible(driver):
        print("  ! Форма адреса не закрылась — сохраните адрес вручную на паузе")
        return False
    print("  ✓ Форма адреса: закрылась")
    return True


def fill_address_field(driver):
    """Адрес объекта: клик по «Заполните адрес» → в первой строке формы «шатров»
    → выбор «Шатровский р-н» из результатов → «Сохранить»."""
    btn = _address_button(driver)
    if btn is None:
        try:
            errs = [e for e in driver.find_elements(By.CSS_SELECTOR,
                        "div[id^='realEstateItems'] .rros-ui-lib-message--error")
                    if e.is_displayed() and "справочника" in (e.text or "")]
        except Exception:
            errs = []
        if errs:
            print("  ! «Адрес объекта»: кнопка не найдена, а ошибка адреса видна")
            return False
        print("  • «Адрес объекта»: кнопка не найдена — адрес, похоже, уже заполнен")
        return True
    scroll_to(driver, btn)
    try:
        btn.click()
    except Exception:
        driver.execute_script("arguments[0].click();", btn)
    time.sleep(2)
    print("  • Открылась форма адреса — ищу первую строку")
    inp = None
    for sel_css in ("[class*='fias'] input", "[class*='Modal'] input",
                    "[class*='modal'] input", "[class*='dialog'] input"):
        for i in driver.find_elements(By.CSS_SELECTOR, sel_css):
            if i.is_displayed() and not i.get_attribute("disabled"):
                inp = i
                break
        if inp:
            break
    if inp is None:
        for i in driver.find_elements(By.TAG_NAME, "input"):
            if (i.is_displayed() and not i.get_attribute("disabled")
                    and (i.get_attribute("type") or "text") in ("text", "")):
                inp = i
                break
    if inp is None:
        print("  ! Форма адреса: не нашёл ни одного поля ввода")
        return False
    scroll_to(driver, inp)
    try:
        inp.click()
        inp.send_keys(Keys.CONTROL, "a")
        inp.send_keys(Keys.DELETE)
        for ch in ADDRESS_SEARCH:
            inp.send_keys(ch)
            time.sleep(0.08)
    except Exception:
        try:
            js_set(driver, inp, ADDRESS_SEARCH)
        except Exception:
            print("  ! Форма адреса: не удалось ввести «" + ADDRESS_SEARCH + "»")
            return False
    opts = []
    deadline = time.time() + 10
    while time.time() < deadline:
        opts = _find_suggestion(driver, ADDRESS_PICK)
        if opts:
            break
        time.sleep(0.5)
    if opts:
        print(f"  • Найдено: {(opts[0].text or '')[:80]}...")
        try:
            opts[0].click()
        except Exception:
            driver.execute_script("arguments[0].click();", opts[0])
        time.sleep(1.5)
        print(f"  ✓ Адрес: выбран «{ADDRESS_PICK}»")
    else:
        print(f"  ! Подсказка с «{ADDRESS_PICK}» не появилась — проверьте адрес на паузе")
    return _close_address_form(driver)


def fill_object_section(driver):
    """Описание объекта.
    1) Если объект ещё не выбран: «Выбор объекта» по кадастровому номеру
       через подсказку — вид, адрес и номер подтягиваются сами.
    2) Если подсказка не сработала: кадастровый номер вручную, «Вид объекта»
       из справочника.
    3) Адрес — через «Заполните адрес» (шатров → Шатровский р-н → Сохранить)."""
    ok = True
    if not _object_filled(driver):
        if not choose_object(driver):
            el = _kad_field(driver)
            if el is None:
                print("  ! «Кадастровый номер»: поле не найдено")
                ok = False
            elif not (el.get_attribute("value") or "").strip():
                ok &= fill_el(driver, el, OBJECT_KAD, "Кадастровый номер")
                done = False
                els = driver.find_elements(By.CSS_SELECTOR,
                    "div[id^='realEstateItems'][id$='.realEstateItemType']")
                if els:
                    ok &= pick_react_option(driver, els[0], OBJECT_TYPE, "Вид объекта")
                    done = True
                if not done:
                    print("  ! «Вид объекта»: список не найден — выберите на паузе")
    else:
        print("  • Объект: уже выбран, кадастровый номер на месте")
    if not fill_address_field(driver):
        ok = False
    return ok


# ------------------------------ процесс --------------------------------

NUM_SUFFIXES  = (".number", ".docNumber", ".documentNumber")
DATE_SUFFIXES = (".dateIssue", ".issueDate", ".date")
ORG_SUFFIXES  = (".issuingAuthority", ".org", ".authority")


def find_doc_field(driver, prefix, suffixes, label_kw):
    for s in suffixes:
        els = driver.find_elements(By.ID, prefix + s)
        if els:
            return els[0], prefix + s
    for el in driver.find_elements(By.CSS_SELECTOR, "input[id^='" + prefix + "']"):
        try:
            lab = el.find_element(
                By.XPATH, "ancestor::label//span[contains(@class,'rros-ui-lib-input-label')]").text.lower()
        except Exception:
            continue
        if label_kw in lab:
            return el, el.get_attribute("id")
    return None, None


def ensure_doc_type(driver, idx):
    anchors = driver.find_elements(By.CSS_SELECTOR,
        f"input[id='additionalInformation[{idx}].docId']")
    if not anchors:
        print(f"  ! Документ {idx + 1}: поле «Вид документа» не найдено")
        return False
    try:
        sel = anchors[0].find_element(
            By.XPATH, "ancestor::div[contains(@class,'rc-tree-select')]")
    except Exception:
        print(f"  ! Документ {idx + 1}: не нашёл контейнер списка «Вид документа»")
        return False
    return pick_tree_option(driver, sel, "Иной документ",
                            f"Документ {idx + 1}: вид документа")


def fill_authority_block(driver, doc, doc_sel=None):
    p = doc["prefix"]
    ok = True
    if doc_sel is not None:
        ok &= pick_tree_option(driver, doc_sel, "Иной документ",
                               f"Полномочия ({p}): вид документа")
    else:
        print(f"  ! Полномочия ({p}): список «Вид документа» не найден")
        ok = False
    el, eid = find_doc_field(driver, p, NUM_SUFFIXES, "номер")
    if eid:
        ok &= fill_input(driver, eid, doc["number"], f"Полномочия ({p}): номер")
    else:
        print(f"  ! Полномочия ({p}): поле «Номер» не найдено")
        ok = False
    el, eid = find_doc_field(driver, p, DATE_SUFFIXES, "дата выдачи")
    if eid:
        ok &= fill_input(driver, eid, doc["date"], f"Полномочия ({p}): дата выдачи")
    else:
        print(f"  ! Полномочия ({p}): поле «Дата выдачи» не найдено")
        ok = False
    el, eid = find_doc_field(driver, p, ORG_SUFFIXES, "орган")
    if eid:
        cur = (el.get_attribute("value") or "").strip()
        if not _same(cur, doc["issuer"]):
            fill_input(driver, eid, doc["issuer"], f"Полномочия ({p}): орган")
        else:
            print(f"  • Полномочия ({p}): орган уже «{doc['issuer']}»")
    ok &= upload_file(driver, p + ".file", os.path.join(FOLDER, doc["file"]),
                      f"Полномочия ({p}): файл")
    sig_path = resolve_sig(doc["sig"], doc["file"])
    if sig_path is None:
        print(f"  ! Полномочия ({p}): файл подписи не найден в папке")
        ok = False
    else:
        ok &= upload_file(driver, p + ".signature", sig_path,
                          f"Полномочия ({p}): подпись")
    if not ok:
        raise RuntimeError(f"Блок полномочий {p} заполнен не полностью")


# ------------------- шапка: радио-выборы и поля заявителя -------------------

def choose_radio(driver, group, label_text):
    for inp in driver.find_elements(By.XPATH, f"//input[@type='radio' and @name='{group}']"):
        try:
            lab = inp.find_element(By.XPATH, "ancestor::label")
        except Exception:
            continue
        if label_text.lower() in (lab.text or "").lower():
            if inp.is_selected():
                print(f"  • радио «{label_text}»: уже выбрано")
                return True
            driver.execute_script("arguments[0].click();", lab)
            time.sleep(0.4)
            if not inp.is_selected():
                try:
                    lab.click()
                except Exception:
                    pass
                time.sleep(0.4)
            if inp.is_selected():
                print(f"  ✓ радио «{label_text}»: выбрано")
                return True
    opts = []
    for inp in driver.find_elements(By.XPATH, f"//input[@type='radio' and @name='{group}']"):
        try:
            opts.append(inp.find_element(By.XPATH, "ancestor::label").text.strip())
        except Exception:
            pass
    print(f"  ! Радио «{label_text}» в группе {group} не найдено. Доступны: {opts}")
    return False


def fill_application_head(driver):
    for group, label_text, title in HEAD_RADIOS:
        WebDriverWait(driver, 25).until(
            EC.presence_of_element_located((By.XPATH, f"//input[@type='radio' and @name='{group}']")))
        if not choose_radio(driver, group, label_text):
            raise RuntimeError(f"Не удалось выбрать «{label_text}» (радио {group})")
        time.sleep(1.5)

    missed = []
    for el_id, val in HEAD_FIELDS:
        try:
            if el_id.endswith(".email"):
                if not fill_email(driver, el_id, val,
                                  el_id.split(".")[-1] + f" ({el_id})"):
                    missed.append(el_id)
            else:
                fill_input(driver, el_id, val, el_id.split(".")[-1] + f" ({el_id})")
        except Exception as e:
            print(f"  ! Поле {el_id}: {type(e).__name__}")
            missed.append(el_id)
    if missed:
        print(f"  ! Не заполнились поля шапки: {missed} — проверьте глазами на паузе")
    time.sleep(0.5)


def process(driver, num):
    print(f"--- Номер: {num} ---")
    fill_application_head(driver)
    fill_input(driver, "registryChangeAction.regNumber", num, "Номер записи реестра")
    fill_if_empty(driver, "registryChangeAction.regDate", REG_DATE,
                  "Дата внесения записи в реестр")
    ta = driver.find_elements(By.ID, "registryChangeAction.text")
    if ta:
        cur = (ta[0].get_attribute("value") or "").strip()
        if cur and not OVERWRITE_CONSTANTS:
            print("  • Текст «В связи с изменением сведений»: уже заполнен")
        else:
            js_set(driver, ta[0], CHANGE_TEXT)
            print("  ✓ Текст «В связи с изменением сведений»: заполнен")
    else:
        print("  ! Не нашёл textarea «В связи с изменением сведений»")

    fill_object_section(driver)

    vs = vid_doc_selects(driver)
    print(f"  • Списков «Вид документа» (полномочия) на странице: {len(vs)}")
    for i, doc in enumerate(AUTH_BLOCKS):
        sel = vs[i] if i < len(vs) else None
        fill_authority_block(driver, doc, sel)

    remove_existing_docs(driver)
    add_doc_block(driver, 0)
    fill_doc_block(driver, 0, DOCS[0])
    ok_f = upload_file(driver, "additionalInformation[0].file",
                       os.path.join(FOLDER, DOCS[0]["file"]), "Документ 1: файл")
    sig_path = resolve_sig(DOCS[0]["sig"], DOCS[0]["file"])
    if sig_path is None:
        ok_s = False
    else:
        ok_s = upload_file(driver, "additionalInformation[0].signature",
                           sig_path, "Документ 1: подпись")
    if not (ok_f and ok_s):
        raise RuntimeError("Постановление не прикрепилось полностью")
    verify_doc(driver, 0, DOCS[0])

    errs = [e.text for e in driver.find_elements(
                By.CSS_SELECTOR, "[class*='error'],[class*='Error']")
            if e.is_displayed() and "справочника" in (e.text or "")]
    if errs:
        raise RuntimeError(f"Форма не пройдёт проверку — есть незаполненные справочники: {errs[:3]}")

    if FILL_ONLY_MODE:
        print("  • Режим «только заполнение»: «Далее», подпись и отправка — вручную.")
        return
    click_next(driver)
    if PAUSE_BEFORE_SEND:
        ui_pause(f"Заявление на номер {num} заполнено, перешли на следующий шаг. "
                 "Проверьте в браузере и нажмите OK/Enter для подписи и отправки.")
    if SIGN_AUTOMATICALLY:
        sign_and_send(driver)
    else:
        ui_pause("Отправьте заявление вручную и нажмите OK/Enter.")


def wait_for_manual_submit(driver, num):
    """Режим «только заполнение»: ждём, пока пользователь сам нажмёт «Далее»,
    подпишет и отправит заявление. Отправка считается выполненной, если на
    странице появились признаки успеха или браузер ушёл с адреса формы.
    True — отправлено (можно записывать номер в отправленные)."""
    print(f"  • Жду вашу отправку (до {WAIT_AFTER_FILL_SEC // 60} мин): нажмите "
          "«Далее», подпишите и отправьте заявление в браузере.")
    deadline = time.time() + WAIT_AFTER_FILL_SEC
    while time.time() < deadline:
        try:
            url = (driver.current_url or "")
        except Exception:
            print("  ! Браузер закрыт/недоступен — жду дальше нельзя.")
            return False
        if success_on_page(driver):
            return True
        if url and "other/modification" not in url:
            # Росреестр перебрасывает на главную после отправки —
            # дважды проверим, чтобы не поймать промежуточную загрузку
            time.sleep(3)
            try:
                url2 = (driver.current_url or "")
            except Exception:
                return False
            if "other/modification" not in url2 or success_on_page(driver):
                return True
        time.sleep(SUBMIT_POLL_SEC)
    print(f"  ! За {WAIT_AFTER_FILL_SEC // 60} мин отправка не зафиксирована — "
          f"номер {num} НЕ записан в отправленные.")
    return False


def _sig_stems(name):
    """Основания имени для поиска подписи: без хвостовых .sig, опционально .pdf."""
    s = name
    while s.lower().endswith(".sig"):
        s = s[:-4]
    out = [s]
    if s.lower().endswith(".pdf"):
        out.append(s[:-4])
    return [o.lower() for o in out]


def resolve_sig(sig_name, doc_file=None):
    """Ищет файл подписи в папке: точное имя из настроек, затем варианты
    «документ.pdf.sig» / «документ.sig», затем любая .sig-подпись, чьё
    основание совпадает с основанием документа."""
    p = os.path.join(FOLDER, sig_name)
    if os.path.exists(p):
        return p
    stems = set(_sig_stems(sig_name))
    if doc_file:
        stems |= set(_sig_stems(doc_file))
    real = [f for f in os.listdir(FOLDER)
            if os.path.isfile(os.path.join(FOLDER, f))]
    for f in real:
        low = f.lower()
        if not low.endswith(".sig"):
            continue
        base = f[:-4]
        while base.lower().endswith(".sig"):
            base = base[:-4]
        for st in stems:
            if st == base.lower() or (st.endswith(".pdf") and st[:-4] == base.lower()):
                return os.path.join(FOLDER, f)
    return None


def check_files():
    """Проверяет при старте, что все файлы и подписи из настроек существуют.
    Если чего-то нет — сразу показывает, ЧТО именно, и подсказывает похожие
    файлы в папке, чтобы поправить настройки до прогона по всем номерам."""
    import difflib
    real = [f for f in os.listdir(FOLDER)
            if os.path.isfile(os.path.join(FOLDER, f))]
    missing = []
    blocks = [dict(d, prefix=f"Документ {i + 1}")
              for i, d in enumerate(DOCS)] + list(AUTH_BLOCKS)
    for block in blocks:
        for key in ("file", "sig"):
            name = block.get(key)
            if not name:
                continue
            if os.path.exists(os.path.join(FOLDER, name)):
                print(f"  ✓ {block['prefix']} ({key}): {name}")
                continue
            if key == "sig":
                found = resolve_sig(name, block.get("file"))
                if found:
                    print(f"  ✓ {block['prefix']} ({key}): {name} "
                          f"→ найдена как «{os.path.basename(found)}»")
                    continue
            missing.append((block["prefix"], key, name))
            print(f"  ✗ {block['prefix']} ({key}): НЕТ ФАЙЛА «{name}»")
            close = difflib.get_close_matches(name, real, n=3, cutoff=0.3)
            if close:
                print(f"      похожие файлы в папке: {close}")
            else:
                print("      в папке нет ничего похожего")
    if missing:
        raise SystemExit(
            "\nНе найдены файлы, отмеченные ✗. Переименуйте сам файл на диске "
            "(F2 в проводнике) так, как указано в «НЕТ ФАЙЛА», либо впишите "
            "показанное реальное имя в настройки (блоки DOCS / AUTH_BLOCKS). "
            "Прогон по номерам не запускался.")
    print("Все файлы из настроек на месте.\n")


def main():
    cfg = BROWSERS[BROWSER]
    print(f"Браузер: {cfg['title']} | Папка: {FOLDER}")
    numbers = read_numbers()
    done = done_set()
    todo = [n for n in numbers if n not in done]
    print(f"Всего номеров: {len(numbers)}, отправлено: {len(numbers) - len(todo)}, осталось: {len(todo)}")
    sync_colors_with_log()  # подсвечивает всё накопленное в логе, включая прошлые запуски
    if not todo:
        print("Все номера уже отмечены как отправленные.")
        return

    print("Проверяю файлы из настроек...")
    check_files()

    driver = make_driver(cfg)
    ui_pause("Проверьте: вы вошли в ЛК. Нажмите OK/Enter — начнём заполнение. "
             "Перед КАЖДЫМ номером скрипт заново откроет ссылку формы "
             "нового заявления.")

    idx = START_FROM
    attempts = 0                # сколько раз уже пробовали текущий номер
    while idx < len(numbers):
        num = numbers[idx]
        if num in done:
            idx += 1
            continue
        try:
            # ВСЕГДА открываем форму нового заявления заново —
            # после прошлой отправки браузер мог остаться на главной
            print("  • Открываю форму нового заявления...")
            open_form(driver)
            process(driver, num)
            if FILL_ONLY_MODE:
                sent = wait_for_manual_submit(driver, num)
                if sent:
                    mark_done(num)
                    color_numbers_safe([num])
                    print(f"✓ Отправлено: {num}\n")
                    idx += 1
                    attempts = 0
                    continue   # сразу открываем форму следующего заявления
                # отправка не зафиксирована — спрашиваем, что делать
                choice = ask_choice(
                    f"Отправка номера {num} не зафиксирована за время ожидания.\n"
                    "Номер в «отправленные» НЕ записан. Что делать?",
                    ["Заполнить заново этот же номер",
                     "Перейти к следующему номеру",
                     "Остановить скрипт"])
                if choice == 0:
                    attempts = 0
                    continue      # цикл заново откроет форму и заполнит num
                if choice == 1:
                    print(f"  → Пропускаю номер {num} (останется неотмеченным).")
                    idx += 1
                    attempts = 0
                    continue
                print(f"=== Остановлено. Последний номер: {num} (не отправлен) ===")
                return
            # номер фиксируем в логе СРАЗУ — подсветка не должна его потерять
            mark_done(num)
            color_numbers_safe([num])
            print(f"✓ Готово: {num}\n")
            idx += 1
            attempts = 0
        except Exception as e:
            os.makedirs(SCREENSHOT_DIR, exist_ok=True)
            shot = os.path.join(SCREENSHOT_DIR, f"error_{num.replace(':', '_').replace('/', '_')}.png")
            try:
                driver.save_screenshot(shot)
            except Exception:
                shot = "не удалось сохранить скриншот"
            print(f"! Ошибка на номере {num}: {e}\n  Скриншот: {shot}")
            # браузер закрылся или упал — перезапускаю и повторяю тот же номер
            if "invalid session id" in str(e).lower() or "disconnected" in str(e).lower():
                print("  Браузер закрылся — перезапускаю...")
                time.sleep(3)
                driver = make_driver(cfg)
                ui_pause("Браузер перезапущен. Проверьте, что вы вошли в ЛК, "
                         "и нажмите OK/Enter — повторю тот же номер.")
                continue
            if attempts < RETRY_PER_NUMBER:
                attempts += 1
                print(f"  → Повторяю номер {num} "
                      f"(попытка {attempts + 1} из {RETRY_PER_NUMBER + 1})")
                time.sleep(5)
                continue
            ui_pause(f"Ошибка на номере {num}. Продолжить со следующим номером?")
            idx += 1
            attempts = 0
    # браузер НЕ закрываем — можно посмотреть «Мои заявки» и статусы
    print("Готово.")


try:
    main()
except SystemExit as e:
    # В консоли QGIS «голый» SystemExit закрывает всё приложение,
    # поэтому перехватываем его и просто печатаем причину остановки.
    msg = str(e).strip() or "остановлено"
    print(f"\n=== Скрипт остановлен: {msg} ===")
except KeyboardInterrupt:
    print("\n=== Скрипт остановлен пользователем ===")
