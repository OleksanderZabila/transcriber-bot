import os
import io
import warnings
import assemblyai as aai
from dotenv import load_dotenv
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload
import datetime
import re
from bs4 import XMLParsedAsHTMLWarning

# Вимкнення попередження
warnings.filterwarnings("ignore", category=XMLParsedAsHTMLWarning)

# --- Налаштування Констант ---
DRIVE_SCOPE = ["https://www.googleapis.com/auth/drive.readonly"]
SHEETS_SCOPE = ["https://www.googleapis.com/auth/spreadsheets"]
CREDENTIALS_FILE = "credentials.json"

# --- СТРОГИЙ СПИСОК ІМЕН ДЛЯ КОЛОНКИ E ---
STRICT_NAMES_AND_TITLES = {
    "олександр": "Олександр",
    "влад": "Влад",
    "богдан": "Богдан",
    "могитов": "Могитов",
    "володимер": "Володимир",
    "володимир": "Володимир",
    "директор": "Директор"
}

# --- ОНОВЛЕНИЙ СЛОВНИК КОДІВ КУЗОВА ТА МОДЕЛЕЙ ДЛЯ АНАЛІЗУ (G) ---
BODY_CODES = [
    # Загальні позначення моделей
    "x1", "x2", "x3", "x4", "x5", "x6", "x7", "z3", "z4",
    "x 3", "x 5", "x 6", "x 7", "1-ка", "3-ка", "5-ка", "7-ка",

    # Коди кузовів (E/F/G)
    "e39", "e46", "e60", "e70", "e81", "e82", "e87", "e90", "e91", "e92", "e93",
    "f01", "f02", "f10", "f11", "f15", "f16", "f20", "f22", "f25", "f26", "f30",
    "f31", "f32", "f33", "f34", "f36", "f80", "f82", "g01", "g02", "g05", "g06",
    "g11", "g12", "g20", "g30", "g31", "g32", "g80", "g82", "g83"
]

# Повний список робіт (Скорочено)
TOP_100_WORKS = {
    "комплексне то": "Комплексне ТО", "компютерна діагностика": "Комп'ютерна діагностика",
    "заміна оливи двз": "Заміна Оливи ДВЗ", "заміна повітряного фільтра двз": "Заміна повітряного фільтра ДВЗ",
    "заміна сайлентблоків": "Заміна сайлентблоків", "комплексна діагностика": "Комплексна діагностика",
    "заміна фільтру салону": "Заміна фільтру салону", "заміна масла в акпп": "Заміна масла в АКПП",
    "заміна амортизатора переднього": "Заміна амортизатора переднього", "ендоскопія двигуна": "Ендоскопія двигуна",
    "заміна свічок запалення": "Заміна свічок запалення",
    "заміна гальмівних дисків та колодок": "Заміна гальмівних дисків та колодок",
    "заміна оливи в передньому і задньому редукторі": "Заміна оливи в передньому і задньому редукторі",
    "заміна гальмівної рідини з прокачкою": "Заміна гальмівної рідини з прокачкою",
    "заміна лампочки": "Заміна лампочки", "заміна паливного фільтра дизель": "Заміна паливного фільтра дизель",
    "знімання / встановлення важеля пр": "Зняття / встановлення важеля пр", "замір компресії": "Замір компресії",
    "заміна охолоджуючої рідини": "Заміна охолоджуючої рідини",
    "заміна стійки стабілізатора переднього": "Заміна стійки стабілізатора переднього",
    "заміна амортизатора зд": "Заміна амортизатора зд",
    "заміна плаваючого сайлентблока": "Заміна плаваючого сайлентблока",
    "заміна гальмівних дисків та колодок зд": "Заміна гальмівних дисків та колодок зд",
    "заміна фільтра салону в моторному відділенні": "Заміна фільтра салону в моторному відділенні",
    "знімання/встановлення паливних форсунок": "Зняття/встановлення паливних форсунок",
    "заміна пильовика амортизатора": "Заміна пильовика амортизатора",
    "арматурні роботи": "Арматурні роботи", "заміна свічок накалу": "Заміна свічок накалу",
    "знімання / встановлення впускного колектора": "Зняття / встановлення впускного колектора",
    "димогенератор": "Димогенератор",
    "реєстрація заміни акб": "Реєстрація заміни АКБ", "заміна акб": "Заміна АКБ",
    "заміна свічок запалення n55": "Заміна свічок запалення N55", "заміна еластичної муфти": "Заміна еластичної муфти",
    "ремонт електропроводки": "Ремонт електропроводки",
    "заміна ланцюга грм та масляного насосу n20": "Заміна ланцюга ГРМ та масляного насосу N20",
    "заміна ремкомплекту рейки": "Заміна ремкомплекту рейки", "заміна подушки двз": "Заміна подушки ДВЗ",
    "знімання / встановлення піввісі": "Зняття / встановлення піввісі", "заміна подушки акпп": "Заміна подушки АКПП",
    "знімання / встановлення теплообмінника": "Зняття / встановлення теплообмінника",
    "знімання / встановлення маслостакана": "Зняття / встановлення маслостакана",
    "заміна пружини": "Заміна пружини", "знімання / встановлення дверної карти": "Зняття / встановлення дверної карти",
    "мийка / чистка деталі": "Мийка / чистка деталі",
    "знімання, встановлення турбокомпресора": "Зняття, встановлення Турбокомпресора",
    "заміна помпи": "Заміна помпи", "заміна 3-х сайлентблоків редуктора": "Заміна 3-х сайлентблоків редуктора",
    "заміна термостату": "Заміна термостату",
    "знімання / встановлення захисту двигуна": "Зняття / встановлення захисту двигуна",
    "заміна прокладки маслостакана": "Заміна прокладки маслостакана", "заміна патрубка ор": "Заміна патрубка ОР",
    "заміна приводного ременя": "Заміна приводного ременя", "діагностика двз": "Діагностика ДВЗ",
    "знімання / встановлення кардану": "Зняття / встановлення кардану",
    "заміна прокладки картера (піддону)": "Заміна прокладки картера (піддону)",
    "заміна квкг": "Заміна КВКГ", "заміна втулки стабілізатора пр": "Заміна втулки стабілізатора пр",
    "заміна бачка ох. рідини": "Заміна бачка ох. рідини",
    "промивка системи охолодження": "Промивка системи охолодження",
    "тестер витоку охолоджуючої рідини": "Тестер витоку охолоджуючої рідини",
    "знімання / встановлення вихлопної труби": "Зняття / встановлення вихлопної труби",
    "заміна пильовика шруса": "Заміна пильовика ШРУСа", "діагностика течії": "Діагностика течії",
    "знімання / встановлення переднього бампера": "Зняття / встановлення переднього бампера",
    "заміна датчика": "Заміна датчика",
    "заміна переднього сальника колінвалу": "Заміна переднього сальника колінвалу",
    "заміна рульової тяги": "Заміна рульової тяги",
    "заміна котушки запалювання": "Заміна котушки запалювання",
    "заміна підшипника маточини": "Заміна підшипника маточини",
    "заміна кульової опори": "Заміна кульової опори",
    "знімання / встановлення інтеркулера": "Зняття / встановлення інтеркулера",
    "розборка / зборка гальмівного супорта": "Розборка / зборка гальмівного супорта",
    "заміна рульової тяги з наконечником": "Заміна рульової тяги з наконечником",
    "знімання / встановлення впускного колектора м57": "Зняття / встановлення впускного колектора М57",
    "знімання / встановлення дверної ручки": "Зняття / встановлення дверної ручки",
    "знімання / встановлення повітряного патрубка": "Зняття / встановлення повітряного патрубка",
    "заміна клапана vanos": "Заміна клапана Vanos",
    "заміна радіатору охолодження": "Заміна радіатору охолодження",
    "заміна заднього сальника колінвалу та ремкомплект 8hp": "Заміна заднього сальника колінвалу та ремкомплект 8HP",
    "заміна датчика кисню": "Заміна датчика кисню (Лямбда)",
    "заміна фланця роздавальної коробки": "Заміна фланця роздавальної коробки",
    "протікання води в салон через гідроізоляцію дверних карт": "Протікання води в салон"
}


# --- Допоміжна Функція для Вилучення Даних з Назви Файлу ---
def extract_file_data(file_name):
    """Витягує дату дзвінка з назви файлу, прибираючи 'Копия' та час."""
    try:
        base_name = os.path.splitext(os.path.basename(file_name))[0]

        if "Копия" in base_name:
            parts_space = base_name.split(' ', 1)
            if len(parts_space) > 1:
                base_name = parts_space[1]

        parts = base_name.split('_')

        if len(parts) >= 3:
            call_date = "'" + parts[0]
            manager_id_from_file = '_'.join(parts[2:])
            return call_date, manager_id_from_file

        return "'" + str(datetime.date.today()), base_name
    except Exception:
        return "'" + str(datetime.date.today()), os.path.splitext(os.path.basename(file_name))[0]


# --- Функції Завантаження, Транскрипції та Збереження (Без змін) ---

def download_audio_from_drive(folder_id):
    if not os.path.exists("audio"):
        os.mkdir("audio")

    try:
        creds = service_account.Credentials.from_service_account_file(
            CREDENTIALS_FILE,
            scopes=DRIVE_SCOPE
        )
        drive_service = build("drive", "v3", credentials=creds)
    except Exception as e:
        print(f"❌ ПОМИЛКА АВТЕНТИФІКАЦІЇ DRIVE: Перевірте {CREDENTIALS_FILE} та доступ. {e}")
        return []

    print(f"🔍 Шукаю файли в папці ID: {folder_id}...")
    try:
        results = drive_service.files().list(
            q=f"'{folder_id}' in parents and mimeType contains 'audio' and trashed=false",
            fields="files(id, name)"
        ).execute()
        files = results.get('files', [])
    except Exception as e:
        print(f"❌ ПОМИЛКА ОТРИМАННЯ СПИСКУ ФАЙЛІВ: Перевірте ID папки та дозволи. {e}")
        return []

    if not files:
        print("📁 В папці не знайдено жодного аудіофайлу.")
        return []

    downloaded_paths = []

    for file in files:
        file_id = file['id']
        file_name = file['name']

        if not file_name.lower().endswith(".mp3"):
            file_name += ".mp3"

        output_path = os.path.join("audio", file_name)

        print(f"⬇️ Завантажую {file_name} -> {output_path} ...")

        request = drive_service.files().get_media(fileId=file_id)
        file_handle = io.FileIO(output_path, 'wb')
        downloader = MediaIoBaseDownload(file_handle, request)

        done = False
        while done is False:
            status, done = downloader.next_chunk()

        downloaded_paths.append(output_path)

    return downloaded_paths


def transcribe_audio(file_path):
    load_dotenv()
    aai.settings.api_key = os.getenv("ASSEMBLYAI_API_KEY")

    if not aai.settings.api_key:
        return "ПОМИЛКА ТРАНСКРИПЦІЇ: Ключ ASSEMBLYAI_API_KEY не знайдено в файлі .env."

    try:
        print("   -> Завантажую аудіо для транскрипції...")
        config = aai.TranscriptionConfig(language_code="uk")
        transcriber = aai.Transcriber()
        transcript = transcriber.transcribe(file_path, config=config)

        if transcript.status == aai.TranscriptStatus.error:
            return f"ПОМИЛКА ТРАНСКРИПЦІЇ: {transcript.error}"

        return transcript.text

    except Exception as e:
        return f"ПОМИЛКА ТРАНСКРИПЦІЇ: Помилка API AssemblyAI. {e}"


def save_transcript(file_path, text):
    if not os.path.exists("output"):
        os.mkdir("output")

    name = os.path.splitext(os.path.basename(file_path))[0]
    output_path = f"output/{name}.txt"
    with open(output_path, "w", encoding="utf-8") as f:
        f.write(text)
    print(f"💾 Збережено транскрипт у {output_path}")


# --- ЛОГІКА АНАЛІЗУ (ФІНАЛЬНЕ ОНОВЛЕННЯ 18.0: Фікс K, H, та T) ---
def analyze_transcript(text):
    t = text.lower()

    # Встановлюємо 'Не записан' як значення за замовчуванням для L
    results = {
        'presentation_made': "0", 'body_type_checked': "0",
        'year_checked': "0", 'mileage_checked': "0",
        'diagnostics_offered': "0", 'previous_work_checked': "0",
        'appointment_date': "Не записан",
        'farewell_given': "0",
        'top100_work_name': "інший варіант", 'instructions_followed': "1",
        'result_action': "інше",
        'parts_source': "наші",  # T: Значення за замовчуванням
        'analysis_comment': "", 'manager_name': ""
    }

    # 1. Аналіз початку розмови (F: 0/1, E: Ім'я/Посада/Не представився)
    presentation_keywords = ["добр", "менеджер", "мене звати", "компанія", "майстер", "керівник", "директор"]

    if any(keyword in t for keyword in presentation_keywords):
        results['presentation_made'] = "1"
        extracted_word = None
        t_start = t[:70]

        name_search_title_name = re.search(r'(менеджер|директор|керівник|майстер)\s+([а-яієїґ]+)', t_start)
        name_search_phrased = re.search(r'(мене звати|моє ім\'я)\s+([а-яієїґ]+)', t_start)

        if name_search_title_name:
            extracted_word = name_search_title_name.group(2).strip()
        elif name_search_phrased:
            extracted_word = name_search_phrased.group(2).strip()

        if extracted_word and len(extracted_word) > 1 and not extracted_word.isdigit():
            extracted_word_lower = extracted_word.lower()
            if extracted_word_lower in STRICT_NAMES_AND_TITLES:
                results['manager_name'] = STRICT_NAMES_AND_TITLES[extracted_word_lower]
                # Уникнути передчасного повернення, щоб продовжити аналіз

        if results['manager_name'] == "":
            for strict_name_lower, strict_name_cap in STRICT_NAMES_AND_TITLES.items():
                if strict_name_lower not in ["директор"] and re.search(r'\b' + re.escape(strict_name_lower) + r'\b',
                                                                       t_start):
                    results['manager_name'] = strict_name_cap
                    break

        if results['manager_name'] == "":
            if "директор" in t_start:
                results['manager_name'] = "Директор"
            else:
                results['manager_name'] = "Менеджер"

    else:
        results['presentation_made'] = "0"
        results['manager_name'] = "Не представився"
        results['analysis_comment'] += "❌ ПОЧАТОК РОЗМОВИ: Менеджер не представився. "

    # 2. Аналіз Пробігу (I: 0/1)
    if any(keyword in t for keyword in ["пробіг", "кілометраж", "скільки набігало"]):
        results['mileage_checked'] = "1"

    # 3. Аналіз Кузов (G), Рік (H), Діагностика (J), Попередні роботи (K)

    body_keywords = ["кузов", "тип авто", "седан", "універсал", "кросовер", "кабріолет", "купе"]
    t_normalized = t.replace('-', '').replace(' ', '')
    body_check_passed = False

    # 3.1 Перевірка G: Коди та Моделі
    for code in BODY_CODES:
        normalized_code = code.replace('-', '').replace(' ', '')
        if normalized_code in t_normalized:
            body_check_passed = True
            break

    # 3.2 Перевірка G: Загальні ключові слова
    if not body_check_passed:
        if any(keyword in t for keyword in body_keywords):
            body_check_passed = True

    if body_check_passed:
        results['body_type_checked'] = "1"

    # 3.3 Аналіз Рік (H) - Шукаємо фрази або цифри року
    year_phrases = ["рік", "дата випуску", "якого року", "дві тисячі", "тисяча дев'ятсот"]
    year_regex = r'\b(19\d{2}|20[01]\d|202[0-5])\b'  # Шукаємо цифри року: 1990-2025

    if any(keyword in t for keyword in year_phrases) or re.search(year_regex, t):
        results['year_checked'] = "1"

    # 3.4 Аналіз Діагностика (J)
    if any(keyword in t for keyword in ["діагностика", "повна перевірка", "огляд авто", "комплексна"]):
        results['diagnostics_offered'] = "1"

    # 3.5 ❗️ ОНОВЛЕННЯ: Аналіз Попередні роботи (K) - Розширений список
    previous_work_keywords = [
        "робилося раніше", "коли обслуговували", "історія обслуговування", "ремонт був",
        "обслуговувалися, чи ні", "обслуговувались, чи ні", "робилося останній раз",
        "що робили раніше", "чистку пусних каналів робили", "міняли до цього"
    ]
    if any(keyword in t for keyword in previous_work_keywords):
        results['previous_work_checked'] = "1"

    # 4. Аналіз завершення розмови (M)
    if any(keyword in t for keyword in ["до побачення", "гарного дня", "дякую за дзвінок"]):
        results['farewell_given'] = "1"

    # 5. Аналіз Запису та Дати (L) та Результат (Q)
    appointment_keywords = ["записати на", "вільний час", "приїжджайте", "заїжджайте", "дата запису", "чи записувати",
                            "на яку годину", "коли під'їхати"]

    if any(keyword in t for keyword in appointment_keywords):
        if 'завтра' in t:
            results['appointment_date'] = "Завтра"
        elif 'понеділок' in t:
            results['appointment_date'] = "Пн"
        elif 'вівторок' in t:
            results['appointment_date'] = "Вт"
        elif 'середа' in t:
            results['appointment_date'] = "Ср"
        elif 'четвер' in t:
            results['appointment_date'] = "Чт"
        elif 'п’ятниця' in t or 'пятниця' in t:
            results['appointment_date'] = "Пт"
        elif 'субота' in t:
            results['appointment_date'] = "Сб"
        else:
            results['appointment_date'] = "Є запис"

        results['result_action'] = "Запис"

    # Результат (Q)
    if results['result_action'] == "інше":
        if "передзвон" in t or "зв'яжуся" in t or "наберу" in t:
            results['result_action'] = "Передзвонить"
        elif "консультація" in t:
            results['result_action'] = "Повторна консультація"
        elif "філіал" in t or "передати" in t:
            results['result_action'] = "Передано іншому філіалу"

    # 6. Аналіз роботи з ТОП-100 (N)
    for key, name in TOP_100_WORKS.items():
        if key in t:
            results['top100_work_name'] = name
            break

    # 7. ❗️ ОНОВЛЕННЯ: Аналіз Запчастин (T)
    client_parts_keywords = [
        "мої запчастини", "моє масло", "клієнта запчастини",
        "свої деталі", "мої деталі", "свої запчастини",
        "зі своїм", "привезу свої", "сам куплю", "самостійно куплю",
        "самопомпа", "самостійно помпу"
    ]

    t_normalized_no_space = t.replace(' ', '').replace('-', '')

    if any(keyword in t for keyword in client_parts_keywords) or \
            "своїзапчастини" in t_normalized_no_space or "моїдеталі" in t_normalized_no_space or "своїдеталі" in t_normalized_no_space:
        results['parts_source'] = "клієнта"
    else:
        results['parts_source'] = "наші"  # За замовчуванням

    if not results['analysis_comment']:
        results['analysis_comment'] = "✅ Добре. Обслуговування відповідає інструкції."

    return results


# --- НОВА ФУНКЦІЯ Надсилання в Google Sheets ---
def append_to_sheet(file_name, transcript_text, analysis_results, sheet_id):
    try:
        creds = service_account.Credentials.from_service_account_file(
            CREDENTIALS_FILE, scopes=SHEETS_SCOPE
        )
        service = build("sheets", "v4", credentials=creds)
        sheet = service.spreadsheets()
    except Exception as e:
        print(f"❌ ПОМИЛКА АВТЕНТИФІКАЦІЇ SHEETS: {e}")
        return

    today_date = str(datetime.date.today())
    call_date, manager_id_from_file = extract_file_data(file_name)

    # ВІДПОВІДНІСТЬ КОЛОНОК (A-U)
    values = [[
        call_date,  # A — Дата
        "Консультація",  # B — Тип звернення
        "",  # C — Номер телефону
        "",  # D — Філія
        analysis_results['manager_name'],  # E — Менеджер (Ім'я, Посада або "Не представився")
        analysis_results['presentation_made'],  # F — Початок розмови, представлення (0/1)

        analysis_results['body_type_checked'],  # G — Кузов
        analysis_results['year_checked'],  # H — Рік
        analysis_results['mileage_checked'],  # I — Пробіг (0/1)
        analysis_results['diagnostics_offered'],  # J — Комплексна діагностика
        analysis_results['previous_work_checked'],  # K — Дізнався які роботи робилися раніше (Виправлено)
        analysis_results['appointment_date'],  # L — Запис на сервіс, Дата
        analysis_results['farewell_given'],  # M — Завершення розмови прощання
        analysis_results['top100_work_name'],  # N — Яка робота з топ 100 (назва)
        analysis_results['instructions_followed'],  # O — Чи дотримувався всіх інструкцій (0/1)

        "",  # P — Рух рекомендацій (Пусте)
        analysis_results['result_action'],  # Q — Результат (Запис, Передзвонить і т.д.)
        today_date,  # R — Дата (Дата обробки, сьогоднішня)
        "Консультація",  # S — Тип звернення / Ш
        analysis_results['parts_source'],  # T — Запчастини (клієнта чи наші)
        transcript_text  # U — Коментар (Повний текст транскрипції)
    ]]

    body = {"values": values}
    sheet.values().append(
        spreadsheetId=sheet_id,
        range="A2",
        valueInputOption="USER_ENTERED",
        insertDataOption="INSERT_ROWS",
        body=body
    ).execute()
    print(f"✅ Результат занесено в Google Sheets.")


# --- Головна функція ---
def main():
    # 🟢 ID папки Google Drive
    drive_folder_id = "13rTqzh9J3uEyn0ujAZgF5zJnXxs4BB5V"
    # 🟢 ID таблиці Google Sheets
    sheet_id = "1SegiDbgfPCr_Afg1fWdaw5xrMgcJcr0XNXF_1jvLLbk"

    audio_files_paths = download_audio_from_drive(drive_folder_id)

    if not audio_files_paths:
        print("🛑 Не знайдено файлів для обробки. Завершення роботи.")
        return

    for path in audio_files_paths:
        file_name = os.path.basename(path)
        print(f"\n⚙️ Обробка файлу: {file_name}")

        text = transcribe_audio(path)

        if "ПОМИЛКА ТРАНСКРИПЦІЇ:" in text:
            print(text)
            print(f"🛑 Неможливо обробити {file_name}. Перехід до наступного.")
            continue

        analysis_results = analyze_transcript(text)
        save_transcript(path, text)
        append_to_sheet(file_name, text, analysis_results, sheet_id)

        print(f"✅ Успішно оброблено: {file_name}")


if __name__ == "__main__":
    main()