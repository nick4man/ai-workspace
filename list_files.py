import os
import sys
import io
from dotenv import load_dotenv
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError
from googleapiclient.http import MediaIoBaseDownload
import pandas as pd

# Убедитесь, что установлены необходимые библиотеки:
# pip install google-api-python-client google-auth-oauthlib python-dotenv pandas openpyxl PyMuPDF Pillow pytesseract
load_dotenv()

# --- Конфигурация ---
# Загружаем и проверяем переменные окружения
SCOPES = [os.getenv('SCOPES')]
USER_EMAIL = os.getenv('USER_EMAIL')
SERVICE_ACCOUNT_FILE = os.getenv('SERVICE_ACCOUNT_FILE')
SHARED_DRIVE_ID = os.getenv('SHARED_DRIVE_ID')

# Проверяем, что все необходимые переменные окружения заданы
if not all([SCOPES[0], USER_EMAIL, SERVICE_ACCOUNT_FILE, SHARED_DRIVE_ID]):
    print("Ошибка: Не все переменные окружения заданы в файле .env.")
    print("Убедитесь, что SCOPES, USER_EMAIL, SERVICE_ACCOUNT_FILE и SHARED_DRIVE_ID установлены.")
    sys.exit(1)


def get_drive_service():
    """Инициализирует и возвращает сервис Google Drive API."""
    try:
        credentials = service_account.Credentials.from_service_account_file(
            SERVICE_ACCOUNT_FILE, scopes=SCOPES)
        delegated_credentials = credentials.with_subject(USER_EMAIL)
        service = build('drive', 'v3', credentials=delegated_credentials)
        return service
    except FileNotFoundError:
        print(f"Ошибка: Файл ключа сервисного аккаунта не найден по пути: {SERVICE_ACCOUNT_FILE}")
        return None
    except Exception as e:
        print(f"Произошла ошибка при инициализации сервиса Google Drive: {e}")
        return None


def list_folder_recursively(service, folder_id, indent=""):
    """Рекурсивно выводит список файлов и папок в указанном каталоге."""
    query = f"'{folder_id}' in parents and trashed=false"
    page_token = None
    try:
        while True:
            response = service.files().list(
                q=query,
                supportsAllDrives=True,
                includeItemsFromAllDrives=True,
                fields="nextPageToken, files(id, name, mimeType)",
                pageToken=page_token
            ).execute()

            for item in response.get('files', []):
                print(f"{indent}├── {item['name']} ({item['id']})")
                # Если элемент - папка, рекурсивно заходим в нее
                if item['mimeType'] == 'application/vnd.google-apps.folder':
                    list_folder_recursively(service, item['id'], indent + "│   ")

            page_token = response.get('nextPageToken', None)
            if page_token is None:
                break
    except HttpError as error:
        print(f"Произошла ошибка API: {error}")


def list_shared_drive_root(service, shared_drive_id):
    """
    Выводит содержимое корневого каталога Общего диска, нумерует папки
    и возвращает список словарей с информацией о папках.
    """
    print(f"Содержимое корневого каталога Общего диска (ID: {shared_drive_id}):")
    folders = []
    try:
        # Для корня Общего диска используется особый запрос
        response = service.files().list(
            corpora='drive',
            driveId=shared_drive_id,
            includeItemsFromAllDrives=True,
            supportsAllDrives=True,
            q=f"'{shared_drive_id}' in parents",
            fields="files(id, name, mimeType)",
            orderBy="folder, name"
        ).execute()
        
        files = response.get('files', [])
        if not files:
            print("В корневом каталоге нет файлов или папок.")
        else:
            folder_index = 1
            for item in files:
                # Если это папка, выводим с номером и добавляем в список для выбора
                if item['mimeType'] == 'application/vnd.google-apps.folder':
                    print(f"[{folder_index}] {item['name']} (Папка)")
                    folders.append({'id': item['id'], 'name': item['name']})
                    folder_index += 1
                else:
                    # Файлы выводим для информации, без номера
                    print(f"    {item['name']} (Файл)")
        return folders
    except HttpError as error:
        print(f"Произошла ошибка API при получении содержимого Общего диска: {error}")
        return []

# --- НОВЫЙ ФУНКЦИОНАЛ: ОБРАБОТКА ТАБЕЛЕЙ ---

def find_item_by_name(service, name, parent_id=None, mime_type=None):
    """Находит файл или папку по имени внутри родительской папки."""
    query = f"name = '{name}' and trashed = false"
    if parent_id:
        query += f" and '{parent_id}' in parents"
    if mime_type:
        query += f" and mimeType = '{mime_type}'"
    
    try:
        response = service.files().list(
            q=query,
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
            fields="files(id, name)"
        ).execute()
        
        files = response.get('files', [])
        return files[0] if files else None
    except HttpError as error:
        print(f"Ошибка API при поиске '{name}': {error}")
        return None

def get_folder_contents(service, folder_id):
    """Возвращает список всех файлов и папок внутри указанной папки."""
    query = f"'{folder_id}' in parents and trashed = false"
    try:
        response = service.files().list(
            q=query,
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
            fields="files(id, name, mimeType)"
        ).execute()
        return response.get('files', [])
    except HttpError as error:
        print(f"Ошибка API при получении содержимого папки {folder_id}: {error}")
        return []

def download_file(service, file_id, file_name):
    """Скачивает файл с Google Drive и возвращает его содержимое в виде байтов."""
    request = service.files().get_media(fileId=file_id)
    fh = io.BytesIO()
    downloader = MediaIoBaseDownload(fh, request)
    done = False
    print(f"Скачивание файла '{file_name}' (ID: {file_id})...", end='')
    try:
        while done is False:
            status, done = downloader.next_chunk()
        print(" Завершено.")
        return fh.getvalue()
    except HttpError as error:
        print(f" Ошибка скачивания: {error}")
        return None

def parse_data_from_text(raw_text):
    """
    Извлекает структурированные данные из сырого текста.
    ЭТО ЗАГЛУШКА. Здесь должна быть сложная логика с регулярными выражениями.
    """
    print("      Парсинг сырого текста...")
    # TODO: Реализовать парсинг с помощью регулярных выражений.
    return [] # Возвращает list[dict]

def extract_from_pdf(file_bytes):
    """Извлекает текст из PDF файла и передает его парсеру."""
    print("    Извлечение данных из PDF...")
    # TODO: Реализовать извлечение текста из PDF (например, с помощью PyMuPDF)
    # import fitz # PyMuPDF
    # doc = fitz.open(stream=file_bytes, filetype="pdf")
    # raw_text = ""
    # for page in doc:
    #     raw_text += page.get_text()
    # return parse_data_from_text(raw_text)
    return []

def extract_from_image(file_bytes):
    """Распознает текст на изображении (OCR) и передает его парсеру."""
    print("    Извлечение данных из изображения (OCR)...")
    # TODO: Реализовать распознавание текста (например, с помощью pytesseract)
    # from PIL import Image
    # import pytesseract
    # image = Image.open(io.BytesIO(file_bytes))
    # raw_text = pytesseract.image_to_string(image, lang='rus+eng')
    # return parse_data_from_text(raw_text)
    return []

def process_timesheet_file(service, file_info):
    """"Диспетчер": определяет тип файла и вызывает нужный экстрактор."""
    file_id = file_info['id']
    file_name = file_info['name']
    mime_type = file_info['mimeType']
    
    print(f"  -> Обработка файла: {file_name}")
    
    file_bytes = download_file(service, file_id, file_name)
    if not file_bytes:
        return []
    
    if 'pdf' in mime_type:
        return extract_from_pdf(file_bytes)
    elif 'image' in mime_type:
        return extract_from_image(file_bytes)
    # Добавьте другие типы, если нужно
    else:
        print(f"     Неподдерживаемый тип файла для обработки: {mime_type}. Пропускаем.")
        return []

def validate_data(all_data):
    """Проверяет собранные данные на дубликаты."""
    if not all_data:
        return pd.DataFrame()
        
    print("\nПроверка данных на корректность...")
    df = pd.DataFrame(all_data)
    
    # TODO: Уточнить названия колонок ('сотрудник', 'день')
    # duplicates = df[df.duplicated(subset=['сотрудник', 'день'], keep=False)]
    # if not duplicates.empty:
    #     print("ВНИМАНИЕ: Найдены конфликтные записи (задвоение данных)!")
    #     print(duplicates)
    
    # clean_df = df.drop_duplicates(subset=['сотрудник', 'день'], keep='first')
    # return clean_df
    return df # Возвращаем как есть, пока нет реальных данных

def main_processing_flow(service, year="2020"):
    """Главный процесс, который оркестрирует всеми шагами."""
    print(f"\n{'='*15} ЗАПУСК ПРОЦЕССА СБОРА ТАБЕЛЕЙ ЗА {year} ГОД {'='*15}")
    
    # 1. Найти папку года
    year_folder = find_item_by_name(service, year, parent_id=SHARED_DRIVE_ID, mime_type='application/vnd.google-apps.folder')
    if not year_folder:
        print(f"Ошибка: Папка '{year}' не найдена в корне Общего диска.")
        return
    print(f"Найдена папка года: '{year_folder['name']}' (ID: {year_folder['id']})")

    # 2. Найти итоговый Excel-файл
    summary_excel_file = find_item_by_name(service, "Табеля.xlsx", parent_id=year_folder['id'])
    if not summary_excel_file:
        print(f"Ошибка: Итоговый файл 'Табеля.xlsx' не найден в папке '{year}'.")
        return
    print(f"Найден итоговый файл: '{summary_excel_file['name']}' (ID: {summary_excel_file['id']})")

    # 3. Получить все папки месяцев
    all_year_contents = get_folder_contents(service, year_folder['id'])
    month_folders = [item for item in all_year_contents if item['mimeType'] == 'application/vnd.google-apps.folder']
    
    all_timesheet_data = []

    # 4. Перебрать папки месяцев и обработать файлы в них
    for month_folder in month_folders:
        print(f"\n>> Обработка месяца: {month_folder['name']}")
        timesheet_files = get_folder_contents(service, month_folder['id'])
        for file_info in timesheet_files:
            # Пропускаем вложенные папки, если они есть
            if file_info['mimeType'] == 'application/vnd.google-apps.folder':
                continue
            extracted_data = process_timesheet_file(service, file_info)
            if extracted_data:
                all_timesheet_data.extend(extracted_data)

    # 5. Проверить все собранные данные
    if not all_timesheet_data:
        print("\nНе удалось извлечь никаких данных. Завершение работы.")
        return
        
    validated_df = validate_data(all_timesheet_data)
    
    # 6. Записать результат в итоговый Excel-файл
    print(f"\nСобрано {len(validated_df)} строк данных.")
    print("TODO: Реализовать функцию обновления Excel файла на Google Drive.")
    # update_excel_file(service, summary_excel_file['id'], validated_df)
    
    print(f"\n{'='*20} ПРОЦЕСС ЗАВЕРШЕН {'='*20}")


if __name__ == '__main__':
    service = get_drive_service()
    if service:
        while True:
            print("\n" + "="*20 + " ГЛАВНОЕ МЕНЮ " + "="*20)
            print("1. Просмотреть содержимое каталога на Диске (интерактивно)")
            print("2. Запустить процесс сбора табелей за 2020 год")
            print("Введите 'q' или 'exit' для выхода.")
            
            main_choice = input("Выберите действие (1-2): ").strip().lower()

            if main_choice == '1':
                selectable_folders = list_shared_drive_root(service, SHARED_DRIVE_ID)
                if not selectable_folders:
                    print("В корневом каталоге не найдено папок для просмотра.")
                    continue
                
                prompt = f"Введите номер каталога для просмотра (1-{len(selectable_folders)}) (или Enter для возврата в меню): "
                choice_str = input(prompt)
                if not choice_str:
                    continue
                try:
                    choice_int = int(choice_str)
                    if 1 <= choice_int <= len(selectable_folders):
                        selected_folder = selectable_folders[choice_int - 1]
                        print(f"\nНачинаем рекурсивный просмотр каталога '{selected_folder['name']}'...\n")
                        list_folder_recursively(service, selected_folder['id'])
                except (ValueError, IndexError):
                    print("Ошибка: Введите корректный номер из списка.")

            elif main_choice == '2':
                main_processing_flow(service, year="2020")
            
            elif main_choice in ['q', 'exit']:
                print("Выход из программы.")
                break
            
            else:
                print("Неверный выбор. Пожалуйста, введите 1, 2 или q.")
                    
                           
                
