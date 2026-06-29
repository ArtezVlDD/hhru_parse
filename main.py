from curl_cffi import requests
from bs4 import BeautifulSoup
import time
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from colorama import Fore, Back, Style, init
import re
from datetime import datetime, timedelta
from collections import Counter
import matplotlib.pyplot as plt
import matplotlib
matplotlib.use('Agg')

# -------------------- Инициализация colorama --------------------
init(autoreset=True)

# -------------------- Константы --------------------
HH_SEARCH_URL = "https://hh.ru/search/vacancy"

HEADERS = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36',
    'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8',
    'Accept-Language': 'ru-RU,ru;q=0.9,en-US;q=0.8,en;q=0.7',
}

STOP_WORDS = {'и', 'в', 'на', 'для', 'с', 'по', 'к', 'у', 'о', 'от', 'из', 'за', 'под', 'над', 'без', 'до', 'при',
              'через', 'об', 'после', 'перед', 'между', 'среди', 'из-за', 'из-под', 'ради', 'во', 'же', 'бы', 'не',
              'ни', 'что', 'чтобы', 'также', 'как', 'а', 'но', 'или', 'если', 'то', 'только', 'уже', 'еще', 'даже',
              'вот', 'это', 'этот', 'эта', 'эти', 'этого', 'этому', 'этим', 'этом', 'который', 'которая', 'которые',
              'которое', 'которого', 'которой', 'которых', 'которым', 'которыми'}

# -------------------- Функции красивого вывода --------------------
def print_header(text):
    print("\n" + Back.BLUE + Fore.WHITE + Style.BRIGHT + " " + text + " " + Style.RESET_ALL)

def print_subheader(text):
    print(Fore.CYAN + Style.BRIGHT + "▸ " + text)

def print_success(text):
    print(Fore.GREEN + Style.BRIGHT + "✅ " + text)

def print_error(text):
    print(Fore.RED + Style.BRIGHT + "❌ " + text)

def print_info(text):
    print(Fore.YELLOW + "ℹ️  " + text)

def print_warning(text):
    print(Fore.LIGHTMAGENTA_EX + "⚠️  " + text)

def print_value(label, value, color=Fore.LIGHTWHITE_EX):
    print(f"  {Fore.LIGHTCYAN_EX}{label}: {color}{value}")

def print_separator(char="═", length=60):
    print(Fore.BLUE + char * length)

def print_progress_bar(iteration, total, prefix='', suffix='', decimals=1, length=30, fill='█'):
    percent = ("{0:." + str(decimals) + "f}").format(100 * (iteration / float(total)))
    filled_length = int(length * iteration // total)
    bar = fill * filled_length + '-' * (length - filled_length)
    print(f'\r{Fore.YELLOW}{prefix} |{Fore.GREEN}{bar}{Fore.YELLOW}| {Fore.LIGHTCYAN_EX}{percent}% {suffix}', end='\r')
    if iteration == total:
        print()

def highlight_numbers(text):
    return re.sub(r'(\d+)', lambda m: Fore.YELLOW + Style.BRIGHT + m.group(0) + Style.RESET_ALL, text)

# -------------------- Вспомогательные функции парсинга --------------------
def parse_hh_date(date_str):
    """Преобразует строку даты hh.ru в datetime.date"""
    if not date_str:
        return None
    date_str = date_str.strip().lower()
    today = datetime.now().date()
    if 'сегодня' in date_str:
        return today
    if 'вчера' in date_str:
        return today - timedelta(days=1)
    # Парсим "12 марта" или "12 мар 2023"
    months = {
        'янв': 1, 'фев': 2, 'мар': 3, 'апр': 4, 'май': 5, 'июн': 6,
        'июл': 7, 'авг': 8, 'сен': 9, 'окт': 10, 'ноя': 11, 'дек': 12
    }
    parts = date_str.split()
    if len(parts) >= 2:
        # Ищем число
        day_match = re.search(r'\d+', parts[0])
        if not day_match:
            return None
        day = int(day_match.group())
        month_str = parts[1][:3]
        if month_str in months:
            month = months[month_str]
            year = today.year
            # Если есть год
            if len(parts) > 2 and parts[2].isdigit():
                year = int(parts[2])
            # Коррекция года, если месяц ещё не наступил
            if month > today.month:
                year -= 1
            try:
                return datetime(year, month, day).date()
            except ValueError:
                return None
    return None

def parse_salary_text(salary_str):
    if not salary_str or salary_str == 'Не указана':
        return None, None, None
    clean = re.sub(r'(\d)[\s]+(\d)', r'\1\2', salary_str)
    clean = re.sub(r'[–—]', '-', clean)
    numbers = list(map(int, re.findall(r'\d+', clean)))
    if not numbers:
        return None, None, None
    if len(numbers) == 1:
        return numbers[0], None, numbers[0]
    elif len(numbers) >= 2:
        return numbers[0], numbers[1], (numbers[0] + numbers[1]) / 2
    return None, None, None

def extract_salary_from_card(card_html):
    # Попытки найти стандартный элемент
    salary_elem = card_html.find('span', {'data-qa': 'vacancy-serp__vacancy-compensation'})
    if salary_elem:
        return salary_elem.text.strip()
    salary_elem = card_html.find('div', class_='vacancy-serp-item__compensation')
    if salary_elem:
        return salary_elem.text.strip()
    salary_elem = card_html.find('span', class_='bloko-header-section-3')
    if salary_elem:
        return salary_elem.text.strip()
    # Поиск по тексту
    full_text = card_html.get_text(separator=' ')
    patterns = [
        r'(?:от|до|з/п|зарплата|оклад)\s*[:]?\s*([\d\s]+)\s*(?:–|-|—)\s*([\d\s]+)\s*(?:руб|₽|usd|eur)?',
        r'([\d\s]+)\s*(?:–|-|—)\s*([\d\s]+)\s*(?:руб|₽|usd|eur)',
        r'(?:от|до|з/п|зарплата|оклад)\s*[:]?\s*([\d\s]+)\s*(?:руб|₽|usd|eur)?'
    ]
    for pat in patterns:
        match = re.search(pat, full_text, re.IGNORECASE)
        if match:
            return match.group(0).strip()
    return None

def extract_date_from_card(card_html):
    """Ищет дату публикации в карточке разными способами"""
    # 1. По data-qa
    date_elem = card_html.find('span', {'data-qa': 'vacancy-serp__vacancy-date'})
    if date_elem:
        return date_elem.text.strip()
    # 2. По классам
    date_elem = card_html.find('div', class_='vacancy-serp-item__publication-date')
    if date_elem:
        return date_elem.text.strip()
    date_elem = card_html.find('span', class_='bloko-text')
    if date_elem and ('сегодня' in date_elem.text.lower() or 'вчера' in date_elem.text.lower() or re.search(r'\d{1,2}\s+(?:янв|фев|мар|апр|май|июн|июл|авг|сен|окт|ноя|дек)', date_elem.text.lower())):
        return date_elem.text.strip()
    # 3. Ищем в любом тексте карточки по шаблонам
    full_text = card_html.get_text(separator=' ')
    patterns = [
        r'(?:опубликован[ао]?|добавлен[ао]?)\s*[:]?\s*([^,.]{3,30})',
        r'(\d{1,2}\s+(?:янв|фев|мар|апр|май|июн|июл|авг|сен|окт|ноя|дек)(?:\s+\d{4})?)'
    ]
    for pat in patterns:
        match = re.search(pat, full_text, re.IGNORECASE | re.DOTALL)
        if match:
            return match.group(1).strip()
    return None

def extract_requirement_from_card(card_html):
    """Собирает требования и обязанности из разных блоков"""
    req_parts = []
    # 1. Стандартные сниппеты
    req = card_html.find('div', {'data-qa': 'vacancy-serp__vacancy_snippet_requirement'})
    if req:
        req_parts.append(req.text.strip())
    resp = card_html.find('div', {'data-qa': 'vacancy-serp__vacancy_snippet_responsibility'})
    if resp:
        req_parts.append(resp.text.strip())
    # 2. Класс g-user-content (часто содержит описание)
    content = card_html.find('div', class_='g-user-content')
    if content:
        req_parts.append(content.text.strip())
    # 3. Любой блок с классом snippet
    snippets = card_html.find_all('div', class_=re.compile(r'snippet'))
    for s in snippets:
        txt = s.text.strip()
        if txt and len(txt) > 10:
            req_parts.append(txt)
    # 4. Если ничего не нашли – берём весь текст карточки и обрезаем
    if not req_parts:
        full_text = card_html.get_text(separator=' ')
        # Убираем лишние пробелы
        full_text = re.sub(r'\s+', ' ', full_text).strip()
        # Ограничим длину (первые 500 символов)
        if len(full_text) > 500:
            full_text = full_text[:500] + '...'
        req_parts.append(full_text)
    # Объединяем уникальные части
    combined = ' '.join(set(req_parts))
    return combined if combined else 'Не указано'

def parse_vacancy_card(card):
    try:
        # --- Название и ссылка ---
        title_elem = card.find('a', {'data-qa': 'serp-item__title'})
        if not title_elem:
            title_elem = card.find('a', class_='bloko-link')
        name = title_elem.text.strip() if title_elem else 'Не указано'
        link = title_elem.get('href') if title_elem else ''

        # --- Зарплата ---
        salary_text = extract_salary_from_card(card)
        if not salary_text:
            salary_text = 'Не указана'
        salary_min, salary_max, salary_avg = parse_salary_text(salary_text)

        # --- Работодатель ---
        employer_elem = card.find('a', {'data-qa': 'vacancy-serp__vacancy-employer'})
        if not employer_elem:
            employer_elem = card.find('div', class_='vacancy-serp-item__meta-info-company')
        employer = employer_elem.text.strip() if employer_elem else 'Не указан'

        # --- Город ---
        city_elem = card.find('span', {'data-qa': 'vacancy-serp__vacancy-address'})
        if not city_elem:
            city_elem = card.find('div', class_='vacancy-serp-item__meta-info-address')
        city = city_elem.text.strip() if city_elem else 'Не указан'

        # --- Дата публикации (улучшенная) ---
        date_text = extract_date_from_card(card)
        pub_date = parse_hh_date(date_text) if date_text else None

        # --- Требования (улучшенная) ---
        requirement = extract_requirement_from_card(card)

        # Отладка (можно закомментировать)
        # if pub_date:
        #     print(f"Дата: {pub_date}")
        # if requirement:
        #     print(f"Требования: {requirement[:50]}...")

        return {
            'name': name,
            'salary_text': salary_text,
            'salary_min': salary_min,
            'salary_max': salary_max,
            'salary_avg': salary_avg,
            'employer': employer,
            'city': city,
            'date': pub_date,
            'requirement': requirement,
            'link': link
        }
    except Exception as e:
        print_error(f"Ошибка парсинга карточки: {e}")
        return None

# -------------------- Получение вакансий --------------------
def fetch_vacancies_from_html(keyword, pages=2, period=7):
    vacancies = []
    search_keyword = keyword.replace(' ', '+')
    session = requests.Session()
    session.impersonate = "chrome124"
    session.headers.update(HEADERS)

    print_info("Инициализация сессии...")
    try:
        session.get("https://hh.ru/", timeout=15)
        time.sleep(2)
        print_success("Сессия создана")
    except Exception as e:
        print_warning(f"Предупреждение: {e}")

    print_separator()
    for page in range(pages):
        params = {
            'text': search_keyword,
            'page': page,
            'area': 113,
            'period': period,
        }
        print_progress_bar(page + 1, pages, prefix='Загрузка страниц', suffix='', length=30)
        try:
            response = session.get(HH_SEARCH_URL, params=params, timeout=20)
            if response.status_code != 200:
                print_error(f"Ошибка {response.status_code} на странице {page+1}")
                continue

            soup = BeautifulSoup(response.text, 'html.parser')
            vacancy_items = soup.find_all('div', {'data-qa': 'vacancy-serp__vacancy'})
            if not vacancy_items:
                vacancy_items = soup.find_all('div', class_='serp-item')

            print_info(f"Найдено {len(vacancy_items)} вакансий на странице {page+1}")
            for item in vacancy_items:
                vac = parse_vacancy_card(item)
                if vac:
                    vacancies.append(vac)
            time.sleep(3)
        except Exception as e:
            print_error(f"Ошибка загрузки страницы {page+1}: {e}")
            continue
    print()
    return vacancies

# -------------------- Сохранение в Excel --------------------
def save_to_excel(vacancies, filename='vacancies.xlsx'):
    if not vacancies:
        print_error("Нет данных для сохранения")
        return

    # Конвертируем дату в строку для корректного отображения в Excel
    for v in vacancies:
        if v['date'] and isinstance(v['date'], datetime.date):
            v['date'] = v['date'].strftime('%d.%m.%Y')

    df = pd.DataFrame(vacancies)
    column_names = {
        'name': 'Название вакансии',
        'salary_text': 'Зарплата (текст)',
        'salary_min': 'Зарплата от',
        'salary_max': 'Зарплата до',
        'salary_avg': 'Средняя зарплата',
        'city': 'Город',
        'employer': 'Работодатель',
        'date': 'Дата публикации',
        'requirement': 'Требования',
        'link': 'Ссылка'
    }
    df = df.rename(columns=column_names)

    with pd.ExcelWriter(filename, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='Вакансии', index=False)

    workbook = load_workbook(filename)
    worksheet = workbook['Вакансии']

    header_font = Font(name='Calibri', size=12, bold=True, color='FFFFFF')
    header_fill = PatternFill(start_color='2E75B6', end_color='2E75B6', fill_type='solid')
    header_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    data_font = Font(name='Calibri', size=11)
    data_alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
    link_font = Font(name='Calibri', size=11, color='0563C1', underline='single')
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'),
                         top=Side(style='thin'), bottom=Side(style='thin'))

    for col_num, cell in enumerate(worksheet[1], 1):
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border

    for row_num, row in enumerate(worksheet.iter_rows(min_row=2, max_row=worksheet.max_row), start=2):
        for col_num, cell in enumerate(row, 1):
            cell.font = data_font
            cell.alignment = data_alignment
            cell.border = thin_border
            if col_num == worksheet.max_column and cell.value and str(cell.value).startswith('http'):
                cell.font = link_font
                cell.hyperlink = cell.value

    column_widths = {'A': 35, 'B': 20, 'C': 15, 'D': 15, 'E': 15,
                     'F': 20, 'G': 30, 'H': 15, 'I': 50, 'J': 50}
    for col_letter, width in column_widths.items():
        worksheet.column_dimensions[col_letter].width = width

    worksheet.freeze_panes = 'A2'
    worksheet.auto_filter.ref = worksheet.dimensions
    workbook.save(filename)
    print_success(f"Сохранено {len(vacancies)} вакансий в {filename}")

# -------------------- Дополнительные функции (пункты задания) --------------------
def plot_salary_distribution(vacancies, filename='salary_hist.png'):
    salaries = [v['salary_avg'] for v in vacancies if v['salary_avg'] is not None]
    if not salaries:
        print_error("Нет данных о зарплатах для гистограммы")
        return
    plt.figure(figsize=(10, 6))
    plt.hist(salaries, bins=20, color='skyblue', edgecolor='black')
    plt.title('Распределение средних зарплат', fontsize=14)
    plt.xlabel('Средняя зарплата (руб.)')
    plt.ylabel('Количество вакансий')
    plt.grid(True, linestyle='--', alpha=0.7)
    plt.tight_layout()
    plt.savefig(filename)
    plt.close()
    print_success(f"Гистограмма сохранена как {filename}")

def compare_cities(vacancies):
    moscow = sum(1 for v in vacancies if 'Москва' in v['city'])
    spb = sum(1 for v in vacancies if 'Санкт-Петербург' in v['city'] or 'Питер' in v['city'])
    print_subheader("Сравнение регионов")
    print_value("Москва", moscow, Fore.LIGHTGREEN_EX)
    print_value("Санкт-Петербург", spb, Fore.LIGHTCYAN_EX)
    if moscow + spb > 0:
        ratio_m = moscow / (moscow + spb) * 100
        ratio_spb = spb / (moscow + spb) * 100
        print(f"  {Fore.LIGHTWHITE_EX}Соотношение: {Fore.LIGHTGREEN_EX}{ratio_m:.1f}%{Fore.LIGHTWHITE_EX} / {Fore.LIGHTCYAN_EX}{ratio_spb:.1f}%")
    else:
        print_info("В выбранных городах вакансий не найдено")

def get_top_skills(vacancies, top_n=10):
    all_text = ' '.join(v['requirement'] for v in vacancies if v['requirement'] and v['requirement'] != 'Не указано')
    if not all_text:
        print_error("Нет данных о требованиях")
        return
    words = re.findall(r'[а-яёa-z]+', all_text.lower(), re.UNICODE)
    filtered = [w for w in words if w not in STOP_WORDS and len(w) > 2]
    counter = Counter(filtered)
    top = counter.most_common(top_n)
    print_subheader(f"Топ {top_n} навыков/слов в требованиях")
    for i, (word, count) in enumerate(top, 1):
        colored_count = Fore.YELLOW + Style.BRIGHT + str(count) + Style.RESET_ALL
        print(f"  {Fore.LIGHTCYAN_EX}{i:2d}. {Fore.LIGHTWHITE_EX}{word} {Fore.LIGHTBLACK_EX}— {colored_count} раз(а)")
    return top

# -------------------- Главная функция --------------------
def main():
    print("\n" + Back.BLUE + Fore.WHITE + Style.BRIGHT + " " * 29 + Style.RESET_ALL)
    print(Back.BLUE + Fore.WHITE + Style.BRIGHT + "  🚀  ПАРСЕР ВАКАНСИЙ HH.RU  " + Style.RESET_ALL)
    print(Back.BLUE + Fore.WHITE + Style.BRIGHT + " " * 29 + Style.RESET_ALL)
    print_separator("═", 29)

    keyword = input(f"{Fore.LIGHTCYAN_EX}Введите профессию для поиска: {Fore.LIGHTWHITE_EX}")
    keyword = keyword.strip()
    if not keyword:
        print_error("Профессия не может быть пустой")
        return

    print_info(f"Поиск вакансий по запросу: {Fore.LIGHTWHITE_EX + Style.BRIGHT}{keyword}")
    print_separator("─", 60)

    vacancies = fetch_vacancies_from_html(keyword, pages=2, period=7)

    if not vacancies:
        print_error("Вакансии не найдены.")
        return

    print_separator()
    print_success(f"Всего собрано вакансий: {len(vacancies)}")
    print_separator()

    save_to_excel(vacancies, 'vacancies.xlsx')
    plot_salary_distribution(vacancies)
    compare_cities(vacancies)
    get_top_skills(vacancies, top_n=10)

    print_separator("═", 60)
    print(Fore.GREEN + Style.BRIGHT + "✅ Готово! Все результаты сохранены и выведены." + Style.RESET_ALL)

if __name__ == "__main__":
    main()