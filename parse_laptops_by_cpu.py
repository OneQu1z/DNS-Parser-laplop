import csv
import re
import sys
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side
from tqdm import tqdm
from random import randint
from datetime import datetime
from time import sleep as pause
from bs4 import BeautifulSoup
import undetected_chromedriver as uc


def parse_search_results_page(driver, url):
    """
    Парсит страницу результатов поиска DNS-Shop и извлекает:
    - Количество найденных товаров
    - Названия ноутбуков
    - Цены
    - Ссылки на товары
    """
    result = {
        'products_count': None,
        'laptop_names': [],
        'laptop_prices': [],
        'laptop_links': [],
        'error': None
    }
    
    try:
        driver.get(url)
        # Увеличиваем время ожидания для загрузки AJAX контента (цены загружаются динамически)
        pause(randint(8, 12))  # Задержка для загрузки страницы и AJAX
        
        # Ждем загрузки цен через JavaScript
        try:
            from selenium.webdriver.support.ui import WebDriverWait
            from selenium.webdriver.support import expected_conditions as EC
            from selenium.webdriver.common.by import By
            
            # Ждем появления хотя бы одного блока с ценой (может быть несколько классов)
            try:
                WebDriverWait(driver, 10).until(
                    EC.presence_of_element_located((By.CLASS_NAME, "product-buy__price"))
                )
            except:
                # Пробуем найти через CSS селектор
                try:
                    WebDriverWait(driver, 5).until(
                        lambda d: d.find_elements(By.CSS_SELECTOR, ".product-buy__price, [class*='product-buy__price']")
                    )
                except:
                    pass
            
            pause(3)  # Дополнительная задержка для полной загрузки всех цен
        except Exception as e:
            # Если не удалось дождаться, просто продолжаем
            pass
        
        soup = BeautifulSoup(driver.page_source, 'html.parser')
        
        # 1. Извлекаем количество товаров
        count_elem = soup.find('span', {'data-role': 'items-count'})
        if count_elem:
            count_text = count_elem.get_text(strip=True)
            # Извлекаем число из текста "1 товар в 1 категории" или "5 товаров"
            match = re.search(r'(\d+)\s+товар', count_text)
            if match:
                result['products_count'] = int(match.group(1))
            else:
                result['products_count'] = count_text
        
        # 2. Извлекаем названия ноутбуков, цены и ссылки вместе
        # Используем более точный селектор - ищем ссылки на товары напрямую
        seen_links = set()  # Для предотвращения дубликатов
        
        # Ищем все ссылки на товары
        product_links = soup.find_all('a', class_=lambda x: x and 'catalog-product__name' in str(x).lower())
        
        for name_link in product_links:
            # Получаем название
            name_span = name_link.find('span')
            if name_span:
                name_text = name_span.get_text(strip=True)
            else:
                name_text = name_link.get_text(strip=True)
            
            # Проверяем, что это ноутбук (содержит слово "Ноутбук")
            if 'ноутбук' not in name_text.lower():
                continue
            
            # Очищаем название от лишних символов в квадратных скобках
            clean_name = re.sub(r'\s*\[.*$', '', name_text)
            
            # Получаем ссылку
            href = name_link.get('href', '')
            if not href:
                continue
                
            full_url = 'https://www.dns-shop.ru' + href if href.startswith('/') else href
            
            # Проверяем на дубликаты по ссылке
            if full_url in seen_links:
                continue
            seen_links.add(full_url)
            
            price = None
            debug_info = []  # Для отладки
            
            # Сначала получаем уникальный ID товара из BeautifulSoup
            # Это позволит точно найти нужный товар через Selenium
            product_id = None
            parent_card = None
            
            # Ищем родительский контейнер товара в BeautifulSoup
            parent_card = name_link.find_parent('div', {'data-id': 'product'})
            if not parent_card:
                parent_card = name_link.find_parent('div', class_=lambda x: x and 'catalog-product' in str(x).lower())
            if not parent_card:
                parent_card = name_link.find_parent('div', attrs=lambda x: x and (x.get('data-product') or x.get('data-entity')))
            
            # Получаем уникальный ID товара
            if parent_card:
                product_id = parent_card.get('data-product') or parent_card.get('data-entity')
                debug_info.append(f"Product ID from BS4: {product_id}")
            else:
                debug_info.append("Parent card NOT found in BS4!")
            
            # Теперь ищем цену через Selenium по уникальному ID товара
            # Это самый надежный способ, так как цены загружаются динамически
            if product_id:
                try:
                    from selenium.webdriver.common.by import By
                    from selenium.webdriver.support.ui import WebDriverWait
                    from selenium.webdriver.support import expected_conditions as EC
                    
                    # Находим карточку товара по уникальному ID
                    try:
                        # Ищем карточку товара по data-product или data-entity
                        product_card = driver.find_element(By.CSS_SELECTOR, f'div[data-product="{product_id}"], div[data-entity="{product_id}"]')
                        debug_info.append("Product card found via Selenium by ID")
                        
                        # Ищем цену внутри карточки товара
                        try:
                            # Ждем появления элемента с ценой (максимум 5 секунд)
                            price_elem = WebDriverWait(product_card, 5).until(
                                EC.presence_of_element_located((By.CSS_SELECTOR, ".product-buy__price"))
                            )
                            price_text = price_elem.text.strip()
                            debug_info.append(f"Selenium price text: '{price_text}'")
                            
                            if price_text:
                                price_clean = price_text.replace(' ', '').replace('\xa0', '').replace('\u2009', '')
                                if price_clean:
                                    # Удаляем последний символ если это не цифра (обычно ₽)
                                    price_clean = price_clean[:-1] if price_clean[-1] not in '0123456789' else price_clean
                                    if price_clean and len(price_clean) >= 4:
                                        price = int(price_clean)
                                        debug_info.append(f"Selenium price parsed: {price}")
                        except:
                            # Если не нашли через ожидание, пробуем найти напрямую
                            try:
                                price_elems = product_card.find_elements(By.CSS_SELECTOR, ".product-buy__price")
                                if price_elems:
                                    price_text = price_elems[0].text.strip()
                                    debug_info.append(f"Selenium direct price text: '{price_text}'")
                                    if price_text:
                                        price_clean = price_text.replace(' ', '').replace('\xa0', '').replace('\u2009', '')
                                        if price_clean:
                                            price_clean = price_clean[:-1] if price_clean[-1] not in '0123456789' else price_clean
                                            if price_clean and len(price_clean) >= 4:
                                                price = int(price_clean)
                                                debug_info.append(f"Selenium direct price parsed: {price}")
                            except Exception as e:
                                debug_info.append(f"Selenium price search error: {e}")
                    except Exception as e:
                        debug_info.append(f"Product card search by ID error: {e}")
                except Exception as e:
                    debug_info.append(f"Selenium outer error: {e}")
            
            # Если не нашли через Selenium, пробуем через BeautifulSoup
            if price is None:
                if not parent_card:
                    debug_info.append("Parent card NOT found in BS4!")
                else:
                    debug_info.append(f"Parent card found: {parent_card.get('class', [])[:2] if parent_card.get('class') else 'no class'}")
            
            # Если не нашли через Selenium, ищем в HTML
            if price is None:
                debug_info.append("Trying HTML parsing...")
                
                # Если parent_card не найден, ищем цену относительно name_link
                search_root = parent_card if parent_card else name_link
                
                # Вариант 1: Ищем по точному классу product-buy__price (как в DNS_parser.py)
                price_elem = search_root.find('div', class_="product-buy__price")
                debug_info.append(f"Variant 1 (exact class): {price_elem is not None}")
                
                # Если не нашли, ищем в родительских элементах
                if not price_elem:
                    # Ищем вверх по дереву
                    current = name_link
                    for _ in range(5):  # Максимум 5 уровней вверх
                        current = current.find_parent()
                        if not current:
                            break
                        price_elem = current.find('div', class_="product-buy__price")
                        if price_elem:
                            debug_info.append(f"Found price going up {_+1} levels")
                            break
                
                # Вариант 2: Если не нашли, ищем внутри блока product-buy (span)
                if not price_elem:
                    product_buy = search_root.find('span', class_="product-buy")
                    if product_buy:
                        # Ищем внутри product-buy
                        price_elem = product_buy.find('div', class_="product-buy__price")
                        # Или ищем любую цену внутри product-buy
                        if not price_elem:
                            price_elem = product_buy.find('div', class_=lambda x: x and 'price' in str(x).lower())
                    debug_info.append(f"Variant 2 (inside product-buy): {price_elem is not None}")
                
                # Вариант 3: Ищем по частичному совпадению класса
                if not price_elem:
                    price_elem = search_root.find('div', class_=lambda x: x and 'product-buy__price' in str(x).lower())
                    debug_info.append(f"Variant 3 (partial class): {price_elem is not None}")
                
                # Вариант 4: Ищем по тексту содержащему ₽
                if not price_elem:
                    price_containers = search_root.find_all(['div', 'span'])
                    debug_info.append(f"Variant 4: checking {len(price_containers)} containers")
                    for container in price_containers:
                        text = container.get_text(strip=True)
                        if '₽' in text and re.search(r'\d{4,}', text):
                            price_elem = container
                            debug_info.append(f"Variant 4 found: '{text[:50]}'")
                            break
                
                # Вариант 5: Ищем через Selenium по всей странице (последняя попытка)
                if not price_elem:
                    try:
                        from selenium.webdriver.common.by import By
                        # Ищем все элементы с ценами на странице
                        all_prices = driver.find_elements(By.CSS_SELECTOR, ".product-buy__price")
                        debug_info.append(f"Variant 5 (Selenium all prices): found {len(all_prices)}")
                        # Пробуем найти цену рядом с нашей ссылкой
                        if all_prices:
                            # Находим элемент ссылки через Selenium
                            try:
                                link_elem = driver.find_element(By.XPATH, f"//a[contains(@href, '{href}')]")
                                # Ищем ближайший элемент с ценой
                                for price_elem_sel in all_prices:
                                    # Проверяем, что цена находится в том же контейнере
                                    try:
                                        price_text = price_elem_sel.text.strip()
                                        if price_text and '₽' in price_text:
                                            # Проверяем, что это цена для нашего товара
                                            parent_elem = price_elem_sel.find_element(By.XPATH, "./ancestor::div[contains(@class, 'catalog-product')]")
                                            link_in_parent = parent_elem.find_elements(By.XPATH, f".//a[contains(@href, '{href}')]")
                                            if link_in_parent:
                                                price_text = price_elem_sel.text.strip()
                                                price_clean = price_text.replace(' ', '').replace('\xa0', '').replace('\u2009', '')
                                                if price_clean:
                                                    price_clean = price_clean[:-1] if price_clean[-1] not in '0123456789' else price_clean
                                                    price = int(price_clean)
                                                    debug_info.append(f"Variant 5 price: {price}")
                                                    break
                                    except:
                                        continue
                            except:
                                pass
                    except:
                        pass
                
                if price_elem:
                    price_text = price_elem.get_text(strip=True)
                    debug_info.append(f"Price text found: '{price_text}'")
                    # Используем тот же метод, что в DNS_parser.py: убираем пробелы и последний символ
                    try:
                        # Убираем пробелы и удаляем последний символ (₽)
                        price_clean = price_text.replace(' ', '').replace('\xa0', '').replace('\u2009', '')
                        debug_info.append(f"After cleaning: '{price_clean}'")
                        if price_clean:
                            # Удаляем последний символ (₽) как в оригинале
                            price_clean = price_clean[:-1] if price_clean[-1] not in '0123456789' else price_clean
                            debug_info.append(f"After removing last char: '{price_clean}'")
                            price = int(price_clean)
                            debug_info.append(f"Final price: {price}")
                    except (ValueError, IndexError) as e:
                        debug_info.append(f"Parse error: {e}")
                        # Если не получилось, пробуем через регулярное выражение
                        price_match = re.search(r'(\d+)', price_text.replace(' ', '').replace('\xa0', '').replace('\u2009', ''))
                        if price_match:
                            try:
                                price = int(price_match.group(1))
                                debug_info.append(f"Regex price: {price}")
                            except:
                                price = None
                else:
                    debug_info.append("No price element found in HTML")
            
            # Если цена все еще не найдена, ищем во всей карточке по регулярному выражению
            if price is None:
                debug_info.append("Trying regex search in all text...")
                search_root = parent_card if parent_card else name_link
                all_text = search_root.get_text() if search_root else ""
                # Ищем паттерн: цифры, пробелы, символ ₽
                price_matches = re.findall(r'(\d[\d\s]{3,})\s*₽', all_text)
                debug_info.append(f"Regex found {len(price_matches)} matches")
                if price_matches:
                    for price_match in price_matches:
                        price_str = price_match.replace(' ', '').replace('\xa0', '').replace('\u2009', '')
                        if price_str and len(price_str) >= 4:
                            try:
                                price = int(price_str)
                                debug_info.append(f"Regex price parsed: {price}")
                                break
                            except:
                                continue
            
            # Выводим отладочную информацию
            if price is None:
                print(f"    ⚠ Цена не найдена для: {clean_name[:50]}...")
                print(f"      Debug: {' | '.join(debug_info[:3])}")  # Первые 3 сообщения
            else:
                print(f"    ✓ Цена найдена: {price} ₽")
            
            # Сохраняем данные
            result['laptop_names'].append(clean_name)
            result['laptop_links'].append(full_url)
            result['laptop_prices'].append(price)
        
        # Убеждаемся, что все списки одинаковой длины
        max_len = max(len(result['laptop_names']), len(result['laptop_prices']), len(result['laptop_links']))
        
        # Дополняем недостающие элементы (на всякий случай)
        while len(result['laptop_names']) < max_len:
            result['laptop_names'].append('')
        while len(result['laptop_prices']) < max_len:
            result['laptop_prices'].append(None)
        while len(result['laptop_links']) < max_len:
            result['laptop_links'].append('')
        
    except Exception as e:
        result['error'] = str(e)
    
    return result


def create_search_url(cpu_name):
    """Создает URL для поиска ноутбуков с указанным процессором"""
    query = f"{cpu_name} ноутбук"
    # Используем + вместо %20 для пробелов
    encoded_query = query.replace(' ', '+')
    url = f"https://www.dns-shop.ru/search/?q={encoded_query}&stock=now-today-tomorrow-later"
    return url


def read_cpus_from_csv(csv_file):
    """Читает список процессоров из CSV файла"""
    cpus = []
    try:
        with open(csv_file, 'r', encoding='utf-8-sig') as f:
            reader = csv.DictReader(f)
            for row in reader:
                cpu_name = row.get('Название', '').strip()
                if cpu_name:
                    cpus.append(cpu_name)
    except Exception as e:
        print(f"Ошибка при чтении файла {csv_file}: {e}")
    return cpus


def read_links_from_csv(csv_file):
    """Читает готовые ссылки из CSV файла"""
    data = []
    try:
        with open(csv_file, 'r', encoding='utf-8-sig') as f:
            reader = csv.DictReader(f)
            for row in reader:
                cpu = row.get('Процессор', '').strip()
                dns_link = row.get('DNS_SHOP_ссылка', '').strip()
                if cpu and dns_link:
                    data.append({'cpu': cpu, 'url': dns_link})
    except Exception as e:
        print(f"Ошибка при чтении файла {csv_file}: {e}")
    return data


def save_to_csv(results, output_file):
    """Сохраняет результаты в CSV файл (каждый ноутбук в отдельной строке)"""
    try:
        with open(output_file, 'w', newline='', encoding='utf-8-sig') as f:
            fieldnames = [
                'Процессор',
                'DNS_SHOP_ссылка_поиска',
                'Количество_товаров',
                'Название_ноутбука',
                'Цена',
                'Ссылка_на_товар',
                'Ошибка'
            ]
            writer = csv.DictWriter(f, fieldnames=fieldnames)
            writer.writeheader()
            
            for result in results:
                cpu = result['cpu']
                search_url = result['url']
                products_count = result['products_count'] or ''
                error = result.get('error', '')
                
                laptop_names = result.get('laptop_names', [])
                laptop_prices = result.get('laptop_prices', [])
                laptop_links = result.get('laptop_links', [])
                
                # Если есть ноутбуки, создаем строку для каждого
                if laptop_names:
                    max_len = max(len(laptop_names), len(laptop_prices), len(laptop_links))
                    for i in range(max_len):
                        writer.writerow({
                            'Процессор': cpu if i == 0 else '',  # Процессор только в первой строке
                            'DNS_SHOP_ссылка_поиска': search_url if i == 0 else '',
                            'Количество_товаров': products_count if i == 0 else '',
                            'Название_ноутбука': laptop_names[i] if i < len(laptop_names) else '',
                            'Цена': f"{laptop_prices[i]:,} ₽".replace(',', ' ') if i < len(laptop_prices) and laptop_prices[i] is not None else 'N/A',
                            'Ссылка_на_товар': laptop_links[i] if i < len(laptop_links) else '',
                            'Ошибка': error if i == 0 else ''
                        })
                else:
                    # Если ноутбуков нет, все равно записываем строку с информацией о процессоре
                    writer.writerow({
                        'Процессор': cpu,
                        'DNS_SHOP_ссылка_поиска': search_url,
                        'Количество_товаров': products_count,
                        'Название_ноутбука': '',
                        'Цена': '',
                        'Ссылка_на_товар': '',
                        'Ошибка': error
                    })
        print(f"✓ Результаты сохранены в {output_file}")
    except Exception as e:
        print(f"✗ Ошибка при сохранении CSV: {e}")


def save_to_excel(results, output_file):
    """Сохраняет результаты в Excel файл (каждый ноутбук в отдельной строке)"""
    try:
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Ноутбуки по процессорам"
        
        # Заголовки
        headers = [
            "Процессор",
            "DNS_SHOP ссылка поиска",
            "Количество товаров",
            "Название ноутбука",
            "Цена",
            "Ссылка на товар",
            "Ошибка"
        ]
        
        # Стили
        side = Side(border_style='thin')
        border = Border(left=side, right=side, top=side, bottom=side)
        header_font = Font(bold=True)
        alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
        center_alignment = Alignment(horizontal='center', vertical='center')
        
        # Записываем заголовки
        for col, header in enumerate(headers, 1):
            cell = sheet.cell(row=1, column=col, value=header)
            cell.font = header_font
            cell.border = border
            cell.alignment = center_alignment
        
        # Записываем данные (каждый ноутбук в отдельной строке)
        row_idx = 2
        for result in results:
            cpu = result['cpu']
            search_url = result['url']
            products_count = result['products_count'] or ''
            error = result.get('error', '')
            
            laptop_names = result.get('laptop_names', [])
            laptop_prices = result.get('laptop_prices', [])
            laptop_links = result.get('laptop_links', [])
            
            # Если есть ноутбуки, создаем строку для каждого
            if laptop_names:
                max_len = max(len(laptop_names), len(laptop_prices), len(laptop_links))
                for i in range(max_len):
                    # Процессор и ссылка поиска только в первой строке группы
                    if i == 0:
                        sheet.cell(row=row_idx, column=1, value=cpu).alignment = alignment
                        sheet.cell(row=row_idx, column=2, value=search_url).alignment = alignment
                        sheet.cell(row=row_idx, column=3, value=products_count).alignment = center_alignment
                        sheet.cell(row=row_idx, column=7, value=error).alignment = alignment
                    else:
                        # Пустые ячейки для группировки
                        sheet.cell(row=row_idx, column=1, value='').alignment = alignment
                        sheet.cell(row=row_idx, column=2, value='').alignment = alignment
                        sheet.cell(row=row_idx, column=3, value='').alignment = center_alignment
                        sheet.cell(row=row_idx, column=7, value='').alignment = alignment
                    
                    # Название ноутбука
                    name = laptop_names[i] if i < len(laptop_names) else ''
                    sheet.cell(row=row_idx, column=4, value=name).alignment = alignment
                    
                    # Цена (форматированная)
                    if i < len(laptop_prices) and laptop_prices[i] is not None:
                        price_str = f"{laptop_prices[i]:,} ₽".replace(',', ' ')
                        sheet.cell(row=row_idx, column=5, value=price_str).alignment = center_alignment
                    else:
                        sheet.cell(row=row_idx, column=5, value='N/A').alignment = center_alignment
                    
                    # Ссылка на товар
                    link = laptop_links[i] if i < len(laptop_links) else ''
                    sheet.cell(row=row_idx, column=6, value=link).alignment = alignment
                    
                    # Применяем границы
                    for col in range(1, 8):
                        sheet.cell(row=row_idx, column=col).border = border
                    
                    row_idx += 1
            else:
                # Если ноутбуков нет, записываем строку с информацией о процессоре
                sheet.cell(row=row_idx, column=1, value=cpu).alignment = alignment
                sheet.cell(row=row_idx, column=2, value=search_url).alignment = alignment
                sheet.cell(row=row_idx, column=3, value=products_count).alignment = center_alignment
                sheet.cell(row=row_idx, column=4, value='').alignment = alignment
                sheet.cell(row=row_idx, column=5, value='').alignment = center_alignment
                sheet.cell(row=row_idx, column=6, value='').alignment = alignment
                sheet.cell(row=row_idx, column=7, value=error).alignment = alignment
                
                # Применяем границы
                for col in range(1, 8):
                    sheet.cell(row=row_idx, column=col).border = border
                
                row_idx += 1
        
        # Настраиваем ширину колонок
        sheet.column_dimensions['A'].width = 35  # Процессор
        sheet.column_dimensions['B'].width = 70  # Ссылка поиска
        sheet.column_dimensions['C'].width = 18  # Количество товаров
        sheet.column_dimensions['D'].width = 60  # Название ноутбука
        sheet.column_dimensions['E'].width = 15  # Цена
        sheet.column_dimensions['F'].width = 70  # Ссылка на товар
        sheet.column_dimensions['G'].width = 30  # Ошибка
        
        # Сохраняем файл
        timestamp = datetime.now().strftime('%d.%m.%y %H-%M-%S')
        filename = f"{output_file} {timestamp}.xlsx"
        workbook.save(filename)
        print(f"✓ Результаты сохранены в {filename}")
    except Exception as e:
        print(f"✗ Ошибка при сохранении Excel: {e}")


def main():
    print("=" * 70)
    print("ПАРСИНГ НОУТБУКОВ ПО ПРОЦЕССОРАМ (DNS-Shop)")
    print("=" * 70)
    
    # Выбор режима работы
    print("\nВыберите режим:")
    print("1. Использовать готовые ссылки из laptops_search_links.csv")
    print("2. Создать ссылки из cpu_rating_laptop.csv")
    
    choice = input("\nВаш выбор (1/2): ").strip()
    
    if choice == '1':
        input_file = 'laptops_search_links.csv'
        data = read_links_from_csv(input_file)
        if not data:
            print(f"✗ Не удалось прочитать данные из {input_file}")
            return
        print(f"✓ Загружено {len(data)} ссылок из {input_file}")
    elif choice == '2':
        input_file = 'cpu_rating_laptop.csv'
        cpus = read_cpus_from_csv(input_file)
        if not cpus:
            print(f"✗ Не удалось прочитать процессоры из {input_file}")
            return
        print(f"✓ Загружено {len(cpus)} процессоров из {input_file}")
        data = [{'cpu': cpu, 'url': create_search_url(cpu)} for cpu in cpus]
    else:
        print("Неверный выбор")
        return
    
    # Ограничение количества для теста
    test_limit = input("\nОбработать все? (y/n, по умолчанию n): ").strip().lower()
    if test_limit != 'y':
        limit = input("Сколько обработать? (например, 10): ").strip()
        try:
            limit = int(limit) if limit else 10
            data = data[:limit]
            print(f"⚠ Обработка ограничена {limit} записями")
        except:
            print("⚠ Неверное значение, обрабатываю первые 10")
            data = data[:10]
    
    print(f"\nНачинаю парсинг {len(data)} записей...")
    print("=" * 70)
    
    # Инициализация браузера
    driver = uc.Chrome()
    results = []
    
    try:
        for idx, item in enumerate(tqdm(data, ncols=70, unit='процессоров', 
                                        colour='blue', file=sys.stdout), 1):
            cpu = item['cpu']
            url = item['url']
            
            print(f"\n[{idx}/{len(data)}] {cpu[:50]}...")
            
            # Парсим страницу результатов поиска
            parse_result = parse_search_results_page(driver, url)
            
            # Сохраняем результат
            result = {
                'cpu': cpu,
                'url': url,
                'products_count': parse_result['products_count'],
                'laptop_names': parse_result['laptop_names'],
                'laptop_prices': parse_result['laptop_prices'],
                'laptop_links': parse_result['laptop_links'],
                'error': parse_result.get('error')
            }
            results.append(result)
            
            # Выводим краткую информацию
            if parse_result['products_count']:
                print(f"  ✓ Товаров: {parse_result['products_count']}, "
                      f"Ноутбуков: {len(parse_result['laptop_names'])}")
            else:
                print(f"  ✗ Не удалось получить данные")
                if parse_result.get('error'):
                    print(f"    Ошибка: {parse_result['error']}")
            
            # Задержка между запросами
            if idx < len(data):
                delay = randint(5, 10)
                pause(delay)
    
    finally:
        driver.quit()
        print("\n" + "=" * 70)
        print("Парсинг завершен")
        print("=" * 70)
    
    # Сохранение результатов
    if results:
        timestamp = datetime.now().strftime('%d.%m.%y %H-%M-%S')
        
        # Сохраняем в CSV
        csv_file = f"laptops_parsed_results_{timestamp.replace(' ', '_').replace(':', '-')}.csv"
        save_to_csv(results, csv_file)
        
        # Сохраняем в Excel
        excel_file = "laptops_parsed_results"
        save_to_excel(results, excel_file)
        
        print(f"\n✓ Обработано: {len(results)} записей")
        print(f"✓ Успешно: {sum(1 for r in results if r['products_count'])} записей")
        print(f"✓ С ошибками: {sum(1 for r in results if r.get('error'))} записей")
    else:
        print("\n✗ Результаты не найдены")


if __name__ == '__main__':
    main()
    print('=' * 70)
    print('Все готово!')

