import os
import requests
import openpyxl
from shapely.geometry import Point
from shapely.geometry.polygon import Polygon
from bs4 import BeautifulSoup

# API ключ берётся из переменной окружения
# Перед запуском выполни: set YANDEX_API_KEY=твой_ключ (Windows)
# или: export YANDEX_API_KEY=твой_ключ (Linux/Mac)
YANDEX_API_KEY = os.environ.get("YANDEX_API_KEY", "")


def read_kml(kml_file):
    """Чтение KML и создание полигонов для районов."""
    with open(kml_file, 'r', encoding='UTF-8') as file:
        kml_content = file.read()
    soup = BeautifulSoup(kml_content, 'lxml-xml')
    placemarks = soup.find_all('Placemark')
    areas = {}
    for placemark in placemarks:
        name = placemark.find('name').text.strip() if placemark.find('name') else "Без названия"
        coordinates = placemark.find('coordinates')
        if coordinates:
            coords = coordinates.text.strip().split()
            polygon = []
            for coord in coords:
                lon, lat, *_ = coord.split(',')
                polygon.append((float(lon), float(lat)))
            if len(polygon) >= 4:
                areas[name] = {'polygon': Polygon(polygon)}
    return areas


def get_address_from_coords(lat, lon):
    """Запрос к API Яндекс.Карт для получения компонентов адреса."""
    try:
        lat = float(lat)
        lon = float(lon)
    except (ValueError, TypeError):
        print(f"Некорректные координаты: {lat}, {lon}")
        return []

    url = "https://geocode-maps.yandex.ru/1.x/"
    params = {
        "apikey": YANDEX_API_KEY,
        "geocode": f"{lon},{lat}",
        "format": "json",
        "lang": "ru_RU"
    }
    response = requests.get(url, params=params)
    if response.status_code == 200:
        try:
            geo_object = response.json()["response"]["GeoObjectCollection"]["featureMember"][0]["GeoObject"]
            meta_data = geo_object["metaDataProperty"]["GeocoderMetaData"]["Address"]
            return meta_data.get("Components", [])
        except (IndexError, KeyError):
            return []
    else:
        print(f"Ошибка API: {response.status_code}")
        return []


def parse_address_components(components):
    """Парсинг компонентов адреса по типам."""
    result = {
        "region": "",
        "district": "",
        "locality": "",
        "village": ""
    }
    for component in components:
        kind = component.get("kind")
        name = component.get("name")
        if kind == "province":
            result["region"] = name
        elif kind == "area":
            result["district"] = name
        elif kind == "locality":
            result["locality"] = name
        elif kind == "settlement":
            result["village"] = name
    return result


def write_to_excel(input_excel_file, kml_file):
    """Основная функция: читает Excel, геокодирует координаты, записывает адреса."""
    areas = read_kml(kml_file)
    wb = openpyxl.load_workbook(input_excel_file)
    ws = wb.active

    # Добавляем заголовки если их нет
    headers = {4: "Регион", 5: "Район", 6: "Поселение/Город", 7: "Населённый пункт", 11: "Полный адрес"}
    for col, title in headers.items():
        if ws.cell(row=1, column=col).value != title:
            ws.cell(row=1, column=col, value=title)

    total_rows = ws.max_row
    print(f"Всего строк для обработки: {total_rows - 1}")

    for row in range(2, total_rows + 1):
        lat = ws.cell(row=row, column=1).value
        lon = ws.cell(row=row, column=2).value

        if not lat or not lon:
            print(f"Строка {row}: координаты отсутствуют, пропускаем")
            continue

        print(f"Обработка строки {row}/{total_rows}...")
        components = get_address_from_coords(lat, lon)
        address_data = parse_address_components(components)

        # Определяем район через KML-полигоны
        point = Point(float(lon), float(lat))
        district_name = "Не найдено"
        for area_name, area_data in areas.items():
            if area_data['polygon'].contains(point):
                district_name = area_name
                break

        locality = address_data["locality"]
        village = address_data["village"]

        if 'Санкт-Петербург' in address_data["region"]:
            if locality and locality not in ["Санкт-Петербург", "Колпино", "Мурино"]:
                ws.cell(row=row, column=6, value="")
                ws.cell(row=row, column=7, value=village if village else locality)
            else:
                ws.cell(row=row, column=6, value="Санкт-Петербург" if locality == "Санкт-Петербург" else locality)
                ws.cell(row=row, column=7, value="")
            full_address = f"{address_data['district']}, {locality}, {village}".strip(", ")
            ws.cell(row=row, column=11, value=full_address)

        elif 'Ленинградская область' in address_data["region"]:
            if 'поселение' in address_data["district"].lower():
                ws.cell(row=row, column=6, value=f"{address_data['district']} поселение")
            else:
                ws.cell(row=row, column=6, value="")
            ws.cell(row=row, column=7, value=village if village else locality)
            full_address = f"{address_data['district']}, {locality}, {village}".strip(", ")
            ws.cell(row=row, column=11, value=full_address)

        ws.cell(row=row, column=4, value=address_data["region"])
        ws.cell(row=row, column=5, value=district_name)

    wb.save(input_excel_file)
    print(f"\nГотово! Данные записаны в {input_excel_file}")


if __name__ == "__main__":
    kml_file = "округа.kml"          # путь к KML-файлу
    input_excel_file = "адреса.xlsx"  # путь к Excel-файлу
    write_to_excel(input_excel_file, kml_file)
