import requests
import config  # твои headers, url и params
import pandas as pd
import base64
import json

# --- создаём сессию ---
session = requests.Session()
session.headers.update(config.headers)

# --- запрос к API ---
res = session.get(config.url, params=config.q)
if res.status_code != 200:
    print("Ошибка запроса:", res.status_code)
    exit()

data = res.json()
if 'products' not in data:
    print("Нет ключа 'products' в ответе")
    exit()

products = data['products']
products_res = []

for product in products:
    # Ссылки на товар и селлера
    product_link = f"https://www.wildberries.ru/catalog/{product['id']}/detail.aspx"
    seller_link = f"https://www.wildberries.ru/seller/{product.get('supplierId', '')}"

    # Размеры, остатки, цены
    sizes = []
    quantities = []
    prices = []
    for s in product.get('sizes', []):
        sizes.append(s.get('name', ""))
        quantities.append(s.get('totalQuantity', 0))
        prices.append(s.get('price', {}).get('product', 0) / 100)  # в рублях

    # Картинки: декодируем payload для реальных ссылок
    pics = []
    for s in product.get('sizes', []):
        payload = s.get('payload')
        if payload:
            try:
                # payload в Base64
                decoded = base64.b64decode(payload + '===').decode('utf-8', errors='ignore')
                decoded_json = json.loads(decoded[1:decoded.find('}') + 1])
                # URL картинок формируем через img id
                for img_id in decoded_json.get('i', []):
                    pics.append(
                        f"https://basket-01.wb.ru/vol{img_id['v']}/part{img_id['p']}/images/{img_id['id']}_1.jpg")
            except Exception:
                continue

    # Характеристики
    attributes = {attr.get('name'): attr.get('value') for attr in product.get('attributes', [])}

    # Формируем словарь
    d = {
        "Ссылка на товар": product_link,
        "Артикул": product['id'],
        "Название": product.get('name', ""),
        "Цена (по размерам)": ", ".join([str(p) for p in prices]),
        "Описание": attributes.get('Описание', ""),
        "Ссылки на изображения": ", ".join(pics),
        "Все характеристики": json.dumps(attributes, ensure_ascii=False),
        "Название селлера": product.get('supplier', ""),
        "Ссылка на селлера": seller_link,
        "Размеры": ", ".join(sizes),
        "Остатки": ", ".join([str(q) for q in quantities]),
        "Рейтинг": product.get('rating', 0),
        "Количество отзывов": product.get('feedbacks', 0)
    }
    products_res.append(d)

# --- сохраняем полный каталог ---
df_all = pd.DataFrame(products_res)
df_all.to_excel("wb_full_catalog.xlsx", index=False)


# --- фильтруем для второго XLSX ---
def min_price(prices_str):
    try:
        return min([float(p) for p in prices_str.split(',') if p])
    except:
        return 0


df_filtered = df_all[
    (df_all["Рейтинг"] >= 4.5) &
    (df_all["Цена (по размерам)"].apply(min_price) <= 10000) &
    (df_all["Все характеристики"].str.contains("Россия"))
    ]

df_filtered.to_excel("wb_filtered_catalog.xlsx", index=False)

print("Готово! Сохранены файлы wb_full_catalog.xlsx и wb_filtered_catalog.xlsx")
