import openpyxl
from PIL import Image, ImageDraw, ImageFont
import os
from datetime import date

# 1. Загрузка данных
book = openpyxl.load_workbook("Учасники.xlsx")
sheet = book.active

names = []
for row in sheet.iter_rows(min_row=2, max_row=200, min_col=2, max_col=2, values_only=True):
    if row[0] is not None:
        clean_name = str(row[0]).strip()
        if clean_name:
            names.append(clean_name)

# 2. Настройки путей и шрифтов
template_path = "Сертифікат IV Всеукраїнська.jpg"
font_path1 = "cmunti.ttf"
font_path2 = "Montserrat-Regular.ttf"
output_dir = "Готові_Сертифікати"

os.makedirs(output_dir, exist_ok=True)

with Image.open(template_path) as img_temp:
    img_width, img_height = img_temp.size

# Настройки координат
text_y = int(img_height * 0.654)
font_size_name = int(img_height * 0.06)
font_size_cipher = int(img_height * 0.02)
cipher_y = int(img_height * 0.97)

font_name = ImageFont.truetype(font_path1, font_size_name)
font_cipher = ImageFont.truetype(font_path2, font_size_cipher)

# 3. Цикл генерации
for index, name in enumerate(names, start=1):
    img = Image.open(template_path)

    # ВАЖНО: Конвертируем в RGB для корректного сохранения в PDF
    if img.mode != 'RGB':
        img = img.convert('RGB')

    draw = ImageDraw.Draw(img)

    # Пишем фамилию
    bbox = draw.textbbox((0, 0), name, font=font_name)
    text_width = bbox[2] - bbox[0]
    text_x = (img_width - text_width) / 2
    draw.text((text_x, text_y), name, fill="#2b2b2b", font=font_name)

    # Формируем шифр
    cipher_text = f"№1000{index:03d}"

    # Записываем в Excel
    current_excel_row = index + 1
    sheet.cell(row=current_excel_row, column=3, value=cipher_text)
    sheet.cell(row=current_excel_row, column=4, value=date.today().strftime("%d.%m.%Y"))

    # Считаем координаты шифра
    cipher_bbox = draw.textbbox((0, 0), cipher_text, font=font_cipher)
    cipher_width = cipher_bbox[2] - cipher_bbox[0]
    center_of_signature_x = img_width * 0.935
    cipher_x = center_of_signature_x - (cipher_width / 2)

    # Пишем шифр
    draw.text((cipher_x, cipher_y), cipher_text, fill="#2b2b2b", font=font_cipher)

    # 4. СОХРАНЕНИЕ В PDF
    # Очищаем имя файла от лишних знаков
    safe_name = name.replace(" ", "_").replace("'", "").replace('"', '')
    output_filename = os.path.join(output_dir, f"Сертифікат_{safe_name}.pdf")

    # Сохраняем файл как PDF. Resolution=100.0 помогает сохранить четкость.
    img.save(output_filename, "PDF", resolution=100.0)

    print(f"Сгенерирован PDF: {safe_name} | Шифр: {cipher_text}")

# 5. Сохраняем таблицу
book.save("Учасники.xlsx")
print("\nВсе PDF-сертификаты созданы, таблица обновлена!")