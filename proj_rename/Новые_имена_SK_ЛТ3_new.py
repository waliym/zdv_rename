# Импортируем необходимые модули
from operator import index
from pprint import pprint
import openpyxl
from openpyxl.styles import PatternFill
import Name_proj  # Конфигурационный модуль с путями и стилями

# Открываем Excel-файл из конфигурации
bd_mo = openpyxl.open(Name_proj.MO)

# Получаем доступ к листам ZDV и SK
zdv_list = bd_mo["ZDV"]
sk_list = bd_mo["SK"]

# Инициализируем переменные для хранения номеров колонок
new_zdv_coll = None  # Номер колонки с новыми именами ZDV
old_zdv_coll = None  # Номер колонки со старыми именами ZDV
sk_name_coll = None  # Номер колонки с именами ZDV в листе SK

# Инициализируем структуры данных для обработки
l = []  # Список для хранения разобранных имен ZDV из листа SK
num_l = set()  # Множество для хранения индексов строк, где были изменения
error = {}  # Словарь для хранения конфликтов имен

# Поиск колонки "SK_zdv" в листе SK (по второй строке)
for col in range(1, sk_list.max_column + 1):
    cell_value = sk_list.cell(row=2, column=col).value
    if cell_value == "SK_zdv":
        print("sk_name", col)  # Отладочный вывод
        sk_name_coll = col  # Сохраняем номер колонки
        break  # Прекращаем поиск после нахождения

# Поиск колонок "ZDV_dp" и "ZDV_dp_new" в листе ZDV (по второй строке)
for col in range(1, zdv_list.max_column + 1):
    cell_value = zdv_list.cell(row=2, column=col).value
    if cell_value == "ZDV_dp":
        print("ZDV_dp", col)  # Отладочный вывод
        old_zdv_coll = col  # Номер колонки со старыми именами
    elif cell_value == "ZDV_dp_new":
        print("ZDV_dp_new", col)  # Отладочный вывод
        new_zdv_coll = col  # Номер колонки с новыми именами

# Считываем все значения из колонки SK_zdv, начиная с 3-й строки
for a in range(3, sk_list.max_row + 1):
    str_value = sk_list.cell(row=a, column=sk_name_coll).value
    # Разделяем значения по точке с запятой и добавляем в список
    l.append(str_value.split(";"))
    # pprint(l)  # Отладочный вывод (закомментирован)

# Основной цикл: обрабатываем каждую строку в листе ZDV (начиная с 3-й строки)
for i in range(3, zdv_list.max_row + 1):
    # Пропускаем строки, где нет нового имени
    if zdv_list.cell(row=i, column=new_zdv_coll).value == None:
        continue
    else:
        # Получаем старое и новое имена ZDV
        new_name = zdv_list.cell(row=i, column=new_zdv_coll).value
        old_name = zdv_list.cell(row=i, column=old_zdv_coll).value

        # Проверяем, не совпадает ли новое имя с каким-либо старым именем (конфликт имен)
        for qq in range(3, zdv_list.max_row + 1):
            if new_name == zdv_list.cell(qq, old_zdv_coll).value:
                error[new_name] = new_name + "11tt"  # Сохраняем конфликт в словарь
                new_name = new_name + "11tt"  # Меняем имя, добавляя суффикс

        # Заменяем старые имена на новые в списке значений SK
        for one_lavel in l:  # Перебираем строки
            for two_lavel in one_lavel:  # Перебираем имена ZDV в строке
                if old_name == two_lavel:  # Если нашли совпадение
                    # Заменяем старое имя на новое
                    l[l.index(one_lavel)][one_lavel.index(two_lavel)] = new_name
                    num_l.add(l.index(one_lavel))  # Добавляем индекс строки в множество измененных
                    print(new_name)  # Отладочный вывод
# Если были обнаружены конфликты имен
if len(error) > 0:
    # Корректируем замены: восстанавливаем оригинальные имена там, где были конфликты
    for ww, kk in error.items():  # ww - оригинальное имя, kk - имя с суффиксом
        for one_lavel in l:  # Перебираем строки
            for two_lavel in one_lavel:  # Перебираем имена ZDV в строке
                if kk == two_lavel:  # Если нашли имя с суффиксом
                    # Возвращаем оригинальное имя
                    l[l.index(one_lavel)][one_lavel.index(two_lavel)] = ww
                    num_l.add(l.index(one_lavel))  # Отмечаем строку как измененную
                    print(new_name)  # Отладочный вывод

print(num_l)  # Отладочный вывод индексов измененных строк

# Собираем обратно строки, объединяя имена ZDV через точку с запятой
for one_lavel in range(len(l)):
    l[one_lavel] = ";".join(l[one_lavel])

# Записываем обновленные значения обратно в лист SK
for i in range(3, sk_list.max_row + 1):
    sk_list.cell(row=i, column=sk_name_coll).value = l[i-3]  # Записываем новое значение
    
    # Пропускаем отладочную строку (временно закомментировано)
    if i == 43:
        pass
    
    # Если строка была изменена, подсвечиваем ячейку оранжевым цветом
    if i - 3 in num_l:
        sk_list.cell(row=i, column=sk_name_coll).fill = Name_proj.yelow_fill

# Сохраняем изменения в файл
bd_mo.save(Name_proj.MO)


