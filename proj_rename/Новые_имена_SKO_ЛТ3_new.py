from operator import index

from pprint import pprint
import openpyxl
import Name_proj
from openpyxl.styles import PatternFill
# yelow_fill = PatternFill(start_color="E0F23E", end_color="E0F23E", fill_type="solid")
# MO = "D:/svn/черноморка/новые точки тн4/листих/MO_tu2_22-10_замена.xlsx"

bd_mo = openpyxl.open(Name_proj.MO)

zdv_list = bd_mo["ZDV"]
sko_list = bd_mo["SKO"]

# zdv_start = 3
# zdv_fin = 177
new_zdv_coll = None
old_zdv_coll = None

# sko_start = 3
# sko_fin = 398
sko_name_coll = None

l = []
num_l = set()
error = {}



for col in range(1, sko_list.max_column + 1):
    cell_value = sko_list.cell(row=2, column=col).value
    if cell_value == "SK_zdv":
        print("sk_name", col)
        sko_name_coll = col
        break

for a in range(3, sko_list.max_row + 1):
    str = sko_list.cell(row=a, column=sko_name_coll).value#sko_list[a][sko_name_coll].value
    l.append(str.split(";"))


pprint(l)

for col in range(1, zdv_list.max_column + 1):
    cell_value = zdv_list.cell(row=2, column=col).value
    if cell_value == "ZDV_dp":
        print("ZDV_dp", col)
        old_zdv_coll = col
    elif cell_value == "ZDV_dp_new":
        print("ZDV_dp_new", col)
        new_zdv_coll = col

for i in range(3, zdv_list.max_row + 1):
    if zdv_list.cell(row=i, column=new_zdv_coll).value == None:
        continue
    else:
        new_name = zdv_list.cell(row=i, column=new_zdv_coll).value
        old_name = zdv_list.cell(row=i, column=old_zdv_coll).value

        for qq in range(3, zdv_list.max_row + 1):
            if new_name == zdv_list.cell(qq, old_zdv_coll).value:
                error[new_name] = new_name + "11tt"
                new_name = new_name + "11tt"

        for one_lavel in l:
            for two_lavel in one_lavel:
                if old_name == two_lavel:
                    l[l.index(one_lavel)][one_lavel.index(two_lavel)] = new_name

                    num_l.add(l.index(one_lavel))


                    print(new_name)

if len(error) > 0:
    for ww, kk in error.items():
        for one_lavel in l:
            for two_lavel in one_lavel:
                if kk == two_lavel:
                    l[l.index(one_lavel)][one_lavel.index(two_lavel)] = ww
                    num_l.add(l.index(one_lavel))
                    print(new_name)

print(num_l)

for one_lavel in range(len(l)):
    l[one_lavel] = ";".join(l[one_lavel])
for i in range(3, sko_list.max_row + 1):
    sko_list.cell(row=i, column=sko_name_coll).value = l[i-3]
    if i == 43:
        pass
    if i - 3 in num_l:
        sko_list.cell(row=i, column=sko_name_coll).fill = Name_proj.yelow_fill

bd_mo.save(Name_proj.MO)


