from operator import index
from pprint import pprint
import openpyxl
import Name_proj
from openpyxl.styles import PatternFill
# yelow_fill = PatternFill(start_color="E0F23E", end_color="E0F23E", fill_type="solid")
# MO = "D:/svn/черноморка/новые точки тн4/листих/MO_tu2_24-10.xlsx"

bd_mo = openpyxl.open(Name_proj.MO)

zdv_list = bd_mo["ZDV"]
para_list = bd_mo["PARA"]

# zdv_start = 3
# zdv_fin = 177
new_zdv_coll = None
old_zdv_coll = None

# para_start = 3
# para_fin = 63
para_name_coll = None
sksv = None
sksv_num = 0


l = []
num_l = set()
error = {}


for coll in range(1, para_list.max_column + 1):
    cells = para_list.cell(row=2, column=coll).value
    if cells == "PARA_val":
        print("PARA_val", coll)
        para_name_coll = coll
    elif cells == "SKSV_id":
        sksv = coll


for col in range(1, zdv_list.max_column + 1):
    cell_value = zdv_list.cell(row=2, column=col).value
    if cell_value == "ZDV_dp":
        print("ZDV_dp", col)
        old_zdv_coll = col
    elif cell_value == "ZDV_dp_new":
        print("ZDV_dp_new", col)
        new_zdv_coll = col


for a in range(3, para_list.max_row + 1):
    if para_list.cell(a, sksv).value != None:
        sksv_num += 1
        continue
    str = para_list.cell(row=a, column=para_name_coll).value #para_list[a][para_name_coll].value
    l.append(str.split(";"))

for roww in range(len(l)):
    for item in range(len(l[roww])):
        l[roww][item] = l[roww][item].split(".")

pprint(l)

for i in range(3, zdv_list.max_row + 1):
    if zdv_list.cell(row=i, column=new_zdv_coll).value == None:
        continue
    else:
        new_name = zdv_list.cell(row=i, column=new_zdv_coll).value#zdv_list[i][new_zdv_coll].value
        old_name = zdv_list.cell(row=i, column=old_zdv_coll).value#zdv_list[i][old_zdv_coll].value

        for qq in range(3, zdv_list.max_row + 1):
            if new_name == zdv_list.cell(qq, old_zdv_coll).value:
                error[new_name] = new_name + "11tt"
                new_name = new_name + "11tt"

    for roww in range(len(l)):

        for item in range(len(l[roww])):
            if l[roww][item][2] == "Value":
                continue
            else:
                if l[roww][item][0] == old_name:
                    l[roww][item][0] = new_name
                    num_l.add(roww)


if len(error) > 0:
    for ww, kk in error.items():
        for one_lavel in l:
            for two_lavel in one_lavel:
                if kk == two_lavel[0]:
                    l[l.index(one_lavel)][one_lavel.index(two_lavel)][0] = ww
                    num_l.add(l.index(one_lavel))
                    print(new_name)

for roww in range(len(l)):
    for item in range(len(l[roww])):
        l[roww][item] = ".".join(l[roww][item])
    l[roww] = ";".join(l[roww])

for a in range(3, para_list.max_row + 1):
    para_list.cell(row=a, column=para_name_coll).value = l[a-(3+sksv_num)]
    if a - 3 in num_l:
        para_list.cell(row=a, column=para_name_coll).fill = Name_proj.yelow_fill
pprint(l)
print(num_l)


bd_mo.save(Name_proj.MO)


