from operator import index
from pprint import pprint
import openpyxl
import Name_proj
from openpyxl.styles import PatternFill
# yelow_fill = PatternFill(start_color="E0F23E", end_color="E0F23E", fill_type="solid")
# IO = "D:/svn/черноморка/новые точки тн4/тихнов/IO_tu1_14.10.xlsx"
# MO = "D:/svn/черноморка/новые точки тн4/тихнов/MO_tu1_08.10_точки_под_замену.xlsx"

io = openpyxl.open(Name_proj.IO)
mo = openpyxl.open(Name_proj.MO)

objects = io["objects"]
zdv_list = mo["ZDV"]

# zdv_start = 3
# zdv_fin = 103
new_zdv_coll = None
old_zdv_coll = None

# obj_start = 2
# obj_fin = 884
obj_name = None
obj_type = None

error = {}



for col in range(1, zdv_list.max_column + 1):
    cell_value = zdv_list.cell(row=2, column=col).value
    if cell_value == "ZDV_dp":
        print("ZDV_dp", col)
        old_zdv_coll = col
    elif cell_value == "ZDV_dp_new":
        print("ZDV_dp_new", col)
        new_zdv_coll = col


for col in range(1, objects.max_column + 1):
    cell_value = objects.cell(row=1, column=col).value
    if cell_value == "name":
        obj_name = col
    elif cell_value == "type":
        obj_type = col



for i in range(3, zdv_list.max_row + 1):
    if zdv_list.cell(i, new_zdv_coll).value == None:
        continue
    else:
        new_name = zdv_list.cell(i, new_zdv_coll).value
        old_name = zdv_list.cell(i, old_zdv_coll).value

        for qq in range(3, zdv_list.max_row + 1):
            if new_name == zdv_list.cell(qq, old_zdv_coll).value:
                error[new_name] = new_name + "11tt"
                new_name = new_name + "11tt"

        for a in range(2, objects.max_row + 1):
            if objects.cell(a, obj_type).value != "ZDV":
                continue
            else:
                if objects.cell(a, obj_name).value == old_name:
                    objects.cell(a, obj_name).value = new_name
                    objects.cell(a, obj_name).fill = Name_proj.yelow_fill
                    print(new_name, a)
if len(error) > 0:
    for ww, kk in error.items():
        for a in range(2, objects.max_row + 1):
            if objects.cell(a, obj_type).value != "ZDV":
                continue
            else:
                if objects.cell(a, obj_name).value == kk:
                    objects.cell(a, obj_name).value = ww
                    objects.cell(a, obj_name).fill = Name_proj.yelow_fill
                    print(ww, a)

io.save(Name_proj.IO)