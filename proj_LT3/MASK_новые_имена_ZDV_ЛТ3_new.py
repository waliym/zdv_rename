from operator import index
from pprint import pprint
import openpyxl
import Name_proj
from openpyxl.styles import PatternFill
# yelow_fill = PatternFill(start_color="E0F23E", end_color="E0F23E", fill_type="solid")
# MASK= "D:/svn/черноморка/новые точки тн4/листих/mask_listih_23-10.xlsx"
# MO = "D:/svn/черноморка/новые точки тн4/листих/MO_tu2_22-10_замена.xlsx"
mask = openpyxl.open(Name_proj.MASK)
mo = openpyxl.open(Name_proj.MO)

address = mask["adress"]
zdv = mo["ZDV"]

# zdv_start = 3
# zdv_fin = 177
zdv_old_name_coll = None
zdv_new_name_coll = None

# mask_start = 2
# mask_fin = 682
mask_name_coll = 1

error = {}


for col in range(1, zdv.max_column + 1):
    cells = zdv.cell(2, col).value
    if cells == "ZDV_dp":
        zdv_old_name_coll = col
    elif cells == "ZDV_dp_new":
        zdv_new_name_coll = col


for i in range(3, zdv.max_row + 1):
    if zdv.cell(i, zdv_new_name_coll).value == None:
        continue
    else:
        new_name = zdv.cell(i, zdv_new_name_coll).value
        old_name = zdv.cell(i, zdv_old_name_coll).value

        for qq in range(3, zdv.max_row + 1):
            if new_name == zdv.cell(qq, zdv_old_name_coll).value:
                error[new_name] = new_name + "11tt"
                new_name = new_name + "11tt"

        for a in range(1, address.max_row + 1):
            if address.cell(a, mask_name_coll).value == None or address.cell(a, mask_name_coll).value == "":
                continue
            if a == 137 :
                pass
            mask_name_list = address.cell(a, mask_name_coll).value.split(".")
            if mask_name_list[0] == old_name:
                print(address.cell(a, mask_name_coll).value, a)
                mask_name_list[0] = new_name
                address.cell(a, mask_name_coll).value = ".".join(mask_name_list)
                address.cell(a, mask_name_coll).fill = Name_proj.yelow_fill

if len(error) > 0:
    for ww, kk in error.items():
        for a in range(1, address.max_row + 1):
            if address.cell(a, mask_name_coll).value == None or address.cell(a, mask_name_coll).value == "":
                continue
            mask_name_list = address.cell(a, mask_name_coll).value.split(".")
            if mask_name_list[0] == kk:
                # print(address.cell(a, mask_name_coll).value, a)
                mask_name_list[0] = ww
                address.cell(a, mask_name_coll).value = ".".join(mask_name_list)
                address.cell(a, mask_name_coll).fill = Name_proj.yelow_fill
                print(ww, a)

mask.save(Name_proj.MASK)
