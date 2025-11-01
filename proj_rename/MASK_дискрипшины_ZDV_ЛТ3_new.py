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
nps = mo["NPS"]

# zdv_start = 3
# zdv_fin = 177
zdv_old_name_coll = None
zdv_new_name_coll = None
zdv_new_discription_coll = None
zdv_nps_num_coll = None

# nps_start = 3
# nps_fin = 8
nps_num_coll = None
nps_discription_coll = None

# mask_start = 2
# mask_fin = 682
mask_name_coll = 1
mask_discription_coll = 2


for col in range(1, zdv.max_column + 1):
    cells = zdv.cell(2, col).value
    if cells == "ZDV_dp":
        zdv_old_name_coll = col
    elif cells == "ZDV_dp_new":
        zdv_new_name_coll = col
    elif cells == "ZDV_name_new":
        zdv_new_discription_coll = col
    elif cells == "NPS_id":
        zdv_nps_num_coll = col

for col in range(1, nps.max_column + 1):
    cells = nps.cell(2, col).value
    if cells == "NPS_id":
        nps_num_coll = col
    elif cells == "NPS_name":
        nps_discription_coll = col


for i in range(3, zdv.max_row + 1):
    if zdv.cell(i, zdv_new_discription_coll).value == None:
        continue
    else:
        zdv_name = None
        zdv_discription = zdv.cell(i, zdv_new_discription_coll).value
        if zdv.cell(i, zdv_new_name_coll).value != None:
            zdv_name = zdv.cell(i, zdv_new_name_coll).value
        else:
            zdv_name = zdv.cell(i, zdv_old_name_coll).value


        nps_name = ""
        if zdv.cell(i, zdv_nps_num_coll).value != None:
            nps_num = zdv.cell(i, zdv_nps_num_coll).value
            for q in range(3, nps.max_row + 1):
                if nps_num == nps.cell(q, nps_num_coll).value:
                    nps_name = nps.cell(q, nps_discription_coll).value + "."

        for a in range(1, address.max_row + 1):
            if address.cell(a, mask_name_coll).value == None or address.cell(a, mask_name_coll).value == "":
                continue
            if a == 137:
                pass
            mask_name_list = address.cell(a, mask_name_coll).value.split(".")
            if mask_name_list[0] == zdv_name:
                if len(mask_name_list) == 3 and (mask_name_list[2] == "AlarmPin" or mask_name_list[2] == "AlarmPout"):
                    pin = "Давление до задвижки №"
                    pout = "Давление после задвижки №"
                    zdv_discription_p = zdv_discription.split("Задвижка ")
                    mask_discription = None
                    if mask_name_list[2] == "AlarmPin":
                        mask_discription = pin + zdv_discription_p[1]
                    else:
                        mask_discription = pout + zdv_discription_p[1]
                    print(mask_discription, a)
                else:
                    mask_discription = nps_name + zdv_discription
                    print(mask_discription, a)
                address.cell(a, mask_discription_coll).value = mask_discription
                address.cell(a, mask_discription_coll).fill = Name_proj.yelow_fill
mask.save(Name_proj.MASK)

