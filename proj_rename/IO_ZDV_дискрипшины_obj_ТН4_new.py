from operator import index
from pprint import pprint
import openpyxl
import Name_proj
from openpyxl.styles import PatternFill
io = openpyxl.open(Name_proj.IO)
mo = openpyxl.open(Name_proj.MO)

objects = io["objects"]
zdv = mo["ZDV"]
lu = mo["LU"]
nps = mo["NPS"]
tu = mo["TU"]

new_zdv_discription = None
new_zdv_coll = None
old_zdv_coll = None
lu_coll = None
nps_coll = None

obj_name = None
obj_discription = None
obj_type = None

nps_name = None
nps_discription = None

lu_name = None
lu_discription = None

tu_discription_coll = None



for col in range(1, zdv.max_column + 1):
    cells = zdv.cell(2, col).value
    if cells == "ZDV_dp":
        old_zdv_coll = col
    elif cells == "ZDV_dp_new":
        new_zdv_coll = col
    elif cells == "ZDV_name":
        pass
    elif cells == "ZDV_name_new":
        new_zdv_discription = col
    elif cells == "NPS_id":
        nps_coll = col
    elif cells == "LU":
        lu_coll = col

for col in range(1, nps.max_column + 1):
    cells = nps.cell(2, col).value
    if cells == "NPS_id":
        nps_name = col
    elif cells == "NPS_name":
        nps_discription = col

for col in range(1, lu.max_column + 1):
    cells = lu.cell(2, col).value
    if cells == "LU_id":
        lu_name = col
    elif cells == "LU_name":
        lu_discription = col

for col in range(1, tu.max_column + 1):
    cells = tu.cell(2, col).value
    if cells == "TU_name":
        tu_discription = tu.cell(3, col).value

for col in range(1, objects.max_column + 1):
    cells = objects.cell(1, col).value
    if cells == "name":
        obj_name = col
    elif cells == "label":
        obj_discription = col
    elif cells == "type":
        obj_type = col


for i in range(3, zdv.max_row + 1):
    if zdv.cell(i, new_zdv_discription).value == None:
        continue
    else:
        name_zdv = None
        zdv_discription = zdv.cell(i, new_zdv_discription).value
        if zdv.cell(i, new_zdv_coll).value == None:
            name_zdv = zdv.cell(i, old_zdv_coll).value
        else:
            name_zdv = zdv.cell(i, new_zdv_coll).value
        for a in range(2, objects.max_row + 1):
            if objects.cell(a, obj_type).value != "ZDV":
                continue
            else:
                if objects.cell(a, obj_name).value == name_zdv:
                    lu_num = zdv.cell(i, lu_coll).value
                    nps_num = zdv.cell(i, nps_coll).value
                    lu_str = ""
                    nps_str = ""
                    for q in range(3, lu.max_row + 1):
                        if lu_num == lu.cell(q, lu_name).value:
                            lu_str = lu.cell(q, lu_discription).value
                    if nps_num == None:
                        pass
                    else:
                        for q in range(3, nps.max_row + 1):
                            if nps_num == nps.cell(q, nps_name).value:
                                nps_str = nps.cell(q, nps_discription).value
                                nps_str = "." + nps_str
                    strr = tu_discription + "." + lu_str + nps_str + "." + zdv_discription
                    print(strr)
                    objects.cell(a, obj_discription).value = strr
                    objects.cell(a, obj_discription).fill = Name_proj.yelow_fill




io.save(Name_proj.IO)