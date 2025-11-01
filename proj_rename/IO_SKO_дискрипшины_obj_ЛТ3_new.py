from operator import index
from pprint import pprint
import openpyxl
from openpyxl.styles import PatternFill
import Name_proj
from proj_rename.IO_ZDV_дискрипшины_obj_ТН4_new import tu_discription

io = openpyxl.open(Name_proj.IO)
mo = openpyxl.open(Name_proj.MO)

sko = mo["SKO"]
lu = mo["LU"]
tp = mo["TP"]
nps = mo["NPS"]
tu = mo["TU"]

obj = io["objects"]

sko_name_coll = None
sko_discription_coll = None
sko_flag_coll = None
sko_lu_coll = None
sco_tp_coll = None
sco_nps_coll = None
sko_p_coll = None

obj_type = None
obj_name = None
obj_discription_coll = None

lu_numb_coll = None
lu_discription_coll = None

nps_num_coll = None
nps_discription_coll = None

tp_num_coll = None
tp_discription_coll = None

tu_discription = None

for col in range(1, sko.max_column + 1):
    cells = sko.cell(2, col).value
    if cells == "SK_dp":
        sko_name_coll = col
    elif cells == "SK_name":
        sko_discription_coll = col
    elif cells == "FLAG_name":
        sko_flag_coll = col
    elif cells == "LU_id":
        sko_lu_coll = col
    elif cells == "TP_id":
        sco_tp_coll = col
    elif cells == "NPS_id":
        sco_nps_coll = col
    elif cells == "P_id":
        sko_p_coll = col

for col in range(1, obj.max_column + 1):
    cells = obj.cell(1, col).value
    if cells == "name":
        obj_name = col
    elif cells == "label":
        obj_discription_coll = col
    elif cells == "type":
        obj_type = col

for col in range(1, lu.max_column + 1):
    cells = lu.cell(2, col).value
    if cells == "LU_id":
        lu_numb_coll = col
    elif cells == "LU_name":
        lu_discription_coll = col

for col in range(1, tu.max_column + 1):
    cells = tu.cell(2, col).value
    if cells == "TU_name":
        tu_discription = tu.cell(3, col).value

for col in range(1, nps.max_column + 1):
    cells = nps.cell(2, col).value
    if cells == "NPS_id":
        nps_num_coll = col
    elif cells == "NPS_name":
        nps_discription_coll = col

for col in range(1, tp.max_column + 1):
    cells = tp.cell(2, col).value
    if cells == "TP_id":
        tp_num_coll = col
    elif cells == "TP_name":
        tp_discription_coll = col


for i in range(3, sko.max_row + 1):
    sko_name = sko.cell(i, sko_name_coll).value
    sko_discription = sko.cell(i, sko_discription_coll).value
    sko_flag = sko.cell(i, sko_flag_coll).value
    lu_numb = sko.cell(i, sko_lu_coll).value
    nps_num = ""
    tp_num = ""
    lu_name = ""
    tp_name = ""
    nps_name = ""

    if i == 53:
        pass
    if sko.cell(i, sco_tp_coll).value != None:
        tp_num = sko.cell(i, tp_num_coll).value
    if sko.cell(i, sco_nps_coll).value != None:
        nps_num = sko.cell(i, nps_num_coll).value

    for a in range(3, lu.max_row + 1):
        if lu_numb == lu.cell(a, lu_numb_coll).value:
            lu_name = "." + lu.cell(a, lu_discription_coll).value
    for a in range(3, tp.max_row + 1):
        if tp_num == tp.cell(a, tp_num_coll).value:
            tp_name = "." + tp.cell(a, tp_discription_coll).value
    for a in range(3, nps.max_row + 1):
        if nps_num == nps.cell(a, nps_num_coll).value:
            nps_name = "." + nps.cell(a, nps_discription_coll).value
    for a in range(2, obj.max_row + 1):
        if obj.cell(a, obj_type).value != "SK":
            continue
        else:
            if obj.cell(a, obj_name).value == sko_name:
                if sko_name == "TIHNOV4_MT__SKD_139":
                    pass
                strr = tu_discription + lu_name + tp_name + nps_name + "." + sko_flag + "." + sko_discription
                print(strr)
                obj.cell(a, obj_discription_coll).value = strr
                obj.cell(a, obj_discription_coll).fill = Name_proj.yelow_fill
                break
io.save(Name_proj.IO)