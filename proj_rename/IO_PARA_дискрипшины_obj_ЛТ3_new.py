from operator import index
from pprint import pprint
import openpyxl
import Name_proj
from openpyxl.styles import PatternFill
# yelow_fill = PatternFill(start_color="E0F23E", end_color="E0F23E", fill_type="solid")
# IO = "D:/svn/черноморка/новые точки тн4/листих/IO_tu2_24.10.xlsx"
# MO = "D:/svn/черноморка/новые точки тн4/листих/MO_tu2_24-10.xlsx"

io = openpyxl.open(Name_proj.IO)
mo = openpyxl.open(Name_proj.MO)

para = mo["PARA"]
lu = mo["LU"]
tu = mo["TU"]

obj = io["objects"]

# para_start = 3
# para_fin = 63
para_name_coll = None
para_lu_coll = None
para_discription_coll = None
sksv_col = None

# tu_discription = "ТУ Лисичанск-Тихорецк-3"

# lu_start = 3
# lu_fin = 5
lu_numb_coll = None
lu_discription_coll = None

# obj_start = 2
# obj_fin = 1793
obj_type = None
obj_name = None
obj_discription_coll = None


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

for col in range(1, para.max_column + 1):
    cells = para.cell(2, col).value
    if cells == "PARA_dp":
        para_name_coll = col
    elif cells == "LU_id":
        para_lu_coll = col
    elif cells == "PARA_name":
        para_discription_coll = col
    elif cells == "SKSV_id":
        sksv_col = col



for i in range(3, para.max_row + 1):
    if para.cell(i, sksv_col).value != None:
        continue
    para_name = para.cell(i, para_name_coll).value
    para_discription = para.cell(i, para_discription_coll).value
    lu_numb = para.cell(i, para_lu_coll).value
    lu_discription = ""
    for a in range(3, lu.max_row + 1):
        if lu_numb == lu.cell(a, lu_numb_coll).value:
            lu_discription = lu.cell(a, lu_discription_coll).value
    for a in range(2, obj.max_row + 1):
        if obj.cell(a, obj_type).value != "PARA":
            continue

        if obj.cell(a, obj_name).value != para_name:
            continue
        else:
            strr = tu_discription + "." + lu_discription + "." + para_discription
            obj.cell(a, obj_discription_coll).value = strr
            obj.cell(a, obj_discription_coll).fill = Name_proj.yelow_fill
            print(strr)
            break
io.save(Name_proj.IO)
