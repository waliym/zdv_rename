from operator import index
from pprint import pprint
import openpyxl
import Name_proj
from openpyxl.styles import PatternFill
io = openpyxl.open(Name_proj.IO)
mo = openpyxl.open(Name_proj.MO)

sk = mo["SK"]
lu = mo["LU"]
tu = mo["TU"]

obj = io["objects"]

sk_name_coll = None
sk_discription_coll = None
sk_lu_coll = None

obj_type = None
obj_name = None
obj_discription_coll = None

lu_numb_coll = None
lu_discription_coll = None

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

for col in range(1, obj.max_column + 1):
    cells = obj.cell(1, col).value
    if cells == "name":
        obj_name = col
    elif cells == "label":
        obj_discription_coll = col
    elif cells == "type":
        obj_type = col

for col in range(1, sk.max_column + 1):
    cells = sk.cell(2, col).value
    if cells == "SK_dp":
        sk_name_coll = col
    elif cells == "SK_name":
        sk_discription_coll = col
    elif cells == "LU_id":
        sk_lu_coll = col

for i in range(3, sk.max_row + 1):
    sk_name = sk.cell(i, sk_name_coll).value
    sk_discription = sk.cell(i, sk_discription_coll).value
    lu_numb = sk.cell(i, sk_lu_coll).value
    lu_name = ""
    for a in range(3, lu.max_row + 1):
        if lu_numb == lu.cell(a, lu_numb_coll).value:
            lu_name = lu.cell(a, lu_discription_coll).value
    for a in range(2, obj.max_row + 1):
        if obj.cell(a, obj_type).value != "SK":
            continue
        else:
            if obj.cell(a, obj_name).value == sk_name:
                strr = tu_discription + "." + lu_name + "." + sk_discription
                print(strr)
                obj.cell(a, obj_discription_coll).value = strr
                obj.cell(a, obj_discription_coll).fill = Name_proj.yelow_fill
                break
io.save(Name_proj.IO)