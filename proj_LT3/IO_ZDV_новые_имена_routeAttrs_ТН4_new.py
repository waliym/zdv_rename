from operator import index
from pprint import pprint
import openpyxl
import Name_proj
from openpyxl.styles import PatternFill

io = openpyxl.open(Name_proj.IO)
mo = openpyxl.open(Name_proj.MO)

objects = io["routeAttrs"]
zdv = mo["ZDV"]

new_zdv_coll = None
old_zdv_coll = None

obj_name = None

error = {}


for col in range(1, zdv.max_column + 1):
    cells = zdv.cell(2, col).value
    if cells == "ZDV_dp":
        old_zdv_coll = col
    elif cells == "ZDV_dp_new":
        new_zdv_coll = col

for col in range(1, objects.max_column):
    cells = objects.cell(1, col).value
    if cells == "object":
        obj_name = col

for i in range(3, zdv.max_row + 1):
    if zdv.cell(i, new_zdv_coll).value == None:
        continue
    else:
        new_name = zdv.cell(i, new_zdv_coll).value
        old_name = zdv.cell(i, old_zdv_coll).value

        for qq in range(3, zdv.max_row + 1):
            if new_name == zdv.cell(qq, old_zdv_coll).value:
                error[new_name] = new_name + "11tt"
                new_name = new_name + "11tt"

        for a in range(2, objects.max_row + 1):

            if objects.cell(a, obj_name).value == old_name:
                objects.cell(a, obj_name).value = new_name
                objects.cell(a, obj_name).fill = Name_proj.yelow_fill
                break

if len(error) > 0:
    for ww, kk in error.items():
        for a in range(2, objects.max_row + 1):
            if objects.cell(a, obj_name).value == kk:
                objects.cell(a, obj_name).value = ww
                objects.cell(a, obj_name).fill = Name_proj.yelow_fill
                print(ww, a)
io.save(Name_proj.IO)