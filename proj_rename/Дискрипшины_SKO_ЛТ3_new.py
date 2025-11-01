import openpyxl
import Name_proj
bd = openpyxl.open(Name_proj.MO)
sko = bd["SKO"]
zdv_list = bd["ZDV"]

sko_name_coll = None
new_sko_discription = None
ERROR_sko_coll = None

zdv_name_coll = None
new_zdv_name_coll = None
old_zdv_discription_coll = None
new_zdv_discription_coll = None

for col in range(1, zdv_list.max_column + 1):
    cell_value = zdv_list.cell(row=2, column=col).value
    if cell_value == "ZDV_dp":
        print("ZDV_dp", col)
        zdv_name_coll = col
    elif cell_value == "ZDV_dp_new":
        print("ZDV_dp_new", col)
        new_zdv_name_coll = col
    elif cell_value == "ZDV_name":
        print("ZDV_name", col)
        old_zdv_discription_coll = col
    elif cell_value == "ZDV_name_new":
        print("ZDV_name_new", col)
        new_zdv_discription_coll = col


for col in range(1, sko.max_column + 1):
    cells = sko.cell(row=2, column=col).value
    if cells == "SK_zdv":
        print("SK_zdv", col)
        sko_name_coll = col
    elif cells == "SK_name":
        print("SK_name", col)
        new_sko_discription = col
        ERROR_sko_coll = col + 2


for i in range(3, sko.max_row + 1):
    strr = sko.cell(row=i, column=sko_name_coll).value
    strr = strr.split(";")
    print(strr)
    disko = ""
    for item in strr:

        for q in range(3, zdv_list.max_row + 1):
            if zdv_list.cell(row=q, column=new_zdv_name_coll).value == None:
                zdv_name = zdv_list.cell(row=q, column=zdv_name_coll).value
            else:
                zdv_name = zdv_list.cell(row=q, column=new_zdv_name_coll).value
            if zdv_name == item:
                if zdv_list.cell(row=q, column=new_zdv_discription_coll).value == None:
                    zdv_discription = zdv_list.cell(row=q, column=old_zdv_discription_coll).value
                else:
                    zdv_discription = zdv_list.cell(row=q, column=new_zdv_discription_coll).value

                zdv_discription = zdv_discription.split("Задвижка ")
                zdv_discription = zdv_discription[1]
                zdv_discription = "№" + zdv_discription

                if disko == "":
                    disko += "Комбинация задвижек №" + str(i - 2) + ": " + zdv_discription
                else:
                    disko += ", " + zdv_discription
                break

        else:
            sko.cell(row=i, column=ERROR_sko_coll).value = str(item)
            print(item, "123")
        sko.cell(row=i,column=new_sko_discription).value = disko

bd.save(Name_proj.MO)