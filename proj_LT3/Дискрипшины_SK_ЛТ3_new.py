
import openpyxl
import Name_proj
bd = openpyxl.open(Name_proj.MO)
sk = bd["SK"]
zdv_list = bd["ZDV"]

sk_name_coll = None
new_SK_discription = None
ERROR_SK_coll = None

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

for col in range(1, sk.max_column + 1):
    cells = sk.cell(row=2, column=col).value
    if cells == "SK_zdv":
        print("SK_zdv", col)
        sk_name_coll = col
    elif cells == "SK_name":
        print("SK_name", col)
        new_SK_discription = col
        ERROR_SK_coll = col + 1

for i in range(3, sk.max_row + 1):
    strr = sk.cell(row=i, column=sk_name_coll).value
    strr = strr.split(";")
    print(strr)
    disk = ""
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

                if i == 691:
                    pass

                if disk == "":
                    disk += "Сек комб №" + str(i - 2) + ": " + zdv_discription
                else:
                    disk += ", " + zdv_discription
                break

        else:
            sk.cell(row=i, column=ERROR_SK_coll).value = str(item)
            print(item, "123")
    sk.cell(row=i, column=new_SK_discription).value = disk

bd.save(Name_proj.MO)