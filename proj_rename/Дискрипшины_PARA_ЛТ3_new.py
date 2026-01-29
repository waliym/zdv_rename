
import openpyxl
import Name_proj
bd = openpyxl.open(Name_proj.MO)
PARA = bd["PARA"]
zdv_list = bd["ZDV"]
kip = bd["KIP"]

PARA_name_coll = None
new_PARA_discription = None
ERROR_ZDV_coll = None
sksv = None

zdv_name_coll = None
new_zdv_name_coll = None
old_zdv_discription_coll = None
new_zdv_discription_coll = None

kip_name_coll = None
new_kip_discription_coll = None
ERROR_KIP_coll = None
sksv_int = 0
for col in range(1, zdv_list.max_column + 1):
    cells = zdv_list.cell(row=2, column=col).value
    if cells == "ZDV_dp":
        zdv_name_coll = col
    elif cells == "ZDV_dp_new":
        new_zdv_name_coll = col
    elif cells == "ZDV_name":
        old_zdv_discription_coll = col
    elif cells == "ZDV_name_new":
        new_zdv_discription_coll = col

for col in range(1, PARA.max_column + 1):
    cells = PARA.cell(row=2, column=col).value
    if cells == "PARA_val":
        PARA_name_coll = col
    elif cells == "PARA_name":
        new_PARA_discription = col
        ERROR_ZDV_coll = col + 1
        ERROR_KIP_coll = col + 2
    elif cells == "SKSV_id":
        sksv = col

for col in range(1, kip.max_column + 1):
    cells = kip.cell(row=2, column=col).value
    if cells == "KIP_dp":
        kip_name_coll = col
    elif cells == "KIP_name":
        new_kip_discription_coll = col

for i in range(3, PARA.max_row + 1):
    if PARA.cell(i, sksv).value != None:
        sksv_int += 1
        continue
    strr = PARA.cell(i, PARA_name_coll).value
    strr = strr.split(";")
    disk = ""
    n = False
    for item in strr:
        s = item.split(".")
        name = s[0]
        if s[2] == "Pin" or s[2] == "Pout":
            for a in range(3, zdv_list.max_row + 1):

                if zdv_list.cell(a, new_zdv_name_coll).value == None:
                    zdv_name = zdv_list.cell(a, zdv_name_coll).value
                else:
                    zdv_name = zdv_list.cell(a, new_zdv_name_coll).value
                if zdv_name == name:
                    if zdv_list.cell(a, new_zdv_discription_coll).value == None:
                        zdv_discription = zdv_list.cell(a, old_zdv_discription_coll).value
                    else:
                        zdv_discription = zdv_list.cell(a, new_zdv_discription_coll).value
                    if "." in zdv_discription:
                        zdv_discription = zdv_discription.split("Задвижка ")
                        zdv_discription = zdv_discription[1]
                    if n == True:
                        disk += " - "
                        n = False
                    if s[2] == "Pin":
                        disk += "Давление до задвижки " + zdv_discription
                    elif s[2] == "Pout":
                        disk += "Давление после задвижки " + zdv_discription
                    n = True
                    break
            else:
                PARA.cell(i, ERROR_ZDV_coll).value = str(item)
                print(item, "123")

        if s[2] == "Value":
            for a in range(3, kip.max_row + 1):

                if kip.cell(a, kip_name_coll).value == name:
                    if n == True:
                        disk += " - "
                        n = False
                    disk += kip.cell(a, new_kip_discription_coll).value
                    n = True
                    break
            else:
                PARA.cell(i, ERROR_KIP_coll).value = str(item)
                print(item, "qwe")

    PARA.cell(i, new_PARA_discription).value = "Логическая пара №" + str(i - (2+sksv_int)) + ": " + disk
    disk = ""


bd.save(Name_proj.MO)