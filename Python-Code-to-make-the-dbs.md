``WRITE#####################################################################################################``
``import xlrd``
``import os``
``from writeDB import writeDB``

``os.chdir("D:\LCLS II projects\Cryo\CryoModulesScript\db_creation")``
``print(os.listdir('.'))``
``workbook = xlrd.open_workbook('multipleInput2Python_test.xlsx') #Kevin's latest version``
``debug = 1``
``if (debug ==1):``
    ``# print number of sheets``
    ``print("Number of sheet")``
    ``print workbook.nsheets``

    ``#print number of rows in the sheet``
    ``print("number of rows for the plctag sheet")``
    ``print workbook.sheet_by_index(5).nrows``

    ``# print sheet names``
    ``print("sheet names")``
    ``print workbook.sheet_names()``
    ``print workbook.sheet_by_index(0).name``
    ``# get the first worksheet``
    ``print("Reading into python var sheet by index")``
``plcTag_sheet = workbook.sheet_by_index(5)``
``plcTag_nrows = workbook.sheet_by_index(5).nrows``
``RTD_sheet = workbook.sheet_by_index(1)``
``RTD_nrows = workbook.sheet_by_index(1).nrows``
``level_sheet = workbook.sheet_by_index(6)``
``level_nrows = workbook.sheet_by_index(6).nrows``
``heater_sheet = workbook.sheet_by_index(8)``
``heater_nrows = workbook.sheet_by_index(8).nrows``
``valve_sheet = workbook.sheet_by_index(11)``
``valve_nrows = workbook.sheet_by_index(11).nrows``

``#to implement valve_sheet = workbook.sheet_by_index(##)``
``#to implement PID_sheet = workbook.sheet_by_index(##)``

``#creating object writeDB``
``go = writeDB("test")``
``RTD_db = "1RTD.db"``
``level_db = "1level.db"``
``heater_db = "1heater.db"``
``valve_db = "1valve.db"``
``pid_db = "1pid.db"``
``pressure_db = "1pressure.db"``

``CM = 1 #cryo module number 2 but value=(CM#-1) because in the PLC tag, it starts counting from 0 to 15``
``# read a cell``
``row = 1 #to avoid the header``
``col = 0``
``while (row<plcTag_nrows):``
    ``cellA = plcTag_sheet.cell(row, 0)``
    ``plcTag=cellA.value``
    ``plcTag_value=plcTag.split('_')``
    ``#deriving the attribute``
    ``top='_'+plcTag_value[5]+'_'``
    ``#print("top "+top)``
    ``pv_attribute=plcTag.split(top)``
    ``pv_attribute=pv_attribute[1]``
    ``if ( '.' in pv_attribute):``
        ``pv_attribute=pv_attribute.split('.')``
        ``pv_attribute=pv_attribute[0]``
    ``else:``
        ``if ('[' in pv_attribute):``
            ``pv_attribute = pv_attribute.split('[')``
            ``pv_attribute = pv_attribute[0]``
    ``#print("##################pv attribute######################")``
    ``#print(pv_attribute)``
    ``if (debug ==1):``
        ``# print cell``
        ``print cellA.value``
        ``print("The device is:")``
        ``print plcTag.split('_')``
        ``print(plcTag_value[3]+"\n")``
        ``print("The P&ID Number/Position is:")``
        ``print(plcTag_value[4]+"\n")``
        ``print("The P&ID Name/Instance is:")``
        ``print(plcTag_value[5]+"\n")``
        ``print("The attribute is:")``
        ``print(plcTag_value[6] + "\n")``
    ``db_file_name = "1RTD.db"``
    ``cellB = plcTag_sheet.cell(row, 1)``
    ``#Define which db_file to use:``
    ``if (plcTag_value[3] == "CHTR"):``
        ``db_file_name = heater_db``
    ``if (plcTag_value[3] == "CTE"):``
        ``db_file_name = RTD_db``
    ``if (plcTag_value[3] == "CPT"):``
        ``db_file_name = pressure_db``
    ``if (plcTag_value[3] == "CPV"):``
        ``db_file_name = valve_db``
    ``if (plcTag_value[3] == "CLL"):``
        ``db_file_name = level_db``
    ``print("name file is"+db_file_name)``
    ``#Integer``
    ``cellB=cellB.value``
    ``idxType=""``
    ``if ("REAL" in cellB):``
        ``if (debug == 1):``
            ``print("REAL")``
        ``#if ("[" in plcTag):``
        ``idxType="[$(CM)]"``
        ``#    if (debug == 1):``
        ``#        print("[index]")``
        ``#else:``
        ``#    idxType=".$CM"``
         ``#   if (debug == 1):``
         ``#       print(".index")``
        ``#search for the attribute in RTD sheet``
        ``if (debug == 1):``
            ``print("serching attributes in:"+RTD_sheet.name)``
        ``data_type= go.search_data_type(RTD_sheet, pv_attribute, debug)``
        ``desc = go.record_field_info(RTD_sheet, pv_attribute, 0, debug)``
        ``#search for the attribute in level sheet``
        ``if (data_type == 3 ):``
            ``if (debug == 1):``
                ``print("serching attributes in:" + level_sheet.name)``
            ``data_type = go.search_data_type(level_sheet, pv_attribute,debug)``
            ``desc = go.record_field_info(level_sheet, pv_attribute, 0, debug)``
            ``#search for the attribute in heater sheet``
            ``if(data_type == 3):``
                ``if (debug == 1):``
                    ``print("serching attributes in:" + heater_sheet.name)``
                ``data_type = go.search_data_type(heater_sheet, pv_attribute,debug)``
                ``desc = go.record_field_info(heater_sheet, pv_attribute, 0, debug)``
                ``#search for the attribute in valve sheet``
``##########Need to create valve and PID sheet``
                ``if(data_type == 3):``
                    ``data_type = go.search_data_type(valve_sheet, pv_attribute, debug)``
                    ``desc = go.record_field_info(RTD_sheet, pv_attribute, 0, debug)``
``#                    #search for the attribute in PID sheet``
``#                    if (data_type == 3):``
``#                        data_type = go.search_data_type(PID_sheet, plcTag_value[6],debug)``
``#                    if (data_type != 3):``
``#                       db_file_name = pid_db``
        ``if (data_type == 0):``
            ``if (debug == 1):``
                ``print("This is an aiRecord EPICS type")``
            ``go.airecord(plcTag_value[3], plcTag_value[4], plcTag_value[5], pv_attribute, plcTag, idxType, db_file_name)``
        ``else:``
            ``if (data_type == 1):``
                ``if (debug == 1):``
                    ``print("This is an aoRecord EPICS type")``
                ``go.aorecord(plcTag_value[3], plcTag_value[4], plcTag_value[5], pv_attribute, plcTag, idxType, db_file_name)``

    ``if ("DINT" in cellB):``
        ``if (debug == 1):``
            ``print("DINT")``
        ``#if ("[" in plcTag):``
        ``idxType="[$(CM)]"``
        ``#else:``
        ``#    idxType=".$CM"``
        ``# search for the attribute in RTD sheet``
        ``if (debug == 1):``
            ``print("serching attributes in:" + RTD_sheet.name)``
        ``data_type = go.search_data_type(RTD_sheet, pv_attribute, debug)``
        ``znam, onam, desc = go.record_field_info(RTD_sheet, pv_attribute, 1, debug)``
        ``# search for the attribute in level sheet``
        ``if (data_type == 3):``
            ``if (debug == 1):``
                ``print("serching attributes in:" + level_sheet.name)``
            ``data_type = go.search_data_type(level_sheet, pv_attribute, debug)``
            ``znam, onam, desc= go.record_field_info(level_sheet, pv_attribute, 1, debug)``
            ``# search for the attribute in heater sheet``
            ``if (data_type == 3):``
                ``if (debug == 1):``
                    ``print("serching attributes in:" + heater_sheet.name)``
                ``data_type = go.search_data_type(heater_sheet, pv_attribute, debug)``
                ``znam, onam, desc = go.record_field_info(heater_sheet, pv_attribute, 1, debug)``
                ``# search for the attribute in valve sheet``
    ``##########Need to create valve and PID sheet``
                ``if(data_type == 3):``
                    ``data_type = go.search_data_type(valve_sheet, pv_attribute, debug)``
                    ``znam, onam, desc = go.record_field_info(valve_sheet, pv_attribute, 1, debug)``
                    ``#search for the attribute in PID sheet``
    ``#                    if (data_type == 3):``
    ``#                        data_type = go.search_data_type(PID_sheet, plcTag_value[5])``

        ``if (data_type == 0):``
            ``if (debug == 1):``
                ``print("This is an biRecord EPICS type")``
            ``go.birecord(plcTag_value[3], plcTag_value[4], plcTag_value[5], pv_attribute, plcTag, idxType, db_file_name, znam, onam, desc)``
        ``else:``
            ``if (data_type == 1):``
                ``if (debug == 1):``
                    ``print("This is an boRecord EPICS type")``
            ``go.borecord(plcTag_value[3], plcTag_value[4], plcTag_value[5], pv_attribute, plcTag, idxType, db_file_name, znam, onam, desc)``
    ``else: # if it didn't find DINT then it is likely to be a INT``
        ``if ("INT" in cellB):``
            ``if (debug == 1):``
                ``print("INT")``
            ``#if ("[" in plcTag):``
            ``idxType="[$(CM)]"``
            ``#else:``
            ``#    idxType=".$CM"``
            ``# search for the attribute in RTD sheet``
            ``if (debug == 1):``
                ``print("serching attributes in:" + RTD_sheet.name)``
            ``data_type = go.search_data_type(RTD_sheet, pv_attribute, debug)``
            ``znam, onam, desc = go.record_field_info(RTD_sheet, pv_attribute, 0, debug)``
            ``# search for the attribute in level sheet``
            ``if (data_type == 3):``
                ``if (debug == 1):``
                    ``print("serching attributes in:" + level_sheet.name)``
                ``data_type = go.search_data_type(level_sheet, pv_attribute, debug)``
                ``desc= go.record_field_info(level_sheet, pv_attribute, 0, debug)``
                ``# search for the attribute in heater sheet``
                ``if (data_type == 3):``
                    ``if (debug == 1):``
                        ``print("serching attributes in:" + heater_sheet.name)``
                    ``data_type = go.search_data_type(heater_sheet, pv_attribute, debug)``
                    ``desc = go.record_field_info(heater_sheet, pv_attribute, 0, debug)``
                    ``# search for the attribute in valve sheet``
        ``##########Need to create valve and PID sheet``
                    ``if(data_type == 3):``
                        ``data_type = go.search_data_type(valve_sheet, pv_attribute, debug)``
                        ``desc = go.record_field_info(valve_sheet, pv_attribute, 0, debug)``
                        ``#search for the attribute in PID sheet``
        ``#                    if (data_type == 3):``
        ``#                        data_type = go.search_data_type(PID_sheet, plcTag_value[5])``

            ``if (data_type == 0):``
                ``if (debug == 1):``
                    ``print("This is an biRecord EPICS type")``
``#                go.mbbirecord(plcTag_value[3], plcTag_value[4], plcTag_value[5], pv_attribute, plcTag, idxType, db_file_name, znam, onam, desc)``
            ``else:``
                ``if (data_type == 1):``
                    ``if (debug == 1):``
                        ``print("This is an boRecord EPICS type")``
``#                go.mbborecord(plcTag_value[3], plcTag_value[4], plcTag_value[5], pv_attribute, plcTag, idxType, db_file_name, znam, onam, desc)``
    ``row+=1``





``# read a row slice``
``#print first_sheet.row_slice(rowx=0, start_colx=0, end_colx=2)``

``#cells = first_sheet.row_slice(rowx=0, start_colx=0, end_colx=2)``

``CREATE##############################################################################################################``
``#################################################################################``
``#                                                                               #``
``#       Script to convert EPICS PLC tags into EPICS db                          #``
``#       The scritp creates ai, ao, bi, bo record based                          #``
``#       on the type of PLC tags used                                            #``
``#                                                                               #``
``#       author: Carolina Bianchini (carolina)   8/18/2018                       #``
``#                                                                               #``
``#################################################################################``
``print("Start processing xls file")``

``class writeDB:``
    ``def __init__(self, name):``
        ``self.name = name``
    ``def go2script(self):``
        ``import os``
        ``os.chdir("D:\LCLS II projects\Cryo\CryoModulesScript\db_creation")``
``#ANALOG INPUT``
    ``def airecord(self, prim, position, instance, attribute, plcTag, idxType, db_file_name):``
        ``self.go2script()``
        ``#For test purposes:``
        ``#attribute = "ALM"``
        ``#plcTag = "CAV1_VESL_TEMP_B_1_ALM_ACTIVE"``
        ``#print attribute``
        ``#print plcTag``
        ``file = open(db_file_name, 'a+')``
        ``file.write('record(ai, "'+prim+':$(AREA):'+position+':'+instance+':'+attribute+'"){\n')``
        ``file.write('field(DESC, "$(DESC)")\n')``
        ``file.write('field(SCAN, "1 second")\n')``
        ``file.write('field(DTYP, "EtherIP")\n')``
        ``file.write('field(INP, "@$(PLC_NAME) ' + plcTag + idxType + '")\n')``
        ``file.write('field(PINI, "YES")\n')``
        ``file.write('}\n')``
        ``file.close()``
``#ANALOG OUTPUT``
    ``def aorecord(self, prim, position, instance, attribute, plcTag, idxType, db_file_name):``
        ``self.go2script()``
        ``#For test purposes:``
        ``#attribute = "ALM"``
        ``#plcTag = "CAV1_VESL_TEMP_B_1_ALM_ACTIVE"``
        ``#print attribute``
        ``#print plcTag``
        ``file = open(db_file_name, 'a+')``
        ``file.write('record(ao, "'+prim+':$(AREA):'+position+':'+instance+':'+attribute+'"){\n')``
        ``file.write('field(DESC, "$(DESC)")\n')``
        ``file.write('field(SCAN, "1 second")\n')``
        ``file.write('field(DTYP, "EtherIP")\n')``
        ``file.write('field(OUT, "@$(PLC_NAME) ' + plcTag + idxType + '")\n')``
        ``file.write('field(PINI, "NO")\n')``
        ``file.write('field(ASG, "CRYO")\n')``
        ``file.write('}\n')``
        ``file.write('\n')``
        ``file.close()``
``#BINARY INPUT``
    ``def birecord(self, prim, position, instance, attribute, plcTag, idxType, db_file_name, znam, onam, desc):``
        ``self.go2script()``
        ``#For test purposes:``
        ``#attribute = "ALM"``
        ``#plcTag = "CAV1_VESL_TEMP_B_1_ALM_ACTIVE"``
        ``#print attribute``
        ``#print plcTag``
        ``file = open(db_file_name, 'a+')``
        ``file.write('record(bi, "'+prim+':$(AREA):'+position+':'+instance+':'+attribute+'"){\n')``
        ``file.write('field(DESC, "'+desc+'")\n')``
        ``file.write('field(SCAN, "2 second")\n')``
        ``file.write('field(DTYP, "EtherIP")\n')``
        ``file.write('field(INP, "@$(PLC_NAME) '+plcTag+idxType+'")\n')``
        ``file.write('field(ZNAM, "'+znam+'")\n')   #substitute the 0 and 1 with a meaningfull text to display``
        ``file.write('field(ONAM, "'+onam+'")\n')``
        ``file.write('field(PINI, "YES")\n')``
        ``file.write('}\n')``
        ``file.write('\n')``
        ``file.close()``
``#BINARY OUTPUT``
    ``def borecord(self, prim, position, instance, attribute, plcTag, idxType, db_file_name, znam, onam, desc):``
        ``self.go2script()``
        ``#For test purposes:``
        ``#attribute = "ALM"``
        ``#plcTag = "CAV1_VESL_TEMP_B_1_ALM_ACTIVE"``
        ``#print attribute``
        ``#print plcTag``
        ``file = open(db_file_name, 'a+')``
        ``file.write('record(bo, "'+prim+':$(AREA):'+position+':'+instance+':'+attribute+'"){\n')``
        ``file.write('field(DESC, "'+desc+'")\n')``
        ``file.write('field(SCAN, "2 second")\n')``
        ``file.write('field(DTYP, "EtherIP")\n')``
        ``file.write('field(OUT, "@$(PLC_NAME) '+plcTag+idxType+'")\n')``
        ``file.write('field(ZNAM, "'+znam+'")\n')  # substitute the 0 and 1 with a meaningful text to display``
        ``file.write('field(ONAM, "'+onam+'")\n')``
        ``file.write('field(PINI, "NO")\n')``
        ``file.write('field(ASG, "CRYO")\n')``
        ``file.write('}\n')``
        ``file.write('\n')``
        ``file.close()``
    ``#    class readXlsFile:``
    ``# This method as the EPICS PV attribute and the data sheet as a input``
    ``# search for the same attribute in the other data sheet``
    ``# returns the data_type to use if INPUT(0) or OUTPUT(1)``
    ``def search_data_type(self, sheet, attribute,debug):``
        ``data_type = 3  # default analog input - so that the EPICS user can't write to the PLC by default``
        ``# First device type: RTD``
        ``stop = sheet.nrows``
        ``row = 1  # to avoid the header``
        ``col = 0``
        ``while (row < stop):``
            ``cell_attr = sheet.cell(row, 1).value``
            ``if (debug == 1):``
                ``print attribute``
                ``print cell_attr``
            ``if (attribute == cell_attr):``
                ``cell_data_type = sheet.cell(row, 3).value``
                ``if ("PLC" in cell_data_type):``
                    ``data_type = 1``
                ``else:``
                    ``if ("EPICS" in cell_data_type):``
                        ``data_type = 0``
                    ``else:``
                        ``print("##########################\n Data type not identified \n ############################")``
                ``# found the attribute name``
                ``row = stop``
            ``row += 1``
        ``if (data_type == 3):``
            ``print("data type not found\n")``
        ``else:``
            ``print("data type for attribute = " + attribute + "\n")``
            ``print(data_type)``
        ``return data_type``

``# This method reads the ZNAM, ONAM and DESC from the xls into the db.``
    ``def record_field_info(self, sheet, attribute, binary, debug):``
        ``data_type = 3  # default analog input - so that the EPICS user can't write to the PLC by default``
        ``# First device type: RTD``
        ``stop = sheet.nrows``
        ``row = 1  # to avoid the header``
        ``col = 0``
        ``desc = "$(DESC)"``
        ``znam = "0"``
        ``onam = "1"``
        ``while (row < stop):``
            ``cell_attr = sheet.cell(row, 1).value``
            ``if (attribute == cell_attr):``
                ``cell_data_type = sheet.cell(row, 3).value``
                ``if (attribute in cell_data_type):``
                    ``desc = sheet.cell(row, 6).value``
                ``#binary = 1 means that it is a bo or bo so there is a znam and onam to implement in the db``
                ``if ( binary == 1 ):``
                    ``znam = sheet.cell(row, 4).value``
                    ``onam = sheet.cell(row, 5).value``
                ``# found the attribute name``
                ``row = stop``
            ``row += 1``
        ``return znam, onam, desc``

``#db= writeDB("test")``
``#db.airecord("ALM", "CAV1_VESL_TEMP_B_1_ALM_ACTIVE")``
