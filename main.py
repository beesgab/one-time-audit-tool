import openpyxl
import csv
import os
import threading
import time
from copy import copy
import json
import re
import sys
from itertools import chain

from datetime import datetime

from tkinter import *
from tkinter import ttk
from tkinter import filedialog
from TkToolTip import ToolTip
from tkinter import messagebox as mb

from openpyxl.utils.cell import get_column_letter
from openpyxl.styles.borders import Border, Side
from openpyxl.styles import PatternFill, Font
from openpyxl.formatting.rule import Rule
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.workbook.protection import WorkbookProtection
from openpyxl.styles import Protection, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment
from openpyxl.worksheet.hyperlink import Hyperlink

import pandas as pd 
# import numpy as np #! for removing columns with blank or no content, reference: placeData
import traceback #!error handling to get the line number


#!Constants!!
#region CONSTANTS <<

# MAIN
islogUser = False
isSaving = True
isOpenFile = True

app_version = '2.0'
wb_password = 'kalimotko'
#referenceFile = f'//apdca-fschs01/Capital_N_Drive/AKUToolReference/OneTimeAudit/oneTimeAuditReference_{app_version}.xlsx'
referenceFile = "oneTimeAuditReference_2.0.xlsx" #!temporary for testing purpose
userLogFile = f'//apdca-fschs01/Capital_N_Drive/AKUToolReference/OneTimeAudit/oneTimeAuditLogs.json'


internalNumberAndIssue = [None, None, None] #!famcut, object, insulation

repType_object = "LMI Object Report"
repType_famcut = "Family Cut Sheet "
repType_insulation = "Insulation Report"

headerColor = "FF0066FF"
redFill = PatternFill(start_color='FF7979', end_color='FF7979', fill_type='solid') #FFFF0000
ornFill = PatternFill(start_color='FFC000', end_color='FFC000', fill_type='solid')

bb=Side(style='thin')
thin_border = Border(bb,bb,bb,bb)
thin_border_l = Border(left=bb)
thin_border_r = Border(right=bb)
thin_border_t = Border(top=bb)
thin_border_b = Border(bottom=bb)
thin_border_ltb = Border(left=bb,top=bb,bottom=bb)
thin_border_tb = Border(top=bb,bottom=bb)
thin_border_rtb = Border(right=bb,top=bb,bottom=bb)
thin_border_tlr = Border(top=bb,left=bb,right=bb)
thin_border_blr = Border(bottom=bb,left=bb,right=bb)
thin_border_lr = Border(left=bb,right=bb)
thin_border_lt = Border(left=bb,top=bb) 
thin_border_rt = Border(right=bb,top=bb)
thin_border_lb = Border(left=bb,bottom=bb)
thin_border_rb = Border(right=bb,bottom=bb)

#?for entire_data famcut, ins ....
entire_data = {
    "sheet_content": {},
    "validated_items":{}
}

#?for Placing of data, PlaceData
lastColumns = [['Validation Result', 'Remarks'],[25,50]]
hdrc= [['Severity', 'Message', 'Category', 'Check', 'object'], [10,60,23,60,25]]
hobj1= [['Name','EPN','Type','Group','Mat Code','Include On BOM','Suggested SO Description','Suggested SO PN'], [15,15,15,15,40,40,40,40]]
hobj2= [['Name','EPN','Type','Group','Include On BOM'], [15,15,15,15,40]]
hobj21= [['Name','EPN','Type','Group','Include On BOM','Module Owned'], [15,15,15,15,40,40]]
hobj3= [['Name','EPN','Type','Group','Include On BOM','AKU Comments'], [15,15,15,15,40, 40]]
hobj4= [['Derivative PN:Revision','Harness Size','Total Tape QTY (Meter)','Max Allowable Usage','AKU Comments'], [15,15,15,15,40]]
hobj5= [['Name','EPN','Include On Cut Chart','Is Assembly','AKU Comments'], [15,15,15,15,40]]
hobj6= [['Name','EPN','Type','Mat Code','Owner','Owner Type Code','Usage','AKU Comments'], [15,15,15,15,40,40,40,40]]
hobj7= [['Name','EPN','Type','Group','Mat Code','Include On BOM','AKU Comments'], [15,15,15,15,40,40,40]]
hins=[]

ws_start_row = 9

# Misc
easterEggClickCount =None

# DRC
headerTitle = 'ISSUES NEED TO FIX IN YOUR DRC: '

# FAMCUT
fill_color_famcutCover = PatternFill('solid', start_color='FFFAEB')

# OBJECT
fill_color_objHeader1 = PatternFill('solid', start_color='BFBFBF')
fill_color_objHeader2 = PatternFill('solid', start_color='66FF66')
fill_color_objBg = PatternFill('solid', start_color='F2F2F2')

# INSULATION
fill_color_insuHeader1 = PatternFill('solid', start_color='FFFF00')

#endregion



#!Codes for the User interface. <<<<<
#region Codes for the user interface.

def browseFilesMain():
    global filenames, internalNumberAndIssue,insuHarnessDescription, harnessPartnumber


    def checkDrcFile(drcl):
        header = ['Severity', 'Message', 'Category', 'Check', 'Design/BuildList', 'Object']
        try:
            if str(drcl[0][0]).lower() == str(header[0]).lower() and str(drcl[0][1]).lower() == str(header[1]).lower() and str(drcl[0][2]).lower() == str(header[2]).lower() and str(drcl[0][3]).lower() == str(header[3]).lower() and str(drcl[0][4]).lower() == str(header[4]).lower() and str(drcl[0][5]).lower() == str(header[5]).lower():
                return False
            else: return True
        except: return True

    def rowFinder(wbst, rowToFind, colToFind, valueCriteria=None):
        for x in range(1,250):
            rv = wbst.cell(x,1).value
            if rv == rowToFind:
                for y in range(1, wbst.max_column):
                    cv = wbst.cell(x,y).value
                    if cv == colToFind:
                        if valueCriteria == None: return True
                        else:
                            for z in range(x+1,100):
                                if type(wbst.cell(z,y).fill.fgColor.value)==int:
                                    break
                                fv = wbst.cell(z,y).value
                                if fv not in [None, '']:
                                    checkfv1 = fv.find(valueCriteria)
                                    checkfv2 = fv.find(" ")
                                    if checkfv1 != -1:
                                        return True
                                    elif checkfv2 != -1:
                                        return True
                                    else: break
        return False

    try:
        filename1 = filedialog.askopenfiles(initialdir = "/áéá", title = "Select a File", filetypes=[("Excel files", "*.csv; *.xlsx")])
        filenames = [f.name for f in filename1]
        if filenames != []:
            #check each report base on their indication of report type (see NOTES.txt for the details)
            #Then place it on their respective Labels to show the link.
            
            for i, fl in enumerate(filenames):
                flext = os.path.splitext(fl)[1]
                if flext == ".csv":
                        with open(fl, encoding="utf8") as f: 
                            try:
                                reader = csv.reader(f, delimiter=',')
                                drc_list = list(reader)
                                res =checkDrcFile(drc_list)
                                if res == True:
                                    label_status.configure(text='Error: Invalid file selected.', fg='red')
                                    return None
                                else:
                                    label_DRC_path.configure(text=fl)
                                    label_DRC_status.configure(text='✔️')
                            except:
                                label_status.configure(text='Error: Invalid file selected.', fg='red')
                                return None
                else:
                    cwb = openpyxl.load_workbook(fl)
                    cwbs = cwb.worksheets[0]
                    repType = cwbs.cell(1,1).value
                    if repType == repType_famcut:  #!review famucut if used the correct format
                        if rowFinder(cwbs, 'Wire Nb', 'Wire Spec','-'):
                            internalNumberAndIssue[0] = f'famcutRep\t~{cwbs[family_cutsheet_intNum].value}:{cwbs[family_cutsheet_intIss].value}'
                            label_famcut_path.configure(text=fl)
                            label_famcut_status.configure(text='✔️')
                        else:
                            mb.showerror('Invalid Report Format', 'Invalid Family Cutting list Report format\n\nPlease select "Wire Spec" as wire spec value in the LMI Report Option.')
                    if repType == repType_object:
                        internalNumberAndIssue[1] = f'ObjectRep\t~{cwbs[object_report_intNum].value}:{cwbs[object_report_intIss].value}'
                        label_objRep_path.configure(text=fl)
                        label_objRep_status.configure(text='✔️')
                    if repType == repType_insulation:
                        if rowFinder(cwb.worksheets[1], 'Route', 'Unmodified Length'):
                            internalNumberAndIssue[2] = f'InsulationRep\t~{cwbs[insulation_report_intNum].value}:{cwbs[insulation_report_intIss].value}'
                            insuHarnessDescription = cwbs['C10'].value #!Temporary need to find the efficient way to get the harness description
                            label_insu_path.configure(text=fl)
                            label_insu_status.configure(text='✔️')
                        else:
                            mb.showerror('Invalid Report Format', 'Invalid Insulation Report format\n\nMust check the "Include Additional Properties" in LMI Report Option.')

            #check if internal number and issue is match accross all 3 reports.
            checkReportDetailsMatch = [crd for crd in internalNumberAndIssue if internalNumberAndIssue[0].split('~')[1]!= crd.split('~')[1] and crd!=None]
            if checkReportDetailsMatch != []:
                jointext = "\n".join(internalNumberAndIssue)
                mb.showwarning("Invalid selection", f'Report Internal number or issue Mismatch.\n\n{jointext}\n\nPlease select the correct report with the same Internal Number and Internal issue.')
                clear_selected('err')
            else:
                harnessPartnumber = internalNumberAndIssue[0].split('~')[1].split(':')[0]
            if label_famcut_path.cget("text") !=" " and label_objRep_path.cget("text") != " " and label_insu_path.cget("text") != " " and label_DRC_path.cget("text") != " " and harnSize.get()!=0 and clicked1.get()!='--':
                button_run.configure(state=NORMAL, bg='#C9FBD6')
                label_status.configure(text='Click run to continue...', fg='black')
    except Exception as e:
        print(e)
        return None
    
def clear_selected(sel):
    def clearing():
        global internalNumberAndIssue
        clicked1.set('--')
        harnSize.set(0)
        label_DRC_path.configure(text=" ")
        label_famcut_path.configure(text=" ")
        label_objRep_path.configure(text=" ")
        label_insu_path.configure(text=" ")

        label_DRC_status.configure(text=" ")
        label_famcut_status.configure(text=" ")
        label_objRep_status.configure(text=" ")
        label_insu_status.configure(text=" ")
        label_status.configure(text="Select the required files then hit run", fg='black')
        button_run.configure(state=DISABLED, bg='#EAEAEA')
        internalNumberAndIssue = [None, None, None] #!famcut, object, insulation

    if sel == "AuditRep":
        if label_famcut_path.cget("text") !=" " or label_objRep_path.cget("text") != " " or label_insu_path.cget("text") != " " or label_DRC_path.cget("text") != " ":
            res = mb.askquestion("Clear Audit reports", "(All) Audit Reports will be removed, Do you want to continue?") 
            if res == 'yes':
                clearing()
            else:
                return None
        else:
            res = mb.showinfo('Information',"No Audit files to remove.") 
    elif sel == 'err':
        clearing()
    else:
        if label_cmprTo_path.cget('text') != " ":
            res = mb.askquestion("Clear Audit reports", "Compare to file will be removed, Do want to continue?") 
            if res == 'yes':
                label_cmprTo_path.configure(text=' ')
            else:
                return None
        else:
            res = mb.showinfo('Information',"No \"Compare to\" files to remove.") 

def validateWhenClicked(event=None):
    if label_famcut_path.cget("text") !=" " and label_objRep_path.cget("text") != " " and label_insu_path.cget("text") != " " and label_DRC_path.cget("text") != " " and harnSize.get()!=0 and clicked1.get()!='--':
                    button_run.configure(state=NORMAL, bg='#C9FBD6')
                    label_status.configure(text='Click run to continue...', fg='black')

def browseFileCompare():
    filename2 = filedialog.askopenfile(initialdir = "/áéá", title = "Select a File", filetypes=[("Excel files", "*.xlsx")])
    ccwb = openpyxl.load_workbook(filename2.name)
    try:
        ccwbs = ccwb['Main']
        ccwbs_header = ccwbs.cell(1,1).value
        if ccwbs_header in ("DRC COMPARISON REPORT", "DRC REPORT", "REPORT AUDIT RESULT", "REPORT AUDIT COMPARISON RESULT"):
            label_cmprTo_path.configure(text=filename2.name)
        else:
            mb.showwarning("Invalid", "Invalid \"Compare to\" file selected!")
    except:
        mb.showwarning("Invalid selection", "Invalid \"Compare to\" file selected!")

#endregion


#!Codes for the Audit <<<<<
#region Main codes

def initialize(mode=None):
    global wb, ws, wsvi,referenceSheetName, fname, general_reference
    global object_report_reference_path,Insulation_report_overlap_distBetPercent,Insulation_report_spiral_distBetPercent,drop_down_plant_list
    global object_report_intNum, family_cutsheet_intNum, insulation_report_intNum, number_of_turns
    global object_report_intIss, family_cutsheet_intIss, insulation_report_intIss
    global withCompare, toComp, oldUser
    try:
        wb = openpyxl.load_workbook(referenceFile)
        referenceSheetName = "Main"
        ws =wb[referenceSheetName]
        wsvi = wb['Validated items']

        wb.security = WorkbookProtection(workbookPassword=wb_password, lockStructure=True)
        ws.protection.password = wb_password
        ws.protection.sheet = True
        ws.protection.enable()

        now = datetime.now()
        dt_string = now.strftime("%d/%m/%Y %H:%M:%S")

        ws.cell(1,13).value = f"*Extracted from OTA Version {app_version}" #!temporary adding OTA version in the document for tracking purposes.
        ws.cell(1,13).font = Font(color='808080', size='9', italic=True) #!temporary adding OTA version in the document for tracking purposes.

        if mode == 1:
            #* prepare the WB for reporting.
            withCompare = False
            compare_to_file = label_cmprTo_path['text']
            if compare_to_file != " ":
                try:
                    toComp = openpyxl.load_workbook(compare_to_file)
                    toComp_ws = toComp['Main']
                    userCheck1 = toComp_ws.cell(2,1).value #get username (old version)
                    userCheck2 = toComp_ws.cell(1,5).value #get username (New version)

                    #check user name
                    if userCheck1.find("user") != -1:
                        oldUser = userCheck1[(userCheck1.find("user"))+5:]
                    elif userCheck2.find("user") != -1:
                        oldUser = userCheck2[(userCheck2.find("user"))+5:]
                    else: oldUser = '*unable to get username'

                    if 'Errors/Warnings detected' in (toComp_ws.cell(4,1).value, toComp_ws.cell(7,1).value):
                        withCompare = True
                        headerName = "REPORT AUDIT COMPARISON RESULT"
                        ws.cell(2,5).value = f'Previous Result: {os.path.basename(compare_to_file)} (user: {oldUser})'
                    else:
                        label_status.configure(text='Error: Invalid "Compare to" file! ', fg='red')
                        return None
                except Exception as e:
                    label_status.configure(text='Error: Invalid "Compare to" file! ', fg='red')
                    return None
            else:
                headerName = "REPORT AUDIT RESULT"
            
            ws.cell(1,1).value = headerName
            ws.cell(1,1).font = Font(size='14',bold=True)
            ws.cell(1,5).value = f'Created: {dt_string} | user: {username} | '

            del wb['REFERENCE']

        else:
            #*get the references in the reference sheet
            general_reference = []
            wrs = wb['REFERENCE']
            for gr in range(3, wrs.max_row+1):
                if wrs.cell(gr,1).value != None: 
                    general_reference.append([wrs.cell(gr,grc).value for grc in range(1,wrs.max_column+1)])
                else: break
            
            #*list all the references
            general_reference = [dict(zip(general_reference[0],v)) for v in general_reference[1:]]
            object_report_reference_path = general_reference[[i for i,x in enumerate(general_reference) if x['Report'] =='Object Report'][0]]['Path']
            Insulation_report_overlap_distBetPercent = [[x["Plant"],x['Program'],x['overlap_distance_between_percentage']] for x in general_reference if x['Report']=='Insulation Report' and x['Plant']!=None]
            Insulation_report_spiral_distBetPercent = [[x["Plant"],x['Program'],x['spiral_distance_between_percentage']] for x in general_reference if x['Report']=='Insulation Report' and x['Plant']!=None]
            number_of_turns = [[x["Plant"],x['Program'],x['number_of_turns']] for x in general_reference if x['Report']=='Insulation Report' and x['Plant']!=None]
            drop_down_plant_list = list(dict.fromkeys([x['Plant'] for x in general_reference if x['Plant']!=None]))
            object_report_intNum = general_reference[[i for i,x in enumerate(general_reference) if x['Report'] =='Object Report' and x['internal_number']!=None][0]]['internal_number']
            family_cutsheet_intNum = general_reference[[i for i,x in enumerate(general_reference) if x['Report'] =='Family Cut Sheet' and x['internal_number']!=None][0]]['internal_number']
            insulation_report_intNum = general_reference[[i for i,x in enumerate(general_reference) if x['Report'] =='Insulation Report' and x['internal_number']!=None][0]]['internal_number']
            object_report_intIss = general_reference[[i for i,x in enumerate(general_reference) if x['Report'] =='Object Report' and x['internal_number']!=None][0]]['internal_issue']
            family_cutsheet_intIss = general_reference[[i for i,x in enumerate(general_reference) if x['Report'] =='Family Cut Sheet' and x['internal_number']!=None][0]]['internal_issue']
            insulation_report_intIss = general_reference[[i for i,x in enumerate(general_reference) if x['Report'] =='Insulation Report' and x['internal_number']!=None][0]]['internal_issue']
    except:
        # label_status.configure(text='Error: Unable to fetch the reference file.', fg='red')
        # return None
        mb.showerror('File not found!',f'[{mode if not None else 0}] Error: Unable to fetch the reference file!\n\nOne Time Auditor Reference file not found.')
        sys.exit(0)

def keyCode():

    #>> P H A S E 1 << #comment if for testing XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX
    global threadProcessing
    global famcut, famcutSheet, reporthighlightsSheetName, ws_famcut, ws_fam_high, famcutContent
    global objectRep, objSheet, objContent
    global insuContent

    try:
        #report status
        button_controls1_browse.configure(state=DISABLED)
        button_controls1_clear.configure(state=DISABLED)
        button_cmprTo_browse.configure(state=DISABLED)
        button_cmprTo_clear.configure(state=DISABLED)
        button_run.configure(state=DISABLED)

        label_DRC_status.configure(text='Processing ⌛')
        label_famcut_status.configure(text='Processing ⌛')
        label_insu_status.configure(text='Processing ⌛')
        label_objRep_status.configure(text='Processing ⌛')
        label_status.configure(text='Please wait... ', fg='blue')
        root.update_idletasks()
        
        initialize(1) #!remove pre declared workbooks
        # root.after(100, checkStatus(threadProcessing))
        threadProcessing = threading.Thread(target=processings, name='processings')
        threadProcessing.start()
        root.after(100, checkStatus)

    except Exception as error:
        mb.showinfo('An Error occurred',error) 

def checkStatus():
    if not threadProcessing.is_alive():
        keyCode2()
    else:
        if label_status.cget('text') == 'Please wait':
            texts = 'Please wait •'
        elif label_status.cget('text') == 'Please wait •':
            texts = 'Please wait • •'
        elif label_status.cget('text') == 'Please wait • •':
            texts = 'Please wait • • •'
        else: texts = 'Please wait'
        label_status.configure(text=texts, fg='blue')
        root.after(100, checkStatus)

def keyCode2():
    global thr1drc, thr1fam, thr1obj, thr1ins
        
    thr1drc = threading.Thread(target=drcCode, name='drcCode')
    thr1fam = threading.Thread(target=famCode, name='famCode')
    thr1obj = threading.Thread(target=objCode, name='objCode')
    thr1ins = threading.Thread(target=insCode, name='insCode')
    thr1drc.start()
    thr1fam.start()
    thr1obj.start()
    thr1ins.start()
    root.after(100, checkStatus2)

def checkStatus2():
    ct = thr1drc.is_alive() or thr1fam.is_alive() or thr1obj.is_alive() or thr1ins.is_alive() 
    if not ct:
        keyCode3()
    else:
        if label_status.cget('text') == 'Processing':
            texts = 'Processing •'
        elif label_status.cget('text') == 'Processing •':
            texts = 'Processing • •'
        elif label_status.cget('text') == 'Processing • •':
            texts = 'Processing • • •'
        else: texts = 'Processing'
        label_status.configure(text=texts, fg='blue')
        root.after(100, checkStatus2)

def keyCode3():
    global thrSpecial
    thrSpecial = threading.Thread(target=othersCode, name='othersCode')
    thrSpecial.start()
    root.after(100, checkStatus3)

def checkStatus3():
    if not thrSpecial.is_alive():
        keyCodeF()
    else:
        if label_status.cget('text') == 'Processing':
            texts = 'Processing •'
        elif label_status.cget('text') == 'Processing •':
            texts = 'Processing • •'
        elif label_status.cget('text') == 'Processing • •':
            texts = 'Processing • • •'
        else: texts = 'Processing'
        label_status.configure(text=texts, fg='blue')
        root.after(100, checkStatus3)

def processings():

    def copy_sheet(source_sheet, target_sheet):
        copy_cells(source_sheet, target_sheet)  # copy all the cel values and styles
        copy_sheet_attributes(source_sheet, target_sheet)
    def copy_sheet_attributes(source_sheet, target_sheet):
        target_sheet.sheet_format = copy(source_sheet.sheet_format)
        target_sheet.sheet_properties = copy(source_sheet.sheet_properties)
        target_sheet.merged_cells = copy(source_sheet.merged_cells)
        target_sheet.page_margins = copy(source_sheet.page_margins)
        target_sheet.freeze_panes = copy(source_sheet.freeze_panes)

        # set row dimensions
        # So you cannot copy the row_dimensions attribute. Does not work (because of meta data in the attribute I think). So we copy every row's row_dimensions. That seems to work.
        for rn in range(len(source_sheet.row_dimensions)):
            target_sheet.row_dimensions[rn] = copy(source_sheet.row_dimensions[rn])
        if source_sheet.sheet_format.defaultColWidth is None:
            print('Unable to copy default column wide')
        else:
            target_sheet.sheet_format.defaultColWidth = copy(source_sheet.sheet_format.defaultColWidth)

        # set specific column width and hidden property
        # we cannot copy the entire column_dimensions attribute so we copy selected attributes
        for key, value in source_sheet.column_dimensions.items():
            target_sheet.column_dimensions[key].min = copy(source_sheet.column_dimensions[key].min)   # Excel actually groups multiple columns under 1 key. Use the min max attribute to also group the columns in the targetSheet
            target_sheet.column_dimensions[key].max = copy(source_sheet.column_dimensions[key].max)  # https://stackoverflow.com/questions/36417278/openpyxl-can-not-read-consecutive-hidden-columns discussed the issue. Note that this is also the case for the width, not onl;y the hidden property
            target_sheet.column_dimensions[key].width = copy(source_sheet.column_dimensions[key].width) # set width for every column
            target_sheet.column_dimensions[key].hidden = copy(source_sheet.column_dimensions[key].hidden)
    def copy_cells(source_sheet, target_sheet):
        for (row, col), source_cell in source_sheet._cells.items():
            target_cell = target_sheet.cell(column=col, row=row)
            target_cell._value = source_cell._value
            target_cell.data_type = source_cell.data_type
            if source_cell.has_style:
                target_cell.font = copy(source_cell.font)
                target_cell.border = copy(source_cell.border)
                target_cell.fill = copy(source_cell.fill)
                target_cell.number_format = copy(source_cell.number_format)
                target_cell.protection = copy(source_cell.protection)
                target_cell.alignment = copy(source_cell.alignment)
            if source_cell.hyperlink:
                target_cell._hyperlink = copy(source_cell.hyperlink)
            if source_cell.comment:
                target_cell.comment = copy(source_cell.comment)

    def inputsFam():
        global famcut, famcutSheet, reporthighlightsSheetName, ws_famcut, ws_fam_high, famcutContent

        famcut = openpyxl.load_workbook(label_famcut_path['text'])
        famcutSheet = famcut.worksheets[0]

        reporthighlightsSheetName = 'Report Highlight (Cutsheet)'
        ws_famcut = wb[reporthighlightsSheetName]
        copy_sheet(famcutSheet, ws_famcut)
        
        ws_fam_high = wb[reporthighlightsSheetName]
        ws_fam_high.sheet_properties.tabColor = 'FFFF00'


        read_file = pd.read_excel (label_famcut_path['text'], index_col=None,header=None, dtype=str)
        famcutContent =pd.DataFrame(index=range(read_file.shape[0]+1),columns=range(read_file.shape[1]+1))
        famcutContent.iloc[1:,1:]=read_file.values
        famcutContent = famcutContent.fillna("")
        famcutContent = famcutContent.astype(str)

        ws.cell(3,2).value = f'=HYPERLINK(\"{label_famcut_path.cget("text")}\")' #add link in Main sheet
        ws.cell(3,2).font = Font(color='0000EE',underline=SINGLE, size=8) #add link in Main sheet
    def inputsObj():
        global objectRep, objSheet, objContent

        objectRep = openpyxl.load_workbook(label_objRep_path['text'])
        objSheet = objectRep.worksheets[0]

        #get the object report content
        read_file = pd.read_excel (label_objRep_path['text'], index_col=None,header=None, dtype=str, sheet_name='Detail')
        objContent =pd.DataFrame(index=range(read_file.shape[0]+1),columns=range(read_file.shape[1]+1))
        objContent.iloc[1:,1:]=read_file.values
        objContent = objContent.fillna("")
        objContent = objContent.astype(str)

        ws.cell(4,2).value = f'=HYPERLINK(\"{label_objRep_path.cget("text")}\")' #add link in Main sheet
        ws.cell(4,2).font = Font(color='0000EE',underline=SINGLE, size=8) #add link in Main sheet
    def inputsIns():
        global insSheet, insSheetName, insAuditSummary, ws_ins, ws_insSum, insuContent

        ins = openpyxl.load_workbook(label_insu_path['text'])

        read_file = pd.read_excel (label_insu_path['text'], index_col=None,header=None, dtype=str, sheet_name='Insulation Details')
        insuContent =pd.DataFrame(index=range(read_file.shape[0]+1),columns=range(read_file.shape[1]+1))
        insuContent.iloc[1:,1:]=read_file.values
        insuContent = insuContent.fillna("")
        insuContent = insuContent.astype(str)

        ws.cell(5,2).value = f'=HYPERLINK(\"{label_insu_path.cget("text")}\")' #add link in Main sheet
        ws.cell(5,2).font = Font(color='0000EE',underline=SINGLE, size=8) #add link in Main sheet
    def inputsDrc():
        global drc_list

        with open(label_DRC_path.cget('text'), encoding="utf8") as f: 
            try:
                reader = csv.reader(f, delimiter=',')
                drc_list = list(reader)

                ws.cell(1,5).value = f'{ws.cell(1,5).value}Design: {str(drc_list[1][4])}' #add design name from DRC

                ws.cell(2,2).value = f'=HYPERLINK(\"{label_DRC_path.cget("text")}\")' #add link in Main sheet
                ws.cell(2,2).font = Font(color='0000EE',underline=SINGLE, size=8) #add link in Main sheet

            except:
                label_status.configure(text='Error: Invalid file selected.', fg='red')
                return None
    
    try:
        inputsFam()
        inputsObj()
        inputsIns()
        inputsDrc()
        print('hey')
    except Exception as error:
        mb.showinfo('An Error occurred',error) 

def keyCodeF():

    def replaceMany(forbiddenChars,replaceTo,text):
        for c in forbiddenChars:
            text = text.replace(c,replaceTo)
        return text
    
    def saving():
        save_here = os.path.dirname(label_DRC_path.cget('text'))
        now = datetime.now()
        suffixer = now.strftime("%Y%m%d_%H%M%S")
        try:
            harnessFamily = replaceMany('\/:*?<>|"', "-", insuHarnessDescription)
            if len(harnessFamily) > 30: 
                harnessFamily = harnessFamily[len(harnessFamily)-30:]
                mb.showwarning("Warning", "Harness family name exceeds 30 characters.\n harness family name will be automatically reduce to 30 chars.\n\n click OK to continue.")
            global fname
            fname = save_here + '/AuditResult_' + harnessFamily + '_' + harnessPartnumber + '_' + suffixer + '.xlsx'
            wb.save(fname)
        except:
            mb.showwarning("Warning", "Error occured due to the harness family or harness pn format.\n\nclick OK to continue.")
            fname = save_here + '/AuditResult_HARNESS' + '_' + suffixer + '.xlsx'
            wb.save()
    
    def openFile():
        try:
            global fname
            label_status.configure(text='Opening Report....', fg='blue')
            time.sleep(1.5)
            os.startfile(os.path.normpath(fname))
            label_status.configure(text='Done!', fg='green')
        except:
            label_status.configure(text='Error: Cannot open file.', fg='red')
    
    def logUser():
        try:
            def write_json(new_data, filename=userLogFile):
                with open(filename, 'r+') as file:
                        file_data = json.load(file)
                        file_data.append(new_data)
                        file.seek(0)
                        json.dump(file_data, file)

            dt = datetime.now()
            dt_str = dt.strftime("%Y-%m-%d %H:%M:%S")
            y ={
                'version:':app_version,
                'username':username, 
                'plant':clicked1.get(),
                'size': 'sm' if harnSize.get() ==2 else 'b',
                'extracted': dt_str, 
                'drc':label_DRC_path['text'],
                'famcut': label_famcut_path['text'],
                'objectRep': label_objRep_path['text'],
                'insulationRep': label_insu_path['text']
            }
            write_json(y)
        except:
            pass
    
    label_status.configure(text='Generating Report...', fg='blue')
    root.update_idletasks()
    placeData()
    if islogUser:
        logUser()
    if isSaving:
        saving()
    if isOpenFile:
        openFile()
    label_status.configure(text='Opening...', fg='blue')
    root.update_idletasks()
    time.sleep(1)
    button_controls1_browse.configure(state=NORMAL)
    button_controls1_clear.configure(state=NORMAL)
    button_cmprTo_browse.configure(state=NORMAL)
    button_cmprTo_clear.configure(state=NORMAL)
    button_run.configure(state=NORMAL)
    label_status.configure(text='Done!', fg='Green')

def placeData(): #?place data to all sheets coming from dictionary entry/entire_data
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    fill_color = PatternFill('solid', start_color=headerColor)
    fill_color_header = PatternFill('solid', start_color='D9D9D9')
    goodstt = DifferentialStyle(font=Font(color="006100"), fill=PatternFill(bgColor="C6EFCE"))
    badstt = DifferentialStyle(font=Font(color="9C0006"), fill=PatternFill(bgColor="FFC7CE"))
    neutralstt = DifferentialStyle(font=Font(color="9C6500"), fill=PatternFill(bgColor="FFEB9C"))
    goodsttRule = Rule(type="containsText", operator="containsText", text="Validated", dxf=goodstt)
    badsttRule = Rule(type="containsText", operator="containsText", text="With Pending Item(s)", dxf=badstt)
    neutralsttRule = Rule(type="containsText", operator="containsText", text="Please validate all items", dxf=neutralstt)
    goodsttRule.formula = ['IF(G9="Validated",TRUE,FALSE)']
    badsttRule.formula = ['IF(G9="With Pending Item(s)",TRUE,FALSE)']
    neutralsttRule.formula = ['IF(G9="Please validate all items",TRUE,FALSE)']
    ws.conditional_formatting.add(f'G9:G{ws.max_row}', goodsttRule)
    ws.conditional_formatting.add(f'G9:G{ws.max_row}', badsttRule)
    ws.conditional_formatting.add(f'G9:G{ws.max_row}', neutralsttRule)


    def n2a(num):
        letters = ''
        while num:
            mod = (num - 1) % 26
            letters += chr(mod + 65)
            num = (num - 1) // 26
        return ''.join(reversed(letters))
    
    if withCompare:
        for sheetsName in list(entire_data['sheet_content'].keys()):
            sheetContent = entire_data['sheet_content'][sheetsName]["data"]
            try:
                toCompSheet = toComp[sheetsName]
                toCompSheet_lrow = toCompSheet.max_row
                for row in reversed(range(1,toCompSheet_lrow+1)): #get the header column "validation result" use it a stop point for comparison.
                    if toCompSheet.cell(row,1).fill.start_color.rgb == headerColor:
                        for hi in range(1,100): 
                            if toCompSheet.cell(row, hi).value == "Validation Result":
                                toCompColumn = hi-1
                                break
                        break
                for row in reversed(range(1,toCompSheet_lrow+1)): #compare toComp (old) vs sheetContent (new)
                    toCompVal = ""
                    for tv in range(1,toCompColumn+1): #complie toComp in one string
                        if toCompSheet.cell(row,tv).fill.start_color.rgb != "00000000": toCompsval = toCompSheet.cell(row,tv).value + "^H" if toCompSheet.cell(row,tv).value != None else ""
                        else: toCompsval = toCompSheet.cell(row,tv).value if toCompSheet.cell(row,tv).value != None else ""
                        toCompVal = toCompVal + toCompsval
                    for scv in sheetContent: #compile sheetContent in on string
                        sheetContentVal = ""
                        for tv in range(1, toCompColumn+1):
                            sheetContentVal = sheetContentVal + scv[tv-1]
                        if toCompVal == sheetContentVal: #compare the results.
                            toCompVR = toCompSheet.cell(row,toCompColumn+1).value          
                            toCompRM = toCompSheet.cell(row,toCompColumn+2).value  
                            if toCompVR == "OK":
                                pass
                            scv.append(toCompVR)
                            scv.append(toCompRM)
                            break

            except:
                pass

    #* loop from the entire_data sheet to sheet
    for swi in list(entire_data['sheet_content'].keys()):
        sheet_content = entire_data['sheet_content'][swi]
        this_sheet = wb[swi]
        head = this_sheet['A'+ str((this_sheet.max_row)+3)]
        head.value = headerTitle + sheet_content['issue']
        head.font = Font(color='FF0000', size='27',bold=True, italic=True)

        #*check blank columns from Data list, so it would not be included in the columns.
        # blank_col = np.array(sheet_content['data'])
        # blank_columns = np.all(blank_col == '', axis = 0)
        # blank_column_indices = np.where(blank_columns)[0]

        #*Add the header per type of reports DRC/FAMCUT...
        hdr= this_sheet.max_row
        indexi = 0
        for val in sheet_content['kind'][0]: #main header
            this_sheet.cell(hdr+1, indexi + 1).value = val
            this_sheet.cell(hdr+1, indexi + 1).border = thin_border
            this_sheet.cell(hdr+1, indexi + 1).fill = fill_color
            this_sheet.cell(hdr+1, indexi + 1).font = Font(color='FFFFFF', size='12',bold=True)
            this_sheet.column_dimensions[get_column_letter(indexi + 1)].width = (sheet_content['kind'][1])[indexi]
            indexi +=1
        for lci, col2 in enumerate(lastColumns[0]): #last 2 columns
                this_sheet.cell(hdr+1, indexi +1).value = col2
                this_sheet.cell(hdr+1, indexi +1).border = thin_border
                this_sheet.cell(hdr+1, indexi +1).fill = fill_color
                this_sheet.cell(hdr+1, indexi +1).font = Font(color='FFFFFF', size='12',bold=True)
                this_sheet.column_dimensions[get_column_letter(indexi + 1)].width = lastColumns[1][lci]
                indexi+=1

        #*Add formatting in row_data section per cell.
        rowIndex = hdr+2
        data = sheet_content['data']
        for i in range(rowIndex, len(data) + rowIndex):
            for j in range(1, len(sheet_content['kind'][1]) + len(lastColumns[0]) +1):
                this_sheet.cell(i,j).border = thin_border

        #*Add the data per issue
        for row in range(len(data)):
            colIndex = 1
            for col in range(len(data[row])):
                #*Add Highlights in the Per sheet issue
                if "^H" in str(data[row][col]) : #?Added ^H at the end of the data to indicate that this is the highlighted part.
                    this_sheet.cell(rowIndex, colIndex).value = (str(data[row][col]).split("^"))[0]
                    this_sheet.cell(rowIndex, colIndex).fill = redFill
                else:
                    this_sheet.cell(rowIndex, colIndex).value = data[row][col]
                colIndex+=1
            rowIndex+=1
        

        #*formula in the main page or sheet
        cellOfDataValidation = n2a(len(sheet_content['kind'][1]) + len(lastColumns[0]) -1)
        cellOfRemarks = n2a(len(sheet_content['kind'][1]))
        upper = hdr+2
        lower = (hdr+1) + len(data)
        for i in range(1,ws.max_row+1):
            if ws.cell(i,1).value == swi:
                ws.cell(i,7).value = f"=IF(COUNTA('{swi}'!A{upper}:A{lower})=COUNTIF('{swi}'!{cellOfDataValidation}{upper}:{cellOfDataValidation}{lower},\"ok\"),\"Validated\",IF(COUNTBLANK('{swi}'!{cellOfDataValidation}{upper}:{cellOfDataValidation}{lower})<>0,\"Please validate all items\",\"With Pending Item(s)\"))"

                data_val = DataValidation(type='list', formula1='"OK, Pending"')
                this_sheet.add_data_validation(data_val)

                for thisRow in range(upper, lower + 1):
                    data_val.add(this_sheet[f'{cellOfDataValidation}{thisRow}'])
                    cell1 = this_sheet[f'{cellOfDataValidation}{thisRow}']
                    cell2 = this_sheet[f'{cellOfRemarks}{thisRow}']
                    cell1.protection = Protection(locked=False)
                    cell2.protection = Protection(locked=False)
                break

        this_sheet.auto_filter.ref = f'A{hdr+1}:AZ{hdr+1}'

        #*Conditional formatting For reference sheets like A1 A2 A3...
        #Add the formatting on the reference sheet Yellow for non-OK and NOK, green for OK and red for NOK.
        if swi == "A3":
            print(1)
        goodRule = Rule(type="containsText", operator="containsText", text="OK", dxf=goodstt)
        badRule = Rule(type="containsText", operator="containsText", text="Pending", dxf=badstt)
        neuRule = Rule(type="containsText", operator="containsText", text="0", dxf=neutralstt)
        gr = f'IF({cellOfDataValidation}{upper}="OK",TRUE,FALSE)'
        br = f'IF({cellOfDataValidation}{upper}="Pending",TRUE,FALSE)'
        nr = f'IF({cellOfDataValidation}{upper}="",TRUE,FALSE)'
        goodRule.formula = [gr]
        badRule.formula = [br]
        neuRule.formula = [nr]
        if swi == "C19":
            print("wait!")
        this_sheet.conditional_formatting.add(f'{cellOfDataValidation}{upper}:{cellOfDataValidation}{lower}', goodRule)
        this_sheet.conditional_formatting.add(f'{cellOfDataValidation}{upper}:{cellOfDataValidation}{lower}', badRule)
        this_sheet.conditional_formatting.add(f'{cellOfDataValidation}{upper}:{cellOfDataValidation}{lower}', neuRule)

        this_sheet.protection.enabled =True
        this_sheet.protection.password = wb_password
        this_sheet.protection.autoFilter = False
        protect = this_sheet.protection
        protect.formatColumns =False

    #*Remove "No issue" sheet and row from the main sheet.
    wb_sheet = wb.sheetnames
    wb_sheets_to_delete = wb_sheet
    [wb_sheets_to_delete.remove(x) for x in wb_sheet if wb[x].sheet_properties.tabColor != None]
    [wb_sheets_to_delete.remove(y) for y in list(entire_data['sheet_content'].keys())]
    wb_sheets_to_delete.remove('Main')
    for sheet in wb_sheets_to_delete:
        for sr in range(1,ws.max_row+1):
            if ws.cell(sr,1).value == sheet: ws.row_dimensions[sr].hidden = True
        del wb[sheet]

def dictionaryEntry(sheetName, row_data, message = None, reportKind = None, issueName = None): #?main function that gets all the information
    global entire_data
    if sheetName != "Validated items":
        entire_data["sheet_content"][sheetName] = {
            'data': row_data,
            'message': message,
            'kind': reportKind,
            'issue': issueName
        }
    else:
        entire_data["validated_items"] ={
            'data': row_data,
            'kind': reportKind
        }

def easterEgg(event):
    global easterEggClickCount
    if easterEggClickCount == None:easterEggClickCount=1
    else: easterEggClickCount +=1
    if easterEggClickCount==18:
        nwin = Toplevel(root)
        nwin.resizable(False,False)
        nwin.geometry("400x400")
        nwin.attributes('-alpha', 0.8)
        text = r"""
        ⠀⠀⣠⣤⣄⡀⠀⠀⢀⣤⣦⣤⡀⠀⠀⠀⠀⠀
        ⠀⢸⡏⠀⠈⠻⣦⣴⠋⠀⠀⢸⡇⠀⠀⠀⠀⠀
        ⠀⠈⣿⡀⠀⣠⡟⠁⠀⠀⣠⡟⠁⠀⠀⠀⠀⠀
        ⠀⠀⢸⣇⣴⠏⠀⠀⠀⣰⠏⠀⠀⠀⠀⠀⠀⠀
        ⠀⠀⢠⡿⠁⠀⠀⠀⣼⠿⢦⣄⠀⠀⠀⠀⠀⠀
        ⠀⢠⡟⠁⠀⠀⠀⣼⠋⠀⠀⢹⣦⣤⣀⠀⠀⠀
        ⢠⡟⠀⠀⠀⢀⣾⠃⠀⠀⠀⣾⠁⠀⠙⣧⡀⠀
        ⣿⠁⠀⠀⠀⠚⠃⠀⠀⠀⣼⠇⠀⠀⢠⡟⠙⣷
        ⣿⠀⠀⠀⠀⠀⠀⠀⠀⠐⠏⠀⠀⠀⣾⠁⠀⣿
        ⠹⣧⡀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠘⠇⠀⢠⡟
        ⠀⠈⠻⣦⣀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⣾⠃
        ⠀⠀⠀⠀⠙⠻⢦⣤⣀⡀⠀⠀⠀⠀⢀⣴⠏⠀
        ⠀⠀⠀⠀⠀⠀⠀⠀⠉⠙⠛⠛⠛⠛⠋⠁⠀⠀
        """
        Label(nwin, text ="YGSolutions", font=('Roboto',20, 'bold')).pack()
        Label(nwin, text =text, font=('Roboto',10, 'bold')).pack()
        easterEggClickCount = None     

#endregion



#!Codes for the Errors and Warnings <<<<<
#region Codes for the Errors and warnings
def famCode():
    global otherErrors_famcut
    try:
    # if True: #use this to resolve issues.
        famcutHighlights = []
        forLinks = []
        sheetNameAndDescription = []
        otherErrors_famcut = []
        print("famCut copy/transfer to wb and storing, done!")

        fi = famcutContent.get(1).tolist() 
        #*find headers to get the counts
        for ind, v in enumerate(fi):
            if v != 0:
                if v == "Deriv.Int.Nb:": firstDerivative = fi[ind+1]
                if v == "Wire Nb": 
                    lastDerivative = fi[ind-1]
                    wireStart = ind+1
                if v == "Mult.Wire Nb":
                    wireCount = (ind)-wireStart
                    wireEnd = ind-1
                    multiStart = ind+1
                if v == "Sleeve Nb": 
                    multiCount = (ind)-multiStart
                    multiEnd = ind-1
                    sleeveStart = ind+ 1
                if v == "Splice Nb":
                    sleeveCount = (ind)-sleeveStart
                    sleeveEnd = ind-1
                    spliceStart = ind+1
                    spliceEnd = len(fi)-1
                    spliceCount = spliceEnd - spliceStart
                    break

        #region Tool functions
        def checkifHasNoContent(header:int):
            try:
                mustNotBeBlank = famcutContent.values[header+1][1]
                if mustNotBeBlank in ['', 'Mult.Wire Nb', 'Sleeve Nb', 'Splice Nb']: 
                    forLinks.append([1,1])
                    return True
                else: return False
            except:
                forLinks.append([1,1])
                return True
        
        def issuer(table, headerRow, issueRow, issueCol):
            wireRemove = ['T', 'Pack', 'Note 1', 'Note 2', '']
            spliceRemove = ['Pack', 'Note', '']
            sleeveRemove = ['Pack', 'Note', '']
            multicoreRemove = ['Pack','']
            header_new = []
            issueRowFinal = []
            header_old = famcutContent.loc[headerRow,:].values.tolist()
            issueRowlist = famcutContent.loc[issueRow,:].values.tolist()
            if type(issueCol) == int: issueCol = [issueCol]
            for i, ho in enumerate(header_old):
                if table == 'wire':
                    if ho not in wireRemove:
                        if ho == firstDerivative: break
                        elif ho in ['C1', 'C2', 'C3']:
                            if ho == 'C1':
                                header_new.append('Color')
                                if i in issueCol: issueRowFinal.append(issueRowlist[i]+"^H")
                                else: issueRowFinal.append(issueRowlist[i])
                            if ho in ['C2', 'C3'] and issueRowlist[i] != '':
                                issueRowFinal[-1] = f'{issueRowFinal[-1]}/{issueRowlist[i]}'
                        else: 
                            header_new.append(ho)
                            if i in issueCol: issueRowFinal.append(issueRowlist[i]+"^H")
                            else: issueRowFinal.append(issueRowlist[i])
                if table == 'multicore':
                    if ho not in multicoreRemove:
                        if ho == firstDerivative: break
                        else: 
                            header_new.append(ho)
                            if i in issueCol: issueRowFinal.append(issueRowlist[i]+"^H")
                            else: issueRowFinal.append(issueRowlist[i])
                if table == 'splice':
                    if ho not in spliceRemove:
                        if ho == firstDerivative: break
                        else: 
                            header_new.append(ho)
                            if i in issueCol: issueRowFinal.append(issueRowlist[i]+"^H")
                            else: issueRowFinal.append(issueRowlist[i])
                if table == 'sleeve':
                    if ho not in sleeveRemove:
                        if ho == firstDerivative: break
                        else: 
                            header_new.append(ho)
                            if i in issueCol: issueRowFinal.append(issueRowlist[i]+"^H")
                            else: issueRowFinal.append(issueRowlist[i])
            return [issueRowFinal,[header_new, [10 for _ in header_new]]]

        # for sheetNameRow in range(ws_start_row, ws.max_row+1):
        #     sheetName= ws.cell(sheetNameRow, 1).value
        #     sheetDescription = ws.cell(sheetNameRow,4)
        #     sheetNameAndDescription.append([sheetName,sheetDescription])
        # def findTheSheetName(description):
        #     for snad in sheetNameAndDescription:
        #         if description == snad[1]: return snad[0]
        #         else: return None
        #endregion

        #region Error functions
        def error_zeroWireCSA(issue_name, issue_check): #0 Wire CSA/Error on Wire CSA
            if checkifHasNoContent(wireStart): return
            #get header
            fi = famcutContent.loc[wireStart-1,:].values.tolist()
            for ind, i in enumerate(fi):
                if i == "CSA": 
                    col = ind
                    break
            forLinks.append([wireStart,col])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            fi = famcutContent.get(col).tolist() 
            message = 'Wire CSA is 0. Please check!'
            for row in range(wireStart, wireEnd+1):
                if fi[row] == 0 or fi[row] == "0" or fi[row] == None or fi[row] == "0.00":
                    count +=1
                    famcutHighlights.append(f'Error|{row}|{col}|{message}')
                    issuers = issuer('wire', wireStart-1, row, col) #!new new new 2.0
                    row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count

        def error_circuitsWithZeroLength(issue_name): #!Removed Temp: waiting for jera, Circuit(s) with 0 length and Negative value
            if checkifHasNoContent(wireStart): return
            #get header
            fi = famcutContent.loc[wireStart-1,:].values.tolist()
            for ind, i in enumerate(fi):
                if i == "Length": 
                    col = ind
                    break
            forLinks.append([wireStart,col])
            #main
            count = 0
            fi = famcutContent.get(col).tolist() 
            for row in range(wireStart, wireEnd+1):
                if fi[row] == 0 or fi[row] == "0" or int(fi[row]) < 0:
                    count +=1
                    famcutHighlights.append(f'Error|{row}|{col}|Wire {famcutContent.values[row][1]} has Zero or Negative length. Please review!')
            return count

        def error_missingSpliceCoverings(issue_name, issue_check): #Erroneous/missing splice coverings
            if checkifHasNoContent(spliceStart): return
            #get header
            fi = famcutContent.loc[spliceStart-1,:].values.tolist()
            for ind, i in enumerate(fi):
                if i == "Extra Component PN": 
                    col = ind
                    break
            forLinks.append([spliceStart,col])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            fi = famcutContent.get(col).tolist() 
            for row in range(spliceStart, spliceEnd+1):
                if fi[row] == None or fi[row] == "" or len(fi[row]) > 9:
                    count +=1
                    famcutHighlights.append(f'Error|{row}|{col}|Please check covering for splice: {famcutContent.values[row][1]}')
                    issuers = issuer('splice', spliceStart-1, row, col) #!new new new 2.0
                    row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count
        
        def error_erroneousSplicePN(issue_name, issue_check): #Erroneous Splice PN used  (Be sure to check full comment)
            #nugget size less than 0.67 and usonic having a ckt length less than 500
            if checkifHasNoContent(spliceStart): return
            #get header
            cola = None
            fi1 = famcutContent.loc[wireStart-1,:].values.tolist()
            fi2 = famcutContent.loc[spliceStart-1,:].values.tolist()
            for ind, i in enumerate(fi1): 
                if i == "Length": 
                    col = ind
                    break
            for ind, i in enumerate(fi2): 
                if i == 'Int.PN':
                    colp = ind
                if i == 'CSA Total':
                    colt = ind
                if i == "L1" or i == "R1":
                    if cola == None: 
                        cola = ind
                if i == firstDerivative:
                    colb = ind-1
                    break
            forLinks.append([spliceStart,colp])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            data = []
            fi3 = famcutContent.get(col).tolist() 
            for row in range(wireStart, wireEnd+1):
                if float(fi3[row]) <= 500:
                    data.append(famcutContent.values[row][1])
            for row in range(spliceStart, spliceEnd+1):
                highlights = []
                counted = 0
                fi4 = famcutContent.loc[row,:].values.tolist()
                for colRun in range(cola, colb):
                    for d in data:
                        if d == fi4[colRun]:
                            famcutHighlights.append(f'Error|{row}|{colRun}|wire CSA is below 500. Please check the Splice PN.')
                            highlights.append(colRun)
                if float(famcutContent.values[row][colt]) < 0.67:
                    highlights.append(colt)
                if highlights != []:
                    highlights.append(colp)
                    issuers = issuer('splice', spliceStart-1, row, highlights) #!new new new 2.0
                    row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count

        def error_missingTerminals(): #Missing terminals
            if checkifHasNoContent(wireStart): return
            #get header
            col1b = None
            col1a = None
            col2a = None
            col2b = None
            fi = famcutContent.loc[wireStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "Term. 1": 
                    col1a = ind
                if i == "T" and col1b == None and col1a != None:
                    col1b = ind
                if i == "Term. 2":
                    col2a = ind
                if i == "T" and col1b != None and col2a != None:
                    col2b = ind
                    break
            forLinks.append([[wireStart,col1a],[wireStart,col2a]])
            #main
            count = 0
            fi1a = famcutContent.get(col1a).tolist() 
            fi1b = famcutContent.get(col1b).tolist() 
            fi2a = famcutContent.get(col2a).tolist() 
            fi2b = famcutContent.get(col2b).tolist() 
            for row in range(wireStart,wireEnd+ 1):
                if fi1a[row] == "" and (fi1b[row] != "S" and fi1b[row] != "W"):
                    count +=1
                    famcutHighlights.append(f'Error|{row}|{col1a}|Please check. Terminal PN is missing.')
                if fi2a[row] == "" and (fi2b[row] != "S" and fi2b[row] != "W"):
                    count +=1
                    famcutHighlights.append(f'Error|{row}|{col2a}|Please check. Terminal PN is missing.')
            return count

        def error_missingTubePN(issue_name, issue_check): #Missing Tube PN
            if checkifHasNoContent(sleeveStart): return
            #get header
            fi = famcutContent.loc[sleeveStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "Int.PN": 
                    col = ind
                    break
            #main
            row_data = []  #!new new new 2.0
            forLinks.append([sleeveStart,col])
            count = 0
            fi1 = famcutContent.get(col).tolist() 
            for row in range(sleeveStart, sleeveEnd+1):
                if fi1[row]== "":
                    count +=1
                    famcutHighlights.append(f'Error|{row}|{col}|Missing Tube PN!')
                    issuers = issuer('sleeve', sleeveStart-1, row, col) #!new new new 2.0
                    row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count

        def error_missingTwistPitch(issue_name, issue_check): #Missing Twist Pitch #!Combined with Wrong Twitch pitch
            if checkifHasNoContent(multiStart): return
            # #get header
            # cola = None
            # colb = None
            # fi = famcutContent.loc[multiStart-1,:].values.tolist()
            # for ind, i in enumerate(fi): 
            #     if i == "Wire Spec": 
            #         colb = ind
            #         break
            #     if i == "T":
            #         cola = ind
            # #main
            # row_data = []  #!new new new 2.0
            # forLinks.append([multiStart,colb])
            # count = 0
            # fi1a = famcutContent.get(cola).tolist() 
            # fi1b = famcutContent.get(colb).tolist() 
            # for row in range(multiStart, multiEnd+1):
            #     if (fi1a[row] == "T" and fi1b[row] == "") or (fi1a[row] == "T" and fi1b[row] == 0) or (fi1a[row] == "T" and fi1b[row] == None)  :
            #         count +=1
            #         famcutHighlights.append(f'Error|{row}|{colb}|Multicore: {famcutContent.values[row][1]} dont have twist pitch. Please verify! ')
            #         issuers = issuer('multicore', multiStart-1, row, colb) #!new new new 2.0
            #         row_data.append(issuers[0]) #!new new new 2.0
            #     if (fi1a[row] == "X" and fi1b[row] == "") or (fi1a[row] == "X" and fi1b[row] == 0) or (fi1a[row] == "X" and fi1b[row] == None):
            #         count +=1
            #         famcutHighlights.append(f'Error|{row}|{colb}|Multicore: {famcutContent.values[row][1]} dont have twist pitch. Please verify! ')
            #         issuers = issuer('multicore', multiStart-1, row, colb) #!new new new 2.0
            #         row_data.append(issuers[0]) #!new new new 2.0
            # if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            # return count
        
        def error_missingWirePN(issue_name): #!Removed Temp: waiting for jera, Missing wire partnumber
            if checkifHasNoContent(wireStart): return
            #get header
            fi = famcutContent.loc[wireStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "T": 
                    cola = ind
                if i == "Int.PN":
                    colb = ind
                    break
            forLinks.append([wireStart,colb])
            #main
            count = 0
            fi1a = famcutContent.get(cola).tolist() 
            fi1b = famcutContent.get(colb).tolist() 
            for row in range(wireStart, wireEnd+1):
                if fi1a[row] != "A" and (fi1b[row] == "" or fi1b[row] == 0 or fi1b[row] == None):
                    count +=1
                    famcutHighlights.append(f'Error|{row}|{colb}|Missing Wire Partnumber')
            return count
        
        def error_multicorewithZeroLength(issue_name, issue_check): #Multicore with 0 length
            if checkifHasNoContent(multiStart): return
            #get header
            fi = famcutContent.loc[multiStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "Length": 
                    col = ind
                    break
            forLinks.append([multiStart,col])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            fi1 = famcutContent.get(col).tolist() 
            for row in range(multiStart, multiEnd+1):
                if fi1[row] == 0 or fi1[row] == "0":
                    count +=1
                    famcutHighlights.append(f'Error|{row}|{col}|Multicore: {famcutContent.values[row][1]} has Zero length. Please review!')
                    issuers = issuer('multicore', multiStart-1, row, col) #!new new new 2.0
                    row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count

        def error_obsoleteWirePN(issue_name): #Obsolete Wire PN
            if checkifHasNoContent(wireStart): return
            #get header
            fi = famcutContent.loc[wireStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "Int.PN": 
                    col = ind
                    break
            forLinks.append([wireStart,col])
            #main
            count = 0
            fi1 = famcutContent.get(col).tolist() 
            for row in range(wireStart, wireEnd+1):
                if len(fi1[row]) != 9 and len(fi1[row]) != 0:
                    count +=1
                    famcutHighlights.append(f'Error|{row}|{col}|PN: {famcutContent.values[row][col]} is not a GPN. This contains {len(famcutContent.values[row][col])} characters which is not equal to 9 chars. Please verify!')
            return count
        
        def error_spliceWithOneWire(issue_name, issue_check): #Splice(s) with 1 wire only
            if checkifHasNoContent(spliceStart): return
            #get header
            fi = famcutContent.loc[spliceStart-1,:].values.tolist()
            cola = None
            for ind, i in enumerate(fi): 
                if i == "L1" or i == "R1":
                    if cola == None:
                        cola = ind
                if i == firstDerivative:
                    colb = ind-1
                    break
            forLinks.append([spliceStart,cola])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            for row in range(spliceStart, spliceEnd+1):
                cktCount = 0
                colToHighlight = 0
                fi1 = famcutContent.loc[row,:].values.tolist()
                for colRun in range(cola,colb+1):
                    if fi1[colRun] != None and fi1[colRun] != "":
                        cktCount +=1 
                        colToHighlight = colRun
                if cktCount == 1:
                    count +=1
                    famcutHighlights.append(f'Error|{row}|{colToHighlight}|Please check Splice: {famcutContent.values[row][1]} Consist only of 1 wire.')
                    issuers = issuer('splice', spliceStart-1, row, colToHighlight) #!new new new 2.0
                    row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count
        
        def error_zeroStripLength(): #Strip Length is Zero/Missing
            if checkifHasNoContent(wireStart): return
            #get header
            fi = famcutContent.loc[wireStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "Term. 1": 
                    cola = ind
                if i == "Strip 1": 
                    colb = ind
                if i == "Node 1":
                    coln1 = ind
                if i == "Term. 2": 
                    colc = ind
                if i == "Strip 2": 
                    cold = ind
                if i == "Node 2":
                    coln2 = ind
                    break
            forLinks.append([[wireStart,colb],[wireStart,cold]])
            #main
            count = 0
            wire = famcutContent.get(1).tolist() 
            fi1a = famcutContent.get(cola).tolist() 
            fi1b = famcutContent.get(colb).tolist() 
            fi1c = famcutContent.get(colc).tolist() 
            fi1d = famcutContent.get(cold).tolist() 
            fin1 = famcutContent.get(coln1).tolist() 
            fin2 = famcutContent.get(coln2).tolist() 
            for row in range(wireStart, wireEnd+1): 
                if len(fi1a[row]) != 0 and fi1b[row]!='' and fi1b[row][0] =='0':
                    count +=1
                    otherErrors_famcut.append(["Wire with zero strip length", wire[row], fin1[row]])
                if len(fi1c[row]) != 0 and fi1d[row]!='' and fi1d[row][0] =='0':
                    count +=1
                    otherErrors_famcut.append(["Wire with zero strip length", wire[row], fin2[row]])
            return count

        def error_tubeLayerZero(issue_name, issue_check): #Tube layer = 0
            if checkifHasNoContent(sleeveStart): return
            #get header
            fi = famcutContent.loc[sleeveStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "Layer": 
                    col = ind
                    break
            forLinks.append([sleeveStart,col])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            fi1 = famcutContent.get(col).tolist() 
            for row in range(sleeveStart, sleeveEnd+1):
                if fi1[row] == 0 or fi1[row] == "0" or fi1[row] == None or fi1[row] == "":
                    count +=1
                    famcutHighlights.append(f'Error|{row}|{col}|Tube layer is Invalid! please verify!')
                    issuers = issuer('sleeve', sleeveStart-1, row, col) #!new new new 2.0
                    row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count
        
        def error_tubeLengthZero(issue_name, issue_check): #Tube Length = 0
            if checkifHasNoContent(sleeveStart): return
            #get header
            fi = famcutContent.loc[sleeveStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "Length": 
                    col = ind
                    break
            forLinks.append([sleeveStart,col])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            fi1 = famcutContent.get(col).tolist() 
            for row in range(sleeveStart, sleeveEnd+1):
                if fi1[row] == 0 or fi1[row] == "0" or fi1[row] == None or fi1[row] == "":
                    count +=1
                    famcutHighlights.append(f'Error|{row}|{col}|Tube layer is Invalid! please verify!')
                    issuers = issuer('sleeve', sleeveStart-1, row, col) #!new new new 2.0
                    row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count
        
        def error_multicoreWithZeroOrOneWire(issue_name, issue_check): #Twist Pairs/Multicore have 0 or 1  wire
            if checkifHasNoContent(multiStart): return
            #get header
            fi = famcutContent.loc[multiStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "W1": 
                    cola = ind
                if i == firstDerivative:
                    colb = ind -1
                    break
            forLinks.append([multiStart,cola])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            for row in range(multiStart, multiEnd+1):
                cktCount = 0
                colToHighlight = 0
                fi1 = famcutContent.loc[row,:].values.tolist()
                for colRun in range(cola, colb +1):
                    if len(fi1[colRun]) != 0:
                        cktCount +=1
                        colToHighlight =colRun
                if cktCount == 1:
                    count +=1
                    famcutHighlights.append(f'Error|{row}|{colToHighlight}|Please verify. Only 1 wire exist on: {famcutContent.values[row][1]}')
                    issuers = issuer('multicore', multiStart-1, row, colToHighlight) #!new new new 2.0
                    row_data.append(issuers[0]) #!new new new 2.0
                if cktCount == 0:
                    count +=1
                    famcutHighlights.append(f'Error|{row}|{cola}|Please verify. No wire exist on: {famcutContent.values[row][1]}')
                    issuers = issuer('multicore', multiStart-1, row, cola) #!new new new 2.0
                    row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count
        
        def error_tubePNObsolete(issue_name): #Warning for Tube PN that is not GPN. Tube PN used may also be an obsolete
            if checkifHasNoContent(sleeveStart): return
            #get header
            fi = famcutContent.loc[sleeveStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "Int.PN": 
                    col = ind
                    break
            forLinks.append([sleeveStart,col])
            #main
            count = 0
            fi1 = famcutContent.get(col).tolist() 
            for row in range(sleeveStart, sleeveEnd+1):
                if len(fi1[row]) != 9:
                    count +=1
                    famcutHighlights.append(f'Error|{row}|{col}|This PN is not GPN. This may also be an obsolete! Please verify!')
            return count
        
        def error_wrongTwistPitch(issue_name, issue_check): #Missing or wrong twist factor
            if checkifHasNoContent(multiStart): return
            #get header
            fi = famcutContent.loc[multiStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "T": 
                    colm1 = ind
                if i == "Wire Spec":
                    colm2 = ind
                    break
            for ind, i in enumerate(famcutContent.values[wireStart-1]): 
                if i == "Multicore": 
                    colw1 = ind
                if i == "CSA":
                    colw2 = ind
                    break
            forLinks.append([multiStart,colm2])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            fi1 = famcutContent.get(colm1).tolist() 
            for row in range(multiStart, multiEnd+1):
                log = []
                skip = 0
                fi2 = famcutContent.get(1).tolist() 
                fi3 = famcutContent.get(colm2).tolist() 
                if fi1[row] == "T" or fi1[row] == "X":
                    mcName = fi2[row]
                    pitch= fi3[row]
                    if pitch != "0" and pitch != "" and pitch != None and pitch != "-" and pitch !=0:
                        fi4 = famcutContent.get(colw1).tolist() 
                        fi5 = famcutContent.get(colw2).tolist() 
                        for row1 in range(wireStart, wireEnd+1):
                            if fi4[row1] == mcName:
                                log.append(fi5[row1])
                        if log == []:
                            for row1 in range(wireStart, wireEnd+1):
                                if fi4[row1] == mcName[:-3]:
                                    log.append(fi5[row1])
                        #check if all csa's are the same
                        for i in log:
                            if log[0] != i:
                                skip = 1
                        if skip == 1: continue
                        #check if within the range
                        if pitch == '1.016' and float(log[0]) >= 0.75:
                            count +=1
                            issuers = issuer('multicore', multiStart-1, row, colm2) #!new new new 2.0
                            row_data.append(issuers[0]) #!new new new 2.0
                        if pitch == '1.022' and float(log[0]) <= 0.74:
                            count +=1
                            issuers = issuer('multicore', multiStart-1, row, colm2) #!new new new 2.0
                            row_data.append(issuers[0]) #!new new new 2.0
                        if pitch == '1.02041' and float(log[0]) != 0.35:
                            count +=1
                            issuers = issuer('multicore', multiStart-1, row, colm2) #!new new new 2.0
                            row_data.append(issuers[0]) #!new new new 2.0
                        if pitch == '1.03627' and float(log[0]) != 0.50:
                            count +=1
                            issuers = issuer('multicore', multiStart-1, row, colm2) #!new new new 2.0
                            row_data.append(issuers[0]) #!new new new 2.0
                        if pitch == '1.04167' and float(log[0]) != 0.75:
                            count +=1
                            issuers = issuer('multicore', multiStart-1, row, colm2) #!new new new 2.0
                            row_data.append(issuers[0]) #!new new new 2.0
                        if pitch == '1.05264' and float(log[0]) != 1.00:
                            count +=1
                            issuers = issuer('multicore', multiStart-1, row, colm2) #!new new new 2.0
                            row_data.append(issuers[0]) #!new new new 2.0
                        if pitch == '1.06383' and float(log[0]) != 1.50:
                            count +=1
                            issuers = issuer('multicore', multiStart-1, row, colm2) #!new new new 2.0
                            row_data.append(issuers[0]) #!new new new 2.0
                        if pitch == '1.10498' and float(log[0]) != 2.50:
                            count +=1
                            issuers = issuer('multicore', multiStart-1, row, colm2) #!new new new 2.0
                            row_data.append(issuers[0]) #!new new new 2.0
                    
                    if pitch in ["0","","-",0]:
                        issuers = issuer('multicore', multiStart-1, row, colm2) #!new new new 2.0
                        row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count
        
        def error_xOnSpliceCavity(issue_name): #!Removed, X on Splice Cavity
            if checkifHasNoContent(wireStart): return
            #get header
            col1b = None
            col1a = None
            col2a = None
            col2b = None
            fi = famcutContent.loc[wireStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "Cav. 1": 
                    col1a = ind
                if i == "T" and col1b == None and col1a != None:
                    col1b = ind
                if i == "Cav. 2":
                    col2a = ind
                if i == "T" and col1b != None and col2a != None:
                    col2b = ind
                    break
                
            forLinks.append([[wireStart,col1a],[wireStart,col2a]])
            #main
            count = 0
            fi1a = famcutContent.get(col1a).tolist() 
            fi1b = famcutContent.get(col1b).tolist() 
            fi2a = famcutContent.get(col2a).tolist() 
            fi2b = famcutContent.get(col2b).tolist() 
            for row in range(wireStart,wireEnd+ 1):
                if fi1a[row] == "X" and fi1b[row] == "S":
                    count +=1
                    famcutHighlights.append(f'Error|{row}|{col1a}|Please check. Cavity is not Left nor Right.')
                if fi2a[row] == "X" and fi2b[row] == "S":
                    count +=1
                    famcutHighlights.append(f'Error|{row}|{col2a}|Please check. Cavity is not Left nor Right.')
            return count

        def error_sameGageAndColor(issue_name, issue_check): #The same Gage and Wire Color but different PN
            if checkifHasNoContent(wireStart): return
            #get header
            fi = famcutContent.loc[wireStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "T": 
                    col = ind
                if i == "CSA": 
                    cola = ind
                if i == "C1": 
                    colb = ind
                if i == "C2": 
                    colc = ind
                if i == "C3": 
                    cold = ind
                if i == "Int.PN": 
                    cole = ind
                if i == "Wire Spec":
                    colf = ind
                    break
            forLinks.append([wireStart,cole])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            res = []
            data = []
            dataClean = []
            wir = famcutContent.get(1).tolist() 
            fi1 = famcutContent.get(col).tolist() 
            fi1a = famcutContent.get(cola).tolist() 
            fi1b = famcutContent.get(colb).tolist() 
            fi1c = famcutContent.get(colc).tolist() 
            fi1d = famcutContent.get(cold).tolist() 
            fi1e = famcutContent.get(cole).tolist() 
            fi1f = famcutContent.get(colf).tolist() 
            for row in range(wireStart, wireEnd+1):
                wire =wir[row]
                t = fi1[row]
                csa = fi1a[row]
                color = f'{fi1b[row]}/{fi1c[row]}/{fi1d[row]}'
                pn = fi1e[row]
                spec = fi1f[row]
                if t != "A" and t != "I" and len(pn) == 9:
                    if data == []:
                        data.append([0,csa,color,pn,spec,[f'{wire}: {pn}']])
                    else:
                        res = [i for i,n in enumerate(data) if n[1]==csa and n[2]==color and n[4]==spec]
                        if res ==[]:
                            data.append([0,csa,color,pn,spec,[f'{wire}: {pn}']])
                        else:
                            if data[res[0]][0] !=1 and data[res[0]][3] != pn:
                                data[res[0]][0] = 1
                                # if len(data[res[0]][5]) == 1: 
                                data[res[0]][5].append(f'{wire}: {pn}')
            #clean data
            dataClean = [n for n in data if n[0] == 1]
            if dataClean == []: return

            for row in range(wireStart, wireEnd+1):
                wire =wir[row]
                t = fi1[row]
                csa = fi1a[row]
                color = f'{fi1b[row]}/{fi1c[row]}/{fi1d[row]}'
                pn = fi1e[row]
                spec = fi1f[row]
                match = []
                if t != "A" and t != "I" and len(pn) == 9:
                    match = [n for n in dataClean if n[1]==csa and n[2]==color and n[4]==spec]
                    if match != []:
                        count +=1
                        famcutHighlights.append(f'Error|{row}|{cole}|Wire: {famcutContent.values[row][1]} have the same Specs, Gage and Color but different PN with wires {match[0][5]}')
                        issuers = issuer('wire', wireStart-1, row, cole) #!new new new 2.0
                        row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count
        
        def error_wrongUsonicPnFormat(issue_name, issue_check): #Wrong Splice PN used
            if checkifHasNoContent(spliceStart): return
            #get header
            fi = famcutContent.loc[spliceStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "Int.PN": 
                    col = ind
                    break
            forLinks.append([spliceStart,col])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            
            fi1 = famcutContent.get(col).tolist() 
            for row in range(spliceStart, spliceEnd+1):
                res=[]
                regexRes = re.search(r'^(USONIC|RESI)TAPE\d{2}-\w{9}\((\d{2}|\d{3})\)$',fi1[row])
                # if regexRes == None and fi1[row] not in ['USONICHSSA', 'USONICTAPE', 'RESIHSSA', 'RESITAPE']: #! version 1.1 update
                if regexRes == None and fi1[row] not in ['USONICHSSA', 'RESIHSSA'] and (fi1[row][:6]=='USONIC' or fi1[row][:4]=='RESI'): #! version 1.1 update
                    issuers = issuer('splice', spliceStart-1, row, col) #!new new new 2.0
                    row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count
        
        #endregion

        #region Warning functions
        def warning_twoOrMoreWiresCavity(issue_name): #!Removed, 2 or more wires in a cavity
            if checkifHasNoContent(wireStart): return
            #get header
            cola = None
            colb = None
            colc = None
            cold = None
            cole = None
            colf = None
            fi = famcutContent.loc[wireStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "Node 1": 
                    cola = ind
                if i == 'Cav. 1':
                    colb = ind
                if i == "T" and colc == None and colb != None and cola != None:
                    colc = ind
                if i == "Node 2":
                    cold = ind
                if i == 'Cav. 2':
                    cole = ind
                if i == "T" and colc != None and colf == None and cold != None and cole != None:
                    colf = ind
                    break
            forLinks.append([wireStart,colb])
            #main
            count = 0
            data = []
            fi1a = famcutContent.get(cola).tolist() 
            fi1b = famcutContent.get(colb).tolist() 
            fi1c = famcutContent.get(colc).tolist() 
            fi1d = famcutContent.get(cold).tolist() 
            fi1e = famcutContent.get(cole).tolist() 
            fi1f = famcutContent.get(colf).tolist() 
            for row in range(wireStart, wireEnd+1):
                n1 = fi1a[row]
                c1 = fi1b[row]
                t1 = fi1c[row]
                n2 = fi1d[row]
                c2 = fi1e[row]
                t2 = fi1f[row]
                resu =[]
                #********&&&&&&&&&##############{{{{{{{{{{{{{{{{{{{{{{{{{{{{{{{{{{{{{{{{{{{{{{{{{{{{[PROBLEM]}}}}}}}}}}}}}}}}}}}}}}}}}}}}}}}}}}}}}}}}}}}}}}}}}}}}
                if t1 == "W":
                    if data == []: data.append([0,n1,c1])
                    else:
                        resu = [i for i,n in enumerate(data) if n[1]==n1 and n[2]==c1]
                        if resu!=[]:
                            data[resu[0]][0] = 1
                        else: data.append([0,n1,c1])
                if t2 == "W":
                    if data == []: data.append([0,n2,c2])
                    else:
                        resu = [i for i,n in enumerate(data) if n[1]==n2 and n[2]==c2]
                        if resu!=[]:
                            data[resu[0]][0] = 1
                        else: data.append([0,n2,c2])

            dataClean = [n for n in data if n[0]==1]
            for row in range(wireStart, wireEnd+1):
                n1 = fi1a[row]
                c1 = fi1b[row]
                t1 = fi1c[row]
                n2 = fi1d[row]
                c2 = fi1e[row]
                t2 = fi1f[row]
                res = []
                if t1 == "W":
                    res = [n[0] for n in dataClean if n[1]==n1 and n[2]==c1]
                    if res != []: 
                        count +=1
                        famcutHighlights.append(f'Warning|{row}|{colb}|Conn: {n1}\nCav: {c1}\nContains more than 1 wire. Please verify!')
                if t2 == "W":
                    res = [n[0] for n in dataClean if n[1]==n2 and n[2]==c2]
                    if res != []: 
                        count +=1
                        famcutHighlights.append(f'Warning|{row}|{colb}|Conn: {n2}\nCav: {c2}\nContains more than 1 wire. Please verify!')
            return count

        def warning_otherSealPN(issue_name, issue_check): #Are there other seal Partnumber with respect to its gage under the same connector?
            if checkifHasNoContent(wireStart): return
            #get header
            fi = famcutContent.loc[wireStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "CSA": 
                    cola = ind
                if i == "Seal 1": 
                    colb = ind
                if i == "Node 1": 
                    colc = ind
                if i == "Seal 2": 
                    cold = ind
                if i == "Node 2": 
                    cole = ind
                    break
            forLinks.append([[wireStart,colb],[wireStart,cold]])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            data = []
            fi1a = famcutContent.get(cola).tolist() 
            fi1b = famcutContent.get(colb).tolist() 
            fi1c = famcutContent.get(colc).tolist() 
            fi1d = famcutContent.get(cold).tolist() 
            fi1e = famcutContent.get(cole).tolist() 
            for row in range(wireStart, wireEnd+1):
                res1 =[]
                res2 =[]
                csa=fi1a[row]
                s1=fi1b[row]
                n1=fi1c[row]
                s2=fi1d[row]
                n2=fi1e[row]
                if data == []: 
                    data.append([0,csa,n1,s1])
                    data.append([0,csa,n2,s2])
                else:
                    res1 = [i for i,n in enumerate(data) if n[1]==csa and n[2]==n1 and n[3]!=s1]
                    res2 = [i for i,n in enumerate(data) if n[1]==csa and n[2]==n2 and n[3]!=s2]
                    if res1 !=[]:
                        data[res1[0]][0] = 1
                    else: data.append([0,csa,n1,s1])

                    if res2 !=[]:
                        data[res2[0]][0] = 1
                    else: data.append([0,csa,n2,s2])

            dataClean = [d for d in data if d[0]==1]
            for row in range(wireStart, wireEnd+1):
                res1 =[]
                res2 =[]
                csa=fi1a[row]
                s1=fi1b[row]
                n1=fi1c[row]
                s2=fi1d[row]
                n2=fi1e[row]
                res1 = [dc for dc in dataClean if dc[1]==csa and dc[2]==n1]
                res2 = [dc for dc in dataClean if dc[1]==csa and dc[2]==n2]
                if res1 !=[]:
                    famcutHighlights.append(f'Warning|{row}|{colb}|this Seal PN does not match to the other according to its gage: {csa}.Please filter Conn: {n1} and compare to the other sealsPN')
                    issuers = issuer('wire', wireStart-1, row, colb) #!new new new 2.0
                    row_data.append(issuers[0]) #!new new new 2.0
                if res2 !=[]:
                    famcutHighlights.append(f'Warning|{row}|{cold}|this Seal PN does not match to the other according to its gage: {csa}.Please filter Conn: {n1} and compare to the other sealsPN')
                    issuers = issuer('wire', wireStart-1, row, cold) #!new new new 2.0
                    row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            if dataClean != []:
                return "YES"
            else:
                return 'NO'

        def warning_otherTerminalPN(issue_name, issue_check): #Are there other TERM Partnumber with respect to its gage under the same connector?
            if checkifHasNoContent(wireStart): return
            #get header
            cola = None
            colb = None
            colc = None
            cold = None
            cole = None
            colf = None
            colg = None
            fi = famcutContent.loc[wireStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "CSA": 
                    cola = ind
                if i == 'Term. 1':
                    colb = ind
                if i == 'Node 1':
                    colc = ind
                if i == 'T' and cola != None and colb != None and colc != None and cold == None:
                    cold = ind
                if i == 'Term. 2':
                    cole = ind
                if i == 'Node 2':
                    colf = ind
                if i == 'T' and cold != None and cole != None and colf != None and colg == None:
                    colg = ind
                    break
            forLinks.append([[wireStart,colb],[wireStart,cole]])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            data = []
            fi1a = famcutContent.get(cola).tolist() 
            fi1b = famcutContent.get(colb).tolist() 
            fi1c = famcutContent.get(colc).tolist() 
            fi1d = famcutContent.get(cold).tolist() 
            fi1e = famcutContent.get(cole).tolist() 
            fi1f = famcutContent.get(colf).tolist() 
            fi1g = famcutContent.get(colg).tolist() 
            for row in range(wireStart, wireEnd+1):
                res1f = []
                res1t = []
                res2f = []
                res2t = []
                csa = fi1a[row]
                te1 =fi1b[row]
                nd1 =fi1c[row]
                t1 = fi1d[row]
                te2 = fi1e[row]
                nd2 =fi1f[row]
                t2 =fi1g[row]
                if t1 != "S":
                    if data == []: 
                        data.append([0,csa,te1,nd1, famcutContent.values[row][1]])
                    else:
                        res1f = [i for i,n in enumerate(data) if n[1]==csa and n[2]!=te1 and n[3]==nd1]
                        res2f = [i for i,n in enumerate(data) if n[1]!=csa and n[2]==te1 and n[3]==nd1]

                        if res1f != []: 
                            data[res1f[0]][0] = 1
                        if res2f != []: 
                            data[res2f[0]][0] = 2
                        if res1f == [] and res2f == []:
                            data.append([0,csa,te1,nd1, famcutContent.values[row][1]])
                if t2 != "S":
                    if data == []: 
                        data.append([0,csa,te2,nd2, famcutContent.values[row][1]])
                    else:
                        res1t = [i for i,n in enumerate(data) if n[1]==csa and n[2]!=te2 and n[3]==nd2]
                        res2t = [i for i,n in enumerate(data) if n[1]!=csa and n[2]==te2 and n[3]==nd2]

                        if res1t != []: 
                            data[res1t[0]][0] = 1
                        if res2t != []: 
                            data[res2t[0]][0] = 2
                        if res1t == [] and res2t == []:
                            data.append([0,csa,te2,nd2, famcutContent.values[row][1]])

            dataClean = [n for n in data if n[0] != 0]               
            for row in range(wireStart, wireEnd+1):
                res1f = []
                res1t = []
                res2f = []
                res2t = []
                csa = fi1a[row]
                te1 =fi1b[row]
                nd1 =fi1c[row]
                t1 = fi1d[row]
                te2 = fi1e[row]
                nd2 =fi1f[row]
                t2 =fi1g[row]
                if t1 != "S":
                    res1f = [dc[0] for dc in dataClean if dc[0] ==1 and dc[1]==csa and dc[3]==nd1]
                    res2f = [dc[0] for dc in dataClean if dc[0] ==2 and dc[2]==te1 and dc[3]==nd1]
                    if res1f !=[]:
                        famcutHighlights.append(f'Warning|{row}|{colb}|Please Check TERM PN having a gage of {csa} under Conn: {nd1}. There is/are terminalPN(s) that did not match.')
                        issuers = issuer('wire', wireStart-1, row, colb) #!new new new 2.0
                        row_data.append(issuers[0]) #!new new new 2.0
                    if res2f !=[]:
                        famcutHighlights.append(f'Warning|{row}|{colc}|Please Check TERM PN having a gage of {csa} under Conn: {nd1}. having the same terminal PN with different wire size.')
                        issuers = issuer('wire', wireStart-1, row, colc) #!new new new 2.0
                        row_data.append(issuers[0]) #!new new new 2.0
                if t2 != "S":
                    res1t = [dc[0] for dc in dataClean if dc[0] ==1 and dc[1]==csa and dc[3]==nd2]
                    res2t = [dc[0] for dc in dataClean if dc[0] ==2 and dc[2]==te2 and dc[3]==nd2]
                    if res1t !=[]:
                        famcutHighlights.append(f'Warning|{row}|{cole}|Please Check TERM PN having a gage of {csa} under Conn: {nd2}. There is/are terminalPN(s) that did not match.')
                        issuers = issuer('wire', wireStart-1, row, cole) #!new new new 2.0
                        row_data.append(issuers[0]) #!new new new 2.0
                    if res2t !=[]:
                        famcutHighlights.append(f'Warning|{row}|{colf}|Please Check TERM PN having a gage of {csa} under Conn: {nd2}. having the same terminal PN with different wire size.')
                        issuers = issuer('wire', wireStart-1, row, colf) #!new new new 2.0
                        row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            if dataClean == []: return 'NO'
            else: return 'YES'

        def warning_materialCodeNotSN(issue_name, issue_check): #Material Code which is not SN
            if checkifHasNoContent(wireStart): return
            #get header
            cola = None
            colb = None
            fi = famcutContent.loc[wireStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "Term.Mat 1": 
                    cola = ind
                if i == 'Term.Mat 2':
                    colb = ind
                    break
            forLinks.append([[wireStart,cola],[wireStart,colb]])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            fi1a = famcutContent.get(cola).tolist() 
            fi1b = famcutContent.get(colb).tolist() 
            for row in range(wireStart, wireEnd+1):
                if fi1a[row] != "SN" and fi1a[row]  != "":
                    count +=1
                    famcutHighlights.append(f'Warning|{row}|{cola}|Terminal is not SN. Please verify Terminal!')
                    issuers = issuer('wire', wireStart-1, row, cola) #!new new new 2.0
                    row_data.append(issuers[0]) #!new new new 2.0
                if fi1b[row] != "SN" and fi1b[row] != "":
                    count +=1
                    famcutHighlights.append(f'Warning|{row}|{colb}|Terminal is not SN. Please verify Terminal!')
                    issuers = issuer('wire', wireStart-1, row, colb) #!new new new 2.0
                    row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count

        def warning_noMulticorePartNumber(issue_name): #No multicore Partnumber
            if checkifHasNoContent(multiStart): return
            #get header
            cola = None
            colb = None
            fi = famcutContent.loc[multiStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "T": 
                    cola = ind
                if i == 'Int.PN':
                    colb = ind
                    break
            forLinks.append([multiStart,cola])
            #main
            count = 0
            fi1a = famcutContent.get(cola).tolist() 
            fi1b = famcutContent.get(colb).tolist()  
            for row in range(multiStart, multiEnd+1):
                if fi1a[row] == "M" and fi1b[row] == "":
                    count +=1
                    famcutHighlights.append(f'Warning|{row}|{cola}|Terminal is not SN. Please verify Terminal!')
            return count

        def warning_noOptionCircuits(issue_name,issue_check): #No Option for Circuits
            if checkifHasNoContent(wireStart): return
            #get header
            fi = famcutContent.loc[wireStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "Options": 
                    col = ind
                    break
            forLinks.append([wireStart,col])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            fi1 = famcutContent.get(col).tolist() 
            for row in range(wireStart, wireEnd+1):
                if fi1[row] == "" or fi1[row] == None:
                    count +=1
                    famcutHighlights.append(f'Warning|{row}|{col}|Please check Wire: {famcutContent.values[row][1]} Option is missing.')
                    issuers = issuer('wire', wireStart-1, row, col) #!new new new 2.0
                    row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count

        def warning_difTerminalMatOnSameCon(issue_name, issue_check): #Other terminal material under the same connector
            if checkifHasNoContent(wireStart): return
            #get header
            cola = None
            colb = None
            colc = None
            cold = None
            cole = None
            colf = None
            fi = famcutContent.loc[wireStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "Node 1": 
                    cola = ind
                if i == "Term.Mat 1": 
                    colb = ind
                if i == "T" and cola !=None and colb !=None and colc == None: 
                    colc = ind
                if i == "Node 2": 
                    cold = ind
                if i == "Term.Mat 2": 
                    cole = ind
                if i == "T" and colc !=None and cold !=None and cole !=None and colf == None: 
                    colf = ind
                    break
            forLinks.append([[wireStart,cola],[wireStart,cold]])
            #main
            count = 0
            fi1a = famcutContent.get(cola).tolist() #node1
            fi1b = famcutContent.get(colb).tolist() #term mat1
            fi1c = famcutContent.get(colc).tolist() #T1
            fi1d = famcutContent.get(cold).tolist() #node2
            fi1e = famcutContent.get(cole).tolist() #term mat2
            fi1f = famcutContent.get(colf).tolist() #T2
            #main
            # AG AU SN HDSN OTHERS
            count = 0
            row_data = []  #!new new new 2.0
            #collect all connector names
            connectorData = []
            for row in range(wireStart, wireEnd+1):
                if fi1c[row] != 'S' and fi1b[row]!= "": connectorData.append(fi1a[row])
                if fi1f[row] != 'S' and fi1e[row]!= "": connectorData.append(fi1d[row])
            connectorData = list(dict.fromkeys(connectorData))
            #collect the platings in the same array
            for con in connectorData:
                tplate = {'AU':[], 'SN':[], 'AG':[], 'HDSN':[], 'OTHERS':[]}
                for row in range(wireStart, wireEnd+1):
                    if fi1a[row] == con and fi1b[row]!="":
                        if fi1b[row]=='AU': tplate['AU'].append(f'{row}|{cola}')
                        elif fi1b[row]=='SN': tplate['SN'].append(f'{row}|{cola}')
                        elif fi1b[row]=='AG': tplate['AG'].append(f'{row}|{cola}')
                        elif fi1b[row]=='HDSN': tplate['HDSN'].append(f'{row}|{cola}')
                        else: tplate['OTHERS'].append(f'{row}|{cola}')
                    if fi1d[row] == con and fi1e[row]!="": 
                        if fi1e[row]=='AU': tplate['AU'].append(f'{row}|{cold}')
                        elif fi1e[row]=='SN': tplate['SN'].append(f'{row}|{cold}')
                        elif fi1e[row]=='AG': tplate['AG'].append(f'{row}|{cold}')
                        elif fi1e[row]=='HDSN': tplate['HDSN'].append(f'{row}|{cold}')
                        else: tplate['OTHERS'].append(f'{row}|{cold}')
                #check who's the greatest
                holder = 0
                removeKey = []
                
                check_tplate = list(dict.fromkeys([ktp for ktp, tp in tplate.items() if len(tp)!=0]))
                if len(check_tplate)>1:
                    for key, value in tplate.items():
                        if len(value) > holder: 
                            holder = len(value)
                            greatestCount = key
                        if len(value) == 0:
                            removeKey.append(key)
                    del tplate[greatestCount]
                    for k in removeKey: del tplate[k] 
                    
                    data = [value for key, value in tplate.items()]
                    for d in data[0]:
                        rc = d.split('|')
                        issuers = issuer('wire', wireStart-1, int(rc[0]), int(rc[1])) #!new new new 2.0
                        row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count

        def warning_twoWireSplice(issue_name): #Splice consisting only 2 wires #!Removed, Redundant warning wtih DRC.
            if checkifHasNoContent(spliceStart): return
            #get header
            cola = None
            colb = None
            fi = famcutContent.loc[spliceStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "Int.PN":
                    col = ind
                if i == "L1" or i == "R1":
                    if cola == None:
                        cola = ind
                if i == firstDerivative:
                    colb = ind-1
                    break
            forLinks.append([spliceStart,col])
            #main
            count = 0
            for row in range(spliceStart, spliceEnd+1):
                l = 0
                r = 0
                highlight1 = 0
                highlight2 = 0
                res=[]
                res1 =[]
                res2 =[]
                fi1 = famcutContent.loc[row,:].values.tolist()
                for colRun in range(cola, colb+1):
                    lr = (famcutContent.values[spliceStart-1][colRun])[0]
                    if lr == "L" and len(fi1[colRun])!=0: 
                        l+=1
                        highlight1 = colRun
                    if lr == "R" and  len(fi1[colRun])!=0: 
                        r+=1
                        highlight2 = colRun
                if l == 1 and r ==1:
                    #check if there are existing err or warns in this cells
                    res = [i for i,n in enumerate(famcutHighlights) if int((n.split("|"))[1])==row and int((n.split("|"))[2])==col]
                    res1 = [i for i,n in enumerate(famcutHighlights) if int((n.split("|"))[1])==row and int((n.split("|"))[2])==highlight1]
                    res2 = [i for i,n in enumerate(famcutHighlights) if int((n.split("|"))[1])==row and int((n.split("|"))[2])==highlight2]
                    if res !=[]:
                        count+=1
                        famcutHighlights[res[0]] = f'{famcutHighlights[res[0]]}\n\nPlease verify. Consist only of 2 wire. Is this downsize/upsize?'
                    else:
                        count+=1
                        famcutHighlights.append(f'Warning|{row}|{col}|Please verify. Consist only of 2 wire. Is this downsize/upsize?')
                    if res1 != []:
                        famcutHighlights[res1[0]] = f'{famcutHighlights[res1[0]]}\n\nPlease verify. Consist only of 2 wire. Is this downsize/upsize?'
                    else: 
                        famcutHighlights.append(f'Warning|{row}|{highlight1}|Please verify. Consist only of 2 wire. Is this downsize/upsize?')
                    if res2 != []:
                        famcutHighlights[res2[0]] = f'{famcutHighlights[res2[0]]}\n\nPlease verify. Consist only of 2 wire. Is this downsize/upsize?'
                    else: 
                        famcutHighlights.append(f'Warning|{row}|{highlight2}|Please verify. Consist only of 2 wire. Is this downsize/upsize?')
            return count
        
        def warning_singleSidedSplice(issue_name, issue_check): #Spliced all Left/Spliced all Right
            if checkifHasNoContent(spliceStart): return
            #get header
            cola = None
            colb = None
            fi = famcutContent.loc[spliceStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "Int.PN":
                    col = ind
                if i == "L1" or i == "R1":
                    if cola == None:
                        cola = ind
                if i == firstDerivative:
                    colb = ind-1
                    break
            forLinks.append([spliceStart,col])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            for row in range(spliceStart, spliceEnd+1):
                l = 0
                r = 0
                highlight1 = []
                highlight2 = []
                res=[]
                res1 =[]
                res2 =[]
                fi1 = famcutContent.loc[row,:].values.tolist()
                for colRun in range(cola, colb+1):
                    lr = (famcutContent.values[spliceStart-1][colRun])[0]
                    if lr == "L" and len(fi1[colRun])!=0: 
                        l+=1
                        highlight2.append(colRun)
                    if lr == "R" and  len(fi1[colRun])!=0: 
                        r+=1
                        highlight1.append(colRun)
                if l == 0 and r > 1:
                    #check if there are existing err or warns in this cells
                    res = [i for i,n in enumerate(famcutHighlights) if int((n.split("|"))[1])==row and int((n.split("|"))[2])==col]
                    if res !=[]:
                        count+=1
                        famcutHighlights[res[0]] = f'{famcutHighlights[res[0]]}\n\nPlease verify. All wire Spliced to RIGHT.'
                    else:
                        count+=1
                        famcutHighlights.append(f'Warning|{row}|{col}|Please verify. All wire Spliced to RIGHT.')
                        issuers = issuer('splice', spliceStart-1, row, col) #!new new new 2.0
                        row_data.append(issuers[0]) #!new new new 2.0
                    for h in highlight1:
                        res1 = [i for i,n in enumerate(famcutHighlights) if int((n.split("|"))[1])==row and int((n.split("|"))[2])==h]
                        if res1 !=[]:
                            famcutHighlights[res1[0]] = f'{famcutHighlights[res1[0]]}\n\nPlease verify. All wire Spliced to RIGHT.'
                        else:
                            famcutHighlights.append(f'Warning|{row}|{h}|Please verify. All wire Spliced to RIGHT.')
                            issuers = issuer('splice', spliceStart-1, row, h) #!new new new 2.0
                            row_data.append(issuers[0]) #!new new new 2.0

                if l > 1 and r == 0:
                    #check if there are existing err or warns in this cells
                    res = [i for i,n in enumerate(famcutHighlights) if int((n.split("|"))[1])==row and int((n.split("|"))[2])==col]
                    if res !=[]:
                        count+=1
                        famcutHighlights[res[0]] = f'{famcutHighlights[res[0]]}\n\nPlease verify. All wire Spliced to LEFT.'
                    else:
                        count+=1
                        famcutHighlights.append(f'Warning|{row}|{col}|Please verify. All wire Spliced to LEFT.')
                        issuers = issuer('splice', spliceStart-1, row, col) #!new new new 2.0
                        row_data.append(issuers[0]) #!new new new 2.0
                    for h in highlight2:
                        res1 = [i for i,n in enumerate(famcutHighlights) if int((n.split("|"))[1])==row and int((n.split("|"))[2])==h]
                        if res1 !=[]:
                            famcutHighlights[res1[0]] = f'{famcutHighlights[res1[0]]}\n\nPlease verify. All wire Spliced to LEFT.'
                        else:
                            famcutHighlights.append(f'Warning|{row}|{h}|Please verify. All wire Spliced to LEFT.')
                            issuers = issuer('splice', spliceStart-1, row, h) #!new new new 2.0
                            row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count
        
        def warning_terminalNoMaterial(issue_name, issue_check): #Terminal IPN is present but no Material Code
            if checkifHasNoContent(wireStart): return
            #get header
            cola = None
            colb = None
            colc = None
            cold = None
            cole = None
            colf = None
            fi = famcutContent.loc[wireStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "Term. 1": 
                    cola = ind
                if i == "Term.Mat 1": 
                    colb = ind
                if i == "T" and cola !=None and colb !=None and colc == None: 
                    colc = ind
                if i == "Term. 2": 
                    cold = ind
                if i == "Term.Mat 2": 
                    cole = ind
                if i == "T" and colc !=None and cold !=None and cole !=None and colf == None: 
                    colf = ind
                    break
            forLinks.append([wireStart,cola])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            fi1a = famcutContent.get(cola).tolist() 
            fi1b = famcutContent.get(colb).tolist() 
            fi1c = famcutContent.get(colc).tolist() 
            fi1d = famcutContent.get(cold).tolist() 
            fi1e = famcutContent.get(cole).tolist() 
            fi1f = famcutContent.get(colf).tolist() 
            for row in range(wireStart, wireEnd+1):
                res1 =[]
                res2 =[]
                tr1 =fi1a[row]
                tm1 =fi1b[row]
                t1 =fi1c[row]
                tr2 =fi1d[row]
                tm2 =fi1e[row]
                t2 = fi1f[row]
                if tr1 !="" and t1 !="S" and (tm1==None or tm1==""):
                    issuers = issuer('wire', wireStart-1, row, cola) #!new new new 2.0
                    row_data.append(issuers[0]) #!new new new 2.0
                if tr2 !="" and t2 !="S" and (tm2==None or tm2==""):
                    issuers = issuer('wire', wireStart-1, row, cola) #!new new new 2.0
                    row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count

        def warning_MoreThanTwoWireTwist(issue_name,issue_check): #Twist Pairs more than 2 wires
            if checkifHasNoContent(multiStart): return
            #get header
            cola = None
            colb = None
            colc = None
            fi = famcutContent.loc[multiStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "T": 
                    cola = ind
                if i == 'W1':
                    colb = ind
                if i == firstDerivative:
                    colc = ind-1
                    break
            forLinks.append([wireStart,colb])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            fi1 = famcutContent.get(cola).tolist() 
            for row in range(multiStart, multiEnd+1):
                ckt = []
                res = []
                if fi1[row] == "X" or fi1[row] == "T":
                    for d in range(colb,colc+1):
                        if len(famcutContent.values[row][d])!=0: 
                            ckt.append(d)
                    if len(ckt) > 2:
                        #check if there are err or warn in this cell
                        count +=1
                        for c in ckt:
                            res = [i for i,n in enumerate(famcutHighlights) if int((n.split("|"))[1])==row and int((n.split("|"))[2])==c]
                            if res !=[]:
                                famcutHighlights[res[0]] = f'{famcutHighlights[res[0]]}\n\nPlease verify. Twist contains more than 2 wires.'
                            else:
                                famcutHighlights.append(f'Warning|{row}|{c}|Please verify. Twist contains more than 2 wires.')
                                issuers = issuer('multicore', multiStart-1, row, c) #!new new new 2.0
                                row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count
        
        def warning_twistNotSameLength(issue_name,issue_check): #Twist Pairs that don’t have the same Length
            if checkifHasNoContent(multiStart): return
            #get header
            cola = None
            colb = None
            colc = None
            cold = None
            cole = None
            fi1 = famcutContent.loc[multiStart-1,:].values.tolist()
            for ind, i in enumerate(fi1): 
                if i == "T": 
                    cola = ind
                if i == 'W1':
                    colb = ind
                if i == firstDerivative:
                    colc = ind-1
                    break
            fi2 = famcutContent.loc[wireStart-1,:].values.tolist()
            for ind, i in enumerate(fi2): 
                if i == "Multicore": 
                    cold = ind
                if i == "Length":
                    cole = ind
                    break
            forLinks.append([multiStart,colb])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            fi13= famcutContent.get(cola).tolist() 
            fi14= famcutContent.get(cold).tolist() 
            fi15= famcutContent.get(cole).tolist() 
            for row in range(multiStart, multiEnd+1):
                ckt = []
                cln = []
                res = []
                ck = []
                if fi13[row] == "X" or fi13 == "T":
                    mc = famcutContent.values[row][1]
                    for d in range(colb,colc+1):
                        fi16 = famcutContent.loc[row,:].values.tolist()
                        if len(fi16[d])!=0: 
                            ckt.append(d)
                    for nrow in range(wireStart, wireEnd+1):
                        if (fi14[nrow]).find(mc) != -1:
                            cln.append(fi15[nrow])
                    ck = [x for x in cln if cln[0] != x]

                    if ck != []:
                        #check if there are err or warn in this cell
                        count +=1
                        for c in ckt:
                            res = [i for i,n in enumerate(famcutHighlights) if int((n.split("|"))[1])==row and int((n.split("|"))[2])==c]
                            if res !=[]:
                                famcutHighlights[res[0]] = f'{famcutHighlights[res[0]]}\n\nPlease verify. Wires of {mc} don\'t have the same length.'
                            else:
                                famcutHighlights.append(f'Warning|{row}|{c}|Please verify. Wires of {mc} don\'t have the same length.')
                                issuers = issuer('multicore', multiStart-1, row, c) #!new new new 2.0
                                row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count
        
        def warning_twistNotSameGage(issue_name,issue_check): #Twist Pairs with different gages
            if checkifHasNoContent(multiStart): return
            #get header
            cola = None
            colb = None
            colc = None
            cold = None
            cole = None
            fi1 = famcutContent.loc[multiStart-1,:].values.tolist()
            for ind, i in enumerate(fi1): 
                if i == "T": 
                    cola = ind
                if i == 'W1':
                    colb = ind
                if i == firstDerivative:
                    colc = ind-1
                    break
            fi2 = famcutContent.loc[wireStart-1,:].values.tolist()
            for ind, i in enumerate(fi2): 
                if i == "Multicore": 
                    cold = ind
                if i == "CSA":
                    cole = ind
                    break
            forLinks.append([multiStart,colb])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            fi3 = famcutContent.get(cola).tolist() 
            fi5 = famcutContent.get(cold).tolist() 
            fi6 = famcutContent.get(cole).tolist() 
            for row in range(multiStart, multiEnd+1):
                ckt = []
                cln = []
                res = []
                ck = []
                if fi3[row] == "X" or fi3[row] == "T":
                    mc = famcutContent.values[row][1]
                    fi4 = famcutContent.loc[row,:].values.tolist()
                    for d in range(colb,colc+1):
                        if len(fi4[d])!=0: 
                            ckt.append(d)
                    for nrow in range(wireStart, wireEnd+1):
                        if (fi5[nrow]).find(mc) != -1:
                            cln.append(fi6[nrow])
                    ck = [x for x in cln if cln[0] != x]

                    if ck != []:
                        #check if there are err or warn in this cell
                        count +=1
                        for c in ckt:
                            res = [i for i,n in enumerate(famcutHighlights) if int((n.split("|"))[1])==row and int((n.split("|"))[2])==c]
                            if res !=[]:
                                famcutHighlights[res[0]] = f'{famcutHighlights[res[0]]}\n\nPlease verify. Wires of {mc} don\'t have the same gage.'
                            else:
                                famcutHighlights.append(f'Warning|{row}|{c}|Please verify. Wires of {mc} don\'t have the same gage.')
                                issuers = issuer('multicore', multiStart-1, row, c) #!new new new 2.0
                                row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count
        
        def warning_variantWires(issue_name,issue_check): #Variant wires
            if checkifHasNoContent(wireStart): return
            #1 is wire name :)
            row_data = []  #!new new new 2.0

            forLinks.append([wireStart,1])
            data =[]
            count =0
            for row in range(wireStart, wireEnd+1):
                ck =[]
                if data == []: data.append([0,famcutContent.values[row][1]])
                else:
                    ck = [i for i,n in enumerate(data) if n[1]==famcutContent.values[row][1]]
                    if ck !=[]:
                        data[ck[0]][0] = 1
                    else: data.append([0,famcutContent.values[row][1]])

            dataClean = [n for n in data if n[0] == 1]
            for row in range(wireStart, wireEnd+1):
                ck =[]
                ck =[n for n in dataClean if n[1]==famcutContent.values[row][1]]
                if ck !=[]:
                    count +=1
                    famcutHighlights.append(f'Warning|{row}|{1}|Wire: {famcutContent.values[row][1]} is a variant wire.')
                    issuers = issuer('wire', wireStart-1, row, 1) #!new new new 2.0
                    row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count

        def warning_cavitiesNoSeal(): #Warning for cavities that don’t have seals    or   Seals Plugs Required
            if checkifHasNoContent(wireStart): return
            #get header
            cola = None
            colb = None
            colc = None
            cold = None
            cole = None
            colf = None
            fi = famcutContent.loc[wireStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "Seal 1": 
                    cola = ind
                if i == "Node 1": 
                    colb = ind
                if i == "T" and cola !=None and colb !=None and colc == None: 
                    colc = ind
                if i == "Seal 2": 
                    cold = ind
                if i == "Node 2": 
                    cole = ind
                if i == "T" and colc !=None and cold !=None and cole !=None and colf == None: 
                    colf = ind
                    break
            forLinks.append([[wireStart,cola],[wireStart,cold]])
            #main
            count = 0
            data =[]
            fi1 = famcutContent.get(1).tolist() 
            fi1a = famcutContent.get(cola).tolist() 
            fi1b = famcutContent.get(colb).tolist() 
            fi1c = famcutContent.get(colc).tolist() 
            fi1d = famcutContent.get(cold).tolist() 
            fi1e = famcutContent.get(cole).tolist() 
            fi1f = famcutContent.get(colf).tolist() 
            for row in range(wireStart, wireEnd+1):
                s1 =fi1a[row]
                n1 =fi1b[row]
                t1 =fi1c[row]
                s2 =fi1d[row]
                n2 =fi1e[row]
                t2 = fi1f[row]
                if len(s1) !=0 and t1 !="S":
                    data.append(n1)
                if len(s2) !=0 and t2 !="S":
                    data.append(n2)
            data = list(dict.fromkeys(data))
            for row in range(wireStart, wireEnd+1):
                w1 =fi1[row]
                s1 =fi1a[row]
                n1 =fi1b[row]
                s2 =fi1d[row]
                n2 =fi1e[row]
                for d in data:
                    if n1 == d and len(s1)==0:
                        #checking if err or warn already exist in this cell
                            count +=1
                            otherErrors_famcut.append(["Seals Plugs Required", w1, n1])
                    if n2 == d and len(s2)==0:
                            count +=1
                            otherErrors_famcut.append(["Seals Plugs Required", w1, n2])
            return count
        
        def warning_wireGreaterThanTenMeters(issue_name,issue_check): #Wire Length Greater Than 10 meters
            if checkifHasNoContent(wireStart): return
            #get header
            fi = famcutContent.loc[wireStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "Length": 
                    col = ind
                    break
            forLinks.append([wireStart,col])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            fi1 = famcutContent.get(col).tolist() 
            for row in range(wireStart, wireEnd+1):
                res=[]
                if int(fi1[row]) > 10000:
                    res = [i for i,n in enumerate(famcutHighlights) if int((n.split("|"))[1])==row and int((n.split("|"))[2])==col]
                    if res !=[]:
                        count +=1
                        famcutHighlights[res[0]] = f'{famcutHighlights[res[0]]}\n\nWire Length > 10m. Check with LU if this is correct & if so, add related Special Operation Time.'
                    else:
                        count +=1
                        famcutHighlights.append(f'Warning|{row}|{col}|Wire Length > 10m. Check with LU if this is correct & if so, add related Special Operation Time.')
                        issuers = issuer('wire', wireStart-1, row, col) #!new new new 2.0
                        row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count

        def warning_wireLessThanSixFiveMeters(issue_name,issue_check): #Wire(s) less than 65mm
            if checkifHasNoContent(wireStart): return
            #get header
            fi = famcutContent.loc[wireStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "Length": 
                    col = ind
                    break
            forLinks.append([wireStart,col])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            fi1 = famcutContent.get(col).tolist() 
            for row in range(wireStart, wireEnd+1):
                res=[]
                # if type(famcutContent.values[row][col])==int: val=famcutContent.values[row][col]
                # else: val=int(famcutContent.values[row][col])
                if int(fi1[row]) <= 65:
                    res = [i for i,n in enumerate(famcutHighlights) if int((n.split("|"))[1])==row and int((n.split("|"))[2])==col]
                    if res !=[]:
                        count +=1
                        famcutHighlights[res[0]] = f'{famcutHighlights[res[0]]}\n\nWire Length > 10m. Check with LU if this is correct & if so, add related Special Operation Time.'
                    else:
                        count +=1
                        famcutHighlights.append(f'Warning|{row}|{col}|Wire Length > 10m. Check with LU if this is correct & if so, add related Special Operation Time.')
                        issuers = issuer('wire', wireStart-1, row, col) #!new new new 2.0
                        row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count
        
        def warning_daisyChain(issue_name): #!Need to check why..... Wire(s) having splice to splice connection. (Possible Daisy Chain)
            if checkifHasNoContent(wireStart): return
            if checkifHasNoContent(spliceStart): return
            #get header
            cola = None
            colb = None
            colc = None
            cold = None
            cole = None
            colf = None
            fi = famcutContent.loc[wireStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "Seal 1": 
                    cola = ind
                if i == "Node 1": 
                    colb = ind
                if i == "T" and cola !=None and colb !=None and colc == None: 
                    colc = ind
                if i == "Seal 2": 
                    cold = ind
                if i == "Node 2": 
                    cole = ind
                if i == "T" and colc !=None and cold !=None and cole !=None and colf == None: 
                    colf = ind
                    break
            forLinks.append([spliceStart,1])
            #main
            row_data = []  #!new new new 2.0
            count = 'NO'
            data =[]
            fi1 = famcutContent.get(colc).tolist() 
            fi2 = famcutContent.get(colf).tolist() 
            for row in range(wireStart, wireEnd+1):
                t1 =fi1[row]
                t2 = fi2[row]
                if t1 == "S" and t2 == 'S':
                    count = 'YES'
            return count
        
        def warning_twistMultiFiveOrMoreInner(issue_name,issue_check): #Twisted Multicore consists 5 or more inner wires
            if checkifHasNoContent(multiStart): return
            #get header
            cola = None
            colb = None
            colc = None
            cold = None
            cole = None
            fi = famcutContent.loc[multiStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "T": 
                    cola = ind
                if i =='Wire Spec':
                    colaa = ind
                if i == 'W1':
                    colb = ind
                if i == firstDerivative:
                    colc = ind-1
                    break
            forLinks.append([multiStart,1])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            fi1 = famcutContent.get(cola).tolist() 
            fi2 = famcutContent.get(colaa).tolist() 
            for row in range(multiStart, multiEnd+1):
                ckt = []
                res = []
                fi3 = famcutContent.loc[row,:].values.tolist()
                if fi1[row] == "I" and len(fi2[row]) !=0:
                    for d in range(colb,colc+1):
                        if len(fi3[d])!=0: 
                            ckt.append(d)
                    if len(ckt) > 5:
                        #check if there are err or warn in this cell
                        count +=1
                        res = [i for i,n in enumerate(famcutHighlights) if int((n.split("|"))[1])==row and int((n.split("|"))[2])==1]
                        if res !=[]:
                            famcutHighlights[res[0]] = f'{famcutHighlights[res[0]]}\n\nPlease verify Number of Wires! Twisted Multicore should not exceed 5 wires'
                        else:
                            famcutHighlights.append(f'Warning|{row}|{1}|Please verify Number of Wires! Twisted Multicore should not exceed 5 wires')
                            issuers = issuer('multicore', multiStart-1, row, 1) #!new new new 2.0
                            row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count
        
        def warning_smallGageSplice(issue_name): #!Removed, Splice has wire with gage 0.35 and below. Must use heatshrink ####################### tapolan nako
            if checkifHasNoContent(spliceStart): return
            #get header
            cola = None
            colb = None
            fi1 = famcutContent.loc[spliceStart-1,:].values.tolist()
            for ind, i in enumerate(fi1): 
                if i == "Int.PN":
                    col = ind
                if i == "L1" or i == "R1":
                    if cola == None:
                        cola = ind
                if i == firstDerivative:
                    colb = ind-1
                    break
            fi2 = famcutContent.loc[wireStart-1,:].values.tolist()
            for ind, i in enumerate(fi2): 
                if i == "CSA": 
                    colw = ind
                    break
            forLinks.append([wireStart,colw])
            #main
            count = 0
            fi3 = famcutContent.get(col).tolist() 
            for row in range(spliceStart, spliceEnd+1):
                res =[]
                fi4 = famcutContent.loc[row,:].values.tolist()
                if (fi3[row]).find("HSSA") == -1:
                    for colRun in range(cola, colb+1):
                        if len(fi4[colRun])!=0:
                            for wrow in range(wireStart, wireEnd+1):
                                if float(famcutContent.values[wrow][colw]) <= 0.35 and famcutContent.values[wrow][1]==famcutContent.values[row][colRun]:
                                    res = [i for i,n in enumerate(famcutHighlights) if int((n.split("|"))[1])==wrow and int((n.split("|"))[2])==colw]
                                    if res !=[]:
                                        ck = ((famcutHighlights[res[0]].split("|"))[3]).find("Please verify. Splice with wire equal to 0.35 and below. MUST USE HEATSHRINK")
                                        if ck==-1:
                                            famcutHighlights[res[0]] = f'{famcutHighlights[res[0]]}\n\nPlease verify. Splice with wire equal to 0.35 and below. MUST USE HEATSHRINK'
                                    else:
                                        count +=1
                                        famcutHighlights.append(f'Warning|{wrow}|{colw}|Please verify. Splice with wire equal to 0.35 and below. MUST USE HEATSHRINK')
            return count

        def warning_spotTapeOnTwist(issue_name,issue_check): #Spot Tape on Twisted Pair (VERIFY CUSTOMER REQUIREMENT IF SPOT TAPE IS NEEDED)
            if checkifHasNoContent(multiStart): return
            #get header
            cola = None
            fi = famcutContent.loc[multiStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "T": 
                    cola = ind
                if i =='Wire Spec':
                    colaa = ind
                    break
            forLinks.append([multiStart,cola])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            fi1 = famcutContent.get(cola).tolist() 
            fi2 = famcutContent.get(colaa).tolist() 
            for row in range(multiStart, multiEnd+1):
                res = []
                if (fi1[row] == "T" or fi1[row] == "X") and len(fi2[row]) !=0:
                    #check if there are err or warn in this cell
                    count +=1
                    res = [i for i,n in enumerate(famcutHighlights) if int((n.split("|"))[1])==row and int((n.split("|"))[2])==cola]
                    if res !=[]:
                        famcutHighlights[res[0]] = f'{famcutHighlights[res[0]]}\n\nPlease verify Customer Requirement, if this Twisted Pair requires spot tape at both ends'
                    else:
                        famcutHighlights.append(f'Warning|{row}|{cola}|Please verify Customer Requirement, if this Twisted Pair requires spot tape at both ends')
                        issuers = issuer('multicore', multiStart-1, row, cola) #!new new new 2.0
                        row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count
        
        def warning_unslittedTubeGreaterFiveHundred(issue_name,issue_check): #Unslitted Tube Length is greater that 500mm
            if checkifHasNoContent(sleeveStart): return
            #get header
            cola = None
            colb = None
            fi = famcutContent.loc[sleeveStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "Length": 
                    cola = ind
                if i =='Width':
                    colb = ind-1
                    break
            forLinks.append([sleeveStart,colb])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            fi1 = famcutContent.get(cola).tolist() 
            fi2 = famcutContent.get(colb).tolist() 
            for row in range(sleeveStart, sleeveEnd+1):
                res = []
                if float(fi1[row]) >= 500 and (
                    fi2[row] == "UCON" or 
                    fi2[row] == "UTWT" or 
                    fi2[row] == "TUFO" or 
                    fi2[row] == "URET" or 
                    fi2[row] == "UNTU"):
                    #check if there are err or warn in this cell
                    count +=1
                    res = [i for i,n in enumerate(famcutHighlights) if int((n.split("|"))[1])==row and int((n.split("|"))[2])==colb]
                    if res !=[]:
                        famcutHighlights[res[0]] = f'{famcutHighlights[res[0]]}\n\nTUBE IS UNSLITTED AND LENGTH IS 500mm AND ABOVE, PLEASE VERIFY!'
                    else:
                        famcutHighlights.append(f'Warning|{row}|{colb}|TUBE IS UNSLITTED AND LENGTH IS 500mm AND ABOVE, PLEASE VERIFY!')
                        issuers = issuer('sleeve', sleeveStart-1, row, colb) #!new new new 2.0
                        row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count
        
        def warning_sameColorGageAndConnector(issue_name,issue_check): #Wires with same color and gage at the same connector
            if checkifHasNoContent(wireStart): return
            #get header
            cola = None
            colb = None
            colc = None
            cold = None
            cole = None
            colf = None
            c1 = None
            c2 = None
            c3 = None
            fi = famcutContent.loc[wireStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "CSA": 
                    cola = ind
                if i == "C1": 
                    c1 = ind
                    c2 = ind+1
                    c3 = ind+2
                if i == "Wire Spec":
                    colb = ind
                if i == "Node 1": 
                    colc = ind
                if i == "T" and colc!=None and cold==None: 
                    cold = ind
                if i == "Node 2":
                    cole = ind
                if i == "T" and cold!=None and cole!=None and colf==None:
                    colf = ind
                    break
            forLinks.append([wireStart,c1])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            data=[]
            fi1a = famcutContent.get(cola).tolist()     
            fi1b = famcutContent.get(colb).tolist()     
            fi1c = famcutContent.get(colc).tolist()     
            fi1d = famcutContent.get(cold).tolist()     
            fi1e = famcutContent.get(cole).tolist()     
            fi1f = famcutContent.get(colf).tolist()     
            fi11 = famcutContent.get(c1).tolist()     
            fi12 = famcutContent.get(c2).tolist()     
            fi13 = famcutContent.get(c3).tolist()     
            for row in range(wireStart, wireEnd+1):
                res1 =[]
                csa =fi1a[row]
                color = f'{fi11[row]}/{fi12[row]}/{fi13[row]}'
                spec=fi1b[row]
                n1=fi1c[row]
                t1=fi1d[row]
                n2=fi1e[row]
                t2=fi1f[row]
                ck1=[]
                ck2=[]
                if t1!='S':
                    if data==[]: data.append([csa,color,spec,n1,row])
                    else:
                        ck1 = [i for i,d in enumerate(data) if d[0]==csa and d[1]==color and d[2]==spec and d[3]==n1]
                        if ck1 !=[]: data[ck1[0]].append(row)
                        else: data.append([csa,color,spec,n1,row])
                if t2!='S':
                    if data==[]: data.append([0,csa,color,spec,n2])
                    else:
                        ck2 = [i for i,d in enumerate(data) if d[0]==csa and d[1]==color and d[2]==spec and d[3]==n2]
                        if ck2 !=[]: data[ck2[0]].append(row)
                        else: data.append([csa,color,spec,n2,row])
            dataClean = [d for d in data if len(d)>5]
            forcount = list(set([fc for fci in dataClean for fc in fci[4:]]))
            count = len(dataClean)
            for dc in dataClean:
                count +=1
                for i in dc[4:]:
                    #checking if err or warn already exist in this cell
                    res1 = [ix for ix,n in enumerate(famcutHighlights) if int((n.split("|"))[1])==i and int((n.split("|"))[2])==c1]
                    if res1 !=[]:
                        famcutHighlights[res1[0]] = f'{famcutHighlights[res1[0]]}\nand Conn: {dc[3]}'
                    else:
                        famcutHighlights.append(f'Warning|{i}|{c1}|PLEASE VERIFY! Has the same wire color and wire size on the same connector with {famcutContent.values[dc[5]][1]} \nat Conn: {dc[3]}')
                        famcutHighlights.append(f'Warning|{i}|{c2}|')
                        famcutHighlights.append(f'Warning|{i}|{c3}|')
                        issuers = issuer('wire', wireStart-1, i, c1) #!new new new 2.0
                        row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return len(forcount)
        
        def warning_twistLengthLessThreeHundred(issue_name,issue_check): #Twisted pair length is less than 300mms
            if checkifHasNoContent(multiStart): return
            #get header
            fi = famcutContent.loc[multiStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "T": 
                    cola = ind
                if i =='Length':
                    colaa = ind
                    break
            forLinks.append([multiStart,colaa])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            fi1a = famcutContent.get(cola).tolist() 
            fi1aa = famcutContent.get(colaa).tolist() 
            for row in range(multiStart, multiEnd+1):
                res = []
                if (fi1a[row] == "T" or fi1a[row] == "X") and float(fi1aa[row]) < 300:
                    #check if there are err or warn in this cell
                    count +=1
                    res = [i for i,n in enumerate(famcutHighlights) if int((n.split("|"))[1])==row and int((n.split("|"))[2])==colaa]
                    if res !=[]:
                        famcutHighlights[res[0]] = f'{famcutHighlights[res[0]]}\n\nPlease verify! Twisted pair is less than 300mm'
                    else:
                        famcutHighlights.append(f'Warning|{row}|{colaa}|Please verify! Twisted pair is less than 300mm')
                        issuers = issuer('multicore', multiStart-1, row, colaa) #!new new new 2.0
                        row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count
        
        def warning_inconsistentSpliceStrip(issue_name,issue_check): #Inconsistent Splice strip length and Tape Length
            if checkifHasNoContent(spliceStart): return
            #get header
            fi = famcutContent.loc[spliceStart-1,:].values.tolist()
            for ind, i in enumerate(fi): 
                if i == "Int.PN": 
                    col = ind
                    break
            forLinks.append([spliceStart,col])
            #main
            row_data = []  #!new new new 2.0
            count = 0
            fi1 = famcutContent.get(col).tolist() 
            toHighlightStrip = []
            toHighlightTape = []
            ftoHighlightStrip =[]
            ftoHighlightTape =[]
            for row in range(spliceStart, spliceEnd+1):
                res1 = []
                checkresS = []
                checkresT = []
                regexRes = re.search(r'^(USONIC|RESI)TAPE\d{2}-\w{9}\((\d{2}|\d{3})\)$',fi1[row]) #check if valid pn
                if regexRes!=None:
                    splitPn = fi1[row].replace("(","-").replace(")","").split("-")
                    checkresS = [iths for iths,ths in enumerate(toHighlightStrip) if ths[0]==splitPn[0][:-2] and ths[1]==splitPn[1] and ths[2]==splitPn[0][-2:]]
                    checkresT = [itht for itht,tht in enumerate(toHighlightTape) if tht[0]==splitPn[0] and tht[1]==splitPn[1] and tht[2]==splitPn[2]]
                    if checkresS==[]: toHighlightStrip.append([splitPn[0][:-2], splitPn[1], splitPn[0][-2:], [row]])
                    else: toHighlightStrip[checkresS[0]][3].append(row)
                    if checkresT==[]: toHighlightTape.append([splitPn[0], splitPn[1], splitPn[2], [row]])
                    else: toHighlightTape[checkresT[0]][3].append(row)

            #eliminate or filter out the greatest row count
            for ithstr, thstr in enumerate(toHighlightStrip):
                holder =None
                for inthstr, nthstr in enumerate(toHighlightStrip):
                    if inthstr!=ithstr and thstr[0]==nthstr[0] and thstr[1]==nthstr[1]:
                        if len(thstr[3])<len(nthstr[3]): holder = thstr[3]
                        else: holder = nthstr[3]
                if holder!=None: 
                    ftoHighlightStrip.append(holder)
            ftoHighlightStrip = list(dict.fromkeys(chain.from_iterable(ftoHighlightStrip)))
            for ithTap, thTap in enumerate(toHighlightTape):
                holder =None
                for inthTap, nthTap in enumerate(toHighlightTape):
                    if inthTap!=ithTap and thTap[0]==nthTap[0] and thTap[1]==nthTap[1]:
                        if len(thTap[3])<len(nthTap[3]): holder = thTap[3]
                        else: holder = nthTap[3]
                if holder!=None: 
                    ftoHighlightTape.append(holder)
            ftoHighlightTape = list(dict.fromkeys(chain.from_iterable(ftoHighlightTape)))

            for fths in ftoHighlightStrip:
                count +=1
                issuers = issuer('splice', spliceStart-1, row, col) #!new new new 2.0
                row_data.append(issuers[0]) #!new new new 2.0
            for ftht in ftoHighlightTape:
                count +=1
                issuers = issuer('splice', spliceStart-1, row, col) #!new new new 2.0
                row_data.append(issuers[0]) #!new new new 2.0
            if row_data !=[]: dictionaryEntry(issue_name, row_data=row_data, reportKind=issuers[1], issueName=issue_check) #!new new new 2.0
            return count
        
        
        #endregion

        error_zeroStripLength()
        warning_cavitiesNoSeal()

        #famcutHighlights.append(f'Error|{row}|{col}|Wire CSA is 0. Please check!')
        ws_row = ws_start_row
        while ws_row <= ws.max_row:
            ws_name = ws.cell(ws_row,1).value
            ws_check = (ws.cell(ws_row,4).value)
            ws_check_l = (ws.cell(ws_row,4).value).lower()
            match ws_check_l:
                case '0 wire csa/error on wire csa' : error_zeroWireCSA(ws_name, ws_check)
                case 'multicore with 0 length' : error_multicorewithZeroLength(ws_name, ws_check)
                case 'splice(s) with 1 wire only' : error_spliceWithOneWire(ws_name, ws_check)
                case 'tube layer = 0' : error_tubeLayerZero(ws_name, ws_check)
                case 'tube length =  0' : error_tubeLengthZero(ws_name, ws_check)
                case 'twist pairs/multicore have 0 or 1  wire' : error_multicoreWithZeroOrOneWire(ws_name, ws_check)
                case 'the same gage and wire color but different pn' : error_sameGageAndColor(ws_name, ws_check)
                case 'are there other seal partnumber with respect to its gage under the same connector?' : warning_otherSealPN(ws_name,ws_check)
                case 'are there other term partnumber with respect to its gage under the same connector?' : warning_otherTerminalPN(ws_name,ws_check) #!need to split
                case 'are there wires with different sizes having the same terminal part number under the same connector?' : warning_otherTerminalPN(ws_name,ws_check) #!need to split
                case 'material code which is not sn' : warning_materialCodeNotSN(ws_name,ws_check)
                case 'no option for circuits' : warning_noOptionCircuits(ws_name,ws_check)
                case 'spliced all left/spliced all right' : warning_singleSidedSplice(ws_name,ws_check)
                case 'twist pairs more than 2 wires' : warning_MoreThanTwoWireTwist(ws_name,ws_check)
                case 'twist pairs that don’t have the same length' : warning_twistNotSameLength(ws_name,ws_check)
                case 'twist pairs with different gages' : warning_twistNotSameGage(ws_name,ws_check)
                case 'variant wires' : warning_variantWires(ws_name,ws_check)
                case 'wire length greater than 10 meters' : warning_wireGreaterThanTenMeters(ws_name,ws_check)
                case 'wire(s) less than 65mm' : warning_wireLessThanSixFiveMeters(ws_name,ws_check)
                case 'wire(s) having splice to splice connection. (possible daisy chain)' : warning_daisyChain(ws_name)
                case 'twisted multicore consists 5 or more inner wires' : warning_twistMultiFiveOrMoreInner(ws_name,ws_check)
                case 'spot tape on twisted pair (verify customer requirement if spot tape is needed)' : warning_spotTapeOnTwist(ws_name,ws_check)
                case 'unslitted tube length is greater that 500mm' : warning_unslittedTubeGreaterFiveHundred(ws_name,ws_check)
                case 'wires with same color and gage at the same connector' : warning_sameColorGageAndConnector(ws_name,ws_check)
                case 'twisted pair length is less than 300mm' : warning_twistLengthLessThreeHundred(ws_name,ws_check)
                case 'missing or wrong twist factor' : error_wrongTwistPitch(ws_name, ws_check) #error_wrongTwistPitch() and error_missingTwistPitch() combine
                case 'erroneous/missing splice coverings' : error_missingSpliceCoverings(ws_name, ws_check) #!Temp, waiting for confirmation
                case 'erroneous splice pn used' : error_erroneousSplicePN(ws_name,ws_check) #!Temp, waiting for confirmation
                case 'wrong splice pn format' : error_wrongUsonicPnFormat(ws_name,ws_check) #!Temp, waiting for confirmation
                case 'inconsistent splice strip length and tape length' : warning_inconsistentSpliceStrip(ws_name,ws_check) #!Temp, waiting for confirmation
                case 'terminal ipn is present but no material code' : warning_terminalNoMaterial(ws_name,ws_check) #!Temp, waiting for confirmation
                case 'other terminal material under the same connector' : warning_difTerminalMatOnSameCon(ws_name,ws_check)#!Temp, waiting for confirmation
                case 'missing tube pn' : error_missingTubePN(ws_name,ws_check) #!Temp, waiting for confirmation
            ws_row +=1



        #Add Error and Warning Highlights
        h = ws_fam_high.cell
        for fc in famcutHighlights:
            data = fc.split("|")
            if data[0] == 'Error':
                h(int(data[1]),int(data[2])).fill = redFill
            if data[0] == 'Warning':
                h(int(data[1]),int(data[2])).fill = ornFill

            comment = Comment(data[3], 'System')
            if data[3] !=None and data[3]!="":
                if len(data[3]) > 75:
                    comment.width = 300
                    comment.height =140
                if len(data[3]) > 75 and len(data[3]) < 145:
                    comment.width = 300
                    comment.height =95
                if (data[3])[:5] == "Conn:":
                    comment.width = 340
                    comment.height =60
                h(int(data[1]),int(data[2])).comment = comment

        # #paste links #!use this for reference once linking is done.
        # for fl in forLinks:
        #     if c(stle,4).value not in [0,"", None, 'NO']:
        #         if type(fl[0])==int:
        #             to_location = "'{0}'!{1}".format(reporthighlightsSheetName, f'{get_column_letter(fl[1])}{fl[0]}')
        #             c(stle,1).hyperlink = Hyperlink(display=f'{get_column_letter(fl[1])}{fl[0]}', ref=f'{get_column_letter(fl[1])}{fl[0]}', location=to_location)
        #             c(stle,1).value =f'{get_column_letter(fl[1])}{fl[0]}'
        #         else:
        #             to_location1 = "'{0}'!{1}".format(reporthighlightsSheetName, f'{get_column_letter(fl[0][1])}{fl[0][0]}')
        #             to_location2 = "'{0}'!{1}".format(reporthighlightsSheetName, f'{get_column_letter(fl[1][1])}{fl[1][0]}')
        #             c(stle,1).hyperlink = Hyperlink(display=f'{get_column_letter(fl[0][1])}{fl[0][0]}', ref=f'{get_column_letter(fl[0][1])}{fl[0][0]}', location=to_location1)
        #             c(stle,2).hyperlink = Hyperlink(display=f'{get_column_letter(fl[1][1])}{fl[1][0]}', ref=f'{get_column_letter(fl[1][1])}{fl[1][0]}', location=to_location2)
        #             c(stle,1).value =f'{get_column_letter(fl[0][1])}{fl[0][0]}'
        #             c(stle,2).value =f'{get_column_letter(fl[1][1])}{fl[1][0]}'
        #     stle +=1
        #     if stle == stlw-1: 
        #         stle = stlw

        #Report status
        label_famcut_status.configure(text="Done ✔️")
    except Exception as error:
        exc_type, exc_obj, exc_tb = sys.exc_info()
        mb.showerror('FamilyCutsheet Error',f'{exc_tb.tb_lineno} Family CutSheet Report Error:\n{error}\n\nClik OK to continue.') 
        label_famcut_status.configure(text="Failed ❌")   

def insCode():
    try:
    # if True:
        def issuer():
            pass

        #!find the first rows and columns into a variable
        ii = insuContent.get(1).tolist() 
        for i,cellVal in enumerate(ii): 
            if cellVal == "Route": 
                header = i
                break

        colVal = insuContent.loc[header,:].values.tolist()
        for i,cVal in enumerate(colVal):
            if cVal == 'Route': route = i
            if cVal == 'Layer': layer = i
            if cVal == 'Application Method': appMethod = i
            if cVal == 'Length': length = i
            if cVal == 'Internal PN': ipn = i
            if cVal == 'Insulation Run Name': insrun = i
            if cVal == 'Unmodified Length': ulength = i
            if cVal == 'Width': width = i
            if cVal == 'Distance Between Items': dstbet = i
            if cVal == 'Distance Between Items in Percentage': dstbetp = i
            if cVal == 'Number of Turns': noTurns = i


        #!Main run 
        #** insert all columns
        #** Run in iteration per rows in Insulation report
        #** save all errors and warning in one array only

        data_vlr, data_vlt, data_vtw, data_vdb, data_vnt, data_vew = [], [], [], [], [], []
        hdr_vlr, hdr_vlt, hdr_vtw, hdr_vdb, hdr_vnt, hdr_vew = [], [], [], [], [], []
        for ind, ic in enumerate(insuContent.values):
            if ind > header:
                #!Validate Layer:
                ewRemark, dataIndex, data = None, None, None
                if ic[appMethod] == 'Fixed Cut-back Tube' or ic[appMethod] == 'Fixed Tube': #*Tubes
                    if int(ic[layer]) < 20: 
                        ewRemark = f'{ic[appMethod]} layer is less than 20 at route {ic[route]}'
                    if int(ic[layer]) > 20: 
                        ewRemark = f'{ic[appMethod]} layer is more than 20 at route {ic[route]}'
                if ic[appMethod] == 'Overlap Tape' or ic[appMethod] == 'Spiral Tape': #*Tapes
                    if int(ic[layer]) in [x for x in range(25) if x!=15]: 
                        ewRemark = f'{ic[appMethod]} layer at route {ic[route]} is {ic[layer]}'
                if ic[appMethod] == 'BreakOut Tape': #*Breakout Tapes
                    if int(ic[layer]) != 50: 
                        ewRemark = f'Incorrect Breakout Tape Layer at {ic[route]}'
                if ic[appMethod] == 'Spot Tape': #*Spot Tapes
                    if int(ic[layer]) > 49 or int(ic[layer]) < 10: 
                        ewRemark = f'Spot Tape Layer is out of range at node {ic[route]}'
                if ewRemark != None: 
                    dataIndex = [route, appMethod, layer, length, ipn, insrun]
                    data = [ic[x]+'^H' if x == layer else ic[x] for x in dataIndex]
                    data.append(ewRemark)
                    data_vlr.append(data)
                    if hdr_vlr == []: 
                        hdr_vlr = [[colVal[x] for x in dataIndex], [15 for _ in dataIndex]]
                #!Validate Length:
                ewRemark, dataIndex, data = None, None, None
                highlight = None
                if ic[length].isdecimal() == False: 
                    ewRemark = f'Check bundle length at route {ic[route]}'
                else:
                    if ic[length] =='0': 
                        highlight = length
                        ewRemark = f'Zero Length at {ic[route]}'
                    if ic[ulength] =='0': 
                        highlight = ulength
                        ewRemark = f'Zero Length at {ic[route]}'

                if ewRemark != None: 
                    dataIndex = [route, appMethod, layer, ipn, insrun, length, ulength]
                    data = [ic[x]+'^H' if x == highlight else ic[x] for x in dataIndex]
                    data.append(ewRemark)
                    data_vlt.append(data)
                    if hdr_vlt == []: hdr_vlt = [[colVal[x] for x in dataIndex], [15 for _ in dataIndex]]
                    
                #!Validate Tape Width
                ewRemark, dataIndex, data = None, None, None
                if ic[appMethod][:5] != "Fixed" and ic[width] != '19': 
                    if float(ic[width]) > 19 and float(ic[width]) != 19: 
                        ewRemark = f'Tape width is more than 19MM for tape {ic[ipn]}'
                    if float(ic[width]) < 19 and float(ic[width]) != 19: 
                        ewRemark = f'Tape width is less than 19MM for tape {ic[ipn]}'
                if ewRemark != None: 
                    dataIndex = [route, appMethod, layer, ipn, width]
                    data = [ic[x]+'^H' if x == width else ic[x] for x in dataIndex]
                    data.append(ewRemark)
                    data_vtw.append(data)
                    if hdr_vtw == []: hdr_vtw = [[colVal[x] for x in dataIndex], [15 for _ in dataIndex]]

                #!Validate distance between items in %
                ewRemark, dataIndex, data = None, None, None
                if ic[appMethod] == "Overlap Tape":
                    for ior in Insulation_report_overlap_distBetPercent:
                        if ior[0]==clicked1.get() and float(ic[dstbetp])!=ior[2]:
                            ewRemark = f'Incorrect % distance between items {clicked1.get()}:{[(f"{ir[1]}:{ir[2]}%") if ir[1]!=None else f"{ir[2]}%" for ir in Insulation_report_overlap_distBetPercent if ir[0]==clicked1.get()]}'

                if ic[appMethod] == "Spiral Tape":
                    for ior in Insulation_report_spiral_distBetPercent:
                        if ior[0]==clicked1.get() and float(ic[dstbetp])!=ior[2]:
                            ewRemark = f'Incorrect % distance between items {clicked1.get()}:{[(f"{ir[1]}:{ir[2]}%") if ir[1]!=None else f"{ir[2]}%" for ir in Insulation_report_spiral_distBetPercent if ir[0]==clicked1.get()]}'
                if ewRemark != None:
                    dataIndex = [route, appMethod, layer, ipn, insrun, ulength, width, dstbet, dstbetp]
                    data = [ic[x]+'^H' if x == dstbetp else ic[x] for x in dataIndex]
                    data.append(ewRemark)
                    data_vdb.append(data)
                    if hdr_vdb == []: hdr_vdb = [[colVal[x] for x in dataIndex], [15 for _ in dataIndex]]

                #!Validate number of turns
                ewRemark, dataIndex, data = None, None, None
                if (ic[appMethod] == 'Spiral Tape' or ic[appMethod] == 'Overlap Tape'):
                    for nots in number_of_turns:
                        if nots[0]==clicked1.get() and float(ic[noTurns]) != nots[2]:
                            ewRemark = f'Wrong number of turns for {ic[appMethod]} at route {ic[route]}'
                            dataIndex = [route, appMethod, layer, ipn, insrun, ulength, noTurns]
                            data = [ic[x]+'^H' if x == noTurns else ic[x] for x in dataIndex]
                            data.append(ewRemark)
                            data_vnt.append(data)
                            if hdr_vnt == []: hdr_vnt = [[colVal[x] for x in dataIndex], [15 for _ in dataIndex]]

                #!Validate/ Check End wraps
                # ewRemark, dataIndex, data = None, None, None
                # if ic[appMethod][:5] == "Fixed":
                #     insConRoute = insuContent.get(1).tolist()
                #     routesCheck = [rc for rc in insConRoute if rc == ic[route]] 
                #     if len(routesCheck) == 1:
                #         ewRemark= f'Check if end wraps are added at {ic[route]}'
                #     if ic[ipn] == "E08634400" or ic[ipn] == 'E08634800' or ic[ipn] == 'E08635000':
                #         ewRemark = 'Check if end wraps are added at KBL Tape.'
                # if ewRemark != None:
                #     data_vew.append([ic[route], ic[appMethod], ic[layer], ic[ipn], ic[insrun], ewRemark])
                #     dataIndex = [route, appMethod, layer, ipn, insrun]
                #     data = [ic[x]+'^H' if x == insrun else ic[x] for x in dataIndex]
                #     data.append(ewRemark)
                #     data_vew.append(data)
                #     if hdr_vew == []: hdr_vew = [[colVal[x] for x in dataIndex], [15 for _ in dataIndex]]

        for ahc in  [hdr_vlt, hdr_vtw, hdr_vlr, hdr_vdb, hdr_vnt]:
            if ahc != []:
                ahc[0].append('Message')
                ahc[1].append(40)

        ws_row = ws_start_row
        while ws_row <= ws.max_row:
            ws_name = ws.cell(ws_row,1).value
            ws_check = (ws.cell(ws_row,4).value)
            ws_check_l = (ws.cell(ws_row,4).value).lower()
            match ws_check_l:
                case 'validate length': 
                    if data_vlt != []: dictionaryEntry(ws_name, row_data=data_vlt, reportKind=hdr_vlt, issueName=ws_check)
                case 'validate layer': 
                    if data_vlr != []: dictionaryEntry(ws_name, row_data=data_vlr, reportKind=hdr_vlr, issueName=ws_check)
                case 'validate tape width': 
                    if data_vtw != []: dictionaryEntry(ws_name, row_data=data_vtw, reportKind=hdr_vtw, issueName=ws_check)
                case 'validate distance between items in %': 
                    if data_vdb != []: dictionaryEntry(ws_name, row_data=data_vdb, reportKind=hdr_vdb, issueName=ws_check)
                case 'validate number of turns': 
                    if data_vnt != []: dictionaryEntry(ws_name, row_data=data_vnt, reportKind=hdr_vnt, issueName=ws_check)
            ws_row +=1

        label_insu_status.configure(text="Done ✔️")
    except Exception as error:
        mb.showerror('Insulation Report Error',f'Insulation Report Error:\n{error}\n\nClik OK to continue.') 
        label_insu_status.configure(text="Failed ❌")

def objCode():
    try:
        objectData_so_audits =[]
        objectData_nonSemPnInBom =[]
        objectData_semPnNotInBom =[]
        objectData_needFixations =[]
        objectData_needSoForWelding =[]
        objectData_typeCodesNoLabor =[]
        objectData_noAssyPn =[]
        objectData_excessOrLackTape =[]
        objectData_lackingSpliceTape =[]
        objectData_tapeMatCodeWithoutLabor =[]


        #check the object report auditor reference from wb
        read_object_report_ref_file = pd.read_excel(object_report_reference_path, index_col=None,header=None, dtype=str, sheet_name='AKU Review_Optional SO')   
        objRepRef =pd.DataFrame(index=range(read_object_report_ref_file.shape[0]+1),columns=range(read_object_report_ref_file.shape[1]+1))
        objRepRef.iloc[1:,1:]=read_object_report_ref_file.values
        objRepRef = objRepRef.fillna("")
        objRepRef = objRepRef.astype(str)

        #find the header of objRepRef (object report reference)
        oi = objRepRef.get(1).tolist()
        for i,r in enumerate(oi):
            if r != "": 
                header = i
                break
        #get the column of objRepRef (object report reference) and place it to a var
        oi1 = objRepRef.loc[header,:].values.tolist()
        for i,r in enumerate(oi1):
            if r == 'Description': orhDescription = objRepRef.get(i).tolist()
            if r == 'AKU Comments': orhAkuComments = objRepRef.get(i).tolist()
            if r == 'Component TYPE CODE': orhCompTypeCode =objRepRef.get(i).tolist()
            if r == 'SO to prompt check if applicable': orhSOtoPrompt = objRepRef.get(i).tolist()
            if r == 'Component Mat Code': orhCompMatCode = objRepRef.get(i).tolist()
            if r == 'SO PN': orhSOPN = objRepRef.get(i).tolist()
        
        #find the header of objContent (object report content)
        oi = objContent.get(1).tolist()
        for i,r in enumerate(oi):
            if r == 'Name':
                header = i
                headerObjectReport =i
                break
        #get the column of objContent (object report content) and place it to a var
        holder = []
        isModular = False
        oi1 = objContent.loc[header,:].values.tolist()
        for i,r in enumerate(oi1):
            if r== 'Name': ohName = i
            if r== 'EPN': ohEPN = i
            if r== 'Type': ohType = i
            if r== 'Group': ohGroup = i
            if r== 'Include On Bom': ohIncOnBOM = i
            if r== 'Mat Code': ohMatCode = i
            if r== 'Owner ': ohOwner = i
            if r== 'Owner Type Code ': ohOwnTypCod = i
            if r== 'Include On Cut Chart': ohIncOnCut = i
            if r== 'Is Assembly ': ohIsAssy = i
            if r== 'UOM': 
                ohUOM = i
                ohfirstDer = i+1
            if r== 'Module Owned': 
                isModular =True
                ohModOwned = i
                modOwnCol = objContent.get(i).tolist()
                for ix, moc in enumerate(modOwnCol):
                    if moc == '0': holder.append(ix)
                objContent.drop(holder, inplace=True)

        #! version 1.5
        #!find the first rows and columns into a variable
        #!From insulation report codes
        ii = insuContent.get(1).tolist() 
        for i,cellVal in enumerate(ii): 
            if cellVal == "Route": 
                header = i
                break
        colVal = insuContent.loc[header,:].values.tolist()
        for i,cVal in enumerate(colVal):
            if cVal == 'Application Method': Insu_ApplicationMethod = insuContent.get(i).tolist() 
            if cVal == 'Insulation Layer Name': Insu_InsulationLayerName = insuContent.get(i).tolist() 

        def so_audits(issue_name, issue_check): #* SO_AUDITS
            for i,x in enumerate(orhSOtoPrompt):
                checkInObjectReport =[]
                if i >= 3 and x != '' and orhSOPN[i] != '':
                    typeCodes = orhCompTypeCode[i].replace(" ","").replace(",","/").split("/")
                    matCodes = orhCompMatCode[i].replace(" ","").replace(",","/").split("/")
                    SOToPrompt = x
                    SOPn = orhSOPN[i]
                    if typeCodes != ['']:  [checkInObjectReport.append(i) for i,oc in enumerate(objContent.values) if oc[ohType] in typeCodes]
                    if matCodes != ['']: [checkInObjectReport.append(i) for i,oc in enumerate(objContent.values) if oc[ohMatCode] in matCodes]
                    for x in checkInObjectReport:
                        objectData_so_audits.append([
                            objContent.values[x][ohName],
                            objContent.values[x][ohEPN],
                            objContent.values[x][ohType],
                            objContent.values[x][ohGroup],
                            objContent.values[x][ohMatCode],
                            'Yes' if objContent.values[x][ohIncOnBOM] == '1' else 'No',
                            SOToPrompt,
                            SOPn])

            if objectData_so_audits !=[]: dictionaryEntry(issue_name, row_data=objectData_so_audits, reportKind=hobj1, issueName=issue_check) #!new new new 2.0

        def others_nonSemPnInBom(issue_name, issue_check):
            for i,oc in enumerate(objContent.values):
                if i>=headerObjectReport+2 and oc[ohEPN]!="" and  oc[ohIncOnBOM]=='1' and (len(oc[ohEPN])!=9 or ((oc[ohEPN])[0] =='-' and (oc[ohEPN])[0] =='_') or ((oc[ohEPN])[0]!='E' and (oc[ohEPN])[0]!='1' and (oc[ohEPN])[0]!='2' and (oc[ohEPN])[0]!='3' and (oc[ohEPN])[0]!='5')):
                    objectData_nonSemPnInBom.append([
                        objContent.values[i][ohName],
                        objContent.values[i][ohEPN],
                        objContent.values[i][ohType],
                        objContent.values[i][ohGroup],
                        'Yes' if objContent.values[i][ohIncOnBOM] == '1' else 'No']) 
            if objectData_nonSemPnInBom !=[]: dictionaryEntry(issue_name, row_data=objectData_nonSemPnInBom, reportKind=hobj2, issueName=issue_check) #!new new new 2.0
                    
        def others_semPnNotInBom(issue_name, issue_check):
            for i,oc in enumerate(objContent.values):
                if isModular: repKnd = hobj21
                else: repKnd = hobj2
                if i>=headerObjectReport+2 and  oc[ohIncOnBOM]=='0' and len(oc[ohEPN])==9 and ((oc[ohEPN])[0]=='E' or (oc[ohEPN])[0]=='1' or (oc[ohEPN])[0]=='2' or (oc[ohEPN])[0]=='3' or (oc[ohEPN])[0]=='5'):
                    objectData_semPnNotInBom.append([
                        objContent.values[i][ohName],
                        objContent.values[i][ohEPN],
                        objContent.values[i][ohType],
                        objContent.values[i][ohGroup],
                        'Yes' if objContent.values[i][ohIncOnBOM] == '1' else 'No',
                        objContent.values[i][ohModOwned] if isModular else None]) 
            if objectData_semPnNotInBom !=[]: dictionaryEntry(issue_name, row_data=objectData_semPnNotInBom, reportKind=repKnd, issueName=issue_check) #!new new new 2.0
                    
        def others_needFixations(issue_name, issue_check):
            for i,x in enumerate(orhSOtoPrompt):
                if x=='Need Fixations':
                    checkInObjectReport =[]
                    typeCodes = orhCompTypeCode[i].replace(" ","").replace(",","/").split("/")
                    matCodes = orhCompMatCode[i].replace(" ","").replace(",","/").split("/")
                    if typeCodes != ['']:  [checkInObjectReport.append(i) for i,oc in enumerate(objContent.values) if oc[ohType] in typeCodes]
                    if matCodes != ['']: [checkInObjectReport.append(i) for i,oc in enumerate(objContent.values) if oc[ohMatCode] in matCodes]

                    for x in checkInObjectReport:
                        objectData_needFixations.append([
                        objContent.values[x][ohName],
                        objContent.values[x][ohEPN],
                        objContent.values[x][ohType],
                        objContent.values[x][ohGroup],
                        'Yes' if objContent.values[x][ohIncOnBOM] == '1' else 'No'])
                        '',
            if objectData_needFixations !=[]: dictionaryEntry(issue_name, row_data=objectData_needFixations, reportKind=hobj2, issueName=issue_check) #!new new new 2.0

        def others_needSoForWelding(issue_name, issue_check):
            for i,x in enumerate(orhSOtoPrompt):
                if x=='Need SO for Welding Process':
                    checkInObjectReport =[]
                    typeCodes = orhCompTypeCode[i].replace(" ","").replace(",","/").split("/")
                    matCodes = orhCompMatCode[i].replace(" ","").replace(",","/").split("/")
                    akuComments = orhAkuComments[i]
                    if typeCodes != ['']:  [checkInObjectReport.append(i) for i,oc in enumerate(objContent.values) if oc[ohType] in typeCodes]
                    if matCodes != ['']: [checkInObjectReport.append(i) for i,oc in enumerate(objContent.values) if oc[ohMatCode] in matCodes]

                    for x in checkInObjectReport:
                        objectData_needSoForWelding.append([
                        objContent.values[x][ohName],
                        objContent.values[x][ohEPN],
                        objContent.values[x][ohType],
                        objContent.values[x][ohGroup],
                        'Yes' if objContent.values[x][ohIncOnBOM] == '1' else 'No',
                        akuComments])
                        "",
            if objectData_needSoForWelding !=[]: dictionaryEntry(issue_name, row_data=objectData_needSoForWelding, reportKind=hobj3, issueName=issue_check) #!new new new 2.0
        
        def others_typeCodesNoLabor(issue_name, issue_check):
            for i,x in enumerate(orhDescription):
                if x=='Type Codes Without Labor':
                    checkInObjectReport =[]
                    typeCodes = orhCompTypeCode[i].replace(" ","").replace(",","/").split("/")
                    matCodes = orhCompMatCode[i].replace(" ","").replace(",","/").split("/")
                    if typeCodes != ['']:  [checkInObjectReport.append(i) for i,oc in enumerate(objContent.values) if oc[ohType] in typeCodes]
                    if matCodes != ['']: [checkInObjectReport.append(i) for i,oc in enumerate(objContent.values) if oc[ohMatCode] in matCodes]

                    for x in checkInObjectReport:
                        objectData_typeCodesNoLabor.append([
                        objContent.values[x][ohName],
                        objContent.values[x][ohEPN],
                        objContent.values[x][ohType],
                        objContent.values[x][ohGroup],
                        'Yes' if objContent.values[x][ohIncOnBOM] == '1' else 'No',
                        orhAkuComments[i]])
            if objectData_typeCodesNoLabor !=[]: dictionaryEntry(issue_name, row_data=objectData_typeCodesNoLabor, reportKind=hobj3, issueName=issue_check) #!new new new 2.0
            
        def others_excessOrLackTape(issue_name, issue_check):
            allTapes =[]
            #get the column of 1st and last derivative
            for i,hr in enumerate(objContent.values[headerObjectReport]):
                if hr=='UOM':
                    firstDerivative = i+1
                    lastDerivative = len(objContent.values[headerObjectReport])
            allTapes = [oc for i,oc in enumerate(objContent.values) if i>=headerObjectReport+2 and oc[ohGroup]=='Tape']
            if allTapes != []:
                allTapes =pd.DataFrame(allTapes).replace('',0)
                for d in range(firstDerivative, lastDerivative):
                    der = pd.DataFrame(allTapes.get(d).tolist(), dtype=float)
                    sumder = round((der.sum()/1000)[0],2)

                    #big harness
                    if harnSize.get() ==1:
                        harnessSize = 'Big'
                        maxAllowable =  348
                        checkUsage = 'OK' if sumder > 0 and sumder < 348 else 'Check the tape usage in the drawing!'
                    else:
                        harnessSize = 'Small/Medium'
                        maxAllowable =  48
                        checkUsage = 'OK' if sumder > 0 and sumder < 48 else 'Check the tape usage in the drawing!'

                    objectData_excessOrLackTape.append([
                        objContent.values[headerObjectReport][d],
                        harnessSize,
                        sumder,
                        maxAllowable,
                        checkUsage
                    ])
            if objectData_excessOrLackTape !=[]: dictionaryEntry(issue_name, row_data=objectData_excessOrLackTape, reportKind=hobj4, issueName=issue_check) #!new new new 2.0
            
        def others_noAssyPn(issue_name, issue_check):
            for i,oc in enumerate(objContent.values):
                if i>=headerObjectReport+2 and  oc[ohIsAssy]=='1' and oc[ohIncOnCut]=="" and oc[ohEPN]=="":
                    objectData_noAssyPn.append([
                        objContent.values[i][ohName],
                        objContent.values[i][ohEPN],
                        objContent.values[i][ohIncOnCut],
                        objContent.values[i][ohIsAssy],
                        f'Add the Assembly GPN in "Edit Assembly"',
                        ""]) 
            if objectData_noAssyPn !=[]: dictionaryEntry(issue_name, row_data=objectData_noAssyPn, reportKind=hobj5, issueName=issue_check) #!new new new 2.0
            
        def others_lackingSpliceTapeUsage(issue_name, issue_check): #objectData_lackingSpliceTape
            for i,x in enumerate(objContent.values):
                usage = 0
                if x[ohGroup].upper() == 'TAPE' and x[ohType] not in ['ELTE', 'IDEN'] and x[ohOwnTypCod] in ['SPLU', 'SPLC']:
                    for qty in range(ohfirstDer, len(objContent.values[headerObjectReport])):
                        value = objContent.values[i][qty]
                        if value != "":
                            if float(value)<40:
                                usage = value
                                objectData_lackingSpliceTape.append([
                                    objContent.values[i][ohName],
                                    objContent.values[i][ohEPN],
                                    objContent.values[i][ohType],
                                    objContent.values[i][ohMatCode],
                                    objContent.values[i][ohOwner],
                                    objContent.values[i][ohOwnTypCod],
                                    usage,
                                    'Check the Splice Tape Usage!'
                                ])
                                break
                            else: break
            if objectData_lackingSpliceTape !=[]: dictionaryEntry(issue_name, row_data=objectData_lackingSpliceTape, reportKind=hobj6, issueName=issue_check) #!new new new 2.0
            
        def others_tapeMatCodeWithoutLaborForSpiralNOverlap(issue_name, issue_check): #!new 1.5
            for i,x in enumerate(orhSOtoPrompt):
                if x=='Tape Material Codes':
                    checkInObjectReport1 =[]
                    checkInObjectReport2 =[]
                    typeCodes = orhCompTypeCode[i]
                    matCodes = orhCompMatCode[i].replace(" ","").replace(",","/").split("/")
                    if typeCodes == 'TAPE':
                        if matCodes != ['']: [checkInObjectReport1.append(inx) for inx,oc in enumerate(objContent.values) if oc[ohMatCode] not in matCodes and oc[ohType] == 'TAPE']
                    for cior in checkInObjectReport1:
                        for k, iln in enumerate(Insu_InsulationLayerName):
                            if objContent.values[cior][ohName] == iln and Insu_ApplicationMethod[k] in ["Overlap Tape", "Spiral Tape"]:
                                checkInObjectReport2.append(cior)
                                break
                    for x in checkInObjectReport2:
                        objectData_tapeMatCodeWithoutLabor.append([
                        objContent.values[x][ohName],
                        objContent.values[x][ohEPN],
                        objContent.values[x][ohType],
                        objContent.values[x][ohGroup],
                        objContent.values[x][ohMatCode],
                        'Yes' if objContent.values[x][ohIncOnBOM] == '1' else 'No',
                        orhAkuComments[i]])
            if objectData_tapeMatCodeWithoutLabor !=[]: dictionaryEntry(issue_name, row_data=objectData_tapeMatCodeWithoutLabor, reportKind=hobj7, issueName=issue_check) #!new new new 2.0

        
        ws_row = ws_start_row
        while ws_row <= ws.max_row:
            ws_name = ws.cell(ws_row,1).value
            ws_check = (ws.cell(ws_row,4).value)
            ws_check_l = (ws.cell(ws_row,4).value).lower()
            match ws_check_l:
                case 'special operation audits': so_audits(ws_name, ws_check)
                case 'non sem pn included on bom': others_nonSemPnInBom(ws_name, ws_check)
                case 'sem pn not included on bom': others_semPnNotInBom(ws_name, ws_check)
                case 'type codes without labor': others_typeCodesNoLabor(ws_name, ws_check)
                case 'excess or lacking tape usage (total per derivative)': others_excessOrLackTape(ws_name, ws_check)
                case 'tape material codes without labor for spiral/overlap': others_tapeMatCodeWithoutLaborForSpiralNOverlap(ws_name, ws_check)
                case 'need so for welding process': others_needSoForWelding(ws_name, ws_check)
                case 'missing assembly part number': others_noAssyPn(ws_name, ws_check)
                case 'need fixations (grommet, bracket clip, channel, id, tube)': others_needFixations(ws_name, ws_check)
                case 'lacking splice tape usage' : others_lackingSpliceTapeUsage(ws_name, ws_check) #!Temp, waiting for advise
            ws_row +=1

        #for status
        label_objRep_status.configure(text="Done ✔️")
    except Exception as error:
        mb.showerror('Object Report Error',f'Object Report Error:\n{error}\n\nClik OK to continue.') 
        label_objRep_status.configure(text="Failed ❌")

def drcCode():
    try:
        lrow = ws.max_row
        
        """
        if theres a need for a comparison!
            1. @ old drc check, get the sheet names except main.
            2. @ new drc check, when the sheet has issue, cross check it in the old if the sheet is found.
            3. new loop for crosschecking the status and remarks and populating it on the new.
        """
        #----------------------------------------------------

        clrow = lrow + 1
        ref_row = 9
        drc_validation = []

        #loop through each items in the Main Sheet (check column)
        while ref_row != clrow:
            saver = []
            ref_issue = (ws.cell(ref_row,4)).value 
            #get the items from DRC of a specific checkingIssue
            for drc_row in drc_list:
                if str(ref_issue).lower() == str(drc_row[3]).lower():
                    saver.append(drc_row)
            if saver == []: 
                ref_row +=1  
                continue
            try: 
                sheet_name = (ws.cell(ref_row,1)).value
                Retain = False
                drc_data = []
                for ss in saver:
                    index = 0
                    drc_data_sub = []

                    Retain =True
                    for i in range(8):
                        if i != 4:
                            index +=1
                            if i < 6: drc_data_sub.append(ss[i])

                    drc_data.append(drc_data_sub)

                    #* dictionary entry, for entire data, appending
                dictionaryEntry(sheetName=sheet_name, row_data=drc_data, reportKind=hdrc, issueName=drc_data_sub[3])
                dictionaryEntry(sheetName='Validated items', row_data=drc_validation, reportKind=hdrc)

                if Retain != True:
                    raise Exception()

                ref_row +=1  

            except:
                ref_row +=1 #added for phase 2
        
        print("DRC DONE")
        #End of DRC Processing

        label_DRC_status.configure(text="Done ✔️")
    except Exception as error:
        mb.showerror('DRC Report Error',f'DRC Report Error:\n{error}\n\nClik OK to continue.') 
        label_DRC_status.configure(text="Failed ❌")

def othersCode():
    sheet_code = list(entire_data['sheet_content'].keys())
    i = 0
    if otherErrors_famcut == []: return 
    while i < len(sheet_code):
        sheet_code_content = entire_data['sheet_content'][sheet_code[i]]
        sheet_code_issue = sheet_code_content['issue'].lower()
        sheet_code_data = sheet_code_content['data']
        match sheet_code_issue:
            case 'wire with zero strip length': #*combine 1
                toRemove = []
                for ind, x in enumerate(sheet_code_data):
                    result = [oe for oe in otherErrors_famcut if sheet_code_issue == oe[0].lower() and oe[1] in x[1] and oe[2] in x[1]]
                    if result == []: toRemove.append(ind)
                for tr in toRemove: sheet_code_data[tr] = 0
                # for i, scd in enumerate(sheet_code_data):
                #     if scd == 0:
                #         sheet_code_data.pop(i) 
                z = 0
                while z < len(sheet_code_data):
                    if sheet_code_data[z] == 0:
                        sheet_code_data.pop(z) 
                        continue
                    else: z+=1

            case "seals plugs required":  #*combine 1
                for ind, x in enumerate(otherErrors_famcut):
                    if x[0].lower() == sheet_code_issue:
                        sheet_code_data.append(['Warning', f"Conn: {x[2]} contains seal in other cavities. Please verify if seal is necessary!", "Family Cutsheet", sheet_code_issue, f'wire: {x[1]}'])
        
        
        i+=1

#endregion



#!Codes for the TKINTER GUI <<<<<
#region TKINTER GUI <<

#!------window settings------------
root = Tk()
username = os.getlogin()
root.title('One Time Audit Tool - Version ' + app_version + ' - ' + username.upper())
root.resizable(False,False)

#!version control
# try:
#     refPath = os.listdir(os.path.dirname(referenceFile))
#     refName = ""
#     cantFindIt = 1
#     latestVer = 0
#     for n in refPath:
#         if n.find("oneTimeAuditReference")!=-1:
#             currentVersion = float((n.split("_")[1]).replace('.xlsx',""))
#             if latestVer == 0:
#                 latestVer = currentVersion
#             if latestVer < currentVersion: #get the latest by its greatest.
#                 latestVer = currentVersion

#             if currentVersion == float(app_version): 
#                 cantFindIt = 0
#                 break
#     if cantFindIt ==1:
#         mb.showinfo('Information',f"The Version of OneTimeAudit App you are using is outdated.\nPlease use the {latestVer} version of the App.") 
#         sys.exit(0)
# except:
#     mb.showerror('File not found!',f'Error: Unable to fetch the reference file!\n\nOne Time Auditor Reference file not found.')
#     sys.exit(0)

#!initialize is used to check the reference file, quit if not found.
initialize()

#!-------initialize-----------------
frm_app = ttk.Frame(root)
label_appc = Label(frm_app, font=('Bahnschrift Light',15,'bold italic'), fg='#0066FF', text="✔️")
label_app = Label(frm_app, font=('Dotum',15,'bold'), fg='#0066FF', text=" ONE TIME AUDIT TOOL 2.0")
# button_about = Label(frm_app, font=('Roboto',9), text="About", cursor='hand2')

separator = ttk.Separator(root, orient='horizontal')

frm_controls1 = ttk.Frame(root)
label_controls1 = Label(frm_controls1, font=('Roboto',10, 'bold'), text="Select the Audit reports.", fg='#808080')
button_controls1_browse = Button(frm_controls1, font=('Roboto',10), text="browse file(s)", command= browseFilesMain, cursor='hand2', width=17, bg='white')
button_controls1_clear = Button(frm_controls1, font=('Roboto',10), text="clear", cursor='hand2', command=lambda:clear_selected("AuditRep"), bg='white')

frm_objRep = ttk.Frame(root)
label_objRep = Label(frm_objRep, font=('Roboto',10, 'bold italic'), text="OBJECT REPORT:")
label_objRep_path = Label(frm_objRep, font=('Roboto',10), bg='#EAEAEA', fg='#808080', text=" ", width=55, anchor=E)
label_objRep_status = Label(frm_objRep, font=('Roboto',10), text=" ", width=28, bg='#D0CECE')

frm_famcut = ttk.Frame(root)
label_famcut = Label(frm_famcut, font=('Roboto',10, 'bold italic'), text="FAMILY CUTSHEET REPORT:")
label_famcut_path = Label(frm_famcut, font=('Roboto',10), bg='#EAEAEA', fg='#808080', text=" ", width=55, anchor=E)
label_famcut_status = Label(frm_famcut, font=('Roboto',10), text=" ", width=28, bg='#D0CECE')

frm_DRC = ttk.Frame(root)
label_DRC = Label(frm_DRC, font=('Roboto',10, 'bold italic'), text="DRC REPORT:")
label_DRC_path = Label(frm_DRC, font=('Roboto',10), bg='#EAEAEA', fg='#808080', text=" ", width=55, anchor=E)
label_DRC_status = Label(frm_DRC, font=('Roboto',10), text=" ", width=28, bg='#D0CECE')

frm_insu = ttk.Frame(root)
label_insu = Label(frm_insu, font=('Roboto',10, 'bold italic'), text="INSULATION REPORT:")
label_insu_path = Label(frm_insu, font=('Roboto',10), bg='#EAEAEA', fg='#808080', text=" ", width=55, anchor=E)
label_insu_status = Label(frm_insu, font=('Roboto',10), text=" ", width=28, bg='#D0CECE')

separator3 = ttk.Separator(root, orient='horizontal')

clicked1 = StringVar()
clicked1.set('--')
harnSize = IntVar()
frm_harnConfig = ttk.Frame(root)
label_harnSize = Label(frm_harnConfig, font=('Roboto',10, 'bold italic'), text="HARNESS SIZE:")
radio1_harnSize = Radiobutton(frm_harnConfig, variable=harnSize, value=1,font=('Roboto',10),text="Big",width=16, justify=LEFT, anchor=W, bg='#EAEAEA', command=validateWhenClicked)
radio2_harnSize = Radiobutton(frm_harnConfig, variable=harnSize, value=2,font=('Roboto',10),text="Small/Medium",width=16, justify=LEFT, anchor=W, bg='#EAEAEA', command=validateWhenClicked)
label_plant = Label(frm_harnConfig, font=('Roboto',10, 'bold italic'), text="PLANT:")
drop_plant = OptionMenu(frm_harnConfig, clicked1,*drop_down_plant_list, command=validateWhenClicked)
drop_plant.config(width=15)

separator1 = ttk.Separator(root, orient='horizontal')

frm_cmprTo = ttk.Frame(root)
label_cmprTo = Label(frm_cmprTo, font=('Roboto',10, 'bold italic'), text="COMPARE TO (Previous validation result):")
label_cmprTo_path = Label(frm_cmprTo, font=('Roboto',10), bg='#EAEAEA', fg='#808080', text=" ", width=55, anchor=E)
button_cmprTo_browse = Button(frm_cmprTo, font=('Roboto',10), text="browse file", command=browseFileCompare, cursor='hand2', width=17, bg='white')
button_cmprTo_clear = Button(frm_cmprTo, font=('Roboto',10), text="clear", cursor='hand2', command=lambda:clear_selected("CmprRep"), bg='white')

separator2 = ttk.Separator(root, orient='horizontal')

frm_buttons = ttk.Frame(root)
button_run = Button(frm_buttons, font=('Roboto',10), text="Run", width=23, background='#EAEAEA', cursor='hand2', command=keyCode, state=DISABLED)
label_status = Label(frm_buttons, font=('Roboto',10,'italic'), width=60, background="#DEDEDE", text="Select the required files then hit run", fg="black")

frm_version = ttk.Frame(root)
label_version = Label(frm_version, font=('Roboto',9,'italic'), text="Developed by: YGABIANA   |   Version " + app_version, fg="black")

#!-------placing--------------------
frm_app.pack()
label_appc.pack(pady=(5,10), padx=(0,0), side=LEFT)
ToolTip(label_appc,"   click me many times", delay=10)
label_app.pack(pady=(15,15), padx=(0,0), side=LEFT)
label_appc.bind("<Button-1>", easterEgg)
# button_about.pack(pady=(15,15), padx=(230,15), side=RIGHT)
# button_about.bind("<Button-1>", openNewWindow)

separator.pack(fill='x')

frm_controls1.pack()
label_controls1.pack(pady=15,padx=(20,395), side=LEFT)
button_controls1_browse.pack(pady=15,padx=5, side=LEFT)
button_controls1_clear.pack(pady=15,padx=(0,20), side=LEFT)
ToolTip(button_controls1_browse, msg="  Browse Audit reports", delay=0.4)

frm_objRep.pack()
label_objRep.pack(pady=(15,0), padx=(20,630))
label_objRep_path.pack(pady=5, padx=(35,40), side=LEFT)
label_objRep_status.pack(pady=5, padx=20, side=LEFT)

frm_famcut.pack()
label_famcut.pack(pady=(15,0), padx=(20,560))
label_famcut_path.pack(pady=5, padx=(35,40), side=LEFT)
label_famcut_status.pack(pady=5, padx=20, side=LEFT)

frm_DRC.pack()
label_DRC.pack(pady=(15,0), padx=(20,650))
label_DRC_path.pack(pady=5, padx=(35,40), side=LEFT)
label_DRC_status.pack(pady=5, padx=20, side=LEFT)

frm_insu.pack()
label_insu.pack(pady=(15,0), padx=(20,600))
label_insu_path.pack(pady=5, padx=(35,40), side=LEFT)
label_insu_status.pack(pady=5, padx=20, side=LEFT)

separator3.pack(fill='x', pady=(30,0))

frm_harnConfig.pack()
label_harnSize.pack(pady=(15,0), padx=(20,27), side=LEFT)
radio1_harnSize.pack(pady=(15,0), padx=0, side=LEFT)
radio2_harnSize.pack(pady=(15,0), padx=(0,55), side=LEFT)
label_plant.pack(pady=(15,0), padx=0, side=LEFT)
drop_plant.pack(pady=(15,0), padx=(10,40), side=LEFT)

separator1.pack(fill='x', pady=(30,0))

frm_cmprTo.pack()
label_cmprTo.pack(pady=(15,0), padx=(20,475))
label_cmprTo_path.pack(pady=5, padx=(35,90), side=LEFT)
button_cmprTo_browse.pack(pady=5,padx=5, side=LEFT)
ToolTip(button_cmprTo_browse, msg="   ⓘ The Compare feature only works on the previous DRC  \n    Audit result vs the new DRC(.CSV).", delay=0)
button_cmprTo_clear.pack(pady=5,padx=(0,20), side=LEFT)

separator2.pack(fill='x', pady=(10,5))

frm_buttons.pack()
label_status.pack(pady=(20,20),padx=(5,60), side=LEFT)
button_run.pack(pady=(20,20),padx=5,side=RIGHT)
ToolTip(button_run, msg="   ⓘ All required reports must be selected to enable the *Run \n    button.", delay=0.4)

frm_version.pack()
label_version.pack(padx=(0,540))


#!for beta
# buttonTest1 = Button(root, font=('Roboto',10), text="Test CutsheetCheck", width=23, background='#FF7D7D', cursor='hand2', command=lambda:temporary('cc'), state=NORMAL)
# buttonTest2 = Button(root, font=('Roboto',10), text="Test ObjectRepAuditor", width=23, background='#FF7D7D', cursor='hand2', command=lambda:temporary('or'), state=NORMAL)
# buttonTest3 = Button(root, font=('Roboto',10), text="Test InsulationRepAuditor", width=23, background='#FF7D7D', cursor='hand2', command=lambda:temporary('ir'), state=NORMAL)
# buttonTest1.pack(side=LEFT)
# buttonTest2.pack(side=LEFT)
# buttonTest3.pack(side=LEFT)

root.mainloop()

#endregion ######################