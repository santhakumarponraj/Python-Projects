import os
import shutil
import pandas as pd
import sys
from PyQt5.QtWidgets import *
from PyQt5 import uic,QtWidgets
from openpyxl import load_workbook
from Ui_Rename import Ui_Rename_Report

source_path = None
destination_path = None
excel_path = None


def show_info_messagebox(title, message):
    msg = QMessageBox()
    msg.setIcon(QMessageBox.Information)
    msg.setText(message)  # The message to display
    msg.setWindowTitle(title)  # The title of the message box
    msg.setStandardButtons(QMessageBox.Ok)  # Ok button
    msg.exec_()


def Get_Source_Path():
    global source_path
    source_path = QFileDialog.getExistingDirectory(None, "Select the Source Folder Path")
    if source_path:
        ui.SourceLE.setText(source_path)


def Get_Destination_Path():
    global destination_path
    destination_path = QFileDialog.getExistingDirectory(None, "Select the Destination Folder Path")
    if destination_path:
        ui.DestinationLE.setText(destination_path)


def Get_Excel_Path():
    global excel_path
    excel_path, _ = QFileDialog.getOpenFileName(None, "Select the Excel File", "", "Excel Files (*.xls *.xlsx *.xls*)")
    if excel_path:
        ui.ExcelLE.setText(excel_path)


def Copy_Execute_Data():
    # print("Execute Data")
    if ui.SourceLE.text() and ui.DestinationLE.text() and ui.ExcelLE.text():
        # print(ui.SourceLE.text())
        # print(ui.DestinationLE.text())
        # print(ui.ExcelLE.text())
        df = pd.read_excel(ui.ExcelLE.text())
        # print(df.values.tolist())
        data = df.values.tolist()
        for i in data:
            print(i)
            try:
                shutil.copy(os.path.join(ui.SourceLE.text(),i[0]), os.path.join(ui.DestinationLE.text(),i[1]))
                # shutil.copy(os.path.join(source,i[0]), os.path.join(destination,i[1]))
            except:
                print("no such file name")
            # for j in i:

        print("=================completed=====================================")

        ui.Result.setText("=================completed=====================================")

    else:
        show_info_messagebox("Error Message", "Please Select the needed Folders and Excel File")


def Move_Execute_Data():
    # print("Execute Data")
    if ui.SourceLE.text() and ui.DestinationLE.text() and ui.ExcelLE.text():
        # print(ui.SourceLE.text())
        # print(ui.DestinationLE.text())
        # print(ui.ExcelLE.text())
        df = pd.read_excel(ui.ExcelLE.text())
        # print(df.values.tolist())
        data = df.values.tolist()
        for i in data:
            print(i)
            try:
                shutil.move(os.path.join(ui.SourceLE.text(),i[0]), os.path.join(ui.DestinationLE.text(),i[1]))
                # shutil.copy(os.path.join(source,i[0]), os.path.join(destination,i[1]))
            except:
                print("no such file name")
            # for j in i:

        print("=================completed=====================================")

        ui.Result.setText("=================completed=====================================")

    else:
        show_info_messagebox("Error Message", "Please Select the needed Folders and Excel File")


def FMD_Rename_Data():
    # print("Working")
    if ui.SourceLE.text() and ui.DestinationLE.text() and ui.ExcelLE.text():
        # print(ui.SourceLE.text())
        # print(ui.DestinationLE.text())
        # print(ui.ExcelLE.text())
        df = pd.read_excel(ui.ExcelLE.text())
        # print(df.values.tolist())
        data = df.values.tolist()
        for i in data:
            mfrName = '_'.join(i[1].split("_")[1:-1])
            try:
                wb_obj = load_workbook(os.path.join(ui.SourceLE.text(),i[0]))
                sheet_obj = wb_obj.active
                if sheet_obj["A1"].value in ['Manufacturer Name','manufacturer_name','Manufacturer_Name']:
                    sheet_obj["B2"] = mfrName.replace('!','/')
                else:
                    sheet_obj["B3"] = mfrName.replace('!','/')

                wb_obj.save(os.path.join(ui.DestinationLE.text(),i[1]))
                print(fr"==============={i[1]}====================")
            except:
                print(fr"========{i[0]}=======no such file name==========")

        ui.Result.setText("=================completed=====================================")
    
    else:
        show_info_messagebox("Error Message", "Please Select the needed Folders and Excel File")


def Clear_the_Data():
    ui.Result.clear()
    ui.outputFolderPathLE.clear()
    ui.SKUFileLE.clear()
    ui.InputfolderPathLE.clear()

    ui.progressBar.setValue( 0 ) 



if __name__ == '__main__':
    app = QApplication(sys.argv)
    # ui = uic.loadUi(fr"D:\SKR_Ondrive\OneDrive - ILENSYS TECHNOLOGIES PVT. LTD\Desktop\FrameWork\Renaming tool\Ui_Rename.ui")
    # ui = uic.loadUi(fr"{os.getcwd()}\Ui_Rename.ui")
    
    mainWindow = QtWidgets.QMainWindow()
    ui = Ui_Rename_Report()
    ui.setupUi(mainWindow)

    
    ## Choose Path
    ui.SourcePB.clicked.connect(Get_Source_Path)
    ui.DestinationPB.clicked.connect(Get_Destination_Path)
    ui.ExcelPB.clicked.connect(Get_Excel_Path)

    ui.CopyExecutePB.clicked.connect(Copy_Execute_Data)
    ui.MoveExecutePB.clicked.connect(Move_Execute_Data)

    ui.FMD_RenamingPB.clicked.connect(FMD_Rename_Data)


    ui.Clear_path.clicked.connect(Clear_the_Data)

    mainWindow.show()

    sys.exit(app.exec_())