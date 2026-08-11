import sys
from PyQt5.QtWidgets import *
from PyQt5 import uic,QtWidgets
# from PyQt5.QtWidgets import QApplication, QWidget
import win32com.client
import os
import pandas as pd
import time
import numpy as np
import traceback
import re
from PyQt5.QtGui import QColor, QBrush
from datetime import datetime,date
from docx import Document
from V2_Mail_automation import Ui_Mail_Automation


path = None
file_attach = None
excel_path = None
word_path = None


def Data_Extract():
    global df,df1
    df = pd.read_excel(path,sheet_name="Details") #unique details
    df1 = pd.read_excel(path,sheet_name="Item") # table details 
    df["Result"] = ""
    df["Time"] = ""
    df["valid_mail"] = ""
    df["Email"] = ""

def Get_Excel_Path_xlsx():
    global path
    path, _ = QFileDialog.getOpenFileName(None, "Select Supplier Contact Excel File", "", "Excel Files (*.xls *.xlsx *.xls*)")
    if path:
        ui.pathLE.setText(path)
        Data_Extract()

def Get_Excel_converted_path():
    global excel_path
    excel_path = QFileDialog.getExistingDirectory(None, "Select Folder Excel Converted Path")
    if excel_path:
        ui.excel_pathLE.setText(excel_path)

def Get_File_attachment_path():
    global file_attach
    file_attach = QFileDialog.getExistingDirectory(None, "Select the Attachment Folder")
    if file_attach:
        ui.file_attachLE.setText(file_attach)

def Get_Word_File_path():
    global word_path
    word_path, _ = QFileDialog.getOpenFileName(None, "Select Supplier Contact Word File", "", "Word Files (*.docx)")
    if word_path:
        ui.file_wordLE.setText(word_path)

def fill_table_data(data):
    ui.Mail_Data.setColumnCount(6)
    ui.Mail_Data.setRowCount(df.shape[0])  
    # print(data)
    for i in range(len(data)):
        
        ui.Mail_Data.setItem(i,0, QTableWidgetItem(str(data[i][0])))
        ui.Mail_Data.setItem(i,1, QTableWidgetItem(str(data[i][1])))
        ui.Mail_Data.setItem(i,2, QTableWidgetItem(str(data[i][2])))
        ui.Mail_Data.setItem(i,3, QTableWidgetItem(str(data[i][3])))
        ui.Mail_Data.setItem(i,4, QTableWidgetItem(str(data[i][4])))
        ui.Mail_Data.setItem(i,5, QTableWidgetItem(str(data[i][5])))

def Fetch_data_to_tbl():
    global data,path
    path = ui.pathLE.text()
    if ui.pathLE.text() != "":
        Data_Extract()
        try:
            for index,row in df.iterrows():
                if pd.notna(row["E-Mail_ID"]):
                    lmails = []
                    valid_detail = []
                    emails = row["E-Mail_ID"].split(";")
                    for email in emails:
                        valid = re.match(r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$', email)
                        lmails.append(email) if valid else "Invalid email address."
                        valid_detail.append("✅") if valid else valid_detail.append("❌")
                    master_email = ";".join(lmails)
                    valid_email = ";".join(valid_detail)
                    df.loc[df['Vendor_No.'] == row["Vendor_No."], 'Email'] = master_email
                    df.loc[df['Vendor_No.'] == row["Vendor_No."], 'valid_mail'] = valid_email

            df.loc[df["valid_mail"]=="","valid_mail"] = "No Mail ID"
            data = df[["Vendor_No.", "Vendor_Name", "Phone_No.", "E-Mail_ID", "CC","valid_mail"]].replace(np.nan, 'NA').values.tolist()
            fill_table_data(data)
        except:
            pass
        # print(df)
    else:
        show_info_messagebox("Message Box", "Please Choose the Excel File Path")

def fill_certificate_table(product_data,mail):
    input_docx = ui.file_wordLE.text()
    output_docx = os.path.join(ui.excel_pathLE.text(),"Certificate of Compliance.docx")

    if os.path.exists(output_docx):
        os.remove(output_docx)

    doc = Document(input_docx)
    product_table = doc.tables[2]
    product_table.style = 'Table Grid'
    for item in product_data:
        new_row = product_table.add_row()
        new_row.cells[0].text = str(item[0])
        new_row.cells[1].text = str(item[1])
        new_row.cells[2].text = str(item[2])
        new_row.cells[3].text = str("")

    
    doc.save(output_docx)
    # time.sleep(1)
    if os.path.exists(output_docx):
        mail.Attachments.Add(output_docx)
    else:
        time.sleep(2)
        mail.Attachments.Add(output_docx)

def content_attachment(row,accounts):
    content = fr"""
    <html>
    <body>
    <p>
    Dear Valued Supplier, <br><br>
    Good day.<br><br>
    This e-mail is from Thermofisher environmental compliance management team.<br>
    As a supplier to Thermofisher, you are requested to provide Certificate of Compliance 
    for the following regulations for requested part.<br><br>
    <ol type="1">
    <li>EU-RoHS</li>
    <li>EU-REACH SVHC (247 SVHC substances)</li>
    <li>REACH Restricted Substances List (Annex XVII) and REACH Authorization List (Annex XIV)</li>
    <li>California Prop 65</li>
    <li>Toxic Substances Control Act (TSCA)</li>
    <li>Persistent Organic Pollutant (EU POP)</li>
    <li>Per- and polyfluoroalkyl substances (PFAS)</li>
    </ol> 
    <br><br>
    Could you please support to provide the Certificate of Compliance or Full Material Disclosure(FMD)
    for the requested items as soon as possible in your own format Or you can use the attached CoC 
    format.If you cannot recognize a part, please indicate such in your reply.<br><br>
    Please respond to us within <b>3 business days</b> from receipt of this email and 
    if you have any questions, you can contact me at <a href='mailto:{accounts[0]}'>{accounts[0]}</a>.<br>
    We appreciate your timely response.<br><br>
    Thank you.<br><br>
    Regards,<br>
    {row[7]}<br>
    Thermofisher Scientific.
    </p>
    </body>
    </html>
    """

    # content += fr"""
    # <html>
    # <body>
    # <p>
    # If you have any questions or need clarification, please do not hesitate to contact us. Your prompt assistance in this matter is greatly appreciated.
    # <br><br>
    # Thank you very much for your cooperation.
    # <br><br>
    # <b>Best regards,</b><br>
    # RaguRam S<br>
    # iLenSys Technologies Private Limited.<br>
    # <img src="data:image/png;base64,{logo_base64}" width="15%"><br>
    # An ISO 9001:2015 and ISO 13485 certified company<br>
    # <a href="https://www.ilensys.com/">https://www.ilensys.com/</a>
    # </p>
    # </body>
    # </html>

    # """
    return content

def content_table(tbl,row,accounts):
    content = fr"""
    <html>
    <body>
    <p>
    Dear Valued Supplier,<br><br>
    Good day.<br><br>
    This e-mail is from Thermofisher environmental compliance management team.<br>
    As a supplier to Thermofisher, you are requested to provide Certificate of Compliance 
    for the following regulations for requested part.<br><br>
    <ol type="1">
    <li>EU-RoHS</li>
    <li>EU-REACH SVHC (247 SVHC substances)</li>
    <li>REACH Restricted Substances List (Annex XVII) and REACH Authorization List (Annex XIV)</li>
    <li>California Prop 65</li>
    <li>Toxic Substances Control Act (TSCA)</li>
    <li>Persistent Organic Pollutant (EU POP)</li>
    <li>Per- and polyfluoroalkyl substances (PFAS)</li>
    </ol> 
    """
    content += """
    <style>
    table, th, td {border: 1px solid black;
      border-collapse: collapse;
      text-align: center;
      padding: 5px;}
    </style>
    <br>
    <table>
      <tr>
        <th>S.No</th>
        <th>Internal Part Number</th>
        <th>Part Description</th>
        <th>Manufacturer</th>
        <th>Manufacturer Part Number</th>
      </tr>"""
    
    for k in range(len(tbl)):
      content +=fr"""
        <tr>
          <td>{k+1}</td>
          <td>{tbl[k][0]}</td>
          <td>{tbl[k][1]}</td>
          <td>{tbl[k][2]}</td>
          <td>{"-" if pd.isna(tbl[k][3]) else tbl[k][3]}</td>
        </tr>
      """

    content += fr"""
    </table>
    <br><br>
    Could you please support to provide the Certificate of Compliance or Full Material Disclosure(FMD)
    for the requested items as soon as possible in your own format Or you can use the attached CoC 
    format.If you cannot recognize a part, please indicate such in your reply.<br><br>
    Please respond to us within <b>3 business days</b> from receipt of this email and 
    if you have any questions, you can contact me at <a href='mailto:{accounts[0]}'>{accounts[0]}</a>.<br>
    We appreciate your timely response.<br><br>
    Thank you.<br><br>
    Regards,<br>
    {row[7]}<br>
    Thermofisher Scientific.
    </p>
    </body>
    </html>
    """

    # content += fr"""
    # <p>
    # Thank you.
    # <br><br>
    # <b>Regards,</b><br>
    # RaguRam S<br>
    # Thermofisher Scientific.<br>    
    # <img src="data:image/png;base64,{logo_base64}" width="15%"><br>
    # An ISO 9001:2015 and ISO 13485 certified company<br>
    # <a href="https://www.ilensys.com/">https://www.ilensys.com/</a>
    # </p>

    # </body>
    # </html>
    # """
    return content

def Send_all_mail():
    if ui.pathLE.text() == "" : show_info_messagebox("Message Box", "Please Choose the Excel File Path")
    if ui.file_attachLE.text() == "": show_info_messagebox("Message Box", "Please Choose the Attachment folder Path")
    if ui.excel_pathLE.text() == "" : show_info_messagebox("Message Box", "Please Choose the Excel folder Path")

    if ui.pathLE.text() != "" and ui.file_attachLE.text() != "" and ui.excel_pathLE.text() != "" :
        df = pd.read_excel(ui.pathLE.text(),sheet_name="Details") #unique details
        df['E-Mail_ID'] = df['E-Mail_ID'].str.replace(" ","")
        
        df1 = pd.read_excel(ui.pathLE.text(),sheet_name="Item") # table details 
        df["Result"] = "" #-4
        df["Time"] = "" #-3
        df["valid_mail"] = "" #-2
        df["Email"] = "" #-1

        df_col = df.columns
        # print(df_col)

        dl = df.values.tolist()
    #     ['Vendor_No.', 'Vendor_Name', 'Phone_No.', 'E-Mail_ID', 'CC', 'BCC',
    #    'Subject', 'End_Name', 'Send/Display', 'Attachment_1', 'Attachment_2',
    #    'Attachment_3', 'Result', 'Time', 'valid_mail', 'Email'],

        outlook = win32com.client.Dispatch("Outlook.Application")
        accounts = win32com.client.Dispatch("outlook.Application").Session.Accounts

        for row in dl:
            try:
                if pd.notna(row[3]) and "@" in row[3]:
                    # print(row[3],"this is id")
                    lmails = []
                    valid_detail = []
                    emails = row[3].split(";")
                    for email in emails:
                        valid = re.match(r'^[A-Za-z0-9._%+-]+@[A-Za-z0-9][A-Za-z0-9.-]*\.[A-Za-z]{2,}$', email)
                        if valid:
                            lmails.append(email)
                        valid_detail.append("✅") if valid else valid_detail.append("❌")
                    master_email = ";".join(lmails)
                    valid_email = ";".join(valid_detail)
                    row[-1] = master_email
                    row[-2] = valid_email

                    #Mail Main File Begins Here
                    print(row[0],row[3])
                    print(df1.loc[df1["Vendor_No."] == row[0]].shape)

                    if row[-1] != "":


                        if df1.loc[df1["Vendor_No."] == row[0]].shape[0] > 10: #Item more than 10 
                            df1[df1['Vendor_No.'] == row[0]].iloc[:, 1:].to_excel(os.path.join(ui.excel_pathLE.text(),\
                                                fr"{row[1]}.xlsx"),index= False)   #Convert the item into excel
                            
                            # print(df1[df1['Vendor_No.'] == row[0]].iloc[:,[1,3,4]].values.tolist(),"master list")


                            mail = outlook.CreateItem(0)
                            
                            # mail.SentOnBehalfOfName = 'CMDEnvCompliance@thermofisher.com'
                            # mail._oleobj_.Invoke(*(64209, 0, 8, 0, 'CMDEnvCompliance@thermofisher.com'))

                            # mail.To = row[-1] # Email ID #RE Fails
                            mail.To = row[3]
                            if ui.file_wordLE.text() != "":
                                fill_certificate_table(df1[df1['Vendor_No.'] == row[0]].iloc[:,[1,3,4]].values.tolist(),mail)


                            if pd.notna(row[4]):  #CC ID
                                mail.CC = row[4]
                            if pd.notna(row[5]): #BCC
                                mail.BCC = row[5]

                            #Attachment File     
                            if pd.notna(row[9]):
                                attach1 = os.path.join(ui.file_attachLE.text(),fr"{row[9]}")
                                mail.Attachments.Add(attach1)
                            if pd.notna(row[10]):
                                attach2 = os.path.join(ui.file_attachLE.text(),fr"{row[10]}")
                                mail.Attachments.Add(attach2)
                            if pd.notna(row[11]):
                                attach3 = os.path.join(ui.file_attachLE.text(),fr"{row[11]}")
                                mail.Attachments.Add(attach3)




                            mail.Subject = fr"{row[6]}_{row[1]}" #Subject

                            attach = os.path.join(ui.excel_pathLE.text(),fr"{row[1]}.xlsx") #excel attachment table
                            mail.Attachments.Add(attach)

                            mail.HTMLBody = content_attachment(row,accounts) #content_table()
                            # mail.Display()
                            # time.sleep(2)
                            if row[8] == "D":
                                mail.Display()
                                row[-4] = "Displayed"
                                row[-3] = datetime.now().strftime("%H:%M:%S")

                            else:
                                mail.Send()
                                row[-4] = "Sent"
                                row[-3] = datetime.now().strftime("%H:%M:%S")
                            
                            

                            print("excel done")
                        
                        else:
                            mail = outlook.CreateItem(0)  # 0 is for mail item
                            # mail.SentOnBehalfOfName = 'CMDEnvCompliance@thermofisher.com'
                            # mail._oleobj_.Invoke(*(64209, 0, 8, 0, 'CMDEnvCompliance@thermofisher.com'))

                            # mail.To = row[-1] # Email ID # Re Fails over here 
                            mail.To = row[3]
                            if ui.file_wordLE.text() != "":
                                fill_certificate_table(df1[df1['Vendor_No.'] == row[0]].iloc[:,[1,3,4]].values.tolist(),mail)


                            if pd.notna(row[4]):  #CC ID
                                mail.CC = row[4]
                            if pd.notna(row[5]): #BCC
                                mail.BCC = row[5]

                            #Attachment File     
                            if pd.notna(row[9]):
                                attach1 = os.path.join(ui.file_attachLE.text(),fr"{row[9]}")
                                mail.Attachments.Add(attach1)
                            if pd.notna(row[10]):
                                attach2 = os.path.join(ui.file_attachLE.text(),fr"{row[10]}")
                                mail.Attachments.Add(attach2)
                            if pd.notna(row[11]):
                                attach3 = os.path.join(ui.file_attachLE.text(),fr"{row[11]}")
                                mail.Attachments.Add(attach3)


                            mail.Subject = fr"{row[6]}_{row[1]}" #Subject

                            tbl = df1[df1['Vendor_No.'] == row[0]].iloc[:, 1:].values.tolist() #item List

                            mail.HTMLBody = content_table(tbl,row,accounts)
                            if row[8] == "D":
                                mail.Display()
                                row[-4] = "Displayed"
                                row[-3] = datetime.now().strftime("%H:%M:%S")
                                print("excel done")
                            else:
                                mail.Send()
                                row[-4] = "Sent"
                                row[-3] = datetime.now().strftime("%H:%M:%S")
                                print("excel done")        

                    else:
                        row[-1] = "Email Wrong"
                        row[-4] = "No Email ID"
                        row[-3] = datetime.now().strftime("%H:%M:%S")

                else:
                    row[-1] = "No Email ID"
                    row[-2] = "No Email ID"
                    row[-3] = datetime.now().strftime("%H:%M:%S")
                    row[-4] = "No Email ID"

            except Exception as e:
                print(f"Error occurred: {e}")
                print(traceback.format_exc())
                row[-1] = "Email Error"
                row[-2] = "Email Error"
                row[-3] = datetime.now().strftime("%H:%M:%S")
                row[-4] = "Mail Not Sent"
                time.sleep(5)
            
        data = pd.DataFrame(dl,columns=df_col)
        # data.to_excel(fr"{os.getcwd()}\Supplier_Contact_{date.today()}.xlsx")
        print(os.path.join(ui.pathLE.text(),fr'Supplier_Contact_{date.today()}.xlsx'))
        data.to_excel(fr"{os.getcwd()}_{date.today()}.xlsx")
        # data.to_excel(os.path.join(fr"{ui.pathLE.text()},Supplier_Contact_date.today().xlsx"))

        print("------------Supplier Contact Completed-----------")

        ui.UndeliverPB.setEnabled(True)
        ui.spinBox.setEnabled(True)
        show_info_messagebox("Final Message","Every Mail Has been Sent Successfully") 

    # else:
    #     show_info_messagebox("Message Box", "Please Choose the Excel File Path")

def show_info_messagebox(title, message):
    msg = QMessageBox()
    msg.setIcon(QMessageBox.Information)
    msg.setText(message)  # The message to display
    msg.setWindowTitle(title)  # The title of the message box
    msg.setStandardButtons(QMessageBox.Ok)  # Ok button
    msg.exec_()

def show_info_for_Undeliverymail(title, message):
    msg = QMessageBox()
    msg.setIcon(QMessageBox.Information)
    msg.setText(message)  # The message to display
    msg.setWindowTitle(title)  # The title of the message box
    msg.setStandardButtons(QMessageBox.Ok)  # Ok button
    msg.exec_()

#------------Clear the Excel Path---------------------
def Clear_Excel_Path():
    ui.pathLE.clear()
    ui.excel_pathLE.clear()
    ui.file_attachLE.clear()
    ui.Mail_Data.setRowCount(0)
    ui.spinBox.setValue(0) 
    ui.UndeliverPB.setEnabled(False)
    ui.spinBox.setEnabled(False)
    ui.file_wordLE.clear()
    # data = ""
    # print(ui.file_wordLE.text(),"dtaaaa")

def UndeliverPB_Btn():
    undeliver = []
    automatic = []
    print(ui.spinBox.value())
    outlook = win32com.client.Dispatch("Outlook.Application")
    namespace = outlook.GetNamespace("MAPI")
    if ui.pathLE.text() != "":
        dff = pd.read_excel(ui.pathLE.text())
        dff["Undelivered_Mail"] = "Delivered"
        # print(dff)
        Inbox_folder = namespace.GetDefaultFolder(6) #inbox
        messages = Inbox_folder.Items
        # print(len(messages))
        messages.Sort("[SentOn]", True)
        count = 0
        for msg in messages:
            if count >= ui.spinBox.value():
                break
            if "Undeliverable" in msg.Subject and "_" in msg.Subject:
                undeliver.append(msg.Subject.split("_")[-1])
            count += 1
            if "Automatic reply" in msg.Subject and "_" in msg.Subject:
                automatic.append(msg.Subject.split("_")[-1])
            count += 1

        # print(undeliver)
        # print(dff.shape[0])
        dff.loc[dff["Vendor_Name"].isin(undeliver),"Undelivered_Mail"] = "Undelivered"
        dff.loc[dff["Vendor_Name"].isin(automatic),"Undelivered_Mail"] = "Automatic reply"

        # print(dff)"Automatic reply"
        # dff.to_excel(os.path.join("\\".join(path.split("\\")[:-1]),"undeliver_report.xlsx"),index= False)
        dff.to_excel(os.path.join(os.getcwd(),"undeliver_report.xlsx"),index= False)

        show_info_for_Undeliverymail("Undelivery Report Message","Undelivered Report Has been Created Successfully") 
    else:
        show_info_messagebox("Message Box", "Please Choose the Excel File Path")


if __name__ == '__main__':
    app = QApplication(sys.argv)  
    mainwindow = QtWidgets.QMainWindow()
    ui = Ui_Mail_Automation()
    ui.setupUi(mainwindow)

    

    ui.Send_All.clicked.connect(Send_all_mail)
    ui.Fetch_Data.clicked.connect(Fetch_data_to_tbl)
    ui.pathPB.clicked.connect(Get_Excel_Path_xlsx)
    ui.excel_pathPB.clicked.connect(Get_Excel_converted_path)

    ui.file_wordPB.clicked.connect(Get_Word_File_path)

    ui.file_attachPB.clicked.connect(Get_File_attachment_path)
    ui.Clear_path.clicked.connect(Clear_Excel_Path)
    ui.UndeliverPB.clicked.connect(UndeliverPB_Btn)

    # Initialize QApplication
    mainwindow.show()
    sys.exit(app.exec_())
