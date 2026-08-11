import sys
from PyQt5.QtWidgets import *
from PyQt5 import uic, QtWidgets
import win32com.client
import os
import pandas as pd
import time
import numpy as np
import traceback
import re
from PyQt5.QtGui import QColor, QBrush
from datetime import datetime, date
from docx import Document
from V2_Mail_automation import Ui_Mail_Automation



path = None
file_attach = None
excel_path = None
word_path = None

# ── Default mail body templates ────────────────────────────────────────────────
DEFAULT_INTRO = (
    "Dear Valued Supplier,\n\n"
    "Good day.\n\n"
    "This e-mail is from Thermofisher environmental compliance management team.\n"
    "As a supplier to Thermofisher, you are requested to provide Certificate of Compliance "
    "for the following regulations for requested part.\n\n"
    "1. EU-RoHS\n"
    "2. EU-REACH SVHC (247 SVHC substances)\n"
    "3. REACH Restricted Substances List (Annex XVII) and REACH Authorization List (Annex XIV)\n"
    "4. California Prop 65\n"
    "5. Toxic Substances Control Act (TSCA)\n"
    "6. Persistent Organic Pollutant (EU POP)\n"
    "7. Per- and polyfluoroalkyl substances (PFAS)\n\n"
    "In view of the upcoming expiry of EU RoHS exemptions, please share your action plan for parts currently under \n"
    "exemption, including your proposal for fully EU RoHS-compliant alternatives."
)

DEFAULT_CLOSING = (
    "Could you please support to provide the Certificate of Compliance or Full Material "
    "Disclosure (FMD) for the requested items as soon as possible in your own format. "
    "Or you can use the attached CoC format. If you cannot recognize a part, please indicate "
    "such in your reply.\n\n"
    "Please respond to us within 3 business days from receipt of this email and if you have "
    "any questions, you can contact me at {EMAIL_LINK}.\n"
    "We appreciate your timely response.\n\n"
    "Thank you.\n\n"
    "Regards,\n"
    "{row[7]}\n"
    "Thermofisher Scientific."
)


def get_intro_text():
    """Return the current intro text from the UI editor."""
    return ui.mailIntroTE.toPlainText().strip()


def get_closing_text():
    """Return the current closing text from the UI editor, with placeholders resolved."""
    return ui.mailClosingTE.toPlainText().strip()


def plain_to_html_paragraphs(text):
    """Convert plain-text lines to simple HTML <p> / <br> blocks."""
    lines = text.splitlines()
    html = ""
    for line in lines:
        stripped = line.strip()
        if stripped == "":
            html += "<br>"
        else:
            html += f"{stripped}<br>"
    return html


# ── Data helpers ───────────────────────────────────────────────────────────────

def Data_Extract():
    global df, df1
    df = pd.read_excel(path, sheet_name="Details")   # unique details
    df1 = pd.read_excel(path, sheet_name="Item")     # table details
    df["Result"] = ""
    df["Time"] = ""
    df["valid_mail"] = ""
    df["Email"] = ""


def Get_Excel_Path_xlsx():
    global path
    path, _ = QFileDialog.getOpenFileName(
        None, "Select Supplier Contact Excel File", "", "Excel Files (*.xls *.xlsx *.xls*)"
    )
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
    word_path, _ = QFileDialog.getOpenFileName(
        None, "Select Supplier Contact Word File", "", "Word Files (*.docx)"
    )
    if word_path:
        ui.file_wordLE.setText(word_path)


def fill_table_data(data):
    ui.Mail_Data.setColumnCount(6)
    ui.Mail_Data.setRowCount(df.shape[0])
    for i in range(len(data)):
        for j in range(6):
            ui.Mail_Data.setItem(i, j, QTableWidgetItem(str(data[i][j])))


def Fetch_data_to_tbl():
    global data, path
    path = ui.pathLE.text()
    if path != "":
        Data_Extract()
        try:
            for index, row in df.iterrows():
                if pd.notna(row["E-Mail_ID"]):
                    lmails, valid_detail = [], []
                    emails = row["E-Mail_ID"].split(";")
                    for email in emails:
                        valid = re.match(r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$', email)
                        lmails.append(email) if valid else None
                        valid_detail.append("✅") if valid else valid_detail.append("❌")
                    df.loc[df['Vendor_No.'] == row["Vendor_No."], 'Email'] = ";".join(lmails)
                    df.loc[df['Vendor_No.'] == row["Vendor_No."], 'valid_mail'] = ";".join(valid_detail)

            df.loc[df["valid_mail"] == "", "valid_mail"] = "No Mail ID"
            data = df[["Vendor_No.", "Vendor_Name", "Phone_No.", "E-Mail_ID", "CC", "valid_mail"]]\
                .replace(np.nan, 'NA').values.tolist()
            fill_table_data(data)
        except Exception:
            pass
    else:
        show_info_messagebox("Message Box", "Please Choose the Excel File Path")


# ── Certificate table helper ───────────────────────────────────────────────────

def fill_certificate_table(product_data, mail):
    input_docx = ui.file_wordLE.text()
    output_docx = os.path.join(ui.excel_pathLE.text(), "Certificate of Compliance.docx")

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
        new_row.cells[3].text = ""

    doc.save(output_docx)
    if os.path.exists(output_docx):
        mail.Attachments.Add(output_docx)
    else:
        time.sleep(2)
        mail.Attachments.Add(output_docx)


# ── Mail body builders (now driven by UI editor) ───────────────────────────────

def _resolve_closing(row, accounts):
    """
    Replace placeholder tokens in the closing text with real values.
    {EMAIL_LINK} → a proper HTML mailto anchor tag
    {row[7]}     → sender name
    """
    closing = get_closing_text()
    try:
        sender_email = str(accounts[0]) if accounts else ""
        sender_name  = str(row[7]) if len(row) > 7 else ""
        email_link   = f"<a href='mailto:{sender_email}'>{sender_email}</a>"
        closing = closing.replace("{EMAIL_LINK}", email_link)
        closing = closing.replace("{row[7]}", sender_name)
    except Exception:
        pass
    return closing


def content_attachment(row, accounts):
    intro_html = plain_to_html_paragraphs(get_intro_text())
    closing_html = plain_to_html_paragraphs(_resolve_closing(row, accounts))

    content = f"""
    <html><body><p>
    {intro_html}
    <br>
    {closing_html}
    </p></body></html>
    """
    return content


def content_table(tbl, row, accounts):
    intro_html = plain_to_html_paragraphs(get_intro_text())
    closing_html = plain_to_html_paragraphs(_resolve_closing(row, accounts))

    table_rows = ""
    for k, item in enumerate(tbl):
        table_rows += f"""
        <tr>
          <td>{k + 1}</td>
          <td>{item[0]}</td>
          <td>{item[1]}</td>
          <td>{item[2]}</td>
          <td>{"-" if pd.isna(item[3]) else item[3]}</td>
        </tr>"""

    content = f"""
    <html><body><p>
    {intro_html}
    <br>
    <style>
    table, th, td {{border: 1px solid black; border-collapse: collapse;
                    text-align: center; padding: 5px;}}
    </style>
    <table>
      <tr>
        <th>S.No</th>
        <th>Internal Part Number</th>
        <th>Part Description</th>
        <th>Manufacturer</th>
        <th>Manufacturer Part Number</th>
      </tr>
      {table_rows}
    </table>
    <br>
    {closing_html}
    </p></body></html>
    """
    return content


# ── Send all ───────────────────────────────────────────────────────────────────

def Send_all_mail():
    if ui.pathLE.text() == "":
        show_info_messagebox("Message Box", "Please Choose the Excel File Path")
    if ui.file_attachLE.text() == "":
        show_info_messagebox("Message Box", "Please Choose the Attachment folder Path")
    if ui.excel_pathLE.text() == "":
        show_info_messagebox("Message Box", "Please Choose the Excel folder Path")

    if ui.pathLE.text() != "" and ui.file_attachLE.text() != "" and ui.excel_pathLE.text() != "":
        df = pd.read_excel(ui.pathLE.text(), sheet_name="Details")
        df['E-Mail_ID'] = df['E-Mail_ID'].str.replace(" ", "")
        df1 = pd.read_excel(ui.pathLE.text(), sheet_name="Item")
        df["Result"] = ""   # -4
        df["Time"] = ""     # -3
        df["valid_mail"] = ""  # -2
        df["Email"] = ""    # -1

        df_col = df.columns
        dl = df.values.tolist()

        outlook = win32com.client.Dispatch("Outlook.Application")
        accounts = win32com.client.Dispatch("outlook.Application").Session.Accounts

        for row in dl:
            try:
                if pd.notna(row[3]) and "@" in row[3]:
                    lmails, valid_detail = [], []
                    emails = row[3].split(";")
                    for email in emails:
                        valid = re.match(r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$', email)
                        if valid:
                            lmails.append(email) if valid else None
                        valid_detail.append("✅") if valid else valid_detail.append("❌")

                    row[-1] = ";".join(lmails)
                    row[-2] = ";".join(valid_detail)

                    # print(row)

                    if row[-1] != "":

                        if ui.No_Table.isChecked():
                            
                            ##  No Table No attachment 
                            mail = outlook.CreateItem(0)
                            # mail.SentOnBehalfOfName = 'CMDEnvCompliance@thermofisher.com'
                            mail.To = row[3]
                            if ui.file_wordLE.text() != "":
                                fill_certificate_table(
                                    df1[df1['Vendor_No.'] == row[0]].iloc[:, [1, 3, 4]].values.tolist(), mail
                                )
                            if pd.notna(row[4]):
                                mail.CC = row[4]
                            if pd.notna(row[5]):
                                mail.BCC = row[5]
                            for attach_col in [9, 10, 11]:
                                if pd.notna(row[attach_col]):
                                    mail.Attachments.Add(os.path.join(ui.file_attachLE.text(), str(row[attach_col])))
                            mail.Subject = f"{row[6]}_{row[1]}"

                            # tbl = df1[df1['Vendor_No.'] == row[0]].iloc[:, 1:].values.tolist()

                            mail.HTMLBody = content_attachment(row, accounts)

                            if row[8] == "D":
                                mail.Display()
                                row[-4] = "Displayed"

                            else:
                                mail.Send()
                                row[-4] = "Sent"
                            
                            print(row[1],"==>Done")

                            row[-3] = datetime.now().strftime("%H:%M:%S")
                        

                        else:

                            if df1.loc[df1["Vendor_No."] == row[0]].shape[0] > 10:
                                # Items > 10 → attach as Excel
                                df1[df1['Vendor_No.'] == row[0]].iloc[:, 1:].to_excel(
                                    os.path.join(ui.excel_pathLE.text(), f"{row[1]}.xlsx"), index=False
                                )
                                mail = outlook.CreateItem(0)
                                # mail.SentOnBehalfOfName = 'CMDEnvCompliance@thermofisher.com'
                                mail.To = row[3]
                                if ui.file_wordLE.text() != "":
                                    fill_certificate_table(
                                        df1[df1['Vendor_No.'] == row[0]].iloc[:, [1, 3, 4]].values.tolist(), mail
                                    )
                                if pd.notna(row[4]):
                                    mail.CC = row[4]
                                if pd.notna(row[5]):
                                    mail.BCC = row[5]
                                for attach_col in [9, 10, 11]:
                                    if pd.notna(row[attach_col]):
                                        mail.Attachments.Add(os.path.join(ui.file_attachLE.text(), str(row[attach_col])))
                                mail.Subject = f"{row[6]}_{row[1]}"
                                attach = os.path.join(ui.excel_pathLE.text(), f"{row[1]}.xlsx")
                                mail.Attachments.Add(attach)
                                mail.HTMLBody = content_attachment(row, accounts)
                                if row[8] == "D":
                                    mail.Display()
                                    row[-4] = "Displayed"
                                else:
                                    mail.Send()
                                    row[-4] = "Sent"
                                row[-3] = datetime.now().strftime("%H:%M:%S")
                                print(row[1],"==>Done")
                            
                            else:
                                # Items ≤ 10 → inline table
                                mail = outlook.CreateItem(0)
                                # mail.SentOnBehalfOfName = 'CMDEnvCompliance@thermofisher.com'
                                mail.To = row[3]
                                if ui.file_wordLE.text() != "":
                                    fill_certificate_table(
                                        df1[df1['Vendor_No.'] == row[0]].iloc[:, [1, 3, 4]].values.tolist(), mail
                                    )
                                if pd.notna(row[4]):
                                    mail.CC = row[4]
                                if pd.notna(row[5]):
                                    mail.BCC = row[5]
                                for attach_col in [9, 10, 11]:
                                    if pd.notna(row[attach_col]):
                                        mail.Attachments.Add(os.path.join(ui.file_attachLE.text(), str(row[attach_col])))
                                mail.Subject = f"{row[6]}_{row[1]}"
                                tbl = df1[df1['Vendor_No.'] == row[0]].iloc[:, 1:].values.tolist()
                                mail.HTMLBody = content_table(tbl, row, accounts)
                                if row[8] == "D":
                                    mail.Display()
                                    row[-4] = "Displayed"

                                else:
                                    mail.Send()
                                    row[-4] = "Sent"
                                
                                print(row[1],"==>Done")

                                row[-3] = datetime.now().strftime("%H:%M:%S")
                        
                    else:
                        print(row[1],"==> Error ")
                        row[-1] = "Email Wrong"
                        row[-4] = "No Email ID"
                        row[-3] = datetime.now().strftime("%H:%M:%S")
                
                else:
                    print(row[1]," ==> Error ")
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

        data = pd.DataFrame(dl, columns=df_col)
        data.to_excel(f"{os.getcwd()}_{date.today()}.xlsx")
        print("------------Supplier Contact Completed-----------")
        ui.UndeliverPB.setEnabled(True)
        ui.spinBox.setEnabled(True)
        show_info_messagebox("Final Message", "Every Mail Has been Sent Successfully")


# ── Clear ──────────────────────────────────────────────────────────────────────

def Clear_Excel_Path():
    ui.pathLE.clear()
    ui.excel_pathLE.clear()
    ui.file_attachLE.clear()
    ui.Mail_Data.setRowCount(0)
    ui.spinBox.setValue(0)
    ui.UndeliverPB.setEnabled(False)
    ui.spinBox.setEnabled(False)
    ui.file_wordLE.clear()


# ── Reset mail body to defaults ────────────────────────────────────────────────

def reset_mail_body():
    ui.mailIntroTE.setPlainText(DEFAULT_INTRO)
    ui.mailClosingTE.setPlainText(DEFAULT_CLOSING)


# ── Toggle mail body editor ────────────────────────────────────────────────────

def toggle_mail_body_editor(checked):
    # QGroupBox collapse is handled natively by Qt when checkable=True
    pass


# ── Undelivered report ─────────────────────────────────────────────────────────

def show_info_messagebox(title, message):
    msg = QMessageBox()
    msg.setIcon(QMessageBox.Information)
    msg.setText(message)
    msg.setWindowTitle(title)
    msg.setStandardButtons(QMessageBox.Ok)
    msg.exec_()


def show_info_for_Undeliverymail(title, message):
    show_info_messagebox(title, message)


def UndeliverPB_Btn():
    undeliver = []
    automatic = []
    outlook = win32com.client.Dispatch("Outlook.Application")
    namespace = outlook.GetNamespace("MAPI")
    if ui.pathLE.text() != "":
        dff = pd.read_excel(ui.pathLE.text())
        dff["Undelivered_Mail"] = "Delivered"
        Inbox_folder = namespace.GetDefaultFolder(6)
        messages = Inbox_folder.Items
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

        dff.loc[dff["Vendor_Name"].isin(undeliver), "Undelivered_Mail"] = "Undelivered"
        dff.loc[dff["Vendor_Name"].isin(automatic), "Undelivered_Mail"] = "Automatic reply"
        dff.to_excel(os.path.join(os.getcwd(), "undeliver_report.xlsx"), index=False)
        show_info_for_Undeliverymail("Undelivery Report Message",
                                     "Undelivered Report Has been Created Successfully")
    else:
        show_info_messagebox("Message Box", "Please Choose the Excel File Path")



# ── Main ───────────────────────────────────────────────────────────────────────

if __name__ == '__main__':
    app = QApplication(sys.argv)
    mainwindow = QtWidgets.QMainWindow()
    ui = Ui_Mail_Automation()
    ui.setupUi(mainwindow)

    # Populate the mail body editor with defaults on startup
    reset_mail_body()

    # Wire up all buttons
    ui.Send_All.clicked.connect(Send_all_mail)
    ui.Fetch_Data.clicked.connect(Fetch_data_to_tbl)
    ui.pathPB.clicked.connect(Get_Excel_Path_xlsx)
    ui.excel_pathPB.clicked.connect(Get_Excel_converted_path)
    ui.file_wordPB.clicked.connect(Get_Word_File_path)
    ui.file_attachPB.clicked.connect(Get_File_attachment_path)
    ui.Clear_path.clicked.connect(Clear_Excel_Path)
    ui.UndeliverPB.clicked.connect(UndeliverPB_Btn)
    ui.resetMailBodyPB.clicked.connect(reset_mail_body)
    ui.grpMailBody.toggled.connect(toggle_mail_body_editor)


    mainwindow.show()
    sys.exit(app.exec_())
