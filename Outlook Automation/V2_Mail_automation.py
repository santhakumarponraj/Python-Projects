from PyQt5 import QtCore, QtGui, QtWidgets


# ── Shared style constants ─────────────────────────────────────────────────────
_BTN_BROWSE  = ("QPushButton{background:#1565c0;color:white;border-radius:4px;"
                "padding:4px 14px;font-weight:bold;}"
                "QPushButton:hover{background:#1976d2;}"
                "QPushButton:pressed{background:#0d47a1;}")

_BTN_WHITE   = ("QPushButton{background:#ffffff;color:#455a64;border:1px solid #b0bec5;"
                "border-radius:4px;padding:5px 14px;}"
                "QPushButton:hover{background:#f5f5f5;}"
                "QPushButton:pressed{background:#e0e0e0;}")

_BTN_BLUE    = ("QPushButton{background:#0288d1;color:white;border-radius:4px;"
                "padding:5px 14px;font-weight:bold;}"
                "QPushButton:hover{background:#039be5;}"
                "QPushButton:pressed{background:#01579b;}")

_BTN_GREEN   = ("QPushButton{background:#2e7d32;color:white;border-radius:4px;"
                "padding:5px 18px;font-weight:bold;font-size:12px;}"
                "QPushButton:hover{background:#388e3c;}"
                "QPushButton:pressed{background:#1b5e20;}")

_BTN_ORANGE  = ("QPushButton{background:#e65100;color:white;border-radius:4px;"
                "padding:5px 14px;font-weight:bold;}"
                "QPushButton:hover{background:#f4511e;}"
                "QPushButton:pressed{background:#bf360c;}")

_BTN_RESET   = ("QPushButton{background:#e3f2fd;color:#1565c0;border:1px solid #90caf9;"
                "border-radius:4px;padding:4px 12px;}"
                "QPushButton:hover{background:#bbdefb;}")

_LE_DISABLED = ("QLineEdit:disabled{background:#eeeeee;color:#757575;"
                "border:1px solid #cfd8dc;border-radius:4px;padding:3px 6px;}")

_GRP_GREY    = ("QGroupBox{font-weight:bold;font-size:11px;border:1px solid #b0bec5;"
                "border-radius:6px;margin-top:6px;padding-top:4px;background:#f9fafb;}"
                "QGroupBox::title{subcontrol-origin:margin;subcontrol-position:top left;"
                "padding:0 6px;color:#37474f;}")

_GRP_BLUE    = ("QGroupBox{font-weight:bold;font-size:11px;border:1px solid #90caf9;"
                "border-radius:6px;margin-top:6px;padding-top:4px;background:#f1f8fe;}"
                "QGroupBox::title{subcontrol-origin:margin;subcontrol-position:top left;"
                "padding:0 6px;color:#1565c0;}")

_TABLE_STYLE = ("QTableWidget{border:1px solid #cfd8dc;gridline-color:#e0e0e0;"
                "border-radius:4px;font-size:11px;alternate-background-color:#f5f5f5;}"
                "QHeaderView::section{background:#37474f;color:white;padding:5px;"
                "font-weight:bold;border:none;border-right:1px solid #546e7a;}"
                "QTableWidget::item:selected{background:#bbdefb;color:#0d47a1;}")

_TE_STYLE    = ("QTextEdit{border:1px solid #b0bec5;border-radius:4px;"
                "padding:6px;font-size:12px;background:#ffffff;}")


def _label(text, parent=None):
    lbl = QtWidgets.QLabel(text, parent)
    lbl.setStyleSheet("font-weight:normal;color:#455a64;")
    return lbl


def _browse_btn(text, parent=None):
    btn = QtWidgets.QPushButton(text, parent)
    btn.setStyleSheet(_BTN_BROWSE)
    btn.setMinimumWidth(90)
    btn.setSizePolicy(QtWidgets.QSizePolicy.Fixed, QtWidgets.QSizePolicy.Fixed)
    return btn


def _line_edit(placeholder, parent=None):
    le = QtWidgets.QLineEdit(parent)
    le.setEnabled(False)
    le.setPlaceholderText(placeholder)
    le.setStyleSheet(_LE_DISABLED)
    return le


# ══════════════════════════════════════════════════════════════════════════════
class Ui_Mail_Automation:

    def setupUi(self, Mail_Automation):
        Mail_Automation.setObjectName("Mail_Automation")
        Mail_Automation.setWindowTitle("Supplier Contact — Mail Automation")
        Mail_Automation.resize(840, 760)
        Mail_Automation.setMinimumSize(700, 600)

        central = QtWidgets.QWidget(Mail_Automation)
        central.setObjectName("centralwidget")
        Mail_Automation.setCentralWidget(central)

        root = QtWidgets.QVBoxLayout(central)
        root.setSpacing(8)
        root.setContentsMargins(10, 10, 10, 10)

        # ── 1. File Paths ──────────────────────────────────────────────────────
        grp_files = QtWidgets.QGroupBox(" 📂  File Paths ", central)
        grp_files.setStyleSheet(_GRP_GREY)
        form = QtWidgets.QFormLayout(grp_files)
        form.setLabelAlignment(QtCore.Qt.AlignRight | QtCore.Qt.AlignVCenter)
        form.setHorizontalSpacing(10)
        form.setVerticalSpacing(8)
        form.setContentsMargins(12, 14, 12, 10)

        rows = [
            ("Excel Source File :",  "pathLE",       "pathPB",       "No file selected…"),
            ("Word Template File :", "file_wordLE",  "file_wordPB",  "No file selected…"),
            ("Excel Output Folder :","excel_pathLE", "excel_pathPB", "No folder selected…"),
            ("Attachment Folder :",  "file_attachLE","file_attachPB","No folder selected…"),
        ]
        for lbl_text, le_name, pb_name, placeholder in rows:
            le  = _line_edit(placeholder, grp_files)
            pb  = _browse_btn("Browse", grp_files)
            setattr(self, le_name, le)
            setattr(self, pb_name, pb)
            row_widget = QtWidgets.QWidget()
            row_layout = QtWidgets.QHBoxLayout(row_widget)
            row_layout.setContentsMargins(0, 0, 0, 0)
            row_layout.setSpacing(6)
            row_layout.addWidget(le)
            row_layout.addWidget(pb)
            form.addRow(_label(lbl_text), row_widget)

        root.addWidget(grp_files)

        # ── 2. Mail Body Editor ────────────────────────────────────────────────
        self.grpMailBody = QtWidgets.QGroupBox(" ✉  Mail Body Editor ", central)
        self.grpMailBody.setObjectName("grpMailBody")
        self.grpMailBody.setStyleSheet(_GRP_BLUE)
        self.grpMailBody.setCheckable(True)
        self.grpMailBody.setChecked(True)

        mb_layout = QtWidgets.QVBoxLayout(self.grpMailBody)
        mb_layout.setSpacing(6)
        mb_layout.setContentsMargins(10, 14, 10, 8)

        # Tab widget
        self.mailBodyTabs = QtWidgets.QTabWidget(self.grpMailBody)
        self.mailBodyTabs.setObjectName("mailBodyTabs")
        self.mailBodyTabs.setStyleSheet(
            "QTabBar::tab{padding:5px 16px;font-size:11px;}"
            "QTabBar::tab:selected{font-weight:bold;color:#1565c0;"
            "border-bottom:2px solid #1565c0;}")

        # Tab 1 – Intro
        tab_intro = QtWidgets.QWidget()
        tab_intro.setObjectName("tab_intro")
        tl1 = QtWidgets.QVBoxLayout(tab_intro)
        tl1.setContentsMargins(6, 6, 6, 6)
        self.mailIntroTE = QtWidgets.QTextEdit(tab_intro)
        self.mailIntroTE.setObjectName("mailIntroTE")
        self.mailIntroTE.setMinimumHeight(110)
        self.mailIntroTE.setStyleSheet(_TE_STYLE)
        self.mailIntroTE.setPlaceholderText(
            "Edit the opening paragraph of the mail body here…")
        tl1.addWidget(self.mailIntroTE)
        self.mailBodyTabs.addTab(tab_intro, "  Intro / Opening  ")

        # Tab 2 – Closing
        tab_closing = QtWidgets.QWidget()
        tab_closing.setObjectName("tab_closing")
        tl2 = QtWidgets.QVBoxLayout(tab_closing)
        tl2.setContentsMargins(6, 6, 6, 6)
        self.mailClosingTE = QtWidgets.QTextEdit(tab_closing)
        self.mailClosingTE.setObjectName("mailClosingTE")
        self.mailClosingTE.setMinimumHeight(110)
        self.mailClosingTE.setStyleSheet(_TE_STYLE)
        self.mailClosingTE.setPlaceholderText(
            "Edit the closing paragraph…  "
            "Use {EMAIL_LINK} for a clickable mailto link and {row[7]} for sender name.")
        tl2.addWidget(self.mailClosingTE)
        self.mailBodyTabs.addTab(tab_closing, "  Closing / Regards  ")

        mb_layout.addWidget(self.mailBodyTabs)

        # Reset + hint row
        toolbar = QtWidgets.QHBoxLayout()
        toolbar.setSpacing(8)
        self.resetMailBodyPB = QtWidgets.QPushButton("↺  Reset to Default")
        self.resetMailBodyPB.setObjectName("resetMailBodyPB")
        self.resetMailBodyPB.setStyleSheet(_BTN_RESET)
        self.resetMailBodyPB.setMaximumWidth(160)
        self.resetMailBodyPB.setSizePolicy(QtWidgets.QSizePolicy.Fixed,
                                           QtWidgets.QSizePolicy.Fixed)
        toolbar.addWidget(self.resetMailBodyPB)
        toolbar.addStretch()
        self.mailBodyStatusLbl = QtWidgets.QLabel(
            "💡 Use {EMAIL_LINK} for a clickable email link · {row[7]} for sender name")
        self.mailBodyStatusLbl.setObjectName("mailBodyStatusLbl")
        self.mailBodyStatusLbl.setStyleSheet(
            "color:#78909c;font-style:italic;font-size:10px;")
        self.mailBodyStatusLbl.setAlignment(
            QtCore.Qt.AlignRight | QtCore.Qt.AlignVCenter)
        toolbar.addWidget(self.mailBodyStatusLbl)
        mb_layout.addLayout(toolbar)

        root.addWidget(self.grpMailBody)

        # ── 3. Action Bar ──────────────────────────────────────────────────────
        action_frame = QtWidgets.QFrame(central)
        action_frame.setObjectName("frameActions")
        action_frame.setMaximumHeight(58)
        action_frame.setFrameShape(QtWidgets.QFrame.StyledPanel)
        action_frame.setFrameShadow(QtWidgets.QFrame.Raised)
        action_frame.setStyleSheet(
            "QFrame{background:#eceff1;border:1px solid #cfd8dc;border-radius:6px;}")

        act = QtWidgets.QHBoxLayout(action_frame)
        act.setSpacing(8)
        act.setContentsMargins(10, 8, 10, 8)

        self.Clear_path = QtWidgets.QPushButton("🗑  Clear Paths")
        self.Clear_path.setObjectName("Clear_path")
        self.Clear_path.setStyleSheet(_BTN_WHITE)

        self.Fetch_Data = QtWidgets.QPushButton("🔄  Fetch Data")
        self.Fetch_Data.setObjectName("Fetch_Data")
        self.Fetch_Data.setStyleSheet(_BTN_BLUE)


        self.No_Table = QtWidgets.QCheckBox("No_Table")
        self.No_Table.setObjectName("No_Table")
        self.No_Table.setStyleSheet(_BTN_BLUE)


        self.Send_All = QtWidgets.QPushButton("📨  Send All")
        self.Send_All.setObjectName("Send_All")
        self.Send_All.setStyleSheet(_BTN_GREEN)

        lbl_check = QtWidgets.QLabel("Check last")
        lbl_check.setStyleSheet("color:#546e7a;font-size:10px;")

        self.spinBox = QtWidgets.QSpinBox()
        self.spinBox.setObjectName("spinBox")
        self.spinBox.setMinimumWidth(60)
        self.spinBox.setStyleSheet(
            "QSpinBox{border:1px solid #b0bec5;border-radius:4px;padding:3px 6px;}")

        lbl_msgs = QtWidgets.QLabel("msgs")
        lbl_msgs.setStyleSheet("color:#546e7a;font-size:10px;")

        self.UndeliverPB = QtWidgets.QPushButton("📋  Undelivered Report")
        self.UndeliverPB.setObjectName("UndeliverPB")
        self.UndeliverPB.setStyleSheet(_BTN_ORANGE)

        act.addWidget(self.Clear_path)
        act.addWidget(self.Fetch_Data)
        act.addWidget(self.No_Table)
        act.addStretch()
        act.addWidget(self.Send_All)
        act.addWidget(lbl_check)
        act.addWidget(self.spinBox)
        act.addWidget(lbl_msgs)
        act.addWidget(self.UndeliverPB)

        root.addWidget(action_frame)

        # ── 4. Vendor Data Table ───────────────────────────────────────────────
        grp_table = QtWidgets.QGroupBox(" 📋  Vendor Mail Data ", central)
        grp_table.setStyleSheet(
            "QGroupBox{font-weight:bold;font-size:11px;border:1px solid #b0bec5;"
            "border-radius:6px;margin-top:6px;padding-top:4px;background:#fafafa;}"
            "QGroupBox::title{subcontrol-origin:margin;subcontrol-position:top left;"
            "padding:0 6px;color:#37474f;}")

        tbl_layout = QtWidgets.QVBoxLayout(grp_table)
        tbl_layout.setContentsMargins(8, 14, 8, 8)

        self.Mail_Data = QtWidgets.QTableWidget(grp_table)
        self.Mail_Data.setObjectName("Mail_Data")
        self.Mail_Data.setColumnCount(6)
        self.Mail_Data.setRowCount(0)
        self.Mail_Data.setAlternatingRowColors(True)
        self.Mail_Data.setSelectionBehavior(
            QtWidgets.QAbstractItemView.SelectRows)
        self.Mail_Data.setStyleSheet(_TABLE_STYLE)
        self.Mail_Data.horizontalHeader().setStretchLastSection(True)

        for col, hdr in enumerate(
                ["Vendor No.", "Vendor Name", "Phone No.",
                 "E-Mail ID", "CC", "Mail ID Detail"]):
            self.Mail_Data.setHorizontalHeaderItem(
                col, QtWidgets.QTableWidgetItem(hdr))

        tbl_layout.addWidget(self.Mail_Data)
        root.addWidget(grp_table)

        QtCore.QMetaObject.connectSlotsByName(Mail_Automation)


# ── Standalone preview ─────────────────────────────────────────────────────────
if __name__ == "__main__":
    import sys
    app = QtWidgets.QApplication(sys.argv)
    window = QtWidgets.QMainWindow()
    ui = Ui_Mail_Automation()
    ui.setupUi(window)
    window.show()
    sys.exit(app.exec_())
