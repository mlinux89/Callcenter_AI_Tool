import sys   
from PyQt6 import QtCore, QtGui, QtWidgets
from os import getenv , path , system , rename , startfile , makedirs , scandir , remove, walk , getpid,mkdir
from datetime import datetime , timedelta
from time import sleep
import polars as pl
import subprocess
from shutil import move, copy2,rmtree
from openpyxl import Workbook, load_workbook
import warnings
warnings.simplefilter("ignore")
import fastexcel
#xlsxwriter




citrix= getenv('USERNAME')
#db_location = r"D:\\VBOX\\s7ared\\LinuxProjects\\python\\Tickets Tool\\DB\\"

db_location = r"\\fs01-wc-new-07\\shares1\\EGS WFM Application\\LTS\\Linux\\" # for citirx


locationsch = f"C:/Users/{citrix}/Desktop"


# ==========================================
# Class for Draggable Frameless Window
# ==========================================
class DraggableMainWindow(QtWidgets.QMainWindow):
    def __init__(self):
        super().__init__()
        self.dragPos = None

    # عند الضغط بالماوس
    def mousePressEvent(self, event):
        if event.button() == QtCore.Qt.MouseButton.LeftButton:
            # تسجيل المسافة بين الماوس وأول النافذة لضمان عدم القفز
            self.dragPos = event.globalPosition().toPoint() - self.frameGeometry().topLeft()
            event.accept()

    # عند تحريك الماوس والزر مضغوط
    def mouseMoveEvent(self, event):
        if event.buttons() == QtCore.Qt.MouseButton.LeftButton and self.dragPos:
            # تحريك النافذة بناءً على الماوس
            self.move(event.globalPosition().toPoint() - self.dragPos)
            event.accept()

    # عند رفع اليد عن الماوس
    def mouseReleaseEvent(self, event):
        self.dragPos = None


class TableModal(QtCore.QAbstractTableModel):
        def __init__(self, data,headers, parent=None):
              super().__init__()
              self._data = data # List of lists (rows of data)
              self._headers = headers or [] # Optional column headers
        
        def rowCount(self,parent=QtCore.QModelIndex()):
                return len(self._data)

        def columnCount(self, parent=QtCore.QModelIndex()):
                return len(self._headers)

        def data(self, index, role=QtCore.Qt.ItemDataRole.DisplayRole):
                if not index.isValid():
                        return None
        
                if role == QtCore.Qt.ItemDataRole.DisplayRole:
                        try: return str(self._data[index.row()][index.column()])
                        except: pass

                        


                return None

        def headerData(self, section, orientation, role):
                if role == QtCore.Qt.ItemDataRole.DisplayRole:
                        if orientation == QtCore.Qt.Orientation.Horizontal:
                                return self._headers[section]
                elif orientation == QtCore.Qt.Orientation.Vertical:
                                return str(section + 1)  # Row numbers

                return None
        
        def add_rows(self, rows):
                if isinstance(rows, pl.DataFrame):
                        if rows.is_empty():
                                return
                        rows = [list(r) for r in rows.rows()]
                elif not rows:
                        return


        # Begin inserting rows
                start_row = len(self._data)
                end_row = start_row + len(rows) - 1

                self.beginInsertRows(QtCore.QModelIndex(), start_row, end_row)
                self._data.extend(rows)  # Add new rows to the data
                self.endInsertRows()
        
        

class Ui_mainform(object):
    def setupUi(self, mainform):
        mainform.setObjectName("mainform")
        mainform.setWindowModality(QtCore.Qt.WindowModality.NonModal)
        mainform.setEnabled(True)
        mainform.resize(1000, 635)
        self.main_window = mainform
        sizePolicy = QtWidgets.QSizePolicy(QtWidgets.QSizePolicy.Policy.Fixed, QtWidgets.QSizePolicy.Policy.Fixed)
        sizePolicy.setHorizontalStretch(0)
        sizePolicy.setVerticalStretch(0)
        sizePolicy.setHeightForWidth(mainform.sizePolicy().hasHeightForWidth())
        mainform.setSizePolicy(sizePolicy)
        mainform.setMinimumSize(QtCore.QSize(1000, 635))
        mainform.setMaximumSize(QtCore.QSize(1000, 635))
        mainform.setBaseSize(QtCore.QSize(0, 0))
        mainform.setFocusPolicy(QtCore.Qt.FocusPolicy.StrongFocus)
        mainform.setContextMenuPolicy(QtCore.Qt.ContextMenuPolicy.DefaultContextMenu)
        mainform.setAcceptDrops(False)
        icon = QtGui.QIcon()
        icon.addFile(path.join(db_location,"res","joke.ico"), QtCore.QSize())
        icon.addPixmap(QtGui.QPixmap(path.join(db_location,"res","joke.ico")), QtGui.QIcon.Mode.Normal, QtGui.QIcon.State.Off)
        mainform.setWindowIcon(icon)
        mainform.setWindowOpacity(1.0)
        mainform.setInputMethodHints(QtCore.Qt.InputMethodHint.ImhNone)
        mainform.setDocumentMode(False)
        mainform.setTabShape(QtWidgets.QTabWidget.TabShape.Rounded)
        mainform.setDockNestingEnabled(False)
        mainform.setUnifiedTitleAndToolBarOnMac(False)
        self.chat_timer = QtCore.QTimer(mainform)
        self.welcome_sent = False
        self.centralwidget = QtWidgets.QWidget(parent=mainform)
        self.centralwidget.setObjectName("centralwidget")
        self.sidebar = QtWidgets.QGroupBox(self.centralwidget)
        self.sidebar.setObjectName(u"sidebar")
        self.sidebar.setGeometry(QtCore.QRect(0, 0, 131, 621))
        self.sidebar.setStyleSheet(u"")
        self.sidebar.setFlat(False)
        self.colormode = QtWidgets.QSlider(parent=mainform)
        self.colormode.setObjectName(u"colormode")
        self.colormode.setGeometry(QtCore.QRect(20, 590, 81, 22))
        self.colormode.setMaximum(2)
        self.colormode.setOrientation(QtCore.Qt.Orientation.Horizontal)
        self.colormode.setInvertedAppearance(False)
        self.colormode.setInvertedControls(False)
        self.colormode.setTickPosition(QtWidgets.QSlider.TickPosition.TicksBothSides)
        self.colormode.setToolTip("Change Application Themes")
        self.settings = QtWidgets.QTabWidget(parent=self.centralwidget)
        self.settings.setEnabled(True)
        self.settings.setGeometry(QtCore.QRect(130, 0, 871, 617))
        sizePolicy = QtWidgets.QSizePolicy(QtWidgets.QSizePolicy.Policy.Fixed, QtWidgets.QSizePolicy.Policy.Fixed)
        sizePolicy.setHorizontalStretch(0)
        sizePolicy.setVerticalStretch(0)
        sizePolicy.setHeightForWidth(self.settings.sizePolicy().hasHeightForWidth())
        self.settings.setSizePolicy(sizePolicy)
        self.settings.setMinimumSize(QtCore.QSize(871, 617))
        self.settings.setMaximumSize(QtCore.QSize(871, 617))
        self.settings.setContextMenuPolicy(QtCore.Qt.ContextMenuPolicy.NoContextMenu)
        self.settings.setAcceptDrops(False)
        self.settings.setStyleSheet("")
        self.settings.setTabPosition(QtWidgets.QTabWidget.TabPosition.North)
        self.settings.setTabShape(QtWidgets.QTabWidget.TabShape.Rounded)
        self.settings.setElideMode(QtCore.Qt.TextElideMode.ElideMiddle)
        self.settings.setUsesScrollButtons(False)
        self.settings.setDocumentMode(False)
        self.settings.setTabsClosable(False)
        self.settings.setMovable(True)
        self.settings.setTabBarAutoHide(False)
        self.settings.setObjectName("settings")
        self.home = QtWidgets.QWidget()
        self.home.setObjectName("home")
        self.textBrowser_2 = QtWidgets.QTextBrowser(parent=self.home)
        self.textBrowser_2.setGeometry(QtCore.QRect(120, 180, 691, 81))
        self.textBrowser_2.setObjectName("textBrowser_2")
        self.settings.addTab(self.home, "")
        self.process = QtWidgets.QWidget()
        self.process.setObjectName("process")
        self.textBrowser = QtWidgets.QTextBrowser(parent=self.process)
        self.textBrowser.setGeometry(QtCore.QRect(0, 0, 861, 581))
        self.textBrowser.setFrameShape(QtWidgets.QFrame.Shape.NoFrame)
        self.textBrowser.setFrameShadow(QtWidgets.QFrame.Shadow.Sunken)
        self.textBrowser.setLineWidth(0)
        self.textBrowser.setCursorWidth(1)
        self.textBrowser.setObjectName("textBrowser")
        self.settings.addTab(self.process, "")
        self.sch = QtWidgets.QWidget()
        self.sch.setObjectName("sch")
        self.plainTextEdit_2 = QtWidgets.QPlainTextEdit(parent=self.sch)
        self.plainTextEdit_2.setGeometry(QtCore.QRect(150, 640, 391, 111))
        self.plainTextEdit_2.setFrameShape(QtWidgets.QFrame.Shape.WinPanel)
        self.plainTextEdit_2.setFrameShadow(QtWidgets.QFrame.Shadow.Sunken)
        self.plainTextEdit_2.setObjectName("plainTextEdit_2")
        sizePolicy = QtWidgets.QSizePolicy(QtWidgets.QSizePolicy.Policy.Minimum, QtWidgets.QSizePolicy.Policy.Fixed)
        sizePolicy.setHorizontalStretch(0)
        sizePolicy.setVerticalStretch(0)
        self.listlobsch = QtWidgets.QListWidget(parent=self.sch)
        self.listlobsch.setGeometry(QtCore.QRect(0, 31, 171, 541))
        self.listlobsch.setObjectName("listlobsch")
        self.listlobsch.setSelectionMode(QtWidgets.QAbstractItemView.SelectionMode.MultiSelection)
        self.listlobsch.setSpacing(5)
        self.label = QtWidgets.QLabel(parent=self.sch)
        self.label.setGeometry(QtCore.QRect(0, 10, 171, 16))
        self.label.setObjectName("label")
        self.groupBox_2 = QtWidgets.QGroupBox(parent=self.sch)
        self.groupBox_2.setGeometry(QtCore.QRect(689, 20, 171, 111))
        self.groupBox_2.setObjectName("groupBox_2")
        self.oldstylesch = QtWidgets.QRadioButton(parent=self.groupBox_2)
        self.oldstylesch.setGeometry(QtCore.QRect(10, 20, 121, 21))
        self.oldstylesch.setObjectName("oldstylesch")
        self.oldstylesch.setChecked(True)
        self.newstylesch = QtWidgets.QRadioButton(parent=self.groupBox_2)
        self.newstylesch.setEnabled(True)
        self.newstylesch.setChecked(False)
        self.newstylesch.setGeometry(QtCore.QRect(10, 70, 131, 20))

        self.schdateview = QtWidgets.QGroupBox(parent=self.sch)
        self.schdateview.setGeometry(QtCore.QRect(690, 230, 171, 151))
        self.schdateview.setObjectName("schdateview")

        self.MTDview = QtWidgets.QRadioButton(parent=self.schdateview)
        self.MTDview.setGeometry(QtCore.QRect(10, 20, 121, 20))
        self.MTDview.setObjectName("MTDview")
        self.MTDview.setChecked(False)

        self.WEEKview = QtWidgets.QRadioButton(parent=self.schdateview)
        self.WEEKview.setGeometry(QtCore.QRect(10, 70, 131, 20))
        self.WEEKview.setObjectName("WEEKview")
        self.WEEKview.setChecked(False)

        self.DAYview = QtWidgets.QRadioButton(parent=self.schdateview)
        self.DAYview.setGeometry(QtCore.QRect(10, 120, 131, 20))
        self.DAYview.setObjectName("DAYview")
        self.DAYview.setChecked(False)

        self.dayrosters = QtWidgets.QDateEdit(parent=self.sch)
        self.dayrosters.setGeometry(QtCore.QRect(360, 220, 121, 26))
        self.dayrosters.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        self.dayrosters.setButtonSymbols(QtWidgets.QAbstractSpinBox.ButtonSymbols.NoButtons)
        self.dayrosters.setDateTime(QtCore.QDateTime(QtCore.QDate(2026, 1, 1), QtCore.QTime(0, 0, 0)))
        self.dayrosters.setMaximumDateTime(QtCore.QDateTime(QtCore.QDate(2026, 9, 30), QtCore.QTime(23, 59, 59)))
        self.dayrosters.setMinimumDateTime(QtCore.QDateTime(QtCore.QDate(2026, 1, 1), QtCore.QTime(0, 0, 0)))
        self.dayrosters.setMinimumDate(QtCore.QDate(2026, 1, 1))
        self.dayrosters.setCalendarPopup(True)
        self.dayrosters.calendarWidget().setFirstDayOfWeek(QtCore.Qt.DayOfWeek(1)) ## betaty ana
        self.dayrosters.setObjectName("dayrosters")
        self.dayrosters.setVisible(False)
        self.dayrosters.setFrame(True)



        self.schdate = QtWidgets.QComboBox(parent=self.sch)
        self.schdate.setGeometry(QtCore.QRect(320, 220, 121, 26))
        self.schdate.setLayoutDirection(QtCore.Qt.LayoutDirection.LeftToRight)
        self.schdate.setPlaceholderText("Choose Date")
        self.schdate.setFrame(True)
        self.schdate.setModelColumn(0)
        self.schdate.setObjectName("schdate")
        self.schdate.addItem("Jan-26")
        self.schdate.addItem("Feb-26")
        self.schdate.addItem("Mar-26")
        self.schdate.addItem("Apr-26")
        self.schdate.addItem("May-26")
        self.schdate.addItem("Jun-26")
        self.schdate.addItem("Jul-26")
        self.schdate.addItem("Aug-26")
        self.schdate.addItem("Sep-26")
        self.schdate.setVisible(False)

        font = QtGui.QFont()
        font.setBold(True)
        self.newstylesch.setFont(font)
        self.newstylesch.setObjectName("newstylesch")
        font.setBold(False)
        self.toxlsch = QtWidgets.QPushButton(parent=self.sch)
        self.toxlsch.setGeometry(QtCore.QRect(370, 530, 111, 51))
        self.toxlsch.setIconSize(QtCore.QSize(16, 16))
        self.toxlsch.setAutoDefault(False)
        self.toxlsch.setDefault(False)
        self.toxlsch.setFlat(False)
        self.toxlsch.setObjectName("toxlsch")
        self.groupBox_11 = QtWidgets.QGroupBox(parent=self.sch)
        self.groupBox_11.setGeometry(QtCore.QRect(689, 466, 171, 111))
        self.groupBox_11.setObjectName("groupBox_11")
        self.oldstylesch_2 = QtWidgets.QRadioButton(parent=self.groupBox_11)
        self.oldstylesch_2.setGeometry(QtCore.QRect(10, 20, 121, 21))
        self.oldstylesch_2.setChecked(True)
        self.oldstylesch_2.setObjectName("oldstylesch_2")
        self.newstylesch_2 = QtWidgets.QRadioButton(parent=self.groupBox_11)
        self.newstylesch_2.setGeometry(QtCore.QRect(10, 70, 131, 20))
        font = QtGui.QFont()
        font.setBold(True)
        self.newstylesch_2.setFont(font)
        self.newstylesch_2.setObjectName("newstylesch_2")
        self.settings.addTab(self.sch, "")
        self.requests = QtWidgets.QWidget()
        self.requests.setObjectName("requests")
        self.requestspage = QtWidgets.QTabWidget(parent=self.requests)
        self.requestspage.setGeometry(QtCore.QRect(0, -1, 861, 586))
        self.requestspage.setTabPosition(QtWidgets.QTabWidget.TabPosition.North)
        self.requestspage.setTabShape(QtWidgets.QTabWidget.TabShape.Rounded)
        self.requestspage.setElideMode(QtCore.Qt.TextElideMode.ElideNone)
        self.requestspage.setUsesScrollButtons(False)
        self.requestspage.setDocumentMode(False)
        self.requestspage.setTabsClosable(False)
        self.requestspage.setMovable(True)
        self.requestspage.setTabBarAutoHide(False)
        self.requestspage.setObjectName("requestspage")
        self.shifteditop = QtWidgets.QWidget()
        self.shifteditop.setObjectName("shifteditop")
        self.request = QtWidgets.QComboBox(parent=self.shifteditop)
        self.request.setGeometry(QtCore.QRect(10, 10, 141, 31))
        self.request.setCurrentText("")
        self.request.setPlaceholderText("Choose Request type")
        self.request.setObjectName("request")
        self.request.addItem("Swap Shift")
        self.request.addItem("Move/Cancel Shift")
        self.dayloe_2 = QtWidgets.QDateEdit(parent=self.shifteditop)
        self.dayloe_2.setGeometry(QtCore.QRect(290, 10, 141, 31))
        self.dayloe_2.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        self.dayloe_2.setButtonSymbols(QtWidgets.QAbstractSpinBox.ButtonSymbols.NoButtons)
        self.dayloe_2.setDateTime(QtCore.QDateTime(QtCore.QDate(2026, 1, 1), QtCore.QTime(0, 0, 0)))
        self.dayloe_2.setMaximumDateTime(QtCore.QDateTime(QtCore.QDate(2026, 9, 30), QtCore.QTime(23, 59, 59)))
        self.dayloe_2.setMinimumDateTime(QtCore.QDateTime(QtCore.QDate(2026, 1, 1), QtCore.QTime(0, 0, 0)))
        self.dayloe_2.setMinimumDate(QtCore.QDate(2026, 1, 1))
        self.dayloe_2.setCalendarPopup(True)
        self.dayloe_2.setObjectName("dayloe_2")
        self.dayloe_2.calendarWidget().setFirstDayOfWeek(QtCore.Qt.DayOfWeek(1)) ## betaty ana
        self.dayloe_3 = QtWidgets.QDateEdit(parent=self.shifteditop)
        self.dayloe_3.setGeometry(QtCore.QRect(290, 60, 141, 31))
        self.dayloe_3.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        self.dayloe_3.setButtonSymbols(QtWidgets.QAbstractSpinBox.ButtonSymbols.NoButtons)
        self.dayloe_3.setDateTime(QtCore.QDateTime(QtCore.QDate(2026, 1, 1), QtCore.QTime(0, 0, 0)))
        self.dayloe_3.setMaximumDateTime(QtCore.QDateTime(QtCore.QDate(2026, 9, 30), QtCore.QTime(23, 59, 59)))
        self.dayloe_3.setMinimumDateTime(QtCore.QDateTime(QtCore.QDate(2026, 1, 1), QtCore.QTime(0, 0, 0)))
        self.dayloe_3.setMinimumDate(QtCore.QDate(2026, 1, 1))
        self.dayloe_3.setCalendarPopup(True)
        self.dayloe_3.setObjectName("dayloe_3")
        self.dayloe_3.calendarWidget().setFirstDayOfWeek(QtCore.Qt.DayOfWeek(1)) ## betaty ana
        self.dayloe_3.setVisible(False)
        self.comboBox = QtWidgets.QComboBox(parent=self.shifteditop)
        self.comboBox.setGeometry(QtCore.QRect(550, 10, 141, 26))
        self.comboBox.setCurrentText("")
        self.comboBox.setPlaceholderText("Choose New Shift")
        self.comboBox.setObjectName("comboBox")
        self.label_4 = QtWidgets.QLabel(parent=self.shifteditop)
        self.label_4.setGeometry(QtCore.QRect(230, 20, 49, 16))
        self.label_4.setObjectName("label_4")
        self.movedoff = QtWidgets.QLabel(parent=self.shifteditop)
        self.movedoff.setGeometry(QtCore.QRect(230, 70, 49, 16))
        self.movedoff.setObjectName("movedoff")
        self.movedoff.setVisible(False)
        self.login1swap = QtWidgets.QLineEdit(parent=self.shifteditop)
        self.login1swap.setGeometry(QtCore.QRect(10, 161, 81, 31))
        self.login1swap.setInputMask("")
        self.login1swap.setText("")
        self.login1swap.setMaxLength(10)
        self.login1swap.setFrame(True)
        self.login1swap.setEchoMode(QtWidgets.QLineEdit.EchoMode.Normal)
        self.login1swap.setCursorPosition(0)
        self.login1swap.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.login1swap.setCursorMoveStyle(QtCore.Qt.CursorMoveStyle.LogicalMoveStyle)
        self.login1swap.setClearButtonEnabled(True)
        self.login1swap.setObjectName("login1swap")
        self.TLswap1 = QtWidgets.QLabel(parent=self.shifteditop)
        self.TLswap1.setGeometry(QtCore.QRect(430, 160, 191, 31))
        self.TLswap1.setText("")
        self.TLswap1.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        self.TLswap1.setObjectName("TLswap1")
        self.batchswap1 = QtWidgets.QLabel(parent=self.shifteditop)
        self.batchswap1.setGeometry(QtCore.QRect(630, 160, 191, 31))
        self.batchswap1.setText("")
        self.batchswap1.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.batchswap1.setObjectName("batchswap1")
        self.agentnameswap1 = QtWidgets.QLabel(parent=self.shifteditop)
        self.agentnameswap1.setGeometry(QtCore.QRect(220, 160, 191, 31))
        self.agentnameswap1.setText("")
        self.agentnameswap1.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.agentnameswap1.setObjectName("agentnameswap1")
        self.lobswap1 = QtWidgets.QLabel(parent=self.shifteditop)
        self.lobswap1.setGeometry(QtCore.QRect(110, 160, 91, 31))
        self.lobswap1.setText("")
        self.lobswap1.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.lobswap1.setObjectName("lobswap1")
        self.label_6 = QtWidgets.QLabel(parent=self.shifteditop)
        self.label_6.setGeometry(QtCore.QRect(130, 130, 49, 16))
        self.label_6.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.label_6.setObjectName("label_6")
        self.label_11 = QtWidgets.QLabel(parent=self.shifteditop)
        self.label_11.setGeometry(QtCore.QRect(270, 130, 101, 20))
        self.label_11.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.label_11.setObjectName("label_11")
        self.label_12 = QtWidgets.QLabel(parent=self.shifteditop)
        self.label_12.setGeometry(QtCore.QRect(480, 130, 101, 20))
        self.label_12.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.label_12.setObjectName("label_12")
        self.label_13 = QtWidgets.QLabel(parent=self.shifteditop)
        self.label_13.setGeometry(QtCore.QRect(670, 130, 101, 20))
        self.label_13.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.label_13.setObjectName("label_13")
        self.shift1swap1 = QtWidgets.QLabel(parent=self.shifteditop)
        self.shift1swap1.setGeometry(QtCore.QRect(20, 220, 131, 25))
        self.shift1swap1.setText("")
        self.shift1swap1.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.shift1swap1.setObjectName("shift1swap1")
        self.shift1swap2 = QtWidgets.QLabel(parent=self.shifteditop)
        self.shift1swap2.setGeometry(QtCore.QRect(170, 220, 131, 25))
        self.shift1swap2.setText("")
        self.shift1swap2.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.shift1swap2.setObjectName("shift1swap2")
        self.shift3swap1 = QtWidgets.QLabel(parent=self.shifteditop)
        self.shift3swap1.setGeometry(QtCore.QRect(320, 220, 131, 25))
        self.shift3swap1.setText("")
        self.shift3swap1.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.shift3swap1.setObjectName("shift3swap1")
        self.shift4swap1 = QtWidgets.QLabel(parent=self.shifteditop)
        self.shift4swap1.setGeometry(QtCore.QRect(470, 220, 131, 25))
        self.shift4swap1.setText("")
        self.shift4swap1.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.shift4swap1.setObjectName("shift4swap1")
        self.shift5swap1 = QtWidgets.QLabel(parent=self.shifteditop)
        self.shift5swap1.setGeometry(QtCore.QRect(620, 220, 131, 25))
        self.shift5swap1.setText("")
        self.shift5swap1.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.shift5swap1.setObjectName("shift5swap1")
        self.lobswap2 = QtWidgets.QLabel(parent=self.shifteditop)
        self.lobswap2.setGeometry(QtCore.QRect(110, 370, 91, 31))
        self.lobswap2.setText("")
        self.lobswap2.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.lobswap2.setObjectName("lobswap2")
        self.label_25 = QtWidgets.QLabel(parent=self.shifteditop)
        self.label_25.setGeometry(QtCore.QRect(130, 340, 49, 16))
        self.label_25.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.label_25.setObjectName("label_25")
        self.TLswap2 = QtWidgets.QLabel(parent=self.shifteditop)
        self.TLswap2.setGeometry(QtCore.QRect(430, 370, 191, 31))
        self.TLswap2.setText("")
        self.TLswap2.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.TLswap2.setObjectName("TLswap2")
        self.batchswap2 = QtWidgets.QLabel(parent=self.shifteditop)
        self.batchswap2.setGeometry(QtCore.QRect(630, 370, 191, 31))
        self.batchswap2.setText("")
        self.batchswap2.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.batchswap2.setObjectName("batchswap2")
        self.login2swap = QtWidgets.QLineEdit(parent=self.shifteditop)
        self.login2swap.setGeometry(QtCore.QRect(10, 371, 81, 31))
        self.login2swap.setInputMask("")
        self.login2swap.setText("")
        self.login2swap.setMaxLength(10)
        self.login2swap.setFrame(True)
        self.login2swap.setEchoMode(QtWidgets.QLineEdit.EchoMode.Normal)
        self.login2swap.setCursorPosition(0)
        self.login2swap.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.login2swap.setCursorMoveStyle(QtCore.Qt.CursorMoveStyle.LogicalMoveStyle)
        self.login2swap.setClearButtonEnabled(True)
        self.login2swap.setObjectName("login2swap")
        self.agentnameswap2 = QtWidgets.QLabel(parent=self.shifteditop)
        self.agentnameswap2.setGeometry(QtCore.QRect(220, 370, 191, 31))
        self.agentnameswap2.setText("")
        self.agentnameswap2.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.agentnameswap2.setObjectName("agentnameswap2")
        self.shift2swap1 = QtWidgets.QLabel(parent=self.shifteditop)
        self.shift2swap1.setGeometry(QtCore.QRect(20, 430, 131, 25))
        self.shift2swap1.setText("")
        self.shift2swap1.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.shift2swap1.setObjectName("shift2swap1")
        self.shift2swap3 = QtWidgets.QLabel(parent=self.shifteditop)
        self.shift2swap3.setGeometry(QtCore.QRect(320, 430, 131, 25))
        self.shift2swap3.setText("")
        self.shift2swap3.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.shift2swap3.setObjectName("shift2swap3")
        self.shift2swap4 = QtWidgets.QLabel(parent=self.shifteditop)
        self.shift2swap4.setGeometry(QtCore.QRect(470, 430, 131, 25))
        self.shift2swap4.setText("")
        self.shift2swap4.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.shift2swap4.setObjectName("shift2swap4")
        self.shift2swap2 = QtWidgets.QLabel(parent=self.shifteditop)
        self.shift2swap2.setGeometry(QtCore.QRect(170, 430, 131, 25))
        self.shift2swap2.setText("")
        self.shift2swap2.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.shift2swap2.setObjectName("shift2swap2")
        self.shift2swap5 = QtWidgets.QLabel(parent=self.shifteditop)
        self.shift2swap5.setGeometry(QtCore.QRect(620, 430, 131, 25))
        self.shift2swap5.setText("")
        self.shift2swap5.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.shift2swap5.setObjectName("shift2swap5")
        self.submitswap = QtWidgets.QPushButton(parent=self.shifteditop)
        self.submitswap.setGeometry(QtCore.QRect(370, 500, 111, 51))
        self.submitswap.setAutoDefault(False)
        self.submitswap.setDefault(False)
        self.submitswap.setFlat(False)
        self.submitswap.setObjectName("submitswap")
        self.label_39 = QtWidgets.QLabel(parent=self.shifteditop)
        self.label_39.setGeometry(QtCore.QRect(270, 340, 101, 20))
        self.label_39.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.label_39.setObjectName("label_39")
        self.label_40 = QtWidgets.QLabel(parent=self.shifteditop)
        self.label_40.setGeometry(QtCore.QRect(670, 340, 101, 20))
        self.label_40.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.label_40.setObjectName("label_40")
        self.label_41 = QtWidgets.QLabel(parent=self.shifteditop)
        self.label_41.setGeometry(QtCore.QRect(480, 340, 101, 20))
        self.label_41.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.label_41.setObjectName("label_41")
        self.date1swap5 = QtWidgets.QLabel(parent=self.shifteditop)
        self.date1swap5.setGeometry(QtCore.QRect(630, 200, 101, 20))
        self.date1swap5.setText("")
        self.date1swap5.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.date1swap5.setObjectName("date1swap5")
        self.date1swap3 = QtWidgets.QLabel(parent=self.shifteditop)
        self.date1swap3.setGeometry(QtCore.QRect(330, 200, 101, 20))
        self.date1swap3.setText("")
        self.date1swap3.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.date1swap3.setObjectName("date1swap3")
        self.date1swap2 = QtWidgets.QLabel(parent=self.shifteditop)
        self.date1swap2.setGeometry(QtCore.QRect(180, 200, 101, 20))
        self.date1swap2.setText("")
        self.date1swap2.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.date1swap2.setObjectName("date1swap2")
        self.date1swap1 = QtWidgets.QLabel(parent=self.shifteditop)
        self.date1swap1.setGeometry(QtCore.QRect(30, 200, 101, 20))
        self.date1swap1.setText("")
        self.date1swap1.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.date1swap1.setObjectName("date1swap1")
        self.date1swap4 = QtWidgets.QLabel(parent=self.shifteditop)
        self.date1swap4.setGeometry(QtCore.QRect(480, 200, 101, 20))
        self.date1swap4.setText("")
        self.date1swap4.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.date1swap4.setObjectName("date1swap4")
        self.date2swap1 = QtWidgets.QLabel(parent=self.shifteditop)
        self.date2swap1.setGeometry(QtCore.QRect(30, 410, 101, 20))
        self.date2swap1.setText("")
        self.date2swap1.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.date2swap1.setObjectName("date2swap1")
        self.date2swap5 = QtWidgets.QLabel(parent=self.shifteditop)
        self.date2swap5.setGeometry(QtCore.QRect(630, 410, 101, 20))
        self.date2swap5.setText("")
        self.date2swap5.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.date2swap5.setObjectName("date2swap5")
        self.date2swap3 = QtWidgets.QLabel(parent=self.shifteditop)
        self.date2swap3.setGeometry(QtCore.QRect(330, 410, 101, 20))
        self.date2swap3.setText("")
        self.date2swap3.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.date2swap3.setObjectName("date2swap3")
        self.date2swap2 = QtWidgets.QLabel(parent=self.shifteditop)
        self.date2swap2.setGeometry(QtCore.QRect(180, 410, 101, 20))
        self.date2swap2.setText("")
        self.date2swap2.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.date2swap2.setObjectName("date2swap2")
        self.date2swap4 = QtWidgets.QLabel(parent=self.shifteditop)
        self.date2swap4.setGeometry(QtCore.QRect(480, 410, 101, 20))
        self.date2swap4.setText("")
        self.date2swap4.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.date2swap4.setObjectName("date2swap4")
        self.requestspage.addTab(self.shifteditop, "")
        self.updateshift = QtWidgets.QWidget()
        self.groupBox = QtWidgets.QGroupBox(self.updateshift)
        self.updateshift.setObjectName("updateshift")
        self.groupBox.setObjectName(u"groupBox")
        self.groupBox.setGeometry(QtCore.QRect(610, 20, 101, 151))
        self.copybtn = QtWidgets.QRadioButton(self.groupBox)
        self.copybtn.setObjectName(u"copybtn")
        self.copybtn.setGeometry(QtCore.QRect(10, 20, 81, 21))
        self.pastebtn = QtWidgets.QRadioButton(self.groupBox)
        self.pastebtn.setObjectName(u"pastebtn")
        self.pastebtn.setGeometry(QtCore.QRect(10, 50, 81, 21))
        self.clearbtn = QtWidgets.QRadioButton(self.groupBox)
        self.clearbtn.setObjectName(u"clearbtn")
        self.clearbtn.setGeometry(QtCore.QRect(10, 80, 81, 21))
        self.updatebtn = QtWidgets.QRadioButton(self.groupBox)
        self.updatebtn.setObjectName(u"updatebtn")
        self.updatebtn.setGeometry(QtCore.QRect(10, 110, 81, 21))
        self.requestspage.addTab(self.updateshift, "")
        self.settings.addTab(self.requests, "")
        mainform.setCentralWidget(self.centralwidget)
        self.tableWidget = QtWidgets.QTableWidget(parent=self.updateshift)
        self.tableWidget.setGeometry(QtCore.QRect(5, 10, 601, 531))
        self.tableWidget.setGridStyle(QtCore.Qt.PenStyle.DashDotLine)
        self.tableWidget.setCornerButtonEnabled(True)
        self.tableWidget.setRowCount(1000)
        self.tableWidget.setObjectName("tableWidget")
        self.tableWidget.setColumnCount(3)
        self.tableWidget.setSelectionMode(QtWidgets.QAbstractItemView.SelectionMode.ContiguousSelection)
        item = QtWidgets.QTableWidgetItem()
        self.tableWidget.setHorizontalHeaderItem(0, item)
        item = QtWidgets.QTableWidgetItem()
        self.tableWidget.setHorizontalHeaderItem(1, item)
        item = QtWidgets.QTableWidgetItem()
        self.tableWidget.setHorizontalHeaderItem(2, item)
        self.label_3 = QtWidgets.QLabel(parent=self.updateshift)
        self.label_3.setGeometry(QtCore.QRect(700, 9, 151, 21))
        font = QtGui.QFont()
        font.setPointSize(8)
        self.label_3.setFont(font)
        self.label_3.setTextFormat(QtCore.Qt.TextFormat.RichText)
        self.label_3.setAlignment(QtCore.Qt.AlignmentFlag.AlignLeading|QtCore.Qt.AlignmentFlag.AlignLeft|QtCore.Qt.AlignmentFlag.AlignVCenter)
        self.label_3.setObjectName("label_3")
        self.listWidget = QtWidgets.QListWidget(parent=self.updateshift)
        self.listWidget.setEnabled(True)
        self.listWidget.setGeometry(QtCore.QRect(735, 40, 141, 330))
        font = QtGui.QFont()
        font.setPointSize(8)
        self.listWidget.setFont(font)
        self.listWidget.setFocusPolicy(QtCore.Qt.FocusPolicy.NoFocus)
        self.listWidget.setContextMenuPolicy(QtCore.Qt.ContextMenuPolicy.NoContextMenu)
        self.listWidget.setFrameShape(QtWidgets.QFrame.Shape.NoFrame)
        self.listWidget.setFrameShadow(QtWidgets.QFrame.Shadow.Plain)
        self.listWidget.setLineWidth(0)
        self.listWidget.setVerticalScrollBarPolicy(QtCore.Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.listWidget.setHorizontalScrollBarPolicy(QtCore.Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.listWidget.setAutoScroll(False)
        self.listWidget.setEditTriggers(QtWidgets.QAbstractItemView.EditTrigger.NoEditTriggers)
        self.listWidget.setProperty("showDropIndicator", False)
        self.listWidget.setDefaultDropAction(QtCore.Qt.DropAction.IgnoreAction)
        self.listWidget.setAlternatingRowColors(False)
        self.listWidget.setSelectionMode(QtWidgets.QAbstractItemView.SelectionMode.NoSelection)
        self.listWidget.setTextElideMode(QtCore.Qt.TextElideMode.ElideNone)
        self.listWidget.setVerticalScrollMode(QtWidgets.QAbstractItemView.ScrollMode.ScrollPerItem)
        self.listWidget.setMovement(QtWidgets.QListView.Movement.Static)
        self.listWidget.setViewMode(QtWidgets.QListView.ViewMode.ListMode)
        self.listWidget.setObjectName("listWidget")
        item = QtWidgets.QListWidgetItem()
        self.listWidget.addItem(item)
        item = QtWidgets.QListWidgetItem()
        self.listWidget.addItem(item)
        item = QtWidgets.QListWidgetItem()
        self.listWidget.addItem(item)
        item = QtWidgets.QListWidgetItem()
        self.listWidget.addItem(item)
        item = QtWidgets.QListWidgetItem()
        self.listWidget.addItem(item)
        item = QtWidgets.QListWidgetItem()
        self.listWidget.addItem(item)
        item = QtWidgets.QListWidgetItem()
        self.listWidget.addItem(item)
        item = QtWidgets.QListWidgetItem()
        self.listWidget.addItem(item)
        item = QtWidgets.QListWidgetItem()
        self.listWidget.addItem(item)
        item = QtWidgets.QListWidgetItem()
        self.listWidget.addItem(item)
        item = QtWidgets.QListWidgetItem()
        self.listWidget.addItem(item)
        item = QtWidgets.QListWidgetItem()
        self.listWidget.addItem(item)
        item = QtWidgets.QListWidgetItem()
        self.listWidget.addItem(item)
        item = QtWidgets.QListWidgetItem()
        self.listWidget.addItem(item)
        item = QtWidgets.QListWidgetItem()
        self.listWidget.addItem(item)
        item = QtWidgets.QListWidgetItem()
        self.listWidget.addItem(item)
        item = QtWidgets.QListWidgetItem()
        self.listWidget.addItem(item)
        item = QtWidgets.QListWidgetItem()
        self.listWidget.addItem(item)
        item = QtWidgets.QListWidgetItem()
        self.listWidget.addItem(item)
        item = QtWidgets.QListWidgetItem()
        self.listWidget.addItem(item)
        item = QtWidgets.QListWidgetItem()
        self.listWidget.addItem(item)
        item = QtWidgets.QListWidgetItem()
        font = QtGui.QFont()
        font.setBold(False)
        item.setFont(font)
        self.listWidget.addItem(item)
        self.submitupdateshift = QtWidgets.QPushButton(parent=self.updateshift)
        self.submitupdateshift.setGeometry(QtCore.QRect(740, 500, 111, 51))
        self.submitupdateshift.setAutoDefault(False)
        self.submitupdateshift.setDefault(False)
        self.submitupdateshift.setFlat(False)
        self.submitupdateshift.setObjectName("submitupdateshift")
        self.requestspage.addTab(self.updateshift, "")
        self.leaveearly = QtWidgets.QWidget()
        self.leaveearly.setObjectName("leaveearly")
        self.lobloe = QtWidgets.QLabel(parent=self.leaveearly)
        self.lobloe.setGeometry(QtCore.QRect(290, 10, 91, 31))
        self.lobloe.setText("")
        self.lobloe.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        self.lobloe.setObjectName("lobloe")
        self.loetime = QtWidgets.QComboBox(parent=self.leaveearly)
        self.loetime.setGeometry(QtCore.QRect(10, 180, 181, 31))
        self.loetime.setCurrentText("")
        self.loetime.setPlaceholderText("Choose LOE Time")
        self.loetime.setObjectName("loetime")
        self.loginloe = QtWidgets.QLineEdit(parent=self.leaveearly)
        self.loginloe.setGeometry(QtCore.QRect(10, 10, 181, 22))
        self.loginloe.setInputMask("")
        self.loginloe.setText("")
        self.loginloe.setMaxLength(10)
        self.loginloe.setFrame(True)
        self.loginloe.setEchoMode(QtWidgets.QLineEdit.EchoMode.Normal)
        self.loginloe.setCursorPosition(0)
        self.loginloe.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        self.loginloe.setCursorMoveStyle(QtCore.Qt.CursorMoveStyle.LogicalMoveStyle)
        self.loginloe.setClearButtonEnabled(True)
        self.loginloe.setObjectName("loginloe")
        self.submitloe = QtWidgets.QPushButton(parent=self.leaveearly)
        self.submitloe.setGeometry(QtCore.QRect(370, 500, 111, 51))
        self.submitloe.setAutoDefault(False)
        self.submitloe.setDefault(False)
        self.submitloe.setFlat(False)
        self.submitloe.setObjectName("submitloe")
        self.dayloe = QtWidgets.QDateEdit(parent=self.leaveearly)
        self.dayloe.setGeometry(QtCore.QRect(10, 380, 181, 31))
        self.dayloe.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        self.dayloe.setButtonSymbols(QtWidgets.QAbstractSpinBox.ButtonSymbols.NoButtons)
        self.dayloe.setMaximumDateTime(QtCore.QDateTime(QtCore.QDate(2026, 9, 30), QtCore.QTime(23, 59, 59)))
        self.dayloe.setMinimumDateTime(QtCore.QDateTime(QtCore.QDate(2026, 1, 1), QtCore.QTime(0, 0, 0)))
        self.dayloe.setMinimumDate(QtCore.QDate(2026, 1, 1))
        self.dayloe.setCalendarPopup(True)
        self.dayloe.setObjectName("dayloe")
        self.requestspage.addTab(self.leaveearly, "")
        self.absreason = QtWidgets.QWidget()
        self.absreason.setObjectName("absreason")
        self.lobabs = QtWidgets.QLabel(parent=self.absreason)
        self.lobabs.setGeometry(QtCore.QRect(290, 10, 91, 31))
        self.lobabs.setText("")
        self.lobabs.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        self.lobabs.setObjectName("lobabs")
        self.dayabsent = QtWidgets.QDateEdit(parent=self.absreason)
        self.dayabsent.setGeometry(QtCore.QRect(10, 380, 181, 31))
        self.dayabsent.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        self.dayabsent.setButtonSymbols(QtWidgets.QAbstractSpinBox.ButtonSymbols.NoButtons)
        self.dayabsent.setMaximumDateTime(QtCore.QDateTime(QtCore.QDate(2026, 9, 30), QtCore.QTime(23, 59, 59)))
        self.dayabsent.setMinimumDateTime(QtCore.QDateTime(QtCore.QDate(2026, 1, 1), QtCore.QTime(0, 0, 0)))
        self.dayabsent.setMinimumDate(QtCore.QDate(2026, 1, 1))
        self.dayabsent.setCalendarPopup(True)
        self.dayabsent.setObjectName("dayabsent")
        self.absentype = QtWidgets.QComboBox(parent=self.absreason)
        self.absentype.setGeometry(QtCore.QRect(10, 180, 181, 31))
        self.absentype.setCurrentText("")
        self.absentype.setPlaceholderText("Choose Absent Justification")
        self.absentype.setObjectName("absentype")
        self.absentype.addItem("")
        self.absentype.addItem("")
        self.absentype.addItem("")
        self.absentype.addItem("")
        self.absentype.addItem("")
        self.absentype.addItem("")
        self.loginabsent = QtWidgets.QLineEdit(parent=self.absreason)
        self.loginabsent.setGeometry(QtCore.QRect(10, 10, 181, 22))
        self.loginabsent.setInputMask("")
        self.loginabsent.setText("")
        self.loginabsent.setMaxLength(10)
        self.loginabsent.setFrame(True)
        self.loginabsent.setEchoMode(QtWidgets.QLineEdit.EchoMode.Normal)
        self.loginabsent.setCursorPosition(0)
        self.loginabsent.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        self.loginabsent.setCursorMoveStyle(QtCore.Qt.CursorMoveStyle.LogicalMoveStyle)
        self.loginabsent.setClearButtonEnabled(True)
        self.loginabsent.setObjectName("loginabsent")
        self.submitabs = QtWidgets.QPushButton(parent=self.absreason)
        self.submitabs.setGeometry(QtCore.QRect(370, 500, 111, 51))
        self.submitabs.setAutoDefault(False)
        self.submitabs.setDefault(False)
        self.submitabs.setFlat(False)
        self.submitabs.setObjectName("submitabs")
        self.requestspage.addTab(self.absreason, "")
        self.tab_2 = QtWidgets.QWidget()
        self.tab_2.setObjectName("tab_2")
        self.lobadherence = QtWidgets.QLabel(parent=self.tab_2)
        self.lobadherence.setGeometry(QtCore.QRect(360, 130, 131, 31))
        self.lobadherence.setText("")
        self.lobadherence.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        self.lobadherence.setObjectName("lobadherence")
        self.loginidadhere = QtWidgets.QLineEdit(parent=self.tab_2)
        self.loginidadhere.setGeometry(QtCore.QRect(10, 40, 181, 22))
        self.loginidadhere.setInputMask("")
        self.loginidadhere.setText("")
        self.loginidadhere.setMaxLength(10)
        self.loginidadhere.setFrame(True)
        self.loginidadhere.setEchoMode(QtWidgets.QLineEdit.EchoMode.Normal)
        self.loginidadhere.setCursorPosition(0)
        self.loginidadhere.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        self.loginidadhere.setCursorMoveStyle(QtCore.Qt.CursorMoveStyle.LogicalMoveStyle)
        self.loginidadhere.setClearButtonEnabled(True)
        self.loginidadhere.setObjectName("loginidadhere")
        self.submitadhereone = QtWidgets.QPushButton(parent=self.tab_2)
        self.submitadhereone.setGeometry(QtCore.QRect(370, 500, 111, 51))
        self.submitadhereone.setAutoDefault(False)
        self.submitadhereone.setDefault(False)
        self.submitadhereone.setFlat(False)
        self.submitadhereone.setObjectName("submitadhereone")
        self.considertype = QtWidgets.QComboBox(parent=self.tab_2)
        self.considertype.setGeometry(QtCore.QRect(10, 130, 181, 31))
        self.considertype.setCurrentText("")
        self.considertype.setPlaceholderText("Choose Consideration Type")
        self.considertype.setObjectName("considertype")
        self.considertype.addItem("")
        self.considertype.addItem("")
        self.considertype.addItem("")
        self.considertype.addItem("")
        self.considertype.addItem("")
        self.considertype.addItem("")
        self.considertype.addItem("")
        self.considertype.addItem("")
        self.considertype.addItem("")
        self.considertype.addItem("")
        self.considertype.addItem("")
        self.considertype.addItem("")
        self.durationadhere = QtWidgets.QTimeEdit(parent=self.tab_2)
        self.durationadhere.setGeometry(QtCore.QRect(10, 270, 181, 31))
        self.durationadhere.setWrapping(False)
        self.durationadhere.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        self.durationadhere.setButtonSymbols(QtWidgets.QAbstractSpinBox.ButtonSymbols.UpDownArrows)
        self.durationadhere.setSpecialValueText("")
        self.durationadhere.setCurrentSection(QtWidgets.QDateTimeEdit.Section.HourSection)
        self.durationadhere.setObjectName("durationadhere")

        self.durationadhereto = QtWidgets.QTimeEdit(parent=self.tab_2)
        self.durationadhereto.setGeometry(QtCore.QRect(200, 270, 181, 31))
        self.durationadhereto.setWrapping(False)
        self.durationadhereto.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        self.durationadhereto.setButtonSymbols(QtWidgets.QAbstractSpinBox.ButtonSymbols.UpDownArrows)
        self.durationadhereto.setSpecialValueText("")
        self.durationadhereto.setCurrentSection(QtWidgets.QDateTimeEdit.Section.HourSection)
        self.durationadhereto.setObjectName("durationadhereto")
        self.durationadhereto.setVisible(False)


        self.dateadhere = QtWidgets.QDateEdit(parent=self.tab_2)
        self.dateadhere.setGeometry(QtCore.QRect(10, 410, 181, 31))
        self.dateadhere.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        self.dateadhere.setButtonSymbols(QtWidgets.QAbstractSpinBox.ButtonSymbols.NoButtons)
        self.dateadhere.setDateTime(QtCore.QDateTime(QtCore.QDate(2026, 1, 1), QtCore.QTime(0, 0, 0)))
        self.dateadhere.setMaximumDateTime(QtCore.QDateTime(QtCore.QDate(2026, 9, 30), QtCore.QTime(23, 59, 59)))
        self.dateadhere.setMinimumDateTime(QtCore.QDateTime(QtCore.QDate(2026, 1, 1), QtCore.QTime(0, 0, 0)))
        self.dateadhere.setMinimumDate(QtCore.QDate(2026, 1, 1))
        self.dateadhere.setCalendarPopup(True)
        self.dateadhere.calendarWidget().setFirstDayOfWeek(QtCore.Qt.DayOfWeek(1)) ## betaty ana
        self.dateadhere.setObjectName("dateadhere")
        self.requestspage.addTab(self.tab_2, "")
        self.tab = QtWidgets.QWidget()
        self.tab.setObjectName("tab")
        self.loginidhistory = QtWidgets.QLineEdit(parent=self.tab)
        self.loginidhistory.setGeometry(QtCore.QRect(10, 10, 131, 21))
        self.loginidhistory.setInputMask("")
        self.loginidhistory.setText("")
        self.loginidhistory.setMaxLength(10)
        self.loginidhistory.setFrame(True)
        self.loginidhistory.setEchoMode(QtWidgets.QLineEdit.EchoMode.Normal)
        self.loginidhistory.setCursorPosition(0)
        self.loginidhistory.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        self.loginidhistory.setCursorMoveStyle(QtCore.Qt.CursorMoveStyle.LogicalMoveStyle)
        self.loginidhistory.setClearButtonEnabled(True)
        self.loginidhistory.setObjectName("loginidhistory")


        self.commenthistory = QtWidgets.QLineEdit(parent=self.tab)
        self.commenthistory.setGeometry(QtCore.QRect(430, 20, 131, 21))
        self.commenthistory.setVisible(False)
        self.commenthistory.setInputMask("")
        self.commenthistory.setText("")
        self.commenthistory.setMaxLength(500)
        self.commenthistory.setFrame(True)
        self.commenthistory.setEchoMode(QtWidgets.QLineEdit.EchoMode.Normal)
        self.commenthistory.setCursorPosition(0)
        self.commenthistory.setAlignment(QtCore.Qt.AlignmentFlag.AlignJustify)
        self.commenthistory.setCursorMoveStyle(QtCore.Qt.CursorMoveStyle.LogicalMoveStyle)
        self.commenthistory.setClearButtonEnabled(True)
        self.commenthistory.setObjectName("commenthistory")
        self.commenthistory.setPlaceholderText("Write a Comment")


        self.rejectrequest = QtWidgets.QRadioButton(parent=self.tab)
        self.rejectrequest.setGeometry(QtCore.QRect(430, 0, 91, 20))
        self.rejectrequest.setStyleSheet("")
        self.rejectrequest.setChecked(False)
        self.rejectrequest.setObjectName("rejectrequest")
        self.approvedrequest = QtWidgets.QRadioButton(parent=self.tab)
        self.approvedrequest.setGeometry(QtCore.QRect(320, 20, 91, 20))
        self.approvedrequest.setStyleSheet("")
        self.approvedrequest.setChecked(False)
        self.approvedrequest.setObjectName("approvedrequest")
        self.pendingrequest = QtWidgets.QRadioButton(parent=self.tab)
        self.pendingrequest.setGeometry(QtCore.QRect(320, 0, 76, 20))
        self.pendingrequest.setStyleSheet("")
        self.pendingrequest.setChecked(True)
        self.pendingrequest.setObjectName("pendingrequest")
        self.tableWidget_2 = QtWidgets.QTableView(parent=self.tab)
        self.tableWidget_2.setGeometry(QtCore.QRect(0, 40, 851, 511))
        self.tableWidget_2.setEditTriggers(QtWidgets.QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tableWidget_2.setTabKeyNavigation(True)
        self.tableWidget_2.setProperty("showDropIndicator", False)
        self.tableWidget_2.setDragEnabled(False)
        self.tableWidget_2.setDragDropOverwriteMode(False)
        self.tableWidget_2.setDragDropMode(QtWidgets.QAbstractItemView.DragDropMode.NoDragDrop)
        self.tableWidget_2.setDefaultDropAction(QtCore.Qt.DropAction.IgnoreAction)
        self.tableWidget_2.setAlternatingRowColors(True)
        self.tableWidget_2.setSelectionMode(QtWidgets.QAbstractItemView.SelectionMode.SingleSelection)
        self.tableWidget_2.setSelectionBehavior(QtWidgets.QAbstractItemView.SelectionBehavior.SelectRows)
        self.tableWidget_2.setGridStyle(QtCore.Qt.PenStyle.DashLine)
        self.tableWidget_2.setRowHeight(0,0)
        self.tableWidget_2.setObjectName("tableWidget_2")
        self.tableWidget_2.setColumnWidth(0,0)
        self.tableWidget_2.horizontalHeader().setVisible(True)
        self.tableWidget_2.verticalHeader().setVisible(False)
        

        item = QtWidgets.QTableWidgetItem()
        brush = QtGui.QBrush(QtGui.QColor(0, 0, 0))
        brush.setStyle(QtCore.Qt.BrushStyle.NoBrush)
        item.setForeground(brush)
        self.getrequests = QtWidgets.QPushButton(parent=self.tab)
        self.getrequests.setGeometry(QtCore.QRect(756, 3, 91, 29))
        font = QtGui.QFont()
        font.setFamily("arial")
        font.setPointSize(-1)
        self.getrequests.setFont(font)
        self.getrequests.setAutoDefault(False)
        self.getrequests.setDefault(False)
        self.getrequests.setFlat(False)
        self.getrequests.setObjectName("getrequests")
        self.requestspage.addTab(self.tab, "")
        self.settings.addTab(self.requests, "")
        self.attendance = QtWidgets.QWidget()
        self.attendance.setObjectName("attendance")
        self.attendpage = QtWidgets.QTabWidget(parent=self.attendance)
        self.attendpage.setEnabled(True)
        self.attendpage.setGeometry(QtCore.QRect(0, -1, 861, 586))
        self.attendpage.setTabPosition(QtWidgets.QTabWidget.TabPosition.North)
        self.attendpage.setTabShape(QtWidgets.QTabWidget.TabShape.Rounded)
        self.attendpage.setElideMode(QtCore.Qt.TextElideMode.ElideNone)
        self.attendpage.setUsesScrollButtons(False)
        self.attendpage.setDocumentMode(False)
        self.attendpage.setTabsClosable(False)
        self.attendpage.setMovable(True)
        self.attendpage.setTabBarAutoHide(False)
        self.attendpage.setObjectName("attendpage")
        self.listmonthabsent = QtWidgets.QComboBox(parent=self.attendance)
        self.listmonthabsent.setGeometry(QtCore.QRect(670, 120, 181, 26))
        font = QtGui.QFont()
        font.setPointSize(12)


        self.listtypestatus = QtWidgets.QComboBox(parent=self.attendance)
        self.listtypestatus.setGeometry(QtCore.QRect(670, 120, 181, 26))
        self.listtypestatus.setFont(font)
        self.listtypestatus.setLayoutDirection(QtCore.Qt.LayoutDirection.LeftToRight)
        self.listtypestatus.setPlaceholderText("Choose Status Type")
        self.listtypestatus.setFrame(True)
        self.listtypestatus.setModelColumn(0)
        self.listtypestatus.setObjectName("listtypestatus")
        self.listtypestatus.setVisible(False)

        self.listtypestatus.addItem("All")
        self.listtypestatus.addItem("Active")
        self.listtypestatus.addItem("Resign")

        self.listmonthabsent.setFont(font)
        self.listmonthabsent.setLayoutDirection(QtCore.Qt.LayoutDirection.LeftToRight)
        self.listmonthabsent.setPlaceholderText("Choose Date")
        self.listmonthabsent.setFrame(True)
        self.listmonthabsent.setModelColumn(0)
        self.listmonthabsent.setObjectName("listmonthabsent")
        self.listmonthabsent.addItem("Jan-26")
        self.listmonthabsent.addItem("Feb-26")
        self.listmonthabsent.addItem("Mar-26")
        self.listmonthabsent.addItem("Apr-26")
        self.listmonthabsent.addItem("May-26")
        self.listmonthabsent.addItem("Jun-26")
        self.listmonthabsent.addItem("Jul-26")
        self.listmonthabsent.addItem("Aug-26")
        self.listmonthabsent.addItem("Sep-26")
        self.toxlsch_2 = QtWidgets.QPushButton(parent=self.attendance)
        self.toxlsch_2.setGeometry(QtCore.QRect(370, 500, 111, 51))
        self.toxlsch_2.setAutoDefault(False)
        self.toxlsch_2.setDefault(False)
        self.toxlsch_2.setFlat(False)
        self.toxlsch_2.setObjectName("toxlsch_2")

        self.leavesbox = QtWidgets.QComboBox(self.attendance)
        self.leavesbox.addItem(u"Attendance Analysis")
        self.leavesbox.addItem(u"HC List")
        self.leavesbox.addItem(u"Annual Credit Analysis")
        self.leavesbox.addItem(u"Shrinkage Analysis")
        self.leavesbox.addItem(u"FTE Analysis")
        self.leavesbox.addItem(u"Capcity & Hiring Plan Analysis")
        self.leavesbox.setObjectName(u"leavesbox")
        self.leavesbox.setGeometry(QtCore.QRect(0, 0, 278, 30))
        self.leavesbox.setMaxVisibleItems(6)
        self.leavesbox.setFrame(True)
        self.settings.addTab(self.attendance, "")
        self.tab_3 = QtWidgets.QWidget()
        self.tab_3.setObjectName("tab_3")
        
        
        self.settings.addTab(self.tab_3, "")
        self.requestpage = QtWidgets.QPushButton(parent=self.centralwidget)
        self.requestpage.setGeometry(QtCore.QRect(5, 230, 121, 41))
        self.requestpage.setToolTipDuration(0)
        self.requestpage.setObjectName("requestpage")
        self.schpage = QtWidgets.QPushButton(parent=self.centralwidget)
        self.schpage.setGeometry(QtCore.QRect(5, 170, 121, 41))
        self.schpage.setToolTipDuration(0)
        self.schpage.setObjectName("schpage")
        self.processpage = QtWidgets.QPushButton(parent=self.centralwidget)
        self.processpage.setGeometry(QtCore.QRect(5, 110, 121, 41))
        sizePolicy = QtWidgets.QSizePolicy(QtWidgets.QSizePolicy.Policy.Minimum, QtWidgets.QSizePolicy.Policy.Fixed)
        sizePolicy.setHorizontalStretch(0)
        sizePolicy.setVerticalStretch(0)
        sizePolicy.setHeightForWidth(self.processpage.sizePolicy().hasHeightForWidth())
        self.processpage.setSizePolicy(sizePolicy)
        font = QtGui.QFont()
        font.setFamily("arial")
        font.setPointSize(-1)
        self.processpage.setFont(font)
        self.processpage.setToolTipDuration(0)
        icon1 = QtGui.QIcon()
        icon1.addPixmap(QtGui.QPixmap(":/icons/joke.png"), QtGui.QIcon.Mode.Normal, QtGui.QIcon.State.Off)
        self.processpage.setObjectName("processpage")
        self.sidebar = QtWidgets.QGroupBox(parent=self.centralwidget)
        self.sidebar.setGeometry(QtCore.QRect(0, 0, 131, 621))
        self.sidebar.setStyleSheet("")
        self.sidebar.setTitle("")
        self.sidebar.setFlat(False)
        self.sidebar.setObjectName("sidebar")
        self.attendpage_2 = QtWidgets.QPushButton(parent=self.sidebar)
        self.attendpage_2.setGeometry(QtCore.QRect(5, 290, 121, 41))
        self.attendpage_2.setToolTipDuration(0)
        self.attendpage_2.setObjectName("attendpage_2")
        self.rtpage = QtWidgets.QPushButton(parent=self.sidebar)
        self.rtpage.setEnabled(True)
        self.rtpage.setGeometry(QtCore.QRect(5, 350, 121, 41))
        font = QtGui.QFont()
        font.setFamily("arial")
        font.setPointSize(-1)
        self.rtpage.setFont(font)
        self.rtpage.setToolTipDuration(0)
        self.rtpage.setObjectName("rtpage")
        self.settingpage = QtWidgets.QPushButton(parent=self.sidebar)
        self.settingpage.setGeometry(QtCore.QRect(5, 410, 121, 41))
        self.settingpage.setToolTipDuration(0)
        self.settingpage.setObjectName("settingpage")
        self.minapp = QtWidgets.QPushButton(parent=self.sidebar)
        self.minapp.setGeometry(QtCore.QRect(80, 9, 45, 40))
        sizePolicy = QtWidgets.QSizePolicy(QtWidgets.QSizePolicy.Policy.Fixed, QtWidgets.QSizePolicy.Policy.Fixed)
        sizePolicy.setHorizontalStretch(0)
        sizePolicy.setVerticalStretch(0)
        sizePolicy.setHeightForWidth(self.minapp.sizePolicy().hasHeightForWidth())
        self.minapp.setSizePolicy(sizePolicy)
        font = QtGui.QFont()
        font.setFamily("arial")
        font.setPointSize(-1)
        font.setBold(True)
        self.minapp.setFont(font)
        self.minapp.setToolTipDuration(0)
        self.minapp.setText("-")
        self.minapp.setCheckable(False)
        self.minapp.setChecked(False)
        self.minapp.setFlat(False)
        self.minapp.setObjectName("minapp")
        self.closeapp = QtWidgets.QPushButton(parent=self.sidebar)
        self.closeapp.setGeometry(QtCore.QRect(8, 10, 45, 40))
        sizePolicy = QtWidgets.QSizePolicy(QtWidgets.QSizePolicy.Policy.Fixed, QtWidgets.QSizePolicy.Policy.Fixed)
        sizePolicy.setHorizontalStretch(0)
        sizePolicy.setVerticalStretch(0)
        sizePolicy.setHeightForWidth(self.closeapp.sizePolicy().hasHeightForWidth())
        self.closeapp.setSizePolicy(sizePolicy)
        font = QtGui.QFont()
        font.setFamily("arial")
        font.setPointSize(-1)
        font.setBold(True)
        self.closeapp.setFont(font)
        self.closeapp.setToolTipDuration(0)
        self.closeapp.setCheckable(False)
        self.closeapp.setChecked(False)
        self.closeapp.setFlat(False)
        self.closeapp.setObjectName("closeapp")
        self.sidebar.raise_()
        self.settings.raise_()
        self.schpage.raise_()
        self.processpage.raise_()
        self.requestpage.raise_()
       
        self.settings.addTab(self.tab_3, "")
        self.approvetickets = QtWidgets.QPushButton(parent=self.tab)
        self.approvetickets.setGeometry(QtCore.QRect(660, 10, 88, 25))
        self.approvetickets.setFlat(True)
        self.approvetickets.setObjectName("approvetickets")
        self.Rejecttickets = QtWidgets.QPushButton(parent=self.tab)
        self.Rejecttickets.setGeometry(QtCore.QRect(560, 10, 88, 25))
        self.Rejecttickets.setFlat(True)
        self.Rejecttickets.setObjectName("Rejecttickets")
        self.copytickets = QtWidgets.QPushButton(parent=self.tab)
        self.copytickets.setGeometry(QtCore.QRect(270, 5, 50, 35))
        self.copytickets.setFlat(False)
        self.copytickets.setObjectName("CopyTickets")
        self.dateEdit = QtWidgets.QDateEdit(parent=self.tab)
        self.dateEdit.setGeometry(QtCore.QRect(149, 5, 121, 30))
        self.dateEdit.setWrapping(False)
        self.dateEdit.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        self.dateEdit.setMaximumDate(QtCore.QDate(2026, 9, 30))
        self.dateEdit.setMinimumDate(QtCore.QDate(2026, 1, 1))
        self.dateEdit.setCalendarPopup(True)
        self.dateEdit.setTimeSpec(QtCore.Qt.TimeSpec.LocalTime)
        self.dateEdit.setDate(datetime.today())
        self.dateEdit.setObjectName("dateEdit")
        self.dateEdit.setButtonSymbols(QtWidgets.QAbstractSpinBox.ButtonSymbols.NoButtons)
        self.dateEdit.calendarWidget().setFirstDayOfWeek(QtCore.Qt.DayOfWeek(1))


        self.fromadherence = QtWidgets.QLabel(self.tab_2)
        self.fromadherence.setObjectName(u"fromadherence")
        self.fromadherence.setGeometry(QtCore.QRect(10, 250, 61, 16))
        self.fromadherence.setMouseTracking(False)
        self.fromadherence.setText("From")


        self.toadherence = QtWidgets.QLabel(self.tab_2)
        self.toadherence.setObjectName(u"toadherence")
        self.toadherence.setGeometry(QtCore.QRect(350, 250, 61, 16))
        self.toadherence.setMouseTracking(False)
        self.toadherence.setText("To")
        self.toadherence.setVisible(False)


        self.tktrownum = QtWidgets.QListWidget(self.tab)
        self.tktrownum.setObjectName(u"tktrownum")
        self.tktrownum.setGeometry(QtCore.QRect(100, 220, 71, 101))
        self.tktrownum.setVisible(False)



        self.commentswap = QtWidgets.QLineEdit(self.shifteditop)
        self.commentswap.setObjectName(u"commentswap")
        self.commentswap.setVisible(False)
        self.commentswap.setGeometry(QtCore.QRect(640, 520, 211, 31))
        self.commentswap.setText(u"")
        self.commentswap.setFrame(True)
        self.commentswap.setPlaceholderText(u"Leave Comment/Reason")
        self.commentswap.setClearButtonEnabled(True)

        self.commentupdateshift = QtWidgets.QLineEdit(self.updateshift)
        self.commentupdateshift.setObjectName(u"commentupdateshift")
        self.commentupdateshift.setVisible(False)
        self.commentupdateshift.setGeometry(QtCore.QRect(610, 520, 110, 31))
        self.commentupdateshift.setText(u"")
        self.commentupdateshift.setFrame(True)
        self.commentupdateshift.setPlaceholderText(u"Leave Comment")
        self.commentupdateshift.setClearButtonEnabled(True)

        self.commentloe = QtWidgets.QLineEdit(self.leaveearly)
        self.commentloe.setObjectName(u"commentloe")
        self.commentloe.setVisible(False)
        self.commentloe.setGeometry(QtCore.QRect(640, 520, 211, 31))
        self.commentloe.setText(u"")
        self.commentloe.setFrame(True)
        self.commentloe.setPlaceholderText(u"Leave Comment/Reason")
        self.commentloe.setClearButtonEnabled(True)

        self.commentabs = QtWidgets.QLineEdit(self.absreason)
        self.commentabs.setObjectName(u"commentabs")
        self.commentabs.setVisible(False)
        self.commentabs.setGeometry(QtCore.QRect(640, 520, 211, 31))
        self.commentabs.setText(u"")
        self.commentabs.setFrame(True)
        self.commentabs.setPlaceholderText(u"Leave Comment/Reason")
        self.commentabs.setClearButtonEnabled(True)

        self.commentadh = QtWidgets.QLineEdit(self.tab_2)
        self.commentadh.setObjectName(u"commentadh")
        self.commentadh.setVisible(False)
        self.commentadh.setGeometry(QtCore.QRect(640, 520, 211, 31))
        self.commentadh.setText(u"")
        self.commentadh.setFrame(True)
        self.commentadh.setPlaceholderText(u"Leave Comment/Reason")
        self.commentadh.setClearButtonEnabled(True)


        # new
        self.Chat = QtWidgets.QWidget()
        self.Chat.setObjectName(u"Chat")
        self.rtpages = QtWidgets.QStackedWidget(self.Chat)
        self.rtpages.setObjectName(u"rtpages")
        self.rtpages.setEnabled(True)
        self.rtpages.setGeometry(QtCore.QRect(0, 0, 861, 581))           

        # self.Chatarea = QtWidgets.QPlainTextEdit(self.rtpages)
        # self.Chatarea.setObjectName(u"Chatarea")
        # self.Chatarea.setGeometry(QtCore.QRect(0, 0, 861, 540))
        # self.Chatarea.setFrameShape(QtWidgets.QFrame.Shape.WinPanel)
        # self.Chatarea.setReadOnly(True)
        # self.Chatarea.setLineWrapMode(QtWidgets.QPlainTextEdit.LineWrapMode.WidgetWidth)
        # self.Chatarea.setWordWrapMode(QtGui.QTextOption.WrapMode.WrapAtWordBoundaryOrAnywhere)
        # self.Chatarea.setVerticalScrollBarPolicy(QtCore.Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        # self.Chatarea.setHorizontalScrollBarPolicy(QtCore.Qt.ScrollBarPolicy.ScrollBarAsNeeded)

        self.Chatarea =QtWidgets.QTextBrowser(self.rtpages)
        self.Chatarea.setObjectName(u"Chatarea")
        self.Chatarea.setGeometry(QtCore.QRect(0, 0, 861, 540))
        self.Chatarea.setFrameShape(QtWidgets.QFrame.Shape.WinPanel)
        self.Chatarea.setLineWrapMode(QtWidgets.QTextBrowser.LineWrapMode.WidgetWidth)
        self.Chatarea.setWordWrapMode(QtGui.QTextOption.WrapMode.WrapAtWordBoundaryOrAnywhere)
        self.Chatarea.setVerticalScrollBarPolicy(QtCore.Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.Chatarea.setHorizontalScrollBarPolicy(QtCore.Qt.ScrollBarPolicy.ScrollBarAsNeeded)

        # هذا السطر يوضع في دالة color() أو setupUi() لضمان الستايل
        self.Chatarea.setStyleSheet("""QTextBrowser {background-color: #000000; color: #ffffff; font-size: 14px; border: 2px solid #333333; border-radius: 5px; padding: 10px;}""")


        self.submitchat = QtWidgets.QPushButton(parent=self.rtpages)
        self.submitchat.setEnabled(True)
        self.submitchat.setGeometry(QtCore.QRect(780, 550, 61, 31))
        self.submitchat.setFont(font)
        self.submitchat.setToolTipDuration(0)
        self.submitchat.setText("> Send")
        self.submitchat.setObjectName("submitchat")

        
        self.typechats = QtWidgets.QLineEdit(self.rtpages)
        self.typechats.setObjectName(u"typechats")
        self.typechats.setGeometry(QtCore.QRect(5, 550, 770, 31))
        self.typechats.setText(u"")
        self.typechats.setFrame(True)
        self.typechats.setPlaceholderText(u"Write what you want dude???")
        self.typechats.setClearButtonEnabled(True)






        self.useraccessgrant = QtWidgets.QWidget()
        self.useraccessgrant.setObjectName(u"useraccessgrant")
        self.useraccessgrant.setGeometry(QtCore.QRect(0, 0, 861, 431))
        self.userslist = QtWidgets.QPushButton(self.useraccessgrant)
        self.userslist.setObjectName(u"userslist")
        self.userslist.setGeometry(QtCore.QRect(30, 50, 231, 81))
        self.userslist.setText("Load User lists")
        self.settingspanel = QtWidgets.QToolBox(self.tab_3)
        self.settingspanel.setObjectName(u"settingspanel")
        self.settingspanel.setGeometry(QtCore.QRect(0, 0, 861, 581))
        self.settingspanel.addItem(self.useraccessgrant, u"Grant User Access")
        self.tkt = QtWidgets.QWidget()
        self.tkt.setObjectName(u"tkt")
        self.tkt.setGeometry(QtCore.QRect(0, 0, 861, 431))
        self.loelist = QtWidgets.QPushButton(self.tkt)
        self.loelist.setObjectName(u"loelist")
        self.loelist.setGeometry(QtCore.QRect(40, 30, 141, 31))
        self.loelist.setText("Edit Loe List")
        self.moveshiftlist = QtWidgets.QPushButton(self.tkt)
        self.moveshiftlist.setObjectName(u"moveshiftlist")
        self.moveshiftlist.setGeometry(QtCore.QRect(40, 80, 141, 31))
        self.moveshiftlist.setText("Edit Move Shift List")
        self.changeprocess = QtWidgets.QPushButton(self.tkt)
        self.changeprocess.setObjectName(u"changeprocess")
        self.changeprocess.setText("Change Process")
        self.changeprocess.setGeometry(QtCore.QRect(40, 130, 141, 31))
        self.toolButton = QtWidgets.QToolButton(self.tkt)
        self.toolButton.setObjectName(u"toolButton")
        self.toolButton.setGeometry(QtCore.QRect(190, 131, 22, 31))
        self.toolButton.setText("?")
        self.lobslist = QtWidgets.QPushButton(self.tkt)
        self.lobslist.setObjectName(u"lobslist")
        self.lobslist.setGeometry(QtCore.QRect(40, 180, 141, 31))
        self.lobslist.setText("Edit Lobs List")
        self.settingspanel.addItem(self.tkt, u"Ticket/Sch Access")
        self.freezeappbtn = QtWidgets.QWidget()
        self.freezeappbtn.setObjectName(u"freezeappbtn")
        self.freezeappbtn.setGeometry(QtCore.QRect(0, 0, 861, 431))
        self.createmonth = QtWidgets.QWidget()
        self.createmonth.setObjectName(u"createmonth")
        self.createmonth.setGeometry(QtCore.QRect(0, 0, 861, 431))
        self.createmonthmonth = QtWidgets.QComboBox(self.createmonth)
        self.createmonthmonth.addItem(u"Jan-26")
        self.createmonthmonth.addItem(u"Feb-26")
        self.createmonthmonth.addItem(u"Mar-26")
        self.createmonthmonth.addItem(u"Apr-26")
        self.createmonthmonth.addItem(u"May-26")
        self.createmonthmonth.addItem(u"Jun-26")
        self.createmonthmonth.addItem(u"Jul-26")
        self.createmonthmonth.addItem(u"Aug-26")
        self.createmonthmonth.addItem(u"Sep-26")
        self.createmonthmonth.setObjectName(u"createmonthmonth")
        self.createmonthmonth.setGeometry(QtCore.QRect(10, 60, 238, 32))
        self.createmonthmonth.setPlaceholderText("Choose Date to Create New Month")
        self.createmonthmonth.setCurrentIndex(-1)


        self.buttonnewmonth = QtWidgets.QPushButton(self.createmonth)
        self.buttonnewmonth.setObjectName(u"buttonnewmonth")
        self.buttonnewmonth.setGeometry(QtCore.QRect(20, 300, 100, 25))
        self.buttonnewmonth.setText("Generate")
        self.buttonfreeze = QtWidgets.QPushButton(self.freezeappbtn)
        self.buttonfreeze.setObjectName(u"buttonfreeze")
        self.buttonfreeze.setGeometry(QtCore.QRect(20, 80, 100, 25))
        self.buttonfreeze.setText("Pause")
        self.buttonresume = QtWidgets.QPushButton(self.freezeappbtn)
        self.buttonresume.setObjectName(u"buttonresume")
        self.buttonresume.setGeometry(QtCore.QRect(150, 80, 100, 25))
        self.buttonresume.setText("Resume")
        self.settingspanel.addItem(self.freezeappbtn, u"Freeze/Pause App")
        self.settingspanel.addItem(self.createmonth, u"Create New Month")
        self.backup = QtWidgets.QWidget()
        self.backup.setObjectName(u"backup")
        self.backup.setGeometry(QtCore.QRect(0, 0, 861, 431))
        self.backupmonth = QtWidgets.QComboBox(self.backup)
        self.backupmonth.addItem(u"Jan-26")
        self.backupmonth.addItem(u"Feb-26")
        self.backupmonth.addItem(u"Mar-26")
        self.backupmonth.addItem(u"Apr-26")
        self.backupmonth.addItem(u"May-26")
        self.backupmonth.addItem(u"Jun-26")
        self.backupmonth.addItem(u"Jul-26")
        self.backupmonth.addItem(u"Aug-26")
        self.backupmonth.addItem(u"Sep-26")
        self.backupmonth.setObjectName(u"backupmonth")
        self.backupmonth.setGeometry(QtCore.QRect(10, 60, 238, 32))
        self.backupmonth.setPlaceholderText("Choose Date to Backup")
        self.backupbtn = QtWidgets.QPushButton(self.backup)
        self.backupbtn.setObjectName(u"backupbtn")
        self.backupbtn.setGeometry(QtCore.QRect(10, 110, 241, 31))
        self.backupbtn.setText("Start Backup/Snapshot")
        self.settingspanel.addItem(self.backup, u"Create Backup db")

        self.path = QtWidgets.QWidget()
        self.path.setObjectName(u"path")
        self.path.setGeometry(QtCore.QRect(0, 0, 861, 431))
        self.settingspanel.addItem(self.path, u"WF to Ajman user Access")

        self.updatehc = QtWidgets.QWidget()
        self.updatehc.setObjectName(u"updatehc")
        self.updatehc.setGeometry(QtCore.QRect(0, 0, 861, 431))
        self.settingspanel.addItem(self.updatehc, u"Update HC")


        self.uploadsch = QtWidgets.QWidget()
        self.uploadsch.setObjectName(u"uploadsch")
        self.uploadsch.setGeometry(QtCore.QRect(0, 0, 861, 431))
        self.settingspanel.addItem(self.uploadsch, u"Upload Schedule")


        self.typeofsch = QtWidgets.QComboBox(self.uploadsch)
        self.typeofsch.setPlaceholderText("Choose type of Action")
        self.typeofsch.addItem(u"Replace Current")
        self.typeofsch.addItem(u"Remove Current")
        self.typeofsch.setCurrentIndex(-1)
        self.typeofsch.setObjectName(u"typeofsch")
        self.typeofsch.setGeometry(QtCore.QRect(200, 50, 350, 32))



        self.dateofsch = QtWidgets.QComboBox(self.uploadsch)
        self.dateofsch.addItem(u"Jan-26")
        self.dateofsch.addItem(u"Feb-26")
        self.dateofsch.addItem(u"Mar-26")
        self.dateofsch.addItem(u"Apr-26")
        self.dateofsch.addItem(u"May-26")
        self.dateofsch.addItem(u"Jun-26")
        self.dateofsch.addItem(u"Jul-26")
        self.dateofsch.addItem(u"Aug-26")
        self.dateofsch.addItem(u"Sep-26")
        self.dateofsch.setObjectName(u"dateofsch")
        self.dateofsch.setGeometry(QtCore.QRect(200, 100, 350, 32))
        self.dateofsch.setPlaceholderText("Choose Date to Upload Schedule")
        self.dateofsch.setCurrentIndex(-1)



        self.browsesch = QtWidgets.QPushButton(self.uploadsch)
        self.browsesch.setObjectName(u"browsesch")
        self.browsesch.setGeometry(QtCore.QRect(570, 65, 60, 60))
        self.browsesch.setText("Browse")




        self.loadtemplatefilehc = QtWidgets.QPushButton(self.updatehc)
        self.loadtemplatefilehc.setObjectName(u"loadtemplatefilehc")
        self.loadtemplatefilehc.setGeometry(QtCore.QRect(20, 80, 150, 25))
        self.loadtemplatefilehc.setText("load template file")
        self.loadtemplatefilehc.setIcon(QtGui.QIcon(path.join(db_location,"res","xl.linux")))
        self.loadtemplatefilehc.setIconSize(QtCore.QSize(24, 24))


        self.uploadhc = QtWidgets.QPushButton(self.updatehc)
        self.uploadhc.setObjectName(u"uploadhc")
        self.uploadhc.setGeometry(QtCore.QRect(20, 120, 150, 70))
        self.uploadhc.setText("upload file")

        self.hcmonth = QtWidgets.QComboBox(self.updatehc)
        self.hcmonth.addItem(u"Jan-26")
        self.hcmonth.addItem(u"Feb-26")
        self.hcmonth.addItem(u"Mar-26")
        self.hcmonth.addItem(u"Apr-26")
        self.hcmonth.addItem(u"May-26")
        self.hcmonth.addItem(u"Jun-26")
        self.hcmonth.addItem(u"Jul-26")
        self.hcmonth.addItem(u"Aug-26")
        self.hcmonth.addItem(u"Sep-26")
        self.hcmonth.setObjectName(u"hcmonth")
        self.hcmonth.setGeometry(QtCore.QRect(200, 100, 350, 32))
        self.hcmonth.setPlaceholderText("Choose Date to update HC")
        self.hcmonth.setCurrentIndex(-1)


        self.pathtodb = QtWidgets.QPlainTextEdit(self.path)
        self.pathtodb.setObjectName(u"pathtodb")
        self.pathtodb.setGeometry(QtCore.QRect(220, 220, 250, 80))

        self.pathtodb.setPlainText("WC_Sh_Saad_W\nWC_sh_Saad_R\nWC_sh_EGS WFM Application_W\nWC_sh_EGS WFM Application_R")
        self.pathtodb.setReadOnly(True)


        self.settings.addTab(self.Chat, "")

        self.validatesch = QtWidgets.QWidget()
        self.validatesch.setObjectName(u"Validate Sch vs HC(Payroll/Mowlana Fawzy)")
        self.validatesch.setGeometry(QtCore.QRect(0, 0, 861, 431))
        self.settingspanel.addItem(self.validatesch, u"Validate Sch vs HC(Payroll/Mowlana Fawzy)")


        self.getschvalidate = QtWidgets.QPushButton(self.validatesch)
        self.getschvalidate.setObjectName(u"getschvalidate")
        self.getschvalidate.setGeometry(QtCore.QRect(20, 120, 150, 70))
        self.getschvalidate.setText("get Sch vs HC")


        self.schvalidatemonth = QtWidgets.QComboBox(self.validatesch)
        self.schvalidatemonth.addItem(u"Jan-26")
        self.schvalidatemonth.addItem(u"Feb-26")
        self.schvalidatemonth.addItem(u"Mar-26")
        self.schvalidatemonth.addItem(u"Apr-26")
        self.schvalidatemonth.addItem(u"May-26")
        self.schvalidatemonth.addItem(u"Jun-26")
        self.schvalidatemonth.addItem(u"Jul-26")
        self.schvalidatemonth.addItem(u"Aug-26")
        self.schvalidatemonth.addItem(u"Sep-26")
        self.schvalidatemonth.setObjectName(u"schvalidatemonth")
        self.schvalidatemonth.setGeometry(QtCore.QRect(200, 100, 350, 32))
        self.schvalidatemonth.setPlaceholderText("Choose Sch Month")
        self.schvalidatemonth.setCurrentIndex(-1)



        self.attendancepage = QtWidgets.QWidget()
        self.attendancepage.setObjectName(u"attendancepage")
        self.attendancepage.setGeometry(QtCore.QRect(0, 0, 861, 431))
        self.settingspanel.addItem(self.attendancepage, u"Get Attendance")


        self.dateEdit_attendance = QtWidgets.QDateEdit(self.attendancepage)
        self.dateEdit_attendance.setObjectName("dateEdit_attendance")
        self.dateEdit_attendance.setCalendarPopup(True) # يفتح نتيجة (Calendar)
        self.dateEdit_attendance.setDisplayFormat("dd-MM-yyyy") # تنسيق التاريخ
        self.dateEdit_attendance.setMinimumHeight(35)
        self.dateEdit_attendance.setButtonSymbols(QtWidgets.QAbstractSpinBox.ButtonSymbols.NoButtons)
        self.dateEdit_attendance.setAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
        self.dateEdit_attendance.setDateTime(QtCore.QDateTime(QtCore.QDate(2026, 1, 1), QtCore.QTime(0, 0, 0)))
        self.dateEdit_attendance.setMaximumDateTime(QtCore.QDateTime(QtCore.QDate(2026, 9, 30), QtCore.QTime(23, 59, 59)))
        self.dateEdit_attendance.setMinimumDateTime(QtCore.QDateTime(QtCore.QDate(2026, 1, 1), QtCore.QTime(0, 0, 0)))
        self.dateEdit_attendance.setMinimumDate(QtCore.QDate(2026, 1, 1))
        self.dateEdit_attendance.calendarWidget().setFirstDayOfWeek(QtCore.Qt.DayOfWeek(1))
        self.dateEdit_attendance.setDate(QtCore.QDate.currentDate())
        self.dateEdit_attendance.setGeometry(QtCore.QRect(0, 50, 100, 32))
        

        self.btn_show_rules = QtWidgets.QPushButton(self.attendancepage)
        self.btn_show_rules.setText("Show Rules")
        self.btn_show_rules.setMinimumHeight(40)
        
        self.btn_run_attendance = QtWidgets.QPushButton(self.attendancepage)
        self.btn_run_attendance.setText("Run Attendance")
        self.btn_run_attendance.setMinimumHeight(40)
        self.btn_run_attendance.setGeometry(QtCore.QRect(100, 0, 150, 32))




        mainform.setCentralWidget(self.centralwidget)
        self.infobar = QtWidgets.QStatusBar(parent=mainform)
        self.infobar.setMinimumSize(QtCore.QSize(100, 20))
        self.infobar.setSizeGripEnabled(True)
        self.infobar.setObjectName("infobar")
        mainform.setStatusBar(self.infobar)
        

        self.retranslateUi(mainform)
        self.settings.setCurrentIndex(0)
        self.requestspage.setCurrentIndex(0)
        self.listWidget.setCurrentRow(-1)
        self.attendpage.setCurrentIndex(0)
        QtCore.QMetaObject.connectSlotsByName(mainform)


        self.request.currentTextChanged.connect(self.requesttypechange) # request type

        self.loginidadhere.textChanged.connect(self.showsubmitadherence2)

        self.dateadhere.dateChanged.connect(self.showsubmitadherence)

        self.submitadhereone.clicked.connect(self.submitadherence)

        self.loginabsent.textChanged.connect(self.showsubmitabsent2)

        self.dayabsent.dateChanged.connect(self.showsubmitabsent)

        self.submitabs.clicked.connect(self.submitabsent)

        self.loginloe.textChanged.connect(self.showsubmitloe2)

        self.dayloe.dateChanged.connect(self.showsubmitloe)

        self.submitloe.clicked.connect(self.submitloe2)

        self.submitupdateshift.clicked.connect(self.updateshifts)

        
        
        

        self.copytickets.clicked.connect(self.copytkts) # copy ticket table

        self.approvetickets.clicked.connect(self.approvetkt) # Approve tkts

        self.Rejecttickets.clicked.connect(self.rejecttkt) # Reject tkts

        self.considertype.currentTextChanged.connect(self.auxbreak) # auxbreak
        

        #swap/move
        self.login1swap.textChanged.connect(self.login1shift)



        self.dayloe_2.dateChanged.connect(self.login1shift3)

        self.comboBox.currentIndexChanged.connect(self.login1shift2)



        self.login2swap.textChanged.connect(self.login2shift2)

        self.dayloe_2.dateChanged.connect(self.datechange) 

        self.dayloe_2.dateChanged.connect(self.login2shift)

        self.request.currentIndexChanged.connect(self.requestchange)

        self.submitswap.clicked.connect(self.submitswapmoveshift)

        self.dayloe_3.dateChanged.connect(self.moveoff)

        self.getrequests.clicked.connect(self.refreshtkts)

        self.minapp.clicked.connect(mainform.showMinimized) #minimize app

        self.closeapp.clicked.connect(self.closeeapp)  #exit app / mainform.close

        self.colormode.valueChanged.connect(color)

        self.leavesbox.currentTextChanged.connect(self.showleavesreport)

        self.toxlsch_2.clicked.connect(self.leavesreports)

        self.loadtemplatefilehc.clicked.connect(self.showtemplatehc)

        self.uploadhc.clicked.connect(self.updatetemplatehc)

        self.browsesch.clicked.connect(self.browse_schedule)

        self.getschvalidate.clicked.connect(self.schhcvalidate)

        self.typechats.returnPressed.connect(self.writechat)

        self.chat_timer.timeout.connect(self.loadchat)
        self.chat_timer.start(3000)

        self.name_label.clicked.connect(self.showinfo)



        




## buttons        
        ##sidebar buttons
        self.processpage.clicked.connect(self.processbtn)

        self.rtpage.clicked.connect(self.realtimepage)

        self.schpage.clicked.connect(self.schbtn)

        self.requestpage.clicked.connect(self.requestbtn)

        self.attendpage_2.clicked.connect(self.attendbtn)

        self.settingpage.clicked.connect(self.settingbtn)

        self.toxlsch.clicked.connect(self.generatesch)


        self.comboBox.currentIndexChanged.connect(self.moveoff2)

        self.backupbtn.clicked.connect(self.snapshotdb)

        self.buttonfreeze.clicked.connect(self.pauseapp)

        self.buttonresume.clicked.connect(self.playapp)

        self.userslist.clicked.connect(self.loaduserslist)

        self.loelist.clicked.connect(self.loadloelist)

        self.moveshiftlist.clicked.connect(self.loadmoveshiftlist)

        self.changeprocess.clicked.connect(self.loadprocessticketlist)

        self.toolButton.clicked.connect(self.loadprocesstickethelplist)

        self.lobslist.clicked.connect(self.loadrostersettingslist)
        
        self.buttonnewmonth.clicked.connect(self.generatenewmonth)

        self.MTDview.clicked.connect(self.mtdschshow)
        self.WEEKview.clicked.connect(self.daywschshow)
        self.DAYview.clicked.connect(self.wEEKschshow)

        self.rtpage.clicked.connect(self.loadchat)

        self.submitchat.clicked.connect(self.writechat)

        self.typechats.returnPressed.connect(self.writechat)

        self.btn_show_rules.clicked.connect(self.show_rules_func)

        self.btn_run_attendance.clicked.connect(self.run_attendance)

        
        


        
    def show_rules_func(self): 
          try: 
                notify(message="🤳 Edit Schedule rules and login time targent if there's change",statusbar=True,urgentbox=True)
                startfile(filepath=path.join(db_location,"schrules.xlsx"),show_cmd=False)
          except: notify(message="🤢😒 There's Error, kindly refer back to Leave Admin team (Mostafa Hassabo 01117001824 - Nourhan Ehab 01115009044 - Gehan Adel 01119001814)",statusbar=True,urgentbox=True)
    
    def run_attendance(self):
          notify(message="🚀 Processing Attendance Data",statusbar=True,urgentbox=False)
          selected_qdate = self.dateEdit_attendance.date()
          current_date = datetime(selected_qdate.year(), selected_qdate.month(), selected_qdate.day())
          prev_month_date = current_date.replace(day=1) - timedelta(days=1)
          tickets_path = path.join(db_location, current_date.strftime("%b-%y"), "Tickets", "Done")
          request_map = {"0": "Swap Shift", "1": "Move Shift", "2": "Move OFF","3": "Update Shift", "4": "LOE", "5": "Absent", "6": "Adherence"}
          request_map2 = {"0": "Schedule", "1": "Schedule", "2": "Schedule","3": "Schedule", "4": "Conformance", "5": "Justification", "6": "Adherence"}
          target_columns_indices = [2] + [12] +  [18] +  [19] + list(range(20, 54))
          allowed_requests2 = ["Justification", "Adherence", "Conformance"]
          roster_path = path.join(db_location, current_date.strftime("%b-%y"), "RosterFull.linux")
          rosterupdate_path = path.join(db_location, current_date.strftime("%b-%y"), "Updated_Roster")




          login_list = pl.scan_csv(roster_path,infer_schema_length=0,ignore_errors=True,has_header=True).select("ACD ID").unique(subset=["ACD ID"],keep='any',maintain_order=False).with_columns(pl.col(["ACD ID"]).str.strip_chars()).cast(pl.Int64,strict=False).drop_nans().drop_nulls().cast(pl.Utf8,strict=False).collect().to_series(0).to_list()
          chunk_size = 10
          with open(path.join(db_location,"cmspath.linux"),mode='r') as avayapath: 
                avaya_path = avayapath.readline().strip()
                

          try: 
                run_cms = path.join(path.expanduser("~"), "AppData", "Local", "Temp", "Linuxtemp")
                rmtree(run_cms,ignore_errors=True)
                makedirs(run_cms,exist_ok=True)
          except: pass                  


          try:
                for i in range(0, len(login_list), chunk_size):
                      chunk = login_list[i:i + chunk_size]
                      agents_str = ";".join(chunk)
                      output_script_path = path.join(run_cms, f"linux_{i}.acsup")
                      done_file_path = output_script_path + '.done'
                      output_txt_path = path.abspath(path.join(db_location, current_date.strftime('%b-%y'), "CMS", f"stafftime_{current_date.strftime('%b-%y')}_{datetime.now().strftime('%d%m%y%H%M%S')}.txt"))
                      
                      acsup_content = f"""Public Sub Main()
                        On Error Resume Next
                        cvsSrv.Reports.ACD = 1
                        Set Info = cvsSrv.Reports.Reports("Historical\\Designer\\Occupancy & Utilization Interval(Sibi)")
                        If Info Is Nothing Then
                        If cvsSrv.Interactive Then
                                MsgBox "The report Historical\\Designer\\Occupancy & Utilization Interval(Sibi) was not found on ACD 1.", vbCritical Or vbOKOnly, "Avaya CMS Supervisor"
                        Else
                                Set Log = CreateObject("ACSERR.cvsLog") 
                                Log.AutoLogWrite "The report Historical\\Designer\\Occupancy & Utilization Interval(Sibi) was not found on ACD 1."
                                Set Log = Nothing
                        End If
                        Else
                        b = cvsSrv.Reports.CreateReport(Info,Rep)
                        If b Then
                                Rep.Window.Top = 0
                                Rep.Window.Left = 0
                                Rep.Window.Width = 0
                                Rep.Window.Height = 0
                                Rep.TimeZone = "default"
                                Rep.SetProperty "Dates","{current_date.strftime('%d/%m/%Y')}"
                                Rep.SetProperty "Times","00:00-23:30"
                                Rep.SetProperty "Agents","{agents_str}"
                                b = Rep.ExportData("{output_txt_path}", 44, 0, True, True, True)
                                If Not cvsSrv.Interactive Then cvsSrv.ActiveTasks.Remove Rep.TaskID
                                Set Rep = Nothing
                        End If
                        End If
                        Set Info = Nothing

                        Dim fso, doneFile
                        Set fso = CreateObject("Scripting.FileSystemObject")
                        Set doneFile = fso.CreateTextFile("{done_file_path}", True)
                        doneFile.Close
                        Set doneFile = Nothing
                        Set fso = Nothing

                        End Sub
                        """
                      with open(output_script_path, "w", encoding="utf-8") as file: file.write(acsup_content)
                      subprocess.Popen([avaya_path, output_script_path],creationflags=subprocess.CREATE_NO_WINDOW,stderr=subprocess.DEVNULL,stdout=subprocess.DEVNULL,stdin=subprocess.DEVNULL)
                      timeout = 120
                      elapsed = 0
                      
                      while not path.exists(done_file_path) and elapsed < timeout:
                        sleep(2)
                        elapsed += 2
                        QtWidgets.QApplication.processEvents()



                      


                            

          except: notify(message="🤢😒 There's error in Avaya connection please Call Developer",statusbar=True,urgentbox=True,timesec=250000)
          rmtree(run_cms,ignore_errors=True)


          file_current = path.join(db_location, "HC", "full", f"HC-{current_date.strftime('%b-%y')}.linux")
          file_prev = path.join(db_location, "HC", "full", f"HC-{prev_month_date.strftime('%b-%y')}.linux")

          files_to_read = []
          if path.exists(file_current): files_to_read.append(file_current)
          if path.exists(file_prev): files_to_read.append(file_prev)

          try: 
                lobrules = (
                    fastexcel.read_excel(path.join(db_location,"schrules.xlsx"))
                    .load_sheet("LOB", dtype_coercion='coerce', dtypes='string', whitespace_as_null=True, header_row=0)
                    .to_polars().lazy()
                    .with_columns([
                        pl.col("Accepted Extra time").str.extract(r"(\d{1,2}):\d{2}").cast(pl.Int64).fill_null(0).alias("ex_h"),
                        pl.col("Start Shift window").str.extract(r"(\d{1,2}):\d{2}").cast(pl.Int64).fill_null(0).alias("start_win_h"),
                        pl.col("Start Shift window").str.extract(r"\d{1,2}:(\d{2})").cast(pl.Int64).fill_null(0).alias("start_win_m"),
                        pl.col("End Shift window").str.extract(r"(\d{1,2}):\d{2}").cast(pl.Int64).fill_null(0).alias("end_win_h"),
                        pl.col("End Shift window").str.extract(r"\d{1,2}:(\d{2})").cast(pl.Int64).fill_null(0).alias("end_win_m")]))
                
                logintimefullrules = (
                    fastexcel.read_excel(path.join(db_location,"schrules.xlsx"))
                    .load_sheet("LoginTarget", dtype_coercion='coerce', dtypes='string', whitespace_as_null=True, header_row=0)
                    .to_polars().lazy()
                    .with_columns([
                          pl.coalesce([
                                pl.col("Day").str.to_date("%d-%m-%Y", strict=False),         # 01-02-2026
                                pl.col("Day").str.to_date("%d/%m/%Y", strict=False),         # 01/02/2026
                                pl.col("Day").str.to_date("%d.%m.%Y", strict=False),         # 01.02.2026 (لو حد كتب بنقط)
                                pl.col("Day").str.to_date("%d-%m-%y", strict=False),         # 01-02-26 (سنة برقمين)
                                pl.col("Day").str.to_date("%d/%m/%y", strict=False),         # 01/02/26
                                pl.col("Day").str.to_date("%Y-%m-%d", strict=False),         # 2026-02-01
                                pl.col("Day").str.to_date("%Y/%m/%d", strict=False),         # 2026/02/01
                                pl.col("Day").str.to_date("%d-%b-%Y", strict=False),         # 01-Feb-2026
                                pl.col("Day").str.to_date("%d %b %Y", strict=False),         # 01 Feb 2026 (مسافات)
                                pl.col("Day").str.to_date("%d-%b-%y", strict=False),         # 01-Feb-26
                                pl.col("Day").str.to_date("%d %B %Y", strict=False),         # 01 February 2026 (اسم الشهر كامل)
                                pl.col("Day").str.to_datetime("%Y-%m-%d %H:%M:%S", strict=False).dt.date(),       # 2026-02-01 13:00:00
                                pl.col("Day").str.to_datetime("%Y-%m-%d %H:%M", strict=False).dt.date(),          # 2026-02-01 13:00 (من غير ثواني)
                                pl.col("Day").str.to_datetime("%d-%m-%Y %H:%M:%S", strict=False).dt.date(),       # 01-02-2026 13:00:00
                                pl.col("Day").str.to_datetime("%d/%m/%Y %H:%M:%S", strict=False).dt.date(),       # 01/02/2026 13:00:00
                                pl.col("Day").str.to_datetime("%Y-%m-%dT%H:%M:%S", strict=False).dt.date(),       # 2026-02-01T13:00:00
                                pl.col("Day").str.to_datetime("%Y-%m-%dT%H:%M:%S.%f", strict=False).dt.date(),    # 2026-02-01T13:00:00.000 (كسور ثواني)
                                pl.col("Day").str.to_datetime("%d/%m/%Y %I:%M:%S %p", strict=False).dt.date(),    # 01/02/2026 01:00:00 PM
                                pl.col("Day").str.to_datetime("%d-%m-%Y %I:%M %p", strict=False).dt.date(),       # 01-02-2026 01:00 PM
                                pl.col("Day").str.to_datetime("%Y-%m-%d %I:%M:%S %p", strict=False).dt.date(),    # 2026-02-01 01:00:00 PM
                                pl.col("Day").str.to_date("%m/%d/%Y", strict=False),         # 02/01/2026 (يعني 1 فبراير)
                                pl.col("Day").str.to_date("%m-%d-%Y", strict=False),         # 02-01-2026
                                pl.col("Day").str.to_datetime("%m/%d/%Y %I:%M:%S %p", strict=False).dt.date()])     # 02/01/2026 01:00:00 PM
                                .alias("Day"),pl.col("Full Time Login").cast(pl.Int64, strict=False)]).filter(pl.col("Day").is_not_null() & (pl.col("Day") <= selected_qdate.toPyDate())))
                egvsuaerules = fastexcel.read_excel(path.join(db_location,"schrules.xlsx")).load_sheet("Timevar",dtype_coercion='coerce',dtypes='string',whitespace_as_null=True,header_row=0).to_polars().lazy()

          except: pass

          try:
                HC = (pl.scan_csv(files_to_read, has_header=True, infer_schema_length=0,ignore_errors=True, separator=",", encoding="utf8-lossy")).select(
                      pl.nth(target_columns_indices)).unpivot(index=["ACD Login","UAE","Go live Date","OP Date","LWD","Promoted Date"],variable_name="Date",value_name="Headcount Status").filter(
                            pl.col("Headcount Status").is_not_null()).filter(pl.col("Headcount Status") != "-").with_columns(pl.col("Date").str.to_date("%d-%b-%Y", strict=False)).with_columns(pl.col(["Go live Date","OP Date","LWD","Promoted Date"]).str.to_date("%d-%b-%y", strict=False)).unique(subset=["Date","ACD Login"],keep="first").filter(pl.col("Date") <= selected_qdate.toPyDate())

                            
                
                if HC.head(1).collect().is_empty(): HC = None
                
          except:HC = None


          try:
                if not path.exists(tickets_path): df_tickets = None
                else: 
                      ticket_names = [f.name for f in scandir(tickets_path) if f.is_file() and "," in f.name]
                      if not ticket_names: df_tickets = None
                      else:
                            df_tickets = (pl.DataFrame({"raw": ticket_names},infer_schema_length=0,strict=False).lazy().with_columns(
                            pl.col("raw").str.split(",").alias("parts")).select(
                            pl.col("parts").list.get(0).alias("Date of case"),
                            pl.col("parts").list.get(1).alias("Main Request"),
                            pl.col("parts").list.get(2).alias("Sub Request"),
                            pl.col("parts").list.get(4).alias("Request Date Time"),
                            pl.col("parts").list.get(6).alias("Login ID"),
                            pl.col("parts").list.get(8).alias("New Update")).with_columns(
                            pl.col("Date of case").str.replace_all("@", "-",literal=True).str.replace_all("!", " ",literal=True).str.replace_all("#", ":",literal=True).str.replace_all("_", ".",literal=True),
                            pl.col("Request Date Time").str.replace_all("@", "-",literal=True).str.replace_all("!", " ",literal=True).str.replace_all("#", ":",literal=True).str.replace_all("_", ".",literal=True).str.strptime(pl.Datetime, "%d-%m-%Y %H:%M:%S.%f", strict=False),
                            pl.col("Main Request").replace(request_map2),    
                            pl.col("Sub Request").replace(request_map)).filter(pl.col("Main Request").is_in(allowed_requests2)).with_columns(
                            pl.col("New Update").str.replace_all("#", ":",literal=True).str.replace_all("!", " ",literal=True).str.strip_chars().str.replace_all("Half Annual","4:30",literal=True).str.replace_all("Halfday","4:30",literal=True)).with_columns(pl.col("Date of case").str.strptime(pl.Date, "%d-%m-%Y", strict=False)).sort("Request Date Time", descending=True).unique(
                            subset=["Login ID", "Date of case", "Sub Request"], keep="first", maintain_order=True).drop("Request Date Time",strict=False)
                            )



                
                            if df_tickets.head(1).collect().is_empty(): df_tickets = None
          except: df_tickets = None



          try: 
                plannedroster = pl.scan_csv(roster_path,has_header=True, infer_schema_length=0,ignore_errors=True, separator=",", encoding="utf8-lossy").rename({"Shift":"Planned Shift"}).with_columns(pl.col("Date").str.to_date("%d/%m/%Y", strict=False)).filter(pl.col("Date") <= selected_qdate.toPyDate())
                if plannedroster.head(1).collect().is_empty(): plannedroster = None
          except: notify(message="🤢😒This Month not created it, kindly contact Leave Team (Mostafa Hassabo 01117001824 - Nourhan Ehab 01115009044 - Gehan Adel 01119001814)",statusbar=True,urgentbox=True)

          try:
                updates_pattern = path.join(rosterupdate_path, "*.linux")
                updated_roster = (pl.scan_csv(updates_pattern,has_header=False,new_columns=["New_Shift"],include_file_paths="filepath",infer_schema_length=0,ignore_errors=True, separator=",", encoding="utf8-lossy").with_columns(pl.col("filepath").str.extract(r"(\d+_\d+)", 1) .alias("Serial")).select(["Serial", "New_Shift"]))

                if updated_roster.head(1).collect().is_empty(): updated_roster = None
                

                if updated_roster is not None:
                      final_roster = (plannedroster.join(updated_roster, on="Serial", how="left").with_columns(pl.coalesce([pl.col("New_Shift"), pl.col("Planned Shift")]).alias("Shift")).drop(["New_Shift"]))

                else: 
                      final_roster = (plannedroster.with_columns(pl.col("Planned Shift").alias("Shift")))
                

          except: final_roster = (plannedroster.with_columns(pl.col("Planned Shift").alias("Shift")))


          

          try: 
                if HC is not None:
                      roster_with_hc = final_roster.join(HC, left_on=["Date","ACD ID"], right_on=["Date","ACD Login"], how="left",allow_parallel=True).drop(["Serial","Staff ID","HC","Operation Date","Go Live Date"]).rename({"Go live Date":"Go Live Date","UAE":"Staff ID","OP Date":"Operation Date"})

                else: roster_with_hc = final_roster.drop(["Serial"]).rename({"HC":"Headcount Status"}).with_columns(pl.lit("-").alias("LWD"),pl.lit("-").alias("Promoted Date"))

          except: roster_with_hc = final_roster.drop(["Serial"]).rename({"HC":"Headcount Status"}).with_columns(pl.lit("-").alias("LWD"),pl.lit("-").alias("Promoted Date"))

          try: 
                empty_cols = ["Approved Absent", "Approved LOE", "Approved Tardy", "Approved Logout",
                          "Approved Aux SPV", "Approved Aux Coaching", "Approved Aux Meeting", 
                          "Approved Aux Techincal", "Approved Aux Training", "Approved Aux Briefing", 
                          "Approved Aux Transcation", "Approved Aux Clerical"]
                
                if df_tickets is not None:
                      roster_with_tickets = roster_with_hc

                      ticket_types = {
                                  "Absent": "Approved Absent","LOE": "Approved LOE","Tardy": "Approved Tardy",
                                  "Logout": "Approved Logout","Aux SPV": "Approved Aux SPV","Aux Coaching": "Approved Aux Coaching",
                                  "Aux Meeting": "Approved Aux Meeting","Aux Techincal": "Approved Aux Techincal", 
                                  "Aux Training": "Approved Aux Training","Aux Briefing": "Approved Aux Briefing",
                                  "Aux Transcation": "Approved Aux Transcation","Aux Clerical": "Approved Aux Clerical"}
                      
                      for sub_req, new_col_name in ticket_types.items():
                            tkt_subset = df_tickets.filter(pl.col("Sub Request") == sub_req).select([
                                "Date of case", 
                                "Login ID", 
                                pl.col("New Update").alias(new_col_name)])
                            

                            roster_with_tickets = roster_with_tickets.join(
                                tkt_subset,
                                left_on=["Date", "ACD ID"],
                                right_on=["Date of case", "Login ID"],
                                how="left")
                            

                            
                      # 3. التحويل لثواني (بره اللوب)
                      time_cols = [
                          "Approved LOE", "Approved Tardy", "Approved Logout",
                          "Approved Aux SPV", "Approved Aux Coaching", "Approved Aux Meeting", 
                          "Approved Aux Techincal", "Approved Aux Training", "Approved Aux Briefing", 
                          "Approved Aux Transcation", "Approved Aux Clerical"]
                      
                      roster_with_tickets = roster_with_tickets.with_columns([
                            (pl.col(col).str.split(":").list.get(0).cast(pl.Int64, strict=False) * 3600 +
                             pl.col(col).str.split(":").list.get(1).cast(pl.Int64, strict=False) * 60).cast(pl.Utf8).alias(col)
                            for col in time_cols]).with_columns(pl.lit(None).alias("Approved Aux Break"))

                else: roster_with_tickets = roster_with_hc.with_columns([pl.lit(None).cast(pl.Utf8).alias(col) for col in empty_cols])

          except: roster_with_tickets = roster_with_hc.with_columns([pl.lit(None).cast(pl.Utf8).alias(col) for col in empty_cols])


          try:
                timevar_clean = egvsuaerules.select([pl.col("Egsvsuae").cast(pl.Utf8).str.split(" ").list.last().str.split(":").list.first().cast(pl.Int64, strict=False).fill_null(0).alias("uae_diff_hours")]).head(1)
                
                roster_with_shifts = roster_with_tickets.join(timevar_clean, how="cross")
                roster_with_shifts = roster_with_shifts.join(logintimefullrules.select(["Day", "Full Time Login"]), left_on="Date", right_on="Day", how="left")
                
                # 1. رفعنا الـ join بتاع lobrules هنا عشان نستخدم قواعد الكيو في الحسابات
                roster_with_shifts = roster_with_shifts.join(lobrules, left_on="Queue", right_on="LOB", how="left")

                roster_with_shifts = roster_with_shifts.with_columns(
                    pl.col("Shift").cast(pl.Utf8).str.strip_chars().str.contains(r"^\d{1,2}:\d{2}$").alias("is_real_shift"),
                    pl.col("Shift").cast(pl.Utf8).str.extract(r"(\d{1,2}):\d{2}", 1).cast(pl.Int64, strict=False).fill_null(0).alias("shift_h"),
                    pl.col("Shift").cast(pl.Utf8).str.extract(r"\d{1,2}:(\d{2})", 1).cast(pl.Int64, strict=False).fill_null(0).alias("shift_m")
                ).with_columns(                    
                    pl.when(pl.col("is_real_shift")).then(pl.col("Date").cast(pl.Datetime) + pl.duration(hours=pl.col("shift_h"), minutes=pl.col("shift_m")) + pl.duration(hours=pl.col("uae_diff_hours")))
                    .otherwise(pl.col("Date").cast(pl.Datetime)).alias("start_shift_time")
                ).with_columns(
                    pl.when(pl.col("is_real_shift"))
                    .then(pl.col("start_shift_time") + pl.duration(seconds=pl.col("Full Time Login").fill_null(0)))  
                    .otherwise(pl.col("start_shift_time") + pl.duration(hours=24))
                    .alias("end_shift_time"),
                    
                    # 2. تجهيز أوقات الـ Window مربوطة بتاريخ اليوم (عشان المقارنة تطلع صح 100%)
                    (pl.col("Date").cast(pl.Datetime) + pl.duration(hours=pl.col("start_win_h"), minutes=pl.col("start_win_m"))).alias("lob_start_dt"),
                    (pl.col("Date").cast(pl.Datetime) + pl.duration(hours=pl.col("end_win_h"), minutes=pl.col("end_win_m"))).alias("lob_end_dt")
                    
                ).with_columns(
                    # 3. حساب الأوفر تايم المفتوح (المبدئي قبل الشروط)
                    (pl.col("start_shift_time") - pl.duration(hours=pl.col("ex_h"))).alias("raw_accept_start"),
                    (pl.col("end_shift_time") + pl.duration(hours=pl.col("ex_h"))).alias("raw_accept_end")
                    
                ).with_columns(
                    # 4. تطبيق الشروط (Continues vs Window)
                    pl.when(~pl.col("is_real_shift")).then(pl.col("start_shift_time"))
                    .when(pl.col("Working hours") == "continues").then(pl.col("raw_accept_start"))
                    .otherwise(pl.max_horizontal("raw_accept_start", "lob_start_dt")).alias("accept start shift"),
                    
                    pl.when(~pl.col("is_real_shift")).then(pl.col("end_shift_time"))
                    .when(pl.col("Working hours") == "continues").then(pl.col("raw_accept_end"))
                    .otherwise(pl.min_horizontal("raw_accept_end", "lob_end_dt")).alias("accept end shift")
                    
                ).with_columns(
                    # 5. تحويل كل التواريخ لنصوص في خطوة واحدة في الآخر + باقي عواميدك
                    pl.col("start_shift_time").dt.to_string("%d-%m-%Y %H:%M"),
                    pl.col("end_shift_time").dt.to_string("%d-%m-%Y %H:%M"),
                    pl.col("accept start shift").dt.replace_time_zone(None),
                    pl.col("accept end shift").dt.replace_time_zone(None),
                    pl.col("Date"),
                    pl.when(pl.col("is_real_shift")).then(pl.lit("3600")).otherwise(pl.lit("0")).alias("Approved Aux Break"),
                    (pl.col("Full Time Login") / 2).cast(pl.Int64).alias("Login Time Target")).drop(["uae_diff_hours", "Full Time Login", "shift_h", "shift_m", 
                        "ex_h", "start_win_h", "start_win_m", "end_win_h", "end_win_m", 
                        "lob_start_dt", "lob_end_dt", "raw_accept_start", "raw_accept_end","Start Shift window","End Shift window","Accepted Extra time"]).with_columns(pl.col("is_real_shift").cast(pl.Int8)).rename({"is_real_shift": "#Shift"}).with_columns((1 - pl.col("#Shift")).alias("# Non Shift"))

                roster_with_shifts = roster_with_shifts.with_columns(pl.when(pl.col("Supervisor").cast(pl.Utf8).fill_null("").str.to_lowercase().str.starts_with("cer")).then(pl.lit("Certification")).when(pl.col("Supervisor").cast(pl.Utf8).fill_null("").str.to_lowercase().str.starts_with("evo")).then(pl.lit("Evolve")).otherwise(pl.lit("Operation")).alias("Stage")).with_columns(pl.when(pl.col("Headcount Status").cast(pl.Utf8).fill_null("").str.to_lowercase().str.ends_with("_op")).then(pl.lit("Operation")).when(pl.col("Headcount Status").cast(pl.Utf8).fill_null("").str.to_lowercase().str.ends_with("_evo")).then(pl.lit("Evolve")).otherwise(pl.col("Stage")).alias("Stage WF HC"))
                roster_with_shifts = roster_with_shifts.with_columns(pl.when(pl.col("Headcount Status").cast(pl.Utf8).fill_null("").str.to_lowercase().str.strip_chars().is_in(["", "-", "nan", "none", "null"])).then(pl.lit("Not Found")).otherwise(pl.col("Headcount Status").cast(pl.Utf8).str.split("_").list.first()).alias("Agent Status"))

     
          except: notify(message="🤢😒 There's Error, kindly refer back to Leave Admin team (Mostafa Hassabo 01117001824 - Nourhan Ehab 01115009044 - Gehan Adel 01119001814)",statusbar=True,urgentbox=True)

          try:
                import io
                system_files_path = path.join(db_location, current_date.strftime("%b-%y"), "CMS")
                sys_dfs = []
                if path.exists(system_files_path):
                    sys_files = [f.path for f in scandir(system_files_path) if f.is_file() and (f.name.startswith("stafftime_") and f.name.endswith(".txt"))]
                    
                    for f in sys_files:
                        try:
                            # 1. نفتح الملف كـ Text عادي (نظافة يدوية زي ما اقترحت)
                            with open(f, "r", encoding="utf8", errors="ignore") as file:
                                lines = file.readlines()
                            
                            # ندور على السطر اللي فيه الهيدر الحقيقي
                            header_idx = -1
                            for i, line in enumerate(lines):
                                if line.lower().startswith("date,"): 
                                    header_idx = i
                                    break
                            
                            if header_idx == -1:
                                continue # لو مفيش هيدر سيب الملف ده
                                
                            # 2. نعالج مشكلة عمود "Login ID" المتكرر
                            header_parts = lines[header_idx].strip().split(',')
                            seen, new_headers = set(), []
                            for h in header_parts:
                                h_clean = h.strip().replace('"', '')
                                if h_clean in seen:
                                    new_headers.append(f"{h_clean}_dup")
                                else:
                                    new_headers.append(h_clean)
                                    seen.add(h_clean)
                                    
                            lines[header_idx] = ",".join(new_headers) + "\n"
                            
                            # 3. ندمج الداتا النظيفة ونديها لـ Polars كـ Lazy
                            clean_csv = "".join(lines[header_idx:])
                            lazy_df = pl.read_csv(io.StringIO(clean_csv), ignore_errors=True).lazy()
                            sys_dfs.append(lazy_df)
                            
                        except: pass
                
                if sys_dfs:
                    sys_data = pl.concat(sys_dfs, how="diagonal_relaxed")
                    
                    # ========================================================
                    # 1. محطة التنظيف الرئيسية (Base Data) - بنظبط فيها كل حاجة
                    # ========================================================
                    sys_clean = (
                        sys_data
                        .filter(
                            (pl.col("Login ID").cast(pl.Utf8).str.to_lowercase() != "totals") & 
                            pl.col("Login ID").is_not_null()
                        )
                        .with_columns(
                            pl.all().exclude(["Date", "Login ID", "Time","Login ID_dup"])
                            .cast(pl.Utf8).str.strip_chars().str.replace_all(",", "")
                            .cast(pl.Float64, strict=False).fill_null(0)
                        )
                        .with_columns(
                            (pl.col("AHT") * pl.col("ACD Calls")).alias("Total Handle Time")
                        )
                        .drop(["AHT", "Login ID_dup", "Occupancy", "Utilization"], strict=False)
                        .with_columns([
                            pl.coalesce([
                                pl.col("Date").str.to_date("%d-%m-%Y", strict=False),         # 01-02-2026
                                pl.col("Date").str.to_date("%d/%m/%Y", strict=False),         # 01/02/2026
                                pl.col("Date").str.to_date("%d.%m.%Y", strict=False),         # 01.02.2026 (لو حد كتب بنقط)
                                pl.col("Date").str.to_date("%d-%m-%y", strict=False),         # 01-02-26 (سنة برقمين)
                                pl.col("Date").str.to_date("%d/%m/%y", strict=False),         # 01/02/26
                                pl.col("Date").str.to_date("%Y-%m-%d", strict=False),         # 2026-02-01
                                pl.col("Date").str.to_date("%Y/%m/%d", strict=False),         # 2026/02/01
                                pl.col("Date").str.to_date("%d-%b-%Y", strict=False),         # 01-Feb-2026
                                pl.col("Date").str.to_date("%d %b %Y", strict=False),         # 01 Feb 2026 (مسافات)
                                pl.col("Date").str.to_date("%d-%b-%y", strict=False),         # 01-Feb-26
                                pl.col("Date").str.to_date("%d %B %Y", strict=False),         # 01 February 2026 (اسم الشهر كامل)
                                pl.col("Date").str.to_datetime("%Y-%m-%d %H:%M:%S", strict=False).dt.date(),       # 2026-02-01 13:00:00
                                pl.col("Date").str.to_datetime("%Y-%m-%d %H:%M", strict=False).dt.date(),          # 2026-02-01 13:00 (من غير ثواني)
                                pl.col("Date").str.to_datetime("%d-%m-%Y %H:%M:%S", strict=False).dt.date(),       # 01-02-2026 13:00:00
                                pl.col("Date").str.to_datetime("%d/%m/%Y %H:%M:%S", strict=False).dt.date(),       # 01/02/2026 13:00:00
                                pl.col("Date").str.to_datetime("%Y-%m-%dT%H:%M:%S", strict=False).dt.date(),       # 2026-02-01T13:00:00
                                pl.col("Date").str.to_datetime("%Y-%m-%dT%H:%M:%S.%f", strict=False).dt.date(),    # 2026-02-01T13:00:00.000 (كسور ثواني)
                                pl.col("Date").str.to_datetime("%d/%m/%Y %I:%M:%S %p", strict=False).dt.date(),    # 01/02/2026 01:00:00 PM
                                pl.col("Date").str.to_datetime("%d-%m-%Y %I:%M %p", strict=False).dt.date(),       # 01-02-2026 01:00 PM
                                pl.col("Date").str.to_datetime("%Y-%m-%d %I:%M:%S %p", strict=False).dt.date(),    # 2026-02-01 01:00:00 PM
                                pl.col("Date").str.to_date("%m/%d/%Y", strict=False),         # 02/01/2026 (يعني 1 فبراير)
                                pl.col("Date").str.to_date("%m-%d-%Y", strict=False),         # 02-01-2026
                                pl.col("Date").str.to_datetime("%m/%d/%Y %I:%M:%S %p", strict=False).dt.date()
                            ]).dt.date().alias("Date") #to_string("%d-%m-%Y").alias("Date")
                        ])
                    ).unique(subset=["Date", "Login ID", "Time"], keep="first", maintain_order=True
                    ).rename({"Staffed Time": "Day Staff Time","ACD Calls":"#Ans Calls","Scheduled Break":"Actual Aux Break","Meeting":"Actual Aux Meeting","Coach_Councel":"Actual Aux Coaching","Training_Refreshers":"Actual Aux Training","Briefing":"Actual Aux Briefing","Clerical":"Actual Aux Clerical","Email_Cstm.Cmplt":"Actual Aux Techincal","Transition time":"Actual Aux Transcation","Supervisors":"Actual Aux SPV","Total Handle Time":"THT","Outbound Calls":"#Outbound Calls","AUXOUTTIME":"Actual Aux OB","Avail Time":"Actual Avail Time"})
                    
                    # ========================================================
                    # 3. المتغير التاني: الداتا اليومية (بدون وقت) - للدمج مع الروستر
                    # ========================================================
                    sys_agg_daily = (
                        sys_clean
                        .drop(["Time"]) # بنمسح الوقت هنا عشان يتجمعوا في يوم واحد
                        .group_by(["Date", "Login ID"]).sum()
                        .with_columns(
                            pl.all().exclude(["Date", "Login ID"]).cast(pl.Int64, strict=False).cast(pl.Utf8)
                        )
                    )

                    roster_with_shifts = roster_with_shifts.join(sys_agg_daily, left_on=["Date", "ACD ID"], right_on=["Date", "Login ID"], how="left")


                    sys_agg_interval = (
                        sys_clean.drop(["Actual Avail Time","#Ans Calls","Actual Aux Break","Actual Aux Meeting","Actual Aux Coaching","Actual Aux Training","Actual Aux Briefing","Actual Aux Clerical","Actual Aux Techincal","#Outbound Calls","Actual Aux OB","Actual Aux Transcation","Actual Aux SPV","THT"])
                        .with_columns([
                            pl.coalesce([
                                pl.col("Time").cast(pl.Utf8).str.strip_chars().str.to_uppercase()
                                .str.to_time(fmt, strict=False)
                                for fmt in [
                                    "%I:%M %p",    # 10:30 AM
                                    "%I:%M:%S %p", # 10:30:00 AM
                                    "%H:%M",       # 10:30 (24h)
                                    "%H:%M:%S",    # 10:30:00 (24h)
                                    "%I:%M%p",     # 10:30AM (بدون مسافة - مورفي بيحب دي!)
                                    "%I:%M:%S%p"   # 10:30:00AM (بدون مسافة)
                                ]
                            ]).alias("Time")
                        ])
                        .with_columns([
                            # بما إن Date في sys_clean بقى نص "%d-%m-%Y"، هنرجعه Date مؤقتاً عشان ندمجه مع Time
                            pl.col("Date").dt.combine(pl.col("Time")).dt.replace_time_zone(None).alias("Date_Time")
                        ]).drop(["Date", "Time"])

                        
                        # 4. تظبيط المخرجات النهائية (زي ما طلبت نرجع الأرقام Text)
                        .with_columns(
                            pl.all().exclude(["Login ID", "Date_Time"]).cast(pl.Int64, strict=False)
                        )
                        
                    )

                    interval_filtered = (
                          roster_with_shifts.join(
                            sys_agg_interval,
                            left_on="ACD ID",
                            right_on="Login ID",
                            how="inner"
                        ).filter((pl.col("Date_Time") >= pl.col("accept start shift")) & (pl.col("Date_Time") <= pl.col("accept end shift"))))


                    stafftime =  interval_filtered.select(["Date","ACD ID","Day Staff Time_right"]).group_by(["Date","ACD ID"]).sum().rename({"Day Staff Time_right":"Staff Time"})  


                    roster_with_shifts = roster_with_shifts.join(stafftime,on=["Date", "ACD ID"],how="left").drop(["accept start shift","accept end shift","start_shift_time","end_shift_time"]).fill_nan(0).fill_null(0)


                    roster_with_shifts = roster_with_shifts.with_columns(pl.when(pl.col("Staff Time").cast(pl.Int64) >= pl.col("Login Time Target").cast(pl.Int64)).then(pl.lit("Available")).when(pl.col("#Shift") == 1).then(pl.lit("No Show")).otherwise(pl.col("Shift")).alias("Validation"))


                    ooh_pattern = r"(?i)annual|annual exception|casual|comp|sick|p\.sick"
                    roster_with_shifts = roster_with_shifts.with_columns(pl.when(pl.col("Agent Status") == "Resign").then(pl.lit("Resign")).when(pl.col("Validation") == "Available").then(pl.lit("Available")).when(pl.col("Validation") == "No Show").then(pl.when(pl.col("Approved Absent").fill_null("No Show").str.contains(ooh_pattern)).then(pl.lit("OOHC")).otherwise(pl.col("Approved Absent").fill_null("No Show"))).otherwise(pl.col("Shift")).alias("Final Status"))

                    roster_with_shifts = roster_with_shifts.with_columns(pl.col(["Approved LOE","Approved Tardy","Approved Logout","Approved Aux SPV","Approved Aux Coaching","Approved Aux Meeting","Approved Aux Techincal","Approved Aux Training","Approved Aux Briefing","Approved Aux Transcation","Approved Aux Clerical","Approved Aux Break","Actual Avail Time","Day Staff Time","#Ans Calls","Actual Aux Break","Actual Aux Meeting","Actual Aux Coaching","Actual Aux Training","Actual Aux Briefing","Actual Aux Clerical","Actual Aux Techincal","#Outbound Calls","Actual Aux OB","Actual Aux Transcation","Actual Aux SPV","THT","Staff Time","Login Time Target","ACD ID"]).cast(pl.Utf8).str.strip_chars().cast(pl.Float64, strict=False).fill_nan(0).fill_null(0).cast(pl.Int64))

                    roster_with_shifts = (
                          roster_with_shifts
                          .with_columns([
                                        # تجميع العواميد الجديدة في بلوك واحد للسرعة والأداء
                                        pl.lit("Soon").alias("Actual Tardy"),
                                        pl.lit("Soon").alias("Total Lost"),
                                        pl.lit("Soon").alias("Adherence%"),
                                        pl.lit("Soon").alias("OCC%"),
                                        pl.lit("Soon").alias("UTI%")
                                ]))

          except: pass

          roster_with_shifts.collect().write_excel(
                workbook=path.join(db_location,current_date.strftime("%b-%y"),"Reports","Attendance Analysis.xlsx"),
                        worksheet="Daily Attendance",
                        autofit=True, # دي اللي بتعمل Auto-fit لكل العواميد أوتوماتيك
                        table_style="Table Style black 10", # شكل جدول احترافي ومريح للعين
                        header_format={
                            "bold": True, 
                            "font_color": "white", 
                            "bg_color": "#000000", # أزرق غامق شيك
                            "align": "center",
                            "valign": "vcenter"
                        },
                        dtype_formats={
                            pl.Int64: "General",
                            pl.Float64: "General",
                            pl.Int32: "General",
                            pl.Date: "dd/mm/yyyy"
                        },
                        # الكونديشنال فورمات عشان المديرين يحبوا التقرير 🤩
                        conditional_formats={
                            "Final Status": [
                                {
                                    "type": "cell",
                                    "criteria": "==",
                                    "value": '"Available"',
                                    "format": {"bg_color": "#C6EFCE", "font_color": "#006100"} # أخضر
                                },
                                {
                                    "type": "cell",
                                    "criteria": "==",
                                    "value": '"No Show"',
                                    "format": {"bg_color": "#FFC7CE", "font_color": "#9C0006"} # أحمر
                                },
                                {
                                    "type": "cell",
                                    "criteria": "==",
                                    "value": '"RESIGN"',
                                    "format": {"bg_color": "#D9D9D9", "font_color": "#595959"} # رمادي
                                },
                                {
                                    "type": "cell",
                                    "criteria": "==",
                                    "value": '"OOH"',
                                    "format": {"bg_color": "#FFEB9C", "font_color": "#9C5700"} # أصفر/برتقالي للإجازات
                                }
                            ]
                        }
                    )

                
                




          


    def showinfo(self):
          notify(message=f"Developed by: Mahmoud Linux\n\nContact: 01062846171\n\nEmail: mahmoud20070@gmail.com\n\nNewChanges:-\n1. Added Chat System.\n2. Improve Freeze/Pause App Feature.\n3. Recearted Processes.\n4. Added Ramadan Style&UI/UX Improvements.\n5. Added HC View.\n6.Fixed All Bugs.\n7. Unlocked Application place move(you move application by mouse to any area). \n8. Unlocked AI tool Anaylsis.\n9. Rapid upload full Schedule. \n10. AbsentRowdata Fully Generated from Tool. \n\nrest feature coming soon - feel free to contact me if there's issue!",statusbar=False,urgentbox=True,timesec=0) 


    def closeeapp(self):
          try:
            # 1. حاول تقفل كل النوافذ الأول عشان لو فيه كود حفظ يشتغل
            for widget in QtWidgets.QApplication.topLevelWidgets():
                widget.close()
            
            # 2. اطلب الخروج الرسمي
            QtWidgets.QApplication.instance().quit()
            
          except:
            import sys
            sys.exit(0)     

    def showMinimized(self):
          try: self.main_window.showMinimized()
          except: 
                try:
                      app = QtWidgets.QApplication.instance()
                      if app:
                            for widget in app.topLevelWidgets():
                                if isinstance(widget, QtWidgets.QMainWindow):
                                      widget.showMinimized()
                                      break
                except: pass                      
          

               
    def requestbtn(self):
        self.freezeapp()
        self.infobar.showMessage("")
        self.settings.setCurrentIndex(3); self.request.setCurrentIndex(-1); self.login1swap.setText=""; self.login1swap.clear(); self.login2swap.clear(); self.comboBox.setCurrentIndex(-1)
        self.dayloe_2.setVisible(False); self.comboBox.setVisible(False); self.label_4.setVisible(False); self.label_6.setVisible(False); self.label_11.setVisible(False); self.label_12.setVisible(False); self.label_13.setVisible(False);self.login1swap.setVisible(False); self.agentnameswap1.setVisible(False); self.TLswap1.setVisible(False); self.batchswap1.setVisible(False); self.lobswap1.setVisible(False);self.date1swap1.setVisible(False); self.date1swap2.setVisible(False); self.date1swap3.setVisible(False);  self.date1swap5.setVisible(False); self.date1swap4.setVisible(False); self.shift1swap1.setVisible(False); self.shift1swap2.setVisible(False); self.shift3swap1.setVisible(False); self.shift5swap1.setVisible(False); self.shift4swap1.setVisible(False); self.login2swap.setVisible(False); self.lobswap2.setVisible(False); self.agentnameswap2.setVisible(False); self.TLswap2.setVisible(False); self.batchswap2.setVisible(False); self.label_40.setVisible(False); self.label_41.setVisible(False); self.label_39.setVisible(False); self.label_25.setVisible(False); self.date2swap1.setVisible(False); self.date2swap2.setVisible(False); self.date2swap3.setVisible(False); self.date2swap4.setVisible(False); self.date2swap5.setVisible(False); self.shift2swap1.setVisible(False); self.shift2swap2.setVisible(False); self.shift2swap3.setVisible(False); self.shift2swap4.setVisible(False); self.shift2swap5.setVisible(False)
        self.dayloe_3.setVisible(False);self.movedoff.setVisible(False)
        self.dayloe_2.setDate(datetime.today()); self.dateadhere.setDate(datetime.today()); self.dayabsent.setDate(datetime.today()); self.dayloe.setDate(datetime.today());self.dayloe_3.setDate(datetime.today())
        self.date1swap1.setText(datetime.today().strftime('%a %d-%b-%y')); self.date1swap2.setText((datetime.today()+timedelta(days = 1)).strftime('%a %d-%b-%y')); self.date1swap3.setText((datetime.today()+timedelta(days = 2)).strftime('%a %d-%b-%y')); self.date1swap4.setText((datetime.today()+timedelta(days = 3)).strftime('%a %d-%b-%y')); self.date1swap5.setText((datetime.today()+timedelta(days = 4)).strftime('%a %d-%b-%y')); self.date2swap1.setText(datetime.today().strftime('%a %d-%b-%y')); self.date2swap2.setText((datetime.today()+timedelta(days = 1)).strftime('%a %d-%b-%y')); self.date2swap3.setText((datetime.today()+timedelta(days = 2)).strftime('%a %d-%b-%y')); self.date2swap4.setText((datetime.today()+timedelta(days = 3)).strftime('%a %d-%b-%y')); self.date2swap5.setText((datetime.today()+timedelta(days = 4)).strftime('%a %d-%b-%y')) #dates
        self.loetime.clear();self.loetime.addItems(opencsv(path.join(db_location,"loe.linux"),type="many")) # add loetime
        self.comboBox.clear();self.comboBox.addItems(opencsv(path.join(db_location,"moveshift.linux"),type="many")) # add moveshift
          


    def freezeapp(self): 
          if check_exist(path.join(db_location,"freeze.linux")) and usertitle !="Admin" :
                notify(message="😉🤞Application in maintanence mode please come back later",statusbar=False,urgentbox=True)


                try: 
                      subprocess.Popen('taskkill /F /IM "EGS AI Tool.exe" /T', shell=True)
                      sys.exit(0)
                except: pass

                try: 
                      subprocess.Popen('taskkill /F /IM "EGS System Tool.exe" /T', shell=True)
                      sys.exit(0)

                except: pass
                
          else: pass

        


# drwaing on app
    def retranslateUi(self, mainform):
        _translate = QtCore.QCoreApplication.translate
        mainform.setWindowTitle(_translate("mainform", "EGS AI Tool"))

        self.textBrowser_2.setHtml(_translate("mainform", """
<html><head><style>
    .header-container {
        background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #0f0c29, stop:0.5 #302b63, stop:1 #24243e);
        border: 4px solid #5500ff;
        border-radius: 10px;
        padding: 15px;
        color: #e0e0e0;
        text-align: center;
        font-family: 'Consolas', 'Monaco', monospace;
    }
    .title { 
        font-size: 18pt; 
        font-weight: 800; 
        color: #00d4ff; 
        margin: 0px;
        letter-spacing: 1px;
    }
    .version { 
        font-size: 11pt; 
        color: #888; 
        margin-top: 5px;
        text-transform: uppercase;
    }
    .status-bar {
        font-size: 8pt;
        color: #00ff00;
        margin-top: 10px;
        border-top: 0px solid #333;
        padding-top: 3px;
    }
</style></head>
<body>
    <div class="header-container">
        <div class="title">EGS AI Tool</div>
        <div class="version">Deployment by Mahmoud Linux | Core Build: v10.0-stable</div>
        <div class="status-bar">
            [SYSTEM_READY] > Optimized for AI Operations > Data_Stream: ACTIVE
        </div>
    </div>
</body></html>
"""))

        self.textBrowser.setHtml(_translate("mainform", """
<html><head><style>
    body { font-family: 'Segoe UI', sans-serif; background-color: #f4f4f9; padding: 10px; }
    .card {
        background-color: white;
        border-left: 5px solid #5500ff;
        border-radius: 8px;
        padding: 15px;
        margin-bottom: 15px;
        box-shadow: 0 2px 5px rgba(0,0,0,0.1);
    }
    .category {
        color: #5500ff;
        font-size: 14pt;
        font-weight: bold;
        text-transform: uppercase;
        margin-bottom: 8px;
        display: block;
    }
    .content {
        color: #333;
        font-size: 10pt;
        line-height: 1.5;
    }
    .highlight { color: #d32f2f; font-weight: bold; }
</style></head>
<body>
    <div class="card">
        <span class="category">🤰 Maternity Leave</span>
        <div class="content">Eligible for <span class="highlight">4 months</span> after 10 months of hiring. Requires HR approval, otherwise unpaid.</div>
    </div>

    <div class="card" style="border-left-color: #00c853;">
        <span class="category">📅 Annual Leave</span>
        <div class="content">Eligible after <span class="highlight">3 months</span> from hiring date. Starts from the first day of the month.</div>
    </div>

    <div class="card" style="border-left-color: #ffab00;">
        <span class="category">💍 Marriage Leave</span>
        <div class="content">Eligible for <span class="highlight">5 days</span> only. Extra days will be deducted from your Annual credit.</div>
    </div>

    <div class="card" style="border-left-color: #2979ff;">
        <span class="category">🎫 Schedule & Tickets</span>
        <div class="content">
            <b>Planning:</b> Pre-publish requests.<br>
            <b>RTM:</b> Post-publish requests.<br>
            <span class="highlight">Note:</span> Absent requests must be created within 3 days.
        </div>
    </div>

    <div class="card" style="border-left-color: #f44336;">
        <span class="category">⚡ Overtime Rules</span>
        <div class="content">
            Updates via WF app. Approval required from: 
            <i>1. WF Team, 2. Budget Team, 3. Client.</i>
        </div>
    </div>

    <div class="card" style="border-left: 1px dashed #999; background-color: #eee;">
        <span class="category" style="color: #666;">🔑 Access Request</span>
        <div class="content">No access? Email the WF team for grant. Notifications sent via personal email.</div>
    </div>
</body></html>
"""))
        self.name_label = QtWidgets.QPushButton(self.sidebar)
        self.name_label.setGeometry(QtCore.QRect(5, 560, 110, 40))
        self.name_label.setText(_translate("mainform", "Mahmoud Linux\nclick here"))
        self.name_label.setStyleSheet("font-weight: bold; font-size: 9pt; border: none; background: transparent;")

        self.settings.setTabText(self.settings.indexOf(self.process), _translate("mainform", "Process"))
        self.plainTextEdit_2.setPlaceholderText(_translate("mainform", "Comment if exist"))
        self.label.setText(_translate("mainform", "Choose LOBs"))
        self.groupBox_2.setTitle(_translate("mainform", "Schedule View"))
        self.oldstylesch.setText(_translate("mainform", "Old Style"))
        self.newstylesch.setText(_translate("mainform", "New Style(Analysis)"))

        self.schdateview.setTitle(_translate("mainform", "Date Type"))
        self.MTDview.setText(_translate("mainform", "MTD"))
        self.WEEKview.setText(_translate("mainform", "Week"))
        self.DAYview.setText(_translate("mainform", "Day"))


        self.toxlsch.setText(_translate("mainform", "Generate"))
        self.groupBox_11.setTitle(_translate("mainform", "Schedule Type"))
        self.oldstylesch_2.setText(_translate("mainform", "Updated Schedule"))
        self.newstylesch_2.setText(_translate("mainform", "Planner Schedule"))
        self.settings.setTabText(self.settings.indexOf(self.sch), _translate("mainform", "Schedule"))
        self.dayloe_2.setToolTip(_translate("mainform", "Day"))
        self.dayloe_2.setDisplayFormat(_translate("mainform", "dd-MMM-yyyy"))
        self.dayloe_3.setDisplayFormat(_translate("mainform", "dd-MMM-yyyy"))
        self.label_4.setText(_translate("mainform", "Date"))
        self.movedoff.setText(_translate("mainform", "Day 2"))
        self.login1swap.setPlaceholderText(_translate("mainform", "Login ID 1"))
        self.label_6.setText(_translate("mainform", "LOB"))
        self.label_11.setText(_translate("mainform", "Agent Name"))
        self.label_12.setText(_translate("mainform", "Team Leader"))
        self.label_13.setText(_translate("mainform", "Batch"))
        self.label_25.setText(_translate("mainform", "LOB"))
        self.login2swap.setPlaceholderText(_translate("mainform", "Login ID 2"))
        self.submitswap.setText(_translate("mainform", "Submit"))
        self.label_39.setText(_translate("mainform", "Agent Name"))
        self.label_40.setText(_translate("mainform", "Batch"))
        self.label_41.setText(_translate("mainform", "Team Leader"))
        self.approvetickets.setText(_translate("mainform", "Approve TKT"))
        self.Rejecttickets.setText(_translate("mainform", "Reject TKT"))
        self.copytickets.setText(_translate("mainform", "Copy"))
        self.requestspage.setTabText(self.requestspage.indexOf(self.shifteditop), _translate("mainform", "Shift(Swap/Move/Cancel)"))
        item = self.tableWidget.horizontalHeaderItem(0)
        item.setText(_translate("mainform", "Date"))
        item = self.tableWidget.horizontalHeaderItem(1)
        item.setText(_translate("mainform", "Login ID"))
        item = self.tableWidget.horizontalHeaderItem(2)
        item.setText(_translate("mainform", "New Shift"))
        self.label_3.setText(_translate("mainform", "hint: only below list accepted"))
        item = self.listWidget.item(0)
        item.setText(_translate("mainform", "00:00 to 23:30"))
        item = self.listWidget.item(1)
        item.setText(_translate("mainform", "OFF"))
        item = self.listWidget.item(2)
        item.setText(_translate("mainform", "Annual"))
        item = self.listWidget.item(3)
        item.setText(_translate("mainform", "Comp"))
        item = self.listWidget.item(4)
        item.setText(_translate("mainform", "P.sick"))
        item = self.listWidget.item(5)
        item.setText(_translate("mainform", "Training Support"))
        item = self.listWidget.item(6)
        item.setText(_translate("mainform", "Operation Support"))
        item = self.listWidget.item(7)
        item.setText(_translate("mainform", "Floor Support"))
        item = self.listWidget.item(8)
        item.setText(_translate("mainform", "SME"))
        item = self.listWidget.item(9)
        item.setText(_translate("mainform", "Loan"))
        item = self.listWidget.item(10)
        item.setText(_translate("mainform", "Marriage"))
        item = self.listWidget.item(11)
        item.setText(_translate("mainform", "Maternity"))
        item = self.listWidget.item(12)
        item.setText(_translate("mainform", "Paternity"))
        item = self.listWidget.item(13)
        item.setText(_translate("mainform", "Support"))
        item = self.listWidget.item(14)
        item.setText(_translate("mainform", "HR Support"))
        item = self.listWidget.item(15)
        item.setText(_translate("mainform", "WF Support"))
        item = self.listWidget.item(16)
        item.setText(_translate("mainform", "Transfer"))
        item = self.listWidget.item(17)
        item.setText(_translate("mainform", "Training Shadowing"))
        item = self.listWidget.item(18)
        item.setText(_translate("mainform", "Military"))

        self.submitupdateshift.setText(_translate("mainform", "Submit"))
        self.requestspage.setTabText(self.requestspage.indexOf(self.updateshift), _translate("mainform", "Update Shift(WF)"))
        self.loginloe.setPlaceholderText(_translate("mainform", "Write Login ID"))
        self.submitloe.setText(_translate("mainform", "Submit"))
        self.dayloe.setToolTip(_translate("mainform", "Day"))
        self.dayloe.setDisplayFormat(_translate("mainform", "dd-MMM-yyyy"))
        self.requestspage.setTabText(self.requestspage.indexOf(self.leaveearly), _translate("mainform", "Leave Early"))
        self.dayabsent.setToolTip(_translate("mainform", "Day"))
        self.dayabsent.setDisplayFormat(_translate("mainform", "dd-MMM-yyyy"))
        self.absentype.setItemText(0, _translate("mainform", "No Show"))
        self.absentype.setItemText(1, _translate("mainform", "Sick"))
        self.absentype.setItemText(2, _translate("mainform", "Paternity"))
        self.absentype.setItemText(3, _translate("mainform", "Casual"))
        self.absentype.setItemText(4, _translate("mainform", "Annual Exception"))
        self.absentype.setItemText(5, _translate("mainform", "Condolence"))
        self.absentype.setItemText(6, _translate("mainform", "Maternity"))
        self.absentype.setItemText(7, _translate("mainform", "Marriage"))
        self.loginabsent.setPlaceholderText(_translate("mainform", "Write Login ID"))
        self.submitabs.setText(_translate("mainform", "Submit"))
        self.requestspage.setTabText(self.requestspage.indexOf(self.absreason), _translate("mainform", "Absent Justification"))
        self.loginidadhere.setPlaceholderText(_translate("mainform", "Write Login ID"))
        self.submitadhereone.setText(_translate("mainform", "Submit"))
        self.considertype.setItemText(0, _translate("mainform", "Tardy"))
        self.considertype.setItemText(1, _translate("mainform", "Logout"))
        self.considertype.setItemText(2, _translate("mainform", "Aux Break"))
        self.considertype.setItemText(3, _translate("mainform", "Aux SPV"))
        self.considertype.setItemText(4, _translate("mainform", "Aux Coaching"))
        self.considertype.setItemText(5, _translate("mainform", "Aux Meeting"))
        self.considertype.setItemText(6, _translate("mainform", "Aux Techincal"))
        self.considertype.setItemText(7, _translate("mainform", "Aux Knowlage test"))
        self.considertype.setItemText(8, _translate("mainform", "Aux Briefing"))
        self.considertype.setItemText(9, _translate("mainform", "Aux Training"))
        self.considertype.setItemText(10, _translate("mainform", "Aux Transcation"))
        self.considertype.setItemText(11, _translate("mainform", "Aux Clerical"))
        self.durationadhere.setToolTip(_translate("mainform", "Duration"))
        self.durationadhere.setDisplayFormat(_translate("mainform", "hh:mm"))
        self.durationadhereto.setToolTip(_translate("mainform", "Durationto"))
        self.durationadhereto.setDisplayFormat(_translate("mainform", "hh:mm"))
        self.dateadhere.setToolTip(_translate("mainform", "Day"))
        self.dateadhere.setDisplayFormat(_translate("mainform", "dd-MMM-yyyy"))
        self.requestspage.setTabText(self.requestspage.indexOf(self.tab_2), _translate("mainform", "Adherence"))
        self.loginidhistory.setPlaceholderText(_translate("mainform", "Login ID"))
        self.rejectrequest.setText(_translate("mainform", "Rejected"))
        self.approvedrequest.setText(_translate("mainform", "Approved"))
        self.pendingrequest.setText(_translate("mainform", "Pending"))
        self.tableWidget_2.setSortingEnabled(True)
        self.groupBox.setTitle("")
        self.copybtn.setText(QtCore.QCoreApplication.translate("mainform", u"Copy", None))
        self.pastebtn.setText(QtCore.QCoreApplication.translate("mainform", u"Paste", None))
        self.clearbtn.setText(QtCore.QCoreApplication.translate("mainform", u"Clear", None))
        self.updatebtn.setText(QtCore.QCoreApplication.translate("mainform", u"Update", None))
        self.requestspage.setTabText(self.requestspage.indexOf(self.updateshift), QtCore.QCoreApplication.translate("mainform", u"Update Shift(WF)", None))
        self.settings.setTabText(self.settings.indexOf(self.requests), QtCore.QCoreApplication.translate("mainform", u"Requests", None))
        self.dateEdit.setDisplayFormat(_translate("mainform", "MMM-yy"))

#linuxx




        self.getrequests.setText(_translate("mainform", "Get TKT"))
        self.requestspage.setTabText(self.requestspage.indexOf(self.tab), _translate("mainform", "Requests History"))
        self.settings.setTabText(self.settings.indexOf(self.requests), _translate("mainform", "Requests"))


        self.toxlsch_2.setText(_translate("mainform", "Generate"))
        self.settings.setTabText(self.settings.indexOf(self.attendance), _translate("mainform", "Attendance"))
        

        self.settings.setTabText(self.settings.indexOf(self.tab_3), _translate("mainform", "Settings"))
        self.requestpage.setText(_translate("mainform", "Requests"))
        self.schpage.setText(_translate("mainform", "Schedule"))
        self.processpage.setText(_translate("mainform", "Process"))
        self.attendpage_2.setText(_translate("mainform", "Leaves"))
        self.rtpage.setText(_translate("mainform", "ChatBox"))
        self.settingpage.setText(_translate("mainform", "Settings"))
        self.closeapp.setText(_translate("mainform", "X"))
        self.leavesbox.setCurrentIndex(-1)
        self.leavesbox.setPlaceholderText(r"Choose Report Type")
        




## Linux ba2a
        mainform.setWindowFlags(QtCore.Qt.WindowType.FramelessWindowHint) #hide titlebar

        

        self.settings.setTabVisible(0,0); self.settings.setTabVisible(1,0); self.settings.setTabVisible(2,0) # hide main tab bar
        self.settings.setTabVisible(3,0); self.settings.setTabVisible(4,0); self.settings.setTabVisible(5,0) # hide main tab bar
        self.settings.setTabVisible(6,0) # hide main tab bar



        if usertitle== "Admin" or usertitle== "WF": #approve/reject tkts button
                self.approvetickets.setEnabled(True) ; self.Rejecttickets.setEnabled(True); self.Rejecttickets.setStyleSheet(u"background-color: rgb(147, 0, 0);"); self.approvetickets.setStyleSheet(u"background-color: rgb(0, 160, 93);")  
        else: self.approvetickets.setEnabled(False); self.approvetickets.setStyleSheet(""); self.Rejecttickets.setEnabled(False); self.Rejecttickets.setStyleSheet("")




   


        
        ## buttons job
    def processbtn(self): self.freezeapp(); self.infobar.showMessage(""); self.settings.setCurrentIndex(1); self.infobar.showMessage("")

    def realtimepage(self):
        self.freezeapp()
        self.infobar.showMessage("")
        self.settings.setCurrentIndex(6)

        # شرط عشان يبعت مرة واحدة بس
        if not self.welcome_sent:
            self.writechat(msg_content=f"Welcome on board {userfullname} \u2764\ufe0f", is_bot=True)
            self.welcome_sent = True # خلاص بعتنا، متعملش كدة تاني
        
        self.loadchat()


    def pauseapp(self):
        try: 
                self.infobar.showMessage("")
                with open(path.join(db_location,"freeze.linux"),mode="w",) as file: pass
                notify(message="😉🤞Application in safe mode for All except Admin Team",urgentbox=True,statusbar=True)
                
                
        except: pass

    def mtdschshow(self):
        self.schdate.setVisible(True)
        self.dayrosters.setVisible(False)
        


    def daywschshow(self):
        self.schdate.setVisible(False)
        self.dayrosters.setVisible(True)    
        self.dayrosters.setDate(datetime.now())
        


    def wEEKschshow(self):
        self.schdate.setVisible(False)
        self.dayrosters.setVisible(True)  
        self.dayrosters.setDate(datetime.now())

    def generatenewmonth(self):
          src = path.join(db_location,"Templates")
          desc = path.join(db_location,self.createmonthmonth.currentText())

          try:
                for root, dirs, files in walk(src):
                      relative_path = path.relpath(root, src)
                      destination_dir = path.join(desc, relative_path)

        # Create destination directory if it does not exist
                      makedirs(destination_dir, exist_ok=True)

                      for file in files:
                            src_file = path.join(root, file)
                            dst_file = path.join(destination_dir, file)

            # Only copy if the file does not already exist
                            if not path.exists(dst_file): copy2(src_file, dst_file)
                            else: pass
                
                notify(message="🎈🎉✨Done Successfully",urgentbox=True,statusbar=True)
          
          except: pass

    def playapp(self):
        try:
                remove(path.join(db_location,"freeze.linux"))
                notify(message="😎Application back to Normal for All ",urgentbox=True,statusbar=True)
        except: pass

 
    def snapshotdb(self):
        
        Src = path.join(db_location,self.backupmonth.currentText())
        Des = path.join(db_location,"Backup", self.backupmonth.currentText() + datetime.now().strftime("%d%m%Y-%H%M%S%f")+"\\")
        
        try: 
                if self.backupmonth.currentIndex() != -1:
                        notify(message="Starting>>>>> Please Wait",statusbar=True)
                        result = subprocess.run(
                                ["XCOPY", "/E" , "/C" , "/Y" ,Src,Des],
                                stdout=subprocess.PIPE,
                                stderr=subprocess.PIPE,
                                shell=True,
                                creationflags=subprocess.CREATE_NO_WINDOW)  # This hides the cmd window
                        notify(message="✌Done Successfully",urgentbox=True,statusbar=True)
                else:       
                        notify(message="🤢😒There's erorr",urgentbox=True,statusbar=True)


                
        except: notify(message="🤢😒There's erorr",urgentbox=True,statusbar=True)


    def loaduserslist(self):
        try:
                command = f'notepad.exe "{path.join(db_location,"usersettings.linux")}"'
                subprocess.call(command,shell=True,creationflags=subprocess.CREATE_NO_WINDOW)
        except: pass


    def loadloelist(self):
        try:
                command = f'notepad.exe "{path.join(db_location,"loe.linux")}"'
                subprocess.call(command,shell=True,creationflags=subprocess.CREATE_NO_WINDOW)
        except: pass


    def loadmoveshiftlist(self):
        try:
                command = f'notepad.exe "{path.join(db_location,"moveshift.linux")}"'
                subprocess.call(command,shell=True,creationflags=subprocess.CREATE_NO_WINDOW)
        except: pass


    def loadprocessticketlist(self):
        try:
                command = f'notepad.exe "{path.join(db_location,"processticket.linux")}"'
                subprocess.call(command,shell=True,creationflags=subprocess.CREATE_NO_WINDOW)
        except: pass        


    def loadprocesstickethelplist(self):
        try:
                command = f'notepad.exe "{path.join(db_location,"process.txt")}"'
                subprocess.call(command,shell=True,creationflags=subprocess.CREATE_NO_WINDOW)
        except: pass

    def loadrostersettingslist(self):
        try:
                command = f'notepad.exe "{path.join(db_location,"rostersettings.linux")}"'
                subprocess.call(command,shell=True,creationflags=subprocess.CREATE_NO_WINDOW)
        except: pass


    def schbtn(self):
         self.freezeapp()
         self.infobar.showMessage("")
         try: self.settings.setCurrentIndex(2); self.listlobsch.clear(); self.listlobsch.addItems(userlob); self.schdate.setCurrentText(datetime.today().strftime("%b-%y"))
         except Exception: pass


          
    





    def leavesreports(self):
          self.freezeapp()
          self.infobar.showMessage("")
          try:
                if self.leavesbox.currentText() == 'HC List' and self.listtypestatus.currentText() == 'All':
                        alllist = pl.read_csv(source=path.join(db_location,'HC','Current','Active List.linux'),has_header=True,encoding='utf8-lossy',ignore_errors=True,low_memory=False,infer_schema=False).extend(pl.read_csv(source=path.join(db_location,'HC','Current','ATT List.linux'),has_header=True,encoding='utf8-lossy',ignore_errors=True,low_memory=False,infer_schema=False))
                        alllist.write_csv(file=path.join(locationsch,f"HC {self.listtypestatus.currentText()} list.csv"),include_header=True,separator=",")
                        startfile(filepath=path.join(locationsch,f"HC {self.listtypestatus.currentText()} list.csv"),show_cmd=False)
                        

                elif self.leavesbox.currentText() == 'HC List' and (self.listtypestatus.currentText() == 'Active' or self.listtypestatus.currentText() == 'Resign'):
                        alllist = pl.read_csv(source=path.join(db_location,'HC','Current',self.listtypestatus.currentText().replace('Resign','ATT') + ' List.linux'),has_header=True,encoding='utf8-lossy',ignore_errors=True,low_memory=False,infer_schema=False)
                        alllist.write_csv(file=path.join(locationsch,f"HC {self.listtypestatus.currentText()} list.csv"),include_header=True,separator=",")
                        notify(message="🧾📧Active list show only latest month till now uploaded by Leave Admin team",urgentbox=False,statusbar=True)
                        startfile(filepath=path.join(locationsch,f"HC {self.listtypestatus.currentText()} list.csv"),show_cmd=False)

                elif self.leavesbox.currentText() == 'HC List' and (self.listtypestatus.currentText() == 'Resign' or self.listtypestatus.currentText() == 'Resign'):                        
                        alllist = pl.read_csv(source=path.join(db_location,'HC','Current','ATT List.linux'),has_header=True,encoding='utf8-lossy',ignore_errors=True,low_memory=False,infer_schema=False)
                        alllist.write_csv(file=path.join(locationsch,f"HC {self.listtypestatus.currentText()} list.csv"),include_header=True,separator=",")                        
                        startfile(filepath=path.join(locationsch,f"HC {self.listtypestatus.currentText()} list.csv"),show_cmd=False)


                

                
                
                        
                        


          except: notify(message="😒File Not Exist yet")      
          





          

    def showleavesreport(self):
        self.freezeapp()
        self.infobar.showMessage("")
        if self.leavesbox.currentIndex() > -1: 
              self.listmonthabsent.setVisible(True)
              self.listtypestatus.setVisible(True);self.listmonthabsent.setVisible(False) if self.leavesbox.currentText() == "HC List" else self.listtypestatus.setVisible(False)
        else: 
              self.listmonthabsent.setVisible(False)
              self.listtypestatus.setVisible(False)




    def showtemplatehc(self):
        self.infobar.showMessage("")
        try:
              INFOHC = pl.read_csv(
                    source=path.join(db_location,"HC","info.linux"),
                    has_header=True,
                    separator=",",
                    ignore_errors=True,
                    null_values=["", "N/A", "NA", "null","Null","NULL","#VALUE!","#REF!","#DIV/0!","#NAME?"],
                    low_memory=False,
                    encoding="utf8-lossy",
                    try_parse_dates=True
              )

              wb = load_workbook(path.join(db_location,"HC","HC_Template.xlsx"))
              ws = wb["Map"]

  
              for row in INFOHC.rows():
                   ws.append(list(row))
                   

              wb.save(path.join(locationsch,"HCinfo.xlsx"))


              self.infobar.showMessage("Import HC Template from " + path.join(locationsch,"HCinfo.xlsx"))      
              startfile(filepath=path.join(locationsch,"HCinfo.xlsx"),show_cmd=False)
        except: self.infobar.showMessage("File Already Opened , Close it and try again")


    def loadchat(self):
        # لو الصفحة مش ظاهرة، وفر موارد الجهاز
        if not self.rtpages.isVisible():
            return

        try:
            if not check_exist(path.join(db_location, "Chat.linux")):
                  with open(file=path.join(db_location, "Chat.linux"), mode="a", encoding="utf-8", errors="ignore") as chats: pass

            with open(file=path.join(db_location, "Chat.linux"), mode="r", encoding="utf-8", errors="ignore") as chats:
                lines = chats.readlines()
                
                html_content = ""
                
                for line in lines:
                    line = line.strip()
                    if not line: continue 
                    
                    # === هنا التنسيق الجديد ===
                    if "AI_Linux_Bot" in line:
                        # كبرنا الخط لـ 15px وخلينا اللون فوشيا واضح (Magenta)
                        html_content += f"<div style='color: #ff00ff; font-size: 13px; margin-bottom: 5px;'>{line}</div>"
                    else:
                        # رسائل المستخدم باللون الأبيض وحجم 14px
                        html_content += f"<div style='color: #ffffff; font-size: 14px; margin-bottom: 5px;'>{line}</div>"
                
                # التحديث فقط لو فيه تغيير عشان الشاشة مترعشش
                if self.Chatarea.toHtml() != html_content:
                    self.Chatarea.setHtml(html_content)
                    self.Chatarea.moveCursor(QtGui.QTextCursor.MoveOperation.End)

        except: self.infobar.showMessage("There's Error, , kindly refer back to Leave Admin team (Mostafa Hassabo 01117001824 - Nourhan Ehab 01115009044 - Gehan Adel 01119001814)")


    def writechat(self, msg_content=None, is_bot=False):
        if not check_exist(path.join(db_location, "Chat.linux")):
            with open(file=path.join(db_location, "Chat.linux"), mode="a", encoding="utf-8", errors="ignore") as chats: pass

        # 1. تحديد الرسالة
        if msg_content:
            msg = msg_content
        else:
            msg = self.typechats.text().strip()

        # 2. الخروج لو مفيش نص
        if not msg: return

        # 3. مسح الخانة للمستخدم
        if not msg_content: self.typechats.clear()

        try:
            timestamp = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
            
            # تنسيق النص (بدون HTML هنا عشان الملف يفضل نضيف)
            if is_bot:
                log_entry = f"\nAI_Linux_Bot ({timestamp}): {msg}"
            else:
                log_entry = f"\n{userfullname} ({citrix}-{usertitle} {timestamp}): {msg}"

            # الحفظ في الملف
            with open(file=path.join(db_location, "Chat.linux"), mode="a", encoding="utf-8", errors="ignore") as chats:
                chats.write(log_entry)
                chats.flush()

            # التحديث (دالة loadchat هي اللي هتلون دلوقتي)
            self.loadchat()


        except: self.infobar.showMessage("There's Error, , kindly refer back to Leave Admin team (Mostafa Hassabo 01117001824 - Nourhan Ehab 01115009044 - Gehan Adel 01119001814)")

        
    def updatetemplatehc(self):
          self.infobar.showMessage("")
          try:
                hcfile = path.join(locationsch,"HCinfo.xlsx")
                unaccepted = ["", "N/A", "NA", "null", "Null", "NULL", "#VALUE!", "#REF!", "#DIV/0!", "#NAME?",",","\n","\t","nan"]
                months = {"Feb":"02","Mar":"03","Apr":"04","May":"05","Jun":"06","Jul":"07","Aug":"08","Sep":"09","Oct":"10","Nov":"11","Dec":"12"}
                firstday = datetime(year=int('20' + self.hcmonth.currentText().split("-")[1]),month=int(months[self.hcmonth.currentText().split("-")[0]]),day=1,hour=0,minute=0,second=0,microsecond=0)
                

# backup
                try: copy2(src=path.join(db_location,"HC","info.linux"),dst=path.join(db_location,"HC","Backup","info.linux"+datetime.now().strftime("%d%m%Y-%H%M%S")))
                except: pass
                try: copy2(src=path.join(db_location,"HC","Current","ATT List.linux"),dst=path.join(db_location,"HC","Backup","ATT List.linux"+datetime.now().strftime("%d%m%Y-%H%M%S")))
                except: pass

                
# Save info file

                INFO = fastexcel.read_excel(hcfile).load_sheet("Map", header_row=0,dtypes='string',dtype_coercion='coerce',whitespace_as_null=True).to_polars().lazy().with_columns(pl.all().str.strip_chars().replace(unaccepted, "-").str.replace_all(r'\p{C}',"-").str.replace_all('\u00A0',"-").fill_null("-"))
                INFO.collect().write_csv(file=path.join(db_location,"HC","info.linux"),include_header=True,separator=",")


# WF HC
                
                
                hcwfdata = fastexcel.read_excel(hcfile).load_sheet("WF",header_row=0,dtypes='string',dtype_coercion='coerce',whitespace_as_null=True).to_polars().lazy().with_columns(pl.all().str.strip_chars().replace(unaccepted, "-").str.replace_all(r'\p{C}',"-").str.replace_all('\u00A0',"-").fill_null("-"))
                
                


                try:

                      hcwfsemi = hcwfdata.rename({
                      hcwfdata.columns[14]: "UAE",
                      hcwfdata.columns[16]: "NID",
                      hcwfdata.columns[3]: "PT #",
                      hcwfdata.columns[4]: "ACD Login",
                      hcwfdata.columns[15]: "Citrix ID",
                      hcwfdata.columns[5]: "Full Name",
                      hcwfdata.columns[6]: "G",
                      hcwfdata.columns[9]: "Joining Date",
                      hcwfdata.columns[55]: "Promoted Date",
                      hcwfdata.columns[11]: "Team Leader",
                      hcwfdata.columns[12]: "Supervisor",
                      hcwfdata.columns[10]: "Batch No",
                      hcwfdata.columns[54]: "LWD",
                      hcwfdata.columns[1]: "fixedcomment",
                      hcwfdata.columns[2]: "tempcomment",
                      hcwfdata.columns[22]: (firstday + timedelta(days=0)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[23]: (firstday + timedelta(days=1)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[24]: (firstday + timedelta(days=2)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[25]: (firstday + timedelta(days=3)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[26]: (firstday + timedelta(days=4)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[27]: (firstday + timedelta(days=5)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[28]: (firstday + timedelta(days=6)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[29]: (firstday + timedelta(days=7)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[30]: (firstday + timedelta(days=8)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[31]: (firstday + timedelta(days=9)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[32]: (firstday + timedelta(days=10)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[33]: (firstday + timedelta(days=11)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[34]: (firstday + timedelta(days=12)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[35]: (firstday + timedelta(days=13)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[36]: (firstday + timedelta(days=14)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[37]: (firstday + timedelta(days=15)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[38]: (firstday + timedelta(days=16)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[39]: (firstday + timedelta(days=17)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[40]: (firstday + timedelta(days=18)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[41]: (firstday + timedelta(days=19)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[42]: (firstday + timedelta(days=20)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[43]: (firstday + timedelta(days=21)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[44]: (firstday + timedelta(days=22)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[45]: (firstday + timedelta(days=23)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[46]: (firstday + timedelta(days=24)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[47]: (firstday + timedelta(days=25)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[48]: (firstday + timedelta(days=26)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[49]: (firstday + timedelta(days=27)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[50]: (firstday + timedelta(days=28)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[51]: (firstday + timedelta(days=29)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[52]: (firstday + timedelta(days=30)).strftime("%d/%m/%Y"),
                      hcwfdata.columns[53]: (firstday + timedelta(days=31)).strftime("%d/%m/%Y")}
                      ).with_columns(
                            (pl.col("fixedcomment")+ " - " +pl.col("tempcomment")).alias("WF comment")).filter(
                                  pl.col("Duplicate Date").str.to_lowercase() != "old").drop(["fixedcomment","tempcomment"]).with_columns(pl.coalesce([
                                        pl.col("Joining Date").str.to_date("%d-%m-%Y", strict=False),         # 01-02-2026
                                        pl.col("Joining Date").str.to_date("%d/%m/%Y", strict=False),         # 01/02/2026
                                        pl.col("Joining Date").str.to_date("%d.%m.%Y", strict=False),         # 01.02.2026 (لو حد كتب بنقط)
                                        pl.col("Joining Date").str.to_date("%d-%m-%y", strict=False),         # 01-02-26 (سنة برقمين)
                                        pl.col("Joining Date").str.to_date("%d/%m/%y", strict=False),         # 01/02/26
                                        pl.col("Joining Date").str.to_date("%Y-%m-%d", strict=False),         # 2026-02-01
                                        pl.col("Joining Date").str.to_date("%Y/%m/%d", strict=False),         # 2026/02/01
                                        pl.col("Joining Date").str.to_date("%d-%b-%Y", strict=False),         # 01-Feb-2026
                                        pl.col("Joining Date").str.to_date("%d %b %Y", strict=False),         # 01 Feb 2026 (مسافات)
                                        pl.col("Joining Date").str.to_date("%d-%b-%y", strict=False),         # 01-Feb-26
                                        pl.col("Joining Date").str.to_date("%d %B %Y", strict=False),         # 01 February 2026 (اسم الشهر كامل)
                                        pl.col("Joining Date").str.to_datetime("%Y-%m-%d %H:%M:%S", strict=False).dt.date(),       # 2026-02-01 13:00:00
                                        pl.col("Joining Date").str.to_datetime("%Y-%m-%d %H:%M", strict=False).dt.date(),          # 2026-02-01 13:00 (من غير ثواني)
                                        pl.col("Joining Date").str.to_datetime("%d-%m-%Y %H:%M:%S", strict=False).dt.date(),       # 01-02-2026 13:00:00
                                        pl.col("Joining Date").str.to_datetime("%d/%m/%Y %H:%M:%S", strict=False).dt.date(),       # 01/02/2026 13:00:00
                                        pl.col("Joining Date").str.to_datetime("%Y-%m-%dT%H:%M:%S", strict=False).dt.date(),       # 2026-02-01T13:00:00
                                        pl.col("Joining Date").str.to_datetime("%Y-%m-%dT%H:%M:%S.%f", strict=False).dt.date(),    # 2026-02-01T13:00:00.000 (كسور ثواني)
                                        pl.col("Joining Date").str.to_datetime("%d/%m/%Y %I:%M:%S %p", strict=False).dt.date(),    # 01/02/2026 01:00:00 PM
                                        pl.col("Joining Date").str.to_datetime("%d-%m-%Y %I:%M %p", strict=False).dt.date(),       # 01-02-2026 01:00 PM
                                        pl.col("Joining Date").str.to_datetime("%Y-%m-%d %I:%M:%S %p", strict=False).dt.date(),    # 2026-02-01 01:00:00 PM
                                        pl.col("Joining Date").str.to_date("%m/%d/%Y", strict=False),         # 02/01/2026 (يعني 1 فبراير)
                                        pl.col("Joining Date").str.to_date("%m-%d-%Y", strict=False),         # 02-01-2026
                                        pl.col("Joining Date").str.to_datetime("%m/%d/%Y %I:%M:%S %p", strict=False).dt.date()]).alias("Joining Date")).with_columns(pl.coalesce([
                                                pl.col("Go live Date").str.to_date("%d-%m-%Y", strict=False),         # 01-02-2026
                                                pl.col("Go live Date").str.to_date("%d/%m/%Y", strict=False),         # 01/02/2026
                                                pl.col("Go live Date").str.to_date("%d.%m.%Y", strict=False),         # 01.02.2026 (لو حد كتب بنقط)
                                                pl.col("Go live Date").str.to_date("%d-%m-%y", strict=False),         # 01-02-26 (سنة برقمين)
                                                pl.col("Go live Date").str.to_date("%d/%m/%y", strict=False),         # 01/02/26
                                                pl.col("Go live Date").str.to_date("%Y-%m-%d", strict=False),         # 2026-02-01
                                                pl.col("Go live Date").str.to_date("%Y/%m/%d", strict=False),         # 2026/02/01
                                                pl.col("Go live Date").str.to_date("%d-%b-%Y", strict=False),         # 01-Feb-2026
                                                pl.col("Go live Date").str.to_date("%d %b %Y", strict=False),         # 01 Feb 2026 (مسافات)
                                                pl.col("Go live Date").str.to_date("%d-%b-%y", strict=False),         # 01-Feb-26
                                                pl.col("Go live Date").str.to_date("%d %B %Y", strict=False),         # 01 February 2026 (اسم الشهر كامل)
                                                pl.col("Go live Date").str.to_datetime("%Y-%m-%d %H:%M:%S", strict=False).dt.date(),       # 2026-02-01 13:00:00
                                                pl.col("Go live Date").str.to_datetime("%Y-%m-%d %H:%M", strict=False).dt.date(),          # 2026-02-01 13:00 (من غير ثواني)
                                                pl.col("Go live Date").str.to_datetime("%d-%m-%Y %H:%M:%S", strict=False).dt.date(),       # 01-02-2026 13:00:00
                                                pl.col("Go live Date").str.to_datetime("%d/%m/%Y %H:%M:%S", strict=False).dt.date(),       # 01/02/2026 13:00:00
                                                pl.col("Go live Date").str.to_datetime("%Y-%m-%dT%H:%M:%S", strict=False).dt.date(),       # 2026-02-01T13:00:00
                                                pl.col("Go live Date").str.to_datetime("%Y-%m-%dT%H:%M:%S.%f", strict=False).dt.date(),    # 2026-02-01T13:00:00.000 (كسور ثواني)
                                                pl.col("Go live Date").str.to_datetime("%d/%m/%Y %I:%M:%S %p", strict=False).dt.date(),    # 01/02/2026 01:00:00 PM
                                                pl.col("Go live Date").str.to_datetime("%d-%m-%Y %I:%M %p", strict=False).dt.date(),       # 01-02-2026 01:00 PM
                                                pl.col("Go live Date").str.to_datetime("%Y-%m-%d %I:%M:%S %p", strict=False).dt.date(),    # 2026-02-01 01:00:00 PM
                                                pl.col("Go live Date").str.to_date("%m/%d/%Y", strict=False),         # 02/01/2026 (يعني 1 فبراير)
                                                pl.col("Go live Date").str.to_date("%m-%d-%Y", strict=False),         # 02-01-2026
                                                pl.col("Go live Date").str.to_datetime("%m/%d/%Y %I:%M:%S %p", strict=False).dt.date()]).alias("Go live Date")).with_columns(pl.coalesce([
                                                        pl.col("LWD").str.to_date("%d-%m-%Y", strict=False),
                                                        pl.col("LWD").str.to_date("%d/%m/%Y", strict=False),
                                                        pl.col("LWD").str.to_date("%d.%m.%Y", strict=False),
                                                        pl.col("LWD").str.to_date("%d-%m-%y", strict=False),
                                                        pl.col("LWD").str.to_date("%d/%m/%y", strict=False),
                                                        pl.col("LWD").str.to_date("%Y-%m-%d", strict=False),
                                                        pl.col("LWD").str.to_date("%Y/%m/%d", strict=False),
                                                        pl.col("LWD").str.to_date("%d-%b-%Y", strict=False),
                                                        pl.col("LWD").str.to_date("%d %b %Y", strict=False),
                                                        pl.col("LWD").str.to_date("%d-%b-%y", strict=False),
                                                        pl.col("LWD").str.to_date("%d %B %Y", strict=False),
                                                        pl.col("LWD").str.to_datetime("%Y-%m-%d %H:%M:%S", strict=False).dt.date(),
                                                        pl.col("LWD").str.to_datetime("%Y-%m-%d %H:%M", strict=False).dt.date(),
                                                        pl.col("LWD").str.to_datetime("%d-%m-%Y %H:%M:%S", strict=False).dt.date(),
                                                        pl.col("LWD").str.to_datetime("%d/%m/%Y %H:%M:%S", strict=False).dt.date(),
                                                        pl.col("LWD").str.to_datetime("%Y-%m-%dT%H:%M:%S", strict=False).dt.date(),
                                                        pl.col("LWD").str.to_datetime("%Y-%m-%dT%H:%M:%S.%f", strict=False).dt.date(),
                                                        pl.col("LWD").str.to_datetime("%d/%m/%Y %I:%M:%S %p", strict=False).dt.date(),
                                                        pl.col("LWD").str.to_datetime("%d-%m-%Y %I:%M %p", strict=False).dt.date(),
                                                        pl.col("LWD").str.to_datetime("%Y-%m-%d %I:%M:%S %p", strict=False).dt.date(),
                                                        pl.col("LWD").str.to_date("%m/%d/%Y", strict=False),
                                                        pl.col("LWD").str.to_date("%m-%d-%Y", strict=False),
                                                        pl.col("LWD").str.to_datetime("%m/%d/%Y %I:%M:%S %p", strict=False).dt.date()]).alias("LWD")).with_columns(pl.coalesce([
                                                                        pl.col("Promoted Date").str.to_date("%d-%m-%Y", strict=False),
                                                                        pl.col("Promoted Date").str.to_date("%d/%m/%Y", strict=False),
                                                                        pl.col("Promoted Date").str.to_date("%d.%m.%Y", strict=False),
                                                                        pl.col("Promoted Date").str.to_date("%d-%m-%y", strict=False),
                                                                        pl.col("Promoted Date").str.to_date("%d/%m/%y", strict=False),
                                                                        pl.col("Promoted Date").str.to_date("%Y-%m-%d", strict=False),
                                                                        pl.col("Promoted Date").str.to_date("%Y/%m/%d", strict=False),
                                                                        pl.col("Promoted Date").str.to_date("%d-%b-%Y", strict=False),
                                                                        pl.col("Promoted Date").str.to_date("%d %b %Y", strict=False),
                                                                        pl.col("Promoted Date").str.to_date("%d-%b-%y", strict=False),
                                                                        pl.col("Promoted Date").str.to_date("%d %B %Y", strict=False),
                                                                        pl.col("Promoted Date").str.to_datetime("%Y-%m-%d %H:%M:%S", strict=False).dt.date(),
                                                                        pl.col("Promoted Date").str.to_datetime("%Y-%m-%d %H:%M", strict=False).dt.date(),
                                                                        pl.col("Promoted Date").str.to_datetime("%d-%m-%Y %H:%M:%S", strict=False).dt.date(),
                                                                        pl.col("Promoted Date").str.to_datetime("%d/%m/%Y %H:%M:%S", strict=False).dt.date(),
                                                                        pl.col("Promoted Date").str.to_datetime("%Y-%m-%dT%H:%M:%S", strict=False).dt.date(),
                                                                        pl.col("Promoted Date").str.to_datetime("%Y-%m-%dT%H:%M:%S.%f", strict=False).dt.date(),
                                                                        pl.col("Promoted Date").str.to_datetime("%d/%m/%Y %I:%M:%S %p", strict=False).dt.date(),
                                                                        pl.col("Promoted Date").str.to_datetime("%d-%m-%Y %I:%M %p", strict=False).dt.date(),
                                                                        pl.col("Promoted Date").str.to_datetime("%Y-%m-%d %I:%M:%S %p", strict=False).dt.date(),
                                                                        pl.col("Promoted Date").str.to_date("%m/%d/%Y", strict=False),
                                                                        pl.col("Promoted Date").str.to_date("%m-%d-%Y", strict=False),
                                                                        pl.col("Promoted Date").str.to_datetime("%m/%d/%Y %I:%M:%S %p", strict=False).dt.date()]).alias("Promoted Date"))
                      

                      hcwfsemi.collect().write_csv(file=path.join(db_location,"HC","full","HC-"+self.hcmonth.currentText()+".linux"),separator=",",include_header=True)


                      hcwfdata = hcwfsemi.with_columns(pl.nth(51).alias("HC Code")).select([
                      "Duplicate Date",
                      "UAE",
                      "NID",
                      "PT #",
                      "ACD Login",
                      "Citrix ID",
                      "Full Name",
                      "Joining Date",
                      "G",
                      "HC Code",
                      "Promoted Date",
                      "Team Leader",
                      "Supervisor",
                      "Batch No",
                      "LWD",
                      "WF comment",
                      "Manager ID",
                      "Manager Email"
                      ])



                      try: 
                            hchrdata = fastexcel.read_excel(hcfile).load_sheet("HR",header_row=0,dtypes='string',dtype_coercion='coerce',whitespace_as_null=True).to_polars().lazy().with_columns(pl.all().str.strip_chars().replace(unaccepted, "-").str.replace_all(r'\p{C}',"-").str.replace_all('\u00A0',"-").fill_null("-"))
                            fullhcmergehcwf = hcwfdata.with_columns(pl.all().cast(pl.Utf8,strict=False)).join(other=INFO,on="HC Code",how="left")

                            fullhcmergeall = fullhcmergehcwf.join(other=hchrdata,on="UAE",how="left")
                            fullhcNID = fullhcmergeall.with_columns(pl.col("National Identifier").fill_null(pl.col("NID")))
                            fullhcgender = fullhcNID.with_columns(pl.col("Gender").fill_null(pl.col("G")).replace("M","Male").replace("m","Male").replace("F","Female").replace("f","Female"))
                            fullhc = fullhcgender.select([
                                  "UAE",
                                  "National Identifier",
                                  "PT #",
                                  "ACD Login",
                                  "Citrix ID",
                                  "Full Name",
                                  "Effective Start Date",
                                  "HC Code",
                                  "LOB",
                                  "Title",
                                  "Sub Title",
                                  "Status",
                                  "Last Status Type",
                                  "ATT Type",
                                  "Account",
                                  "Grade",
                                  "Stage Advisor",
                                  "Gender",
                                  "Promoted Date",
                                  "Team Leader",
                                  "Supervisor",
                                  "Manager ID",
                                  "Manager Email",
                                  "Batch No",
                                  "LWD",
                                  "Name HR DB",
                                  "Mobile Number",
                                  "Date Of Birth",
                                  "Martial Status",
                                  "Street Arabic",
                                  "Employee Religion",
                                  "WF comment"]).rename(
                                              {"UAE":"HR ID","Effective Start Date": "Hiring Date","National Identifier": "National ID","Street Arabic": "District","Employee Religion": "Religion"})

                            

                      

                      
                      


                            fullhcactive = fullhc.filter((pl.col("HC Code").str.to_lowercase().str.starts_with("resign_") == False) & (pl.col("HC Code").str.to_lowercase().str.starts_with("termination_") == False))


                            fullhcactive.collect().write_csv(file=path.join(db_location,"HC","Current","Active List.linux"),separator=",",include_header=True)


                            fullhcattnew = fullhc.filter((pl.col("HC Code").str.to_lowercase().str.starts_with("resign_")) | (pl.col("HC Code").str.to_lowercase().str.starts_with("termination_")))

                            fullhcattold= pl.scan_csv(source=path.join(db_location,"HC","Current","ATT List.linux"),has_header=True,ignore_errors=True,low_memory=False,encoding="utf8-lossy",infer_schema_length=0,missing_utf8_is_empty_string=True,raise_if_empty=False).with_columns(pl.all().str.strip_chars().replace(unaccepted, "-").str.replace_all(r'\p{C}',"-").str.replace_all('\u00A0',"-").fill_null("-")).join(other=fullhcattnew,how='anti',on='HR ID')

                            fullhcatt= pl.concat([fullhcattold,fullhcattnew]).join(other=fullhcactive,on='HR ID',how='anti',allow_parallel=True).collect()

                            fullhcatt.write_csv(file=path.join(db_location,"HC","Current","ATT List.linux"),separator=",",include_header=True)

                            notify(message="🎆🎈✨HC Updated Successfully",urgentbox=True,statusbar=True)

                      except: notify(message="🤢😒There's error in HR sheet, Kindly check the format and try again",urgentbox=True,statusbar=True)




                except:   notify(message="🤢😒There's error , there's format error",urgentbox=True,statusbar=True)
          except:   notify(message="🤢😒There's error , there's format error",urgentbox=True,statusbar=True)



    def browse_schedule(self):
          if self.typeofsch.currentText() == 'Remove Current': 
                try: remove(path=path.join(db_location,self.dateofsch.currentText(),'RosterFull.linux'))
                except: pass
                try: rmtree(path=path.join(db_location,self.dateofsch.currentText(),'Original_Roster'),ignore_errors=True)
                except: pass
                

                notify(message=f"🎈🎇🎉Schedule for {self.dateofsch.currentText()} removed Successfully",urgentbox=True,statusbar=True)
                

          elif self.typeofsch.currentText() == 'Replace Current':
                notify(message=f"👌Creating files for {self.dateofsch.currentText()} ...... please be patient",urgentbox=False,statusbar=True)
                try:
                      #schfile = QtWidgets.QFileDialog.getOpenFileName(self, "Mahmoud Linux: Select Schedule File", locationsch, "CSV Files (*.csv)")[0]
                      schfile = path.join(locationsch,'Linux_Schedule.csv')
                      
                      
                      
                      
                      

                      try: remove(path=path.join(db_location,self.dateofsch.currentText(),'RosterFull.linux'))
                      except: pass
                      try: rmtree(path=path.join(db_location,self.dateofsch.currentText(),'Original_Roster'),ignore_errors=True)
                      except: pass

                      makedirs(name=path.join(db_location,self.dateofsch.currentText(),'Original_Roster'),exist_ok=True)

                      schdata = pl.scan_csv(source=schfile,infer_schema=0,has_header=True,ignore_errors=True,encoding='utf8-lossy',missing_utf8_is_empty_string=True).with_columns(pl.all().cast(pl.Utf8).str.strip_chars().str.replace_all('\u00A0', '-').str.replace_all(r'\p{C}', '-'))

                      schclean= schdata.select(
                            ['Date','Premises','Segment','PT User','ACD ID','Name','G','Queue','Language','Batch','Citrix UID','Date of Join','Certified Date','Go Live Date','Team Leader','Supervisor','Manager','Shift','HC','Staff ID','Operation Date',pl.col('Helper Duplicate').alias('Serial')]
                             )

                      try: 
                            if path.exists(path.join(db_location,'HC','full','HC-'+self.dateofsch.currentText()+'.linux')):
                                  hc = pl.scan_csv(source=path.join(db_location,'HC','full','HC-'+self.dateofsch.currentText()+'.linux'),ignore_errors=True,infer_schema=0,has_header=True,encoding='utf8-lossy',low_memory=False).select(['ACD ID','Joining Date','Staff ID','Citrix UID','Go live Date','OP Date'])
                                  schinital = schclean.join(other=hc,how='left',on="ACD ID")

                                  sch = schinital.with_columns(
                                        pl.coalesce([pl.col('Joining Date'),pl.col('Date of Join')]).alias('Date of Join new'),
                                        pl.col('Staff ID_right').alias('Staff ID'),
                                        pl.coalesce([pl.col('Citrix UID_right'),pl.col('Citrix UID')]).alias('Citrix UID new'),
                                        pl.coalesce([pl.col('Go live Date'),pl.col('Go Live Date')]).alias('Go Live Date new'),
                                        ).drop(['Citrix UID','Date of Join','Go Live Date','Staff ID_right','Joining Date','Citrix UID_right','Go live Date']).rename({'Date of Join new':'Date of Join','Citrix UID new':'Citrix UID','Go Live Date new':'Go Live Date','OP Date':'Operation Date'}).select(['Date','Premises','Segment','PT User','ACD ID','Name','G','Queue','Language','Batch','Citrix UID','Date of Join','Certified Date','Go Live Date','Operation Date','Team Leader','Supervisor','Manager','Shift','HC','Staff ID','Serial'])
                            else: sch = schclean
                            
                      except: 
                            sch = schclean
                      try: sch.collect().write_csv(file=path.join(path.join(db_location,self.dateofsch.currentText()),'RosterFull.linux'),include_header=True,null_value="-")
                      except: schclean.collect().write_csv(file=path.join(path.join(db_location,self.dateofsch.currentText()),'RosterFull.linux'),include_header=True,null_value="-")
                            


                      OUTPUT_FOLDER = path.join(db_location,self.dateofsch.currentText(),"Original_Roster")
                      inputfolder = path.join(db_location,self.dateofsch.currentText(),"RosterFull.linux")

                      mainsch = pl.read_csv(source= inputfolder,has_header=True,ignore_errors=True,encoding='utf8-lossy',missing_utf8_is_empty_string=True,infer_schema=0,try_parse_dates=False,low_memory=False)

                      for row in mainsch.rows():
                            try: filename = row[21]
                            except: filename = row[20]
                        
                            with open(file=path.join(OUTPUT_FOLDER, str(filename) + ".linux"),mode="w",encoding="utf-8",errors="ignore") as userfile:
                                  line = ",".join([str(item) for item in row])
                                  userfile.write(line)
                                  userfile.flush()

                                  

                                  

                                  
                                  
                      
                      notify(message=f"🎈🎉😊New Schedule for {self.dateofsch.currentText()} uploaded Successfully",urgentbox=True,statusbar=True)

                except: pass

    def schhcvalidate(self):
        '''columns_head_roster = ["Date","Segment","ACD ID","Name","Queue","Language","Team Leader","Supervisor","Shift","Serial"]
        plansch = opendb(location=path.join(db_location,self.schvalidatemonth.currentText(),"RosterFull.linux")).select(columns_head_roster)
        #updated shift
        escaped = escape(path.join(db_location,self.schvalidatemonth.currentText(),"Updated_Roster",""))

        files = [everyfile.path for everyfile in scandir(path.join(db_location,self.schvalidatemonth.currentText(),"Updated_Roster")) if everyfile.name.endswith(".linux")] 
        loadticketsemi = pl.scan_csv(files,ignore_errors=True,low_memory=False,has_header=False,include_file_paths="ticketname")
        tkts = loadticketsemi.with_columns(pl.col("ticketname").str.replace(escaped,"").str.replace(".linux","").str.strip_chars()).rename({"column_1":"Shiftt"})
        initailsch = plansch.join(other=tkts,how='left',right_on="ticketname",left_on="Serial")
        initailsch = initailsch.with_columns(
              pl.when(pl.col("Shiftt").is_null()).then(pl.col("Shift")).otherwise(pl.col("Shiftt")).alias("Shift Update")
                                                                    )
        

        tables = ['ATT Advisor','Different lob','unknown Shift','certified advisor','hc op and sch nesting']
        new_columns_expressions = [pl.lit("still in progress").alias(col_name) for col_name in tables]

        rosterfull1 = initailsch.with_columns(new_columns_expressions).drop(["Shift","Shiftt"]).collect().fill_null("NO").sort("Queue",multithreaded=True)

        rosterfull1.write_csv(file=path.join(locationsch,"Schedule Validation " + self.schvalidatemonth.currentText() + ".xlsx"),include_header=True)'''

        notify (message=f"🙌Schedule Validation under construction will Available Soon",urgentbox=True,statusbar=True)


        

        
        







                      

                      

                      

                      

                      
                        

                
                

                
                
                

                

                                
                

                


                

                
                

                
                
                

                








    def login1shift3(self):
        self.freezeapp()
        self.infobar.showMessage("")
        self.lobswap1.clear(); self.agentnameswap1.clear(); self.TLswap1.clear(); self.batchswap1.clear(); self.shift5swap1.clear(); self.shift4swap1.clear(); self.shift3swap1.clear(); self.shift1swap2.clear(); self.shift1swap1.clear()     

        if self.request.currentText() == "Move/Cancel Shift" and self.comboBox.currentText() == "OFF" and len(self.login1swap.text())<=4: self.shift2swap1.clear()


        if len(self.login1swap.text())>4:


              try: 

                dates = self.dayloe_2.date().toPyDate()
                login1 = self.login1swap.text()

                file = path.join(dates.strftime("%b-%y"),"Original_Roster",str((dates - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                rowdata = opencsv(location= path.join(db_location,file))

                if rowdata[7] in userlob:
                        self.lobswap1.setText(rowdata[7])
                        self.agentnameswap1.setText(rowdata[5])
                        self.TLswap1.setText(rowdata[15])
                        self.batchswap1.setText(rowdata[9])

                        try: 
                                file1 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((dates - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata1 = opencsv(location= path.join(db_location,file1))
                                if rowdata1: self.shift1swap1.setText(rowdata1[0])
                                else: self.shift1swap1.setText(rowdata[17])
                        except: self.shift1swap1.clear()


                        try: 
                                date2 = dates + timedelta(days=1)
                                file2 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((date2 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata2 = opencsv(location= path.join(db_location,file2))
                                if rowdata2: self.shift1swap2.setText(rowdata2[0])
                                else: 
                                      file2d = path.join(dates.strftime("%b-%y"),"Original_Roster",str((date2 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                      rowdata2d = opencsv(location= path.join(db_location,file2d))
                                      if rowdata2d: self.shift1swap2.setText(rowdata2d[17])
                        except: self.shift1swap2.clear()


                        try: 
                                date3 = dates + timedelta(days=2)
                                file3 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((date3 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata3 = opencsv(location= path.join(db_location,file3))
                                if rowdata3: self.shift3swap1.setText(rowdata3[0])
                                else: 
                                      file3d = path.join(dates.strftime("%b-%y"),"Original_Roster",str((date3 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                      rowdata3d = opencsv(location= path.join(db_location,file3d))
                                      if rowdata3d: self.shift3swap1.setText(rowdata3d[17])
                        except: self.shift3swap1.clear()


                        try: 
                                date4 = dates + timedelta(days=3)
                                file4 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((date4 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata4 = opencsv(location= path.join(db_location,file4))
                                if rowdata4: self.shift4swap1.setText(rowdata4[0])
                                else: 
                                      file4d = path.join(dates.strftime("%b-%y"),"Original_Roster",str((date4 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                      rowdata4d = opencsv(location= path.join(db_location,file4d))
                                      if rowdata4d: self.shift4swap1.setText(rowdata4d[17])
                        except: self.shift4swap1.clear()




                        try: 
                                date5 = dates + timedelta(days=4)
                                file5 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((date5 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata5 = opencsv(location= path.join(db_location,file5))
                                if rowdata5: self.shift5swap1.setText(rowdata5[0])
                                else: 
                                      file5d = path.join(dates.strftime("%b-%y"),"Original_Roster",str((date5 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                      rowdata5d = opencsv(location= path.join(db_location,file5d))
                                      if rowdata5d: self.shift5swap1.setText(rowdata5d[17])
                        except: self.shift5swap1.clear()


      
              except: 
                self.lobswap1.clear()
                self.agentnameswap1.clear()
                self.TLswap1.clear()
                self.batchswap1.clear()
                self.shift1swap1.clear()
                self.shift1swap2.clear()
                self.shift3swap1.clear()
                self.shift4swap1.clear()
                self.shift5swap1.clear()


    def login1shift(self): 
        self.freezeapp()
        self.infobar.showMessage("")
        self.lobswap1.clear(); self.agentnameswap1.clear(); self.TLswap1.clear(); self.batchswap1.clear(); self.shift5swap1.clear(); self.shift4swap1.clear(); self.shift3swap1.clear(); self.shift1swap2.clear(); self.shift1swap1.clear()     

        if self.request.currentText() == "Move/Cancel Shift" and self.comboBox.currentText() == "OFF" and len(self.login1swap.text())>=4: self.shift2swap1.clear()


        if len(self.login1swap.text())>4:
                try: 
                        dates = self.dayloe_2.date().toPyDate()
                        try: login1 = self.login1swap.text().replace('\n', '').strip()
                        except: login1 = None
                        file = path.join(dates.strftime("%b-%y"),"Original_Roster",str((dates - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                        rowdata = opencsv(location= path.join(db_location,file))
                except: rowdata = None

                try:
                        if rowdata[7] in userlob:
                                self.lobswap1.setText(rowdata[7])
                                self.agentnameswap1.setText(rowdata[5])
                                self.TLswap1.setText(rowdata[15])
                                self.batchswap1.setText(rowdata[9]) 
        #tkts
                                
                        try: 
                                file1 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((dates - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata1 = opencsv(location= path.join(db_location,file1))
                                if rowdata1: self.shift1swap1.setText(rowdata1[0])
                                else: self.shift1swap1.setText(rowdata[17])
                        except: self.shift1swap1.clear()


                        try: 
                                date2 = dates + timedelta(days=1)
                                file2 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((date2 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata2 = opencsv(location= path.join(db_location,file2))
                                if rowdata2: self.shift1swap2.setText(rowdata2[0])
                                else: 
                                      file2d = path.join(dates.strftime("%b-%y"),"Original_Roster",str((date2 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                      rowdata2d = opencsv(location= path.join(db_location,file2d))
                                      if rowdata2d: self.shift1swap2.setText(rowdata2d[17])
                        except: self.shift1swap2.clear()


                        try: 
                                date3 = dates + timedelta(days=2)
                                file3 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((date3 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata3 = opencsv(location= path.join(db_location,file3))
                                if rowdata3: self.shift3swap1.setText(rowdata3[0])
                                else: 
                                      file3d = path.join(dates.strftime("%b-%y"),"Original_Roster",str((date3 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                      rowdata3d = opencsv(location= path.join(db_location,file3d))
                                      if rowdata3d: self.shift3swap1.setText(rowdata3d[17])
                        except: self.shift3swap1.clear()


                        try: 
                                date4 = dates + timedelta(days=3)
                                file4 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((date4 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata4 = opencsv(location= path.join(db_location,file4))
                                if rowdata4: self.shift4swap1.setText(rowdata4[0])
                                else: 
                                      file4d = path.join(dates.strftime("%b-%y"),"Original_Roster",str((date4 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                      rowdata4d = opencsv(location= path.join(db_location,file4d))
                                      if rowdata4d: self.shift4swap1.setText(rowdata4d[17])
                        except: self.shift4swap1.clear()




                        try: 
                                date5 = dates + timedelta(days=4)
                                file5 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((date5 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata5 = opencsv(location= path.join(db_location,file5))
                                if rowdata5: self.shift5swap1.setText(rowdata5[0])
                                else: 
                                      file5d = path.join(dates.strftime("%b-%y"),"Original_Roster",str((date5 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                      rowdata5d = opencsv(location= path.join(db_location,file5d))
                                      if rowdata5d: self.shift5swap1.setText(rowdata5d[17])
                        except: self.shift5swap1.clear()


      
                except: 
                        self.lobswap1.clear()
                        self.agentnameswap1.clear()
                        self.TLswap1.clear()
                        self.batchswap1.clear()
                        self.shift1swap1.clear()
                        self.shift1swap2.clear()
                        self.shift3swap1.clear()
                        self.shift4swap1.clear()
                        self.shift5swap1.clear()



    def login1shift2(self):
        self.freezeapp()
        self.infobar.showMessage("")
        self.lobswap1.clear(); self.agentnameswap1.clear(); self.TLswap1.clear(); self.batchswap1.clear(); self.shift5swap1.clear(); self.shift4swap1.clear(); self.shift3swap1.clear(); self.shift1swap2.clear(); self.shift1swap1.clear()     

        if self.request.currentText() == "Move/Cancel Shift" and self.comboBox.currentText() == "OFF" and len(self.login1swap.text())<=4: self.shift2swap1.clear()


        if len(self.login1swap.text())>4:


              try: 

                dates = self.dayloe_2.date().toPyDate()
                login1 = self.login1swap.text()

                file = path.join(dates.strftime("%b-%y"),"Original_Roster",str((dates - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                rowdata = opencsv(location= path.join(db_location,file))

                if rowdata[7] in userlob:
                        self.lobswap1.setText(rowdata[7])
                        self.agentnameswap1.setText(rowdata[5])
                        self.TLswap1.setText(rowdata[15])
                        self.batchswap1.setText(rowdata[9])

                        try: 
                                file1 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((dates - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata1 = opencsv(location= path.join(db_location,file1))
                                if rowdata1: self.shift1swap1.setText(rowdata1[0])
                                else: self.shift1swap1.setText(rowdata[17])
                        except: self.shift1swap1.clear()


                        try: 
                                date2 = dates + timedelta(days=1)
                                file2 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((date2 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata2 = opencsv(location= path.join(db_location,file2))
                                if rowdata2: self.shift1swap2.setText(rowdata2[0])
                                else: 
                                      file2d = path.join(dates.strftime("%b-%y"),"Original_Roster",str((date2 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                      rowdata2d = opencsv(location= path.join(db_location,file2d))
                                      if rowdata2d: self.shift1swap2.setText(rowdata2d[17])
                        except: self.shift1swap2.clear()


                        try: 
                                date3 = dates + timedelta(days=2)
                                file3 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((date3 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata3 = opencsv(location= path.join(db_location,file3))
                                if rowdata3: self.shift3swap1.setText(rowdata3[0])
                                else: 
                                      file3d = path.join(dates.strftime("%b-%y"),"Original_Roster",str((date3 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                      rowdata3d = opencsv(location= path.join(db_location,file3d))
                                      if rowdata3d: self.shift3swap1.setText(rowdata3d[17])
                        except: self.shift3swap1.clear()


                        try: 
                                date4 = dates + timedelta(days=3)
                                file4 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((date4 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata4 = opencsv(location= path.join(db_location,file4))
                                if rowdata4: self.shift4swap1.setText(rowdata4[0])
                                else: 
                                      file4d = path.join(dates.strftime("%b-%y"),"Original_Roster",str((date4 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                      rowdata4d = opencsv(location= path.join(db_location,file4d))
                                      if rowdata4d: self.shift4swap1.setText(rowdata4d[17])
                        except: self.shift4swap1.clear()




                        try: 
                                date5 = dates + timedelta(days=4)
                                file5 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((date5 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata5 = opencsv(location= path.join(db_location,file5))
                                if rowdata5: self.shift5swap1.setText(rowdata5[0])
                                else: 
                                      file5d = path.join(dates.strftime("%b-%y"),"Original_Roster",str((date5 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                      rowdata5d = opencsv(location= path.join(db_location,file5d))
                                      if rowdata5d: self.shift5swap1.setText(rowdata5d[17])
                        except: self.shift5swap1.clear()


      
              except: 
                self.lobswap1.clear()
                self.agentnameswap1.clear()
                self.TLswap1.clear()
                self.batchswap1.clear()
                self.shift1swap1.clear()
                self.shift1swap2.clear()
                self.shift3swap1.clear()
                self.shift4swap1.clear()
                self.shift5swap1.clear()


    def login2shift2(self):
        self.freezeapp()
        self.infobar.showMessage("")
        self.lobswap2.clear(); self.agentnameswap2.clear(); self.TLswap2.clear(); self.batchswap2.clear(); self.shift2swap1.clear(); self.shift2swap2.clear(); self.shift2swap3.clear(); self.shift2swap4.clear(); self.shift2swap5.clear()     
        if len(self.login2swap.text())> 4:

              try: 

                dates = self.dayloe_2.date().toPyDate()
                login1 = self.login2swap.text()

                file = path.join(dates.strftime("%b-%y"),"Original_Roster",str((dates - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                rowdata = opencsv(location= path.join(db_location,file))

                if rowdata[7] in userlob:
                        self.lobswap2.setText(rowdata[7])
                        self.agentnameswap2.setText(rowdata[5])
                        self.TLswap2.setText(rowdata[15])
                        self.batchswap2.setText(rowdata[9])

                        try: 
                                file1 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((dates - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata1 = opencsv(location= path.join(db_location,file1))
                                if rowdata1: self.shift2swap1.setText(rowdata1[0])
                                else: self.shift2swap1.setText(rowdata[17])
                        except: self.shift2swap1.clear()


                        try: 
                                date2 = dates + timedelta(days=1)
                                file2 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((date2 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata2 = opencsv(location= path.join(db_location,file2))
                                if rowdata2: self.shift2swap2.setText(rowdata2[0])
                                else: 
                                      file2d = path.join(dates.strftime("%b-%y"),"Original_Roster",str((date2 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                      rowdata2d = opencsv(location= path.join(db_location,file2d))
                                      if rowdata2d: self.shift2swap2.setText(rowdata2d[17])
                        except: self.shift2swap2.clear()


                        try: 
                                date3 = dates + timedelta(days=2)
                                file3 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((date3 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata3 = opencsv(location= path.join(db_location,file3))
                                if rowdata3: self.shift2swap3.setText(rowdata3[0])
                                else: 
                                      file3d = path.join(dates.strftime("%b-%y"),"Original_Roster",str((date3 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                      rowdata3d = opencsv(location= path.join(db_location,file3d))
                                      if rowdata3d: self.shift2swap3.setText(rowdata3d[17])
                        except: self.shift2swap3.clear()


                        try: 
                                date4 = dates + timedelta(days=3)
                                file4 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((date4 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata4 = opencsv(location= path.join(db_location,file4))
                                if rowdata4: self.shift2swap4.setText(rowdata4[0])
                                else: 
                                      file4d = path.join(dates.strftime("%b-%y"),"Original_Roster",str((date4 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                      rowdata4d = opencsv(location= path.join(db_location,file4d))
                                      if rowdata4d: self.shift2swap4.setText(rowdata4d[17])
                        except: self.shift2swap4.clear()




                        try: 
                                date5 = dates + timedelta(days=4)
                                file5 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((date5 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata5 = opencsv(location= path.join(db_location,file5))
                                if rowdata5: self.shift2swap5.setText(rowdata5[0])
                                else: 
                                      file5d = path.join(dates.strftime("%b-%y"),"Original_Roster",str((date5 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                      rowdata5d = opencsv(location= path.join(db_location,file5d))
                                      if rowdata5d: self.shift2swap5.setText(rowdata5d[17])
                        except: self.shift2swap5.clear()


      
              except: 
                self.lobswap2.clear()
                self.agentnameswap2.clear()
                self.TLswap2.clear()
                self.batchswap2.clear()
                self.shift2swap1.clear()
                self.shift2swap2.clear()
                self.shift2swap3.clear()
                self.shift2swap4.clear()
                self.shift2swap5.clear()


    def login2shift(self):
        self.freezeapp()
        self.infobar.showMessage("")
        self.lobswap2.clear(); self.agentnameswap2.clear(); self.TLswap2.clear(); self.batchswap2.clear(); self.shift2swap1.clear(); self.shift2swap2.clear(); self.shift2swap3.clear(); self.shift2swap4.clear(); self.shift2swap5.clear()     
        if len(self.login2swap.text())> 4:

              try: 

                dates = self.dayloe_2.date().toPyDate()
                login1 = self.login2swap.text().replace('\n', '').strip()

                file = path.join(dates.strftime("%b-%y"),"Original_Roster",str((dates - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                rowdata = opencsv(location= path.join(db_location,file))

                if rowdata[7] in userlob:
                        self.lobswap2.setText(rowdata[7])
                        self.agentnameswap2.setText(rowdata[5])
                        self.TLswap2.setText(rowdata[15])
                        self.batchswap2.setText(rowdata[9])

                        try: 
                                file1 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((dates - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata1 = opencsv(location= path.join(db_location,file1))
                                if rowdata1: self.shift2swap1.setText(rowdata1[0])
                                else: self.shift2swap1.setText(rowdata[17])
                        except: self.shift2swap1.clear()


                        try: 
                                date2 = dates + timedelta(days=1)
                                file2 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((date2 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata2 = opencsv(location= path.join(db_location,file2))
                                if rowdata2: self.shift2swap2.setText(rowdata2[0])
                                else: 
                                      file2d = path.join(dates.strftime("%b-%y"),"Original_Roster",str((date2 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                      rowdata2d = opencsv(location= path.join(db_location,file2d))
                                      if rowdata2d: self.shift2swap2.setText(rowdata2d[17])
                        except: self.shift2swap2.clear()


                        try: 
                                date3 = dates + timedelta(days=2)
                                file3 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((date3 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata3 = opencsv(location= path.join(db_location,file3))
                                if rowdata3: self.shift2swap3.setText(rowdata3[0])
                                else: 
                                      file3d = path.join(dates.strftime("%b-%y"),"Original_Roster",str((date3 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                      rowdata3d = opencsv(location= path.join(db_location,file3d))
                                      if rowdata3d: self.shift2swap3.setText(rowdata3d[17])
                        except: self.shift2swap3.clear()


                        try: 
                                date4 = dates + timedelta(days=3)
                                file4 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((date4 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata4 = opencsv(location= path.join(db_location,file4))
                                if rowdata4: self.shift2swap4.setText(rowdata4[0])
                                else: 
                                      file4d = path.join(dates.strftime("%b-%y"),"Original_Roster",str((date4 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                      rowdata4d = opencsv(location= path.join(db_location,file4d))
                                      if rowdata4d: self.shift2swap4.setText(rowdata4d[17])
                        except: self.shift2swap4.clear()




                        try: 
                                date5 = dates + timedelta(days=4)
                                file5 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((date5 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata5 = opencsv(location= path.join(db_location,file5))
                                if rowdata5: self.shift2swap5.setText(rowdata5[0])
                                else: 
                                      file5d = path.join(dates.strftime("%b-%y"),"Original_Roster",str((date5 - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                      rowdata5d = opencsv(location= path.join(db_location,file5d))
                                      if rowdata5d: self.shift2swap5.setText(rowdata5d[17])
                        except: self.shift2swap5.clear()


      
              except: 
                self.lobswap2.clear()
                self.agentnameswap2.clear()
                self.TLswap2.clear()
                self.batchswap2.clear()
                self.shift2swap1.clear()
                self.shift2swap2.clear()
                self.shift2swap3.clear()
                self.shift2swap4.clear()
                self.shift2swap5.clear()


    def showsubmitadherence2(self):    
          self.freezeapp()
          self.infobar.showMessage("")
          self.lobadherence.clear()


          if len(self.loginidadhere.text())>4:


             try:
                dates = self.dateadhere.date().toPyDate()
                login = self.loginidadhere.text().replace('\n', '').strip()


                file = path.join(dates.strftime("%b-%y"),"Original_Roster",str((dates - datetime(1899, 12, 30).date()).days) + "_" + login + ".linux")
                rowdata = opencsv(location= path.join(db_location,file))
                 
                if rowdata[7] in userlob:

                        self.lobadherence.setText(rowdata[7])

                        



             except: self.lobadherence.clear()       


             




    def showsubmitadherence(self):    
          self.freezeapp()
          self.infobar.showMessage("")
          self.lobadherence.clear()


          if len(self.loginidadhere.text())>4:


             try:
                dates = self.dateadhere.date().toPyDate()
                login = self.loginidadhere.text().replace('\n', '').strip()


                file = path.join(dates.strftime("%b-%y"),"Original_Roster",str((dates - datetime(1899, 12, 30).date()).days) + "_" + login + ".linux")
                rowdata = opencsv(location= path.join(db_location,file))
                 
                if rowdata[7] in userlob:

                        self.lobadherence.setText(rowdata[7])
                        



             except: self.lobadherence.clear()       



    def submitadherence(self):
        self.freezeapp()
        self.infobar.showMessage("")

        try: variancee = (datetime.today().date() - self.dateadhere.date().toPyDate()).days
        except: variancee = 0


        if (self.lobswap1.text() == lob1proccess or self.lobswap1.text()== lob2proccess or self.lobswap1.text()== lob3proccess or self.lobswap1.text()== lob4proccess) and (usertitle== "OP/TR" or  usertitle== "Other") and (variancee > resttktprocess):
                 notify(message=f"😒Request exceeded deadline, will be Rejected",popup=True,statusbar=True)
              

        elif (usertitle== "WF" or  usertitle== "Admin") or ((Applyprocess != "Rejected" or variancee <= resttktprocess) and (usertitle== "OP/TR" or  usertitle== "Other") or resttktprocess == -1):


                try: checkpending = checkpendingticket(datecase=self.dateadhere.date().toPyDate(),loginid=self.loginidadhere.text().replace("\n","").strip())
                except: checkpending = False

                if not checkpending and self.lobadherence.text() !='' and self.considertype.currentIndex() > -1:
                        time=datetime.now()
                        try: oldshifts = opencsv(path.join(db_location,self.dateadhere.date().toPyDate().strftime("%b-%y"),"Updated_Roster",str((self.dateadhere.date().toPyDate() - datetime(1899, 12, 30).date()).days) + "_" + self.loginidadhere.text().replace('\n', '').strip() + ".linux"))[0]
                        except: oldshifts = opencsv(path.join(db_location,self.dateadhere.date().toPyDate().strftime("%b-%y"),"Original_Roster",str((self.dateadhere.date().toPyDate() - datetime(1899, 12, 30).date()).days) + "_" + self.loginidadhere.text().replace('\n', '').strip() + ".linux"))[17]



                        if self.considertype.currentText() != "Aux Break": newshift1= self.durationadhere.time().toPyTime().strftime("%H:%M")
                        else: newshift1= self.durationadhere.time().toPyTime().strftime("%H:%M") + " TO "  + self.durationadhereto.time().toPyTime().strftime("%H:%M")      

                        if usertitle== "Admin" or usertitle== "WF":
                              approval_wfm_time = time.strftime("%d-%m-%Y %H:%M:%S.%f")
                              approval_wfm_by = citrix
                              resolution="Done"
                              commentadherence= "Mahmoud Linux"
                              

                        else:       
                              approval_wfm_time = "-"
                              approval_wfm_by = "-"
                              resolution="Pending"
                              commentadherence = "Mahmoud Linux"


                        writetkt(path.join(db_location,self.dateadhere.date().toPyDate().strftime("%b-%y"),"Tickets"),
                        dateofcase=str(self.dateadhere.date().toPyDate().strftime("%d-%m-%Y")).replace(":","#").replace("-","@").replace(".","_").replace(" ","!"),
                        tkttype="new",
                        requestby=citrix,
                        requestime=str(time.strftime("%d-%m-%Y %H:%M:%S.%f")).replace(":","#").replace("-","@").replace(".","_").replace(" ","!"),
                        Category=str(6),
                        item = self.considertype.currentText().strip(),
                        Q=self.lobadherence.text(),
                        ACD1=self.loginidadhere.text().replace('\n', '').strip(),
                        oldshift1= str(oldshifts).replace(":","#").replace("-","@").replace(".","_").replace(" ","!"),
                        newshift1=str(newshift1).replace(":","#").replace("-","@").replace(".","_").replace(" ","!"),
                        approvewfmtime=str(approval_wfm_time).replace(":","#").replace("-","@").replace(".","_").replace(" ","!"),
                        approvewfmby=approval_wfm_by,
                        comment=str(commentadherence) or "-",
                        resolution=resolution
                        )
        
                        notify(message="🎈🎉✨Request Created Successfully",popup=True)

                

               

                elif checkpending:             
                        notify(message="😒There's Already Pending tickets for same login in the same day , please ask WF to take action on it then create current one",popup=True)

                elif self.lobadherence.text() =='' or self.considertype.currentIndex()== -1:
                        notify(message="😡Not Allowed Request , kindly fill All required inputs",popup=True)
        
                else: notify(message="😡Not Allowed Request , kindly fill All required inputs",popup=True)

        else: notify(message=f"😊Request exceeded deadline, will be {Applyprocess}",popup=True)
        
              
    def showsubmitabsent2(self):
        
        self.freezeapp()
        self.infobar.showMessage("")
        self.lobabs.clear()

    

        if len(self.loginabsent.text())>4:


             try:
                dates = self.dayabsent.date().toPyDate()
                login = self.loginabsent.text().replace("\n", '').strip()


                file = path.join(dates.strftime("%b-%y"),"Original_Roster",str((dates - datetime(1899, 12, 30).date()).days) + "_" + login + ".linux")
                rowdata = opencsv(location= path.join(db_location,file))
                 
                if rowdata[7] in userlob:


                        self.lobabs.setText(rowdata[7])
                        



             except: self.lobabs.clear()


    def showsubmitabsent(self):
        
        self.freezeapp()
        self.infobar.showMessage("")
        self.lobabs.clear()

    

        if len(self.loginabsent.text())>4:


             try:
                dates = self.dayabsent.date().toPyDate()
                login = self.loginabsent.text().replace('\n', '').strip()


                file = path.join(dates.strftime("%b-%y"),"Original_Roster",str((dates - datetime(1899, 12, 30).date()).days) + "_" + login + ".linux")
                rowdata = opencsv(location= path.join(db_location,file))
                 
                if rowdata[7] in userlob:


                        self.lobabs.setText(rowdata[7])
                        



             except: self.lobabs.clear()


    def submitabsent(self):
        

        self.freezeapp()
        self.infobar.showMessage("")
        try: variancee = (datetime.today().date() - self.dayabsent.date().toPyDate()).days
        except: variancee = 0


        if (self.lobswap1.text() == lob1proccess or self.lobswap1.text()== lob2proccess or self.lobswap1.text()== lob3proccess or self.lobswap1.text()== lob4proccess) and (usertitle== "OP/TR" or  usertitle== "Other") and (variancee > resttktprocess):
                notify(message=f"😡Request exceeded deadline, will be Rejected",popup=True)
              

        elif (usertitle== "WF" or  usertitle== "Admin") or ((Applyprocess != "Rejected" or variancee <= resttktprocess) and (usertitle== "OP/TR" or  usertitle== "Other") or resttktprocess == -1):

                try: checkpending = checkpendingticket(datecase=self.dayabsent.date().toPyDate(), loginid=self.loginabsent.text().replace('\n', '').strip())
                except: checkpending = False

                if not checkpending and self.lobabs.text() !='' and self.absentype.currentIndex() > -1:
                        time=datetime.now()

                        try: oldshifts = opencsv(path.join(db_location,self.dayabsent.date().toPyDate().strftime("%b-%y"),"Updated_Roster",str((self.dayabsent.date().toPyDate() - datetime(1899, 12, 30).date()).days) + "_" + self.loginabsent.text().replace('\n', '').strip() + ".linux"))[0]
                        except: oldshifts = opencsv(path.join(db_location,self.dayabsent.date().toPyDate().strftime("%b-%y"),"Original_Roster",str((self.dayabsent.date().toPyDate() - datetime(1899, 12, 30).date()).days) + "_" + self.loginabsent.text().replace('\n', '').strip() + ".linux"))[17]

                        if usertitle== "Admin" or usertitle== "WF":
                              approval_wfm_time = time.strftime("%d-%m-%Y %H:%M:%S.%f")
                              approval_wfm_by = citrix
                              resolution= "Done"  
                              commentabsS= "Mahmoud Linux"

                        else:       
                              approval_wfm_time= "-"
                              approval_wfm_by= "-"
                              resolution= "Pending"
                              commentabsS= "Mahmoud Linux"


                        writetkt(
                        path.join(db_location,self.dayabsent.date().toPyDate().strftime("%b-%y"),"Tickets"),
                        dateofcase=str(self.dayabsent.date().toPyDate().strftime("%d-%m-%Y")).replace(":","#").replace("-","@").replace(".","_").replace(" ","!"),
                        tkttype="new",
                        requestby=citrix,
                        requestime=str(time.strftime("%d-%m-%Y %H:%M:%S.%f")).replace(":","#").replace("-","@").replace(".","_").replace(" ","!"),
                        Category=str(5),
                        item = str(5),
                        Q=self.lobabs.text(),
                        ACD1=self.loginabsent.text().replace('\n', '').strip(),
                        oldshift1= str(oldshifts).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                        newshift1=self.absentype.currentText().replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                        approvewfmtime=str(approval_wfm_time).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                        approvewfmby=approval_wfm_by,
                        comment=str(commentabsS) or "-",
                        resolution=resolution
                        )      
                        
        
                        notify(message="✨🎉🎈Request Created Successfully",popup=True)

        
                elif checkpending:
                      notify(message="😡There's Already Pending tickets for same login in the same day , please ask WF to take action on it then create current one",popup=True)

                elif self.lobabs.text() =='' or self.absentype.currentIndex()== -1:
                      notify(message="😡Not Allowed Request , kindly fill All required inputs",popup=True)
        
                else: notify(message="😡Not Allowed Request , kindly fill All required inputs",popup=True)

        else: notify(message=f"😡Request exceeded deadline, will be {Applyprocess}",popup=True)

    def showsubmitloe2(self):
        self.freezeapp()
        self.infobar.showMessage("")
        self.lobloe.clear()


        if len(self.loginloe.text())>4:


             try:
                dates = self.dayloe.date().toPyDate()
                login = self.loginloe.text().replace('\n', '').strip()


                file = path.join(dates.strftime("%b-%y"),"Original_Roster",str((dates - datetime(1899, 12, 30).date()).days) + "_" + login + ".linux")
                rowdata = opencsv(location= path.join(db_location,file))
                 
                if rowdata[7] in userlob:
                        self.lobloe.setText(rowdata[7])
                        



             except: self.lobloe.clear()
        

    def showsubmitloe(self):
        self.freezeapp()
        self.infobar.showMessage("")
        self.lobloe.clear()


        if len(self.loginloe.text())>4:


             try:
                dates = self.dayloe.date().toPyDate()
                login = self.loginloe.text().replace('\n', '').strip()


                file = path.join(dates.strftime("%b-%y"),"Original_Roster",str((dates - datetime(1899, 12, 30).date()).days) + "_" + login + ".linux")
                rowdata = opencsv(location= path.join(db_location,file))
                 
                if rowdata[7] in userlob:
                        self.lobloe.setText(rowdata[7])
                        



             except: self.lobloe.clear()



    def submitloe2(self):
        self.freezeapp()
        self.infobar.showMessage("")

        try: variancee = (datetime.today().date() - self.dayloe.date().toPyDate()).days
        except: variancee = 0


        if (self.lobswap1.text() == lob1proccess or self.lobswap1.text()== lob2proccess or self.lobswap1.text()== lob3proccess or self.lobswap1.text()== lob4proccess) and (usertitle== "OP/TR" or  usertitle== "Other") and (variancee > resttktprocess):
                notify(message=f"😡Request exceeded deadline, will be Rejected",popup=True)
              

        elif (usertitle== "WF" or  usertitle== "Admin") or ((Applyprocess != "Rejected" or variancee <= resttktprocess) and (usertitle== "OP/TR" or  usertitle== "Other") or resttktprocess == -1):



                try: checkpending = checkpendingticket(datecase=self.dayloe.date().toPyDate(), loginid=self.loginloe.text().replace('\n', '').strip())
                except: checkpending = False

                if not checkpending and self.lobloe.text() !='' and self.loetime.currentIndex() > -1:
                        time=datetime.now()
                        try: oldshifts = opencsv(path.join(db_location,self.dayloe.date().toPyDate().strftime("%b-%y"),"Updated_Roster",str((self.dayloe.date().toPyDate() - datetime(1899, 12, 30).date()).days) + "_" + self.loginloe.text().replace('\n', '').strip() + ".linux"))[0]
                        except: oldshifts = opencsv(path.join(db_location,self.dayloe.date().toPyDate().strftime("%b-%y"),"Original_Roster",str((self.dayloe.date().toPyDate() - datetime(1899, 12, 30).date()).days) + "_" + self.loginloe.text().replace('\n', '').strip() + ".linux"))[17]

                        if usertitle== "Admin" or usertitle== "WF":
                              approval_wfm_time = time.strftime("%d-%m-%Y %H:%M:%S.%f")
                              approval_wfm_by = citrix
                              resolution= "Done"  
                              commentloe= "Mahmoud Linux"

                        else:       
                              approval_wfm_time= "-"
                              approval_wfm_by= "-"
                              resolution= "Pending"
                              commentloe= "Mahmoud Linux"

                        writetkt(
                        path.join(db_location,self.dayloe.date().toPyDate().strftime("%b-%y"),"Tickets"),
                        dateofcase=str(self.dayloe.date().toPyDate().strftime("%d-%m-%Y")).replace(":","#").replace("-","@").replace(".","_").replace(" ","!"),
                        tkttype="new",
                        requestby=citrix,
                        requestime=str(time.strftime("%d-%m-%Y %H:%M:%S.%f")).replace(":","#").replace("-","@").replace(".","_").replace(" ","!"),
                        Category=str(4),
                        item = str(4),
                        Q=self.lobloe.text(),
                        ACD1=self.loginloe.text().replace('\n', '').strip(),
                        oldshift1= str(oldshifts).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                        newshift1=self.loetime.currentText().replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                        approvewfmtime=str(approval_wfm_time).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                        approvewfmby=approval_wfm_by,
                        comment=str(commentloe) or "-",
                        resolution=resolution
                        )


        
                        notify(message="🎈🎉✨Request Created Successfully",popup=True)

                elif checkpending:
                      notify(message="😡There's Already Pending tickets for same login in the same day , please ask WF to take action on it then create current one",popup=True)


                elif self.lobloe.text() =='' or self.loetime.currentIndex()== -1:        
                      notify(message="😡Not Allowed Request , kindly fill All required inputs",popup=True)
        
                else: notify(message="😡Not Allowed Request , kindly fill All required inputs",popup=True)

        else: notify(message=f"😊Request exceeded deadline, will be {Applyprocess}",popup=True)



    def submitswapmoveshift(self):
        self.freezeapp()
        self.infobar.showMessage("")
        try: variancee = (datetime.today().date() - self.dayloe_2.date().toPyDate()).days
        except: variancee = 0


        if (self.lobswap1.text() == lob1proccess or self.lobswap1.text()== lob2proccess or self.lobswap1.text()== lob3proccess or self.lobswap1.text()== lob4proccess) and (usertitle== "OP/TR" or  usertitle== "Other") and (variancee > resttktprocess):
                notify(message=f"😡Request exceeded deadline, will be Rejected",popup=True)
              

        elif (usertitle== "WF" or  usertitle== "Admin") or ((Applyprocess != "Rejected" or variancee <= resttktprocess) and (usertitle== "OP/TR" or  usertitle== "Other") or resttktprocess == -1):


                
                try: checkpending1 = checkpendingticket(datecase=self.dayloe_2.date().toPyDate(), loginid=self.login1swap.text().replace('\n', '').strip())
                except: checkpending1 = False

                if self.request.currentText()== "Swap Shift":
                        try: checkpending2 = checkpendingticket(datecase=self.dayloe_2.date().toPyDate(), loginid=self.login2swap.text().replace('\n', '').strip())
                        except: checkpending2 = False


                elif self.request.currentText()== "Move/Cancel Shift" and self.comboBox.currentText() == "OFF":
                        try: oldshiftss1 = opencsv(path.join(db_location,self.dayloe_2.date().toPyDate().strftime("%b-%y"),"Updated_Roster",str((self.dayloe_2.date().toPyDate() - datetime(1899, 12, 30).date()).days) + "_" + self.login1swap.text().replace('\n', '').strip() + ".linux"))[0]
                        except: oldshiftss1 = opencsv(path.join(db_location,self.dayloe_2.date().toPyDate().strftime("%b-%y"),"Original_Roster",str((self.dayloe_2.date().toPyDate() - datetime(1899, 12, 30).date()).days) + "_" + self.login1swap.text().replace('\n', '').strip() + ".linux"))[17]

                        oldshifts1 = oldshiftss1



                        try: oldshiftss2 = opencsv(path.join(db_location,self.dayloe_3.date().toPyDate().strftime("%b-%y"),"Updated_Roster",str((self.dayloe_3.date().toPyDate() - datetime(1899, 12, 30).date()).days) + "_" + self.login1swap.text().replace('\n', '').strip() + ".linux"))[0]
                        except: oldshiftss2 = opencsv(path.join(db_location,self.dayloe_3.date().toPyDate().strftime("%b-%y"),"Original_Roster",str((self.dayloe_3.date().toPyDate() - datetime(1899, 12, 30).date()).days) + "_" + self.login1swap.text().replace('\n', '').strip() + ".linux"))[17]

                        oldshifts2 = oldshiftss2

                        try: checkpending2 = checkpendingticket(datecase=self.dayloe_3.date().toPyDate(), loginid=self.login1swap.text().replace('\n', '').strip())
                        except: checkpending2 = False  
        

        
#swap
                     
                if self.request.currentText()== "Swap Shift" and  not (
                        self.shift1swap1.text()== "" or self.shift1swap1.text() is None or self.shift1swap1.text()[:4] == "Cer-" or self.shift1swap1.text() == "Before Live" or self.shift1swap1.text()[:6] == "Fixed-"  or self.shift1swap1.text() == "NO" or self.shift1swap1.text() == "No Data"
                        or self.shift2swap1.text()== "" or self.shift2swap1.text() is  None or self.shift2swap1.text()[:4] == "Cer-" or self.shift2swap1.text() == "Before Live" or self.shift2swap1.text()[:6] == "Fixed-" or self.shift2swap1.text() == "NO" or self.shift2swap1.text() == "No Data"
                        or self.lobswap1.text() != self.lobswap2.text() or self.login1swap.text().replace('\n', '').strip() == self.login2swap.text().replace('\n', '').strip() or self.shift1swap1.text() == self.shift2swap1.text()
                        ) and not checkpending1 and not checkpending2:
                        
                        time=datetime.now()




                        try: oldshiftss1 = opencsv(path.join(db_location,self.dayloe_2.date().toPyDate().strftime("%b-%y"),"Updated_Roster",str((self.dayloe_2.date().toPyDate() - datetime(1899, 12, 30).date()).days) + "_" + self.login1swap.text().replace('\n', '').strip() + ".linux"))[0]
                        except: oldshiftss1 = opencsv(path.join(db_location,self.dayloe_2.date().toPyDate().strftime("%b-%y"),"Original_Roster",str((self.dayloe_2.date().toPyDate() - datetime(1899, 12, 30).date()).days) + "_" + self.login1swap.text().replace('\n', '').strip() + ".linux"))[17]

                        oldshifts1 = oldshiftss1

                        try: oldshiftss2 = opencsv(path.join(db_location,self.dayloe_2.date().toPyDate().strftime("%b-%y"),"Updated_Roster",str((self.dayloe_2.date().toPyDate() - datetime(1899, 12, 30).date()).days) + "_" + self.login2swap.text().replace('\n', '').strip() + ".linux"))[0]
                        except: oldshiftss2 = opencsv(path.join(db_location,self.dayloe_2.date().toPyDate().strftime("%b-%y"),"Original_Roster",str((self.dayloe_2.date().toPyDate() - datetime(1899, 12, 30).date()).days) + "_" + self.login2swap.text().replace('\n', '').strip() + ".linux"))[17]

                        oldshifts2 = oldshiftss2



                        if usertitle== "Admin" or usertitle== "WF":
                               wfuser = citrix
                               wfdate = time.strftime("%d-%m-%Y %H:%M:%S.%f")
                               commentsch = "Mahmoud Linux"
                        else: 
                               wfuser = "-"
                               wfdate = "-"
                               commentsch = "Mahmoud Linux"



                        writetkt(
                                path.join(db_location,self.dayloe_2.date().toPyDate().strftime("%b-%y"),"Tickets"),
                                dateofcase=str(self.dayloe_2.date().toPyDate().strftime("%d-%m-%Y")).replace(":","#").replace("-","@").replace(".","_").replace(" ","!"),
                                tkttype="new",
                                requestby=citrix,
                                requestime=str(time.strftime("%d-%m-%Y %H:%M:%S.%f")).replace(":","#").replace("-","@").replace(".","_").replace(" ","!"),
                                Category=str(0),
                                item = str(0),
                                Q=self.lobswap1.text(),
                                ACD1=self.login1swap.text().replace('\n', '').strip(),
                                oldshift1= str(oldshifts1).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                                newshift1=str(oldshifts2).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                                ACD2= self.login2swap.text().replace('\n', '').strip(),
                                oldshift2=str(oldshifts2).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                                newshift2=str(oldshifts1).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                                approvewfmtime=str(wfdate).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                                approvewfmby=wfuser,
                                comment=str(commentsch).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip() or "-",
                                resolution="Done"
                        )

                        writeshift(
                                location= path.join(db_location,self.dayloe_2.date().toPyDate().strftime("%b-%y")),
                                filename = str((self.dayloe_2.date().toPyDate() - datetime(1899, 12, 30).date()).days) + "_" + self.login1swap.text().replace('\n', '').strip(),
                                Shift= str(oldshifts2).replace("#",":").replace("@","-").replace("_",".").replace("!"," ").strip()
                                        )

                        writeshift(
                                location= path.join(db_location,self.dayloe_2.date().toPyDate().strftime("%b-%y")),
                                filename = str((self.dayloe_2.date().toPyDate() - datetime(1899, 12, 30).date()).days) + "_" + self.login2swap.text().replace('\n', '').strip(),
                                Shift= str(oldshifts1).replace("#",":").replace("@","-").replace("_",".").replace("!"," ").strip()
                        )




                        self.shift1swap1.setText(oldshifts2); self.shift2swap1.setText(oldshifts1)
                        
                        
                        notify(message=f"✨🎉🎈Request Created Successfully",popup=True)

        
                


#Move Shift

                elif self.request.currentText()== "Move/Cancel Shift" and not (self.comboBox.currentText() == "OFF" or str(self.shift1swap1.text())== "" or self.shift1swap1.text() is None or self.shift1swap1.text()== None or str(self.shift1swap1.text())[:4] == "Cer-" or str(self.shift1swap1.text()) == "Before Live" or str(self.shift1swap1.text())[:6] == "Fixed-" or self.comboBox.currentIndex()== -1 or str(self.shift1swap1.text())== "No" or str(self.shift1swap1.text())== "NO" or str(self.shift1swap1.text())== "No Data") and not checkpending1:
                        time=datetime.now()
                        try: oldshifts1 = opencsv(path.join(db_location,self.dayloe_2.date().toPyDate().strftime("%b-%y"),"Updated_Roster",str((self.dayloe_2.date().toPyDate() - datetime(1899, 12, 30).date()).days) + "_" + self.login1swap.text().replace('\n', '').strip() + ".linux"))[0]
                        except: oldshifts1 = opencsv(path.join(db_location,self.dayloe_2.date().toPyDate().strftime("%b-%y"),"Original_Roster",str((self.dayloe_2.date().toPyDate() - datetime(1899, 12, 30).date()).days) + "_" + self.login1swap.text().replace('\n', '').strip() + ".linux"))[17]
                        
                        if usertitle== "Admin" or usertitle== "WF":
                              finalaction = "Done" 
                              wfuser = citrix
                              wfdate = time.strftime("%d-%m-%Y %H:%M:%S.%f")
                              commentsch = "Mahmoud Linux"
                        else: 
                              finalaction= "Pending"
                              wfuser = "-"
                              wfdate = "-"
                              commentsch = "Mahmoud Linux"




                        writetkt(
                                path.join(db_location,self.dayloe_2.date().toPyDate().strftime("%b-%y"),"Tickets"),
                                dateofcase=str(self.dayloe_2.date().toPyDate().strftime("%d-%m-%Y")).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                                tkttype="new",
                                requestby=citrix,
                                requestime=str(time.strftime("%d-%m-%Y %H:%M:%S.%f")).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                                Category=str(1),
                                item = str(1),
                                Q=self.lobswap1.text(),
                                ACD1=self.login1swap.text().replace('\n', '').strip(),
                                oldshift1= str(oldshifts1).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                                newshift1=self.comboBox.currentText().replace("\n","").replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                                approvewfmtime=str(wfdate).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                                approvewfmby=wfuser,
                                comment=str(commentsch).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip() or "-",
                                resolution=finalaction
                        )



                        if finalaction == "Done":
                                writeshift(
                                        location= path.join(db_location,self.dayloe_2.date().toPyDate().strftime("%b-%y")),
                                        filename = str((self.dayloe_2.date().toPyDate() - datetime(1899, 12, 30).date()).days) + "_" + self.login1swap.text().replace('\n', '').strip(),
                                        Shift= self.comboBox.currentText().replace("\n","").strip()
                                                )
                                self.shift1swap1.setText(self.comboBox.currentText())

                        

                        notify(message=f"✨🎉🎈Request Created Successfully and Waiting WF to Approve/Reject",popup=True)


                 
#Move OFF

                elif self.request.currentText()== "Move/Cancel Shift" and self.comboBox.currentText() == "OFF" and self.dayloe_2.date().toPyDate().strftime("%b-%y") == self.dayloe_3.date().toPyDate().strftime("%b-%y") and oldshifts1 != oldshifts2 and (oldshifts1== "OFF" or oldshifts2== "OFF") and not (
                        self.shift1swap1.text()== "" or self.shift1swap1.text() is None or self.shift1swap1.text()[:4] == "Cer-" or self.shift1swap1.text() == "Before Live" or self.shift1swap1.text()[:6] == "Fixed-"  or self.shift1swap1.text() == "NO" or self.shift1swap1.text() == "No Data"
                        or self.shift2swap1.text()== "" or self.shift2swap1.text() is  None or self.shift2swap1.text()[:4] == "Cer-" or self.shift2swap1.text() == "Before Live" or self.shift2swap1.text()[:6] == "Fixed-" or self.shift2swap1.text() == "NO" or self.shift2swap1.text() == "No Data"
                        or self.shift1swap1.text() == self.shift2swap1.text()) and not checkpending1 and not checkpending2:
                        
                        time=datetime.now()
                        
                        
                        if usertitle== "Admin" or usertitle== "WF":
                              finalaction = "Done" 
                              wfuser = citrix
                              wfdate = time.strftime("%d-%m-%Y %H:%M:%S.%f")
                              commentsch = "Mahmoud Linux"
                        else: 
                              finalaction= "Pending"
                              wfuser = "-"
                              wfdate = "-"
                              commentsch = "Mahmoud Linux"

                                

                        try: 
                                writetkt(
                                        path.join(db_location,self.dayloe_2.date().toPyDate().strftime("%b-%y"),"Tickets"),
                                        dateofcase=str(self.dayloe_2.date().toPyDate().strftime("%d-%m-%Y")).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                                        tkttype="new",
                                        requestby=citrix,
                                        requestime=str(time.strftime("%d-%m-%Y %H:%M:%S.%f")).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                                        Category=str(2),
                                        item = str(2),
                                        Q=self.lobswap1.text(),
                                        ACD1=self.login1swap.text().replace('\n', '').strip(),
                                        oldshift1= str(oldshifts1).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                                        newshift1=oldshifts2.replace("\n","").replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                                        approvewfmtime=str(wfdate).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                                        approvewfmby=wfuser,
                                        comment=str(commentsch).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip() or "-",
                                        resolution=finalaction
                                )

                                writetkt(
                                        path.join(db_location,self.dayloe_3.date().toPyDate().strftime("%b-%y"),"Tickets"),
                                        dateofcase=str(self.dayloe_3.date().toPyDate().strftime("%d-%m-%Y")).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                                        tkttype="new",
                                        requestby=citrix,
                                        requestime=str(time.strftime("%d-%m-%Y %H:%M:%S.%f")).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                                        Category=str(2),
                                        item = str(2),
                                        Q=self.lobswap1.text(),
                                        ACD1=self.login1swap.text().replace('\n', '').strip(),
                                        oldshift1= str(oldshifts2).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                                        newshift1=oldshifts1.replace("\n","").replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                                        approvewfmtime=str(wfdate).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                                        approvewfmby=wfuser,
                                        comment=str(commentsch).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip() or "-",
                                        resolution=finalaction
                                )



                                if finalaction == "Done":

                                        writeshift(
                                                location= path.join(db_location,self.dayloe_2.date().toPyDate().strftime("%b-%y")),
                                                filename = str((self.dayloe_2.date().toPyDate() - datetime(1899, 12, 30).date()).days) + "_" + self.login1swap.text().replace('\n', '').strip(),
                                                Shift= oldshifts2.replace("\n","").replace("#",":").replace("@","-").replace("_",".").replace("!"," ").strip()
                                                        )

                                        writeshift(
                                                location= path.join(db_location,self.dayloe_3.date().toPyDate().strftime("%b-%y")),
                                                filename = str((self.dayloe_3.date().toPyDate() - datetime(1899, 12, 30).date()).days) + "_" + self.login1swap.text().replace('\n', '').strip(),
                                                Shift= oldshifts1.replace("\n","").replace("#",":").replace("@","-").replace("_",".").replace("!"," ").strip()
                                                        )
                                        
                                        self.shift1swap1.setText(oldshifts2.replace("\n",""))
                                        self.shift2swap1.setText(oldshifts1.replace("\n",""))


                                        self.login1shift()
                                        

                                        notify(message=f"🎉✨🎈Request Created Successfully and Waiting WF to Approve/Reject",popup=True)

                
                        

                                notify(message=f"🎈✨🎉Request Created Successfully and Waiting WF to Approve/Reject",popup=True)
                        except Exception as e: notify(message="😡Not Allowed Request",popup=True)      

                else: notify(message="😡Not Allowed Request",popup=True)      

        else: notify(message=f"😡Request exceeded deadline, will be {Applyprocess}",popup=True)




    def updateshifts(self):
         self.freezeapp()
         self.infobar.showMessage("")
         clipboard = QtWidgets.QApplication.clipboard()

         if self.clearbtn.isChecked():
              self.tableWidget.clear()
              try: self.tableWidget.removeColumn(3)
              except: pass
              self.tableWidget.setHorizontalHeaderItem(0, QtWidgets.QTableWidgetItem("Date"))
              self.tableWidget.setHorizontalHeaderItem(1, QtWidgets.QTableWidgetItem("Login ID"))
              self.tableWidget.setHorizontalHeaderItem(2, QtWidgets.QTableWidgetItem("New Shift"))
              notify(message="👌Whole Table Removed",popup=True)
              

         if self.copybtn.isChecked():
            table_text = ""

                    #get headers
            headers = []
            for col in range(self.tableWidget.columnCount()):
                header_item = self.tableWidget.horizontalHeaderItem(col)
                if header_item is not None:
                        headers.append(header_item.text().strip())
                else:
                        headers.append('')

    # Join headers with tab separation and add newline
            table_text += "\t".join(headers) + "\n"    


            # Iterate over rows and columns to collect data
            for row in range(self.tableWidget.rowCount()):
                if row != 0:  table_text += "\n"
                else: pass
                for col in range(self.tableWidget.columnCount()):
                    item = self.tableWidget.item(row, col)
                    if item is not None:
                        table_text += item.text().strip() + "\t"  # Remove commas from cell text
                    else: table_text += ""    

            clipboard.setText(table_text)
            self.tableWidget.selectAll()
            notify(message="👌Whole Table Copied",popup=True)


         if self.pastebtn.isChecked():
              self.tableWidget.clear()
              try: self.tableWidget.removeColumn(3)
              except: pass
              self.tableWidget.setHorizontalHeaderItem(0, QtWidgets.QTableWidgetItem("Date"))
              self.tableWidget.setHorizontalHeaderItem(1, QtWidgets.QTableWidgetItem("Login ID"))
              self.tableWidget.setHorizontalHeaderItem(2, QtWidgets.QTableWidgetItem("New Shift"))
              data = clipboard.text()
              rows = data.split('\n')
              for i, row in enumerate(rows):
                cols = row.split('\t')
                for j, text in enumerate(cols):
                        item = QtWidgets.QTableWidgetItem(text)
                        self.tableWidget.setItem(i, j, item)
              notify(message="👌Whole Table Paste",popup=True)


         if self.updatebtn.isChecked():
              try: 
                    notify(message="👏Working,Please Wait........",popup=False)
                    self.tableWidget.removeColumn(3)
                    self.tableWidget.setColumnCount(4)
                    self.tableWidget.setHorizontalHeaderItem(3, QtWidgets.QTableWidgetItem("Status"))
              except: pass


              allowedshift =["OFF", "Annual", "Comp", "P.sick", "Training Support", "Operation Support", "Floor Support", "SME", "Loan", "Marriage", "Maternity", "Paternity", "Support", "HR Support", "WF support", "Transfer", "Training Shadowing","23:30", "23:00", "22:30", "22:00", "21:30", "21:00", "20:30", "20:00", "19:30", "19:00", "18:30", "18:00", "17:30", "17:00", "16:30", "16:00", "15:30", "15:00", "14:30", "14:00", "13:30", "13:00", "12:30", "12:00", "11:30", "11:00", "10:30", "10:00", "0:00", "0:30", "1:00", "1:30", "2:00", "2:30", "3:00", "3:30", "4:00", "4:30", "5:00", "5:30", "6:00", "6:30", "7:00", "7:30", "8:00", "8:30", "9:00", "9:30", "00:00", "00:30", "01:00", "01:30", "02:00", "02:30", "03:00", "03:30", "04:00", "04:30", "05:00", "05:30", "06:00", "06:30", "07:00", "07:30", "08:00", "08:30", "09:00", "09:30","Military"]
              finalresolution= "Done"


              for everyrow in range(self.tableWidget.rowCount()):
                   item1 = self.tableWidget.item(everyrow, 0)
                   item2 = self.tableWidget.item(everyrow, 1)
                   item3 = self.tableWidget.item(everyrow, 2)


                   if (item1 and  item2 and item3):


                        try: 

                                datecorrect = item1.text().lower().strip().replace("-","/").replace("_","/").replace(",","/").replace("'","/").replace("~","/").replace("@","/").replace("#","/").replace(" ","/").replace("Jan","1").replace("Feb","2").replace("Mar","3").replace("Apr","4").replace("May","5").replace("Jun","6").replace("Jul","7").replace("Aug","8").replace("Sep","9").replace("Oct","10").replace("Nov","11").replace("Dec","12").replace("jan","1").replace("feb","2").replace("mar","3").replace("apr","4").replace("may","5").replace("jun","6").replace("jul","7").replace("aug","8").replace("sep","9").replace("oct","10").replace("nov","11").replace("dec","12").split("/")
                        

                                if len(datecorrect)== 3: datte = datetime(year=int(datecorrect[2]),month = int(datecorrect[1]) , day = int(datecorrect[0])).date()
                                elif len(datecorrect)== 2: datte = datetime(year=datetime.now().year,month = int(datecorrect[1]) , day = int(datecorrect[0])).date()
                                else: pass

                                loginscorrect= item2.text().replace("-","").replace("_","").replace(",","").replace("'","").replace("~","").replace("@","").replace("#","").strip()

                        
                                shiftscorrect= item3.text().replace("-"," ").replace("/"," ").replace(","," ").replace("\n"," ").replace("\t"," ").replace(" ","!").replace(".","_").replace("-","@").replace(":","#").strip()
                                

                      

                                try: checkpending = checkpendingticket(datecase=datte, loginid=loginscorrect)
                                except: checkpending = False

                                if (usertitle== "WF" and item3.text().strip() in allowedshift) or  (usertitle == "Admin") and not checkpending:
                                        time=datetime.now()

                                        try: oldshifts = opencsv(path.join(db_location,datte.strftime("%b-%y"),"Updated_Roster",str((datte - datetime(1899, 12, 30).date()).days) + "_" + loginscorrect + ".linux"))[0]
                                        except: oldshifts = opencsv(path.join(db_location,datte.strftime("%b-%y"),"Original_Roster",str((datte - datetime(1899, 12, 30).date()).days) + "_" + loginscorrect + ".linux"))[17]


                                        lobs = opencsv(path.join(db_location,datte.strftime("%b-%y"),"Original_Roster",str((datte - datetime(1899, 12, 30).date()).days) + "_" + loginscorrect + ".linux"))[7]
                                        commentshiftupdateshift = "Linux"
                             
                              #writetkt


                                        writetkt(
                                                path.join(db_location,datte.strftime("%b-%y"),"Tickets"),
                                                dateofcase=str(datte.strftime("%d-%m-%Y")).replace(":","#").replace("-","@").replace(".","_").replace(" ","!"),
                                                tkttype="new",
                                                requestby=citrix,
                                                requestime=str(time.strftime("%d-%m-%Y %H:%M:%S.%f")).replace(":","#").replace("-","@").replace(".","_").replace(" ","!"),
                                                Category=str(3),
                                                item = str(3),
                                                Q=lobs,
                                                ACD1=str(loginscorrect).replace("\n","").strip(),
                                                oldshift1= str(oldshifts).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                                                newshift1=str(shiftscorrect),
                                                approvewfmtime=str(time.strftime("%d-%m-%Y %H:%M:%S.%f")).replace(":","#").replace("-","@").replace(".","_").replace(" ","!").strip(),
                                                approvewfmby=citrix,
                                                comment=str(commentshiftupdateshift),
                                                resolution=finalresolution
                                                )
                              #writetkt


                                        writeshift(
                                              location= path.join(db_location,datte.strftime("%b-%y")),
                                              filename = str((datte - datetime(1899, 12, 30).date()).days) + "_" + loginscorrect.replace("\n","").strip(),
                                              Shift= item3.text().replace("\n"," ").replace("\t"," ").replace(",","-").strip()
                                        )


                                        self.tableWidget.setItem(everyrow, 3,QtWidgets.QTableWidgetItem("Done"))   
                                        notify(message="🎉✨🎈Process Finished , please check comment for every login",popup=False)
                                else: 
                                      self.tableWidget.setItem(everyrow, 3,QtWidgets.QTableWidgetItem("Error: login not exist/pending ticket/no shift allow"))        
                                      notify(message="✨🎉👏Process Finished , please check comment for every login",popup=False)
                                      

                        except: 
                              self.tableWidget.setItem(everyrow, 3,QtWidgets.QTableWidgetItem("Error: login not exist/pending ticket/no shift allow"))     
                              notify(message="🎉✨🎈Process Finished , please check comment for every login",popup=False)

                        
                   elif not item1 or  not item2 or not item3: pass




     
                
    def requesttypechange(self):
         self.freezeapp()
         self.infobar.showMessage("")
         if self.request.currentText() == "Move/Cancel Shift": self.dayloe_2.setVisible(False); self.comboBox.setVisible(False); self.label_4.setVisible(False); self.label_6.setVisible(False); self.label_11.setVisible(False); self.label_12.setVisible(False); self.label_13.setVisible(False);self.login1swap.setVisible(False); self.agentnameswap1.setVisible(False); self.TLswap1.setVisible(False); self.batchswap1.setVisible(False); self.lobswap1.setVisible(False);self.date1swap1.setVisible(False); self.date1swap2.setVisible(False); self.date1swap3.setVisible(False); self.date1swap5.setVisible(False); self.date1swap4.setVisible(False); self.shift1swap1.setVisible(False); self.shift1swap2.setVisible(False); self.shift3swap1.setVisible(False); self.shift5swap1.setVisible(False); self.shift4swap1.setVisible(False); self.login2swap.setVisible(False); self.lobswap2.setVisible(False); self.agentnameswap2.setVisible(False); self.TLswap2.setVisible(False); self.batchswap2.setVisible(False); self.label_40.setVisible(False); self.label_41.setVisible(False); self.label_39.setVisible(False); self.label_25.setVisible(False); self.date2swap1.setVisible(False); self.date2swap2.setVisible(False); self.date2swap3.setVisible(False); self.date2swap4.setVisible(False); self.date2swap5.setVisible(False);  self.shift2swap1.setVisible(False); self.shift2swap2.setVisible(False); self.shift2swap3.setVisible(False); self.shift2swap4.setVisible(False); self.shift2swap5.setVisible(False); self.dayloe_2.setVisible(True); self.comboBox.setVisible(True); self.label_4.setVisible(True); self.label_6.setVisible(True); self.label_11.setVisible(True); self.label_12.setVisible(True); self.label_13.setVisible(True);self.login1swap.setVisible(True); self.agentnameswap1.setVisible(True); self.TLswap1.setVisible(True); self.batchswap1.setVisible(True); self.lobswap1.setVisible(True);self.date1swap1.setVisible(True); self.date1swap2.setVisible(True); self.date1swap3.setVisible(True); self.date1swap5.setVisible(True); self.date1swap4.setVisible(True); self.shift1swap1.setVisible(True); self.shift1swap2.setVisible(True); self.shift3swap1.setVisible(True); self.shift5swap1.setVisible(True); self.shift4swap1.setVisible(True); self.comboBox.setVisible(True)
         elif self.request.currentText() == "Swap Shift": self.dayloe_2.setVisible(True); self.comboBox.setVisible(False); self.label_4.setVisible(True); self.label_6.setVisible(True); self.label_11.setVisible(True); self.label_12.setVisible(True); self.label_13.setVisible(True);self.login1swap.setVisible(True); self.agentnameswap1.setVisible(True); self.TLswap1.setVisible(True); self.batchswap1.setVisible(True); self.lobswap1.setVisible(True);self.date1swap1.setVisible(True); self.date1swap2.setVisible(True); self.date1swap3.setVisible(True); self.date1swap5.setVisible(True); self.date1swap4.setVisible(True); self.shift1swap1.setVisible(True); self.shift1swap2.setVisible(True); self.shift3swap1.setVisible(True); self.shift5swap1.setVisible(True); self.shift4swap1.setVisible(True); self.login2swap.setVisible(True); self.lobswap2.setVisible(True); self.agentnameswap2.setVisible(True); self.TLswap2.setVisible(True); self.batchswap2.setVisible(True); self.label_40.setVisible(True); self.label_41.setVisible(True); self.label_39.setVisible(True); self.label_25.setVisible(True); self.date2swap1.setVisible(True); self.date2swap2.setVisible(True); self.date2swap3.setVisible(True); self.date2swap4.setVisible(True); self.date2swap5.setVisible(True); self.shift2swap1.setVisible(True); self.shift2swap2.setVisible(True); self.shift2swap3.setVisible(True); self.shift2swap4.setVisible(True); self.shift2swap5.setVisible(True);self.movedoff.setVisible(False);self.dayloe_3.setVisible(False)
         else: self.dayloe_2.setVisible(False); self.comboBox.setVisible(False); self.label_4.setVisible(False); self.label_6.setVisible(False); self.label_11.setVisible(False); self.label_12.setVisible(False); self.label_13.setVisible(False);self.login1swap.setVisible(False); self.agentnameswap1.setVisible(False); self.TLswap1.setVisible(False); self.batchswap1.setVisible(False); self.lobswap1.setVisible(False);self.date1swap1.setVisible(False); self.date1swap2.setVisible(False); self.date1swap3.setVisible(False); self.date1swap5.setVisible(False); self.date1swap4.setVisible(False); self.shift1swap1.setVisible(False); self.shift1swap2.setVisible(False); self.shift3swap1.setVisible(False); self.shift5swap1.setVisible(False); self.shift4swap1.setVisible(False); self.login2swap.setVisible(False); self.lobswap2.setVisible(False); self.agentnameswap2.setVisible(False); self.TLswap2.setVisible(False); self.batchswap2.setVisible(False); self.label_40.setVisible(False); self.label_41.setVisible(False); self.label_39.setVisible(False); self.label_25.setVisible(False); self.date2swap1.setVisible(False); self.date2swap2.setVisible(False); self.date2swap3.setVisible(False); self.date2swap4.setVisible(False); self.date2swap5.setVisible(False); self.shift2swap1.setVisible(False); self.shift2swap2.setVisible(False); self.shift2swap3.setVisible(False); self.shift2swap4.setVisible(False); self.shift2swap5.setVisible(False);self.movedoff.setVisible(False);self.dayloe_3.setVisible(False)


         

     
    def datechange(self):
        self.freezeapp()
        self.infobar.showMessage("")
        try: 
                self.date1swap1.setText(self.dayloe_2.dateTime().addDays(0).toString('ddd dd-MMM-yy')); self.date1swap2.setText(self.dayloe_2.dateTime().addDays(1).toString('ddd dd-MMM-yy')); self.date1swap3.setText(self.dayloe_2.dateTime().addDays(2).toString('ddd dd-MMM-yy')); self.date1swap4.setText(self.dayloe_2.dateTime().addDays(3).toString('ddd dd-MMM-yy')); self.date1swap5.setText(self.dayloe_2.dateTime().addDays(4).toString('ddd dd-MMM-yy')); self.date2swap1.setText(self.dayloe_2.dateTime().addDays(0).toString('ddd dd-MMM-yy')); self.date2swap2.setText(self.dayloe_2.dateTime().addDays(1).toString('ddd dd-MMM-yy')); self.date2swap3.setText(self.dayloe_2.dateTime().addDays(2).toString('ddd dd-MMM-yy')); self.date2swap4.setText(self.dayloe_2.dateTime().addDays(3).toString('ddd dd-MMM-yy')); self.date2swap5.setText(self.dayloe_2.dateTime().addDays(4).toString('ddd dd-MMM-yy'))                
        except: notify(message="🤷‍♀️🤦‍♂️Login ID Or chosen Date note created yet",popup=True)
        
    def requestchange(self):
          self.freezeapp()
          self.infobar.showMessage("")
          self.date2swap1.setText(self.dayloe_2.dateTime().addDays(0).toString('ddd dd-MMM-yy'))

         

          


    def attendbtn(self):  
        self.freezeapp()
        self.infobar.showMessage("")
        try: 
                self.settings.setCurrentIndex(4); self.listmonthabsent.setCurrentIndex(-1); self.leavesbox.setCurrentIndex(-1)
                self.listmonthabsent.setVisible(False)

        except Exception: pass



    def settingbtn(self):  self.freezeapp(); self.settings.setCurrentIndex(5)


    def approvetkt(self):
        self.freezeapp()
        self.infobar.showMessage("")
        try: 
              for tktnums in range(self.tktrownum.count()):
                rownum= int(self.tktrownum.item(tktnums).text())
                if self.tableWidget_2.selectionModel().isRowSelected(rownum, QtCore.QModelIndex()):
                      if self.tableWidget_2.model().data(self.tableWidget_2.model().index(rownum,1)) != "Schedule":


                            try: 
                                snold= self.tableWidget_2.model().data(self.tableWidget_2.model().index(rownum,16))
                                tkttype= self.tableWidget_2.model().data(self.tableWidget_2.model().index(rownum,15))
                                approvedtime= str(datetime.now().strftime("%d-%m-%Y %H:%M:%S.%f")).replace(":","#").replace("-","@").replace(".","_").replace(" ","!")
                                oldpath = path.join(db_location,self.dateEdit.text(),"Tickets",tkttype,snold)

                                snsemi = str(snold).split(",")
                                snsemi[12] = approvedtime
                                snsemi[13] = citrix
                                snsemi[14] = self.tableWidget_2.model().data(self.tableWidget_2.model().index(rownum,14)) + "WF-" + self.commenthistory.text().replace("/","").replace(",","").replace("\n","").replace("\t","").replace("@","").strip() if self.commenthistory.text() != "" else self.tableWidget_2.model().data(self.tableWidget_2.model().index(rownum,14))
                                snnew = ",".join(snsemi)


                                newpath = path.join(db_location,self.dateEdit.text(),"Tickets","Done",snnew)
                                move(oldpath,newpath)
                            except: pass

                      elif self.tableWidget_2.model().data(self.tableWidget_2.model().index(rownum,1)) == "Schedule" and self.tableWidget_2.model().data(self.tableWidget_2.model().index(rownum,15)) == "Rejected":
                            notify(message="🤷‍♂️Scheduled Tickets can't proceed here , kindly create another one with reverted request",popup=True)

                      elif self.tableWidget_2.model().data(self.tableWidget_2.model().index(rownum,2)) == "Move OFF" or self.tableWidget_2.model().data(self.tableWidget_2.model().index(rownum,2)) == "Move Shift":
                            
                            try: # write tkt
                                snold= self.tableWidget_2.model().data(self.tableWidget_2.model().index(rownum,16))
                                tkttype= self.tableWidget_2.model().data(self.tableWidget_2.model().index(rownum,15))
                                approvedtime= str(datetime.now().strftime("%d-%m-%Y %H:%M:%S.%f")).replace(":","#").replace("-","@").replace(".","_").replace(" ","!")
                                oldpath = path.join(db_location,self.dateEdit.text(),"Tickets",tkttype,snold)

                                snsemi = str(snold).split(",")
                                snsemi[12] = approvedtime
                                snsemi[13] = citrix
                                snsemi[14] = self.tableWidget_2.model().data(self.tableWidget_2.model().index(rownum,14)) + "WF-" + self.commenthistory.text().replace("/","").replace(",","").replace("\n","").replace("\t","").replace("@","").strip() if self.commenthistory.text() != "" else self.tableWidget_2.model().data(self.tableWidget_2.model().index(rownum,14))
                                snnew = ",".join(snsemi)



                                newpath = path.join(db_location,self.dateEdit.text(),"Tickets","Done",snnew)
                                move(oldpath,newpath)
                            except: pass

                            try: # write shift
                                  datesemi = self.tableWidget_2.model().data(self.tableWidget_2.model().index(rownum,0))
                                  convertdate = datetime.strptime(datesemi, "%d-%m-%Y").date()
                                  dateserial = str((convertdate - datetime(1899, 12, 30).date()).days)
                                  loginid1 = self.tableWidget_2.model().data(self.tableWidget_2.model().index(rownum,6))
                                  newshift1 = self.tableWidget_2.model().data(self.tableWidget_2.model().index(rownum,8)).replace("\n","").replace("\t","").strip()
                                  filename1= dateserial + "_" + loginid1 + ".linux"

                                  with open(file=path.join(db_location,convertdate.strftime("%b-%y"),"Updated_Roster",filename1),mode="w",) as first:
                                        first.write(newshift1)
                            except: pass
                        

                self.refreshtkts()
                self.commenthistory.clear()
                notify(message="🎈✨🎉All Selected Tickets were Approved",popup=True)
        
        except: notify(message="🤢😒There's Error,  kindly refer back to Leave Admin team (Mostafa Hassabo 01117001824 - Nourhan Ehab 01115009044 - Gehan Adel 01119001814)",popup=True)                       
                
                
    def rejecttkt(self):
        self.freezeapp()
        self.infobar.showMessage("")
        try: 
                for tktnums in range(self.tktrownum.count()):
                        rownum= int(self.tktrownum.item(tktnums).text())
                        if self.tableWidget_2.selectionModel().isRowSelected(rownum, QtCore.QModelIndex()):

                                if self.tableWidget_2.model().data(self.tableWidget_2.model().index(rownum,1)) == "Schedule" and self.tableWidget_2.model().data(self.tableWidget_2.model().index(rownum,15)) == "Done":
                                      notify(message="🤷‍♀️Scheduled Tickets can't proceed here , kindly create another one with reverted request",popup=True)
                                
                                else:
                                      try: 
                                        snold= self.tableWidget_2.model().data(self.tableWidget_2.model().index(rownum,16))
                                        tkttype= self.tableWidget_2.model().data(self.tableWidget_2.model().index(rownum,15))
                                        approvedtime= str(datetime.now().strftime("%d-%m-%Y %H:%M:%S.%f")).replace(":","#").replace("-","@").replace(".","_").replace(" ","!")
                                        oldpath = path.join(db_location,self.dateEdit.text(),"Tickets",tkttype,snold)

                                        snsemi = str(snold).split(",")
                                        snsemi[12] = approvedtime
                                        snsemi[13] = citrix
                                        snsemi[14] = self.tableWidget_2.model().data(self.tableWidget_2.model().index(rownum,14)) + "WF-" + self.commenthistory.text().replace("/","").replace(",","").replace("\n","").replace("\t","").replace("@","").strip() if self.commenthistory.text() != "" else self.tableWidget_2.model().data(self.tableWidget_2.model().index(rownum,14))
                                        snnew = ",".join(snsemi)


                                        newpath = path.join(db_location,self.dateEdit.text(),"Tickets","Rejected",snnew)
                                        move(oldpath,newpath)
                                      except: pass
                
                self.refreshtkts()
                self.commenthistory.clear()
                notify(message="😒All Selected Tickets were Rejected",popup=True)
        
        except: notify(message="🤢😒There's Error, , kindly refer back to Leave Admin team (Mostafa Hassabo 01117001824 - Nourhan Ehab 01115009044 - Gehan Adel 01119001814)",popup=True)
                                      






    def auxbreak(self):
          if self.considertype.currentText()== "Aux Break": self.toadherence.setVisible(True); self.durationadhereto.setVisible(True)
          else: self.toadherence.setVisible(False); self.durationadhereto.setVisible(False)


    def copytkts(self):
        self.freezeapp()
        clipboardtkt = QtWidgets.QApplication.clipboard()
        tkt_text = ""

    # Access the model from QTableView
        model = self.tableWidget_2.model()
        if not model:
                notify(message="🤢No data to copy", popup=True)
                return None

    # Get headers
        headers = []
        for col in range(model.columnCount()):
                header_data = model.headerData(col, QtCore.Qt.Orientation.Horizontal, QtCore.Qt.ItemDataRole.DisplayRole)
                headers.append(header_data.strip() if header_data else "")

    # Join headers with tab separation and add newline
        tkt_text += "\t".join(headers) + "\n"

    # Iterate over rows and columns to collect data
        for row in range(model.rowCount()):
                row_data = []
                for col in range(model.columnCount()):
                        item_data = model.data(model.index(row, col), QtCore.Qt.ItemDataRole.DisplayRole)
                        row_data.append(item_data.strip() if item_data else "")
                tkt_text += "\t".join(row_data) + "\n"

    # Copy to clipboard
        clipboardtkt.setText(tkt_text)
        self.tableWidget_2.selectAll()  # Highlights all rows and columns (optional)
        notify(message="🎉✨🎈Whole Tickets Copied", popup=True)


    def generatesch(self): # get roster
        self.freezeapp()
        self.infobar.showMessage("")
        ui.infobar.clearMessage()

        try: 
                
                selectedlobs = self.listlobsch.selectedItems()
                lobselected = [lobq.text() for lobq in selectedlobs]



# Schedule Type (Planner Schedule) checked & # Schedule view (New Style) checked
                if self.newstylesch.isChecked() and self.newstylesch_2.isChecked(): 
                   columns_head_roster_needed = ["Date","Premises","Segment","PT User","ACD ID","Name","G","Queue","Language","Batch","Citrix UID","Date of Join","Certified Date","Go Live Date","Team Leader","Supervisor","Manager","Shift","HC","Staff ID","Operation Date"]
                   if self.MTDview.isChecked(): rosterfull = opendb(path.join(db_location,self.schdate.currentText(),"RosterFull.linux"),"ACD ID").filter(pl.col("Queue").is_in(lobselected)).select(columns_head_roster_needed).collect().sort("Queue",multithreaded=True)
                   elif self.DAYview.isChecked(): rosterfull= opendb(path.join(db_location,self.dayrosters.date().toPyDate().strftime("%b-%y"),"RosterFull.linux"),"ACD ID").filter((pl.col("Queue").is_in(lobselected)) & (pl.col("Date")== self.dayrosters.date().toPyDate().strftime("%d/%m/%Y"))).select(columns_head_roster_needed).collect().sort("Queue",multithreaded=True)
                   elif self.WEEKview.isChecked(): 
                        DAYS = [self.dayrosters.date().toPyDate().strftime("%d/%m/%Y"),self.dayrosters.date().addDays(1).toPyDate().strftime("%d/%m/%Y"),self.dayrosters.date().addDays(2).toPyDate().strftime("%d/%m/%Y"),self.dayrosters.date().addDays(3).toPyDate().strftime("%d/%m/%Y"),self.dayrosters.date().addDays(4).toPyDate().strftime("%d/%m/%Y"),self.dayrosters.date().addDays(5).toPyDate().strftime("%d/%m/%Y"),self.dayrosters.date().addDays(6).toPyDate().strftime("%d/%m/%Y")]

                        if self.dayrosters.date().toPyDate().strftime("%b") != self.dayrosters.date().addDays(6).toPyDate().strftime("%b"):
                                oldmonth = opendb(path.join(db_location,self.dayrosters.date().toPyDate().strftime("%b-%y"),"RosterFull.linux"),"ACD ID").filter((pl.col("Queue").is_in(lobselected)) & (pl.col("Date").is_in(DAYS))).select(columns_head_roster_needed).collect().sort("Queue",multithreaded=True)
                                try: nextmonth = opendb(path.join(db_location,self.dayrosters.date().addDays(6).toPyDate().strftime("%b-%y"),"RosterFull.linux"),"ACD ID").filter((pl.col("Queue").is_in(lobselected)) & (pl.col("Date").is_in(DAYS))).select(columns_head_roster_needed).collect().sort("Queue",multithreaded=True)
                                except: pass

                                if not nextmonth.is_empty(): rosterfull = oldmonth.extend(nextmonth)
                                else: rosterfull = oldmonth
                        else: rosterfull= opendb(path.join(db_location,self.dayrosters.date().toPyDate().strftime("%b-%y"),"RosterFull.linux"),"ACD ID").filter((pl.col("Queue").is_in(lobselected)) & (pl.col("Date").is_in(DAYS))).select(columns_head_roster_needed).collect().sort("Queue",multithreaded=True)
                                        


                   savedpath = locationsch + "/Roster " +  datetime.now().strftime("%d%m%y-%H%M%S") + '.csv'
                   rosterfull.write_csv(file=savedpath,include_header=True)

      
# Schedule Type (Planner Schedule) checked and  Schedule view (old Style) checked
                elif self.oldstylesch.isChecked() and self.newstylesch_2.isChecked():
                     columns_head_roster_needed = ["Premises","Segment","PT User","ACD ID","Name","G","Queue","Language","Batch","Citrix UID","Date of Join","Certified Date","Go Live Date","Team Leader","Supervisor","Manager","HC","Staff ID","Operation Date"]

                     if self.MTDview.isChecked(): rosterfull1 = opendb(path.join(db_location,self.schdate.currentText(),"RosterFull.linux"),"ACD ID").filter(pl.col("Queue").is_in(lobselected)).collect()
                     elif self.DAYview.isChecked(): rosterfull1= opendb(path.join(db_location,self.dayrosters.date().toPyDate().strftime("%b-%y"),"RosterFull.linux"),"ACD ID").filter((pl.col("Queue").is_in(lobselected)) & (pl.col("Date")== self.dayrosters.date().toPyDate().strftime("%d/%m/%Y")))#.sort("Queue",multithreaded=True).collect()
                     elif self.WEEKview.isChecked(): 
                        DAYS = [self.dayrosters.date().toPyDate().strftime("%d/%m/%Y"),self.dayrosters.date().addDays(1).toPyDate().strftime("%d/%m/%Y"),self.dayrosters.date().addDays(2).toPyDate().strftime("%d/%m/%Y"),self.dayrosters.date().addDays(3).toPyDate().strftime("%d/%m/%Y"),self.dayrosters.date().addDays(4).toPyDate().strftime("%d/%m/%Y"),self.dayrosters.date().addDays(5).toPyDate().strftime("%d/%m/%Y"),self.dayrosters.date().addDays(6).toPyDate().strftime("%d/%m/%Y")]

                        if self.dayrosters.date().toPyDate().strftime("%b") != self.dayrosters.date().addDays(6).toPyDate().strftime("%b"):
                                oldmonth = opendb(path.join(db_location,self.dayrosters.date().toPyDate().strftime("%b-%y"),"RosterFull.linux"),"ACD ID").filter((pl.col("Queue").is_in(lobselected)) & (pl.col("Date").is_in(DAYS))).collect()#.sort("Queue",multithreaded=True)
                                try: nextmonth = opendb(path.join(db_location,self.dayrosters.date().addDays(6).toPyDate().strftime("%b-%y"),"RosterFull.linux"),"ACD ID").filter((pl.col("Queue").is_in(lobselected)) & (pl.col("Date").is_in(DAYS))).collect()#.sort("Queue",multithreaded=True)
                                except: pass

                                if not nextmonth.is_empty(): rosterfull1 = oldmonth.extend(nextmonth)
                                else: rosterfull1 = oldmonth
                        else: rosterfull1= opendb(path.join(db_location,self.dayrosters.date().toPyDate().strftime("%b-%y"),"RosterFull.linux"),"ACD ID").filter((pl.col("Queue").is_in(lobselected)) & (pl.col("Date").is_in(DAYS))).collect()#.sort("Queue",multithreaded=True)

                     rosterfulldetails = rosterfull1.select(columns_head_roster_needed).reverse().unique(subset="ACD ID")
                     rosteragentshifts = rosterfull1.select(["Date","ACD ID","Shift"]).pivot(values="Shift",index="ACD ID",on="Date",aggregate_function=None)
                     rosterfull = rosterfulldetails.join(other=rosteragentshifts,on="ACD ID",how="left").fill_null("NO").sort("Queue",multithreaded=True)
                     rosterfinalfull = rosterfull.select(pl.exclude(["HC","Staff ID","Operation Date"]),"HC","Staff ID","Operation Date")
                     savedpath = locationsch + "/Roster " +  datetime.now().strftime("%d%m%y-%H%M%S") + '.csv'
                     rosterfinalfull.write_csv(file=savedpath,include_header=True)


# Schedule Type (Updated Schedule) checked & # Schedule view (New Style) checked
                elif self.newstylesch.isChecked() and self.oldstylesch_2.isChecked():
                        columns_head_roster_needed = ["Date","Premises","Segment","PT User","ACD ID","Name","G","Queue","Language","Batch","Citrix UID","Date of Join","Certified Date","Go Live Date","Team Leader","Supervisor","Manager","Shift Update","HC","Staff ID","Operation Date"]
                        columns_head_roster_needed1 = ["Date","Premises","Segment","PT User","ACD ID","Name","G","Queue","Language","Batch","Citrix UID","Date of Join","Certified Date","Go Live Date","Team Leader","Supervisor","Manager","Shift","HC","Staff ID","Operation Date","Serial"]

                        if self.MTDview.isChecked(): datte = self.schdate.currentText(); rosterfull = opendb(path.join(db_location,self.schdate.currentText(),"RosterFull.linux"),"ACD ID").filter(pl.col("Queue").is_in(lobselected)).select(columns_head_roster_needed1).sort("Queue",multithreaded=True)

                        elif self.DAYview.isChecked(): datte = self.dayrosters.date().toPyDate().strftime("%b-%y"); rosterfull= opendb(path.join(db_location,self.dayrosters.date().toPyDate().strftime("%b-%y"),"RosterFull.linux"),"ACD ID").filter((pl.col("Queue").is_in(lobselected)) & (pl.col("Date")== self.dayrosters.date().toPyDate().strftime("%d/%m/%Y"))).select(columns_head_roster_needed1).sort("Queue",multithreaded=True)

                        elif self.WEEKview.isChecked(): 
                                datte = self.dayrosters.date().toPyDate().strftime("%b-%y")
                                DAYS = [self.dayrosters.date().toPyDate().strftime("%d/%m/%Y"),self.dayrosters.date().addDays(1).toPyDate().strftime("%d/%m/%Y"),self.dayrosters.date().addDays(2).toPyDate().strftime("%d/%m/%Y"),self.dayrosters.date().addDays(3).toPyDate().strftime("%d/%m/%Y"),self.dayrosters.date().addDays(4).toPyDate().strftime("%d/%m/%Y"),self.dayrosters.date().addDays(5).toPyDate().strftime("%d/%m/%Y"),self.dayrosters.date().addDays(6).toPyDate().strftime("%d/%m/%Y")]
                                if self.dayrosters.date().toPyDate().strftime("%b") != self.dayrosters.date().addDays(6).toPyDate().strftime("%b"):
                                        oldmonth = opendb(path.join(db_location,self.dayrosters.date().toPyDate().strftime("%b-%y"),"RosterFull.linux"),"ACD ID").filter((pl.col("Queue").is_in(lobselected)) & (pl.col("Date").is_in(DAYS))).select(columns_head_roster_needed1).sort("Queue",multithreaded=True)
                                        try: nextmonth = opendb(path.join(db_location,self.dayrosters.date().addDays(6).toPyDate().strftime("%b-%y"),"RosterFull.linux"),"ACD ID").filter((pl.col("Queue").is_in(lobselected)) & (pl.col("Date").is_in(DAYS))).select(columns_head_roster_needed1).sort("Queue",multithreaded=True)
                                        except: pass

                                        if not nextmonth.limit(1).collect().is_empty(): rosterfull = oldmonth.collect().extend(nextmonth.collect()).lazy()
                                        else: rosterfull = oldmonth
                                else: 
                                        rosterfull= opendb(path.join(db_location,self.dayrosters.date().toPyDate().strftime("%b-%y"),"RosterFull.linux"),"ACD ID").filter((pl.col("Queue").is_in(lobselected)) & (pl.col("Date").is_in(DAYS))).select(columns_head_roster_needed1).sort("Queue",multithreaded=True)




                        #rosteroriginal = opendb(path.join(db_location,self.schdate.currentText(),"RosterFull.linux"),"ACD ID").filter(pl.col("Queue").is_in(lobselected))
                        #escaped = escape(path.join(db_location,datte,"Updated_Roster","")) # help issue in path with polars


                        try:    
                                #files = [f for f in rosterfull.select(db_location + datte + "\\" + "Updated_Roster\\" + pl.col("Serial") +".linux").collect().to_series().to_list() if path.exists(f)]
                                #files = [everyfile.path for everyfile in scandir(path.join(db_location,datte,"Updated_Roster")) if everyfile.name.endswith(".linux")]
                                files = [everyfile.path for everyfile in scandir(path.join(db_location, datte, "Updated_Roster")) if everyfile.name.endswith(".linux")]
                                
                                try:
                                        if self.WEEKview.isChecked() and not nextmonth.limit(1).collect().is_empty():
                                                #files2 = [everyfile.path for everyfile in scandir(path.join(db_location,self.dayrosters.date().addDays(6).toPyDate().strftime("%b-%y"),"Updated_Roster")) if everyfile.name.endswith(".linux")]
                                                files2 = [everyfile.path for everyfile in scandir(path.join(db_location,self.dayrosters.date().addDays(6).toPyDate().strftime("%b-%y"),"Updated_Roster")) if everyfile.name.endswith(".linux")]
                                                files.extend(files2)

                                        else: pass
                                except: pass

                                loadticketsemi = pl.scan_csv(files,ignore_errors=True,low_memory=False,has_header=False,include_file_paths="ticketname").with_columns(pl.col("ticketname").str.replace(r"^.*[\/\\]", "").str.replace(".linux", "",literal=True).str.strip_chars())
                                tkts= loadticketsemi.with_columns(pl.col("ticketname").str.replace(".linux","",literal=True).str.strip_chars()).rename({"column_1":"Shiftt"})
                                initailsch = rosterfull.join(other=tkts,how='left',right_on="ticketname",left_on="Serial")
                                initailsch= initailsch.with_columns(
                                        pl.when(pl.col("Shiftt").is_null())
                                        .then(pl.col("Shift"))
                                        .otherwise(pl.col("Shiftt"))
                                        .alias("Shift Update")
                                                                    )
                                rosterfull1 = initailsch.select(columns_head_roster_needed).rename({"Shift Update":"Shift"}).collect().fill_null("NO").sort("Queue",multithreaded=True)
                                
                        
                        except: 
                              
                              rosterfull1 = rosterfull.select(columns_head_roster_needed1).collect().fill_null("NO").sort("Queue",multithreaded=True)
                        
                        

                        savedpath = locationsch + "/Roster " +  datetime.now().strftime("%d%m%y-%H%M%S") + '.csv'
                        rosterfull1.write_csv(file=savedpath,include_header=True)                                    
                        
                        




#Schedule view (old Style) checked and  Schedule Type (Updated Schedule)

                elif self.oldstylesch_2.isChecked() and self.oldstylesch.isChecked():
                        columns_head_roster_needed = ["Date","Premises","Segment","PT User","ACD ID","Name","G","Queue","Language","Batch","Citrix UID","Date of Join","Certified Date","Go Live Date","Team Leader","Supervisor","Manager","Shift Update","HC","Staff ID","Operation Date"]
                        columns_head_roster_needed1 = ["Date","Premises","Segment","PT User","ACD ID","Name","G","Queue","Language","Batch","Citrix UID","Date of Join","Certified Date","Go Live Date","Team Leader","Supervisor","Manager","Shift","HC","Staff ID","Operation Date","Serial"]
                        columns_head_roster_needed2 = ["Premises","Segment","PT User","ACD ID","Name","G","Queue","Language","Batch","Citrix UID","Date of Join","Certified Date","Go Live Date","Team Leader","Supervisor","Manager","HC","Staff ID","Operation Date"]

                        if self.MTDview.isChecked(): datte = self.schdate.currentText(); rosterfullfinal = opendb(path.join(db_location,self.schdate.currentText(),"RosterFull.linux"),"ACD ID").filter(pl.col("Queue").is_in(lobselected))#.sort("Queue",multithreaded=True)

                        elif self.DAYview.isChecked(): datte = self.dayrosters.date().toPyDate().strftime("%b-%y"); rosterfullfinal= opendb(path.join(db_location,self.dayrosters.date().toPyDate().strftime("%b-%y"),"RosterFull.linux"),"ACD ID").filter((pl.col("Queue").is_in(lobselected)) & (pl.col("Date")== self.dayrosters.date().toPyDate().strftime("%d/%m/%Y"))).select(columns_head_roster_needed1)#.sort("Queue",multithreaded=True)

                        elif self.WEEKview.isChecked(): 
                                datte = self.dayrosters.date().toPyDate().strftime("%b-%y")
                                DAYS = [self.dayrosters.date().toPyDate().strftime("%d/%m/%Y"),self.dayrosters.date().addDays(1).toPyDate().strftime("%d/%m/%Y"),self.dayrosters.date().addDays(2).toPyDate().strftime("%d/%m/%Y"),self.dayrosters.date().addDays(3).toPyDate().strftime("%d/%m/%Y"),self.dayrosters.date().addDays(4).toPyDate().strftime("%d/%m/%Y"),self.dayrosters.date().addDays(5).toPyDate().strftime("%d/%m/%Y"),self.dayrosters.date().addDays(6).toPyDate().strftime("%d/%m/%Y")]
                                if self.dayrosters.date().toPyDate().strftime("%b") != self.dayrosters.date().addDays(6).toPyDate().strftime("%b"):
                                        oldmonth = opendb(path.join(db_location,self.dayrosters.date().toPyDate().strftime("%b-%y"),"RosterFull.linux"),"ACD ID").filter((pl.col("Queue").is_in(lobselected)) & (pl.col("Date").is_in(DAYS))).select(columns_head_roster_needed1).sort("Queue",multithreaded=True)
                                        try: nextmonth = opendb(path.join(db_location,self.dayrosters.date().addDays(6).toPyDate().strftime("%b-%y"),"RosterFull.linux"),"ACD ID").filter((pl.col("Queue").is_in(lobselected)) & (pl.col("Date").is_in(DAYS))).select(columns_head_roster_needed1)#.sort("Queue",multithreaded=True)
                                        except: pass

                                        if not nextmonth.limit(1).collect().is_empty(): rosterfullfinal = oldmonth.collect().extend(nextmonth.collect()).lazy()
                                        else: rosterfullfinal = oldmonth
                                else: 
                                        rosterfullfinal= opendb(path.join(db_location,self.dayrosters.date().toPyDate().strftime("%b-%y"),"RosterFull.linux"),"ACD ID").filter((pl.col("Queue").is_in(lobselected)) & (pl.col("Date").is_in(DAYS))).select(columns_head_roster_needed1)#.sort("Queue",multithreaded=True)

                        


                        try:    
                                files = [everyfile.path for everyfile in scandir(path.join(db_location,datte,"Updated_Roster")) if everyfile.name.endswith(".linux")]
                                try:
                                        if self.WEEKview.isChecked() and not nextmonth.limit(1).collect().is_empty():
                                                files2 = [everyfile.path for everyfile in scandir(path.join(db_location,self.dayrosters.date().addDays(6).toPyDate().strftime("%b-%y"),"Updated_Roster")) if everyfile.name.endswith(".linux")]
                                                files.extend(files2)

                                        else: pass
                                except: pass

                                loadticketsemi = pl.scan_csv(files,ignore_errors=True,low_memory=False,has_header=False,include_file_paths="ticketname").with_columns(pl.col("ticketname").str.replace(r"^.*[\/\\]", "").str.replace(".linux", "",literal=True).str.strip_chars())
                                tkts= loadticketsemi.with_columns(pl.col("ticketname").str.replace(".linux","",literal=True).str.strip_chars()).rename({"column_1":"Shiftt"})
                                initailsch = rosterfullfinal.join(other=tkts,how='left',right_on="ticketname",left_on="Serial")
                                initailsch = initailsch.with_columns(
                                        pl.when(pl.col("Shiftt").is_null())
                                        .then(pl.col("Shift"))
                                        .otherwise(pl.col("Shiftt"))
                                        .alias("Shift Update")
                                                                    )
                                rosterfull1 = initailsch.select(columns_head_roster_needed).rename({"Shift Update":"Shift"}).collect()#.fill_null("NO").sort("Queue",multithreaded=True)
                                
                        
                        except: 
                              
                              rosterfull1 = rosterfullfinal.select(columns_head_roster_needed1).collect()#.fill_null("NO").sort("Queue",multithreaded=True)

                        rosterfulldetails = rosterfull1.select(columns_head_roster_needed2).reverse().unique(subset="ACD ID")
                        rosteragentshifts = rosterfull1.select(["Date","ACD ID","Shift"]).pivot(values="Shift",index="ACD ID",on="Date",aggregate_function=None)
                        rosterfullfinal = rosterfulldetails.join(other=rosteragentshifts,on="ACD ID",how="left").select(pl.exclude(["HC","Staff ID","Operation Date"]),"HC","Staff ID","Operation Date").fill_null("NO").sort("Queue",multithreaded=True)

                        savedpath = locationsch + "/Roster " +  datetime.now().strftime("%d%m%y-%H%M%S") + '.csv'
                        rosterfullfinal.write_csv(file=savedpath,include_header=True)
                        

                
                
                notify(message=f"🎈✨🎉Roster Generated Successfully and saved on {savedpath}",popup=True)

                startfile(filepath=savedpath,show_cmd=False)
        except: notify(message="🤢😒There's Error, kindly refer back to Leave Admin team (Mostafa Hassabo 01117001824 - Nourhan Ehab 01115009044 - Gehan Adel 01119001814)",popup=True)    


    def useraccess(self):
        ## Non User
        try:
                
                if userinfo.shape[0] <= 0 : 
                      notify(message="😢Sorry, You don't have access",popup=True); self.sch.setEnabled(False); self.requests.setEnabled(False); self.attendance.setEnabled(False); self.tab_3.setEnabled(False)
                        
         ## Regisrted User               
                else:  
                        if usertitle == "WF": self.tab_3.setEnabled(False)
                        elif usertitle == "Admin": self.tab_3.setEnabled(True);self.backupmonth.setCurrentIndex(-1)
                        elif usertitle == "OP/TR": self.updateshift.setEnabled(False); self.settingpage.setEnabled(False); self.newstylesch_2.setEnabled(False)
                        elif usertitle == "Other": self.updateshift.setEnabled(False); self.settingpage.setEnabled(False); self.newstylesch_2.setEnabled(False); self.absreason.setEnabled(False); self.leaveearly.setEnabled(False); self.tab_2.setEnabled(False);self.shifteditop.setEnabled(False);self.approvetickets.setVisible(False);self.Rejecttickets.setVisible(False)
                        else: notify(message="😢Sorry, You don't have access",popup=True); self.sch.setEnabled(False); self.requests.setEnabled(False); self.attendance.setEnabled(False); self.tab_3.setEnabled(False);self.updateshift.setEnabled(False); self.settingpage.setEnabled(False)


        except: notify(message="😢Sorry, You don't have access",popup=True); self.sch.setEnabled(False); self.requests.setEnabled(False); self.attendance.setEnabled(False); self.tab_3.setEnabled(False);self.updateshift.setEnabled(False); self.settingpage.setEnabled(False)


    def refreshtkts(self):
          self.freezeapp()
          self.infobar.showMessage("")
          
          if self.pendingrequest.isChecked(): tickettype="Pending"
          elif self.approvedrequest.isChecked(): tickettype="Done"
          else: tickettype="Rejected"
          get_tickets(datecase= self.dateEdit.text(),loginid=self.loginidhistory.text().replace("\n","").strip() ,tkttype=tickettype)
          self.tktrownum.clear()
          #self.tktrownum.update()


    


    def getrowtickets(self): #test now
                s = self.tableWidget_2.currentIndex().row()
                self.tktrownum.addItem(str(s))



    def moveoff2(self):
          self.freezeapp()
          self.infobar.showMessage("")
          if self.comboBox.currentText() == "OFF":
                self.date2swap1.clear();self.shift2swap1.clear()
                self.date2swap1.setVisible(True); self.shift2swap1.setVisible(True); self.dayloe_3.setVisible(True);self.movedoff.setVisible(True)
                self.date2swap1.setText(self.dayloe_3.date().toPyDate().strftime("%a %d-%b-%Y"))
                if len(self.login1swap.text())>4:
                      
                      try: 
                            dates = self.dayloe_3.date().toPyDate()
                            login1 = self.login1swap.text()
                            

                            try: 
                                file1 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((dates - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata1 = opencsv(location= path.join(db_location,file1))
                                if rowdata1: self.shift2swap1.setText(rowdata1[0])
                                else: 
                                      file = path.join(dates.strftime("%b-%y"),"Original_Roster",str((dates - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                      rowdata = opencsv(location= path.join(db_location,file))
                                      self.shift2swap1.setText(rowdata[18])
                            except: self.shift2swap1.clear()
                      except:pass



    def moveoff(self):
          self.freezeapp()
          self.infobar.showMessage("")
          if self.comboBox.currentText() == "OFF":
                self.date2swap1.clear();self.shift2swap1.clear()
                self.date2swap1.setVisible(True); self.shift2swap1.setVisible(True); self.dayloe_3.setVisible(True);self.movedoff.setVisible(True)
                self.date2swap1.setText(self.dayloe_3.date().toPyDate().strftime("%a %d-%b-%Y"))
                if len(self.login1swap.text())>4:
                      
                      try: 
                            dates = self.dayloe_3.date().toPyDate()
                            login1 = self.login1swap.text()
                            

                            try: 
                                file1 = path.join(dates.strftime("%b-%y"),"Updated_Roster",str((dates - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                rowdata1 = opencsv(location= path.join(db_location,file1))
                                if rowdata1: self.shift2swap1.setText(rowdata1[0])
                                else: 
                                      file = path.join(dates.strftime("%b-%y"),"Original_Roster",str((dates - datetime(1899, 12, 30).date()).days) + "_" + login1 + ".linux")
                                      rowdata = opencsv(location= path.join(db_location,file))
                                      self.shift2swap1.setText(rowdata[18])
                            except: self.shift2swap1.clear()
                      except:pass

    

          else: self.date2swap1.setVisible(False); self.shift2swap1.setVisible(False); self.dayloe_3.setVisible(False);self.movedoff.setVisible(False)      




def getuserinfo():
      location = path.join(db_location,'usersettings.linux')
      try:
           pass
      except Exception: pass


def opendb(location,colname=None):
    try: 
          if colname:
                data = pl.scan_csv(source=location,
                             has_header=True,
                             ignore_errors=True,
                             low_memory=False,
                             missing_utf8_is_empty_string=True,
                             schema_overrides={colname: pl.Utf8})
                

          else:      
                data = pl.scan_csv(source=location,
                             has_header=True,
                             ignore_errors=True,
                             low_memory=False,
                             missing_utf8_is_empty_string=True) 

          return data   
    except Exception: pass




def opencsv(location,type="one"):
      try: 
            if type=="one":
                with open(location, "r") as file: 
                      for line in file: return str(line).strip().split(sep=",")
            else:
                  grouplist= []     
                  with open(file=location,mode="r") as file:
                        for everyline in file.readlines():
                                grouplist.append(everyline.strip().replace("\n",""))
                        return grouplist

                                

        
      
      except:pass



def writetkt(
            location, # full path
            dateofcase:str,
            tkttype:str ="new",
            Category:str ="-",
            item:str = "-",
            Q:str ="-",
            requestime:str ="-",
            requestby:str = "-",
            ACD1:str ="-",
            oldshift1:str = "-",
            newshift1:str = "-",
            ACD2:str ="-",
            oldshift2:str = "-",
            newshift2:str = "-",
            approvewfmtime:str = "-",
            approvewfmby:str = "-",
            comment:str = "-",
            resolution:str = "Pending"
): 
        fullpath = path.join(location,resolution)
        if tkttype=="new":
                filename = dateofcase + "," + Category + "," + item + "," + Q + "," + requestime + "," + requestby + "," + ACD1 + "," + oldshift1 + "," + newshift1 + "," + ACD2 + "," + oldshift2 + "," + newshift2 + "," + approvewfmtime + "," + approvewfmby + "," + comment
                with open(file=path.join(fullpath,filename),mode="a") as tkt:
                        pass



def writeshift(location:str,filename:str,Shift:str):
      try:
            with open(file=path.join(location,"Updated_Roster",filename + ".linux"),mode="w") as file:
                  file.write(Shift.replace("\n","").strip())

      except: pass

      





def check_exist(filename):
    try: 
         return path.exists(filename)
    except Exception: pass



try:
        '0,1,2,3,4,5,6'
        requestnum = ["Swap Shift","Move Shift","Move OFF","Update Shift","LOE","Absent","Adherence"]
        userinfofull  = opendb(location=path.join(db_location,'usersettings.linux'))
        userinfo = userinfofull.filter(pl.col('Citrix ID')==citrix).collect()               #userinfofull.loc[userinfofull['Citrix ID']==citrix]
        usertitle = userinfo.select("Access")[0,0]
        userfullname = userinfo.select("Full Name")[0,0]
        if usertitle == "OP/TR": userlob = userinfo.select('LOBs')[:,0].to_list()
        elif usertitle == "Admin" or usertitle == "WF" or usertitle == "Other": 
              lobs = opendb(location=path.join(db_location,'rostersettings.linux')).collect()
              userlob= lobs[:,0].to_list()
        else: pass
except Exception: userinfo=[]; usertitle=[]; userlob=[]



try:
        processdata= opencsv(path.join(db_location,"processticket.linux"),type="many")
        Applyprocess= str(processdata[0].replace("apply=","").replace("\n",""))
        Absentprocess= int(processdata[1].replace("Absent=","").replace("\n",""))
        resttktprocess= int(processdata[2].replace("other=","").replace("\n",""))
        lob1proccess = str(processdata[3].replace("lob1=","").replace("\n",""))
        lob2proccess = str(processdata[4].replace("lob2=","").replace("\n",""))
        lob3proccess = str(processdata[5].replace("lob3=","").replace("\n",""))
        lob4proccess = str(processdata[6].replace("lob4=","").replace("\n",""))
except: pass


              
def notify(message=None, popup:bool=False, statusbar:bool=True, urgentbox:bool=False,timesec=10000):
        if urgentbox: 
            msg = QtWidgets.QMessageBox()
            msg.setText(message + "\n\nThis message will be closed automatically after 10 seconds.")
            msg.setWindowTitle("Mahmoud Linux: EGS AI Tool")

            if timesec == 0: msg.exec() 
            else: 
                  QtCore.QTimer.singleShot(timesec, msg.close)
                  msg.exec()
            
            
            
            

        if statusbar: 
                lstmsg = ui.infobar.showMessage(message)
                ui.infobar.addPermanentWidget(lstmsg)
                if ui.infobar.styleSheet() == '': ui.infobar.setStyleSheet("background-color: Black; color: White;")
                elif ui.infobar.styleSheet() == 'background-color: Black; color: White;': ui.infobar.setStyleSheet("background-color: Red; color: White;")
                else: ui.infobar.setStyleSheet('')
                
                


              
      

            



def checkpendingticket(datecase, loginid:str):

        try:  
                try: 
                        datte = str(datecase.strftime("%d@%m@%Y")).strip()#.replace_all("-","@").replace_all(" ","!").replace_all(":","#").replace_all(".","_")

                except: pass

                logiin= "," + loginid + ","
                dirr = path.join(db_location,datecase.strftime("%b-%y"),"Tickets","Pending")

                with scandir(path=dirr) as ticket:
                      for file in ticket:
                            if (datte + ",") in file.name and logiin in file.name:
                                return True

        except: return False    


def get_tickets(datecase, loginid:str=None, tkttype=None): 
#     ui.tableWidget_2.reset() ; ui.tableWidget_2.update(); ui.tktrownum.update(); ui.tktrownum.repaint()
      
      ui.tableWidget_2.setUpdatesEnabled(False)  
      ui.tktrownum.clear()

      header = ["Date","Category","Item","Q","Request Time","Request By","ACD 1","Old shift1","New shift1","ACD 2","Old shift2","New shift2","Approval WFM Time","Approval WFM By","Comment","Resolution","SN"]
      itemcol = []




      try:
        #files = [((everyfile.name + f",{tkttype}").split(",")) +  [everyfile.name] for everyfile in scandir(path.join(db_location,datecase,"Tickets",tkttype))]
        files = [split_data for everyfile in scandir(path.join(db_location, datecase, "Tickets", tkttype)) if (len(split_data := ((everyfile.name + f",{tkttype}").split(",") + [everyfile.name])) == len(header))]
        tktssemi = pl.DataFrame(data=files,schema=header,strict=False,orient="row")
        itemcol = tktssemi.with_columns([
                      pl.col("Date").str.replace_all("@","-",literal=True).str.replace_all("!"," ",literal=True).str.replace_all("#",":",literal=True).str.replace_all("_",".",literal=True).alias("Date"),
                      pl.col("Request Time").str.replace_all("@","-",literal=True).str.replace_all("!"," ",literal=True).str.replace_all("#",":",literal=True).str.replace_all("_",".",literal=True).alias("Request Time"),
                      pl.col("Old shift1").str.replace_all("@","-",literal=True).str.replace_all("!"," ",literal=True).str.replace_all("#",":",literal=True).str.replace_all("_",".",literal=True).alias("Old shift1"),
                      pl.col("New shift1").str.replace_all("@","-",literal=True).str.replace_all("!"," ",literal=True).str.replace_all("#",":",literal=True).str.replace_all("_",".",literal=True).alias("New shift1"),
                      pl.col("Old shift2").str.replace_all("@","-",literal=True).str.replace_all("!"," ",literal=True).str.replace_all("#",":",literal=True).str.replace_all("_",".",literal=True).alias("Old shift2"),
                      pl.col("New shift2").str.replace_all("@","-",literal=True).str.replace_all("!"," ",literal=True).str.replace_all("#",":",literal=True).str.replace_all("_",".",literal=True).alias("New shift2"),
                      pl.col("Approval WFM Time").str.replace_all("@","-",literal=True).str.replace_all("!"," ",literal=True).str.replace_all("#",":",literal=True).str.replace_all("_",".",literal=True).alias("Approval WFM Time"),
                      pl.col("Comment").str.replace_all("!"," ",literal=True).alias("Comment"),
                      pl.col("Category").str.replace_all("0","Schedule",literal=True).str.replace_all("1","Schedule",literal=True).str.replace_all("2","Schedule",literal=True).str.replace_all("3","Schedule",literal=True).str.replace_all("4","Conformance",literal=True).str.replace_all("5","Justification",literal=True).str.replace_all("6","Adherence",literal=True).alias("Category"),
                      pl.col("Item").str.replace_all("0","Swap Shift",literal=True).str.replace_all("1","Move Shift",literal=True).str.replace_all("2","Move OFF",literal=True).str.replace_all("3","Update Shift",literal=True).str.replace_all("4","LOE",literal=True).str.replace_all("5","Absent",literal=True).alias("Item")
                       ])
      except: pass


      try: 
        if usertitle != "OP/TR" and (loginid == None or loginid == ''):
              itemcolfinal = itemcol
              
        elif usertitle != "OP/TR" and (loginid != None or loginid != ''):
              itemcolfinal = itemcol.filter((pl.col('ACD 1')== loginid) | (pl.col('ACD 2')== loginid))

        elif usertitle == "OP/TR" and (loginid == None or loginid == ''):
              itemcolfinal= itemcol.filter((pl.col("Q").is_in(userlob)))

        elif usertitle == "OP/TR" and (loginid != None or loginid != ''):
              itemcolfinal= itemcol.filter((pl.col("Q").is_in(userlob)) & ((pl.col('ACD 1')== loginid) | (pl.col('ACD 2')== loginid)))
              
                

                

        #modal = TableModal(data=[list(r) for r in itemcol.rows()],headers=header)
        modal = TableModal(data=[],headers=header)
        ui.tableWidget_2.setModel(modal)
       
     
        data_chunks = [itemcolfinal[i:i + 100] for i in range(0, itemcolfinal.height, 100)]
        load_data_in_chunks(modal, data_chunks)


        
         

        ui.tableWidget_2.selectionModel().selectionChanged.connect(ui.getrowtickets) # test now
        ui.tableWidget_2.resizeColumnsToContents() 

      except: 
            modal = TableModal(data=[],headers=header)  # no data, no headers
            ui.tableWidget_2.setModel(modal)
            notify(message="✌ No Tickets Found",popup=True)
            

      finally: ui.tableWidget_2.setUpdatesEnabled(True)

     


def load_data_in_chunks(table_model, data_chunks):
                for chunk in data_chunks:
                    try:
                          if isinstance(chunk, pl.DataFrame):
                                rows = [list(r) for r in chunk.rows()]
                                table_model.add_rows(rows)
                    except: pass



def color(): 
        ui.freezeapp()
        ui.rtpage.setStyleSheet("")
        ui.settingpage.setStyleSheet("")
        ui.schpage.setStyleSheet("")
        ui.label_40.setStyleSheet("")
        ui.label_41.setStyleSheet("")
        ui.date1swap5.setStyleSheet("")
        ui.date1swap3.setStyleSheet("")
        ui.date1swap2.setStyleSheet("")
        ui.date1swap1.setStyleSheet("")
        ui.date1swap4.setStyleSheet("")
        ui.date2swap1.setStyleSheet("")
        ui.date2swap5.setStyleSheet("")
        ui.date2swap3.setStyleSheet("")
        ui.date2swap2.setStyleSheet("")
        ui.date2swap4.setStyleSheet("")
        ui.submitloe.setStyleSheet("")
        ui.submitabs.setStyleSheet("")
        ui.getrequests.setStyleSheet("")
        ui.requestpage.setStyleSheet("")
        ui.attendpage_2.setStyleSheet("")
        ui.agentnameswap2.setStyleSheet("")
        ui.shift2swap1.setStyleSheet("")
        ui.shift2swap3.setStyleSheet("")
        ui.shift2swap4.setStyleSheet("")
        ui.shift2swap2.setStyleSheet("")
        ui.submitswap.setStyleSheet("")
        ui.submitupdateshift.setStyleSheet("")
        ui.lobloe.setStyleSheet("")
        ui.lobabs.setStyleSheet("")
        ui.submitadhereone.setStyleSheet("")
        ui.lobswap2.setStyleSheet("")
        ui.lobadherence.setStyleSheet("")
        ui.label_25.setStyleSheet("")
        ui.TLswap2.setStyleSheet("")
        ui.batchswap2.setStyleSheet("")
        ui.shift3swap1.setStyleSheet("")
        ui.shift4swap1.setStyleSheet("")
        ui.shift5swap1.setStyleSheet("")
        ui.label_39.setStyleSheet("")
        ui.shift2swap5.setStyleSheet("")
        ui.shift1swap1.setStyleSheet("")
        ui.shift1swap2.setStyleSheet("")
        ui.minapp.setStyleSheet("")
        ui.infobar.setStyleSheet("")
        ui.closeapp.setStyleSheet("")
        ui.label_13.setStyleSheet("")
        ui.toxlsch_2.setStyleSheet("")
        ui.processpage.setStyleSheet("")
        ui.lobswap1.setStyleSheet("")
        ui.label_6.setStyleSheet("")
        ui.label_12.setStyleSheet("")
        ui.agentnameswap1.setStyleSheet("")
        ui.batchswap1.setStyleSheet("")
        ui.TLswap1.setStyleSheet("")
        ui.toxlsch.setStyleSheet("")
        ui.textBrowser_2.setStyleSheet("")
        ui.Chatarea.setStyleSheet("""QTextBrowser {background-color: #000000; color: #ffffff; font-size: 14px; border: 2px solid #333333; border-radius: 5px; padding: 10px;}""")
        mainform.setStyleSheet("")
        app.setStyleSheet("")

        if ui.colormode.value() == 1: 

                try:
                        with open(path.join(db_location,"theme","gemini.qss"),mode="r") as style: 
                                mainform.setStyleSheet(style.read())
                                app.setStyle('Fusion')
                                ui.Chatarea.setStyleSheet("""QTextBrowser {background-color: #000000; color: #ffffff; font-size: 14px; border: 2px solid #333333; border-radius: 5px; padding: 10px;}""")
                except: pass
                

                
        elif ui.colormode.value() == 0:
                try:
                        with open(path.join(db_location,"theme","Ramdan.qss"),mode="r") as style: 
                                #mainform.setStyleSheet(style.read())
                                base_style = style.read()
                                #ui.Chatarea.setStyleSheet("""QTextBrowser {background-color: #000000; color: #ffffff; font-size: 14px; border: 2px solid #333333; border-radius: 5px; padding: 10px;}""")
                        bg_image_path = path.join(db_location, "res", "background.jpg").replace("\\", "/")
                        extra_css = f"""
                        QMainWindow{{
                                border-image: url({bg_image_path}) 0 0 0 0 stretch stretch;
                                background-repeat: no-repeat; 
                                background-position: center;
                                background-color: transparent; 
                                
                        }}
                        /* جعل الخلفيات شفافة لظهور الصورة */
                        QWidget#centralwidget, QWidget#home, QWidget#process, QWidget#sch, QWidget#requests {{
                                background-color: transparent; 
                        }}

                        QStatusBar{{
                                background-color: rgba(121, 121, 120, 0.08);
                                color: yellow;
                        }}
                        

                        /* جعل القائمة الجانبية نصف شفافة لتعطي مظهر زجاجي */
                        QGroupBox#sidebar {{
                                background-color: rgba(0, 0, 0, 80); /* لون أسود خفيف شفافية 80 */
                                border: none;
                        }}

                        /* تعديل التبويبات لتكون شفافة */
                        QTabWidget::pane {{
                                background: transparent;
                                border: none;
                        }}
                        
                        /* إصلاح شفافية العناوين */
                        QLabel, QRadioButton, QCheckBox {{
                                background-color: transparent;
                        }}
                        """

                        # 4. دمج الستايل الأصلي مع التعديل وتطبيقه
                        mainform.setStyleSheet(base_style + extra_css)
                        app.setStyle('Fusion')  
                        ui.Chatarea.setStyleSheet("""QTextBrowser {background-color: rgba(0,0,0,150); color: #ffffff; font-size: 14px; border: 2px solid #555; border-radius: 5px; padding: 10px;}""")
                except: pass
                
        else:
                try: 
                        with open(path.join(db_location,"theme","light.qss"),mode="r") as style: 
                                mainform.setStyleSheet(style.read())
                                ui.Chatarea.setStyleSheet("""QPlainTextEdit {background-color: black;color: #f0f0f0;border: 2px solid #333333;border-radius: 5px;padding: 10px;font-size: 18px;font-family: Arial, sans-serif;font-weight: bold;}""")
                except: pass


        
        ui.infobar.setStyleSheet(""); ui.infobar.showMessage("Developed By Mahmoud Linux - mahmoud20070@gmail.com - 01062846171")
        
          


if __name__ == "__main__":
        from sys import argv , exit
        from subprocess import Popen
        import sys
        app = QtWidgets.QApplication(argv)
        #mainform = QtWidgets.QMainWindow() 
        mainform = DraggableMainWindow()
        ui = Ui_mainform()    
        ui.setupUi(mainform)
        app.setWindowIcon(QtGui.QIcon(path.join(db_location,"res","joke.ico")))
        
        

        if check_exist(path.join(db_location,"freeze.linux")):
                if (opendb(location=path.join(db_location,'usersettings.linux')).filter(pl.col('Citrix ID')==citrix).collect().select("Access")[0,0]) != "Admin":
                # --- التعديل هنا: إظهار رسالة Blocking ---
        # لازم نستخدم QMessageBox صريحة عشان نقدر نعملها exec() ونوقف الكود
                        msg = QtWidgets.QMessageBox()
                        msg.setIcon(QtWidgets.QMessageBox.Icon.Warning)
                        msg.setWindowTitle("Mahmoud Linux: EGS AI Tool")
                        msg.setText("Application in maintenance mode.\nPlease come back later.")
                        msg.setStandardButtons(QtWidgets.QMessageBox.StandardButton.Ok)
                        msg.exec()

                        try: 
                                subprocess.Popen('taskkill /F /IM "EGS AI Tool.exe" /T', shell=True)
                                sys.exit(0)
                        except: pass

                        try: 
                                subprocess.Popen('taskkill /F /IM "EGS System Tool.exe" /T', shell=True)
                                sys.exit(0)

                        except: pass
        else:
              ui.useraccess()
              mainform.show()
              color()
              exit(app.exec())
