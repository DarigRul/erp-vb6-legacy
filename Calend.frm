VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form Calend 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Calendario"
   ClientHeight    =   2565
   ClientLeft      =   45
   ClientTop       =   360
   ClientWidth     =   2850
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2565
   ScaleWidth      =   2850
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Text1 
      Height          =   495
      Left            =   1920
      TabIndex        =   1
      Top             =   1920
      Visible         =   0   'False
      Width           =   975
   End
   Begin MSComCtl2.MonthView MonthView_txt_StartDate_mmddyyyy 
      Height          =   2370
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2595
      _ExtentX        =   4577
      _ExtentY        =   4180
      _Version        =   393216
      ForeColor       =   -2147483630
      BackColor       =   14337453
      Appearance      =   1
      MonthBackColor  =   14337453
      StartOfWeek     =   176422913
      TitleBackColor  =   8421504
      TitleForeColor  =   14737632
      TrailingForeColor=   16777215
      CurrentDate     =   39083
      MinDate         =   36526
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "Calend.frx":0000
      Top             =   0
   End
End
Attribute VB_Name = "Calend"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim regresaid As String

Private Sub Form_Load()
    Aplicar_skin Me
    MonthView_txt_StartDate_mmddyyyy.value = Date
    Text1.Text = ""
    regresaid = ""
End Sub

Public Sub Cargar(ByRef vsconecction As String)
   
    'Abre la ventana de busqueda avanzada de productos
    Me.Show 1
    
    vsconecction = regresaid
    
End Sub

Private Sub MonthView_txt_StartDate_mmddyyyy_DateDblClick(ByVal DateDblClicked As Date)
    Text1.Text = MonthView_txt_StartDate_mmddyyyy.value
    regresaid = Text1.Text
    Unload Me
End Sub
