VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{FB992564-9055-42B5-B433-FEA84CEA93C4}#11.0#0"; "crviewer.dll"
Begin VB.Form VistaPrevia 
   Caption         =   "Form1"
   ClientHeight    =   5925
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8325
   LinkTopic       =   "Form1"
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   8325
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdConfigurarImpresora 
      Height          =   330
      Left            =   7800
      Picture         =   "VistaPrevia.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Configurar Impresora"
      Top             =   0
      Width           =   330
   End
   Begin VB.CommandButton btnConfigurarMargenes 
      Height          =   330
      Left            =   7440
      Picture         =   "VistaPrevia.frx":026E
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Configurar Margenes"
      Top             =   0
      Width           =   330
   End
   Begin VB.CommandButton cmdMandarMail 
      Height          =   330
      Left            =   7080
      Picture         =   "VistaPrevia.frx":05F8
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Enviar por correo"
      Top             =   0
      Visible         =   0   'False
      Width           =   330
   End
   Begin CrystalActiveXReportViewerLib11Ctl.CrystalActiveXReportViewer CrystalActiveXReportViewer1 
      Height          =   5655
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   8055
      _cx             =   14208
      _cy             =   9975
      DisplayGroupTree=   0   'False
      DisplayToolbar  =   -1  'True
      EnableGroupTree =   0   'False
      EnableNavigationControls=   -1  'True
      EnableStopButton=   -1  'True
      EnablePrintButton=   -1  'True
      EnableZoomControl=   -1  'True
      EnableCloseButton=   0   'False
      EnableProgressControl=   0   'False
      EnableSearchControl=   -1  'True
      EnableRefreshButton=   -1  'True
      EnableDrillDown =   -1  'True
      EnableAnimationControl=   0   'False
      EnableSelectExpertButton=   -1  'True
      EnableToolbar   =   -1  'True
      DisplayBorder   =   -1  'True
      DisplayTabs     =   -1  'True
      DisplayBackgroundEdge=   -1  'True
      SelectionFormula=   ""
      EnablePopupMenu =   -1  'True
      EnableExportButton=   -1  'True
      EnableSearchExpertButton=   0   'False
      EnableHelpButton=   0   'False
      LaunchHTTPHyperlinksInNewBrowser=   -1  'True
      EnableLogonPrompts=   -1  'True
      LocaleID        =   2058
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   120
      OleObjectBlob   =   "VistaPrevia.frx":0B82
      Top             =   120
   End
End
Attribute VB_Name = "VistaPrevia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mPrintButtonClicked As Boolean

Private mReportObject       As craxdrt.Report

Public Property Get getObjetoReporte() As craxdrt.Report
    getObjetoReporte = mReportObject
End Property

Public Property Get PrintButtonClicked() As Boolean
    PrintButtonClicked = mPrintButtonClicked
End Property

Public Property Get ReportObject() As craxdrt.Report
    Set ReportObject = mReportObject
End Property

Public Property Set ReportObject(ByRef value As craxdrt.Report)
    Set mReportObject = value
End Property

Public Sub CargarReporte(ByRef Reporte As craxdrt.Report, _
                         Optional TituloReporte As String = "")
    Set mReportObject = Reporte
  
    VistaPrevia.Caption = TituloReporte
    CrystalActiveXReportViewer1.ReportSource = mReportObject
    CrystalActiveXReportViewer1.ViewReport

End Sub

Private Sub btnConfigurarMargenes_Click()

    Dim mform As VistaPreviaMargenes

    Set mform = New VistaPreviaMargenes

    mform.TopMargin = mReportObject.TopMargin
    mform.BottomMargin = mReportObject.BottomMargin
    mform.LeftMargin = mReportObject.LeftMargin
    mform.RightMargin = mReportObject.RightMargin
    mform.Show vbModal, Me

    If mform.Resultado Then
        mReportObject.TopMargin = mform.TopMargin
        mReportObject.BottomMargin = mform.BottomMargin
        mReportObject.LeftMargin = mform.LeftMargin
        mReportObject.RightMargin = mform.RightMargin

        CrystalActiveXReportViewer1.ViewReport
    End If

    Unload mform
    Set mform = Nothing
End Sub

Private Sub cmdConfigurarImpresora_Click()

    Dim lResult As Long

    lResult = mReportObject.PrinterSetupEx(Me.hwnd)

    If lResult = 0 Then
        CrystalActiveXReportViewer1.ViewReport
    End If

End Sub

'Private Sub cmdMandarMail_Click()
'  Dim ventanaExportar As FrmExportarReporte
'
'  Set ventanaExportar = New FrmExportarReporte
'
'  ventanaExportar.ReporteObjeto = mReportObject
'  ventanaExportar.NombreReporte = Replace$(Replace$(Replace$(Replace$(Replace$(mregKey, "-", ""), ".", ""), "/", ""), ",", ""), " ", "")
'  ventanaExportar.Show 1
'End Sub

Private Sub CrystalActiveXReportViewer1_PrintButtonClicked(UseDefault As Boolean)
    mPrintButtonClicked = True
End Sub

Private Sub Form_Load()
    Ajusta Me
    Aplicar_skin Me
    mPrintButtonClicked = False
  
    With Me.CrystalActiveXReportViewer1
        .DisplayBackgroundEdge = True
        .DisplayBorder = True
        .DisplayGroupTree = False
        .DisplayTabs = True
        .DisplayToolbar = True
    
        .EnableAnimationCtrl = False
        .EnableCloseButton = False
        .EnableDrilldown = True
        .EnableExportButton = True
        .EnableGroupTree = False
        .EnableHelpButton = False
        .EnableNavigationControls = True
        .EnablePopupMenu = True
        .EnablePrintButton = True
        .EnableProgressControl = True
        .EnableRefreshButton = True
        .EnableSearchControl = True
        .EnableSelectExpertButton = False
        .EnableStopButton = True
        .EnableToolbar = True
        .EnableZoomControl = True
    End With
  
End Sub

Private Sub Form_Resize()
    CrystalActiveXReportViewer1.Move 0, 0, Me.ScaleWidth, Me.ScaleHeight
    cmdConfigurarImpresora.Move CrystalActiveXReportViewer1.Width - cmdConfigurarImpresora.Width - 5
    btnConfigurarMargenes.Move CrystalActiveXReportViewer1.Width - cmdConfigurarImpresora.Width - btnConfigurarMargenes.Width - 5
    cmdMandarMail.Move CrystalActiveXReportViewer1.Width - cmdConfigurarImpresora.Width - btnConfigurarMargenes.Width - cmdMandarMail.Width - 5
End Sub

