VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Begin VB.Form Espera 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   2190
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3420
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2190
   ScaleWidth      =   3420
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer Timer1 
      Interval        =   500
      Left            =   0
      Top             =   1320
   End
   Begin VB.Frame FProceso 
      BackColor       =   &H00CE9611&
      Caption         =   "            ¡ Uniformes Altima !                "
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   1935
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Visible         =   0   'False
      Width           =   3135
      Begin VB.PictureBox lblBarra 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C00000&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   210
         Left            =   240
         Picture         =   "Espera.frx":0000
         ScaleHeight     =   210
         ScaleWidth      =   2670
         TabIndex        =   3
         Top             =   1320
         Width           =   2670
         Begin VB.Label lblPercentUp 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   255
            Left            =   960
            TabIndex        =   4
            Top             =   0
            Width           =   735
         End
      End
      Begin VB.PictureBox lblfondo 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   210
         Left            =   240
         Picture         =   "Espera.frx":1D92
         ScaleHeight     =   210
         ScaleWidth      =   2670
         TabIndex        =   1
         Top             =   1320
         Width           =   2670
         Begin VB.Label lblPercentDown 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   960
            TabIndex        =   2
            Top             =   0
            Width           =   735
         End
      End
      Begin ACTIVESKINLibCtl.SkinLabel LbProceso 
         Height          =   615
         Left            =   240
         OleObjectBlob   =   "Espera.frx":3B24
         TabIndex        =   5
         Top             =   360
         Width           =   2655
      End
      Begin ACTIVESKINLibCtl.SkinLabel LbCaso 
         Height          =   255
         Left            =   240
         OleObjectBlob   =   "Espera.frx":3B90
         TabIndex        =   6
         Top             =   1080
         Width           =   2775
      End
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "Espera.frx":3BF6
      Top             =   0
   End
End
Attribute VB_Name = "Espera"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Option Explicit
'
'Dim objAccess As Access.Application
'Dim NameR As String, CondR As String
'Dim Error As Boolean
'Dim blRet As Boolean
'Dim sPDF As String
'Dim sName As String
'
'
'
'
'Private Sub Form_Load()
'
'    Aplicar_skin Me
'
'    'Aparece la Pantalla de Proceso
'    FProceso.Visible = True
'    LbProceso.Caption = " Espere un momento mientras se muestra el Reporte."
'    LbCaso.Caption = "Abriendo..."
'    'Entra al procedimiento
'    Set_Barra
'
'    DibujaBarra (1 / 2)
'
'End Sub
'
'Public Sub Cargar(ByVal NombreReport As String, Optional ByVal CondicionReport As String)
'    'Muestra la ventana y no se cierra hasta que el usuario _
'    no realice ninguna operacion
'    NameR = NombreReport
'    CondR = CondicionReport
'
'    Me.Show 1
'
'End Sub
'
'Private Sub DibujaBarra(ByVal Porcentaje As Double)
'    'Procedimiento para ir dibujando el procedimiento & _
'    de Porcentaje
'    Dim strPorcentaje As String
'    If Porcentaje < 0 Or Porcentaje > 100 Then
'        Exit Sub
'    End If
'    strPorcentaje = Format(Porcentaje, "#0 %")
'    lblBarra.Width = Porcentaje * lblfondo.Width
'    DoEvents
'    lblPercentUp.Caption = strPorcentaje
'    DoEvents
'    lblPercentDown.Caption = strPorcentaje
'    DoEvents
'End Sub
'
'Private Sub Set_Barra()
''Procedimiento que va llenando las barras
'    With lblPercentDown
'            .Top = 0
'            .Left = (lblfondo.Width / 2) - (lblPercentDown.Width / 2)
'            .ForeColor = lblBarra.BackColor
'            .Height = lblfondo.Height
'    End With
'
'    With lblPercentUp
'            .Top = lblPercentDown.Top
'            .Left = lblPercentDown.Left
'            .Height = lblPercentDown.Height
'            .Width = lblPercentDown.Width
'            .ForeColor = lblfondo.BackColor
'    End With
'
'    With lblBarra
'        .Top = lblfondo.Top
'        .Left = lblfondo.Left
'        .Width = 0
'        .Height = lblfondo.Height
'        .ZOrder 0
'    End With
'
'    DibujaBarra 0
'End Sub
'
'Private Sub Timer1_Timer()
'
'    'Tiempo para que carge la ventana del Menu
'    Dim i As Long
'    'Barra de Estado del porcentaje que se & _
'    va recorriendo de acuerdo al tiempo adquirido
'    For i = 0 To Timer1.Interval
'        'DibujaBarra (i / Timer1.Interval)
'    Next
'
'    Set objAccess = GetObject("C:\Archivos de programa\Uniformes Altima\REPORTES.mdb")
'        On Error Resume Next
'
'        With objAccess
'
'            If CondR = "" Then
'                .DoCmd.OpenReport NameR, acViewPreview
'            Else
'                .DoCmd.OpenReport NameR, acViewPreview, , CondR
'            End If
'
'            'Genera el reporte en formato snapshot
'            .DoCmd.OutputTo acOutputReport, NameR, "Snapshot Format (*.snp)", "C:\" & NameR & ".snp", False
'
'            'cierra la aplicacion
'            .Application.CloseCurrentDatabase
'
'        End With
'
'    'Liberamos la referencia
'    Set objAccess = Nothing
'
'    sName = "C:\" & NameR & ".snp"
'
'    If Len(sName & vbNullString) = 0 Then Exit Sub
'    ' let's use the name of the selected Snapshot file
'    ' to name our converted PDF document.
'    sPDF = Mid(sName, 1, Len(sName) - 3)
'
'    blRet = ConvertReportToPDF(vbNullString, sName, sPDF & "PDF", False, True, 0, "", "", 0, 1)
'
'    Kill "C:\" & NameR & ".snp"
'
'    DibujaBarra (2 / 2)
'
'    Unload Me
'
'End Sub
Private Sub Form_Load()

End Sub
