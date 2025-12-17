VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form PPrendas 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   7635
   ClientLeft      =   150
   ClientTop       =   480
   ClientWidth     =   6405
   BeginProperty Font 
      Name            =   "MS Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmpprendas.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   7635
   ScaleWidth      =   6405
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdInforme 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Reporte"
      Height          =   735
      Left            =   5280
      MouseIcon       =   "frmpprendas.frx":030A
      MousePointer    =   99  'Custom
      Picture         =   "frmpprendas.frx":0614
      Style           =   1  'Graphical
      TabIndex        =   33
      ToolTipText     =   "Vista Previa del Informe"
      Top             =   120
      Width           =   855
   End
   Begin VB.CommandButton cmdAgregar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Agregar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   3960
      MouseIcon       =   "frmpprendas.frx":0AA9
      MousePointer    =   99  'Custom
      Picture         =   "frmpprendas.frx":0DB3
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Agregar un Registro"
      Top             =   120
      Width           =   855
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6135
      Left            =   240
      TabIndex        =   1
      Top             =   1080
      Width           =   5895
      _ExtentX        =   10398
      _ExtentY        =   10821
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      BackColor       =   -2147483631
      TabCaption(0)   =   "Propuesta de Uniformes"
      TabPicture(0)   =   "frmpprendas.frx":124D
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Grid2"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "FProceso"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Combo5"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Text8"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Combo4"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Frame1"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).ControlCount=   6
      Begin VB.Frame Frame1 
         BackColor       =   &H80000011&
         Caption         =   "Frame1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2055
         Left            =   9000
         TabIndex        =   12
         Top             =   3960
         Visible         =   0   'False
         Width           =   1575
         Begin VB.Label Label33 
            Caption         =   "Label33"
            Height          =   255
            Left            =   720
            TabIndex        =   24
            Top             =   4320
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label42 
            Alignment       =   2  'Center
            Caption         =   "Label42"
            Height          =   255
            Left            =   600
            TabIndex        =   23
            Top             =   480
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label15 
            Alignment       =   2  'Center
            Caption         =   "Label15"
            Height          =   255
            Left            =   600
            TabIndex        =   22
            Top             =   720
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label16 
            Caption         =   "Label16"
            Height          =   255
            Left            =   600
            TabIndex        =   21
            Top             =   960
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label17 
            Caption         =   "Label17"
            Height          =   255
            Left            =   600
            TabIndex        =   20
            Top             =   1200
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label18 
            Alignment       =   2  'Center
            Caption         =   "Label18"
            Height          =   255
            Left            =   600
            TabIndex        =   19
            Top             =   1440
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label19 
            Caption         =   "Label19"
            Height          =   255
            Left            =   600
            TabIndex        =   18
            Top             =   1680
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label4 
            Caption         =   "Label4"
            Height          =   255
            Left            =   600
            TabIndex        =   17
            Top             =   2040
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label14 
            Caption         =   "Label14"
            Height          =   255
            Left            =   600
            TabIndex        =   16
            Top             =   2280
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label20 
            Caption         =   "Label20"
            Height          =   255
            Left            =   600
            TabIndex        =   15
            Top             =   2520
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label21 
            Caption         =   "Label21"
            Height          =   255
            Left            =   600
            TabIndex        =   14
            Top             =   2760
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label22 
            Caption         =   "Label22"
            Height          =   255
            Left            =   600
            TabIndex        =   13
            Top             =   3000
            Visible         =   0   'False
            Width           =   855
         End
      End
      Begin VB.ComboBox Combo4 
         BackColor       =   &H0093BE89&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H006A6A6A&
         Height          =   315
         Left            =   120
         TabIndex        =   11
         Top             =   1920
         Width           =   1095
      End
      Begin VB.TextBox Text8 
         Alignment       =   2  'Center
         BackColor       =   &H0093BE89&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H006A6A6A&
         Height          =   285
         Left            =   120
         TabIndex        =   10
         Top             =   1560
         Width           =   855
      End
      Begin VB.ComboBox Combo5 
         BackColor       =   &H0093BE89&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H006A6A6A&
         Height          =   315
         Left            =   120
         TabIndex        =   9
         Top             =   2280
         Width           =   1095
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
         Left            =   960
         TabIndex        =   2
         Top             =   1800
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
            Picture         =   "frmpprendas.frx":1269
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   5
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
               TabIndex        =   6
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
            Picture         =   "frmpprendas.frx":2FFB
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   3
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
               TabIndex        =   4
               Top             =   0
               Width           =   735
            End
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbProceso 
            Height          =   615
            Left            =   240
            OleObjectBlob   =   "frmpprendas.frx":4D8D
            TabIndex        =   7
            Top             =   360
            Width           =   2655
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbCaso 
            Height          =   255
            Left            =   240
            OleObjectBlob   =   "frmpprendas.frx":4DF9
            TabIndex        =   8
            Top             =   1080
            Width           =   2775
         End
      End
      Begin MSFlexGridLib.MSFlexGrid Grid2 
         Height          =   6135
         Left            =   0
         TabIndex        =   31
         Top             =   0
         Width           =   5895
         _ExtentX        =   10398
         _ExtentY        =   10821
         _Version        =   393216
         BackColor       =   12632256
         ForeColor       =   6974058
         BackColorFixed  =   8421504
         ForeColorFixed  =   4210752
         BackColorSel    =   13538833
         ForeColorSel    =   16777215
         BackColorBkg    =   14737632
         GridColor       =   16777215
         GridColorFixed  =   16777215
         HighLight       =   2
         AllowUserResizing=   1
         MousePointer    =   99
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MouseIcon       =   "frmpprendas.frx":4E5F
      End
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "frmpprendas.frx":4FC1
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   27
      Top             =   7365
      Width           =   6405
      _ExtentX        =   11298
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "07/11/2015"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   6112
            Text            =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
            TextSave        =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "05:53 p.m."
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   5400
      Picture         =   "frmpprendas.frx":51F5
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   26
      Top             =   240
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   4080
      Picture         =   "frmpprendas.frx":54FF
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   25
      Top             =   240
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.Label Label74 
      Caption         =   "Label74"
      Height          =   255
      Left            =   5640
      TabIndex        =   32
      Top             =   1800
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Image Image7 
      Height          =   855
      Left            =   240
      Picture         =   "frmpprendas.frx":5999
      Stretch         =   -1  'True
      Top             =   120
      Width           =   2385
   End
   Begin VB.Label Label71 
      Caption         =   "Label71"
      Height          =   255
      Left            =   5400
      TabIndex        =   30
      Top             =   3240
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label72 
      Caption         =   "Label72"
      Height          =   255
      Left            =   5400
      TabIndex        =   29
      Top             =   3240
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label73 
      Caption         =   "Label73"
      Height          =   255
      Left            =   5280
      TabIndex        =   28
      Top             =   3240
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Menu MnuInicioTOP 
      Caption         =   "Inicia"
      Visible         =   0   'False
      Begin VB.Menu MnuSeleccionTOP 
         Caption         =   "Que desea hacer?"
         Begin VB.Menu MnuSeleccion 
            Caption         =   "Borrar Fila (s)"
            Index           =   0
         End
      End
   End
End
Attribute VB_Name = "PPrendas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'************************** PROGRAMA PEDIDO ********************************'
'********************************************************************************'
'Descripción: Programa que sirve para la realización de la captura del pedido
'             Seleccionando al Cliente, los modelos, telas y costos adicionales
'             que este contenga, asi como las fechas de Anticipo, Toma de Tallas y
'             fecha de entrega del pedido.
'
'Observaciones: La información capturada se almacena en las tablas TPedidos y TPedXMod
'
'Autor: J. Pablo Castillo Sánchez
'********************************************************************************'
'********************************************************************************'

Option Explicit

Private Declare Function GetSystemDirectory _
                Lib "kernel32" _
                Alias "GetSystemDirectoryA" (ByVal lpBuffer As String, _
                                             ByVal nSize As Long) As Long

Private Declare Function SendMessage _
                Lib "user32" _
                Alias "SendMessageA" (ByVal hwnd As Long, _
                                      ByVal wMsg As Long, _
                                      ByVal wParam As Long, _
                                      lParam As Any) As Long

Private Const CB_FINDSTRING = &H14C

Private Const CB_ERR = (-1)

Private m_bEditFromCode As Boolean

Dim objAccess As Access.Application

Dim mi_comando   As Command

'ist191009 Dim mi_conexion As Connection
'ist191009 Dim mi_recordset As Recordset
'ist191009 Dim rst As Recordset
Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim rst          As ADODB.Recordset

Dim Query        As String

Dim objeto

Private sFicDatos      As String         ' Fichero con los datos del grid

Const cNuevaFila       As String = ">>*"  ' Para indicar que es una nueva fila

Private ControlVisible As Boolean   ' Si el control está o no visible (editándose)

Dim NFila              As Integer, seleccion As Integer

Dim nohay              As Integer, nohay1 As Integer

Dim registro           As Integer

Private NameReport     As String, CondicionReport As String

Dim blRet              As Boolean, Muestra As Boolean

Private Sub Form_Load()
        
    Aplicar_skin Me
    
    'Abrir Conexion a la Base de datos
    Set mi_conexion = New ADODB.Connection
    'ist10909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=\\Unialtima\BASE\ALTIMA.mdb;Persist Security Info=False"
    'ist220909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & Path_BD & ";Persist Security Info=False"
    'ist191009mi_conexion.ConnectionString = Cad_Conexion_DB
    'ist191009mi_conexion.Open
    
    Call usersesion.conecta(mi_conexion, False)
    
    'Establecer la Propiedad Inicial a cada Control
    Me.Caption = "Propuesta de Uniformes"
    llenamodelos
    llenatelas
    LimpiaControles
    InhabilitaControles
    cmdInforme.Enabled = False
    OcultarControles    'Instrucción de Procedimiento
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
    ' Siempre es recomendable asignar Nothing al formulario...
    Set PPrendas = Nothing
End Sub

Private Sub CabeceraGrid()

    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    Dim i As Long
    
    With Grid2
        .FixedRows = 1
        .FixedCols = 1
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 4                   ' Número de columnas, contando la cabecera
        .Rows = 2                   ' Número de filas, contando la cabecera
        ' el número de filas se asignará dinámicamente
        .ColWidth(0) = 500          ' El ancho de la columna 0
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        .TextArray(1) = "Coordinado"
        .ColWidth(1) = 1000
        .TextArray(2) = "Modelo"
        .ColWidth(2) = 1900
        .TextArray(3) = "Cve. Tela"
        .ColWidth(3) = 1900
        
        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignCenterCenter
        .ColAlignment(2) = flexAlignCenterCenter
        .ColAlignment(3) = flexAlignCenterCenter
                      
        ' Mostrar los números en las filas
        For i = 1 To .Rows - 1
            .TextMatrix(i, 0) = i
        Next

        ' Esto indicará que es una nueva fila
        ' (asignarla a la primera columna de la última fila)
        .TextMatrix(Grid2.Rows - 1, 0) = cNuevaFila
    End With

End Sub

Public Sub LimpiaControles()
    'Llena los datos de la consulta en cada control
    
    Text8.Text = ""
    seleccion = 0

End Sub

Public Sub HabilitaControles()
    'Establecer la propiedad inicial a cada control
    Grid2.Enabled = True
    Grid2.Visible = True
        
End Sub

Public Sub InhabilitaControles()
    'Establecer la propiedad inicial a cada control
    Grid2.Enabled = False
    Grid2.Visible = False
    
End Sub

Public Sub TamañoControles()
    'Establecer el tamaño inicial a cada control
    Text8.MaxLength = 2
End Sub

Sub EditKeyCode(MSFlexGrid As Control, _
                Edt As Control, _
                KeyCode As Integer, _
                Shift As Integer)

    ' Procesamiento del control de edición estándar.
    Select Case KeyCode

        Case 27   ' ESC: ocultar, devuelve el enfoque a    'MSFlexGrid.
            Edt.Visible = False
            MSFlexGrid.SetFocus
            MSFlexGrid.CellBackColor = &H93BE89

        Case 13   ' ENTRAR devuelve el enfoque a MSHFlexGrid.
            SiguienteCelda
            MSFlexGrid.SetFocus
            MSFlexGrid.CellBackColor = &H93BE89
        
        Case 38      ' Arriba.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.ROW > MSFlexGrid.FixedRows Then
                MSFlexGrid.ROW = MSFlexGrid.ROW - 1
            End If

            MSFlexGrid.CellBackColor = &H93BE89

        Case 40      ' Abajo.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.ROW < MSFlexGrid.Rows - 1 Then
                MSFlexGrid.ROW = MSFlexGrid.ROW + 1
            End If

            MSFlexGrid.CellBackColor = &H93BE89

        Case 37     ' Siguiente.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.col > MSFlexGrid.FixedCols Then
                MSFlexGrid.col = MSFlexGrid.col - 1
            End If

            MSFlexGrid.CellBackColor = &H93BE89

        Case 39      ' Anterior.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.col < MSFlexGrid.Cols - 1 Then
                MSFlexGrid.col = MSFlexGrid.col + 1
            End If

            MSFlexGrid.CellBackColor = &H93BE89

    End Select

End Sub

Sub MSFlexGridEdit(MSFlexGrid As Control, Edt As Control, KeyAscii As Integer)

    ' Usar el carácter escrito.
    Select Case KeyAscii

            ' Un espacio significa modificar el texto actual.
        Case 0 To 32
            'TxtEdit.Visible = True
            Edt = MSFlexGrid
            Edt.SelStart = 1000

            ' Otro carácter reemplaza el texto actual.
        Case Else

            If Grid2.col = 1 Then
                If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                    'TxtEdit.Visible = True
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If

            ElseIf Grid2.col = 2 Then

                If KeyAscii <> 39 Then
                    'TxtEdit.Visible = True
                    Edt = UCase(Chr(KeyAscii))
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If
        
            ElseIf Grid2.col = 3 Then

                If KeyAscii <> 39 Then
                    'TxtEdit.Visible = True
                    Edt = UCase(Chr(KeyAscii))
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If
            
            End If

    End Select
    
    If Grid2.col = 2 Then
        Edt.Move Grid2.CellLeft - Screen.TwipsPerPixelX, Grid2.CellTop - Screen.TwipsPerPixelY
        Edt.Width = Grid2.CellWidth + Screen.TwipsPerPixelX * 2
    
    ElseIf Grid2.col = 3 Then
        Edt.Move Grid2.CellLeft - Screen.TwipsPerPixelX, Grid2.CellTop - Screen.TwipsPerPixelY
        Edt.Width = Grid2.CellWidth + Screen.TwipsPerPixelX * 2
        
    Else
        ' Mostrar Edt en la posición correcta.
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
    End If
    
    Edt.Visible = True

    ' Y hacer que funcione.
    Edt.SetFocus
End Sub

Private Sub Grid2_Click()

    If Grid2.TextMatrix(Grid2.ROW, 0) = cNuevaFila Then
        seleccion = 0
        Grid2.CellBackColor = &H93BE89
    Else
        seleccion = 1
        Grid2.CellBackColor = &H93BE89
    End If
    
End Sub

Private Sub Grid2_DblClick()

    ' Si es una nueva celda
    If Grid2.TextMatrix(Grid2.ROW, 0) = cNuevaFila Then
        
        Grid2.ROW = Grid2.ROW
        Grid2.col = Grid2.col
        
        With Grid2
            .Rows = .Rows + 1
            .TextMatrix(Grid2.ROW, 0) = Grid2.ROW
            .TextMatrix(.Rows - 1, 0) = cNuevaFila
        End With
        
        If Grid2.col = 1 Then
            MSFlexGridEdit Grid2, Text8, 32 ' Simula un espacio.
        ElseIf Grid2.col = 2 Then
            MSFlexGridEdit Grid2, Combo4, 32 ' Simula un espacio.
        ElseIf Grid2.col = 3 Then
            MSFlexGridEdit Grid2, Combo5, 32 ' Simula un espacio.
        End If

    Else

        If Grid2.col = 1 Then
            MSFlexGridEdit Grid2, Text8, 32 ' Simula un espacio.
        ElseIf Grid2.col = 2 Then
            MSFlexGridEdit Grid2, Combo4, 32 ' Simula un espacio.
        ElseIf Grid2.col = 3 Then
            MSFlexGridEdit Grid2, Combo5, 32 ' Simula un espacio.
        End If

    End If

End Sub

Private Sub Grid2_KeyPress(KeyAscii As Integer)
    
    ' Si es una nueva celda
    If Grid2.TextMatrix(Grid2.ROW, 0) = cNuevaFila Then
        
        Grid2.ROW = Grid2.ROW
        Grid2.col = Grid2.col
        
        With Grid2
            .Rows = .Rows + 1
            .TextMatrix(Grid2.ROW, 0) = Grid2.ROW
            .TextMatrix(.Rows - 1, 0) = cNuevaFila
        End With
        
        If Grid2.col = 1 Then
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                'If KeyAscii = 8 Or KeyAscii = 13 Or KeyAscii = 102 Or KeyAscii = 112 Or KeyAscii = 99 Then
                MSFlexGridEdit Grid2, Text8, KeyAscii
            End If
        
        ElseIf Grid2.col = 2 Then
            
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                'KeyAscii = 32
                MSFlexGridEdit Grid2, Combo4, KeyAscii
                
                Combo4.SelText = Right$(Combo4, Len(Combo4))
                Combo4.SelStart = 1
                Combo4.SelLength = Len(Combo4)
                
            End If
        
        ElseIf Grid2.col = 3 Then
        
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                'KeyAscii = 32
                MSFlexGridEdit Grid2, Combo5, KeyAscii
                
                Combo5.SelText = Right$(Combo5, Len(Combo5))
                Combo5.SelStart = 1
                Combo5.SelLength = Len(Combo5)
            End If
            
        End If
    
    Else

        If Grid2.col = 1 Then
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                'If KeyAscii = 8 Or KeyAscii = 13 Or KeyAscii = 102 Or KeyAscii = 112 Or KeyAscii = 99 Then
                MSFlexGridEdit Grid2, Text8, KeyAscii
            End If
        
        ElseIf Grid2.col = 2 Then
        
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                'KeyAscii = 32
                MSFlexGridEdit Grid2, Combo4, KeyAscii
                
                Combo4.SelText = Right$(Combo4, Len(Combo4))
                Combo4.SelStart = 1
                Combo4.SelLength = Len(Combo4)
            End If
        
        ElseIf Grid2.col = 3 Then
        
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                'KeyAscii = 32
                MSFlexGridEdit Grid2, Combo5, KeyAscii
                
                Combo5.SelText = Right$(Combo5, Len(Combo5))
                Combo5.SelStart = 1
                Combo5.SelLength = Len(Combo5)
            End If
            
        End If
    
    End If

End Sub

Private Sub Grid2_KeyUp(KeyCode As Integer, Shift As Integer)

    'copiar y pegar en un flexgrid
    Dim s As String

    Dim i As Integer, J As Integer

    'Dim a As Integer, b As Integer

    Select Case KeyCode

            ' Copy
        Case vbKeyC And Shift = 2 ' Control + C
            s = ""

            With Grid2

                'almacenamos la region seleecionada a un string
                'para que funcione en el formato del grid las colummas
                'van separadas por tab's y los renglones por CrLf
                For i = .ROW To .RowSel
                    For J = .col To .ColSel

                        If J > .col Then s = s & vbTab
                        s = s & Grid2.TextMatrix(i, J)
                    Next J

                    s = s & vbCrLf
                Next i

            End With

            Clipboard.Clear
            Clipboard.SetText s
            KeyCode = 0

            ' Paste
        Case vbKeyV And Shift = 2 'Control + V
            s = Clipboard.GetText
            s = Replace(s, vbCrLf, vbCr)
            Grid2.Clip = s
            KeyCode = 0

            ' Cut
        Case vbKeyX And Shift = 2 'Control + X
            s = ""

            With Grid2

                'almacenamos la region seleecionada a un string
                'para que funcione en el formato de excel las colummas
                'van separadas por tab's y los renglones por CrLf
                For i = .ROW To .RowSel
                    For J = .col To .ColSel

                        If J > .col Then s = s & vbTab
                        s = s & Grid2.TextMatrix(i, J)
                        Grid2.TextMatrix(i, J) = ""
                    Next J

                    s = s & vbCrLf
                Next i

            End With

            Clipboard.Clear
            Clipboard.SetText s
            KeyCode = 0
    End Select

End Sub

Sub grid2_GotFocus()

    If Text8.Visible = True Then
        Grid2 = Text8
        Text8.Visible = False
    ElseIf Combo4.Visible = True Then
        Grid2 = Combo4
        Combo4.Visible = False
    ElseIf Combo5.Visible = True Then
        Grid2 = Combo5
        Combo5.Visible = False
    Else

        If Text8.Visible = False Then

            Exit Sub

        ElseIf Combo4.Visible = False Then

            Exit Sub

        ElseIf Combo5.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Sub grid2_LeaveCell()
    
    Grid2.CellBackColor = &HC0C0C0
        
    If Text8.Visible = True Then
        Grid2 = Text8
        Text8.Visible = False
    ElseIf Combo4.Visible = True Then
        Grid2 = Combo4
        Combo4.Visible = False
    ElseIf Combo5.Visible = True Then
        Grid2 = Combo5
        Combo5.Visible = False
    Else

        If Text8.Visible = False Then

            Exit Sub

        ElseIf Combo4.Visible = False Then

            Exit Sub

        ElseIf Combo5.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Private Sub Grid2_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)

    If Button <> 2 Then Exit Sub

    'PopupMenu MnuSeleccion, , X * Screen.TwipsPerPixelX, Y * Screen.TwipsPerPixelY
    If seleccion <> 0 Then
        
        PopupMenu MnuInicioTOP, , Grid2.CellLeft - Screen.TwipsPerPixelX, Screen.Height / 2
    
    End If
    
End Sub

Private Sub Grid2_Scroll()

    ' Comprobar si la columna en la que está el control está visible
    ' si es así, ocultar los controles
    '
    If Grid2.ColIsVisible(Grid2.col) = False Then
        OcultarControles    'Instrucción de Procedimiento

        Exit Sub

    End If

    If Grid2.RowIsVisible(Grid2.ROW) = False Then
        OcultarControles    'Instrucción de Procedimiento

        Exit Sub

    End If

    ' Comprobar si estaba visible antes de ocultarlo
    ' y posicionarlo en la misma celda
    If ControlVisible Then
        'Instrucción de Procedimiento
    End If

End Sub

Private Sub Grid2_KeyDown(KeyCode As Integer, Shift As Integer)
   
    ' Editar si se pulsa F2
    If KeyCode = vbKeyF2 Then
        'MostrarCelda    'Instrucción de Procedimiento
    End If

End Sub

Private Sub Grid2_SelChange()
    Grid2.CellBackColor = &H93BE89
End Sub

Private Sub SiguienteCelda()

    If Grid2.col < Grid2.Cols - 1 Then
        Grid2.col = Grid2.col + 1
    Else
        Grid2.col = 1

        If Grid2.ROW < Grid2.Rows - 1 Then
            Grid2.ROW = Grid2.ROW + 1
        End If
    End If

End Sub

Private Sub BorrarFilas()

    ' Borrar las filas seleccionadas
    Dim i As Long

    Dim J As Long

    Dim K As Long

    Dim p As Long

    Dim n As Long

    Dim m As Integer

    ' Si está seleccionada la última fila, no borrarla
    If Grid2.RowSel = Grid2.Rows - 1 Then
        Beep
        MsgBox "No se puede eliminar la ultima fila"

        Exit Sub

    End If

    If Grid2.RowSel - Grid2.ROW = Grid2.Rows - 3 Or Grid2.ROW - Grid2.RowSel = Grid2.Rows - 3 Then
        Beep
        MsgBox "No se pueden eliminar todos los registros, ya que la tabla debe tener al menos un registro relacionado"

        Exit Sub

    End If

    ' Borrar siempre desde la fila mayor a la menor
    i = Grid2.ROW
    J = Grid2.RowSel

    If i < J Then
        K = i
        i = J
        J = K
        K = i
        p = J
    End If
    
    'Aoarece la pantalla de proceso
    FProceso.Visible = True
    Set_Barra
    LbProceso.Caption = " Espere un momento mientra se realiza el proceso."
    LbCaso.Caption = "Eliminando..."
    
    For n = i To J Step -1
        
        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado

        If p < K Then
            DibujaBarra (p / K)
        End If
        
        Grid2.RemoveItem n

        'Actualizamos el grid2
        ' Mostrar los números en las filas
        For m = 1 To Grid2.Rows - 1

            If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
                Grid2.TextMatrix(m, 0) = m
            End If

        Next
        
        Grid2.ROW = Grid2.Rows - 1
        Grid2.col = 1
        'Grid2.Col = Grid2.Col
        'Grid2.Row = Grid2.Row
        Grid2.RowSel = Grid2.ROW
        Grid2.ColSel = Grid2.col
        p = p + 1
    Next
    
    FProceso.Visible = False
    
    If registro > 0 Then
        MsgBox "Se ha eliminado la(s) fila(s) seleccionada(s)", vbInformation, "Uniformes Altima"
    End If
    
End Sub

Private Sub OcultarControles()
    ' Ocultar los controles de edición
    ' (aunque son pocos, se pueden ampliar y así es más fácil saber dónde
    ' poner el código para ocultarlos)
    Text8.Visible = False
    Combo4.Visible = False
    Combo5.Visible = False
End Sub

Private Sub Combo4_Click()
    'Procedimiento para saber si la prenda que selecciono existe
    Set mi_recordset = New ADODB.Recordset
    
    'ist191009
    '        With mi_recordset
    '            .ActiveConnection = mi_conexion
    '            .CursorLocation = adUseClient
    '            .CursorType = adOpenStatic
    '            .LockType = adLockOptimistic
    '            .Source = "SELECT NoPrenda" & _
    '                        " FROM TPrendas" & _
    '                        " WHERE FechaBaja = '0'" & _
    '                        " AND NoPrenda='" & Combo4.Text & "'" & _
    '                        " Order By NoPrenda;"
    '            .Open Options:=adCmdText
    '        End With
        
    Call usersesion.Consulta("Execute Consulta658 '" & Combo4.Text & "'", mi_conexion, mi_recordset, False, False)
    
    If Not mi_recordset.EOF Then
        Me.Combo4 = mi_recordset("NoPrenda").value
        nohay = 0
    Else
        nohay = 1
    End If
    
    mi_recordset.Close
    Set mi_recordset = Nothing
End Sub

Private Sub Combo4_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else
        'CONVERTIR A MAYUSCULAS
        KeyAscii = Asc(UCase(Chr(KeyAscii)))

        If KeyAscii <> 39 Then
        Else
            KeyAscii = 0
        End If
    End If
    
End Sub

Private Sub Combo4_Change()

    If Combo4.Visible = False Then

        Dim Var As Long

        'Busca cadbusca en el combo definido por combohwnd
    
        Var = SendMessage(Combo4.hwnd, CB_FINDSTRING, -1, ByVal CStr(Combo4))

        If Var >= 0 Then
            Combo4.ListIndex = Var
        Else
            Combo4.Text = ""
        End If

    Else
        'Procedimiento que sirve para que a la hora de ir escribiendo & _
         vaya buscando la informacion en el combo

        Dim i          As Long, J As Long

        Dim strPartial As String, strTotal As String

        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With Combo4
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else
                    nohay = 0
                End If

            Else

                If Combo4.Visible = True Then
                    MsgBox "El Modelo que selecciono no existe, Seleccione uno del combo", vbCritical, "Modelo no Valido"

                    If Len(Combo4) <> 0 Then
                        Combo4.SelLength = Len(Combo4)
                        Combo4.SetFocus
                        nohay = 1
                    Else
                        Combo4.SetFocus
                        nohay = 1
                    End If
                End If
            End If

        End With

    End If

End Sub

Private Sub Combo4_KeyDown(KeyCode As Integer, Shift As Integer)
    
    If KeyCode = vbKeyDelete Then
        m_bEditFromCode = True
    ElseIf KeyCode = vbKeyBack Then
        m_bEditFromCode = True
    Else

        If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
            Combo4_Validate (False)

            If nohay = 0 Then
                EditKeyCode Grid2, Combo4, KeyCode, Shift
            End If

        Else
            EditKeyCode Grid2, Combo4, KeyCode, Shift
        End If
    End If

End Sub

Private Sub Combo4_Validate(KeepFocus As Boolean)
    'Combo para validar que lo que se haya seleccionado del combo & _
     sea correcto
    nohay = 0

    If Combo4 <> "" Then
            
        Set mi_recordset = New ADODB.Recordset
    
        'ist191009
        '        With mi_recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenStatic
        '            .LockType = adLockOptimistic
        '            .Source = "SELECT NoPrenda" & _
        '                    " FROM TPrendas" & _
        '                    " WHERE FechaBaja = '0'" & _
        '                    " AND NoPrenda='" & Combo4.Text & "'"
        '            .Open Options:=adCmdText
        '        End With
            
        Call usersesion.Consulta("Execute Consulta659 '" & Combo4.Text & "'", mi_conexion, mi_recordset, False, False)
        
        If Not mi_recordset.EOF Then
        
            nohay = 0
            
        Else
            MsgBox "El Modelo que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "Modelo no Valido"
            nohay = 1
            
            If Combo4.Visible = True Then
                KeepFocus = True
            End If
            
        End If
        
        mi_recordset.Close
        Set mi_recordset = Nothing
    
    Else
        MsgBox "El Modelo que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "Modelo no Valido"
        nohay = 1
        
        If Combo4.Visible = True Then
            KeepFocus = True
        End If
    End If

End Sub

Private Sub Combo5_Click()
    'Procedimiento para saber si la Tela que se selecciono existe
    Set mi_recordset = New ADODB.Recordset
    
    'ist191009
    '        With mi_recordset
    '            .ActiveConnection = mi_conexion
    '            .CursorLocation = adUseClient
    '            .CursorType = adOpenStatic
    '            .LockType = adLockOptimistic
    '            .Source = "SELECT CveTela" & _
    '                        " FROM TTelas" & _
    '                        " WHERE CveTela='" & Combo5.Text & "'" & _
    '                        " Order By CveTela"
    '            .Open Options:=adCmdText
    '        End With
        
    Call usersesion.Consulta("Execute Consulta660 '" & Combo5.Text & "'", mi_conexion, mi_recordset, False, False)
    
    If Not mi_recordset.EOF Then
        Me.Combo5.Text = mi_recordset("CveTela").value
        nohay1 = 0
    Else
        nohay1 = 1
    End If
        
    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

Private Sub Combo5_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else
        'CONVERTIR A MAYUSCULAS
        KeyAscii = Asc(UCase(Chr(KeyAscii)))

        If KeyAscii <> 39 Then

        Else
            KeyAscii = 0
        End If
    End If
    
End Sub

Private Sub Combo5_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = vbKeyDelete Then
        m_bEditFromCode = True
    ElseIf KeyCode = vbKeyBack Then
        m_bEditFromCode = True
    Else

        If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
            Combo5_Validate (False)

            If nohay1 = 0 Then
                EditKeyCode Grid2, Combo5, KeyCode, Shift
            End If

        Else
            EditKeyCode Grid2, Combo5, KeyCode, Shift
        End If
    End If

End Sub

Private Sub Combo5_Validate(KeepFocus As Boolean)
    'Procedimiento que sirve para validar que lo que se haya seleccionado & _
     del combo sea correcto
    nohay1 = 0

    If Combo5 <> "" Then
            
        Set mi_recordset = New ADODB.Recordset
    
        'ist191009
        '        With mi_recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenStatic
        '            .LockType = adLockOptimistic
        '            .Source = "SELECT CveTela" & _
        '                    " FROM TTelas" & _
        '                    " WHERE CveTela='" & Combo5.Text & "'"
        '            .Open Options:=adCmdText
        '        End With
            
        Call usersesion.Consulta("Execute Consulta661 '" & Combo5.Text & "'", mi_conexion, mi_recordset, False, False)
        
        If Not mi_recordset.EOF Then
        
            nohay1 = 0
            
        Else
            MsgBox "La Tela que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "Clave de Tela no Valido"
            nohay1 = 1
            
            If Combo5.Visible = True Then
                KeepFocus = True
            End If
            
        End If
        
        mi_recordset.Close
        Set mi_recordset = Nothing
            
    Else
        MsgBox "La Tela que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "Clave de Tela no Valido"
        nohay1 = 1
        
        If Combo5.Visible = True Then
            KeepFocus = True
        End If
    End If

End Sub

Private Sub Combo5_Change()

    If Combo5.Visible = False Then

        'Busca cadbusca en el combo definido por combohwnd
        Dim Var As Long

        Var = SendMessage(Combo5.hwnd, CB_FINDSTRING, -1, ByVal CStr(Combo5))

        If Var >= 0 Then
            Combo5.ListIndex = Var
        Else
            Combo5.Text = ""
        End If

    Else
        'Procedimiento que sirve para que a la hora de ir escribiendo & _
         vaya buscando la informacion en el combo

        Dim i          As Long, J As Long

        Dim strPartial As String, strTotal As String
    
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With Combo5
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else
                    nohay1 = 0
                End If

            Else

                If Combo5.Visible = True Then
                    MsgBox "La Tela que selecciono no existe, Seleccione uno del combo", vbCritical, "Modelo no Valido"

                    If Len(Combo5) <> 0 Then
                        Combo5.SelLength = Len(Combo5)
                        Combo5.SetFocus
                        nohay1 = 1
                    Else
                        Combo5.SetFocus
                        nohay1 = 1
                    End If
                End If
            End If

        End With

    End If

End Sub

Private Sub MnuSeleccion_Click(Index As Integer)

    Dim filaingresada As Integer
    
    Select Case Index
    
        Case 0

            ' Borrar las filas seleccionadas
            If MsgBox("¿Esta seguro que desea eliminar los registros seleccionados?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                BorrarFilas     'Instrucción de Procedimiento
            End If
                            
    End Select
        
End Sub

Private Sub Text8_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text8, KeyCode, Shift
End Sub

Private Sub Text8_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
          
        Else
            KeyAscii = 0
        End If
    End If
    
End Sub

Private Sub cmdAgregar_Click()
            
    If Left(cmdAgregar.Caption, 8) = "&Agregar" Then

        Dim i As Integer
    
        'Cambiar el nombre al Botón
        cmdAgregar.Caption = "Cancelar"
        cmdAgregar.Picture = Picture3.Picture
        cmdAgregar.ToolTipText = "Cancelar"
        'Cambiar las propiedades a los controles
        HabilitaControles
        LimpiaControles
        cmdInforme.Enabled = True
        CabeceraGrid
        Grid2.ROW = Grid2.ROW
        Grid2.col = Grid2.col
    
        ' Mostrar los números en las filas
        For i = 1 To Grid2.Rows - 1
            Grid2.TextMatrix(i, 0) = i
        Next

        ' Esto indicará que es una nueva fila
        ' (asignarla a la primera columna de la última fila)
        Grid2.TextMatrix(Grid2.Rows - 1, 0) = cNuevaFila
    
        'Si se desea Cancelar se cambian las propiedades de los controles
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        'Se cambia de nombre este botón y la imagen
        cmdAgregar.Caption = "&Agregar"
        cmdAgregar.Picture = Picture1.Picture
        cmdAgregar.ToolTipText = "Agregar un Registro"
        llenamodelos
        llenatelas
        OcultarControles
        InhabilitaControles
        LimpiaControles
        Grid2.Clear
        cmdInforme.Enabled = False
        
    End If
    
End Sub

Private Sub cmdinforme_Click()

    Dim p       As Integer

    Dim CveTela As String
   
    If Text8.Visible = True Then
        If Text8.Text = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text8.Text
        End If
    
    ElseIf Combo4.Visible = True Then

        If Combo4.Text = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Combo4.Text
        End If
    
    ElseIf Combo5.Visible = True Then

        If Combo5.Text = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Combo5.Text
        End If
    
    End If
    
    'Entrar al evento
    
    OcultarControles

    Dim i As Integer
    
    'Procedimiento para saber si las filas del grid2 han sido llenado correctamente
    
    For i = 1 To Grid2.Rows - 1

        If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
            If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 2) = "" Or Grid2.TextMatrix(i, 3) = "" Then
                If MsgBox("La Fila " & i & " no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then

                    Exit Sub

                Else
                    Grid2.RemoveItem i
                    
                    'Actualizamos el grid2
                    ' Mostrar los números en las filas
                    
                    Dim m As Integer

                    For m = 1 To Grid2.Rows - 1

                        If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
                            Grid2.TextMatrix(m, 0) = m
                        End If

                    Next

                    Grid2.ROW = Grid2.Rows - 1
                    Grid2.col = 1
                    Grid2.col = Grid2.col
                    Grid2.ROW = Grid2.ROW
                    Grid2.RowSel = Grid2.ROW
                    Grid2.ColSel = Grid2.col
                    MsgBox "Se ha eliminado la fila deseada, si deseas eliminar mas filas solo seleccionalas y oprime la tecla suprimir, despues vuelve a guardar los datos", vbInformation

                    Exit Sub

                End If
            End If
        End If

    Next i

    'Aparece la Pantalla de Proceso
    
    FProceso.Visible = True
    LbProceso.Caption = " Espere un momento mientra se muestra el reporte."
    LbCaso.Caption = "Abriendo..."
    
    'Entra al procedimiento
    
    Set_Barra

    'Elimina toda la información que se encuentra en la tabla TPrendaDetalle

    Set mi_comando = New ADODB.Command
    registro = 0
    Call usersesion.EliminarDatos("Execute Eliminar104", mi_conexion, mi_comando, registro, False)

    'Ciclo para insertar registros en la tabla TPrendaDetalle
    
    For i = 1 To Grid2.Rows - 1

        'Barra de Estado del porcentaje que se va recorriendo de acuerdo al guardado
        
        If i < Grid2.Rows - 1 Then
            DibujaBarra (i / Grid2.Rows - 1)
        End If

        'Inicia la inserción de Registros
        
        If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
            If Grid2.TextMatrix(i, 1) <> "" And Grid2.TextMatrix(i, 2) <> "" And Grid2.TextMatrix(i, 3) <> "" Then

                'Verifica la existencia del número de modelo (Prenda) en la tabla TPrendas
                
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta662 '" & Grid2.TextMatrix(i, 2) & "'", mi_conexion, mi_recordset, False, False)

                If Not mi_recordset.EOF Then

                    Set Label71.DataSource = mi_recordset
                    Label71.DataField = "TipoPrenda"
                    Set Label72.DataSource = mi_recordset
                    Label72.DataField = "DibujoFrente"
                    Set Label73.DataSource = mi_recordset
                    Label73.DataField = "DibujoEspalda"
                    Set Label74.DataSource = mi_recordset
                    Label74.DataField = "DetPrenda"

                    mi_recordset.Close
                    Set mi_recordset = Nothing

                    'Datos a insertar en la tabla TPrendaDetalle
                    
                    Set mi_comando = New ADODB.Command
                    
                    Query = "Execute Agregar104 "
                    Query = Query & "" & Grid2.TextMatrix(i, 0) & ","    'Consec
                    Query = Query & "" & Grid2.TextMatrix(i, 1) & ","    'Coordinado
                    Query = Query & "'" & Label71 & "',"                 'TipoPrenda
                    Query = Query & "'" & Grid2.TextMatrix(i, 2) & "',"  'Modelo
                    Query = Query & "'" & Label74 & "',"                 'DetModelo
                    Query = Query & "'" & Grid2.TextMatrix(i, 3) & "',"  'Tela
                    Query = Query & "'" & Label72 & "',"                 'DibujoFrente
                    Query = Query & "'" & Label73 & "'"                  'DibujoEspalda
                    
                    registro = 0
                    Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)

                    Set mi_comando = Nothing
                    
                End If
            End If
        End If
          
    Next
    
    'La pantalla del proceso se oculta
    
    FProceso.Visible = False

    If registro > 0 Then
        
        'Obtiene los números de coordinado de la tabla TPrendaDetalle
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta663", mi_conexion, mi_recordset, False, False)
        
        While Not mi_recordset.EOF

            'Obtiene las clave de tela por cada coordinado de la tabla TPrendaDetalle
            
            Set rst = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta664 " & mi_recordset("Coord").value, mi_conexion, rst, False, False)
            
            p = 1 'Inicia el consecutivo para el campo TPrendaDetalle.TipoTela
            CveTela = ""
            
            While Not rst.EOF
                
                If CveTela <> Trim(rst("Tela").value) Then
                    CveTela = Trim(rst("Tela").value)
                
                    'Actualiza el campo TPrendaDetalle.TipoTela buscandolo por el número de coordinado y la clave de tela
                    
                    Set mi_comando = New ADODB.Command
                
                    Query = "Execute Actualizar144 "
                    Query = Query & "" & mi_recordset("Coord").value & ","
                    Query = Query & "'" & CveTela & "',"
                    Query = Query & "" & p & ""
                    
                    registro = 0
                    Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                    
                    rst.MoveNext
                    p = p + 1 'Incrementa el consecutivo siempre y cuando sea el mismo coordinado y la misma clave de tela
                Else
                    rst.MoveNext
                End If

            Wend
            
            rst.Close
            Set rst = Nothing
            
            mi_recordset.MoveNext

        Wend
        
        mi_recordset.Close
        Set mi_recordset = Nothing
        
    End If
                   
    'Aparece la Pantalla de Proceso
    
    FProceso.Visible = True
    LbProceso.Caption = " Espere un momento mientras se muestra el Reporte."
    LbCaso.Caption = "Abriendo..."
    
    'Entra al procedimiento
    
    Set_Barra
    
    DibujaBarra (1 / 2)
    
    'llama la pantalla del Espera para abrir el reporte
    
    '    NameReport = "IPropuestaUnif"
    '    CondicionReport = ""
    '    Muestra = MyReport2(NameReport, CondicionReport)
    
    ImprimirDocumento Me, 74
    
    DibujaBarra (1 / 2)
    
    'DesAparece la Pantalla de Proceso
    
    FProceso.Visible = False
    
End Sub

Public Sub Eliminafilas(ByVal i As Integer)

    Dim m As Integer
      
    'Se borra el registro del grid2
    Grid2.RemoveItem Grid2.TextMatrix(i, 0)
    
    'Actualizamos el grid2
    ' Mostrar los números en las filas
    For m = 1 To Grid2.Rows - 1

        If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
            Grid2.TextMatrix(m, 0) = m
        End If

    Next
    
End Sub

Public Sub llenamodelos()

    'Llenar combo con los Modelos de la bd
    Combo4.Clear
    
    'Crear Recordset
    Set mi_recordset = New ADODB.Recordset
    
    'ist191009
    '        With mi_recordset
    '            .ActiveConnection = mi_conexion
    '            .CursorLocation = adUseClient
    '            .CursorType = adOpenStatic
    '            .LockType = adLockOptimistic
    '            .Source = "SELECT NoPrenda" & _
    '                        " FROM TPrendas" & _
    '                        " WHERE FechaBaja = '0'" & _
    '                        " Order By NoPrenda;"
    '            .Open Options:=adCmdText
    '        End With
        
    Call usersesion.Consulta("Execute Consulta666", mi_conexion, mi_recordset, False, False)
               
    While Not mi_recordset.EOF

        Me.Combo4.AddItem mi_recordset("NoPrenda").value
        mi_recordset.MoveNext

    Wend
        
    mi_recordset.Close   'Cerrar Recordset
    Set mi_recordset = Nothing

End Sub

Public Sub llenatelas()

    'Llenar combo con los Modelos de la bd
    Combo5.Clear
    
    'Crear Recordset
    Set mi_recordset = New ADODB.Recordset
    
    'ist191009
    '        With mi_recordset
    '            .ActiveConnection = mi_conexion
    '            .CursorLocation = adUseClient
    '            .CursorType = adOpenStatic
    '            .LockType = adLockOptimistic
    '            .Source = "SELECT CveTela FROM TTelas"
    '            .Open Options:=adCmdText
    '        End With
        
    Call usersesion.Consulta("Execute Consulta665", mi_conexion, mi_recordset, False, False)
            
    While Not mi_recordset.EOF

        Me.Combo5.AddItem mi_recordset("CveTela").value
        mi_recordset.MoveNext

    Wend
        
    mi_recordset.Close   'Cerrar Recordset
    Set mi_recordset = Nothing

End Sub

Private Sub DibujaBarra(ByVal Porcentaje As Double)
    'Procedimiento para ir dibujando el procedimiento & _
     de Porcentaje

    Dim strPorcentaje As String

    If Porcentaje < 0 Or Porcentaje > 100 Then

        Exit Sub

    End If

    strPorcentaje = Format(Porcentaje, "#0 %")
    lblBarra.Width = Porcentaje * lblfondo.Width

    DoEvents
    lblPercentUp.Caption = strPorcentaje

    DoEvents
    lblPercentDown.Caption = strPorcentaje

    DoEvents
End Sub

Private Sub Set_Barra()

    'Procedimiento que va llenando las barras
    With lblPercentDown
        .Top = 0
        .Left = (lblfondo.Width / 2) - (lblPercentDown.Width / 2)
        .ForeColor = lblBarra.BackColor
        .Height = lblfondo.Height
    End With
    
    With lblPercentUp
        .Top = lblPercentDown.Top
        .Left = lblPercentDown.Left
        .Height = lblPercentDown.Height
        .Width = lblPercentDown.Width
        .ForeColor = lblfondo.BackColor
    End With

    With lblBarra
        .Top = lblfondo.Top
        .Left = lblfondo.Left
        .Width = 0
        .Height = lblfondo.Height
        .ZOrder 0
    End With

    DibujaBarra 0
End Sub

