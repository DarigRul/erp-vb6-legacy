VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form CONTROLPEDIDOS 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   10320
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   Moveable        =   0   'False
   ScaleHeight     =   8400
   ScaleWidth      =   10320
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   735
      Left            =   7560
      TabIndex        =   33
      Top             =   360
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CheckBox Check3 
      Caption         =   "Sin Programar"
      Height          =   255
      Left            =   5880
      TabIndex        =   30
      Top             =   600
      Width           =   1455
   End
   Begin VB.CheckBox Check2 
      Caption         =   "Programados"
      Height          =   255
      Left            =   4080
      TabIndex        =   29
      Top             =   600
      Width           =   1455
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Todos"
      Height          =   255
      Left            =   2280
      TabIndex        =   28
      Top             =   600
      Width           =   1455
   End
   Begin VB.CommandButton cmdBuscar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Buscar"
      Height          =   735
      Left            =   8880
      MouseIcon       =   "CONTROLPEDIDOS.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "CONTROLPEDIDOS.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Buscar un Registro"
      Top             =   360
      Width           =   855
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cerrar"
      Height          =   735
      Left            =   10200
      MouseIcon       =   "CONTROLPEDIDOS.frx":084D
      MousePointer    =   99  'Custom
      Picture         =   "CONTROLPEDIDOS.frx":0B57
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Salir de la Ventana"
      Top             =   360
      Width           =   855
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6615
      Left            =   0
      TabIndex        =   2
      Top             =   1200
      Width           =   11955
      _ExtentX        =   21087
      _ExtentY        =   11668
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      BackColor       =   -2147483631
      TabCaption(0)   =   "Pedidos"
      TabPicture(0)   =   "CONTROLPEDIDOS.frx":0E61
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Image1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Grid2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Frame1"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "FProceso"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).ControlCount=   4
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
         Left            =   5280
         TabIndex        =   34
         Top             =   1440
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
            Picture         =   "CONTROLPEDIDOS.frx":0E7D
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   37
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
               TabIndex        =   38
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
            Picture         =   "CONTROLPEDIDOS.frx":2C0F
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   35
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
               TabIndex        =   36
               Top             =   0
               Width           =   735
            End
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbProceso 
            Height          =   615
            Left            =   240
            OleObjectBlob   =   "CONTROLPEDIDOS.frx":49A1
            TabIndex        =   39
            Top             =   360
            Width           =   2655
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbCaso 
            Height          =   255
            Left            =   240
            OleObjectBlob   =   "CONTROLPEDIDOS.frx":4A0D
            TabIndex        =   40
            Top             =   1080
            Width           =   2775
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000011&
         Caption         =   "Frame1"
         Height          =   3735
         Left            =   6600
         TabIndex        =   3
         Top             =   2400
         Visible         =   0   'False
         Width           =   3315
         Begin VB.Label Label22 
            Caption         =   "Label22"
            Height          =   255
            Left            =   360
            TabIndex        =   24
            Top             =   2160
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label21 
            Caption         =   "Label21"
            Height          =   255
            Left            =   360
            TabIndex        =   23
            Top             =   1920
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label20 
            Caption         =   "Label20"
            Height          =   255
            Left            =   360
            TabIndex        =   22
            Top             =   1680
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label14 
            Caption         =   "Label14"
            Height          =   255
            Left            =   360
            TabIndex        =   21
            Top             =   240
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label4 
            Caption         =   "Label4"
            Height          =   255
            Left            =   1200
            TabIndex        =   20
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label19 
            Caption         =   "Label19"
            Height          =   255
            Left            =   360
            TabIndex        =   19
            Top             =   1440
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label18 
            Caption         =   "Label18"
            Height          =   255
            Left            =   360
            TabIndex        =   18
            Top             =   1200
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label17 
            Caption         =   "Label17"
            Height          =   255
            Left            =   360
            TabIndex        =   17
            Top             =   960
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label16 
            Caption         =   "Label16"
            Height          =   255
            Left            =   360
            TabIndex        =   16
            Top             =   720
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label15 
            Caption         =   "Label15"
            Height          =   255
            Left            =   360
            TabIndex        =   15
            Top             =   480
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label42 
            Alignment       =   2  'Center
            Caption         =   "Label42"
            Height          =   255
            Left            =   1200
            TabIndex        =   14
            Top             =   1200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label33 
            Caption         =   "Label33"
            Height          =   255
            Left            =   1200
            TabIndex        =   13
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label2 
            Caption         =   "Label2"
            Height          =   255
            Left            =   1200
            TabIndex        =   12
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label5 
            Caption         =   "Label5"
            Height          =   255
            Left            =   1200
            TabIndex        =   11
            Top             =   720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label6 
            Caption         =   "Label6"
            Height          =   255
            Left            =   1920
            TabIndex        =   10
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label7 
            Caption         =   "Label7"
            Height          =   255
            Left            =   1920
            TabIndex        =   9
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label9 
            Caption         =   "Label9"
            Height          =   255
            Left            =   1920
            TabIndex        =   8
            Top             =   720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label10 
            Caption         =   "Label10"
            Height          =   255
            Left            =   1920
            TabIndex        =   7
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label11 
            Caption         =   "Label11"
            Height          =   255
            Left            =   1920
            TabIndex        =   6
            Top             =   1200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label12 
            Caption         =   "Label12"
            Height          =   255
            Left            =   1920
            TabIndex        =   5
            Top             =   1440
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label13 
            Caption         =   "Label13"
            Height          =   255
            Left            =   1920
            TabIndex        =   4
            Top             =   1680
            Visible         =   0   'False
            Width           =   615
         End
      End
      Begin MSFlexGridLib.MSFlexGrid Grid2 
         Height          =   6615
         Left            =   0
         TabIndex        =   31
         Top             =   0
         Width           =   11955
         _ExtentX        =   21087
         _ExtentY        =   11668
         _Version        =   393216
         Rows            =   3
         Cols            =   10
         FixedRows       =   2
         FixedCols       =   0
         BackColor       =   16777215
         ForeColor       =   6974058
         BackColorFixed  =   12632256
         ForeColorFixed  =   4210752
         BackColorSel    =   12355600
         ForeColorSel    =   16777215
         BackColorBkg    =   14737632
         GridColor       =   4868682
         GridColorFixed  =   4868682
         HighLight       =   2
         AllowUserResizing=   1
         MousePointer    =   99
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MouseIcon       =   "CONTROLPEDIDOS.frx":4A73
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   6615
         Left            =   0
         Picture         =   "CONTROLPEDIDOS.frx":4BD5
         Stretch         =   -1  'True
         Top             =   0
         Width           =   11955
      End
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "CONTROLPEDIDOS.frx":1EF3D
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   26
      Top             =   8130
      Width           =   10320
      _ExtentX        =   18203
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
            Object.Width           =   12541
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
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   9000
      Picture         =   "CONTROLPEDIDOS.frx":1F171
      ScaleHeight     =   390
      ScaleWidth      =   465
      TabIndex        =   25
      Top             =   480
      Visible         =   0   'False
      Width           =   525
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   10200
      Picture         =   "CONTROLPEDIDOS.frx":1F6B4
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   32
      Top             =   480
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.Image Image7 
      Height          =   735
      Left            =   120
      Picture         =   "CONTROLPEDIDOS.frx":1F9BE
      Stretch         =   -1  'True
      Top             =   240
      Width           =   1995
   End
   Begin VB.Label Label8 
      Caption         =   "Label8"
      Height          =   255
      Left            =   9480
      TabIndex        =   27
      Top             =   120
      Visible         =   0   'False
      Width           =   735
   End
End
Attribute VB_Name = "CONTROLPEDIDOS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'************************** PROGRAMA CARGA PRODUCCION ********************************'
'********************************************************************************'
'Descripción: Programa que sirve para la capturar la secuencia y las hrs. por proceso
'             asi como es status de la tela y y los comentarios que tenga el proceso
'
'Observaciones: La información capturada se almacena en la tabla TAvances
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

'ist091009 Dim mi_conexion As Connection
'ist091009 Dim mi_recordset As Recordset
Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim Query        As String

Dim registro     As Integer, Alterar As Integer

Dim objeto

Private sFicDatos      As String         ' Fichero con los datos del grid

Const cNuevaFila       As String = ">>*"  ' Para indicar que es una nueva fila

Private ControlVisible As Boolean   ' Si el control está o no visible (editándose)

Private FechaEscogida  As String

Dim stringfecha1       As String

Private Sub Check1_Click()

    If Check1.value = 1 Then
        Check2.value = 0
        Check2.Enabled = False
        Check3.value = 0
        Check3.Enabled = False
    Else
        Check2.value = 0
        Check2.Enabled = True
        Check3.value = 0
        Check3.Enabled = True
    End If

End Sub

Private Sub Check2_Click()

    If Check2.value = 1 Then
        Check1.value = 0
        Check1.Enabled = False
        Check3.value = 0
        Check3.Enabled = False
    Else
        Check1.value = 0
        Check1.Enabled = True
        Check3.value = 0
        Check3.Enabled = True
    End If

End Sub

Private Sub Check3_Click()

    If Check3.value = 1 Then
        Check2.value = 0
        Check2.Enabled = False
        Check1.value = 0
        Check1.Enabled = False
    Else
        Check1.value = 0
        Check1.Enabled = True
        Check2.value = 0
        Check2.Enabled = True
    End If

End Sub

Private Sub Command1_Click()

    Dim i      As Integer

    Dim fecmes As String, junto As String

    Dim fec    As Date

    'Aoarece la pantalla de proceso
    FProceso.Visible = True
    Set_Barra
    LbProceso.Caption = " Espere un momento mientra se modifican los registros."
    LbCaso.Caption = "Modificando..."
        
    ' Set mi_comando = New ADODB.Command
        
    'Procedimiento que actualiza registros
    For i = 2 To Grid2.Rows - 1

        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado

        If i <= Grid2.Rows Then
            DibujaBarra (i / Grid2.Rows - 1)
        End If
                
        fecmes = Format(Grid2.TextMatrix(i, 5), "dd/mm/yyyy")
        junto = year(Grid2.TextMatrix(i, 5)) & Month(Grid2.TextMatrix(i, 5))
        fec = Format(Grid2.TextMatrix(i, 5), "dd/mm/yyyy")

        If fec < "30/08/2008" Then
            'MsgBox Grid2.TextMatrix(i, 5)
            'MsgBox year(Grid2.TextMatrix(i, 5))
            'MsgBox Month(Grid2.TextMatrix(i, 5))
                
            If Grid2.TextMatrix(i, 6) = "." Then
                Grid2.TextMatrix(i, 6) = "X"
            End If

            '                If Grid2.TextMatrix(i, 14) = "" Then
            '                    Grid2.TextMatrix(i, 14) = "."
            '                End If
                
            'Comando que actualiza un registro
            'On Error Resume Next
            'ist091009
            '                Query = "UPDATE TPedXMod" & _
            '                " SET Programa='" & Grid2.TextMatrix(i, 6) & "'" & _
            '                " WHERE NoPedido='" & Grid2.TextMatrix(i, 0) & "'"
                
            Query = "Execute Actualizar18 "
            Query = Query & "'" & Grid2.TextMatrix(i, 0) & "',"
            Query = Query & "'" & Grid2.TextMatrix(i, 6) & "'"
                
            Set mi_comando = New ADODB.Command
            '                With mi_comando
            '                    .ActiveConnection = mi_conexion
            '                    .CommandText = Query
            '                    .CommandType = adCmdText
            '                End With
            '                mi_comando.Execute registro
                
            registro = 0
            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                
            Set mi_comando = Nothing
            'ist091009
            '                Query = "UPDATE TCierrePed" & _
            '                " SET FechaRecepcion=#" & fecmes & "#" & _
            '                " WHERE NoPedido='" & Grid2.TextMatrix(i, 0) & "'"
                
            Query = "Execute Actualizar19 "
            Query = Query & "'" & Grid2.TextMatrix(i, 0) & "',"
            Query = Query & "'" & fecmes & "'"
                
            Set mi_comando = New ADODB.Command
            '                With mi_comando
            '                    .ActiveConnection = mi_conexion
            '                    .CommandText = Query
            '                    .CommandType = adCmdText
            '                End With
            '                mi_comando.Execute registro
                
            registro = 0
            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                
            Set mi_comando = Nothing
                
        End If

    Next i
        
    'Oculta la pantalla de proceso
    FProceso.Visible = False

    If registro > 0 Then
        'Grid4.Clear
        MsgBox "Los registros han sido modificados", vbInformation + vbOKOnly
    End If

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

Private Sub Form_Load()

    Ajusta Me
    Aplicar_skin Me
    'Abrir Conexion a la Base de datos
    Set mi_conexion = New ADODB.Connection
    'ist10909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=\\Unialtima\BASE\ALTIMA.mdb;Persist Security Info=False"
    'ist220909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & Path_BD & ";Persist Security Info=False"
    
    'mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=\\Unialtima\Base Altima\ALTIMA EN UNIFORMES.mdb;Persist Security Info=False"

    '  cn.ConnectionString = _
       "Provider=MS Remote;" & _
       "Remote Server=www.SERVIDOR.com;" & _
       "Remote Provider=Microsoft.Jet.OLEDB.4.0;" & _
       "DSN=dsnCREADO;"
        
    'ist091009 mi_conexion.ConnectionString = Cad_Conexion_DB
    'ist091009 mi_conexion.Open
    
    Call usersesion.conecta(mi_conexion, False)

    'mi_conexion.Close
    'Set mi_conexion = Nothing
    'Establecer la Propiedad Inicial a cada Control
    Me.Caption = "Control de Pedidos"

    Grid2.Enabled = False
    Grid2.Visible = False
    CabeceraGrid       'Instrucción de Procedimiento

End Sub

Private Sub Form_Resize()
    'Vuelve a reajustar cada control de acuerdo & _
     a las propiedades de la pantalla
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    ' Siempre es recomendable asignar Nothing al formulario...
    Set CONTROLPEDIDOS = Nothing
End Sub

Private Sub CabeceraGrid()

    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    Dim i As Long

    With Grid2
        .FixedRows = 2
        .FixedCols = 0
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 8                ' Número de columnas, contando la cabecera
        .Rows = 30                   ' Número de filas, contando la cabecera

        .TextMatrix(0, 0) = "DATOS GENERALES"     ' el número de filas se asignará dinámicamente
        .TextMatrix(0, 1) = "DATOS GENERALES"
        .TextMatrix(0, 2) = "DATOS GENERALES"
        .TextMatrix(0, 3) = "DATOS GENERALES"
        .TextMatrix(0, 4) = "DATOS GENERALES"
        .TextMatrix(0, 5) = "FECHA"
        .TextMatrix(0, 6) = ""
        .TextMatrix(0, 7) = "FECHA"

        .ColWidth(0) = 1900          ' El ancho de la columna 0
        .ColWidth(1) = 2800
        .ColWidth(2) = 2000
        .ColWidth(3) = 1800
        .ColWidth(4) = 2900
        .ColWidth(5) = 1250
        .ColWidth(6) = 1000
        .ColWidth(7) = 1250

        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        ' el número de filas se asignará dinámicamente
        .TextMatrix(1, 0) = "NoPedido"
        .TextMatrix(1, 1) = "Cliente"
        .TextMatrix(1, 2) = "Sastre"
        .TextMatrix(1, 3) = "Agente"
        .TextMatrix(1, 4) = "Observaciones"
        .TextMatrix(1, 5) = "CierrePed"
        .TextMatrix(1, 6) = "Programa"
        .TextMatrix(1, 7) = "Entrega"

        .MergeCells = flexMergeFree
        .MergeRow(0) = True
        '.MergeRow(4) = True

        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignLeftCenter
        .ColAlignment(2) = flexAlignLeftCenter
        .ColAlignment(3) = flexAlignLeftCenter
        .ColAlignment(4) = flexAlignLeftCenter
        .ColAlignment(5) = flexAlignCenterCenter
        .ColAlignment(6) = flexAlignCenterCenter
        .ColAlignment(7) = flexAlignCenterCenter
        .Redraw = True

    End With

End Sub

Private Sub cmdBuscar_Click()

    If Check1.value = 0 And Check2.value = 0 And Check3.value = 0 Then
        MsgBox "Seleccione una opción de busqueda.", vbCritical, "Uniformes Altima"
        Check1.SetFocus
    Else

        If cmdBuscar.Caption <> "Cancelar" Then

            If Check1.value = 1 Then

                'NoPedido = Text1.Text
                'Consulta para traer los datos de acuerdo al No de Pedido
                Set mi_recordset = New ADODB.Recordset
                'ist091009
                '                With mi_recordset
                '                      .ActiveConnection = mi_conexion
                '                      .CursorLocation = adUseClient
                '                      .CursorType = adOpenForwardOnly
                '                      .LockType = adLockReadOnly
                '                      .Source = "SELECT P.NoPedido, C.NomCliente, S.NomSastre, A.NombreAgente" & _
                '                                ", P.ObservacionesPed, CR.FechaRecepcion, P.FechaEntrega" & _
                '                                " FROM TPedidos AS P, TClientes AS C, TAgentes AS A" & _
                '                                ", TCierrePed AS CR, TSastres AS S" & _
                '                                " Where P.NoPedido=CR.NoPedido" & _
                '                                " AND P.NumCliente=C.NumCliente" & _
                '                                " AND P.NumSastre=S.NumSastre" & _
                '                                " AND C.NumAgente=A.NumAgente" & _
                '                                " AND CR.StatusCierre='Cerrado';"
                '                      .Open Options:=adCmdText
                '                End With
                
                Call usersesion.Consulta("Execute Consulta47", mi_conexion, mi_recordset, False, False)

            ElseIf Check2.value = 1 Then

                'NoPedido = Text1.Text
                'Consulta para traer los datos de acuerdo al No de Pedido

                Set mi_recordset = New ADODB.Recordset

                'ist091009
                '                With mi_recordset
                '                      .ActiveConnection = mi_conexion
                '                      .CursorLocation = adUseClient
                '                      .CursorType = adOpenForwardOnly
                '                      .LockType = adLockReadOnly
                '                      .Source = "SELECT P.NoPedido, C.NomCliente, S.NomSastre, A.NombreAgente" & _
                '                                ", P.ObservacionesPed, CR.FechaRecepcion, P.FechaEntrega" & _
                '                                " FROM TPedidos AS P, TClientes AS C, TAgentes AS A" & _
                '                                ", TCierrePed AS CR, TSastres AS S" & _
                '                                " Where P.NoPedido=CR.NoPedido" & _
                '                                " AND P.NumCliente=C.NumCliente" & _
                '                                " AND P.NumSastre=S.NumSastre" & _
                '                                " AND C.NumAgente=A.NumAgente" & _
                '                                " AND CR.StatusCierre='Cerrado'" & _
                '                                " AND P.StatusPedido='P';"
                '                      .Open Options:=adCmdText
                '                End With
                
                Call usersesion.Consulta("Execute Consulta48", mi_conexion, mi_recordset, False, False)

            ElseIf Check3.value = 1 Then

                'NoPedido = Text1.Text
                'Consulta para traer los datos de acuerdo al No de Pedido

                Set mi_recordset = New ADODB.Recordset

                'ist091009
                '                With mi_recordset
                '                      .ActiveConnection = mi_conexion
                '                      .CursorLocation = adUseClient
                '                      .CursorType = adOpenForwardOnly
                '                      .LockType = adLockReadOnly
                '                      .Source = "SELECT P.NoPedido, C.NomCliente, S.NomSastre, A.NombreAgente" & _
                '                                ", P.ObservacionesPed, CR.FechaRecepcion, P.FechaEntrega" & _
                '                                " FROM TPedidos AS P, TClientes AS C, TAgentes AS A" & _
                '                                ", TCierrePed AS CR, TSastres AS S" & _
                '                                " Where P.NoPedido=CR.NoPedido" & _
                '                                " AND P.NumCliente=C.NumCliente" & _
                '                                " AND P.NumSastre=S.NumSastre" & _
                '                                " AND C.NumAgente=A.NumAgente" & _
                '                                " AND CR.StatusCierre='Cerrado'" & _
                '                                " AND P.StatusPedido='R';"
                '                    .Open Options:=adCmdText
                '                End With
                
                Call usersesion.Consulta("Execute Consulta49", mi_conexion, mi_recordset, False, False)
                
            End If

            'Si no hay datos
            If mi_recordset.BOF Then
                MsgBox "No hay registros que mostrar", vbCritical, "Uniformes Altima"
                Check1.SetFocus
                mi_recordset.Close
                Set mi_recordset = Nothing
            
            Else
                
                mi_recordset.Close
                Set mi_recordset = Nothing

                'Si hay datos
                'Se cambia de nombre este botón y la imagen
                cmdBuscar.Caption = "Cancelar"
                cmdBuscar.Picture = Picture3.Picture
                cmdBuscar.ToolTipText = "Cancelar"
                'El proceso y programa existe
                Check1.Enabled = False
                Check2.Enabled = False
                Check3.Enabled = False
                CabeceraGrid

                CargaGridProceso
                CargaPrograma
                Grid2.Enabled = True
                Grid2.Visible = True
                Grid2.SetFocus
            
            End If

            'Si se desea Cancelar se cambian las propiedades de los controles
        ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
            'Se cambia de nombre este botón y la imagen
            cmdBuscar.Caption = "&Buscar"
            cmdBuscar.Picture = Picture2.Picture
            cmdBuscar.ToolTipText = "Buscar un Registro"
            'Cambiar las propiedades de los controles
            Check1.Enabled = True
            Check2.Enabled = True
            Check3.Enabled = True
            Check1.value = 0
            Check2.value = 0
            Check3.value = 0
            Grid2.Clear
            Grid2.Enabled = False
            Grid2.Visible = False
        End If
    End If

End Sub

Public Sub CargaPrograma()

    'Procedimiento para llenar el grid2 o tabla
    Dim i As Integer

    i = 2

    For i = 2 To Grid2.Rows - 1
        
        'NoPedido = Text1.Text
        'Consulta para traer los datos de acuerdo al No de Pedido
        Set mi_recordset = New ADODB.Recordset
    
        'ist091009
        '        With mi_recordset
        '              .ActiveConnection = mi_conexion
        '              .CursorLocation = adUseClient
        '              .CursorType = adOpenForwardOnly
        '              .LockType = adLockReadOnly
        '              .Source = "SELECT DISTINCT(Programa) AS Program" & _
        '                        " FROM TPedXMod" & _
        '                        " Where NoPedido='" & Grid2.TextMatrix(i, 0) & "'"
        '              .Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute Consulta50 '" & Grid2.TextMatrix(i, 0) & "'", mi_conexion, mi_recordset, False, False)
        
        If Not mi_recordset.EOF Then
            Grid2.TextMatrix(i, 6) = mi_recordset("Program").value
        Else
            Grid2.TextMatrix(i, 6) = ""
        End If
        
        mi_recordset.Close
        Set mi_recordset = Nothing
    
    Next

End Sub

Public Sub CargaGridProceso()

    'Procedimiento para llenar el grid2 o tabla
    Dim i As Integer

    If Check1.value = 1 Then

        'NoPedido = Text1.Text
        'Consulta para traer los datos de acuerdo al No de Pedido
        Set mi_recordset = New ADODB.Recordset
    
        'ist091009
        '        With mi_recordset
        '              .ActiveConnection = mi_conexion
        '              .CursorLocation = adUseClient
        '              .CursorType = adOpenForwardOnly
        '              .LockType = adLockReadOnly
        '              .Source = "SELECT P.NoPedido, C.NomCliente, S.NomSastre, A.NombreAgente" & _
        '                        ", P.ObservacionesPed, CR.FechaRecepcion, P.FechaEntrega" & _
        '                        " FROM TPedidos AS P, TClientes AS C, TAgentes AS A" & _
        '                        ", TCierrePed AS CR, TSastres AS S" & _
        '                        " Where P.NoPedido=CR.NoPedido" & _
        '                        " AND P.NumCliente=C.NumCliente" & _
        '                        " AND P.NumSastre=S.NumSastre" & _
        '                        " AND C.NumAgente=A.NumAgente" & _
        '                        " AND CR.StatusCierre='Cerrado'" & _
        '                        " ORDER BY P.FechaEntrega, P.NoPedido"
        '              .Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute Consulta51", mi_conexion, mi_recordset, False, False)
    
    ElseIf Check2.value = 1 Then
    
        'NoPedido = Text1.Text
        'Consulta para traer los datos de acuerdo al No de Pedido
    
        Set mi_recordset = New ADODB.Recordset
    
        'ist091009
        '        With mi_recordset
        '              .ActiveConnection = mi_conexion
        '              .CursorLocation = adUseClient
        '              .CursorType = adOpenForwardOnly
        '              .LockType = adLockReadOnly
        '              .Source = "SELECT P.NoPedido, C.NomCliente, S.NomSastre, A.NombreAgente" & _
        '                        ", P.ObservacionesPed, CR.FechaRecepcion, P.FechaEntrega" & _
        '                        " FROM TPedidos AS P, TClientes AS C, TAgentes AS A" & _
        '                        ", TCierrePed AS CR, TSastres AS S" & _
        '                        " Where P.NoPedido=CR.NoPedido" & _
        '                        " AND P.NumCliente=C.NumCliente" & _
        '                        " AND P.NumSastre=S.NumSastre" & _
        '                        " AND C.NumAgente=A.NumAgente" & _
        '                        " AND CR.StatusCierre='Cerrado'" & _
        '                        " AND P.StatusPedido='P'" & _
        '                        " ORDER BY P.FechaEntrega, P.NoPedido"
        '              .Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute Consulta52", mi_conexion, mi_recordset, False, False)
    
    ElseIf Check3.value = 1 Then
    
        'NoPedido = Text1.Text
        'Consulta para traer los datos de acuerdo al No de Pedido
    
        Set mi_recordset = New ADODB.Recordset
    
        'ist091009
        '        With mi_recordset
        '              .ActiveConnection = mi_conexion
        '              .CursorLocation = adUseClient
        '              .CursorType = adOpenForwardOnly
        '              .LockType = adLockReadOnly
        '              .Source = "SELECT P.NoPedido, C.NomCliente, S.NomSastre, A.NombreAgente" & _
        '                        ", P.ObservacionesPed, CR.FechaRecepcion, P.FechaEntrega" & _
        '                        " FROM TPedidos AS P, TClientes AS C, TAgentes AS A" & _
        '                        ", TCierrePed AS CR, TSastres AS S" & _
        '                        " Where P.NoPedido=CR.NoPedido" & _
        '                        " AND P.NumCliente=C.NumCliente" & _
        '                        " AND P.NumSastre=S.NumSastre" & _
        '                        " AND C.NumAgente=A.NumAgente" & _
        '                        " AND CR.StatusCierre='Cerrado'" & _
        '                        " AND P.StatusPedido='R'" & _
        '                        " ORDER BY P.FechaEntrega, P.NoPedido"
        '            .Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute Consulta53", mi_conexion, mi_recordset, False, False)
    
    End If

    '    Set Label2.DataSource = mi_recordset
    '    Label2.DataField = "Secuencia"
    Set Label4.DataSource = mi_recordset
    Label4.DataField = "NoPedido"
    Set Label5.DataSource = mi_recordset
    Label5.DataField = "NomSastre"
    Set Label14.DataSource = mi_recordset
    Label14.DataField = "NombreAgente"
    Set Label15.DataSource = mi_recordset
    Label15.DataField = "ObservacionesPed"
    Set Label16.DataSource = mi_recordset
    Label16.DataField = "FechaRecepcion"
    '    Set Label17.DataSource = mi_recordset
    '    Label17.DataField = "ColorVentas"
    '    Set Label18.DataSource = mi_recordset
    '    Label18.DataField = "StatusTela"
    '    Set Label19.DataSource = mi_recordset
    '    Label19.DataField = "TiempoProceso"
    '    Set Label21.DataSource = mi_recordset
    '    Label21.DataField = "FecRecTela"
    '    Set Label22.DataSource = mi_recordset
    '    Label22.DataField = "Programa"
    '    Set Label33.DataSource = mi_recordset
    '    Label33.DataField = "FecPlaneada"
    Set Label42.DataSource = mi_recordset
    Label42.DataField = "NomCliente"
    Set Label2.DataSource = mi_recordset
    Label2.DataField = "FechaEntrega"
   
    Grid2.Rows = mi_recordset.RecordCount + 2

    i = 2

    While Not mi_recordset.EOF

        Grid2.TextMatrix(i, 0) = Label4  'NoPedido
        Grid2.TextMatrix(i, 1) = Label42  'Cliente
        Grid2.TextMatrix(i, 2) = Label5  'NomSastre
        Grid2.TextMatrix(i, 3) = Label14  'NomAgente
        Grid2.TextMatrix(i, 4) = Label15  'ObservacionesPed
        Grid2.TextMatrix(i, 7) = Label2  'fechaEntrega

        If Label33 = "01/01/1900" Then
            Grid2.TextMatrix(i, 5) = ""  'Fecha Cierre
        Else
            Grid2.TextMatrix(i, 5) = Label16 'Fecha Cierre
        End If

        If i Mod 2 <> 0 Then

            Dim r As Integer, c As Integer

            'Impar
            r = i
            c = 0
            Grid2.ROW = r: Grid2.col = c: Grid2.ColSel = Grid2.Cols - 1
            Grid2.FillStyle = flexFillRepeat: Grid2.CellBackColor = &HE0E0E0: Grid2.FillStyle = flexFillSingle
        Else
            'Par
        End If

        mi_recordset.MoveNext
        i = i + 1

    Wend

    mi_recordset.Close
    Set mi_recordset = Nothing

End Sub

Private Sub cmdCerrar_Click()

    If MsgBox("¿Esta seguro que desea Salir de la ventana?" & vbCrLf & vbCrLf & "Los cambios realizados no se efectuaran si Acepta", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        'Cierra la conexion de la bd y la ventana
        mi_conexion.Close
        Set mi_conexion = Nothing
        Unload Me
    End If

End Sub

