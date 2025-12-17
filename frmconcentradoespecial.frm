VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form CONCENTRADOESP 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Concentrado de Prendas Especiales"
   ClientHeight    =   8490
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11880
   Icon            =   "frmconcentradoespecial.frx":0000
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   8490
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   3360
      Picture         =   "frmconcentradoespecial.frx":9F8A
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   34
      Top             =   840
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      ForeColor       =   &H80000006&
      Height          =   285
      Left            =   1320
      TabIndex        =   7
      Top             =   840
      Width           =   1095
   End
   Begin VB.CommandButton cmdAgregar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Agregar"
      Height          =   735
      Left            =   3120
      MouseIcon       =   "frmconcentradoespecial.frx":A424
      MousePointer    =   99  'Custom
      Picture         =   "frmconcentradoespecial.frx":A72E
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Agregar un Registro"
      Top             =   720
      Width           =   855
   End
   Begin VB.CommandButton cmdBuscar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Buscar"
      Height          =   735
      Left            =   5760
      MouseIcon       =   "frmconcentradoespecial.frx":ABC8
      MousePointer    =   99  'Custom
      Picture         =   "frmconcentradoespecial.frx":AED2
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Buscar un Registro"
      Top             =   720
      Width           =   855
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   4440
      MouseIcon       =   "frmconcentradoespecial.frx":B415
      MousePointer    =   99  'Custom
      Picture         =   "frmconcentradoespecial.frx":B71F
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Guardar un Registro"
      Top             =   720
      Width           =   855
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   7080
      MouseIcon       =   "frmconcentradoespecial.frx":BBE6
      MousePointer    =   99  'Custom
      Picture         =   "frmconcentradoespecial.frx":BEF0
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Modificar el Registro"
      Top             =   720
      Width           =   855
   End
   Begin VB.CommandButton cmdEliminar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Eliminar Concentrado"
      Height          =   735
      Left            =   8280
      MouseIcon       =   "frmconcentradoespecial.frx":C345
      MousePointer    =   99  'Custom
      Picture         =   "frmconcentradoespecial.frx":C64F
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Eliminar un Registro"
      Top             =   720
      Width           =   1095
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cerrar"
      Height          =   735
      Left            =   9720
      MouseIcon       =   "frmconcentradoespecial.frx":CABB
      MousePointer    =   99  'Custom
      Picture         =   "frmconcentradoespecial.frx":CDC5
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Salir de la Ventana"
      Top             =   720
      Width           =   855
   End
   Begin VB.TextBox Text3 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   1920
      TabIndex        =   0
      Top             =   1200
      Width           =   495
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6495
      Left            =   120
      TabIndex        =   8
      Top             =   1560
      Width           =   11655
      _ExtentX        =   20558
      _ExtentY        =   11456
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      BackColor       =   -2147483631
      TabCaption(0)   =   "Captura de Personal"
      TabPicture(0)   =   "frmconcentradoespecial.frx":D0CF
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Image1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Grid4"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Grid2"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "FProceso"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Text2"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Frame1"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).ControlCount=   6
      Begin VB.Frame Frame1 
         BackColor       =   &H00E0D3C5&
         BorderStyle     =   0  'None
         Height          =   2055
         Left            =   9960
         TabIndex        =   17
         Top             =   4080
         Visible         =   0   'False
         Width           =   1575
         Begin VB.Label Label19 
            Caption         =   "Label19"
            Height          =   255
            Left            =   3600
            TabIndex        =   31
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label18 
            Caption         =   "Label18"
            Height          =   255
            Left            =   3000
            TabIndex        =   30
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label17 
            Caption         =   "Label17"
            Height          =   255
            Left            =   2400
            TabIndex        =   29
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label16 
            Caption         =   "Label16"
            Height          =   255
            Left            =   1800
            TabIndex        =   28
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label5 
            Caption         =   "Label5"
            Height          =   255
            Left            =   480
            TabIndex        =   27
            Top             =   120
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.Label Label6 
            Caption         =   "Label6"
            Height          =   255
            Left            =   960
            TabIndex        =   26
            Top             =   120
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.Label Label7 
            Caption         =   "Label7"
            Height          =   255
            Left            =   1440
            TabIndex        =   25
            Top             =   120
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.Label Label8 
            Caption         =   "Label8"
            Height          =   255
            Left            =   1920
            TabIndex        =   24
            Top             =   120
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.Label Label4 
            Caption         =   "Label4"
            Height          =   255
            Left            =   0
            TabIndex        =   23
            Top             =   120
            Visible         =   0   'False
            Width           =   495
         End
         Begin VB.Label Label10 
            Caption         =   "Label10"
            Height          =   255
            Left            =   2520
            TabIndex        =   22
            Top             =   120
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label11 
            Caption         =   "Label11"
            Height          =   255
            Left            =   3120
            TabIndex        =   21
            Top             =   120
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label13 
            Caption         =   "Label13"
            Height          =   255
            Left            =   0
            TabIndex        =   20
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label14 
            Caption         =   "Label14"
            Height          =   255
            Left            =   600
            TabIndex        =   19
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label15 
            Caption         =   "Label15"
            Height          =   255
            Left            =   1200
            TabIndex        =   18
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
      End
      Begin VB.TextBox Text2 
         Alignment       =   2  'Center
         BackColor       =   &H0093BE89&
         ForeColor       =   &H006A6A6A&
         Height          =   285
         Left            =   240
         TabIndex        =   16
         Top             =   2280
         Width           =   495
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
         Left            =   4920
         TabIndex        =   9
         Top             =   1200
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
            Picture         =   "frmconcentradoespecial.frx":D0EB
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   12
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
               TabIndex        =   13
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
            Picture         =   "frmconcentradoespecial.frx":EE7D
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   10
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
               TabIndex        =   11
               Top             =   0
               Width           =   735
            End
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbProceso 
            Height          =   615
            Left            =   240
            OleObjectBlob   =   "frmconcentradoespecial.frx":10C0F
            TabIndex        =   14
            Top             =   360
            Width           =   2655
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbCaso 
            Height          =   255
            Left            =   240
            OleObjectBlob   =   "frmconcentradoespecial.frx":10C7B
            TabIndex        =   15
            Top             =   1080
            Width           =   2775
         End
      End
      Begin MSFlexGridLib.MSFlexGrid Grid2 
         Height          =   6495
         Left            =   0
         TabIndex        =   32
         Top             =   0
         Width           =   11655
         _ExtentX        =   20558
         _ExtentY        =   11456
         _Version        =   393216
         Rows            =   6
         BackColor       =   14734277
         ForeColor       =   6974058
         BackColorFixed  =   14734277
         ForeColorFixed  =   4210752
         BackColorSel    =   12355600
         ForeColorSel    =   16777215
         BackColorBkg    =   14734277
         GridColor       =   4868682
         GridColorFixed  =   4868682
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
         MouseIcon       =   "frmconcentradoespecial.frx":10CE1
      End
      Begin MSFlexGridLib.MSFlexGrid Grid4 
         Height          =   2295
         Left            =   120
         TabIndex        =   33
         Top             =   3360
         Visible         =   0   'False
         Width           =   3615
         _ExtentX        =   6376
         _ExtentY        =   4048
         _Version        =   393216
         Rows            =   6
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   6495
         Left            =   0
         Picture         =   "frmconcentradoespecial.frx":10E43
         Stretch         =   -1  'True
         Top             =   0
         Width           =   11655
      End
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "frmconcentradoespecial.frx":2BC72
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   37
      Top             =   8220
      Width           =   11880
      _ExtentX        =   20955
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "16/06/2011"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   15293
            Text            =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
            TextSave        =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "04:39 p.m."
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   6000
      Picture         =   "frmconcentradoespecial.frx":2BEA6
      ScaleHeight     =   390
      ScaleWidth      =   465
      TabIndex        =   36
      Top             =   840
      Visible         =   0   'False
      Width           =   525
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   4680
      Picture         =   "frmconcentradoespecial.frx":2C3E9
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   35
      Top             =   840
      Visible         =   0   'False
      Width           =   540
   End
   Begin ACTIVESKINLibCtl.SkinLabel LabelUsu 
      Height          =   375
      Left            =   4920
      OleObjectBlob   =   "frmconcentradoespecial.frx":2C6F3
      TabIndex        =   50
      Top             =   240
      Width           =   3495
   End
   Begin VB.Label Label12 
      Caption         =   "Label12"
      Height          =   255
      Left            =   2280
      TabIndex        =   49
      Top             =   480
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label9 
      Caption         =   "Label9"
      Height          =   255
      Left            =   2280
      TabIndex        =   48
      Top             =   240
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label3 
      Caption         =   "Label3"
      Height          =   255
      Left            =   2280
      TabIndex        =   47
      Top             =   0
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "No Pedido:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   240
      TabIndex        =   46
      Top             =   840
      Width           =   975
   End
   Begin VB.Label Label20 
      Caption         =   "Label20"
      Height          =   255
      Left            =   2280
      TabIndex        =   45
      Top             =   720
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Image Image7 
      Height          =   615
      Left            =   240
      Picture         =   "frmconcentradoespecial.frx":2C751
      Stretch         =   -1  'True
      Top             =   120
      Width           =   2040
   End
   Begin VB.Label Label21 
      BackStyle       =   0  'Transparent
      Caption         =   "Cantidad deseada:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   240
      TabIndex        =   44
      Top             =   1200
      Width           =   1695
   End
   Begin VB.Label Label22 
      Caption         =   "Label22"
      Height          =   255
      Left            =   720
      TabIndex        =   43
      Top             =   8160
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label23 
      Caption         =   "Label23"
      Height          =   255
      Left            =   1560
      TabIndex        =   42
      Top             =   8160
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label24 
      Caption         =   "Label24"
      Height          =   255
      Left            =   2880
      TabIndex        =   41
      Top             =   8160
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label25 
      Caption         =   "Label25"
      Height          =   255
      Left            =   3600
      TabIndex        =   40
      Top             =   8160
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label26 
      Caption         =   "Label26"
      Height          =   255
      Left            =   4320
      TabIndex        =   39
      Top             =   8160
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label27 
      Caption         =   "Label27"
      Height          =   255
      Left            =   5040
      TabIndex        =   38
      Top             =   8160
      Visible         =   0   'False
      Width           =   615
   End
End
Attribute VB_Name = "CONCENTRADOESP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'****************** PROGRAMA CONCENTRADO ESPECIAL *******************************'
'********************************************************************************'
'Descripción: Programa que sirve para almacenar y buscar la cantidad de prendas
'             de prendas que adquirio cada persona, de acuerdo al pedido capturado
'             anteriormente con los modelos y telas y los datos se guardan el la
'             Tabla TPersonalXCan.
'
'Observaciones:
'
'Autor: J. Pablo Castillo Sánchez
'********************************************************************************'
'********************************************************************************'

Option Explicit

Dim objAccess As Access.Application
Dim mi_comando As Command
Dim mi_conexion As ADODB.Connection
Dim mi_recordset As ADODB.Recordset

Dim columnas As Integer
Dim filas As Integer
Dim x As Integer
Dim columnas1 As Integer
Dim filas1 As Integer
Dim NoPedido As String, MyStatus As String
Dim objeto
Private ControlVisible As Boolean   ' Si el control está o no visible (editándose)
Dim RegTot As Double
Dim raton As Integer
Public usersesion As New Procesos
Public MyError As New clsError
Dim ConsultaCriterio As String, Inserta As String, Actualiza As String, Elimina As String
Dim Error As Boolean
Dim registro As Integer

Private Sub Form_Load()
    Ajusta Me
    Aplicar_skin Me
    
    Call usersesion.conecta(mi_conexion, Error)
    
    If Error = True Then MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & "¡Por favor cierra la ventana y avisale a tu administrador!", vbCritical, "Uniformes Altima": DesactivaBotones: Exit Sub
    
    Me.Caption = "Concentrado de Prendas Especiales"
    Text1.MaxLength = 15
    Text2.MaxLength = 4
    Text3.MaxLength = 3
    Grid2.Enabled = False
    Text3.Enabled = False
    Grid2.Visible = False
    BotonesInicial
    OcultarControles    'Instrucción de Procedimiento
End Sub

Private Sub Form_Resize()
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set CONCENTRADOESP = Nothing
End Sub

Public Sub DesactivaBotones()
    cmdAgregar.Enabled = False
    cmdGuardar.Enabled = False
    cmdBuscar.Enabled = False
    cmdModificar.Enabled = False
    cmdEliminar.Enabled = False
    cmdCerrar.Enabled = False
End Sub

Public Sub BotonesInicial()
    cmdAgregar.Enabled = True
    cmdGuardar.Enabled = False
    cmdBuscar.Enabled = True
    cmdModificar.Enabled = False
    cmdEliminar.Enabled = False
    cmdCerrar.Enabled = True
End Sub

Public Sub BotonesAgregar()
    cmdAgregar.Enabled = True
    cmdGuardar.Enabled = True
    cmdBuscar.Enabled = False
    cmdModificar.Enabled = False
    cmdEliminar.Enabled = False
    cmdCerrar.Enabled = True
End Sub

Public Sub BotonesModificar()
    cmdAgregar.Enabled = False
    cmdGuardar.Enabled = False
    cmdBuscar.Enabled = True
    cmdModificar.Enabled = True
    cmdEliminar.Enabled = True
    cmdCerrar.Enabled = True
End Sub

Private Sub CabeceraGrid()
    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    
    Dim i As Long
                           
    llenaconsecutivos   'llena la primera fila con los consecutivos correspondientes al pedido
    llenacoordinados    'llena la segunda fila con los coordinados correspondientes al pedido
    llenamodelos        'llena la tercera fila con los modelos correspondientes al pedido
    llenatelas          'llena la cuarta fila con las claves de tela correspondientes al pedido
    llenaTipoPrendas    'llena la cuarta fila con Tipo de Prenda correspondientes al pedido
    llenaColores          'llena la cuarta fila con el color de la tela correspondientes al pedido
    llenafolios         'llena la quinta fila con los No. de folios del personal correspondientes al pedido
        
    With Grid2
        .FixedRows = 7      'No. de Filas Utilizadas para los Encabezados
        .FixedCols = 2      'No. de Columnas que no pueden ser editadas
        .ScrollBars = flexScrollBarBoth     'Scrollbar dependiendo del numero total de registros
        .AllowUserResizing = flexResizeColumns
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        
        For i = 2 To columnas - 2
            .TextMatrix(6, i) = "" '"CANTIDAD"
        Next
        
        'Centrar los datos que se vayan llenando en el grid2
        
        .ColAlignment(1) = 1

        For x = 2 To .Cols - 1
            .ColAlignment(x) = flexAlignCenterCenter
        Next x
        
        Dim r       As Integer
        Dim c       As Integer
        Dim Fila    As Integer
        Dim columna As Integer
        
        ' ----------------------------------------------------------------------------'
        'Pone el color a los encabezados
        
        Fila = 1
        
        For columna = 2 To Grid2.Cols - 2
        
            If Grid2.TextMatrix(Fila, columna) = 1 Then

                For r = 0 To Grid2.Rows - 1
                    .ROW = r
                    .Col = columna
                    'Pone el color a todos los que sean del coordinado 1
                    .CellBackColor = &HA68CF0         'Rosa Mexicano
                Next
                        
            ElseIf Grid2.TextMatrix(Fila, columna) = 2 Then

                For r = 0 To Grid2.Rows - 1
                    .ROW = r
                    .Col = columna
                    'Pone el color a todos los que sean del coordinado 2
                    .CellBackColor = &H96C8D8   'Cafe subido
                Next
            
            ElseIf Grid2.TextMatrix(Fila, columna) = 3 Then

                For r = 0 To Grid2.Rows - 1
                    .ROW = r
                    .Col = columna
                    'Pone el color a todos los que sean del coordinado 2
                    .CellBackColor = &HADABFE   'Rosa
                Next
                        
            ElseIf Grid2.TextMatrix(Fila, columna) = 4 Then

                For r = 0 To Grid2.Rows - 1
                    .ROW = r
                    .Col = columna
                    'Pone el color a todos los que sean del coordinado 2
                    .CellBackColor = &HC4CECA   'Gris
                Next
            
            ElseIf Grid2.TextMatrix(Fila, columna) = 5 Then

                For r = 0 To Grid2.Rows - 1
                    .ROW = r
                    .Col = columna
                    'Pone el color a todos los que sean del coordinado 2
                    .CellBackColor = &HC5B4DB   'lila
                Next
            
            ElseIf Grid2.TextMatrix(Fila, columna) = 6 Then

                For r = 0 To Grid2.Rows - 1
                    .ROW = r
                    .Col = columna
                    'Pone el color a todos los que sean del coordinado 2
                    .CellBackColor = &HB8D8C2   'verde militar
                Next
            
            ElseIf Grid2.TextMatrix(Fila, columna) = 7 Then

                For r = 0 To Grid2.Rows - 1
                    .ROW = r
                    .Col = columna
                    'Pone el color a todos los que sean del coordinado 2
                    .CellBackColor = &H8EB1FE       'melon
                Next
            
            ElseIf Grid2.TextMatrix(Fila, columna) = 8 Then

                For r = 0 To Grid2.Rows - 1
                    .ROW = r
                    .Col = columna
                    'Pone el color a todos los que sean del coordinado 2
                    .CellBackColor = &HBADAE2   'cafe claro
                Next
                
            ElseIf Grid2.TextMatrix(Fila, columna) = 9 Then

                For r = 0 To Grid2.Rows - 1
                    .ROW = r
                    .Col = columna
                    'Pone el color a todos los que sean del coordinado 2
                    .CellBackColor = &HD3AEA5      'azulo xford
                Next
            
            ElseIf Grid2.TextMatrix(Fila, columna) = 10 Then

                For r = 0 To Grid2.Rows - 1
                    .ROW = r
                    .Col = columna
                    'Pone el color a todos los que sean del coordinado 2
                    .CellBackColor = &H4A69E3   'Naranja
                Next
                
            End If

        Next

        '----------------------------------------------------------------------------------------'
       
        '------------- Pone el color al titulo de cantidad -------------------------
        r = 6
        c = 2
        .ROW = r: .Col = c: .ColSel = .Cols - 1 '&HE0D3C5
        .FillStyle = flexFillRepeat: .CellBackColor = &H5563DD: .FillStyle = flexFillSingle
        '---------------------------------------------------------------------------

        '------------- Pone el color a la columna de los folios ---------------------
        r = 1
        c = 1
        .ROW = r: .Col = c: .RowSel = .Rows - 1 '&H80AFB0   '&H1051D9
        .FillStyle = flexFillRepeat: .CellBackColor = &H5563DD: .FillStyle = flexFillSingle
        
        '---------------------------------------------------------------------------

        '------------- Pone el color a la Columna 1 Fila 0 Color Azul -----------------
        c = 1
        r = 0
        .ROW = r: .Col = c:
        .FillStyle = flexFillRepeat: .CellBackColor = &HCCAE09: .FillStyle = flexFillSingle
        
        'Pone el color a la ultima columna
        c = columnas - 1
        r = 0
        .ROW = r: .Col = c:
        .FillStyle = flexFillRepeat: .CellBackColor = &HCCAE09: .FillStyle = flexFillSingle
        '---------------------------------------------------------------------------
        
        '------------- Pone el Color a la Columna 1 Fila 1 Amarillo -------------------
        c = 1
        r = 1
        .ROW = r: .Col = c:
        .FillStyle = flexFillRepeat: .CellBackColor = &HC9CE&: .FillStyle = flexFillSingle
        
        'Pone el color a la ultima columna
        c = columnas - 1
        r = 1
        .ROW = r: .Col = c:
        .FillStyle = flexFillRepeat: .CellBackColor = &HC9CE&: .FillStyle = flexFillSingle
        '---------------------------------------------------------------------------
        
        '------------- Pone el Color a la Columna 1 Fila 2 Color Verde -----------------
        c = 1
        r = 2
        .ROW = r: .Col = c:
        .FillStyle = flexFillRepeat: .CellBackColor = &H1EA489: .FillStyle = flexFillSingle
        
        'Pone el color a la ultima columna
        c = columnas - 1
        r = 2
        .ROW = r: .Col = c:
        .FillStyle = flexFillRepeat: .CellBackColor = &H1EA489: .FillStyle = flexFillSingle
        '---------------------------------------------------------------------------

        '------------- Pone el Color a la Columna 1 Fila 3 Color Cafe -------------------
        c = 1
        r = 3
        .ROW = r: .Col = c:
        .FillStyle = flexFillRepeat: .CellBackColor = &H739CCA: .FillStyle = flexFillSingle
        
        'Pone el color a la ultima columna
        c = columnas - 1
        r = 3
        .ROW = r: .Col = c:
        .FillStyle = flexFillRepeat: .CellBackColor = &H739CCA: .FillStyle = flexFillSingle
        '---------------------------------------------------------------------------

        '------------- Pone el color a la Columna 1 Fila 4 Color Azul -----------------
        c = 1
        r = 4
        .ROW = r: .Col = c:
        .FillStyle = flexFillRepeat: .CellBackColor = &H7D50C9: .FillStyle = flexFillSingle
        
        'Pone el color a la ultima columna
        c = columnas - 1
        r = 4
        .ROW = r: .Col = c:
        .FillStyle = flexFillRepeat: .CellBackColor = &H7D50C9: .FillStyle = flexFillSingle
        '---------------------------------------------------------------------------

        '
        '------------- Pone el color a la Columna 1 Fila 5 Color Azul -----------------
        c = 1
        r = 5
        .ROW = r: .Col = c:
        .FillStyle = flexFillRepeat: .CellBackColor = &H195D3: .FillStyle = flexFillSingle
        
        'Pone el color a la ultima columna
        c = columnas - 1
        r = 5
        .ROW = r: .Col = c:
        .FillStyle = flexFillRepeat: .CellBackColor = &H195D3: .FillStyle = flexFillSingle
        '---------------------------------------------------------------------------

        '------------- Pone el Color a la Columna 0 Fila TOTALES Color Cafe -------------------
        c = 1
        r = filas - 1
        .ROW = r: .Col = c:
        .FillStyle = flexFillRepeat: .CellBackColor = &H919B97: .FillStyle = flexFillSingle
        
        'Pone el color a la ultima columna
        c = columnas - 1
        r = 6
        .ROW = r: .Col = c:
        .FillStyle = flexFillRepeat: .CellBackColor = &H919B97: .FillStyle = flexFillSingle
        '---------------------------------------------------------------------------

        '------------- Pone el Color a la ultima columna de los totales Color AZUL -------------------
        If Grid2.TextMatrix(6, columnas - 1) = "TOTALES" Then

            For r = 6 To Grid2.Rows - 1
                .ROW = r
                .Col = columnas - 1
                'Pone el color a todos los que sean del coordinado 1
                .CellBackColor = &HA6AEAB             'Cruz Azul
            Next

        End If

        '---------------------------------------------------------------------------

        '------------- Pone el Color al ultimo registro de los totales Color AZUL -------------------
        If Grid2.TextMatrix(filas - 1, 1) = Space(10) & "TOTALES" Then

            For r = 2 To Grid2.Cols - 1
                .ROW = filas - 1
                .Col = r
                'Pone el color a todos los que sean del coordinado 1
                .CellBackColor = &HA6AEAB             'Cruz Azul
            Next

        End If
        
        'Pone el color a la ultima columna, ultima fila
        c = columnas - 1
        r = filas - 1
        .ROW = r: .Col = c:
        .FillStyle = flexFillRepeat: .CellBackColor = &HCCAE09: .FillStyle = flexFillSingle
    End With

    '---------------------------------------------------------------------------
End Sub

Private Sub CabeceraGrid4()
    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    
    Dim i As Long
                           
    llenaconsecutivos1   'llena la primera fila con los consecutivos correspondientes al pedido
    llenacoordinados1    'llena la segunda fila con los coordinados correspondientes al pedido
    llenamodelos1        'llena la tercera fila con los modelos correspondientes al pedido
    llenatelas1          'llena la cuarta fila con las claves de tela correspondientes al pedido
    llenaTipoPrendas1    'llena la cuarta fila con Tipo de Prenda correspondientes al pedido
    llenaColores1          'llena la cuarta fila con el color de la tela correspondientes al pedido
    llenafolios1         'llena la quinta fila con los No. de folios del personal correspondientes al pedido
        
    With Grid4
             
        .FixedRows = 7      'No. de Filas Utilizadas para los Encabezados
        .FixedCols = 2      'No. de Columnas que no pueden ser editadas
        .ScrollBars = flexScrollBarBoth     'Scrollbar dependiendo del numero total de registros
        .AllowUserResizing = flexResizeColumns
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        For i = 2 To columnas1 - 1
            .TextMatrix(6, i) = "CANTIDAD"
        Next
        
        'Centrar los datos que se vayan llenando en el grid2
        For x = 2 To .Cols - 1
            .ColAlignment(x) = flexAlignCenterCenter
        Next x

        .MergeCells = flexMergeFree
        .MergeRow(4) = True
        .Redraw = True
    End With

End Sub

Public Sub llenaconsecutivos()
    'Procedimiento que sirve para llenar el encabezado de & _
     los consecutivos en la tabla o grid2
    
    Error = False
    Call usersesion.Consulta("Execute Consulta200 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)

    Set Label4.DataSource = mi_recordset
    Label4.DataField = "Consec"
    
    columnas = mi_recordset.RecordCount + 3
    
    Grid2.Cols = columnas 'Número de columnas, contando la cabecera
    Dim i As Integer
    i = 2

    While Not mi_recordset.EOF
        Grid2.TextMatrix(0, i) = Label4  'Consecutivo
        Grid2.ColWidth(i) = 750
        mi_recordset.MoveNext
        i = i + 1
    Wend
    
    mi_recordset.Close
    Set mi_recordset = Nothing
End Sub

Public Sub llenacoordinados()
    'Procedimiento que sirve para llenar el encabezado de & _
     los coordinados en la tabla o grid2
    
    Error = False
    Call usersesion.Consulta("Execute Consulta201 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)

    Set Label5.DataSource = mi_recordset
    Label5.DataField = "Coord"
    
    Dim i As Integer
    i = 2
    While Not mi_recordset.EOF
        Grid2.TextMatrix(1, i) = Label5  'Nombre Empleado
        mi_recordset.MoveNext
        i = i + 1
    Wend
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

Public Sub llenamodelos()
    'Procedimiento que sirve para llenar el encabezado de & _
     los modelos en la tabla o grid2
               
    Error = False
    Call usersesion.Consulta("Execute Consulta202 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)

    Set Label6.DataSource = mi_recordset
    Label6.DataField = "Modelo"
    
    Dim i As Integer
    i = 2
    While Not mi_recordset.EOF
        Grid2.TextMatrix(2, i) = Label6  'Nombre Empleado
        mi_recordset.MoveNext
        i = i + 1
    Wend
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

Public Sub llenatelas()
    'Procedimiento que sirve para llenar el encabezado de & _
     las Telas en la tabla o grid2
    
    Error = False
    Call usersesion.Consulta("Execute Consulta203 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)

    Set Label7.DataSource = mi_recordset
    Label7.DataField = "CveTela"
    
    Dim i As Integer
    i = 2
    While Not mi_recordset.EOF
        Grid2.TextMatrix(3, i) = Label7  'ClaveTela
        mi_recordset.MoveNext
        i = i + 1
    Wend
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

Public Sub llenaTipoPrendas()
    'Procedimiento que sirve para llenar el encabezado de & _
     los Tipos de Prenda en la tabla o grid2
    
    Error = False
    Call usersesion.Consulta("Execute Consulta204 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)
    
    Set Label24.DataSource = mi_recordset
    Label24.DataField = "TipoPrenda"
    
    Dim i As Integer
    i = 2
    While Not mi_recordset.EOF
        Grid2.TextMatrix(4, i) = Label24  'TipoPrenda
        mi_recordset.MoveNext
        i = i + 1
    Wend
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

Public Sub llenaColores()
    'Procedimiento que sirve para llenar el encabezado de & _
     los colores que lleva cada consecutivo en la tabla o grid2
    
    Error = False
    Call usersesion.Consulta("Execute Consulta205 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)

    Set Label25.DataSource = mi_recordset
    Label25.DataField = "LinTela"
    
    Dim i As Integer
    i = 2
    While Not mi_recordset.EOF
    
        Dim tela As String

        tela = Right(Label25, 2)

        If tela = "AZ" Then
            Grid2.TextMatrix(5, i) = "Azul"
        ElseIf tela = "ES" Then
            Grid2.TextMatrix(5, i) = "Estampado"
        ElseIf tela = "RS" Then
            Grid2.TextMatrix(5, i) = "Rosa"
        ElseIf tela = "MD" Then
            Grid2.TextMatrix(5, i) = "Morado"
        ElseIf tela = "BC" Then
            Grid2.TextMatrix(5, i) = "Blanco"
        ElseIf tela = "CD" Then
            Grid2.TextMatrix(5, i) = "Cuadros"
        ElseIf tela = "AM" Then
            Grid2.TextMatrix(5, i) = "Amarillo"
        ElseIf tela = "VR" Then
            Grid2.TextMatrix(5, i) = "Verde"
        ElseIf tela = "GR" Then
            Grid2.TextMatrix(5, i) = "Gris"
        ElseIf tela = "NJ" Then
            Grid2.TextMatrix(5, i) = "Naranja"
        ElseIf tela = "FA" Then
            Grid2.TextMatrix(5, i) = "Fantasia"
        ElseIf tela = "NG" Then
            Grid2.TextMatrix(5, i) = "Negro"
        ElseIf tela = "RJ" Then
            Grid2.TextMatrix(5, i) = "Rojo"
        ElseIf tela = "CF" Then
            Grid2.TextMatrix(5, i) = "Cafe"
        ElseIf tela = "RY" Or tela = "RH" Or tela = "RV" Then
            Grid2.TextMatrix(5, i) = "Rayas"
        End If
            
        mi_recordset.MoveNext
        i = i + 1
    Wend
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

Public Sub llenafolios()
    'Procedimiento que sirve para llenar la columna de & _
     los Folios del pedido en la tabla o grid2

    Error = False
    Call usersesion.Consulta("Execute Consulta206 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)

    Set Label8.DataSource = mi_recordset
    Label8.DataField = "NoFolio"
    Set Label22.DataSource = mi_recordset
    Label22.DataField = "NomEmp"
    
    filas = mi_recordset.RecordCount + 8
    
    Grid2.Rows = filas 'Número de filas, contando la cabecera
  
    ' Asignar los nombres de las cabeceras y el ancho de las columnas
    With Grid2
        .ColWidth(0) = 0
        .ColWidth(1) = 2200
        .TextMatrix(0, 1) = Space(12) & "Consecutivo"
        .TextMatrix(1, 1) = Space(12) & "Coordinado"
        .TextMatrix(2, 1) = Space(15) & "Modelo"
        .TextMatrix(3, 1) = Space(12) & "Clave Tela"
        .TextMatrix(4, 1) = Space(15) & "Prenda"
        .TextMatrix(5, 1) = Space(15) & "Color"
        .TextMatrix(6, 1) = Space(8) & "Folio - Empleada"
        .ColWidth(columnas - 1) = 1000
        .TextMatrix(0, columnas - 1) = "Consec."
        .TextMatrix(1, columnas - 1) = "Coordinado"
        .TextMatrix(2, columnas - 1) = "Modelo"
        .TextMatrix(3, columnas - 1) = "Clave Tela"
        .TextMatrix(4, columnas - 1) = "Prenda"
        .TextMatrix(5, columnas - 1) = "Color"
        .TextMatrix(6, columnas - 1) = "TOTALES"
    End With

    Dim i As Integer
    i = 7
    While Not mi_recordset.EOF
        Grid2.TextMatrix(i, 0) = Label8
        Grid2.TextMatrix(i, 1) = Label8 & "-" & Label22 'Folio - Nombre Empleado
        mi_recordset.MoveNext
        i = i + 1
    Wend
    
    Grid2.TextMatrix(filas - 1, 1) = Space(10) & "TOTALES"
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

Public Sub llenaconsecutivos1()
    'Procedimiento que sirve para llenar el encabezado de & _
     los consecutivos en la tabla o grid4
    
    Error = False
    Call usersesion.Consulta("Execute Consulta207 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)
 
    Set Label13.DataSource = mi_recordset
    Label13.DataField = "Consec"
    
    columnas1 = mi_recordset.RecordCount + 2
    
    Grid4.Cols = columnas1 'Número de columnas, contando la cabecera
    Dim i As Integer
    i = 2
    While Not mi_recordset.EOF
        Grid4.TextMatrix(0, i) = Label13  'Consecutivo
        Grid4.ColWidth(i) = 750
        mi_recordset.MoveNext
        i = i + 1
    Wend
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

Public Sub llenacoordinados1()
    'Procedimiento que sirve para llenar el encabezado de & _
     los coordinados en la tabla o grid4
    
    Error = False
    Call usersesion.Consulta("Execute Consulta208 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)

    Set Label14.DataSource = mi_recordset
    Label14.DataField = "Coord"
    Dim i As Integer
    i = 2
    While Not mi_recordset.EOF
        Grid4.TextMatrix(1, i) = Label14  'Nombre Empleado
        mi_recordset.MoveNext
        i = i + 1
    Wend
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

Public Sub llenamodelos1()
    'Procedimiento que sirve para llenar el encabezado de & _
     los modelos en la tabla o grid4
    
    Error = False
    Call usersesion.Consulta("Execute Consulta209 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)

    Set Label15.DataSource = mi_recordset
    Label15.DataField = "Modelo"
    
    Dim i As Integer
    i = 2
    While Not mi_recordset.EOF
        Grid4.TextMatrix(2, i) = Label15  'Nombre Empleado
        mi_recordset.MoveNext
        i = i + 1
    Wend
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

Public Sub llenatelas1()
    'Procedimiento que sirve para llenar el encabezado de & _
     las Telas en la tabla o grid4
    
    Error = False
    Call usersesion.Consulta("Execute Consulta210 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)

    Set Label16.DataSource = mi_recordset
    Label16.DataField = "CveTela"
    
    Dim i As Integer
    i = 2
    While Not mi_recordset.EOF
        Grid4.TextMatrix(3, i) = Label16  'Nombre Empleado
        mi_recordset.MoveNext
        i = i + 1
    Wend
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

Public Sub llenaTipoPrendas1()
    'Procedimiento que sirve para llenar el encabezado de & _
     los Tipos de Prenda en la tabla o grid
    
    Error = False
    Call usersesion.Consulta("Execute Consulta211 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)
    
    Set Label26.DataSource = mi_recordset
    Label26.DataField = "TipoPrenda"
    
    Dim i As Integer
    i = 2
    While Not mi_recordset.EOF
        Grid4.TextMatrix(4, i) = Label26  'TipoPrenda
        mi_recordset.MoveNext
        i = i + 1
    Wend
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

Public Sub llenaColores1()
    'Procedimiento que sirve para llenar el encabezado de & _
     los colores que lleva cada consecutivo en la tabla o grid
    
    Error = False
    Call usersesion.Consulta("Execute Consulta212 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)

    Set Label27.DataSource = mi_recordset
    Label27.DataField = "LinTela"
    
    Dim i As Integer
    i = 2
    While Not mi_recordset.EOF
        Dim tela As String
        
        tela = Right(Label27, 2)
            
        If tela = "AZ" Then
            Grid4.TextMatrix(5, i) = "Azul"
        ElseIf tela = "ES" Then
            Grid4.TextMatrix(5, i) = "Estampado"
        ElseIf tela = "RS" Then
            Grid4.TextMatrix(5, i) = "Rosa"
        ElseIf tela = "MD" Then
            Grid4.TextMatrix(5, i) = "Morado"
        ElseIf tela = "BC" Then
            Grid4.TextMatrix(5, i) = "Blanco"
        ElseIf tela = "CD" Then
            Grid4.TextMatrix(5, i) = "Cuadros"
        ElseIf tela = "AM" Then
            Grid4.TextMatrix(5, i) = "Amarillo"
        ElseIf tela = "VR" Then
            Grid4.TextMatrix(5, i) = "Verde"
        ElseIf tela = "GR" Then
            Grid4.TextMatrix(5, i) = "Gris"
        ElseIf tela = "NJ" Then
            Grid4.TextMatrix(5, i) = "Naranja"
        ElseIf tela = "FA" Then
            Grid4.TextMatrix(5, i) = "Fantasia"
        ElseIf tela = "NG" Then
            Grid4.TextMatrix(5, i) = "Negro"
        ElseIf tela = "RJ" Then
            Grid4.TextMatrix(5, i) = "Rojo"
        ElseIf tela = "CF" Then
            Grid4.TextMatrix(5, i) = "Cafe"
        ElseIf tela = "RY" Or tela = "RH" Or tela = "RV" Then
            Grid4.TextMatrix(5, i) = "Rayas"
        End If
            
        mi_recordset.MoveNext
        i = i + 1
    Wend
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

Public Sub llenafolios1()
    'Procedimiento que sirve para llenar la columna de & _
     los Folios del pedido en la tabla o grid4
    
    Error = False
    Call usersesion.Consulta("Execute Consulta213 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)

    Set Label17.DataSource = mi_recordset
    Label17.DataField = "Folios"
        
    filas1 = mi_recordset.RecordCount + 7
    
    Grid4.Rows = filas1 'Número de columnas, contando la cabecera
  
    ' Asignar los nombres de las cabeceras y el ancho de las columnas
    With Grid4
        .ColWidth(0) = 0
        .ColWidth(1) = 1400
        .TextMatrix(0, 1) = "CONSECUTIVO"
        .TextMatrix(1, 1) = "COORDINADO"
        .TextMatrix(2, 1) = "MODELO"
        .TextMatrix(3, 1) = "CLAVE TELA"
        .TextMatrix(4, 1) = "PRENDA"
        .TextMatrix(5, 1) = "COLOR"
        .TextMatrix(6, 1) = "FOLIO"
    End With

    Dim i As Integer
    i = 7
    While Not mi_recordset.EOF
        Grid4.TextMatrix(i, 0) = Label17  'Nombre Empleado
        mi_recordset.MoveNext
        i = i + 1
    Wend
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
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

            If MSFlexGrid.Col > MSFlexGrid.FixedCols Then
                MSFlexGrid.Col = MSFlexGrid.Col - 1
            End If

            MSFlexGrid.CellBackColor = &H93BE89

        Case 39      ' Anterior.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.Col < MSFlexGrid.Cols - 1 Then
                MSFlexGrid.Col = MSFlexGrid.Col + 1
            End If

            MSFlexGrid.CellBackColor = &H93BE89

    End Select

End Sub

Sub MSFlexGridEdit(MSFlexGrid As Control, Edt As Control, KeyAscii As Integer)

    ' Usar el carácter escrito.
    Select Case KeyAscii

            ' Un espacio significa modificar el texto actual.
        Case 0 To 32
            Edt = MSFlexGrid
            Edt.SelStart = 1000

            ' Otro carácter reemplaza el texto actual.
        Case Else

            If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                Edt = Chr(KeyAscii)
                Edt.SelStart = 1
            Else
                KeyAscii = 0
                Exit Sub
            End If

    End Select
    
    ' Mostrar Edt en la posición correcta.
    Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
    
    Edt.Visible = True
    Edt.SetFocus
End Sub

Private Sub Grid2_Click()
    ' Cuando se hace un sólo click en otra columna,
    ' asigna el valor seleccionado del text3
    'AsignarCelda
    Dim suma As Integer, s As Integer
    
    Grid2.CellBackColor = &H93BE89
    
    If raton = 1 Then
        PintaGrid
    Else

        If Grid2.ROW = Grid2.Rows - 1 And Grid2.Col = Grid2.Cols - 1 Then

            For s = 2 To Grid2.Cols - 2

                If Grid2.TextMatrix(Grid2.ROW, s) = "" Or Grid2.TextMatrix(Grid2.ROW, s) = " " Then
                    suma = suma + 0
                Else
                    suma = suma + Grid2.TextMatrix(Grid2.ROW, s)
                End If

            Next s

            Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = suma
        End If
    End If

End Sub

Private Sub PintaGrid()
    Dim suma As Integer, s As Integer
    'Este Procedimiento sirve para pintar en el grid2 & _
     la cantidad que esta escrita en el text3
    
    'Pone la Cantidad del text3 en la celda seleccionada
    'Entra al procedimiento
    OcultarControles
    
    'Ademas este procedimiento sirve para sumar la ultima & _
     fila o columna en donde dice SUMA, es decir si la celda & _
     que se selecciono es diferente de la ultima celda tanto & _
     de la columna o de la fila entonces solo pinta la celda & _
     con lo que contiene el text3 y si no Realiza todo el & _
     ciclo de la suma de la columna o fila seleccionada.
    
    suma = 0

    If Grid2.TextMatrix(Grid2.ROW, 1) <> Space(10) & "TOTALES" Then
        If Grid2.TextMatrix(6, Grid2.Col) <> "TOTALES" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Text3.Text
        Else

            For s = 2 To Grid2.Cols - 2

                If Grid2.TextMatrix(Grid2.ROW, s) = "" Or Grid2.TextMatrix(Grid2.ROW, s) = " " Then
                    suma = suma + 0
                Else
                    suma = suma + Grid2.TextMatrix(Grid2.ROW, s)
                End If

            Next s

            Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = suma
        End If

    Else

        For s = 7 To Grid2.Rows - 2

            If Grid2.TextMatrix(s, Grid2.Col) = "" Or Grid2.TextMatrix(s, Grid2.Col) = " " Then
                suma = suma + 0
            Else
                suma = suma + Grid2.TextMatrix(s, Grid2.Col)
            End If

        Next s

        Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = suma
    End If

End Sub

Private Sub Grid2_DblClick()

    ' Editar al hacer dobleclick siempre y cuando
    ' NO sea la de fila de los totales
    If Grid2.TextMatrix(Grid2.ROW, 1) <> Space(10) & "TOTALES" Then
        If Grid2.TextMatrix(6, Grid2.Col) <> "TOTALES" Then
            
            MSFlexGridEdit Grid2, Text2, 32 ' Simula un espacio.
        
        End If
    End If

End Sub

Private Sub Grid2_KeyDown(KeyCode As Integer, Shift As Integer)

    ' Editar si se pulsa F2
    If KeyCode = vbKeyF2 Then
        'Instrucción de Procedimiento
    End If

End Sub

Private Sub Grid2_KeyPress(KeyAscii As Integer)
    
    ' Si se pulsa Intro, editar la celda
    If Grid2.TextMatrix(Grid2.ROW, 1) <> Space(10) & "TOTALES" Then
        If Grid2.TextMatrix(6, Grid2.Col) <> "TOTALES" Then
            
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Text2, KeyAscii
            End If
            
        End If
    End If

End Sub

Private Sub Grid2_KeyUp(KeyCode As Integer, Shift As Integer)
    'copiar y pegar en un flexgrid
    Dim s As String
    Dim i As Integer, J As Integer
    
    Select Case KeyCode

            ' Copy
        Case vbKeyC And Shift = 2 ' Control + C
            s = ""

            With Grid2

                'almacenamos la region seleecionada a un string
                'para que funcione en el formato del grid las colummas
                'van separadas por tab's y los renglones por CrLf
                For i = .ROW To .RowSel
                    For J = .Col To .ColSel

                        If J > .Col Then s = s & vbTab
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
                    For J = .Col To .ColSel

                        If J > .Col Then s = s & vbTab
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

Private Sub Grid2_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
    'Este procedimiento sirve para saber que boton & _
     del raton se esta apretando.
    raton = Button
End Sub

Sub grid2_GotFocus()

    If Text2.Visible = True Then
        Grid2 = Text2
        Text2.Visible = False
    Else

        If Text2.Visible = False Then
            Exit Sub
        End If
    End If

End Sub

Sub grid2_LeaveCell()
    
    If Grid2.Rows - 1 = Grid2.ROW Then
        
        If Grid2.Rows - 1 = Grid2.ROW And Grid2.Cols - 1 = Grid2.Col Then
            Grid2.CellBackColor = &HCCAE09
        Else
            Grid2.CellBackColor = &HA6AEAB '&HCCAE09
        End If
            
    ElseIf Grid2.Col = Grid2.Cols - 1 Then
        
        If Grid2.Rows - 1 = Grid2.ROW And Grid2.Cols - 1 = Grid2.Col Then
            Grid2.CellBackColor = &HCCAE09
            
        ElseIf Trim(Grid2.TextMatrix(Grid2.ROW, Grid2.Col)) = "Consec." Then
        
        ElseIf Trim(Grid2.TextMatrix(Grid2.ROW, Grid2.Col)) = "Coordinado" Then
        
        ElseIf Trim(Grid2.TextMatrix(Grid2.ROW, Grid2.Col)) = "Modelo" Then
            
        ElseIf Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = "Clave Tela" Then
            
        ElseIf Trim(Grid2.TextMatrix(Grid2.ROW, Grid2.Col)) = "Prenda" Then
        
        ElseIf Trim(Grid2.TextMatrix(Grid2.ROW, Grid2.Col)) = "Color" Then
        
        ElseIf Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = "TOTALES" Then
        
        Else
            Grid2.CellBackColor = &HA6AEAB '&HCCAE09
        End If
        
    ElseIf Trim(Grid2.TextMatrix(1, Grid2.Col)) = "Coordinado" Then
        
    Else
                
        If Grid2.TextMatrix(1, Grid2.Col) = 1 Then
    
            Grid2.CellBackColor = &HA68CF0
        
        ElseIf Grid2.TextMatrix(1, Grid2.Col) = 2 Then
        
            Grid2.CellBackColor = &H96C8D8
        
        ElseIf Grid2.TextMatrix(1, Grid2.Col) = 3 Then
        
            Grid2.CellBackColor = &HADABFE
        
        ElseIf Grid2.TextMatrix(1, Grid2.Col) = 4 Then
        
            Grid2.CellBackColor = &HC4CECA
        
        ElseIf Grid2.TextMatrix(1, Grid2.Col) = 5 Then
        
            Grid2.CellBackColor = &HC5B4DB
        
        ElseIf Grid2.TextMatrix(1, Grid2.Col) = 6 Then
        
            Grid2.CellBackColor = &HB8D8C2
        
        ElseIf Grid2.TextMatrix(1, Grid2.Col) = 7 Then
        
            Grid2.CellBackColor = &H8EB1FE
        
        ElseIf Grid2.TextMatrix(1, Grid2.Col) = 8 Then
        
            Grid2.CellBackColor = &HBADAE2
        
        ElseIf Grid2.TextMatrix(1, Grid2.Col) = 9 Then
        
            Grid2.CellBackColor = &HD3AEA5
        
        ElseIf Grid2.TextMatrix(1, Grid2.Col) = 10 Then
        
            Grid2.CellBackColor = &H4A69E3
            
        Else
        
        End If
    
    End If
    
    If Text2.Visible = True Then
        Grid2 = Text2
        Text2.Visible = False
    Else

        If Text2.Visible = False Then
            Exit Sub
        End If
    End If

End Sub

Private Sub Grid2_Scroll()

    ' Comprobar si la columna en la que está el control está visible
    ' si es así, ocultar los controles
    '
    If Grid2.ColIsVisible(Grid2.Col) = False Then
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

Private Sub Grid2_SelChange()
    Grid2.CellBackColor = &H93BE89
End Sub

Private Sub SiguienteCelda()

    If Grid2.Col < Grid2.Cols - 2 Then
        Grid2.Col = Grid2.Col + 1
    Else
        Grid2.Col = 2

        If Grid2.ROW < Grid2.Rows - 1 Then
            Grid2.ROW = Grid2.ROW + 1
        End If
    End If

End Sub

Private Sub OcultarControles()
    ' Ocultar los controles de edición
    ' (aunque son pocos, se pueden ampliar y así es más fácil saber dónde
    ' poner el código para ocultarlos)
    Text2.Visible = False
End Sub

Private Sub Text2_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text2, KeyCode, Shift
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)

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

    If Not CierreProd(Text1.Text, mi_conexion, mi_recordset, Error) Then 'Valida si el pedido ha sido cerrado por producción
        If Not CierreExp(Text1.Text, mi_conexion, mi_recordset, Error) Or oUsuario.EditarPedCerradoPorExp Then 'Valida si el pedido ha sido cerrado por el departamento de expedientes
    
            If Left(cmdAgregar.Caption, 8) = "&Agregar" Then
                Dim i As Integer
                'Consulta para saber si se ha capturado & _
                 antes la lista de personal
            
                Error = False
                Call usersesion.Consulta("Execute Consulta214 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)
            
                'Si no se ha capturado la lista de personal
                If mi_recordset.BOF Then
                    MsgBox "No hay datos del personal, verifique si ha capturado la lista de personal anteriormente", vbCritical, "Error al buscar el Pedido"
                    Text1.Text = ""
                    Text1.SetFocus
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                
                Else
                    'Si ya se captura la lista de personal
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                
                    'Consulta para saber si el No. de pedido existe
                
                    Error = False
                    Call usersesion.Consulta("Execute Consulta215 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)
                
                    Set Label3.DataSource = mi_recordset
                    Label3.DataField = "NoPedido"
                
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                
                    'Consulta para saber si no ha sido capturado & _
                     ya el concentrado
                
                    Error = False
                    Call usersesion.Consulta("Execute Consulta216 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)
                
                    Set Label9.DataSource = mi_recordset
                    Label9.DataField = "NoPedido"
                
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                
                    If Text1.Text = "" Then
                        MsgBox "Introduce un numero de Pedido", vbExclamation + vbOKOnly
                        Text1.Text = ""
                        Text1.SetFocus
                    Else
                        'Si el pedido existe y no ha sido & _
                         Capturado el concentrado

                        If Label3 <> "" And Label9 = "" Then
                            cmdAgregar.Caption = "Cancelar"
                            cmdAgregar.Picture = Picture3.Picture
                            cmdAgregar.ToolTipText = "Cancelar"
                            Text1.Locked = True
                            Text3.Enabled = True
                            BotonesAgregar
                            Grid2.Enabled = True
                            Text3.SetFocus
                            CabeceraGrid
                            Grid2.Visible = True
                
                            Grid2.ROW = Grid2.ROW
                            Grid2.Col = Grid2.Col
                    
                        Else
                            MsgBox "El No. de Pedido no existe o ya hay datos capturados, verifica que la tabla de personal no tenga datos.", vbCritical, "Error al Agregar el No. de Pedido"
                            Text1.Text = ""
                            Text1.SetFocus
                        End If
                    End If
                End If
            
                'Si se desea Cancelar se cambian las propiedades de los controles
            ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                'Se cambia de nombre este botón y la imagen
                cmdAgregar.Caption = "&Agregar"
                cmdAgregar.Picture = Picture1.Picture
                cmdAgregar.ToolTipText = "Agregar un Registro"
                Text1.Text = ""
                Text2.Text = ""
                Text3.Text = ""
                Text1.Locked = False
                Text3.Enabled = False
                BotonesInicial
                OcultarControles
                Text1.SetFocus
            
                Grid2.Clear
                Grid2.Enabled = False
                Grid2.Visible = False
            End If

        Else
            MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & "          ¡ El Pedido fue cerrado por el departamento de EXPEDIENTES !", vbCritical, "Acceso Denegado"
            Text1.Text = ""
            Text1.SetFocus
        End If

    Else
        MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & "          ¡ El Pedido fue cerrado por el departamento de PRODUCCIÓN !", vbCritical, "Acceso Denegado"
        Text1.Text = ""
        Text1.SetFocus
    End If

End Sub

Private Sub cmdBuscar_Click()

    If Not CierreProd(Text1.Text, mi_conexion, mi_recordset, Error) Then 'Valida si el pedido ha sido cerrado por producción
        If Not CierreExp(Text1.Text, mi_conexion, mi_recordset, Error) Or oUsuario.EditarPedCerradoPorExp Then 'Valida si el pedido ha sido cerrado por el departamento de expedientes
        
            If Text1.Text = "" Then
                MsgBox "Introduce un numero de Pedido a buscar", vbExclamation + vbOKOnly
                Text1.SetFocus
            Else

                If Left(cmdBuscar.Caption, 7) = "&Buscar" Then
                    NoPedido = Text1.Text
                 
               
                    Error = False
                    Call usersesion.Consulta("Execute Consulta217 '" & Text1 & "'", mi_conexion, mi_recordset, Error, False)
                   
                    If mi_recordset.BOF Then
                        MsgBox "El Pedido No: " & NoPedido & " que busca no existe", vbCritical, "Error al buscar el Pedido"
                        Text1.Text = ""
                        Text1.SetFocus
                        mi_recordset.Close
                        Set mi_recordset = Nothing
                    Else
                        mi_recordset.Close
                        Set mi_recordset = Nothing

                        cmdBuscar.Caption = "Cancelar"
                        cmdBuscar.Picture = Picture3.Picture
                        cmdBuscar.ToolTipText = "Cancelar"
                        Text1.Locked = True
                        Text3.Enabled = True
                        Grid2.Enabled = True
                        CabeceraGrid
                        CargaGrid2
                        BotonesModificar
                        Grid2.Visible = True
                        Text3.SetFocus
                    End If

                    'Si se desea Cancelar se cambian las propiedades de los controles
                ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                    'Se cambia de nombre este botón y la imagen
                    cmdBuscar.Caption = "&Buscar"
                    cmdBuscar.Picture = Picture2.Picture
                    cmdBuscar.ToolTipText = "Buscar un Registro"
                    Text1.Text = ""
                    Text2.Text = ""
                    Text3.Text = ""
                    Text1.Locked = False
                    Text3.Enabled = False
                    BotonesInicial
                    OcultarControles
                    Text1.SetFocus
                    Grid2.Clear
                    Grid2.Enabled = False
                    Grid2.Visible = False
                End If
            End If

        Else
            MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & "          ¡ El Pedido fue cerrado por el departamento de EXPEDIENTES !", vbCritical, "Acceso Denegado"
            Text1.Text = ""
            Text1.SetFocus
        End If

    Else
        MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & "          ¡ El Pedido fue cerrado por el departamento de PRODUCCIÓN !", vbCritical, "Acceso Denegado"
        Text1.Text = ""
        Text1.SetFocus
    End If

End Sub

Public Sub CargaGrid2()
    'Procedimiento que sirve para cargar el grid2 o la tabla & _
     con los valores de la bd
    Dim temp As Integer
    Dim i    As Integer

    Error = False
    Call usersesion.Consulta("Execute Consulta218 '" & Text1 & "'", mi_conexion, mi_recordset, Error, False)
    
    Set Label10.DataSource = mi_recordset
    Label10.DataField = "NoFolio"
    Set Label11.DataSource = mi_recordset
    Label11.DataField = "CanEsp"
    
    Dim a As Integer
    
    i = 7
    a = 2
    While Not mi_recordset.EOF

        If Not IsNull(Label11) And Label11 <> "" And Label11 <> 0 Then
            If Grid2.TextMatrix(i, 0) = Label10 Then
                Grid2.TextMatrix(i, a) = Label11  'CanPren asignado a cada consecutivo
                a = a + 1
            End If

        Else

            If Grid2.TextMatrix(i, 0) = Label10 Then
                Grid2.TextMatrix(i, a) = ""  'CanPren asignado a cada consecutivo
                a = a + 1
            End If
        End If
            
        mi_recordset.MoveNext
            
        If Grid2.TextMatrix(i, 0) <> Label10 Then
            i = i + 1
            a = 2
        End If

    Wend
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    Grid2.ROW = Grid2.ROW
    Grid2.Col = Grid2.Col

End Sub

Private Sub cmdGuardar_Click()

    If Not CierreProd(Text1.Text, mi_conexion, mi_recordset, Error) Then 'Valida si el pedido ha sido cerrado por producción
        If Not CierreExp(Text1.Text, mi_conexion, mi_recordset, Error) Or oUsuario.EditarPedCerradoPorExp Then 'Valida si el pedido ha sido cerrado por el departamento de expedientes
    
            Dim i As Long
            Dim a As Integer
    
            If Text1.Text = "" Or cmdBuscar.Enabled = True Then
                MsgBox "Verifique que ha ingresado todos los datos", vbExclamation, "Aviso"
                Text1.SetFocus
            Else

                If Text2.Visible = True Then
                    If Text2.Text = "" Then
                        Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = 0
                    Else
                        Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Text2.Text
                    End If
                End If
            
                'Entrar al Procedimiento
                OcultarControles
            
                'Consulta para saber que el concentrado no haya sido guardado ya
            
                Error = False
                Call usersesion.Consulta("Execute Consulta219 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)

                Set Label12.DataSource = mi_recordset
                Label12.DataField = "NoPedido"
            
                mi_recordset.Close
                Set mi_recordset = Nothing
            
                'Si ya esta guardado
                If Label12 <> "" Then
                    MsgBox ("El No. de Pedido ya existe, no se puede Guardar"), vbCritical, "Error al Guardar el Pedido"
                Else
                    'Si no esta guardado, empieza el procedimiento & _
                     de guardado
                    ExportarExcel
                
                    'Aparece la Pantalla de Proceso
                    FProceso.Visible = True
                    LbProceso.Caption = " Espere un momento mientra se guarda el concentrado especial."
                    LbCaso.Caption = "Guardando..."
                    Set_Barra
                    RegTot = filas - 2
                
                    'Barra de Estado del porcentaje que se & _
                     va recorriendo de acuerdo al guardado

                    For i = 7 To filas - 2

                        If i < filas - 1 Then
                            DibujaBarra (i / RegTot)
                        End If
                    
                        'Ciclo para insertar registros
                        For a = 2 To columnas - 2

                            If Grid2.TextMatrix(i, a) = "" Or Grid2.TextMatrix(i, a) = " " Then
                                Grid2.TextMatrix(i, a) = 0
                                'Comando para insertar un registro
                             
                                Inserta = "Execute Agregar37 "
                                Inserta = Inserta & "'" & Text1.Text & "',"
                                Inserta = Inserta & "" & Grid2.TextMatrix(i, 0) & ","
                                Inserta = Inserta & "" & Grid2.TextMatrix(0, a) & ","
                                Inserta = Inserta & "" & Grid2.TextMatrix(i, a) & ","
                                Inserta = Inserta & "" & oUsuario.UsuarioId & ""
                                
                                Error = False
                                registro = 0
                                Set mi_comando = Nothing
                                'Comando que inserta la nueva Tela en la bd
                                Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
                            
                                If Error = True Then
                            
                                    'Elimina los datos de TPedXMod
                                
                                    Elimina = "Execute Eliminar21 '" & Text1 & "'"
                                
                                    Error = False
                                    registro = 0
                                    Set mi_comando = Nothing
                                    'Comando que inserta la nueva Tela en la bd
                                    Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                
                                    Call MyError.MensajeError
                                                   
                                    FProceso.Visible = False
                                
                                    Exit Sub
                                End If
                            
                            Else
                                'Comando para insertar un registro
                            
                                Inserta = "Execute Agregar38 "
                                Inserta = Inserta & "'" & Text1.Text & "',"
                                Inserta = Inserta & "" & Grid2.TextMatrix(i, 0) & ","
                                Inserta = Inserta & "" & Grid2.TextMatrix(0, a) & ","
                                Inserta = Inserta & "" & Grid2.TextMatrix(i, a) & ","
                                Inserta = Inserta & "" & oUsuario.UsuarioId & ""
                                
                                Error = False
                                registro = 0
                                Set mi_comando = Nothing
                                'Comando que inserta la nueva Tela en la bd
                                Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
                            
                                If Error = True Then
                            
                                    'Elimina los datos de TPedXMod
                                
                                    Elimina = "Execute Eliminar22 '" & Text1 & "'"
                                
                                    Error = False
                                    registro = 0
                                    Set mi_comando = Nothing
                                    'Comando que inserta la nueva Tela en la bd
                                    Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                
                                    Call MyError.MensajeError
                                                                  
                                    FProceso.Visible = False
                                
                                    Exit Sub
                                End If
                            
                            End If

                        Next
                    Next
                
                    'La pantalla del proceso se oculta
                    FProceso.Visible = False
                
                    If registro > 0 Then
                        MsgBox "El registro se ha insertado", vbInformation + vbOKOnly
                        Text1.Text = ""
                        Text2.Text = ""
                        Text3.Text = ""
                        Text1.Locked = False
                        Text3.Enabled = False
                        OcultarControles
                        Text1.SetFocus
                
                        Grid2.Clear
                        Grid2.Enabled = False
                        Grid2.Visible = False
                        cmdAgregar.Caption = "&Agregar"
                        cmdAgregar.Picture = Picture1.Picture
                        cmdAgregar.ToolTipText = "Agregar un Registro"
                        BotonesInicial
                    End If
                End If
            End If

        Else
            MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & "          ¡ El Pedido fue cerrado por el departamento de EXPEDIENTES !", vbCritical, "Acceso Denegado"
            Text1.Text = ""
            Text1.SetFocus
        End If

    Else
        MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & "          ¡ El Pedido fue cerrado por el departamento de PRODUCCIÓN !", vbCritical, "Acceso Denegado"
        Text1.Text = ""
        Text1.SetFocus
    End If

End Sub

Private Sub cmdModificar_Click()

    If Not CierreProd(Text1.Text, mi_conexion, mi_recordset, Error) Then 'Valida si el pedido ha sido cerrado por producción
        If Not CierreExp(Text1.Text, mi_conexion, mi_recordset, Error) Or oUsuario.EditarPedCerradoPorExp Then 'Valida si el pedido ha sido cerrado por el departamento de expedientes
    
            If Text1.Text = "" Or cmdAgregar.Enabled = True Then
                MsgBox "Verifique que exista el No. de Pedido y que contenga datos", vbExclamation, "Aviso"
            Else
                Dim i As Integer
            
                If Text2.Visible = True Then
                    If Text2.Text = "" Then
                        Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = 0
                    Else
                        Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Text2.Text
                    End If
                End If
            
                'Entrar a los procedimientos
                OcultarControles
                ExportarExcel
                CabeceraGrid4
                llenaGrid4
                Grid4.Rows = Grid4.Rows
            
                Dim a As Integer
            
                FProceso.Visible = True
                LbProceso.Caption = " Espere un momento mientra se modifica el concentrado especial."
                LbCaso.Caption = "Modificando..."
                Set_Barra
                RegTot = Grid2.Rows - 2
            
                'Barra de estado del porcentaje
                For i = 7 To filas - 2
                
                    If i < filas - 1 Then
                        DibujaBarra (i / RegTot)
                    End If
                
                    'Ciclo para actualizar registros
                    If Grid4.Rows > i Then

                        For a = 2 To columnas1 - 1

                            If Grid4.TextMatrix(i, a) <> "" Then
                                If Grid2.TextMatrix(i, a) = "" Or Grid2.TextMatrix(i, a) = " " Then
                                    Grid2.TextMatrix(i, a) = 0
                                
                                    Actualiza = "Execute Actualizar46 "
                                    Actualiza = Actualiza & "'" & Text1.Text & "',"
                                    Actualiza = Actualiza & "" & Grid4.TextMatrix(i, 0) & ","
                                    Actualiza = Actualiza & "" & Grid4.TextMatrix(0, a) & ","
                                    Actualiza = Actualiza & "" & Grid2.TextMatrix(i, a) & ","
                                    Actualiza = Actualiza & "" & oUsuario.UsuarioId & ""
                                    
                                    Error = False
                                    registro = 0
                                    Set mi_comando = Nothing
                                    'Comando que actualiza la Tela en la bd
                                    Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
                                
                                    If Error = True Then
                                    
                                        Call MyError.MensajeError
                                    
                                        FProceso.Visible = False
                                    
                                        Exit Sub
                                    End If
                                
                                Else
                                    'Comando para actualizar un registro
                                
                                    Actualiza = "Execute Actualizar47 "
                                    Actualiza = Actualiza & "'" & Text1.Text & "',"
                                    Actualiza = Actualiza & "" & Grid4.TextMatrix(i, 0) & ","
                                    Actualiza = Actualiza & "" & Grid4.TextMatrix(0, a) & ","
                                    Actualiza = Actualiza & "" & Grid2.TextMatrix(i, a) & ","
                                    Actualiza = Actualiza & "" & oUsuario.UsuarioId & ""
                                    
                                    Error = False
                                    registro = 0
                                    Set mi_comando = Nothing
                                    'Comando que actualiza la Tela en la bd
                                    Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
                                
                                    If Error = True Then
                                    
                                        Call MyError.MensajeError
                                    
                                        FProceso.Visible = False
                                    
                                        Exit Sub
                                    End If
                                
                                End If

                            Else

                                'Comando para insertar un registro
                                If Grid2.TextMatrix(i, a) = "" Or Grid2.TextMatrix(i, a) = " " Then
                                    Grid2.TextMatrix(i, a) = 0
                                 
                                    Inserta = "Execute Agregar39 "
                                    Inserta = Inserta & "'" & Text1.Text & "',"
                                    Inserta = Inserta & "" & Grid2.TextMatrix(i, 0) & ","
                                    Inserta = Inserta & "" & Grid2.TextMatrix(0, a) & ","
                                    Inserta = Inserta & "" & Grid2.TextMatrix(i, a) & ","
                                    Inserta = Inserta & "" & oUsuario.UsuarioId & ""
                                    
                                    Error = False
                                    registro = 0
                                    Set mi_comando = Nothing
                                    'Comando que inserta la nueva Tela en la bd
                                    Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
                                 
                                    If Error = True Then
                                    
                                        Call MyError.MensajeError
                                    
                                        FProceso.Visible = False
                                    
                                        Exit Sub
                                    End If
                                 
                                Else
                                
                                    Inserta = "Execute Agregar40 "
                                    Inserta = Inserta & "'" & Text1.Text & "',"
                                    Inserta = Inserta & "" & Grid2.TextMatrix(i, 0) & ","
                                    Inserta = Inserta & "" & Grid2.TextMatrix(0, a) & ","
                                    Inserta = Inserta & "" & Grid2.TextMatrix(i, a) & ","
                                    Inserta = Inserta & "" & oUsuario.UsuarioId & ""
                                    
                                    Error = False
                                    registro = 0
                                    Set mi_comando = Nothing
                                    'Comando que inserta la nueva Tela en la bd
                                    Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
                                
                                    If Error = True Then
                                    
                                        Call MyError.MensajeError
                                    
                                        FProceso.Visible = False
                                    
                                        Exit Sub
                                    End If
                                
                                End If
                            End If

                        Next

                    Else

                        'Ciclo para insertar registros
                        For a = 2 To columnas - 2

                            If Grid2.TextMatrix(i, a) = "" Or Grid2.TextMatrix(i, a) = " " Then
                                Grid2.TextMatrix(i, a) = 0
                                'Comando para insertar un registro
                            
                                Inserta = "Execute Agregar41 "
                                Inserta = Inserta & "'" & Text1.Text & "',"
                                Inserta = Inserta & "" & Grid2.TextMatrix(i, 0) & ","
                                Inserta = Inserta & "" & Grid2.TextMatrix(0, a) & ","
                                Inserta = Inserta & "" & Grid2.TextMatrix(i, a) & ","
                                Inserta = Inserta & "" & oUsuario.UsuarioId & ""
                                
                                Error = False
                                registro = 0
                                Set mi_comando = Nothing
                                'Comando que inserta la nueva Tela en la bd
                                Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
                            
                                If Error = True Then
                                
                                    Call MyError.MensajeError
                                
                                    FProceso.Visible = False
                                
                                    Exit Sub
                                End If
                            
                            Else
                                'Comando para insertar un registro
                            
                                Inserta = "Execute Agregar42 "
                                Inserta = Inserta & "'" & Text1.Text & "',"
                                Inserta = Inserta & "" & Grid2.TextMatrix(i, 0) & ","
                                Inserta = Inserta & "" & Grid2.TextMatrix(0, a) & ","
                                Inserta = Inserta & "" & Grid2.TextMatrix(i, a) & ","
                                Inserta = Inserta & "" & oUsuario.UsuarioId & ""
                                
                                Error = False
                                registro = 0
                                Set mi_comando = Nothing
                                'Comando que inserta la nueva Tela en la bd
                                Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
                            
                                If Error = True Then
                                
                                    Call MyError.MensajeError
                                
                                    FProceso.Visible = False
                                
                                    Exit Sub
                                End If
                            
                            End If

                        Next

                    End If

                Next
            
                'La pantalla del proceso se oculta
                FProceso.Visible = False
            
                If LabelUsu = "Asis. Prod" Or LabelUsu = "ProdExp" Or LabelUsu = "Producción" Then
                
                Else
                
                    'Consulta para saber si se han calculado & _
                     totales en la Pantalla de totales
                
                    Error = False
                    Call usersesion.Consulta("Execute Consulta220 '" & Text1 & "'", mi_conexion, mi_recordset, Error, False)
    
                    Set Label3.DataSource = mi_recordset
                    Label3.DataField = "NoPedido"
                
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                
                    If Label22 <> "" Then
                        Elimina = "Execute Eliminar23 '" & Text1 & "'"
                        
                        Error = False
                        registro = 0
                        Set mi_comando = New ADODB.Command
                        Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                        
                        MsgBox "Vuelve a ejecutar el proceso de Totales X R. Social.", vbInformation, "Uniformes Altima"
                    End If
                End If
            
                If registro > 0 Then
                    Grid4.Clear
                    MsgBox "El registro ha sido modificado", vbInformation + vbOKOnly
                    Text1.Text = ""
                    Text2.Text = ""
                    Text3.Text = ""
                    Text1.Locked = False
                    Text3.Enabled = False
                    OcultarControles
                    Grid2.Clear
                    Grid2.Enabled = False
                    Grid2.Visible = False
                    cmdBuscar.Caption = "&Buscar"
                    cmdBuscar.Picture = Picture2.Picture
                    cmdBuscar.ToolTipText = "Buscar un Registro"
                    BotonesInicial
                    Text1.SetFocus
                End If
            End If

        Else
            MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & "          ¡ El Pedido fue cerrado por el departamento de EXPEDIENTES !", vbCritical, "Acceso Denegado"
            Text1.Text = ""
            Text1.SetFocus
        End If

    Else
        MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & "          ¡ El Pedido fue cerrado por el departamento de PRODUCCIÓN !", vbCritical, "Acceso Denegado"
        Text1.Text = ""
        Text1.SetFocus
    End If

End Sub

Public Sub llenaGrid4()
    Dim i As Integer
    
    Error = False
    Call usersesion.Consulta("Execute Consulta221 '" & Text1 & "'", mi_conexion, mi_recordset, Error, False)

    Set Label18.DataSource = mi_recordset
    Label18.DataField = "NoFolio"
    Set Label19.DataSource = mi_recordset
    Label19.DataField = "CanEsp"
    
    Dim a As Integer
    
    i = 7
    a = 2
    While Not mi_recordset.EOF

        If Not IsNull(Label19) And Label19 <> "" Then
            If Grid4.TextMatrix(i, 0) = Label18 Then
                Grid4.TextMatrix(i, a) = Label19  'CanPren asignado a cada consecutivo
                a = a + 1
            End If

        Else
            Label19 = ""

            If Grid4.TextMatrix(i, 0) = Label18 Then
                Grid4.TextMatrix(i, a) = Label19  'CanPren asignado a cada consecutivo
                a = a + 1
            End If
        End If
            
        mi_recordset.MoveNext
            
        If Grid4.TextMatrix(i, 0) <> Label18 Then
            i = i + 1
            a = 2
        End If

    Wend
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

Public Sub ExportarExcel()
    Dim xlsApp    As Object
    Dim xlsWkBook As Object
    Dim xlsWkHoja As Object
    Dim iFila     As Integer, IColumna As Integer
    
    'Creamos el objeto de instancia de Excel y sus propiedades
    Set xlsApp = CreateObject("Excel.Application")
    Set xlsWkBook = xlsApp.Workbooks.Add
    Set xlsWkHoja = xlsWkBook.Worksheets(1)

    'Poner los margenes al doc. de excel
    With xlsApp.ActiveSheet.PageSetup
        .LeftMargin = .Application.CentimetersToPoints(1)
        .RightMargin = .Application.CentimetersToPoints(1)
        .TopMargin = .Application.CentimetersToPoints(1)
        .BottomMargin = .Application.CentimetersToPoints(1)
    End With
    
    'Aparece la pantalla de proceso
    FProceso.Visible = True
    Set_Barra
    LbProceso.Caption = " Espere mientras se hace un respaldo de los datos en un documento de Excel."
    LbCaso.Caption = "Exportando..."
    
    'Vamos leyendo el gris y lo vamos insertando en la hoja de excel
    For iFila = 0 To Grid2.Rows - 2
            
        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado

        If iFila < Grid2.Rows Then
            DibujaBarra (iFila / Grid2.Rows)
        End If
        
        For IColumna = 1 To Grid2.Cols - 2
            xlsWkHoja.Cells(iFila + 1, IColumna + 1) = Grid2.TextMatrix(iFila, IColumna) 'Agregamos el dato del grid a la celda de excel
            xlsWkHoja.Cells(iFila + 1, IColumna + 1).HorizontalAlignment = 3 'Centrar la celda horizontalmente
            xlsWkHoja.Cells(iFila + 1, IColumna + 1).VerticalAlignment = 2 'Centrar la celda verticalmente
            xlsWkHoja.Cells(iFila + 1, IColumna + 1).Borders.LineStyle = 1 'Estilo del borde y linea
            
        Next IColumna
    Next iFila

    'Automatiza el ancho y largo de las celdas
    xlsApp.Selection.CurrentRegion.Columns.AutoFit
    xlsApp.Selection.CurrentRegion.Rows.AutoFit
    
    'Esta intruccion nos sirve para agregar columnas o filas _
     en nuestra hoja de excel
    xlsWkHoja.Rows(1).Insert Shift:=xlDown
    xlsWkHoja.Rows(1).Insert Shift:=xlDown
    xlsWkHoja.Rows(1).Insert Shift:=xlDown
    xlsWkHoja.Rows(1).Insert Shift:=xlDown
    
    'Hacemos nuestro encabezado
    IColumna = (Grid2.Cols)

    iFila = Abs(IColumna / 2)
    xlsWkHoja.Cells(1, iFila) = Me.Caption
    xlsWkHoja.Cells(1, iFila).HorizontalAlignment = 3
    xlsWkHoja.Cells(1, iFila).VerticalAlignment = 2
    
    xlsWkHoja.Cells(3, 2) = "Pedido:"
    xlsWkHoja.Cells(3, 3) = Text1.Text
    xlsWkHoja.Cells(3, 2).HorizontalAlignment = 3
    xlsWkHoja.Cells(3, 2).VerticalAlignment = 2
    xlsWkHoja.Cells(3, 3).HorizontalAlignment = 3
    xlsWkHoja.Cells(3, 3).VerticalAlignment = 2
        
    'Desplgamos y abrimos el doc. de excel y los controles
    xlsApp.Visible = True
    
    ' limpiamos las referencias de Excel
    Set xlsWkBook = Nothing
    Set xlsWkHoja = Nothing
    Set xlsApp = Nothing
    
    'Se oculta la pantalla de status
    FProceso.Visible = False
End Sub

Private Sub cmdEliminar_Click()

    If Not CierreProd(Text1.Text, mi_conexion, mi_recordset, Error) Then 'Valida si el pedido ha sido cerrado por producción
        If Not CierreExp(Text1.Text, mi_conexion, mi_recordset, Error) Or oUsuario.EditarPedCerradoPorExp Then 'Valida si el pedido ha sido cerrado por el departamento de expedientes
    
            If Text1.Text = "" Or cmdAgregar.Enabled = True Then
                MsgBox "Verifique que exista el No. de Pedido y que contenga datos", vbExclamation, "Aviso"
            Else
                NoPedido = Text1.Text

                If MsgBox("¿Esta seguro que desea eliminar el registro?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                    'Contraseña de acceso para poder elimnar el registro
                    Dim Borra As String

                    Do
                        Borra = UCase(InputBox("Ingresa  tu  clave  para  que  puedas  realizar  la  acción  de  eliminar", Space(22) & "¡Uniformes Altima ! "))

                        If Borra <> "CLEARDAT" Then
                            MsgBox "Tu clave no es valida, intentalo de nuevo o Cancela", vbCritical, "Clave Incorrecta"
                        End If

                    Loop Until Trim(Borra) = "" Or Trim(Borra) = "CLEARDAT"
                     
                    If Trim(Borra) = "" Then
                        MsgBox "Se ha cancelado la acción para eliminar.", vbExclamation, "Uniformes Altima"
                    ElseIf Trim(Borra) = "CLEARDAT" Then
                
                        OcultarControles
                    
                        Elimina = "Execute Eliminar24 '" & Text1 & "'"
                    
                        Error = False
                        registro = 0
                        Set mi_comando = Nothing
                        'Comando que inserta la nueva Tela en la bd
                        Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                    
                        Text1.Text = ""
                        Text2.Text = ""
                        Text3.Text = ""
                        Text1.Locked = False
                        Text3.Enabled = False
                        OcultarControles
                        Grid2.Clear
                        Grid2.Enabled = False
                        Grid2.Visible = False
                        cmdBuscar.Caption = "&Buscar"
                        cmdBuscar.Picture = Picture2.Picture
                        cmdBuscar.ToolTipText = "Buscar un Registro"
                        BotonesInicial
                        Text1.SetFocus
                    End If
                End If
            End If

        Else
            MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & "          ¡ El Pedido fue cerrado por el departamento de EXPEDIENTES !", vbCritical, "Acceso Denegado"
            Text1.Text = ""
            Text1.SetFocus
        End If

    Else
        MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & "          ¡ El Pedido fue cerrado por el departamento de PRODUCCIÓN !", vbCritical, "Acceso Denegado"
        Text1.Text = ""
        Text1.SetFocus
    End If

End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)

    Dim car As String * 1
    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub cmdCerrar_Click()
    mi_conexion.Close
    Unload Me
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    Dim car As String * 1
    car = Chr(KeyAscii)
    'CONVERTIR A MAYUSCULAS
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub DibujaBarra(ByVal Porcentaje As Double)
    'Procedimiento para ir dibujando el procedimiento & _
     de porcentaje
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

Public Sub Cargar(ByVal vsUsuario As String)
    'Variable que trae al usuario con el que & _
     se va a trabajar y abre la ventana del menu
    oUsuario.Usuario = vsUsuario
    LabelUsu.Caption = oUsuario.Usuario
    Me.Show 'vbModal
End Sub
