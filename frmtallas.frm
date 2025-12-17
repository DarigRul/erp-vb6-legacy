VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form TALLAS 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Toma de Tallas del Personal"
   ClientHeight    =   8490
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11880
   Icon            =   "frmtallas.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8490
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.TextBox Text3 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   3360
      Locked          =   -1  'True
      TabIndex        =   42
      Top             =   720
      Width           =   4215
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cerrar"
      Height          =   735
      Left            =   10920
      Picture         =   "frmtallas.frx":1E72
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Salir de la Ventana"
      Top             =   360
      Width           =   855
   End
   Begin VB.CommandButton cmdEliminar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Eliminar"
      Height          =   735
      Left            =   9840
      Picture         =   "frmtallas.frx":217C
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Eliminar un Registro"
      Top             =   360
      Width           =   855
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   8760
      Picture         =   "frmtallas.frx":25E8
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Modificar el Registro"
      Top             =   360
      Width           =   855
   End
   Begin VB.CommandButton cmdBuscar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Buscar"
      Height          =   735
      Left            =   7680
      Picture         =   "frmtallas.frx":2A3E
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Buscar un Registro"
      Top             =   360
      Width           =   855
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      ForeColor       =   &H80000006&
      Height          =   285
      Left            =   3600
      TabIndex        =   0
      Top             =   240
      Width           =   1335
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6375
      Left            =   120
      TabIndex        =   5
      Top             =   1440
      Width           =   11775
      _ExtentX        =   20770
      _ExtentY        =   11245
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      BackColor       =   14734277
      TabCaption(0)   =   "Captura de Personal"
      TabPicture(0)   =   "frmtallas.frx":2F81
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Image1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Grid2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Grid4"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Frame1"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "FProceso"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Text2"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Text9"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).ControlCount=   7
      Begin VB.TextBox Text9 
         BackColor       =   &H0093BE89&
         Height          =   285
         Left            =   960
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   38
         Top             =   2280
         Width           =   855
      End
      Begin VB.TextBox Text2 
         Alignment       =   2  'Center
         BackColor       =   &H0093BE89&
         ForeColor       =   &H006A6A6A&
         Height          =   285
         Left            =   0
         TabIndex        =   37
         Top             =   2280
         Width           =   855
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
         Left            =   5520
         TabIndex        =   30
         Top             =   1080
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
            Picture         =   "frmtallas.frx":2F9D
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   33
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
               TabIndex        =   34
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
            Picture         =   "frmtallas.frx":4D2F
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   31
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
               TabIndex        =   32
               Top             =   0
               Width           =   735
            End
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbProceso 
            Height          =   615
            Left            =   240
            OleObjectBlob   =   "frmtallas.frx":6AC1
            TabIndex        =   35
            Top             =   360
            Width           =   2655
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbCaso 
            Height          =   255
            Left            =   240
            OleObjectBlob   =   "frmtallas.frx":6B2D
            TabIndex        =   36
            Top             =   1080
            Width           =   2775
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00E0D3C5&
         Height          =   2055
         Left            =   9240
         TabIndex        =   11
         Top             =   4320
         Visible         =   0   'False
         Width           =   2535
         Begin VB.Label Label21 
            AutoSize        =   -1  'True
            Caption         =   "Label21"
            Height          =   195
            Left            =   1680
            TabIndex        =   44
            Top             =   720
            Visible         =   0   'False
            Width           =   570
         End
         Begin VB.Label Label20 
            AutoSize        =   -1  'True
            Caption         =   "Label20"
            Height          =   195
            Left            =   1680
            TabIndex        =   43
            Top             =   480
            Visible         =   0   'False
            Width           =   570
         End
         Begin VB.Label Label5 
            Caption         =   "Label5"
            Height          =   255
            Left            =   240
            TabIndex        =   26
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label6 
            Caption         =   "Label6"
            Height          =   255
            Left            =   240
            TabIndex        =   25
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label7 
            Caption         =   "Label7"
            Height          =   255
            Left            =   240
            TabIndex        =   24
            Top             =   720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label8 
            Caption         =   "Label8"
            Height          =   255
            Left            =   240
            TabIndex        =   23
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label9 
            Caption         =   "Label9"
            Height          =   255
            Left            =   240
            TabIndex        =   22
            Top             =   1200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label10 
            Caption         =   "Label10"
            Height          =   255
            Left            =   240
            TabIndex        =   21
            Top             =   1440
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label11 
            Caption         =   "Label11"
            Height          =   255
            Left            =   240
            TabIndex        =   20
            Top             =   1680
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label12 
            Caption         =   "Label12"
            Height          =   255
            Left            =   960
            TabIndex        =   19
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label13 
            Caption         =   "Label13"
            Height          =   255
            Left            =   960
            TabIndex        =   18
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label14 
            Caption         =   "Label14"
            Height          =   255
            Left            =   960
            TabIndex        =   17
            Top             =   720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label15 
            Caption         =   "Label15"
            Height          =   255
            Left            =   960
            TabIndex        =   16
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label16 
            Caption         =   "Label16"
            Height          =   255
            Left            =   960
            TabIndex        =   15
            Top             =   1200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label17 
            Caption         =   "Label17"
            Height          =   255
            Left            =   960
            TabIndex        =   14
            Top             =   1440
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label18 
            Caption         =   "Label18"
            Height          =   255
            Left            =   960
            TabIndex        =   13
            Top             =   1680
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label19 
            Caption         =   "Label19"
            Height          =   255
            Left            =   1680
            TabIndex        =   12
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
      End
      Begin MSFlexGridLib.MSFlexGrid Grid4 
         Height          =   975
         Left            =   1920
         TabIndex        =   39
         Top             =   2880
         Visible         =   0   'False
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   1720
         _Version        =   393216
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
      Begin MSFlexGridLib.MSFlexGrid Grid2 
         Height          =   6375
         Left            =   0
         TabIndex        =   40
         Top             =   0
         Width           =   11775
         _ExtentX        =   20770
         _ExtentY        =   11245
         _Version        =   393216
         Cols            =   3
         BackColor       =   14734277
         ForeColor       =   6974058
         BackColorFixed  =   13020290
         ForeColorFixed  =   4210752
         BackColorSel    =   12355600
         ForeColorSel    =   16777215
         BackColorBkg    =   14734277
         GridColor       =   4868682
         GridColorFixed  =   4868682
         Redraw          =   -1  'True
         ScrollTrack     =   -1  'True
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
         MouseIcon       =   "frmtallas.frx":6B93
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   6375
         Left            =   0
         Picture         =   "frmtallas.frx":6CF5
         Stretch         =   -1  'True
         Top             =   0
         Width           =   11775
      End
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   9000
      Picture         =   "frmtallas.frx":214B4
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   9
      Top             =   480
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   7920
      Picture         =   "frmtallas.frx":217BE
      ScaleHeight     =   390
      ScaleWidth      =   465
      TabIndex        =   10
      Top             =   480
      Visible         =   0   'False
      Width           =   525
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "frmtallas.frx":21D01
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   29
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
            TextSave        =   "07/11/2015"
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
            TextSave        =   "05:53 p.m."
         EndProperty
      EndProperty
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente:"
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
      Height          =   255
      Left            =   2640
      TabIndex        =   41
      Top             =   720
      Width           =   975
   End
   Begin VB.Image Image7 
      Height          =   855
      Left            =   240
      Picture         =   "frmtallas.frx":21F35
      Stretch         =   -1  'True
      Top             =   240
      Width           =   2265
   End
   Begin VB.Label Letrero 
      Alignment       =   2  'Center
      BackColor       =   &H005563DD&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "TALLAS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   4800
      TabIndex        =   28
      Top             =   1200
      Width           =   7095
   End
   Begin VB.Label Listado 
      Alignment       =   2  'Center
      BackColor       =   &H005563DD&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "LISTADO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   120
      TabIndex        =   27
      Top             =   1200
      Width           =   4695
   End
   Begin VB.Label Label4 
      Caption         =   "Label4"
      Height          =   255
      Left            =   600
      TabIndex        =   8
      Top             =   7920
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label3 
      Caption         =   "Label3"
      Height          =   255
      Left            =   120
      TabIndex        =   7
      Top             =   7920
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
      ForeColor       =   &H006A6A6A&
      Height          =   255
      Left            =   2640
      TabIndex        =   6
      Top             =   240
      Width           =   975
   End
End
Attribute VB_Name = "TALLAS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'********************** PROGRAMA TALLAS DEL PERSONAL ****************************'
'********************************************************************************'
'Descripción: Programa que sirve para la captura de las tallas de personal
'             que se haya capturado en la lista de personal.
'
'Observaciones: La información capturada actualiza la tabla de TPersonal
'
'Autor: J. Pablo Castillo Sánchez
'********************************************************************************'
'********************************************************************************'

Option Explicit

Dim objAccess As Access.Application

Dim mi_comando   As Command

Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim Query        As String

Dim registro     As Integer

Dim x            As Integer

Dim NoPedido     As String

Dim objeto

Private ControlVisible As Boolean   ' Si el control está o no visible (editándose)

Dim filas              As Integer

Dim RegTot             As Double

Dim i                  As Integer

Private Sub Form_Load()
    Ajusta Me
    Aplicar_skin Me
    
    Set mi_conexion = New ADODB.Connection
    Call usersesion.conecta(mi_conexion, False)

    Grid4.Enabled = False
    Grid4.Visible = False
    Text1.MaxLength = 15
    Text2.MaxLength = 10
    Text3 = ""
    Grid2.Enabled = False
    Grid2.Visible = False
    cmdModificar.Enabled = False
    cmdEliminar.Enabled = False
    Image1.Visible = True
    Listado.Visible = False
    Letrero.Visible = False
    OcultarControles
End Sub

Private Sub Form_Resize()
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set TALLAS = Nothing
End Sub

Private Sub CabeceraGrid()
    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    
    Dim i As Long
    
    llenafolios 'llena la columna con los No. de folios del personal correspondientes al pedido
    
    With Grid2
        .FixedRows = 1
        .FixedCols = 2
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 18                ' Número de columnas, contando la cabecera
        .Rows = Grid2.Rows                 ' Número de filas, contando la cabecera
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        .TextMatrix(0, 0) = "Folio"
        .ColWidth(0) = 560                      ' El ancho de la columna
        .TextMatrix(0, 1) = Space(10) & "Nombre Empleado"
        .ColWidth(1) = 4075
        .TextMatrix(0, 2) = "Saco"
        .ColWidth(2) = 1000
        .TextMatrix(0, 3) = "Pantalón"
        .ColWidth(3) = 1000
        .TextMatrix(0, 4) = "Falda"
        .ColWidth(4) = 1000
        .TextMatrix(0, 5) = "Chaleco"
        .ColWidth(5) = 1000
        .TextMatrix(0, 6) = "Blusa"
        .ColWidth(6) = 1000
        .TextMatrix(0, 7) = "Abrigo"
        .ColWidth(7) = 1000
        .TextMatrix(0, 8) = "Camisa/Sweter"
        .ColWidth(8) = 1300
        .TextMatrix(0, 9) = "Vestido"
        .ColWidth(9) = 1300
        .TextMatrix(0, 10) = Space(70) & "Saco"
        .ColWidth(10) = 7050
        .TextMatrix(0, 11) = Space(70) & "Pantalón"
        .ColWidth(11) = 7050
        .TextMatrix(0, 12) = Space(70) & "Falda"
        .ColWidth(12) = 7050
        .TextMatrix(0, 13) = Space(70) & "Chaleco"
        .ColWidth(13) = 7050
        .TextMatrix(0, 14) = Space(70) & "Blusa"
        .ColWidth(14) = 7050
        .TextMatrix(0, 15) = Space(70) & "Abrigo"
        .ColWidth(15) = 7050
        .TextMatrix(0, 16) = Space(70) & "Camisa/Sweter"
        .ColWidth(16) = 7050
        .TextMatrix(0, 17) = Space(70) & "Vestido"
        .ColWidth(17) = 7050
        
        'Centrar los datos que se vayan llenando en el grid2
        
        For x = 2 To 9
            .ColAlignment(x) = flexAlignCenterCenter
        Next x

        '.MergeCells = flexMergeFree
        '.MergeRow(0) = True
        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignLeftCenter
        .ColAlignment(10) = flexAlignLeftCenter
        .ColAlignment(11) = flexAlignLeftCenter
        .ColAlignment(12) = flexAlignLeftCenter
        .ColAlignment(13) = flexAlignLeftCenter
        .ColAlignment(14) = flexAlignLeftCenter
        .ColAlignment(15) = flexAlignLeftCenter
        .ColAlignment(16) = flexAlignLeftCenter
        .ColAlignment(17) = flexAlignLeftCenter
        
        '.Redraw = True
        
        'Variable para obtener las filas y columnas
        Dim r       As Integer

        Dim c       As Integer

        Dim Fila    As Integer

        Dim columna As Integer
        
        ' ----------------------------------------------------------------------------'
        'Pone el color a los encabezados
        Fila = 0

        For columna = 2 To 17
        
            If Grid2.TextMatrix(Fila, columna) = "Saco" Then

                For r = 0 To Grid2.Rows - 1
                    .ROW = r
                    .col = columna
                    'Pone el color a todos los que sean TallaSaco
                    .CellBackColor = &HA68CF0         'Rosa Mexicano
                Next
                        
            ElseIf Grid2.TextMatrix(Fila, columna) = "Pantalón" Then

                For r = 0 To Grid2.Rows - 1
                    .ROW = r
                    .col = columna
                    'Pone el color a todos los que sean TallaPant
                    .CellBackColor = &H96C8D8   'Cafe subido
                Next
            
            ElseIf Grid2.TextMatrix(Fila, columna) = "Falda" Then

                For r = 0 To Grid2.Rows - 1
                    .ROW = r
                    .col = columna
                    'Pone el color a todos los que sean TallaFal
                    .CellBackColor = &HADABFE   'Rosa
                Next
            
            ElseIf Grid2.TextMatrix(Fila, columna) = "Chaleco" Then

                For r = 0 To Grid2.Rows - 1
                    .ROW = r
                    .col = columna
                    'Pone el color a todos los que sean TallaChal
                    .CellBackColor = &HC4CECA   'Gris
                Next
            
            ElseIf Grid2.TextMatrix(Fila, columna) = "Blusa" Then

                For r = 0 To Grid2.Rows - 1
                    .ROW = r
                    .col = columna
                    'Pone el color a todos los que sean TallaBlusa
                    .CellBackColor = &HB8D8C2   'verde militar
                Next
            
            ElseIf Grid2.TextMatrix(Fila, columna) = "Abrigo" Then

                For r = 0 To Grid2.Rows - 1
                    .ROW = r
                    .col = columna
                    'Pone el color a todos los que sean TallaAbrigo
                    .CellBackColor = &HC5B4DB   'lila
                Next
            
            ElseIf Grid2.TextMatrix(Fila, columna) = "Camisa/Sweter" Then

                For r = 0 To Grid2.Rows - 1
                    .ROW = r
                    .col = columna
                    'Pone el color a todos los que sean TallaJumper
                    .CellBackColor = &H8EB1FE       'melon
                Next
                
            ElseIf Grid2.TextMatrix(Fila, columna) = "Vestido" Then

                For r = 0 To Grid2.Rows - 1
                    .ROW = r
                    .col = columna
                    'Pone el color a todos los que sean TallaJumper
                    .CellBackColor = &HFFC0C0          'Azul
                Next
                
            ElseIf Grid2.TextMatrix(Fila, columna) = Space(70) & "Saco" Then

                For r = 0 To Grid2.Rows - 1
                    .ROW = r
                    .col = columna
                    'Pone el color a todos los que sean EspSaco
                    .CellBackColor = &HA68CF0         'Rosa Mexicano
                Next
                        
            ElseIf Grid2.TextMatrix(Fila, columna) = Space(70) & "Pantalón" Then

                For r = 0 To Grid2.Rows - 1
                    .ROW = r
                    .col = columna
                    'Pone el color a todos los que sean del coordinado 2
                    .CellBackColor = &H96C8D8   'Cafe subido
                Next
            
            ElseIf Grid2.TextMatrix(Fila, columna) = Space(70) & "Falda" Then

                For r = 0 To Grid2.Rows - 1
                    .ROW = r
                    .col = columna
                    'Pone el color a todos los que sean EspFal
                    .CellBackColor = &HADABFE   'Rosa
                Next
            
            ElseIf Grid2.TextMatrix(Fila, columna) = Space(70) & "Chaleco" Then

                For r = 0 To Grid2.Rows - 1
                    .ROW = r
                    .col = columna
                    'Pone el color a todos los que sean EspPant
                    .CellBackColor = &HC4CECA   'Gris
                Next
                        
            ElseIf Grid2.TextMatrix(Fila, columna) = Space(70) & "Blusa" Then

                For r = 0 To Grid2.Rows - 1
                    .ROW = r
                    .col = columna
                    'Pone el color a todos los que sean EspBlusa
                    .CellBackColor = &HB8D8C2   'verde militar
                Next
            
            ElseIf Grid2.TextMatrix(Fila, columna) = Space(70) & "Abrigo" Then

                For r = 0 To Grid2.Rows - 1
                    .ROW = r
                    .col = columna
                    'Pone el color a todos los que sean EspAbrigo
                    .CellBackColor = &HC5B4DB   'lila
                Next
            
            ElseIf Grid2.TextMatrix(Fila, columna) = Space(70) & "Camisa/Sweter" Then

                For r = 0 To Grid2.Rows - 1
                    .ROW = r
                    .col = columna
                    'Pone el color a todos los que sean EspJumper
                    .CellBackColor = &H8EB1FE       'melon
                Next
                
            ElseIf Grid2.TextMatrix(Fila, columna) = Space(70) & "Vestido" Then

                For r = 0 To Grid2.Rows - 1
                    .ROW = r
                    .col = columna
                    .CellBackColor = &HFFC0C0          'Azul
                Next
                
            End If

        Next
        
        '------------- Pone el Color a la Columna 0 Fila 0  Color Azul -----------------
        c = 0
        r = 0
        .ROW = r: .col = c:
        .FillStyle = flexFillRepeat: .CellBackColor = &HCCAE09: .FillStyle = flexFillSingle
        '&H1EA489
        '&H739CCA
        
        'Pone el color a la Columna 1 Fila 0  Color Azul -----------------
        c = 1
        r = 0
        .ROW = r: .col = c:
        .FillStyle = flexFillRepeat: .CellBackColor = &HCCAE09: .FillStyle = flexFillSingle
        '---------------------------------------------------------------------------
        
        '------------- Pone el color a la columna de los folios color Azul ---------------------
        r = 1
        c = 0
        .ROW = r: .col = c: .RowSel = .Rows - 1 '&H80AFB0   '&H1051D9
        .FillStyle = flexFillRepeat: .CellBackColor = &HCCAE09: .FillStyle = flexFillSingle
        '&H5563DD
        
        'Pone en color Gris los nombres de las personas
        r = 1
        c = 1
        .ROW = r: .col = c: .RowSel = .Rows - 1 '&H80AFB0   '&H1051D9
        .FillStyle = flexFillRepeat: .CellBackColor = &H919B97: .FillStyle = flexFillSingle
        '&H739CCA
        '---------------------------------------------------------------------------
        
    End With

End Sub

Public Sub llenafolios()
    'Procedimiento que sirve para llenar las columnas de los Folios y Nombres de las personas del pedido en la tabla o grid2

    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta654 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)

    Set Label3.DataSource = mi_recordset
    Label3.DataField = "NoFolio"
    Set Label4.DataSource = mi_recordset
    Label4.DataField = "NomEmp"
    
    filas = mi_recordset.RecordCount + 1
    
    Grid2.Rows = filas 'Número de filas, contando la cabecera
  
    Dim i As Integer

    i = 1

    While Not mi_recordset.EOF

        Grid2.TextMatrix(i, 0) = Label3 'Folio
        Grid2.TextMatrix(i, 1) = Label4 'Nombre Empleada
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
            
            If Grid2.col = 2 Then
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
            
            ElseIf Grid2.col = 4 Then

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
        
            ElseIf Grid2.col = 5 Then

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
            
            ElseIf Grid2.col = 6 Then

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
            
            ElseIf Grid2.col = 7 Then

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
            
            ElseIf Grid2.col = 8 Then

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
            
            ElseIf Grid2.col = 9 Then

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
            
            ElseIf Grid2.col = 10 Then

                If KeyAscii <> 39 Then
                    'TxtEdit.Visible = True
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If
            
            ElseIf Grid2.col = 11 Then

                If KeyAscii <> 39 Then
                    'TxtEdit.Visible = True
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If
            
            ElseIf Grid2.col = 12 Then

                If KeyAscii <> 39 Then
                    'TxtEdit.Visible = True
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If
            
            ElseIf Grid2.col = 13 Then

                If KeyAscii <> 39 Then
                    'TxtEdit.Visible = True
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If
            
            ElseIf Grid2.col = 14 Then

                If KeyAscii <> 39 Then
                    'TxtEdit.Visible = True
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If
            
            ElseIf Grid2.col = 15 Then

                If KeyAscii <> 39 Then
                    'TxtEdit.Visible = True
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If
            
            ElseIf Grid2.col = 16 Then

                If KeyAscii <> 39 Then
                    'TxtEdit.Visible = True
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If
        
            ElseIf Grid2.col = 17 Then

                If KeyAscii <> 39 Then
                    'TxtEdit.Visible = True
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If
        
            End If

    End Select
    
    ' Mostrar Edt en la posición correcta.
    Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2

    Edt.Visible = True

    ' Y hacer que funcione.
    Edt.SetFocus
End Sub

Private Sub Grid2_Click()
    Grid2.CellBackColor = &H93BE89
End Sub

Private Sub Grid2_DblClick()

    If Grid2.col = 2 Then
        MSFlexGridEdit Grid2, Text2, 32 ' Simula un espacio.
    ElseIf Grid2.col = 3 Then
        MSFlexGridEdit Grid2, Text2, 32 ' Simula un espacio.
    ElseIf Grid2.col = 4 Then
        MSFlexGridEdit Grid2, Text2, 32 ' Simula un espacio.
    ElseIf Grid2.col = 5 Then
        MSFlexGridEdit Grid2, Text2, 32 ' Simula un espacio.
    ElseIf Grid2.col = 6 Then
        MSFlexGridEdit Grid2, Text2, 32 ' Simula un espacio.
    ElseIf Grid2.col = 7 Then
        MSFlexGridEdit Grid2, Text2, 32 ' Simula un espacio.
    ElseIf Grid2.col = 8 Then
        MSFlexGridEdit Grid2, Text2, 32 ' Simula un espacio.
    ElseIf Grid2.col = 9 Then
        MSFlexGridEdit Grid2, Text2, 32 ' Simula un espacio.
        
    ElseIf Grid2.col = 10 Then
        MSFlexGridEdit Grid2, Text9, 32 ' Simula un espacio.
    ElseIf Grid2.col = 11 Then
        MSFlexGridEdit Grid2, Text9, 32 ' Simula un espacio.
    ElseIf Grid2.col = 12 Then
        MSFlexGridEdit Grid2, Text9, 32 ' Simula un espacio.
    ElseIf Grid2.col = 13 Then
        MSFlexGridEdit Grid2, Text9, 32 ' Simula un espacio.
    ElseIf Grid2.col = 14 Then
        MSFlexGridEdit Grid2, Text9, 32 ' Simula un espacio.
    ElseIf Grid2.col = 15 Then
        MSFlexGridEdit Grid2, Text9, 32 ' Simula un espacio.
    ElseIf Grid2.col = 16 Then
        MSFlexGridEdit Grid2, Text9, 32 ' Simula un espacio.
    ElseIf Grid2.col = 17 Then
        MSFlexGridEdit Grid2, Text9, 32 ' Simula un espacio.
        
    End If

End Sub

Private Sub Grid2_KeyPress(KeyAscii As Integer)
    
    If Grid2.col = 2 Then
        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
        Else
            MSFlexGridEdit Grid2, Text2, KeyAscii
        End If
    
    ElseIf Grid2.col = 3 Then

        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
        Else
            MSFlexGridEdit Grid2, Text2, KeyAscii
        End If
    
    ElseIf Grid2.col = 4 Then

        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
        Else
            MSFlexGridEdit Grid2, Text2, KeyAscii
        End If
    
    ElseIf Grid2.col = 5 Then

        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
        Else
            MSFlexGridEdit Grid2, Text2, KeyAscii
        End If
        
    ElseIf Grid2.col = 6 Then

        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
        Else
            MSFlexGridEdit Grid2, Text2, KeyAscii
        End If
        
    ElseIf Grid2.col = 7 Then

        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
        Else
            MSFlexGridEdit Grid2, Text2, KeyAscii
        End If
        
    ElseIf Grid2.col = 8 Then

        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
        Else
            MSFlexGridEdit Grid2, Text2, KeyAscii
        End If
    
    ElseIf Grid2.col = 9 Then

        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
        Else
            MSFlexGridEdit Grid2, Text2, KeyAscii
        End If
    
    ElseIf Grid2.col = 10 Then

        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
        Else
            MSFlexGridEdit Grid2, Text9, KeyAscii
        End If
        
    ElseIf Grid2.col = 11 Then

        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
        Else
            MSFlexGridEdit Grid2, Text9, KeyAscii
        End If
        
    ElseIf Grid2.col = 12 Then

        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
        Else
            MSFlexGridEdit Grid2, Text9, KeyAscii
        End If
        
    ElseIf Grid2.col = 13 Then

        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
        Else
            MSFlexGridEdit Grid2, Text9, KeyAscii
        End If
        
    ElseIf Grid2.col = 14 Then

        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
        Else
            MSFlexGridEdit Grid2, Text9, KeyAscii
        End If
        
    ElseIf Grid2.col = 15 Then

        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
        Else
            MSFlexGridEdit Grid2, Text9, KeyAscii
        End If
        
    ElseIf Grid2.col = 16 Then

        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
        Else
            MSFlexGridEdit Grid2, Text9, KeyAscii
        End If
        
    ElseIf Grid2.col = 17 Then

        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
        Else
            MSFlexGridEdit Grid2, Text9, KeyAscii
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

    If Text2.Visible = True Then
        Grid2 = Text2
        Text2.Visible = False
    ElseIf Text9.Visible = True Then
        Grid2 = Text9
        Text9.Visible = False
    Else

        If Text2.Visible = False Then

            Exit Sub

        ElseIf Text9.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Sub grid2_LeaveCell()
        
    If Trim(Grid2.TextMatrix(0, Grid2.col)) = "Saco" Then

        Grid2.CellBackColor = &HA68CF0

    ElseIf Trim(Grid2.TextMatrix(0, Grid2.col)) = "Pantalón" Then

        Grid2.CellBackColor = &H96C8D8

    ElseIf Trim(Grid2.TextMatrix(0, Grid2.col)) = "Falda" Then

        Grid2.CellBackColor = &HADABFE

    ElseIf Trim(Grid2.TextMatrix(0, Grid2.col)) = "Chaleco" Then

        Grid2.CellBackColor = &HC4CECA

    ElseIf Trim(Grid2.TextMatrix(0, Grid2.col)) = "Blusa" Then

        Grid2.CellBackColor = &HB8D8C2

    ElseIf Trim(Grid2.TextMatrix(0, Grid2.col)) = "Abrigo" Then

        Grid2.CellBackColor = &HC5B4DB

    ElseIf Trim(Grid2.TextMatrix(0, Grid2.col)) = "Camisa/Sweter" Then

        Grid2.CellBackColor = &H8EB1FE

    ElseIf Trim(Grid2.TextMatrix(0, Grid2.col)) = "Vestido" Then

        Grid2.CellBackColor = &HFFC0C0

    Else

    End If
    
    If Text2.Visible = True Then
        Grid2 = Text2
        Text2.Visible = False
    ElseIf Text9.Visible = True Then
        Grid2 = Text9
        Text9.Visible = False
    Else

        If Text2.Visible = False Then

            Exit Sub

        ElseIf Text9.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Private Sub Grid2_Scroll()
    'Comprobar en que columna esta visble para especificar el letrero
    
    If Grid2.ColIsVisible(2) = True Or Grid2.ColIsVisible(3) = True Or Grid2.ColIsVisible(4) = True Or Grid2.ColIsVisible(5) = True Or Grid2.ColIsVisible(6) = True Or Grid2.ColIsVisible(7) = True Or Grid2.ColIsVisible(8) = True Or Grid2.ColIsVisible(9) = True Then
        Letrero.Caption = "Tallas"
    ElseIf Grid2.ColIsVisible(10) = True Or Grid2.ColIsVisible(11) = True Or Grid2.ColIsVisible(12) = True Or Grid2.ColIsVisible(13) = True Or Grid2.ColIsVisible(14) = True Or Grid2.ColIsVisible(15) = True Or Grid2.ColIsVisible(16) = True Or Grid2.ColIsVisible(17) = True Then
        Letrero.Caption = "Especificaciones"
    Else
        Letrero.Caption = ""
    End If

    ' Comprobar si la columna en la que está el control está visible
    ' si es así, ocultar los controles
    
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
        'MostrarCelda    'Instrucción de Procedimiento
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
        Grid2.col = 2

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
    Text9.Visible = False
End Sub

Private Sub cmdBuscar_Click()

    If Text1.Text = "" Then
        MsgBox "Introduce un numero de Pedido a buscar", vbExclamation + vbOKOnly
        Text1.SetFocus
    Else
        'Consulta para Saber Si el Expediente ya esta cerrado por producción, si no hay que cerrarlo antes.
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta655 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
        
        'Si el pedido ya esta cerrado
        
        If Not mi_recordset.EOF Then
                
            mi_recordset.Close
            Set mi_recordset = Nothing
        
            If Left(cmdBuscar.Caption, 7) = "&Buscar" Then
                'Consulta para traer los registro desde la base de datos
                
                Set mi_recordset = New ADODB.Recordset
                NoPedido = Text1.Text
                
                Call usersesion.Consulta("Execute Consulta656 '" & Text1 & "'", mi_conexion, mi_recordset, False, False)
                
                If mi_recordset.BOF Then
                    MsgBox "El Pedido No: " & NoPedido & " que busca no existe", vbCritical, "Error al buscar el Pedido"
                    Text1.Text = ""
                    Text1.SetFocus
                Else
                    cmdBuscar.Caption = "Cancelar"
                    cmdBuscar.Picture = Picture3.Picture
                    cmdBuscar.ToolTipText = "Cancelar"
                    Text1.Locked = True
                    Text3.Text = mi_recordset("NomCliente").value
                    Grid2.Enabled = True
                    cmdModificar.Enabled = True
                    cmdEliminar.Enabled = True
                    cmdCerrar.Enabled = False
                    CabeceraGrid
                    CargaGrid2
                    Grid2.Visible = True
                    
                    If Grid2.ColIsVisible(2) = True Or Grid2.ColIsVisible(3) = True Or Grid2.ColIsVisible(4) = True Or Grid2.ColIsVisible(5) = True Or Grid2.ColIsVisible(6) = True Or Grid2.ColIsVisible(7) = True Or Grid2.ColIsVisible(8) = True Or Grid2.ColIsVisible(9) = True Then
                        Listado.Visible = True
                        Letrero.Visible = True
                        Letrero.Caption = "Tallas"
                    ElseIf Grid2.ColIsVisible(10) = True Or Grid2.ColIsVisible(11) = True Or Grid2.ColIsVisible(12) = True Or Grid2.ColIsVisible(13) = True Or Grid2.ColIsVisible(14) = True Or Grid2.ColIsVisible(15) = True Or Grid2.ColIsVisible(16) = True Or Grid2.ColIsVisible(17) = True Then
                        Listado.Visible = True
                        Letrero.Visible = True
                        Letrero.Caption = "Especificaciones"
                    Else
                        Listado.Visible = True
                        Letrero.Visible = True
                        Letrero.Caption = ""
                    End If
                End If
            
            ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                cmdBuscar.Caption = "&Buscar"
                cmdBuscar.Picture = Picture2.Picture
                cmdBuscar.ToolTipText = "Buscar un Registro"
                Text1.Text = ""
                Text3.Text = ""
                Text1.Locked = False
                cmdModificar.Enabled = False
                cmdEliminar.Enabled = False
                cmdCerrar.Enabled = True
                OcultarControles
                Text1.SetFocus
                Listado.Visible = False
                Letrero.Visible = False
                Letrero.Caption = ""
                Grid2.Clear
                Grid2.Enabled = False
                Grid2.Visible = False
            End If

        Else
            'El pedido o expediente esta cerrado
            
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            MsgBox "No ha sido cerrado el pedido por producción." & vbCrLf & "          ¡ Por favor cierra el pedido y vuelve a intentarlo !", vbCritical, "Acceso Denegado"
            Text1.Text = ""
            Text1.SetFocus
        End If
    End If

End Sub

Public Sub CargaGrid2()
    'Procedimiento que sirve para cargar el grid2 o la tabla con los valores de la bd
    
    Dim i As Integer

    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta657 '" & Text1 & "'", mi_conexion, mi_recordset, False, False)

    Set Label5.DataSource = mi_recordset
    Label5.DataField = "NoFolio"
    
    Set Label6.DataSource = mi_recordset
    Label6.DataField = "TallaSaco"
    Set Label7.DataSource = mi_recordset
    Label7.DataField = "TallaPant"
    Set Label8.DataSource = mi_recordset
    Label8.DataField = "TallaFal"
    Set Label9.DataSource = mi_recordset
    Label9.DataField = "TallaChal"
    Set Label10.DataSource = mi_recordset
    Label10.DataField = "TallaBlusa"
    Set Label11.DataSource = mi_recordset
    Label11.DataField = "TallaAbrigo"
    Set Label12.DataSource = mi_recordset
    Label12.DataField = "TallaCamisa"
    Set Label20.DataSource = mi_recordset
    Label20.DataField = "TallaVestido"
    
    Set Label13.DataSource = mi_recordset
    Label13.DataField = "EspSaco"
    Set Label14.DataSource = mi_recordset
    Label14.DataField = "EspPant"
    Set Label15.DataSource = mi_recordset
    Label15.DataField = "EspFal"
    Set Label16.DataSource = mi_recordset
    Label16.DataField = "EspChal"
    Set Label17.DataSource = mi_recordset
    Label17.DataField = "EspBlusa"
    Set Label18.DataSource = mi_recordset
    Label18.DataField = "EspAbrigo"
    Set Label19.DataSource = mi_recordset
    Label19.DataField = "EspCamisa"
    Set Label21.DataSource = mi_recordset
    Label21.DataField = "EspVestido"
    
    Dim a As Integer
    
    i = 1

    While Not mi_recordset.EOF
                
        If Grid2.TextMatrix(i, 0) = Label5 Then
            
            If Label6 = "S/T" Then
                Grid2.TextMatrix(i, 2) = ""
            Else
                Grid2.TextMatrix(i, 2) = Label6 'TallaSaco
            End If
                    
            If Label7 = "S/T" Then
                Grid2.TextMatrix(i, 3) = ""
            Else
                Grid2.TextMatrix(i, 3) = Label7 'TallaPant
            End If
                    
            If Label8 = "S/T" Then
                Grid2.TextMatrix(i, 4) = ""
            Else
                Grid2.TextMatrix(i, 4) = Label8 'TallaFal
            End If
                
            If Label9 = "S/T" Then
                Grid2.TextMatrix(i, 5) = ""
            Else
                Grid2.TextMatrix(i, 5) = Label9 'TallaChal
            End If
                
            If Label10 = "S/T" Then
                Grid2.TextMatrix(i, 6) = ""
            Else
                Grid2.TextMatrix(i, 6) = Label10 'TallaBlusa
            End If
                
            If Label11 = "S/T" Then
                Grid2.TextMatrix(i, 7) = ""
            Else
                Grid2.TextMatrix(i, 7) = Label11 'TallaAbrigo
            End If
                
            If Label12 = "S/T" Then
                Grid2.TextMatrix(i, 8) = ""
            Else
                Grid2.TextMatrix(i, 8) = Label12 'TallaCamisa
            End If
                
            If Label20 = "S/T" Then
                Grid2.TextMatrix(i, 9) = ""
            Else
                Grid2.TextMatrix(i, 9) = Label20 'TallaVestido
            End If
                
            If Label13 = "." Then
                Grid2.TextMatrix(i, 10) = ""
            Else
                Grid2.TextMatrix(i, 10) = Label13 'EspSaco
            End If
                
            If Label14 = "." Then
                Grid2.TextMatrix(i, 11) = ""
            Else
                Grid2.TextMatrix(i, 11) = Label14 'EspPant
            End If
                
            If Label15 = "." Then
                Grid2.TextMatrix(i, 12) = ""
            Else
                Grid2.TextMatrix(i, 12) = Label15 'EspFal
            End If
                
            If Label16 = "." Then
                Grid2.TextMatrix(i, 13) = ""
            Else
                Grid2.TextMatrix(i, 13) = Label16 'EspChal
            End If
                
            If Label17 = "." Then
                Grid2.TextMatrix(i, 14) = ""
            Else
                Grid2.TextMatrix(i, 14) = Label17 'EspBlusa
            End If
                
            If Label18 = "." Then
                Grid2.TextMatrix(i, 15) = ""
            Else
                Grid2.TextMatrix(i, 15) = Label18 'EspAbrigo
            End If
                
            If Label19 = "." Then
                Grid2.TextMatrix(i, 16) = ""
            Else
                Grid2.TextMatrix(i, 16) = Label19 'EspCamisa
            End If
                
            If Label21 = "." Then
                Grid2.TextMatrix(i, 17) = ""
            Else
                Grid2.TextMatrix(i, 17) = Label21 'EspVestido
            End If
                
        End If
            
        mi_recordset.MoveNext
        i = i + 1

    Wend
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    Grid2.ROW = Grid2.ROW
    Grid2.col = Grid2.col
    
End Sub

Private Sub Text2_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text2, KeyCode, Shift
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)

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

Private Sub Text9_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text9, KeyCode, Shift
End Sub

Private Sub Text9_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
          
        Else
            KeyAscii = 0
        End If
    End If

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

    '    If KeyAscii >= 65 And KeyAscii <= 90 Or KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 45 Or KeyAscii = 8 Then
    '    Else
    '        KeyAscii = 0
    '    End If
End Sub

Private Sub cmdModificar_Click()
    
    If Text1.Text = "" Or cmdBuscar.Enabled = False Then
        MsgBox "Verifique que exista el No. de Pedido y que contenga datos", vbExclamation, "Aviso"
    Else

        If Text2.Visible = True Then
            If Text2.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text2.Text
            End If
            
        ElseIf Text9.Visible = True Then

            If Text9.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text9.Text
            End If
            
        End If
                
        OcultarControles
             
        'Aparece la Pantalla de Proceso
        
        FProceso.Visible = True
        LbProceso.Caption = " Espere un momento mientra se modifican las Tallas del personal."
        LbCaso.Caption = "Modificando..."
        Set_Barra
        RegTot = Grid2.Rows - 1
        
        Set mi_comando = New ADODB.Command
        
        'Barra de Estado del porcentaje que se va recorriendo de acuerdo al guardado
        
        For i = 1 To Grid2.Rows - 1

            If i <= RegTot Then
                DibujaBarra (i / RegTot)
            End If
            
            'Cambiar los valores de la celdas si vienen vacias
            
            If Grid2.TextMatrix(i, 2) = "" Then
                Grid2.TextMatrix(i, 2) = "S/T"
            End If
            
            If Grid2.TextMatrix(i, 3) = "" Then
                Grid2.TextMatrix(i, 3) = "S/T"
            End If
            
            If Grid2.TextMatrix(i, 4) = "" Then
                Grid2.TextMatrix(i, 4) = "S/T"
            End If
            
            If Grid2.TextMatrix(i, 5) = "" Then
                Grid2.TextMatrix(i, 5) = "S/T"
            End If
            
            If Grid2.TextMatrix(i, 6) = "" Then
                Grid2.TextMatrix(i, 6) = "S/T"
            End If
            
            If Grid2.TextMatrix(i, 7) = "" Then
                Grid2.TextMatrix(i, 7) = "S/T"
            End If
            
            If Grid2.TextMatrix(i, 8) = "" Then
                Grid2.TextMatrix(i, 8) = "S/T"
            End If
            
            If Grid2.TextMatrix(i, 9) = "" Then
                Grid2.TextMatrix(i, 9) = "S/T"
            End If
            
            If Grid2.TextMatrix(i, 10) = "" Then
                Grid2.TextMatrix(i, 10) = "."
            End If
            
            If Grid2.TextMatrix(i, 11) = "" Then
                Grid2.TextMatrix(i, 11) = "."
            End If
            
            If Grid2.TextMatrix(i, 12) = "" Then
                Grid2.TextMatrix(i, 12) = "."
            End If
            
            If Grid2.TextMatrix(i, 13) = "" Then
                Grid2.TextMatrix(i, 13) = "."
            End If
            
            If Grid2.TextMatrix(i, 14) = "" Then
                Grid2.TextMatrix(i, 14) = "."
            End If
            
            If Grid2.TextMatrix(i, 15) = "" Then
                Grid2.TextMatrix(i, 15) = "."
            End If
            
            If Grid2.TextMatrix(i, 16) = "" Then
                Grid2.TextMatrix(i, 16) = "."
            End If
            
            If Grid2.TextMatrix(i, 17) = "" Then
                Grid2.TextMatrix(i, 17) = "."
            End If
            
            Query = "Execute Actualizar142 "
            Query = Query & "'" & Text1.Text & "',"
            Query = Query & "" & Grid2.TextMatrix(i, 0) & ","
            Query = Query & "'" & Grid2.TextMatrix(i, 2) & "',"
            Query = Query & "'" & Grid2.TextMatrix(i, 3) & "',"
            Query = Query & "'" & Grid2.TextMatrix(i, 4) & "',"
            Query = Query & "'" & Grid2.TextMatrix(i, 5) & "',"
            Query = Query & "'" & Grid2.TextMatrix(i, 6) & "',"
            Query = Query & "'" & Grid2.TextMatrix(i, 7) & "',"
            Query = Query & "'" & Grid2.TextMatrix(i, 8) & "',"
            Query = Query & "'" & Grid2.TextMatrix(i, 9) & "',"
            Query = Query & "'" & Grid2.TextMatrix(i, 10) & "',"
            Query = Query & "'" & Grid2.TextMatrix(i, 11) & "',"
            Query = Query & "'" & Grid2.TextMatrix(i, 12) & "',"
            Query = Query & "'" & Grid2.TextMatrix(i, 13) & "',"
            Query = Query & "'" & Grid2.TextMatrix(i, 14) & "',"
            Query = Query & "'" & Grid2.TextMatrix(i, 15) & "',"
            Query = Query & "'" & Grid2.TextMatrix(i, 16) & "',"
            Query = Query & "'" & Grid2.TextMatrix(i, 17) & "'"
            
            registro = 0
            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
            
        Next i
        
        Set mi_comando = Nothing
        FProceso.Visible = False
    
        If registro > 0 Then
            MsgBox "El registro ha sido modificado", vbInformation + vbOKOnly
            cmdBuscar.Caption = "&Buscar"
            cmdBuscar.Picture = Picture2.Picture
            cmdBuscar.ToolTipText = "Buscar un Registro"
            Text1.Text = ""
            Text3.Text = ""
            Text1.Locked = False
            cmdModificar.Enabled = False
            cmdEliminar.Enabled = False
            cmdCerrar.Enabled = True
            OcultarControles
            Text1.SetFocus
            Listado.Visible = False
            Letrero.Visible = False
            Letrero.Caption = ""
            Grid2.Clear
            Grid2.Enabled = False
            Grid2.Visible = False
        End If
    End If

End Sub

Private Sub cmdEliminar_Click()

    If Text1.Text = "" Or cmdModificar.Enabled = False Then
        MsgBox "Verifique que exista el No. de Pedido y que contenga datos", vbExclamation, "Aviso"
    Else

        If MsgBox("¿Esta seguro que desea eliminar las Tallas del Pedido?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
            
            Set mi_comando = New ADODB.Command
            
            Query = "Execute Actualizar143 "
            Query = Query & "'" & Text1.Text & "',"
            Query = Query & "'S/T',"
            Query = Query & "'S/T',"
            Query = Query & "'S/T',"
            Query = Query & "'S/T',"
            Query = Query & "'S/T',"
            Query = Query & "'S/T',"
            Query = Query & "'S/T',"
            Query = Query & "'S/T',"
            Query = Query & "'.',"
            Query = Query & "'.',"
            Query = Query & "'.',"
            Query = Query & "'.',"
            Query = Query & "'.',"
            Query = Query & "'.',"
            Query = Query & "'.',"
            Query = Query & "'.'"
            
            registro = 0
            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
            
            If registro > 0 Then
                MsgBox "Las Tallas han sido eliminadas", vbInformation + vbOKOnly
                cmdBuscar.Caption = "&Buscar"
                cmdBuscar.Picture = Picture2.Picture
                cmdBuscar.ToolTipText = "Buscar un Registro"
                Text1.Text = ""
                Text3.Text = ""
                Text1.Locked = False
                cmdModificar.Enabled = False
                cmdEliminar.Enabled = False
                cmdCerrar.Enabled = True
                OcultarControles
                Text1.SetFocus
                Listado.Visible = False
                Letrero.Visible = False
                Letrero.Caption = ""
                Grid2.Clear
                Grid2.Enabled = False
                Grid2.Visible = False
            End If
        End If
    End If

End Sub

Private Sub cmdCerrar_Click()
    mi_conexion.Close
    Unload Me
End Sub

Private Sub DibujaBarra(ByVal Porcentaje As Double)

    'Procedimiento para ir dibujando el procedimiento de Porcentaje
    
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
