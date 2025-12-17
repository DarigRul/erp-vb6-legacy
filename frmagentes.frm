VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form CATALOGO_DE_AGENTES 
   ClientHeight    =   8490
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   11880
   Icon            =   "frmagentes.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   Picture         =   "frmagentes.frx":030A
   ScaleHeight     =   8490
   ScaleWidth      =   11880
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.TextBox Text30 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   2400
      MaxLength       =   50
      TabIndex        =   82
      Top             =   2220
      Width           =   5475
   End
   Begin VB.ComboBox Combo1 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Index           =   0
      ItemData        =   "frmagentes.frx":139ED
      Left            =   3120
      List            =   "frmagentes.frx":139EF
      TabIndex        =   80
      Top             =   2820
      Width           =   2415
   End
   Begin VB.TextBox Text1 
      BackColor       =   &H00808080&
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   2400
      TabIndex        =   79
      Top             =   1320
      Width           =   1215
   End
   Begin MSFlexGridLib.MSFlexGrid Grid2 
      Height          =   4215
      Left            =   8580
      TabIndex        =   78
      Top             =   1440
      Visible         =   0   'False
      Width           =   2775
      _ExtentX        =   4895
      _ExtentY        =   7435
      _Version        =   393216
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Command2"
      Height          =   495
      Left            =   6120
      TabIndex        =   77
      Top             =   960
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   495
      Left            =   6000
      TabIndex        =   76
      Top             =   180
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmagentes.frx":139F1
      MousePointer    =   99  'Custom
      Picture         =   "frmagentes.frx":13CFB
      Style           =   1  'Graphical
      TabIndex        =   67
      ToolTipText     =   "Guardar un Registro"
      Top             =   2280
      Width           =   855
   End
   Begin VB.CommandButton cmdAgregar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Agregar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmagentes.frx":141C2
      MousePointer    =   99  'Custom
      Picture         =   "frmagentes.frx":144CC
      Style           =   1  'Graphical
      TabIndex        =   66
      ToolTipText     =   "Agregar un Registro"
      Top             =   1320
      Width           =   855
   End
   Begin VB.TextBox Text2 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   2400
      TabIndex        =   65
      Top             =   1800
      Width           =   3135
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Cerrar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmagentes.frx":14966
      MousePointer    =   99  'Custom
      Picture         =   "frmagentes.frx":14C70
      Style           =   1  'Graphical
      TabIndex        =   64
      ToolTipText     =   "Salir de la  Ventana"
      Top             =   7080
      Width           =   855
   End
   Begin VB.CommandButton cmdEliminar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Eliminar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmagentes.frx":14F7A
      MousePointer    =   99  'Custom
      Picture         =   "frmagentes.frx":15284
      Style           =   1  'Graphical
      TabIndex        =   63
      ToolTipText     =   "Eliminar un Registro"
      Top             =   4200
      Width           =   855
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmagentes.frx":156F0
      MousePointer    =   99  'Custom
      Picture         =   "frmagentes.frx":159FA
      Style           =   1  'Graphical
      TabIndex        =   62
      ToolTipText     =   "Modificar un Registro"
      Top             =   3240
      Width           =   855
   End
   Begin VB.CommandButton cmdInforme 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Catalogo"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmagentes.frx":15E50
      MousePointer    =   99  'Custom
      Picture         =   "frmagentes.frx":1615A
      Style           =   1  'Graphical
      TabIndex        =   61
      ToolTipText     =   "Vista Previa del Informe"
      Top             =   5160
      Width           =   855
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   3
      Left            =   5040
      MouseIcon       =   "frmagentes.frx":165EF
      MousePointer    =   99  'Custom
      Picture         =   "frmagentes.frx":168F9
      Style           =   1  'Graphical
      TabIndex        =   60
      ToolTipText     =   "Ir al Ultimo Registro"
      Top             =   6780
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   2
      Left            =   4320
      MouseIcon       =   "frmagentes.frx":16D3B
      MousePointer    =   99  'Custom
      Picture         =   "frmagentes.frx":17045
      Style           =   1  'Graphical
      TabIndex        =   59
      ToolTipText     =   "Ir al Registro Siguiente"
      Top             =   6780
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   0
      Left            =   2880
      MouseIcon       =   "frmagentes.frx":17487
      MousePointer    =   99  'Custom
      Picture         =   "frmagentes.frx":17791
      Style           =   1  'Graphical
      TabIndex        =   58
      ToolTipText     =   "Ir al Primer Registro"
      Top             =   6780
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   1
      Left            =   3600
      MouseIcon       =   "frmagentes.frx":17BD3
      MousePointer    =   99  'Custom
      Picture         =   "frmagentes.frx":17EDD
      Style           =   1  'Graphical
      TabIndex        =   57
      ToolTipText     =   "Ir al Registro Anterior"
      Top             =   6780
      Width           =   615
   End
   Begin VB.CommandButton cmdBusquedaAvanzada 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Busqueda Avanzada"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   120
      MouseIcon       =   "frmagentes.frx":1831F
      MousePointer    =   99  'Custom
      Picture         =   "frmagentes.frx":18629
      Style           =   1  'Graphical
      TabIndex        =   56
      Top             =   6120
      Width           =   855
   End
   Begin VB.TextBox Text29 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   6660
      TabIndex        =   0
      Top             =   1800
      Width           =   1215
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   4875
      Left            =   1200
      TabIndex        =   25
      Top             =   3300
      Width           =   6165
      _ExtentX        =   10874
      _ExtentY        =   8599
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      BackColor       =   -2147483648
      TabCaption(0)   =   "Datos de Ventas"
      TabPicture(0)   =   "frmagentes.frx":18933
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Image1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label14"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label13"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label12"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label11"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Label10"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Label9"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Label8"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Label7"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Label6"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Label5"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "Label4"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "Label3"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "Label27"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "Text14"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "Text13"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "Text12"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "Text11"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "Text10"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "Text9"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "Text8"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "Text7"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "Text6"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "Text5"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "Text4"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "Text3"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "Text27"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).ControlCount=   27
      TabCaption(1)   =   "Datos de Comisiones"
      TabPicture(1)   =   "frmagentes.frx":1894F
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Text28"
      Tab(1).Control(1)=   "Text26"
      Tab(1).Control(2)=   "Text25"
      Tab(1).Control(3)=   "Text24"
      Tab(1).Control(4)=   "Text23"
      Tab(1).Control(5)=   "Text22"
      Tab(1).Control(6)=   "Text21"
      Tab(1).Control(7)=   "Text20"
      Tab(1).Control(8)=   "Text19"
      Tab(1).Control(9)=   "Text18"
      Tab(1).Control(10)=   "Text17"
      Tab(1).Control(11)=   "Text16"
      Tab(1).Control(12)=   "Text15"
      Tab(1).Control(13)=   "Label28"
      Tab(1).Control(14)=   "Label26"
      Tab(1).Control(15)=   "Label25"
      Tab(1).Control(16)=   "Label24"
      Tab(1).Control(17)=   "Label23"
      Tab(1).Control(18)=   "Label22"
      Tab(1).Control(19)=   "Label21"
      Tab(1).Control(20)=   "Label20"
      Tab(1).Control(21)=   "Label19"
      Tab(1).Control(22)=   "Label18"
      Tab(1).Control(23)=   "Label17"
      Tab(1).Control(24)=   "Label16"
      Tab(1).Control(25)=   "Label15"
      Tab(1).Control(26)=   "Image2"
      Tab(1).ControlCount=   27
      Begin VB.TextBox Text28 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   -72360
         TabIndex        =   53
         Top             =   3600
         Width           =   1575
      End
      Begin VB.TextBox Text27 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   2880
         TabIndex        =   51
         Top             =   3600
         Width           =   2055
      End
      Begin VB.TextBox Text26 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   -70200
         TabIndex        =   24
         Top             =   3120
         Width           =   1215
      End
      Begin VB.TextBox Text25 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   -70200
         TabIndex        =   23
         Top             =   2640
         Width           =   1215
      End
      Begin VB.TextBox Text24 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   -70200
         TabIndex        =   22
         Top             =   2160
         Width           =   1215
      End
      Begin VB.TextBox Text23 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   -70200
         TabIndex        =   21
         Top             =   1680
         Width           =   1215
      End
      Begin VB.TextBox Text22 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   -70200
         TabIndex        =   20
         Top             =   1200
         Width           =   1215
      End
      Begin VB.TextBox Text21 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   -70200
         TabIndex        =   19
         Top             =   720
         Width           =   1215
      End
      Begin VB.TextBox Text20 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   -73320
         TabIndex        =   18
         Top             =   3120
         Width           =   1215
      End
      Begin VB.TextBox Text19 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   -73320
         TabIndex        =   17
         Top             =   2640
         Width           =   1215
      End
      Begin VB.TextBox Text18 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   -73320
         TabIndex        =   16
         Top             =   2160
         Width           =   1215
      End
      Begin VB.TextBox Text17 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   -73320
         TabIndex        =   15
         Top             =   1680
         Width           =   1215
      End
      Begin VB.TextBox Text16 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   -73320
         TabIndex        =   14
         Top             =   1200
         Width           =   1215
      End
      Begin VB.TextBox Text15 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   -73320
         TabIndex        =   13
         Top             =   720
         Width           =   1215
      End
      Begin VB.TextBox Text3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   1560
         TabIndex        =   1
         Top             =   720
         Width           =   1215
      End
      Begin VB.TextBox Text4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   1560
         TabIndex        =   2
         Top             =   1200
         Width           =   1215
      End
      Begin VB.TextBox Text5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   1560
         TabIndex        =   3
         Top             =   1680
         Width           =   1215
      End
      Begin VB.TextBox Text6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   1560
         TabIndex        =   4
         Top             =   2160
         Width           =   1215
      End
      Begin VB.TextBox Text7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   1560
         TabIndex        =   5
         Top             =   2640
         Width           =   1215
      End
      Begin VB.TextBox Text8 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   1560
         TabIndex        =   6
         Top             =   3120
         Width           =   1215
      End
      Begin VB.TextBox Text9 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   4800
         TabIndex        =   7
         Top             =   720
         Width           =   1215
      End
      Begin VB.TextBox Text10 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   4800
         TabIndex        =   8
         Top             =   1200
         Width           =   1215
      End
      Begin VB.TextBox Text11 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   4800
         TabIndex        =   9
         Top             =   1680
         Width           =   1215
      End
      Begin VB.TextBox Text12 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   4800
         TabIndex        =   10
         Top             =   2160
         Width           =   1215
      End
      Begin VB.TextBox Text13 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   4800
         TabIndex        =   11
         Top             =   2640
         Width           =   1215
      End
      Begin VB.TextBox Text14 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   4800
         TabIndex        =   12
         Top             =   3120
         Width           =   1215
      End
      Begin VB.Label Label28 
         BackStyle       =   0  'Transparent
         Caption         =   "Comisión Anual:"
         Height          =   255
         Left            =   -73560
         TabIndex        =   52
         Top             =   3600
         Width           =   1215
      End
      Begin VB.Label Label27 
         BackStyle       =   0  'Transparent
         Caption         =   "Venta Anual:"
         Height          =   255
         Left            =   1800
         TabIndex        =   50
         Top             =   3600
         Width           =   975
      End
      Begin VB.Label Label26 
         BackStyle       =   0  'Transparent
         Caption         =   "Comisión de Enero:"
         Height          =   255
         Left            =   -74880
         TabIndex        =   49
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label Label25 
         BackStyle       =   0  'Transparent
         Caption         =   "Comisión de Febrero:"
         Height          =   255
         Left            =   -74880
         TabIndex        =   48
         Top             =   1200
         Width           =   1575
      End
      Begin VB.Label Label24 
         BackStyle       =   0  'Transparent
         Caption         =   "Comisión de Marzo:"
         Height          =   255
         Left            =   -74880
         TabIndex        =   47
         Top             =   1680
         Width           =   1455
      End
      Begin VB.Label Label23 
         BackStyle       =   0  'Transparent
         Caption         =   "Comisión de Abril:"
         Height          =   255
         Left            =   -74880
         TabIndex        =   46
         Top             =   2160
         Width           =   1335
      End
      Begin VB.Label Label22 
         BackStyle       =   0  'Transparent
         Caption         =   "Comisión de Mayo:"
         Height          =   255
         Left            =   -74880
         TabIndex        =   45
         Top             =   2640
         Width           =   1455
      End
      Begin VB.Label Label21 
         BackStyle       =   0  'Transparent
         Caption         =   "Comisión de Junio:"
         Height          =   255
         Left            =   -74880
         TabIndex        =   44
         Top             =   3120
         Width           =   1455
      End
      Begin VB.Label Label20 
         BackStyle       =   0  'Transparent
         Caption         =   "Comisión de Julio:"
         Height          =   255
         Left            =   -72000
         TabIndex        =   43
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label Label19 
         BackStyle       =   0  'Transparent
         Caption         =   "Comisión de Agosto:"
         Height          =   255
         Left            =   -72000
         TabIndex        =   42
         Top             =   1200
         Width           =   1695
      End
      Begin VB.Label Label18 
         BackStyle       =   0  'Transparent
         Caption         =   "Comisión de Septiembre:"
         Height          =   255
         Left            =   -72000
         TabIndex        =   41
         Top             =   1680
         Width           =   1815
      End
      Begin VB.Label Label17 
         BackStyle       =   0  'Transparent
         Caption         =   "Comisión de Octubre:"
         Height          =   255
         Left            =   -72000
         TabIndex        =   40
         Top             =   2160
         Width           =   1695
      End
      Begin VB.Label Label16 
         BackStyle       =   0  'Transparent
         Caption         =   "Comisión de Noviembre:"
         Height          =   255
         Left            =   -72000
         TabIndex        =   39
         Top             =   2640
         Width           =   1815
      End
      Begin VB.Label Label15 
         BackStyle       =   0  'Transparent
         Caption         =   "Comisión de Diciembre:"
         Height          =   255
         Left            =   -72000
         TabIndex        =   38
         Top             =   3120
         Width           =   1695
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Venta de Enero:"
         Height          =   255
         Left            =   240
         TabIndex        =   37
         Top             =   720
         Width           =   1335
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Venta de Febrero:"
         Height          =   255
         Left            =   240
         TabIndex        =   36
         Top             =   1200
         Width           =   1335
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Venta de Marzo:"
         Height          =   255
         Left            =   240
         TabIndex        =   35
         Top             =   1680
         Width           =   1335
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Venta de Abril:"
         Height          =   255
         Left            =   240
         TabIndex        =   34
         Top             =   2160
         Width           =   1215
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         Caption         =   "Venta de Mayo:"
         Height          =   255
         Left            =   240
         TabIndex        =   33
         Top             =   2640
         Width           =   1215
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Venta de Junio:"
         Height          =   255
         Left            =   240
         TabIndex        =   32
         Top             =   3120
         Width           =   1215
      End
      Begin VB.Label Label9 
         BackStyle       =   0  'Transparent
         Caption         =   "Venta de Julio:"
         Height          =   255
         Left            =   3120
         TabIndex        =   31
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label Label10 
         BackStyle       =   0  'Transparent
         Caption         =   "Venta de Agosto:"
         Height          =   255
         Left            =   3120
         TabIndex        =   30
         Top             =   1200
         Width           =   1575
      End
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   "Venta de Septiembre:"
         Height          =   255
         Left            =   3120
         TabIndex        =   29
         Top             =   1680
         Width           =   1575
      End
      Begin VB.Label Label12 
         BackStyle       =   0  'Transparent
         Caption         =   "Venta de Octubre:"
         Height          =   255
         Left            =   3120
         TabIndex        =   28
         Top             =   2160
         Width           =   1575
      End
      Begin VB.Label Label13 
         BackStyle       =   0  'Transparent
         Caption         =   "Venta de Noviembre:"
         Height          =   255
         Left            =   3120
         TabIndex        =   27
         Top             =   2640
         Width           =   1575
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "Venta de Diciembre:"
         Height          =   255
         Left            =   3120
         TabIndex        =   26
         Top             =   3120
         Width           =   1575
      End
      Begin VB.Image Image2 
         Height          =   4455
         Left            =   -74880
         Picture         =   "frmagentes.frx":1896B
         Stretch         =   -1  'True
         Top             =   360
         Width           =   6015
      End
      Begin VB.Image Image1 
         Height          =   4455
         Left            =   120
         Picture         =   "frmagentes.frx":226619
         Stretch         =   -1  'True
         Top             =   360
         Width           =   5895
      End
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   -120
      OleObjectBlob   =   "frmagentes.frx":4342C7
      Top             =   0
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   240
      Picture         =   "frmagentes.frx":4344FB
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   68
      Top             =   1440
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   360
      Picture         =   "frmagentes.frx":434995
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   69
      Top             =   2400
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   435
      Left            =   360
      Picture         =   "frmagentes.frx":434C9F
      ScaleHeight     =   375
      ScaleWidth      =   480
      TabIndex        =   70
      Top             =   3360
      Visible         =   0   'False
      Width           =   540
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   74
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
            TextSave        =   "07/09/2015"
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
            TextSave        =   "04:29 p.m."
         EndProperty
      EndProperty
   End
   Begin VB.Label Label33 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Correo"
      Height          =   195
      Left            =   1200
      TabIndex        =   83
      Top             =   2280
      Width           =   465
   End
   Begin VB.Label Label32 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Usuario al que pertenece"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   1200
      TabIndex        =   81
      Top             =   2820
      Width           =   1785
   End
   Begin VB.Label Label100 
      Caption         =   "Label100"
      Height          =   375
      Left            =   2400
      TabIndex        =   75
      Top             =   240
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label30 
      BackStyle       =   0  'Transparent
      Caption         =   "Nombre:"
      Height          =   255
      Left            =   1200
      TabIndex        =   73
      Top             =   1800
      Width           =   975
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Núm. Agente:"
      Height          =   255
      Left            =   1200
      TabIndex        =   72
      Top             =   1320
      Width           =   1455
   End
   Begin VB.Label Label1 
      Caption         =   "Label31"
      Height          =   255
      Left            =   8520
      TabIndex        =   71
      Top             =   4080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Image Image7 
      Height          =   855
      Left            =   120
      Picture         =   "frmagentes.frx":4350F5
      Stretch         =   -1  'True
      Top             =   240
      Width           =   2025
   End
   Begin VB.Label Label31 
      Caption         =   "Label31"
      Height          =   255
      Left            =   8520
      TabIndex        =   55
      Top             =   3960
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label29 
      BackStyle       =   0  'Transparent
      Caption         =   "Comisión:"
      Height          =   255
      Left            =   5820
      TabIndex        =   54
      Top             =   1800
      Width           =   735
   End
End
Attribute VB_Name = "CATALOGO_DE_AGENTES"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'******************** PROGRAMA CATALOGO DE AGENTES ******************************'
'********************************************************************************'
'Descripción: Programa para agregar, modificar, buscar y eliminar un agente de la
'             de la Base de datos en la tabla TAgentes.
'
'Observaciones:
'
'Autor: J. Pablo Castillo Sánchez
'********************************************************************************'
'********************************************************************************'

Option Explicit

Private Declare Function DestroyWindow Lib "user32" (ByVal hwnd As Long) As Long

Dim objAccess As Access.Application

Dim mi_comando         As Command

Dim mi_conexion        As ADODB.Connection

Dim mi_recordset       As ADODB.Recordset

Dim mi_parametro       As ADODB.Parameter

Dim Query              As String

Dim MAXIMO             As Integer

Private NameConecction As String

Public usersesion      As New Procesos

Dim ConsultaCriterio   As String, Inserta As String, Actualiza As String, Elimina As String

Dim Error              As Boolean

Dim registro           As Integer

Dim ClaveAnterior      As String, SeCambio As Integer

Dim arreglo()          As String

Dim vUsuarioId         As Integer

Private Sub combo1_Click(Index As Integer)
    vUsuarioId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
End Sub

Private Sub combo1_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub Command1_Click()

    Dim a As Integer
    
    Error = False
    Call usersesion.Consulta("Execute Consulta139", mi_conexion, mi_recordset, Error, False)
     
    If mi_recordset.RecordCount > 0 Then
        a = 0
        ReDim arreglo(mi_recordset.RecordCount, 0 To 2) As String
        
        While Not mi_recordset.EOF
            
            arreglo(a, 0) = mi_recordset("NumAgente").value
            arreglo(a, 1) = mi_recordset("NombreAgente").value
            
            mi_recordset.MoveNext
            a = a + 1

        Wend
        
        mi_recordset.Close
        Set mi_recordset = Nothing
    End If

End Sub

Private Sub Command2_Click()

    Dim a             As Integer

    Dim cadenabuscada As String
    
    Grid2.Rows = UBound(arreglo)

    For a = LBound(arreglo) To UBound(arreglo) - 1
        
        Grid2.TextMatrix(a, 0) = arreglo(a, 0)
        Grid2.TextMatrix(a, 1) = arreglo(a, 1)
        
        cadenabuscada = InStr(1, arreglo(a, 1), Text2)

        If cadenabuscada > 0 Then
        
        End If

    Next

End Sub

'dim Arreglo(

Private Sub Form_Load()
    Ajusta Me
    Aplicar_skin Me
    
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
    
    If Error = True Then MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & "¡Por favor cierra la ventana y avisale a tu administrador!", vbCritical, "Uniformes Altima": DesactivaBotones: Exit Sub
    
    LlenaCombo1 0
    ArmadoGeneral
    
End Sub

Private Sub Form_Resize()
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set CATALOGO_DE_AGENTES = Nothing
End Sub

Public Sub ArmadoGeneral()
    Error = False
    'Consulta para saber si ya existen Telas en la bd
    Call usersesion.Consulta("Execute Consulta142", mi_conexion, mi_recordset, Error, False)
     
    If mi_recordset.RecordCount > 0 Then
        
        InhabilitaControles
        TamañoControles
        BotonesInicial
        
        LimpiaControles
        llenadatos
        mi_recordset.Close
        Set mi_recordset = Nothing
        
    Else
        mi_recordset.Close
        Set mi_recordset = Nothing
        LimpiaControles
        InhabilitaControles
        TamañoControles
        BotonesSinDatos
    End If

End Sub

Public Sub llenadatos()
    
    Text1 = mi_recordset("NumAgente").value
    Text2 = mi_recordset("NombreAgente").value
    Text30 = mi_recordset("Email").value
    Text29 = mi_recordset("Comisión").value
    Text3 = mi_recordset("VentaEne").value
    Text4 = mi_recordset("VentaFeb").value
    Text5 = mi_recordset("VentaMar").value
    Text6 = mi_recordset("VentaAbr").value
    Text7 = mi_recordset("VentaMay").value
    Text8 = mi_recordset("VentaJun").value
    Text9 = mi_recordset("VentaJul").value
    Text10 = mi_recordset("VentaAgo").value
    Text11 = mi_recordset("VentaSep").value
    Text12 = mi_recordset("VentaOct").value
    Text13 = mi_recordset("VentaNov").value
    Text14 = mi_recordset("VentaDic").value
    Text27 = mi_recordset("VentaAño").value
    Text15 = mi_recordset("ComisiónEne").value
    Text16 = mi_recordset("ComisiónFeb").value
    Text17 = mi_recordset("ComisiónMar").value
    Text18 = mi_recordset("ComisiónAbr").value
    Text19 = mi_recordset("ComisiónMAy").value
    Text20 = mi_recordset("ComisiónJun").value
    Text21 = mi_recordset("ComisiónJul").value
    Text22 = mi_recordset("ComisiónAgo").value
    Text23 = mi_recordset("ComisiónSep").value
    Text24 = mi_recordset("ComisiónOct").value
    Text25 = mi_recordset("ComisiónNov").value
    Text26 = mi_recordset("ComisiónDic").value
    Text28 = mi_recordset("ComisiónAño").value
    Combo1(0).Text = mi_recordset("Usuario").value
    vUsuarioId = mi_recordset("UsuarioId").value
End Sub

Public Sub LimpiaControles()
    Text2.Text = ""
    Text30.Text = ""
    Text3.Text = ""
    Text4.Text = ""
    Text5.Text = ""
    Text6.Text = ""
    Text7.Text = ""
    Text8.Text = ""
    Text9.Text = ""
    Text10.Text = ""
    Text11.Text = ""
    Text12.Text = ""
    Text13.Text = ""
    Text14.Text = ""
    Text15.Text = ""
    Text16.Text = ""
    Text17.Text = ""
    Text18.Text = ""
    Text19.Text = ""
    Text20.Text = ""
    Text21.Text = ""
    Text22.Text = ""
    Text23.Text = ""
    Text24.Text = ""
    Text25.Text = ""
    Text26.Text = ""
    Text27.Text = ""
    Text28.Text = ""
    Text29.Text = ""
    Combo1(0).Text = "Sin Definir"
    vUsuarioId = 0
End Sub

Public Sub HabilitaControles()
    Text1.Locked = True
    Text2.Locked = False
    Text30.Locked = False
    Text3.Locked = False
    Text4.Locked = False
    Text5.Locked = False
    Text6.Locked = False
    Text7.Locked = False
    Text8.Locked = False
    Text9.Locked = False
    Text10.Locked = False
    Text11.Locked = False
    Text12.Locked = False
    Text13.Locked = False
    Text14.Locked = False
    Text15.Locked = False
    Text16.Locked = False
    Text17.Locked = False
    Text18.Locked = False
    Text19.Locked = False
    Text20.Locked = False
    Text21.Locked = False
    Text22.Locked = False
    Text23.Locked = False
    Text24.Locked = False
    Text25.Locked = False
    Text26.Locked = False
    Text27.Locked = False
    Text28.Locked = False
    Text29.Locked = False
    Combo1(0).Locked = False
End Sub

Public Sub InhabilitaControles()
    Text1.Locked = False
    Text2.Locked = True
    Text30.Locked = True
    Text3.Locked = True
    Text4.Locked = True
    Text5.Locked = True
    Text6.Locked = True
    Text7.Locked = True
    Text8.Locked = True
    Text9.Locked = True
    Text10.Locked = True
    Text11.Locked = True
    Text12.Locked = True
    Text13.Locked = True
    Text14.Locked = True
    Text15.Locked = True
    Text16.Locked = True
    Text17.Locked = True
    Text18.Locked = True
    Text19.Locked = True
    Text20.Locked = True
    Text21.Locked = True
    Text22.Locked = True
    Text23.Locked = True
    Text24.Locked = True
    Text25.Locked = True
    Text26.Locked = True
    Text27.Locked = True
    Text28.Locked = True
    Text29.Locked = True
    Combo1(0).Locked = True
End Sub

Public Sub TamañoControles()
    Text1.MaxLength = 3
    Text2.MaxLength = 30
    Text30.MaxLength = 50
    Text29.MaxLength = 5
    Text3.MaxLength = 10
    Text4.MaxLength = 10
    Text5.MaxLength = 10
    Text6.MaxLength = 10
    Text7.MaxLength = 10
    Text8.MaxLength = 10
    Text9.MaxLength = 10
    Text10.MaxLength = 10
    Text11.MaxLength = 10
    Text12.MaxLength = 10
    Text13.MaxLength = 10
    Text14.MaxLength = 10
    Text27.MaxLength = 10
    Text15.MaxLength = 10
    Text16.MaxLength = 10
    Text17.MaxLength = 10
    Text18.MaxLength = 10
    Text19.MaxLength = 10
    Text20.MaxLength = 10
    Text21.MaxLength = 10
    Text22.MaxLength = 10
    Text23.MaxLength = 10
    Text24.MaxLength = 10
    Text25.MaxLength = 10
    Text26.MaxLength = 10
    Text28.MaxLength = 10
End Sub

Public Sub DesactivaBotones()
    cmdAgregar.Enabled = False
    cmdGuardar.Enabled = False
    cmdBusquedaAvanzada.Enabled = False
    cmdModificar.Enabled = False
    cmdEliminar.Enabled = False
    cmdInforme.Enabled = False
    cmdCerrar.Enabled = False
    cmdControles(0).Enabled = False
    cmdControles(1).Enabled = False
    cmdControles(2).Enabled = False
    cmdControles(3).Enabled = False
End Sub

Public Sub BotonesInicial()
    cmdAgregar.Enabled = True
    cmdGuardar.Enabled = False
    cmdBusquedaAvanzada.Enabled = True
    cmdModificar.Enabled = True
    cmdEliminar.Enabled = True
    cmdInforme.Enabled = True
    cmdCerrar.Enabled = True
    cmdControles(0).Enabled = True
    cmdControles(1).Enabled = True
    cmdControles(2).Enabled = True
    cmdControles(3).Enabled = True
End Sub

Public Sub BotonesAgregar()
    cmdAgregar.Enabled = True
    cmdGuardar.Enabled = True
    cmdBusquedaAvanzada.Enabled = False
    cmdModificar.Enabled = False
    cmdEliminar.Enabled = False
    cmdInforme.Enabled = False
    cmdCerrar.Enabled = True
    cmdControles(0).Enabled = False
    cmdControles(1).Enabled = False
    cmdControles(2).Enabled = False
    cmdControles(3).Enabled = False
    
End Sub

Public Sub BotonesModificar()
    Text1.Locked = True
    cmdAgregar.Enabled = False
    cmdGuardar.Enabled = True
    cmdBusquedaAvanzada.Enabled = False
    cmdModificar.Enabled = True
    cmdEliminar.Enabled = False
    cmdInforme.Enabled = False
    cmdCerrar.Enabled = True
    cmdControles(0).Enabled = False
    cmdControles(1).Enabled = False
    cmdControles(2).Enabled = False
    cmdControles(3).Enabled = False
End Sub

Public Sub BotonesSinDatos()
    cmdAgregar.Enabled = True
    cmdGuardar.Enabled = False
    cmdBusquedaAvanzada.Enabled = True
    cmdModificar.Enabled = False
    cmdEliminar.Enabled = False
    cmdInforme.Enabled = False
    cmdCerrar.Enabled = True
    cmdControles(0).Enabled = False
    cmdControles(1).Enabled = False
    cmdControles(2).Enabled = False
    cmdControles(3).Enabled = False
End Sub

Private Sub cmdAgregar_Click()

    If Left(cmdAgregar.Caption, 8) = "&Agregar" Then
        Text1.Text = ""
        'Añadir nuevo registro
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta140", mi_conexion, mi_recordset, False, False)
    
        Text1 = mi_recordset("MAXIMO").value
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        cmdAgregar.Caption = "Cancelar"
        cmdAgregar.Picture = Picture3.Picture
        cmdAgregar.ToolTipText = "Cancelar"
        
        vUsuarioId = 0
        HabilitaControles
        LimpiaControles
        Text2.SetFocus
        BotonesAgregar
    
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        
        cmdAgregar.Caption = "&Agregar"
        cmdAgregar.Picture = Picture1.Picture
        cmdAgregar.ToolTipText = "Agregar un Registro"
        
        ArmadoGeneral
        
    End If

End Sub

Private Sub cmdGuardar_Click()
    
    If Text2.Text = "" Then
        MsgBox "Proporcione El Nombre del Agente", vbInformation + vbOKOnly
        Text2.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
        
    ElseIf Text29.Text = "" Then
        MsgBox "Proporcione la Comisión", vbInformation + vbOKOnly
        Text29.SetFocus
        cmdAgregar.Caption = "Cancelar"

        Exit Sub
    
    Else

        If Text3.Text = "" Then
            Text3.Text = 0
        End If
        
        If Text4.Text = "" Then
            Text4.Text = 0
        End If
        
        If Text5.Text = "" Then
            Text5.Text = 0
        End If
        
        If Text6.Text = "" Then
            Text6.Text = 0
        End If
        
        If Text7.Text = "" Then
            Text7.Text = 0
        End If
        
        If Text8.Text = "" Then
            Text8.Text = 0
        End If
        
        If Text9.Text = "" Then
            Text9.Text = 0
        End If
        
        If Text10.Text = "" Then
            Text10.Text = 0
        End If
               
        If Text11.Text = "" Then
            Text11.Text = 0
        End If
               
        If Text12.Text = "" Then
            Text12.Text = 0
        End If
               
        If Text13.Text = "" Then
            Text13.Text = 0
        End If
               
        If Text14.Text = "" Then
            Text14.Text = 0
        End If
               
        If Text27.Text = "" Then
            Text27.Text = 0
        End If
               
        If Text15.Text = "" Then
            Text15.Text = 0
        End If
               
        If Text16.Text = "" Then
            Text16.Text = 0
        End If
        
        If Text17.Text = "" Then
            Text17.Text = 0
        End If
        
        If Text18.Text = "" Then
            Text18.Text = 0
        End If
               
        If Text19.Text = "" Then
            Text19.Text = 0
        End If
               
        If Text20.Text = "" Then
            Text20.Text = 0
        End If
               
        If Text21.Text = "" Then
            Text21.Text = 0
        End If
       
        If Text22.Text = "" Then
            Text22.Text = 0
        End If
       
        If Text23.Text = "" Then
            Text23.Text = 0
        End If
        
        If Text24.Text = "" Then
            Text24.Text = 0
        End If
        
        If Text25.Text = "" Then
            Text25.Text = 0
        End If
        
        If Text26.Text = "" Then
            Text26.Text = 0
        End If

        If Text28.Text = "" Then
            Text28.Text = 0
        End If
        
        If cmdAgregar.Enabled = True Then
            
            'Consulta para saber si la CveTela ya esta dada de alta
            '
            Error = False
            Call usersesion.Consulta("Execute Consulta141 " & Text1.Text, mi_conexion, mi_recordset, Error, False)
            
            Set Label100.DataSource = mi_recordset
            Label100.DataField = "NumAgente"
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            If Label100 = "" Then
                
                'Datos a insertar
                
                Inserta = "Execute Agregar22 "
                Inserta = Inserta & "" & Text1.Text & ","
                Inserta = Inserta & "'" & Text2.Text & "',"
                Inserta = Inserta & "'" & Text30.Text & "',"
                Inserta = Inserta & "" & Text29.Text & ","
                Inserta = Inserta & "" & Text3.Text & ","
                Inserta = Inserta & "" & Text4.Text & ","
                Inserta = Inserta & "" & Text5.Text & ","
                Inserta = Inserta & "" & Text6.Text & ","
                Inserta = Inserta & "" & Text7.Text & ","
                Inserta = Inserta & "" & Text8.Text & ","
                Inserta = Inserta & "" & Text9.Text & ","
                Inserta = Inserta & "" & Text10.Text & ","
                Inserta = Inserta & "" & Text11.Text & ","
                Inserta = Inserta & "" & Text12.Text & ","
                Inserta = Inserta & "" & Text13.Text & ","
                Inserta = Inserta & "" & Text14.Text & ","
                Inserta = Inserta & "" & Text27.Text & ","
                Inserta = Inserta & "" & Text15.Text & ","
                Inserta = Inserta & "" & Text16.Text & ","
                Inserta = Inserta & "" & Text17.Text & ","
                Inserta = Inserta & "" & Text18.Text & ","
                Inserta = Inserta & "" & Text19.Text & ","
                Inserta = Inserta & "" & Text20.Text & ","
                Inserta = Inserta & "" & Text21.Text & ","
                Inserta = Inserta & "" & Text22.Text & ","
                Inserta = Inserta & "" & Text23.Text & ","
                Inserta = Inserta & "" & Text24.Text & ","
                Inserta = Inserta & "" & Text25.Text & ","
                Inserta = Inserta & "" & Text26.Text & ","
                Inserta = Inserta & "" & Text28.Text & ","
                Inserta = Inserta & "" & vUsuarioId & ""
                
                Error = False
                registro = 0
                Set mi_comando = Nothing
                Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
                
                If registro > 0 Then
                    MsgBox "El registro se ha insertado", vbInformation, "Uniformes Altima"
                    SeCambio = 0
                    cmdAgregar.Caption = "&Agregar"
                    cmdAgregar.Picture = Picture1.Picture
                    cmdAgregar.ToolTipText = "Agregar un Registro"
                End If

            Else
                MsgBox "El agente ya existe, no se puede guardar", vbCritical, "Uniformes Altima"

                Exit Sub

            End If
            
        Else
            Actualiza = "Execute Actualizar34 "
            Actualiza = Actualiza & "" & Text1 & ","
            Actualiza = Actualiza & "'" & Text2.Text & "',"
            Actualiza = Actualiza & "'" & Text30.Text & "',"
            Actualiza = Actualiza & "" & Text29.Text & ","
            Actualiza = Actualiza & "" & Text3.Text & ","
            Actualiza = Actualiza & "" & Text4.Text & ","
            Actualiza = Actualiza & "" & Text5.Text & ","
            Actualiza = Actualiza & "" & Text6.Text & ","
            Actualiza = Actualiza & "" & Text7.Text & ","
            Actualiza = Actualiza & "" & Text8.Text & ","
            Actualiza = Actualiza & "" & Text9.Text & ","
            Actualiza = Actualiza & "" & Text10.Text & ","
            Actualiza = Actualiza & "" & Text11.Text & ","
            Actualiza = Actualiza & "" & Text12.Text & ","
            Actualiza = Actualiza & "" & Text13.Text & ","
            Actualiza = Actualiza & "" & Text14.Text & ","
            Actualiza = Actualiza & "" & Text27.Text & ","
            Actualiza = Actualiza & "" & Text15.Text & ","
            Actualiza = Actualiza & "" & Text16.Text & ","
            Actualiza = Actualiza & "" & Text17.Text & ","
            Actualiza = Actualiza & "" & Text18.Text & ","
            Actualiza = Actualiza & "" & Text19.Text & ","
            Actualiza = Actualiza & "" & Text20.Text & ","
            Actualiza = Actualiza & "" & Text21.Text & ","
            Actualiza = Actualiza & "" & Text22.Text & ","
            Actualiza = Actualiza & "" & Text23.Text & ","
            Actualiza = Actualiza & "" & Text24.Text & ","
            Actualiza = Actualiza & "" & Text25.Text & ","
            Actualiza = Actualiza & "" & Text26.Text & ","
            Actualiza = Actualiza & "" & Text28.Text & ","
            Actualiza = Actualiza & "" & vUsuarioId & ""
            
            Error = False
            registro = 0
            Set mi_comando = Nothing
            Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
            
            If registro > 0 Then
                MsgBox "El registro se ha actualizado", vbInformation + vbOKOnly
                SeCambio = 0
                cmdModificar.Caption = "&Modificar"
                cmdModificar.Picture = Picture2.Picture
                cmdModificar.ToolTipText = "Modificar un Registro"
            End If
        End If
    End If

    'Hacer el armado General
    ArmadoGeneral
    
End Sub

Private Sub cmdModificar_Click()

    If Left(cmdModificar.Caption, 10) = "&Modificar" Then
        cmdModificar.Caption = "Cancelar"
        cmdModificar.Picture = Picture3.Picture
        cmdModificar.ToolTipText = "Cancelar"
        BotonesModificar
        HabilitaControles
        Text2.SelLength = Len(Text2.Text)
        Text2.SetFocus
    
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        cmdModificar.Caption = "&Modificar"
        cmdModificar.Picture = Picture2.Picture
        cmdModificar.ToolTipText = "Modificar un Registro"
        
        ArmadoGeneral
        SeCambio = 0
        Text2.SetFocus
    End If

End Sub

Private Sub cmdBusquedaAvanzada_Click()

    Dim fBusqueda As BusquedaGral

    If SeCambio = 0 Then

        Set fBusqueda = New BusquedaGral
        NameConecction = 0
        Query = "Select * FROM TAgentes"
        Call fBusqueda.Cargar(NameConecction, Query)
    
        'Si se selecciono un cliente el valor debe ser diferente de cero
        If NameConecction = "0" Or NameConecction = "" Then
    
            If ClaveAnterior <> "" Then
                Text1 = ClaveAnterior
            End If
        
        Else
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta143 " & NameConecction, mi_conexion, mi_recordset, False, False)
        
            If mi_recordset.BOF Then
                MsgBox "El Agente que busca no existe", vbCritical, "Uniformes Altima"
                mi_recordset.Close
                Set mi_recordset = Nothing
            Else
                llenadatos
                mi_recordset.Close
                Set mi_recordset = Nothing
                cmdModificar.Caption = "Cancelar"
                cmdModificar.Picture = Picture3.Picture
                cmdModificar.ToolTipText = "Cancelar"
                BotonesModificar
                HabilitaControles
                Text1.Locked = True
                Text2.SelLength = Len(Text2.Text)
                Text2.SetFocus
            End If
        End If

    ElseIf SeCambio = 1 Then
    
        If Text1 = "" Then
            MsgBox "Introduce un numero de agente para realizar la búsqueda.", vbCritical, "Uniformes Altima"
        Else
        
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta144 " & Text1, mi_conexion, mi_recordset, False, False)
        
            'Si no esta el registro
            If mi_recordset.BOF Then
                MsgBox "El Agente que busca no existe", vbCritical, "Uniformes Altima"
                Text1 = ClaveAnterior
                SeCambio = 0
                Text2.SetFocus
                mi_recordset.Close
                Set mi_recordset = Nothing
            Else
                'si esta el registro, entra a los procedimiento
                llenadatos
                mi_recordset.Close
                Set mi_recordset = Nothing
                cmdModificar.Caption = "Cancelar"
                cmdModificar.Picture = Picture3.Picture
                cmdModificar.ToolTipText = "Cancelar"
                BotonesModificar
                HabilitaControles
                Text1.Locked = True
                Text2.SelLength = Len(Text2.Text)
                Text2.SetFocus
            End If
        End If

    End If

End Sub

Private Sub cmdEliminar_Click()

    If MsgBox("¿Esta seguro que desea eliminar el registro?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        
        'Datos a insertar
        
        Elimina = "Execute Eliminar12 " & Text1
        
        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
        
        If registro > 0 Then
        
            MsgBox "El registro se ha eliminado", vbInformation, "Uniformes Altima"
        
        End If
        
        ArmadoGeneral
        
    End If

End Sub

Private Sub cmdinforme_Click()

    If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

        Set objAccess = New Access.Application

        On Error Resume Next

        With objAccess
            .OpenCurrentDatabase (Path_BD_Reportes), False
            .Visible = False
            .DoCmd.OpenReport "IAgentes", acViewPreview
            .DoCmd.Maximize
            .Application.Visible = True
        End With
        
        Set objAccess = Nothing

    End If

End Sub

Private Sub cmdCerrar_Click()
    mi_conexion.Close
    Unload Me
End Sub

Private Sub cmdControles_Click(Index As Integer)
    MoverRegistro (Index)

    If mi_recordset.RecordCount > 0 Then llenadatos
    mi_recordset.Close
End Sub

Public Sub MoverRegistro(ByVal Button As Integer)
    
    'Realiza la consulta buscando la CveTela & _
     de acuerdo a lo que esta escrito en el text1
    Error = False
    Call usersesion.Consulta("Execute Consulta142", mi_conexion, mi_recordset, Error, False)
    mi_recordset.Find "NumAgente=" & Trim(Text1.Text) & ""
    
    If mi_recordset.RecordCount = 0 Then Exit Sub 'si es 0 sale del procedimiento
    
    Select Case Button

        Case 0: mi_recordset.MoveFirst 'mueve al primer registro existente

        Case 1: mi_recordset.MovePrevious: If mi_recordset.BOF Then mi_recordset.MoveFirst 'mueve al anterior registro existente

        Case 2: mi_recordset.MoveNext: If mi_recordset.EOF Then mi_recordset.MoveLast 'mueve al siguiente registro existente

        Case 3: mi_recordset.MoveLast 'mueve al ultimo registro existente
    End Select

End Sub

Private Sub Text1_Click()

    If Text1 <> "" Then
        ClaveAnterior = Text1.Text
        SeCambio = 1
    End If

End Sub

Private Sub Text1_Validate(Cancel As Boolean)
    
    If Text1 <> "" Then
        
        SeCambio = 1
    Else
        
        SeCambio = 0
    End If

End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text29_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 46 Or KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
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

Private Sub Text4_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text5_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text6_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text7_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text8_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text9_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text10_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text11_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text12_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text13_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text14_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text27_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text15_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text16_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text17_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text18_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text19_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text20_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text21_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text22_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text23_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text24_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text25_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text26_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text28_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub LlenaCombo1(pIndice As Integer)
    vUsuarioId = 0
    xQuery = "Execute ComboUsuarios"
  
    With Combo1(pIndice)
        .Clear
    
        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)

        .AddItem "Sin Definir"
        .ItemData(.NewIndex) = 0
        
        If Not mi_recordset.EOF Then
        
            Do While Not mi_recordset.EOF
                .AddItem Trim$(mi_recordset.Fields("Descripcion"))
                .ItemData(.NewIndex) = mi_recordset.Fields("CampoId")

                mi_recordset.MoveNext
            Loop

        End If

        mi_recordset.Close
        Set mi_recordset = Nothing
    End With

End Sub

