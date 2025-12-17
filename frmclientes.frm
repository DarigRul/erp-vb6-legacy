VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form CATALOGO_DE_CLIENTES 
   BackColor       =   &H80000005&
   Caption         =   "Catalogo de Clientes"
   ClientHeight    =   8550
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   11400
   ForeColor       =   &H80000007&
   Icon            =   "frmclientes.frx":0000
   LinkTopic       =   "CATALOGO_DE_CLIENTES"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   Picture         =   "frmclientes.frx":038A
   ScaleHeight     =   8550
   ScaleWidth      =   11400
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.TextBox Text13 
      BackColor       =   &H80000000&
      Height          =   285
      Left            =   9360
      TabIndex        =   10
      Top             =   6960
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Cerrar"
      Height          =   735
      Left            =   10380
      MouseIcon       =   "frmclientes.frx":39803
      MousePointer    =   99  'Custom
      Picture         =   "frmclientes.frx":39B0D
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Salir de la Ventana"
      Top             =   240
      Width           =   855
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   7260
      MouseIcon       =   "frmclientes.frx":39E17
      MousePointer    =   99  'Custom
      Picture         =   "frmclientes.frx":3A121
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Guardar un Registro"
      Top             =   240
      Width           =   855
   End
   Begin VB.CommandButton cmdAgregar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Agregar"
      Height          =   735
      Left            =   5340
      MouseIcon       =   "frmclientes.frx":3A5E8
      MousePointer    =   99  'Custom
      Picture         =   "frmclientes.frx":3A8F2
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Agregar un Registro"
      Top             =   240
      Width           =   855
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   6300
      MouseIcon       =   "frmclientes.frx":3AD8C
      MousePointer    =   99  'Custom
      Picture         =   "frmclientes.frx":3B096
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Modificar un Registro"
      Top             =   240
      Width           =   855
   End
   Begin VB.CommandButton cmdInforme 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Catalogo"
      Height          =   735
      Left            =   9300
      MouseIcon       =   "frmclientes.frx":3B4EC
      MousePointer    =   99  'Custom
      Picture         =   "frmclientes.frx":3B7F6
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Vista Previa del Informe"
      Top             =   240
      Width           =   855
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   1
      Left            =   6840
      MouseIcon       =   "frmclientes.frx":3BC8B
      MousePointer    =   99  'Custom
      Picture         =   "frmclientes.frx":3BF95
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Ir al Registro Anterior"
      Top             =   6960
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   0
      Left            =   6120
      MouseIcon       =   "frmclientes.frx":3C3D7
      MousePointer    =   99  'Custom
      Picture         =   "frmclientes.frx":3C6E1
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Ir al Primer Registro"
      Top             =   6960
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   2
      Left            =   7560
      MouseIcon       =   "frmclientes.frx":3CB23
      MousePointer    =   99  'Custom
      Picture         =   "frmclientes.frx":3CE2D
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Ir al Registro Siguiente"
      Top             =   6960
      Width           =   615
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   615
      Index           =   3
      Left            =   8280
      MouseIcon       =   "frmclientes.frx":3D26F
      MousePointer    =   99  'Custom
      Picture         =   "frmclientes.frx":3D579
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Ir al Ultimo Registro"
      Top             =   6960
      Width           =   615
   End
   Begin VB.CommandButton cmdBusquedaClientes 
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
      Left            =   8220
      MouseIcon       =   "frmclientes.frx":3D9BB
      MousePointer    =   99  'Custom
      Picture         =   "frmclientes.frx":3DCC5
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   240
      Width           =   855
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   5535
      Left            =   2220
      TabIndex        =   11
      Top             =   1200
      Width           =   9015
      _ExtentX        =   15901
      _ExtentY        =   9763
      _Version        =   393216
      TabHeight       =   520
      BackColor       =   14737632
      TabCaption(0)   =   "Clientes"
      TabPicture(0)   =   "frmclientes.frx":3DFCF
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Image3"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label3(0)"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label4"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label9(1)"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label8(2)"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Label7(3)"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Label6(4)"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Label5(5)"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Label10(6)"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Label11(1)"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Label16(2)"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "Label12(3)"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "Label15(4)"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "Label13(6)"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "Label33"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "Label2"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "Text1"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "Text2"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "Text3"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "Text4"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "Text5"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "Text6"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "Text7"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "Text8"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "Text9"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "Text10"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "Text12"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).Control(27)=   "Text11"
      Tab(0).Control(27).Enabled=   0   'False
      Tab(0).Control(28)=   "Text15"
      Tab(0).Control(28).Enabled=   0   'False
      Tab(0).Control(29)=   "Text16"
      Tab(0).Control(29).Enabled=   0   'False
      Tab(0).Control(30)=   "CboAgente"
      Tab(0).Control(30).Enabled=   0   'False
      Tab(0).ControlCount=   31
      TabCaption(1)   =   "Clientes Facturados"
      TabPicture(1)   =   "frmclientes.frx":3DFEB
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Image2"
      Tab(1).Control(1)=   "Frame1"
      Tab(1).ControlCount=   2
      TabCaption(2)   =   "Sucursales"
      TabPicture(2)   =   "frmclientes.frx":3E007
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Image4"
      Tab(2).Control(1)=   "Frame2"
      Tab(2).ControlCount=   2
      Begin VB.ComboBox CboAgente 
         BackColor       =   &H80000004&
         Height          =   315
         Left            =   1560
         TabIndex        =   88
         Text            =   "CboAgente"
         ToolTipText     =   "Selecciona el Agente de Ventas"
         Top             =   3600
         Width           =   3015
      End
      Begin VB.TextBox Text16 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   7320
         TabIndex        =   87
         Top             =   3600
         Width           =   1575
      End
      Begin VB.TextBox Text15 
         BackColor       =   &H80000004&
         Height          =   885
         Left            =   1560
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   86
         Top             =   4080
         Width           =   7335
      End
      Begin VB.TextBox Text11 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   1560
         TabIndex        =   85
         Top             =   3120
         Width           =   3495
      End
      Begin VB.TextBox Text12 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   5880
         TabIndex        =   84
         Top             =   3120
         Width           =   3015
      End
      Begin VB.TextBox Text10 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   5880
         TabIndex        =   83
         Top             =   2640
         Width           =   3015
      End
      Begin VB.TextBox Text9 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   1560
         TabIndex        =   82
         Top             =   2640
         Width           =   3495
      End
      Begin VB.TextBox Text8 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   5880
         TabIndex        =   81
         Top             =   2160
         Width           =   3015
      End
      Begin VB.TextBox Text7 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   1560
         TabIndex        =   80
         Top             =   2160
         Width           =   3495
      End
      Begin VB.TextBox Text6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   8040
         TabIndex        =   79
         Top             =   1680
         Width           =   855
      End
      Begin VB.TextBox Text5 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   1560
         TabIndex        =   78
         Top             =   1680
         Width           =   4935
      End
      Begin VB.TextBox Text4 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   7560
         TabIndex        =   77
         Top             =   1200
         Width           =   1335
      End
      Begin VB.TextBox Text3 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   1560
         TabIndex        =   76
         Top             =   1200
         Width           =   4935
      End
      Begin VB.TextBox Text2 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   3840
         TabIndex        =   75
         Top             =   720
         Width           =   5055
      End
      Begin VB.TextBox Text1 
         Alignment       =   2  'Center
         BackColor       =   &H00808080&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000003&
         Height          =   360
         Left            =   1560
         TabIndex        =   74
         Top             =   720
         Width           =   615
      End
      Begin VB.Frame Frame1 
         Caption         =   "Frame1"
         Height          =   5085
         Left            =   -74880
         TabIndex        =   47
         Top             =   360
         Width           =   8745
         Begin VB.TextBox Text38 
            BackColor       =   &H00C0FFFF&
            Height          =   285
            Left            =   2400
            TabIndex        =   132
            Top             =   3960
            Width           =   615
         End
         Begin VB.TextBox Text35 
            BackColor       =   &H00C0FFFF&
            Height          =   285
            Left            =   240
            TabIndex        =   126
            Top             =   3960
            Width           =   615
         End
         Begin VB.TextBox Text36 
            BackColor       =   &H00C0FFFF&
            Height          =   285
            Left            =   960
            TabIndex        =   125
            Top             =   3960
            Width           =   615
         End
         Begin VB.TextBox Text37 
            BackColor       =   &H00C0FFFF&
            Height          =   285
            Left            =   1680
            TabIndex        =   124
            Top             =   3960
            Width           =   615
         End
         Begin VB.TextBox Text24 
            BackColor       =   &H00C0FFFF&
            Height          =   285
            Left            =   2400
            TabIndex        =   56
            Top             =   3600
            Width           =   615
         End
         Begin VB.TextBox Text23 
            BackColor       =   &H00C0FFFF&
            Height          =   285
            Left            =   1680
            TabIndex        =   55
            Top             =   3600
            Width           =   615
         End
         Begin VB.TextBox Text22 
            BackColor       =   &H00C0FFFF&
            Height          =   285
            Left            =   120
            TabIndex        =   54
            Top             =   3600
            Width           =   735
         End
         Begin VB.TextBox Text21 
            BackColor       =   &H00C0FFFF&
            Height          =   285
            Left            =   960
            TabIndex        =   53
            Top             =   3600
            Width           =   615
         End
         Begin VB.TextBox Text20 
            BackColor       =   &H00C0FFFF&
            Height          =   285
            Left            =   2400
            TabIndex        =   52
            Top             =   3240
            Width           =   615
         End
         Begin VB.TextBox Text19 
            BackColor       =   &H00C0FFFF&
            Height          =   285
            Left            =   1680
            TabIndex        =   51
            Top             =   3240
            Width           =   615
         End
         Begin VB.TextBox Text18 
            BackColor       =   &H00C0FFFF&
            Height          =   285
            Left            =   960
            TabIndex        =   50
            Top             =   3240
            Width           =   615
         End
         Begin VB.TextBox Text17 
            BackColor       =   &H00C0FFFF&
            Height          =   285
            Left            =   120
            TabIndex        =   49
            Top             =   3240
            Width           =   735
         End
         Begin MSFlexGridLib.MSFlexGrid Grid4 
            Height          =   975
            Left            =   0
            TabIndex        =   48
            Top             =   2040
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
            Height          =   5085
            Left            =   0
            TabIndex        =   57
            Top             =   0
            Width           =   8745
            _ExtentX        =   15425
            _ExtentY        =   8969
            _Version        =   393216
            BackColor       =   12632256
            BackColorFixed  =   8421504
            BackColorSel    =   8421504
            ForeColorSel    =   0
            BackColorBkg    =   14737632
            GridColor       =   16777215
            GridColorFixed  =   16777215
            AllowUserResizing=   1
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
         Begin VB.Label Label75 
            Caption         =   "Label75"
            Height          =   255
            Left            =   2820
            TabIndex        =   131
            Top             =   900
            Width           =   615
         End
         Begin VB.Label Label74 
            Caption         =   "Label74"
            Height          =   255
            Left            =   2820
            TabIndex        =   130
            Top             =   660
            Width           =   615
         End
         Begin VB.Label Label72 
            Caption         =   "Label72"
            Height          =   255
            Left            =   1920
            TabIndex        =   129
            Top             =   1560
            Width           =   615
         End
         Begin VB.Label Label71 
            Caption         =   "Label71"
            Height          =   255
            Left            =   1920
            TabIndex        =   128
            Top             =   1320
            Width           =   615
         End
         Begin VB.Label Label73 
            Caption         =   "Label73"
            Height          =   255
            Left            =   1920
            TabIndex        =   127
            Top             =   1800
            Width           =   615
         End
         Begin VB.Label Label68 
            Caption         =   "Label68"
            Height          =   255
            Left            =   1920
            TabIndex        =   123
            Top             =   600
            Width           =   615
         End
         Begin VB.Label Label69 
            Caption         =   "Label69"
            Height          =   255
            Left            =   1920
            TabIndex        =   122
            Top             =   840
            Width           =   615
         End
         Begin VB.Label Label70 
            Caption         =   "Label70"
            Height          =   255
            Left            =   1920
            TabIndex        =   121
            Top             =   1080
            Width           =   615
         End
         Begin VB.Label Label35 
            Caption         =   "Label35"
            Height          =   255
            Left            =   1080
            TabIndex        =   73
            Top             =   2280
            Width           =   615
         End
         Begin VB.Label Label34 
            Caption         =   "Label34"
            Height          =   255
            Left            =   1080
            TabIndex        =   72
            Top             =   2040
            Width           =   615
         End
         Begin VB.Label Label32 
            Caption         =   "Label32"
            Height          =   255
            Left            =   1080
            TabIndex        =   71
            Top             =   1800
            Width           =   615
         End
         Begin VB.Label Label31 
            Caption         =   "Label31"
            Height          =   255
            Left            =   1080
            TabIndex        =   70
            Top             =   1560
            Width           =   615
         End
         Begin VB.Label Label30 
            Caption         =   "Label30"
            Height          =   255
            Left            =   1080
            TabIndex        =   69
            Top             =   1320
            Width           =   615
         End
         Begin VB.Label Label29 
            Caption         =   "Label29"
            Height          =   255
            Left            =   1080
            TabIndex        =   68
            Top             =   1080
            Width           =   615
         End
         Begin VB.Label Label28 
            Caption         =   "Label28"
            Height          =   255
            Left            =   1080
            TabIndex        =   67
            Top             =   840
            Width           =   735
         End
         Begin VB.Label Label27 
            Caption         =   "Label27"
            Height          =   255
            Left            =   1080
            TabIndex        =   66
            Top             =   600
            Width           =   615
         End
         Begin VB.Label Label26 
            Caption         =   "Label26"
            Height          =   255
            Left            =   240
            TabIndex        =   65
            Top             =   2280
            Width           =   735
         End
         Begin VB.Label Label25 
            Caption         =   "Label25"
            Height          =   255
            Left            =   240
            TabIndex        =   64
            Top             =   2040
            Width           =   735
         End
         Begin VB.Label Label24 
            Caption         =   "Label24"
            Height          =   255
            Left            =   240
            TabIndex        =   63
            Top             =   1800
            Width           =   615
         End
         Begin VB.Label Label23 
            Caption         =   "Label23"
            Height          =   255
            Left            =   240
            TabIndex        =   62
            Top             =   1560
            Width           =   615
         End
         Begin VB.Label Label22 
            Caption         =   "Label22"
            Height          =   255
            Left            =   240
            TabIndex        =   61
            Top             =   1320
            Width           =   735
         End
         Begin VB.Label Label21 
            Caption         =   "Label21"
            Height          =   255
            Left            =   240
            TabIndex        =   60
            Top             =   1080
            Width           =   615
         End
         Begin VB.Label Label20 
            Caption         =   "Label20"
            Height          =   255
            Left            =   240
            TabIndex        =   59
            Top             =   840
            Width           =   615
         End
         Begin VB.Label Label19 
            Caption         =   "Label19"
            Height          =   255
            Left            =   240
            TabIndex        =   58
            Top             =   600
            Width           =   615
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Frame2"
         Height          =   5085
         Left            =   -74880
         TabIndex        =   12
         Top             =   360
         Width           =   8745
         Begin VB.TextBox Text25 
            BackColor       =   &H00C0FFFF&
            Height          =   285
            Left            =   120
            TabIndex        =   22
            Top             =   3240
            Width           =   735
         End
         Begin VB.TextBox Text26 
            BackColor       =   &H00C0FFFF&
            Height          =   285
            Left            =   960
            TabIndex        =   21
            Top             =   3240
            Width           =   615
         End
         Begin VB.TextBox Text27 
            BackColor       =   &H00C0FFFF&
            Height          =   285
            Left            =   1680
            TabIndex        =   20
            Top             =   3240
            Width           =   615
         End
         Begin VB.TextBox Text28 
            BackColor       =   &H00C0FFFF&
            Height          =   285
            Left            =   2400
            TabIndex        =   19
            Top             =   3240
            Width           =   615
         End
         Begin VB.TextBox Text29 
            BackColor       =   &H00C0FFFF&
            Height          =   285
            Left            =   120
            TabIndex        =   18
            Top             =   3600
            Width           =   735
         End
         Begin VB.TextBox Text30 
            BackColor       =   &H00C0FFFF&
            Height          =   285
            Left            =   960
            TabIndex        =   17
            Top             =   3600
            Width           =   615
         End
         Begin VB.TextBox Text31 
            BackColor       =   &H00C0FFFF&
            Height          =   285
            Left            =   1680
            TabIndex        =   16
            Top             =   3600
            Width           =   615
         End
         Begin VB.TextBox Text32 
            BackColor       =   &H00C0FFFF&
            Height          =   285
            Left            =   2400
            TabIndex        =   15
            Top             =   3600
            Width           =   615
         End
         Begin VB.TextBox Text33 
            BackColor       =   &H00C0FFFF&
            Height          =   285
            Left            =   3120
            TabIndex        =   14
            Top             =   3240
            Width           =   615
         End
         Begin VB.TextBox Text34 
            BackColor       =   &H00C0FFFF&
            Height          =   285
            Left            =   3120
            TabIndex        =   13
            Top             =   3600
            Width           =   615
         End
         Begin MSFlexGridLib.MSFlexGrid GridS2 
            Height          =   1095
            Left            =   120
            TabIndex        =   23
            Top             =   2040
            Visible         =   0   'False
            Width           =   3735
            _ExtentX        =   6588
            _ExtentY        =   1931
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
         Begin MSFlexGridLib.MSFlexGrid GridS1 
            Height          =   5085
            Left            =   0
            TabIndex        =   24
            Top             =   0
            Width           =   8745
            _ExtentX        =   15425
            _ExtentY        =   8969
            _Version        =   393216
            BackColor       =   12632256
            BackColorFixed  =   8421504
            BackColorSel    =   8421504
            ForeColorSel    =   0
            BackColorBkg    =   14737632
            GridColor       =   16777215
            GridColorFixed  =   16777215
            AllowUserResizing=   1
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
         Begin VB.Label Label38 
            Caption         =   "Label38"
            Height          =   255
            Left            =   240
            TabIndex        =   46
            Top             =   600
            Width           =   615
         End
         Begin VB.Label Label39 
            Caption         =   "Label39"
            Height          =   255
            Left            =   240
            TabIndex        =   45
            Top             =   840
            Width           =   615
         End
         Begin VB.Label Label40 
            Caption         =   "Label40"
            Height          =   255
            Left            =   240
            TabIndex        =   44
            Top             =   1080
            Width           =   615
         End
         Begin VB.Label Label41 
            Caption         =   "Label41"
            Height          =   255
            Left            =   240
            TabIndex        =   43
            Top             =   1320
            Width           =   735
         End
         Begin VB.Label Label42 
            Caption         =   "Label42"
            Height          =   255
            Left            =   240
            TabIndex        =   42
            Top             =   1560
            Width           =   615
         End
         Begin VB.Label Label43 
            Caption         =   "Label43"
            Height          =   255
            Left            =   240
            TabIndex        =   41
            Top             =   1800
            Width           =   615
         End
         Begin VB.Label Label44 
            Caption         =   "Label44"
            Height          =   255
            Left            =   240
            TabIndex        =   40
            Top             =   2040
            Width           =   735
         End
         Begin VB.Label Label45 
            Caption         =   "Label45"
            Height          =   255
            Left            =   240
            TabIndex        =   39
            Top             =   2280
            Width           =   735
         End
         Begin VB.Label Label46 
            Caption         =   "Label46"
            Height          =   255
            Left            =   1080
            TabIndex        =   38
            Top             =   600
            Width           =   615
         End
         Begin VB.Label Label47 
            Caption         =   "Label47"
            Height          =   255
            Left            =   1080
            TabIndex        =   37
            Top             =   840
            Width           =   735
         End
         Begin VB.Label Label48 
            Caption         =   "Label48"
            Height          =   255
            Left            =   1080
            TabIndex        =   36
            Top             =   1080
            Width           =   615
         End
         Begin VB.Label Label49 
            Caption         =   "Label49"
            Height          =   255
            Left            =   1080
            TabIndex        =   35
            Top             =   1320
            Width           =   615
         End
         Begin VB.Label Label50 
            Caption         =   "Label50"
            Height          =   255
            Left            =   1080
            TabIndex        =   34
            Top             =   1560
            Width           =   615
         End
         Begin VB.Label Label51 
            Caption         =   "Label51"
            Height          =   255
            Left            =   1080
            TabIndex        =   33
            Top             =   1800
            Width           =   615
         End
         Begin VB.Label Label52 
            Caption         =   "Label52"
            Height          =   255
            Left            =   1080
            TabIndex        =   32
            Top             =   2040
            Width           =   615
         End
         Begin VB.Label Label53 
            Caption         =   "Label53"
            Height          =   255
            Left            =   1080
            TabIndex        =   31
            Top             =   2280
            Width           =   615
         End
         Begin VB.Label Label54 
            Caption         =   "Label54"
            Height          =   255
            Left            =   1800
            TabIndex        =   30
            Top             =   600
            Width           =   615
         End
         Begin VB.Label Label55 
            Caption         =   "Label55"
            Height          =   255
            Left            =   1800
            TabIndex        =   29
            Top             =   840
            Width           =   615
         End
         Begin VB.Label Label56 
            Caption         =   "Label56"
            Height          =   255
            Left            =   1800
            TabIndex        =   28
            Top             =   1080
            Width           =   735
         End
         Begin VB.Label Label57 
            Caption         =   "Label57"
            Height          =   255
            Left            =   1800
            TabIndex        =   27
            Top             =   1320
            Width           =   615
         End
         Begin VB.Label Label58 
            Caption         =   "Label58"
            Height          =   255
            Left            =   1800
            TabIndex        =   26
            Top             =   1560
            Width           =   615
         End
         Begin VB.Label Label59 
            Caption         =   "Label59"
            Height          =   255
            Left            =   1800
            TabIndex        =   25
            Top             =   1800
            Width           =   615
         End
      End
      Begin VB.Image Image4 
         Height          =   5085
         Left            =   -74880
         Picture         =   "frmclientes.frx":3E023
         Stretch         =   -1  'True
         Top             =   360
         Width           =   8865
      End
      Begin VB.Label Label2 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Nombre:"
         Height          =   255
         Left            =   3000
         TabIndex        =   103
         Top             =   720
         Width           =   735
      End
      Begin VB.Label Label33 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Cliente:"
         Height          =   255
         Left            =   240
         TabIndex        =   102
         Top             =   720
         Width           =   1215
      End
      Begin VB.Label Label13 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Agente:"
         Height          =   255
         Index           =   6
         Left            =   240
         TabIndex        =   101
         Top             =   3600
         Width           =   975
      End
      Begin VB.Label Label15 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Observaciones:"
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   100
         Top             =   4080
         Width           =   1095
      End
      Begin VB.Label Label12 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Email:"
         Height          =   255
         Index           =   3
         Left            =   5160
         TabIndex        =   99
         Top             =   3120
         Width           =   495
      End
      Begin VB.Label Label16 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Cant. Vendida:"
         Height          =   255
         Index           =   2
         Left            =   6120
         TabIndex        =   98
         Top             =   3600
         Width           =   1095
      End
      Begin VB.Label Label11 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Contacto:"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   97
         Top             =   3120
         Width           =   1215
      End
      Begin VB.Label Label10 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Fax:"
         Height          =   255
         Index           =   6
         Left            =   5160
         TabIndex        =   96
         Top             =   2640
         Width           =   615
      End
      Begin VB.Label Label5 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Colonia:"
         Height          =   255
         Index           =   5
         Left            =   240
         TabIndex        =   95
         Top             =   1680
         Width           =   1215
      End
      Begin VB.Label Label6 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Codigo Postal:"
         Height          =   255
         Index           =   4
         Left            =   6840
         TabIndex        =   94
         Top             =   1680
         Width           =   1095
      End
      Begin VB.Label Label7 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Deleg. o Mpio.:"
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   93
         Top             =   2160
         Width           =   1215
      End
      Begin VB.Label Label8 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Estado:"
         Height          =   255
         Index           =   2
         Left            =   5160
         TabIndex        =   92
         Top             =   2160
         Width           =   615
      End
      Begin VB.Label Label9 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Teléfono (s):"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   91
         Top             =   2640
         Width           =   1215
      End
      Begin VB.Label Label4 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Interior:"
         Height          =   255
         Left            =   6720
         TabIndex        =   90
         Top             =   1200
         Width           =   615
      End
      Begin VB.Label Label3 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Calle y Numero:"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   89
         Top             =   1200
         Width           =   1215
      End
      Begin VB.Image Image2 
         Height          =   5085
         Left            =   -74880
         Picture         =   "frmclientes.frx":2D76A5
         Stretch         =   -1  'True
         Top             =   360
         Width           =   8865
      End
      Begin VB.Image Image3 
         Height          =   5205
         Left            =   0
         Picture         =   "frmclientes.frx":570D27
         Stretch         =   -1  'True
         Top             =   240
         Width           =   9015
      End
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   4680
      OleObjectBlob   =   "frmclientes.frx":6730B9
      Top             =   60
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   107
      Top             =   8280
      Width           =   11400
      _ExtentX        =   20108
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
            Object.Width           =   14446
            Text            =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
            TextSave        =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "04:30 p.m."
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   7500
      Picture         =   "frmclientes.frx":6732ED
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   105
      Top             =   360
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   435
      Left            =   6540
      Picture         =   "frmclientes.frx":6735F7
      ScaleHeight     =   375
      ScaleWidth      =   480
      TabIndex        =   106
      Top             =   360
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   5460
      Picture         =   "frmclientes.frx":673A4D
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   104
      Top             =   360
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.Label Label67 
      Caption         =   "Label67"
      Height          =   255
      Left            =   2820
      TabIndex        =   120
      Top             =   7380
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label66 
      Caption         =   "Label66"
      Height          =   255
      Left            =   2820
      TabIndex        =   119
      Top             =   7200
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label65 
      Caption         =   "Label65"
      Height          =   255
      Left            =   2880
      TabIndex        =   118
      Top             =   7020
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label17 
      BackStyle       =   0  'Transparent
      Caption         =   "Label17"
      Height          =   255
      Left            =   1800
      TabIndex        =   117
      Top             =   600
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label18 
      BackStyle       =   0  'Transparent
      Caption         =   "Label18"
      Height          =   255
      Left            =   8640
      TabIndex        =   116
      Top             =   6960
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label14 
      BackStyle       =   0  'Transparent
      Caption         =   "Label14"
      Height          =   255
      Left            =   7920
      TabIndex        =   115
      Top             =   6960
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label36 
      Caption         =   "Label36"
      Height          =   255
      Left            =   240
      TabIndex        =   114
      Top             =   7320
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label37 
      Caption         =   "Label37"
      Height          =   255
      Left            =   960
      TabIndex        =   113
      Top             =   7320
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label60 
      Caption         =   "Label60"
      Height          =   255
      Left            =   4440
      TabIndex        =   112
      Top             =   6960
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label61 
      Caption         =   "Label61"
      Height          =   255
      Left            =   7200
      TabIndex        =   111
      Top             =   6960
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label62 
      Caption         =   "Label62"
      Height          =   255
      Left            =   5040
      TabIndex        =   110
      Top             =   6960
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label63 
      Caption         =   "Label63"
      Height          =   255
      Left            =   6360
      TabIndex        =   109
      Top             =   6960
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label64 
      Caption         =   "Label64"
      Height          =   255
      Left            =   5520
      TabIndex        =   108
      Top             =   6960
      Visible         =   0   'False
      Width           =   735
   End
End
Attribute VB_Name = "CATALOGO_DE_CLIENTES"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'******************** PROGRAMA CATALOGO DE CLIENTES ******************************'
'********************************************************************************'
'Descripción: Programa para agregar, modificar, buscar y eliminar un cliente de la
'             de la Base de datos en la tabla TClientes.
'
'Observaciones:
'
'Autor: J. Pablo Castillo Sánchez
'********************************************************************************'
'********************************************************************************'

Option Explicit

Dim objAccess As Access.Application

Dim mi_comando   As Command

Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim registro     As Integer

Dim mi_parametro As ADODB.Parameter

Dim Query        As String

Dim MAXIMO       As Integer

Dim objeto

Const cNuevaFila        As String = ">>*"  ' Para indicar que es una nueva fila

Private ControlVisible  As Boolean   ' Si el control está o no visible (editándose)

Private LastRow         As Long             ' La última fila en que se editó en el grid2

Private LastCol         As Long             ' La última columna en que se editó en el grid2

Private ControlVisibleS As Boolean   ' Si el control está o no visible (editándose)

Private LastRowS        As Long             ' La última fila en que se editó en el grid2

Private LastColS        As Long             ' La última columna en que se editó en el grid2

Private NameConecction  As Integer

Dim ClienteAnterior     As Integer, SeCambio As Integer

Private Sub Form_Load()
    'Ajusta algunos controles de acuerdo a la resolucion de su pantalla
    
    Ajusta Me
    
    Aplicar_skin Me
    
    'Establece la conexion con la bd
    
    Set mi_conexion = New ADODB.Connection
    Call usersesion.conecta(mi_conexion, False)
    
    LlenaCboAgente
    
    'Consulta para traer a los clientes de la bd existentes
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta156", mi_conexion, mi_recordset, False, False)
      
    'entra al procedimiento
    
    CabeceraGrid
    CabeceraGridS
    
    'Si hay registros
    
    If mi_recordset.RecordCount > 0 Then
        llenadatos
        mi_recordset.Close
        Set mi_recordset = Nothing
        CargaGrid2
        CargaGridS
    
    End If
    
    'Establecer la propiedad inicial a cada control
    
    InhabilitaControles
    Text1.MaxLength = 5
    Text2.MaxLength = 120
    Text3.MaxLength = 100
    Text4.MaxLength = 10
    Text5.MaxLength = 100
    Text6.MaxLength = 5
    Text7.MaxLength = 30
    Text8.MaxLength = 35
    Text9.MaxLength = 50
    Text10.MaxLength = 30
    Text11.MaxLength = 35
    Text12.MaxLength = 35
    Text16.MaxLength = 10
    Text17.MaxLength = 150
    Text18.MaxLength = 15
    Text19.MaxLength = 100
    Text20.MaxLength = 20
    Text21.MaxLength = 100
    Text22.MaxLength = 5
    Text23.MaxLength = 50
    Text24.MaxLength = 50
    Text35.MaxLength = 20
    Text36.MaxLength = 100
    Text37.MaxLength = 20
    Text38.MaxLength = 50
    Text25.MaxLength = 120
    Text26.MaxLength = 100
    Text27.MaxLength = 20
    Text28.MaxLength = 100
    Text29.MaxLength = 5
    Text30.MaxLength = 40
    Text31.MaxLength = 40
    Text32.MaxLength = 50
    Text33.MaxLength = 35
    Text34.MaxLength = 40
    Grid2.Enabled = False
    GridS1.Enabled = False
    Grid4.Enabled = False
    GridS2.Enabled = False
    OcultarControles    'Instrucción de Procedimiento
    OcultarControlesS
    CabeceraGrid4
    CabeceraGridS2
    cmdGuardar.Enabled = False
End Sub

Private Sub Form_Resize()
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set CATALOGO_DE_CLIENTES = Nothing
    Unload BUSQUEDA_CLIENTES
    Set BUSQUEDA_CLIENTES = Nothing
End Sub

Public Sub InhabilitaControles()
    'Establecer la propiedad inicial a cada control
    
    Text1.Locked = False
    Text2.Locked = True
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
    Text15.Locked = True
    Text16.Locked = True
    CboAgente.Locked = True
End Sub

Public Sub HabilitaControles()
    'Establecer la propiedad inicial a cada control
    
    Text1.Locked = True
    Text2.Locked = False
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
    Text15.Locked = False
    Text16.Locked = False
    CboAgente.Locked = False
End Sub

Private Sub CabeceraGrid()
    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    
    Dim i As Long
    
    With Grid2
        .FixedRows = 1
        .FixedCols = 1
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 13                ' Número de columnas, contando la cabecera
        .Rows = 2                   ' Número de filas, contando la cabecera
        ' el número de filas se asignará dinámicamente
        .ColWidth(0) = 310         ' El ancho de la columna 0
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        
        .TextArray(1) = Space(17) & "Razón Social"
        .ColWidth(1) = 2000
        .TextArray(2) = Space(25) & "R.F.C."
        .ColWidth(2) = 2000
        .TextArray(3) = Space(25) & "Cuenta Contable"
        .ColWidth(3) = 2000
        .TextArray(4) = Space(25) & "Calle"
        .ColWidth(4) = 2000
        .TextArray(5) = Space(22) & "Exterior"
        .ColWidth(5) = 2000
        .TextArray(6) = Space(22) & "Interior"
        .ColWidth(6) = 2000
        .TextArray(7) = Space(22) & "Colonia"
        .ColWidth(7) = 2000
        .TextArray(8) = Space(22) & "Ciudad o Población"
        .ColWidth(8) = 2000
        .TextArray(9) = Space(17) & "Código Postal"
        .ColWidth(9) = 2000
        .TextArray(10) = Space(7) & "Delegacion o Municipio"
        .ColWidth(10) = 2000
        .TextArray(11) = Space(22) & "Estado"
        .ColWidth(11) = 2000
        .TextArray(12) = Space(22) & "País"
        .ColWidth(12) = 2000
        
        ' Mostrar los números en las filas
        
        For i = 1 To .Rows - 1
            .TextMatrix(i, 0) = i
        Next

        '
        '        ' Esto indicará que es una nueva fila
        '        ' (asignarla a la primera columna de la última fila)
        
        .TextMatrix(Grid2.Rows - 1, 0) = cNuevaFila
    End With

End Sub

Private Sub CabeceraGrid4()
    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    
    Dim i As Long
    
    With Grid4
        .FixedRows = 1
        .FixedCols = 1
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 13                 ' Número de columnas, contando la cabecera
        .Rows = 2                   ' Número de filas, contando la cabecera
        ' el número de filas se asignará dinámicamente
        .ColWidth(0) = 310         ' El ancho de la columna 0
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        .TextArray(1) = "Razón Social"
        .ColWidth(1) = 2000
        .TextArray(2) = "R.F.C."
        .ColWidth(2) = 2000
        .TextArray(3) = "Cuenta Contable"
        .ColWidth(3) = 2000
        .TextArray(4) = "Calle"
        .ColWidth(4) = 2000
        .TextArray(5) = Space(22) & "Exterior"
        .ColWidth(5) = 2000
        .TextArray(6) = Space(22) & "Interior"
        .ColWidth(6) = 2000
        .TextArray(7) = Space(22) & "Colonia"
        .ColWidth(7) = 2000
        .TextArray(8) = Space(22) & "Ciudad o Población"
        .ColWidth(8) = 2000
        .TextArray(9) = Space(17) & "Código Postal"
        .ColWidth(9) = 2000
        .TextArray(10) = Space(7) & "Delegacion o Municipio"
        .ColWidth(10) = 2000
        .TextArray(11) = Space(22) & "Estado"
        .ColWidth(11) = 2000
        .TextArray(12) = Space(22) & "País"
        .ColWidth(12) = 2000
        
        ' Mostrar los números en las filas
        
        For i = 1 To .Rows - 1
            .TextMatrix(i, 0) = i
        Next

    End With

End Sub

Private Sub CabeceraGridS()
    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    
    Dim i As Long
    
    With GridS1
        .FixedRows = 1
        .FixedCols = 1
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 11                 ' Número de columnas, contando la cabecera
        .Rows = 2                   ' Número de filas, contando la cabecera
        ' el número de filas se asignará dinámicamente
        .ColWidth(0) = 310         ' El ancho de la columna 0
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        
        .TextArray(1) = Space(17) & "Sucursal"
        .ColWidth(1) = 2000
        .TextArray(2) = Space(25) & "Calle"
        .ColWidth(2) = 2000
        .TextArray(3) = Space(22) & "Interior"
        .ColWidth(3) = 2000
        .TextArray(4) = Space(22) & "Colonia"
        .ColWidth(4) = 2000
        .TextArray(5) = Space(17) & "Codigo Postal"
        .ColWidth(5) = 2000
        .TextArray(6) = Space(7) & "Delegacion o Municipio"
        .ColWidth(6) = 2000
        .TextArray(7) = Space(22) & "Estado"
        .ColWidth(7) = 2000
        .TextArray(8) = Space(22) & "Telefono"
        .ColWidth(8) = 2000
        .TextArray(9) = Space(22) & "Fax"
        .ColWidth(9) = 2000
        .TextArray(10) = Space(22) & "Contacto"
        .ColWidth(10) = 2000
        
        ' Mostrar los números en las filas
        
        For i = 1 To .Rows - 1
            .TextMatrix(i, 0) = i
        Next

        '
        '        ' Esto indicará que es una nueva fila
        '        ' (asignarla a la primera columna de la última fila)
        
        .TextMatrix(GridS1.Rows - 1, 0) = cNuevaFila
    End With

End Sub

Private Sub CabeceraGridS2()
    ' Asignar las cabeceras del grids1 y asignación de valores predeterminados
    
    Dim i As Long
    
    With GridS2
        .FixedRows = 1
        .FixedCols = 1
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 11                 ' Número de columnas, contando la cabecera
        .Rows = 2                   ' Número de filas, contando la cabecera
        ' el número de filas se asignará dinámicamente
        .ColWidth(0) = 310         ' El ancho de la columna 0
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        
        .TextArray(1) = Space(17) & "Sucursal"
        .ColWidth(1) = 2000
        .TextArray(2) = Space(25) & "Calle"
        .ColWidth(2) = 2000
        .TextArray(3) = Space(22) & "Interior"
        .ColWidth(3) = 2000
        .TextArray(4) = Space(22) & "Colonia"
        .ColWidth(4) = 2000
        .TextArray(5) = Space(17) & "Codigo Postal"
        .ColWidth(5) = 2000
        .TextArray(6) = Space(7) & "Delegacion o Municipio"
        .ColWidth(6) = 2000
        .TextArray(7) = Space(22) & "Estado"
        .ColWidth(7) = 2000
        .TextArray(8) = Space(22) & "Telefono"
        .ColWidth(8) = 2000
        .TextArray(9) = Space(22) & "Fax"
        .ColWidth(9) = 2000
        .TextArray(10) = Space(22) & "Contacto"
        .ColWidth(10) = 2000
        
        ' Mostrar los números en las filas
        
        For i = 1 To .Rows - 1
            .TextMatrix(i, 0) = i
        Next

    End With

End Sub

Private Sub Grid2_Click()
    
    '    Grid2.CellBackColor = &HB49A78
    Grid2.CellBackColor = FocoGanado
End Sub

Private Sub Grid2_DblClick()
    ' Si es una nueva celda
    
    If Grid2.TextMatrix(Grid2.ROW, 0) = cNuevaFila Then

        LastRow = Grid2.ROW
        LastCol = Grid2.col

        With Grid2
            .Rows = .Rows + 1
            .TextMatrix(LastRow, 0) = LastRow
            .TextMatrix(.Rows - 1, 0) = cNuevaFila
        End With
    
        If Grid2.col = 1 Then
            MSFlexGridEdit Grid2, Text17, 32 ' Simula un espacio. Razón Social
        ElseIf Grid2.col = 2 Then
            MSFlexGridEdit Grid2, Text18, 32 ' Simula un espacio. RFC
        ElseIf Grid2.col = 3 Then
            MSFlexGridEdit Grid2, Text38, 32 ' Simula un espacio. Cuenta Contable
        ElseIf Grid2.col = 4 Then
            MSFlexGridEdit Grid2, Text19, 32 ' Simula un espacio. Calle
        ElseIf Grid2.col = 5 Then
            MSFlexGridEdit Grid2, Text35, 32 ' Simula un espacio. Número Exterior
        ElseIf Grid2.col = 6 Then
            MSFlexGridEdit Grid2, Text20, 32 ' Simula un espacio. Número Interior
        ElseIf Grid2.col = 7 Then
            MSFlexGridEdit Grid2, Text21, 32 ' Simula un espacio. Colonia
        ElseIf Grid2.col = 8 Then
            MSFlexGridEdit Grid2, Text36, 32 ' Simula un espacio. Localidad
        ElseIf Grid2.col = 9 Then
            MSFlexGridEdit Grid2, Text22, 32 ' Simula un espacio. Codigo Postal
        ElseIf Grid2.col = 10 Then
            MSFlexGridEdit Grid2, Text23, 32 ' Simula un espacio. Delegación o Municipio
        ElseIf Grid2.col = 11 Then
            MSFlexGridEdit Grid2, Text24, 32 ' Simula un espacio. Estado
        ElseIf Grid2.col = 12 Then
            MSFlexGridEdit Grid2, Text37, 32 ' Simula un espacio. País
        End If
        
    Else
    
        If Grid2.col = 1 Then
            MSFlexGridEdit Grid2, Text17, 32 ' Simula un espacio. Razón Social
        ElseIf Grid2.col = 2 Then
            MSFlexGridEdit Grid2, Text18, 32 ' Simula un espacio. RFC
        ElseIf Grid2.col = 3 Then
            MSFlexGridEdit Grid2, Text38, 32 ' Simula un espacio. Cuenta Contable
        ElseIf Grid2.col = 4 Then
            MSFlexGridEdit Grid2, Text19, 32 ' Simula un espacio. Calle
        ElseIf Grid2.col = 5 Then
            MSFlexGridEdit Grid2, Text35, 32 ' Simula un espacio. Número Exterior
        ElseIf Grid2.col = 6 Then
            MSFlexGridEdit Grid2, Text20, 32 ' Simula un espacio. Número Interior
        ElseIf Grid2.col = 7 Then
            MSFlexGridEdit Grid2, Text21, 32 ' Simula un espacio. Colonia
        ElseIf Grid2.col = 8 Then
            MSFlexGridEdit Grid2, Text36, 32 ' Simula un espacio. Localidad
        ElseIf Grid2.col = 9 Then
            MSFlexGridEdit Grid2, Text22, 32 ' Simula un espacio. Codigo Postal
        ElseIf Grid2.col = 10 Then
            MSFlexGridEdit Grid2, Text23, 32 ' Simula un espacio. Delegación o Municipio
        ElseIf Grid2.col = 11 Then
            MSFlexGridEdit Grid2, Text24, 32 ' Simula un espacio. Estado
        ElseIf Grid2.col = 12 Then
            MSFlexGridEdit Grid2, Text37, 32 ' Simula un espacio. País
        End If
    
    End If

End Sub

Private Sub Grid2_KeyDown(KeyCode As Integer, Shift As Integer)

    ' Editar si se pulsa F2
    
    If KeyCode = vbKeyF2 Then
    
    ElseIf KeyCode = vbKeyDelete Then

        ' Borrar las filas seleccionadas
        
        If MsgBox("¿Esta seguro que desea eliminar los registros seleccionados en blanco?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
            BorrarFilas     'Instrucción de Procedimiento
        End If
    End If

End Sub

Private Sub Grid2_KeyPress(KeyAscii As Integer)

    ' Si es una nueva celda
    If Grid2.TextMatrix(Grid2.ROW, 0) = cNuevaFila Then
        
        LastRow = Grid2.ROW '- 1
        LastCol = Grid2.col
        
        With Grid2
            .Rows = .Rows + 1
            .TextMatrix(LastRow, 0) = LastRow
            .TextMatrix(.Rows - 1, 0) = cNuevaFila
        End With
    
        If Grid2.col = 1 Then 'Razón Social
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
            Else
                MSFlexGridEdit Grid2, Text17, KeyAscii
            End If
    
        ElseIf Grid2.col = 2 Then 'RFC
        
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
            Else
                MSFlexGridEdit Grid2, Text18, KeyAscii
            End If
        
        ElseIf Grid2.col = 3 Then 'Cuenta Contable

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
            Else
                MSFlexGridEdit Grid2, Text38, KeyAscii
            End If
        
        ElseIf Grid2.col = 4 Then 'Calle

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
            Else
                MSFlexGridEdit Grid2, Text19, KeyAscii
            End If
        
        ElseIf Grid2.col = 5 Then 'Número Exterior

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
            Else
                MSFlexGridEdit Grid2, Text35, KeyAscii
            End If
    
        ElseIf Grid2.col = 6 Then 'Número Interior

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
            Else
                MSFlexGridEdit Grid2, Text20, KeyAscii
            End If
    
        ElseIf Grid2.col = 7 Then 'Colonia
        
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
            Else
                MSFlexGridEdit Grid2, Text21, KeyAscii
            End If
        
        ElseIf Grid2.col = 8 Then 'Localidad

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
            Else
                MSFlexGridEdit Grid2, Text36, KeyAscii
            End If
        
        ElseIf Grid2.col = 9 Then 'Codigo Postal

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
            Else
                MSFlexGridEdit Grid2, Text22, KeyAscii
            End If
        
        ElseIf Grid2.col = 10 Then 'Delegación o Municipio

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
            Else
                MSFlexGridEdit Grid2, Text23, KeyAscii
            End If
        
        ElseIf Grid2.col = 11 Then 'Estado

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
            Else
                MSFlexGridEdit Grid2, Text24, KeyAscii
            End If
        
        ElseIf Grid2.col = 12 Then 'País

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
            Else
                MSFlexGridEdit Grid2, Text37, KeyAscii
            End If
        
        End If

    Else
        
        If Grid2.col = 1 Then 'razón Social
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
            Else
                MSFlexGridEdit Grid2, Text17, KeyAscii
            End If
    
        ElseIf Grid2.col = 2 Then 'RFC
        
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
            Else
                MSFlexGridEdit Grid2, Text18, KeyAscii
            End If
        
        ElseIf Grid2.col = 3 Then 'Cuenta Contable
        
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
            Else
                MSFlexGridEdit Grid2, Text38, KeyAscii
            End If
        
        ElseIf Grid2.col = 4 Then 'Calle

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
            Else
                MSFlexGridEdit Grid2, Text19, KeyAscii
            End If
        
        ElseIf Grid2.col = 5 Then 'Número Exterior

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
            Else
                MSFlexGridEdit Grid2, Text35, KeyAscii
            End If
    
        ElseIf Grid2.col = 6 Then 'Numero Interior

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
            Else
                MSFlexGridEdit Grid2, Text20, KeyAscii
            End If
    
        ElseIf Grid2.col = 7 Then 'Colonia
        
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
            Else
                MSFlexGridEdit Grid2, Text21, KeyAscii
            End If
        
        ElseIf Grid2.col = 8 Then 'Localidad

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
            Else
                MSFlexGridEdit Grid2, Text36, KeyAscii
            End If
        
        ElseIf Grid2.col = 9 Then 'Código Postal

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
            Else
                MSFlexGridEdit Grid2, Text22, KeyAscii
            End If
        
        ElseIf Grid2.col = 10 Then 'Delegación ó Municipio

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
            Else
                MSFlexGridEdit Grid2, Text23, KeyAscii
            End If
        
        ElseIf Grid2.col = 11 Then 'Estado

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
            Else
                MSFlexGridEdit Grid2, Text24, KeyAscii
            End If
        
        ElseIf Grid2.col = 12 Then 'País

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
            Else
                MSFlexGridEdit Grid2, Text37, KeyAscii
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

                'almacenamos la region seleccionada a un string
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

    If Text17.Visible = True Then
        Grid2 = Text17
        Text17.Visible = False
    ElseIf Text18.Visible = True Then
        Grid2 = Text18
        Text18.Visible = False
    ElseIf Text19.Visible = True Then
        Grid2 = Text19
        Text19.Visible = False
    ElseIf Text20.Visible = True Then
        Grid2 = Text20
        Text20.Visible = False
    ElseIf Text21.Visible = True Then
        Grid2 = Text21
        Text21.Visible = False
    ElseIf Text22.Visible = True Then
        Grid2 = Text22
        Text22.Visible = False
    ElseIf Text23.Visible = True Then
        Grid2 = Text23
        Text23.Visible = False
    ElseIf Text24.Visible = True Then
        Grid2 = Text24
        Text24.Visible = False
    ElseIf Text35.Visible = True Then
        Grid2 = Text35
        Text35.Visible = False
    ElseIf Text36.Visible = True Then
        Grid2 = Text36
        Text36.Visible = False
    ElseIf Text37.Visible = True Then
        Grid2 = Text37
        Text37.Visible = False
    ElseIf Text38.Visible = True Then
        Grid2 = Text38
        Text38.Visible = False
    Else

        If Text17.Visible = False Then

            Exit Sub

        ElseIf Text18.Visible = False Then

            Exit Sub

        ElseIf Text19.Visible = False Then

            Exit Sub

        ElseIf Text20.Visible = False Then

            Exit Sub

        ElseIf Text21.Visible = False Then

            Exit Sub

        ElseIf Text22.Visible = False Then

            Exit Sub

        ElseIf Text23.Visible = False Then

            Exit Sub

        ElseIf Text24.Visible = False Then

            Exit Sub

        ElseIf Text35.Visible = False Then

            Exit Sub

        ElseIf Text36.Visible = False Then

            Exit Sub

        ElseIf Text37.Visible = False Then

            Exit Sub

        ElseIf Text38.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Sub grid2_LeaveCell()
    
    Grid2.CellBackColor = &HC0C0C0
    
    If Text17.Visible = True Then
        Grid2 = Text17
        Text17.Visible = False
    ElseIf Text18.Visible = True Then
        Grid2 = Text18
        Text18.Visible = False
    ElseIf Text19.Visible = True Then
        Grid2 = Text19
        Text19.Visible = False
    ElseIf Text20.Visible = True Then
        Grid2 = Text20
        Text20.Visible = False
    ElseIf Text21.Visible = True Then
        Grid2 = Text21
        Text21.Visible = False
    ElseIf Text22.Visible = True Then
        Grid2 = Text22
        Text22.Visible = False
    ElseIf Text23.Visible = True Then
        Grid2 = Text23
        Text23.Visible = False
    ElseIf Text24.Visible = True Then
        Grid2 = Text24
        Text24.Visible = False
    ElseIf Text35.Visible = True Then
        Grid2 = Text35
        Text35.Visible = False
    ElseIf Text36.Visible = True Then
        Grid2 = Text36
        Text36.Visible = False
    ElseIf Text37.Visible = True Then
        Grid2 = Text37
        Text37.Visible = False
    ElseIf Text38.Visible = True Then
        Grid2 = Text38
        Text38.Visible = False
    Else

        If Text17.Visible = False Then

            Exit Sub

        ElseIf Text18.Visible = False Then

            Exit Sub

        ElseIf Text19.Visible = False Then

            Exit Sub

        ElseIf Text20.Visible = False Then

            Exit Sub

        ElseIf Text21.Visible = False Then

            Exit Sub

        ElseIf Text22.Visible = False Then

            Exit Sub

        ElseIf Text23.Visible = False Then

            Exit Sub

        ElseIf Text24.Visible = False Then

            Exit Sub

        ElseIf Text35.Visible = False Then

            Exit Sub

        ElseIf Text36.Visible = False Then

            Exit Sub

        ElseIf Text37.Visible = False Then

            Exit Sub

        ElseIf Text38.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Private Sub Grid2_Scroll()

    ' Comprobar si la columna en la que está el control está visible
    ' si es así, ocultar los controles
    
    If Grid2.ColIsVisible(LastCol) = False Then
        OcultarControles    'Instrucción de Procedimiento

        Exit Sub

    End If

    If Grid2.RowIsVisible(LastRow) = False Then
        OcultarControles    'Instrucción de Procedimiento

        Exit Sub

    End If

    ' Comprobar si estaba visible antes de ocultarlo
    ' y posicionarlo en la misma celda
    
    If ControlVisible Then
    
    End If

End Sub

Private Sub Grid2_SelChange()
    Grid2.CellBackColor = &HB49A78
    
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
            '            MSFlexGrid.CellBackColor = &HB49A78
            MSFlexGrid.CellBackColor = FocoGanado
            
        Case 13   ' ENTRAR devuelve el enfoque a MSHFlexGrid.
            SiguienteCelda
            MSFlexGrid.SetFocus
            '            MSFlexGrid.CellBackColor = &HB49A78
            MSFlexGrid.CellBackColor = FocoGanado
            
        Case 38      ' Arriba.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.ROW > MSFlexGrid.FixedRows Then
                MSFlexGrid.ROW = MSFlexGrid.ROW - 1
            End If

            '            MSFlexGrid.CellBackColor = &HB49A78
            MSFlexGrid.CellBackColor = FocoGanado
            
        Case 40      ' Abajo.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.ROW < MSFlexGrid.Rows - 1 Then
                MSFlexGrid.ROW = MSFlexGrid.ROW + 1
            End If

            '            MSFlexGrid.CellBackColor = &HB49A78
            MSFlexGrid.CellBackColor = FocoGanado
            
        Case 37     ' Siguiente.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.col > MSFlexGrid.FixedCols Then
                MSFlexGrid.col = MSFlexGrid.col - 1
            End If

            '            MSFlexGrid.CellBackColor = &HB49A78
            MSFlexGrid.CellBackColor = FocoGanado
            
        Case 39      ' Anterior.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.col < MSFlexGrid.Cols - 1 Then
                MSFlexGrid.col = MSFlexGrid.col + 1
            End If

            '            MSFlexGrid.CellBackColor = &HB49A78
            MSFlexGrid.CellBackColor = FocoGanado
            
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

            If Grid2.col = 1 Then 'Razón social

                If KeyAscii <> 39 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If

            ElseIf Grid2.col = 2 Then 'RFC

                If KeyAscii <> 39 Then
                    Edt = UCase(Chr(KeyAscii))
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If

            ElseIf Grid2.col = 3 Then 'Cuenta Contable

                If KeyAscii <> 39 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If
            
            ElseIf Grid2.col = 4 Then 'Calle

                If KeyAscii <> 39 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If

            ElseIf Grid2.col = 5 Then 'Número Exterior

                If KeyAscii <> 39 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If

            ElseIf Grid2.col = 6 Then 'Número Interior

                If KeyAscii <> 39 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If
            
            ElseIf Grid2.col = 7 Then 'Colonia

                If KeyAscii <> 39 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If

            ElseIf Grid2.col = 8 Then 'Localidad

                If KeyAscii <> 39 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If

            ElseIf Grid2.col = 9 Then 'Código Postal

                'Permite Capturar Solo Números
                
                If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If

            ElseIf Grid2.col = 10 Then 'Delegación o Municipio

                If KeyAscii <> 39 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If

            ElseIf Grid2.col = 11 Then 'Estado

                If KeyAscii <> 39 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If
                
            ElseIf Grid2.col = 12 Then 'País

                If KeyAscii <> 39 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If
            
            End If

    End Select

    ' Mostrar Edt en la posición correcta.
    
    Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
    Edt.Visible = True

    ' Y hacer que funcione.
    
    Edt.SetFocus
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

Private Sub OcultarControles()
    ' Ocultar los controles de edición                              (17/May/01)
    ' (aunque son pocos, se pueden ampliar y así es más fácil saber dónde
    ' poner el código para ocultarlos)
    
    Text17.Visible = False
    Text18.Visible = False
    Text19.Visible = False
    Text20.Visible = False
    Text21.Visible = False
    Text22.Visible = False
    Text23.Visible = False
    Text24.Visible = False
    Text35.Visible = False
    Text36.Visible = False
    Text37.Visible = False
    Text38.Visible = False
End Sub

Private Sub GridS1_Click()
    
    '    GridS1.CellBackColor = &H93BE89
    GridS1.CellBackColor = FocoGanado
End Sub

Private Sub GridS1_DblClick()

    ' Si es una nueva celda
    
    If GridS1.TextMatrix(GridS1.ROW, 0) = cNuevaFila Then
        
        LastRowS = GridS1.ROW '- 1
        LastColS = GridS1.col
        
        With GridS1
            .Rows = .Rows + 1
            .TextMatrix(LastRowS, 0) = LastRowS
            .TextMatrix(.Rows - 1, 0) = cNuevaFila
        End With
        
        If GridS1.col = 1 Then
            MSFlexGridEditS1 GridS1, Text25, 32 ' Simula un espacio.
        ElseIf GridS1.col = 2 Then
            MSFlexGridEditS1 GridS1, Text26, 32 ' Simula un espacio.
        ElseIf GridS1.col = 3 Then
            MSFlexGridEditS1 GridS1, Text27, 32 ' Simula un espacio.
        ElseIf GridS1.col = 4 Then
            MSFlexGridEditS1 GridS1, Text28, 32 ' Simula un espacio.
        ElseIf GridS1.col = 5 Then
            MSFlexGridEditS1 GridS1, Text29, 32 ' Simula un espacio.
        ElseIf GridS1.col = 6 Then
            MSFlexGridEditS1 GridS1, Text30, 32 ' Simula un espacio.
        ElseIf GridS1.col = 7 Then
            MSFlexGridEditS1 GridS1, Text31, 32 ' Simula un espacio.
        ElseIf GridS1.col = 8 Then
            MSFlexGridEditS1 GridS1, Text32, 32 ' Simula un espacio.
        ElseIf GridS1.col = 9 Then
            MSFlexGridEditS1 GridS1, Text33, 32 ' Simula un espacio.
        ElseIf GridS1.col = 10 Then
            MSFlexGridEditS1 GridS1, Text34, 32 ' Simula un espacio.
        End If

    Else
    
        If GridS1.col = 1 Then
            MSFlexGridEditS1 GridS1, Text25, 32 ' Simula un espacio.
        ElseIf GridS1.col = 2 Then
            MSFlexGridEditS1 GridS1, Text26, 32 ' Simula un espacio.
        ElseIf GridS1.col = 3 Then
            MSFlexGridEditS1 GridS1, Text27, 32 ' Simula un espacio.
        ElseIf GridS1.col = 4 Then
            MSFlexGridEditS1 GridS1, Text28, 32 ' Simula un espacio.
        ElseIf GridS1.col = 5 Then
            MSFlexGridEditS1 GridS1, Text29, 32 ' Simula un espacio.
        ElseIf GridS1.col = 6 Then
            MSFlexGridEditS1 GridS1, Text30, 32 ' Simula un espacio.
        ElseIf GridS1.col = 7 Then
            MSFlexGridEditS1 GridS1, Text31, 32 ' Simula un espacio.
        ElseIf GridS1.col = 8 Then
            MSFlexGridEditS1 GridS1, Text32, 32 ' Simula un espacio.
        ElseIf GridS1.col = 9 Then
            MSFlexGridEditS1 GridS1, Text33, 32 ' Simula un espacio.
        ElseIf GridS1.col = 10 Then
            MSFlexGridEditS1 GridS1, Text34, 32 ' Simula un espacio.
        End If
    End If

End Sub

Private Sub GridS1_KeyPress(KeyAscii As Integer)
    
    ' Si es una nueva celda
    
    If GridS1.TextMatrix(GridS1.ROW, 0) = cNuevaFila Then
        
        LastRowS = GridS1.ROW '- 1
        LastColS = GridS1.col
        
        With GridS1
            .Rows = .Rows + 1
            .TextMatrix(LastRowS, 0) = LastRowS
            .TextMatrix(.Rows - 1, 0) = cNuevaFila
        End With
        
        If GridS1.col = 1 Then
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEditS1 GridS1, Text25, KeyAscii
            End If
        
        ElseIf GridS1.col = 2 Then
            
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEditS1 GridS1, Text26, KeyAscii
            End If
            
        ElseIf GridS1.col = 3 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEditS1 GridS1, Text27, KeyAscii
            End If
            
        ElseIf GridS1.col = 4 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEditS1 GridS1, Text28, KeyAscii
            End If
        
        ElseIf GridS1.col = 5 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEditS1 GridS1, Text29, KeyAscii
            End If
        
        ElseIf GridS1.col = 6 Then
            
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEditS1 GridS1, Text30, KeyAscii
            End If
            
        ElseIf GridS1.col = 7 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEditS1 GridS1, Text31, KeyAscii
            End If
            
        ElseIf GridS1.col = 8 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEditS1 GridS1, Text32, KeyAscii
            End If
            
        ElseIf GridS1.col = 9 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEditS1 GridS1, Text33, KeyAscii
            End If
            
        ElseIf GridS1.col = 10 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEditS1 GridS1, Text34, KeyAscii
            End If
            
        End If

    Else
    
        If GridS1.col = 1 Then
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEditS1 GridS1, Text25, KeyAscii
            End If
        
        ElseIf GridS1.col = 2 Then
            
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEditS1 GridS1, Text26, KeyAscii
            End If
            
        ElseIf GridS1.col = 3 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEditS1 GridS1, Text27, KeyAscii
            End If
            
        ElseIf GridS1.col = 4 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEditS1 GridS1, Text28, KeyAscii
            End If
        
        ElseIf GridS1.col = 5 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEditS1 GridS1, Text29, KeyAscii
            End If
        
        ElseIf GridS1.col = 6 Then
            
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEditS1 GridS1, Text30, KeyAscii
            End If
            
        ElseIf GridS1.col = 7 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEditS1 GridS1, Text31, KeyAscii
            End If
            
        ElseIf GridS1.col = 8 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEditS1 GridS1, Text32, KeyAscii
            End If
            
        ElseIf GridS1.col = 9 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEditS1 GridS1, Text33, KeyAscii
            End If
            
        ElseIf GridS1.col = 10 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEditS1 GridS1, Text34, KeyAscii
            End If
            
        End If
        
    End If

End Sub

Private Sub GridS1_KeyUp(KeyCode As Integer, Shift As Integer)
    'copiar y pegar en un flexgrid
    
    Dim s As String

    Dim i As Integer, J As Integer

    Select Case KeyCode

            ' Copy
        Case vbKeyC And Shift = 2 ' Control + C
            s = ""

            With GridS1

                'almacenamos la region seleecionada a un string
                'para que funcione en el formato del grid las colummas
                'van separadas por tab's y los renglones por CrLf
                
                For i = .ROW To .RowSel
                    For J = .col To .ColSel

                        If J > .col Then s = s & vbTab
                        s = s & GridS1.TextMatrix(i, J)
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
            GridS1.Clip = s
            KeyCode = 0

            ' Cut
        Case vbKeyX And Shift = 2 'Control + X
            s = ""

            With GridS1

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

Sub gridS1_GotFocus()

    If Text25.Visible = True Then
        GridS1 = Text25
        Text25.Visible = False
    ElseIf Text26.Visible = True Then
        GridS1 = Text26
        Text26.Visible = False
    ElseIf Text27.Visible = True Then
        GridS1 = Text27
        Text27.Visible = False
    ElseIf Text28.Visible = True Then
        GridS1 = Text28
        Text28.Visible = False
    ElseIf Text29.Visible = True Then
        GridS1 = Text29
        Text29.Visible = False
    ElseIf Text30.Visible = True Then
        GridS1 = Text30
        Text30.Visible = False
    ElseIf Text31.Visible = True Then
        GridS1 = Text31
        Text31.Visible = False
    ElseIf Text32.Visible = True Then
        GridS1 = Text32
        Text32.Visible = False
    ElseIf Text33.Visible = True Then
        GridS1 = Text33
        Text33.Visible = False
    ElseIf Text34.Visible = True Then
        GridS1 = Text34
        Text34.Visible = False
    Else

        If Text25.Visible = False Then

            Exit Sub

        ElseIf Text26.Visible = False Then

            Exit Sub

        ElseIf Text27.Visible = False Then

            Exit Sub

        ElseIf Text28.Visible = False Then

            Exit Sub

        ElseIf Text29.Visible = False Then

            Exit Sub

        ElseIf Text30.Visible = False Then

            Exit Sub

        ElseIf Text31.Visible = False Then

            Exit Sub

        ElseIf Text32.Visible = False Then

            Exit Sub

        ElseIf Text33.Visible = False Then

            Exit Sub

        ElseIf Text34.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Private Sub GridS1_KeyDown(KeyCode As Integer, Shift As Integer)

    ' Editar si se pulsa F2
    
    If KeyCode = vbKeyF2 Then
    
    ElseIf KeyCode = vbKeyDelete Then

        ' Borrar las filas seleccionadas
        
        If MsgBox("¿Esta seguro que desea eliminar los registros seleccionados en blanco?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
            BorrarFilasS     'Instrucción de Procedimiento
        End If
    End If

End Sub

Sub gridS1_LeaveCell()
    
    GridS1.CellBackColor = &HC0C0C0
    
    If Text25.Visible = True Then
        GridS1 = Text25
        Text25.Visible = False
    ElseIf Text26.Visible = True Then
        GridS1 = Text26
        Text26.Visible = False
    ElseIf Text27.Visible = True Then
        GridS1 = Text27
        Text27.Visible = False
    ElseIf Text28.Visible = True Then
        GridS1 = Text28
        Text28.Visible = False
    ElseIf Text29.Visible = True Then
        GridS1 = Text29
        Text29.Visible = False
    ElseIf Text30.Visible = True Then
        GridS1 = Text30
        Text30.Visible = False
    ElseIf Text31.Visible = True Then
        GridS1 = Text31
        Text31.Visible = False
    ElseIf Text32.Visible = True Then
        GridS1 = Text32
        Text32.Visible = False
    ElseIf Text33.Visible = True Then
        GridS1 = Text33
        Text33.Visible = False
    ElseIf Text34.Visible = True Then
        GridS1 = Text34
        Text34.Visible = False
    Else

        If Text25.Visible = False Then

            Exit Sub

        ElseIf Text26.Visible = False Then

            Exit Sub

        ElseIf Text27.Visible = False Then

            Exit Sub

        ElseIf Text28.Visible = False Then

            Exit Sub

        ElseIf Text29.Visible = False Then

            Exit Sub

        ElseIf Text30.Visible = False Then

            Exit Sub

        ElseIf Text31.Visible = False Then

            Exit Sub

        ElseIf Text32.Visible = False Then

            Exit Sub

        ElseIf Text33.Visible = False Then

            Exit Sub

        ElseIf Text34.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Private Sub GridS1_Scroll()

    ' Comprobar si la columna en la que está el control está visible
    ' si es así, ocultar los controles
    
    If GridS1.ColIsVisible(LastColS) = False Then
        OcultarControlesS    'Instrucción de Procedimiento

        Exit Sub

    End If

    If GridS1.RowIsVisible(LastRowS) = False Then
        OcultarControlesS   'Instrucción de Procedimiento

        Exit Sub

    End If

    ' Comprobar si estaba visible antes de ocultarlo
    ' y posicionarlo en la misma celda
    
    If ControlVisible Then
    
    End If

End Sub

Private Sub GridS1_SelChange()
    GridS1.CellBackColor = &H93BE89
End Sub

Sub EditKeyCodeS1(MSFlexGrid As Control, _
                  Edt As Control, _
                  KeyCode As Integer, _
                  Shift As Integer)

    ' Procesamiento del control de edición estándar.
    
    Select Case KeyCode

        Case 27   ' ESC: ocultar, devuelve el enfoque a    'MSFlexGrid.
            Edt.Visible = False
            MSFlexGrid.SetFocus
            '            GridS1.CellBackColor = &H93BE89
            GridS1.CellBackColor = FocoGanado
            
        Case 13   ' ENTRAR devuelve el enfoque a MSHFlexGrid.
            SiguienteCeldaS1
            MSFlexGrid.SetFocus
            '            GridS1.CellBackColor = &H93BE89
            GridS1.CellBackColor = FocoGanado
            
        Case 38      ' Arriba.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.ROW > MSFlexGrid.FixedRows Then
                MSFlexGrid.ROW = MSFlexGrid.ROW - 1
            End If

            '            GridS1.CellBackColor = &H93BE89
            GridS1.CellBackColor = FocoGanado
            
        Case 40      ' Abajo.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.ROW < MSFlexGrid.Rows - 1 Then
                MSFlexGrid.ROW = MSFlexGrid.ROW + 1
            End If

            '            GridS1.CellBackColor = &H93BE89
            GridS1.CellBackColor = FocoGanado
            
        Case 37     ' Siguiente.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.col > MSFlexGrid.FixedCols Then
                MSFlexGrid.col = MSFlexGrid.col - 1
            End If

            '            GridS1.CellBackColor = &H93BE89
            GridS1.CellBackColor = FocoGanado
            
        Case 39      ' Anterior.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.col < MSFlexGrid.Cols - 1 Then
                MSFlexGrid.col = MSFlexGrid.col + 1
            End If

            '            GridS1.CellBackColor = &H93BE89
            GridS1.CellBackColor = FocoGanado
            
    End Select

End Sub

Sub MSFlexGridEditS1(MSFlexGrid As Control, Edt As Control, KeyAscii As Integer)

    ' Usar el carácter escrito.
    
    Select Case KeyAscii

            ' Un espacio significa modificar el texto actual.
        Case 0 To 32
            Edt = MSFlexGrid
            Edt.SelStart = 1000

            ' Otro carácter reemplaza el texto actual.
        Case Else

            If GridS1.col = 1 Then

                If KeyAscii <> 39 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If

            ElseIf GridS1.col = 2 Then

                If KeyAscii <> 39 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If

            ElseIf GridS1.col = 3 Then

                If KeyAscii <> 39 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If

            ElseIf GridS1.col = 4 Then

                If KeyAscii <> 39 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If

            ElseIf GridS1.col = 5 Then

                If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 47 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If

            ElseIf GridS1.col = 6 Then

                If KeyAscii <> 39 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If

            ElseIf GridS1.col = 7 Then

                If KeyAscii <> 39 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If

            ElseIf GridS1.col = 8 Then

                If KeyAscii <> 39 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If

            ElseIf GridS1.col = 9 Then

                If KeyAscii <> 39 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If

            ElseIf GridS1.col = 10 Then

                If KeyAscii <> 39 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If
        
            End If

    End Select

    ' Mostrar Edt en la posición correcta.
    
    Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
    
    Edt.Visible = True

    ' Y hacer que funcione.
    Edt.SetFocus
End Sub

Private Sub SiguienteCeldaS1()

    If GridS1.col < GridS1.Cols - 1 Then
        GridS1.col = GridS1.col + 1
    Else
        GridS1.col = 1

        If GridS1.ROW < GridS1.Rows - 1 Then
            GridS1.ROW = GridS1.ROW + 1
        End If
    End If

End Sub

Private Sub BorrarFilas()

    If Text17.Visible = True Then
        If Text17.Text = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text17.Text
        End If
        
    ElseIf Text18.Visible = True Then

        If Text18.Text = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text18.Text
        End If
    
    ElseIf Text19.Visible = True Then

        If Text19.Text = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text19.Text
        End If
    
    ElseIf Text20.Visible = True Then

        If Text20.Text = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text20.Text
        End If
    
    ElseIf Text21.Visible = True Then

        If Text21.Text = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text21.Text
        End If
                
    ElseIf Text22.Visible = True Then

        If Text22.Text = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text22.Text
        End If
        
    ElseIf Text23.Visible = True Then

        If Text23.Text = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text23.Text
        End If
        
    ElseIf Text24.Visible = True Then

        If Text24.Text = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text24.Text
        End If
        
    ElseIf Text35.Visible = True Then

        If Text35.Text = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text35.Text
        End If
        
    ElseIf Text36.Visible = True Then

        If Text36.Text = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text36.Text
        End If
        
    ElseIf Text37.Visible = True Then

        If Text37.Text = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text37.Text
        End If
    
    ElseIf Text38.Visible = True Then

        If Text38.Text = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text38.Text
        End If
    
    End If
    
    OcultarControles
    
    ' Borrar las filas seleccionadas
    
    Dim m As Integer

    Dim i As Long

    Dim J As Long

    Dim K As Long

    Dim n As Long
    
    ' Si está seleccionada la última fila, no borrarla
    
    If Grid2.RowSel = Grid2.Rows - 1 Or Grid2.ROW = Grid2.Rows - 1 Then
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
    End If
    
    For n = i To J Step -1
              
        Set mi_recordset = New ADODB.Recordset
    
        Call usersesion.Consulta("Execute Consulta784 " & Text1 & "," & Grid2.TextMatrix(n, 0), mi_conexion, mi_recordset, False, False)
    
        Set Label65.DataSource = mi_recordset
        Label65.DataField = "NoRazonSocial"
        Label65 = Label65
    
        mi_recordset.Close
        Set mi_recordset = Nothing

        If Label65 <> "" Then
    
            On Error Resume Next
        
            Query = "Execute Eliminar128 "
            Query = Query & "" & Text1 & ","
            Query = Query & "" & Grid2.TextMatrix(n, 0) & ""
        
            Set mi_comando = New ADODB.Command
            registro = 0
            Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
        
            Grid2.RemoveItem n
    
            Set mi_recordset = New ADODB.Recordset
    
            Call usersesion.Consulta("Execute Consulta785 " & Text1, mi_conexion, mi_recordset, False, False)
        
            Set Label66.DataSource = mi_recordset
            Label66.DataField = "NoRazonSocial"
            Label66 = Label66
            
            m = 1
        
            While Not mi_recordset.EOF
            
                Set mi_comando = New ADODB.Command
            
                Query = "Execute Actualizar165 "
                Query = Query & "'" & Text1.Text & "',"
                Query = Query & "" & Label66 & ","
                Query = Query & "" & m & ""
    
                registro = 0
                Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
    
                m = m + 1
                mi_recordset.MoveNext

            Wend
        
            mi_recordset.Close
            Set mi_recordset = Nothing
        Else
            Grid2.RemoveItem n
        End If
    
        'Actualizamos el Grid2
        ' Mostrar los números en las filas
        
        For m = 1 To Grid2.Rows - 1

            If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
                Grid2.TextMatrix(m, 0) = m
            End If

        Next
    Next
    
    LastRow = Grid2.Rows - 1
    LastCol = 1
    Grid2.col = LastCol
    Grid2.ROW = LastRow
    Grid2.RowSel = LastRow
    Grid2.ColSel = LastCol
End Sub

Private Sub BorrarFilasS()

    If Text25.Visible = True Then
        If Text25.Text = "" Then
            GridS1.TextMatrix(GridS1.ROW, GridS1.col) = ""
        Else
            GridS1.TextMatrix(GridS1.ROW, GridS1.col) = Text25.Text
        End If
        
    ElseIf Text26.Visible = True Then

        If Text26.Text = "" Then
            GridS1.TextMatrix(GridS1.ROW, GridS1.col) = ""
        Else
            GridS1.TextMatrix(GridS1.ROW, GridS1.col) = Text26.Text
        End If
    
    ElseIf Text27.Visible = True Then

        If Text27.Text = "" Then
            GridS1.TextMatrix(GridS1.ROW, GridS1.col) = ""
        Else
            GridS1.TextMatrix(GridS1.ROW, GridS1.col) = Text27.Text
        End If
    
    ElseIf Text28.Visible = True Then

        If Text28.Text = "" Then
            GridS1.TextMatrix(GridS1.ROW, GridS1.col) = ""
        Else
            GridS1.TextMatrix(GridS1.ROW, GridS1.col) = Text28.Text
        End If
    
    ElseIf Text29.Visible = True Then

        If Text29.Text = "" Then
            GridS1.TextMatrix(GridS1.ROW, GridS1.col) = ""
        Else
            GridS1.TextMatrix(GridS1.ROW, GridS1.col) = Text29.Text
        End If
                
    ElseIf Text30.Visible = True Then

        If Text30.Text = "" Then
            GridS1.TextMatrix(GridS1.ROW, GridS1.col) = ""
        Else
            GridS1.TextMatrix(GridS1.ROW, GridS1.col) = Text30.Text
        End If
        
    ElseIf Text31.Visible = True Then

        If Text31.Text = "" Then
            GridS1.TextMatrix(GridS1.ROW, GridS1.col) = ""
        Else
            GridS1.TextMatrix(GridS1.ROW, GridS1.col) = Text31.Text
        End If
        
    ElseIf Text32.Visible = True Then

        If Text32.Text = "" Then
            GridS1.TextMatrix(GridS1.ROW, GridS1.col) = ""
        Else
            GridS1.TextMatrix(GridS1.ROW, GridS1.col) = Text32.Text
        End If
                
    ElseIf Text33.Visible = True Then

        If Text33.Text = "" Then
            GridS1.TextMatrix(GridS1.ROW, GridS1.col) = ""
        Else
            GridS1.TextMatrix(GridS1.ROW, GridS1.col) = Text33.Text
        End If
        
    ElseIf Text34.Visible = True Then

        If Text34.Text = "" Then
            GridS1.TextMatrix(GridS1.ROW, GridS1.col) = ""
        Else
            GridS1.TextMatrix(GridS1.ROW, GridS1.col) = Text34.Text
        End If
        
    End If
    
    OcultarControlesS
    
    ' Borrar las filas seleccionadas
    
    Dim m As Integer

    Dim i As Long

    Dim J As Long

    Dim K As Long

    Dim n As Long
    
    ' Si está seleccionada la última fila, no borrarla
    
    If GridS1.RowSel = GridS1.Rows - 1 Or GridS1.ROW = GridS1.Rows - 1 Then
        Beep
        MsgBox "No se puede eliminar la ultima fila"

        Exit Sub

    End If
    
    If GridS1.RowSel - GridS1.ROW = GridS1.Rows - 3 Or GridS1.ROW - GridS1.RowSel = GridS1.Rows - 3 Then
        Beep
        MsgBox "No se pueden eliminar todos los registros, ya que la tabla debe tener al menos un registro relacionado"

        Exit Sub

    End If
    
    ' Borrar siempre desde la fila mayor a la menor
    
    i = GridS1.ROW
    J = GridS1.RowSel
    
    If i < J Then
        K = i
        i = J
        J = K
    End If
    
    For n = i To J Step -1
              
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta157 " & Text1 & "," & GridS1.TextMatrix(n, 0), mi_conexion, mi_recordset, False, False)
    
        Set Label62.DataSource = mi_recordset
        Label62.DataField = "NoSucursal"
        Label62 = Label62
    
        mi_recordset.Close
        Set mi_recordset = Nothing

        If Label62 <> "" Then
    
            On Error Resume Next
            
            Query = "Execute Eliminar14 "
            Query = Query & "" & Text1 & ","
            Query = Query & "" & GridS1.TextMatrix(n, 0) & ""
        
            Set mi_comando = New ADODB.Command
            registro = 0
            Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
        
            GridS1.RemoveItem n
    
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta158 " & Text1, mi_conexion, mi_recordset, False, False)
        
            Set Label63.DataSource = mi_recordset
            Label63.DataField = "NoSucursal"
            Label63 = Label63
            
            m = 1
        
            While Not mi_recordset.EOF
            
                'Actualiza de nuevo los datos de la Tabla TPedXMod
                
                Set mi_comando = New ADODB.Command
                Query = "Execute Actualizar36 "
                Query = Query & "'" & Text1.Text & "',"
                Query = Query & "" & Label63 & ","
                Query = Query & "" & m & ""
            
                registro = 0
                Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
    
                m = m + 1
                mi_recordset.MoveNext

            Wend
        
            mi_recordset.Close
            Set mi_recordset = Nothing
        Else
            GridS1.RemoveItem n
        End If
    
        'Actualizamos el grids1
        ' Mostrar los números en las filas
        
        For m = 1 To GridS1.Rows - 1

            If GridS1.TextMatrix(m, 0) <> cNuevaFila Then
                GridS1.TextMatrix(m, 0) = m
            End If

        Next
    Next
    
    LastRowS = GridS1.Rows - 1
    LastColS = 1
    GridS1.col = LastColS
    GridS1.ROW = LastRowS
    GridS1.RowSel = LastRowS
    GridS1.ColSel = LastColS
End Sub

Private Sub OcultarControlesS()
    ' Ocultar los controles de edición                              (17/May/01)
    ' (aunque son pocos, se pueden ampliar y así es más fácil saber dónde
    ' poner el código para ocultarlos)
    
    Text25.Visible = False
    Text26.Visible = False
    Text27.Visible = False
    Text28.Visible = False
    Text29.Visible = False
    Text30.Visible = False
    Text31.Visible = False
    Text32.Visible = False
    Text33.Visible = False
    Text34.Visible = False
End Sub

Private Sub Text1_Click()

    If Text1 <> "" Then
        ClienteAnterior = Text1.Text
        SeCambio = 1
    Else
        ClienteAnterior = 1
        SeCambio = 0
    End If

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text1_Validate(Cancel As Boolean)
    
    If Text1 <> "" Then
        SeCambio = 1
    Else
        SeCambio = 0
    End If

End Sub

Sub Text17_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text17, KeyCode, Shift
End Sub

Private Sub Text17_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
        
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Sub Text18_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text18, KeyCode, Shift
End Sub

Private Sub Text18_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
            'CONVERTIR A MAYUSCULAS
            KeyAscii = Asc(UCase(Chr(KeyAscii)))
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Sub Text19_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text19, KeyCode, Shift
End Sub

Private Sub Text19_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
        
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Sub Text20_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text20, KeyCode, Shift
End Sub

Private Sub Text20_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
        
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Sub Text21_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text21, KeyCode, Shift
End Sub

Private Sub Text21_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
        
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Sub Text22_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text22, KeyCode, Shift
End Sub

Private Sub Text22_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
        
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Sub Text23_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text23, KeyCode, Shift
End Sub

Private Sub Text23_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
        
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Sub Text24_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text24, KeyCode, Shift
End Sub

Private Sub Text24_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
        
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Sub Text35_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text35, KeyCode, Shift
End Sub

Private Sub Text35_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
        
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Sub Text36_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text36, KeyCode, Shift
End Sub

Private Sub Text36_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
        
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Sub Text37_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text37, KeyCode, Shift
End Sub

Private Sub Text37_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
        
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Sub Text38_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text38, KeyCode, Shift
End Sub

Private Sub Text38_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
        
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Sub Text25_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCodeS1 GridS1, Text25, KeyCode, Shift
End Sub

Private Sub Text25_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
        
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Sub Text26_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCodeS1 GridS1, Text26, KeyCode, Shift
End Sub

Private Sub Text26_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
        
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Sub Text27_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCodeS1 GridS1, Text27, KeyCode, Shift
End Sub

Private Sub Text27_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
        
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Sub Text28_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCodeS1 GridS1, Text28, KeyCode, Shift
End Sub

Private Sub Text28_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
        
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Sub Text29_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCodeS1 GridS1, Text29, KeyCode, Shift
End Sub

Private Sub Text29_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
        
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Sub Text30_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCodeS1 GridS1, Text30, KeyCode, Shift
End Sub

Private Sub Text30_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
        
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Sub Text31_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCodeS1 GridS1, Text31, KeyCode, Shift
End Sub

Private Sub Text31_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
        
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Sub Text32_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCodeS1 GridS1, Text32, KeyCode, Shift
End Sub

Private Sub Text32_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Sub Text33_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCodeS1 GridS1, Text33, KeyCode, Shift
End Sub

Private Sub Text33_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
        
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Sub Text34_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCodeS1 GridS1, Text34, KeyCode, Shift
End Sub

Private Sub Text34_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
        
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Public Sub llenadatos()
    Text1 = mi_recordset("NumCliente").value
    Text2 = mi_recordset("NomCliente").value
    Text3 = mi_recordset("Calle").value
    Text4 = mi_recordset("Interior").value
    Text5 = mi_recordset("Colonia").value
    Text6 = mi_recordset("CodigoPostal").value
    Text7 = mi_recordset("DelMpio").value
    Text8 = mi_recordset("Estado").value
    Text9 = mi_recordset("Telefono").value
    Text10 = mi_recordset("Fax").value
    Text11 = mi_recordset("Contacto").value
    Text12 = mi_recordset("Email").value
    Set Label18.DataSource = mi_recordset
    Label18.DataField = "NombreAgente"
    Text15 = mi_recordset("Observaciones").value
    Text16 = mi_recordset("CantVendida").value
    CboAgente.Text = Label18
End Sub

Public Sub CargaGrid2()
    'Se cargan los datos de o los clientes facturados que contenga el cliente.
    
    Dim i As Integer
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta159 " & Text1, mi_conexion, mi_recordset, False, False)
        
    Set Label19.DataSource = mi_recordset
    Label19.DataField = "RazSocial"
    Set Label20.DataSource = mi_recordset
    Label20.DataField = "RFC"
    Set Label21.DataSource = mi_recordset
    Label21.DataField = "Calle1"
    Set Label22.DataSource = mi_recordset
    Label22.DataField = "Interior1"
    Set Label23.DataSource = mi_recordset
    Label23.DataField = "Colonia1"
    Set Label24.DataSource = mi_recordset
    Label24.DataField = "CodigoPostal1"
    Set Label25.DataSource = mi_recordset
    Label25.DataField = "DelMpio1"
    Set Label26.DataSource = mi_recordset
    Label26.DataField = "Estado1"
    Set Label68.DataSource = mi_recordset
    Label68.DataField = "Exterior1"
    Set Label69.DataSource = mi_recordset
    Label69.DataField = "Localidad1"
    Set Label70.DataSource = mi_recordset
    Label70.DataField = "Pais1"
    Set Label74.DataSource = mi_recordset
    Label74.DataField = "CuentaContable"
    
    Grid2.Rows = mi_recordset.RecordCount + 1
    
    i = 1
        
    While Not mi_recordset.EOF

        Grid2.TextMatrix(i, 1) = Label19  'Razon Social
        Grid2.TextMatrix(i, 2) = Label20  'RFC
        Grid2.TextMatrix(i, 3) = Label74  'Cuenta Contable
        Grid2.TextMatrix(i, 4) = Label21  'Calle1
        Grid2.TextMatrix(i, 5) = Label68  'Exterior1
        Grid2.TextMatrix(i, 6) = Label22  'Interior1
        Grid2.TextMatrix(i, 7) = Label23  'Colonia1
        Grid2.TextMatrix(i, 8) = Label69  'Localidad1
        Grid2.TextMatrix(i, 9) = Label24  'CodigoPostal1
        Grid2.TextMatrix(i, 10) = Label25  'DelMpio1
        Grid2.TextMatrix(i, 11) = Label26  'Estado1
        Grid2.TextMatrix(i, 12) = Label70  'Pais1
            
        mi_recordset.MoveNext
        i = i + 1

    Wend
        
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    ' Mostrar los números en las filas
    
    For i = 1 To Grid2.Rows - 1
        Grid2.TextMatrix(i, 0) = i
    Next
        
    LastRow = Grid2.Rows
    LastCol = Grid2.col
    
    ' Si es una nueva celda
    
    With Grid2
        .Rows = .Rows + 1
        .TextMatrix(LastRow, 0) = LastRow
        .TextMatrix(.Rows - 1, 0) = cNuevaFila
    End With

End Sub

Public Sub CargaGridS()
    'Se cargan los datos de o las sucursales que contenga el cliente.
    
    Dim i As Integer
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta160 " & Text1, mi_conexion, mi_recordset, False, False)
        
    Set Label38.DataSource = mi_recordset
    Label38.DataField = "NoSucursal"
    Set Label39.DataSource = mi_recordset
    Label39.DataField = "Sucursal"
    Set Label40.DataSource = mi_recordset
    Label40.DataField = "CalleS"
    Set Label41.DataSource = mi_recordset
    Label41.DataField = "InteriorS"
    Set Label42.DataSource = mi_recordset
    Label42.DataField = "ColoniaS"
    Set Label43.DataSource = mi_recordset
    Label43.DataField = "CodigoPS"
    Set Label44.DataSource = mi_recordset
    Label44.DataField = "DelMpioS"
    Set Label45.DataSource = mi_recordset
    Label45.DataField = "EstadoS"
    Set Label46.DataSource = mi_recordset
    Label46.DataField = "TelefonoS"
    Set Label47.DataSource = mi_recordset
    Label47.DataField = "FaxS"
    Set Label48.DataSource = mi_recordset
    Label48.DataField = "ContactoS"
    
    GridS1.Rows = mi_recordset.RecordCount + 1
    
    i = 1
        
    While Not mi_recordset.EOF

        GridS1.TextMatrix(i, 0) = Label38  'No Sucursal
        GridS1.TextMatrix(i, 1) = Label39  'Sucursal
        GridS1.TextMatrix(i, 2) = Label40  'CalleS
        GridS1.TextMatrix(i, 3) = Label41  'InteriorS
        GridS1.TextMatrix(i, 4) = Label42  'ColoniaS
        GridS1.TextMatrix(i, 5) = Label43  'CodigoPS
        GridS1.TextMatrix(i, 6) = Label44  'DelMpioS
        GridS1.TextMatrix(i, 7) = Label45  'EstadoS
        GridS1.TextMatrix(i, 8) = Label46  'Telefono
        GridS1.TextMatrix(i, 9) = Label47  'Fax
        GridS1.TextMatrix(i, 10) = Label48  'ContactoS
            
        mi_recordset.MoveNext
        i = i + 1

    Wend
        
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    ' Mostrar los números en las filas
    
    For i = 1 To GridS1.Rows - 1
        GridS1.TextMatrix(i, 0) = i
    Next
        
    LastRowS = GridS1.Rows '- 1
    LastColS = GridS1.col
    
    ' Si es una nueva celda
    
    With GridS1
        .Rows = .Rows + 1
        .TextMatrix(LastRowS, 0) = LastRowS
        .TextMatrix(.Rows - 1, 0) = cNuevaFila
    End With

End Sub

Private Sub cmdAgregar_Click()

    If Left(cmdAgregar.Caption, 8) = "&Agregar" Then
        Text1.Text = ""
        
        'Añadir nuevo registro
        'Consulta que selecciona el ultimo No. de cliente y le suma uno para el nuevo numero
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta161", mi_conexion, mi_recordset, False, False)
    
        Text1 = mi_recordset("MAXIMO").value
        
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        'Se cambiar de nombre este botón y la imagen
        
        cmdAgregar.Caption = "Cancelar"
        cmdAgregar.Picture = Picture3.Picture
        cmdAgregar.ToolTipText = "Cancelar"
        
        'Cambiar las propiedades de los controles
        
        HabilitaControles
        Grid2.Enabled = True
        GridS1.Enabled = True
        CboAgente.Locked = False
        cmdModificar.Enabled = False
        cmdBusquedaClientes.Enabled = False
        cmdGuardar.Enabled = True
        cmdInforme.Enabled = False
        cmdCerrar.Enabled = False
        cmdControles(0).Enabled = False
        cmdControles(1).Enabled = False
        cmdControles(2).Enabled = False
        cmdControles(3).Enabled = False
        LlenaCboAgente
        Text2.Text = ""
        Text3.Text = ""
        Text4.Text = ""
        Text5.Text = ""
        Text6.Text = 0
        Text7.Text = ""
        Text8.Text = ""
        Text9.Text = ""
        Text10.Text = ""
        Text11.Text = ""
        Text12.Text = ""
        Text13.Text = ""
        Text15.Text = ""
        Text16.Text = 0
        
        '**************************************************************************************************
        'personalización de grid2
        
        Dim i As Integer

        i = 1

        For i = 1 To Grid2.Rows - 1

            If Grid2.TextMatrix(i, 12) <> "" Then
                Grid2.Clear
                Grid2.TextMatrix(0, 1) = "Razón Social"
                Grid2.TextMatrix(0, 2) = "R.F.C."
                Grid2.TextMatrix(0, 3) = "Cuenta Contable"
                Grid2.TextMatrix(0, 4) = "Calle"
                Grid2.TextMatrix(0, 5) = "Exterior"
                Grid2.TextMatrix(0, 6) = "Interior"
                Grid2.TextMatrix(0, 7) = "Colonia"
                Grid2.TextMatrix(0, 8) = "Localidad"
                Grid2.TextMatrix(0, 9) = "Código Postal"
                Grid2.TextMatrix(0, 10) = "Delegacion o Municipio"
                Grid2.TextMatrix(0, 11) = "Estado"
                Grid2.TextMatrix(0, 12) = "País"
            End If

        Next
      
        LastRow = Grid2.ROW
        LastCol = Grid2.col
        
        'Entra al procedimiento
        
        CabeceraGrid
        
        ' Mostrar los números en las filas
        
        For i = 1 To Grid2.Rows - 1
            Grid2.TextMatrix(i, 0) = i
        Next
        
        ' Esto indicará que es una nueva fila
        ' (asignarla a la primera columna de la última fila)
        
        Grid2.TextMatrix(Grid2.Rows - 1, 0) = cNuevaFila
        
        '**************************************************************************************************
        'personalización de GridS1
        
        i = 1

        For i = 1 To GridS1.Rows - 1

            If GridS1.TextMatrix(i, 10) <> "" Then
                GridS1.Clear
                GridS1.TextMatrix(0, 1) = "Sucursal"
                GridS1.TextMatrix(0, 2) = "Calle"
                GridS1.TextMatrix(0, 3) = "Interior"
                GridS1.TextMatrix(0, 4) = "Colonia"
                GridS1.TextMatrix(0, 5) = "Codigo Postal"
                GridS1.TextMatrix(0, 6) = "Delegacion o Municipio"
                GridS1.TextMatrix(0, 7) = "Estado"
                GridS1.TextMatrix(0, 8) = "Telefono"
                GridS1.TextMatrix(0, 9) = "Fax"
                GridS1.TextMatrix(0, 10) = "Contacto"
            End If

        Next

        LastRowS = GridS1.ROW
        LastColS = GridS1.col
        
        'Entra al procedimiento
        
        CabeceraGridS

        ' Mostrar los números en las filas
        
        For i = 1 To GridS1.Rows - 1
            GridS1.TextMatrix(i, 0) = i
        Next
        
        ' Esto indicará que es una nueva fila
        ' (asignarla a la primera columna de la última fila)
        
        GridS1.TextMatrix(GridS1.Rows - 1, 0) = cNuevaFila
        
        '**************************************************************************************************
        
        'Si se desea Cancelar se cambian las propiedades de los controles
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        cmdAgregar.Caption = "&Agregar"
        cmdAgregar.Picture = Picture1.Picture
        cmdAgregar.ToolTipText = "Agregar un Registro"
        
        'Cambiar las propiedades de los controles
        
        Text1.Text = ""
        InhabilitaControles
        Grid2.Enabled = False
        OcultarControles
        GridS1.Enabled = False
        OcultarControlesS
        cmdModificar.Enabled = True
        cmdBusquedaClientes.Enabled = True
        cmdInforme.Enabled = True
        cmdCerrar.Enabled = True
        cmdGuardar.Enabled = False
        cmdControles(0).Enabled = True
        cmdControles(1).Enabled = True
        cmdControles(2).Enabled = True
        cmdControles(3).Enabled = True
        Text2.Text = ""
        Text3.Text = ""
        Text4.Text = ""
        Text5.Text = ""
        Text6.Text = 0
        Text7.Text = ""
        Text8.Text = ""
        Text9.Text = ""
        Text10.Text = ""
        Text11.Text = ""
        Text12.Text = ""
        Text13.Text = ""
        Text15.Text = ""
        Text16.Text = 0
        CboAgente.Clear
        Grid2.Clear
        GridS1.Clear
        LlenaCboAgente
        CabeceraGrid
        
        'Consulta para traer a los clientes de la bd existentes
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta162", mi_conexion, mi_recordset, False, False)
        
        'Entrar a los procedimiento
        
        CabeceraGrid
        CabeceraGridS
        
        'Si hay registros
        
        If mi_recordset.RecordCount > 0 Then
            llenadatos
            mi_recordset.Close
            Set mi_recordset = Nothing
            CargaGrid2
            CargaGridS
        End If
    End If

End Sub

Private Sub cmdGuardar_Click()
    
    'Consulta para saber si el cliente no esta dado de baja
    
    Dim vVerifica As Boolean

    Dim vColumna  As String
    
    Set mi_recordset = New ADODB.Recordset
    
    Call usersesion.Consulta("Execute Consulta163 " & Text1.Text, mi_conexion, mi_recordset, False, False)
    
    If Not mi_recordset.EOF Then
        If (Mid(mi_recordset("FBaja").value, 1, 10) = "01/01/1999") Then
            vVerifica = True
        Else
            vVerifica = False
        End If

    Else
        vVerifica = True
    End If
    
    If vVerifica Then

        mi_recordset.Close
        Set mi_recordset = Nothing
            
        Dim i As Integer

        If Text2.Text = "" Then
            MsgBox "Proporcione El Nombre del Cliente", vbInformation + vbOKOnly
            SSTab1.Tab = 0
            Text2.SetFocus
            cmdAgregar.Caption = "Cancelar"

            Exit Sub
                
        ElseIf Text3.Text = "" Then
            MsgBox "Proporcione la Calle", vbInformation + vbOKOnly
            SSTab1.Tab = 0
            Text3.SetFocus
            cmdAgregar.Caption = "Cancelar"

            Exit Sub
            
        ElseIf Text5.Text = "" Then
            MsgBox "Proporcione la Colonia", vbInformation + vbOKOnly
            SSTab1.Tab = 0
            Text5.SetFocus
            cmdAgregar.Caption = "Cancelar"

            Exit Sub
            
        ElseIf Text6.Text = "" Then
            MsgBox "Proporcione el código postal", vbInformation + vbOKOnly
            SSTab1.Tab = 0
            Text6.SetFocus
            cmdAgregar.Caption = "Cancelar"

            Exit Sub
            
        ElseIf Text7.Text = "" Then
            MsgBox "Proporcione la Delegacion o Municipio", vbInformation + vbOKOnly
            SSTab1.Tab = 0
            Text7.SetFocus
            cmdAgregar.Caption = "Cancelar"

            Exit Sub
            
        ElseIf Text8.Text = "" Then
            MsgBox "Proporcione el Estado", vbInformation + vbOKOnly
            SSTab1.Tab = 0
            Text8.SetFocus
            cmdAgregar.Caption = "Cancelar"

            Exit Sub
            
            '        ElseIf Text9.Text = "" Then
            '            MsgBox "Proporcione el Telefono del Cliente", vbInformation + vbOKOnly
            '            SSTab1.Tab = 0
            '            Text9.SetFocus
            '            cmdAgregar.Caption = "Cancelar"
            '            Exit Sub
            '
            '        ElseIf Text11.Text = "" Then
            '            MsgBox "Proporcione La Persona en Contacto", vbInformation + vbOKOnly
            '            SSTab1.Tab = 0
            '            Text11.SetFocus
            '            cmdAgregar.Caption = "Cancelar"
            '            Exit Sub
            '
        ElseIf CboAgente.Text = "" Then
            MsgBox "Seleccione un Agente de Ventas", vbInformation + vbOKOnly
            SSTab1.Tab = 0
            CboAgente.SetFocus
            cmdAgregar.Caption = "Cancelar"

            Exit Sub
            
        ElseIf Grid2.TextMatrix(1, 1) = "" Then
            MsgBox "Debe tener al menos un Cliente Facturado", vbInformation + vbOKOnly
            cmdAgregar.Caption = "Cancelar"
            SSTab1.Tab = 1

            Exit Sub
            
        ElseIf GridS1.TextMatrix(1, 1) = "" Then
            MsgBox "Debe tener al menos una Sucursal Capturada", vbInformation + vbOKOnly
            cmdAgregar.Caption = "Cancelar"
            SSTab1.Tab = 2

            Exit Sub
            
        Else

            If Text17.Visible = True Then 'Razón Social
                If Text17.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text17.Text
                End If
                    
            ElseIf Text18.Visible = True Then 'RFC

                If Text18.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text18.Text
                End If
                
            ElseIf Text19.Visible = True Then 'Calle

                If Text19.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text19.Text
                End If
                
            ElseIf Text20.Visible = True Then 'Número interior

                If Text20.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text20.Text
                End If
                
            ElseIf Text21.Visible = True Then 'Colonia

                If Text21.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text21.Text
                End If
                            
            ElseIf Text22.Visible = True Then 'Código Postal

                If Text22.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text22.Text
                End If
                    
            ElseIf Text23.Visible = True Then 'Delegación o Municipio

                If Text23.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text23.Text
                End If
                    
            ElseIf Text24.Visible = True Then 'Estado

                If Text24.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text24.Text
                End If
                            
            ElseIf Text35.Visible = True Then 'Número Exterior

                If Text35.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text35.Text
                End If
            
                '            ElseIf Text36.Visible = True Then 'Localidad
                '
                '                If Text36.Text = "" Then
                '                    Grid2.TextMatrix(Grid2.Row, Grid2.Col) = ""
                '                Else
                '                    Grid2.TextMatrix(Grid2.Row, Grid2.Col) = Text36.Text
                '                End If
            
            ElseIf Text37.Visible = True Then 'País

                If Text37.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text37.Text
                End If
            
            ElseIf Text38.Visible = True Then 'Cuenta Contable

                If Text38.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text38.Text
                End If
            
            End If
                
            'Entra al procedimiento
            
            OcultarControles
                
            If Text25.Visible = True Then
                If Text25.Text = "" Then
                    GridS1.TextMatrix(GridS1.ROW, GridS1.col) = ""
                Else
                    GridS1.TextMatrix(GridS1.ROW, GridS1.col) = Text25.Text
                End If
                    
            ElseIf Text26.Visible = True Then

                If Text26.Text = "" Then
                    GridS1.TextMatrix(GridS1.ROW, GridS1.col) = ""
                Else
                    GridS1.TextMatrix(GridS1.ROW, GridS1.col) = Text26.Text
                End If
                
            ElseIf Text27.Visible = True Then

                If Text27.Text = "" Then
                    GridS1.TextMatrix(GridS1.ROW, GridS1.col) = ""
                Else
                    GridS1.TextMatrix(GridS1.ROW, GridS1.col) = Text27.Text
                End If
                
            ElseIf Text28.Visible = True Then

                If Text28.Text = "" Then
                    GridS1.TextMatrix(GridS1.ROW, GridS1.col) = ""
                Else
                    GridS1.TextMatrix(GridS1.ROW, GridS1.col) = Text28.Text
                End If
                
            ElseIf Text29.Visible = True Then

                If Text29.Text = "" Then
                    GridS1.TextMatrix(GridS1.ROW, GridS1.col) = ""
                Else
                    GridS1.TextMatrix(GridS1.ROW, GridS1.col) = Text29.Text
                End If
                            
            ElseIf Text30.Visible = True Then

                If Text30.Text = "" Then
                    GridS1.TextMatrix(GridS1.ROW, GridS1.col) = ""
                Else
                    GridS1.TextMatrix(GridS1.ROW, GridS1.col) = Text30.Text
                End If
                    
            ElseIf Text31.Visible = True Then

                If Text31.Text = "" Then
                    GridS1.TextMatrix(GridS1.ROW, GridS1.col) = ""
                Else
                    GridS1.TextMatrix(GridS1.ROW, GridS1.col) = Text31.Text
                End If
                    
            ElseIf Text32.Visible = True Then

                If Text32.Text = "" Then
                    GridS1.TextMatrix(GridS1.ROW, GridS1.col) = ""
                Else
                    GridS1.TextMatrix(GridS1.ROW, GridS1.col) = Text32.Text
                End If
                            
            ElseIf Text33.Visible = True Then

                If Text33.Text = "" Then
                    GridS1.TextMatrix(GridS1.ROW, GridS1.col) = ""
                Else
                    GridS1.TextMatrix(GridS1.ROW, GridS1.col) = Text33.Text
                End If
                    
            ElseIf Text34.Visible = True Then

                If Text34.Text = "" Then
                    GridS1.TextMatrix(GridS1.ROW, GridS1.col) = ""
                Else
                    GridS1.TextMatrix(GridS1.ROW, GridS1.col) = Text34.Text
                End If
                    
            End If
                
            'Entra al procedimiento
            
            OcultarControlesS
                
            'Ciclo para detectar que no se hayan dejado registros incompletos en la seccion de Sucursales
            
            For i = 1 To GridS1.Rows - 1

                If GridS1.TextMatrix(i, 0) <> cNuevaFila Then
                                       
                    vVerifica = False

                    If GridS1.TextMatrix(i, 1) = "" Then
                        vColumna = "Sucursal"
                        vVerifica = True
                    ElseIf GridS1.TextMatrix(i, 2) = "" Then
                        vColumna = "Calle"
                        vVerifica = True
                    ElseIf GridS1.TextMatrix(i, 4) = "" Then
                        vColumna = "Colonia"
                        vVerifica = True
                    ElseIf GridS1.TextMatrix(i, 5) = "" Then
                        vColumna = "Código Postal"
                        vVerifica = True
                    ElseIf GridS1.TextMatrix(i, 6) = "" Then
                        vColumna = "Delegación ó Municipio"
                        vVerifica = True
                    ElseIf GridS1.TextMatrix(i, 7) = "" Then
                        vColumna = "Estado"
                        vVerifica = True
                    ElseIf GridS1.TextMatrix(i, 8) = "" Then
                        vColumna = "Telefono"
                        vVerifica = True
                    ElseIf GridS1.TextMatrix(i, 9) = "" Then
                        vColumna = "Fax"
                        vVerifica = True
                    ElseIf GridS1.TextMatrix(i, 10) = "" Then
                        vColumna = "Contacto"
                        vVerifica = True
                    End If
                    
                    'If GridS1.TextMatrix(i, 1) = "" Or GridS1.TextMatrix(i, 2) = "" Or GridS1.TextMatrix(i, 4) = "" Or GridS1.TextMatrix(i, 5) = "" Or GridS1.TextMatrix(i, 6) = "" Or GridS1.TextMatrix(i, 7) = "" Or GridS1.TextMatrix(i, 8) = "" Or GridS1.TextMatrix(i, 9) = "" Or GridS1.TextMatrix(i, 10) = "" Then
                    If vVerifica Then

                        'If MsgBox("La Fila " & i & " de la Sucursal no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                        If MsgBox("La columna " & vColumna & " de la fila " & i & " de la Sucursal no ha sido llenada adecuadamente." & Chr(10) & Chr(10) & "¿ Desea llenar el campo faltante ? ", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                            SSTab1.Tab = 2

                            Exit Sub

                        Else
                            Eliminafilas i
                            
                            'Actualizamos el gridS1
                            ' Mostrar los números en las filas
                            
                            Dim m As Integer

                            For m = 1 To GridS1.Rows - 1

                                If GridS1.TextMatrix(m, 0) <> cNuevaFila Then
                                    GridS1.TextMatrix(m, 0) = m
                                End If

                            Next
                                
                            LastRowS = GridS1.Rows - 1
                            LastColS = 1
                            GridS1.col = LastColS
                            GridS1.ROW = LastRowS
                            GridS1.RowSel = LastRowS
                            GridS1.ColSel = LastColS
                            
                            MsgBox "Se ha eliminado la fila deseada, si deseas eliminar mas filas solo seleccionalas y oprime la tecla suprimir, despues vuelve a guardar los datos", vbInformation
                            
                            Exit Sub

                        End If
                    End If
                End If

            Next i
                
            If Text4.Text = "" Then
                Text4.Text = "."
            End If
                
            If Text6.Text = "" Then
                Text6.Text = 0
            End If
                
            If Text10.Text = "" Then
                Text10.Text = "."
            End If
                
            If Text12.Text = "" Then
                Text12.Text = "."
            End If
                
            If Text15.Text = "" Then
                Text15.Text = "."
            End If
                
            If Text16.Text = "" Then
                Text16.Text = 0
            End If
                
            If Text13.Text = "" Then
                CboAgente_Click
            End If
                
            'Si el botón agregar esta editable
            
            If cmdAgregar.Enabled = True Then
                
                'Ciclo para detectar que no se hayan dejado registros incompletos en la seccion de Clientes Facturados

                For i = 1 To Grid2.Rows - 1

                    If Grid2.TextMatrix(i, 0) <> cNuevaFila Then

                        Dim f As Integer

                        vVerifica = False

                        If Grid2.TextMatrix(i, 1) = "" Then
                            vColumna = "Razón Social"
                            vVerifica = True
                        ElseIf Grid2.TextMatrix(i, 2) = "" Or Len(Trim(Grid2.TextMatrix(i, 2))) <= 11 Then
                            vColumna = "RFC"
                            vVerifica = True
                        ElseIf Grid2.TextMatrix(i, 3) = "" Then
                            vColumna = "Cuenta Contable"
                            vVerifica = True
                        ElseIf Grid2.TextMatrix(i, 4) = "" Then
                            vColumna = "Calle"
                            vVerifica = True
                        ElseIf Grid2.TextMatrix(i, 5) = "" Then
                            vColumna = "Exterior"
                            vVerifica = True
                        ElseIf Grid2.TextMatrix(i, 7) = "" Then
                            vColumna = "Colonia"
                            vVerifica = True
                            '                        ElseIf Grid2.TextMatrix(I, 8) = "" Then
                            '                            vColumna = "Ciudad o Población"
                            '                            vVerifica = True
                        ElseIf Grid2.TextMatrix(i, 9) = "" Then
                            vColumna = "Codigo Postal"
                            vVerifica = True
                        ElseIf Grid2.TextMatrix(i, 10) = "" Then
                            vColumna = "Delegación o Municipio"
                            vVerifica = True
                        ElseIf Grid2.TextMatrix(i, 11) = "" Then
                            vColumna = "Estado"
                            vVerifica = True
                        ElseIf Grid2.TextMatrix(i, 12) = "" Then
                            vColumna = "País"
                            vVerifica = True
                        End If
                        
                        'If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 2) = "" Or Grid2.TextMatrix(i, 4) = "" Or Grid2.TextMatrix(i, 5) = "" Or Grid2.TextMatrix(i, 7) = "" Or Grid2.TextMatrix(i, 9) = "" Or Grid2.TextMatrix(i, 10) = "" Or Grid2.TextMatrix(i, 11) = "" Or Grid2.TextMatrix(i, 12) = "" Then
                        If vVerifica Then
                            If MsgBox("La columna " & vColumna & " de la fila " & i & " del cliente facturado no ha sido llenada adecuadamente." & Chr(10) & Chr(10) & "¿ Desea llenar el campo faltante ? ", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                                cmdAgregar.Caption = "Cancelar"
                                SSTab1.Tab = 1

                                Exit Sub

                            Else
                            
                                EliminafilasF1 (i)

                                Dim m1 As Integer

                                For m1 = 1 To Grid2.Rows - 1

                                    If Grid2.TextMatrix(m1, 0) <> cNuevaFila Then
                                        Grid2.TextMatrix(m1, 0) = m1
                                    End If

                                Next

                                LastRow = Grid2.Rows - 1
                                LastCol = 1
                                Grid2.col = LastCol
                                Grid2.ROW = LastRow
                                Grid2.RowSel = LastRow
                                Grid2.ColSel = LastCol
                                
                                MsgBox "Vuelve a guardar los datos", vbInformation, "Catalogo de Clientes"
                                
                                Exit Sub

                            End If
                        End If
                    End If

                Next i
                
                'Comando para insertar un registro en la tabla TClientes
                
                Dim registro As Integer
                
                Set mi_comando = New ADODB.Command
                
                On Error Resume Next
                
                Query = "Execute Agregar24 "
                'Query = Query & "" & Text1.Text & ","
                Query = Query & "'" & Text2.Text & "',"
                Query = Query & "'" & Text3.Text & "',"
                Query = Query & "'" & Text4.Text & "',"
                Query = Query & "'" & Text5.Text & "',"
                Query = Query & "'" & Text6.Text & "',"
                Query = Query & "'" & Text7.Text & "',"
                Query = Query & "'" & Text8.Text & "',"
                Query = Query & "'" & Text9.Text & "',"
                Query = Query & "'" & Text10.Text & "',"
                Query = Query & "'" & Text11.Text & "',"
                Query = Query & "'" & Text12.Text & "',"
                Query = Query & "" & Text13 & ","
                Query = Query & "'" & Text15.Text & "',"
                Query = Query & "" & Text16.Text & ","
                Query = Query & "'Contabilidad',"
                Query = Query & "'" & Date & " " & Time & "'"
                
                registro = 0
                Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                
                'Ciclo para insertar diferentes registros
                
                For i = 1 To Grid2.Rows - 1
                  
                    If Grid2.TextMatrix(i, 0) <> cNuevaFila Then

                        '                        If Grid2.TextMatrix(i, 1) <> "" And Grid2.TextMatrix(i, 2) <> "" And Grid2.TextMatrix(i, 4) <> "" And Grid2.TextMatrix(i, 5) <> "" And Grid2.TextMatrix(i, 6) <> "" And Grid2.TextMatrix(i, 7) <> "" And Grid2.TextMatrix(i, 8) <> "" And Grid2.TextMatrix(i, 9) <> "" And Grid2.TextMatrix(i, 10) <> "" And Grid2.TextMatrix(i, 11) <> "" And Grid2.TextMatrix(i, 12) <> "" Then
                        
                        If Grid2.TextMatrix(i, 2) = "" Then
                            Grid2.TextMatrix(i, 2) = "."
                        End If
                            
                        If Grid2.TextMatrix(i, 3) = "" Then
                            Grid2.TextMatrix(i, 3) = "."
                        End If
                            
                        If Grid2.TextMatrix(i, 4) = "" Then
                            Grid2.TextMatrix(i, 4) = "."
                        End If
                            
                        If Grid2.TextMatrix(i, 5) = "" Then
                            Grid2.TextMatrix(i, 5) = "."
                        End If
                            
                        If Grid2.TextMatrix(i, 6) = "" Then
                            Grid2.TextMatrix(i, 6) = "."
                        End If
                            
                        If Grid2.TextMatrix(i, 7) = "" Then
                            Grid2.TextMatrix(i, 7) = "."
                        End If
                            
                        If Grid2.TextMatrix(i, 8) = "" Then
                            Grid2.TextMatrix(i, 8) = "."
                        End If
                            
                        If Grid2.TextMatrix(i, 9) = "" Then
                            Grid2.TextMatrix(i, 9) = 0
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
                        
                        'Comando para insertar un registro en la tabla TClientesFac
                            
                        On Error Resume Next
                           
                        Query = "Execute Agregar25 "
                        Query = Query & "" & Text1.Text & ","
                        Query = Query & "" & Grid2.TextMatrix(i, 0) & ","
                        Query = Query & "'" & Grid2.TextMatrix(i, 1) & "',"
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
                        Query = Query & "'" & Trim(oUsuario.Usuario) & "'"
                            
                        registro = 0
                        Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                           
                        '                        End If
                        
                        'Comando para insertar un registro 99 en la tabla TClientesFac
                        
                        On Error Resume Next
                            
                        Query = "Execute Agregar26 "
                        Query = Query & "" & Text1.Text & ","
                        Query = Query & "99,"
                        Query = Query & "'Sin Razon Social',"
                        Query = Query & "'.',"
                        Query = Query & "'.',"
                        Query = Query & "'.',"
                        Query = Query & "'.',"
                        Query = Query & "'.',"
                        Query = Query & "'.',"
                        Query = Query & "'.',"
                        Query = Query & "0,"
                        Query = Query & "'.',"
                        Query = Query & "'.',"
                        Query = Query & "'.',"
                        Query = Query & "'" & Trim(oUsuario.Usuario) & "'"
                        
                        registro = 0
                        Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                           
                    End If
                  
                Next
                    
                'Ciclo para insertar registros
                
                For i = 1 To GridS1.Rows - 1

                    If GridS1.TextMatrix(i, 0) <> cNuevaFila Then
                        '                        If GridS1.TextMatrix(i, 1) <> "" And GridS1.TextMatrix(i, 2) <> "" And GridS1.TextMatrix(i, 4) <> "" And GridS1.TextMatrix(i, 5) <> "" And GridS1.TextMatrix(i, 6) <> "" And GridS1.TextMatrix(i, 7) <> "" And GridS1.TextMatrix(i, 8) <> "" And GridS1.TextMatrix(i, 9) <> "" And GridS1.TextMatrix(i, 10) <> "" Then
                                
                        If GridS1.TextMatrix(i, 3) = "" Then
                            GridS1.TextMatrix(i, 3) = "."
                        End If
                                
                        'Comando para insertar un registro en la tabla TClientesSuc
                               
                        Query = "Execute Agregar27 "
                        Query = Query & "" & Text1.Text & ","
                        Query = Query & "'" & GridS1.TextMatrix(i, 0) & "',"
                        Query = Query & "'" & GridS1.TextMatrix(i, 1) & "',"
                        Query = Query & "'" & GridS1.TextMatrix(i, 2) & "',"
                        Query = Query & "'" & GridS1.TextMatrix(i, 3) & "',"
                        Query = Query & "'" & GridS1.TextMatrix(i, 4) & "',"
                        Query = Query & "'" & GridS1.TextMatrix(i, 5) & "',"
                        Query = Query & "'" & GridS1.TextMatrix(i, 6) & "',"
                        Query = Query & "'" & GridS1.TextMatrix(i, 7) & "',"
                        Query = Query & "'" & GridS1.TextMatrix(i, 8) & "',"
                        Query = Query & "'" & GridS1.TextMatrix(i, 9) & "',"
                        Query = Query & "'" & GridS1.TextMatrix(i, 10) & "'"
                               
                        registro = 0
                        Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                               
                        '                        End If
                    End If

                Next
            
                If registro > 0 Then
                    MsgBox "El registro se ha insertado", vbInformation + vbOKOnly
                    cmdAgregar.Caption = "&Agregar"
                    cmdAgregar.Picture = Picture1.Picture
                    cmdAgregar.ToolTipText = "Agregar un Registro"
                End If

            Else
                'Si el botón de modificar esta editable
                'Ciclo para detectar que no se hayan dejado registros incompletos en la seccion de Clientes Facturados

                For i = 1 To Grid2.Rows - 1

                    If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                        vVerifica = False

                        If Grid2.TextMatrix(i, 1) = "" Then
                            vColumna = "Razón Social"
                            vVerifica = True
                        ElseIf Grid2.TextMatrix(i, 2) = "" Or Len(Trim(Grid2.TextMatrix(i, 2))) <= 11 Then
                            vColumna = "RFC"
                            vVerifica = True
                        ElseIf Grid2.TextMatrix(i, 3) = "" Then
                            vColumna = "Cuenta Contable"
                            vVerifica = True
                        ElseIf Grid2.TextMatrix(i, 4) = "" Then
                            vColumna = "Calle"
                            vVerifica = True
                        ElseIf Grid2.TextMatrix(i, 5) = "" Then
                            vColumna = "Exterior"
                            vVerifica = True
                        ElseIf Grid2.TextMatrix(i, 7) = "" Then
                            vColumna = "Colonia"
                            vVerifica = True
                            '                        ElseIf Grid2.TextMatrix(I, 8) = "" Then
                            '                            vColumna = "Ciudad o Población"
                            '                            vVerifica = True
                        ElseIf Grid2.TextMatrix(i, 9) = "" Then
                            vColumna = "Codigo Postal"
                            vVerifica = True
                        ElseIf Grid2.TextMatrix(i, 10) = "" Then
                            vColumna = "Delegacion o Municipio"
                            vVerifica = True
                        ElseIf Grid2.TextMatrix(i, 11) = "" Then
                            vColumna = "Estado"
                            vVerifica = True
                        ElseIf Grid2.TextMatrix(i, 12) = "" Then
                            vColumna = "País"
                            vVerifica = True
                        End If
                        
                        'If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 2) = "" Or Grid2.TextMatrix(i, 4) = "" Or Grid2.TextMatrix(i, 5) = "" Or Grid2.TextMatrix(i, 7) = "" Or Grid2.TextMatrix(i, 9) = "" Or Grid2.TextMatrix(i, 10) = "" Or Grid2.TextMatrix(i, 11) = "" Or Grid2.TextMatrix(i, 12) = "" Then
                        If vVerifica Then

                            'If MsgBox("La Fila " & i & " del cliente facturado no ha sido llenada adecuadamente, desea llenar los campos faltantes", vbInformation + vbYesNo, "Aviso") = vbYes Then
                            If MsgBox("La columna " & vColumna & " de la fila " & i & " del cliente facturado no ha sido llenada adecuadamente." & Chr(10) & Chr(10) & "¿ Desea llenar el campo faltante ? ", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                                SSTab1.Tab = 1

                                Exit Sub

                            Else
                                EliminafilasF (i)

                                Dim m2 As Integer

                                For m2 = 1 To Grid2.Rows - 1

                                    If Grid2.TextMatrix(m2, 0) <> cNuevaFila Then
                                        Grid2.TextMatrix(m2, 0) = m2
                                    End If

                                Next

                                LastRow = Grid2.Rows - 1
                                LastCol = 1
                                Grid2.col = LastCol
                                Grid2.ROW = LastRow
                                Grid2.RowSel = LastRow
                                Grid2.ColSel = LastCol
                                
                                MsgBox "Vuelve a guardar los datos", vbInformation, "Catalogo de Clientes"
                                
                                Exit Sub

                            End If
                        End If
                    End If

                Next i
                    
                'Comando para actualizar un registro en la tabla TClientes
                
                Set mi_comando = New ADODB.Command
                    
                Query = "Execute Actualizar37 "
                Query = Query & "" & Text1.Text & ","
                Query = Query & "'" & Text2.Text & "',"
                Query = Query & "'" & Text3.Text & "',"
                Query = Query & "'" & Text4.Text & "',"
                Query = Query & "'" & Text5.Text & "',"
                Query = Query & "'" & Text6.Text & "',"
                Query = Query & "'" & Text7.Text & "',"
                Query = Query & "'" & Text8.Text & "',"
                Query = Query & "'" & Text9.Text & "',"
                Query = Query & "'" & Text10.Text & "',"
                Query = Query & "'" & Text11.Text & "',"
                Query = Query & "'" & Text12.Text & "',"
                Query = Query & "" & Text13.Text & ","
                Query = Query & "'" & Date & " " & Time & "',"
                Query = Query & "'Contabilidad',"
                Query = Query & "'" & Text15.Text & "',"
                Query = Query & "'" & Text16.Text & "'"
                    
                registro = 0
                Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                    
                '***********************************************************************************************
                'Entra al procedimiento
                
                llenaGrid4
                Grid4.Rows = Grid4.Rows
                    
                'Ciclo para actualizar registros
                
                For i = 1 To Grid2.Rows - 1

                    If Grid4.Rows > i Then
                        If Grid4.TextMatrix(i, 0) <> cNuevaFila Then
                            If Grid2.TextMatrix(i, 1) <> "" Then
                            
                                If Grid2.TextMatrix(i, 2) = "" Then
                                    Grid2.TextMatrix(i, 2) = "."
                                End If
                                
                                If Grid2.TextMatrix(i, 3) = "" Then
                                    Grid2.TextMatrix(i, 3) = "."
                                End If
                                
                                If Grid2.TextMatrix(i, 4) = "" Then
                                    Grid2.TextMatrix(i, 4) = "."
                                End If
                                
                                If Grid2.TextMatrix(i, 5) = "" Then
                                    Grid2.TextMatrix(i, 5) = "."
                                End If
                                
                                If Grid2.TextMatrix(i, 6) = "" Then
                                    Grid2.TextMatrix(i, 6) = "."
                                End If
                                
                                If Grid2.TextMatrix(i, 7) = "" Then
                                    Grid2.TextMatrix(i, 7) = "."
                                End If
                                
                                If Grid2.TextMatrix(i, 8) = "" Then
                                    Grid2.TextMatrix(i, 8) = "."
                                End If
                                
                                If Grid2.TextMatrix(i, 9) = "" Then
                                    Grid2.TextMatrix(i, 9) = 0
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
                            
                                'Comando para actualizar un registroen la tabla TClientesFac
                            
                                Query = "Execute Actualizar38 "
                                Query = Query & "" & Text1.Text & ","
                                Query = Query & "" & i & ","
                                Query = Query & "'" & Grid4.TextMatrix(i, 1) & "',"
                                Query = Query & "'" & Grid4.TextMatrix(i, 2) & "',"
                                Query = Query & "'" & Grid4.TextMatrix(i, 3) & "',"
                                Query = Query & "'" & Grid4.TextMatrix(i, 4) & "',"
                                Query = Query & "'" & Grid4.TextMatrix(i, 5) & "',"
                                Query = Query & "'" & Grid4.TextMatrix(i, 6) & "',"
                                Query = Query & "'" & Grid4.TextMatrix(i, 7) & "',"
                                Query = Query & "'" & Grid4.TextMatrix(i, 8) & "',"
                                Query = Query & "'" & Grid4.TextMatrix(i, 9) & "',"
                                Query = Query & "'" & Grid4.TextMatrix(i, 10) & "',"
                                Query = Query & "'" & Grid4.TextMatrix(i, 11) & "',"
                                Query = Query & "'" & Grid4.TextMatrix(i, 12) & "',"
                                Query = Query & "'" & Grid2.TextMatrix(i, 1) & "',"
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
                                Query = Query & "'" & Trim(oUsuario.Usuario) & "'"
                            
                                registro = 0
                                Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                            
                            End If
                        End If

                    Else

                        'Comando para insertar un registro
                        
                        If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                            If Grid2.TextMatrix(i, 1) <> "" Then
                            
                                If Grid2.TextMatrix(i, 2) = "" Then
                                    Grid2.TextMatrix(i, 2) = "."
                                End If
                                
                                If Grid2.TextMatrix(i, 3) = "" Then
                                    Grid2.TextMatrix(i, 3) = "."
                                End If
                                
                                If Grid2.TextMatrix(i, 4) = "" Then
                                    Grid2.TextMatrix(i, 4) = "."
                                End If
                                
                                If Grid2.TextMatrix(i, 5) = "" Then
                                    Grid2.TextMatrix(i, 5) = "."
                                End If
                                
                                If Grid2.TextMatrix(i, 6) = "" Then
                                    Grid2.TextMatrix(i, 6) = "."
                                End If
                                
                                If Grid2.TextMatrix(i, 7) = "" Then
                                    Grid2.TextMatrix(i, 7) = "."
                                End If
                                
                                If Grid2.TextMatrix(i, 8) = "" Then
                                    Grid2.TextMatrix(i, 8) = "."
                                End If
                                
                                If Grid2.TextMatrix(i, 9) = "" Then
                                    Grid2.TextMatrix(i, 9) = 0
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
                             
                                'Comando para insertar un registro en la tabla TClientesFac
                            
                                Query = "Execute Agregar28 "
                                Query = Query & "" & Text1.Text & ","
                                Query = Query & "" & i & ","
                                Query = Query & "'" & Grid2.TextMatrix(i, 1) & "',"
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
                                Query = Query & "'" & Trim(oUsuario.Usuario) & "'"
                                
                                registro = 0
                                Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                            
                            End If
                        End If
                    End If

                Next i
                    
                '***********************************************************************************************
                'Entra al procedimiento
                
                llenaGridS2
                GridS2.Rows = GridS2.Rows
                    
                'Ciclo para actualizar registros
                
                For i = 1 To GridS1.Rows - 1

                    If GridS2.Rows > i Then
                        If GridS2.TextMatrix(i, 0) <> cNuevaFila Then
                            If GridS1.TextMatrix(i, 1) <> "" Then
                                'Comando para actualizar un registro en la tabla TClientesSuc
                                
                                Query = "Execute Actualizar39 "
                                Query = Query & "" & Text1.Text & ","
                                Query = Query & "" & GridS2.TextMatrix(i, 0) & ","
                                Query = Query & "'" & GridS2.TextMatrix(i, 1) & "',"
                                Query = Query & "'" & GridS1.TextMatrix(i, 1) & "',"
                                Query = Query & "'" & GridS1.TextMatrix(i, 2) & "',"
                                Query = Query & "'" & GridS1.TextMatrix(i, 3) & "',"
                                Query = Query & "'" & GridS1.TextMatrix(i, 4) & "',"
                                Query = Query & "'" & GridS1.TextMatrix(i, 5) & "',"
                                Query = Query & "'" & GridS1.TextMatrix(i, 6) & "',"
                                Query = Query & "'" & GridS1.TextMatrix(i, 7) & "',"
                                Query = Query & "'" & GridS1.TextMatrix(i, 8) & "',"
                                Query = Query & "'" & GridS1.TextMatrix(i, 9) & "',"
                                Query = Query & "'" & GridS1.TextMatrix(i, 10) & "'"
                                
                                registro = 0
                                Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                                
                            End If
                        End If

                    Else

                        'Comando para insertar un registro en la tabla TClientesSuc
                        
                        If GridS1.TextMatrix(i, 0) <> cNuevaFila Then
                            If GridS1.TextMatrix(i, 1) <> "" Then
                                
                                Query = "Execute Agregar29 "
                                Query = Query & "" & Text1.Text & ","
                                Query = Query & "" & GridS1.TextMatrix(i, 0) & ","
                                Query = Query & "'" & GridS1.TextMatrix(i, 1) & "',"
                                Query = Query & "'" & GridS1.TextMatrix(i, 2) & "',"
                                Query = Query & "'" & GridS1.TextMatrix(i, 3) & "',"
                                Query = Query & "'" & GridS1.TextMatrix(i, 4) & "',"
                                Query = Query & "'" & GridS1.TextMatrix(i, 5) & "',"
                                Query = Query & "'" & GridS1.TextMatrix(i, 6) & "',"
                                Query = Query & "'" & GridS1.TextMatrix(i, 7) & "',"
                                Query = Query & "'" & GridS1.TextMatrix(i, 8) & "',"
                                Query = Query & "'" & GridS1.TextMatrix(i, 9) & "',"
                                Query = Query & "'" & GridS1.TextMatrix(i, 10) & "'"
                                
                                registro = 0
                                Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                                
                            End If
                        End If
                    End If

                Next i
            
                '***********************************************************************************************
                
                If registro > 0 Then
                    MsgBox "El registro se ha actualizado", vbInformation + vbOKOnly
                    cmdModificar.Caption = "&Modificar"
                    cmdModificar.Picture = Picture2.Picture
                    cmdModificar.ToolTipText = "Modificar un Registro"
                End If
            End If
        End If
        
        'Cambiar las propiedades de los controles
        
        Text2.Text = ""
        Text3.Text = ""
        Text4.Text = ""
        Text5.Text = ""
        Text6.Text = 0
        Text7.Text = ""
        Text8.Text = ""
        Text9.Text = ""
        Text10.Text = ""
        Text11.Text = ""
        Text12.Text = ""
        Text13.Text = ""
        Text15.Text = ""
        Text16.Text = 0
        Grid2.Clear
        GridS1.Clear
        
        'Consulta para traer a los clientes de la bd existentes
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta164 " & Text1.Text, mi_conexion, mi_recordset, False, False)
        
        'Entra a los procedimientos
        
        CabeceraGrid
        CabeceraGridS
        llenadatos
        
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        CargaGrid2
        CargaGridS
        
        'Cambiar las propiedades de los controles
        
        InhabilitaControles
        Grid2.Enabled = False
        GridS1.Enabled = False
        cmdAgregar.Caption = "&Agregar"
        cmdModificar.Caption = "&Modificar"
        cmdAgregar.Enabled = True
        cmdBusquedaClientes.Enabled = True
        cmdModificar.Enabled = True
        cmdGuardar.Enabled = False
        cmdInforme.Enabled = True
        cmdCerrar.Enabled = True
        cmdControles(0).Enabled = True
        cmdControles(1).Enabled = True
        cmdControles(2).Enabled = True
        cmdControles(3).Enabled = True
    Else

        Dim fechareactiva As String

        fechareactiva = mi_recordset("FBaja").value
        
        MsgBox "El cliente fue dado de BAJA por el siguiete motivo:" & vbCrLf & vbCrLf & mi_recordset("Observaciones").value, vbInformation + vbOKOnly
          
        mi_recordset.Close
        Set mi_recordset = Nothing
    
        If MsgBox("¿Desea reactivar el Cliente?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
            Query = "Execute Actualizar40 "
            Query = Query & "" & Text1.Text & ","
            Query = Query & "'01/01/1999',"
            Query = Query & "'" & fechareactiva & "',"
            Query = Query & "'" & Date & " " & Time & "',"
            Query = Query & "'.'"
             
            Set mi_comando = New ADODB.Command
            registro = 0
            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
            
            cmdGuardar_Click
        End If
    End If

End Sub

Public Sub Eliminafilas(ByVal i As Integer)

    Dim m   As Integer

    Dim rst As ADODB.Recordset
    
    'Procedimiento para eliminar filas de la seccion Sucursales
    
    'Consulta para saber si existe el registro a eliminar
    
    Set rst = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta165 " & Text1 & "," & GridS1.TextMatrix(i, 0), mi_conexion, rst, False, False)
    
    Set Label60.DataSource = rst
    Label60.DataField = "NoSucursal"
    Label60 = Label60
    
    rst.Close
    Set rst = Nothing
    
    'Si el registroexiste borrarlo de la bd
    
    If Label60 <> "" Then
        'Procedimiento de borrado
        
        On Error Resume Next
        
        Query = "Execute Eliminar15 "
        Query = Query & "" & Text1 & ","
        Query = Query & "" & GridS1.TextMatrix(i, 0) & ""
        
        Set mi_comando = New ADODB.Command
        registro = 0
        Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
        
        'Remover de la tabla
        
        GridS1.RemoveItem GridS1.TextMatrix(i, 0)
    
        'Consulta para traer todas las sucursales existentes
        
        Set rst = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta166 " & Text1, mi_conexion, rst, False, False)
        
        Set Label61.DataSource = rst
        Label61.DataField = "NoSucursal"
        Label61 = Label61
            
        m = 1
        
        'si hay registros
        
        While Not rst.EOF

            'Actualiza de nuevo los datos de la Tabla TPedXMod
            
            Set mi_comando = New ADODB.Command
            
            Query = "Execute Actualizar41 "
            Query = Query & "'" & Text1.Text & "',"
            Query = Query & "" & Label61 & ","
            Query = Query & "" & m & ""
            
            registro = 0
            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
    
            m = m + 1
            rst.MoveNext

        Wend
        
        rst.Close
        Set rst = Nothing
    Else
        'no hay datos, nada mas elimina el registro de la tabla
        
        GridS1.RemoveItem GridS1.TextMatrix(i, 0)
    End If
    
End Sub

Public Sub EliminafilasF(ByVal i As Integer)

    Dim m   As Integer

    Dim rst As ADODB.Recordset
    
    'Procedimiento para eliminar filas de la seccion Razones sociales

    'Consulta para saber si existe el registro a eliminar
    
    Set rst = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta786 " & Text1 & "," & Grid2.TextMatrix(i, 0), mi_conexion, rst, False, False)
    
    Set Label67.DataSource = rst
    Label67.DataField = "NoRazonSocial"
    Label67 = Label67
    
    rst.Close
    Set rst = Nothing
    
    'Si el registroexiste borrarlo de la bd
    
    If Label67 <> "" Then
        'Procedimiento de borrado
        
        On Error Resume Next
    
        Query = "Execute Eliminar16 "
        Query = Query & "" & Text1 & ","
        Query = Query & "" & Grid2.TextMatrix(i, 0) & ""
    
        Set mi_comando = New ADODB.Command
        registro = 0
        Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
        
        'Remover de la tabla
        
        Grid2.RemoveItem Grid2.TextMatrix(i, 0)
        
        'Consulta para traer las R. Sociales existentes
        
        Set rst = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta167 " & Text1, mi_conexion, rst, False, False)
    
        Set Label64.DataSource = rst
        Label64.DataField = "NoRazonSocial"
        Label64 = Label64
        
        m = 1
        
        'si hay registros
        
        While Not rst.EOF

            'Actualiza de nuevo los datos de la Tabla TPedXMod
            
            Set mi_comando = New ADODB.Command
        
            Query = "Execute Actualizar42 "
            Query = Query & "" & Text1.Text & ","
            Query = Query & "" & Label64 & ","
            Query = Query & "" & m & ""
        
            registro = 0
            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
        
            m = m + 1
            rst.MoveNext

        Wend
    
        rst.Close
        Set rst = Nothing
    Else
        'no hay datos, nada mas elimina el registro de la tabla
        
        Grid2.RemoveItem Grid2.TextMatrix(i, 0)
    End If

End Sub

Public Sub EliminafilasF1(ByVal i As Integer)
    Grid2.RemoveItem Grid2.TextMatrix(i, 0)
End Sub

Public Sub llenaGrid4()

    Dim i As Integer
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta168 " & Text1, mi_conexion, mi_recordset, False, False)

    Set Label27.DataSource = mi_recordset
    Label27.DataField = "RazSocial"
    Set Label28.DataSource = mi_recordset
    Label28.DataField = "RFC"
    Set Label29.DataSource = mi_recordset
    Label29.DataField = "Calle1"
    Set Label30.DataSource = mi_recordset
    Label30.DataField = "Interior1"
    Set Label31.DataSource = mi_recordset
    Label31.DataField = "Colonia1"
    Set Label32.DataSource = mi_recordset
    Label32.DataField = "CodigoPostal1"
    Set Label34.DataSource = mi_recordset
    Label34.DataField = "DelMpio1"
    Set Label35.DataSource = mi_recordset
    Label35.DataField = "Estado1"
    Set Label71.DataSource = mi_recordset
    Label71.DataField = "Exterior1"
    Set Label72.DataSource = mi_recordset
    Label72.DataField = "Localidad1"
    Set Label73.DataSource = mi_recordset
    Label73.DataField = "Pais1"
    Set Label75.DataSource = mi_recordset
    Label75.DataField = "CuentaContable"
    
    Grid4.Rows = mi_recordset.RecordCount + 1
    
    i = 1
        
    While Not mi_recordset.EOF

        Grid4.TextMatrix(i, 1) = Label27  'Razon Social
        Grid4.TextMatrix(i, 2) = Label28  'RFC
        Grid4.TextMatrix(i, 3) = Label75  'Cuenta Contable
        Grid4.TextMatrix(i, 4) = Label29  'Calle1
        Grid4.TextMatrix(i, 5) = Label71  'Exterior1
        Grid4.TextMatrix(i, 6) = Label30  'Interior1
        Grid4.TextMatrix(i, 7) = Label31  'Colonia1
        Grid4.TextMatrix(i, 8) = Label72  'Localidad1
        Grid4.TextMatrix(i, 9) = Label32  'CodigoPostal1
        Grid4.TextMatrix(i, 10) = Label34  'DelMpio1
        Grid4.TextMatrix(i, 11) = Label35  'Estado1
        Grid4.TextMatrix(i, 12) = Label73  'Pais1
            
        mi_recordset.MoveNext
        i = i + 1

    Wend
    
    mi_recordset.Close
    Set mi_recordset = Nothing
End Sub

Public Sub llenaGridS2()

    Dim i As Integer
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta169 " & Text1, mi_conexion, mi_recordset, False, False)

    Set Label49.DataSource = mi_recordset
    Label49.DataField = "NoSucursal"
    Set Label50.DataSource = mi_recordset
    Label50.DataField = "Sucursal"
    Set Label51.DataSource = mi_recordset
    Label51.DataField = "CalleS"
    Set Label52.DataSource = mi_recordset
    Label52.DataField = "InteriorS"
    Set Label53.DataSource = mi_recordset
    Label53.DataField = "ColoniaS"
    Set Label54.DataSource = mi_recordset
    Label54.DataField = "CodigoPS"
    Set Label55.DataSource = mi_recordset
    Label55.DataField = "DelMpioS"
    Set Label56.DataSource = mi_recordset
    Label56.DataField = "EstadoS"
    Set Label57.DataSource = mi_recordset
    Label57.DataField = "TelefonoS"
    Set Label58.DataSource = mi_recordset
    Label58.DataField = "FaxS"
    Set Label59.DataSource = mi_recordset
    Label59.DataField = "ContactoS"
    
    GridS2.Rows = mi_recordset.RecordCount + 1
    
    i = 1
        
    While Not mi_recordset.EOF

        GridS2.TextMatrix(i, 0) = Label49  'No Sucursal
        GridS2.TextMatrix(i, 1) = Label50  'Sucursal
        GridS2.TextMatrix(i, 2) = Label51  'CalleS
        GridS2.TextMatrix(i, 3) = Label52  'InteriorS
        GridS2.TextMatrix(i, 4) = Label53  'Colonias
        GridS2.TextMatrix(i, 5) = Label54  'CodigoPS
        GridS2.TextMatrix(i, 6) = Label55  'DelMpioS
        GridS2.TextMatrix(i, 7) = Label56  'EstadoS
        GridS2.TextMatrix(i, 8) = Label57  'TelefonoS
        GridS2.TextMatrix(i, 9) = Label58  'FaxS
        GridS2.TextMatrix(i, 10) = Label59  'ContactoS
            
        mi_recordset.MoveNext
        i = i + 1

    Wend

    mi_recordset.Close
    Set mi_recordset = Nothing
End Sub

Private Sub cmdModificar_Click()

    If SeCambio = 0 Then

        'Si el botón de Modificar no dice Cancelar
        
        If Left(cmdModificar.Caption, 10) = "&Modificar" Then
            'Cambiar el nombre del boton e imagen
            
            cmdModificar.Caption = "Cancelar"
            cmdModificar.Picture = Picture3.Picture
            cmdModificar.ToolTipText = "Cancelar"
            
            'Cambiar propiedades de los controles
            
            cmdAgregar.Enabled = False
            cmdBusquedaClientes.Enabled = False
            cmdInforme.Enabled = False
            cmdCerrar.Enabled = False
            cmdGuardar.Enabled = True
            cmdControles(0).Enabled = False
            cmdControles(1).Enabled = False
            cmdControles(2).Enabled = False
            cmdControles(3).Enabled = False
            HabilitaControles
            CboAgente.Locked = True
            Grid2.Enabled = True
            GridS1.Enabled = True
            Text2.SelLength = Len(Text2.Text)
            Text2.SetFocus
        
            'En otro caso si el botón de Modificar esta editable
        ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
            'Se cambia el nombre del boton e imagen
            
            cmdModificar.Caption = "&Modificar"
            cmdModificar.Picture = Picture2.Picture
            cmdModificar.ToolTipText = "Modificar un registro"
            
            'Cambiar propiedades de los controles
            
            InhabilitaControles
            Grid2.Enabled = False
            OcultarControles
            GridS1.Enabled = False
            OcultarControlesS
            cmdAgregar.Enabled = True
            cmdBusquedaClientes.Enabled = True
            cmdModificar.Enabled = True
            cmdInforme.Enabled = True
            cmdCerrar.Enabled = True
            cmdGuardar.Enabled = False
            cmdControles(0).Enabled = True
            cmdControles(1).Enabled = True
            cmdControles(2).Enabled = True
            cmdControles(3).Enabled = True
            Text2.Text = ""
            Text3.Text = ""
            Text4.Text = ""
            Text5.Text = ""
            Text6.Text = 0
            Text7.Text = ""
            Text8.Text = ""
            Text9.Text = ""
            Text10.Text = ""
            Text11.Text = ""
            Text12.Text = ""
            Text13.Text = ""
            Text15.Text = ""
            Text16.Text = 0
            CboAgente.Clear
            Grid2.Clear
            GridS1.Clear
            LlenaCboAgente
            CabeceraGrid
        
            'se vueve a realizar la consulta para buscar a algun cliente
            
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta170", mi_conexion, mi_recordset, False, False)
                
            'Entra a los procedimiento
            
            CabeceraGrid
            CabeceraGridS

            If mi_recordset.RecordCount > 0 Then
                llenadatos
                mi_recordset.Close
                Set mi_recordset = Nothing
                CargaGrid2
                CargaGridS
            End If
        End If

    Else
        SeCambio = 0
        Text1.Text = ClienteAnterior
    End If

End Sub

Private Sub cmdCerrar_Click()
    mi_conexion.Close
    Unload Me
End Sub

Public Sub LlenaCboAgente()

    'Procedimiento que llena el combo de los agentes
    With CboAgente
        .Clear
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta171", mi_conexion, mi_recordset, False, False)
        
        While Not mi_recordset.EOF

            Me.CboAgente.AddItem mi_recordset("NombreAgente").value
            mi_recordset.MoveNext

        Wend

        mi_recordset.Close
        Set mi_recordset = Nothing
    End With

End Sub

Private Sub CboAgente_Click()
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta172 '" & CboAgente.Text & "'", mi_conexion, mi_recordset, False, False)
        
    Set Label14.DataSource = mi_recordset
    Label14.DataField = "NumAgente"
    Text13.Text = Label14
    mi_recordset.Close
    Set mi_recordset = Nothing
End Sub

Private Sub CboAgente_Validate(Cancel As Boolean)
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta173 '" & CboAgente.Text & "'", mi_conexion, mi_recordset, False, False)
        
    Set Label14.DataSource = mi_recordset
    Label14.DataField = "NumAgente"
    Text13.Text = Label14
        
    mi_recordset.Close
    Set mi_recordset = Nothing
End Sub

Private Sub cmdControles_Click(Index As Integer)

    If SeCambio = 0 Then
        MoverRegistro (Index)

        If mi_recordset.RecordCount > 0 Then llenadatos
        mi_recordset.Close
        Set mi_recordset = Nothing
        CargaGrid2
        CargaGridS
    Else
        SeCambio = 0
        Text1.Text = ClienteAnterior
    End If

End Sub

Public Sub MoverRegistro(ByVal Button As Integer)

    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta174", mi_conexion, mi_recordset, False, False)

    CabeceraGrid
    CabeceraGridS
    
    mi_recordset.Find "NumCliente=" & Trim(Text1.Text) & ""

    If mi_recordset.RecordCount = 0 Then Exit Sub 'si es 0 sale del procedimiento
    
    Select Case Button

        Case 0: mi_recordset.MoveFirst

        Case 1: mi_recordset.MovePrevious: If mi_recordset.BOF Then mi_recordset.MoveFirst

        Case 2: mi_recordset.MoveNext: If mi_recordset.EOF Then mi_recordset.MoveLast

        Case 3: mi_recordset.MoveLast
    End Select

End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)

    Dim car As String * 1
    
    car = Chr(KeyAscii)

    Select Case KeyAscii

        Case 13 'Enter

            If Text3.Enabled Then
                Text3.SetFocus
            End If

        Case 39 'No admite Apostrofo
            KeyAscii = 0

        Case Else
            KeyAscii = Asc(Chr(KeyAscii)) 'Admite los demás caracteres
    End Select

End Sub

Private Sub Text2_GotFocus()

    With Text2
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub Text2_LostFocus()

    With Text2
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
        .Text = Trim(.Text)
    End With

End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)

    Dim car As String * 1
    
    car = Chr(KeyAscii)

    Select Case KeyAscii

        Case 13 'Enter

            If Text4.Enabled Then
                Text4.SetFocus
            End If

        Case 39 'No admite Apostrofo
            KeyAscii = 0

        Case Else
            KeyAscii = Asc(Chr(KeyAscii)) 'Admite los demás caracteres
    End Select

End Sub

Private Sub Text3_GotFocus()

    With Text3
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub Text3_LostFocus()

    With Text3
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
        .Text = Trim(.Text)
    End With

End Sub

Private Sub Text4_KeyPress(KeyAscii As Integer)

    Dim car As String * 1
    
    car = Chr(KeyAscii)

    Select Case KeyAscii

        Case 13 'Enter

            If Text5.Enabled Then
                Text5.SetFocus
            End If

        Case 39 'No admite Apostrofo
            KeyAscii = 0

        Case Else
            KeyAscii = Asc(Chr(KeyAscii)) 'Admite los demás caracteres
    End Select

End Sub

Private Sub Text4_GotFocus()

    With Text4
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub Text4_LostFocus()

    With Text4
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
        .Text = Trim(.Text)
    End With

End Sub

Private Sub Text4_Validate(Cancel As Boolean) 'Número Interior
    '    Grid2.TextMatrix(1, 6) = Text4.Text
    '    GridS1.TextMatrix(1, 3) = Text4.Text
End Sub

Private Sub Text5_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    Select Case KeyAscii

        Case 13 'Enter

            If Text6.Enabled Then
                Text6.SetFocus
            End If

        Case 39 'No admite Apostrofo
            KeyAscii = 0

        Case Else
            KeyAscii = Asc(Chr(KeyAscii)) 'Admite los demás caracteres
    End Select

End Sub

Private Sub Text5_GotFocus()

    With Text5
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub Text5_LostFocus()

    With Text5
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
        .Text = Trim(.Text)
    End With

End Sub

Private Sub Text5_Validate(Cancel As Boolean) 'Colonia
    '    Grid2.TextMatrix(1, 7) = Text5.Text
    '    GridS1.TextMatrix(1, 4) = Text5.Text
End Sub

Private Sub Text6_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    Select Case KeyAscii

        Case 13 'Enter

            If Text7.Enabled Then
                Text7.SetFocus
            End If

        Case 8, 48 To 57 'Solo admite Back Space, Números
            KeyAscii = Asc(Chr(KeyAscii))

        Case Else
            KeyAscii = 0
    End Select

End Sub

Private Sub Text6_GotFocus()

    With Text6
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub Text6_LostFocus()

    With Text6
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
        .Text = Trim(.Text)
    End With

End Sub

Private Sub Text6_Validate(Cancel As Boolean) 'Código Postal
    '    Grid2.TextMatrix(1, 9) = Text6.Text
    '    GridS1.TextMatrix(1, 5) = Text6.Text
End Sub

Private Sub Text7_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    Select Case KeyAscii

        Case 13 'Enter

            If Text8.Enabled Then
                Text8.SetFocus
            End If

        Case 39 'No admite Apostrofo
            KeyAscii = 0

        Case Else
            KeyAscii = Asc(Chr(KeyAscii)) 'Admite los demás caracteres
    End Select

End Sub

Private Sub Text7_GotFocus()

    With Text7
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub Text7_LostFocus()

    With Text7
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
        .Text = Trim(.Text)
    End With

End Sub

Private Sub Text7_Validate(Cancel As Boolean) 'Delegación ó Municipio
    '    Grid2.TextMatrix(1, 10) = Text7.Text
    '    GridS1.TextMatrix(1, 6) = Text7.Text
End Sub

Private Sub Text8_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    Select Case KeyAscii

        Case 13 'Enter

            If Text9.Enabled Then
                Text9.SetFocus
            End If

        Case 39 'No admite Apostrofo
            KeyAscii = 0

        Case Else
            KeyAscii = Asc(Chr(KeyAscii)) 'Admite los demás caracteres
    End Select

End Sub

Private Sub Text8_GotFocus()

    With Text8
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub Text8_LostFocus()

    With Text8
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
        .Text = Trim(.Text)
    End With

End Sub

Private Sub Text8_Validate(Cancel As Boolean) 'Estado
    '    Grid2.TextMatrix(1, 11) = Text8.Text
    '    GridS1.TextMatrix(1, 7) = Text8.Text
End Sub

Private Sub Text9_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    Select Case KeyAscii

        Case 13 'Enter

            If Text10.Enabled Then
                Text10.SetFocus
            End If

        Case 39 'No admite Apostrofo
            KeyAscii = 0

        Case Else
            KeyAscii = Asc(Chr(KeyAscii)) 'Admite los demás caracteres
    End Select

End Sub

Private Sub Text9_GotFocus()

    With Text9
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub Text9_LostFocus()

    With Text9
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
        .Text = Trim(.Text)
    End With

End Sub

Private Sub Text9_Validate(Cancel As Boolean)
    '    GridS1.TextMatrix(1, 8) = Text9.Text
End Sub

Private Sub Text10_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    Select Case KeyAscii

        Case 13 'Enter

            If Text11.Enabled Then
                Text11.SetFocus
            End If

        Case 39 'No admite Apostrofo
            KeyAscii = 0

        Case Else
            KeyAscii = Asc(Chr(KeyAscii)) 'Admite los demás caracteres
    End Select

End Sub

Private Sub Text10_GotFocus()

    With Text10
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub Text10_LostFocus()

    With Text10
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
        .Text = Trim(.Text)
    End With

End Sub

Private Sub Text11_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    Select Case KeyAscii

        Case 13 'Enter

            If Text12.Enabled Then
                Text12.SetFocus
            End If

        Case 39 'No admite Apostrofo
            KeyAscii = 0

        Case Else
            KeyAscii = Asc(Chr(KeyAscii)) 'Admite los demás caracteres
    End Select

End Sub

Private Sub Text11_GotFocus()

    With Text11
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub Text11_LostFocus()

    With Text11
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
        .Text = Trim(.Text)
    End With

End Sub

Private Sub Text12_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    Select Case KeyAscii

        Case 13 'Enter

            If Text16.Enabled Then
                Text16.SetFocus
            End If

        Case 39 'No admite Apostrofo
            KeyAscii = 0

        Case Else
            KeyAscii = Asc(Chr(KeyAscii)) 'Admite los demás caracteres
    End Select

End Sub

Private Sub Text12_GotFocus()

    With Text12
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub Text12_LostFocus()

    With Text12
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
        .Text = Trim(.Text)
    End With

End Sub

Private Sub Text15_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    Select Case KeyAscii

        Case 13 'Enter

            If Text2.Enabled Then
                Text2.SetFocus
            End If

        Case 39 'No admite Apostrofo
            KeyAscii = 0

        Case Else
            KeyAscii = Asc(Chr(KeyAscii)) 'Admite los demás caracteres
    End Select

End Sub

Private Sub Text15_GotFocus()

    With Text15
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub Text15_LostFocus()

    With Text15
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
        .Text = Trim(.Text)
    End With

End Sub

Private Sub Text16_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    Select Case KeyAscii

        Case 13 'Enter

            If Text15.Enabled Then
                Text15.SetFocus
            End If

        Case 8, 48 To 57 'Solo admite Back Space, Números
            KeyAscii = Asc(Chr(KeyAscii))

        Case Else
            KeyAscii = 0
    End Select

End Sub

Private Sub Text16_GotFocus()

    With Text16
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub Text16_LostFocus()

    With Text16
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
        .Text = Trim(.Text)
    End With

End Sub

Private Sub CboAgente_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cmdBusquedaClientes_Click()

    If SeCambio = 0 Then
        'Muestra la pantalla la lista de clientes existentes en la bd
        
        Dim fBCliente As BUSQUEDA_CLIENTES

        Set fBCliente = New BUSQUEDA_CLIENTES
        
        'llama la pantalla del busqueda avanzada
        
        NameConecction = 0
        Call fBCliente.Cargar(NameConecction)
        
        'Si se selecciono un cliente el valor debe ser diferente de cero
        
        If NameConecction = 0 Then
        
        Else
            'Si el usuario introdujo un numero
            
            If IsNumeric(NameConecction) Then
                'Consulta para saber si Existe el Cliente
                
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta175 " & NameConecction, mi_conexion, mi_recordset, False, False)
                
                'Si no esta el registro
                
                If mi_recordset.BOF Then
                    MsgBox "El cliente que busca no existe", vbCritical, "Error al realizar la busqueda"
                    mi_recordset.Close
                    SeCambio = 0
                Else
                    'si esta el registro, entra a los procedimiento
                    
                    CabeceraGrid
                    CabeceraGridS
                    llenadatos
                    mi_recordset.Close
                    CargaGrid2
                    CargaGridS
                    SeCambio = 0
                End If

            Else
                'el usuario no introdujo un valor numerico
                
                MsgBox "El número de cliente debe ser númerico", vbCritical, "Error al realizar la busqueda"
                SeCambio = 0
            End If
        End If
    
    ElseIf SeCambio = 1 Then
        
        If Text1.Text <> "" Then
            'Consulta para saber si Existe el Cliente
            
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta176 " & Text1.Text, mi_conexion, mi_recordset, False, False)
            
            'Si no esta el registro
            
            If mi_recordset.BOF Then
                MsgBox "El cliente que busca no existe", vbCritical, "Error al realizar la busqueda"
                mi_recordset.Close
                SeCambio = 0
                Text1.Text = ClienteAnterior
            Else
                'si esta el registro, entra a los procedimiento
                
                CabeceraGrid
                CabeceraGridS
                llenadatos
                mi_recordset.Close
                CargaGrid2
                CargaGridS
                SeCambio = 0
            End If

        Else
            Text1.Text = ClienteAnterior
            SeCambio = 0
        End If
    End If
    
End Sub

