VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form LstCierreProspectosVenta 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   9105
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9810
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   9105
   ScaleWidth      =   9810
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cmbMesFinal 
      Height          =   315
      Left            =   4530
      Style           =   2  'Dropdown List
      TabIndex        =   16
      Top             =   1740
      Width           =   1575
   End
   Begin VB.ComboBox cmbAnioFinal 
      Height          =   315
      Left            =   4500
      Style           =   2  'Dropdown List
      TabIndex        =   14
      Top             =   1020
      Width           =   1575
   End
   Begin VB.ComboBox cmbEstatus 
      Height          =   315
      Left            =   6240
      Style           =   2  'Dropdown List
      TabIndex        =   12
      Top             =   990
      Width           =   2265
   End
   Begin VB.ComboBox cmbMesInicial 
      Height          =   315
      Left            =   2790
      Style           =   2  'Dropdown List
      TabIndex        =   11
      Top             =   1740
      Width           =   1575
   End
   Begin VB.ComboBox cmbAnioInicial 
      Height          =   315
      Left            =   2790
      Style           =   2  'Dropdown List
      TabIndex        =   9
      Top             =   1020
      Width           =   1575
   End
   Begin VB.ListBox lstAgentes 
      Height          =   1635
      Left            =   180
      Style           =   1  'Checkbox
      TabIndex        =   7
      Top             =   960
      Width           =   2325
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Act. Regs"
      Height          =   735
      Index           =   0
      Left            =   2798
      MouseIcon       =   "LstCierreProspectosVenta.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "LstCierreProspectosVenta.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   8250
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Index           =   2
      Left            =   6218
      MouseIcon       =   "LstCierreProspectosVenta.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "LstCierreProspectosVenta.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   8250
      Width           =   795
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cerrar"
      Height          =   735
      Index           =   1
      Left            =   4748
      MouseIcon       =   "LstCierreProspectosVenta.frx":1FA8
      MousePointer    =   99  'Custom
      Picture         =   "LstCierreProspectosVenta.frx":22B2
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   8250
      Width           =   855
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   1680
      Top             =   8280
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   9810
      DesignHeight    =   9105
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "LstCierreProspectosVenta.frx":2F7C
      Height          =   5355
      Index           =   0
      Left            =   150
      TabIndex        =   3
      Top             =   2760
      Width           =   9525
      _ExtentX        =   16801
      _ExtentY        =   9446
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).DataField=   ""
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).DataField=   ""
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).DataField=   ""
      Columns(6).NumberFormat=   "Standard"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   7
      Splits(0)._UserFlags=   0
      Splits(0).RecordSelectorWidth=   688
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).DividerColor=   14933984
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=7"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
      Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(5)=   "Column(1).Width=2725"
      Splits(0)._ColumnProps(6)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(7)=   "Column(1)._WidthInPix=2646"
      Splits(0)._ColumnProps(8)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(9)=   "Column(2).Width=2725"
      Splits(0)._ColumnProps(10)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(11)=   "Column(2)._WidthInPix=2646"
      Splits(0)._ColumnProps(12)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(13)=   "Column(2)._FootDivider=0"
      Splits(0)._ColumnProps(14)=   "Column(3).Width=2725"
      Splits(0)._ColumnProps(15)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(16)=   "Column(3)._WidthInPix=2646"
      Splits(0)._ColumnProps(17)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(18)=   "Column(4).Width=2725"
      Splits(0)._ColumnProps(19)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(20)=   "Column(4)._WidthInPix=2646"
      Splits(0)._ColumnProps(21)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(22)=   "Column(5).Width=2725"
      Splits(0)._ColumnProps(23)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(24)=   "Column(5)._WidthInPix=2646"
      Splits(0)._ColumnProps(25)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(26)=   "Column(6).Width=2725"
      Splits(0)._ColumnProps(27)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(28)=   "Column(6)._WidthInPix=2646"
      Splits(0)._ColumnProps(29)=   "Column(6).Order=7"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   3
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      DefColWidth     =   0
      HeadLines       =   1
      FootLines       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      DeadAreaBackColor=   14737632
      RowDividerColor =   14933984
      RowSubDividerColor=   14933984
      DirectionAfterEnter=   1
      MaxRows         =   250000
      ViewColumnCaptionWidth=   0
      ViewColumnWidth =   0
      _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
      _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
      _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
      _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
      _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
      _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
      _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=35,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(14)  =   ":id=3,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(15)  =   ":id=3,.fontname=MS Sans Serif"
      _StyleDefs(16)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(17)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
      _StyleDefs(18)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(19)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
      _StyleDefs(20)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
      _StyleDefs(21)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
      _StyleDefs(22)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
      _StyleDefs(23)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=37,.valignment=0"
      _StyleDefs(24)  =   "Splits(0).Style:id=13,.parent=1"
      _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
      _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
      _StyleDefs(27)  =   "Splits(0).FooterStyle:id=15,.parent=3"
      _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
      _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
      _StyleDefs(30)  =   "Splits(0).EditorStyle:id=17,.parent=7"
      _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
      _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
      _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
      _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
      _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=46,.parent=13"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=43,.parent=14"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=44,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=45,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=32,.parent=13"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=94,.parent=13"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=91,.parent=14"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=92,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=93,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=90,.parent=13"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=87,.parent=14"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=88,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=89,.parent=17"
      _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=86,.parent=13"
      _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=83,.parent=14"
      _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=84,.parent=15"
      _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=85,.parent=17"
      _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=70,.parent=13"
      _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=67,.parent=14"
      _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=68,.parent=15"
      _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=69,.parent=17"
      _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=66,.parent=13"
      _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=63,.parent=14"
      _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=64,.parent=15"
      _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=65,.parent=17"
      _StyleDefs(64)  =   "Named:id=33:Normal"
      _StyleDefs(65)  =   ":id=33,.parent=0"
      _StyleDefs(66)  =   "Named:id=34:Heading"
      _StyleDefs(67)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(68)  =   ":id=34,.wraptext=-1"
      _StyleDefs(69)  =   "Named:id=35:Footing"
      _StyleDefs(70)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(71)  =   "Named:id=36:Selected"
      _StyleDefs(72)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(73)  =   "Named:id=37:Caption"
      _StyleDefs(74)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(75)  =   "Named:id=38:HighlightRow"
      _StyleDefs(76)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(77)  =   "Named:id=39:EvenRow"
      _StyleDefs(78)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(79)  =   "Named:id=40:OddRow"
      _StyleDefs(80)  =   ":id=40,.parent=33"
      _StyleDefs(81)  =   "Named:id=41:RecordSelector"
      _StyleDefs(82)  =   ":id=41,.parent=34"
      _StyleDefs(83)  =   "Named:id=42:FilterBar"
      _StyleDefs(84)  =   ":id=42,.parent=33"
   End
   Begin MSAdodcLib.Adodc Adodc 
      Height          =   330
      Index           =   0
      Left            =   2250
      Top             =   8400
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   1140
      OleObjectBlob   =   "LstCierreProspectosVenta.frx":2F93
      Top             =   8280
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Mes Final"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   4935
      TabIndex        =   17
      Top             =   1440
      Width           =   855
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Año Final"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   4845
      TabIndex        =   15
      Top             =   750
      Width           =   825
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Estatus"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   6930
      TabIndex        =   13
      Top             =   720
      Width           =   675
   End
   Begin VB.Label lblMeses 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Año Inicial"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   3075
      TabIndex        =   10
      Top             =   750
      Width           =   945
   End
   Begin VB.Label lblMes 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Mes Inicial"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   3150
      TabIndex        =   8
      Top             =   1440
      Width           =   945
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Agentes"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   975
      TabIndex        =   6
      Top             =   690
      Width           =   735
   End
   Begin VB.Label TitRegs 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Total de Registros:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   240
      Left            =   3150
      TabIndex        =   5
      Top             =   2280
      Width           =   5415
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Cierre de Prospectos de Venta"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   435
      Left            =   105
      TabIndex        =   4
      Top             =   150
      Width           =   9585
   End
End
Attribute VB_Name = "LstCierreProspectosVenta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : LstCierreProspectosVenta
' Desarrollador ------ : Ismael Sastré Trujillo.
' Fecha Creación ----- : 19/01/2012
' Fechas Actualización :
' Proposito ---------- : Cerrar los Prospectos de Venta seleccionados para evitar que sea modificada su información
'
'***************************************************************************************************************************
'
' Tablas y Stored Procedures utilizados:
'     Tablas            :
'     Vistas            :
'     Stored Procedures :
'
'**************************************************************************************************************************

Option Explicit

Dim usersesion              As New Procesos

Dim mi_conexion             As ADODB.Connection

Dim mi_recordset            As ADODB.Recordset

Dim Query                   As String

Dim mi_comando              As Command

Dim Error                   As Boolean

Dim registro                As Integer

Dim xQuery                  As String

Public vnAgenteID           As Integer

Public vsMesInicial         As String

Public vsMesFinal           As String

Public vsAnioInicial        As String

Public vsAnioFinal          As String

Public vnMesActual          As Integer

Public vsFechaOriginal      As String

Public vnEstatusSeguimiento As Integer

Public vsListaAgentes       As String

Dim vbFiltro                As Boolean

Dim vbAgentes               As Boolean

Dim vsFiltro                As String

Public xConta               As Integer

Dim XEmpresaId              As Integer

Const vTitRegs = "Total de registros: "

Private Sub cmbAnioInicial_Click()
    vsAnioInicial = Trim$(cmbAnioInicial.Text)
    Call GeneraFiltro
End Sub

Private Sub cmbAnioFinal_Click()
    vsAnioFinal = Trim$(cmbAnioFinal.Text)
    Call GeneraFiltro
End Sub

Private Sub cmbEstatus_Click()

    If Trim$(cmbEstatus.Text) = "" Then
        vnEstatusSeguimiento = 0
    Else
        vnEstatusSeguimiento = cmbEstatus.ItemData(cmbEstatus.ListIndex)
    End If

    Call GeneraFiltro
End Sub

Private Sub cmbMesInicial_Click()
    vsMesInicial = cmbMesInicial.ItemData(cmbMesInicial.ListIndex)

    If Len(Trim$(vsMesInicial)) < 2 Then vsMesInicial = "0" & vsMesInicial
    Call GeneraFiltro
End Sub

Private Sub cmbMesFinal_Click()
    vsMesFinal = cmbMesFinal.ItemData(cmbMesFinal.ListIndex)

    If Len(Trim$(vsMesFinal)) < 2 Then vsMesFinal = "0" & vsMesFinal
    Call GeneraFiltro
End Sub

Private Sub lstAgentes_ItemCheck(Item As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Call MarcaAgentes(Item)
    Call GeneraListaAgentes
    Call CargarInformacionInicial
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, TituloMensajeError
    Err.Clear
End Sub

Private Sub TDBGrid1_DataSourceChanged(Index As Integer)

    If Not Adodc(0).Recordset.EOF Then
        'Controles1 True 'Controles Principales
        TitRegs.Caption = vTitRegs & Adodc(0).Recordset.RecordCount
        SihayRegsBotones True
    Else
        'Controles1 False 'Controles Principales
        TitRegs.Caption = vTitRegs & "0"
        SihayRegsBotones False
    End If

End Sub

Private Sub TDBGrid1_DblClick(Index As Integer)

    If Not Adodc(0).Recordset.EOF Then
        'Boton_Click 1 'Cerrar
    End If

End Sub

Private Sub TDBGrid1_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)

    If KeyCode = 13 Then
        If Not Adodc(0).Recordset.EOF Then
            'Boton_Click 1 'Cerrar
        End If
    End If

End Sub

Private Sub Boton_Click(Index As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Select Case Index

        Case 0 'Refresh
            TituloMensajeError = "Actualizar Listado"
            RefreshListado

        Case 1 'Cerrar
            TituloMensajeError = "Cerrando Registro"
            AccionBoton Index

        Case 2 'Salir
            TituloMensajeError = "Cerrando ventana"
            Unload Me
    End Select

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, TituloMensajeError
    Err.Clear
End Sub

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    'Ajusta Me, 1024, 768
    Aplicar_skin Me

    'Establece la conexion con la base de datos

    Error = False
    Call usersesion.conecta(mi_conexion, Error)

    'Obtiene los datos del usuario para definir si es agente y/o gerente; si es gerente tendra privilegios adicionales

    ValoresIniciales 'Inicialización de variables
    ConfigGrid 'Configura las propiedades y columnas del grid
    'Controles1 False 'Controles Principales

    vbFiltro = False
    vbAgentes = False

    Call LlenaListaAgentes
    Call LlenaAnios
    Call LlenaMeses
    Call LlenaEstatusSeguimiento

    vbAgentes = True
    vbFiltro = True

    'Concatena los Ids de los agentes seleccionados en la lista de agentes (lstAgentes), esta lista la utilizan en la
    'subrutina "CargarInformacionInicial" para mostrar los prospectos de venta en el listado.

    Call GeneraListaAgentes

    'Muestra la informacion general de los prospectos de venta en el grid

    CargarInformacionInicial

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
End Sub

Private Sub Form_Resize()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    'Reajusta Me 'Vuelve a reajustar cada control de acuerdo a las propiedades de la pantalla

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Reajuste de Controles"
    Err.Clear
End Sub

Private Sub Form_Unload(Cancel As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    'Cierra la conexion con la base de datos y quita la referencia en la memoria

    If mi_conexion.State = 1 Then
        mi_conexion.Close
        Set mi_conexion = Nothing
    End If

    Set LstCierreProspectosVenta = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub ValoresIniciales()
    TituloMensajeError = ""
    XEmpresaId = 1
End Sub

Private Sub ConfigGrid()
    'Dim vTotalColumnsSplit0 As Integer

    With TDBGrid1(0) 'Configuración para todos los grids que se encuentren en este formulario
        .AllowAddNew = False
        .AllowArrows = True
        .AllowDelete = False
        .AllowUpdate = False
        .AllowColMove = False
        .AllowColSelect = False
        .AllowRowSelect = False
        .AllowRowSizing = False
        .BackColor = &HFFFFFF
        .BorderStyle = dbgFixedSingle
        .DataView = dbgNormalView
        .DeadAreaBackColor = &HDAC5AD
        .DirectionAfterEnter = dbgMoveNone
        .EditBackColor = &HC0FFFF
        .EditForeColor = &H0&
        .FooterBackColor = &HDAC5AD
        .FooterForeColor = &H0&
        .ForeColor = &H0&
        .HeadBackColor = &HDAC5AD
        .HeadForeColor = &H0&
        .HeadLines = 1
        .InactiveBackColor = &HE0E0E0
        .InactiveForeColor = &H0&
        .InsertMode = True
        .MultiSelect = dbgMultiSelectNone
        .SelectedBackColor = &HDAC5AD
        .SelectedForeColor = &H0&
        .TabAcrossSplits = False
        .TabAction = dbgGridNavigation
        .TabStop = True
        .SelectedStyle.BackColor = &HC0FFFF
        .SelectedStyle.ForeColor = &H0&

        'Esta dos líneas sirven para cambiar el pautado en el grid

        .AlternatingRowStyle = False
        .EvenRowStyle.BackColor = &HFFC0C0 'Azul Claro
        .EvenRowStyle.ForeColor = &H0& 'Negro

        'Configura la linea horizontal que aparece para el registro activo

        .MarqueeStyle = dbgHighlightRow
        .HighlightRowStyle.BackColor = &HFFFFFF 'Blanco
        .HighlightRowStyle.ForeColor = &H0& 'Negro

        'Configura el tipo y color de la líneas horizontales de separacion de registros

        .RowDividerColor = &HDAC5AD 'azul fuerte
        .RowDividerStyle = dbgLightGrayLine

        'activa un split dinamico

        '.Splits(0).AllowSizing = True

        'Permite ampliar a 2 lineas por registro

        'TDBGrid1(xIndice).RowHeight = TDBGrid1(xIndice).RowHeight * 2
        .RowHeight = 0 'Pone a una sola línea por registro

    End With

    '**********************************************************************************************************

    'Configura los splits que se utilizaran en el grid

    'vTotalColumnsSplit0 = 7

    With TDBGrid1(0)
        'Crea el objeto Split

        '        Dim s As TrueOleDBGrid70.Split
        '        Set s = .Splits.Add(0)

        'Oculta todas las columnas

        '        Dim c As TrueOleDBGrid70.Column
        '        Dim Cols As TrueOleDBGrid70.Columns
        '        Set Cols = .Columns

        '        For Each c In Cols
        '            c.Visible = False
        '        Next c

        'split 0
        '        For xConta = 0 To vTotalColumnsSplit0 - 1
        '            Cols(xConta).Visible = True
        '        Next

        'Configura el split 0, inmoviliza las columnas y no permite su redimension

        '        .Splits(0).SizeMode = dbgNumberOfColumns

        'split 0
        '.Splits(0).Size = vTotalColumnsSplit0 + 1

        '        .Splits(0).AllowSizing = False

        'Establece que columnas no serán visibles en el split secundario

        'Set Cols = .Splits(1).Columns

        '        For xConta = 0 To vTotalColumnsSplit0 - 1
        '            Cols(xConta).Visible = False
        '        Next

        'Configura el icono de seleccion de registros

        .RecordSelectors = True
        .RecordSelectorStyle.BackColor = &HDAC5AD 'rojo
        .RecordSelectorStyle.ForeColor = &HFF& 'negro
        .RecordSelectorWidth = 300
        '.RecordSelectors = False

    End With

    '**********************************************************************************************************

    With TDBGrid1(0)

        For xConta = 0 To .Columns.count - 1 'No permite que el usuario cambie la anchura de la columnas
            .Columns(xConta).AllowSizing = False
        Next

    End With

    '------------------------------------------------------------------------------------------------------
    'columnas del Split 0

    With TDBGrid1(0).Columns(0)
        .Caption = "Cons": .HeadAlignment = dbgCenter
        .DataField = "Consecutivo": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 500: .NumberFormat = ""
    End With

    With TDBGrid1(0).Columns(1)
        .Caption = "Agente": .HeadAlignment = dbgCenter
        .DataField = "Agente": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1350: .NumberFormat = ""
    End With

    With TDBGrid1(0).Columns(2)
        .Caption = "Mes": .HeadAlignment = dbgCenter
        .DataField = "MesLetra": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1000: .NumberFormat = ""
    End With

    With TDBGrid1(0).Columns(3)
        .Caption = "Año": .HeadAlignment = dbgCenter
        .DataField = "Anio": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 450: .NumberFormat = ""
    End With

    With TDBGrid1(0).Columns(4)
        .Caption = "Cliente": .HeadAlignment = dbgCenter
        .DataField = "Cliente": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 3000: .NumberFormat = ""
    End With

    With TDBGrid1(0).Columns(5)
        .Caption = "Monto Aprox": .HeadAlignment = dbgCenter
        .DataField = "Monto": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1200: .NumberFormat = "Currency"
    End With

    With TDBGrid1(0).Columns(6)
        .Caption = "Estatus": .HeadAlignment = dbgCenter
        .DataField = "EstatusSeguimiento": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1200: .NumberFormat = ""
    End With

    '    With TDBGrid1(0).Columns(7)
    '        .Caption = "Contacto": .HeadAlignment = dbgCenter
    '        .DataField = "Contacto": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
    '        .Width = 2000: .NumberFormat = ""
    '    End With
    '
    '    With TDBGrid1(0).Columns(8)
    '        .Caption = "Telefono": .HeadAlignment = dbgCenter
    '        .DataField = "Telefono": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
    '        .Width = 1700: .NumberFormat = ""
    '    End With

    '**********************************************************************************************************

End Sub

Private Sub ConfigLineaVerticalGrid(pIndice As Integer)
    'Establece el color de la linea vertical de seleccion del grid

    If Adodc(pIndice).Recordset.RecordCount > 1 Then
        TDBGrid1(pIndice).HighlightRowStyle.BackColor = &H80FF80 'Verde
        TDBGrid1(pIndice).HighlightRowStyle.ForeColor = &H0& 'Negro
    Else
        TDBGrid1(pIndice).HighlightRowStyle.BackColor = &HFFFFFF 'Blanco
        TDBGrid1(pIndice).HighlightRowStyle.ForeColor = &H0& 'Negro
    End If

End Sub

Private Sub CargarInformacionInicial()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    XEmpresaId = 1

    'Obtiene los regs. para el listado

    With Adodc(0)
        .ConnectionString = Cad_Conexion_DB
        .RecordSource = "Execute ListadoSinCerrarProspectosVenta '" & Trim$(vsListaAgentes) & "'"
        Set TDBGrid1(0).DataSource = Adodc(0)
        Adodc(0).Refresh

        If Not .Recordset.EOF Then
            'ConfigLineaVerticalGrid 0
            SihayRegsBotones True
        Else
            SihayRegsBotones False
        End If

    End With

    Call GeneraFiltro

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Informacion Inicial"
    Err.Clear
End Sub

Private Sub SihayRegsBotones(pvalor As Boolean)

    If pvalor Then
        Boton(0).Enabled = True 'Refresh
        Boton(1).Enabled = True 'Cerrar
        Boton(2).Enabled = True 'Salir
    Else
        Boton(0).Enabled = True 'Refresh
        Boton(1).Enabled = False 'Cerrar
        Boton(2).Enabled = True 'Salir
    End If

End Sub

''**********************************************************************************************************************
''**********************************************************************************************************************
''**********************************************************************************************************************

Private Sub AccionBoton(pvalor As Integer)

    Dim Resp    As Integer

    Dim vsQuery As String

    Dim vsFecha As String

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    vsFechaOriginal = vsAnioInicial & vsMesInicial & "01"

    Select Case pvalor

        Case 1 'Cerrar
            Resp = MsgBox("¿Estás seguro de cerrar los prospectos de venta mostrados en la lista?", Box_Pregunta, "Cierre de prospectos de venta")

            If Resp = vbYes Then
                Adodc(0).Recordset.MoveFirst
                
                Do While Not Adodc(0).Recordset.EOF
                    xQuery = "Execute ActualizarCierreProspectoVenta "
                    xQuery = xQuery & "" & Adodc(0).Recordset.Fields("ProspectoVentaId") & ","
                    xQuery = xQuery & "" & oUsuario.UsuarioId & ""
    
                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
                    
                    Adodc(0).Recordset.MoveNext
                Loop
                
                If registro > 0 Then
                    MsgBox "Han sido cerrados los prospectos de venta", Box_Informacion
                End If
            End If

    End Select

    RefreshListado

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, ""
    Err.Clear
End Sub

Public Sub RefreshListado()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Adodc(0).Refresh
    CargarInformacionInicial

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Actualizacion Listado"
    Err.Clear
End Sub

Private Sub LlenaListaAgentes()
    Query = "Exec ListadoAgentes"

    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta(Query, mi_conexion, mi_recordset, False, False)

    lstAgentes.Enabled = IIf(Not mi_recordset.EOF, True, False)
    
    lstAgentes.Clear
    lstAgentes.AddItem "TODOS"
    lstAgentes.ItemData(lstAgentes.NewIndex) = 0

    Do While Not mi_recordset.EOF
        lstAgentes.AddItem mi_recordset("NombreAgente").value
        lstAgentes.ItemData(lstAgentes.NewIndex) = mi_recordset.Fields("AgenteID")

        If mi_recordset.Fields("AgenteId") = vnAgenteID Then lstAgentes.Selected(lstAgentes.ListCount - 1) = True
        mi_recordset.MoveNext
    Loop

End Sub

Private Sub LlenaAnios()
    Query = "Exec ListadoAniosSinCerrarProspectosVenta"

    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta(Query, mi_conexion, mi_recordset, False, False)

    If Not (mi_recordset.EOF And mi_recordset.BOF) Then
        vnMesActual = mi_recordset.Fields("MesActual")
    End If

    Do While Not mi_recordset.EOF
        cmbAnioInicial.AddItem mi_recordset("Anio").value
        cmbAnioFinal.AddItem mi_recordset("Anio").value

        mi_recordset.MoveNext
    Loop

    If cmbAnioInicial.ListCount > 0 Then
        cmbAnioInicial.ListIndex = 0
        cmbAnioFinal.ListIndex = 0
    End If

End Sub

Private Sub LlenaMeses()

    Dim vnCont As Integer

    For vnCont = 1 To 12

        Select Case vnCont

            Case 1
                cmbMesInicial.AddItem "Enero"
                cmbMesFinal.AddItem "Enero"

            Case 2
                cmbMesInicial.AddItem "Febrero"
                cmbMesFinal.AddItem "Febrero"

            Case 3
                cmbMesInicial.AddItem "Marzo"
                cmbMesFinal.AddItem "Marzo"

            Case 4
                cmbMesInicial.AddItem "Abril"
                cmbMesFinal.AddItem "Abril"

            Case 5
                cmbMesInicial.AddItem "Mayo"
                cmbMesFinal.AddItem "Mayo"

            Case 6
                cmbMesInicial.AddItem "Junio"
                cmbMesFinal.AddItem "Junio"

            Case 7
                cmbMesInicial.AddItem "Julio"
                cmbMesFinal.AddItem "Julio"

            Case 8
                cmbMesInicial.AddItem "Agosto"
                cmbMesFinal.AddItem "Agosto"

            Case 9
                cmbMesInicial.AddItem "Septiembre"
                cmbMesFinal.AddItem "Septiembre"

            Case 10
                cmbMesInicial.AddItem "Octubre"
                cmbMesFinal.AddItem "Octubre"

            Case 11
                cmbMesInicial.AddItem "Noviembre"
                cmbMesFinal.AddItem "Noviembre"

            Case 12
                cmbMesInicial.AddItem "Diciembre"
                cmbMesFinal.AddItem "Diciembre"
        End Select

        cmbMesInicial.ItemData(cmbMesInicial.NewIndex) = vnCont
        cmbMesFinal.ItemData(cmbMesFinal.NewIndex) = vnCont
    Next vnCont

    cmbMesInicial.ListIndex = 0 'Muestra en el combo Enero
    cmbMesFinal.ListIndex = 11  'Muestra en el combo Diciembre
End Sub

Private Sub LlenaEstatusSeguimiento()
    Query = "Exec ListadoEstatusSeguimiento " & XEmpresaId

    Call usersesion.Consulta(Query, mi_conexion, mi_recordset, False)

    cmbEstatus.Clear

    cmbEstatus.AddItem ("TODOS")
    cmbEstatus.ItemData(cmbEstatus.NewIndex) = 0

    If mi_recordset.EOF And mi_recordset.BOF Then
        MsgBox "No existen estatus de seguimiento.", vbOKOnly + vbExclamation

        Exit Sub

    End If

    Do While Not mi_recordset.EOF
        cmbEstatus.AddItem (mi_recordset.Fields("Descripcion"))
        cmbEstatus.ItemData(cmbEstatus.NewIndex) = mi_recordset.Fields("EstatusSeguimientoID")

        mi_recordset.MoveNext
    Loop

    cmbEstatus.ListIndex = 0 'Muestra en el combo "TODOS"
End Sub

Private Sub GeneraListaAgentes()

    Dim vCont As Integer

    vsListaAgentes = ""

    For vCont = 1 To lstAgentes.ListCount - 1

        If lstAgentes.Selected(vCont) Then vsListaAgentes = vsListaAgentes & lstAgentes.ItemData(vCont) & ","
    Next vCont

    If Trim$(vsListaAgentes) <> "" Then
        vsListaAgentes = Trim$(vsListaAgentes)
        vsListaAgentes = Left$(vsListaAgentes, Len(vsListaAgentes) - 1)
    Else
        vsListaAgentes = "-1"
    End If

End Sub

Private Sub GeneraFiltro()

    If Trim(vsAnioInicial) = "" Or Trim(vsMesInicial) = "" Or Trim(vsAnioFinal) = "" Or Trim(vsMesFinal) = "" Then Exit Sub

    vsFiltro = ""

    vsFiltro = vsFiltro & "Anio >= " & Val(vsAnioInicial) & " AND Anio <= " & Val(vsAnioFinal) & " AND Mes >= " & Val(vsMesInicial) & " AND Mes <= " & Val(vsMesFinal)

    If Trim$(cmbEstatus.Text) <> "TODOS" And Trim$(cmbEstatus.Text) <> "" Then
        vsFiltro = vsFiltro & " AND EstatusSeguimientoID = " & cmbEstatus.ItemData(cmbEstatus.ListIndex)
    End If

    If vbFiltro Then
        Adodc(0).Recordset.Filter = vsFiltro
        TDBGrid1_DataSourceChanged (0)
    Else

        Exit Sub

    End If

    If Adodc(0).Recordset.RecordCount > 0 Then
        SihayRegsBotones True
    Else
        SihayRegsBotones False
    End If

End Sub

Private Sub MarcaAgentes(pnElemento As Integer)

    Dim vnCont   As Integer

    Dim vbActivo As Boolean

    If vbAgentes Then
        If pnElemento = 0 Then
            vbActivo = lstAgentes.Selected(0)

            For vnCont = 1 To lstAgentes.ListCount - 1
                lstAgentes.Selected(vnCont) = vbActivo
            Next vnCont

        Else
            vbActivo = True

            For vnCont = 1 To lstAgentes.ListCount - 1

                If Not (lstAgentes.Selected(vnCont)) Then
                    vbActivo = False

                    Exit For

                End If

            Next vnCont

            lstAgentes.Selected(0) = vbActivo
        End If
    End If

End Sub

