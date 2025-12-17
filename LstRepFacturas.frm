VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form LstRepFacturas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Impresión de facturas"
   ClientHeight    =   8280
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   14310
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   8280
   ScaleWidth      =   14310
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   5
      Left            =   4200
      TabIndex        =   29
      Top             =   180
      Width           =   2400
   End
   Begin VB.OptionButton Option1 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Modificadas"
      Height          =   375
      Index           =   4
      Left            =   2520
      Style           =   1  'Graphical
      TabIndex        =   28
      Top             =   1080
      Width           =   1215
   End
   Begin VB.OptionButton Option1 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Canceladas"
      Height          =   375
      Index           =   3
      Left            =   4920
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   1080
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.OptionButton Option1 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Impresas"
      Height          =   375
      Index           =   2
      Left            =   3720
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   1080
      Width           =   1215
   End
   Begin VB.OptionButton Option1 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Capturadas"
      Height          =   375
      Index           =   1
      Left            =   1320
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   1080
      Width           =   1215
   End
   Begin VB.OptionButton Option1 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Todas"
      Height          =   375
      Index           =   0
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   1080
      Width           =   1215
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Filtrar por fechas"
      Height          =   915
      Index           =   7
      Left            =   3060
      MouseIcon       =   "LstRepFacturas.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "LstRepFacturas.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Filtrar"
      Top             =   60
      Width           =   975
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   2
      Left            =   4200
      TabIndex        =   2
      Top             =   660
      Width           =   2400
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   1
      Left            =   9360
      TabIndex        =   1
      Top             =   180
      Width           =   2400
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   0
      Left            =   6780
      TabIndex        =   0
      Top             =   180
      Width           =   2400
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   4
      Left            =   9360
      TabIndex        =   4
      Top             =   660
      Width           =   2400
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   3
      Left            =   6780
      TabIndex        =   3
      Top             =   660
      Width           =   2400
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Act. Regs"
      Height          =   735
      Index           =   5
      Left            =   2138
      MouseIcon       =   "LstRepFacturas.frx":0A74
      MousePointer    =   99  'Custom
      Picture         =   "LstRepFacturas.frx":0D7E
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   7380
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Cancelar"
      Height          =   735
      Index           =   4
      Left            =   105
      MouseIcon       =   "LstRepFacturas.frx":1A48
      MousePointer    =   99  'Custom
      Picture         =   "LstRepFacturas.frx":1D52
      Style           =   1  'Graphical
      TabIndex        =   16
      ToolTipText     =   "Cancelar Factura"
      Top             =   7380
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      Height          =   735
      Index           =   6
      Left            =   8393
      MouseIcon       =   "LstRepFacturas.frx":2A1C
      MousePointer    =   99  'Custom
      Picture         =   "LstRepFacturas.frx":2D26
      Style           =   1  'Graphical
      TabIndex        =   19
      ToolTipText     =   "Cerrar la ventana"
      Top             =   7380
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Factura 2"
      Height          =   735
      Index           =   3
      Left            =   11318
      MouseIcon       =   "LstRepFacturas.frx":39F0
      MousePointer    =   99  'Custom
      Picture         =   "LstRepFacturas.frx":3CFA
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   7380
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Factura "
      Height          =   735
      Index           =   2
      Left            =   9878
      MouseIcon       =   "LstRepFacturas.frx":49C4
      MousePointer    =   99  'Custom
      Picture         =   "LstRepFacturas.frx":4CCE
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   7380
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Factura Borrador"
      Height          =   735
      Index           =   1
      Left            =   6413
      MouseIcon       =   "LstRepFacturas.frx":5998
      MousePointer    =   99  'Custom
      Picture         =   "LstRepFacturas.frx":5CA2
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   7380
      Width           =   1400
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Emitir Factura Electrónica"
      Height          =   735
      Index           =   0
      Left            =   3593
      MouseIcon       =   "LstRepFacturas.frx":696C
      MousePointer    =   99  'Custom
      Picture         =   "LstRepFacturas.frx":6C76
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   7380
      Width           =   2200
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   1080
      OleObjectBlob   =   "LstRepFacturas.frx":7940
      Top             =   7260
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "LstRepFacturas.frx":7B74
      Height          =   5715
      Index           =   0
      Left            =   120
      TabIndex        =   12
      Top             =   1440
      Width           =   14055
      _ExtentX        =   24791
      _ExtentY        =   10081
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
      Columns(1).NumberFormat=   "Standard"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).DataField=   ""
      Columns(2).NumberFormat=   "Standard"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).DataField=   ""
      Columns(3).NumberFormat=   "Standard"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).DataField=   ""
      Columns(4).NumberFormat=   "Standard"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).DataField=   ""
      Columns(5).NumberFormat=   "Standard"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).DataField=   ""
      Columns(6).NumberFormat=   "Standard"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).DataField=   ""
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).DataField=   ""
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).DataField=   ""
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).DataField=   ""
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).DataField=   ""
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).DataField=   ""
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).DataField=   ""
      Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(14)._VlistStyle=   0
      Columns(14)._MaxComboItems=   5
      Columns(14).DataField=   ""
      Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(15)._VlistStyle=   0
      Columns(15)._MaxComboItems=   5
      Columns(15).DataField=   ""
      Columns(15)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(16)._VlistStyle=   0
      Columns(16)._MaxComboItems=   5
      Columns(16).DataField=   ""
      Columns(16)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(17)._VlistStyle=   0
      Columns(17)._MaxComboItems=   5
      Columns(17).DataField=   ""
      Columns(17)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(18)._VlistStyle=   0
      Columns(18)._MaxComboItems=   5
      Columns(18).DataField=   ""
      Columns(18)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(19)._VlistStyle=   0
      Columns(19)._MaxComboItems=   5
      Columns(19).DataField=   ""
      Columns(19)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(20)._VlistStyle=   0
      Columns(20)._MaxComboItems=   5
      Columns(20).DataField=   ""
      Columns(20)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(21)._VlistStyle=   0
      Columns(21)._MaxComboItems=   5
      Columns(21).DataField=   ""
      Columns(21)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(22)._VlistStyle=   0
      Columns(22)._MaxComboItems=   5
      Columns(22).DataField=   ""
      Columns(22)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(23)._VlistStyle=   0
      Columns(23)._MaxComboItems=   5
      Columns(23).DataField=   ""
      Columns(23)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(24)._VlistStyle=   0
      Columns(24)._MaxComboItems=   5
      Columns(24).DataField=   ""
      Columns(24)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(25)._VlistStyle=   0
      Columns(25)._MaxComboItems=   5
      Columns(25).DataField=   ""
      Columns(25)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   26
      Splits(0)._UserFlags=   0
      Splits(0).RecordSelectorWidth=   688
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).DividerColor=   14933984
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=26"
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
      Splits(0)._ColumnProps(13)=   "Column(3).Width=2725"
      Splits(0)._ColumnProps(14)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(15)=   "Column(3)._WidthInPix=2646"
      Splits(0)._ColumnProps(16)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(17)=   "Column(4).Width=2725"
      Splits(0)._ColumnProps(18)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(19)=   "Column(4)._WidthInPix=2646"
      Splits(0)._ColumnProps(20)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(21)=   "Column(5).Width=2725"
      Splits(0)._ColumnProps(22)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(23)=   "Column(5)._WidthInPix=2646"
      Splits(0)._ColumnProps(24)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(25)=   "Column(6).Width=2725"
      Splits(0)._ColumnProps(26)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(27)=   "Column(6)._WidthInPix=2646"
      Splits(0)._ColumnProps(28)=   "Column(6).Order=7"
      Splits(0)._ColumnProps(29)=   "Column(7).Width=2725"
      Splits(0)._ColumnProps(30)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(31)=   "Column(7)._WidthInPix=2646"
      Splits(0)._ColumnProps(32)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(33)=   "Column(8).Width=2725"
      Splits(0)._ColumnProps(34)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(35)=   "Column(8)._WidthInPix=2646"
      Splits(0)._ColumnProps(36)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(37)=   "Column(9).Width=2725"
      Splits(0)._ColumnProps(38)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(39)=   "Column(9)._WidthInPix=2646"
      Splits(0)._ColumnProps(40)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(41)=   "Column(10).Width=2725"
      Splits(0)._ColumnProps(42)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(43)=   "Column(10)._WidthInPix=2646"
      Splits(0)._ColumnProps(44)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(45)=   "Column(11).Width=2725"
      Splits(0)._ColumnProps(46)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(47)=   "Column(11)._WidthInPix=2646"
      Splits(0)._ColumnProps(48)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(49)=   "Column(12).Width=2725"
      Splits(0)._ColumnProps(50)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(51)=   "Column(12)._WidthInPix=2646"
      Splits(0)._ColumnProps(52)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(53)=   "Column(13).Width=2725"
      Splits(0)._ColumnProps(54)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(55)=   "Column(13)._WidthInPix=2646"
      Splits(0)._ColumnProps(56)=   "Column(13).Order=14"
      Splits(0)._ColumnProps(57)=   "Column(14).Width=2725"
      Splits(0)._ColumnProps(58)=   "Column(14).DividerColor=0"
      Splits(0)._ColumnProps(59)=   "Column(14)._WidthInPix=2646"
      Splits(0)._ColumnProps(60)=   "Column(14).Order=15"
      Splits(0)._ColumnProps(61)=   "Column(15).Width=2725"
      Splits(0)._ColumnProps(62)=   "Column(15).DividerColor=0"
      Splits(0)._ColumnProps(63)=   "Column(15)._WidthInPix=2646"
      Splits(0)._ColumnProps(64)=   "Column(15).Order=16"
      Splits(0)._ColumnProps(65)=   "Column(16).Width=2725"
      Splits(0)._ColumnProps(66)=   "Column(16).DividerColor=0"
      Splits(0)._ColumnProps(67)=   "Column(16)._WidthInPix=2646"
      Splits(0)._ColumnProps(68)=   "Column(16).Order=17"
      Splits(0)._ColumnProps(69)=   "Column(17).Width=2725"
      Splits(0)._ColumnProps(70)=   "Column(17).DividerColor=0"
      Splits(0)._ColumnProps(71)=   "Column(17)._WidthInPix=2646"
      Splits(0)._ColumnProps(72)=   "Column(17).Order=18"
      Splits(0)._ColumnProps(73)=   "Column(18).Width=2725"
      Splits(0)._ColumnProps(74)=   "Column(18).DividerColor=0"
      Splits(0)._ColumnProps(75)=   "Column(18)._WidthInPix=2646"
      Splits(0)._ColumnProps(76)=   "Column(18).Order=19"
      Splits(0)._ColumnProps(77)=   "Column(19).Width=2725"
      Splits(0)._ColumnProps(78)=   "Column(19).DividerColor=0"
      Splits(0)._ColumnProps(79)=   "Column(19)._WidthInPix=2646"
      Splits(0)._ColumnProps(80)=   "Column(19).Order=20"
      Splits(0)._ColumnProps(81)=   "Column(20).Width=2725"
      Splits(0)._ColumnProps(82)=   "Column(20).DividerColor=0"
      Splits(0)._ColumnProps(83)=   "Column(20)._WidthInPix=2646"
      Splits(0)._ColumnProps(84)=   "Column(20).Order=21"
      Splits(0)._ColumnProps(85)=   "Column(21).Width=2725"
      Splits(0)._ColumnProps(86)=   "Column(21).DividerColor=0"
      Splits(0)._ColumnProps(87)=   "Column(21)._WidthInPix=2646"
      Splits(0)._ColumnProps(88)=   "Column(21).Order=22"
      Splits(0)._ColumnProps(89)=   "Column(22).Width=2725"
      Splits(0)._ColumnProps(90)=   "Column(22).DividerColor=0"
      Splits(0)._ColumnProps(91)=   "Column(22)._WidthInPix=2646"
      Splits(0)._ColumnProps(92)=   "Column(22).Order=23"
      Splits(0)._ColumnProps(93)=   "Column(23).Width=2725"
      Splits(0)._ColumnProps(94)=   "Column(23).DividerColor=0"
      Splits(0)._ColumnProps(95)=   "Column(23)._WidthInPix=2646"
      Splits(0)._ColumnProps(96)=   "Column(23).Order=24"
      Splits(0)._ColumnProps(97)=   "Column(24).Width=2725"
      Splits(0)._ColumnProps(98)=   "Column(24).DividerColor=0"
      Splits(0)._ColumnProps(99)=   "Column(24)._WidthInPix=2646"
      Splits(0)._ColumnProps(100)=   "Column(24).Order=25"
      Splits(0)._ColumnProps(101)=   "Column(25).Width=2725"
      Splits(0)._ColumnProps(102)=   "Column(25).DividerColor=0"
      Splits(0)._ColumnProps(103)=   "Column(25)._WidthInPix=2646"
      Splits(0)._ColumnProps(104)=   "Column(25).Order=26"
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
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=70,.parent=13"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=67,.parent=14"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=68,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=69,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=66,.parent=13"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=63,.parent=14"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=64,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=65,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=62,.parent=13"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=59,.parent=14"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=60,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=61,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=58,.parent=13"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=55,.parent=14"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=56,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=57,.parent=17"
      _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=54,.parent=13"
      _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=51,.parent=14"
      _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=52,.parent=15"
      _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=53,.parent=17"
      _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=50,.parent=13"
      _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=47,.parent=14"
      _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=48,.parent=15"
      _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=49,.parent=17"
      _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=46,.parent=13"
      _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=43,.parent=14"
      _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=44,.parent=15"
      _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=45,.parent=17"
      _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=28,.parent=13"
      _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=25,.parent=14"
      _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=26,.parent=15"
      _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=27,.parent=17"
      _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=32,.parent=13"
      _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=29,.parent=14"
      _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=30,.parent=15"
      _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=31,.parent=17"
      _StyleDefs(72)  =   "Splits(0).Columns(9).Style:id=74,.parent=13"
      _StyleDefs(73)  =   "Splits(0).Columns(9).HeadingStyle:id=71,.parent=14"
      _StyleDefs(74)  =   "Splits(0).Columns(9).FooterStyle:id=72,.parent=15"
      _StyleDefs(75)  =   "Splits(0).Columns(9).EditorStyle:id=73,.parent=17"
      _StyleDefs(76)  =   "Splits(0).Columns(10).Style:id=78,.parent=13"
      _StyleDefs(77)  =   "Splits(0).Columns(10).HeadingStyle:id=75,.parent=14"
      _StyleDefs(78)  =   "Splits(0).Columns(10).FooterStyle:id=76,.parent=15"
      _StyleDefs(79)  =   "Splits(0).Columns(10).EditorStyle:id=77,.parent=17"
      _StyleDefs(80)  =   "Splits(0).Columns(11).Style:id=82,.parent=13"
      _StyleDefs(81)  =   "Splits(0).Columns(11).HeadingStyle:id=79,.parent=14"
      _StyleDefs(82)  =   "Splits(0).Columns(11).FooterStyle:id=80,.parent=15"
      _StyleDefs(83)  =   "Splits(0).Columns(11).EditorStyle:id=81,.parent=17"
      _StyleDefs(84)  =   "Splits(0).Columns(12).Style:id=86,.parent=13"
      _StyleDefs(85)  =   "Splits(0).Columns(12).HeadingStyle:id=83,.parent=14"
      _StyleDefs(86)  =   "Splits(0).Columns(12).FooterStyle:id=84,.parent=15"
      _StyleDefs(87)  =   "Splits(0).Columns(12).EditorStyle:id=85,.parent=17"
      _StyleDefs(88)  =   "Splits(0).Columns(13).Style:id=90,.parent=13"
      _StyleDefs(89)  =   "Splits(0).Columns(13).HeadingStyle:id=87,.parent=14"
      _StyleDefs(90)  =   "Splits(0).Columns(13).FooterStyle:id=88,.parent=15"
      _StyleDefs(91)  =   "Splits(0).Columns(13).EditorStyle:id=89,.parent=17"
      _StyleDefs(92)  =   "Splits(0).Columns(14).Style:id=94,.parent=13"
      _StyleDefs(93)  =   "Splits(0).Columns(14).HeadingStyle:id=91,.parent=14"
      _StyleDefs(94)  =   "Splits(0).Columns(14).FooterStyle:id=92,.parent=15"
      _StyleDefs(95)  =   "Splits(0).Columns(14).EditorStyle:id=93,.parent=17"
      _StyleDefs(96)  =   "Splits(0).Columns(15).Style:id=98,.parent=13"
      _StyleDefs(97)  =   "Splits(0).Columns(15).HeadingStyle:id=95,.parent=14"
      _StyleDefs(98)  =   "Splits(0).Columns(15).FooterStyle:id=96,.parent=15"
      _StyleDefs(99)  =   "Splits(0).Columns(15).EditorStyle:id=97,.parent=17"
      _StyleDefs(100) =   "Splits(0).Columns(16).Style:id=102,.parent=13"
      _StyleDefs(101) =   "Splits(0).Columns(16).HeadingStyle:id=99,.parent=14"
      _StyleDefs(102) =   "Splits(0).Columns(16).FooterStyle:id=100,.parent=15"
      _StyleDefs(103) =   "Splits(0).Columns(16).EditorStyle:id=101,.parent=17"
      _StyleDefs(104) =   "Splits(0).Columns(17).Style:id=106,.parent=13"
      _StyleDefs(105) =   "Splits(0).Columns(17).HeadingStyle:id=103,.parent=14"
      _StyleDefs(106) =   "Splits(0).Columns(17).FooterStyle:id=104,.parent=15"
      _StyleDefs(107) =   "Splits(0).Columns(17).EditorStyle:id=105,.parent=17"
      _StyleDefs(108) =   "Splits(0).Columns(18).Style:id=110,.parent=13"
      _StyleDefs(109) =   "Splits(0).Columns(18).HeadingStyle:id=107,.parent=14"
      _StyleDefs(110) =   "Splits(0).Columns(18).FooterStyle:id=108,.parent=15"
      _StyleDefs(111) =   "Splits(0).Columns(18).EditorStyle:id=109,.parent=17"
      _StyleDefs(112) =   "Splits(0).Columns(19).Style:id=114,.parent=13"
      _StyleDefs(113) =   "Splits(0).Columns(19).HeadingStyle:id=111,.parent=14"
      _StyleDefs(114) =   "Splits(0).Columns(19).FooterStyle:id=112,.parent=15"
      _StyleDefs(115) =   "Splits(0).Columns(19).EditorStyle:id=113,.parent=17"
      _StyleDefs(116) =   "Splits(0).Columns(20).Style:id=118,.parent=13"
      _StyleDefs(117) =   "Splits(0).Columns(20).HeadingStyle:id=115,.parent=14"
      _StyleDefs(118) =   "Splits(0).Columns(20).FooterStyle:id=116,.parent=15"
      _StyleDefs(119) =   "Splits(0).Columns(20).EditorStyle:id=117,.parent=17"
      _StyleDefs(120) =   "Splits(0).Columns(21).Style:id=122,.parent=13"
      _StyleDefs(121) =   "Splits(0).Columns(21).HeadingStyle:id=119,.parent=14"
      _StyleDefs(122) =   "Splits(0).Columns(21).FooterStyle:id=120,.parent=15"
      _StyleDefs(123) =   "Splits(0).Columns(21).EditorStyle:id=121,.parent=17"
      _StyleDefs(124) =   "Splits(0).Columns(22).Style:id=126,.parent=13"
      _StyleDefs(125) =   "Splits(0).Columns(22).HeadingStyle:id=123,.parent=14"
      _StyleDefs(126) =   "Splits(0).Columns(22).FooterStyle:id=124,.parent=15"
      _StyleDefs(127) =   "Splits(0).Columns(22).EditorStyle:id=125,.parent=17"
      _StyleDefs(128) =   "Splits(0).Columns(23).Style:id=130,.parent=13"
      _StyleDefs(129) =   "Splits(0).Columns(23).HeadingStyle:id=127,.parent=14"
      _StyleDefs(130) =   "Splits(0).Columns(23).FooterStyle:id=128,.parent=15"
      _StyleDefs(131) =   "Splits(0).Columns(23).EditorStyle:id=129,.parent=17"
      _StyleDefs(132) =   "Splits(0).Columns(24).Style:id=134,.parent=13"
      _StyleDefs(133) =   "Splits(0).Columns(24).HeadingStyle:id=131,.parent=14"
      _StyleDefs(134) =   "Splits(0).Columns(24).FooterStyle:id=132,.parent=15"
      _StyleDefs(135) =   "Splits(0).Columns(24).EditorStyle:id=133,.parent=17"
      _StyleDefs(136) =   "Splits(0).Columns(25).Style:id=138,.parent=13"
      _StyleDefs(137) =   "Splits(0).Columns(25).HeadingStyle:id=135,.parent=14"
      _StyleDefs(138) =   "Splits(0).Columns(25).FooterStyle:id=136,.parent=15"
      _StyleDefs(139) =   "Splits(0).Columns(25).EditorStyle:id=137,.parent=17"
      _StyleDefs(140) =   "Named:id=33:Normal"
      _StyleDefs(141) =   ":id=33,.parent=0"
      _StyleDefs(142) =   "Named:id=34:Heading"
      _StyleDefs(143) =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(144) =   ":id=34,.wraptext=-1"
      _StyleDefs(145) =   "Named:id=35:Footing"
      _StyleDefs(146) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(147) =   "Named:id=36:Selected"
      _StyleDefs(148) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(149) =   "Named:id=37:Caption"
      _StyleDefs(150) =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(151) =   "Named:id=38:HighlightRow"
      _StyleDefs(152) =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(153) =   "Named:id=39:EvenRow"
      _StyleDefs(154) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(155) =   "Named:id=40:OddRow"
      _StyleDefs(156) =   ":id=40,.parent=33"
      _StyleDefs(157) =   "Named:id=41:RecordSelector"
      _StyleDefs(158) =   ":id=41,.parent=34"
      _StyleDefs(159) =   "Named:id=42:FilterBar"
      _StyleDefs(160) =   ":id=42,.parent=33"
   End
   Begin MSAdodcLib.Adodc Adodc 
      Height          =   330
      Index           =   0
      Left            =   660
      Top             =   7620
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
   Begin MSComCtl2.DTPicker DTPicker1 
      CausesValidation=   0   'False
      Height          =   375
      Index           =   1
      Left            =   1320
      TabIndex        =   6
      Top             =   540
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      _Version        =   393216
      Format          =   176422913
      CurrentDate     =   40199
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      CausesValidation=   0   'False
      Height          =   375
      Index           =   0
      Left            =   1320
      TabIndex        =   5
      Top             =   120
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      _Version        =   393216
      CalendarBackColor=   16777215
      Format          =   176422913
      CurrentDate     =   40199
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Folio Auxiliar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   4260
      TabIndex        =   30
      Top             =   0
      Width           =   2295
   End
   Begin VB.Label TitRegs 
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
      Left            =   6900
      TabIndex        =   27
      Top             =   1140
      Width           =   4215
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "No. Factura Liga"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   4260
      TabIndex        =   26
      Top             =   480
      Width           =   2295
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "No. Pedido"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   9420
      TabIndex        =   25
      Top             =   0
      Width           =   2295
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "No. Factura"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   6840
      TabIndex        =   24
      Top             =   0
      Width           =   2295
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Razón Social"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   9420
      TabIndex        =   23
      Top             =   480
      Width           =   2295
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   6840
      TabIndex        =   22
      Top             =   480
      Width           =   2295
   End
   Begin VB.Label TituloTipoDocto 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha Inicial"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   60
      TabIndex        =   21
      Top             =   120
      Width           =   1335
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha Final"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   60
      TabIndex        =   20
      Top             =   540
      Width           =   1335
   End
End
Attribute VB_Name = "LstRepFacturas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : LstRepFacturas
' Desarrollador ------ : Ismael Sastré Trujillo
' Fecha Creación ----- : 15/10/2010
' Fechas Actualización :
' Proposito ---------- : Muestra un listado de la facturación tanto de documentos tradicionales como de digitales (CFD).
'
' NOTA --------------- : Para que el sistema solo facture CFD´s tendrá que cambiar el valor del campo "Valor" a cero "0",
'                        en el registro "ConfiguracionId = 1" de la tabla "Configuraciones".
'
'***************************************************************************************************************************
'
' Tablas y Stored Procedures utilizados en el listado de facturación:
'     Tablas            : TFacturas, TClientes, TClientesFac, TImpuestos, TConfiguraciones
'     Vistas            : vLstFacturas
'     Stored Procedures : ListadoRepFacturas, BuscarConfiguracion, VerificaExistenciaFacturaCFD
'
'**************************************************************************************************************************

Option Explicit

Dim usersesion          As New Procesos

Dim mi_conexion         As ADODB.Connection

Dim mi_recordset        As ADODB.Recordset

Dim Query               As String

Dim mi_comando          As Command

Dim Error               As Boolean

Dim registro            As Integer

Dim xConta              As Integer

Dim XEmpresaId          As Integer

Dim vValorConfiguracion As Variant

Const vTitRegs = "Total de registros: "

Private Sub Option1_Click(Index As Integer)
    LimpiarFiltro False
    CargarInformacionInicial DTPicker1(0).value, DTPicker1(1).value, Index, "S"
End Sub

Private Sub TDBGrid1_DataSourceChanged(Index As Integer)

    Select Case Index

        Case 0

            If Not Adodc(0).Recordset.EOF Then
                Controles1 True 'Controles Principales
                TitRegs.Caption = vTitRegs & Adodc(0).Recordset.RecordCount
                SihayRegsBotones True
            Else
                Controles1 False 'Controles Principales
                TitRegs.Caption = vTitRegs & "0"
                SihayRegsBotones False
            End If

    End Select

End Sub

Private Sub TDBGrid1_DblClick(Index As Integer)

    If Index = 0 Then 'Grid Listado
        If Not Adodc(0).Recordset.EOF Then
            If Adodc(0).Recordset.Fields("TipoFactura") = "CFD" Then
                Boton_Click 0 'Genera factura electrónica
            End If
        End If
    End If

End Sub

Private Sub TDBGrid1_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)

    If Index = 0 Then 'Grid Listado
        If KeyCode = 13 Then
            If Not Adodc(0).Recordset.EOF Then
                If Adodc(0).Recordset.Fields("TipoFactura") = "CFD" Then
                    Boton_Click 0 'Genera factura electrónica
                End If
            End If
        End If
    End If

End Sub

Private Sub TDBGrid1_RowColChange(Index As Integer, _
                                  LastRow As Variant, _
                                  ByVal LastCol As Integer)

    If Index = 0 Then 'Grid Listado
        If Not Adodc(0).Recordset.EOF Then
            Boton(0).Enabled = IIf(Adodc(0).Recordset.Fields("TipoFactura") = "CFD", True, False)
            Boton(1).Enabled = IIf(Adodc(0).Recordset.Fields("TipoFactura") = "CFD", True, False)
        
            Boton(2).Enabled = IIf(Adodc(0).Recordset.Fields("TipoFactura") = "CFD", False, True)
            Boton(3).Enabled = IIf(Adodc(0).Recordset.Fields("TipoFactura") = "CFD", False, True)
        End If
    End If

End Sub

Private Sub T1_Change(Index As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Dim xCadena As String

    xCadena = ""

    If Len(T1(0).Text) > 0 Then 'No Factura
        xCadena = xCadena & "NoDocumento LIKE '" & Trim(T1(0).Text) & "*' AND "
    End If

    If Len(T1(1).Text) > 0 Then 'No Pedido
        xCadena = xCadena & "NoPedido LIKE '*" & Trim(T1(1).Text) & "*' AND "
    End If

    If Len(T1(2).Text) > 0 Then 'No Factura Liga
        xCadena = xCadena & "NoFacturaLiga LIKE '" & Trim(T1(2).Text) & "*' AND "
    End If

    If Len(T1(3).Text) > 0 Then 'Cliente
        xCadena = xCadena & "NomCliente LIKE '*" & Trim(T1(3).Text) & "*' AND "
    End If

    If Len(T1(4).Text) > 0 Then 'Razón Social
        xCadena = xCadena & "RazSocial LIKE '*" & Trim(T1(4).Text) & "*' AND "
    End If

    If Len(T1(5).Text) > 0 Then 'Factura Auxiliar
        xCadena = xCadena & "FacturaIdAuxiliar LIKE '" & Trim(T1(5).Text) & "*' AND "
    End If

    If Len(xCadena) > 0 Then
        xCadena = Left(xCadena, Len(xCadena) - 5)
        Adodc(0).Recordset.Filter = xCadena
        TitRegs.Caption = vTitRegs & Adodc(0).Recordset.RecordCount

        If Adodc(0).Recordset.RecordCount > 0 Then
            SihayRegsBotones True
        Else
            SihayRegsBotones False
        End If

    Else
        Adodc(0).Recordset.Filter = ""
        RefreshListado 5
        T1_GotFocus (Index)
    End If

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Filtrado de registros"
    Err.Clear
    Adodc(0).Recordset.Filter = adFilterNone
End Sub

Private Sub Boton_Click(Index As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Select Case Index

        Case 0 '
            TituloMensajeError = "Emitir Factura Electrónica"

            If Index = 0 Then 'Emitir Factura Electrónica
                AccionBoton Index
            End If

        Case 1 '
            TituloMensajeError = "Factura Borrador"

            If Index = 1 Then 'Factura Borrador
                AccionBoton Index
            End If

        Case 2 'Factura Access
            TituloMensajeError = "Factura Access"

            If Index = 2 Then
                AccionBoton Index
            End If

        Case 3 'Factura2 Access
            TituloMensajeError = "Factura2 Access"

            If Index = 3 Then
                AccionBoton Index
            End If

            '        Case 4 'Cancelar
            '            TituloMensajeError = "Cancelar Registro"
            '
            '            If Index = 4 Then 'Cancelar
            '                AccionBoton Index
            '            End If
        Case 5 'Refresh
            TituloMensajeError = "Actualizar Lista de Facturación"

            RefreshListado Index
            
        Case 7 'Filtrado
            TituloMensajeError = "Filtrar Lista de Facturación"

            FiltrarFechas Index
            
        Case 6 'Salir
            TituloMensajeError = "Cerrando ventana"
            Unload Me
    End Select

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, TituloMensajeError
    Err.Clear
End Sub

Private Sub T1_GotFocus(Index As Integer)

    With T1(Index)
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub T1_LostFocus(Index As Integer)

    With T1(Index)
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
        .Text = Trim(.Text)
    End With

End Sub

Private Sub T1_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case KeyAscii

        Case 13 'Enter

            Select Case Index

                Case 0 To 3
                    T1(Index + 1).SetFocus

                Case 4

                    If (T1(0).Enabled) Then
                        T1(0).SetFocus
                    End If

            End Select

        Case 39 'No admite el apostrofo
            KeyAscii = 0

        Case 0 To 38, 40 To 255 'admite los demas caracteres
            KeyAscii = Asc(Chr(KeyAscii))

        Case Else
            KeyAscii = 0
    End Select

End Sub

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    'Ajusta algunos controles de acuerdo a la resolucion de su pantalla
    
    Ajusta Me, 1024, 768
    Aplicar_skin Me
    
    'Establece la conexion con la base de datos
    
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
    
    'Crea la instancia del objeto que contendrá información de un documento seleccionado
    
    Set oFactura = New cDoctoCFD
    
    ValoresIniciales 'Inicialización de variables
    ConfigGrid 0 'grid listado facturas
    Controles1 False 'Controles Principales
    CargarInformacionInicial DTPicker1(0).value, DTPicker1(1).value, 0, "S"
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
End Sub

Private Sub Form_Resize()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
  
    Reajusta Me 'Vuelve a reajustar cada control de acuerdo a las propiedades de la pantalla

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
  
    Set oFactura = Nothing 'Quita el objeto de la memoria
    Set LstRepFacturas = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub AccionBoton(pvalor As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Dim objAccess As Access.Application

    Dim vDoctoImprimir    As New DoctoImprimir2

    Dim TipoImpresion     As Integer

    Dim vNuevaFacturaLiga As Double
    
    With oFactura
        .Boton = IIf(pvalor = 0, "I", "B")
        .Empresa = XEmpresaId
        .EsCFD = "S"
        .IdNoDocumento = Adodc(0).Recordset.Fields("FacturaId")
        .NoDocumento = Adodc(0).Recordset.Fields("NoDocumento")
        .TipoDocto = "FC"
        .TipoImpresion = 0 '0=Con Formato, 1=Sin Formato
        .Usuario = Trim(oUsuario.Usuario)
        .TotalDocto = Adodc(0).Recordset.Fields("Total")
        .FechaCFD = Adodc(0).Recordset.Fields("FechaFactura")
    End With

    'Busca la configuracion que activa/desactiva "Mostrar solo facturas electronicas"
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarConfiguracion 1", mi_conexion, mi_recordset, False, False)
                       
    oFactura.SoloRegsCFD = IIf(mi_recordset.EOF, 0, IIf(mi_recordset.Fields("Valor") = 0, True, False))
    
    'Verifica si con anterioridad ha sido generado el CFD y se encuentra registrado en la tabla TCfds
    
    Call usersesion.Consulta("Execute VerificaExistenciaFacturaCFD " & Adodc(0).Recordset.Fields("FacturaId"), mi_conexion, mi_recordset, False, False)
    
    If Not mi_recordset.EOF Then
        oFactura.ExisteCFD = True
    Else
        oFactura.ExisteCFD = False
    End If
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    'Genera los textos para la forma y condiciones de pago
    
    If oFactura.TipoDocto = "FC" Then
        oFactura.FormaDePago = TextoFormaPago(mi_conexion, oFactura.IdNoDocumento)
        oFactura.CondicionesDePago = TextoCondicionesPago(mi_conexion, oFactura.IdNoDocumento)
    Else
        oFactura.FormaDePago = "UNA SOLA EXHIBICION"
        oFactura.CondicionesDePago = ""
    End If

    Select Case pvalor

        Case 0 'Emite Comprobante fiscal digital

            If oFactura.ExisteCFD Then
                MsgBox "No es posible emitir el comprobante fiscal digital," & Chr(10) & "debido a que ya fue generado anteriormente", Box_Exclamacion, "Verificación de Factura CFD"
            Else

                If MsgBox("¿ Esta seguro(a) de emitir el comprobante fiscal digital ?", Box_Pregunta, "Emision de comprobante fiscal digital") = vbYes Then
                    EmitirDocto Me, 7, 8, True, False, False, True
                    
                    'Verifica si el borrador ya fue emitido como un CFD, es decir que se la haya asignado un folio SAT
                    
                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute VerificaBorradorComoCFD " & oFactura.IdNoDocumento, mi_conexion, mi_recordset, False, False)
                    
                    If Not mi_recordset.EOF Then
                        If mi_recordset.Fields("FacturaId") = mi_recordset.Fields("NoFacturaLiga") Then
                            vNuevaFacturaLiga = mi_recordset.Fields("NoDocumento")
                            
                            Query = "Execute ActualizaFacturaLiga "
                            Query = Query & "" & oFactura.IdNoDocumento & ","
                            Query = Query & "" & vNuevaFacturaLiga & ""
                        
                            Set mi_comando = New ADODB.Command
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                            
                            If registro > 0 Then
                                'Consulta para saber si ya hay una facturaliga igual ya capturada anteriormente

                                Set mi_recordset = New ADODB.Recordset
                                Call usersesion.Consulta("Execute VerificaExistenciaFacturaLiga " & vNuevaFacturaLiga, mi_conexion, mi_recordset, False, False)

                                'Si la factura liga existe mas de dos veces
                                
                                If mi_recordset.EOF Then
                                    'Inserta el NoFactura Liga en TTotParcialidades

                                    Set mi_comando = New ADODB.Command

                                    Query = "Execute AgregarFacturaLiga " & vNuevaFacturaLiga
                                    registro = 0
                                    Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                                End If
                            End If
                        End If
                    End If
                    
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                End If
            End If

        Case 1 'Documento Borrador

            If oFactura.ExisteCFD Then
                MsgBox "No es posible generar el documento borrador," & Chr(10) & "debido a que ya fue emitido como comprobante fiscal digital.", Box_Exclamacion, "Verificación de Factura CFD"
            Else
                ImprimirDocumento Me, 7, oFactura.IdNoDocumento & ",'" & NumerosALetras(oFactura.TotalDocto, , , , False) & "','" & oFactura.FormaDePago & "','" & oFactura.CondicionesDePago & "'"
            End If

        Case 2 'Factura Access
             
            TipoImpresion = 0
            Call vDoctoImprimir.Cargar(TipoImpresion)

            If TipoImpresion <> 2 Then
                Set objAccess = New Access.Application

                On Error Resume Next

                With objAccess
                    .OpenCurrentDatabase (Path_BD_Reportes), False
                    .Visible = False

                    If TipoImpresion = 0 Then
                        .DoCmd.OpenReport "IFacturass ConFormato", acViewPreview, , "[F.FacturaId]= " & oFactura.IdNoDocumento & ""
                    Else
                        .DoCmd.OpenReport "IFacturass", acViewPreview, , "[F.FacturaId]= " & oFactura.IdNoDocumento & ""
                    End If

                    .DoCmd.Maximize
                    .Application.Visible = True
                End With

                'Liberamos la referencia
                Set objAccess = Nothing
            End If

        Case 3 'FActura2 Access
            TipoImpresion = 0
            Call vDoctoImprimir.Cargar(TipoImpresion)

            If TipoImpresion <> 2 Then
                Set objAccess = New Access.Application

                On Error Resume Next

                With objAccess
                    .OpenCurrentDatabase (Path_BD_Reportes), False
                    .Visible = False

                    If TipoImpresion = 0 Then
                        .DoCmd.OpenReport "IFacturass2 ConFormato", acViewPreview, , "[F.FacturaId]= " & oFactura.IdNoDocumento & ""
                    Else
                        .DoCmd.OpenReport "IFacturass2", acViewPreview, , "[F.FacturaId]= " & oFactura.IdNoDocumento & ""
                    End If

                    .DoCmd.Maximize
                    .Application.Visible = True
                End With

                'Liberamos la referencia
                Set objAccess = Nothing
            End If

    End Select
    
    RefreshListado 5
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Imprimiendo Documento"
    Err.Clear
End Sub

Private Sub RefreshListado(pIndice As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Dim vTipoRegs As Integer
    
    If pIndice = 5 Then
        Adodc(0).Refresh
        LimpiarFiltro True
        
        If Option1(0).value Then 'Todas
            vTipoRegs = 0
        ElseIf Option1(1).value Then 'Capturadas
            vTipoRegs = 1
        ElseIf Option1(2).value Then 'Impresas
            vTipoRegs = 2
        ElseIf Option1(3).value Then 'Canceladas
            vTipoRegs = 3
        ElseIf Option1(4).value Then 'Modificadas
            vTipoRegs = 4
        End If
        
        CargarInformacionInicial DTPicker1(0).value, DTPicker1(1).value, vTipoRegs, "S"
    End If
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Actualizacion Listado"
    Err.Clear
End Sub

Private Sub LimpiarFiltro(vIniciarFechas As Boolean)

    If vIniciarFechas Then
        DTPicker1(0).value = "01/01/" & year((Now()))
        DTPicker1(1).value = Format(Now(), "dd/mm/yyyy")
    End If
    
    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next

End Sub

Private Sub FiltrarFechas(pIndice As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Dim vTipoRegs As Integer
    
    If pIndice = 7 Then
        LimpiarFiltro False
        
        If Option1(0).value Then 'Todas
            vTipoRegs = 0
        ElseIf Option1(1).value Then 'Capturadas
            vTipoRegs = 1
        ElseIf Option1(2).value Then 'Impresas
            vTipoRegs = 2
        ElseIf Option1(3).value Then 'Canceladas
            vTipoRegs = 3
        ElseIf Option1(4).value Then 'Modificadas
            vTipoRegs = 4
        End If
        
        CargarInformacionInicial DTPicker1(0).value, DTPicker1(1).value, vTipoRegs
    End If
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Filtrado por rango de fechas"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub ValoresIniciales()
    TituloMensajeError = ""
    XEmpresaId = 0

    DTPicker1(0).MinDate = "01/01/2006"
    DTPicker1(0).MaxDate = "31/12/9999"
    DTPicker1(1).MinDate = "01/01/2006"
    DTPicker1(1).MaxDate = "31/12/9999"
    DTPicker1(0).value = "01/01/" & year((Now()))
    DTPicker1(1).value = Format(Now(), "dd/mm/yyyy")
    
    Option1(0).value = True
End Sub

Private Sub ConfigGrid(xIndice As Integer)
    
    With TDBGrid1(xIndice) 'Configuración para todos los grids que se encuentren en este formulario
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
        
        .Splits(0).MarqueeStyle = dbgHighlightRow
        .HighlightRowStyle.BackColor = &HFFFFFF 'Blanco
        .HighlightRowStyle.ForeColor = &H0& 'Negro
        
        'Configura el tipo y color de la líneas horizontales de separacion de registros
        
        .RowDividerColor = &HDAC5AD 'azul fuerte
        .RowDividerStyle = dbgLightGrayLine
        
        'activa un split dinamico
        
        .Splits(0).AllowSizing = True
        
        'Permite ampliar a 2 lineas por registro
        
        'TDBGrid1(xIndice).RowHeight = TDBGrid1(xIndice).RowHeight * 2
        TDBGrid1(xIndice).RowHeight = 0 'Pone a una sola línea por registro
        
    End With

    '**********************************************************************************************************
    
    Select Case xIndice 'Configura los splits que se utilizaran en el grid

        Case 0

            With TDBGrid1(xIndice)
                'Crea el objeto Split

                Dim s As TrueOleDBGrid70.Split

                Set s = .Splits.Add(0)

                'Oculta todas las columnas

                Dim c    As TrueOleDBGrid70.Column

                Dim Cols As TrueOleDBGrid70.Columns

                Set Cols = .Splits(0).Columns

                For Each c In Cols

                    c.Visible = False
                Next c

                If xIndice = 0 Then 'Listado FActuras

                    For xConta = 0 To 7
                        Cols(xConta).Visible = True
                    Next

                End If

                'Configura el split 0, inmoviliza las columnas y no permite su redimension

                .Splits(0).SizeMode = dbgNumberOfColumns

                If xIndice = 0 Then 'Listado FActuras
                    .Splits(0).Size = 8
                End If

                .Splits(0).AllowSizing = False

                'Establece que columnas no serán visibles en el split secundario

                Set Cols = .Splits(1).Columns

                If xIndice = 0 Then 'Listado FActuras

                    For xConta = 0 To 7
                        Cols(xConta).Visible = False
                    Next

                End If

                'Configura el icono de seleccion de registros

                .Splits(0).RecordSelectors = True
                .Splits(0).RecordSelectorStyle.BackColor = &HDAC5AD 'rojo
                .Splits(0).RecordSelectorStyle.ForeColor = &HFF& 'negro
                .Splits(0).RecordSelectorWidth = 300
                .Splits(1).RecordSelectors = False
                
            End With

    End Select
    
    '**********************************************************************************************************
    
    If xIndice = 0 Then 'Listado Facturas

        With TDBGrid1(xIndice)

            For xConta = 0 To .Columns.count - 1 'No permite que el usuario cambie la anchura de la columnas
                .Columns(xConta).AllowSizing = False
            Next

        End With
        
        '------------------------------------------------------------------------------------------------------
        'Split 0
        
        With TDBGrid1(xIndice).Splits(0).Columns(0) 'Campo "FacturaIdAuxiliar"
            .Caption = "Folio Auxiliar": .HeadAlignment = dbgCenter
            .DataField = "FacturaIdAuxiliar": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            .Width = 1200: .NumberFormat = ""
        End With
        
        With TDBGrid1(xIndice).Splits(0).Columns(1) 'Campo "TipoFactura"
            .Caption = "Tipo Factura": .HeadAlignment = dbgCenter
            .DataField = "TipoFactura": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            .Width = 600: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(0).Columns(2) 'Campo "FechaFactura"
            .Caption = "Fecha Factura": .HeadAlignment = dbgCenter
            .DataField = "FechaFactura": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = "Short Date"
        End With

        With TDBGrid1(xIndice).Splits(0).Columns(3) 'Campo "NoDocumento"
            .Caption = "No. Factura": .HeadAlignment = dbgCenter
            .DataField = "NoDocumento": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(0).Columns(4) 'Campo "NoPedido"
            .Caption = "No. Pedido": .HeadAlignment = dbgCenter
            .DataField = "NoPedido": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(0).Columns(5) 'Campo "NoFacturaLiga"
            .Caption = "No. Factura Liga": .HeadAlignment = dbgCenter
            .DataField = "NoFacturaLiga": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = ""
        End With
        
        With TDBGrid1(xIndice).Splits(0).Columns(6) 'Campo "NomCliente"
            .Caption = "Cliente": .HeadAlignment = dbgCenter
            .DataField = "NomCliente": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = True
            .Width = 3500: .NumberFormat = "": .AllowSizing = True
        End With
        
        With TDBGrid1(xIndice).Splits(0).Columns(7) 'Campo "RazSocial"
            .Caption = "Razón Social": .HeadAlignment = dbgCenter
            .DataField = "RazSocial": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = True
            .Width = 3500: .NumberFormat = "": .AllowSizing = True
        End With
        
        '------------------------------------------------------------------------------------------------------
        'Split 1
        
        With TDBGrid1(xIndice).Splits(1).Columns(8) 'Campo "Status"
            .Caption = "Status": .HeadAlignment = dbgCenter
            .DataField = "Status": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            .Width = 1000: .NumberFormat = "Currency"
        End With
        
        With TDBGrid1(xIndice).Splits(1).Columns(9) 'Campo "SubTotalInicial"
            .Caption = "SubTotal Inicial": .HeadAlignment = dbgCenter
            .DataField = "SubTotalInicial": .Alignment = dbgRight: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = "Currency"
        End With
        
        With TDBGrid1(xIndice).Splits(1).Columns(10) 'Campo "Descuento"
            .Caption = "Descuento": .HeadAlignment = dbgCenter
            .DataField = "Descuento": .Alignment = dbgRight: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = "Currency"
        End With
        
        With TDBGrid1(xIndice).Splits(1).Columns(11) 'Campo "SubTotal"
            .Caption = "SubTotal": .HeadAlignment = dbgCenter
            .DataField = "SubTotal": .Alignment = dbgRight: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = "Currency"
        End With
        
        With TDBGrid1(xIndice).Splits(1).Columns(12) 'Campo "Iva"
            .Caption = "I.v.a.": .HeadAlignment = dbgCenter
            .DataField = "Iva": .Alignment = dbgRight: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = "Currency"
        End With
        
        With TDBGrid1(xIndice).Splits(1).Columns(13) 'Campo "Total"
            .Caption = "Total": .HeadAlignment = dbgCenter
            .DataField = "Total": .Alignment = dbgRight: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = "Currency"
        End With
        
        With TDBGrid1(xIndice).Splits(1).Columns(14) 'Campo "Impuesto"
            .Caption = "Impuesto": .HeadAlignment = dbgCenter
            .DataField = "Impuesto": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 1000: .NumberFormat = ""
        End With
        
        With TDBGrid1(xIndice).Splits(1).Columns(15) 'Campo "Obs"
            .Caption = "Observaciones": .HeadAlignment = dbgCenter
            .DataField = "Obs": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 3000: .NumberFormat = ""
        End With
        
        With TDBGrid1(xIndice).Splits(1).Columns(16) 'Campo "ImpresoPor"
            .Caption = "Impreso Por": .HeadAlignment = dbgCenter
            .DataField = "ImpresoPor": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(1).Columns(17)  'Campo "FechaImpresion"
            .Caption = "Fecha Impresión": .HeadAlignment = dbgCenter
            .DataField = "FechaImpresion": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 2000: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(1).Columns(18) 'Campo "CreadoPor"
            .Caption = "Creado Por": .HeadAlignment = dbgCenter
            .DataField = "CreadoPor": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(1).Columns(19) 'Campo "FechaCreacion"
            .Caption = "Fecha Creación": .HeadAlignment = dbgCenter
            .DataField = "FechaCreacion": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 2000: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(1).Columns(20) 'Campo "ModificadoPor"
            .Caption = "Modificado Por": .HeadAlignment = dbgCenter
            .DataField = "ModificadoPor": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(1).Columns(21) 'Campo "FechaModificacion"
            .Caption = "Fecha Modificación": .HeadAlignment = dbgCenter
            .DataField = "FechaModificacion": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 2000: .NumberFormat = ""
        End With
        
        With TDBGrid1(xIndice).Splits(1).Columns(22) 'Campo "CanceladoPor"
            .Caption = "Cancelado Por": .HeadAlignment = dbgCenter
            .DataField = "CanceladoPor": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 2000: .NumberFormat = ""
        End With
        
        With TDBGrid1(xIndice).Splits(1).Columns(23) 'Campo "FechaCancelacion"
            .Caption = "Fecha Cancelación": .HeadAlignment = dbgCenter
            .DataField = "FechaCancelacion": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 2000: .NumberFormat = ""
        End With
        
        With TDBGrid1(xIndice).Splits(1).Columns(24) 'Campo "ImpresoPor"
            .Caption = "Impreso Por": .HeadAlignment = dbgCenter
            .DataField = "ImpresoPor": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 2000: .NumberFormat = ""
        End With
        
        With TDBGrid1(xIndice).Splits(1).Columns(25) 'Campo "FechaImpresion"
            .Caption = "Fecha Impresión": .HeadAlignment = dbgCenter
            .DataField = "FechaImpresion": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 2000: .NumberFormat = ""
        End With
        
        '------------------------------------------------------------------------------------------------------
        
    End If
    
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

Private Sub Controles1(Optional Activar As Boolean = True)
    DTPicker1(0).Enabled = Activar
    DTPicker1(1).Enabled = Activar
    Boton(7).Enabled = Activar
  
    For xConta = T1.LBound To T1.UBound
        T1(xConta).Enabled = Activar
        T1(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
        T1(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
    Next

End Sub

Private Sub CargarInformacionInicial(pFechaInicial As String, _
                                     pFechaFinal As String, _
                                     TipoRegs As Integer, _
                                     Optional pTodosRegs As String = "N")

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    XEmpresaId = 1
    
    'Busca la configuracion que activa/desactiva "Mostrar solo facturas electronicas"
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarConfiguracion 1", mi_conexion, mi_recordset, False, False)
                       
    If Not mi_recordset.EOF Then
        vValorConfiguracion = mi_recordset.Fields("Valor")
    Else
        vValorConfiguracion = 0
    End If
                        
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    'Busca los tipo de documento
    
    With Adodc(0)
        .ConnectionString = Cad_Conexion_DB

        If pTodosRegs = "N" Then
            .RecordSource = "Execute ListadoRepFacturas " & XEmpresaId & ",'" & Format(pFechaInicial, "yyyymmdd") & "','" & Format(pFechaFinal, "yyyymmdd") & "'," & TipoRegs & "," & vValorConfiguracion
        Else
            .RecordSource = "Execute ListadoRepFacturas " & XEmpresaId & ",'20100101','" & Format(pFechaFinal, "yyyymmdd") & "'," & TipoRegs & "," & vValorConfiguracion
        End If

        Set TDBGrid1(0).DataSource = Adodc(0)
        Adodc(0).Refresh
        
        If Not .Recordset.EOF Then
            ConfigLineaVerticalGrid 0
            SihayRegsBotones True
        Else
            SihayRegsBotones False
        End If

    End With

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Informacion Inicial"
    Err.Clear
End Sub

Private Sub SihayRegsBotones(pvalor As Boolean)

    If pvalor Then
        Boton(0).Enabled = True 'Consultar
        Boton(1).Enabled = True 'Modificar
        Boton(2).Enabled = True 'Nuevo
        Boton(3).Enabled = True 'Eliminar
        Boton(4).Enabled = True 'Cancelar
        Boton(5).Enabled = True 'Refresh
        Boton(6).Enabled = True 'Salir
    Else
        Boton(0).Enabled = False 'consultar
        Boton(1).Enabled = False 'Modificar
        Boton(2).Enabled = True 'Nuevo
        Boton(3).Enabled = False 'Eliminar
        Boton(4).Enabled = False 'Cancelar
        Boton(5).Enabled = True 'Refresh
        Boton(6).Enabled = True 'Salir
    End If

End Sub

