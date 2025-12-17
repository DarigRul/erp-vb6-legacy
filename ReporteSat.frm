VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form ReporteSat 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Generación Reporte Mensual SAT"
   ClientHeight    =   7380
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   14310
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   7380
   ScaleWidth      =   14310
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Reactivar CFDs para su cancelación"
      Height          =   735
      Index           =   3
      Left            =   5580
      MouseIcon       =   "ReporteSat.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "ReporteSat.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   6420
      Width           =   3045
   End
   Begin VB.ComboBox Combo1 
      Height          =   315
      Index           =   1
      Left            =   3375
      TabIndex        =   11
      Top             =   6660
      Width           =   1575
   End
   Begin VB.ComboBox Combo1 
      Height          =   315
      Index           =   0
      Left            =   675
      TabIndex        =   10
      Top             =   6660
      Width           =   1575
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Generar Reporte Mensual SAT"
      Height          =   735
      Index           =   0
      Left            =   10335
      MouseIcon       =   "ReporteSat.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "ReporteSat.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   6420
      Width           =   2445
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      Height          =   735
      Index           =   2
      Left            =   13275
      MouseIcon       =   "ReporteSat.frx":1FA8
      MousePointer    =   99  'Custom
      Picture         =   "ReporteSat.frx":22B2
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Cerrar la ventana"
      Top             =   6420
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Act. Regs"
      Height          =   735
      Index           =   1
      Left            =   9060
      MouseIcon       =   "ReporteSat.frx":2F7C
      MousePointer    =   99  'Custom
      Picture         =   "ReporteSat.frx":3286
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   6420
      Width           =   855
   End
   Begin VB.OptionButton Option1 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cancelados"
      Height          =   375
      Index           =   2
      Left            =   2520
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   120
      Width           =   1215
   End
   Begin VB.OptionButton Option1 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Activos"
      Height          =   375
      Index           =   1
      Left            =   1320
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   120
      Width           =   1215
   End
   Begin VB.OptionButton Option1 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Todos"
      Height          =   375
      Index           =   0
      Left            =   120
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   120
      Width           =   1215
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   2280
      OleObjectBlob   =   "ReporteSat.frx":3F50
      Top             =   6900
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "ReporteSat.frx":4184
      Height          =   5715
      Index           =   0
      Left            =   120
      TabIndex        =   2
      Top             =   480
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
      Columns(7).NumberFormat=   "Standard"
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
      Columns.Count   =   17
      Splits(0)._UserFlags=   0
      Splits(0).RecordSelectorWidth=   688
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).DividerColor=   14933984
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=17"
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
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=110,.parent=13"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=107,.parent=14"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=108,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=109,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=70,.parent=13"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=67,.parent=14"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=68,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=69,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=66,.parent=13"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=63,.parent=14"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=64,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=65,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=62,.parent=13"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=59,.parent=14"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=60,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=61,.parent=17"
      _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=58,.parent=13"
      _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=55,.parent=14"
      _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=56,.parent=15"
      _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=57,.parent=17"
      _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=54,.parent=13"
      _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=51,.parent=14"
      _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=52,.parent=15"
      _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=53,.parent=17"
      _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=50,.parent=13"
      _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=47,.parent=14"
      _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=48,.parent=15"
      _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=49,.parent=17"
      _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=46,.parent=13"
      _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=43,.parent=14"
      _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=44,.parent=15"
      _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=45,.parent=17"
      _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=28,.parent=13"
      _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=25,.parent=14"
      _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=26,.parent=15"
      _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=27,.parent=17"
      _StyleDefs(72)  =   "Splits(0).Columns(9).Style:id=32,.parent=13"
      _StyleDefs(73)  =   "Splits(0).Columns(9).HeadingStyle:id=29,.parent=14"
      _StyleDefs(74)  =   "Splits(0).Columns(9).FooterStyle:id=30,.parent=15"
      _StyleDefs(75)  =   "Splits(0).Columns(9).EditorStyle:id=31,.parent=17"
      _StyleDefs(76)  =   "Splits(0).Columns(10).Style:id=74,.parent=13"
      _StyleDefs(77)  =   "Splits(0).Columns(10).HeadingStyle:id=71,.parent=14"
      _StyleDefs(78)  =   "Splits(0).Columns(10).FooterStyle:id=72,.parent=15"
      _StyleDefs(79)  =   "Splits(0).Columns(10).EditorStyle:id=73,.parent=17"
      _StyleDefs(80)  =   "Splits(0).Columns(11).Style:id=78,.parent=13"
      _StyleDefs(81)  =   "Splits(0).Columns(11).HeadingStyle:id=75,.parent=14"
      _StyleDefs(82)  =   "Splits(0).Columns(11).FooterStyle:id=76,.parent=15"
      _StyleDefs(83)  =   "Splits(0).Columns(11).EditorStyle:id=77,.parent=17"
      _StyleDefs(84)  =   "Splits(0).Columns(12).Style:id=82,.parent=13"
      _StyleDefs(85)  =   "Splits(0).Columns(12).HeadingStyle:id=79,.parent=14"
      _StyleDefs(86)  =   "Splits(0).Columns(12).FooterStyle:id=80,.parent=15"
      _StyleDefs(87)  =   "Splits(0).Columns(12).EditorStyle:id=81,.parent=17"
      _StyleDefs(88)  =   "Splits(0).Columns(13).Style:id=86,.parent=13"
      _StyleDefs(89)  =   "Splits(0).Columns(13).HeadingStyle:id=83,.parent=14"
      _StyleDefs(90)  =   "Splits(0).Columns(13).FooterStyle:id=84,.parent=15"
      _StyleDefs(91)  =   "Splits(0).Columns(13).EditorStyle:id=85,.parent=17"
      _StyleDefs(92)  =   "Splits(0).Columns(14).Style:id=90,.parent=13"
      _StyleDefs(93)  =   "Splits(0).Columns(14).HeadingStyle:id=87,.parent=14"
      _StyleDefs(94)  =   "Splits(0).Columns(14).FooterStyle:id=88,.parent=15"
      _StyleDefs(95)  =   "Splits(0).Columns(14).EditorStyle:id=89,.parent=17"
      _StyleDefs(96)  =   "Splits(0).Columns(15).Style:id=94,.parent=13"
      _StyleDefs(97)  =   "Splits(0).Columns(15).HeadingStyle:id=91,.parent=14"
      _StyleDefs(98)  =   "Splits(0).Columns(15).FooterStyle:id=92,.parent=15"
      _StyleDefs(99)  =   "Splits(0).Columns(15).EditorStyle:id=93,.parent=17"
      _StyleDefs(100) =   "Splits(0).Columns(16).Style:id=98,.parent=13"
      _StyleDefs(101) =   "Splits(0).Columns(16).HeadingStyle:id=95,.parent=14"
      _StyleDefs(102) =   "Splits(0).Columns(16).FooterStyle:id=96,.parent=15"
      _StyleDefs(103) =   "Splits(0).Columns(16).EditorStyle:id=97,.parent=17"
      _StyleDefs(104) =   "Named:id=33:Normal"
      _StyleDefs(105) =   ":id=33,.parent=0"
      _StyleDefs(106) =   "Named:id=34:Heading"
      _StyleDefs(107) =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(108) =   ":id=34,.wraptext=-1"
      _StyleDefs(109) =   "Named:id=35:Footing"
      _StyleDefs(110) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(111) =   "Named:id=36:Selected"
      _StyleDefs(112) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(113) =   "Named:id=37:Caption"
      _StyleDefs(114) =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(115) =   "Named:id=38:HighlightRow"
      _StyleDefs(116) =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(117) =   "Named:id=39:EvenRow"
      _StyleDefs(118) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(119) =   "Named:id=40:OddRow"
      _StyleDefs(120) =   ":id=40,.parent=33"
      _StyleDefs(121) =   "Named:id=41:RecordSelector"
      _StyleDefs(122) =   ":id=41,.parent=34"
      _StyleDefs(123) =   "Named:id=42:FilterBar"
      _StyleDefs(124) =   ":id=42,.parent=33"
   End
   Begin MSAdodcLib.Adodc Adodc 
      Height          =   330
      Index           =   0
      Left            =   660
      Top             =   7020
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
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Selecciona el período a reportar ó Liberar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   300
      Left            =   135
      TabIndex        =   12
      Top             =   6240
      Width           =   4755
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
      TabIndex        =   5
      Top             =   180
      Width           =   4215
   End
   Begin VB.Label TituloTipoDocto 
      BackStyle       =   0  'Transparent
      Caption         =   "Año"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   135
      TabIndex        =   4
      Top             =   6660
      Width           =   735
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Mes"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   2835
      TabIndex        =   3
      Top             =   6660
      Width           =   735
   End
End
Attribute VB_Name = "ReporteSat"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : ReporteSat
' Desarrollador ------ : Ismael Sastré Trujillo
' Fecha Creación ----- : 13/12/10/2010
' Fechas Actualización :
' Proposito ---------- : Genera el reporte mensual que se envia al SAT tanto de folios activos como cancelados.
'
' NOTA --------------- : El archivo que genera este proceso es de tipo texto con extención .TXT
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

Dim AnoId As Integer

Dim MesId As Integer

Private Sub combo1_Click(Index As Integer)

    Dim vTipoRegs As Integer
  
    Select Case Index

        Case 0
            AnoId = Combo1(Index).ItemData(Combo1(Index).ListIndex)

        Case 1
            MesId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
    End Select
  
    If Option1(0).value Then 'Todos
        vTipoRegs = 0
    ElseIf Option1(1).value Then 'Activos
        vTipoRegs = 1
    ElseIf Option1(2).value Then 'Cancelados
        vTipoRegs = 2
    End If

    CargarInformacionInicial vTipoRegs
End Sub

Private Sub combo1_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub Option1_Click(Index As Integer)
    CargarInformacionInicial Index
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

Private Sub Boton_Click(Index As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Select Case Index

        Case 0 '
            TituloMensajeError = "Generar reporte mensual"

            If Index = 0 Then
                AccionBoton Index
            End If

        Case 1 'Refresh
            TituloMensajeError = "Actualizar Lista de folios utilizados"

            RefreshListado Index

        Case 2 'Salir
            TituloMensajeError = "Cerrando ventana"
            Unload Me
    
        Case 3 'Liberar Cfds del reportes mensual
            TituloMensajeError = "Liberar Cfds del reportes mensual"

            If Index = 3 Then
                AccionBoton Index
            End If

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

    'Ajusta algunos controles de acuerdo a la resolucion de su pantalla

    Ajusta Me, 1024, 768
    Aplicar_skin Me

    'Establece la conexion con la base de datos

    Error = False
    Call usersesion.conecta(mi_conexion, Error)
    
    Set oDatosAutorizacion = New cDatosAutorizacion

    ValoresIniciales 'Inicialización de variables
    ConfigGrid 0 'grid listado cfds
    Controles1 False 'Controles Principales
    CargarInformacionInicial 0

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

    Set oDatosAutorizacion = Nothing 'Quita el objeto de la memoria
    Set ReporteSat = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

''**********************************************************************************************************************
''**********************************************************************************************************************
''**********************************************************************************************************************

Private Sub AccionBoton(pvalor As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Dim ExisteReporteSATNormal As Boolean

    'Verifica si con anterioridad ha sido generado el reporte mensual

    Call usersesion.Consulta("Execute VerificaExistenciaReporteSat " & XEmpresaId & "," & AnoId & "," & MesId, mi_conexion, mi_recordset, False, False)

    If Not mi_recordset.EOF Then
        ExisteReporteSATNormal = True
    Else
        ExisteReporteSATNormal = False
    End If

    mi_recordset.Close
    Set mi_recordset = Nothing

    Select Case pvalor

        Case 0 'Genera el reporte mensual SAT

            If ExisteReporteSATNormal Then
                'Solicita la clave de autorización para la generación de reportes complementarios
                
                Load frmAutorizacionGerente
                frmAutorizacionGerente.Show vbModal
                 
                If Not oDatosAutorizacion.Autorizacion Then

                    Exit Sub

                End If
                
                'Actualiza el campo ReporteSAT de la tabla TFacturas, esto es para indicar que CFDs han dejado de ser incluidos en el reporte mensual
                
                LiberarCfdsReporteMensual XEmpresaId, AnoId, MesId
            End If
            
            If MsgBox("¿ Esta seguro(a) de generar el reporte mensual " & IIf(ExisteReporteSATNormal, "Complementario", "Normal") & " correspondiente a " & Combo1(1).Text & " " & Combo1(0).Text & " ?", Box_Pregunta, "Generación del reporte mensual SAT") = vbYes Then
                GenerarReporteSAT XEmpresaId, AnoId, MesId, Trim(oUsuario.Usuario), Combo1(1).Text, IIf(ExisteReporteSATNormal, "C", "N"), IIf(ExisteReporteSATNormal, oDatosAutorizacion.GerenteId, 0)
            End If

        Case 3 'Liberar Cfds del reportes mensual
            'Solicita la clave de autorización para la liberacion del los cfs del reporte mensual
                
            Load frmAutorizacionGerente
            frmAutorizacionGerente.Show vbModal
                 
            If Not oDatosAutorizacion.Autorizacion Then

                Exit Sub

            End If
                
            'Actualiza el campo ReporteSAT de la tabla TFacturas, esto es para indicar que CFDs han dejado de ser incluidos en el reporte mensual
                
            LiberarCfdsReporteMensual XEmpresaId, AnoId, MesId
                
            Unload Me
    End Select

    RefreshListado 1

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Generando reporte mensual SAT"
    Err.Clear
End Sub

Private Sub LiberarCfdsReporteMensual(pEmpresaId As Integer, _
                                      pAnoId As Integer, _
                                      pMesId As Integer)
    'Actualiza el campo ReporteSAT de la tabla TFacturas, esto es para indicar que CFDs han dejado de ser incluidos en el reporte mensual
    
    Query = "Execute ActualizarCampoReporteSAT "
    Query = Query & "" & pEmpresaId & ","
    Query = Query & "" & pAnoId & ","
    Query = Query & "" & pMesId & ","
    Query = Query & "'N'"
                    
    registro = 0
    Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
End Sub

Private Sub RefreshListado(pIndice As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Dim vTipoRegs As Integer

    If pIndice = 1 Then
        Adodc(0).Refresh

        If Option1(0).value Then 'Todos
            vTipoRegs = 0
        ElseIf Option1(1).value Then 'Activos
            vTipoRegs = 1
        ElseIf Option1(2).value Then 'Cancelados
            vTipoRegs = 2
        End If

        CargarInformacionInicial vTipoRegs
    End If

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Actualizacion Listado"
    Err.Clear
End Sub

''**********************************************************************************************************************
''**********************************************************************************************************************
''**********************************************************************************************************************

Private Sub ValoresIniciales()
    TituloMensajeError = ""
    XEmpresaId = 0

    Option1(0).value = True
    
    LlenaCombo1 0
    LlenaCombo1 1
    
    'Obtener fecha y mes para realizar la consulta de los CFDs
    
    Select Case Month(Now)

        Case 1
            Combo1(1).Text = "Diciembre": MesId = 12: Combo1(0).Text = year(Now) - 1: AnoId = year(Now) - 1

        Case 2
            Combo1(1).Text = "Enero": MesId = 1: Combo1(0).Text = year(Now): AnoId = year(Now)

        Case 3
            Combo1(1).Text = "Febrero": MesId = 2: Combo1(0).Text = year(Now): AnoId = year(Now)

        Case 4
            Combo1(1).Text = "Marzo": MesId = 3: Combo1(0).Text = year(Now): AnoId = year(Now)

        Case 5
            Combo1(1).Text = "Abril": MesId = 4: Combo1(0).Text = year(Now): AnoId = year(Now)

        Case 6
            Combo1(1).Text = "Mayo": MesId = 5: Combo1(0).Text = year(Now): AnoId = year(Now)

        Case 7
            Combo1(1).Text = "Junio": MesId = 6: Combo1(0).Text = year(Now): AnoId = year(Now)

        Case 8
            Combo1(1).Text = "Julio": MesId = 7: Combo1(0).Text = year(Now): AnoId = year(Now)

        Case 9
            Combo1(1).Text = "Agosto": MesId = 8: Combo1(0).Text = year(Now): AnoId = year(Now)

        Case 10
            Combo1(1).Text = "Septiembre": MesId = 9: Combo1(0).Text = year(Now): AnoId = year(Now)

        Case 11
            Combo1(1).Text = "Octubre": MesId = 10: Combo1(0).Text = year(Now): AnoId = year(Now)

        Case 12
            Combo1(1).Text = "Noviembre": MesId = 11: Combo1(0).Text = year(Now): AnoId = year(Now)
    End Select
    
End Sub

Private Sub ConfigGrid(xIndice As Integer)

    Dim TotColumnasSplit0 As Integer
    
    TotColumnasSplit0 = 9
    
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

                If xIndice = 0 Then 'Listado CFDs

                    For xConta = 0 To TotColumnasSplit0 - 1
                        Cols(xConta).Visible = True
                    Next

                End If

                'Configura el split 0, inmoviliza las columnas y no permite su redimension

                .Splits(0).SizeMode = dbgNumberOfColumns

                If xIndice = 0 Then 'Listado CFDs
                    .Splits(0).Size = TotColumnasSplit0
                End If

                .Splits(0).AllowSizing = False

                'Establece que columnas no serán visibles en el split secundario

                Set Cols = .Splits(1).Columns

                If xIndice = 0 Then 'Listado CFDs

                    For xConta = 0 To TotColumnasSplit0 - 1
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

    If xIndice = 0 Then 'Listado CFDs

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

        With TDBGrid1(xIndice).Splits(0).Columns(1) 'Campo "TipoCFD"
            .Caption = "Tipo CFD": .HeadAlignment = dbgCenter
            .DataField = "TipoCFD": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 600: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(0).Columns(2) 'Campo "Fecha"
            .Caption = "Fecha Emisión": .HeadAlignment = dbgCenter
            .DataField = "Fecha": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            '.Width = 1300: .NumberFormat = "Short Date"
            .Width = 2300: .NumberFormat = ""
        End With
        
        With TDBGrid1(xIndice).Splits(0).Columns(3) 'Campo "Serie"
            .Caption = "Serie": .HeadAlignment = dbgCenter
            .DataField = "Serie": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            .Width = 600: .NumberFormat = ""
        End With
        
        With TDBGrid1(xIndice).Splits(0).Columns(4) 'Campo "Folio"
            .Caption = "Folio": .HeadAlignment = dbgCenter
            .DataField = "Folio": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            .Width = 900: .NumberFormat = ""
        End With
        
        '        With TDBGrid1(xIndice).Splits(0).Columns(5) 'Campo "NoAprobacion"
        '            .Caption = "No. Aprobación": .HeadAlignment = dbgCenter
        '            .DataField = "NoAprobacion": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
        '            .Width = 1300: .NumberFormat = ""
        '        End With
        '
        '        With TDBGrid1(xIndice).Splits(0).Columns(6) 'Campo "AnoAprobacion"
        '            .Caption = "Año Aprobación": .HeadAlignment = dbgCenter
        '            .DataField = "AnoAprobacion": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
        '            .Width = 1300: .NumberFormat = ""
        '        End With
        
        With TDBGrid1(xIndice).Splits(0).Columns(5) 'Campo "NoPedido"
            .Caption = "No. Pedido": .HeadAlignment = dbgCenter
            .DataField = "NoPedido": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(0).Columns(6) 'Campo "NoFacturaLiga"
            .Caption = "No. Factura Liga": .HeadAlignment = dbgCenter
            .DataField = "NoFacturaLiga": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(0).Columns(7) 'Campo "Status"
            .Caption = "Status": .HeadAlignment = dbgCenter
            .DataField = "Status": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            .Width = 1000: .NumberFormat = ""
        End With
        
        With TDBGrid1(xIndice).Splits(0).Columns(8) 'Campo "FechaCancelacion"
            .Caption = "Fecha Cancelación": .HeadAlignment = dbgCenter
            .DataField = "FechaCancelacion": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            '.Width = 1300: .NumberFormat = "Short Date"
            .Width = 2300: .NumberFormat = ""
        End With
        
        '------------------------------------------------------------------------------------------------------
        'Split 1
        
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
        
        With TDBGrid1(xIndice).Splits(1).Columns(14) 'Campo "RFC"
            .Caption = "R.F.C. Cliente": .HeadAlignment = dbgCenter
            .DataField = "RFC": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 1600: .NumberFormat = ""
        End With
        
        With TDBGrid1(xIndice).Splits(1).Columns(15) 'Campo "NomCliente"
            .Caption = "Cliente": .HeadAlignment = dbgCenter
            .DataField = "NomCliente": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = True
            .Width = 3500: .NumberFormat = "": .AllowSizing = True
        End With

        With TDBGrid1(xIndice).Splits(1).Columns(16) 'Campo "RazSocial"
            .Caption = "Razón Social": .HeadAlignment = dbgCenter
            .DataField = "RazSocial": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = True
            .Width = 3800: .NumberFormat = "": .AllowSizing = True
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

End Sub

Private Sub CargarInformacionInicial(pTipoRegs As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    XEmpresaId = 1
    
    With Adodc(0)
        .ConnectionString = Cad_Conexion_DB
        .RecordSource = "Execute ListadoRepSAT " & XEmpresaId & "," & AnoId & "," & MesId & "," & pTipoRegs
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
        Boton(0).Enabled = True 'Generar reporte
    Else
        Boton(0).Enabled = False 'Generar reporte
    End If

End Sub

Private Sub LlenaCombo1(pIndice As Integer)
    AnoId = 0
    MesId = 0

    If pIndice = 0 Then 'Año

        With Combo1(pIndice)
            .Clear
          
            .AddItem Trim("2010"): .ItemData(.NewIndex) = 2010
            .AddItem Trim("2011"): .ItemData(.NewIndex) = 2011
            .AddItem Trim("2012"): .ItemData(.NewIndex) = 2012
            .AddItem Trim("2013"): .ItemData(.NewIndex) = 2013
            .AddItem Trim("2014"): .ItemData(.NewIndex) = 2014
            .AddItem Trim("2015"): .ItemData(.NewIndex) = 2015
            .AddItem Trim("2016"): .ItemData(.NewIndex) = 2016
            .AddItem Trim("2017"): .ItemData(.NewIndex) = 2017
            .AddItem Trim("2018"): .ItemData(.NewIndex) = 2018
            .AddItem Trim("2019"): .ItemData(.NewIndex) = 2019
            .AddItem Trim("2020"): .ItemData(.NewIndex) = 2020
          
        End With

    ElseIf pIndice = 1 Then 'Mes

        With Combo1(pIndice)
            .Clear
          
            .AddItem Trim("Enero"): .ItemData(.NewIndex) = 1
            .AddItem Trim("Febrero"): .ItemData(.NewIndex) = 2
            .AddItem Trim("Marzo"): .ItemData(.NewIndex) = 3
            .AddItem Trim("Abril"): .ItemData(.NewIndex) = 4
            .AddItem Trim("Mayo"): .ItemData(.NewIndex) = 5
            .AddItem Trim("Junio"): .ItemData(.NewIndex) = 6
            .AddItem Trim("Julio"): .ItemData(.NewIndex) = 7
            .AddItem Trim("Agosto"): .ItemData(.NewIndex) = 8
            .AddItem Trim("Septiembre"): .ItemData(.NewIndex) = 9
            .AddItem Trim("Octubre"): .ItemData(.NewIndex) = 10
            .AddItem Trim("Noviembre"): .ItemData(.NewIndex) = 11
            .AddItem Trim("Diciembre"): .ItemData(.NewIndex) = 12
          
        End With

    End If
    
End Sub

