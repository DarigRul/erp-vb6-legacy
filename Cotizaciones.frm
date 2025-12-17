VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Object = "{C2000000-FFFF-1100-8100-000000000001}#8.0#0"; "PVCurr.ocx"
Begin VB.Form Cotizaciones 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cotizaciones"
   ClientHeight    =   8820
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   15705
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   8820
   ScaleWidth      =   15705
   StartUpPosition =   2  'CenterScreen
   Begin PVCurrencyLib.PVCurrency T2 
      Height          =   285
      Index           =   7
      Left            =   9600
      TabIndex        =   41
      Top             =   7980
      Width           =   1500
      _Version        =   524288
      _ExtentX        =   2646
      _ExtentY        =   503
      _StockProps     =   253
      Text            =   "0.00"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      Alignment       =   1
      EditMode        =   0
      FormatNegative  =   1
      Symbol          =   ""
      LimitValue      =   -1  'True
      Value           =   0
      ValueMax        =   999999999
   End
   Begin PVCurrencyLib.PVCurrency T2 
      Height          =   285
      Index           =   6
      Left            =   14040
      TabIndex        =   19
      Top             =   7980
      Width           =   1500
      _Version        =   524288
      _ExtentX        =   2646
      _ExtentY        =   503
      _StockProps     =   253
      Text            =   "0.00"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      Alignment       =   1
      EditMode        =   0
      FormatNegative  =   1
      Symbol          =   ""
      LimitValue      =   -1  'True
      Value           =   0
      ValueMax        =   999999999
   End
   Begin PVCurrencyLib.PVCurrency T2 
      Height          =   285
      Index           =   5
      Left            =   11760
      TabIndex        =   18
      Top             =   7980
      Width           =   1500
      _Version        =   524288
      _ExtentX        =   2646
      _ExtentY        =   503
      _StockProps     =   253
      Text            =   "0.00"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      Alignment       =   1
      EditMode        =   0
      FormatNegative  =   1
      Symbol          =   ""
      LimitValue      =   -1  'True
      Value           =   0
      ValueMax        =   999999999
   End
   Begin PVCurrencyLib.PVCurrency T2 
      Height          =   285
      Index           =   4
      Left            =   6840
      TabIndex        =   17
      Top             =   7980
      Width           =   1500
      _Version        =   524288
      _ExtentX        =   2646
      _ExtentY        =   503
      _StockProps     =   253
      Text            =   "0.00"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      Alignment       =   1
      EditMode        =   0
      FormatNegative  =   1
      Symbol          =   ""
      LimitValue      =   -1  'True
      Value           =   0
      ValueMax        =   999999999
   End
   Begin VB.ComboBox Linea 
      Height          =   315
      ItemData        =   "Cotizaciones.frx":0000
      Left            =   1560
      List            =   "Cotizaciones.frx":0002
      Style           =   2  'Dropdown List
      TabIndex        =   50
      Top             =   660
      Width           =   4215
   End
   Begin VB.TextBox txtNotaEsp 
      Height          =   1935
      Left            =   12420
      MultiLine       =   -1  'True
      TabIndex        =   47
      Top             =   300
      Width           =   3135
   End
   Begin VB.ComboBox cmbAuxiliar 
      Height          =   315
      Index           =   0
      Left            =   12480
      Style           =   2  'Dropdown List
      TabIndex        =   46
      Top             =   2490
      Width           =   1605
   End
   Begin VB.ComboBox cmbAuxiliar 
      Height          =   315
      Index           =   1
      Left            =   12480
      Style           =   2  'Dropdown List
      TabIndex        =   45
      Top             =   2850
      Width           =   1605
   End
   Begin VB.OptionButton Option3 
      Caption         =   "Cotización Desglosada"
      Height          =   195
      Index           =   1
      Left            =   240
      TabIndex        =   44
      Top             =   2460
      Width           =   2115
   End
   Begin VB.OptionButton Option3 
      Caption         =   "Cotización General"
      Height          =   195
      Index           =   0
      Left            =   240
      TabIndex        =   43
      Top             =   2160
      Width           =   2115
   End
   Begin VB.ComboBox combo1 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Index           =   2
      Left            =   3360
      TabIndex        =   5
      Top             =   2220
      Width           =   2415
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   3
      Left            =   7560
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   7
      Top             =   2820
      Width           =   4335
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   2
      Left            =   1500
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   6
      Top             =   2820
      Width           =   4335
   End
   Begin VB.TextBox T1 
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   1
      Left            =   1560
      MaxLength       =   150
      TabIndex        =   4
      Top             =   1740
      Width           =   4215
   End
   Begin VB.Frame Frame4 
      Caption         =   " Precios "
      Height          =   1155
      Left            =   9240
      TabIndex        =   36
      Top             =   1380
      Width           =   3015
      Begin VB.OptionButton Option2 
         Caption         =   "Anteriores"
         Height          =   195
         Index           =   1
         Left            =   300
         TabIndex        =   15
         Top             =   720
         Width           =   1215
      End
      Begin VB.OptionButton Option2 
         Caption         =   "Nuevos"
         Height          =   195
         Index           =   0
         Left            =   300
         TabIndex        =   14
         Top             =   360
         Width           =   1215
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   " Tipo de precios "
      Height          =   1155
      Left            =   6120
      TabIndex        =   35
      Top             =   1380
      Width           =   3015
      Begin VB.OptionButton Option1 
         Caption         =   "Foraneos"
         Height          =   195
         Index           =   1
         Left            =   300
         TabIndex        =   13
         Top             =   720
         Width           =   1215
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Locales"
         Height          =   195
         Index           =   0
         Left            =   300
         TabIndex        =   12
         Top             =   360
         Width           =   1215
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   " Descuento "
      Height          =   1155
      Left            =   9240
      TabIndex        =   32
      Top             =   120
      Width           =   3015
      Begin PVCurrencyLib.PVCurrency T2 
         Height          =   285
         Index           =   3
         Left            =   1560
         TabIndex        =   11
         Top             =   660
         Width           =   1305
         _Version        =   524288
         _ExtentX        =   2302
         _ExtentY        =   503
         _StockProps     =   253
         Text            =   "0.00"
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         Appearance      =   1
         Alignment       =   1
         EditMode        =   0
         FormatNegative  =   1
         Symbol          =   ""
         LimitValue      =   -1  'True
         Value           =   0
         ValueMax        =   9999999
      End
      Begin PVCurrencyLib.PVCurrency T2 
         Height          =   285
         Index           =   2
         Left            =   120
         TabIndex        =   10
         Top             =   660
         Width           =   1005
         _Version        =   524288
         _ExtentX        =   1773
         _ExtentY        =   503
         _StockProps     =   253
         Text            =   "0.00"
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         Appearance      =   1
         Alignment       =   1
         EditMode        =   0
         FormatNegative  =   1
         Symbol          =   ""
         LimitValue      =   -1  'True
         Value           =   0
         ValueMax        =   100
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel3 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "Cotizaciones.frx":0004
         TabIndex        =   33
         Top             =   360
         Width           =   975
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel4 
         Height          =   255
         Left            =   1560
         OleObjectBlob   =   "Cotizaciones.frx":0064
         TabIndex        =   34
         Top             =   360
         Width           =   1275
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   " Anticipo "
      Height          =   1155
      Left            =   6120
      TabIndex        =   29
      Top             =   120
      Width           =   3015
      Begin PVCurrencyLib.PVCurrency T2 
         Height          =   285
         Index           =   0
         Left            =   120
         TabIndex        =   8
         Top             =   660
         Width           =   1005
         _Version        =   524288
         _ExtentX        =   1773
         _ExtentY        =   503
         _StockProps     =   253
         Text            =   "0.00"
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         Appearance      =   1
         Alignment       =   1
         EditMode        =   0
         FormatNegative  =   1
         Symbol          =   ""
         LimitValue      =   -1  'True
         Value           =   0
         ValueMax        =   100
      End
      Begin PVCurrencyLib.PVCurrency T2 
         Height          =   285
         Index           =   1
         Left            =   1560
         TabIndex        =   9
         Top             =   660
         Width           =   1305
         _Version        =   524288
         _ExtentX        =   2302
         _ExtentY        =   503
         _StockProps     =   253
         Text            =   "0.00"
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         Appearance      =   1
         Alignment       =   1
         EditMode        =   0
         FormatNegative  =   1
         Symbol          =   ""
         LimitValue      =   -1  'True
         Value           =   0
         ValueMax        =   9999999
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "Cotizaciones.frx":00CC
         TabIndex        =   30
         Top             =   360
         Width           =   975
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel2 
         Height          =   255
         Left            =   1560
         OleObjectBlob   =   "Cotizaciones.frx":012C
         TabIndex        =   31
         Top             =   360
         Width           =   1275
      End
   End
   Begin VB.TextBox T1 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Height          =   285
      Index           =   0
      Left            =   1440
      MaxLength       =   10
      TabIndex        =   0
      Top             =   180
      Width           =   1575
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      Height          =   735
      Index           =   1
      Left            =   3945
      MouseIcon       =   "Cotizaciones.frx":0194
      MousePointer    =   99  'Custom
      Picture         =   "Cotizaciones.frx":049E
      Style           =   1  'Graphical
      TabIndex        =   21
      Top             =   7920
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Index           =   0
      Left            =   2775
      MouseIcon       =   "Cotizaciones.frx":1168
      MousePointer    =   99  'Custom
      Picture         =   "Cotizaciones.frx":1472
      Style           =   1  'Graphical
      TabIndex        =   20
      Top             =   7920
      Width           =   855
   End
   Begin VB.ComboBox combo1 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Index           =   1
      Left            =   1560
      TabIndex        =   3
      Top             =   1380
      Width           =   4215
   End
   Begin VB.ComboBox combo1 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Index           =   0
      ItemData        =   "Cotizaciones.frx":213C
      Left            =   1560
      List            =   "Cotizaciones.frx":213E
      TabIndex        =   2
      Top             =   1020
      Width           =   4215
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   300
      Top             =   7920
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   15705
      DesignHeight    =   8820
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   900
      OleObjectBlob   =   "Cotizaciones.frx":2140
      Top             =   7920
   End
   Begin MSComCtl2.DTPicker dt1 
      Height          =   285
      Left            =   4020
      TabIndex        =   1
      Top             =   180
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   503
      _Version        =   393216
      CalendarBackColor=   14734277
      CalendarForeColor=   8619131
      CalendarTitleBackColor=   -2147483637
      CalendarTitleForeColor=   -2147483633
      CalendarTrailingForeColor=   -2147483633
      Format          =   177995777
      CurrentDate     =   38534
      MinDate         =   38353
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Height          =   4500
      Index           =   0
      Left            =   180
      TabIndex        =   16
      Top             =   3240
      Width           =   15375
      _ExtentX        =   27120
      _ExtentY        =   7938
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
      Columns(8).NumberFormat=   "Standard"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).DataField=   ""
      Columns(9).NumberFormat=   "Standard"
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).DataField=   ""
      Columns(10).NumberFormat=   "Standard"
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   11
      Splits(0)._UserFlags=   0
      Splits(0).RecordSelectorWidth=   688
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).DividerColor=   14933984
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=11"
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
      DirectionAfterEnter=   0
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
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=78,.parent=13"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=75,.parent=14"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=76,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=77,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=74,.parent=13"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=71,.parent=14"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=72,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=73,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=32,.parent=13"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=29,.parent=14"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=30,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=31,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=28,.parent=13"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=25,.parent=14"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=26,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=27,.parent=17"
      _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=70,.parent=13"
      _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=67,.parent=14"
      _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=68,.parent=15"
      _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=69,.parent=17"
      _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=66,.parent=13"
      _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=63,.parent=14"
      _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=64,.parent=15"
      _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=65,.parent=17"
      _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=62,.parent=13"
      _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=59,.parent=14"
      _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=60,.parent=15"
      _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=61,.parent=17"
      _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=58,.parent=13"
      _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=55,.parent=14"
      _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=56,.parent=15"
      _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=57,.parent=17"
      _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=54,.parent=13"
      _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=51,.parent=14"
      _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=52,.parent=15"
      _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=53,.parent=17"
      _StyleDefs(72)  =   "Splits(0).Columns(9).Style:id=50,.parent=13"
      _StyleDefs(73)  =   "Splits(0).Columns(9).HeadingStyle:id=47,.parent=14"
      _StyleDefs(74)  =   "Splits(0).Columns(9).FooterStyle:id=48,.parent=15"
      _StyleDefs(75)  =   "Splits(0).Columns(9).EditorStyle:id=49,.parent=17"
      _StyleDefs(76)  =   "Splits(0).Columns(10).Style:id=46,.parent=13"
      _StyleDefs(77)  =   "Splits(0).Columns(10).HeadingStyle:id=43,.parent=14"
      _StyleDefs(78)  =   "Splits(0).Columns(10).FooterStyle:id=44,.parent=15"
      _StyleDefs(79)  =   "Splits(0).Columns(10).EditorStyle:id=45,.parent=17"
      _StyleDefs(80)  =   "Named:id=33:Normal"
      _StyleDefs(81)  =   ":id=33,.parent=0"
      _StyleDefs(82)  =   "Named:id=34:Heading"
      _StyleDefs(83)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(84)  =   ":id=34,.wraptext=-1"
      _StyleDefs(85)  =   "Named:id=35:Footing"
      _StyleDefs(86)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(87)  =   "Named:id=36:Selected"
      _StyleDefs(88)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(89)  =   "Named:id=37:Caption"
      _StyleDefs(90)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(91)  =   "Named:id=38:HighlightRow"
      _StyleDefs(92)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(93)  =   "Named:id=39:EvenRow"
      _StyleDefs(94)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(95)  =   "Named:id=40:OddRow"
      _StyleDefs(96)  =   ":id=40,.parent=33"
      _StyleDefs(97)  =   "Named:id=41:RecordSelector"
      _StyleDefs(98)  =   ":id=41,.parent=34"
      _StyleDefs(99)  =   "Named:id=42:FilterBar"
      _StyleDefs(100) =   ":id=42,.parent=33"
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Línea"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   240
      TabIndex        =   49
      Top             =   720
      Width           =   420
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Nota Especial:"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   12420
      TabIndex        =   48
      Top             =   0
      Width           =   1035
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "DESCUENTO"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   8460
      TabIndex        =   42
      Top             =   8040
      Width           =   1065
   End
   Begin VB.Label Label11 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Especificaciones"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   6180
      TabIndex        =   40
      Top             =   2880
      Width           =   1260
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Observaciones"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   240
      TabIndex        =   39
      Top             =   2880
      Width           =   1125
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Título Cotización"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   240
      TabIndex        =   38
      Top             =   1800
      Width           =   1395
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "% I.V.A."
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   2640
      TabIndex        =   37
      Top             =   2280
      Width           =   645
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   3360
      TabIndex        =   28
      Top             =   240
      Width           =   570
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "No. Cotización"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   240
      TabIndex        =   27
      Top             =   240
      Width           =   1095
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "TOTAL"
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   13380
      TabIndex        =   26
      Top             =   8040
      Width           =   585
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "I.V.A."
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   11220
      TabIndex        =   25
      Top             =   8040
      Width           =   465
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "SUBTOTAL"
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   5820
      TabIndex        =   24
      Top             =   8040
      Width           =   945
   End
   Begin VB.Label Label72 
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente a Cotizar"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   240
      TabIndex        =   23
      Top             =   1440
      Width           =   1395
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Gerente Ventas"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   240
      TabIndex        =   22
      Top             =   1080
      Width           =   1395
   End
End
Attribute VB_Name = "Cotizaciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : Cotizaciones
' Desarrollador ------ : Ismael Sastré Trujillo
' Fecha Creación ----- : 16/03/2011
' Fechas Actualización :
' Proposito ---------- : Permite capturar o editar una cotización de la lista de cotizaciones.
'
'***************************************************************************************************************************
'
' Tablas y Stored Procedures utilizados:
'     Tablas            : TCotizacion, TCotizacionDetalle, Tclientes, TGerentes, Timpuestos, TAgentes
'     Vistas            :
'     Stored Procedures : NuevoIdentityCotizacion, EliminarIdentityCotizacion, ComboGerentes, ComboClientes, ComboImpuestos,
'                         AgregarCotizacion,
'
'**************************************************************************************************************************

Option Explicit

Dim usersesion          As New Procesos

Dim mi_conexion         As ADODB.Connection

Dim mi_recordset        As ADODB.Recordset

Dim mi_recordsetDesc    As ADODB.Recordset

Dim mi_recordsetClon    As ADODB.Recordset

Dim Query               As String

Dim mi_comando          As Command

Dim Error               As Boolean

Dim registro            As Integer

Dim xConta              As Integer

Dim XEmpresaId          As Integer

Dim vGerenteId          As Integer

Dim vImpuestoId         As Integer

Dim vClienteId          As Integer

Dim vAgenteId           As Integer

Dim vSubTotalInicial    As Double

Dim vFechaCotizacionAnt As String

Dim vPantallaCaptura    As Boolean

Dim vClickSinDetalle    As Boolean

Dim vPorAnticipo        As Boolean

Dim vPorDescuento       As Boolean

Dim vFilaActual         As Integer

Dim vColumnaActual      As Integer

Private Sub cmbAuxiliar_Click(Index As Integer)
    Call AsignaValoresGrid(Index)
End Sub

Private Sub Linea_Change()

    Select Case Linea.Text

    End Select

End Sub

Private Sub Linea_Click()

    Select Case Linea.Text

        Case "Línea Ejecutiva y Casual Dama"
            T1(2).Text = "* Estos precios son mas I.V.A." & vbCrLf & "* El pago será de 50% anticipo, 50% a la entrega." & vbCrLf & "* El tiempo de entrega será de 45 días hábiles para un máximo de 50 personas y de 60 días hábiles para un número mayor; a partir del anticipo, toma de tallas, modelos y colores autorizados." & vbCrLf & "* En trajes de caballero el tiempo de entrega es de 50 días hábiles para 50 personas y 65 dias hábiles para un numero mayor." & vbCrLf & "* Los uniformes son sobre talla y no sobre medida." & vbCrLf & "* Los ajustes se entregaran en un máximo de 3 semanas a partir de su toma total." & vbCrLf & "* Para el tiempo de entrega no se contarán la semana santa y las dos últimas semanas de Diciembre." & vbCrLf & "* Vigencia de la cotización 15 dias."
    
            RecordsetDesconectado

            'Obtiene las partidas de la cotización
    
            Error = False
            Call usersesion.Consulta("Execute BuscarCotizacionDetalle " & 38030, mi_conexion, mi_recordset, Error, False)
    
            With mi_recordset

                If Not .EOF Then
                    'Agrega las partidas del detalle
            
                    Do While Not .EOF

                        If oLstCotizacion.SinDetalle Then
                            mi_recordsetDesc.AddNew Array("Consecutivo", "Prenda", "Composicion", "Precio", "PorcAdic", "MontAdic", "Total", "FamPrendaId", "FamComposicionId"), Array(.Fields("Consecutivo"), .Fields("Prenda"), .Fields("Composicion"), .Fields("PUnitario"), .Fields("PorcAdic"), .Fields("MontAdic"), .Fields("Total"), .Fields("FamPrendaId"), .Fields("FamComposicionId"))
                        Else
                            mi_recordsetDesc.AddNew Array("Consecutivo", "Cantidad", "Coordinado", "Prenda", "Composicion", "Especificacion", "Precio", "PorcAdic", "MontAdic", "Importe", "Total", "FamPrendaId", "FamComposicionId"), Array(.Fields("Consecutivo"), .Fields("Cantidad"), .Fields("Coordinado"), .Fields("Prenda"), .Fields("Composicion"), .Fields("Especificacion"), .Fields("PUnitario"), .Fields("PorcAdic"), .Fields("MontAdic"), .Fields("Importe"), .Fields("Total"), .Fields("FamPrendaId"), .Fields("FamComposicionId"))
                        End If

                        .MoveNext
                    Loop

                End If
        
                'Establece la conexion de recordset desconectado con el truedbgrid
            
                Set TDBGrid1(0).DataSource = mi_recordsetDesc
                Set mi_recordsetClon = mi_recordsetDesc.Clone
            End With

        Case "Línea Ejecutiva y Casual Caballero"
            T1(2).Text = "* Estos precios son mas I.V.A." & vbCrLf & "* El pago será de 50% anticipo, 50% a la entrega." & vbCrLf & "* El tiempo de entrega será de 45 días hábiles para un máximo de 50 personas y de 60 días hábiles para un número mayor; a partir del anticipo, toma de tallas, modelos y colores autorizados." & vbCrLf & "* En trajes de caballero el tiempo de entrega es de 50 días hábiles para 50 personas y 65 dias hábiles para un numero mayor." & vbCrLf & "* Los uniformes son sobre talla y no sobre medida." & vbCrLf & "* Los ajustes se entregaran en un máximo de 3 semanas a partir de su toma total." & vbCrLf & "* Para el tiempo de entrega no se contarán la semana santa y las dos últimas semanas de Diciembre." & vbCrLf & "* Vigencia de la cotización 15 dias."
    
            RecordsetDesconectado

            'Obtiene las partidas de la cotización
    
            Error = False
            Call usersesion.Consulta("Execute BuscarCotizacionDetalle " & 37111, mi_conexion, mi_recordset, Error, False)
    
            With mi_recordset

                If Not .EOF Then
                    'Agrega las partidas del detalle
            
                    Do While Not .EOF

                        If oLstCotizacion.SinDetalle Then
                            mi_recordsetDesc.AddNew Array("Consecutivo", "Prenda", "Composicion", "Precio", "PorcAdic", "MontAdic", "Total", "FamPrendaId", "FamComposicionId"), Array(.Fields("Consecutivo"), .Fields("Prenda"), .Fields("Composicion"), .Fields("PUnitario"), .Fields("PorcAdic"), .Fields("MontAdic"), .Fields("Total"), .Fields("FamPrendaId"), .Fields("FamComposicionId"))
                        Else
                            mi_recordsetDesc.AddNew Array("Consecutivo", "Cantidad", "Coordinado", "Prenda", "Composicion", "Especificacion", "Precio", "PorcAdic", "MontAdic", "Importe", "Total", "FamPrendaId", "FamComposicionId"), Array(.Fields("Consecutivo"), .Fields("Cantidad"), .Fields("Coordinado"), .Fields("Prenda"), .Fields("Composicion"), .Fields("Especificacion"), .Fields("PUnitario"), .Fields("PorcAdic"), .Fields("MontAdic"), .Fields("Importe"), .Fields("Total"), .Fields("FamPrendaId"), .Fields("FamComposicionId"))
                        End If

                        .MoveNext
                    Loop

                End If
        
                'Establece la conexion de recordset desconectado con el truedbgrid
            
                Set TDBGrid1(0).DataSource = mi_recordsetDesc
                Set mi_recordsetClon = mi_recordsetDesc.Clone
            End With

            'EtiquetaError:
            '    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Muestra Informacion Partidas"
            '    Err.Clear
    
        Case "Línea Express"
            T1(2).Text = "* Estos precios son mas I.V.A." & vbCrLf & "* El tiempo de entrega será de 72 horas hábiles a partir del 100% pago." & vbCrLf & "* Los uniformes son sobre talla y no sobre medida." & vbCrLf & "* Realizamos cambio de talla previa cita." & vbCrLf & "* Para el tiempo de entrega no se contarán la semana santa y las dos últimas semanas de Diciembre." & vbCrLf & "* Vigencia de la cotización 15 dias."

        Case "Linea de Cubrebocas"
            T1(2).Text = "* Estos precios son mas I.V.A." & vbCrLf & "* El pago será de 50% anticipo, 50% a la entrega." & vbCrLf & "* El tiempo de entrega será de 15 dias hábiles en pedidos de hasta 1000 pzas." & vbCrLf & "* El tiempo de entrega en personalización vinil - textil sera de 20 días hábiles en pedidos de hasta 1000 pzas." & vbCrLf & "* Protección antiviral y antibacterial colores Marino, Negro y Blanco." & vbCrLf & "* Para personalización vinil - textil pedido mínimo 100 pzas." & vbCrLf & "* Para el tiempo de entrega no se contarán la semana santa y las dos últimas semanas de Diciembre." & vbCrLf & "* Vigencia de la cotización 15 dias."

        Case "Línea de Salud"
            T1(2).Text = "* Estos precios son mas I.V.A." & vbCrLf & "* El pago será de 50% anticipo, 50% a la entrega." & vbCrLf & "* El tiempo de entrega será de 45 días hábiles para un máximo de 50 personas y de 60 días hábiles para un número mayor; a partir del anticipo, modelos y colores autorizados." & vbCrLf & "* Los uniformes son sobre talla y no sobre medida." & vbCrLf & "* Para el tiempo de entrega no se contarán la semana santa y las dos últimas semanas de Diciembre." & vbCrLf & "* Vigencia de la cotización 15 dias."
      
            RecordsetDesconectado

            'Obtiene las partidas de la cotización
    
            Error = False
            Call usersesion.Consulta("Execute BuscarCotizacionDetalle " & 36606, mi_conexion, mi_recordset, Error, False)
    
            With mi_recordset

                If Not .EOF Then
                    'Agrega las partidas del detalle
            
                    Do While Not .EOF

                        If oLstCotizacion.SinDetalle Then
                            mi_recordsetDesc.AddNew Array("Consecutivo", "Prenda", "Composicion", "Precio", "PorcAdic", "MontAdic", "Total", "FamPrendaId", "FamComposicionId"), Array(.Fields("Consecutivo"), .Fields("Prenda"), .Fields("Composicion"), .Fields("PUnitario"), .Fields("PorcAdic"), .Fields("MontAdic"), .Fields("Total"), .Fields("FamPrendaId"), .Fields("FamComposicionId"))
                        Else
                            mi_recordsetDesc.AddNew Array("Consecutivo", "Cantidad", "Coordinado", "Prenda", "Composicion", "Especificacion", "Precio", "PorcAdic", "MontAdic", "Importe", "Total", "FamPrendaId", "FamComposicionId"), Array(.Fields("Consecutivo"), .Fields("Cantidad"), .Fields("Coordinado"), .Fields("Prenda"), .Fields("Composicion"), .Fields("Especificacion"), .Fields("PUnitario"), .Fields("PorcAdic"), .Fields("MontAdic"), .Fields("Importe"), .Fields("Total"), .Fields("FamPrendaId"), .Fields("FamComposicionId"))
                        End If

                        .MoveNext
                    Loop

                End If
        
                'Establece la conexion de recordset desconectado con el truedbgrid
            
                Set TDBGrid1(0).DataSource = mi_recordsetDesc
                Set mi_recordsetClon = mi_recordsetDesc.Clone
            End With
    
        Case "Línea de Trabajo"
            T1(2).Text = "* Estos precios son mas I.V.A." & vbCrLf & "* El pago será de 50% anticipo, 50% a la entrega." & vbCrLf & "* El tiempo de entrega será de 45 días hábiles para un máximo de 50 personas y de 60 días hábiles para un número mayor; a partir del anticipo y selección de  modelos y colores." & vbCrLf & "* Los uniformes son sobre talla y no sobre medida." & vbCrLf & "* Para el tiempo de entrega no se contarán la semana santa y las dos últimas semanas de Diciembre." & vbCrLf & "* Vigencia de la cotización 15 dias."
    
            RecordsetDesconectado

            'Obtiene las partidas de la cotización
    
            Error = False
            Call usersesion.Consulta("Execute BuscarCotizacionDetalle " & 37117, mi_conexion, mi_recordset, Error, False)
    
            With mi_recordset

                If Not .EOF Then
                    'Agrega las partidas del detalle
            
                    Do While Not .EOF

                        If oLstCotizacion.SinDetalle Then
                            mi_recordsetDesc.AddNew Array("Consecutivo", "Prenda", "Composicion", "Precio", "PorcAdic", "MontAdic", "Total", "FamPrendaId", "FamComposicionId"), Array(.Fields("Consecutivo"), .Fields("Prenda"), .Fields("Composicion"), .Fields("PUnitario"), .Fields("PorcAdic"), .Fields("MontAdic"), .Fields("Total"), .Fields("FamPrendaId"), .Fields("FamComposicionId"))
                        Else
                            mi_recordsetDesc.AddNew Array("Consecutivo", "Cantidad", "Coordinado", "Prenda", "Composicion", "Especificacion", "Precio", "PorcAdic", "MontAdic", "Importe", "Total", "FamPrendaId", "FamComposicionId"), Array(.Fields("Consecutivo"), .Fields("Cantidad"), .Fields("Coordinado"), .Fields("Prenda"), .Fields("Composicion"), .Fields("Especificacion"), .Fields("PUnitario"), .Fields("PorcAdic"), .Fields("MontAdic"), .Fields("Importe"), .Fields("Total"), .Fields("FamPrendaId"), .Fields("FamComposicionId"))
                        End If

                        .MoveNext
                    Loop

                End If
        
                'Establece la conexion de recordset desconectado con el truedbgrid
            
                Set TDBGrid1(0).DataSource = mi_recordsetDesc
                Set mi_recordsetClon = mi_recordsetDesc.Clone
            End With
    
    End Select

End Sub

Private Sub Option1_Click(Index As Integer)
    RecalculaPrecios
End Sub

Private Sub Option2_Click(Index As Integer)
    RecalculaPrecios
End Sub

Private Sub Option3_Click(Index As Integer)

    If Option3(0).value = True Then 'Cotizacion General
        oLstCotizacion.SinDetalle = True
        ConfiguraGrid 0, True
        Label12.Visible = False
        txtNotaEsp.Visible = False
    End If

    If Option3(1).value = True Then 'Cotizacion Desglozada
        oLstCotizacion.SinDetalle = False
        ConfiguraGrid 0, False
        Label12.Visible = True
        txtNotaEsp.Visible = True
    End If
    
    
    NuevainformacionPartidas
    calcula 0
End Sub

Private Sub TDBGrid1_AfterColUpdate(Index As Integer, ByVal ColIndex As Integer)

    With TDBGrid1(Index).Splits(0)

        If oLstCotizacion.SinDetalle Then 'Cotización General
            .Columns(3).value = IIf(Len(Trim$(.Columns(3).value)) <= 0, 0, .Columns(3).value) 'Precio unitario inicial
            .Columns(4).value = IIf(Len(Trim$(.Columns(4).value)) <= 0, 0, .Columns(4).value) '% Adicional
            .Columns(5).value = IIf(Len(Trim$(.Columns(5).value)) <= 0, 0, .Columns(5).value) 'Monto Adicional
            .Columns(6).value = IIf(Len(Trim$(.Columns(6).value)) <= 0, 0, .Columns(6).value) 'Precio unitario final
            .Columns(7).value = IIf(Len(Trim$(.Columns(7).value)) <= 0, 0, .Columns(7).value) 'Familia Prenda ID
            .Columns(8).value = IIf(Len(Trim$(.Columns(8).value)) <= 0, 0, .Columns(8).value) 'Familia Composicion ID
            
            Select Case ColIndex

                Case 4 '% Adicional
                    .Columns(5).value = .Columns(3).value * (.Columns(4).value / 100)
                    .Columns(6).value = .Columns(3).value + .Columns(5).value
                    calcula Index

                Case 5 'Monto Adicional
                    .Columns(6).value = .Columns(3).value + .Columns(5).value
                    .Columns(4).value = CalcularPorcentaje(.Columns(5).value, .Columns(3).value)
                    calcula Index
            End Select

        Else 'Cotización Desglosada
            .Columns(1).value = IIf(Len(Trim$(.Columns(1).value)) <= 0, 0, .Columns(1).value) 'Cantidad
            .Columns(2).value = IIf(Len(Trim$(.Columns(2).value)) <= 0, 0, .Columns(2).value) 'Coordinado
            
            '            If .Columns(1).value <= 0 Then 'Cantidad
            '                MsgBox "Debe capturar cantidad", Box_Exclamacion, "Verificación de información"
            '            End If
            '
            '            If .Columns(2).value <= 0 Then 'Coordinado
            '                MsgBox "Debe capturar Coordinado", Box_Exclamacion, "Verificación de información"
            '            End If
            
            .Columns(6).value = IIf(Len(Trim$(.Columns(6).value)) <= 0, 0, .Columns(6).value) 'Precio unitario inicial
            .Columns(7).value = IIf(Len(Trim$(.Columns(7).value)) <= 0, 0, .Columns(7).value) '% Adicional
            .Columns(8).value = IIf(Len(Trim$(.Columns(8).value)) <= 0, 0, .Columns(8).value) 'Monto Adicional
            .Columns(9).value = IIf(Len(Trim$(.Columns(9).value)) <= 0, 0, .Columns(9).value) 'Precio unitario final
            .Columns(10).value = IIf(Len(Trim$(.Columns(10).value)) <= 0, 0, .Columns(10).value) 'Importe
            .Columns(11).value = IIf(Len(Trim$(.Columns(11).value)) <= 0, 0, .Columns(11).value) 'Familia Prenda ID
            .Columns(12).value = IIf(Len(Trim$(.Columns(12).value)) <= 0, 0, .Columns(12).value) 'Familia Composicion ID
        
            Select Case ColIndex

                Case 1 'Cantidad
                    .Columns(10).value = .Columns(1).value * .Columns(9).value
                    calcula Index

                Case 7 '% Adicional
                    .Columns(8).value = .Columns(6).value * (.Columns(7).value / 100)
                    .Columns(9).value = .Columns(6).value + .Columns(8).value
                    .Columns(10).value = .Columns(1).value * .Columns(9).value
                    calcula Index

                Case 8 'Monto Adicional
                    .Columns(9).value = .Columns(6).value + .Columns(8).value
                    .Columns(7).value = CalcularPorcentaje(.Columns(8).value, .Columns(6).value)
                    .Columns(10).value = .Columns(1).value * .Columns(9).value
                    calcula Index
            End Select

        End If

    End With

End Sub

Private Sub TDBGrid1_RowColChange(Index As Integer, _
                                  LastRow As Variant, _
                                  ByVal LastCol As Integer)
  
    vFilaActual = TDBGrid1(0).ROW
  
    If TDBGrid1(0).ROW < 0 Then
    
        If oLstCotizacion.SinDetalle Then
            mi_recordsetDesc.AddNew Array("Consecutivo", "Prenda", "Composicion", "Precio", "PorcAdic", "MontAdic", "Total", "FamPrendaId", "FamComposicionId"), Array("", "", "", 0, 0, 0, 0, 0, 0)
        Else
            mi_recordsetDesc.AddNew Array("Consecutivo", "Cantidad", "Coordinado", "Prenda", "Composicion", "Especificacion", "Precio", "PorcAdic", "MontAdic", "Importe", "Total", "FamPrendaId", "FamComposicionId"), Array("", 0, 0, "", "", "", 0, 0, 0, 0, 0, 0, 0)
        End If
    
        Set TDBGrid1(0).DataSource = mi_recordsetDesc
    
    End If
  
    cmbAuxiliar(0).Visible = False
    cmbAuxiliar(1).Visible = False
  
    If oLstCotizacion.SinDetalle Then
        If TDBGrid1(0).col = 1 Then
            Call MueveCombo(0)
            cmbAuxiliar(1).Visible = False
        ElseIf TDBGrid1(0).col = 2 Then

            If Val(TDBGrid1(0).Splits(0).Columns(7).Text) <> 0 Then
                Call MueveCombo(1)
                Call LlenaCombo(1, Val(TDBGrid1(0).Splits(0).Columns(7).Text))
            Else
                MsgBox "Selecciona un tipo de prenda", vbOKOnly + vbInformation
            End If
        End If

    Else

        If TDBGrid1(0).col = 3 Then
            Call MueveCombo(0)
        ElseIf TDBGrid1(0).col = 4 Then

            If Val(TDBGrid1(0).Splits(0).Columns(11).Text) <> 0 Then
                Call MueveCombo(1)
                Call LlenaCombo(1, TDBGrid1(0).Splits(0).Columns(11).Text)
            Else
                MsgBox "Selecciona un tipo de prenda", vbOKOnly + vbInformation
            End If
        End If
    End If

End Sub

Private Sub CalculaFila(Index As Integer, pColumna As Integer)

    With TDBGrid1(0).Splits(0)

        If oLstCotizacion.SinDetalle Then 'Cotización General

            Select Case pColumna

                Case 2 'Prenda, Composicion

                    .Columns(3).value = BuscarPrecio(IIf(Not IsNumeric(.Columns(1).value), .Columns(7).value, .Columns(1).value), IIf(Not IsNumeric(.Columns(2).value), Val(.Columns(8).value), Val(.Columns(2).value)), IIf(Option1(0).value, "L", "F"), IIf(Option2(0).value, "N", "A"))
                                                    
                    .Columns(4).value = 0
                    .Columns(5).value = 0
                    .Columns(6).value = .Columns(3).value
                    
                    'Se agregan en columnas nuevas que estan ocultas porque se pierde la propiedad value
                    
                    '                  If IsNumeric(.Columns(1).value) Then
                    '                    .Columns(7).value = .Columns(1).value
                    '                  End If
                    '
                    '                  If IsNumeric(.Columns(2).value) Then
                    '                    .Columns(8).value = .Columns(2).value
                    '                  End If

                    'Cambio la propiedad value para seguir mostrando el texto en el campo

                    '                  If ColIndex = 2 Then
                    '                    .Columns(2).value = .Columns(2).Text
                    '                  End If
                     
            End Select

        Else 'Cotización Desglosada 'Aqui me quede

            Select Case pColumna

                Case 4 'Prenda, Composicion
                     
                    '                  If ColIndex = 3 Then
                    '                    .Columns(4).Text = ""
                    '                    .Columns(4).value = ""
                    '                    .Columns(12).Text = ""
                    '                    .Columns(12).value = ""
                    '                  End If
                     
                    .Columns(6).value = BuscarPrecio(IIf(Not IsNumeric(.Columns(3).value), .Columns(11).value, .Columns(3).value), IIf(Not IsNumeric(.Columns(4).value), Val(.Columns(12).value), Val(.Columns(4).value)), IIf(Option1(0).value, "L", "F"), IIf(Option2(0).value, "N", "A"))
                    
                    .Columns(1).value = IIf(Len(Trim$(.Columns(1).value)) <= 0, 0, .Columns(1).value) 'Cantidad
                    .Columns(7).value = 0
                    .Columns(8).value = 0
                    .Columns(9).value = .Columns(6).value
                    .Columns(10).value = Val(.Columns(6).value) * Val(.Columns(1).value)
                    
            End Select

        End If
        
        Call calcula(Index)
    End With

End Sub

Private Sub TDBGrid1_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)

    With TDBGrid1(Index)

        Select Case KeyCode

            Case 13, 9

                If oLstCotizacion.SinDetalle Then 'Cotización General
                    If .col = 0 Then
                        .col = 1
                    ElseIf .col = 1 Then
                        .col = 2
                    ElseIf TDBGrid1(Index).col = 2 Or TDBGrid1(Index).col = 3 Then
                        .col = 4
                    ElseIf TDBGrid1(Index).col = 4 Then
                        .col = 5
                    ElseIf TDBGrid1(Index).col = 5 Or TDBGrid1(Index).col = 6 Then
                        .col = 1
                    End If

                Else 'Cotización Desglosada

                    If .col = 0 Then
                        .col = 1
                    ElseIf .col = 1 Then
                        .col = 2
                    ElseIf .col = 2 Then
                        .col = 3
                    ElseIf .col = 3 Then
                        .col = 4
                    ElseIf .col = 4 Then
                        .col = 5
                    ElseIf .col = 5 Or TDBGrid1(Index).col = 6 Then
                        .col = 7
                    ElseIf .col = 7 Then
                        .col = 8
                    ElseIf .col = 8 Or TDBGrid1(Index).col = 9 Or TDBGrid1(Index).col = 10 Then
                        .col = 1
                    End If
                End If

            Case 38, 40, 37, 39 'Abajo, Izquierda, Derecha, Arriba
            
            Case 46 'Del

                If T2(0).Enabled Then
                    vPorAnticipo = True
                    T2(0).SetFocus
                    SendKeys "{ENTER}", False
                End If

                If T2(2).Enabled Then
                    vPorDescuento = True
                    T2(2).SetFocus
                    SendKeys "{ENTER}", False
                End If

                TDBGrid1(0).SetFocus
                SendKeys "{HOME}", False
        End Select

    End With

End Sub

Private Sub TDBGrid1_KeyPress(Index As Integer, KeyAscii As Integer)

    If oLstCotizacion.SinDetalle Then 'Cotización General

        Select Case TDBGrid1(Index).col

            Case 0, 1, 2, 3, 6 'Consecutivo, Familia Prenda, Composicion, Precio, Total
                KeyAscii = 0

            Case 4, 5 '% Adicional, Monto Adicional

                If InStr("0123456789.-", Chr(KeyAscii)) = 0 And KeyAscii <> 8 Then  'Solo admite números
                    KeyAscii = 0
                End If

        End Select

    Else 'Cotización Desglosada

        Select Case TDBGrid1(Index).col

            Case 0, 3, 4, 6, 9, 10 'Consecutivo, Familia Prenda, Composicion, Precio,Importe, Total
                KeyAscii = 0

            Case 1, 2 'Cantidad, Coordinado

                If InStr("0123456789", Chr(KeyAscii)) = 0 And KeyAscii <> 8 Then  'Solo admite números
                    KeyAscii = 0
                End If

            Case 7, 8 '% Adicional, Monto Adicional

                If InStr("0123456789.-", Chr(KeyAscii)) = 0 And KeyAscii <> 8 Then  'Solo admite números
                    KeyAscii = 0
                End If

        End Select

    End If
    
End Sub

Private Sub TDBGrid1_LostFocus(Index As Integer)
    'Consecutivos
End Sub

Private Sub Boton_Click(Index As Integer)

    Select Case Index

        Case 0
            guardar

        Case 1

            If oLstCotizacion.Boton = "N" Then
                Query = "Execute EliminarIdentityCotizacion " & oLstCotizacion.RegistroId
                
                Set mi_comando = New ADODB.Command
                registro = 0
                Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
            End If

            Unload Me
    End Select

End Sub

Private Sub combo1_Click(Index As Integer)

    If Index = 0 Then
        vGerenteId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
    ElseIf Index = 1 Then
        vClienteId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute BuscarAgente " & vClienteId, mi_conexion, mi_recordset, False, False)
        
        If Not mi_recordset.EOF Then
            vAgenteId = mi_recordset.Fields("AgenteId")
        Else
            vAgenteId = 0
        End If
        
    ElseIf Index = 2 Then
        vImpuestoId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
        calcula 0
    End If

End Sub

Private Sub combo1_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub T1_GotFocus(Index As Integer)

    With T1(Index)

        If Index = 0 Then
            'De esta forma evita que estos controles tomen el foco
            
            If TDBGrid1(0).Enabled Then
                TDBGrid1(0).SetFocus
            End If

        Else
            .SelStart = Len(.Text)
            .BackColor = FocoGanado
            .ForeColor = FocoGanadoLetra
        End If

    End With

End Sub

Private Sub T1_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)

    If Index = 2 Then
        PantallaCaptura "Observaciones", T1(2)
    ElseIf Index = 3 Then
        PantallaCaptura "Especificaciones", T1(3)
    End If

End Sub

Private Sub T1_MouseDown(Index As Integer, _
                         Button As Integer, _
                         Shift As Integer, _
                         x As Single, _
                         y As Single)

    If Index = 2 Then
        PantallaCaptura "Observaciones", T1(2)
    ElseIf Index = 3 Then
        PantallaCaptura "Especificaciones", T1(3)
    End If

End Sub

Private Sub T1_LostFocus(Index As Integer)

    With T1(Index)

        If Index = 0 Then
        
        Else
            .BackColor = FocoPerdido
            .ForeColor = FocoPerdidoLetra
            .Text = Trim(.Text)
        End If

    End With

End Sub

Private Sub T1_KeyPress(Index As Integer, KeyAscii As Integer)
    '    Select Case KeyAscii
    '        Case 13 'realiza los saltos entre los text´s box´s
    '            Select Case Index
    '                Case 1 To 2
    '                    T1(Index + 1).SetFocus
    '                Case 3
    '                    T2(0).SetFocus
    '            End Select
    '    End Select
End Sub

Private Sub T2_GotFocus(Index As Integer)

    With T2(Index)

        If Index = 4 Or Index = 5 Or Index = 6 Then
            'De esta forma evita que estos controles tomen el foco
            
            If TDBGrid1(0).Enabled Then
                TDBGrid1(0).SetFocus
            End If

        Else
            .SetSelection 0, Len(.Text)
            .BackColor = FocoGanado
            .ForeColor = FocoGanadoLetra
        End If

    End With

End Sub

Private Sub T2_LostFocus(Index As Integer)

    With T2(Index)

        If Index = 4 Or Index = 5 Or Index = 6 Then
        
        Else
            .BackColor = FocoPerdido
            .ForeColor = FocoPerdidoLetra
            .Text = Trim(.Text)
            
            If Index = 0 Then
                vPorAnticipo = True
            ElseIf Index = 1 Then
                vPorAnticipo = False
            End If
            
            If Index = 2 Then
                vPorDescuento = True
            ElseIf Index = 3 Then
                vPorDescuento = False
            End If
            
            Select Case Index

                Case 0 To 3
                    calcula 0
            End Select

        End If

    End With

End Sub

Private Sub T2_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                Case 0

                    If T2(2).Enabled Then
                        T2(2).SetFocus
                    End If

                Case 1

                    If T2(3).Enabled Then
                        T2(3).SetFocus
                    End If

                Case 2

                    If T2(0).Enabled Then
                        T2(0).SetFocus
                    End If

                Case 3

                    If T1(1).Enabled Then
                        T1(1).SetFocus
                    End If

            End Select
    End Select

End Sub

Private Sub Form_Activate()

    If vPantallaCaptura Then
        vPantallaCaptura = False

        Exit Sub

    End If
    
    Select Case oLstCotizacion.Boton

        Case "C" 'Consultar
            Consultar

        Case "E" 'Eliminar
            Eliminar

        Case "N" 'Nuevo
            Nuevo
    End Select
    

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
    
    ValoresIniciales 'Inicialización de variables
    Controles1 False 'Controles Principales
    
    Select Case oLstCotizacion.Boton

        Case "C", "E"

            If oLstCotizacion.SinDetalle Then
                ConfiguraGrid 0, True
            Else
                ConfiguraGrid 0, False
            End If

        Case "N"
            ConfiguraGrid 0, oLstCotizacion.SinDetalle
    End Select
    
    Linea.AddItem "Línea Ejecutiva y Casual Dama"
    Linea.AddItem "Línea Ejecutiva y Casual Caballero"
    Linea.AddItem "Línea Express"
    Linea.AddItem "Linea de Cubrebocas"
    Linea.AddItem "Línea de Salud"
    Linea.AddItem "Línea de Trabajo"
'    Linea.Text = "Línea Casual y Formal"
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
    
    If mi_recordset.State = 1 Then
        mi_recordset.Close
        Set mi_recordset = Nothing
    End If
    
    If mi_conexion.State = 1 Then
        mi_conexion.Close
        Set mi_conexion = Nothing
    End If
  
    Set Cotizaciones = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub ValoresIniciales()
    vImpuestoId = 0
    vGerenteId = 0
    vClienteId = 0
    vAgenteId = 0
    vSubTotalInicial = 0
    vClickSinDetalle = False
    
    dt1.value = Format(Now(), "dd/mm/yyyy")

    For xConta = Combo1.LBound To Combo1.UBound
        Combo1(xConta).Text = ""
    Next

    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next
  
    For xConta = T2.LBound To T2.UBound
        T2(xConta).Text = ""
    Next
  
    Option1(0).value = True
    Option2(0).value = True
    Option3(0).value = True
End Sub

Private Sub Controles1(Optional Activar As Boolean = True)
    dt1.Enabled = Activar
    
    For xConta = TDBGrid1.LBound To TDBGrid1.UBound
        TDBGrid1(xConta).Enabled = Activar
    Next
    
    For xConta = Combo1.LBound To Combo1.UBound
        Combo1(xConta).Enabled = Activar
    Next

    For xConta = T1.LBound To T1.UBound

        Select Case xConta

            Case 0
                T1(xConta).Locked = True
                T1(xConta).BackColor = CampoInactivo
                T1(xConta).ForeColor = CampoInactivoLetra

            Case Else
                T1(xConta).Enabled = Activar
                T1(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
                T1(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
        End Select

    Next

    For xConta = T2.LBound To T2.UBound

        Select Case xConta

            Case 4 To 7
                T2(xConta).ReadOnly = True
                T2(xConta).BackColor = CampoInactivo
                T2(xConta).ForeColor = CampoInactivoLetra

            Case Else
                T2(xConta).Enabled = Activar
                T2(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
                T2(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
        End Select

    Next

    For xConta = Option1.LBound To Option1.UBound
        Option1(xConta).Enabled = Activar
    Next

    For xConta = Option2.LBound To Option2.UBound
        Option2(xConta).Enabled = Activar
    Next
    
    For xConta = Option3.LBound To Option3.UBound
        Option3(xConta).Enabled = Activar
    Next

End Sub

''**********************************************************************************************************************
''**********************************************************************************************************************
''**********************************************************************************************************************

Private Sub LlenaCombo1(pIndice As Integer)

    If pIndice = 0 Then 'Gerente de ventas
        vGerenteId = 0
        xQuery = "Execute ComboGerentes"
    ElseIf pIndice = 1 Then 'Cliente
        vClienteId = 0
        xQuery = "Execute ComboClientes"
    ElseIf pIndice = 2 Then 'Impuesto
        vImpuestoId = 0
        xQuery = "Execute ComboImpuestos"
    End If

    With Combo1(pIndice)
        .Clear

        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)

        If pIndice = 0 Then
            .AddItem "Sin Definir"
            .ItemData(.NewIndex) = 0
        End If
        
        If Not mi_recordset.EOF Then

            Do While Not mi_recordset.EOF
                .AddItem Trim$(mi_recordset.Fields("Descripcion"))
                .ItemData(.NewIndex) = mi_recordset.Fields("CampoId")

                mi_recordset.MoveNext
            Loop

        End If

    End With

End Sub

Private Sub Nuevo()
    Controles1 True

    'Gerente de ventas

    LlenaCombo1 0
    Combo1(0).Text = "Sin Definir"

    'Cliente

    LlenaCombo1 1
    Combo1(1).Text = "Sin Definir"

    'Impuesto
    
    LlenaCombo1 2
    Combo1(2).Text = "Sin Definir"
    
    For xConta = T2.LBound To T2.UBound
        T2(xConta).Text = 0
    Next
    
    dt1.value = Format(Now(), "dd/mm/yyyy")

    If T1(1).Enabled Then
        T1(1).SetFocus
    End If
    
    'Crea un nuevo registro en la tabla TCotizacion
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute NuevoIdentityCotizacion", mi_conexion, mi_recordset, False, False)
        
    If Not mi_recordset.EOF Then
        oLstCotizacion.RegistroId = mi_recordset.Fields("Identity")
        T1(0).Text = oLstCotizacion.RegistroId
    Else
        oLstCotizacion.RegistroId = 0
    End If
        
'    T1(2).Text = "* El pago será de 50% anticipo, 50% a la entrega." _
'    & vbCrLf & "* El tiempo de entrega será de 45 días hábiles para un máximo de 50 personas y de 60 días hábiles para un número mayor; a partir del anticipo, toma de tallas, modelos y colores autorizados por uds." _
'    & vbCrLf & "* Los uniformes son sobre talla y no sobre medida." _
'    & vbCrLf & "* Los ajustes se entregaran en un máximo de 3 semanas a partir de su toma total" _
'    & vbCrLf & "* Para el tiempo de entrega no se contarán la semana santa y las dos ultimas semanas de Diciembre."
    
                  
    'Obtiene el Porcentaje de impuesto I.V.A.

    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarImpuesto 16", mi_conexion, mi_recordset, False, False)
    
    If Not mi_recordset.EOF Then
        Combo1(2).Text = mi_recordset.Fields("Descripcion")
        vImpuestoId = mi_recordset.Fields("ImpuestoId")
    Else
        Combo1(2).Text = mi_recordset.Fields("")
        vImpuestoId = 0
    End If
                  
    NuevainformacionPartidas
End Sub

Private Sub guardar()
    
    Call Consecutivos
    
    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    If Not ValidaCampos Then

        Exit Sub

    End If

    If oLstCotizacion.Boton = "N" Then
        'Guarda la información principal de la cotización
        
        xQuery = "Execute AgregarCotizacion "
        xQuery = xQuery & "" & oLstCotizacion.RegistroId & ","
        xQuery = xQuery & "" & vClienteId & ","
        xQuery = xQuery & "'" & dt1.value & "',"
        xQuery = xQuery & "" & vImpuestoId & ","
        xQuery = xQuery & "" & IIf(Option1(0).value, 1, 0) & ","
        xQuery = xQuery & "" & IIf(Option1(1).value, 1, 0) & ","
        xQuery = xQuery & "" & IIf(Option2(0).value, 1, 0) & ","
        xQuery = xQuery & "" & IIf(Option2(1).value, 1, 0) & ","
        xQuery = xQuery & "'" & T1(2).Text & "',"
        xQuery = xQuery & "'" & T1(1).Text & "',"
        xQuery = xQuery & "'" & T1(3).Text & "',"
        xQuery = xQuery & "" & vGerenteId & ","
        xQuery = xQuery & "" & vAgenteId & ","
        xQuery = xQuery & "'S',"
        xQuery = xQuery & "'" & oLstCotizacion.Usuario & "',"
        xQuery = xQuery & "" & T2(4).value & ","
        xQuery = xQuery & "" & T2(2).value & ","
        xQuery = xQuery & "" & T2(7).value & ","
        xQuery = xQuery & "" & (T2(4).value - T2(7).value) & ","
        xQuery = xQuery & "" & T2(5).value & ","
        xQuery = xQuery & "" & T2(6).value & ","
        xQuery = xQuery & "" & T2(0).value & ","
        xQuery = xQuery & "" & T2(1).value & ","

        If Option3(0).value Then 'Cotizacion General
            xQuery = xQuery & "'G'" & ","
        ElseIf Option3(1).value Then 'Cotizacion Desglozada
            xQuery = xQuery & "'D'" & ","
        End If
            xQuery = xQuery & "'" & txtNotaEsp.Text & "'" & ","
            xQuery = xQuery & "'" & Linea.Text & "'"
            
        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
        
        xQuery = "Execute ActualizarClienteCotizacion "
        xQuery = xQuery & "" & vClienteId & ","
        xQuery = xQuery & "'" & dt1.value & "',"
        xQuery = xQuery & "'" & dt1.value & "'"

        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
        
        'Guarda las partidas de la cotización
        
        registro = GuardarPartidas

        If registro > 0 Then
            MsgBox "Se ha agregado el registro", Box_Informacion
        End If

    ElseIf oLstCotizacion.Boton = "C" Then
        'Actualiza la información principal de la cotización
        
        xQuery = "Execute ActualizarCotizacion "
        xQuery = xQuery & "" & oLstCotizacion.RegistroId & ","
        xQuery = xQuery & "" & vClienteId & ","
        xQuery = xQuery & "'" & dt1.value & "',"
        xQuery = xQuery & "" & vImpuestoId & ","
        xQuery = xQuery & "" & IIf(Option1(0).value, 1, 0) & ","
        xQuery = xQuery & "" & IIf(Option1(1).value, 1, 0) & ","
        xQuery = xQuery & "" & IIf(Option2(0).value, 1, 0) & ","
        xQuery = xQuery & "" & IIf(Option2(1).value, 1, 0) & ","
        xQuery = xQuery & "'" & T1(2).Text & "',"
        xQuery = xQuery & "'" & T1(1).Text & "',"
        xQuery = xQuery & "'" & T1(3).Text & "',"
        xQuery = xQuery & "" & vGerenteId & ","
        xQuery = xQuery & "" & vAgenteId & ","
        xQuery = xQuery & "'" & oLstCotizacion.Usuario & "',"
        xQuery = xQuery & "" & T2(4).value & ","
        xQuery = xQuery & "" & T2(2).value & ","
        xQuery = xQuery & "" & T2(7).value & ","
        xQuery = xQuery & "" & (T2(4).value - T2(7).value) & ","
        xQuery = xQuery & "" & T2(5).value & ","
        xQuery = xQuery & "" & T2(6).value & ","
        xQuery = xQuery & "" & T2(0).value & ","
        xQuery = xQuery & "" & T2(1).value & ","

       If Option3(0).value Then 'Cotizacion General
            xQuery = xQuery & "'G'" & ","
        ElseIf Option3(1).value Then 'Cotizacion Desglozada
            xQuery = xQuery & "'D'" & ","
        End If
            xQuery = xQuery & "'" & txtNotaEsp.Text & "'" & ","
            xQuery = xQuery & "'" & Linea.Text & "'"


        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

        xQuery = "Execute ActualizarClienteCotizacion "
        xQuery = xQuery & "" & vClienteId & ","
        xQuery = xQuery & "'" & dt1.value & "',"
        xQuery = xQuery & "'" & vFechaCotizacionAnt & "'"

        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

        'Elimina partidas anterior de la cotización
        
        xQuery = "Execute EliminarCotizacionDetalle " & oLstCotizacion.RegistroId
            
        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
        
        'Guarda las partidas de la cotización
        
        registro = GuardarPartidas

        If registro > 0 Then
            MsgBox "El registro se ha actualizado", Box_Informacion
        End If
    End If

    Unload Me

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Guardando Información"
    Err.Clear
End Sub

Private Function GuardarPartidas() As Integer

    With mi_recordsetDesc
        .MoveFirst
    
        Do While Not .EOF

            If oLstCotizacion.SinDetalle Then 'Cotización General
                xQuery = "Execute AgregarCotizacionSinDetalle "
                xQuery = xQuery & "" & oLstCotizacion.RegistroId & ","
                xQuery = xQuery & "" & IIf(.Fields("Consecutivo") = "", 0, .Fields("Consecutivo")) & ","
                xQuery = xQuery & "'" & IIf(.Fields("Prenda") = "", "", .Fields("Prenda")) & "',"
                xQuery = xQuery & "'" & IIf(.Fields("Composicion") = "", "", .Fields("Composicion")) & "',"
                xQuery = xQuery & "" & IIf(.Fields("Precio") = "", 0, .Fields("Precio")) & ","
                xQuery = xQuery & "" & IIf(.Fields("PorcAdic") = "", 0, .Fields("PorcAdic")) & ","
                xQuery = xQuery & "" & IIf(.Fields("MontAdic") = "", 0, .Fields("MontAdic")) & ","
                xQuery = xQuery & "" & IIf(.Fields("Total") = "", 0, .Fields("Total")) & ","
                xQuery = xQuery & "" & IIf(.Fields("FamPrendaId") = "", 0, .Fields("FamPrendaId")) & ","
                xQuery = xQuery & "" & IIf(.Fields("FamComposicionId") = "", 0, .Fields("FamComposicionId")) & ""
    
                Error = False
                registro = 0
                Set mi_comando = Nothing
                Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            Else 'Cotización Desglosada
                xQuery = "Execute AgregarCotizacionConDetalle "
                xQuery = xQuery & "" & oLstCotizacion.RegistroId & ","
                xQuery = xQuery & "" & IIf(.Fields("Consecutivo") = "", 0, .Fields("Consecutivo")) & ","
                xQuery = xQuery & "" & IIf(.Fields("Cantidad") = "", 0, .Fields("Cantidad")) & ","
                xQuery = xQuery & "" & IIf(.Fields("Coordinado") = "", 0, .Fields("Coordinado")) & ","
                xQuery = xQuery & "'" & IIf(.Fields("Prenda") = "", "", .Fields("Prenda")) & "',"
                xQuery = xQuery & "'" & IIf(.Fields("Composicion") = "", "", .Fields("Composicion")) & "',"
                xQuery = xQuery & "'" & IIf(.Fields("Especificacion") = "", "", .Fields("Especificacion")) & "',"
                xQuery = xQuery & "" & IIf(.Fields("Precio") = "", 0, .Fields("Precio")) & ","
                xQuery = xQuery & "" & IIf(.Fields("PorcAdic") = "", 0, .Fields("PorcAdic")) & ","
                xQuery = xQuery & "" & IIf(.Fields("MontAdic") = "", 0, .Fields("MontAdic")) & ","
                xQuery = xQuery & "" & IIf(.Fields("Importe") = "", 0, .Fields("Importe")) & ","
                xQuery = xQuery & "" & IIf(.Fields("Total") = "", 0, .Fields("Total")) & ","
                xQuery = xQuery & "" & IIf(.Fields("FamPrendaId") = "", 0, .Fields("FamPrendaId")) & ","
                xQuery = xQuery & "" & IIf(.Fields("FamComposicionId") = "", 0, .Fields("FamComposicionId")) & ""
                
                Error = False
                registro = 0
                Set mi_comando = Nothing
                Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            End If
        
            .MoveNext
        Loop

    End With
    
    GuardarPartidas = registro
End Function

Private Function ValidaCampos() As Boolean

    Dim xMsjValidacion As String

    'En caso de que el cliente no tenga ligado el agente
    
    '    If vAgenteId = 0 Then
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarAgente " & vClienteId, mi_conexion, mi_recordset, False, False)
        
    If Not mi_recordset.EOF Then
        vAgenteId = mi_recordset.Fields("AgenteId")
    Else
        vAgenteId = 0
    End If

    '    End If
    
    xMsjValidacion = ""

    'Verifica que las partidas tengan capturada información en las columnas Cantidad y Coordinado
    
    '    If Not oLstCotizacion.SinDetalle Then
    '        If TDBGrid1(0).ApproxCount > 0 Then
    '            For xConta = 0 To TDBGrid1(0).ApproxCount - 1
    '                TDBGrid1(0).ROW = xConta
    '
    '                .Columns(1).value = IIf(Len(Trim$(.Columns(1).value)) <= 0, 0, .Columns(1).value) 'Cantidad
    '                .Columns(2).value = IIf(Len(Trim$(.Columns(2).value)) <= 0, 0, .Columns(2).value) 'Coordinado
    '
    '            Next
    '        Else
    '
    '        End If
    '    End If

    'Valida la información del formulario

    If Len(Trim(T2(0).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida para la cotización: " & Chr(10) & Chr(10) & "% Anticipo"

        If T2(0).Enabled Then
            T2_GotFocus 0
            T2(0).SetFocus
        End If

    ElseIf Len(Trim(T2(1).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida para la cotización: " & Chr(10) & Chr(10) & "Monto Anticipo"

        If T2(1).Enabled Then
            T2_GotFocus 1
            T2(1).SetFocus
        End If

    ElseIf Len(Trim(T2(2).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida para la cotización: " & Chr(10) & Chr(10) & "% Descuento"

        If T2(2).Enabled Then
            T2_GotFocus 2
            T2(2).SetFocus
        End If

    ElseIf Len(Trim(T2(3).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida para la cotización: " & Chr(10) & Chr(10) & "Monto Descuento"

        If T2(3).Enabled Then
            T2_GotFocus 3
            T2(3).SetFocus
        End If

    ElseIf (Len(Trim(Combo1(0).Text)) <= 0) Or (LCase(Trim(Combo1(0).Text)) = "sin definir") Then
        xMsjValidacion = "Información Requerida para la cotización: " & Chr(10) & Chr(10) & "Gerente Ventas"

        If Combo1(0).Enabled Then
            Combo1(0).SetFocus
        End If

    ElseIf (Len(Trim(Combo1(1).Text)) <= 0) Or (LCase(Trim(Combo1(1).Text)) = "sin definir") Then
        xMsjValidacion = "Información Requerida para la cotización: " & Chr(10) & Chr(10) & "Cliente"

        If Combo1(1).Enabled Then
            Combo1(1).SetFocus
        End If

    ElseIf (Len(Trim(Combo1(2).Text)) <= 0) Or (LCase(Trim(Combo1(2).Text)) = "sin definir") Then
        xMsjValidacion = "Información Requerida para la cotización: " & Chr(10) & Chr(10) & "% I.V.A."

        If Combo1(2).Enabled Then
            Combo1(2).SetFocus
        End If

    ElseIf T2(6).value <= 0 Then
        xMsjValidacion = "Información Requerida para la cotización: " & Chr(10) & Chr(10) & "Total Cotización debe de ser mayor a cero"

    End If
    
    If xMsjValidacion = "" Then
        ValidaCampos = True
    Else
        MsgBox xMsjValidacion, Box_Exclamacion, "Validación de Información"
        ValidaCampos = False
    End If

End Function

Private Sub Consultar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Controles1 True
    LlenaCombo1 0 'Gerente de ventas
    LlenaCombo1 1 'Cliente
    LlenaCombo1 2 'Impuesto

    MuestraInformacionCotizacion
    MuestraInformacionPartidas

    If mi_recordsetDesc.EOF Then
        NuevainformacionPartidas
    End If
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Consultando Información"
    Err.Clear
End Sub

Private Sub Eliminar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Consultar
    Controles1 False
    Boton(0).Enabled = False
    Boton(1).Enabled = False

    If MsgBox("¿ Esta seguro(a) de eliminar la cotización ?", Box_Pregunta) = vbNo Then
        Unload Me

        Exit Sub

    End If

    xQuery = "Execute EliminarCotizacion " & oLstCotizacion.RegistroId & ",'" & oLstCotizacion.Usuario & "'"

    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

    If registro > 0 Then
        MsgBox "Se ha eliminado la cotización", Box_Informacion
    End If

    Unload Me

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Eliminando Información"
    Err.Clear
End Sub

Private Sub PantallaCaptura(pTitulo As String, pObs As TextBox)
    'Crea la instancia del objeto que contendrá información del textbox seleccionado
    
    Set oObs = New cObservaciones

    oObs.TituloVentana = pTitulo

    If Trim(pObs.Text) = "." Then
        oObs.Texto = ""
    Else
        oObs.Texto = Trim(pObs.Text)
    End If
    
    CapturaObs.Show vbModal
    pObs.Text = oObs.Texto

    Set oObs = Nothing 'Quita el objeto de la memoria
    
    vPantallaCaptura = True
End Sub

Private Sub ConfiguraGrid(pIndice As Integer, _
                          pSinDetalle As Boolean, _
                          Optional pNuevo As Boolean = True, _
                          Optional pModificar As Boolean = True, _
                          Optional pEliminar As Boolean = True)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Dim vTotalColumnsSplit0 As Integer

    Dim vTotalColumnasGrid  As Integer
    
    'Indica cuantas columnas serán utilizadas en el split 0
    
    If pSinDetalle Then
        vTotalColumnsSplit0 = 7
        vTotalColumnasGrid = 9
    Else
        vTotalColumnsSplit0 = 11
        vTotalColumnasGrid = 13
    End If
    
    'Eliminar Columnas
    
    For xConta = (TDBGrid1(pIndice).Columns.count - 1) To 0 Step -1
        TDBGrid1(pIndice).Columns.Remove xConta
    Next
    
    'Agrega Columnas
    
    Dim vColumna As TrueOleDBGrid70.Column
    
    For xConta = 0 To (vTotalColumnasGrid - 1)
        Set vColumna = TDBGrid1(pIndice).Columns.Add(xConta)
    Next
    
    With TDBGrid1(pIndice) 'Configuración para todos los grids que se encuentren en este formulario
        .Visible = True
        .AllowAddNew = pNuevo
        .AllowArrows = True
        .AllowDelete = pEliminar
        .AllowUpdate = pModificar
        .AllowColMove = False
        .AllowColSelect = False
        .AllowRowSelect = True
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
        '.HeadLines = 2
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
        
        'configura la celda activa
        
        .MarqueeStyle = dbgHighlightCell
        .HighlightRowStyle.BackColor = &H80FF80 'Verde
        .HighlightRowStyle.ForeColor = &H0& 'Negro

        'Esta dos líneas sirven para cambiar el pautado en el grid
        
        .AlternatingRowStyle = True
        .EvenRowStyle.BackColor = &HE0D3C5
        .EvenRowStyle.ForeColor = &H0& 'Negro
        
        'Configura la linea horizontal que aparece para el registro activo
        
        '.Splits(0).MarqueeStyle = dbgHighlightRow
        '.HighlightRowStyle.BackColor = &HFFFFFF 'Blanco
        '.HighlightRowStyle.ForeColor = &H0& 'Negro
        
        'Configura el tipo y color de la líneas horizontales de separacion de registros
        
        .RowDividerColor = &HDAC5AD 'azul fuerte
        .RowDividerStyle = dbgLightGrayLine
        
        'activa un split dinamico
        
        .Splits(0).AllowSizing = True
        
        'Permite ampliar a 2 lineas por registro
        
        'TDBGrid1(xIndice).RowHeight = TDBGrid1(xIndice).RowHeight * 2
        .RowHeight = 0 'Pone a una sola línea por registro
        
    End With
    
    '**********************************************************************************************************
    'Configura los splits que se utilizaran en el grid
    
    With TDBGrid1(pIndice)
        'Crea el objeto Split

        '        Dim s As TrueOleDBGrid70.Split
        '        Set s = .Splits.Add(0)
        '
        'Oculta todas las columnas
        
        Dim c    As TrueOleDBGrid70.Column

        Dim Cols As TrueOleDBGrid70.Columns

        Set Cols = .Splits(0).Columns

        For Each c In Cols

            c.Visible = False
        Next c

        'split 0
        For xConta = 0 To vTotalColumnsSplit0 - 1
            Cols(xConta).Visible = True
        Next

        'Configura el split 0, inmoviliza las columnas y no permite su redimension

        '        .Splits(0).SizeMode = dbgNumberOfColumns

        'split 0
        .Splits(0).Size = vTotalColumnsSplit0 + 1

        .Splits(0).AllowSizing = False
        '
        '        'Establece que columnas no serán visibles en el split secundario
        '
        '        Set Cols = .Splits(1).Columns
        '
        '        For xConta = 0 To vTotalColumnsSplit0 - 1
        '            Cols(xConta).Visible = False
        '        Next
        '
        'Configura el icono de seleccion de registros

        .Splits(0).RecordSelectors = True
        .Splits(0).RecordSelectorStyle.BackColor = &HDAC5AD 'rojo
        .Splits(0).RecordSelectorStyle.ForeColor = &HFF& 'negro
        .Splits(0).RecordSelectorWidth = 300
        '        .Splits(1).RecordSelectors = False

    End With

    '**********************************************************************************************************

    With TDBGrid1(pIndice)

        For xConta = 0 To .Columns.count - 1 'No permite que el usuario cambie la anchura de la columnas
            .Columns(xConta).AllowSizing = False
            .Columns(xConta).Visible = False
        Next

    End With

    '------------------------------------------------------------------------------------------------------
    'columnas del Split 0
    
    If pSinDetalle Then 'Cotización General
        TDBGrid1(pIndice).HeadLines = 2
        
        With TDBGrid1(pIndice).Splits(0).Columns(0)
            .Caption = "": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
            .DataField = "Consecutivo": .Alignment = dbgRight: .DefaultValue = "": .WrapText = False
            .Width = 500: .NumberFormat = "": .Visible = True: .Locked = True
        End With
        
        With TDBGrid1(pIndice).Splits(0).Columns(1)
            .Caption = "Prenda": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
            .DataField = "Prenda": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 2300: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 50
            '            .ValueItems.Presentation = dbgComboBox: .ValueItems.Translate = True
        End With
    
        With TDBGrid1(pIndice).Splits(0).Columns(2)
            .Caption = "Composición": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
            .DataField = "Composicion": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 2300: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 50
            '            .ValueItems.Presentation = dbgComboBox: .ValueItems.Translate = True
        End With
    
        With TDBGrid1(pIndice).Splits(0).Columns(3)
            .Caption = "Precio Unitario Inicial": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
            .DataField = "Precio": .Alignment = dbgRight: .DefaultValue = "": .WrapText = False
            .Width = 1500: .NumberFormat = "###,###,##0.00": .Visible = True: .Locked = True
        End With
    
        With TDBGrid1(pIndice).Splits(0).Columns(4)
            .Caption = "% Adicional": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
            .DataField = "PorcAdic": .Alignment = dbgRight: .DefaultValue = "": .WrapText = False
            .Width = 1000: .NumberFormat = "##0.00": .Visible = True: .Locked = False: .DataWidth = 6
        End With
    
        With TDBGrid1(pIndice).Splits(0).Columns(5)
            .Caption = "Monto Adicional": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
            .DataField = "MontAdic": .Alignment = dbgRight: .DefaultValue = "": .WrapText = False
            .Width = 1500: .NumberFormat = "###,###,##0.00": .Visible = True: .Locked = False: .DataWidth = 14
        End With
    
        With TDBGrid1(pIndice).Splits(0).Columns(6)
            .Caption = "Precio Unitario Final": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
            .DataField = "Total": .Alignment = dbgRight: .DefaultValue = "": .WrapText = False
            .Width = 1400: .NumberFormat = "###,###,##0.00": .Visible = True: .Locked = True
        End With
        
        With TDBGrid1(pIndice).Splits(0).Columns(7)
            .Caption = "FamPrendaId": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
            .DataField = "FamPrendaId": .Alignment = dbgRight: .DefaultValue = "": .WrapText = False
            .Width = 1500: .NumberFormat = "": .Visible = False
        End With
    
        With TDBGrid1(pIndice).Splits(0).Columns(8)
            .Caption = "FamComposicionId": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
            .DataField = "FamComposicionId": .Alignment = dbgRight: .DefaultValue = "": .WrapText = False
            .Width = 1500: .NumberFormat = "": .Visible = False
        End With
        
    Else 'Cotización Desglosada
        TDBGrid1(pIndice).HeadLines = 3
        
        With TDBGrid1(pIndice).Splits(0).Columns(0)
            .Caption = "": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
            .DataField = "Consecutivo": .Alignment = dbgRight: .DefaultValue = "": .WrapText = False
            .Width = 500: .NumberFormat = "": .Visible = True: .Locked = True
        End With
    
        With TDBGrid1(pIndice).Splits(0).Columns(1)
            .Caption = "Cantidad": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
            .DataField = "Cantidad": .Alignment = dbgRight: .DefaultValue = "": .WrapText = False
            .Width = 800: .NumberFormat = "#####0": .Visible = True: .Locked = False: .DataWidth = 6
        End With
    
        With TDBGrid1(pIndice).Splits(0).Columns(2)
            .Caption = "Coordinado": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
            .DataField = "Coordinado": .Alignment = dbgRight: .DefaultValue = "": .WrapText = False
            .Width = 900: .NumberFormat = "#0": .Visible = True: .Locked = False: .DataWidth = 2
        End With
        
        With TDBGrid1(pIndice).Splits(0).Columns(3)
            .Caption = "Prenda": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
            .DataField = "Prenda": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 2300: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 50
            '            .ValueItems.Presentation = dbgComboBox: .ValueItems.Translate = True
        End With
    
        With TDBGrid1(pIndice).Splits(0).Columns(4)
            .Caption = "Composición": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
            .DataField = "Composicion": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 2300: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 50
            '            .ValueItems.Presentation = dbgComboBox: .ValueItems.Translate = True
        End With
    
        With TDBGrid1(pIndice).Splits(0).Columns(5)
            .Caption = "Especificacion": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
            .DataField = "Especificacion": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 2500: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 50
        End With
    
        With TDBGrid1(pIndice).Splits(0).Columns(6)
            .Caption = "Precio Unitario Inicial": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
            .DataField = "Precio": .Alignment = dbgRight: .DefaultValue = "": .WrapText = True
            .Width = 950: .NumberFormat = "###,###,##0.00": .Visible = True: .Locked = True
        End With
    
        With TDBGrid1(pIndice).Splits(0).Columns(7)
            .Caption = "% Adicional": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
            .DataField = "PorcAdic": .Alignment = dbgRight: .DefaultValue = "": .WrapText = False
            .Width = 1000: .NumberFormat = "##0.00": .Visible = True: .Locked = False: .DataWidth = 6
        End With
    
        With TDBGrid1(pIndice).Splits(0).Columns(8)
            .Caption = "Monto Adicional": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
            .DataField = "MontAdic": .Alignment = dbgRight: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = "###,###,##0.00": .Visible = True: .Locked = False: .DataWidth = 14
        End With
    
        With TDBGrid1(pIndice).Splits(0).Columns(9)
            .Caption = "Precio Unitario Final": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
            .DataField = "Importe": .Alignment = dbgRight: .DefaultValue = "": .WrapText = True
            .Width = 950: .NumberFormat = "###,###,##0.00": .Visible = True: .Locked = True
        End With
    
        With TDBGrid1(pIndice).Splits(0).Columns(10)
            .Caption = "Importe": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
            .DataField = "Total": .Alignment = dbgRight: .DefaultValue = "": .WrapText = False
            .Width = 1100: .NumberFormat = "###,###,##0.00": .Visible = True: .Locked = True
        End With
        
        With TDBGrid1(pIndice).Splits(0).Columns(11)
            .Caption = "FamPrendaId": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
            .DataField = "FamPrendaId": .Alignment = dbgRight: .DefaultValue = "": .WrapText = False
            .Width = 1500: .NumberFormat = "": .Visible = False
        End With
    
        With TDBGrid1(pIndice).Splits(0).Columns(12)
            .Caption = "FamComposicionId": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
            .DataField = "FamComposicionId": .Alignment = dbgRight: .DefaultValue = "": .WrapText = False
            .Width = 1500: .NumberFormat = "": .Visible = False
        End With
        
    End If

    '**********************************************************************************************************
    'Llena los combos que se encuentra en el grid
    
    Call LlenaCombo(0)
    
    If pSinDetalle Then 'Cotización General
        '        LlenaComboGrid 0, 1 'Familia Prenda
        '        LlenaComboGrid 0, 2 'Familia Composición
    Else 'Cotización Desglosada
        '        LlenaComboGrid 0, 3 'Familia Prenda
        '        LlenaComboGrid 0, 4 'Familia Composición
    End If

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "ConfiguraGrid"
    Err.Clear
End Sub

Private Sub LlenaComboGrid(pIndice As Integer, pColumna As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Dim vItem As New TrueOleDBGrid70.ValueItem
    
    Select Case pColumna

        Case 1, 3 'Familia Prenda
            xQuery = "Execute ComboFamPrendas"

        Case 2, 4 'Familia Composición
            xQuery = "Execute ComboFamComposicionTelas "
    End Select
    
    Error = False
    Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)

    If Not mi_recordset.EOF Then

        With TDBGrid1(pIndice).Splits(0).Columns(pColumna)
            .ValueItems.Clear
            .ValueItems.MaxComboItems = mi_recordset.RecordCount

            Do While Not mi_recordset.EOF
                vItem.DisplayValue = Trim$(mi_recordset.Fields("Descripcion"))
                vItem.value = mi_recordset.Fields("CampoId")
                .ValueItems.Add vItem

                mi_recordset.MoveNext
            Loop

        End With

    End If

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "LlenaComboGrid"
    Err.Clear
End Sub

Private Sub MuestraInformacionCotizacion()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Error = False
    Call usersesion.Consulta("Execute BuscarCotizacion " & oLstCotizacion.RegistroId, mi_conexion, mi_recordset, Error, False)

    With mi_recordset

        If Not .EOF Then
            Option3(0).value = IIf(.Fields("TipoCotizacion") = "G", True, False)
            Option3(1).value = IIf(.Fields("TipoCotizacion") = "D", True, False)
            Option1(0).value = .Fields("PLocall")
            Option1(1).value = .Fields("PForaneo")
            Option2(0).value = .Fields("PNuevos")
            Option2(1).value = .Fields("PAnteriores")
            
            T1(0).Text = .Fields("CotizacionId")
            T1(1).Text = .Fields("Titulo")
            
            T1(3).Text = .Fields("Especificaciones")
            dt1.value = .Fields("FCotizacion")
            vFechaCotizacionAnt = .Fields("FCotizacion")
            Combo1(0).Text = .Fields("Gerente")
            vGerenteId = .Fields("GerenteId")
            Combo1(1).Text = .Fields("Cliente")
            vClienteId = .Fields("ClienteId")
            vAgenteId = .Fields("AgenteId")
            Combo1(2).Text = .Fields("Impuesto")
            vImpuestoId = .Fields("ImpuestoId")
            T2(0).value = .Fields("CantPorcAnti")
            T2(1).value = .Fields("CantMontAnti")
            T2(2).value = .Fields("CantPorcDesc")
            T2(3).value = .Fields("CantMontDesc")
            T2(4).value = .Fields("SubTotalInicial")
            T2(5).value = .Fields("Iva")
            T2(6).value = .Fields("Total")
            T2(7).value = .Fields("CantMontDesc")
            txtNotaEsp.Text = .Fields("NotaEspecial")
            Linea.Text = .Fields("Linea")
            T1(2).Text = .Fields("Observaciones")
            If .Fields("TipoCotizacion") = "D" Then
            txtNotaEsp.Visible = True
            Label12.Visible = True
            
            
            Else
            txtNotaEsp.Visible = False
            Label12.Visible = False
            
            End If
            
        End If

    End With

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Muestra Informacion Cotizacion"
    Err.Clear
End Sub

Private Sub NuevainformacionPartidas()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    'Crea la estructura para un recordset desconectado que posteriormente se enlazará con el grid
            
    RecordsetDesconectado

    If oLstCotizacion.SinDetalle Then
        mi_recordsetDesc.AddNew Array("Consecutivo", "Prenda", "Composicion", "Precio", "PorcAdic", "MontAdic", "Total", "FamPrendaId", "FamComposicionId"), Array("", "", "", 0, 0, 0, 0, 0, 0)
    Else
        mi_recordsetDesc.AddNew Array("Consecutivo", "Cantidad", "Coordinado", "Prenda", "Composicion", "Especificacion", "Precio", "PorcAdic", "MontAdic", "Importe", "Total", "FamPrendaId", "FamComposicionId"), Array("", 0, 0, "", "", "", 0, 0, 0, 0, 0, 0, 0)
    End If

    'Establece la conexion de recordset desconectado con el truedbgrid
    
    Set TDBGrid1(0).DataSource = mi_recordsetDesc
    Set mi_recordsetClon = mi_recordsetDesc.Clone
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "NuevainformacionPartidas"
    Err.Clear
End Sub

Private Sub MuestraInformacionPartidas()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    'Crea la estructura para un recordset desconectado que posteriormente se enlazará con el grid
            
    RecordsetDesconectado

    'Obtiene las partidas de la cotización
    
    Error = False
    
    
    
    Call usersesion.Consulta("Execute BuscarCotizacionDetalle " & oLstCotizacion.RegistroId, mi_conexion, mi_recordset, Error, False)
    
    With mi_recordset

        If Not .EOF Then
            'Agrega las partidas del detalle
            
            Do While Not .EOF

                If oLstCotizacion.SinDetalle Then
                    mi_recordsetDesc.AddNew Array("Consecutivo", "Prenda", "Composicion", "Precio", "PorcAdic", "MontAdic", "Total", "FamPrendaId", "FamComposicionId"), Array(.Fields("Consecutivo"), .Fields("Prenda"), .Fields("Composicion"), .Fields("PUnitario"), .Fields("PorcAdic"), .Fields("MontAdic"), .Fields("Total"), .Fields("FamPrendaId"), .Fields("FamComposicionId"))
                Else
                    mi_recordsetDesc.AddNew Array("Consecutivo", "Cantidad", "Coordinado", "Prenda", "Composicion", "Especificacion", "Precio", "PorcAdic", "MontAdic", "Importe", "Total", "FamPrendaId", "FamComposicionId"), Array(.Fields("Consecutivo"), .Fields("Cantidad"), .Fields("Coordinado"), .Fields("Prenda"), .Fields("Composicion"), .Fields("Especificacion"), .Fields("PUnitario"), .Fields("PorcAdic"), .Fields("MontAdic"), .Fields("Importe"), .Fields("Total"), .Fields("FamPrendaId"), .Fields("FamComposicionId"))
                End If

                .MoveNext
            Loop

        End If
        
        'Establece la conexion de recordset desconectado con el truedbgrid
            
        Set TDBGrid1(0).DataSource = mi_recordsetDesc
        Set mi_recordsetClon = mi_recordsetDesc.Clone
    End With

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Muestra Informacion Partidas"
    Err.Clear
End Sub

Private Sub RecordsetDesconectado()
    Set mi_recordsetDesc = New ADODB.Recordset
    
    'Define los campos utilizado en el recordset desconectado
        
    With mi_recordsetDesc.Fields

        If oLstCotizacion.SinDetalle Then
            .Append "Consecutivo", adBSTR
            .Append "Prenda", adBSTR
            .Append "Composicion", adBSTR
            .Append "Precio", adCurrency
            .Append "PorcAdic", adCurrency
            .Append "MontAdic", adCurrency
            .Append "Total", adCurrency
            .Append "FamPrendaId", adInteger
            .Append "FamComposicionId", adInteger
        Else
            .Append "Consecutivo", adBSTR
            .Append "Cantidad", adInteger
            .Append "Coordinado", adInteger
            .Append "Prenda", adBSTR
            .Append "Composicion", adBSTR
            .Append "Especificacion", adBSTR
            .Append "Precio", adCurrency
            .Append "PorcAdic", adCurrency
            .Append "MontAdic", adCurrency
            .Append "Importe", adCurrency
            .Append "Total", adCurrency
            .Append "FamPrendaId", adInteger
            .Append "FamComposicionId", adInteger
        End If

    End With
    
    'Abre el recordset desconectado

    mi_recordsetDesc.Open
End Sub

Private Sub Consecutivos()
    xConta = 0
    mi_recordsetDesc.MoveFirst
  
    Do While Not mi_recordsetDesc.EOF
        xConta = xConta + 1
        mi_recordsetDesc.Update "Consecutivo", xConta
        mi_recordsetDesc.MoveNext
    Loop

End Sub

Private Function BuscarPrecio(pPrendaId As Integer, _
                              pComposicionId As Integer, _
                              pTipoPrecio As String, _
                              pPrecio As String) As Variant

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Set mi_recordset = New ADODB.Recordset
    
    Call usersesion.Consulta("Execute BuscarPrecioCotizacion " & pPrendaId & "," & pComposicionId & ",'" & pTipoPrecio & "','" & pPrecio & "'", mi_conexion, mi_recordset, False, False)
        
    If Not mi_recordset.EOF Then
        BuscarPrecio = mi_recordset.Fields("PrecioPrenda")
    Else
        BuscarPrecio = 0
    End If
    
    Exit Function

EtiquetaError:
    Err.Clear
    BuscarPrecio = 0
End Function

Private Sub calcula(pIndice As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    With TDBGrid1(pIndice).Splits(0)
        With oLstCotizacion
            .SubTotalInicial = 0
            .MontoAnticipo = 0
            .MontoDescuento = 0
            .SubTotal = 0
            .Iva = 0
            .Total = 0
        End With
        
        '**************************************************************************************************************
        'Calcula el SubTotal proveniente de las partidas de la cotización
        'Este calculo se almacena en el campo TCotizacion.SubTotalInicial
        
        mi_recordsetClon.MoveFirst

        Do While Not mi_recordsetClon.EOF
            oLstCotizacion.SubTotalInicial = oLstCotizacion.SubTotalInicial + Redondea(Val(mi_recordsetClon.Fields("Total")))
            mi_recordsetClon.MoveNext
        Loop
           
        '**************************************************************************************************************
        'El calculo del descuento se realiza sobre el subtotalinicial de la cotización
        
        T2(2).value = IIf(Len(Trim$(T2(2).value)) <= 0, 0, T2(2).value) '% Descuento
        T2(3).value = IIf(Len(Trim$(T2(3).value)) <= 0, 0, T2(3).value) 'Monto Descuento
    
        If vPorDescuento Then
            T2(3).value = Redondea(oLstCotizacion.SubTotalInicial * (T2(2).value / 100))
        Else
            T2(2).value = CalcularPorcentaje(T2(3).value, oLstCotizacion.SubTotalInicial)
        End If
    
        oLstCotizacion.PorcentajeDescuento = T2(2).value
        oLstCotizacion.MontoDescuento = T2(3).value
        
        '**************************************************************************************************************
        'Muestra en pantalla los importes
        
        With oLstCotizacion
            .SubTotal = .SubTotalInicial - .MontoDescuento
            
            'Obtiene el Porcentaje de impuesto I.V.A.
        
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute BuscarImpuesto " & vImpuestoId, mi_conexion, mi_recordset, False, False)
            
            If Not mi_recordset.EOF Then
                .Iva = Redondea(.SubTotal * (mi_recordset.Fields("Porcentaje") / 100))
            Else
                .Iva = 0
            End If
            
            .Total = .SubTotal + .Iva
            
            T2(4).value = .SubTotalInicial
            T2(7).value = oLstCotizacion.MontoDescuento
            T2(5).value = .Iva
            T2(6).value = .Total
        End With
        
        '**************************************************************************************************************
        'El calculo del anticipo se realiza sobre el total de la cotización
    
        T2(0).value = IIf(Len(Trim$(T2(0).value)) <= 0, 0, T2(0).value) '% Anticipo
        T2(1).value = IIf(Len(Trim$(T2(1).value)) <= 0, 0, T2(1).value) 'Monto Anticipo
    
        If vPorAnticipo Then
            T2(1).value = Redondea(oLstCotizacion.Total * (T2(0).value / 100))
        Else
            T2(0).value = CalcularPorcentaje(T2(1).value, oLstCotizacion.Total)
        End If
    
        oLstCotizacion.PorcentajeAnticipo = T2(0).value
        oLstCotizacion.MontoAnticipo = T2(1).value
    End With

    Exit Sub

EtiquetaError:
    Err.Clear
End Sub

Private Sub RecalculaPrecios()
    '    If CompruebaError Then
    '        On Error GoTo EtiquetaError
    '    End If
    '
    '    If TDBGrid1(0).ApproxCount > 0 Then
    '        For xConta = 0 To TDBGrid1(0).ApproxCount - 1
    '            TDBGrid1(0).ROW = xConta
    '
    '            If oLstCotizacion.SinDetalle Then 'Cotización General
    '                Call CalculaFila(0, 1)
    '                Call CalculaFila(0, 2)
    '                'TDBGrid1_ComboSelect 0, 2
    '            Else 'Cotización Desglosada
    '                Call CalculaFila(0, 1)
    '                Call CalculaFila(0, 2)
    ''                TDBGrid1_ComboSelect 0, 3
    ''                TDBGrid1_ComboSelect 0, 4
    '            End If
    '        Next
    '    End If

    '    Exit Sub
    'EtiquetaError:
    '    Err.Clear
End Sub

Private Sub LlenaCombo(Index As Integer, Optional pFamPrendaId As Integer = -1)

    With cmbAuxiliar(Index)
        .Clear
        Set mi_recordset = New ADODB.Recordset

        If Index = 0 Then
            Call usersesion.Consulta("Execute ConsultaFamPrendasPreciosCotizacion", mi_conexion, mi_recordset, False, False)

            While Not mi_recordset.EOF

                .AddItem mi_recordset("Descripcion").value
                .ItemData(.NewIndex) = mi_recordset.Fields("FamPrendaID")
                mi_recordset.MoveNext

            Wend

        ElseIf Index = 1 Then
            Call usersesion.Consulta("Execute ConsultaComposicionesPrenda " & pFamPrendaId, mi_conexion, mi_recordset, False, False)

            While Not mi_recordset.EOF

                .AddItem mi_recordset("Descripcion").value
                .ItemData(.NewIndex) = mi_recordset.Fields("FamComposicionID")
                mi_recordset.MoveNext

            Wend

        End If

        mi_recordset.Close
        Set mi_recordset = Nothing
    End With

End Sub

Private Sub AsignaValoresGrid(Index As Integer)

    TDBGrid1(0).ROW = vFilaActual
            
    If cmbAuxiliar(Index).ListIndex <> -1 Then
        If oLstCotizacion.SinDetalle Then
            If Index = 0 Then
                TDBGrid1(0).Splits(0).Columns(1).Text = cmbAuxiliar(Index).Text
                TDBGrid1(0).Splits(0).Columns(7).Text = cmbAuxiliar(Index).ItemData(cmbAuxiliar(Index).ListIndex)
                TDBGrid1(0).Splits(0).Columns(2).Text = ""
                TDBGrid1(0).Splits(0).Columns(8).Text = 0
            ElseIf Index = 1 Then
                TDBGrid1(0).Splits(0).Columns(2).Text = cmbAuxiliar(Index).Text
                TDBGrid1(0).Splits(0).Columns(8).Text = cmbAuxiliar(Index).ItemData(cmbAuxiliar(Index).ListIndex)
                Call CalculaFila(0, 2)
            End If

        Else

            If Index = 0 Then
                TDBGrid1(0).Splits(0).Columns(3).Text = cmbAuxiliar(Index).Text
                TDBGrid1(0).Splits(0).Columns(11).Text = cmbAuxiliar(Index).ItemData(cmbAuxiliar(Index).ListIndex)
                TDBGrid1(0).Splits(0).Columns(4).Text = ""
                TDBGrid1(0).Splits(0).Columns(12).Text = 0
            ElseIf Index = 1 Then
                TDBGrid1(0).Splits(0).Columns(4).Text = cmbAuxiliar(Index).Text
                TDBGrid1(0).Splits(0).Columns(12).Text = cmbAuxiliar(Index).ItemData(cmbAuxiliar(Index).ListIndex)
                Call CalculaFila(0, 4)
            End If
        End If
    End If

    TDBGrid1(0).col = TDBGrid1(0).col + 1
    Call calcula(0)
    cmbAuxiliar(Index).Visible = False
End Sub

Private Sub MueveCombo(Index As Integer)

    If TDBGrid1(0).ROW <> -1 Then
        cmbAuxiliar(Index).Top = TDBGrid1(0).RowTop(TDBGrid1(0).ROW) + TDBGrid1(0).Top + 25
    End If

    cmbAuxiliar(Index).Left = TDBGrid1(0).Splits(0).Columns(TDBGrid1(0).col).Left + TDBGrid1(0).Left + 25
    cmbAuxiliar(Index).Width = TDBGrid1(0).Splits(0).Columns(TDBGrid1(0).col).Width
    cmbAuxiliar(Index).Visible = True
    cmbAuxiliar(Index).SetFocus
End Sub

'Private Sub RegresaPosicion()
'  Dim vCont As Integer
'  mi_recordset.MoveFirst
'
'  For vCont = 1 To vFilaActual
'    mi_recordset.MoveNext
'  Next vCont
'
'  TDBGrid1(0).Col = vColumnaActual
'
'End Sub
