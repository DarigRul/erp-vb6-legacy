VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form PEDIDO 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Captura de Pedido"
   ClientHeight    =   9375
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   12090
   BeginProperty Font 
      Name            =   "MS Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmpedido.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   9375
   ScaleWidth      =   12090
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.CommandButton btn_mc 
      Caption         =   "MC"
      Height          =   360
      Left            =   11040
      TabIndex        =   134
      Top             =   1800
      Width           =   990
   End
   Begin VB.CommandButton Bt_Preapartado 
      Caption         =   "Preapartado"
      Height          =   360
      Left            =   11040
      TabIndex        =   133
      Top             =   2580
      Visible         =   0   'False
      Width           =   990
   End
   Begin VB.CommandButton Bt 
      Caption         =   "MD"
      Height          =   360
      Left            =   11040
      TabIndex        =   131
      Top             =   2220
      Width           =   990
   End
   Begin VB.ComboBox Combo3 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Left            =   7620
      TabIndex        =   125
      Top             =   1800
      Width           =   1155
   End
   Begin VB.TextBox Text3 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   2760
      TabIndex        =   57
      Top             =   0
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.TextBox Text4 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   2760
      TabIndex        =   56
      Top             =   240
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.TextBox Text6 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      BeginProperty DataFormat 
         Type            =   0
         Format          =   "0%"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   3082
         SubFormatType   =   0
      EndProperty
      ForeColor       =   &H006A6A6A&
      Height          =   285
      Left            =   10680
      TabIndex        =   10
      Top             =   360
      Width           =   1215
   End
   Begin VB.ComboBox Combo2 
      BackColor       =   &H00E0D3C5&
      ForeColor       =   &H006A6A6A&
      Height          =   315
      Left            =   3240
      TabIndex        =   3
      Top             =   1080
      Width           =   3495
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cerrar"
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
      Left            =   11040
      MouseIcon       =   "frmpedido.frx":9F8A
      MousePointer    =   99  'Custom
      Picture         =   "frmpedido.frx":A294
      Style           =   1  'Graphical
      TabIndex        =   22
      ToolTipText     =   "Salir de la Ventana"
      Top             =   7680
      Width           =   855
   End
   Begin VB.CommandButton cmdEliminar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Eliminar Pedido"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   11040
      MouseIcon       =   "frmpedido.frx":A59E
      MousePointer    =   99  'Custom
      Picture         =   "frmpedido.frx":A8A8
      Style           =   1  'Graphical
      TabIndex        =   21
      ToolTipText     =   "Eliminar un Registro"
      Top             =   6540
      Width           =   855
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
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
      Left            =   11040
      MouseIcon       =   "frmpedido.frx":AD14
      MousePointer    =   99  'Custom
      Picture         =   "frmpedido.frx":B01E
      Style           =   1  'Graphical
      TabIndex        =   20
      ToolTipText     =   "Modificar el Registro"
      Top             =   5640
      Width           =   855
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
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
      Left            =   11040
      MouseIcon       =   "frmpedido.frx":B473
      MousePointer    =   99  'Custom
      Picture         =   "frmpedido.frx":B77D
      Style           =   1  'Graphical
      TabIndex        =   18
      ToolTipText     =   "Guardar un Registro"
      Top             =   3840
      Width           =   855
   End
   Begin VB.CommandButton cmdBuscar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Buscar"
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
      Left            =   11040
      MouseIcon       =   "frmpedido.frx":BC44
      MousePointer    =   99  'Custom
      Picture         =   "frmpedido.frx":BF4E
      Style           =   1  'Graphical
      TabIndex        =   19
      ToolTipText     =   "Buscar un Registro"
      Top             =   4740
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
      Left            =   11040
      MouseIcon       =   "frmpedido.frx":C491
      MousePointer    =   99  'Custom
      Picture         =   "frmpedido.frx":C79B
      Style           =   1  'Graphical
      TabIndex        =   17
      ToolTipText     =   "Agregar un Registro"
      Top             =   2940
      Width           =   855
   End
   Begin VB.TextBox Text7 
      BackColor       =   &H00E0D3C5&
      ForeColor       =   &H006A6A6A&
      Height          =   285
      Left            =   1320
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   15
      Top             =   1440
      Width           =   5415
   End
   Begin VB.CheckBox Check1 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Locales"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   7680
      TabIndex        =   5
      Top             =   720
      Width           =   1095
   End
   Begin VB.CheckBox Check2 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Foraneos"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   7680
      TabIndex        =   6
      Top             =   1080
      Width           =   1095
   End
   Begin VB.CheckBox Check3 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Pagaron Anticipo?"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   6840
      TabIndex        =   4
      Top             =   360
      Width           =   1935
   End
   Begin VB.CheckBox Check4 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Nuevos"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   8160
      TabIndex        =   7
      Top             =   0
      Width           =   1095
   End
   Begin VB.CheckBox Check5 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Anteriores"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   9360
      TabIndex        =   8
      Top             =   0
      Width           =   1215
   End
   Begin VB.ComboBox Combo1 
      BackColor       =   &H00E0D3C5&
      ForeColor       =   &H006A6A6A&
      Height          =   315
      Left            =   3240
      TabIndex        =   2
      Top             =   720
      Width           =   3495
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   1200
      TabIndex        =   0
      Top             =   720
      Width           =   1215
   End
   Begin VB.TextBox Text2 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   1560
      TabIndex        =   1
      Top             =   1080
      Width           =   855
   End
   Begin VB.Frame FProceso1 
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
      Left            =   4200
      TabIndex        =   23
      Top             =   4680
      Visible         =   0   'False
      Width           =   3135
      Begin VB.PictureBox lblfondo1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   210
         Left            =   240
         Picture         =   "frmpedido.frx":CC35
         ScaleHeight     =   210
         ScaleWidth      =   2670
         TabIndex        =   26
         Top             =   1320
         Width           =   2670
         Begin VB.Label lblPercentDown1 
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
            TabIndex        =   27
            Top             =   0
            Width           =   735
         End
      End
      Begin VB.PictureBox lblBarra1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C00000&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   210
         Left            =   240
         Picture         =   "frmpedido.frx":E9C7
         ScaleHeight     =   210
         ScaleWidth      =   2670
         TabIndex        =   24
         Top             =   1320
         Width           =   2670
         Begin VB.Label lblPercentUp1 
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
            TabIndex        =   25
            Top             =   0
            Width           =   735
         End
      End
      Begin ACTIVESKINLibCtl.SkinLabel LbProceso1 
         Height          =   615
         Left            =   240
         OleObjectBlob   =   "frmpedido.frx":10759
         TabIndex        =   28
         Top             =   360
         Width           =   2655
      End
      Begin ACTIVESKINLibCtl.SkinLabel Label51 
         Height          =   255
         Left            =   240
         OleObjectBlob   =   "frmpedido.frx":10883
         TabIndex        =   29
         Top             =   1080
         Width           =   2655
      End
   End
   Begin VB.CheckBox Check6 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Sin Costo"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   10680
      TabIndex        =   9
      Top             =   0
      Width           =   1215
   End
   Begin VB.CheckBox CheckAdicIVA 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Adicionales con IVA:"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   6840
      TabIndex        =   14
      Top             =   1440
      Width           =   1935
   End
   Begin MSComCtl2.DTPicker dt3 
      Height          =   255
      Left            =   10680
      TabIndex        =   13
      Top             =   1440
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   450
      _Version        =   393216
      CalendarBackColor=   13155752
      CalendarForeColor=   8619131
      CalendarTitleBackColor=   10718561
      CalendarTitleForeColor=   -2147483633
      CalendarTrailingForeColor=   -2147483633
      Format          =   183762945
      CurrentDate     =   38645
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   5475
      Left            =   120
      TabIndex        =   30
      Top             =   2160
      Width           =   10695
      _ExtentX        =   18865
      _ExtentY        =   9657
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      BackColor       =   -2147483631
      TabCaption(0)   =   "Pedidos"
      TabPicture(0)   =   "frmpedido.frx":10919
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Image1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Grid2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "FProceso"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Text5"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Combo5"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Text10"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Text8"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Combo4"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Frame1"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Text9"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).ControlCount=   10
      Begin VB.TextBox Text9 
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
         TabIndex        =   127
         Top             =   3300
         Width           =   855
      End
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
         TabIndex        =   43
         Top             =   3420
         Visible         =   0   'False
         Width           =   1575
         Begin VB.Label Label33 
            Caption         =   "Label33"
            Height          =   255
            Left            =   720
            TabIndex        =   55
            Top             =   4320
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label42 
            Alignment       =   2  'Center
            Caption         =   "Label42"
            Height          =   255
            Left            =   600
            TabIndex        =   54
            Top             =   480
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label15 
            Alignment       =   2  'Center
            Caption         =   "Label15"
            Height          =   255
            Left            =   600
            TabIndex        =   53
            Top             =   720
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label16 
            Caption         =   "Label16"
            Height          =   255
            Left            =   600
            TabIndex        =   52
            Top             =   960
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label17 
            Caption         =   "Label17"
            Height          =   255
            Left            =   600
            TabIndex        =   51
            Top             =   1200
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label18 
            Alignment       =   2  'Center
            Caption         =   "Label18"
            Height          =   255
            Left            =   600
            TabIndex        =   50
            Top             =   1440
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label19 
            Caption         =   "Label19"
            Height          =   255
            Left            =   600
            TabIndex        =   49
            Top             =   1680
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label4 
            Caption         =   "Label4"
            Height          =   255
            Left            =   600
            TabIndex        =   48
            Top             =   2040
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label14 
            Caption         =   "Label14"
            Height          =   255
            Left            =   600
            TabIndex        =   47
            Top             =   2280
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label20 
            Caption         =   "Label20"
            Height          =   255
            Left            =   600
            TabIndex        =   46
            Top             =   2520
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label21 
            Caption         =   "Label21"
            Height          =   255
            Left            =   600
            TabIndex        =   45
            Top             =   2760
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label22 
            Caption         =   "Label22"
            Height          =   255
            Left            =   600
            TabIndex        =   44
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
         TabIndex        =   42
         Top             =   1800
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
         TabIndex        =   41
         Top             =   1500
         Width           =   855
      End
      Begin VB.TextBox Text10 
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
         MultiLine       =   -1  'True
         TabIndex        =   40
         Text            =   "frmpedido.frx":10935
         Top             =   3000
         Width           =   1815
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
         TabIndex        =   39
         Top             =   2280
         Width           =   1095
      End
      Begin VB.TextBox Text5 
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
         TabIndex        =   38
         Top             =   2640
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
         Left            =   4080
         TabIndex        =   31
         Top             =   480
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
            Picture         =   "frmpedido.frx":1093C
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   34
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
               TabIndex        =   35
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
            Picture         =   "frmpedido.frx":126CE
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   32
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
               TabIndex        =   33
               Top             =   0
               Width           =   735
            End
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbProceso 
            Height          =   615
            Left            =   240
            OleObjectBlob   =   "frmpedido.frx":14460
            TabIndex        =   36
            Top             =   360
            Width           =   2655
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbCaso 
            Height          =   255
            Left            =   240
            OleObjectBlob   =   "frmpedido.frx":144CC
            TabIndex        =   37
            Top             =   1080
            Width           =   2775
         End
      End
      Begin MSFlexGridLib.MSFlexGrid Grid2 
         Height          =   5475
         Left            =   0
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   0
         Width           =   10695
         _ExtentX        =   18865
         _ExtentY        =   9657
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
         MouseIcon       =   "frmpedido.frx":14532
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   5475
         Left            =   0
         Picture         =   "frmpedido.frx":14694
         Stretch         =   -1  'True
         Top             =   0
         Width           =   10695
      End
   End
   Begin MSComCtl2.DTPicker dt2 
      Height          =   255
      Left            =   10680
      TabIndex        =   11
      Top             =   720
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   450
      _Version        =   393216
      CalendarBackColor=   13155752
      CalendarForeColor=   8619131
      CalendarTitleBackColor=   10718561
      CalendarTitleForeColor=   -2147483633
      CalendarTrailingForeColor=   -2147483633
      Format          =   183762945
      CurrentDate     =   38534
      MinDate         =   38353
   End
   Begin MSComCtl2.DTPicker dt1 
      Height          =   255
      Left            =   10680
      TabIndex        =   12
      Top             =   1080
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   450
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CalendarBackColor=   13155752
      CalendarForeColor=   8619131
      CalendarTitleBackColor=   10718561
      CalendarTitleForeColor=   -2147483633
      CalendarTrailingForeColor=   -2147483633
      Format          =   183762945
      CurrentDate     =   38534
      MinDate         =   38353
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "frmpedido.frx":2E9FC
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   61
      Top             =   9105
      Width           =   12090
      _ExtentX        =   21325
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "02/12/2024"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   15690
            Text            =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
            TextSave        =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "05:31 p.m."
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   11280
      Picture         =   "frmpedido.frx":2EC30
      ScaleHeight     =   390
      ScaleWidth      =   465
      TabIndex        =   60
      Top             =   4620
      Visible         =   0   'False
      Width           =   525
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   11160
      Picture         =   "frmpedido.frx":2F173
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   59
      Top             =   3720
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   11160
      Picture         =   "frmpedido.frx":2F47D
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   58
      Top             =   2940
      Visible         =   0   'False
      Width           =   510
   End
   Begin ACTIVESKINLibCtl.SkinLabel LabelUsu 
      Height          =   375
      Left            =   2520
      OleObjectBlob   =   "frmpedido.frx":2F917
      TabIndex        =   124
      Top             =   120
      Width           =   3495
   End
   Begin VB.Label Label79 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label79"
      Height          =   195
      Left            =   9720
      TabIndex        =   132
      Top             =   7860
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label78 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label78"
      Height          =   195
      Left            =   9000
      TabIndex        =   130
      Top             =   7800
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label77 
      AutoSize        =   -1  'True
      Caption         =   "Label77"
      Height          =   195
      Left            =   8280
      TabIndex        =   129
      Top             =   7800
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label lblRecuerdaQue 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   """Recuerda que puedes capturar hasta 70 prendas, que pueden agruparse 8 prendas y 4 telas por coordinado"""
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   390
      Left            =   120
      TabIndex        =   128
      Top             =   1740
      Width           =   6645
      WordWrap        =   -1  'True
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "% I.V.A."
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   210
      Left            =   6840
      TabIndex        =   126
      Top             =   1800
      Width           =   705
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "No. Pedido:"
      BeginProperty Font 
         Name            =   "Bookman Old Style"
         Size            =   8.25
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   120
      TabIndex        =   123
      Top             =   720
      Width           =   1335
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente:"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   2520
      TabIndex        =   122
      Top             =   720
      Width           =   615
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Sastre:"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   2520
      TabIndex        =   121
      Top             =   1080
      Width           =   615
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha Toma de Tallas:"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   8880
      TabIndex        =   120
      Top             =   1080
      Width           =   1815
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha de Anticipo:"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   8880
      TabIndex        =   119
      Top             =   720
      Width           =   1695
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Dias de Entrega:"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   8880
      TabIndex        =   118
      Top             =   360
      Width           =   1695
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Observaciones:"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   120
      TabIndex        =   117
      Top             =   1440
      Width           =   2055
   End
   Begin VB.Image Image7 
      Height          =   615
      Left            =   120
      Picture         =   "frmpedido.frx":2F975
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1905
   End
   Begin VB.Label Label11 
      Caption         =   "Label11"
      Height          =   255
      Left            =   2400
      TabIndex        =   116
      Top             =   0
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Label Label12 
      Caption         =   "Label12"
      Height          =   255
      Left            =   1920
      TabIndex        =   115
      Top             =   0
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label13 
      Caption         =   "Label13"
      Height          =   255
      Left            =   1920
      TabIndex        =   114
      Top             =   240
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label25 
      Caption         =   "Label25"
      Height          =   255
      Left            =   2400
      TabIndex        =   113
      Top             =   240
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Label Label23 
      Caption         =   "Label23"
      Height          =   255
      Left            =   660
      TabIndex        =   112
      Top             =   7830
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label24 
      Caption         =   "Label24"
      Height          =   255
      Left            =   60
      TabIndex        =   111
      Top             =   7830
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label26 
      Caption         =   "Label26"
      Height          =   255
      Left            =   720
      TabIndex        =   110
      Top             =   7380
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label27 
      Caption         =   "Label27"
      Height          =   255
      Left            =   1860
      TabIndex        =   109
      Top             =   7830
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label28 
      Caption         =   "Label28"
      Height          =   255
      Left            =   1260
      TabIndex        =   108
      Top             =   7830
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label35 
      Caption         =   "Label35"
      Height          =   255
      Left            =   6030
      TabIndex        =   107
      Top             =   360
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label36 
      Caption         =   "Label36"
      Height          =   255
      Left            =   2460
      TabIndex        =   106
      Top             =   7830
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "No. Pedido Esp:"
      BeginProperty Font 
         Name            =   "Bookman Old Style"
         Size            =   8.25
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   120
      TabIndex        =   105
      Top             =   1080
      Width           =   1455
   End
   Begin VB.Label Label29 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha de Entrega:"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   8880
      TabIndex        =   104
      Top             =   1440
      Width           =   1695
   End
   Begin VB.Label Label30 
      Caption         =   "Label30"
      Height          =   255
      Left            =   6840
      TabIndex        =   103
      Top             =   1080
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Label Label32 
      BackStyle       =   0  'Transparent
      Caption         =   "TIPO DE PRECIOS:"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   375
      Left            =   6840
      TabIndex        =   102
      Top             =   840
      Width           =   735
   End
   Begin VB.Label Label34 
      Caption         =   "Label34"
      Height          =   255
      Left            =   6000
      TabIndex        =   101
      Top             =   360
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label37 
      Caption         =   "Label37"
      Height          =   255
      Left            =   6000
      TabIndex        =   100
      Top             =   390
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label38 
      Caption         =   "Label38"
      Height          =   255
      Left            =   8280
      TabIndex        =   99
      Top             =   960
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label39 
      Caption         =   "Label39"
      Height          =   255
      Left            =   8280
      TabIndex        =   98
      Top             =   1200
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label31 
      Caption         =   "Label31"
      Height          =   255
      Left            =   6060
      TabIndex        =   97
      Top             =   390
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label40 
      Caption         =   "Label40"
      Height          =   255
      Left            =   6030
      TabIndex        =   96
      Top             =   360
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label41 
      Caption         =   "Label41"
      Height          =   255
      Left            =   3300
      TabIndex        =   95
      Top             =   7830
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label43 
      Alignment       =   2  'Center
      Caption         =   "Label43"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   6720
      TabIndex        =   94
      Top             =   0
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label44 
      Alignment       =   2  'Center
      Caption         =   "Label44"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   6000
      TabIndex        =   93
      Top             =   0
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label45 
      BackStyle       =   0  'Transparent
      Caption         =   "Precios a usar:"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   6840
      TabIndex        =   92
      Top             =   0
      Width           =   1215
   End
   Begin VB.Label Label46 
      Caption         =   "Label46"
      Height          =   255
      Left            =   4020
      TabIndex        =   91
      Top             =   7830
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label47 
      Caption         =   "Label47"
      Height          =   255
      Left            =   4740
      TabIndex        =   90
      Top             =   7830
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label48 
      Caption         =   "Label48"
      Height          =   255
      Left            =   5460
      TabIndex        =   89
      Top             =   7830
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label49 
      Caption         =   "Label49"
      Height          =   255
      Left            =   3480
      TabIndex        =   88
      Top             =   0
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label50 
      Caption         =   "Label50"
      Height          =   255
      Left            =   3480
      TabIndex        =   87
      Top             =   360
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label52 
      Caption         =   "Label52"
      Height          =   255
      Left            =   3480
      TabIndex        =   86
      Top             =   360
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label53 
      Caption         =   "Label53"
      Height          =   255
      Left            =   3480
      TabIndex        =   85
      Top             =   360
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label54 
      Caption         =   "Label54"
      Height          =   255
      Left            =   3480
      TabIndex        =   84
      Top             =   360
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label55 
      Caption         =   "Label55"
      Height          =   255
      Left            =   3480
      TabIndex        =   83
      Top             =   360
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label56 
      Caption         =   "Label56"
      Height          =   255
      Left            =   3480
      TabIndex        =   82
      Top             =   360
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label57 
      Caption         =   "Label57"
      Height          =   255
      Left            =   3480
      TabIndex        =   81
      Top             =   360
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label58 
      Caption         =   "Label58"
      Height          =   255
      Left            =   3480
      TabIndex        =   80
      Top             =   360
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label59 
      Caption         =   "Label59"
      Height          =   255
      Left            =   3480
      TabIndex        =   79
      Top             =   360
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label60 
      Caption         =   "Label60"
      Height          =   255
      Left            =   3480
      TabIndex        =   78
      Top             =   360
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label61 
      Caption         =   "Label61"
      Height          =   255
      Left            =   6000
      TabIndex        =   77
      Top             =   360
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label62 
      Caption         =   "Label62"
      Height          =   255
      Left            =   6000
      TabIndex        =   76
      Top             =   330
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label63 
      Caption         =   "Label63"
      Height          =   255
      Left            =   5970
      TabIndex        =   75
      Top             =   330
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label64 
      Caption         =   "Label64"
      Height          =   255
      Left            =   6000
      TabIndex        =   74
      Top             =   390
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label65 
      Caption         =   "Label65"
      Height          =   255
      Left            =   6000
      TabIndex        =   73
      Top             =   330
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label66 
      Caption         =   "Label66"
      Height          =   255
      Left            =   5970
      TabIndex        =   72
      Top             =   330
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label67 
      Caption         =   "Label67"
      Height          =   255
      Left            =   6030
      TabIndex        =   71
      Top             =   330
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label68 
      Caption         =   "Label68"
      Height          =   255
      Left            =   6000
      TabIndex        =   70
      Top             =   330
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label69 
      Caption         =   "Label69"
      Height          =   255
      Left            =   6060
      TabIndex        =   69
      Top             =   360
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label70 
      Caption         =   "Label70"
      Height          =   255
      Left            =   6060
      TabIndex        =   68
      Top             =   360
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label71 
      Caption         =   "Label71"
      Height          =   255
      Left            =   11190
      TabIndex        =   67
      Top             =   3660
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label72 
      Caption         =   "Label72"
      Height          =   255
      Left            =   11160
      TabIndex        =   66
      Top             =   3660
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label73 
      Caption         =   "Label73"
      Height          =   255
      Left            =   11160
      TabIndex        =   65
      Top             =   3660
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label74 
      Caption         =   "Label74"
      Height          =   135
      Left            =   6000
      TabIndex        =   64
      Top             =   390
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label75 
      Caption         =   "Label75"
      Height          =   255
      Left            =   6180
      TabIndex        =   63
      Top             =   7830
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label76 
      Caption         =   "Label76"
      Height          =   255
      Left            =   7260
      TabIndex        =   62
      Top             =   7830
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Menu MnuInicioTOP 
      Caption         =   "Inicia"
      Visible         =   0   'False
      Begin VB.Menu MnuSeleccionTOP 
         Caption         =   "Que desea hacer?"
         Begin VB.Menu MnuSeleccion 
            Caption         =   "Insertar una Fila"
            Index           =   0
         End
         Begin VB.Menu MnuSeleccion 
            Caption         =   "Borrar Fila (s)"
            Index           =   1
         End
      End
   End
End
Attribute VB_Name = "PEDIDO"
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

Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim rst          As ADODB.Recordset

Dim Query        As String

Dim objeto

Private sFicDatos      As String         ' Fichero con los datos del grid

Const cNuevaFila       As String = ">>*"  ' Para indicar que es una nueva fila

Private ControlVisible As Boolean   ' Si el control está o no visible (editándose)

Dim NoPedido           As String

Dim NuevaFecha         As Date

Dim dias               As Integer

Dim Año As Integer

Dim Año1 As Integer

Dim FechaEntrega       As Date

Dim RegTot             As Double

Dim NFila              As Integer, seleccion As Integer

Dim nohay              As Integer, nohay1 As Integer

Dim cantidad           As Double, cantidadAdic As Double, Total As Double

Dim ctela              As String, MyStatus As String

Public usersesion      As New Procesos

Public MyError         As New clsError

Dim ConsultaCriterio   As String, Inserta As String, Actualiza As String, Elimina As String

Dim Error              As Boolean

Dim registro           As Integer

Dim Impuesto1Id        As Integer

Dim vnRowActual        As Integer

Dim vnFamprendaID      As Integer

Dim vnFamComposicionID As Integer

Dim xConta             As Integer

Dim aRegsEliminados()  As Double

Dim nElementos         As Integer

Dim NvoConsec          As Integer

Dim vfecha             As String

Dim vAsunto            As String

Dim vMensaje           As String

Private Sub Bt_Click()

    Dim i      As Integer

    Dim cadena As String
            
    Set mi_recordset = New ADODB.Recordset
            
    Error = False
            
    Call usersesion.Consulta("Execute Consulta548", mi_conexion, mi_recordset, Error, False)
            
    Set Label79.DataSource = mi_recordset
    Label79.DataField = "MaxPed"
            
    mi_recordset.Close
    Set mi_recordset = Nothing

    If Label79 = "" Then
                
        Text1 = "MD-0001"
            
    Else
        Set Label79.DataSource = mi_recordset
        Label79.DataField = "MaxPed"
        Text1 = Mid(Label79, 4, 4)
        Text1 = Text1 + 1
                
        If Len(Text1) = 1 Then
            Text1 = "MD-000" & Text1
        ElseIf Len(Text1) = 2 Then
            Text1 = "MD-00" & Text1
        ElseIf Len(Text1) = 3 Then
            Text1 = "MD-0" & Text1
        ElseIf Len(Text1) = 4 Then
            Text1 = "MD-" & Text1
        Else
            MsgBox "Rebaso el limite de Consecutivo para el Pedidos de Muestras", vbCritical, "Uniformes Altima"
            Text1 = ""

            Exit Sub

        End If
            
    End If

End Sub

Private Sub Bt_Preapartado_Click()
 Dim i      As Integer

    Dim cadena As String
            
    Set mi_recordset = New ADODB.Recordset
            
    Error = False
            
    Call usersesion.Consulta("Execute Consulta550", mi_conexion, mi_recordset, Error, False)
            
    Set Label79.DataSource = mi_recordset
    Label79.DataField = "MaxPed"
            
    mi_recordset.Close
    Set mi_recordset = Nothing

    If Label79 = "" Then
                
        Text1 = "PRE-0001"
            
    Else
        Set Label79.DataSource = mi_recordset
        Label79.DataField = "MaxPed"
        Text1 = Mid(Label79, 5, 4)
        Text1 = Text1 + 1
                
        If Len(Text1) = 1 Then
            Text1 = "PRE-000" & Text1
        ElseIf Len(Text1) = 2 Then
            Text1 = "PRE-00" & Text1
        ElseIf Len(Text1) = 3 Then
            Text1 = "PRE-0" & Text1
        ElseIf Len(Text1) = 4 Then
            Text1 = "PRE-" & Text1
        Else
            MsgBox "Rebaso el limite de Consecutivo para el Pedidos de Muestras", vbCritical, "Uniformes Altima"
            Text1 = ""

            Exit Sub

        End If
            
    End If
End Sub

Private Sub btn_mc_Click()
Dim i      As Integer

    Dim cadena As String
            
    Set mi_recordset = New ADODB.Recordset
            
    Error = False
            
    Call usersesion.Consulta("Execute Consulta550MC", mi_conexion, mi_recordset, Error, False)
            
    Set Label79.DataSource = mi_recordset
    Label79.DataField = "MaxPed"
            
    mi_recordset.Close
    Set mi_recordset = Nothing

    If Label79 = "" Then
                
        Text1 = "MC-0001"
            
    Else
        Set Label79.DataSource = mi_recordset
        Label79.DataField = "MaxPed"
        Text1 = Mid(Label79, 4, 4)
        Text1 = Text1 + 1
                
        If Len(Text1) = 1 Then
            Text1 = "MC-000" & Text1
        ElseIf Len(Text1) = 2 Then
            Text1 = "MC-00" & Text1
        ElseIf Len(Text1) = 3 Then
            Text1 = "MC-0" & Text1
        ElseIf Len(Text1) = 4 Then
            Text1 = "MC-" & Text1
        Else
            MsgBox "Rebaso el limite de Consecutivo para el Pedidos de Muestras", vbCritical, "Uniformes Altima"
            Text1 = ""

            Exit Sub

        End If
            
    End If
End Sub

Private Sub combo3_Click()
    Impuesto1Id = Combo3.ItemData(Combo3.ListIndex)
End Sub

Private Sub Combo3_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub Combo4_GotFocus()
    If Combo1.Text = "" Then
        MsgBox "Antes de capturar los modelos, debes seleccionar un cliente", vbCritical

        Text8.Text = ""
        Combo4.Text = ""
        Combo5.Text = ""
        Text5.Text = ""
        Text10.Text = ""
        Text9.Text = ""
        Combo1.SetFocus
        
        Exit Sub
    Else
    
        vnRowActual = Grid2.ROW
    End If

End Sub



Private Sub Combo4_LostFocus()
    Call LlenaFila(False)
End Sub

Private Sub Combo5_GotFocus()
    vnRowActual = Grid2.ROW
End Sub

Private Sub Combo5_LostFocus()
    Call LlenaFila(False)
End Sub

Private Sub Form_Load()

    Ajusta Me
    Aplicar_skin Me
    
    Call usersesion.conecta(mi_conexion, Error)
    
    If Error = True Then MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & "¡Por favor cierra la ventana y avisale a tu administrador!", vbCritical, "Uniformes Altima": DesactivaBotones: Exit Sub
    
    ReDim aRegsEliminados(0)
    
    Me.Caption = "Captura de Pedido"
    'LlenaCombo1
    Llenacombo2
    LlenaCombo3
    llenamodelos
    llenatelas
    LimpiaControles
    InhabilitaControles
    BotonesInicial
    OcultarControles
    
    Impuesto1Id = 0
    Combo3.Text = ""
    Combo3.Enabled = False
    
End Sub

Private Sub Form_Resize()
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set PEDIDO = Nothing
End Sub

Private Sub CabeceraGrid()
    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    
    Dim i As Long
    
    With Grid2
        .FixedRows = 1
        .FixedCols = 1
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 12                   ' Número de columnas, contando la cabecera
        .Rows = 2                   ' Número de filas, contando la cabecera
        ' el número de filas se asignará dinámicamente
        .ColWidth(0) = 500          ' El ancho de la columna 0
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        
        .TextArray(1) = "Coord"
        .ColWidth(1) = 700
        .TextArray(2) = "Modelo"
        .ColWidth(2) = 5000
        .TextArray(3) = "Familia Prenda"
        .ColWidth(3) = 2000
        .TextArray(4) = "Cve. Tela"
        .ColWidth(4) = 1300
        .TextArray(5) = "Composición"
        .ColWidth(5) = 1500
        .TextArray(6) = "Precio"
        .ColWidth(6) = 1100
        .TextArray(7) = "% Adic."
        .ColWidth(7) = 950
        .TextArray(8) = "Monto Adic."
        .ColWidth(8) = 1250
        .TextArray(9) = "Precio Final"
        .ColWidth(9) = 1050
        .TextArray(10) = Space(40) & "Observación"
        .ColWidth(10) = 5470
        .TextArray(11) = Space(40) & "PedxModId"
        .ColWidth(11) = 0
        
        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignCenterCenter
        .ColAlignment(2) = flexAlignCenterCenter
        .ColAlignment(3) = flexAlignCenterCenter
        .ColAlignment(4) = flexAlignCenterCenter
        .ColAlignment(5) = flexAlignLeftCenter
              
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
    
    Text2.Text = ""
    Text3.Text = ""
    Text4.Text = ""
    Text5.Text = ""
    Text6.Text = ""
    Text7.Text = ""
    Text8.Text = ""
    Text9.Text = ""
    Text10.Text = ""
    dt1 = Date
    dt2 = Date
    dt3 = Date
    CheckAdicIVA.value = 0
    seleccion = 0

End Sub

Public Sub HabilitaControles()
    'Establecer la propiedad inicial a cada control
    
    Text1.Locked = True
    Text2.Locked = False
    Text3.Locked = False
    Text4.Locked = False
    Text6.Locked = False
    Text7.Locked = False
    Grid2.Enabled = True
    Grid2.Visible = True
    dt1.Enabled = True
    dt2.Enabled = True
    dt3.Enabled = True
    Combo1.Locked = False
    Combo2.Locked = False
    Check1.Enabled = True
    Check2.Enabled = True
    Check3.Enabled = True
    Check4.Enabled = True
    Check5.Enabled = True
    Check6.Enabled = True
    CheckAdicIVA.Enabled = True
    
End Sub

Public Sub InhabilitaControles()
    Text1.Locked = False
    Text2.Locked = True
    Text3.Locked = True
    Text4.Locked = True
    Text6.Locked = True
    Text7.Locked = True
    Grid2.Enabled = False
    Grid2.Visible = False
    dt1.Enabled = False
    dt2.Enabled = False
    dt3.Enabled = False
    Combo1.Locked = True
    Combo2.Locked = True
    Check1.Enabled = False
    Check2.Enabled = False
    Check3.Enabled = False
    Check4.Enabled = False
    Check5.Enabled = False
    Check6.Enabled = False
    CheckAdicIVA.Enabled = False
End Sub

Public Sub TamañoControles()
    'Establecer el tamaño inicial a cada control
    
    Text1.MaxLength = 15
    Text2.MaxLength = 15
    Text3.MaxLength = 5
    Text4.MaxLength = 5
    Text5.MaxLength = 6
    Text6.MaxLength = 3
    Text8.MaxLength = 2
    Text9.MaxLength = 6
End Sub

Public Sub DesactivaBotones()
    'Establecer los botones a cada control
    
    cmdAgregar.Enabled = False
    cmdGuardar.Enabled = False
    cmdBuscar.Enabled = False
    cmdModificar.Enabled = False
    cmdEliminar.Enabled = False
    cmdCerrar.Enabled = False
    
End Sub

Public Sub BotonesInicial()
    'Establecer los botones a cada control
    
    cmdAgregar.Enabled = True
    cmdGuardar.Enabled = False
    cmdBuscar.Enabled = True
    cmdModificar.Enabled = False
    cmdEliminar.Enabled = False
    cmdCerrar.Enabled = True

End Sub

Public Sub BotonesAgregar()
    'Establecer los botones a cada control
    
    cmdAgregar.Enabled = True
    cmdGuardar.Enabled = True
    cmdBuscar.Enabled = False
    cmdModificar.Enabled = False
    cmdEliminar.Enabled = False
    cmdCerrar.Enabled = True
    
End Sub

Public Sub BotonesModificar()
    'Establecer los botones a cada control
    
    cmdAgregar.Enabled = False
    cmdGuardar.Enabled = False
    cmdBuscar.Enabled = True
    cmdModificar.Enabled = True
    cmdEliminar.Enabled = True
    cmdCerrar.Enabled = True
    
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
        
        Case 38      ' Arriba
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.ROW > MSFlexGrid.FixedRows Then
                MSFlexGrid.ROW = MSFlexGrid.ROW - 1
            End If

            MSFlexGrid.CellBackColor = &H93BE89

        Case 40      ' Abajo
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.ROW < MSFlexGrid.Rows - 1 Then
                MSFlexGrid.ROW = MSFlexGrid.ROW + 1
            End If

            MSFlexGrid.CellBackColor = &H93BE89

        Case 37     'Anterior
      
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.col > MSFlexGrid.FixedCols Then
                MSFlexGrid.col = MSFlexGrid.col - 1
            End If

            MSFlexGrid.CellBackColor = &H93BE89

        Case 39      ' Siguiente

            If MSFlexGrid.col = 2 Or MSFlexGrid.col = 4 Or MSFlexGrid.col = 8 Or MSFlexGrid.col = 10 Then
                SiguienteCelda
                MSFlexGrid.SetFocus
                MSFlexGrid.CellBackColor = &H93BE89

                Exit Sub

            End If
      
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
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If

            ElseIf Grid2.col = 2 Then

                If KeyAscii <> 39 Then
                    Edt = UCase(Chr(KeyAscii))
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If
        
            ElseIf Grid2.col = 4 Then

                If KeyAscii <> 39 Then
                    Edt = UCase(Chr(KeyAscii))
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If
            
            ElseIf Grid2.col = 7 Then

                If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                    Edt = UCase(Chr(KeyAscii))
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If
            
            ElseIf Grid2.col = 8 Then

                If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                    Edt = UCase(Chr(KeyAscii))
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If
            
            ElseIf Grid2.col = 10 Then

                If KeyAscii <> 39 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If
        
            End If

    End Select
    
    If Grid2.col = 2 Then
        Edt.Move Grid2.CellLeft - Screen.TwipsPerPixelX, Grid2.CellTop - Screen.TwipsPerPixelY
        Edt.Width = Grid2.CellWidth + Screen.TwipsPerPixelX * 2
    
    ElseIf Grid2.col = 4 Then
        Edt.Move Grid2.CellLeft - Screen.TwipsPerPixelX, Grid2.CellTop - Screen.TwipsPerPixelY
        Edt.Width = Grid2.CellWidth + Screen.TwipsPerPixelX * 2
        
    Else
        ' Mostrar Edt en la posición correcta.
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
    End If
    
    Edt.Visible = True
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
        
        If VerificaTotalFilas = False Then
            Grid2.SetFocus

            Exit Sub

        End If
        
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
        ElseIf Grid2.col = 4 Then
            MSFlexGridEdit Grid2, Combo5, 32 ' Simula un espacio.
        ElseIf Grid2.col = 7 Then
            MSFlexGridEdit Grid2, Text9, 32 ' Simula un espacio.
        ElseIf Grid2.col = 8 Then
            MSFlexGridEdit Grid2, Text5, 32 ' Simula un espacio.
        ElseIf Grid2.col = 10 Then
            MSFlexGridEdit Grid2, Text10, 32 ' Simula un espacio.
        End If

    Else

        If Grid2.col = 1 Then
            MSFlexGridEdit Grid2, Text8, 32 ' Simula un espacio. 'Coordinado
        ElseIf Grid2.col = 2 Then
            MSFlexGridEdit Grid2, Combo4, 32 ' Simula un espacio. 'Modelo
        ElseIf Grid2.col = 4 Then
            MSFlexGridEdit Grid2, Combo5, 32 ' Simula un espacio. 'Tela
        ElseIf Grid2.col = 7 Then
            MSFlexGridEdit Grid2, Text9, 32 ' Simula un espacio. 'Porcentaje Descuento
        ElseIf Grid2.col = 8 Then
            MSFlexGridEdit Grid2, Text5, 32 ' Simula un espacio. 'Monto Descuento
        ElseIf Grid2.col = 10 Then
            MSFlexGridEdit Grid2, Text10, 32 ' Simula un espacio. 'Observacion
        End If

    End If

End Sub

Private Sub Grid2_KeyPress(KeyAscii As Integer)
    
    ' Si es una nueva celda
    
    If Grid2.TextMatrix(Grid2.ROW, 0) = cNuevaFila Then
        
        If VerificaTotalFilas = False Then
            Grid2.SetFocus

            Exit Sub

        End If
        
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
                MSFlexGridEdit Grid2, Text8, KeyAscii
            End If
        
        ElseIf Grid2.col = 2 Then
            
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Combo4, KeyAscii
                
                Combo4.SelText = Right$(Combo4, Len(Combo4))
                Combo4.SelStart = 1
                Combo4.SelLength = Len(Combo4)
                
            End If
        
        ElseIf Grid2.col = 4 Then
        
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Combo5, KeyAscii
                
                Combo5.SelText = Right$(Combo5, Len(Combo5))
                Combo5.SelStart = 1
                Combo5.SelLength = Len(Combo5)
            End If

        ElseIf Grid2.col = 7 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Text9, KeyAscii
            End If
        
        ElseIf Grid2.col = 8 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Text5, KeyAscii
            End If
            
        ElseIf Grid2.col = 10 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Text10, KeyAscii
            End If
            
        End If
    
    Else

        If Grid2.col = 1 Then
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Text8, KeyAscii
            End If
        
        ElseIf Grid2.col = 2 Then
        
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Combo4, KeyAscii
                
                Combo4.SelText = Right$(Combo4, Len(Combo4))
                Combo4.SelStart = 1
                Combo4.SelLength = Len(Combo4)
            End If
        
        ElseIf Grid2.col = 4 Then
        
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Combo5, KeyAscii
                
                Combo5.SelText = Right$(Combo5, Len(Combo5))
                Combo5.SelStart = 1
                Combo5.SelLength = Len(Combo5)
            End If
            
        ElseIf Grid2.col = 7 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Text9, KeyAscii
            End If
            
        ElseIf Grid2.col = 8 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Text5, KeyAscii
            End If
            
        ElseIf Grid2.col = 10 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Text10, KeyAscii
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
        Call LlenaFila(False)
    ElseIf Combo5.Visible = True Then
        Grid2 = Combo5
        Combo5.Visible = False
        Call LlenaFila(False)
    ElseIf Text9.Visible = True Then
        Grid2 = Format(Text9, "0.00")
        Text9.Visible = False
    ElseIf Text5.Visible = True Then
        Grid2 = Format(Text5, "0.00")
        Text5.Visible = False
    ElseIf Text10.Visible = True Then
        Grid2 = Text10
        Text10.Visible = False
    Else

        If Text8.Visible = False Then

            Exit Sub

        ElseIf Combo4.Visible = False Then

            Exit Sub

        ElseIf Combo5.Visible = False Then

            Exit Sub

        ElseIf Text9.Visible = False Then

            Exit Sub

        ElseIf Text5.Visible = False Then

            Exit Sub

        ElseIf Text10.Visible = False Then

            Exit Sub

        End If
    End If

    If VerificaCantidades() = False Then
        Grid2 = ""

        If Grid2.col = 4 Then Grid2.TextMatrix(Grid2.ROW, 5) = ""
        Grid2.SetFocus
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
        Call LlenaFila(False)
    ElseIf Combo5.Visible = True Then
        Grid2 = Combo5
        Combo5.Visible = False
        Call LlenaFila(False)
    ElseIf Text9.Visible = True Then
        Grid2 = Format(Text9, "0.00")
        Text9.Visible = False
        Call LlenaFila(True)
    ElseIf Text5.Visible = True Then
        Grid2 = Format(Text5, "0.00")
        Text5.Visible = False
        Call LlenaFila(False)
    ElseIf Text10.Visible = True Then
        Grid2 = Text10
        Text10.Visible = False
    Else

        If Text8.Visible = False Then

            Exit Sub

        ElseIf Combo4.Visible = False Then

            Exit Sub

        ElseIf Combo5.Visible = False Then

            Exit Sub

        ElseIf Text9.Visible = False Then

            Exit Sub

        ElseIf Text5.Visible = False Then

            Exit Sub

        ElseIf Text10.Visible = False Then

            Exit Sub

        End If
    End If

    If VerificaCantidades() = False Then
        Grid2 = ""

        If Grid2.col = 4 Then Grid2.TextMatrix(Grid2.ROW, 5) = ""
        Grid2.SetFocus
    End If

End Sub

Private Sub Grid2_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)

    If Button <> 2 Then Exit Sub
    
    If seleccion <> 0 Then
        PopupMenu MnuInicioTOP, , Grid2.CellLeft - Screen.TwipsPerPixelX, Screen.Height / 2
    End If

End Sub

Private Sub Grid2_Scroll()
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
    
    End If

End Sub

Private Sub Grid2_SelChange()
    Grid2.CellBackColor = &H93BE89
End Sub

Private Sub SiguienteCelda()

    If Grid2.col = 2 Or Grid2.col = 8 Then
        Grid2.col = Grid2.col + 2
    ElseIf Grid2.col = 4 Then
        Grid2.col = Grid2.col + 3
    ElseIf Grid2.col = 10 Then
        SendKeys "{DOWN}", False
        SendKeys "{HOME}", False
    Else

        If Grid2.col < Grid2.Cols - 1 Then
            Grid2.col = Grid2.col + 1
        Else
            Grid2.col = 1

            If Grid2.ROW < Grid2.Rows - 1 Then
                Grid2.ROW = Grid2.ROW + 1
            End If
        End If
    End If

End Sub

Private Sub InsertarFila()

    Dim filaingresada As Integer
    
    If Grid2.RowSel = Grid2.Rows - 2 Then
        MsgBox "Si quieres ingresar una fila despues del ultimo registro seleccionado, " & vbCrLf & "solo da doble click o Enter en la fila que tiene este simbolo: >>*", Box_Informacion, "Uniformes Altima"
    ElseIf Grid2.RowSel = Grid2.Rows - 1 Then
        MsgBox "Escogiste la ultima fila para insertar una fila, " & vbCrLf & "solamente da doble click o Enter en la fila que tiene este simbolo: >>*", Box_Informacion, "Uniformes Altima"
    Else
        'Verifica que las filas del grid2 este llenadas correctamente
        
        For xConta = 1 To Grid2.Rows - 1

            If Grid2.TextMatrix(xConta, 0) <> cNuevaFila Then
                If Grid2.TextMatrix(xConta, 1) = "" Or Grid2.TextMatrix(xConta, 2) = "" Or Grid2.TextMatrix(xConta, 4) = "" Then
                    If MsgBox("La Fila " & xConta & " no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then

                        Exit Sub

                    Else
                        EliminarFila (xConta)
                        Grid2.ROW = Grid2.Rows - 1
                        Grid2.col = 1
                        Grid2.col = Grid2.col
                        Grid2.ROW = Grid2.ROW
                        Grid2.RowSel = Grid2.ROW
                        Grid2.ColSel = Grid2.col
                        MsgBox "Se ha eliminado la fila deseada, si deseas eliminar mas filas solo seleccionalas y oprime la tecla suprimir, despues puedes insertar una fila nueva", vbInformation

                        Exit Sub

                    End If
                End If
            End If

        Next
    
        Grid2.AddItem "", Grid2.RowSel + 1
        Grid2.ROW = Grid2.ROW + 1
        Grid2.col = Grid2.col + 1
                
        'Posicion de la nueva fila
                
        filaingresada = Grid2.ROW

        'Actualiza los consecutivos en el grid2
                
        For NvoConsec = 1 To Grid2.Rows - 1
            Grid2.TextMatrix(NvoConsec, 0) = NvoConsec
        Next

        ' Esto indicará que es una nueva fila
        ' (asignarla a la primera columna de la última fila)
                
        Grid2.TextMatrix(Grid2.Rows - 1, 0) = cNuevaFila
    End If

End Sub

Private Sub BorrarFilas()

    Dim i As Long

    Dim J As Long

    Dim K As Long

    Dim p As Long

    Dim n As Long
    
    'No permite eliminar la última fila
    
    If Grid2.RowSel = Grid2.Rows - 1 Then
        Beep
        MsgBox "No se puede eliminar la ultima fila"

        Exit Sub

    End If

    'No permite eliminar todas filas
    
    If Grid2.RowSel - Grid2.ROW = Grid2.Rows - 3 Or Grid2.ROW - Grid2.RowSel = Grid2.Rows - 3 Then
        Beep
        MsgBox "No se pueden eliminar todos los registros, ya que la tabla debe tener al menos un registro relacionado"

        Exit Sub

    End If

    '***************************************************************************************
    '***************************************************************************************
    'Borra desde la ultima fila seleccionada hacia la primera línea seleccionada

    i = Grid2.ROW 'Línea inicial seleccionada
    J = Grid2.RowSel 'Línea final seleccionada

    If i < J Then
        K = i

        i = J 'Línea final seleccionada
        J = K 'Línea inicial seleccionada

        K = i 'Línea final para la barra de progreso
        p = J 'Linea inicial para la barra de progreso
    End If

    FProceso.Visible = True
    Set_Barra
    LbProceso.Caption = " Espere un momento mientra se realiza el proceso."
    LbCaso.Caption = "Eliminando..."
    
    For xConta = i To J Step -1
        'Barra de Estado del porcentaje que se va recorriendo de acuerdo al guardado

        If p < K Then
            DibujaBarra (p / K)
        End If
    
        If Len(Grid2.TextMatrix(xConta, 11)) > 0 Then
            'Almacena en el array los identitys (PedxModId) que serán eliminados de la tabla TPedxMod
            
            nElementos = UBound(aRegsEliminados) + 1
            ReDim Preserve aRegsEliminados(nElementos)
        
            aRegsEliminados(nElementos) = Grid2.TextMatrix(xConta, 11)
            Grid2.RemoveItem xConta
        Else
            'Solamente quita las filas que no tengan identity
            
            Grid2.RemoveItem xConta
        End If
        
        'Actualiza los consecutivos en la columa 0 del grid2

        For NvoConsec = 1 To Grid2.Rows - 1

            If Grid2.TextMatrix(NvoConsec, 0) <> cNuevaFila Then
                Grid2.TextMatrix(NvoConsec, 0) = NvoConsec
            End If

        Next
        
        Grid2.ROW = Grid2.Rows - 1: Grid2.col = 1
        Grid2.RowSel = Grid2.ROW: Grid2.ColSel = Grid2.col
        
        p = p + 1
    Next

    FProceso.Visible = False
End Sub

Private Sub OcultarControles()
    ' Ocultar los controles de edición
    ' (aunque son pocos, se pueden ampliar y así es más fácil saber dónde
    ' poner el código para ocultarlos)
    
    Text8.Visible = False
    Text9.Visible = False
    Text5.Visible = False
    Text10.Visible = False
    Combo4.Visible = False
    Combo5.Visible = False
End Sub

Private Sub Combo4_Click()
    'Procedimiento para saber si la prenda que selecciono existe
    Error = False
    Call usersesion.Consulta("Execute Consulta430 '" & Combo4.Text & "'", mi_conexion, mi_recordset, Error, False)

    If Not mi_recordset.EOF Then
        Me.Combo4 = mi_recordset("NoPrenda").value
        nohay = 0
    Else
        nohay = 1
    End If
    
    vnRowActual = Grid2.ROW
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

        If Len(Trim(Combo4.Text)) <= 0 Then

            Exit Sub

        End If
        
        'Prevent processing as a result of changes from code
    
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With Combo4
            'Lookup list item matching text so far
        
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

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

    '    If KeyCode = vbKeyDelete Then
    '        m_bEditFromCode = True
    '    ElseIf KeyCode = vbKeyBack Then
    '        m_bEditFromCode = True
    '    Else
    '
    '        If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
    '            Combo4_Validate (False)
    '
    '            If nohay = 0 Then
    '                EditKeyCode Grid2, Combo4, KeyCode, Shift
    '            End If
    '
    '        Else
    '            EditKeyCode Grid2, Combo4, KeyCode, Shift
    '        End If
    '    End If

    Dim mensaje As Integer
    If Len(Trim(Combo4.Text)) <= 0 Then

        Exit Sub

    End If
    
    If KeyCode = vbKeyDelete Then
        m_bEditFromCode = True
    ElseIf KeyCode = vbKeyBack Then
        m_bEditFromCode = True
    Else

        If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
            Combo4_Validate (False)

            If nohay = 0 Then
                Call usersesion.Consulta("Execute ValidaPrendaNueva '" & Combo4.Text & "'", mi_conexion, mi_recordset, Error, False)
                
                If mi_recordset.EOF Then
                    mensaje = MsgBox("El modelo que acabas de ingresar es nuevo o esta en modificación. ¿Deseas continuar?", vbInformation + vbYesNo, "¡Modelo Nuevo!")


                    If mensaje = 6 Then
                
                        mensaje = MsgBox("      Notificaras al departamento de diseño que vendiste el modelo " & Combo4.Text & Chr(13) & "                            ¿Deseas continuar?", vbQuestion + vbYesNo, "Envío de notificación")

                        If mensaje = 6 Then
                            
                            Set mi_recordset = New ADODB.Recordset
                            Call usersesion.Consulta("Execute ObtenerFechaHoraServidor", mi_conexion, mi_recordset, False, False)
                             
                            If Not mi_recordset.EOF Then
                                vfecha = Format(mi_recordset.Fields("FechaHora"), "dd/mm/yyyy hh:mm:ss")
                            Else
                                vfecha = Format("dd/mm/yyyy hh:mm:ss")
                            End If
                            
                            Set mi_recordset = New ADODB.Recordset
                            Call usersesion.Consulta("Execute BuscarAgente2 " & "'" & Combo1.Text & "'", mi_conexion, mi_recordset, False, False)

                            If (Trim(mi_recordset.Fields("Email"))) = "" Then
                            
                                mensaje = MsgBox("Su cuenta no tiene configurada alguna cuenta de correo electrónico " & "Favor de ponerse en contacto con el departamento de sistemas", vbCritical + vbExclamation, "Envío de notificación")
                            
                                MsgBox "El mensaje no enviado", Box_Informacion
                           
                                Combo4.Text = ""
                                Combo4.SetFocus
                            Else
                                vAsunto = "Modelo (" & Combo4.Text & ") Vendido "
                                vMensaje = "Para: Departamento de  Diseño" & Chr(10) & Chr(10) & "Cuentas con 7 dias naturales para entregar a producción todos los materiales de Diseño del modelo: " & Combo4.Text & Chr(10) & Chr(10) & "  -- Muestra Física" & Chr(10) & Chr(10) & "  -- Marcadores" & Chr(10) & Chr(10) & "  -- Ficha Técnica" & Chr(10) & Chr(10) & "Que fue vendido  en el pedido ( " & Text1.Text & " )" & Chr(10) & Chr(10) & "Atte: " & (Trim(mi_recordset.Fields("NombreAgente"))) & Chr(10) & Chr(10) & "Fecha y hora de envío: " & vfecha
                                                   
                                ' EnviarEmail "gcia.prod@uniformes-altima.com.mx", "Gerencia de Producción", "sistemas@uniformes-altima.com.mx", "", vAsunto, vMensaje, """"

                                EnviarEmail (Trim(mi_recordset.Fields("Email"))), (Trim(mi_recordset.Fields("NombreAgente"))), "diseno@uniformes-altima.com.mx; gci.ventas@uniformes-altima.com.mx; gcia.prod@uniformes-altima.com.mx; diseno2@uniformes-altima.com.mx", "", vAsunto, vMensaje, ""
                                   
                                MsgBox "¡Mensaje enviado exitosamente!", Box_Informacion
                            End If

                        Else
                            Combo4.Text = ""
                            Combo4.SetFocus
                
                        End If

                    Else
                        Combo4.Text = ""
                        Combo4.SetFocus
                    End If
            
                End If
            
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

    If Len(Trim(Combo4.Text)) <= 0 Then

        Exit Sub

    End If


Dim FechaCreacion As String
Dim FechaLiberacion As String
Dim FechaActual As String
Dim FechaFinal As String
Dim Diferencia As String

    nohay = 0
'       If Len(Trim(Combo4.Text)) > 0 Then
'       Error = False
'
'       Call usersesion.Consulta("Execute ConsultaFechaPrenda '" & Combo4.Text & "'", mi_conexion, mi_recordset, Error, False)
'
'       FechaCreacion = Format(mi_recordset.Fields("FechaCreacion"), "dd/mm/yyyy hh:mm:ss")
'       FechaLiberacion = Format(mi_recordset.Fields("FechaLiberacion"), "dd/mm/yyyy hh:mm:ss")
'       FechaActual = Format(mi_recordset.Fields("FechaActual"), "dd/mm/yyyy hh:mm:ss")
'       Diferencia = Format(mi_recordset.Fields("Diferencia"), "yyyymmddhhmmss")
'       If Diferencia > 19000000000000# Then
'       FechaLiberacion = Format(mi_recordset.Fields("FechaLiberacion"), "dd/mm/yyyy hh:mm:ss")
'       MsgBox "Este modelo es nuevo y podra ser capturado hasta el dia (" & FechaLiberacion & ")", vbInformation
'
'
'
'
'
'       End If
'
'       End If


    If Len(Trim(Combo4.Text)) > 0 Then
        If Len(Trim(Combo4.Text)) > 0 Then
            Error = False
            Call usersesion.Consulta("Execute Consulta431 '" & Combo4.Text & "'", mi_conexion, mi_recordset, Error, False)

            If Not mi_recordset.EOF Then

                nohay = 0
        Call usersesion.Consulta("Execute ConsultaFechaPrenda '" & Combo4.Text & "'", mi_conexion, mi_recordset, Error, False)

       FechaCreacion = Format(mi_recordset.Fields("FechaCreacion"), "dd/mm/yyyy hh:mm:ss")
       FechaLiberacion = Format(mi_recordset.Fields("FechaLiberacion"), "dd/mm/yyyy hh:mm:ss")
       FechaActual = Format(mi_recordset.Fields("FechaActual"), "dd/mm/yyyy hh:mm:ss")
       Diferencia = Format(mi_recordset.Fields("Diferencia"), "yyyymmddhhmmss")
       If Diferencia > 19000000000000# Then
       FechaLiberacion = Format(mi_recordset.Fields("FechaLiberacion"), "dd/mm/yyyy hh:mm:ss")
       MsgBox "Este modelo es nuevo y podra ser capturado hasta el dia (" & FechaLiberacion & ")", vbInformation
          nohay = 1

                If Combo4.Visible = True Then
                    KeepFocus = True
                End If
       End If

            Else
                MsgBox "El Modelo que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "Modelo no Valido"
                nohay = 1

                If Combo4.Visible = True Then
                    KeepFocus = True
                End If

            End If

        Else
            MsgBox "El Modelo que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "Modelo no Valido"
            nohay = 1

            If Combo4.Visible = True Then
                KeepFocus = True
            End If
        End If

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
    Error = False
    Call usersesion.Consulta("Execute Consulta432 '" & Combo5.Text & "'", mi_conexion, mi_recordset, Error, False)

    If Not mi_recordset.EOF Then
        Me.Combo5.Text = mi_recordset("CveTela").value
        nohay1 = 0
    Else
        nohay1 = 1
    End If
        
    vnRowActual = Grid2.ROW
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

Private Sub Combo5_Change()

    If Combo5.Visible = False Then

        Dim Var As Long

        'Busca cadbusca en el combo definido por combohwnd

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
    
        If Len(Trim(Combo5.Text)) <= 0 Then

            Exit Sub

        End If
    
        'Prevent processing as a result of changes from code
        
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With Combo5
            'Lookup list item matching text so far
            
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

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
    
    If Len(Trim(Combo5.Text)) <= 0 Then

        Exit Sub

    End If
    
    nohay1 = 0

    If Combo5 <> "" Then
        If Combo5.Text <> "" Then
            Error = False
            Call usersesion.Consulta("Execute Consulta433 '" & Combo5.Text & "'", mi_conexion, mi_recordset, Error, False)
            
            If Not mi_recordset.EOF Then
            
                nohay1 = 0
                
            Else
                MsgBox "La Tela que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "Clave de Tela no Valido"
                nohay1 = 1
                
                If Combo5.Visible = True Then
                    KeepFocus = True
                End If
                
            End If
            If Combo4.Text <> "" Then
            
            Call usersesion.Consulta("Execute DISENO_CONSULTA_CONSUMO_POR_PRENDA '" & Combo4.Text & "', '" & Combo5.Text & "'", mi_conexion, mi_recordset, Error, False)
            If Not mi_recordset.EOF Then
            Grid2.TextMatrix(Grid2.ROW, 10) = mi_recordset("result").value
            End If
            
            ' Grid2.ROW("Observaciones").value = mi_recordset("result").value
            
           
            End If
            
            
        Else
            MsgBox "La Tela que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "Clave de Tela no Valido"
            nohay1 = 1
            
            If Combo5.Visible = True Then
                KeepFocus = True
            End If
        End If

    Else
        MsgBox "La Tela que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "Clave de Tela no Valido"
        nohay1 = 1
        
        If Combo5.Visible = True Then
            KeepFocus = True
        End If
    End If

End Sub

Private Sub MnuSeleccion_Click(Index As Integer)

    Select Case Index

        Case 0 'Insertar Fila en el grid
            InsertarFila

        Case 1 'Eliminar filas seleccionadas del grid
            BorrarFilas
    End Select

End Sub

Private Sub Text5_GotFocus()
    vnRowActual = Grid2.ROW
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

Private Sub Text8_LostFocus()
    'Call CalculaPrecio
End Sub

Private Sub Text5_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        Text5_Validate (False)

        If nohay = 0 Then
            EditKeyCode Grid2, Text5, KeyCode, Shift
            Call LlenaFila(False)
        End If

    Else
        EditKeyCode Grid2, Text5, KeyCode, Shift
        Call LlenaFila(False)
    End If

End Sub

Private Sub Text9_GotFocus()
    vnRowActual = Grid2.ROW
End Sub

Private Sub Text9_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        Text9_Validate (False)

        If nohay = 0 Then
            EditKeyCode Grid2, Text9, KeyCode, Shift
            Call LlenaFila(True)
        End If

    Else
        EditKeyCode Grid2, Text9, KeyCode, Shift
        Call LlenaFila(True)
    End If

End Sub

Private Sub Text5_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Or KeyAscii = 46 Then
          
        Else
            KeyAscii = 0
        End If
    End If
    
End Sub

Private Sub Text9_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Or KeyAscii = 46 Then
          
        Else
            KeyAscii = 0
        End If
    End If
    
End Sub

Private Sub Text9_Validate(KeepFocus As Boolean)
    nohay = 0

    If Text9.Text <> "" Then

        Dim cantidad As Double
        
        cantidad = InStr(2, Text9.Text, "-")
   
        If cantidad <> 0 Then
            MsgBox "Se han encontrado otros signos de menos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

            If Text9 <> "" Then
                KeepFocus = True
                Text9.SelStart = 0
                Text9.SelLength = Len(Text9.Text)
                nohay = 1
            Else
                Text9.SetFocus
                nohay = 1

                Exit Sub

            End If

        Else
            nohay = 0
        End If
    
    Else
        Text9 = 0
        nohay = 0
    End If

End Sub

Private Sub Text5_Validate(KeepFocus As Boolean)
    nohay = 0

    If Text5.Text <> "" Then

        Dim cantidad As Double
        
        cantidad = InStr(2, Text5.Text, "-")
   
        If cantidad <> 0 Then
            MsgBox "Se han encontrado otros signos de menos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

            If Text5 <> "" Then
                KeepFocus = True
                Text5.SelStart = 0
                Text5.SelLength = Len(Text5.Text)
                nohay = 1
            Else
                Text5.SetFocus
                nohay = 1

                Exit Sub

            End If

        Else
            nohay = 0
        End If
    
    Else
        Text5 = 0
        nohay = 0
    End If

End Sub
Private Sub Text10_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text10, KeyCode, Shift
End Sub

Private Sub Text10_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
          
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

                Set mi_recordset = New ADODB.Recordset
                Error = False
                Call usersesion.Consulta("Execute Consulta434 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)
            
                Set Label11.DataSource = mi_recordset
                Label11.DataField = "NoPedido"
            
                If Text1.Text = "" Then
                    MsgBox "Introduce un numero de Pedido", vbExclamation + vbOKOnly
                    Text1.SetFocus
                Else
                    'El pedido esta vacio
                
                    If Label11 = "" Then
                        'Cambiar el nombre al Botón
                    
                        cmdAgregar.Caption = "Cancelar"
                        cmdAgregar.Picture = Picture3.Picture
                        cmdAgregar.ToolTipText = "Cancelar"
                    
                        'Cambiar las propiedades a los controles
                    
                        HabilitaControles
                        LimpiaControles
                        BotonesAgregar
                        dt3.Enabled = True
                        dt1.ToolTipText = "La Fecha de Toma de Tallas es el: " & Format(dt1, "dddd, d mmmm yyyy")
                        dt2.ToolTipText = "La Fecha de Anticipo es el: " & Format(dt2, "dddd, d mmmm yyyy")
                        Text6.Text = 60
                        CheckAdicIVA.value = 0
                        CabeceraGrid
                        Text2.SetFocus
                    
                        LlenaCombo3
                        LlenaCombo1
                        Combo3.Enabled = True
                        Combo3.Text = ""
                        Impuesto1Id = 0
                    
                        Grid2.ROW = Grid2.ROW
                        Grid2.col = Grid2.col
                
                        ' Mostrar los números en las filas
                    
                        For i = 1 To Grid2.Rows - 1
                            Grid2.TextMatrix(i, 0) = i
                        Next
        
                        ' Esto indicará que es una nueva fila
                        ' (asignarla a la primera columna de la última fila)
                    
                        Grid2.TextMatrix(Grid2.Rows - 1, 0) = cNuevaFila
        
                    Else
                        MsgBox "El No. de Pedido ya existe, no se puede agregar", vbCritical, "Error al Agregar el No. de Pedido"
                        Text1.Text = ""
                        Text1.SetFocus
                    End If
                End If
        
                'Si se desea Cancelar se cambian las propiedades de los controles
            ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                'Se cambia de nombre este botón y la imagen
            
                cmdAgregar.Caption = "&Agregar"
                cmdAgregar.Picture = Picture1.Picture
                cmdAgregar.ToolTipText = "Agregar un Registro"
                Text1 = ""
                Label38 = ""
                Label39 = ""
                LlenaCombo1
                Llenacombo2
                LlenaCombo3
                llenamodelos
                llenatelas
                CheckAdicIVA.value = 0
                Check1.value = 0
                Check2.value = 0
                Check3.value = 0
                Check4.value = 0
                Check5.value = 0
                Check6.value = 0
                Grid2.Clear
                OcultarControles
                Grid2.Enabled = False
                Grid2.Visible = False
                InhabilitaControles
                LimpiaControles
                BotonesInicial
                Text1.SetFocus
                Impuesto1Id = 0
                Combo3.Text = ""
                Combo3.Enabled = False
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
                
                ReDim aRegsEliminados(0)
                
                If Left(cmdBuscar.Caption, 7) = "&Buscar" Then
            
                    NoPedido = Text1.Text
                
                    'Consulta para traer los datos de acuerdo al No de Pedido
                
                    Error = False
                    Call usersesion.Consulta("Execute Consulta435 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)
                
                    If Error = True Then
                    
                        Call MyError.MensajeError
                    
                        Exit Sub

                    End If
                
                    'Si no hay datos
                
                    If mi_recordset.BOF Then
                        MsgBox "El Pedido No: " & NoPedido & " que busca no existe", vbCritical, "Error al buscar el Pedido"
                        Text1.SetFocus
                    
                    Else
                        'Si hay datos
                        'Se cambia de nombre este botón y la imagen
                    
                        cmdBuscar.Caption = "Cancelar"
                        cmdBuscar.Picture = Picture3.Picture
                        cmdBuscar.ToolTipText = "Cancelar"
                    
                        'El Expediente ya esta cerrado
                    
                        HabilitaControles
                        LimpiaControles
                        BotonesModificar
                        CabeceraGrid
                        ' LlenaCombo1
                        LlenaCombo3
                        Combo3.Enabled = True
                        Combo3.Text = Trim(mi_recordset("Impuesto1").value)
                        Impuesto1Id = mi_recordset("Impuesto1Id").value
                    
                        'Llena los datos de la consulta en cada control
                        'On Error Resume Next
                    
                        Text2 = mi_recordset("NoPedidoEsp").value
                        Text6 = mi_recordset("DiasEntrega").value
                        Set Label12.DataSource = mi_recordset
                        Label12.DataField = "NomCliente"
                        Combo1.Text = Label12
                        Text3 = mi_recordset("NumCliente")
                        Set Label13.DataSource = mi_recordset
                        Label13.DataField = "NomSastre"
                        Combo2.Text = Label13
                        Text4 = mi_recordset("NumSastre")
                        dt1 = mi_recordset("FechaTomaTalla").value
                        dt1.ToolTipText = "La Fecha de Toma de Tallas es el: " & Format(dt1, "dddd, d mmmm yyyy")
                    
                        dt3 = mi_recordset("FechaEntrega").value
                        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(dt3, "dddd, d mmmm yyyy")
                    
                        If mi_recordset("SinCosto").value = 1 Then
                            Check6.value = 1
                            Check1.value = 0
                            Check2.value = 0
                            Check3.value = 0
                            Check4.value = 0
                            Check5.value = 0
                            Check1.Enabled = False
                            Check2.Enabled = False
                            Check3.Enabled = False
                            Check4.Enabled = False
                            Check5.Enabled = False
                            dt2.Enabled = False
                        
                        Else
                        
                            Set Label30.DataSource = mi_recordset
                            Label30.DataField = "Locales"
                        
                            If Label30 = 1 Then
                                Check1.value = 1
                            Else
                                Check2.value = 1
                            End If
                        
                            Set Label46.DataSource = mi_recordset
                            Label46.DataField = "PNuevos"
                        
                            If Label46 = 1 Then
                                Check4.value = 1
                            Else
                                Check5.value = 1
                            End If
                        
                            Set Label43.DataSource = mi_recordset
                            Label43.DataField = "FechaAnticipo"
                        
                            If Label43 <> "S/Anticipo" Then
                                dt2 = Label43
                                Check3.value = 1
                                Check3_Click
                            Else
                                Check3.value = 0
                                Check3_Click
                            End If
                    
                        End If
                    
                        If mi_recordset("AdicionalesIVA").value = 1 Then
                            CheckAdicIVA.value = 1
                        Else
                            CheckAdicIVA.value = 0
                        End If
                    
                        If IsNull(mi_recordset("ObservacionesPed").value) Then
                            Text7 = "."
                        Else
                            Text7 = mi_recordset("ObservacionesPed").value
                        End If
                    
                        CargaGrid2
                        Text2.SelLength = Len(Text2.Text)
                        Text2.SetFocus
                        'LlenaCombo1
                    End If
            
                    'Si se desea Cancelar se cambian las propiedades de los controles
                ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                    'Se cambia de nombre este botón y la imagen
                
                    cmdBuscar.Caption = "&Buscar"
                    cmdBuscar.Picture = Picture2.Picture
                    cmdBuscar.ToolTipText = "Buscar un Registro"
                
                    'Cambiar las propiedades de los controles
                
                    Text1 = ""
                    LlenaCombo1
                    Llenacombo2
                    LlenaCombo3
                    llenamodelos
                    llenatelas
                    OcultarControles
                    Check1.value = 0
                    Check2.value = 0
                    Check3.value = 0
                    Check4.value = 0
                    Check5.value = 0
                    Check6.value = 0
                    CheckAdicIVA.value = 0
                    Grid2.Clear
                    Grid2.Enabled = False
                    Grid2.Visible = False
                    InhabilitaControles
                    LimpiaControles
                    BotonesInicial
                    Text1.SetFocus
                    Impuesto1Id = 0
                    Combo3.Text = ""
                    Combo3.Enabled = False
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
    'Procedimiento para llenar el grid2 o tabla
    
    Dim temp As Integer

    Dim i    As Integer

    Error = False
    Call usersesion.Consulta("Execute Consulta436 '" & Text1 & "'", mi_conexion, mi_recordset, Error, False)
            
    Set Label15.DataSource = mi_recordset
    Label15.DataField = "Coord"
    Set Label16.DataSource = mi_recordset
    Label16.DataField = "Modelo"
    Set Label17.DataSource = mi_recordset
    Label17.DataField = "CveTela"
    Set Label42.DataSource = mi_recordset
    Label42.DataField = "CostoAdicional"
    Set Label19.DataSource = mi_recordset
    Label19.DataField = "Observaciones"
    Set Label77.DataSource = mi_recordset
    Label77.DataField = "PedxModId"
        
    Grid2.Rows = mi_recordset.RecordCount + 1

    i = 1

    While Not mi_recordset.EOF

        Grid2.TextMatrix(i, 1) = Label15  'Coordinado
        Grid2.TextMatrix(i, 2) = Label16  'Modelo
        Grid2.TextMatrix(i, 3) = mi_recordset("FamiliaPrenda")
        Grid2.TextMatrix(i, 4) = Label17  'Clave Tela
        Grid2.TextMatrix(i, 5) = mi_recordset("Composicion")
        Grid2.TextMatrix(i, 6) = Format(mi_recordset("Precio"), "0.00")
        Grid2.TextMatrix(i, 7) = Format(mi_recordset("PorcDesc"), "0.00")
        Grid2.TextMatrix(i, 8) = Format(mi_recordset("MontDesc"), "0.00") 'Label42  'Costo Adicional
        Grid2.TextMatrix(i, 9) = Format(mi_recordset("PrecioFinal"), "0.00")
        Grid2.TextMatrix(i, 10) = Label19  'Observaciones
        Grid2.TextMatrix(i, 11) = Label77  'PedxModId

        mi_recordset.MoveNext
        i = i + 1

    Wend
 
    ' Mostrar los números en las filas
    
    For i = 1 To Grid2.Rows - 1
        Grid2.TextMatrix(i, 0) = i
    Next

    Grid2.ROW = Grid2.ROW
    Grid2.col = Grid2.col

    ' Si es una nueva celda
    
    With Grid2
        .Rows = .Rows + 1
        .TextMatrix(Grid2.ROW, 0) = Grid2.ROW
        .TextMatrix(.Rows - 1, 0) = cNuevaFila
    End With
    
End Sub

Private Sub cmdGuardar_Click()

    If Not CierreProd(Text1.Text, mi_conexion, mi_recordset, Error) Then 'Valida si el pedido ha sido cerrado por producción
        If Not CierreExp(Text1.Text, mi_conexion, mi_recordset, Error) Or oUsuario.EditarPedCerradoPorExp Then 'Valida si el pedido ha sido cerrado por el departamento de expedientes
        
            Dim i As Long

            If Text1.Text = "" Or cmdBuscar.Enabled = True Then
                MsgBox "Verifique que ha ingresado todos los datos", vbExclamation, "Aviso"
                Text1.SetFocus
            Else
                'Consulta para saber si el pedido ya esta guardado
            
                Error = False
                Call usersesion.Consulta("Execute Consulta437 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)
    
                Set Label25.DataSource = mi_recordset
                Label25.DataField = "NoPedido"
            
                'El pedido ya esta guardado
            
                If Label25 <> "" Then
                    MsgBox ("El No. de Pedido ya existe, no se puede Guardar"), vbCritical, "Error al Guardar el Pedido"
    
                Else
                    'El pedido no esta guardado
                
                    NoPedido = Text1.Text
                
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
                
                    ElseIf Text9.Visible = True Then

                        If Text9.Text = "" Then
                            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                        Else
                            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text9.Text
                        End If
                
                    ElseIf Text5.Visible = True Then

                        If Text5.Text = "" Then
                            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                        Else
                            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text5.Text
                        End If
                
                    ElseIf Text10.Visible = True Then

                        If Text10.Text = "" Then
                            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                        Else
                            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text10.Text
                        End If
                    End If
                
                    'Entrar al evento
                
                    OcultarControles
                
                    If Text2.Text = "" Then
                        MsgBox "Proporcione el No. de Pedido Especial", vbInformation + vbOKOnly
                        Text2.SetFocus

                        Exit Sub
                
                    ElseIf Text6.Text = "" Then
                        MsgBox "Proporcione los días estimados a Entregar el Pedido", vbInformation + vbOKOnly
                        Text6.SetFocus

                        Exit Sub
                
                    ElseIf Combo1.Text = "" Then
                        MsgBox "Proporcione el Cliente", vbInformation + vbOKOnly
                        Combo1.SetFocus

                        Exit Sub
                
                    ElseIf Combo2.Text = "" Then
                        MsgBox "Proporcione el Sastre", vbInformation + vbOKOnly
                        Combo2.SetFocus

                        Exit Sub
                
                    ElseIf Combo3.Text = "" Then
                        MsgBox "Proporcione el impuesto de I.V.A.", vbInformation + vbOKOnly
                        Combo3.SetFocus

                        Exit Sub
                
                    ElseIf dt1 = "" Then
                        MsgBox "Proporcione la fecha de Toma de Tallas", vbInformation + vbOKOnly
                        dt1.SetFocus

                        Exit Sub
                
                    ElseIf dt2 = "" Then
                        MsgBox "Proporcione la fecha de Anticipo", vbInformation + vbOKOnly
                        dt2.SetFocus

                        Exit Sub
                
                    ElseIf dt3 < dt1 Or dt3 < dt2 Then
                        MsgBox "La fecha de Entrega no puede ser menor que la Fecha de Anticipo o la Fecha de Toma de Tallas", vbInformation + vbOKOnly
                        dt3.SetFocus

                        Exit Sub
                
                    ElseIf Check4.value = 0 And Check5.value = 0 And Check6.value = 0 Then
                        MsgBox "Seleccione algún precio a usar", vbInformation, "Uniformes Altima"
                        Check4.SetFocus

                        Exit Sub
                
                    ElseIf Grid2.TextMatrix(1, 1) = "" Or Grid2.TextMatrix(1, 2) = "" Or Grid2.TextMatrix(1, 4) = "" Then
                        MsgBox "La tabla de Pedidos debe tener al menos un registro para guardar. Llena los campos de la fila 1 o si lo prefieres Cancela la captura del pedido", vbInformation + vbOKOnly

                        Exit Sub
                                        
                    Else

                        If Text3.Text = "" Then
                            combo1_Click

                            If Text3 = "" Then
                                MsgBox "El Cliente que selecciono no existe, Seleccione uno del combo", vbCritical, "Cliente no Valido"

                                If Len(Combo1) <> 0 Then
                                    Combo1.SelLength = Len(Combo1)
                                    Combo1.SetFocus

                                    Exit Sub

                                Else
                                    Combo1.SetFocus

                                    Exit Sub

                                End If
                            End If
                        End If
                    
                        If Text4.Text = "" Then
                            Combo2_Click

                            If Text4 = "" Then
                                MsgBox "El Sastre que selecciono no existe, Seleccione uno del combo", vbCritical, "Sastre no Valido"

                                If Len(Combo2) <> 0 Then
                                    Combo2.SelLength = Len(Combo2)
                                    Combo2.SetFocus

                                    Exit Sub

                                Else
                                    Combo2.SetFocus

                                    Exit Sub

                                End If
                            End If
                        End If
                    
                        If Text7.Text = "" Then
                            Text7.Text = "."
                        End If
                    
                        If CheckAdicIVA.value = 1 Then
                            Label74 = 1
                        ElseIf CheckAdicIVA.value = 0 Then
                            Label74 = 0
                        End If
                    
                        If Check6.value = 0 Then
                            If Check1.value = 0 And Check2.value = 0 Then
                                MsgBox "Seleccione algún tipo de precio", vbInformation, "Uniformes Altima"
                                Check1.SetFocus

                                Exit Sub

                            End If
                        End If
                    
                        If Check6.value = 1 Then
                            Label47 = 0
                            Label48 = 0
                            Label49 = 1
                            Label44 = "S/Anticipo"
                            Label38 = 0
                            Label39 = 0
                        
                        Else

                            If Check1.value = 1 Then
                                Label38 = 1
                                Label39 = 0
                            ElseIf Check2.value = 1 Then
                                Label38 = 0
                                Label39 = 1
                            End If
                        
                            If Check3.value = 1 Then
                                Label44 = dt2
                            ElseIf Check3.value = 0 Then
                                Label44 = "S/Anticipo"
                            End If
                        
                            If Check4.value = 1 Then
                                Label47 = 1
                                Label48 = 0
                                Label49 = 0
                            ElseIf Check5.value = 1 Then
                                Label47 = 0
                                Label48 = 1
                                Label49 = 0
                            End If
                        End If
                                        
                        'Procedimiento para saber si las filas del grid2 & _
                         han sido llenado correctamente
                    
                        For i = 1 To Grid2.Rows - 1

                            If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                                If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 2) = "" Or Grid2.TextMatrix(i, 4) = "" Then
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
                                                          
                        ExportarExcel
                    
                        'Inserta el registro en la tabla TPedidos
                
                        Inserta = "Execute Agregar75 "
                        Inserta = Inserta & "'" & Text1.Text & "',"
                        Inserta = Inserta & "'" & Text2.Text & "',"
                        Inserta = Inserta & "" & Text3.Text & ","
                        Inserta = Inserta & "" & Text4.Text & ","
                        Inserta = Inserta & "'" & Format(dt1, "yyyymmdd") & "',"
                        Inserta = Inserta & "'" & Label44 & "',"
                        Inserta = Inserta & "'" & Format(dt3, "yyyymmdd") & "',"
                        Inserta = Inserta & "" & Text6.Text & ","
                        Inserta = Inserta & "'" & Text7.Text & "',"
                        Inserta = Inserta & "" & Label38 & ","
                        Inserta = Inserta & "" & Label39 & ","
                        Inserta = Inserta & "" & Label47 & ","
                        Inserta = Inserta & "" & Label48 & ","
                        Inserta = Inserta & "" & Label49 & ","
                        Inserta = Inserta & "" & Label74 & ","
                        Inserta = Inserta & "" & Impuesto1Id & ","
                        Inserta = Inserta & "" & oUsuario.UsuarioId & ""
                        
                        Error = False
                        registro = 0
                        Set mi_comando = Nothing
                        Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
                    
                        If Error = True Then
                            Call MyError.MensajeError

                            Exit Sub

                        End If
                    
                        'Aparece la Pantalla de Proceso
                    
                        FProceso.Visible = True
                        LbProceso.Caption = " Espere un momento mientra se guarda el pedido."
                        LbCaso.Caption = "Guardando..."
                    
                        Set_Barra
                        RegTot = Grid2.Rows - 1
                    
                        'Ciclo para insertar registros
                    
                        For i = 1 To Grid2.Rows - 1
                        
                            'Barra de Estado del porcentaje que se va recorriendo de acuerdo al guardado
                        
                            If i < Grid2.Rows Then
                                DibujaBarra (i / RegTot)
                            End If
                        
                            'Inicia la inserción de Registros
                        
                            If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                                If Grid2.TextMatrix(i, 1) <> "" And Grid2.TextMatrix(i, 2) <> "" And Grid2.TextMatrix(i, 4) <> "" Then
                                
                                    If Grid2.TextMatrix(i, 8) = "" Then
                                        Grid2.TextMatrix(i, 8) = 0
                                    End If
                                
                                    If Grid2.TextMatrix(i, 10) = "" Then
                                        Grid2.TextMatrix(i, 10) = "."
                                    End If
                                
                                    'Consulta para saber si la CveTela ya esta dada de alta
                                
                                    Error = False
                                    Call usersesion.Consulta("Execute Consulta438 '" & Grid2.TextMatrix(i, 2) & "'", mi_conexion, mi_recordset, Error, False)
                                
                                    If Error = True Then
                                    
                                        'Elimina los datos de TPedXMod
                                    
                                        Elimina = "Execute Eliminar44 '" & Text1 & "'"
                                    
                                        Error = False
                                        registro = 0
                                        Set mi_comando = Nothing
                                        Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                                                        
                                        'Por ultimo elimina los datos de TPedidos
                                    
                                        Elimina = "Execute Eliminar45 '" & Text1 & "'"
                                    
                                        Error = False
                                        registro = 0
                                        Set mi_comando = Nothing
                                        Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                    
                                        Call MyError.MensajeError
                                        FProceso.Visible = False

                                        Exit Sub

                                    End If
                                
                                    Set Label71.DataSource = mi_recordset
                                    Label71.DataField = "CveRuta"
                                    Set Label75.DataSource = mi_recordset
                                    Label75.DataField = "CvePrenda"
                                    Set Label76.DataSource = mi_recordset
                                    Label76.DataField = "TipoPrenda"
                                
                                    If Label71 = "" Then
                                        Label71 = 1
                                    End If
                                
                                    'Se busca la linea de la tela seleccionada
                                
                                    Error = False
                                    Call usersesion.Consulta("Execute Consulta439 '" & Grid2.TextMatrix(i, 4) & "'", mi_conexion, mi_recordset, Error, False)
                                
                                    If Error = True Then
                                        'Elimina los datos de TPedXMod
                                    
                                        Elimina = "Execute Eliminar46 '" & Text1 & "'"
                                    
                                        Error = False
                                        registro = 0
                                        Set mi_comando = Nothing
                                        Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                                                        
                                        'Por ultimo elimina los datos de TPedidos
                                    
                                        Elimina = "Execute Eliminar47 '" & Text1 & "'"
                                    
                                        Error = False
                                        registro = 0
                                        Set mi_comando = Nothing
                                        Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                    
                                        Call MyError.MensajeError
                                        FProceso.Visible = False

                                        Exit Sub

                                    End If
                                
                                    Set Label50.DataSource = mi_recordset
                                    Label50.DataField = "LinTela"
                                                             
                                    'Saca la linea de la tela
                                
                                    Dim tela          As String

                                    Dim CvePrendaProd As Integer
                                
                                    tela = Right(Label50, 2)
                                
                                    If Label76 = "Saco" Or Label76 = "Chaleco" Or Label76 = "Abrigo" Then
                                        If tela = "CD" Then
                                            CvePrendaProd = Label75 + 1
                                        
                                        Else
                                            CvePrendaProd = Label75
                                        End If

                                    Else
                                        CvePrendaProd = Label75
                                    End If
                                
                                    'Dependiendo del tipo de precios escogidos
                                
                                    If Label49 = 1 Then
                                        'Datos a insertar
                                    
                                        Inserta = "Execute AgregarTPedXMod2 "
                                        Inserta = Inserta & "'" & Text1.Text & "'," 'NoPedido
                                        Inserta = Inserta & "" & Grid2.TextMatrix(i, 0) & "," 'Consecutivo
                                        Inserta = Inserta & "" & Grid2.TextMatrix(i, 1) & "," 'Coordinado
                                        Inserta = Inserta & "'" & Grid2.TextMatrix(i, 2) & "'," 'Modelo
                                        Inserta = Inserta & "'" & Grid2.TextMatrix(i, 4) & "'," 'CveTela
                                        Inserta = Inserta & Val(Grid2.TextMatrix(i, 8)) & "," 'MontDesc
                                        Inserta = Inserta & "'" & Grid2.TextMatrix(i, 10) & "'," 'Observaciones
                                        Inserta = Inserta & Val(Grid2.TextMatrix(i, 9)) & ", " 'PrecioFinal
                                        Inserta = Inserta & "" & Label71 & "," 'CveRuta
                                        Inserta = Inserta & "" & CvePrendaProd & ", " 'CvePrenda
                                        Inserta = Inserta & Val(Grid2.TextMatrix(i, 6)) & ", " 'PrecioOriginal
                                        Inserta = Inserta & Val(Grid2.TextMatrix(i, 7)) 'PorcDesc
                                    
                                        Error = False
                                        registro = 0
                                        Set mi_comando = Nothing
                                        Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
                                    
                                        If Error = True Then
                                        
                                            'Elimina los datos de TPedXMod
                                        
                                            Elimina = "Execute Eliminar48 '" & Text1 & "'"
                                        
                                            Error = False
                                            registro = 0
                                            Set mi_comando = Nothing
                                            Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                                                            
                                            'Por ultimo elimina los datos de TPedidos
                                        
                                            Elimina = "Execute Eliminar49 '" & Text1 & "'"
                                        
                                            Error = False
                                            registro = 0
                                            Set mi_comando = Nothing
                                            Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                        
                                            Call MyError.MensajeError
                                            FProceso.Visible = False

                                            Exit Sub

                                        End If
                                    
                                    Else
                                        Error = False
                                        Call usersesion.Consulta("Execute Consulta440 '" & Grid2.TextMatrix(i, 2) & "'", mi_conexion, mi_recordset, Error, False)
                                        
                                        If Error = True Then
                                    
                                            'Elimina los datos de TPedXMod
                                        
                                            Elimina = "Execute Eliminar50 '" & Text1 & "'"
                                        
                                            Error = False
                                            registro = 0
                                            Set mi_comando = Nothing
                                            Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                                                            
                                            'Por ultimo elimina los datos de TPedidos
                                        
                                            Elimina = "Execute Eliminar51 '" & Text1 & "'"
                                        
                                            Error = False
                                            registro = 0
                                            Set mi_comando = Nothing
                                            Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                        
                                            Call MyError.MensajeError
                                            FProceso.Visible = False

                                            Exit Sub

                                        End If
                                    
                                        'Consulta que trae los diferentes precios, la & _
                                         linea de la tela y el costo adicional de cada consecutivo
                                    
                                        Set Label52.DataSource = mi_recordset
                                        Label52.DataField = "PolLoc"
                                        Label52 = Label52
                                        Set Label53.DataSource = mi_recordset
                                        Label53.DataField = "OtraLoc"
                                        Label53 = Label53
                                        Set Label54.DataSource = mi_recordset
                                        Label54.DataField = "PolFor"
                                        Label54 = Label54
                                        Set Label55.DataSource = mi_recordset
                                        Label55.DataField = "OtraFor"
                                        Label55 = Label55
                                        Set Label56.DataSource = mi_recordset
                                        Label56.DataField = "PolLocN"
                                        Label56 = Label56
                                        Set Label57.DataSource = mi_recordset
                                        Label57.DataField = "OtraLocN"
                                        Label57 = Label57
                                        Set Label58.DataSource = mi_recordset
                                        Label58.DataField = "PolForN"
                                        Label58 = Label58
                                        Set Label59.DataSource = mi_recordset
                                        Label59.DataField = "OtraForN"
                                        Label59 = Label59
                                                
                                        '                                   'Si label38 es igual a 1 son precios locales
                                    
                                        If Label38 = 1 Then

                                            'Si label47 es igual a 1 son Precios Locales Nuevos
                                            If Label47 = 1 Then
                                                ctela = Mid(Label50, 3, 1)

                                                If ctela = "P" Then
                                                    cantidad = Label56
                                                    cantidadAdic = Grid2.TextMatrix(i, 8)
                                                    Label60 = cantidad + cantidadAdic
                                                Else
                                                    cantidad = Label57
                                                    cantidadAdic = Grid2.TextMatrix(i, 8)
                                                    Label60 = cantidad + cantidadAdic
                                                End If
                                            
                                                'Si label48 es igual a 1 son Precios Locales Anteriores
                                            ElseIf Label48 = 1 Then
                                                ctela = Mid(Label50, 3, 1)

                                                If ctela = "P" Then
                                                    cantidad = Label52
                                                    cantidadAdic = Grid2.TextMatrix(i, 8)
                                                    Label60 = cantidad + cantidadAdic
                                                Else
                                                    cantidad = Label53
                                                    cantidadAdic = Grid2.TextMatrix(i, 8)
                                                    Label60 = cantidad + cantidadAdic
                                                End If
                                            End If
                                        
                                            'Si label39 es igual a 1 son Precios Foraneos
                                        ElseIf Label39 = 1 Then
                                            'Si label47 es igual a 1 son Precios Foraneos Nuevos
                                        
                                            If Label47 = 1 Then
                                                ctela = Mid(Label50, 3, 1)

                                                If ctela = "P" Then
                                                    cantidad = Label58
                                                    cantidadAdic = Grid2.TextMatrix(i, 8)
                                                    Label60 = cantidad + cantidadAdic
                                                Else
                                                    cantidad = Label59
                                                    cantidadAdic = Grid2.TextMatrix(i, 8)
                                                    Label60 = cantidad + cantidadAdic
                                                End If
                                            
                                                'Si label148 es igual a 1 son Precios Foraneos Anteriores
                                            ElseIf Label48 = 1 Then
                                                ctela = Mid(Label50, 3, 1)

                                                If ctela = "P" Then
                                                    cantidad = Label54
                                                    cantidadAdic = Grid2.TextMatrix(i, 8)
                                                    Label60 = cantidad + cantidadAdic
                                                Else
                                                    cantidad = Label55
                                                    cantidadAdic = Grid2.TextMatrix(i, 8)
                                                    Label60 = cantidad + cantidadAdic
                                                End If
                                            End If
                                        End If
                                    
                                        'Datos a insertar
                                    
                                        Inserta = "Execute AgregarTPedXMod2 "
                                        Inserta = Inserta & "'" & Text1.Text & "'," 'NoPedido
                                        Inserta = Inserta & "" & Grid2.TextMatrix(i, 0) & "," 'Consecutivo
                                        Inserta = Inserta & "" & Grid2.TextMatrix(i, 1) & "," 'Coordinado
                                        Inserta = Inserta & "'" & Grid2.TextMatrix(i, 2) & "'," 'Modelo
                                        Inserta = Inserta & "'" & Grid2.TextMatrix(i, 4) & "'," 'CveTela
                                        Inserta = Inserta & Val(Grid2.TextMatrix(i, 8)) & "," 'MontDesc
                                        Inserta = Inserta & "'" & Grid2.TextMatrix(i, 10) & "'," 'Observaciones
                                        Inserta = Inserta & Val(Grid2.TextMatrix(i, 9)) & ", " 'PrecioFinal
                                        Inserta = Inserta & "" & Label71 & "," 'CveRuta
                                        Inserta = Inserta & "" & CvePrendaProd & ", " 'CvePrenda
                                        Inserta = Inserta & Val(Grid2.TextMatrix(i, 6)) & ", " 'PrecioOriginal
                                        Inserta = Inserta & Val(Grid2.TextMatrix(i, 7)) 'PorcDesc
                                    
                                        Error = False
                                        registro = 0
                                        Set mi_comando = Nothing
                                        Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
                                    
                                        If Error = True Then
                                            'Elimina los datos de TPedXMod
                                        
                                            Elimina = "Execute Eliminar52 '" & Text1 & "'"
                                        
                                            Error = False
                                            registro = 0
                                            Set mi_comando = Nothing
                                            Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                                                            
                                            'Por ultimo elimina los datos de TPedidos
                                        
                                            Elimina = "Execute Eliminar53 '" & Text1 & "'"
                                        
                                            Error = False
                                            registro = 0
                                            Set mi_comando = Nothing
                                            Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                        
                                            Call MyError.MensajeError
                                            FProceso.Visible = False

                                            Exit Sub

                                        End If
                                    
                                    End If
                                End If
                            End If

                        Next
        
                        'La pantalla del proceso se oculta
                    
                        FProceso.Visible = False
                    
                        If registro > 0 Then
                            MsgBox "El registro se ha insertado", vbInformation + vbOKOnly
                            cmdAgregar.Caption = "&Agregar"
                            cmdAgregar.Picture = Picture1.Picture
                            cmdAgregar.ToolTipText = "Agrega un Registro"
                            cmdAgregar.Enabled = True
                            Text1 = ""
                            LimpiaControles
                            LlenaCombo1
                            Llenacombo2
                            LlenaCombo3
                            llenamodelos
                            llenatelas
                            Check1.value = 0
                            Check2.value = 0
                            Check3.value = 0
                            Check4.value = 0
                            Check5.value = 0
                            Check6.value = 0
                            CheckAdicIVA.value = 0
                            OcultarControles
                            Grid2.Clear
                            Grid2.Enabled = False
                            Grid2.Visible = False
                            InhabilitaControles
                            BotonesInicial
                            Text1.SetFocus
                            Impuesto1Id = 0
                            Combo3.Text = ""
                            Combo3.Enabled = False
                        End If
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

                If Text2.Text = "" Then
                    MsgBox "Proporcione el No. de Pedido Especial", vbInformation + vbOKOnly
                    Text2.SetFocus

                    Exit Sub
            
                ElseIf Text6.Text = "" Then
                    MsgBox "Proporcione los días estimados a Entregar el Pedido", vbInformation + vbOKOnly
                    Text6.SetFocus

                    Exit Sub
            
                ElseIf Combo1.Text = "" Then
                    MsgBox "Proporcione el Cliente", vbInformation + vbOKOnly
                    Combo1.SetFocus

                    Exit Sub
            
                ElseIf Combo2.Text = "" Then
                    MsgBox "Proporcione el Sastre", vbInformation + vbOKOnly
                    Combo2.SetFocus

                    Exit Sub
                
                ElseIf Combo3.Text = "" Then
                    MsgBox "Proporcione el impuesto de I.V.A.", vbInformation + vbOKOnly
                    Combo3.SetFocus

                    Exit Sub
            
                ElseIf dt1 = "" Then
                    MsgBox "Proporcione la fecha de Toma de Tallas", vbInformation + vbOKOnly
                    dt1.SetFocus

                    Exit Sub
            
                ElseIf dt2 = "" Then
                    MsgBox "Proporcione la fecha de Anticipo", vbInformation + vbOKOnly
                    dt2.SetFocus

                    Exit Sub
            
                ElseIf Check4.value = 0 And Check5.value = 0 And Check6.value = 0 Then
                    MsgBox "Seleccione algún precio a usar", vbInformation, "Uniformes Altima"
                    Check4.SetFocus

                    Exit Sub
                
                ElseIf Grid2.TextMatrix(1, 1) = "" Or Grid2.TextMatrix(1, 2) = "" Or Grid2.TextMatrix(1, 4) = "" Then
                    MsgBox "La tabla de Pedidos debe tener al menos un registro para guardar. Llena los campos de la fila 1 o si lo prefieres Cancela la captura del pedido", vbInformation + vbOKOnly

                    Exit Sub
            
                Else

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
                
                    ElseIf Text9.Visible = True Then

                        If Text9.Text = "" Then
                            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                        Else
                            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text9.Text
                        End If
                
                    ElseIf Text5.Visible = True Then

                        If Text5.Text = "" Then
                            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                        Else
                            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text5.Text
                        End If
                
                    ElseIf Text10.Visible = True Then

                        If Text10.Text = "" Then
                            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                        Else
                            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text10.Text
                        End If
                    End If
                
                    'Entrar al procedimiento
                
                    OcultarControles
                
                    If Check6.value = 0 Then 'Sin Costo
                        If Check1.value = 0 And Check2.value = 0 Then 'Si no ha seleccionado precios Locales ni precios foraneos
                            MsgBox "Seleccione algún tipo de precio", vbInformation, "Uniformes Altima"
                            Check1.SetFocus

                            Exit Sub

                        End If
                    End If
                
                    If Text3.Text = "" Then 'Número de cliente
                        combo1_Click

                        If Text3 = "" Then
                            MsgBox "El Cliente que selecciono no existe, Seleccione uno del combo", vbCritical, "Cliente no Valido"

                            If Len(Combo1) <> 0 Then
                                Combo1.SelLength = Len(Combo1)
                                Combo1.SetFocus

                                Exit Sub

                            Else
                                Combo1.SetFocus

                                Exit Sub

                            End If
                        End If
                    End If
                
                    If Text4.Text = "" Then 'Clave del sastre
                        Combo2_Click

                        If Text4 = "" Then
                            MsgBox "El Sastre que selecciono no existe, Seleccione uno del combo", vbCritical, "Sastre no Valido"

                            If Len(Combo2) <> 0 Then
                                Combo2.SelLength = Len(Combo2)
                                Combo2.SetFocus

                                Exit Sub

                            Else
                                Combo2.SetFocus

                                Exit Sub

                            End If
                        End If
                    End If
                
                    If Text7.Text = "" Then 'Observaciones del pedido
                        Text7.Text = "."
                    End If
                
                    If CheckAdicIVA.value = 1 Then 'calcular IVA para los adicionales
                        Label74 = 1
                    ElseIf CheckAdicIVA.value = 0 Then
                        Label74 = 0
                    End If
                
                    If Check6.value = 1 Then 'Sin Costo
                        Label47 = 0
                        Label48 = 0
                        Label49 = 1
                        Label44 = "S/Anticipo"
                        Label38 = 0
                        Label39 = 0
                    
                    Else

                        If Check1.value = 1 Then 'Tipo precio Local
                            Label38 = 1
                            Label39 = 0
                        ElseIf Check2.value = 1 Then 'Tipo de precio foraneo
                            Label38 = 0
                            Label39 = 1
                        End If
                    
                        If Check3.value = 1 Then 'Pagaron anticipo
                            Label44 = dt2
                        ElseIf Check3.value = 0 Then 'No pagaron anticipo
                            Label44 = "S/Anticipo"
                        End If
                    
                        If Check4.value = 1 Then 'Precios nuevos
                            Label47 = 1
                            Label48 = 0
                            Label49 = 0
                        ElseIf Check5.value = 1 Then 'Precios anteriores
                            Label47 = 0
                            Label48 = 1
                            Label49 = 0
                        End If
                    End If
                
                    Dim i As Integer
                
                    'Verifica que las filas del grid2 este llenadas correctamente
                
                    For i = 1 To Grid2.Rows - 1

                        If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                            If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 2) = "" Or Grid2.TextMatrix(i, 4) = "" Then
                                If MsgBox("La Fila " & i & " no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then

                                    Exit Sub

                                Else
                                    EliminarFila (i)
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
                
                    ExportarExcel
                    
                    'Elimina los registros en las tablas TPedxMod y TPersonalxCan
                    
                    For xConta = LBound(aRegsEliminados) + 1 To UBound(aRegsEliminados)
                        xQuery = "Execute EliminarRegPedxMod " & aRegsEliminados(xConta) & ""
                    
                        Error = False
                        registro = 0
                        Set mi_comando = Nothing
                        Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
                    Next
                    
                    'Actualiza en la tabla TPedidos
                    
                    Actualiza = "Execute Actualizar86 "
                    Actualiza = Actualiza & "'" & Text1.Text & "',"
                    Actualiza = Actualiza & "" & Text3.Text & ","
                    Actualiza = Actualiza & "'" & Text2.Text & "',"
                    Actualiza = Actualiza & "" & Text4.Text & ","
                    Actualiza = Actualiza & "'" & Format(dt1.value, "yyyymmdd") & "',"
                    Actualiza = Actualiza & "'" & Label44 & "',"
                    Actualiza = Actualiza & "'" & Format(dt3.value, "yyyymmdd") & "',"
                    Actualiza = Actualiza & "" & Text6.Text & ","
                    Actualiza = Actualiza & "'" & Text7.Text & "',"
                    Actualiza = Actualiza & "" & Label38 & ","
                    Actualiza = Actualiza & "" & Label39 & ","
                    Actualiza = Actualiza & "" & Label47 & ","
                    Actualiza = Actualiza & "" & Label48 & ","
                    Actualiza = Actualiza & "" & Label49 & ","
                    Actualiza = Actualiza & "" & Label74 & ","
                    Actualiza = Actualiza & "" & Impuesto1Id & ","
                    Actualiza = Actualiza & "" & oUsuario.UsuarioId & ""
                
                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
                
                    If Error = True Then
                        Call MyError.MensajeError

                        Exit Sub

                    End If
                    
                    FProceso.Visible = True
                    Set_Barra
                    LbProceso.Caption = " Espere un momento mientra se modifica el pedido."
                    LbCaso.Caption = "Modificando..."
                    RegTot = Grid2.Rows - 1
                
                    'Ciclo de actualización de registros
                
                    For i = 1 To Grid2.Rows - 1
                    
                        'Barra de Estado del porcentaje que se va recorriendo de acuerdo al guardado

                        If i < Grid2.Rows Then
                            DibujaBarra (i / RegTot)
                        End If
                
                        If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                            If Grid2.TextMatrix(i, 1) <> "" And Grid2.TextMatrix(i, 2) <> "" And Grid2.TextMatrix(i, 4) <> "" Then
                                If Grid2.TextMatrix(i, 8) = "" Then
                                    Grid2.TextMatrix(i, 8) = 0
                                End If
                            
                                If Grid2.TextMatrix(i, 10) = "" Then
                                    Grid2.TextMatrix(i, 10) = "."
                                End If
                                
                                'Se busca la clave de ruta de la prenda
                                
                                Error = False
                                Call usersesion.Consulta("Execute Consulta441 '" & Grid2.TextMatrix(i, 2) & "'", mi_conexion, mi_recordset, Error, False)
                                                       
                                If Error = True Then
                                    Call MyError.MensajeError
                                    FProceso.Visible = False

                                    Exit Sub

                                End If
                            
                                Set Label73.DataSource = mi_recordset
                                Label73.DataField = "CveRuta"
                                Set Label75.DataSource = mi_recordset
                                Label75.DataField = "CvePrenda"
                                Set Label76.DataSource = mi_recordset
                                Label76.DataField = "TipoPrenda"
                            
                                If Label73 = "" Then
                                    Label73 = 1
                                End If
                                
                                'Se busca la linea de la tela seleccionada
                                
                                Error = False
                                Call usersesion.Consulta("Execute Consulta442 '" & Grid2.TextMatrix(i, 4) & "'", mi_conexion, mi_recordset, Error, False)
                            
                                If Error = True Then
                                    Call MyError.MensajeError
                                    FProceso.Visible = False

                                    Exit Sub

                                End If
                            
                                Set Label69.DataSource = mi_recordset
                                Label69.DataField = "LinTela"
                                
                                'Saca la linea de la tela
                                
                                Dim tela          As String

                                Dim CvePrendaProd As Integer
                            
                                tela = Right(Label69, 2)
                            
                                If Label76 = "Saco" Or Label76 = "Chaleco" Or Label76 = "Abrigo" Then
                                    If tela = "CD" Then
                                        CvePrendaProd = Label75 + 1
                                    
                                    Else
                                        CvePrendaProd = Label75
                                    End If

                                Else
                                    CvePrendaProd = Label75
                                End If
                                
                                If Label49 = 1 Then
                                    If Len(Grid2.TextMatrix(i, 11)) > 0 Then 'Actualiza el registro por su identity "PedxModId"
                                        Actualiza = "Execute ActualizarTPedXMod2 "
                                        Actualiza = Actualiza & "" & Grid2.TextMatrix(i, 11) & "," 'PedxModId
                                        Actualiza = Actualiza & "'" & Text1.Text & "'," 'NoPedido
                                        Actualiza = Actualiza & "" & i & "," 'Consecutivo
                                        Actualiza = Actualiza & "" & Grid2.TextMatrix(i, 1) & "," 'Coordinado
                                        Actualiza = Actualiza & "'" & Grid2.TextMatrix(i, 2) & "'," 'Modelo
                                        Actualiza = Actualiza & "'" & Grid2.TextMatrix(i, 4) & "'," 'CveTela
                                        Actualiza = Actualiza & "0," 'MontDesc
                                        Actualiza = Actualiza & "'" & Grid2.TextMatrix(i, 10) & "'," 'Observaciones
                                        Actualiza = Actualiza & "0," 'PrecioFinal
                                        Actualiza = Actualiza & "" & Label73 & ", " 'CveRuta
                                        Actualiza = Actualiza & "0, " 'PrecioOriginal
                                        Actualiza = Actualiza & "0" 'PorcDesc
                                    
                                        Error = False
                                        registro = 0
                                        Set mi_comando = Nothing
                                        Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
                                    Else
                                        Inserta = "Execute Agregar78 "
                                        Inserta = Inserta & "'" & Text1.Text & "'," 'NoPedido
                                        Inserta = Inserta & "" & i & "," 'Consecutivo
                                        Inserta = Inserta & "" & Grid2.TextMatrix(i, 1) & "," 'Coordinado
                                        Inserta = Inserta & "'" & Grid2.TextMatrix(i, 2) & "'," 'Modelo
                                        Inserta = Inserta & "'" & Grid2.TextMatrix(i, 4) & "'," 'CveTela
                                        Inserta = Inserta & "0,"
                                        Inserta = Inserta & "'" & Grid2.TextMatrix(i, 10) & "',"
                                        Inserta = Inserta & "0,"
                                        Inserta = Inserta & "" & Label73 & ","
                                        Inserta = Inserta & "" & CvePrendaProd & ""
                
                                        Error = False
                                        registro = 0
                                        Set mi_comando = Nothing
                                        Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
                                    End If
                                    
                                    If Error = True Then
                                        Call MyError.MensajeError
                                        FProceso.Visible = False

                                        Exit Sub

                                    End If

                                Else
                                    'Consulta que trae los diferentes precios, la & _
                                     linea de la tela y el costo adicional de cada consecutivo
                                
                                    Error = False
                                    Call usersesion.Consulta("Execute Consulta443 '" & Grid2.TextMatrix(i, 2) & "'", mi_conexion, mi_recordset, Error, False)
                                
                                    If Error = True Then
                                        Call MyError.MensajeError
                                        FProceso.Visible = False

                                        Exit Sub

                                    End If
                                
                                    Set Label61.DataSource = mi_recordset
                                    Label61.DataField = "PolLoc"
                                    Label61 = Label61
                                    Set Label62.DataSource = mi_recordset
                                    Label62.DataField = "OtraLoc"
                                    Label62 = Label62
                                    Set Label63.DataSource = mi_recordset
                                    Label63.DataField = "PolFor"
                                    Label63 = Label63
                                    Set Label64.DataSource = mi_recordset
                                    Label64.DataField = "OtraFor"
                                    Label64 = Label64
                                    Set Label65.DataSource = mi_recordset
                                    Label65.DataField = "PolLocN"
                                    Label65 = Label65
                                    Set Label66.DataSource = mi_recordset
                                    Label66.DataField = "OtraLocN"
                                    Label66 = Label66
                                    Set Label67.DataSource = mi_recordset
                                    Label67.DataField = "PolForN"
                                    Label67 = Label67
                                    Set Label68.DataSource = mi_recordset
                                    Label68.DataField = "OtraForN"
                                    Label68 = Label68
                                
                                    'Si label38 es igual a 1 son precios locales
                                    
                                    If Label38 = 1 Then

                                        'Si label47 es igual a 1 son Precios Locales Nuevos
                                    
                                        If Label47 = 1 Then
                                            ctela = Mid(Label69, 3, 1)

                                            If ctela = "P" Then
                                                cantidad = Label65
                                                cantidadAdic = Grid2.TextMatrix(i, 8)
                                                Label70 = cantidad + cantidadAdic
                                            Else
                                                cantidad = Label66
                                                cantidadAdic = Grid2.TextMatrix(i, 8)
                                                Label70 = cantidad + cantidadAdic
                                            End If
                                        
                                            'Si label48 es igual a 1 son Precios Locales Anteriores
                                        ElseIf Label48 = 1 Then
                                            ctela = Mid(Label69, 3, 1)

                                            If ctela = "P" Then
                                                cantidad = Label61
                                                cantidadAdic = Grid2.TextMatrix(i, 8)
                                                Label70 = cantidad + cantidadAdic
                                            Else
                                                cantidad = Label62
                                                cantidadAdic = Grid2.TextMatrix(i, 8)
                                                Label70 = cantidad + cantidadAdic
                                            End If
                                        End If
                                        
                                        'Si label39 es igual a 1 son Precios Foraneos
                                    ElseIf Label39 = 1 Then

                                        'Si label47 es igual a 1 son Precios Foraneos Nuevos
                                        If Label47 = 1 Then
                                            ctela = Mid(Label69, 3, 1)

                                            If ctela = "P" Then
                                                cantidad = Label67
                                                cantidadAdic = Grid2.TextMatrix(i, 8)
                                                Label70 = cantidad + cantidadAdic
                                            Else
                                                cantidad = Label68
                                                cantidadAdic = Grid2.TextMatrix(i, 8)
                                                Label70 = cantidad + cantidadAdic
                                            End If
                                        
                                            'Si label148 es igual a 1 son Precios Foraneos Anteriores
                                        ElseIf Label48 = 1 Then
                                            ctela = Mid(Label69, 3, 1)

                                            If ctela = "P" Then
                                                cantidad = Label63
                                                cantidadAdic = Grid2.TextMatrix(i, 8)
                                                Label70 = cantidad + cantidadAdic
                                            Else
                                                cantidad = Label64
                                                cantidadAdic = Grid2.TextMatrix(i, 8)
                                                Label70 = cantidad + cantidadAdic
                                            End If
                                        End If
                                    End If
                                    
                                    If Len(Grid2.TextMatrix(i, 11)) > 0 Then 'Actualiza el registro atraves de su identity "PedxModId"
                                        Actualiza = "Execute ActualizarTPedXMod3 "
                                        Actualiza = Actualiza & "" & Grid2.TextMatrix(i, 11) & "," 'PedxModId
                                        Actualiza = Actualiza & "'" & Text1.Text & "'," 'NoPedido
                                        Actualiza = Actualiza & "" & i & "," 'Consecutivo
                                        Actualiza = Actualiza & "" & Grid2.TextMatrix(i, 1) & "," 'Coordinado
                                        Actualiza = Actualiza & "'" & Grid2.TextMatrix(i, 2) & "'," 'Modelo
                                        Actualiza = Actualiza & "'" & Grid2.TextMatrix(i, 4) & "'," 'CveTela
                                        Actualiza = Actualiza & Val(Grid2.TextMatrix(i, 8)) & ", " 'MontDesc
                                        Actualiza = Actualiza & "'" & Grid2.TextMatrix(i, 10) & "'," 'Observaciones
                                        Actualiza = Actualiza & Val(Grid2.TextMatrix(i, 9)) & "," 'PrecioFinal
                                        Actualiza = Actualiza & "" & Label73 & ", " 'CveRuta
                                        Actualiza = Actualiza & "" & CvePrendaProd & ", "
                                        Actualiza = Actualiza & Val(Grid2.TextMatrix(i, 6)) & ", " 'PrecioOriginal
                                        Actualiza = Actualiza & Val(Grid2.TextMatrix(i, 7)) 'PorcDesc
    
                                        Error = False
                                        registro = 0
                                        Set mi_comando = Nothing
                                        Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
                                    Else
                                        Inserta = "Execute AgregarTPedXMod2 "
                                        Inserta = Inserta & "'" & Text1.Text & "'," 'NoPedido
                                        Inserta = Inserta & "" & i & "," 'Consecutivo
                                        Inserta = Inserta & "" & Grid2.TextMatrix(i, 1) & "," 'Coordinado
                                        Inserta = Inserta & "'" & Grid2.TextMatrix(i, 2) & "'," 'Modelo
                                        Inserta = Inserta & "'" & Grid2.TextMatrix(i, 4) & "'," 'CveTela
                                        Inserta = Inserta & Val(Grid2.TextMatrix(i, 8)) & "," 'MontDesc
                                        Inserta = Inserta & "'" & Grid2.TextMatrix(i, 10) & "'," 'Observaciones
                                        Inserta = Inserta & Val(Grid2.TextMatrix(i, 9)) & ", " 'PrecioFinal
                                        Inserta = Inserta & "" & Label73 & "," 'CveRuta
                                        Inserta = Inserta & "" & CvePrendaProd & ", " 'CvePrenda
                                        Inserta = Inserta & Val(Grid2.TextMatrix(i, 6)) & ", " 'PrecioOriginal
                                        Inserta = Inserta & Val(Grid2.TextMatrix(i, 7)) 'PorcDesc
                                    
                                        Error = False
                                        registro = 0
                                        Set mi_comando = Nothing
                                        Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
                                    End If
                                    
                                    If Error = True Then
                                        Call MyError.MensajeError
                                        FProceso.Visible = False

                                        Exit Sub

                                    End If
                                End If
                            End If
                        End If
                
                    Next i
                
                    FProceso.Visible = False
                    ReDim aRegsEliminados(0)
                
                    If LabelUsu = "Asis. Prod" Or LabelUsu = "ProdExp" Or LabelUsu = "Producción" Then
                
                    Else
                        'Consulta para saber si ya se habian realizado calculo en los totales
                        
                        Error = False
                        Call usersesion.Consulta("Execute BuscarPedidoFac '" & Text1 & "'", mi_conexion, mi_recordset, Error, False)
    
                        Set Label41.DataSource = mi_recordset
                        Label41.DataField = "NoPedido"
    
                        'Si ya se habian hecho calculos, se borran
                        
                        If Label41 <> "" Then
                            
                            '                            'Elimina el pedido de la tabla TPedidosFac
                            '
                            '                            Set mi_comando = Nothing
                            '                            Elimina = "Execute EliminarPedidoFac '" & Text1 & "'"
                            '
                            '                            Error = False
                            '                            registro = 0
                            '                            Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                        
                            'Pone en ceros todos los campos SumaRazon del 1 al 15 y tambien el campo SumaEsp de la tabla TPedXMod
                
                            Set mi_comando = New ADODB.Command
                            Query = "Execute Actualizar78 "
                            Query = Query & "'" & Text1.Text & "'"
                
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                            
                            MsgBox "Vuelve a ejecutar el proceso de Totales X R. Social.", vbInformation, "Uniformes Altima"
                        End If
                    End If
            
                    If registro > 0 Then
                        MsgBox "El registro ha sido modificado", vbInformation + vbOKOnly
                        cmdBuscar.Caption = "&Buscar"
                        cmdBuscar.Picture = Picture2.Picture
                        cmdBuscar.ToolTipText = "Buscar un Registro"
                        Text1 = ""
                        LimpiaControles
                        LlenaCombo1
                        Llenacombo2
                        LlenaCombo3
                        llenamodelos
                        llenatelas
                        Check1.value = 0
                        Check2.value = 0
                        Check3.value = 0
                        Check4.value = 0
                        Check5.value = 0
                        Check6.value = 0
                        CheckAdicIVA.value = 0
                        OcultarControles
                        Grid2.Clear
                        Grid2.Enabled = False
                        Grid2.Visible = False
                        InhabilitaControles
                        BotonesInicial
                        Text1.SetFocus
                        Impuesto1Id = 0
                        Combo3.Text = ""
                        Combo3.Enabled = False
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

Public Sub EliminarFila(ByVal pNumLinea As Integer)

    If Len(Grid2.TextMatrix(pNumLinea, 11)) > 0 Then
        'Almacena en el array los identitys (PedxModId) que serán eliminados de la tabla TPedxMod
        
        nElementos = UBound(aRegsEliminados) + 1
        ReDim Preserve aRegsEliminados(nElementos)
    
        aRegsEliminados(nElementos) = Grid2.TextMatrix(pNumLinea, 11)
        Grid2.RemoveItem pNumLinea
    Else
        'Solamente quita las filas que no tengan identity
        
        Grid2.RemoveItem pNumLinea
    End If
    
    'Actualiza los consecutivos en la columa 0 del grid2

    For NvoConsec = 1 To Grid2.Rows - 1

        If Grid2.TextMatrix(NvoConsec, 0) <> cNuevaFila Then
            Grid2.TextMatrix(NvoConsec, 0) = NvoConsec
        End If

    Next

End Sub

Private Sub cmdEliminar_Click()

    If Not CierreProd(Text1.Text, mi_conexion, mi_recordset, Error) Then 'Valida si el pedido ha sido cerrado por producción
        If Not CierreExp(Text1.Text, mi_conexion, mi_recordset, Error) Or oUsuario.EditarPedCerradoPorExp Then 'Valida si el pedido ha sido cerrado por el departamento de expedientes
        
            If Text1.Text = "" Or cmdAgregar.Enabled = True Then
                MsgBox "Verifique que exista el No. de Pedido y que contenga datos", vbExclamation, "Aviso"
            Else
                'Clave de Acceso para poder eliminar un registro
            
                NoPedido = Text1.Text

                If MsgBox("¿Esta seguro que desea eliminar el registro?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                    
                    Dim Borra As String

                    Do
                        Borra = UCase(InputBox("Ingresa  tu  clave  para  que  puedas  realizar  la  acción  de  eliminar", Space(22) & "¡Uniformes Altima ! "))

                        If Borra <> "ERROR" Then
                            MsgBox "Tu clave no es valida, intentalo de nuevo o Cancela", vbCritical, "Clave Incorrecta"
                        End If

                    Loop Until Trim(Borra) = "" Or Trim(Borra) = "ERROR"
                     
                    If Trim(Borra) = "" Then
                        MsgBox "Se ha cancelado la acción para eliminar.", vbExclamation, "Uniformes Altima"
                    ElseIf Trim(Borra) = "ERROR" Then
                
                        OcultarControles
                    
                        'Aoarece la pantalla de proceso
                    
                        FProceso.Visible = True
                        Set_Barra
                        LbProceso.Caption = " Espere un momento mientras se elimina el pedido."
                        LbCaso.Caption = "Eliminando..."
                    
                        Elimina = "Execute EliminarPedido '" & Text1 & "'"

                        Error = False
                        registro = 0
                        Set mi_comando = Nothing

                        Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                    
                        'DesAparece la pantalla de proceso
                    
                        FProceso.Visible = False
                    
                        'Se cambia de nombre este botón y la imagen
                    
                        cmdBuscar.Caption = "&Buscar"
                        cmdBuscar.Picture = Picture2.Picture
                        cmdBuscar.ToolTipText = "Buscar un Registro"
                    
                        'Se cambian las propiedades de los controles
                    
                        Text1 = ""
                        LlenaCombo1
                        Llenacombo2
                        LlenaCombo3
                        llenamodelos
                        llenatelas
                        OcultarControles
                        Check1.value = 0
                        Check2.value = 0
                        Check3.value = 0
                        Check4.value = 0
                        Check5.value = 0
                        Check6.value = 0
                        CheckAdicIVA.value = 0
                        Grid2.Clear
                        Grid2.Enabled = False
                        Grid2.Visible = False
                        InhabilitaControles
                        LimpiaControles
                        BotonesInicial
                        Text1.SetFocus
                        Impuesto1Id = 0
                        Combo3.Text = ""
                        Combo3.Enabled = False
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

Public Sub CalculaFechaAnticipo()
    'Este procedimiento nos va a servir para calcular los dias & _
     de una fecha especifica a otra, en este caso vamos a calcular & _
     la fecha de Anticipo.

    Dim enero1       As Date

    Dim febrero5     As Date

    Dim marzo21      As Date

    Dim mayo1        As Date

    Dim septiembre16 As Date

    Dim noviembre1   As Date

    Dim diciembre25  As Date

    Dim DiaMes       As String
    
    dias = Text6.Text
    
    'Se extrae los dias de las dos fechas a calcular
    
    NuevaFecha = DateAdd("D", dias, dt2)
    
    'se extrae el año
    
    Año = Format(NuevaFecha, "yyyy")
    
    'Se saca el dia de la fecha
    
    DiaMes = Left(NuevaFecha, 5)
    
    'Seleccionar un caso de acuerdo al dia de la fecha & _
     , esto es por si el dia que estan escogiendo cae en & _
     un dia festivo este se recorra un dia mas
    
    Select Case DiaMes
    
        Case "01/01"
        
            enero1 = #1/1/2000#
            Año1 = Format(enero1, "yyyy")
            enero1 = Replace(enero1, Año1, Año)

            If NuevaFecha = enero1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "05/02"
            febrero5 = #2/5/2000#
            Año1 = Format(febrero5, "yyyy")
            febrero5 = Replace(febrero5, Año1, Año)

            If NuevaFecha = febrero5 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "21/03"
            marzo21 = #3/21/2000#
            Año1 = Format(marzo21, "yyyy")
            marzo21 = Replace(marzo21, Año1, Año)

            If NuevaFecha = marzo21 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "01/05"
            mayo1 = #5/1/2000#
            Año1 = Format(mayo1, "yyyy")
            mayo1 = Replace(mayo1, Año1, Año)

            If NuevaFecha = mayo1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "16/09"
            septiembre16 = #9/16/2000#
            Año1 = Format(septiembre16, "yyyy")
            septiembre16 = Replace(septiembre16, Año1, Año)

            If NuevaFecha = septiembre16 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "20/11"
            noviembre1 = #11/20/2000#
            Año1 = Format(noviembre1, "yyyy")
            noviembre1 = Replace(noviembre1, Año1, Año)

            If NuevaFecha = noviembre1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
    
        Case "25/12"
            diciembre25 = #12/25/2000#
            Año1 = Format(diciembre25, "yyyy")
            diciembre25 = Replace(diciembre25, Año1, Año)

            If NuevaFecha = diciembre25 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
    End Select
   
    'De acuerdo al dia que haya quedado, se saca el di de la semana
    
    Select Case Weekday(NuevaFecha)

        Case vbSunday '   1   Domingo

        Case vbMonday '   2   Lunes

        Case vbTuesday '  3   Martes

        Case vbWednesday  '4   Miércoles

        Case vbThursday ' 5   Jueves

        Case vbFriday '   6   Viernes

        Case vbSaturday ' 7   Sábado
    End Select
    
    'Si la fecha cae en Sabado, la fecha se recorre 2 dias mas
    
    If Format$(NuevaFecha, "dddd") = "Sábado" Then
        dias = dias + 2
        NuevaFecha = DateAdd("D", dias, dt2)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
        
        'Si la fecha cae en Domingo, la fecha se recorre 1 dia mas
    
    ElseIf Format$(NuevaFecha, "dddd") = "Domingo" Then
        dias = dias + 1
        NuevaFecha = DateAdd("D", dias, dt2)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    Else
        'La Fecha No cae en dia Festivo, ni en sabado o domingo
        
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    End If

End Sub

Public Sub CalculaFechaTomaTalla()
    'Este procedimiento nos va a servir para calcular los dias & _
     de una fecha especifica a otra, en este caso calculamos la fecha de Anticipo.
    
    Dim enero1       As Date

    Dim febrero5     As Date

    Dim marzo21      As Date

    Dim mayo1        As Date

    Dim septiembre16 As Date

    Dim noviembre1   As Date

    Dim diciembre25  As Date

    Dim DiaMes       As String
        
    dias = Text6.Text
    
    'Se extrae los dias de las dos fechas a calcular
    
    NuevaFecha = DateAdd("D", dias, dt1)
    
    'se extrae el año
    
    Año = Format(NuevaFecha, "yyyy")
    
    'Se saca el dia de la fecha
    
    DiaMes = Left(NuevaFecha, 5)
    
    Select Case DiaMes
    
            'Seleccionar un caso de acuerdo al dia de la fecha & _
             , esto es por si el dia que estan escogiendo cae en & _
             un dia festivo este se recorra un dia mas

        Case "01/01"
        
            enero1 = #1/1/2000#
            Año1 = Format(enero1, "yyyy")
            enero1 = Replace(enero1, Año1, Año)

            If NuevaFecha = enero1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "05/02"
            febrero5 = #2/5/2000#
            Año1 = Format(febrero5, "yyyy")
            febrero5 = Replace(febrero5, Año1, Año)

            If NuevaFecha = febrero5 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "21/03"
            marzo21 = #3/21/2000#
            Año1 = Format(marzo21, "yyyy")
            marzo21 = Replace(marzo21, Año1, Año)

            If NuevaFecha = marzo21 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "01/05"
            mayo1 = #5/1/2000#
            Año1 = Format(mayo1, "yyyy")
            mayo1 = Replace(mayo1, Año1, Año)

            If NuevaFecha = mayo1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "16/09"
            septiembre16 = #9/16/2000#
            Año1 = Format(septiembre16, "yyyy")
            septiembre16 = Replace(septiembre16, Año1, Año)

            If NuevaFecha = septiembre16 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "20/11"
            noviembre1 = #11/20/2000#
            Año1 = Format(noviembre1, "yyyy")
            noviembre1 = Replace(noviembre1, Año1, Año)

            If NuevaFecha = noviembre1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
    
        Case "25/12"
            diciembre25 = #12/25/2000#
            Año1 = Format(diciembre25, "yyyy")
            diciembre25 = Replace(diciembre25, Año1, Año)

            If NuevaFecha = diciembre25 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
    End Select
   
    'De acuerdo al dia que haya quedado, se saca el dia de la semana
    
    Select Case Weekday(NuevaFecha)

        Case vbSunday '   1   Domingo

        Case vbMonday '   2   Lunes

        Case vbTuesday '  3   Martes

        Case vbWednesday  '4   Miércoles

        Case vbThursday ' 5   Jueves

        Case vbFriday '   6   Viernes

        Case vbSaturday ' 7   Sábado
    End Select
    
    'Si la fecha cae en Sabado, la fecha se recorre 2 dias mas
    
    If Format$(NuevaFecha, "dddd") = "Sábado" Then
        dias = dias + 2
        NuevaFecha = DateAdd("D", dias, dt1)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    
        'Si la fecha cae en Domingo, la fecha se recorre 1 dia mas
    
    ElseIf Format$(NuevaFecha, "dddd") = "Domingo" Then
        dias = dias + 1
        NuevaFecha = DateAdd("D", dias, dt1)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    Else
        'La Fecha No cae en dia Festivo, ni en sabado o domingo
        
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    End If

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

    If HayImpresoraInstalada Then
        'Poner los margenes al doc. de excel
        
        With xlsApp.ActiveSheet.PageSetup
            .LeftMargin = .Application.CentimetersToPoints(1)
            .RightMargin = .Application.CentimetersToPoints(1)
            .TopMargin = .Application.CentimetersToPoints(1)
            .BottomMargin = .Application.CentimetersToPoints(1)
        End With

    End If
    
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
        
        For IColumna = 0 To Grid2.Cols - 2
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
    'xlsWkHoja.Columns(1).Insert Shift:=xlDown
    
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
    xlsWkHoja.Cells(4, 2) = "Cliente:"
    xlsWkHoja.Cells(4, 3) = Me.Combo1
    xlsWkHoja.Cells(4, 2).HorizontalAlignment = 3
    xlsWkHoja.Cells(4, 2).VerticalAlignment = 2
    
    'Desplgamos y abrimos el doc. de excel y los controles
    
    xlsApp.Visible = True
    
    ' limpiamos las referencias de Excel
    
    Set xlsWkBook = Nothing
    Set xlsWkHoja = Nothing
    Set xlsApp = Nothing
    
    'Se oculta la pantalla de status
    
    FProceso.Visible = False
End Sub

Private Sub combo1_Click()
    'Procedimiento para ver que el cliente que se selecciono & _
     sea correcto
    Error = False
    Call usersesion.Consulta("Execute Consulta452 '" & Combo1.Text & "'", mi_conexion, mi_recordset, Error, False)
    
    If mi_recordset.BOF = True Then
        MsgBox "El cliente que selecciono no existe, selecciona uno del combo", vbCritical, "Error de selección"
        Text3.Text = ""
        Combo1.SetFocus
    Else
        Text3 = mi_recordset("NumCliente").value
    End If
    
End Sub

Private Sub combo1_Validate(KeepFocus As Boolean)

    'Procedimiento que valida la seleccion del combo
    If Combo1.Locked = False Then
        Error = False
        Call usersesion.Consulta("Execute Consulta453 '" & Combo1.Text & "'", mi_conexion, mi_recordset, Error, False)
        
        If mi_recordset.BOF = True Then
            MsgBox "El cliente que selecciono no existe, selecciona uno del combo", vbCritical, "Error de selección"
            KeepFocus = True
        Else
            Text3 = mi_recordset("NumCliente").value
        End If
    End If

End Sub

Private Sub Combo1_KeyDown(KeyCode As Integer, Shift As Integer)

    Select Case KeyCode

        Case vbKeyDelete
            m_bEditFromCode = True

        Case vbKeyBack
            m_bEditFromCode = True
    End Select

End Sub

Private Sub Combo1_Change()
    'Procedimiento que va buscando al cliente conforme se va escribiendo
    
    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String

    'Prevent processing as a result of changes from code
    
    If m_bEditFromCode Then
        m_bEditFromCode = False

        Exit Sub

    End If

    With Combo1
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
            End If
        End If

    End With

End Sub

Public Sub LlenaCombo1()
    'Procedimiento que llena el combo con los clientes de la bd
    
    Combo1.Clear
    
    If "MD" = Mid(Text1.Text, 1, 2) Then
        Call usersesion.Consulta("Execute Consulta805", mi_conexion, mi_recordset, Error, False)
    
        While Not mi_recordset.EOF

            Me.Combo1.AddItem mi_recordset("NomCliente").value
            mi_recordset.MoveNext

        Wend
    
    Else
    
        Error = False
        Call usersesion.Consulta("Execute Consulta454", mi_conexion, mi_recordset, Error, False)
    
        While Not mi_recordset.EOF

            Me.Combo1.AddItem mi_recordset("NomCliente").value
            mi_recordset.MoveNext

        Wend

    End If

End Sub

Public Sub llenamodelos()

    'Llenar combo con los Modelos de la bd
    
    Combo4.Clear
    
    Error = False
    Call usersesion.Consulta("Execute Consulta455", mi_conexion, mi_recordset, Error, False)
    
    While Not mi_recordset.EOF

        Me.Combo4.AddItem mi_recordset("NoPrenda").value
        mi_recordset.MoveNext

    Wend
    
End Sub

Public Sub llenatelas()

    'Llenar combo con los Modelos de la bd
    
    Combo5.Clear
    
    'Crear Recordset
    
    Error = False
    Call usersesion.Consulta("Execute Consulta456", mi_conexion, mi_recordset, Error, False)
        
    While Not mi_recordset.EOF

        Me.Combo5.AddItem mi_recordset("CveTela").value
        mi_recordset.MoveNext

    Wend
    
End Sub

Private Sub Combo2_Click()
    'Procedimiento que sirve para buscar el cliente que se selecciono
    
    Error = False
    Call usersesion.Consulta("Execute Consulta457 '" & Combo2.Text & "'", mi_conexion, mi_recordset, Error, False)
    
    If mi_recordset.BOF = True Then
        MsgBox "El sastre que selecciono no existe, selecciona uno del combo", vbCritical, "Error de selección"
        Text4 = ""
        Combo2.SetFocus
    Else
        Text4 = mi_recordset("NumSastre").value
    End If
    
End Sub

Private Sub Combo2_Validate(KeepFocus As Boolean)
    'Procedimiento que valida lo que se ha seleccionado del combo
    
    If Combo2.Locked = False Then
        Error = False
        Call usersesion.Consulta("Execute Consulta458 '" & Combo2.Text & "'", mi_conexion, mi_recordset, Error, False)
            
        If mi_recordset.BOF = True Then
            MsgBox "El sastre que ingreso no existe, selecciona uno del combo", vbCritical, "Error de selección"
            KeepFocus = True
        Else
            Text4 = mi_recordset("NumSastre").value
        End If
    End If

End Sub

Private Sub combo2_KeyDown(KeyCode As Integer, Shift As Integer)

    Select Case KeyCode

        Case vbKeyDelete
            m_bEditFromCode = True

        Case vbKeyBack
            m_bEditFromCode = True
    End Select

End Sub

Private Sub Combo2_Change()
    'Procedimiento que va buscando el registro, & _
     conforme se va escribiendo en el combo

    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String

    'Prevent processing as a result of changes from code
    
    If m_bEditFromCode Then
        m_bEditFromCode = False

        Exit Sub

    End If

    With Combo2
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
            End If
        End If

    End With

End Sub

Public Sub Llenacombo2()
    'Llena el combo2 con los sastres dela bd
    
    Combo2.Clear
            
    Error = False
    Call usersesion.Consulta("Execute Consulta459", mi_conexion, mi_recordset, Error, False)
        
    While Not mi_recordset.EOF

        Me.Combo2.AddItem mi_recordset("NomSastre").value
        mi_recordset.MoveNext

    Wend
    
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text6_KeyPress(KeyAscii As Integer)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text6_Validate(KeepFocus As Boolean)
    
    If Text6.Locked = False Then
        If Text6.Text <> "" And Text6.Text <> "0" Then
            If Check3.value = 1 Then
                CalculaFechaAnticipo
            ElseIf Check3.value = 0 Then
                CalculaFechaTomaTalla
            End If

        Else
            KeepFocus = True
            MsgBox "Debes introducir un numero de días estimado o un numero mayor a 0", vbCritical
        End If
    End If

End Sub

Private Sub Text7_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub dt1_Change()

    Dim Fecha As Date

    If Check3.value = 0 Then

        Select Case Weekday(dt1)

            Case vbSunday '   1   Domingo

            Case vbMonday '   2   Lunes

            Case vbTuesday '  3   Martes

            Case vbWednesday  '4   Miércoles

            Case vbThursday ' 5   Jueves

            Case vbFriday '   6   Viernes

            Case vbSaturday ' 7   Sábado
        End Select
    
        If Format$(dt1, "dddd") = "Sábado" Then
            dt1 = DateAdd("D", 2, dt1)
        
        ElseIf Format$(dt1, "dddd") = "Domingo" Then
            dt1 = DateAdd("D", 1, dt1)
        
        Else
            dt1 = Format$(dt1, "dd/mm/yyyy")
        End If
    
        CalculaFechaTomaTalla
        dt1.ToolTipText = "La Fecha de Toma de Tallas es el: " & Format(dt1, "dddd, d mmmm yyyy")
    
    ElseIf Check3.value = 1 Then
        Fecha = dt1
        FechaTomaTallaNormal Fecha
        dt1.ToolTipText = "La Fecha de Toma de Tallas es el: " & Format(dt1, "dddd, d mmmm yyyy")
    End If

End Sub

Private Sub dt1_Validate(KeepFocus As Boolean)

    Dim Fecha As Date

    If Check3.value = 0 Then
    
        Select Case Weekday(dt1)

            Case vbSunday '   1   Domingo

            Case vbMonday '   2   Lunes

            Case vbTuesday '  3   Martes

            Case vbWednesday  '4   Miércoles

            Case vbThursday ' 5   Jueves

            Case vbFriday '   6   Viernes

            Case vbSaturday ' 7   Sábado
        End Select
    
        If Format$(dt1, "dddd") = "Sábado" Then
            dt1 = DateAdd("D", 2, dt1)
        
        ElseIf Format$(dt1, "dddd") = "Domingo" Then
            dt1 = DateAdd("D", 1, dt1)
        
        Else
            dt1 = Format$(dt1, "dd/mm/yyyy")
        End If
    
        CalculaFechaTomaTalla
        dt1.ToolTipText = "La Fecha de Toma de Tallas es el: " & Format(dt1, "dddd, d mmmm yyyy")
    
    ElseIf Check3.value = 1 Then
        Fecha = dt1
        FechaTomaTallaNormal Fecha
        dt1.ToolTipText = "La Fecha de Toma de Tallas es el: " & Format(dt1, "dddd, d mmmm yyyy")
    End If

End Sub

Private Sub FechaTomaTallaNormal(ByVal Fecha As Date)

    Dim dias As Integer

    Select Case Weekday(Fecha)

        Case vbSunday '   1   Domingo

        Case vbMonday '   2   Lunes

        Case vbTuesday '  3   Martes

        Case vbWednesday  '4   Miércoles

        Case vbThursday ' 5   Jueves

        Case vbFriday '   6   Viernes

        Case vbSaturday ' 7   Sábado
    End Select
    
    If Format$(Fecha, "dddd") = "Sábado" Then
        dias = dias + 2
        Fecha = DateAdd("D", dias, dt1)
        dt1 = Fecha
    
    ElseIf Format$(Fecha, "dddd") = "Domingo" Then
        dias = dias + 1
        Fecha = DateAdd("D", dias, dt1)
        dt1 = Fecha
        
    Else
        Fecha = Format$(Fecha, "dd/mm/yyyy")
        dt1 = Fecha
        
    End If

End Sub

Private Sub dt2_Change()

    If Check3.value = 1 Then
    
        Select Case Weekday(dt2)

            Case vbSunday '   1   Domingo

            Case vbMonday '   2   Lunes

            Case vbTuesday '  3   Martes

            Case vbWednesday  '4   Miércoles

            Case vbThursday ' 5   Jueves

            Case vbFriday '   6   Viernes

            Case vbSaturday ' 7   Sábado
        End Select
    
        If Format$(dt2, "dddd") = "Sábado" Then
            dt2 = DateAdd("D", 2, dt2)
        
        ElseIf Format$(dt2, "dddd") = "Domingo" Then
            dt2 = DateAdd("D", 1, dt2)
        
        Else
            dt2 = Format$(dt2, "dd/mm/yyyy")
        End If
    
        CalculaFechaAnticipo
        dt2.ToolTipText = "La Fecha de Anticipo es el: " & Format(dt2, "dddd, d mmmm yyyy")
    End If

End Sub

Private Sub dt2_validate(KeepFocus As Boolean)

    If Check3.value = 1 Then
    
        Select Case Weekday(dt2)

            Case vbSunday '   1   Domingo

            Case vbMonday '   2   Lunes

            Case vbTuesday '  3   Martes

            Case vbWednesday  '4   Miércoles

            Case vbThursday ' 5   Jueves

            Case vbFriday '   6   Viernes

            Case vbSaturday ' 7   Sábado
        End Select
    
        If Format$(dt2, "dddd") = "Sábado" Then
            dt2 = DateAdd("D", 2, dt2)
        
        ElseIf Format$(dt2, "dddd") = "Domingo" Then
            dt2 = DateAdd("D", 1, dt2)
        
        Else
            dt2 = Format$(dt2, "dd/mm/yyyy")
        End If
    
        CalculaFechaAnticipo
        dt2.ToolTipText = "La Fecha de Anticipo es el: " & Format(dt2, "dddd, d mmmm yyyy")
    End If

End Sub

Private Sub dt3_Change()

    If Check3.value = 1 Then
        If dt3 < dt2 Then
            MsgBox " La fecha de Entrega NO puede ser menor a la fecha de Anticipo"
            CalculaFechaAnticipo
        Else
            Text6.Text = DateDiff("d", dt2, dt3)
            CalculaFechaEntregaA
        End If

    ElseIf Check3.value = 0 Then

        If dt3 < dt1 Then
            MsgBox " La fecha de Entrega NO puede ser menor a la fecha de Toma de Talla"
            CalculaFechaTomaTalla
        Else
            Text6.Text = DateDiff("d", dt1, dt3)
            CalculaFechaEntregaT
        End If
    End If

End Sub

Private Sub dt3_validate(KeepFocus As Boolean)

    If Check3.value = 1 Then
        If dt3 < dt2 Then
            MsgBox " La fecha de Entrega NO puede ser menor a la fecha de Anticipo"
            CalculaFechaAnticipo
        Else
            Text6.Text = DateDiff("d", dt2, dt3)
            CalculaFechaEntregaA
        End If

    ElseIf Check3.value = 0 Then

        If dt3 < dt1 Then
            MsgBox " La fecha de Entrega NO puede ser menor a la fecha de Toma de Talla"
            CalculaFechaTomaTalla
        Else
            Text6.Text = DateDiff("d", dt1, dt3)
            CalculaFechaEntregaT
        End If
    End If

End Sub

Public Sub CalculaFechaEntregaA()
    'Este procedimiento nos va a servir para calcular los dias & _
     de una fecha especifica a otra, este caso se va a calcular & _
     la fecha de Entrega con respecto a la fecha de Anticipo.
    
    Dim enero1       As Date

    Dim febrero5     As Date

    Dim marzo21      As Date

    Dim mayo1        As Date

    Dim septiembre16 As Date

    Dim noviembre1   As Date

    Dim diciembre25  As Date

    Dim DiaMes       As String
        
    dias = Text6.Text
    
    'Se extrae los dias de las dos fechas a calcular
    
    NuevaFecha = DateAdd("D", dias, dt2)
    
    'se extrae el año
    
    Año = Format(NuevaFecha, "yyyy")
    
    'Se saca el dia de la fecha
    
    DiaMes = Left(NuevaFecha, 5)
    
    'Seleccionar un caso de acuerdo al dia de la fecha & _
     , esto es por si el dia que estan escogiendo cae en & _
     un dia festivo este se recorra un dia mas
    
    Select Case DiaMes
    
        Case "01/01"
        
            enero1 = #1/1/2000#
            Año1 = Format(enero1, "yyyy")
            enero1 = Replace(enero1, Año1, Año)

            If NuevaFecha = enero1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "05/02"
            febrero5 = #2/5/2000#
            Año1 = Format(febrero5, "yyyy")
            febrero5 = Replace(febrero5, Año1, Año)

            If NuevaFecha = febrero5 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "21/03"
            marzo21 = #3/21/2000#
            Año1 = Format(marzo21, "yyyy")
            marzo21 = Replace(marzo21, Año1, Año)

            If NuevaFecha = marzo21 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "01/05"
            mayo1 = #5/1/2000#
            Año1 = Format(mayo1, "yyyy")
            mayo1 = Replace(mayo1, Año1, Año)

            If NuevaFecha = mayo1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "16/09"
            septiembre16 = #9/16/2000#
            Año1 = Format(septiembre16, "yyyy")
            septiembre16 = Replace(septiembre16, Año1, Año)

            If NuevaFecha = septiembre16 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "20/11"
            noviembre1 = #11/20/2000#
            Año1 = Format(noviembre1, "yyyy")
            noviembre1 = Replace(noviembre1, Año1, Año)

            If NuevaFecha = noviembre1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
    
        Case "25/12"
            diciembre25 = #12/25/2000#
            Año1 = Format(diciembre25, "yyyy")
            diciembre25 = Replace(diciembre25, Año1, Año)

            If NuevaFecha = diciembre25 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
    End Select
   
    'De acuerdo al dia que haya quedado, se saca el dia de la semana
    
    Select Case Weekday(NuevaFecha)

        Case vbSunday '   1   Domingo

        Case vbMonday '   2   Lunes

        Case vbTuesday '  3   Martes

        Case vbWednesday  '4   Miércoles

        Case vbThursday ' 5   Jueves

        Case vbFriday '   6   Viernes

        Case vbSaturday ' 7   Sábado
    End Select
    
    'Si la fecha cae en Sabado, la fecha se recorre 2 dias mas
    
    If Format$(NuevaFecha, "dddd") = "Sábado" Then
        dias = dias + 2
        NuevaFecha = DateAdd("D", dias, dt2)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    
        'Si la fecha cae en Domingo, la fecha se recorre 1 dia mas
    
    ElseIf Format$(NuevaFecha, "dddd") = "Domingo" Then
        dias = dias + 1
        NuevaFecha = DateAdd("D", dias, dt2)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    Else
        'La Fecha No cae en dia Festivo, ni en sabado o domingo
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    End If

End Sub

Public Sub CalculaFechaEntregaT()
    'Este procedimiento nos va a servir para calcular los dias & _
     de una fecha especifica a otra, este caso se va a calcular & _
     la fecha de Entrega con respecto a la fecha de Toma de Tallas.
    
    Dim enero1       As Date

    Dim febrero5     As Date

    Dim marzo21      As Date

    Dim mayo1        As Date

    Dim septiembre16 As Date

    Dim noviembre1   As Date

    Dim diciembre25  As Date

    Dim DiaMes       As String
        
    dias = Text6.Text
    
    'Se extrae los dias de las dos fechas a calcular
    
    NuevaFecha = DateAdd("D", dias, dt1)
    
    'se extrae el año
    
    Año = Format(NuevaFecha, "yyyy")
    
    'Se saca el dia de la fecha
    
    DiaMes = Left(NuevaFecha, 5)
    
    'Seleccionar un caso de acuerdo al dia de la fecha & _
     , esto es por si el dia que estan escogiendo cae en & _
     un dia festivo este se recorra un dia mas
    
    Select Case DiaMes
    
        Case "01/01"
        
            enero1 = #1/1/2000#
            Año1 = Format(enero1, "yyyy")
            enero1 = Replace(enero1, Año1, Año)

            If NuevaFecha = enero1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "05/02"
            febrero5 = #2/5/2000#
            Año1 = Format(febrero5, "yyyy")
            febrero5 = Replace(febrero5, Año1, Año)

            If NuevaFecha = febrero5 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "21/03"
            marzo21 = #3/21/2000#
            Año1 = Format(marzo21, "yyyy")
            marzo21 = Replace(marzo21, Año1, Año)

            If NuevaFecha = marzo21 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "01/05"
            mayo1 = #5/1/2000#
            Año1 = Format(mayo1, "yyyy")
            mayo1 = Replace(mayo1, Año1, Año)

            If NuevaFecha = mayo1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "16/09"
            septiembre16 = #9/16/2000#
            Año1 = Format(septiembre16, "yyyy")
            septiembre16 = Replace(septiembre16, Año1, Año)

            If NuevaFecha = septiembre16 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "20/11"
            noviembre1 = #11/20/2000#
            Año1 = Format(noviembre1, "yyyy")
            noviembre1 = Replace(noviembre1, Año1, Año)

            If NuevaFecha = noviembre1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
    
        Case "25/12"
            diciembre25 = #12/25/2000#
            Año1 = Format(diciembre25, "yyyy")
            diciembre25 = Replace(diciembre25, Año1, Año)

            If NuevaFecha = diciembre25 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
    End Select
   
    'De acuerdo al dia que haya quedado, se saca el dia de la semana
    
    Select Case Weekday(NuevaFecha)

        Case vbSunday '   1   Domingo

        Case vbMonday '   2   Lunes

        Case vbTuesday '  3   Martes

        Case vbWednesday  '4   Miércoles

        Case vbThursday ' 5   Jueves

        Case vbFriday '   6   Viernes

        Case vbSaturday ' 7   Sábado
    End Select
    
    'Si la fecha cae en Sabado, la fecha se recorre 2 dias mas
    
    If Format$(NuevaFecha, "dddd") = "Sábado" Then
        dias = dias + 2
        NuevaFecha = DateAdd("D", dias, dt2)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    
        'Si la fecha cae en Domingo, la fecha se recorre 1 dia mas
    
    ElseIf Format$(NuevaFecha, "dddd") = "Domingo" Then
        dias = dias + 1
        NuevaFecha = DateAdd("D", dias, dt2)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    Else
        'La Fecha No cae en dia Festivo, ni en sabado o domingo
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    End If

End Sub

Private Sub Check1_Click()

    If Check1.value = Checked Then
        Check2.Enabled = False
        Check2.value = 0
    Else
        Check2.Enabled = True
    End If

    Call ReCalcularTodo
End Sub

Private Sub Check2_Click()

    If Check2.value = Checked Then
        Check1.Enabled = False
        Check1.value = 0
    Else
        Check1.Enabled = True
    End If

    Call ReCalcularTodo
End Sub

Private Sub Check3_Click()

    If Check3.value = Checked Then
        dt2.Enabled = True

        If cmdAgregar.Caption = "Cancelar" Or cmdBuscar.Caption = "Cancelar" Then
            CalculaFechaAnticipo
        End If

    Else
        dt2.Enabled = False

        If cmdAgregar.Caption = "Cancelar" Or cmdBuscar.Caption = "Cancelar" Then
            CalculaFechaTomaTalla
            dt2 = Date
        End If
    End If

End Sub

Private Sub Check4_Click()

    If Check4.value = Checked Then
        Check5.Enabled = False
        Check6.Enabled = False
        Check5.value = 0
        Check6.value = 0
    Else
        Check5.Enabled = True
        Check6.Enabled = True
    End If

    Call ReCalcularTodo
End Sub

Private Sub Check5_Click()

    If Check5.value = Checked Then
        Check4.Enabled = False
        Check6.Enabled = False
        Check4.value = 0
        Check6.value = 0
    Else
        Check4.Enabled = True
        Check6.Enabled = True
    End If

    Call ReCalcularTodo
End Sub

Private Sub Check6_Click()

    If Check6.value = Checked Then
        Check1.value = 0
        Check2.value = 0
        Check3.value = 0
        Check4.value = 0
        Check5.value = 0
        Check1.Enabled = False
        Check2.Enabled = False
        Check3.Enabled = False
        Check4.Enabled = False
        Check5.Enabled = False
        dt2.Enabled = False
    Else
        Check1.Enabled = True
        Check2.Enabled = True
        Check3.Enabled = True
        Check4.Enabled = True
        Check5.Enabled = True
        dt2.Enabled = False
    End If

    Call ReCalcularTodo
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)
    'CONVERTIR A MAYUSCULAS
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then 'KeyAscii >= 65 And KeyAscii <= 90 Or KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 45 Or KeyAscii = 8 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub cmdCerrar_Click()
    mi_conexion.Close
    Unload Me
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

Private Sub DibujaBarra1(ByVal Porcentaje1 As Double)
    'Procedimiento para ir dibujando el procedimiento & _
     de Porcentaje
    
    Dim strPorcentaje1 As String

    If Porcentaje1 < 0 Or Porcentaje1 > 100 Then

        Exit Sub

    End If

    strPorcentaje1 = Format(Porcentaje1, "#0 %")
    lblBarra1.Width = Porcentaje1 * lblfondo1.Width

    DoEvents
    lblPercentUp1.Caption = strPorcentaje1

    DoEvents
    lblPercentDown1.Caption = strPorcentaje1

    DoEvents
End Sub

Private Sub Set_Barra1()
    'Procedimiento que va llenando las barras
    
    With lblPercentDown1
        .Top = 0
        .Left = (lblfondo1.Width / 2) - (lblPercentDown1.Width / 2)
        .ForeColor = lblBarra1.BackColor
        .Height = lblfondo1.Height
    End With
    
    With lblPercentUp1
        .Top = lblPercentDown1.Top
        .Left = lblPercentDown1.Left
        .Height = lblPercentDown1.Height
        .Width = lblPercentDown1.Width
        .ForeColor = lblfondo1.BackColor
    End With

    With lblBarra1
        .Top = lblfondo1.Top
        .Left = lblfondo1.Left
        .Width = 0
        .Height = lblfondo1.Height
        .ZOrder 0
    End With

    DibujaBarra1 0
End Sub

Public Sub Cargar(ByVal vsUsuario As String)
    'Variable que trae al usuario con el que & _
     se va a trabajar y abre la ventana del menu
    
    oUsuario.Usuario = vsUsuario
    LabelUsu.Caption = oUsuario.Usuario
    Me.Show 'vbModal
End Sub

Private Sub LlenaCombo3()
    Impuesto1Id = 0

    With Combo3
        .Clear
        Set rst = New ADODB.Recordset

        Call usersesion.Consulta("Execute Consulta777", mi_conexion, rst, False, False)

        Do While Not rst.EOF
            Me.Combo3.AddItem Trim(rst.Fields("Descripcion"))
            Me.Combo3.ItemData(Me.Combo3.NewIndex) = rst.Fields("ImpuestoId")
            rst.MoveNext
        Loop

        rst.Close
        Set rst = Nothing
    End With

End Sub

Private Sub LlenaFila(pbConPorcentaje As Boolean)

    Dim vnPrendaId         As String

    Dim vsClaveTela        As String

    Dim vsQuery            As String

    Dim vnFamprendaID      As Long

    Dim vnFamComposicionID As Long

    Dim vnPrecioOriginal   As Double

    Dim vnCont             As Integer

    Dim vnCantPorc         As Double

    Dim vnCantMont         As Double

    Dim mi_recordset       As ADODB.Recordset
  
    vsQuery = ""
    vnPrendaId = Grid2.TextMatrix(vnRowActual, 2)
    vsClaveTela = Trim(Grid2.TextMatrix(vnRowActual, 4))
  
    If vnPrendaId <> "" Then
        vsQuery = "Execute ConsultaFamPrenda " & vnPrendaId
        Call usersesion.Consulta(vsQuery, mi_conexion, mi_recordset, False)

        If Not (mi_recordset.EOF And mi_recordset.BOF) Then
            Grid2.TextMatrix(vnRowActual, 3) = mi_recordset("Descripcion")
            vnFamprendaID = mi_recordset("FamPrendaID")
        End If
      Else
      MsgBox "Modelo no encontrado"
        
        
    End If

    If vsClaveTela <> "" Then
        vsQuery = "Execute ConsultaFamComposicion '" & vsClaveTela & "'"
        Call usersesion.Consulta(vsQuery, mi_conexion, mi_recordset, False)

        If Not (mi_recordset.EOF And mi_recordset.BOF) Then
            Grid2.TextMatrix(vnRowActual, 5) = mi_recordset("Descripcion")
            vnFamComposicionID = mi_recordset("FamComposicionID")
        End If
    End If
    
    If vsClaveTela = "" Then Exit Sub
    
    If Check6.value = Checked Or (Check4.value = Unchecked And Check5.value = Unchecked And Check6.value = Unchecked) Or (Check1.value = Unchecked And Check2.value = Unchecked) Then
        vnPrecioOriginal = 0
        vnCantPorc = 0
        vnCantMont = 0
        Grid2.TextMatrix(vnRowActual, 7) = Format(0, "0.00")
        Grid2.TextMatrix(vnRowActual, 8) = Format(0, "0.00")
        GoTo EnCeros
    End If
    
    If vnFamprendaID <> 0 And vnFamComposicionID <> 0 Then
        vsQuery = "Execute ConsultaPrecio " & vnFamprendaID & ", " & vnFamComposicionID
    
        Call usersesion.Consulta(vsQuery, mi_conexion, mi_recordset, False)

        If Not (mi_recordset.BOF And mi_recordset.EOF) Then
            If Check4.value = Checked Then 'Nuevos
                If Check1.value = Checked Then 'Locales
                    vnPrecioOriginal = mi_recordset("LocalActual")
                ElseIf Check2.value = Checked Then 'Foraneos
                    vnPrecioOriginal = mi_recordset("ForaneoActual")
                End If

            ElseIf Check5.value = Checked Then 'Anteriores

                If Check1.value = Checked Then 'Locales
                    vnPrecioOriginal = mi_recordset("LocalAnterior")
                ElseIf Check2.value = Checked Then 'Foraneos
                    vnPrecioOriginal = mi_recordset("ForaneoAnterior")
                End If

            Else
                vnPrecioOriginal = 0
            End If
        End If
    End If
  
EnCeros:
  
    Grid2.TextMatrix(vnRowActual, 6) = Format(vnPrecioOriginal, "0.00")
  
    If pbConPorcentaje Then
        vnCantPorc = Val(Grid2.TextMatrix(vnRowActual, 7))
        vnCantMont = (Val(Grid2.TextMatrix(vnRowActual, 7)) / 100) * Val(Grid2.TextMatrix(vnRowActual, 6))
    
    Else
        vnCantMont = Val(Grid2.TextMatrix(vnRowActual, 8))

        If Val(Grid2.TextMatrix(vnRowActual, 6)) <> 0 Then
            vnCantPorc = (Val(Grid2.TextMatrix(vnRowActual, 8)) * 100) / Val(Grid2.TextMatrix(vnRowActual, 6))
        Else
            vnCantPorc = 0
        End If
    
    End If
  
    Grid2.TextMatrix(vnRowActual, 7) = Format(vnCantPorc, "0.00")
    Grid2.TextMatrix(vnRowActual, 8) = Format(vnCantMont, "0.00")
    Grid2.TextMatrix(vnRowActual, 9) = Format(Val(Grid2.TextMatrix(vnRowActual, 6)) + Val(Grid2.TextMatrix(vnRowActual, 8)), "0.00")
  
End Sub

Private Sub ReCalcularTodo()

    Dim vnCont As Integer
  
    If Grid2.Rows > 2 Then

        For vnCont = 1 To Grid2.Rows - 2
            vnRowActual = vnCont
            Call LlenaFila(False)
        Next vnCont

    End If

End Sub

Private Function VerificaCantidades() As Boolean

    Dim vnContGrid      As Integer

    Dim vnCont          As Integer

    Dim vsCoordinados() As String

    Dim vsPrendas()     As Integer

    Dim vsTelas()       As String
  
    VerificaCantidades = False
  
    ReDim vsCoordinados(1)
    ReDim vsPrendas(1)
    ReDim vsTelas(1)
  
    For vnCont = 0 To UBound(vsCoordinados) - 1
        vsCoordinados(vnCont) = "*"
        vsPrendas(vnCont) = 0
        vsTelas(vnCont) = ""
    Next vnCont
  
    For vnContGrid = 1 To Grid2.Rows - 2
NuevoCoordinado:

        If Len(Trim(Grid2.TextMatrix(vnContGrid, 1))) > 0 Then

            For vnCont = 0 To UBound(vsCoordinados) - 1
    
                If vsCoordinados(vnCont) = Trim(Grid2.TextMatrix(vnContGrid, 1)) Or vsCoordinados(vnCont) = "*" Then
                    vsCoordinados(vnCont) = Trim(Grid2.TextMatrix(vnContGrid, 1))
                    vsPrendas(vnCont) = vsPrendas(vnCont) + 1
    
                    If vsPrendas(vnCont) > 8 Then
                        MsgBox "Solo puedes agregar hasta 8 prendas por coordinado", vbOKOnly + vbInformation

                        Exit Function

                    End If
    
                    If (Trim(Grid2.TextMatrix(vnContGrid, 4)) <> "") Then
                        If (InStr(vsTelas(vnCont), Trim(Grid2.TextMatrix(vnContGrid, 4))) = 0) Then
                            If (ContarCaracteres(vsTelas(vnCont), ",") >= 4) Then
                                MsgBox "Solo puedes agregar hasta 4 telas por coordinado", vbOKOnly + vbInformation

                                Exit Function

                            Else
                                vsTelas(vnCont) = Trim(vsTelas(vnCont)) & Trim(Grid2.TextMatrix(vnContGrid, 4)) & ","
                            End If
                        End If
                    End If
    
                Else
    
                    If UBound(vsCoordinados) - 1 = vnCont Then
                        ReDim Preserve vsCoordinados(UBound(vsCoordinados) + 1)
                        vsCoordinados(UBound(vsCoordinados) - 1) = Grid2.TextMatrix(vnContGrid, 1)
                        ReDim Preserve vsPrendas(UBound(vsCoordinados) + 1)
                        vsPrendas(UBound(vsCoordinados) - 1) = 0
                        ReDim Preserve vsTelas(UBound(vsCoordinados) + 1)
                        vsTelas(UBound(vsCoordinados) - 1) = ""
                        GoTo NuevoCoordinado
                    End If
                End If
    
            Next

        End If

    Next vnContGrid

    VerificaCantidades = True
End Function

Private Function VerificaTotalFilas() As Boolean
  
    VerificaTotalFilas = False
  
    If Grid2.Rows >= 72 Then
        MsgBox "Has llegado al límite de registros", vbOKOnly + vbExclamation

        Exit Function

    End If
  
    VerificaTotalFilas = True
  
End Function

Private Function ContarCaracteres(ByVal pCadena As String, _
                                  ByVal pCaracter As String) As Integer

    Dim n    As Integer

    Dim Cont As Integer
  
    Cont = 0
  
    For n = 1 To Len(pCadena)

        If Mid(pCadena, n, 1) = pCaracter Then
            Cont = Cont + 1
        End If

    Next n

    ContarCaracteres = Cont

End Function
