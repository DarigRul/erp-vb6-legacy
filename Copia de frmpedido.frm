VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "Msflxgrd.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form PEDIDO 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Captura de Pedido"
   ClientHeight    =   8535
   ClientLeft      =   165
   ClientTop       =   495
   ClientWidth     =   12030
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
   ScaleHeight     =   8535
   ScaleWidth      =   12030
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.TextBox Text3 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   2760
      TabIndex        =   58
      Top             =   0
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.TextBox Text4 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   2760
      TabIndex        =   57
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
      Top             =   7320
      Width           =   855
   End
   Begin VB.CommandButton cmdEliminar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Eliminar"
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
      MouseIcon       =   "frmpedido.frx":A59E
      MousePointer    =   99  'Custom
      Picture         =   "frmpedido.frx":A8A8
      Style           =   1  'Graphical
      TabIndex        =   21
      ToolTipText     =   "Eliminar un Registro"
      Top             =   6240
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
      Top             =   5160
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
      Top             =   3000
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
      Top             =   4080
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
      Top             =   1920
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
      Top             =   4320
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
      Format          =   88801281
      CurrentDate     =   38645
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6135
      Left            =   120
      TabIndex        =   30
      Top             =   1800
      Width           =   10695
      _ExtentX        =   18865
      _ExtentY        =   10821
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
      Tab(0).Control(1)=   "Grid4"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Grid2"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "FProceso"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Text5"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Combo5"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Text10"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Text8"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Combo4"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Frame1"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).ControlCount=   10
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
         Top             =   3960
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
         Top             =   1920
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
         Top             =   1560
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
            Picture         =   "frmpedido.frx":10935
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
            Picture         =   "frmpedido.frx":126C7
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
            OleObjectBlob   =   "frmpedido.frx":14459
            TabIndex        =   36
            Top             =   360
            Width           =   2655
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbCaso 
            Height          =   255
            Left            =   240
            OleObjectBlob   =   "frmpedido.frx":144C5
            TabIndex        =   37
            Top             =   1080
            Width           =   2775
         End
      End
      Begin MSFlexGridLib.MSFlexGrid Grid2 
         Height          =   6135
         Left            =   0
         TabIndex        =   16
         Top             =   0
         Width           =   10695
         _ExtentX        =   18865
         _ExtentY        =   10821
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
         MouseIcon       =   "frmpedido.frx":1452B
      End
      Begin MSFlexGridLib.MSFlexGrid Grid4 
         Height          =   975
         Left            =   0
         TabIndex        =   56
         Top             =   3720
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
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   6135
         Left            =   0
         Picture         =   "frmpedido.frx":1468D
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
      Format          =   88801281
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
      Format          =   88801281
      CurrentDate     =   38534
      MinDate         =   38353
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "frmpedido.frx":2E9F5
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   62
      Top             =   8265
      Width           =   12030
      _ExtentX        =   21220
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "26/08/2008"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   15558
            Text            =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
            TextSave        =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "05:34 p.m."
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   11280
      Picture         =   "frmpedido.frx":2EC29
      ScaleHeight     =   390
      ScaleWidth      =   465
      TabIndex        =   61
      Top             =   4200
      Visible         =   0   'False
      Width           =   525
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   11160
      Picture         =   "frmpedido.frx":2F16C
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   60
      Top             =   3120
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   11160
      Picture         =   "frmpedido.frx":2F476
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   59
      Top             =   2040
      Visible         =   0   'False
      Width           =   510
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
      TabIndex        =   124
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
      TabIndex        =   123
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
      TabIndex        =   122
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
      TabIndex        =   121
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
      TabIndex        =   120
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
      TabIndex        =   119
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
      TabIndex        =   118
      Top             =   1440
      Width           =   2055
   End
   Begin VB.Image Image7 
      Height          =   615
      Left            =   120
      Picture         =   "frmpedido.frx":2F910
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1905
   End
   Begin VB.Label Label11 
      Caption         =   "Label11"
      Height          =   255
      Left            =   2400
      TabIndex        =   117
      Top             =   0
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Label Label12 
      Caption         =   "Label12"
      Height          =   255
      Left            =   1920
      TabIndex        =   116
      Top             =   0
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label13 
      Caption         =   "Label13"
      Height          =   255
      Left            =   1920
      TabIndex        =   115
      Top             =   240
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label25 
      Caption         =   "Label25"
      Height          =   255
      Left            =   2400
      TabIndex        =   114
      Top             =   240
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Label Label23 
      Caption         =   "Label23"
      Height          =   255
      Left            =   720
      TabIndex        =   113
      Top             =   8160
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label24 
      Caption         =   "Label24"
      Height          =   255
      Left            =   120
      TabIndex        =   112
      Top             =   8160
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label26 
      Caption         =   "Label26"
      Height          =   255
      Left            =   720
      TabIndex        =   111
      Top             =   7680
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label27 
      Caption         =   "Label27"
      Height          =   255
      Left            =   1920
      TabIndex        =   110
      Top             =   8160
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label28 
      Caption         =   "Label28"
      Height          =   255
      Left            =   1320
      TabIndex        =   109
      Top             =   8160
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label35 
      Caption         =   "Label35"
      Height          =   255
      Left            =   0
      TabIndex        =   108
      Top             =   1680
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label36 
      Caption         =   "Label36"
      Height          =   255
      Left            =   2520
      TabIndex        =   107
      Top             =   8160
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
      TabIndex        =   106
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
      TabIndex        =   105
      Top             =   1440
      Width           =   1695
   End
   Begin VB.Label Label30 
      Caption         =   "Label30"
      Height          =   255
      Left            =   6840
      TabIndex        =   104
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
      TabIndex        =   103
      Top             =   840
      Width           =   735
   End
   Begin VB.Label Label34 
      Caption         =   "Label34"
      Height          =   255
      Left            =   0
      TabIndex        =   102
      Top             =   1680
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label37 
      Caption         =   "Label37"
      Height          =   255
      Left            =   0
      TabIndex        =   101
      Top             =   1680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label38 
      Caption         =   "Label38"
      Height          =   255
      Left            =   8280
      TabIndex        =   100
      Top             =   960
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label39 
      Caption         =   "Label39"
      Height          =   255
      Left            =   8280
      TabIndex        =   99
      Top             =   1200
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label31 
      Caption         =   "Label31"
      Height          =   255
      Left            =   2400
      TabIndex        =   98
      Top             =   1680
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label40 
      Caption         =   "Label40"
      Height          =   255
      Left            =   2880
      TabIndex        =   97
      Top             =   1680
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label41 
      Caption         =   "Label41"
      Height          =   255
      Left            =   3360
      TabIndex        =   96
      Top             =   8160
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
      TabIndex        =   95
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
      TabIndex        =   94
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
      TabIndex        =   93
      Top             =   0
      Width           =   1215
   End
   Begin VB.Label Label46 
      Caption         =   "Label46"
      Height          =   255
      Left            =   4080
      TabIndex        =   92
      Top             =   8160
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label47 
      Caption         =   "Label47"
      Height          =   255
      Left            =   4800
      TabIndex        =   91
      Top             =   8160
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label48 
      Caption         =   "Label48"
      Height          =   255
      Left            =   5520
      TabIndex        =   90
      Top             =   8160
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label49 
      Caption         =   "Label49"
      Height          =   255
      Left            =   3480
      TabIndex        =   89
      Top             =   0
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label50 
      Caption         =   "Label50"
      Height          =   255
      Left            =   3480
      TabIndex        =   88
      Top             =   360
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label52 
      Caption         =   "Label52"
      Height          =   255
      Left            =   3480
      TabIndex        =   87
      Top             =   360
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label53 
      Caption         =   "Label53"
      Height          =   255
      Left            =   3480
      TabIndex        =   86
      Top             =   360
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label54 
      Caption         =   "Label54"
      Height          =   255
      Left            =   3480
      TabIndex        =   85
      Top             =   360
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label55 
      Caption         =   "Label55"
      Height          =   255
      Left            =   3480
      TabIndex        =   84
      Top             =   360
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label56 
      Caption         =   "Label56"
      Height          =   255
      Left            =   3480
      TabIndex        =   83
      Top             =   360
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label57 
      Caption         =   "Label57"
      Height          =   255
      Left            =   3480
      TabIndex        =   82
      Top             =   360
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label58 
      Caption         =   "Label58"
      Height          =   255
      Left            =   3480
      TabIndex        =   81
      Top             =   360
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label59 
      Caption         =   "Label59"
      Height          =   255
      Left            =   3480
      TabIndex        =   80
      Top             =   360
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label60 
      Caption         =   "Label60"
      Height          =   255
      Left            =   3480
      TabIndex        =   79
      Top             =   360
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label61 
      Caption         =   "Label61"
      Height          =   255
      Left            =   1080
      TabIndex        =   78
      Top             =   1680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label62 
      Caption         =   "Label62"
      Height          =   255
      Left            =   1080
      TabIndex        =   77
      Top             =   1680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label63 
      Caption         =   "Label63"
      Height          =   255
      Left            =   1080
      TabIndex        =   76
      Top             =   1680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label64 
      Caption         =   "Label64"
      Height          =   255
      Left            =   1080
      TabIndex        =   75
      Top             =   1680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label65 
      Caption         =   "Label65"
      Height          =   255
      Left            =   1080
      TabIndex        =   74
      Top             =   1680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label66 
      Caption         =   "Label66"
      Height          =   255
      Left            =   1080
      TabIndex        =   73
      Top             =   1680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label67 
      Caption         =   "Label67"
      Height          =   255
      Left            =   1080
      TabIndex        =   72
      Top             =   1680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label68 
      Caption         =   "Label68"
      Height          =   255
      Left            =   1080
      TabIndex        =   71
      Top             =   1680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label69 
      Caption         =   "Label69"
      Height          =   255
      Left            =   1080
      TabIndex        =   70
      Top             =   1680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label70 
      Caption         =   "Label70"
      Height          =   255
      Left            =   1080
      TabIndex        =   69
      Top             =   1680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label71 
      Caption         =   "Label71"
      Height          =   255
      Left            =   11160
      TabIndex        =   68
      Top             =   2760
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label72 
      Caption         =   "Label72"
      Height          =   255
      Left            =   11160
      TabIndex        =   67
      Top             =   2760
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label73 
      Caption         =   "Label73"
      Height          =   255
      Left            =   11160
      TabIndex        =   66
      Top             =   2760
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label74 
      Caption         =   "Label74"
      Height          =   135
      Left            =   7320
      TabIndex        =   65
      Top             =   1680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label75 
      Caption         =   "Label75"
      Height          =   255
      Left            =   6240
      TabIndex        =   64
      Top             =   8160
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label76 
      Caption         =   "Label76"
      Height          =   255
      Left            =   7320
      TabIndex        =   63
      Top             =   8160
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
Private Declare Function GetSystemDirectory Lib "kernel32" Alias "GetSystemDirectoryA" (ByVal lpBuffer As String, ByVal nSize As Long) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long
Private Const CB_FINDSTRING = &H14C
Private Const CB_ERR = (-1)
Private m_bEditFromCode As Boolean
Dim objAccess As Access.Application
Dim mi_comando As Command
Dim mi_conexion As Connection
Dim mi_recordset As Recordset
Dim Query As String
Dim objeto
Private sFicDatos As String         ' Fichero con los datos del grid
Const cNuevaFila As String = ">>*"  ' Para indicar que es una nueva fila
Private ControlVisible As Boolean   ' Si el control está o no visible (editándose)
Dim NoPedido As String
Dim NuevaFecha As Date
Dim dias As Integer
Dim Año As Integer
Dim Año1 As Integer
Dim FechaEntrega As Date
Dim RegTot As Double
Dim NFila As Integer, seleccion As Integer
Dim nohay As Integer, nohay1 As Integer
Dim cantidad As Integer, cantidadAdic As Integer, total As Double
Dim ctela As String, MyStatus As String
Public usersesion As New Procesos
Public MyError As New clsError
Dim ConsultaCriterio As String, Inserta As String, Actualiza As String, Elimina As String
Dim Error As Boolean
Dim registro As Integer

Private Sub Form_Load()

    Ajusta Me
    Aplicar_skin Me
    
    'Establece la conexion con la bd
    Call usersesion.conecta(mi_conexion, Error)
    
    If Error = True Then MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & _
    "¡Por favor cierra la ventana y avisale a tu administrador!", vbCritical, "Uniformes Altima": DesactivaBotones: Exit Sub
    
    'Establecer la Propiedad Inicial a cada Control
    Me.Caption = "Captura de Pedido"
    LlenaCombo1
    Llenacombo2
    llenamodelos
    llenatelas
    LimpiaControles
    InhabilitaControles
    BotonesInicial
    OcultarControles    'Instrucción de Procedimiento
    CabeceraGrid4       'Instrucción de Procedimiento
    
End Sub

Private Sub Form_Resize()
'Vuelve a reajustar cada control de acuerdo & _
    a las propiedades de la pantalla
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    ' Siempre es recomendable asignar Nothing al formulario...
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
        .Cols = 6                   ' Número de columnas, contando la cabecera
        .Rows = 2                   ' Número de filas, contando la cabecera
                                    ' el número de filas se asignará dinámicamente
        .ColWidth(0) = 500          ' El ancho de la columna 0
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        .TextArray(1) = "Coord"
        .ColWidth(1) = 700
        .TextArray(2) = "Modelo"
        .ColWidth(2) = 1000
        .TextArray(3) = "Cve. Tela"
        .ColWidth(3) = 1300
        .TextArray(4) = "$ Unit. Adic."
        .ColWidth(4) = 1300
        .TextArray(5) = Space(40) & "Observación"
        .ColWidth(5) = 5470
        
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

Private Sub CabeceraGrid4()
    ' Asignar las cabeceras del grid4 y asignación de valores predeterminados
    Dim i As Long
      
With Grid4
        .FixedRows = 1
        .FixedCols = 1
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 7                  ' Número de columnas, contando la cabecera
        .Rows = 2                   ' Número de filas, contando la cabecera
                                    ' el número de filas se asignará dinámicamente
        .ColWidth(0) = 500         ' El ancho de la columna 0
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        .TextArray(1) = "Coord"
        .ColWidth(1) = 700
        .TextArray(2) = "Modelo"
        .ColWidth(2) = 1000
        .TextArray(3) = "Cve. Tela"
        .ColWidth(3) = 1300
        .TextArray(4) = "$Unit. Adic."
        .ColWidth(4) = 1300
        .TextArray(5) = Space(40) & "Observación"
        .ColWidth(5) = 5400
        .TextArray(6) = "CveRuta"
        .ColWidth(6) = 400
            
         ' Mostrar los números en las filas
        For i = 1 To .Rows - 1
            .TextMatrix(i, 0) = i
        Next
        
    End With
End Sub

Public Sub LimpiaControles()
    'Llena los datos de la consulta en cada control
    'Text1.Text = ""
    Text2.Text = ""
    Text3.Text = ""
    Text4.Text = ""
    Text5.Text = ""
    Text6.Text = ""
    Text7.Text = ""
    Text8.Text = ""
    Text10.Text = ""
    dt1 = Date
    dt2 = Date
    dt3 = Date
    CheckAdicIVA.Value = 0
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
    'Establecer la propiedad inicial a cada control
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
    Grid4.Enabled = False
    Grid4.Visible = False
    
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

Sub EditKeyCode(MSFlexGrid As Control, Edt As _
Control, KeyCode As Integer, Shift As Integer)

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
      If MSFlexGrid.Row > MSFlexGrid.FixedRows Then
         MSFlexGrid.Row = MSFlexGrid.Row - 1
      End If
      MSFlexGrid.CellBackColor = &H93BE89

   Case 40      ' Abajo.
      MSFlexGrid.SetFocus
      DoEvents
      If MSFlexGrid.Row < MSFlexGrid.Rows - 1 Then
         MSFlexGrid.Row = MSFlexGrid.Row + 1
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

Sub MSFlexGridEdit(MSFlexGrid As Control, _
Edt As Control, KeyAscii As Integer)
   ' Usar el carácter escrito.
   Select Case KeyAscii

   ' Un espacio significa modificar el texto actual.
   Case 0 To 32
      'TxtEdit.Visible = True
        Edt = MSFlexGrid
        Edt.SelStart = 1000

   ' Otro carácter reemplaza el texto actual.
   Case Else

        If Grid2.Col = 1 Then
            If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                'TxtEdit.Visible = True
                Edt = Chr(KeyAscii)
                Edt.SelStart = 1
            Else
                KeyAscii = 0
                Exit Sub
                'Edt = Chr(KeyAscii)
                'Edt.SelStart = 1
            End If
        ElseIf Grid2.Col = 2 Then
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
        
        ElseIf Grid2.Col = 3 Then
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
            
        ElseIf Grid2.Col = 4 Then
            If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                'TxtEdit.Visible = True
                Edt = UCase(Chr(KeyAscii))
                Edt.SelStart = 1
            Else
                KeyAscii = 0
                Exit Sub
                'Edt = Chr(KeyAscii)
                'Edt.SelStart = 1
            End If
            
        ElseIf Grid2.Col = 5 Then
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
    
    If Grid2.Col = 2 Then
        Edt.Move Grid2.CellLeft - Screen.TwipsPerPixelX, _
        Grid2.CellTop - Screen.TwipsPerPixelY
        Edt.Width = Grid2.CellWidth + Screen.TwipsPerPixelX * 2
    
    ElseIf Grid2.Col = 3 Then
        Edt.Move Grid2.CellLeft - Screen.TwipsPerPixelX, _
        Grid2.CellTop - Screen.TwipsPerPixelY
        Edt.Width = Grid2.CellWidth + Screen.TwipsPerPixelX * 2
        
    Else
        ' Mostrar Edt en la posición correcta.
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, _
        MSFlexGrid.CellTop - Screen.TwipsPerPixelY, _
        MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, _
        MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
        End If
    
   Edt.Visible = True

   ' Y hacer que funcione.
   Edt.SetFocus
End Sub


Private Sub Grid2_Click()
    If Grid2.TextMatrix(Grid2.Row, 0) = cNuevaFila Then
        seleccion = 0
        Grid2.CellBackColor = &H93BE89
    Else
        seleccion = 1
        Grid2.CellBackColor = &H93BE89
    End If
    
End Sub

Private Sub Grid2_DblClick()
    ' Si es una nueva celda
    If Grid2.TextMatrix(Grid2.Row, 0) = cNuevaFila Then
        
        Grid2.Row = Grid2.Row
        Grid2.Col = Grid2.Col
        
        With Grid2
            .Rows = .Rows + 1
            .TextMatrix(Grid2.Row, 0) = Grid2.Row
            .TextMatrix(.Rows - 1, 0) = cNuevaFila
        End With
        
        If Grid2.Col = 1 Then
            MSFlexGridEdit Grid2, Text8, 32 ' Simula un espacio.
        ElseIf Grid2.Col = 2 Then
            MSFlexGridEdit Grid2, Combo4, 32 ' Simula un espacio.
        ElseIf Grid2.Col = 3 Then
            MSFlexGridEdit Grid2, Combo5, 32 ' Simula un espacio.
        ElseIf Grid2.Col = 4 Then
            MSFlexGridEdit Grid2, Text5, 32 ' Simula un espacio.
        ElseIf Grid2.Col = 5 Then
            MSFlexGridEdit Grid2, Text10, 32 ' Simula un espacio.
        End If
    Else
        If Grid2.Col = 1 Then
            MSFlexGridEdit Grid2, Text8, 32 ' Simula un espacio.
        ElseIf Grid2.Col = 2 Then
            MSFlexGridEdit Grid2, Combo4, 32 ' Simula un espacio.
        ElseIf Grid2.Col = 3 Then
            MSFlexGridEdit Grid2, Combo5, 32 ' Simula un espacio.
        ElseIf Grid2.Col = 4 Then
            MSFlexGridEdit Grid2, Text5, 32 ' Simula un espacio.
        ElseIf Grid2.Col = 5 Then
            MSFlexGridEdit Grid2, Text10, 32 ' Simula un espacio.
        End If

    End If

End Sub

Private Sub Grid2_KeyPress(KeyAscii As Integer)
    
    ' Si es una nueva celda
    If Grid2.TextMatrix(Grid2.Row, 0) = cNuevaFila Then
        
        Grid2.Row = Grid2.Row
        Grid2.Col = Grid2.Col
        
        With Grid2
            .Rows = .Rows + 1
            .TextMatrix(Grid2.Row, 0) = Grid2.Row
            .TextMatrix(.Rows - 1, 0) = cNuevaFila
        End With
        
        
        If Grid2.Col = 1 Then
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
            'If KeyAscii = 8 Or KeyAscii = 13 Or KeyAscii = 102 Or KeyAscii = 112 Or KeyAscii = 99 Then
                MSFlexGridEdit Grid2, Text8, KeyAscii
            End If
        
        ElseIf Grid2.Col = 2 Then
            
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                'KeyAscii = 32
                MSFlexGridEdit Grid2, Combo4, KeyAscii
                
                Combo4.SelText = Right$(Combo4, Len(Combo4))
                Combo4.SelStart = 1
                Combo4.SelLength = Len(Combo4)
                
            End If
        
        ElseIf Grid2.Col = 3 Then
        
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                'KeyAscii = 32
                MSFlexGridEdit Grid2, Combo5, KeyAscii
                
                Combo5.SelText = Right$(Combo5, Len(Combo5))
                Combo5.SelStart = 1
                Combo5.SelLength = Len(Combo5)
            End If
            
        ElseIf Grid2.Col = 4 Then
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Text5, KeyAscii
            End If
            
        ElseIf Grid2.Col = 5 Then
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Text10, KeyAscii
            End If
            
        End If
    
    Else
        If Grid2.Col = 1 Then
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
            'If KeyAscii = 8 Or KeyAscii = 13 Or KeyAscii = 102 Or KeyAscii = 112 Or KeyAscii = 99 Then
                MSFlexGridEdit Grid2, Text8, KeyAscii
            End If
        
        ElseIf Grid2.Col = 2 Then
        
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                'KeyAscii = 32
                MSFlexGridEdit Grid2, Combo4, KeyAscii
                
                Combo4.SelText = Right$(Combo4, Len(Combo4))
                Combo4.SelStart = 1
                Combo4.SelLength = Len(Combo4)
            End If
        
        ElseIf Grid2.Col = 3 Then
        
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                'KeyAscii = 32
                MSFlexGridEdit Grid2, Combo5, KeyAscii
                
                Combo5.SelText = Right$(Combo5, Len(Combo5))
                Combo5.SelStart = 1
                Combo5.SelLength = Len(Combo5)
            End If
            
        ElseIf Grid2.Col = 4 Then
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Text5, KeyAscii
            End If
            
        ElseIf Grid2.Col = 5 Then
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
    Dim i As Integer, j As Integer
    'Dim a As Integer, b As Integer

    Select Case KeyCode
      ' Copy
      Case vbKeyC And Shift = 2 ' Control + C
        s = ""
        With Grid2
            'almacenamos la region seleecionada a un string
            'para que funcione en el formato del grid las colummas
            'van separadas por tab's y los renglones por CrLf
            For i = .Row To .RowSel
                For j = .Col To .ColSel
                    If j > .Col Then s = s & vbTab
                    s = s & Grid2.TextMatrix(i, j)
                Next j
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
             For i = .Row To .RowSel
                 For j = .Col To .ColSel
                     If j > .Col Then s = s & vbTab
                     s = s & Grid2.TextMatrix(i, j)
                     Grid2.TextMatrix(i, j) = ""
                 Next j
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
    ElseIf Combo5.Visible = True Then
        Grid2 = Combo5
        Combo5.Visible = False
    ElseIf Text5.Visible = True Then
        Grid2 = Text5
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
        ElseIf Text5.Visible = False Then
            Exit Sub
        ElseIf Text10.Visible = False Then
            Exit Sub
        End If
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
    ElseIf Combo5.Visible = True Then
        Grid2 = Combo5
        Combo5.Visible = False
    ElseIf Text5.Visible = True Then
        Grid2 = Text5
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
        ElseIf Text5.Visible = False Then
            Exit Sub
        ElseIf Text10.Visible = False Then
            Exit Sub
        End If
    End If
End Sub

Private Sub Grid2_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
  If Button <> 2 Then Exit Sub
    'PopupMenu MnuSeleccion, , X * Screen.TwipsPerPixelX, Y * Screen.TwipsPerPixelY
    If seleccion <> 0 Then
        
        PopupMenu MnuInicioTOP, , Grid2.CellLeft - Screen.TwipsPerPixelX, Screen.Height / 2
    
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
    If Grid2.RowIsVisible(Grid2.Row) = False Then
        OcultarControles    'Instrucción de Procedimiento
        Exit Sub
    End If
    ' Comprobar si estaba visible antes de ocultarlo
    ' y posicionarlo en la misma celda
    If ControlVisible Then
           'Instrucción de Procedimiento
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

Public Sub ActualizaDatos(ByVal filaingresada As Integer)
    'Procedimiento que sirve para actualizar los datos del TpersonalXCan & _
    del TPedXMod, es decir actualizar los consecutivos con respecto al & _
    que se esta insertando.
    Dim m As Integer, Incrementa As Integer
    Dim RegTot As Integer
    Dim acumulaconsec As Integer
    
    'Consulta para saber si hay datos capturados del pedido & _
    en la tabla TPersonalXCan
    ConsultaCriterio = "SELECT NoPedido" & _
                        " FROM TPersonalXCan" & _
                        " WHERE NoPedido='" & Text1.Text & "'"
               
    Error = False
    Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
    
    'Si no existen datos en la tabla TPersonalXCan
    If mi_recordset.BOF Then
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        'MsgBox "Aqui va el insert en el TPedXMod " & m
        If Grid2.TextMatrix(Grid2.Rows - 2, 1) = "" Then
            Grid2.TextMatrix(Grid2.Rows - 2, 1) = 10
        End If
        
        If Grid2.TextMatrix(Grid2.Rows - 2, 2) = "" Then
            Grid2.TextMatrix(Grid2.Rows - 2, 2) = "9000"
        End If
        
        If Grid2.TextMatrix(Grid2.Rows - 2, 3) = "" Then
            Grid2.TextMatrix(Grid2.Rows - 2, 3) = "SA100"
        End If
        
        If Grid2.TextMatrix(Grid2.Rows - 2, 4) = "" Then
            Grid2.TextMatrix(Grid2.Rows - 2, 4) = 0
        End If
        
        If Grid2.TextMatrix(Grid2.Rows - 2, 5) = "" Then
            Grid2.TextMatrix(Grid2.Rows - 2, 5) = "."
        End If
        
        Inserta = "INSERT INTO TPedXMod(NoPedido" & _
                    ", Consec, Coord, Modelo, CveTela" & _
                    ", CostoAdicional, Observaciones, PrecioUnitario)" & _
                    " VALUES ('" & Text1.Text & "'" & _
                    "," & Grid2.TextMatrix(Grid2.Rows - 2, 0) & "" & _
                    "," & Grid2.TextMatrix(Grid2.Rows - 2, 1) & "" & _
                    ",'" & Grid2.TextMatrix(Grid2.Rows - 2, 2) & "'" & _
                    ",'" & Grid2.TextMatrix(Grid2.Rows - 2, 3) & "'" & _
                    "," & Grid2.TextMatrix(Grid2.Rows - 2, 4) & "" & _
                    ",'" & Grid2.TextMatrix(Grid2.Rows - 2, 5) & "'" & _
                    ",0)"
                
        Error = False
        registro = 0
        Set mi_comando = Nothing
        'Comando que inserta la nueva Tela en la bd
        Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
            
        acumulaconsec = Grid2.Rows - 2
        'Aparece el frame de Procedimiento
        FProceso1.Visible = True
        Set_Barra1
        RegTot = Grid2.Rows - 2
        Incrementa = filaingresada
    
        For m = acumulaconsec To filaingresada + 1 Step -1
            
            If Incrementa <= RegTot Then
                DibujaBarra1 (Incrementa / RegTot)
            End If
            
            If Grid2.TextMatrix(m, 4) = "" Then
                Grid2.TextMatrix(m, 4) = 0
            End If

            If Grid2.TextMatrix(m, 5) = "" Then
                Grid2.TextMatrix(m, 5) = "."
            End If
            
            Actualiza = "UPDATE TPedXMod" & _
                        " SET Coord= " & Grid2.TextMatrix(m, 1) & "" & _
                        ", Modelo='" & Grid2.TextMatrix(m, 2) & "'" & _
                        ", CveTela='" & Grid2.TextMatrix(m, 3) & "'" & _
                        ", CostoAdicional='" & Grid2.TextMatrix(m, 4) & "'" & _
                        ", Observaciones='" & Grid2.TextMatrix(m, 5) & "'" & _
                        " WHERE NoPedido = '" & Text1.Text & "'" & _
                        " AND Consec= " & m & ""
            
            Error = False
            registro = 0
            Set mi_comando = Nothing
            'Comando que actualiza la Tela en la bd
            Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
            
            Incrementa = Incrementa + 1
        Next m
        
        FProceso1.Visible = False
        
    Else
        'Si hay datos en la tabla TPersonalXCan
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        'MsgBox "Aqui va el insert en el TPedXMod " & m
        If Grid2.TextMatrix(Grid2.Rows - 2, 1) = "" Then
            Grid2.TextMatrix(Grid2.Rows - 2, 1) = 10
        End If
        
        If Grid2.TextMatrix(Grid2.Rows - 2, 2) = "" Then
            Grid2.TextMatrix(Grid2.Rows - 2, 2) = "9000"
        End If
        
        If Grid2.TextMatrix(Grid2.Rows - 2, 3) = "" Then
            Grid2.TextMatrix(Grid2.Rows - 2, 3) = "SA100"
        End If
        
        If Grid2.TextMatrix(Grid2.Rows - 2, 4) = "" Then
            Grid2.TextMatrix(Grid2.Rows - 2, 4) = 0
        End If
        
        If Grid2.TextMatrix(Grid2.Rows - 2, 5) = "" Then
            Grid2.TextMatrix(Grid2.Rows - 2, 5) = "."
        End If
        
        Inserta = "INSERT INTO TPedXMod(NoPedido" & _
                    ", Consec, Coord, Modelo, CveTela" & _
                    ", CostoAdicional, Observaciones, PrecioUnitario)" & _
                    " VALUES ('" & Text1.Text & "'" & _
                    "," & Grid2.TextMatrix(Grid2.Rows - 2, 0) & "" & _
                    "," & Grid2.TextMatrix(Grid2.Rows - 2, 1) & "" & _
                    ",'" & Grid2.TextMatrix(Grid2.Rows - 2, 2) & "'" & _
                    ",'" & Grid2.TextMatrix(Grid2.Rows - 2, 3) & "'" & _
                    "," & Grid2.TextMatrix(Grid2.Rows - 2, 4) & "" & _
                    ",'" & Grid2.TextMatrix(Grid2.Rows - 2, 5) & "'" & _
                    ",0)"
                
        Error = False
        registro = 0
        Set mi_comando = Nothing
        'Comando que inserta la nueva Tela en la bd
        Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
        
        acumulaconsec = Grid2.Rows - 2
        'Aparece el frame de Procedimiento
        FProceso1.Visible = True
        Set_Barra1
        RegTot = Grid2.Rows - 2
        Incrementa = filaingresada
    
        'Va actualizando del ultimo registro en la tabla hasta el primero en TPersonalXCan
        For m = acumulaconsec To filaingresada + 1 Step -1
            
            If Incrementa <= RegTot Then
                DibujaBarra1 (Incrementa / RegTot)
            End If
            
            If Grid2.TextMatrix(m, 4) = "" Then
                Grid2.TextMatrix(m, 4) = 0
            End If

            If Grid2.TextMatrix(m, 5) = "" Then
                Grid2.TextMatrix(m, 5) = "."
            End If
            
            Actualiza = "UPDATE TPedXMod" & _
                        " SET Coord= " & Grid2.TextMatrix(m, 1) & "" & _
                        ", Modelo='" & Grid2.TextMatrix(m, 2) & "'" & _
                        ", CveTela='" & Grid2.TextMatrix(m, 3) & "'" & _
                        ", CostoAdicional='" & Grid2.TextMatrix(m, 4) & "'" & _
                        ", Observaciones='" & Grid2.TextMatrix(m, 5) & "'" & _
                        " WHERE NoPedido = '" & Text1.Text & "'" & _
                        " AND Consec= " & m & ""
            
            Error = False
            registro = 0
            Set mi_comando = Nothing
            'Comando que actualiza la Tela en la bd
            Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
            
            Actualiza = "UPDATE TPersonalXCan" & _
                        " SET Consec= " & m & "" & _
                        " WHERE NoPedido = '" & Text1.Text & "'" & _
                        " AND Consec= " & m - 1 & ""
                        
            Error = False
            registro = 0
            Set mi_comando = Nothing
            'Comando que actualiza la Tela en la bd
            Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
            
            Incrementa = Incrementa + 1
            
        Next m
        
        'INGRESAR UNA CONSULTA PARA INSERTAR EL CONSECUTIVO AGREGADO
        'PARA TODAS LAS CHICAS, ES DECIR POR FOLIOS
        ConsultaCriterio = "SELECT NoFolio" & _
                            " FROM TPersonal" & _
                            " WHERE NoPedido='" & Text1.Text & "'" & _
                            " Order By NoFolio"
                   
        Error = False
        Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
        
        While Not mi_recordset.EOF
            
            Inserta = "INSERT INTO TPersonalXCan(NoPedido" & _
                        ", NoFolio, Consec, CanPren, CanEsp)" & _
                        " VALUES ('" & Text1.Text & "'" & _
                        "," & mi_recordset("NoFolio").Value & "" & _
                        "," & Grid2.TextMatrix(filaingresada, 0) & ",0,0)"
                
            Error = False
            registro = 0
            Set mi_comando = Nothing
            'Comando que inserta la nueva Tela en la bd
            Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
            
            mi_recordset.MoveNext
            
        Wend
        
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        'Se oculta la pantalla de procedimiento
        FProceso1.Visible = False
        
    End If
    
    If registro > 0 Then
        MsgBox "Se ha Insertado la fila en la tabla", vbInformation, "Uniformes Altima"
    End If
    
End Sub

Private Sub SiguienteCelda()
    If Grid2.Col < Grid2.Cols - 1 Then
        Grid2.Col = Grid2.Col + 1
    Else
        Grid2.Col = 1
        If Grid2.Row < Grid2.Rows - 1 Then
            Grid2.Row = Grid2.Row + 1
        End If
    End If
End Sub

Private Sub BorrarFilas()
    ' Borrar las filas seleccionadas
    Dim i As Long
    Dim j As Long
    Dim k As Long
    Dim p As Long
    Dim n As Long
    Dim m As Integer

    ' Si está seleccionada la última fila, no borrarla
    If Grid2.RowSel = Grid2.Rows - 1 Then
        Beep
        MsgBox "No se puede eliminar la ultima fila"
        Exit Sub
    End If

    If Grid2.RowSel - Grid2.Row = Grid2.Rows - 3 Or Grid2.Row - Grid2.RowSel = Grid2.Rows - 3 Then
        Beep
        MsgBox "No se pueden eliminar todos los registros, ya que la tabla debe tener al menos un registro relacionado"
        Exit Sub
    End If

    ' Borrar siempre desde la fila mayor a la menor
    i = Grid2.Row
    j = Grid2.RowSel

    If i < j Then
        k = i
        i = j
        j = k
        k = i
        p = j
    End If
    
    'Aoarece la pantalla de proceso
    FProceso.Visible = True
    Set_Barra
    LbProceso.Caption = " Espere un momento mientra se realiza el proceso."
    LbCaso.Caption = "Eliminando..."
    
    
    For n = i To j Step -1
        
        'Barra de Estado del porcentaje que se & _
        va recorriendo de acuerdo al guardado
        If p < k Then
            DibujaBarra (p / k)
        End If
        
        
        ConsultaCriterio = "Select Consec" & _
                            " FROM TPedXMod" & _
                            " WHERE NoPedido = '" & Text1 & "' AND Consec= " & n & ""
               
        Error = False
        Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)

        Set Label36.DataSource = mi_recordset
        Label36.DataField = "Consec"
        
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        If Label36 = "" Then
            Grid2.RemoveItem n
            'Actualizamos el grid2
            ' Mostrar los números en las filas
            For m = 1 To Grid2.Rows - 1
                If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
                    Grid2.TextMatrix(m, 0) = m
                End If
            Next
        Else
            
            ConsultaCriterio = "Select Consec" & _
                                " FROM TPersonalXCan" & _
                                " WHERE NoPedido = '" & Text1 & "' AND Consec= " & n & ""
               
            Error = False
            Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)

            Set Label31.DataSource = mi_recordset
            Label31.DataField = "Consec"
            
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            If Label31 = "" Then
                
                Elimina = "DELETE FROM TPedXMod" & _
                            " WHERE NoPedido = '" & Text1 & "' AND Consec= " & n & ""
    
                Error = False
                registro = 0
                Set mi_comando = Nothing
                'Comando que inserta la nueva Tela en la bd
                Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
               
                Grid2.RemoveItem n
                
                ConsultaCriterio = "SELECT Consec" & _
                                    " FROM TPedXMod" & _
                                    " WHERE NoPedido = '" & Text1 & "' ORDER BY COnsec"
                Error = False
                Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
                
                Set Label37.DataSource = mi_recordset
                Label37.DataField = "Consec"
                
                m = 1
        
                While Not mi_recordset.EOF
                    
                    'Actualiza de nuevo los datos de la Tabla TPedXMod
                    Actualiza = "Update TPedXMod" & _
                                " SET Consec= " & m & "" & _
                                " WHERE NoPedido = '" & Text1.Text & "' AND Consec=" & Label37 & ""
            
                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    'Comando que actualiza la Tela en la bd
                    Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
                    
                    m = m + 1
                    mi_recordset.MoveNext
                Wend
                
                mi_recordset.Close
                Set mi_recordset = Nothing
                
                'Actualizamos el grid2
                ' Mostrar los números en las filas
                For m = 1 To Grid2.Rows - 1
                    If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
                        Grid2.TextMatrix(m, 0) = m
                    End If
                Next
            
            Else
                
                Elimina = "DELETE FROM TPedXMod" & _
                            " WHERE NoPedido = '" & Text1 & "' AND Consec= " & n & ""
    
                Error = False
                registro = 0
                Set mi_comando = Nothing
                'Comando que inserta la nueva Tela en la bd
                Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
               
                Elimina = "DELETE FROM TPersonalXCan" & _
                            " WHERE NoPedido = '" & Text1 & "' AND Consec= " & n & ""
    
                Error = False
                registro = 0
                Set mi_comando = Nothing
                'Comando que inserta la nueva Tela en la bd
                Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
               
                Grid2.RemoveItem n
        
                ConsultaCriterio = "SELECT Consec" & _
                                    " FROM TPedXMod" & _
                                    " WHERE NoPedido = '" & Text1 & "' ORDER BY COnsec"
               
                Error = False
                Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)

                Set Label37.DataSource = mi_recordset
                Label37.DataField = "Consec"
                
                m = 1
        
                While Not mi_recordset.EOF
            
                    'Actualiza de nuevo los datos de la Tabla TPedXMod
                    Actualiza = "Update TPedXMod" & _
                                " SET Consec= " & m & "" & _
                                " WHERE NoPedido = '" & Text1.Text & "' AND Consec=" & Label37 & ""
                    
                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    'Comando que actualiza la Tela en la bd
                    Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
                    
                    'Actualiza de nuevo los datos de la Tabla TPersonalXCan
                    Actualiza = "Update TPersonalXCan" & _
                                " SET Consec= " & m & "" & _
                                " WHERE NoPedido = '" & Text1.Text & "' AND Consec=" & Label37 & ""
                    
                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    'Comando que actualiza la Tela en la bd
                    Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
                    
                    m = m + 1
                    mi_recordset.MoveNext
                Wend
                
                mi_recordset.Close
                Set mi_recordset = Nothing
                
                'Actualizamos el grid2
                ' Mostrar los números en las filas
                For m = 1 To Grid2.Rows - 1
                    If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
                        Grid2.TextMatrix(m, 0) = m
                    End If
                Next
            End If
        End If
        Grid2.Row = Grid2.Rows - 1
        Grid2.Col = 1
        'Grid2.Col = Grid2.Col
        'Grid2.Row = Grid2.Row
        Grid2.RowSel = Grid2.Row
        Grid2.ColSel = Grid2.Col
        p = p + 1
    Next
    
    ConsultaCriterio = "SELECT NoPedido" & _
                        " FROM TPedidosFac" & _
                        " WHERE NoPedido = '" & Text1 & "'"
               
    Error = False
    Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
    
    Set Label41.DataSource = mi_recordset
    Label41.DataField = "NoPedido"
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    If Label41 <> "" Then
        
        Elimina = "DELETE FROM TPedidosFac WHERE NoPedido = '" & Text1 & "'"
    
         Error = False
         registro = 0
         Set mi_comando = Nothing
         'Comando que inserta la nueva Tela en la bd
         Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                
    End If
    
    FProceso.Visible = False
    
    If registro > 0 Then
        MsgBox "Se ha eliminado la(s) fila(s) seleccionada(s)", vbInformation, "Uniformes Altima"
    End If
    
End Sub

Private Sub OcultarControles()
    ' Ocultar los controles de edición
    ' (aunque son pocos, se pueden ampliar y así es más fácil saber dónde
    ' poner el código para ocultarlos)
    Text8.Visible = False
    Text5.Visible = False
    Text10.Visible = False
    Combo4.Visible = False
    Combo5.Visible = False
End Sub

Private Sub Combo4_Click()
    'Procedimiento para saber si la prenda que selecciono existe
    ConsultaCriterio = "SELECT NoPrenda" & _
                        " FROM TPrendas" & _
                        " WHERE FechaBaja = '0'" & _
                        " AND NoPrenda='" & Combo4.Text & "'" & _
                        " Order By NoPrenda;"
               
    Error = False
    Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)

    If Not mi_recordset.EOF Then
        Me.Combo4 = mi_recordset("NoPrenda").Value
        nohay = 0
    Else
        nohay = 1
    End If
    
    mi_recordset.Close
    Set mi_recordset = Nothing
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
    Dim i As Long, j As Long
    Dim strPartial As String, strTotal As String

    'Prevent processing as a result of changes from code
    If m_bEditFromCode Then
        m_bEditFromCode = False
        Exit Sub
    End If
    With Combo4
        'Lookup list item matching text so far
        strPartial = .Text
        i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)
        'If match found, append unmatched characters
        If i <> CB_ERR Then
            'Get full text of matching list item
            strTotal = .List(i)
            'Compute number of unmatched characters
            j = Len(strTotal) - Len(strPartial)
            '
            If j <> 0 Then
                'Append unmatched characters to string
                m_bEditFromCode = True
                .SelText = Right$(strTotal, j)
                'Select unmatched characters
                .SelStart = Len(strPartial)
                .SelLength = j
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
    
    If KeyCode = vbKeyDelete Then
            m_bEditFromCode = True
    ElseIf KeyCode = vbKeyBack Then
            m_bEditFromCode = True
    Else
        If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
            Combo4_Validate (False)
            If nohay = 0 Then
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
    nohay = 0
    If Combo4 <> "" Then
        'Grid2.TextMatrix(Grid2.Row, 2) = Combo4.Text
        If Combo4.Text <> "" Then
            
            ConsultaCriterio = "SELECT NoPrenda" & _
                                " FROM TPrendas" & _
                                " WHERE FechaBaja = '0'" & _
                                " AND NoPrenda='" & Combo4.Text & "'"
                   
            Error = False
            Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
            
            If Not mi_recordset.EOF Then
            
                nohay = 0
                
            Else
                MsgBox "El Modelo que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "Modelo no Valido"
                nohay = 1
                
                If Combo4.Visible = True Then
                    KeepFocus = True
                End If
                
            End If
            
            mi_recordset.Close
            Set mi_recordset = Nothing
        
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
    ConsultaCriterio = "SELECT CveTela" & _
                        " FROM TTelas" & _
                        " WHERE CveTela='" & Combo5.Text & "'" & _
                        " Order By CveTela"
               
    Error = False
    Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)

    If Not mi_recordset.EOF Then
        Me.Combo5.Text = mi_recordset("CveTela").Value
        nohay1 = 0
    Else
        nohay1 = 1
    End If
        
    mi_recordset.Close
    Set mi_recordset = Nothing
    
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
    nohay1 = 0
    If Combo5 <> "" Then
        
        If Combo5.Text <> "" Then
            
            ConsultaCriterio = "SELECT CveTela" & _
                                " FROM TTelas" & _
                                " WHERE CveTela='" & Combo5.Text & "'"
               
            Error = False
            Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
            
            If Not mi_recordset.EOF Then
            
                nohay1 = 0
                
            Else
                MsgBox "La Tela que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "Clave de Tela no Valido"
                nohay1 = 1
                
                If Combo5.Visible = True Then
                    KeepFocus = True
                End If
                
            End If
            
            mi_recordset.Close
            Set mi_recordset = Nothing
            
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

Private Sub Combo5_Change()
    If Combo5.Visible = False Then
        'Busca cadbusca en el combo definido por combohwnd
        Dim Var As Long
        Var = SendMessage(Combo5.hwnd, CB_FINDSTRING, -1, ByVal CStr(Combo5))
        If Var >= 0 Then
             Combo5.ListIndex = Var
        Else
            Combo5.Text = ""
        End If
    Else
    'Procedimiento que sirve para que a la hora de ir escribiendo & _
    vaya buscando la informacion en el combo
        Dim i As Long, j As Long
        Dim strPartial As String, strTotal As String
    
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False
            Exit Sub
        End If
        With Combo5
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)
            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                j = Len(strTotal) - Len(strPartial)
                '
                If j <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, j)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = j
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

Private Sub MnuSeleccion_Click(Index As Integer)
     Dim filaingresada As Integer
    
    Select Case Index
    
        Case 0
        
            Dim i As Integer
    
            If Grid2.RowSel = Grid2.Rows - 2 Then
                MsgBox "Si quieres ingresar una fila despues del ultimo registro seleccionado, " & vbCrLf & _
                "solo da doble click o Enter en la fila que tiene este simbolo: >>*", vbInformation, "Uniformes Altima"
    
            ElseIf Grid2.RowSel = Grid2.Rows - 1 Then
                MsgBox "Escogiste la ultima fila para insertar una fila, " & vbCrLf & _
                "solamente da doble click o Enter en la fila que tiene este simbolo: >>*", vbInformation, "Uniformes Altima"
    
            Else
    
                For i = 1 To Grid2.Rows - 1
                    If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                        If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 2) = "" Or Grid2.TextMatrix(i, 3) = "" Then
                            If MsgBox("La Fila " & i & " no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                                Exit Sub
                            Else
                                Eliminafilas (i)
                                Grid2.Row = Grid2.Rows - 1
                                Grid2.Col = 1
                                Grid2.Col = Grid2.Col
                                Grid2.Row = Grid2.Row
                                Grid2.RowSel = Grid2.Row
                                Grid2.ColSel = Grid2.Col
                                MsgBox "Se ha eliminado la fila deseada, si deseas eliminar mas filas solo seleccionalas y oprime la tecla suprimir, despues puedes insertar una fila nueva", vbInformation
                                Exit Sub
                            End If
                        End If
                    End If
                Next i
    
                If MsgBox("¿Esta seguro que desea Agregar una fila nueva en la tabla.?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
    
'                    Grid2.Row = Grid2.Row + 1
'                    Grid2.Col = Grid2.Col + 1
                    Grid2.AddItem "", Grid2.RowSel + 1
                    Grid2.Row = Grid2.Row + 1
                    Grid2.Col = Grid2.Col + 1
                    
                    'Fila que se ha ingresado
                    filaingresada = Grid2.Row
    
                    'AsignarCelda    'Instrucción de Procedimiento
                        ' Mostrar los números en las filas
                    For i = 1 To Grid2.Rows - 1
                        Grid2.TextMatrix(i, 0) = i
                    Next
    
                    ' Esto indicará que es una nueva fila
                    ' (asignarla a la primera columna de la última fila)
                    Grid2.TextMatrix(Grid2.Rows - 1, 0) = cNuevaFila
    
                    'Si el boton de buscar esta editable
                    If cmdBuscar.Enabled = True Then
    
                    'Evento que Actualiza los datos de las tablas
                    ActualizaDatos (filaingresada)
    
                    End If
    
                    'Grid2.Rows = Grid2.Rows + 1
                End If
            End If
        
        Case 1
            
            ' Borrar las filas seleccionadas
            If MsgBox("¿Esta seguro que desea eliminar los registros seleccionados?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                BorrarFilas     'Instrucción de Procedimiento
            End If
                            
    End Select
        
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

Private Sub Text5_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        Text5_Validate (False)
        If nohay = 0 Then
            EditKeyCode Grid2, Text5, KeyCode, Shift
        End If
    Else
        EditKeyCode Grid2, Text5, KeyCode, Shift
    End If
End Sub

Private Sub Text5_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else
        If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
          
        Else
            KeyAscii = 0
        End If
    End If
    
End Sub

Private Sub Text5_Validate(KeepFocus As Boolean)
nohay = 0
    If Text5.Text <> "" Then
        Dim cantidad As Double
        
        cantidad = InStr(2, Text5.Text, "-")
   
        If cantidad <> 0 Then
            MsgBox "Se han encontrado otros signos de menos" & vbCrLf & _
            "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"
            If Text5 <> "" Then
                KeepFocus = True
                Text5.SelStart = 0
                Text5.SelLength = Len(Text5.Text)
                'Exit Sub
                'Text7.SetFocus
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
    
    MyStatus = Text1.Text
    
    'valida el status del pedido
    Cierre (MyStatus)
    
    If MyStatus = "Permitir" Then
            
        If Left(cmdAgregar.Caption, 8) = "&Agregar" Then
        Dim i As Integer
            Set mi_recordset = New ADODB.Recordset
            
            'Consulta para saber si el No. de pedido ya esta agregado
            ConsultaCriterio = "SELECT NoPedido FROM TPedidos WHERE NoPedido = '" & Text1.Text & "'"
            
            Error = False
            Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
            Set Label11.DataSource = mi_recordset
            Label11.DataField = "NoPedido"
            
            mi_recordset.Close
            Set mi_recordset = Nothing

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
                    'dt2.Enabled = True
                    dt3.Enabled = True
                    dt1.ToolTipText = "La Fecha de Toma de Tallas es el: " & _
                    Format(dt1, "dddd, d mmmm yyyy")
                    dt2.ToolTipText = "La Fecha de Anticipo es el: " & _
                    Format(dt2, "dddd, d mmmm yyyy")
                    Text6.Text = 60
                    CheckAdicIVA.Value = 0
                    CabeceraGrid
                    'Primerafecha
                    Text2.SetFocus
                    
                    
                    Grid2.Row = Grid2.Row
                    Grid2.Col = Grid2.Col
                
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
            llenamodelos
            llenatelas
            CheckAdicIVA.Value = 0
            Check1.Value = 0
            Check2.Value = 0
            Check3.Value = 0
            Check4.Value = 0
            Check5.Value = 0
            Check6.Value = 0
            Grid2.Clear
            OcultarControles
            Grid2.Enabled = False
            Grid2.Visible = False
            InhabilitaControles
            LimpiaControles
            BotonesInicial
            Text1.SetFocus
            
        End If
    Else
        'El Expediente ya esta cerrado
        MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & _
        "          ¡ El Pedido ya esta en Producción !", vbCritical, "Acceso Denegado"
        Text1.Text = ""
        Text1.SetFocus
    End If
End Sub

Private Sub cmdBuscar_Click()
    
    MyStatus = Text1.Text
    
    'valida el status del pedido
    Cierre (MyStatus)
    
    If MyStatus = "Permitir" Then
        
        If Text1.Text = "" Then
            MsgBox "Introduce un numero de Pedido a buscar", vbExclamation + vbOKOnly
            Text1.SetFocus
        Else
            If Left(cmdBuscar.Caption, 7) = "&Buscar" Then
            
                NoPedido = Text1.Text
                'Consulta para traer los datos de acuerdo al No de Pedido
                ConsultaCriterio = "SELECT PED.NoPedido, PED.NoPedidoEsp" & _
                      ", PED.NumCliente, C.NomCliente, PED.NumSastre" & _
                      ", S.NomSastre, PED.FechaTomaTalla, PED.FechaAnticipo" & _
                      ", PED.FechaEntrega, PED.DiasEntrega, PED.ObservacionesPed" & _
                      ", PED.Locales, PED.PNuevos, PED.SinCosto, PED.AdicionalesIVA" & _
                      " FROM TPedidos AS PED, TClientes AS C, TAgentes AS A" & _
                      ", TSastres as S WHERE A.NumAgente=C.NumAgente" & _
                      " AND C.NumCliente=PED.NumCliente AND S.NumSastre=PED.NumSastre" & _
                      " AND PED.NoPedido='" & Text1.Text & "'"
                
                Error = False
                Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
                
                If Error = True Then
                    
                    Call MyError.MensajeError
                    
                    Exit Sub
                End If
                
                'Si no hay datos
                If mi_recordset.BOF Then
                    MsgBox "El Pedido No: " & NoPedido & " que busca no existe", vbCritical, "Error al buscar el Pedido"
                    Text1.SetFocus
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                    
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
                    
                    'Llena los datos de la consulta en cada control
                    'On Error Resume Next
                    Text2 = mi_recordset("NoPedidoEsp").Value
                    Text6 = mi_recordset("DiasEntrega").Value
                    Set Label12.DataSource = mi_recordset
                    Label12.DataField = "NomCliente"
                    Combo1.Text = Label12
                    Text3 = mi_recordset("NumCliente")
                    Set Label13.DataSource = mi_recordset
                    Label13.DataField = "NomSastre"
                    Combo2.Text = Label13
                    Text4 = mi_recordset("NumSastre")
                    dt1 = mi_recordset("FechaTomaTalla").Value
                    dt1.ToolTipText = "La Fecha de Toma de Tallas es el: " & _
                    Format(dt1, "dddd, d mmmm yyyy")
                    
                    dt3 = mi_recordset("FechaEntrega").Value
                    dt3.ToolTipText = "La Fecha de Entrega es el: " & _
                    Format(dt3, "dddd, d mmmm yyyy")
                    
                    
                    If mi_recordset("SinCosto").Value = 1 Then
                        Check6.Value = 1
                        Check1.Value = 0
                        Check2.Value = 0
                        Check3.Value = 0
                        Check4.Value = 0
                        Check5.Value = 0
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
                            Check1.Value = 1
                        Else
                            Check2.Value = 1
                        End If
                        
                        Set Label46.DataSource = mi_recordset
                        Label46.DataField = "PNuevos"
                        
                        If Label46 = 1 Then
                            Check4.Value = 1
                        Else
                            Check5.Value = 1
                        End If
                        
                        Set Label43.DataSource = mi_recordset
                        Label43.DataField = "FechaAnticipo"
                        
                        If Label43 <> "S/Anticipo" Then
                            dt2 = Label43
                            Check3.Value = 1
                            Check3_Click
                        Else
                            Check3.Value = 0
                            Check3_Click
                        End If
                    
                    End If
                    
                    If mi_recordset("AdicionalesIVA").Value = 1 Then
                        CheckAdicIVA.Value = 1
                    Else
                        CheckAdicIVA.Value = 0
                    End If
                    
                    If IsNull(mi_recordset("ObservacionesPed").Value) Then
                        Text7 = "."
                    Else
                        Text7 = mi_recordset("ObservacionesPed").Value
                    End If
                    
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                    
                    CargaGrid2
                    Text2.SelLength = Len(Text2.Text)
                    Text2.SetFocus
                    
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
                llenamodelos
                llenatelas
                OcultarControles
                Check1.Value = 0
                Check2.Value = 0
                Check3.Value = 0
                Check4.Value = 0
                Check5.Value = 0
                Check6.Value = 0
                CheckAdicIVA.Value = 0
                Grid2.Clear
                Grid2.Enabled = False
                Grid2.Visible = False
                InhabilitaControles
                LimpiaControles
                BotonesInicial
                Text1.SetFocus
                
            End If
        End If
    Else
        
        MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & _
        "          ¡ El Pedido ya esta en Producción !", vbCritical, "Acceso Denegado"
        Text1.Text = ""
        Text1.SetFocus
    End If
End Sub

Public Sub CargaGrid2()
'Procedimiento para llenar el grid2 o tabla
    Dim temp As Integer
    Dim i As Integer
    
    ConsultaCriterio = "SELECT PM.Coord, PM.Modelo, PM.CveTela, PM.CostoAdicional, PM.Observaciones FROM TPedidos AS PED, TPedXMod AS PM WHERE PED.NoPedido=PM.NoPedido AND PM.NoPedido='" & Text1 & "' ORDER BY PM.Consec"
                       
    Error = False
    Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
            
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
    
    Grid2.Rows = mi_recordset.RecordCount + 1

    i = 1

    While Not mi_recordset.EOF
        Grid2.TextMatrix(i, 1) = Label15  'Coordinado
        Grid2.TextMatrix(i, 2) = Label16  'Modelo
        Grid2.TextMatrix(i, 3) = Label17  'Clave Tela
        Grid2.TextMatrix(i, 4) = Label42  'Costo Adicional
        Grid2.TextMatrix(i, 5) = Label19  'Observaciones

        mi_recordset.MoveNext
        i = i + 1
    Wend
 
    mi_recordset.Close
    Set mi_recordset = Nothing

    ' Mostrar los números en las filas
    For i = 1 To Grid2.Rows - 1
        Grid2.TextMatrix(i, 0) = i
    Next

    Grid2.Row = Grid2.Row
    Grid2.Col = Grid2.Col

    ' Si es una nueva celda
    With Grid2
        .Rows = .Rows + 1
        .TextMatrix(Grid2.Row, 0) = Grid2.Row
        .TextMatrix(.Rows - 1, 0) = cNuevaFila
    End With
    
End Sub

Private Sub cmdGuardar_Click()
    MyStatus = Text1.Text
    
    'valida el status del pedido
    Cierre (MyStatus)
    
    If MyStatus = "Permitir" Then
        
        Dim i As Long
        If Text1.Text = "" Or cmdBuscar.Enabled = True Then
            MsgBox "Verifique que ha ingresado todos los datos", vbExclamation, "Aviso"
            Text1.SetFocus
        Else
            'Consulta para saber si el pedido ya esta guardado
            ConsultaCriterio = "SELECT NoPedido FROM TPedidos WHERE NoPedido = '" & Text1.Text & "'"
                       
            Error = False
            Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
    
            Set Label25.DataSource = mi_recordset
            Label25.DataField = "NoPedido"
            
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            'El pedido ya esta guardado
            If Label25 <> "" Then
               MsgBox ("El No. de Pedido ya existe, no se puede Guardar"), vbCritical, "Error al Guardar el Pedido"
    
            Else
                'El pedido no esta guardado
                NoPedido = Text1.Text
                
                If Text8.Visible = True Then
                    If Text8.Text = "" Then
                        Grid2.TextMatrix(Grid2.Row, Grid2.Col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.Row, Grid2.Col) = Text8.Text
                    End If
                
                ElseIf Combo4.Visible = True Then
                    If Combo4.Text = "" Then
                        Grid2.TextMatrix(Grid2.Row, Grid2.Col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.Row, Grid2.Col) = Combo4.Text
                    End If
                
                ElseIf Combo5.Visible = True Then
                    If Combo5.Text = "" Then
                        Grid2.TextMatrix(Grid2.Row, Grid2.Col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.Row, Grid2.Col) = Combo5.Text
                    End If
                
                ElseIf Text5.Visible = True Then
                    If Text5.Text = "" Then
                        Grid2.TextMatrix(Grid2.Row, Grid2.Col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.Row, Grid2.Col) = Text5.Text
                    End If
                
                ElseIf Text10.Visible = True Then
                    If Text10.Text = "" Then
                        Grid2.TextMatrix(Grid2.Row, Grid2.Col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.Row, Grid2.Col) = Text10.Text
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
                
                ElseIf Check4.Value = 0 And Check5.Value = 0 And Check6.Value = 0 Then
                MsgBox "Seleccione algún precio a usar", vbInformation, "Uniformes Altima"
                Check4.SetFocus
                Exit Sub
                
                ElseIf Grid2.TextMatrix(1, 1) = "" Or Grid2.TextMatrix(1, 2) = "" Or Grid2.TextMatrix(1, 3) = "" Then
                MsgBox "La tabla de Pedidos debe tener al menos un registro para guardar. Llena los campos de la fila 1 o si lo prefieres Cancela la captura del pedido", vbInformation + vbOKOnly
                Exit Sub
                                        
                Else
                    If Text3.Text = "" Then
                        Combo1_Click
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
                    
                    If CheckAdicIVA.Value = 1 Then
                        Label74 = 1
                    ElseIf CheckAdicIVA.Value = 0 Then
                        Label74 = 0
                    End If
                    
                    If Check6.Value = 0 Then
                        If Check1.Value = 0 And Check2.Value = 0 Then
                            MsgBox "Seleccione algún tipo de precio", vbInformation, "Uniformes Altima"
                            Check1.SetFocus
                            Exit Sub
                        End If
                    End If
                    
                    If Check6.Value = 1 Then
                        Label47 = 0
                        Label48 = 0
                        Label49 = 1
                        Label44 = "S/Anticipo"
                        Label38 = 0
                        Label39 = 0
                        
                    Else
                        If Check1.Value = 1 Then
                            Label38 = 1
                            Label39 = 0
                        ElseIf Check2.Value = 1 Then
                            Label38 = 0
                            Label39 = 1
                        End If
                        
                        If Check3.Value = 1 Then
                            Label44 = dt2
                        ElseIf Check3.Value = 0 Then
                            Label44 = "S/Anticipo"
                        End If
                        
                        If Check4.Value = 1 Then
                            Label47 = 1
                            Label48 = 0
                            Label49 = 0
                        ElseIf Check5.Value = 1 Then
                            Label47 = 0
                            Label48 = 1
                            Label49 = 0
                        End If
                    End If
                                        
                    'Procedimiento para saber si las filas del grid2 & _
                    han sido llenado correctamente
                    For i = 1 To Grid2.Rows - 1
                        If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                            If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 2) = "" Or Grid2.TextMatrix(i, 3) = "" Then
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
                                    Grid2.Row = Grid2.Rows - 1
                                    Grid2.Col = 1
                                    Grid2.Col = Grid2.Col
                                    Grid2.Row = Grid2.Row
                                    Grid2.RowSel = Grid2.Row
                                    Grid2.ColSel = Grid2.Col
                                    MsgBox "Se ha eliminado la fila deseada, si deseas eliminar mas filas solo seleccionalas y oprime la tecla suprimir, despues vuelve a guardar los datos", vbInformation
                                    Exit Sub
                                End If
                            End If
                        End If
                    Next i
                                                          
                    ExportarExcel
                    
                    'Datos a insertar
                    Inserta = "INSERT INTO TPedidos (NoPedido" & _
                    ", NoPedidoEsp, NumCliente, NumSastre" & _
                    ", FechaTomaTalla, FechaAnticipo, FechaEntrega" & _
                    ", DiasEntrega, ObservacionesPed" & _
                    ", Locales, Foraneos, PNuevos, PAnteriores, SinCosto, AdicionalesIVA)" & _
                    " VALUES('" & Text1.Text & "'" & _
                    ",'" & Text2.Text & "'," & Text3.Text & "," & Text4.Text & "" & _
                    ",'" & dt1 & "','" & Label44 & "','" & dt3 & "'" & _
                    "," & Text6.Text & ",'" & Text7.Text & "'" & _
                    "," & Label38 & "," & Label39 & "," & Label47 & "," & Label48 & "," & Label49 & "," & Label74 & ")"
                
                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    'Comando para insertar un registro
                    Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
                    
                    If Error = True Then
                    
                        Call MyError.MensajeError
                        
                        Exit Sub
                    End If
                    
                    'Aparece la Pantalla de Proceso
                    FProceso.Visible = True
                    LbProceso.Caption = " Espere un momento mientra se guarda el pedido."
                    LbCaso.Caption = "Guardando..."
                    'Entra al procedimiento
                    Set_Barra
                    
                    RegTot = Grid2.Rows - 1
                    'Ciclo para insertar registros
                    For i = 1 To Grid2.Rows - 1
                        
                        'Barra de Estado del porcentaje que se & _
                        va recorriendo de acuerdo al guardado
                        If i < Grid2.Rows Then
                            DibujaBarra (i / RegTot)
                        End If
                        
                        'Inicia la inserción de Registros
                        If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                            If Grid2.TextMatrix(i, 1) <> "" And Grid2.TextMatrix(i, 2) <> "" And Grid2.TextMatrix(i, 3) <> "" Then
                                
                                If Grid2.TextMatrix(i, 4) = "" Then
                                    Grid2.TextMatrix(i, 4) = 0
                                End If
                                
                                If Grid2.TextMatrix(i, 5) = "" Then
                                    Grid2.TextMatrix(i, 5) = "."
                                End If
                                
                                'Consulta para saber si la CveTela ya esta dada de alta
                                ConsultaCriterio = "Select CveRuta, CvePrenda, TipoPrenda" & _
                                                    " FROM TPrendas" & _
                                                    " WHERE NoPrenda='" & Grid2.TextMatrix(i, 2) & "'"
                                           
                                Error = False
                                Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
                                
                                If Error = True Then
                                    
                                    'Elimina los datos de TPedXMod
                                    Elimina = "DELETE FROM TPedXMod WHERE NoPedido = '" & Text1 & "'"
                                    
                                    Error = False
                                    registro = 0
                                    Set mi_comando = Nothing
                                    'Comando que inserta la nueva Tela en la bd
                                    Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                                                        
                                    'Por ultimo elimina los datos de TPedidos
                                    Elimina = "DELETE FROM TPedidos WHERE NoPedido = '" & Text1 & "'"
                                    
                                    Error = False
                                    registro = 0
                                    Set mi_comando = Nothing
                                    'Comando que inserta la nueva Tela en la bd
                                    Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                    
                                    Call MyError.MensajeError
                                                                      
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
                                
                                mi_recordset.Close
                                Set mi_recordset = Nothing
                                
                                'Se busca la linea de la tela seleccionada
                                ConsultaCriterio = "Select Lintela" & _
                                        " FROM TTelas" & _
                                        " WHERE CveTela='" & Grid2.TextMatrix(i, 3) & "'"
                                           
                                Error = False
                                Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
                                
                                If Error = True Then
                                    
                                    'Elimina los datos de TPedXMod
                                    Elimina = "DELETE FROM TPedXMod WHERE NoPedido = '" & Text1 & "'"
                                    
                                    Error = False
                                    registro = 0
                                    Set mi_comando = Nothing
                                    'Comando que inserta la nueva Tela en la bd
                                    Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                                                        
                                    'Por ultimo elimina los datos de TPedidos
                                    Elimina = "DELETE FROM TPedidos WHERE NoPedido = '" & Text1 & "'"
                                    
                                    Error = False
                                    registro = 0
                                    Set mi_comando = Nothing
                                    'Comando que inserta la nueva Tela en la bd
                                    Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                    
                                    Call MyError.MensajeError
                                                                      
                                    Exit Sub
                                End If
                                
                                Set Label50.DataSource = mi_recordset
                                Label50.DataField = "LinTela"
                                                             
                                mi_recordset.Close
                                Set mi_recordset = Nothing
                                
                                'Saca la linea de la tela
                                Dim tela As String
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
                                    Inserta = "INSERT INTO TPedXMod(NoPedido" & _
                                    ", Consec, Coord, Modelo, CveTela" & _
                                    ", CostoAdicional, Observaciones, PrecioUnitario, CveRuta, CvePrenda)" & _
                                    " VALUES ('" & Text1.Text & "'" & _
                                    "," & Grid2.TextMatrix(i, 0) & "" & _
                                    "," & Grid2.TextMatrix(i, 1) & "" & _
                                    ",'" & Grid2.TextMatrix(i, 2) & "'" & _
                                    ",'" & Grid2.TextMatrix(i, 3) & "'" & _
                                    ",0,'" & Grid2.TextMatrix(i, 5) & "',0," & Label71 & "," & CvePrendaProd & ")"
                                    
                                    Error = False
                                    registro = 0
                                    Set mi_comando = Nothing
                                    'Comando que inserta la nueva Tela en la bd
                                    Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
                                    
                                    If Error = True Then
                                        
                                        'Elimina los datos de TPedXMod
                                        Elimina = "DELETE FROM TPedXMod WHERE NoPedido = '" & Text1 & "'"
                                        
                                        Error = False
                                        registro = 0
                                        Set mi_comando = Nothing
                                        'Comando que inserta la nueva Tela en la bd
                                        Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                                                            
                                        'Por ultimo elimina los datos de TPedidos
                                        Elimina = "DELETE FROM TPedidos WHERE NoPedido = '" & Text1 & "'"
                                        
                                        Error = False
                                        registro = 0
                                        Set mi_comando = Nothing
                                        'Comando que inserta la nueva Tela en la bd
                                        Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                        
                                        Call MyError.MensajeError
                                                                          
                                        Exit Sub
                                    End If
                                    
                                Else
                                    
                                    ConsultaCriterio = "SELECT PolLoc, OtraLoc" & _
                                                        ", PolFor, OtraFor" & _
                                                        ", PolLocN, OtraLocN" & _
                                                        ", PolForN, OtraForN" & _
                                                        " FROM TPrendas" & _
                                                        " Where NoPrenda = '" & Grid2.TextMatrix(i, 2) & "'"
                                           
                                    Error = False
                                    Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
                                        
                                    If Error = True Then
                                    
                                        'Elimina los datos de TPedXMod
                                        Elimina = "DELETE FROM TPedXMod WHERE NoPedido = '" & Text1 & "'"
                                        
                                        Error = False
                                        registro = 0
                                        Set mi_comando = Nothing
                                        'Comando que inserta la nueva Tela en la bd
                                        Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                                                            
                                        'Por ultimo elimina los datos de TPedidos
                                        Elimina = "DELETE FROM TPedidos WHERE NoPedido = '" & Text1 & "'"
                                        
                                        Error = False
                                        registro = 0
                                        Set mi_comando = Nothing
                                        'Comando que inserta la nueva Tela en la bd
                                        Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                        
                                        Call MyError.MensajeError
                                                                          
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
                        
                                    mi_recordset.Close
                                    Set mi_recordset = Nothing
                                                
'                                   'Si label38 es igual a 1 son precios locales
                                    If Label38 = 1 Then
                                        'Si label47 es igual a 1 son Precios Locales Nuevos
                                        If Label47 = 1 Then
                                            ctela = Mid(Label50, 3, 1)
                                            If ctela = "P" Then
                                                cantidad = Label56
                                                cantidadAdic = Grid2.TextMatrix(i, 4)
                                                Label60 = cantidad + cantidadAdic
                                            Else
                                                cantidad = Label57
                                                cantidadAdic = Grid2.TextMatrix(i, 4)
                                                Label60 = cantidad + cantidadAdic
                                            End If
                                            
                                        'Si label48 es igual a 1 son Precios Locales Anteriores
                                        ElseIf Label48 = 1 Then
                                            ctela = Mid(Label50, 3, 1)
                                            If ctela = "P" Then
                                                cantidad = Label52
                                                cantidadAdic = Grid2.TextMatrix(i, 4)
                                                Label60 = cantidad + cantidadAdic
                                            Else
                                                cantidad = Label53
                                                cantidadAdic = Grid2.TextMatrix(i, 4)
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
                                                cantidadAdic = Grid2.TextMatrix(i, 4)
                                                Label60 = cantidad + cantidadAdic
                                            Else
                                                cantidad = Label59
                                                cantidadAdic = Grid2.TextMatrix(i, 4)
                                                Label60 = cantidad + cantidadAdic
                                            End If
                                            
                                        'Si label148 es igual a 1 son Precios Foraneos Anteriores
                                        ElseIf Label48 = 1 Then
                                            ctela = Mid(Label50, 3, 1)
                                            If ctela = "P" Then
                                                cantidad = Label54
                                                cantidadAdic = Grid2.TextMatrix(i, 4)
                                                Label60 = cantidad + cantidadAdic
                                            Else
                                                cantidad = Label55
                                                cantidadAdic = Grid2.TextMatrix(i, 4)
                                                Label60 = cantidad + cantidadAdic
                                            End If
                                        End If
                                    End If
                                    
                                    'Datos a insertar
                                    Inserta = "INSERT INTO TPedXMod(NoPedido" & _
                                    ", Consec, Coord, Modelo, CveTela" & _
                                    ", CostoAdicional, Observaciones, PrecioUnitario, CveRuta, CvePrenda)" & _
                                    " VALUES ('" & Text1.Text & "'" & _
                                    "," & Grid2.TextMatrix(i, 0) & "" & _
                                    "," & Grid2.TextMatrix(i, 1) & "" & _
                                    ",'" & Grid2.TextMatrix(i, 2) & "'" & _
                                    ",'" & Grid2.TextMatrix(i, 3) & "'" & _
                                    ",'" & Grid2.TextMatrix(i, 4) & "'" & _
                                    ",'" & Grid2.TextMatrix(i, 5) & "'" & _
                                    "," & Label60 & "," & Label71 & "," & CvePrendaProd & ")"
                                    
                                    Error = False
                                    registro = 0
                                    Set mi_comando = Nothing
                                    'Comando que inserta la nueva Tela en la bd
                                    Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
                                    
                                    If Error = True Then
                                    
                                        'Elimina los datos de TPedXMod
                                        Elimina = "DELETE FROM TPedXMod WHERE NoPedido = '" & Text1 & "'"
                                        
                                        Error = False
                                        registro = 0
                                        Set mi_comando = Nothing
                                        'Comando que inserta la nueva Tela en la bd
                                        Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                                                            
                                        'Por ultimo elimina los datos de TPedidos
                                        Elimina = "DELETE FROM TPedidos WHERE NoPedido = '" & Text1 & "'"
                                        
                                        Error = False
                                        registro = 0
                                        Set mi_comando = Nothing
                                        'Comando que inserta la nueva Tela en la bd
                                        Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                        
                                        Call MyError.MensajeError
                                                                          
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
                        llenamodelos
                        llenatelas
                        Check1.Value = 0
                        Check2.Value = 0
                        Check3.Value = 0
                        Check4.Value = 0
                        Check5.Value = 0
                        Check6.Value = 0
                        CheckAdicIVA.Value = 0
                        OcultarControles
                        Grid2.Clear
                        Grid2.Enabled = False
                        Grid2.Visible = False
                        InhabilitaControles
                        BotonesInicial
                        Text1.SetFocus
                        
                    End If
                End If
            End If
        End If
    Else
        'El pedido o expediente ya esta cerrado
        MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & _
        "          ¡ El Pedido ya esta en Producción !", vbCritical, "Acceso Denegado"
        Text1.Text = ""
        Text1.SetFocus
    End If
End Sub

Private Sub cmdModificar_Click()
    MyStatus = Text1.Text
    
    'valida el status del pedido
    Cierre (MyStatus)
    
    If MyStatus = "Permitir" Then
        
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
            
            ElseIf dt1 = "" Then
                MsgBox "Proporcione la fecha de Toma de Tallas", vbInformation + vbOKOnly
                dt1.SetFocus
                Exit Sub
            
            ElseIf dt2 = "" Then
                MsgBox "Proporcione la fecha de Anticipo", vbInformation + vbOKOnly
                dt2.SetFocus
                Exit Sub
            
            ElseIf Check4.Value = 0 And Check5.Value = 0 And Check6.Value = 0 Then
                MsgBox "Seleccione algún precio a usar", vbInformation, "Uniformes Altima"
                Check4.SetFocus
                Exit Sub
                
             ElseIf Grid2.TextMatrix(1, 1) = "" Or Grid2.TextMatrix(1, 2) = "" Or Grid2.TextMatrix(1, 3) = "" Then
                MsgBox "La tabla de Pedidos debe tener al menos un registro para guardar. Llena los campos de la fila 1 o si lo prefieres Cancela la captura del pedido", vbInformation + vbOKOnly
                Exit Sub
            
            Else
                If Text8.Visible = True Then
                    If Text8.Text = "" Then
                        Grid2.TextMatrix(Grid2.Row, Grid2.Col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.Row, Grid2.Col) = Text8.Text
                    End If
                
                ElseIf Combo4.Visible = True Then
                    If Combo4.Text = "" Then
                        Grid2.TextMatrix(Grid2.Row, Grid2.Col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.Row, Grid2.Col) = Combo4.Text
                    End If
                
                ElseIf Combo5.Visible = True Then
                    If Combo5.Text = "" Then
                        Grid2.TextMatrix(Grid2.Row, Grid2.Col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.Row, Grid2.Col) = Combo5.Text
                    End If
                
                ElseIf Text5.Visible = True Then
                    If Text5.Text = "" Then
                        Grid2.TextMatrix(Grid2.Row, Grid2.Col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.Row, Grid2.Col) = Text5.Text
                    End If
                
                ElseIf Text10.Visible = True Then
                    If Text10.Text = "" Then
                        Grid2.TextMatrix(Grid2.Row, Grid2.Col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.Row, Grid2.Col) = Text10.Text
                    End If
                End If
                
                'Entrar al procedimiento
                OcultarControles
                
                If Check6.Value = 0 Then
                    If Check1.Value = 0 And Check2.Value = 0 Then
                        MsgBox "Seleccione algún tipo de precio", vbInformation, "Uniformes Altima"
                        Check1.SetFocus
                        Exit Sub
                    End If
                End If
                
                If Text3.Text = "" Then
                    Combo1_Click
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
                
                If CheckAdicIVA.Value = 1 Then
                    Label74 = 1
                ElseIf CheckAdicIVA.Value = 0 Then
                    Label74 = 0
                End If
                
                If Check6.Value = 1 Then
                    Label47 = 0
                    Label48 = 0
                    Label49 = 1
                    Label44 = "S/Anticipo"
                    Label38 = 0
                    Label39 = 0
                    
                Else
                    If Check1.Value = 1 Then
                        Label38 = 1
                        Label39 = 0
                    ElseIf Check2.Value = 1 Then
                        Label38 = 0
                        Label39 = 1
                    End If
                    
                    If Check3.Value = 1 Then
                        Label44 = dt2
                    ElseIf Check3.Value = 0 Then
                        Label44 = "S/Anticipo"
                    End If
                    
                    If Check4.Value = 1 Then
                        Label47 = 1
                        Label48 = 0
                        Label49 = 0
                    ElseIf Check5.Value = 1 Then
                        Label47 = 0
                        Label48 = 1
                        Label49 = 0
                    End If
                End If
                
                Dim i As Integer
                
                'Procedimiento para que la fila del & _
                grid2 este llenada correctamente
                For i = 1 To Grid2.Rows - 1
                    If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                        If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 2) = "" Or Grid2.TextMatrix(i, 3) = "" Then
                            If MsgBox("La Fila " & i & " no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                                Exit Sub
                            Else
                                Eliminafilas (i)
                                Grid2.Row = Grid2.Rows - 1
                                Grid2.Col = 1
                                Grid2.Col = Grid2.Col
                                Grid2.Row = Grid2.Row
                                Grid2.RowSel = Grid2.Row
                                Grid2.ColSel = Grid2.Col
                                MsgBox "Se ha eliminado la fila deseada, si deseas eliminar mas filas solo seleccionalas y oprime la tecla suprimir, despues vuelve a guardar los datos", vbInformation
                                Exit Sub
                            End If
                        End If
                    End If
                Next i
                
                
                ExportarExcel
                
                'En otro caso si el botón de Modificar esta editable
                Actualiza = "Update TPedidos" & _
                            " SET NumCliente= " & Text3.Text & "" & _
                            ", NoPedidoEsp= '" & Text2.Text & "'" & _
                            ", NumSastre= " & Text4.Text & "" & _
                            ", FechaTomaTalla= '" & dt1 & "'" & _
                            ", FechaAnticipo= '" & Label44 & "'" & _
                            ", FechaEntrega= '" & dt3 & "'" & _
                            ", DiasEntrega= " & Text6.Text & "" & _
                            ", ObservacionesPed= '" & Text7.Text & "'" & _
                            ", Locales= " & Label38 & "" & _
                            ", Foraneos= " & Label39 & "" & _
                            ", PNuevos= " & Label47 & "" & _
                            ", PAnteriores= " & Label48 & "" & _
                            ", SinCosto= " & Label49 & "" & _
                            ", AdicionalesIVA= " & Label74 & "" & _
                            " WHERE NoPedido = '" & Text1.Text & "'"
                        
                Error = False
                registro = 0
                Set mi_comando = Nothing
                'Comando que actualiza la Tela en la bd
                Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
                
                If Error = True Then
                    
                    Call MyError.MensajeError
                    
                    Exit Sub
                End If
                    
                'Entra al procedimiento
                llenaGrid4
            
                Grid4.Rows = Grid4.Rows
                
                'Aoarece la pantalla de proceso
                FProceso.Visible = True
                Set_Barra
                LbProceso.Caption = " Espere un momento mientra se modifica el pedido."
                LbCaso.Caption = "Modificando..."
                RegTot = Grid2.Rows - 1
                
                'Procedimiento que actualiza registros
                For i = 1 To Grid2.Rows - 1
                    
                    'Barra de Estado del porcentaje que se & _
                    va recorriendo de acuerdo al guardado
                    If i < Grid2.Rows Then
                        DibujaBarra (i / RegTot)
                    End If
                
                    If Grid4.Rows > i Then
                        If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                            If Grid2.TextMatrix(i, 1) <> "" And Grid2.TextMatrix(i, 2) <> "" And Grid2.TextMatrix(i, 3) <> "" Then
                                
                                If Grid2.TextMatrix(i, 4) = "" Then
                                    Grid2.TextMatrix(i, 4) = 0
                                End If
                                
                                If Grid2.TextMatrix(i, 5) = "" Then
                                    Grid2.TextMatrix(i, 5) = "."
                                End If
                                
                                ConsultaCriterio = "Select CveRuta, CvePrenda, TipoPrenda" & _
                                                    " FROM TPrendas" & _
                                                    " WHERE NoPrenda='" & Grid2.TextMatrix(i, 2) & "'"
                                           
                                Error = False
                                Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
                                                           
                                If Error = True Then
                                
                                    Call MyError.MensajeError
                                    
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
                                
                                mi_recordset.Close
                                Set mi_recordset = Nothing
                                
                                'Se busca la linea de la tela seleccionada
                                ConsultaCriterio = "Select Lintela" & _
                                        " FROM TTelas" & _
                                        " WHERE CveTela='" & Grid2.TextMatrix(i, 3) & "'"
                                           
                                Error = False
                                Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
                                
                                If Error = True Then
                    
                                    Call MyError.MensajeError
                                    
                                    Exit Sub
                                End If
                                
                                Set Label69.DataSource = mi_recordset
                                Label69.DataField = "LinTela"
                                                                                             
                                mi_recordset.Close
                                Set mi_recordset = Nothing
                                
                                'Saca la linea de la tela
                                Dim tela As String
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
                                
                                'Empieza a actualizar dependiendo del tipo de precios
                                If Label49 = 1 Then
                                    
                                    Actualiza = "UPDATE TPedXMod" & _
                                                " SET Coord= " & Grid2.TextMatrix(i, 1) & "" & _
                                                ", Modelo= '" & Grid2.TextMatrix(i, 2) & "'" & _
                                                ", CveTela= '" & Grid2.TextMatrix(i, 3) & "'" & _
                                                ", CostoAdicional=0" & _
                                                ", Observaciones= '" & Grid2.TextMatrix(i, 5) & "'" & _
                                                ", PrecioUnitario=0" & _
                                                ", CveRuta= " & Label73 & "" & _
                                                " WHERE NoPedido = '" & Text1.Text & "'" & _
                                                " AND Consec= " & i & ""
            
                                    Error = False
                                    registro = 0
                                    Set mi_comando = Nothing
                                    'Comando que actualiza la Tela en la bd
                                    Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
                                    
                                    If Error = True Then
                    
                                        Call MyError.MensajeError
                                        
                                        Exit Sub
                                    End If
                                    
                                Else
                                    'Consulta que trae los diferentes precios, la & _
                                    linea de la tela y el costo adicional de cada consecutivo
                                    ConsultaCriterio = "SELECT PolLoc, OtraLoc" & _
                                                        ", PolFor, OtraFor" & _
                                                        ", PolLocN, OtraLocN" & _
                                                        ", PolForN, OtraForN" & _
                                                        " FROM TPrendas" & _
                                                        " Where NoPrenda = '" & Grid2.TextMatrix(i, 2) & "'"
                                               
                                    Error = False
                                    Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
                                    
                                    If Error = True Then
                    
                                        Call MyError.MensajeError
                                        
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
                        
                                    mi_recordset.Close
                                    Set mi_recordset = Nothing
                                    
                                    'Si label38 es igual a 1 son precios locales
                                    If Label38 = 1 Then
                                        'Si label47 es igual a 1 son Precios Locales Nuevos
                                        If Label47 = 1 Then
                                            ctela = Mid(Label69, 3, 1)
                                            If ctela = "P" Then
                                                cantidad = Label65
                                                cantidadAdic = Grid2.TextMatrix(i, 4)
                                                Label70 = cantidad + cantidadAdic
                                            Else
                                                cantidad = Label66
                                                cantidadAdic = Grid2.TextMatrix(i, 4)
                                                Label70 = cantidad + cantidadAdic
                                            End If
                                            
                                        'Si label48 es igual a 1 son Precios Locales Anteriores
                                        ElseIf Label48 = 1 Then
                                            ctela = Mid(Label69, 3, 1)
                                            If ctela = "P" Then
                                                cantidad = Label61
                                                cantidadAdic = Grid2.TextMatrix(i, 4)
                                                Label70 = cantidad + cantidadAdic
                                            Else
                                                cantidad = Label62
                                                cantidadAdic = Grid2.TextMatrix(i, 4)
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
                                                cantidadAdic = Grid2.TextMatrix(i, 4)
                                                Label70 = cantidad + cantidadAdic
                                            Else
                                                cantidad = Label68
                                                cantidadAdic = Grid2.TextMatrix(i, 4)
                                                Label70 = cantidad + cantidadAdic
                                            End If
                                            
                                        'Si label148 es igual a 1 son Precios Foraneos Anteriores
                                        ElseIf Label48 = 1 Then
                                            ctela = Mid(Label69, 3, 1)
                                            If ctela = "P" Then
                                                cantidad = Label63
                                                cantidadAdic = Grid2.TextMatrix(i, 4)
                                                Label70 = cantidad + cantidadAdic
                                            Else
                                                cantidad = Label64
                                                cantidadAdic = Grid2.TextMatrix(i, 4)
                                                Label70 = cantidad + cantidadAdic
                                            End If
                                        End If
                                    End If
                                    
                                    Actualiza = "UPDATE TPedXMod" & _
                                                " SET Coord= " & Grid2.TextMatrix(i, 1) & "" & _
                                                ", Modelo= '" & Grid2.TextMatrix(i, 2) & "'" & _
                                                ", CveTela= '" & Grid2.TextMatrix(i, 3) & "'" & _
                                                ", CostoAdicional=" & Grid2.TextMatrix(i, 4) & "" & _
                                                ", Observaciones= '" & Grid2.TextMatrix(i, 5) & "'" & _
                                                ", PrecioUnitario=" & Label70 & "" & _
                                                ", CveRuta=" & Label73 & "" & _
                                                ", CvePrenda= " & CvePrendaProd & "" & _
                                                " WHERE NoPedido = '" & Text1.Text & "'" & _
                                                " AND Consec= " & i & ""
            
                                    Error = False
                                    registro = 0
                                    Set mi_comando = Nothing
                                    'Comando que actualiza la Tela en la bd
                                    Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
                                    
                                    If Error = True Then
                    
                                        Call MyError.MensajeError
                                        
                                        Exit Sub
                                    End If
                                    
                                End If
                            End If
                        End If
                    Else
                        'Comando que inserta registros
                        If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                            If Grid2.TextMatrix(i, 1) <> "" And Grid2.TextMatrix(i, 2) <> "" And Grid2.TextMatrix(i, 3) <> "" Then
                                
                                If Grid2.TextMatrix(i, 4) = "" Then
                                    Grid2.TextMatrix(i, 4) = 0
                                End If
                                
                                If Grid2.TextMatrix(i, 5) = "" Then
                                    Grid2.TextMatrix(i, 5) = "."
                                End If
                                
                                'Se busca la clave de ruta de la prenda
                                ConsultaCriterio = "Select CveRuta, CvePrenda, TipoPrenda" & _
                                                    " FROM TPrendas" & _
                                                    " WHERE NoPrenda='" & Grid2.TextMatrix(i, 2) & "'"
                                           
                                Error = False
                                Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
                                
                                If Error = True Then
                    
                                    Call MyError.MensajeError
                                    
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
                                
                                mi_recordset.Close
                                Set mi_recordset = Nothing
                                
                                'Se busca la linea de la tela seleccionada
                                ConsultaCriterio = "Select Lintela" & _
                                                    " FROM TTelas" & _
                                                    " WHERE CveTela='" & Grid2.TextMatrix(i, 3) & "'"
                                           
                                Error = False
                                Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
                                
                                If Error = True Then
                    
                                    Call MyError.MensajeError
                                    
                                    Exit Sub
                                End If
                                
                                Set Label69.DataSource = mi_recordset
                                Label69.DataField = "LinTela"
                                                                                             
                                mi_recordset.Close
                                Set mi_recordset = Nothing
                                                                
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
                                
                                    Inserta = "INSERT INTO TPedXMod(NoPedido" & _
                                                ", Consec, Coord, Modelo, CveTela" & _
                                                ", CostoAdicional, Observaciones, PrecioUnitario, CveRuta, CvePrenda)" & _
                                                " VALUES ('" & Text1.Text & "'" & _
                                                "," & i & "" & _
                                                "," & Grid2.TextMatrix(i, 1) & "" & _
                                                ",'" & Grid2.TextMatrix(i, 2) & "'" & _
                                                ",'" & Grid2.TextMatrix(i, 3) & "'" & _
                                                ",0,'" & Grid2.TextMatrix(i, 5) & "',0," & Label73 & "," & CvePrendaProd & ")"
                
                                    Error = False
                                    registro = 0
                                    Set mi_comando = Nothing
                                    'Comando que inserta la nueva Tela en la bd
                                    Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
                                    
                                    If Error = True Then
                    
                                        Call MyError.MensajeError
                                        
                                        Exit Sub
                                    End If
                                    
                                Else
                                    'Consulta que trae los diferentes precios, la & _
                                    linea de la tela y el costo adicional de cada consecutivo
                                     ConsultaCriterio = "SELECT PolLoc, OtraLoc" & _
                                                        ", PolFor, OtraFor" & _
                                                        ", PolLocN, OtraLocN" & _
                                                        ", PolForN, OtraForN" & _
                                                        " FROM TPrendas" & _
                                                        " Where NoPrenda = '" & Grid2.TextMatrix(i, 2) & "'"
                                               
                                    Error = False
                                    Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
                                    
                                    If Error = True Then
                    
                                        Call MyError.MensajeError
                                        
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
                        
                                    mi_recordset.Close
                                    Set mi_recordset = Nothing
                                                
                                    'Si label38 es igual a 1 son precios locales
                                    If Label38 = 1 Then
                                        'Si label47 es igual a 1 son Precios Locales Nuevos
                                        If Label47 = 1 Then
                                            ctela = Mid(Label69, 3, 1)
                                            If ctela = "P" Then
                                                cantidad = Label65
                                                cantidadAdic = Grid2.TextMatrix(i, 4)
                                                Label70 = cantidad + cantidadAdic
                                            Else
                                                cantidad = Label66
                                                cantidadAdic = Grid2.TextMatrix(i, 4)
                                                Label70 = cantidad + cantidadAdic
                                            End If
                                            
                                        'Si label48 es igual a 1 son Precios Locales Anteriores
                                        ElseIf Label48 = 1 Then
                                            ctela = Mid(Label69, 3, 1)
                                            If ctela = "P" Then
                                                cantidad = Label61
                                                cantidadAdic = Grid2.TextMatrix(i, 4)
                                                Label70 = cantidad + cantidadAdic
                                            Else
                                                cantidad = Label62
                                                cantidadAdic = Grid2.TextMatrix(i, 4)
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
                                                cantidadAdic = Grid2.TextMatrix(i, 4)
                                                Label70 = cantidad + cantidadAdic
                                            Else
                                                cantidad = Label68
                                                cantidadAdic = Grid2.TextMatrix(i, 4)
                                                Label70 = cantidad + cantidadAdic
                                            End If
                                            
                                        'Si label148 es igual a 1 son Precios Foraneos Anteriores
                                        ElseIf Label48 = 1 Then
                                            ctela = Mid(Label69, 3, 1)
                                            If ctela = "P" Then
                                                cantidad = Label63
                                                cantidadAdic = Grid2.TextMatrix(i, 4)
                                                Label70 = cantidad + cantidadAdic
                                            Else
                                                cantidad = Label64
                                                cantidadAdic = Grid2.TextMatrix(i, 4)
                                                Label70 = cantidad + cantidadAdic
                                            End If
                                        End If
                                    End If
                                    
                                    Inserta = "INSERT INTO TPedXMod(NoPedido" & _
                                                ", Consec, Coord, Modelo, CveTela" & _
                                                ", CostoAdicional, Observaciones, PrecioUnitario, CveRuta, CvePrenda)" & _
                                                " VALUES ('" & Text1.Text & "'" & _
                                                "," & i & "" & _
                                                "," & Grid2.TextMatrix(i, 1) & "" & _
                                                ",'" & Grid2.TextMatrix(i, 2) & "'" & _
                                                ",'" & Grid2.TextMatrix(i, 3) & "'" & _
                                                "," & Grid2.TextMatrix(i, 4) & "" & _
                                                ",'" & Grid2.TextMatrix(i, 5) & "'" & _
                                                "," & Label70 & "," & Label73 & "," & CvePrendaProd & ")"
                
                                    Error = False
                                    registro = 0
                                    Set mi_comando = Nothing
                                    'Comando que inserta la nueva Tela en la bd
                                    Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
                                    
                                    If Error = True Then
                    
                                        Call MyError.MensajeError
                                        
                                        Exit Sub
                                    End If
                                    
                                End If
                            End If
                        End If
                    End If
                Next i
                
                'Oculta la pantalla de proceso
                FProceso.Visible = False
                
                'Consulta para saber si ya se habian & _
                calculado Totales del pedido
                ConsultaCriterio = "SELECT NoPedido FROM TPedidosFac WHERE NoPedido = '" & Text1 & "'"
                       
                Error = False
                Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
                
                Set Label41.DataSource = mi_recordset
                Label41.DataField = "NoPedido"
                
                mi_recordset.Close
                Set mi_recordset = Nothing
                
                'Si ya habia Totales Calculados los borra
                If Label41 <> "" Then
                    
                    If MsgBox("¿ Deseas recalcular los montos Totales de tu pedido ?", vbQuestion + vbYesNo, "Uniformes Altima") = vbYes Then
                            
                        Elimina = "DELETE FROM TPedidosFac WHERE NoPedido = '" & Text1 & "'"
                        
                        Error = False
                        registro = 0
                        Set mi_comando = Nothing
                        'Comando que inserta la nueva Tela en la bd
                        Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                        
                        MsgBox "Vuelve a ejecutar el proceso de Totales X R. Social.", vbInformation, "Uniformes Altima"
                                    
                    Else
                        MsgBox "Importante:" & vbCrLf & vbCrLf & _
                               "               El total de tu Pedido X R. Social" & vbCrLf & _
                               "               no se ha modificado con los cambios" & vbCrLf & _
                               "               realizados en el No. de prendas y/o" & vbCrLf & _
                               "               modelos.", vbExclamation, "Uniformes Altima"
                    End If
                    
                End If
            
                If registro > 0 Then
                    Grid4.Clear
                    MsgBox "El registro ha sido modificado", vbInformation + vbOKOnly
                    cmdBuscar.Caption = "&Buscar"
                    cmdBuscar.Picture = Picture2.Picture
                    cmdBuscar.ToolTipText = "Buscar un Registro"
                    Text1 = ""
                    LimpiaControles
                    LlenaCombo1
                    Llenacombo2
                    llenamodelos
                    llenatelas
                    Check1.Value = 0
                    Check2.Value = 0
                    Check3.Value = 0
                    Check4.Value = 0
                    Check5.Value = 0
                    Check6.Value = 0
                    CheckAdicIVA.Value = 0
                    OcultarControles
                    Grid2.Clear
                    Grid2.Enabled = False
                    Grid2.Visible = False
                    InhabilitaControles
                    BotonesInicial
                    Text1.SetFocus
                    
                End If
            End If
        End If
    Else
        'El pedido o expediente ya esta cerrado
        MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & _
        "          ¡ El Pedido ya esta en Producción !", vbCritical, "Acceso Denegado"
        Text1.Text = ""
        Text1.SetFocus
    End If
End Sub

Public Sub llenaGrid4()
    Dim i As Integer
    
    ConsultaCriterio = "SELECT Consec, Coord, Modelo" & _
                        ", CveTela, CostoAdicional, Observaciones, CveRuta" & _
                        " FROM TPedXMod" & _
                        " WHERE NoPedido='" & Text1.Text & "'" & _
                        " Order by Consec"
               
    Error = False
    Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)

    Set Label4.DataSource = mi_recordset
    Label4.DataField = "Coord"
    Label4 = Label4
    Set Label14.DataSource = mi_recordset
    Label14.DataField = "Modelo"
    Label14 = Label14
    Set Label20.DataSource = mi_recordset
    Label20.DataField = "CveTela"
    Label20 = Label20
    Set Label33.DataSource = mi_recordset
    Label33.DataField = "CostoAdicional"
    Label33 = Label33
    Set Label22.DataSource = mi_recordset
    Label22.DataField = "Observaciones"
    Label22 = Label22
    Set Label72.DataSource = mi_recordset
    Label72.DataField = "CveRuta"
    Label72 = Label72

    Grid4.Rows = mi_recordset.RecordCount + 1

    i = 1
        While Not mi_recordset.EOF
            Grid4.TextMatrix(i, 1) = Label4  'Coordinado
            Grid4.TextMatrix(i, 2) = Label14  'Modelo
            Grid4.TextMatrix(i, 3) = Label20  'Clave Tela
            Grid4.TextMatrix(i, 4) = Label33  'Costo Adicional
            Grid4.TextMatrix(i, 5) = Label22  'Observaciones
            Grid4.TextMatrix(i, 6) = Label72  'CveRuta
            mi_recordset.MoveNext
            i = i + 1
        Wend
    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

Public Sub Eliminafilas(ByVal i As Integer)
Dim m As Integer
    'Elimina el registro de la tabla TPedXMod
    Elimina = "DELETE FROM TPedXMod WHERE NoPedido = '" & Text1 & "' AND Consec= " & Grid2.TextMatrix(i, 0) & ""
    
    Error = False
    registro = 0
    Set mi_comando = Nothing
    'Comando que inserta la nueva Tela en la bd
    Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
    
    
    'Elimina el registro de la tabla TPersonalXCan
    Elimina = "DELETE FROM TPersonalXCan WHERE NoPedido = '" & Text1 & "' AND Consec= " & Grid2.TextMatrix(i, 0) & ""
    
    Error = False
    registro = 0
    Set mi_comando = Nothing
    'Comando que inserta la nueva Tela en la bd
    Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
    
      
    'Se borra el registro del grid2
    Grid2.RemoveItem Grid2.TextMatrix(i, 0)
    
    'Consulta para actualizar los consecutivos de TPedXMod
    ConsultaCriterio = "SELECT Consec FROM TPedXMod WHERE NoPedido = '" & Text1 & "' ORDER BY COnsec"
               
    Error = False
    Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
    
    Set Label34.DataSource = mi_recordset
    Label34.DataField = "Consec"
        
    m = 1
    
    While Not mi_recordset.EOF
        
        'Actualiza de nuevo los datos de la Tabla TPedXMod
        Actualiza = "Update TPedXMod SET Consec= " & m & " WHERE NoPedido = '" & Text1.Text & "' AND Consec=" & Label34 & ""
            
        Error = False
        registro = 0
        Set mi_comando = Nothing
        'Comando que actualiza
        Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
    
        'Actualiza de nuevo los datos de la Tabla TPersonalXCan
        Actualiza = "Update TPersonalXCan SET Consec= " & m & " WHERE NoPedido = '" & Text1.Text & "' AND Consec=" & Label34 & ""
            
        Error = False
        registro = 0
        Set mi_comando = Nothing
        'Comando que actualiza la Tela en la bd
        Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
        
        m = m + 1
        mi_recordset.MoveNext
    Wend
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    'Actualizamos el grid2
    ' Mostrar los números en las filas
    For m = 1 To Grid2.Rows - 1
        If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
            Grid2.TextMatrix(m, 0) = m
        End If
    Next
    
    'Consulta para saber si ya se calcularon totales en & _
    el pedido
    ConsultaCriterio = "SELECT NoPedido FROM TPedidosFac WHERE NoPedido = '" & Text1 & "'"
               
    Error = False
    Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
    
    Set Label41.DataSource = mi_recordset
    Label41.DataField = "NoPedido"
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    'Si ya se calcularon totales, entonces los borra
    If Label41 <> "" Then
        
        Elimina = "DELETE FROM TPedidosFac WHERE NoPedido = '" & Text1 & "'"
        
        Error = False
        registro = 0
        Set mi_comando = Nothing
        'Comando que inserta la nueva Tela en la bd
        Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)

    End If
End Sub

Private Sub cmdEliminar_Click()
    MyStatus = Text1.Text
    
    'valida el status del pedido
    Cierre (MyStatus)
    
    If MyStatus = "Permitir" Then
        
        If Text1.Text = "" Or cmdAgregar.Enabled = True Then
        MsgBox "Verifique que exista el No. de Pedido y que contenga datos", vbExclamation, "Aviso"
        Else
            'Clave de Acceso para poder eliminar un registro
            NoPedido = Text1.Text
            If MsgBox("¿Esta seguro que desea eliminar el registro?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                    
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
                    
                    'Aoarece la pantalla de proceso
                    FProceso.Visible = True
                    Set_Barra
                    LbProceso.Caption = " Espere un momento mientra se elimina el pedido."
                    LbCaso.Caption = "Eliminando..."
                    
                    DibujaBarra (1 / 5)
                
                    'Elimina primero los registros de la tabla  TPersonalXCan
                    Elimina = "DELETE FROM TPersonalXCan WHERE NoPedido = '" & Text1 & "'"
                    
                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    'Comando que inserta la nueva Tela en la bd
                    Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                    
                    DibujaBarra (2 / 5)
                    
                    'Elimina los registros de TPersonal
                    Elimina = "DELETE FROM TPersonal WHERE NoPedido = '" & Text1 & "'"
                    
                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    'Comando que inserta la nueva Tela en la bd
                    Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                    
                    DibujaBarra (3 / 5)
                    
                    'Elimina los datos de TPedidosFac
                    Elimina = "DELETE FROM TPedidosFac WHERE NoPedido = '" & Text1 & "'"
                    
                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    'Comando que inserta la nueva Tela en la bd
                    Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                    
                    DibujaBarra (4 / 5)
                    
                    'Elimina los datos de TPedXMod
                    Elimina = "DELETE FROM TPedXMod WHERE NoPedido = '" & Text1 & "'"
                    
                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    'Comando que inserta la nueva Tela en la bd
                    Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                    
                    DibujaBarra (5 / 5)
                    
                    'Por ultimo elimina los datos de TPedidos
                    Elimina = "DELETE FROM TPedidos WHERE NoPedido = '" & Text1 & "'"
                    
                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    'Comando que inserta la nueva Tela en la bd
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
                    llenamodelos
                    llenatelas
                    OcultarControles
                    Check1.Value = 0
                    Check2.Value = 0
                    Check3.Value = 0
                    Check4.Value = 0
                    Check5.Value = 0
                    Check6.Value = 0
                    CheckAdicIVA.Value = 0
                    Grid2.Clear
                    Grid2.Enabled = False
                    Grid2.Visible = False
                    InhabilitaControles
                    LimpiaControles
                    BotonesInicial
                    Text1.SetFocus
                    
                End If
            End If
        End If
    Else
        'El Expediente ya esta cerrado
        MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & _
        "          ¡ El Pedido ya esta en Producción !", vbCritical, "Acceso Denegado"
        Text1.Text = ""
        Text1.SetFocus
    End If
End Sub

Public Sub CalculaFechaAnticipo()
'Este procedimiento nos va a servir para calcular los dias & _
de una fecha especifica a otra, en este caso vamos a calcular & _
la fecha de Anticipo.

    Dim enero1 As Date
    Dim febrero5 As Date
    Dim marzo21 As Date
    Dim mayo1 As Date
    Dim septiembre16 As Date
    Dim noviembre1 As Date
    Dim diciembre25 As Date
    Dim DiaMes As String
    
    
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
        dt3.ToolTipText = "La Fecha de Entrega es el: " & _
        Format(FechaEntrega, "dddd, d mmmm yyyy")
        
    'Si la fecha cae en Domingo, la fecha se recorre 1 dia mas
    ElseIf Format$(NuevaFecha, "dddd") = "Domingo" Then
        dias = dias + 1
        NuevaFecha = DateAdd("D", dias, dt2)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & _
        Format(FechaEntrega, "dddd, d mmmm yyyy")
    Else
        'La Fecha No cae en dia Festivo, ni en sabado o domingo
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & _
        Format(FechaEntrega, "dddd, d mmmm yyyy")
    End If

End Sub

Public Sub CalculaFechaTomaTalla()
'Este procedimiento nos va a servir para calcular los dias & _
de una fecha especifica a otra, en este caso calculamos la fecha de Anticipo.
    Dim enero1 As Date
    Dim febrero5 As Date
    Dim marzo21 As Date
    Dim mayo1 As Date
    Dim septiembre16 As Date
    Dim noviembre1 As Date
    Dim diciembre25 As Date
    Dim DiaMes As String
        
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
        dt3.ToolTipText = "La Fecha de Entrega es el: " & _
        Format(FechaEntrega, "dddd, d mmmm yyyy")
    
    'Si la fecha cae en Domingo, la fecha se recorre 1 dia mas
    ElseIf Format$(NuevaFecha, "dddd") = "Domingo" Then
        dias = dias + 1
        NuevaFecha = DateAdd("D", dias, dt1)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & _
        Format(FechaEntrega, "dddd, d mmmm yyyy")
    Else
        'La Fecha No cae en dia Festivo, ni en sabado o domingo
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & _
        Format(FechaEntrega, "dddd, d mmmm yyyy")
    End If

End Sub

Public Sub ExportarExcel()
    Dim xlsApp As Object
    Dim xlsWkBook As Object
    Dim xlsWkHoja As Object
    Dim iFila As Integer, IColumna As Integer
    
    'Creamos el objeto de instancia de Excel y sus propiedades
    Set xlsApp = CreateObject("Excel.Application")
    Set xlsWkBook = xlsApp.Workbooks.Add
    Set xlsWkHoja = xlsWkBook.Worksheets(1)

'    'Desplgamos y abrimos el doc. de excel y los controles
'    xlsApp.Visible = True
'    xlsApp.UserControl = True
    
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
    'RegTot = Grid2.Rows - 1
    
    'Vamos leyendo el gris y lo vamos insertando en la hoja de excel
    For iFila = 0 To Grid2.Rows - 2
            
        'Barra de Estado del porcentaje que se & _
        va recorriendo de acuerdo al guardado
        If iFila < Grid2.Rows Then
            DibujaBarra (iFila / Grid2.Rows)
        End If
        
        For IColumna = 0 To Grid2.Cols - 1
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
    'xlsApp.UserControl = True
    
    ' limpiamos las referencias de Excel
    Set xlsWkBook = Nothing
    Set xlsWkHoja = Nothing
    Set xlsApp = Nothing
    
    'Se oculta la pantalla de status
    FProceso.Visible = False
    
    'MsgBox "El proceso ha sido efectuado satisfactoriamente" & vbCrLf & vbCrLf & _
    "        Verifique su documento exportado", vbInformation + vbOKOnly, "Uniformes Altima"

End Sub

Private Sub Combo1_Click()
'Procedimiento para ver que el cliente que se selecciono & _
sea correcto
    ConsultaCriterio = "SELECT NumCliente" & _
                        " FROM TClientes" & _
                        " WHERE NomCliente= '" & Combo1.Text & "';"
               
    Error = False
    Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
    
    If mi_recordset.BOF = True Then
        MsgBox "El cliente que selecciono no existe, selecciona uno del combo", vbCritical, "Error de selección"
        mi_recordset.Close
        Set mi_recordset = Nothing
        Text3.Text = ""
        Combo1.SetFocus
    Else
        Text3 = mi_recordset("NumCliente").Value
        mi_recordset.Close
        Set mi_recordset = Nothing
    End If
    
End Sub

Private Sub combo1_Validate(KeepFocus As Boolean)
'Procedimiento que valida la seleccion del combo
    If Combo1.Locked = False Then
    
        ConsultaCriterio = "SELECT NumCliente" & _
                            " FROM TClientes" & _
                            " WHERE NomCliente= '" & Combo1.Text & "';"
                   
        Error = False
        Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
        
        If mi_recordset.BOF = True Then
            MsgBox "El cliente que selecciono no existe, selecciona uno del combo", vbCritical, "Error de selección"
            mi_recordset.Close
            Set mi_recordset = Nothing
            KeepFocus = True
        Else
            Text3 = mi_recordset("NumCliente").Value
            mi_recordset.Close
            Set mi_recordset = Nothing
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
    Dim i As Long, j As Long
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
            j = Len(strTotal) - Len(strPartial)
            '
            If j <> 0 Then
                'Append unmatched characters to string
                m_bEditFromCode = True
                .SelText = Right$(strTotal, j)
                'Select unmatched characters
                .SelStart = Len(strPartial)
                .SelLength = j
            Else
            End If
        End If
    End With
End Sub

Public Sub LlenaCombo1()
'Procedimiento que llena el combo con los clientes de la bd
    Combo1.Clear
    
    'Crear Recordset
    ConsultaCriterio = "SELECT NomCliente" & _
        " FROM TClientes ORDER BY NomCliente;"
               
    Error = False
    Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
    
    While Not mi_recordset.EOF
        Me.Combo1.AddItem mi_recordset("NomCliente").Value
        mi_recordset.MoveNext
    Wend
    
    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing
        
End Sub

Public Sub llenamodelos()

    'Llenar combo con los Modelos de la bd
    Combo4.Clear
    
    'Crear Recordset
    ConsultaCriterio = "SELECT NoPrenda" & _
                        " FROM TPrendas" & _
                        " WHERE FechaBaja = '0'" & _
                        " Order By NoPrenda;"
               
    Error = False
    Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
    
    While Not mi_recordset.EOF
        Me.Combo4.AddItem mi_recordset("NoPrenda").Value
        mi_recordset.MoveNext
    Wend
    
    mi_recordset.Close   'Cerrar Recordset
    Set mi_recordset = Nothing

End Sub

Public Sub llenatelas()

    'Llenar combo con los Modelos de la bd
    Combo5.Clear
    
    'Crear Recordset
    ConsultaCriterio = "SELECT CveTela FROM TTelas"
               
    Error = False
    Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
        
    While Not mi_recordset.EOF
        Me.Combo5.AddItem mi_recordset("CveTela").Value
        mi_recordset.MoveNext
    Wend
    
    mi_recordset.Close   'Cerrar Recordset
    Set mi_recordset = Nothing

End Sub

Private Sub Combo2_Click()
'Procedimiento que sirve para buscar el cliente que se selecciono
    ConsultaCriterio = "SELECT NumSastre FROM TSastres WHERE NomSastre= '" & Combo2.Text & "'"
               
    Error = False
    Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
    
    If mi_recordset.BOF = True Then
        MsgBox "El sastre que selecciono no existe, selecciona uno del combo", vbCritical, "Error de selección"
        mi_recordset.Close
        Set mi_recordset = Nothing
        Text4 = ""
        Combo2.SetFocus
    Else
        Text4 = mi_recordset("NumSastre").Value
        mi_recordset.Close
        Set mi_recordset = Nothing
    End If
    
End Sub

Private Sub Combo2_Validate(KeepFocus As Boolean)
    'Procedimiento que valida lo que se ha seleccionado del combo
    If Combo2.Locked = False Then
        
        ConsultaCriterio = "SELECT NumSastre FROM TSastres WHERE NomSastre= '" & Combo2.Text & "'"
                   
        Error = False
        Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
            
        If mi_recordset.BOF = True Then
            MsgBox "El sastre que ingreso no existe, selecciona uno del combo", vbCritical, "Error de selección"
            mi_recordset.Close
            Set mi_recordset = Nothing
            KeepFocus = True
        Else
            Text4 = mi_recordset("NumSastre").Value
            mi_recordset.Close
            Set mi_recordset = Nothing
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
    Dim i As Long, j As Long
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
            j = Len(strTotal) - Len(strPartial)
            '
            If j <> 0 Then
                'Append unmatched characters to string
                m_bEditFromCode = True
                .SelText = Right$(strTotal, j)
                'Select unmatched characters
                .SelStart = Len(strPartial)
                .SelLength = j
            Else
            End If
        End If
    End With
End Sub

Public Sub Llenacombo2()
'Llena el combo2 con los sastres dela bd
    Combo2.Clear
            
    'Crear Recordset
    ConsultaCriterio = "SELECT NomSastre FROM TSastres ORDER BY NomSastre"
               
    Error = False
    Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
        
    While Not mi_recordset.EOF
        Me.Combo2.AddItem mi_recordset("NomSastre").Value
        mi_recordset.MoveNext
    Wend
    
    mi_recordset.Close  'Cerrar Recordset
    Set mi_recordset = Nothing
    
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
            If Check3.Value = 1 Then
                CalculaFechaAnticipo
            ElseIf Check3.Value = 0 Then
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
Dim fecha As Date

If Check3.Value = 0 Then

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
    dt1.ToolTipText = "La Fecha de Toma de Tallas es el: " & _
    Format(dt1, "dddd, d mmmm yyyy")
    
ElseIf Check3.Value = 1 Then
    fecha = dt1
    FechaTomaTallaNormal fecha
    dt1.ToolTipText = "La Fecha de Toma de Tallas es el: " & _
    Format(dt1, "dddd, d mmmm yyyy")
End If

End Sub

Private Sub dt1_Validate(KeepFocus As Boolean)
Dim fecha As Date

If Check3.Value = 0 Then
    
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
    dt1.ToolTipText = "La Fecha de Toma de Tallas es el: " & _
    Format(dt1, "dddd, d mmmm yyyy")
    
ElseIf Check3.Value = 1 Then
    fecha = dt1
    FechaTomaTallaNormal fecha
    dt1.ToolTipText = "La Fecha de Toma de Tallas es el: " & _
    Format(dt1, "dddd, d mmmm yyyy")
End If

End Sub

Private Sub FechaTomaTallaNormal(ByVal fecha As Date)
Dim dias As Integer

Select Case Weekday(fecha)
        Case vbSunday '   1   Domingo
        Case vbMonday '   2   Lunes
        Case vbTuesday '  3   Martes
        Case vbWednesday  '4   Miércoles
        Case vbThursday ' 5   Jueves
        Case vbFriday '   6   Viernes
        Case vbSaturday ' 7   Sábado
    End Select
    
    If Format$(fecha, "dddd") = "Sábado" Then
        dias = dias + 2
        fecha = DateAdd("D", dias, dt1)
        dt1 = fecha
    
    ElseIf Format$(fecha, "dddd") = "Domingo" Then
        dias = dias + 1
        fecha = DateAdd("D", dias, dt1)
        dt1 = fecha
        
    Else
        fecha = Format$(fecha, "dd/mm/yyyy")
        dt1 = fecha
        
    End If

End Sub

Private Sub dt2_Change()

If Check3.Value = 1 Then
    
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
    dt2.ToolTipText = "La Fecha de Anticipo es el: " & _
    Format(dt2, "dddd, d mmmm yyyy")
End If

End Sub

Private Sub dt2_validate(KeepFocus As Boolean)

If Check3.Value = 1 Then
    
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
    dt2.ToolTipText = "La Fecha de Anticipo es el: " & _
    Format(dt2, "dddd, d mmmm yyyy")
End If

End Sub

Private Sub dt3_Change()

    If Check3.Value = 1 Then
        If dt3 < dt2 Then
            MsgBox " La fecha de Entrega NO puede ser menor a la fecha de Anticipo"
            CalculaFechaAnticipo
        Else
            Text6.Text = DateDiff("d", dt2, dt3)
            CalculaFechaEntregaA
        End If
    ElseIf Check3.Value = 0 Then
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

    If Check3.Value = 1 Then
        If dt3 < dt2 Then
            MsgBox " La fecha de Entrega NO puede ser menor a la fecha de Anticipo"
            CalculaFechaAnticipo
        Else
            Text6.Text = DateDiff("d", dt2, dt3)
            CalculaFechaEntregaA
        End If
    ElseIf Check3.Value = 0 Then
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
    Dim enero1 As Date
    Dim febrero5 As Date
    Dim marzo21 As Date
    Dim mayo1 As Date
    Dim septiembre16 As Date
    Dim noviembre1 As Date
    Dim diciembre25 As Date
    Dim DiaMes As String
        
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
        dt3.ToolTipText = "La Fecha de Entrega es el: " & _
        Format(FechaEntrega, "dddd, d mmmm yyyy")
    
    'Si la fecha cae en Domingo, la fecha se recorre 1 dia mas
    ElseIf Format$(NuevaFecha, "dddd") = "Domingo" Then
        dias = dias + 1
        NuevaFecha = DateAdd("D", dias, dt2)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & _
        Format(FechaEntrega, "dddd, d mmmm yyyy")
    Else
        'La Fecha No cae en dia Festivo, ni en sabado o domingo
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & _
        Format(FechaEntrega, "dddd, d mmmm yyyy")
    End If
End Sub

Public Sub CalculaFechaEntregaT()
'Este procedimiento nos va a servir para calcular los dias & _
de una fecha especifica a otra, este caso se va a calcular & _
la fecha de Entrega con respecto a la fecha de Toma de Tallas.
    Dim enero1 As Date
    Dim febrero5 As Date
    Dim marzo21 As Date
    Dim mayo1 As Date
    Dim septiembre16 As Date
    Dim noviembre1 As Date
    Dim diciembre25 As Date
    Dim DiaMes As String
        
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
        dt3.ToolTipText = "La Fecha de Entrega es el: " & _
        Format(FechaEntrega, "dddd, d mmmm yyyy")
    
    'Si la fecha cae en Domingo, la fecha se recorre 1 dia mas
    ElseIf Format$(NuevaFecha, "dddd") = "Domingo" Then
        dias = dias + 1
        NuevaFecha = DateAdd("D", dias, dt2)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & _
        Format(FechaEntrega, "dddd, d mmmm yyyy")
    Else
        'La Fecha No cae en dia Festivo, ni en sabado o domingo
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & _
        Format(FechaEntrega, "dddd, d mmmm yyyy")
    End If
End Sub

Private Sub Check1_Click()
    If Check1.Value = Checked Then
        Check2.Enabled = False
        Check2.Value = 0
    Else
        Check2.Enabled = True
    End If
End Sub

Private Sub Check2_Click()
     If Check2.Value = Checked Then
        Check1.Enabled = False
        Check1.Value = 0
    Else
        Check1.Enabled = True
    End If
End Sub

Private Sub Check3_Click()
    If Check3.Value = Checked Then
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
    If Check4.Value = Checked Then
        Check5.Enabled = False
        Check6.Enabled = False
        Check5.Value = 0
        Check6.Value = 0
    Else
        Check5.Enabled = True
        Check6.Enabled = True
    End If
End Sub

Private Sub Check5_Click()
     If Check5.Value = Checked Then
        Check4.Enabled = False
        Check6.Enabled = False
        Check4.Value = 0
        Check6.Value = 0
    Else
        Check4.Enabled = True
        Check6.Enabled = True
    End If
End Sub

Private Sub Check6_Click()
     If Check6.Value = Checked Then
        Check1.Value = 0
        Check2.Value = 0
        Check3.Value = 0
        Check4.Value = 0
        Check5.Value = 0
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
    'Cierra la conexion de la bd y la ventana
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


Public Sub Cierre(ByRef vsconecction As String)
    
    'Consulta para Saber Si el Expediente no esta & _
    ya cerrado por produccion
    ConsultaCriterio = "SELECT NoPedido, StatusCierre" & _
                        " FROM TCierrePed" & _
                        " WHERE NoPedido = '" & vsconecction & "'"
               
    Error = False
    Call usersesion.Consulta(ConsultaCriterio, mi_conexion, mi_recordset, Error)
    
    If mi_recordset.BOF Then
    
        vsconecction = "Permitir"
    
    ElseIf Not mi_recordset.EOF Then
        
        If mi_recordset("StatusCierre").Value = "Cerrado" Then
            vsconecction = "Denegado"
        ElseIf mi_recordset("StatusCierre").Value = "Abierto" Then
            vsconecction = "Permitir"
        Else
            vsconecction = "Permitir"
        End If
    
    
    End If
        
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    MyStatus = vsconecction

End Sub
