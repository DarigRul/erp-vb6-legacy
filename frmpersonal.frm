VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form PERSONAL 
   BackColor       =   &H00E0E0E0&
   Caption         =   "PERSONAL"
   ClientHeight    =   8250
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11880
   Icon            =   "frmpersonal.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   8250
   ScaleWidth      =   11880
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cerrar"
      Height          =   735
      Left            =   10920
      MouseIcon       =   "frmpersonal.frx":9F8A
      MousePointer    =   99  'Custom
      Picture         =   "frmpersonal.frx":A294
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Salir de la Ventana"
      Top             =   480
      Width           =   855
   End
   Begin VB.CommandButton cmdEliminar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Eliminar Lista"
      Height          =   735
      Left            =   9960
      MouseIcon       =   "frmpersonal.frx":A59E
      MousePointer    =   99  'Custom
      Picture         =   "frmpersonal.frx":A8A8
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Eliminar un Registro"
      Top             =   480
      Width           =   855
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   9000
      MouseIcon       =   "frmpersonal.frx":AD14
      MousePointer    =   99  'Custom
      Picture         =   "frmpersonal.frx":B01E
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Modificar el Registro"
      Top             =   480
      Width           =   855
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   7080
      MouseIcon       =   "frmpersonal.frx":B474
      MousePointer    =   99  'Custom
      Picture         =   "frmpersonal.frx":B77E
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Guardar un Registro"
      Top             =   480
      Width           =   855
   End
   Begin VB.CommandButton cmdBuscar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Buscar"
      Height          =   735
      Left            =   8040
      MouseIcon       =   "frmpersonal.frx":BC45
      MousePointer    =   99  'Custom
      Picture         =   "frmpersonal.frx":BF4F
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Buscar un Registro"
      Top             =   480
      Width           =   855
   End
   Begin VB.CommandButton cmdAgregar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Agregar"
      Height          =   735
      Left            =   6120
      MouseIcon       =   "frmpersonal.frx":C492
      MousePointer    =   99  'Custom
      Picture         =   "frmpersonal.frx":C79C
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Agregar un Registro"
      Top             =   480
      Width           =   855
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      ForeColor       =   &H80000006&
      Height          =   285
      Left            =   4320
      TabIndex        =   0
      Top             =   480
      Width           =   1455
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6495
      Left            =   120
      TabIndex        =   8
      Top             =   1440
      Width           =   11655
      _ExtentX        =   20558
      _ExtentY        =   11456
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      BackColor       =   -2147483631
      TabCaption(0)   =   "Captura de Personal"
      TabPicture(0)   =   "frmpersonal.frx":CC36
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Image1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Grid2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Grid4"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Text4"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Text3"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Combo1"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Text2"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Combo2"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "FProceso"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Frame1"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).ControlCount=   10
      Begin VB.Frame Frame1 
         BackColor       =   &H00E0D3C5&
         BorderStyle     =   0  'None
         Height          =   1215
         Left            =   8640
         TabIndex        =   21
         Top             =   5040
         Visible         =   0   'False
         Width           =   1815
         Begin VB.Label Label37 
            Caption         =   "Label37"
            Height          =   255
            Left            =   240
            TabIndex        =   53
            Top             =   2640
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label38 
            Caption         =   "Label38"
            Height          =   255
            Left            =   1200
            TabIndex        =   52
            Top             =   2640
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label5 
            Caption         =   "Label5"
            Height          =   255
            Left            =   120
            TabIndex        =   51
            Top             =   1200
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label6 
            Caption         =   "Label6"
            Height          =   255
            Left            =   120
            TabIndex        =   50
            Top             =   1440
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label7 
            Caption         =   "Label7"
            Height          =   255
            Left            =   120
            TabIndex        =   49
            Top             =   1680
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label8 
            Caption         =   "Label8"
            Height          =   255
            Left            =   120
            TabIndex        =   48
            Top             =   1920
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label9 
            Caption         =   "Label9"
            Height          =   255
            Left            =   1080
            TabIndex        =   47
            Top             =   960
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label4 
            Caption         =   "Label4"
            Height          =   255
            Left            =   120
            TabIndex        =   46
            Top             =   960
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label10 
            Caption         =   "Label10"
            Height          =   255
            Left            =   1080
            TabIndex        =   45
            Top             =   1200
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label11 
            Caption         =   "Label11"
            Height          =   255
            Left            =   1080
            TabIndex        =   44
            Top             =   1440
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label12 
            Caption         =   "Label12"
            Height          =   255
            Left            =   1080
            TabIndex        =   43
            Top             =   1680
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label13 
            Caption         =   "Label13"
            Height          =   255
            Left            =   1080
            TabIndex        =   42
            Top             =   1920
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label14 
            Caption         =   "Label14"
            Height          =   255
            Left            =   2040
            TabIndex        =   41
            Top             =   960
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label15 
            Caption         =   "Label15"
            Height          =   255
            Left            =   2040
            TabIndex        =   40
            Top             =   1200
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label16 
            Caption         =   "Label16"
            Height          =   255
            Left            =   2040
            TabIndex        =   39
            Top             =   1440
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label17 
            Caption         =   "Label17"
            Height          =   255
            Left            =   2040
            TabIndex        =   38
            Top             =   1680
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label18 
            Caption         =   "Label18"
            Height          =   255
            Left            =   2040
            TabIndex        =   37
            Top             =   1920
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label21 
            Caption         =   "Label21"
            Height          =   255
            Left            =   5160
            TabIndex        =   36
            Top             =   1920
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label22 
            Caption         =   "Label22"
            Height          =   255
            Left            =   5160
            TabIndex        =   35
            Top             =   1680
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label23 
            Caption         =   "Label23"
            Height          =   255
            Left            =   5160
            TabIndex        =   34
            Top             =   1440
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label24 
            Caption         =   "Label24"
            Height          =   255
            Left            =   5160
            TabIndex        =   33
            Top             =   1200
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label25 
            Caption         =   "Label25"
            Height          =   255
            Left            =   5160
            TabIndex        =   32
            Top             =   960
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label26 
            Caption         =   "Label26"
            Height          =   255
            Left            =   4200
            TabIndex        =   31
            Top             =   1920
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label27 
            Caption         =   "Label27"
            Height          =   255
            Left            =   4200
            TabIndex        =   30
            Top             =   1680
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label28 
            Caption         =   "Label28"
            Height          =   255
            Left            =   4200
            TabIndex        =   29
            Top             =   1440
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label29 
            Caption         =   "Label29"
            Height          =   255
            Left            =   4200
            TabIndex        =   28
            Top             =   1200
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label35 
            Caption         =   "Label35"
            Height          =   255
            Left            =   3240
            TabIndex        =   27
            Top             =   960
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label30 
            Caption         =   "Label30"
            Height          =   255
            Left            =   4200
            TabIndex        =   26
            Top             =   960
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label31 
            Caption         =   "Label31"
            Height          =   255
            Left            =   3240
            TabIndex        =   25
            Top             =   1920
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label32 
            Caption         =   "Label32"
            Height          =   255
            Left            =   3240
            TabIndex        =   24
            Top             =   1680
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label33 
            Caption         =   "Label33"
            Height          =   255
            Left            =   3240
            TabIndex        =   23
            Top             =   1440
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label34 
            Caption         =   "Label34"
            Height          =   255
            Left            =   3240
            TabIndex        =   22
            Top             =   1200
            Visible         =   0   'False
            Width           =   855
         End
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
         Left            =   4680
         TabIndex        =   14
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
            Picture         =   "frmpersonal.frx":CC52
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   17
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
               TabIndex        =   18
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
            Picture         =   "frmpersonal.frx":E9E4
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   15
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
               TabIndex        =   16
               Top             =   0
               Width           =   735
            End
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbProceso 
            Height          =   615
            Left            =   240
            OleObjectBlob   =   "frmpersonal.frx":10776
            TabIndex        =   19
            Top             =   360
            Width           =   2655
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbCaso 
            Height          =   255
            Left            =   240
            OleObjectBlob   =   "frmpersonal.frx":107E2
            TabIndex        =   20
            Top             =   1080
            Width           =   2775
         End
      End
      Begin VB.ComboBox Combo2 
         BackColor       =   &H0093BE89&
         Height          =   315
         Left            =   120
         TabIndex        =   13
         Top             =   3360
         Width           =   855
      End
      Begin VB.TextBox Text2 
         BackColor       =   &H0093BE89&
         ForeColor       =   &H006A6A6A&
         Height          =   285
         Left            =   120
         TabIndex        =   12
         Top             =   3000
         Width           =   855
      End
      Begin VB.ComboBox Combo1 
         BackColor       =   &H0093BE89&
         Height          =   315
         Left            =   120
         TabIndex        =   11
         Top             =   3720
         Width           =   855
      End
      Begin VB.TextBox Text3 
         BackColor       =   &H0093BE89&
         ForeColor       =   &H006A6A6A&
         Height          =   285
         Left            =   120
         TabIndex        =   10
         Top             =   2520
         Width           =   855
      End
      Begin VB.TextBox Text4 
         Alignment       =   2  'Center
         BackColor       =   &H0093BE89&
         ForeColor       =   &H006A6A6A&
         Height          =   285
         Left            =   120
         MultiLine       =   -1  'True
         TabIndex        =   9
         Top             =   2160
         Width           =   375
      End
      Begin MSFlexGridLib.MSFlexGrid Grid4 
         Height          =   1575
         Left            =   120
         TabIndex        =   54
         Top             =   4200
         Visible         =   0   'False
         Width           =   3255
         _ExtentX        =   5741
         _ExtentY        =   2778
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
         Height          =   6495
         Left            =   0
         TabIndex        =   1
         Top             =   0
         Width           =   11655
         _ExtentX        =   20558
         _ExtentY        =   11456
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
         MouseIcon       =   "frmpersonal.frx":10848
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   6495
         Left            =   0
         Picture         =   "frmpersonal.frx":109AA
         Stretch         =   -1  'True
         Top             =   0
         Width           =   11655
      End
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "frmpersonal.frx":2AAD6
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   58
      Top             =   7980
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
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   6240
      Picture         =   "frmpersonal.frx":2AD0A
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   57
      Top             =   600
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   7200
      Picture         =   "frmpersonal.frx":2B1A4
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   56
      Top             =   600
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   8160
      Picture         =   "frmpersonal.frx":2B4AE
      ScaleHeight     =   390
      ScaleWidth      =   465
      TabIndex        =   55
      Top             =   600
      Visible         =   0   'False
      Width           =   525
   End
   Begin ACTIVESKINLibCtl.SkinLabel LabelUsu 
      Height          =   375
      Left            =   7080
      OleObjectBlob   =   "frmpersonal.frx":2B9F1
      TabIndex        =   69
      Top             =   0
      Width           =   3495
   End
   Begin VB.Label Label45 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label45"
      Height          =   195
      Left            =   3660
      TabIndex        =   72
      Top             =   120
      Visible         =   0   'False
      Width           =   570
   End
   Begin VB.Label Label36 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label36"
      Height          =   195
      Left            =   2580
      TabIndex        =   71
      Top             =   120
      Visible         =   0   'False
      Width           =   570
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Para eliminar a una persona selecciona la fila(s) y da clic derecho del mouse enseguida realiza la acción"
      Height          =   495
      Left            =   120
      TabIndex        =   70
      Top             =   960
      Width           =   5895
   End
   Begin VB.Label Label20 
      Caption         =   "Label20"
      Height          =   255
      Left            =   1320
      TabIndex        =   68
      Top             =   1320
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label19 
      Caption         =   "Label19"
      Height          =   255
      Left            =   600
      TabIndex        =   67
      Top             =   1320
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label3 
      Caption         =   "Label3"
      Height          =   255
      Left            =   0
      TabIndex        =   66
      Top             =   1320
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
      Left            =   3240
      TabIndex        =   65
      Top             =   480
      Width           =   975
   End
   Begin VB.Image Image7 
      Height          =   735
      Left            =   120
      Picture         =   "frmpersonal.frx":2BA4F
      Stretch         =   -1  'True
      Top             =   120
      Width           =   2145
   End
   Begin VB.Label Label39 
      Caption         =   "Label39"
      Height          =   255
      Left            =   2160
      TabIndex        =   64
      Top             =   1320
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label40 
      Caption         =   "Label40"
      Height          =   255
      Left            =   2760
      TabIndex        =   63
      Top             =   1320
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label41 
      Caption         =   "Label41"
      Height          =   255
      Left            =   240
      TabIndex        =   62
      Top             =   8160
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label42 
      Caption         =   "Label42"
      Height          =   255
      Left            =   2520
      TabIndex        =   61
      Top             =   960
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label43 
      Caption         =   "Label43"
      Height          =   255
      Left            =   2520
      TabIndex        =   60
      Top             =   720
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label44 
      Caption         =   "Label44"
      Height          =   255
      Left            =   2520
      TabIndex        =   59
      Top             =   480
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Menu MnuIniciaTop 
      Caption         =   "Inicia"
      Visible         =   0   'False
      Begin VB.Menu MnuSeleccion 
         Caption         =   "Borrar Fila"
         Index           =   0
      End
   End
End
Attribute VB_Name = "PERSONAL"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'************************** PROGRAMA PERSONAL ********************************'
'********************************************************************************'
'Descripción: Programa que sirve para la realización de la captura de la Lista de
'             Personal, seleccionando la sucursal a la que pertenece cada persona
'             así como la razón social a la que esta integrada.
'
'Observaciones: La información capturada se almacena en la tabla TPersonal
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

Dim x            As Integer

Dim NoPedido     As String, MyStatus As String

Dim objeto

Dim i                  As Long

Private sFicDatos      As String         ' Fichero con los datos del grid

Const cNuevaFila       As String = ">>*"  ' Para indicar que es una nueva fila

Private ControlVisible As Boolean   ' Si el control está o no visible (editándose)

Dim RegTot             As Double

Dim nohay              As Integer, nohay1 As Integer, seleccion As Integer

Public usersesion      As New Procesos

Public MyError         As New clsError

Dim ConsultaCriterio   As String, Inserta As String, Actualiza As String, Elimina As String

Dim Error              As Boolean

Dim registro           As Integer

Dim xConta             As Integer

Dim aRegsEliminados()  As Double

Dim nElementos         As Integer

Dim NvoConsec          As Integer

Private Sub Form_Load()
    'Ajusta algunos controles de acuerdo a la resolucion de su pantalla

    Ajusta Me
    Aplicar_skin Me
    
    Call usersesion.conecta(mi_conexion, Error)
    
    If Error = True Then MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & "¡Por favor cierra la ventana y avisale a tu administrador!", vbCritical, "Uniformes Altima": DesactivaBotones: Exit Sub
    
    ReDim aRegsEliminados(0)
    
    Grid4.Enabled = False
    Grid4.Visible = False
    Text4.Enabled = False
    Text4.Visible = False
    Text3.Enabled = False
    Text3.Visible = False
    Grid2.Enabled = False
    Grid2.Visible = False
    OcultarControles
    CabeceraGrid4
    
End Sub

Private Sub Form_Resize()
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set PERSONAL = Nothing
End Sub

Private Sub CabeceraGrid()

    Dim i As Long
        
    With Grid2
        .Cols = 5                ' Número de columnas, contando la cabecera
        .Rows = 2                 ' Número de filas, contando la cabecera
        .FixedRows = 1
        .FixedCols = 1
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
                          
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        
        .TextMatrix(0, 0) = "Folio"
        .ColWidth(0) = 700                     ' El ancho de la columna
        .TextMatrix(0, 1) = Space(16) & "Nombre Empleada"
        .ColWidth(1) = 4000
        .TextMatrix(0, 2) = Space(23) & "Sucursal"
        .ColWidth(2) = 3300
        .TextMatrix(0, 3) = Space(30) & "Razón Social"
        .ColWidth(3) = 3300
        .ColWidth(4) = 0 'PersonalId
        
        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignLeftCenter
        .ColAlignment(2) = flexAlignLeftCenter
        .ColAlignment(3) = flexAlignLeftCenter

        ' Mostrar los números en las filas
        
        For i = 1 To .Rows - 1
            .TextMatrix(i, 0) = i
        Next

        ' Esto indicará que es una nueva fila
        ' (asignarla a la primera columna de la última fila)
        
        .TextMatrix(.Rows - 1, 0) = cNuevaFila
    End With

End Sub

Private Sub CabeceraGrid4()

    Dim i As Long
    
    With Grid4
        .Cols = 5                ' Número de columnas, contando la cabecera
        .Rows = 2                 ' Número de filas, contando la cabecera
        .FixedRows = 1
        .FixedCols = 1
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
                          
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        
        .TextMatrix(0, 0) = "Folio"
        .ColWidth(0) = 500                     ' El ancho de la columna
        .TextMatrix(0, 1) = "Nombre Empleada"
        .ColWidth(1) = 2000
        .TextMatrix(0, 2) = "Sucursal"
        .ColWidth(2) = 2500
        .TextMatrix(0, 3) = "Razón Social"
        .ColWidth(3) = 2500
        .ColWidth(4) = 0 'PersonalId
        
        ' Mostrar los números en las filas
        
        For i = 1 To .Rows - 1
            .TextMatrix(i, 0) = i
        Next
        
    End With

End Sub

Public Sub LimpiaControles()
    Text1.Text = ""
End Sub

Public Sub HabilitaControles()
    Text1.Locked = True
End Sub

Public Sub InhabilitaControles()
    Text1.Locked = False
End Sub

Public Sub TamañoControles()
    Text1.MaxLength = 15
    Text2.MaxLength = 50
    Text4.MaxLength = 2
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
        
            '   Case 38      ' Arriba.
            '      MSFlexGrid.SetFocus
            '      DoEvents
            '      If MSFlexGrid.Row > MSFlexGrid.FixedRows Then
            '         MSFlexGrid.Row = MSFlexGrid.Row - 1
            '      End If
            '      MSFlexGrid.CellBackColor = &H93BE89
            '
            '   Case 40      ' Abajo.
            '      MSFlexGrid.SetFocus
            '      DoEvents
            '      If MSFlexGrid.Row < MSFlexGrid.Rows - 1 Then
            '         MSFlexGrid.Row = MSFlexGrid.Row + 1
            '      End If
            '      MSFlexGrid.CellBackColor = &H93BE89
            '
            '    Case 37     ' Anterior.
            '      MSFlexGrid.SetFocus
            '      DoEvents
            '      If MSFlexGrid.Col > MSFlexGrid.FixedCols Then
            '         MSFlexGrid.Col = MSFlexGrid.Col - 1
            '      End If
            '      MSFlexGrid.CellBackColor = &H93BE89
            '
            '   Case 39      ' Siguiente.
            '      MSFlexGrid.SetFocus
            '      DoEvents
            '      If MSFlexGrid.Col < MSFlexGrid.Cols - 1 Then
            '         MSFlexGrid.Col = MSFlexGrid.Col + 1
            '      End If
            '      MSFlexGrid.CellBackColor = &H93BE89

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

            If Grid2.col = 1 Then
                If KeyAscii <> 39 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If

            ElseIf Grid2.col = 2 Then

                If KeyAscii <> 39 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If
        
            ElseIf Grid2.col = 3 Then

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
    
    ElseIf Grid2.col = 3 Then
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
        
        Grid2.ROW = Grid2.ROW
        Grid2.col = Grid2.col
        
        With Grid2
            .Rows = .Rows + 1
            
            If Grid2.TextMatrix(Grid2.Rows - 3, 0) = "Folio" Then
                .TextMatrix(Grid2.ROW, 0) = 1
                .TextMatrix(.Rows - 1, 0) = cNuevaFila
            Else
                .TextMatrix(Grid2.ROW, 0) = Grid2.TextMatrix(Grid2.Rows - 3, 0) + 1
                .TextMatrix(.Rows - 1, 0) = cNuevaFila
            End If

        End With
        
        If Grid2.col = 1 Then
            MSFlexGridEdit Grid2, Text2, 32 ' Simula un espacio.
        ElseIf Grid2.col = 2 Then
            MSFlexGridEdit Grid2, Combo2, 32 ' Simula un espacio.
        ElseIf Grid2.col = 3 Then
            MSFlexGridEdit Grid2, Combo1, 32 ' Simula un espacio.
        End If

    Else

        If Grid2.col = 1 Then
            MSFlexGridEdit Grid2, Text2, 32 ' Simula un espacio.
        ElseIf Grid2.col = 2 Then
            MSFlexGridEdit Grid2, Combo2, 32 ' Simula un espacio.
        ElseIf Grid2.col = 3 Then
            MSFlexGridEdit Grid2, Combo1, 32 ' Simula un espacio.
        End If

    End If

End Sub

Private Sub Grid2_KeyPress(KeyAscii As Integer)
    
    ' Si es una nueva celda
    
    If Grid2.TextMatrix(Grid2.ROW, 0) = cNuevaFila Then
        
        Grid2.ROW = Grid2.ROW
        Grid2.col = Grid2.col
        
        With Grid2
            .Rows = .Rows + 1
            
            If Grid2.TextMatrix(Grid2.Rows - 3, 0) = "Folio" Then
                .TextMatrix(Grid2.ROW, 0) = 1
                .TextMatrix(.Rows - 1, 0) = cNuevaFila
            Else
                .TextMatrix(Grid2.ROW, 0) = Grid2.TextMatrix(Grid2.Rows - 3, 0) + 1
                .TextMatrix(.Rows - 1, 0) = cNuevaFila
            End If
        
        End With
        
        If Grid2.col = 1 Then
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Text2, KeyAscii
            End If
        
        ElseIf Grid2.col = 2 Then
            
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Combo2, KeyAscii
                Combo2.SelText = Right$(Combo2, Len(Combo2))
                Combo2.SelStart = 1
                Combo2.SelLength = Len(Combo2)
            
            End If
        
        ElseIf Grid2.col = 3 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Combo1, KeyAscii
                Combo1.SelText = Right$(Combo1, Len(Combo1))
                Combo1.SelStart = 1
                Combo1.SelLength = Len(Combo1)
            
            End If
            
        End If
    
    Else

        If Grid2.col = 1 Then
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Text2, KeyAscii
            End If
        
        ElseIf Grid2.col = 2 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Combo2, KeyAscii
                Combo2.SelText = Right$(Combo2, Len(Combo2))
                Combo2.SelStart = 1
                Combo2.SelLength = Len(Combo2)
                
            End If
        
        ElseIf Grid2.col = 3 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Combo1, KeyAscii
                Combo1.SelText = Right$(Combo1, Len(Combo1))
                Combo1.SelStart = 1
                Combo1.SelLength = Len(Combo1)
                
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

    If Text2.Visible = True Then
        Grid2 = Text2
        Text2.Visible = False
    ElseIf Combo2.Visible = True Then
        Grid2 = Combo2
        Combo2.Visible = False
    ElseIf Combo1.Visible = True Then
        Grid2 = Combo1
        Combo1.Visible = False
    Else

        If Text2.Visible = False Then

            Exit Sub

        ElseIf Combo2.Visible = False Then

            Exit Sub

        ElseIf Combo1.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Sub grid2_LeaveCell()
        
    Grid2.CellBackColor = &HC0C0C0
    
    If Text2.Visible = True Then
        Grid2 = Text2
        Text2.Visible = False
    ElseIf Combo2.Visible = True Then
        Grid2 = Combo2
        Combo2.Visible = False
    ElseIf Combo1.Visible = True Then
        Grid2 = Combo1
        Combo1.Visible = False
    Else

        If Text2.Visible = False Then

            Exit Sub

        ElseIf Combo2.Visible = False Then

            Exit Sub

        ElseIf Combo1.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Private Sub Grid2_Scroll()

    ' Comprobar si la columna en la que está el control está visible
    ' si es así, ocultar los controles
    '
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
        'Instrucción de Procedimiento
    End If

End Sub

Private Sub Grid2_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)

    If Button <> 2 Then Exit Sub

    If seleccion <> 0 Then
        
        PopupMenu Me.MnuIniciaTop, , Grid2.CellLeft - Screen.TwipsPerPixelX, Screen.Height / 2
    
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

    If Grid2.col < Grid2.Cols - 2 Then
        Grid2.col = Grid2.col + 1
    ElseIf Grid2.col = 3 Then
        SendKeys "{DOWN}", False
        SendKeys "{HOME}", False
    Else
        Grid2.col = 1

        If Grid2.ROW < Grid2.Rows - 1 Then
            Grid2.ROW = Grid2.ROW + 1
        End If
    End If

End Sub

Private Sub BorrarFilas()

    Dim i As Long

    Dim J As Long

    Dim K As Long

    Dim p As Integer

    Dim n As Long

    Dim m As Integer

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
    
    'Apartir de aqui es nuevo el codigo
    
    For xConta = i To J Step -1
        'Barra de Estado del porcentaje que se va recorriendo de acuerdo al guardado

        If p < K Then
            DibujaBarra (p / K)
        End If
    
        If Len(Grid2.TextMatrix(xConta, 4)) > 0 Then
            'Almacena en el array los identitys (PersonalId) que serán eliminados de la tabla TPersonal
            
            nElementos = UBound(aRegsEliminados) + 1
            ReDim Preserve aRegsEliminados(nElementos)
        
            aRegsEliminados(nElementos) = Grid2.TextMatrix(xConta, 4)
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
    Text2.Visible = False
    Combo2.Visible = False
    Combo1.Visible = False
End Sub

Private Sub MnuSeleccion_Click(Index As Integer)
    BorrarFilas
End Sub

Private Sub Text2_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text2, KeyCode, Shift
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
          
        Else
            KeyAscii = 0
        End If
    End If
    
End Sub

Private Sub combo1_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
        Else
            KeyAscii = 0
        End If
    End If
    
End Sub

Private Sub Combo1_Change()

    If Combo1.Visible = False Then

        Dim Var As Long

        'Busca cadbusca en el combo definido por combohwnd
        
        Var = SendMessage(Combo1.hwnd, CB_FINDSTRING, -1, ByVal CStr(Combo1))

        If Var >= 0 Then
            Combo1.ListIndex = Var
        Else
            Combo1.Text = ""
        End If

    Else
    
        'Combo que va buscando el registro conforme se va escribiendo
        
        Dim i          As Long, J As Long

        Dim strPartial As String, strTotal As String
    
        If Len(Trim(Combo1.Text)) <= 0 Then

            Exit Sub

        End If
    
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
                    nohay = 0
                End If

            Else

                If Combo1.Visible = True Then
                    MsgBox "La razon social que selecciono no existe, Seleccione uno del combo", vbCritical, "Razon Social no Valida"

                    If Len(Combo1) <> 0 Then
                        Combo1.SelLength = Len(Combo1)
                        Combo1.SetFocus
                        nohay = 1
                    Else
                        Combo1.SetFocus
                        nohay = 1
                    End If
                End If
            End If

        End With

    End If

End Sub

Private Sub combo1_Validate(KeepFocus As Boolean)
    'Procedimiento que valida si lo que se selecciono esta correcto
    
    If Len(Trim(Combo1.Text)) <= 0 Then

        Exit Sub

    End If
    
    nohay = 0
    
    If Combo1.Text = "" Then
        Combo1 = "Sin Razon Social"
    End If
    
    Error = False
    Call usersesion.Consulta("Execute Consulta598 '" & Combo1.Text & "'", mi_conexion, mi_recordset, Error, False)
        
    If mi_recordset.BOF = True Then
        MsgBox "La razon social que selecciono no existe, selecciona una del combo", vbCritical, "Error de selección"
        KeepFocus = True
        nohay = 1
    Else
        nohay = 0
    End If
    
End Sub

Private Sub Combo1_KeyDown(KeyCode As Integer, Shift As Integer)
    
    If KeyCode = vbKeyDelete Then
        m_bEditFromCode = True
    ElseIf KeyCode = vbKeyBack Then
        m_bEditFromCode = True
    Else

        If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
            combo1_Validate (False)

            If nohay = 0 Then
                EditKeyCode Grid2, Combo1, KeyCode, Shift
            End If

        Else
            EditKeyCode Grid2, Combo1, KeyCode, Shift
        End If
    End If

End Sub

Private Sub Combo2_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
        Else
            KeyAscii = 0
        End If
    End If
    
End Sub

Private Sub Combo2_Change()

    If Combo2.Visible = False Then

        Dim Var As Long

        'Busca cadbusca en el combo definido por combohwnd
        
        Var = SendMessage(Combo2.hwnd, CB_FINDSTRING, -1, ByVal CStr(Combo2))

        If Var >= 0 Then
            Combo2.ListIndex = Var
        Else
            Combo2.Text = ""
        End If

    Else
        
        'Procedimiento que va buscando el registro en el combo conforme se va escribiendo
        Dim i          As Long, J As Long

        Dim strPartial As String, strTotal As String
    
        If Len(Trim(Combo2.Text)) <= 0 Then

            Exit Sub

        End If
    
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
                    nohay1 = 0
                End If

            Else

                If Combo2.Visible = True Then
                    MsgBox "La Sucursal que selecciono no existe, Seleccione uno del combo", vbCritical, "Sucursal no Valida"

                    If Len(Combo2) <> 0 Then
                        Combo2.SelLength = Len(Combo2)
                        Combo2.SetFocus
                        nohay1 = 1
                    Else
                        Combo2.SetFocus
                        nohay1 = 1
                    End If
                End If
            End If

        End With

    End If

End Sub

Private Sub Combo2_Validate(KeepFocus As Boolean)
    'Procedimiento que sirve para validar lo que se ha seleccionado en el combo
    
    If Len(Trim(Combo2.Text)) <= 0 Then

        Exit Sub

    End If
    
    nohay1 = 0

    If Combo2.Text = "" Then
        Error = False
        Call usersesion.Consulta("Execute Consulta599 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)
    
        If mi_recordset.BOF = True Then
            MsgBox "No hay una sucursal dada de alta, selecciona una del combo", vbCritical, "Error de selección"
            KeepFocus = True
            nohay1 = 1
        Else
            Combo2.Text = mi_recordset("Sucursal").value
            nohay1 = 0
        End If
    
    Else
        Error = False
        Call usersesion.Consulta("Execute Consulta600 '" & Text1.Text & "','" & Combo2.Text & "'", mi_conexion, mi_recordset, Error, False)
        
        If mi_recordset.BOF = True Then
            MsgBox "La Sucursal que selecciono no existe, selecciona una del combo", vbCritical, "Error de selección"
            KeepFocus = True
            nohay1 = 1
        Else
            nohay1 = 0
        End If
    End If

End Sub

Private Sub combo2_KeyDown(KeyCode As Integer, Shift As Integer)
    
    If KeyCode = vbKeyDelete Then
        m_bEditFromCode = True
    ElseIf KeyCode = vbKeyBack Then
        m_bEditFromCode = True
    Else

        If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
            Combo2_Validate (False)

            If nohay1 = 0 Then
                EditKeyCode Grid2, Combo2, KeyCode, Shift
            End If

        Else
            EditKeyCode Grid2, Combo2, KeyCode, Shift
        End If
    End If

End Sub

Private Sub cmdAgregar_Click()

    If Not CierreProd(Text1.Text, mi_conexion, mi_recordset, Error) Then 'Valida si el pedido ha sido cerrado por producción
        If Not CierreExp(Text1.Text, mi_conexion, mi_recordset, Error) Or oUsuario.EditarPedCerradoPorExp Then 'Valida si el pedido ha sido cerrado por el departamento de expedientes
            
            If Left(cmdAgregar.Caption, 8) = "&Agregar" Then

                Dim i As Integer
                
                'Consulta para saber si el pedido existe en la tabla TPedidos
                
                Error = False
                Call usersesion.Consulta("Execute Consulta601 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)
        
                Set Label3.DataSource = mi_recordset
                Label3.DataField = "NoPedido"
            
                'Verifica si hay registros en la tabla TPersonal
                
                Error = False
                Call usersesion.Consulta("Execute Consulta602 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)
            
                Set Label19.DataSource = mi_recordset
                Label19.DataField = "NoPedido"
            
                If Text1.Text = "" Then
                    MsgBox "Introduce un numero de Pedido", vbExclamation + vbOKOnly
                    Text1.SetFocus
                Else
                    'Si El pedido ya existe en la tabla de pedidos y & _
                     y no existe en la tabla de TPersonal

                    If Label3 <> "" And Label19 = "" Then
                        cmdAgregar.Caption = "Cancelar"
                        cmdAgregar.Picture = Picture3.Picture
                        cmdAgregar.ToolTipText = "Cancelar"
                        HabilitaControles
                        BotonesAgregar
                        Grid2.Enabled = True
                        Grid2.Visible = True
                        LlenaCombo1
                        Llenacombo2
                        CabeceraGrid
            
                        Grid2.ROW = Grid2.ROW
                        Grid2.col = Grid2.col
                
                        ' el número de filas se asignará dinámicamente
                        ' Mostrar los números en las filas
                        
                        For i = 1 To Grid2.Rows - 1
                            Grid2.TextMatrix(i, 0) = i
                        Next
            
                        'Esto indicará que es una nueva fila
                        '(asignarla a la primera columna de la última fila)
                        
                        Grid2.TextMatrix(Grid2.Rows - 1, 0) = cNuevaFila
                
                    Else
                
                        MsgBox "El No. de Pedido no existe o ya hay datos capturados, verifica que la tabla de personal no tenga datos.", vbCritical, "Error al Agregar el No. de Pedido"
                        Text1.Text = ""
                        Text1.SetFocus
                    
                    End If
                End If
            
            ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                cmdAgregar.Caption = "&Agregar"
                cmdAgregar.Picture = Picture1.Picture
                cmdAgregar.ToolTipText = "Agregar un Registro"
                Combo1.Clear
                Combo2.Clear
                InhabilitaControles
                LimpiaControles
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
                ReDim aRegsEliminados(0)
                
                If Left(cmdBuscar.Caption, 7) = "&Buscar" Then
                
                    NoPedido = Text1.Text
                
                    'Consulta para traer los datos especificos del pedido
                    
                    Error = False
                    Call usersesion.Consulta("Execute Consulta603 '" & Text1 & "'", mi_conexion, mi_recordset, Error, False)
                
                    If mi_recordset.BOF Then
                        MsgBox "El Pedido No: " & NoPedido & " que busca no existe", vbCritical, "Error al buscar el Pedido"
                        Text1.Text = ""
                        Text1.SetFocus
                    Else
                        cmdBuscar.Caption = "Cancelar"
                        cmdBuscar.Picture = Picture3.Picture
                        cmdBuscar.ToolTipText = "Cancelar"
                        HabilitaControles
                        BotonesModificar
                        CabeceraGrid
            
                        LlenaCombo1
                        Llenacombo2
                        CargaGrid2
                        Grid2.Visible = True
                        Grid2.Enabled = True
                    End If
                
                ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                    cmdBuscar.Caption = "&Buscar"
                    cmdBuscar.Picture = Picture2.Picture
                    cmdBuscar.ToolTipText = "Buscar un Registro"
                    Text1.Text = ""
                    Text2 = ""
                    Text4 = ""
                    Grid4.Clear
                    Grid2.Clear
                    Combo1.Clear
                    Combo2.Clear
                    Grid2.Enabled = False
                    Grid2.Visible = False
                    InhabilitaControles
                    BotonesInicial
                    LimpiaControles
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

    Dim i As Integer

    Error = False
    Call usersesion.Consulta("Execute BuscarPersonal '" & Text1 & "'", mi_conexion, mi_recordset, Error, False)
    
    Set Label42.DataSource = mi_recordset
    Label42.DataField = "NoFolio"
    Set Label4.DataSource = mi_recordset
    Label4.DataField = "NomEmp"
    Set Label5.DataSource = mi_recordset
    Label5.DataField = "Sucursal"
    Set Label6.DataSource = mi_recordset
    Label6.DataField = "RazSocial"
    Set Label36.DataSource = mi_recordset
    Label36.DataField = "PersonalId"
    
    Grid2.Rows = mi_recordset.RecordCount + 1

    i = 1

    While Not mi_recordset.EOF

        Grid2.TextMatrix(i, 0) = Label42  'NoFolio
        Grid2.TextMatrix(i, 1) = Label4  'Nombre Empleado
        Grid2.TextMatrix(i, 2) = Label5  'Sucursal
        Grid2.TextMatrix(i, 3) = Label6  'Razon Social
        Grid2.TextMatrix(i, 4) = Label36 'PersonalId
        mi_recordset.MoveNext
        i = i + 1

    Wend
    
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
    
            If Text1.Text = "" Or cmdBuscar.Enabled = True Then
                MsgBox "Verifique que ha ingresado todos los datos", vbExclamation, "Aviso"
                Text1.SetFocus
            Else
                'Consulta para saber si el pedido existe
                
                Error = False
                Call usersesion.Consulta("Execute Consulta605 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)

                Set Label20.DataSource = mi_recordset
                Label20.DataField = "NoPedido"
            
                If Label20 = "" Then
                    MsgBox ("El No. de Pedido ya existe, no se puede Guardar"), vbCritical, "Error al Guardar el Pedido"
    
                Else

                    If Text1.Text = "" Then
                        MsgBox "Proporcione el No. de Pedido", vbInformation + vbOKOnly
                        Text1.SetFocus

                        Exit Sub
                
                    ElseIf Grid2.TextMatrix(1, 1) = "" Or Grid2.TextMatrix(1, 3) = "" Then
                        MsgBox "Debe tener al menos un registro para guardar. Llena los campos de la fila 1 o si lo prefieres Cancela la captura del personal", vbInformation + vbOKOnly

                        Exit Sub
            
                    Else

                        If Text2.Visible = True Then
                            If Text2.Text = "" Then
                                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                            Else
                                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text2.Text
                            End If
                    
                        ElseIf Combo1.Visible = True Then

                            If Combo1.Text = "" Then
                                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                            Else
                                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Combo1.Text
                            End If
                        End If
                    
                        OcultarControles
                    
                        'Ciclo para saber si las filas del grid2 han sido llenadas correctamente

                        For i = 1 To Grid2.Rows - 1

                            If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                                If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 3) = "" Then
                                    If MsgBox("La Fila que contiene a la chica del folio " & Grid2.TextMatrix(i, 0) & " no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then

                                        Exit Sub

                                    Else
                                        Grid2.RemoveItem i
                                        
                                        'Actualizamos el grid2
                                        'Mostrar los números en las filas
                                        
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
                    
                        FProceso.Visible = True
                        LbProceso.Caption = " Espere un momento mientra se guarda la lista de personal."
                        LbCaso.Caption = "Guardando..."
                        Set_Barra
                        RegTot = Grid2.Rows - 1
                    
                        'Ciclo para insertar registros
                        
                        For i = 1 To Grid2.Rows - 1
                        
                            'Barra de Estado del porcentaje que se va recorriendo de acuerdo al guardado

                            If i < Grid2.Rows Then
                                DibujaBarra (i / RegTot)
                            End If
                
                            If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                                If Grid2.TextMatrix(i, 1) <> "" And Grid2.TextMatrix(i, 3) <> "" Then
                                
                                    'Este procedimiento convierte cada R. Social & _
                                     que se haya seleccionada en el No. de la R. Social correspondiente
                                     
                                    ConvierteRazonSocial
                                
                                    'Aqui entra a realizar una consulta asignandole la & _
                                     sucursal No 1 en caso de que este vacia la celda correspondiente.

                                    If Grid2.TextMatrix(i, 2) = "" Then
                                        Error = False
                                        Call usersesion.Consulta("Execute Consulta606 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)
                                    
                                        If Error = True Then
                                    
                                            'Elimina los registros de TPersonal
                                            
                                            Elimina = "Execute EliminarPersonal '" & Text1 & "'"
                                        
                                            Error = False
                                            registro = 0
                                            Set mi_comando = Nothing
                                            Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                        
                                            Call MyError.MensajeError
                                                                   
                                            FProceso.Visible = False
                                        
                                            Exit Sub

                                        End If
                                    
                                        If mi_recordset.BOF = True Then
                                            MsgBox "No hay una sucursal dada de alta, selecciona una del combo", vbCritical, "Error de selección"
                                        Else
                                            Grid2.TextMatrix(i, 2) = mi_recordset("Sucursal").value
                                        End If
                                    
                                    End If
                            
                                    'Comando que inserta un registro
                                            
                                    Inserta = "Execute AgregarPersonal "
                                    Inserta = Inserta & "'" & Text1.Text & "',"
                                    Inserta = Inserta & "" & Grid2.TextMatrix(i, 0) & ","
                                    Inserta = Inserta & "'" & Grid2.TextMatrix(i, 1) & "',"
                                    Inserta = Inserta & "'" & Grid2.TextMatrix(i, 2) & "',"
                                    Inserta = Inserta & "" & Label7 & ","
                                    Inserta = Inserta & "" & oUsuario.UsuarioId & ""
                                
                                    Error = False
                                    registro = 0
                                    Set mi_comando = Nothing
                                    Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)

                                    If Error = True Then
                                
                                        'Elimina los registros de TPersonal
                                    
                                        Elimina = "Execute EliminarPersonal '" & Text1 & "'"
                                    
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

                        Next

                    End If
                End If
            
                FProceso.Visible = False
            
                If registro > 0 Then
                    MsgBox "El registro se ha insertado", vbInformation + vbOKOnly
                    Text2 = ""
                    Text3 = ""
                    Text4 = ""
                    cmdAgregar.Caption = "&Agregar"
                    cmdAgregar.Picture = Picture1.Picture
                    cmdAgregar.ToolTipText = "Agregar un Registro"
                    Combo1.Clear
                    Combo2.Clear
                    InhabilitaControles
                    LimpiaControles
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

Public Sub ConvierteRazonSocial()
    'Procedimiento que sirve para convertir El nombre de la razon social & _
     en su Numero de R. Social correspondiente
    'Crear Recordset
    
    Error = False
    Call usersesion.Consulta("Execute Consulta607 '" & Text1.Text & "','" & Grid2.TextMatrix(i, 3) & "'", mi_conexion, mi_recordset, Error, False)

    Set Label7.DataSource = mi_recordset
    Label7.DataField = "NoRazonSocial"
    Label7 = Label7
    
End Sub

Private Sub cmdModificar_Click()

    If Not CierreProd(Text1.Text, mi_conexion, mi_recordset, Error) Then 'Valida si el pedido ha sido cerrado por producción
        If Not CierreExp(Text1.Text, mi_conexion, mi_recordset, Error) Or oUsuario.EditarPedCerradoPorExp Then 'Valida si el pedido ha sido cerrado por el departamento de expedientes
    
            If Text1.Text = "" Or cmdAgregar.Enabled = True Then
                MsgBox "Verifique que exista el No. de Pedido y que contenga datos", vbExclamation, "Aviso"
            Else

                If Text2.Visible = True Then
                    If Text2.Text = "" Then
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text2.Text
                    End If
                    
                ElseIf Combo1.Visible = True Then

                    If Combo1.Text = "" Then
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Combo1.Text
                    End If
                End If
                    
                OcultarControles
            
                'Ciclo para saber si las filas han sido llenadas correctamente
                
                For i = 1 To Grid2.Rows - 1

                    If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                        If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 3) = "" Then
                            If MsgBox("La Fila que contiene a la chica del folio " & " ¡ " & Grid2.TextMatrix(i, 0) & " ! " & " no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then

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
                    xQuery = "Execute EliminarRegpPersonal " & aRegsEliminados(xConta) & ""

                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
                Next
            
                llenaGrid4
                Grid4.Rows = Grid4.Rows
         
                FProceso.Visible = True
                LbProceso.Caption = " Espere un momento mientra se modifica la lista de personal."
                LbCaso.Caption = "Modificando..."
                Set_Barra
                RegTot = Grid2.Rows - 1
            
                'Barra de Estado del porcentaje que se & _
                 va recorriendo de acuerdo al guardado

                For i = 1 To Grid2.Rows - 1

                    If i < Grid2.Rows Then
                        DibujaBarra (i / RegTot)
                    End If
                
                    If Grid4.Rows > i Then
                        If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                            If Grid2.TextMatrix(i, 1) <> "" And Grid2.TextMatrix(i, 3) <> "" Then
                            
                                'Procedimiento que sirve para convertir El nombre de la razon social & _
                                 en su Numero de R. Social correspondiente
                                 
                                ConvierteRazonSocial
                                
                                If Grid2.TextMatrix(i, 2) = "" Then
                                
                                    'Si no se ha seleccionado ninguna sucursal & _
                                     entonces selecciona la primera sucursal capturada
                                    
                                    Error = False
                                    Call usersesion.Consulta("Execute Consulta608 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)
                                
                                    If Error = True Then
                                
                                        Call MyError.MensajeError
                                                                   
                                        FProceso.Visible = False
                                    
                                        Exit Sub

                                    End If
                                
                                    If mi_recordset.BOF = True Then
                                        MsgBox "No hay una sucursal dada de alta, selecciona una del combo", vbCritical, "Error de selección"
                                    Else
                                        Grid2.TextMatrix(i, 2) = mi_recordset("Sucursal").value
                                    End If
                                
                                End If
                            
                                'Comando para actualizar un registro
                                        
                                Actualiza = "Execute ActualizarPersonal "
                                Actualiza = Actualiza & "" & Grid2.TextMatrix(i, 4) & ","
                                Actualiza = Actualiza & "" & Grid2.TextMatrix(i, 0) & ","
                                Actualiza = Actualiza & "'" & Grid2.TextMatrix(i, 1) & "',"
                                Actualiza = Actualiza & "'" & Grid2.TextMatrix(i, 2) & "',"
                                Actualiza = Actualiza & "" & Label7 & ","
                                Actualiza = Actualiza & "" & oUsuario.UsuarioId & ""
                            
                                Error = False
                                registro = 0
                                Set mi_comando = Nothing
                                Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
                            
                                If Error = True Then
                                
                                    Call MyError.MensajeError
                                                           
                                    FProceso.Visible = False
                                
                                    Exit Sub

                                End If
                            
                            End If
                        End If

                    Else

                        If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                            If Grid2.TextMatrix(i, 1) <> "" And Grid2.TextMatrix(i, 3) <> "" Then
                                'Procedimiento que sirve para convertir El nombre de la razon social & _
                                 en su Numero de R. Social correspondiente
                                 
                                ConvierteRazonSocial
                                
                                If Grid2.TextMatrix(i, 2) = "" Then
                                
                                    'Si no se ha seleccionado ninguna sucursal & _
                                     entonces selecciona la primera sucursal capturada
                                    
                                    Error = False
                                    Call usersesion.Consulta("Execute Consulta609 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)
                                
                                    If Error = True Then
                                
                                        Call MyError.MensajeError
                                                             
                                        FProceso.Visible = False
                                    
                                        Exit Sub

                                    End If
                                
                                    If mi_recordset.BOF = True Then
                                        MsgBox "No hay una sucursal dada de alta, selecciona una del combo", vbCritical, "Error de selección"
                                    Else
                                        Grid2.TextMatrix(i, 2) = mi_recordset("Sucursal").value
                                    End If
                               
                                End If
                            
                                'Comando para insertar un registro
                                        
                                Inserta = "Execute AgregarPersonal "
                                Inserta = Inserta & "'" & Text1.Text & "',"
                                Inserta = Inserta & "" & Grid2.TextMatrix(i, 0) & ","
                                Inserta = Inserta & "'" & Grid2.TextMatrix(i, 1) & "',"
                                Inserta = Inserta & "'" & Grid2.TextMatrix(i, 2) & "',"
                                Inserta = Inserta & "" & Label7 & ","
                                Inserta = Inserta & "" & oUsuario.UsuarioId & ""
                            
                                Error = False
                                registro = 0
                                Set mi_comando = Nothing
                                Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)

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
                        '                        'Elimina el pedido de la tabla TPedidosFac
                        '
                        '                        Elimina = "Execute EliminarPedidoFac '" & Text1 & "'"
                        '
                        '                        Error = False
                        '                        registro = 0
                        '                        Set mi_comando = Nothing
                        '                        Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
    
                        MsgBox "Vuelve a ejecutar el proceso de Totales X R. Social.", vbInformation, "Uniformes Altima"
                    End If
                End If
        
                If registro > 0 Then
                    Grid4.Clear
                    MsgBox "El registro ha sido modificado", vbInformation + vbOKOnly
                               
                    cmdBuscar.Caption = "&Buscar"
                    cmdBuscar.Picture = Picture2.Picture
                    cmdBuscar.ToolTipText = "Buscar un Registro"
                    Text1.Text = ""
                    Text2 = ""
                    Text4 = ""
                    Grid4.Clear
                    Grid2.Clear
                    Combo1.Clear
                    Combo2.Clear
                    Grid2.Enabled = False
                    Grid2.Visible = False
                    InhabilitaControles
                    BotonesInicial
                    LimpiaControles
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
    
    FProceso.Visible = False

End Sub

Public Sub EliminarFila(ByVal pNumLinea As Integer)

    If Len(Grid2.TextMatrix(pNumLinea, 4)) > 0 Then
        'Almacena en el array los identitys (PersonalId) que serán eliminados de la tabla TPersonal
        
        nElementos = UBound(aRegsEliminados) + 1
        ReDim Preserve aRegsEliminados(nElementos)
    
        aRegsEliminados(nElementos) = Grid2.TextMatrix(pNumLinea, 4)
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

Public Sub llenaGrid4()

    Dim i As Integer
    
    Error = False
    Call usersesion.Consulta("Execute BuscarPersonal '" & Text1 & "'", mi_conexion, mi_recordset, Error, False)
    
    Set Label43.DataSource = mi_recordset
    Label43.DataField = "NoFolio"
    Set Label8.DataSource = mi_recordset
    Label8.DataField = "NomEmp"
    Set Label9.DataSource = mi_recordset
    Label9.DataField = "Sucursal"
    Set Label10.DataSource = mi_recordset
    Label10.DataField = "RazSocial"
    Set Label45.DataSource = mi_recordset
    Label45.DataField = "PersonalId"
    
    Grid4.Rows = mi_recordset.RecordCount + 1

    i = 1
    
    While Not mi_recordset.EOF

        Grid4.TextMatrix(i, 0) = Label43  'NoFolio
        Grid4.TextMatrix(i, 1) = Label8  'Nombre Empleado
        Grid4.TextMatrix(i, 2) = Label9  'Sucursal
        Grid4.TextMatrix(i, 3) = Label10  'Razon Social
        Grid4.TextMatrix(i, 4) = Label45  'PersonalId
        mi_recordset.MoveNext
        i = i + 1

    Wend
        
End Sub

Private Sub cmdEliminar_Click()

    If Not CierreProd(Text1.Text, mi_conexion, mi_recordset, Error) Then 'Valida si el pedido ha sido cerrado por producción
        If Not CierreExp(Text1.Text, mi_conexion, mi_recordset, Error) Or oUsuario.EditarPedCerradoPorExp Then 'Valida si el pedido ha sido cerrado por el departamento de expedientes
            
            If Text1.Text = "" Or cmdAgregar.Enabled = True Then
                MsgBox "Verifique que exista el No. de Pedido y que contenga datos", vbExclamation, "Aviso"
            Else
                NoPedido = Text1.Text

                If MsgBox("¿Esta seguro que desea eliminar el personal del pedido " & Text1.Text & "?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                
                    'Contraseña para poder eliminar un registro
                    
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
                    
                        'Eliminar registros de las tablas TPedXMod, TPedidosFac, TPersonalXCan, TPersonal, TConcentrados
                        
                        Elimina = "Execute EliminarPersonal1 '" & Text1 & "'"
                    
                        Error = False
                        registro = 0
                        Set mi_comando = Nothing
                        Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                    
                        If registro > 0 Then
                            MsgBox "Se ha eliminado el personal del pedido " & Text1.Text, Box_Informacion, "Eliminación de Personal"
                        End If
                    
                        cmdBuscar.Caption = "&Buscar"
                        cmdBuscar.Picture = Picture2.Picture
                        cmdBuscar.ToolTipText = "Buscar un Registro"
                        Text1.Text = ""
                        Text2 = ""
                        Text4 = ""
                        Grid4.Clear
                        Grid2.Clear
                        Combo1.Clear
                        Combo2.Clear
                        Grid2.Enabled = False
                        Grid2.Visible = False
                        InhabilitaControles
                        BotonesInicial
                        LimpiaControles
                    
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

Private Sub cmdCerrar_Click()
    mi_conexion.Close
    Unload Me
End Sub

Public Sub LlenaCombo1()
    'Procedimiento para llenar el combo con las Razones Sociales correspondientes
    
    Combo1.Clear
        
    Error = False
    Call usersesion.Consulta("Execute Consulta614 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)

    While Not mi_recordset.EOF

        Me.Combo1.AddItem mi_recordset("RazSocial").value
        mi_recordset.MoveNext

    Wend

End Sub

Public Sub Llenacombo2()
    'Procedimiento que llena el combo con las sucursales existentes
    
    Combo2.Clear
    
    Error = False
    Call usersesion.Consulta("Execute Consulta615 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)
    
    While Not mi_recordset.EOF

        Me.Combo2.AddItem mi_recordset("Sucursal").value
        mi_recordset.MoveNext

    Wend
    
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
    Me.Show
End Sub

