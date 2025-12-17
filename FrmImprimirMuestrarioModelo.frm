VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form FrmImprimirMuestrarioModelo 
   Caption         =   "Existencias de Muestrario"
   ClientHeight    =   4185
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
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
   ScaleHeight     =   4185
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frm2 
      Caption         =   "Selecciona el rango de Telas"
      Height          =   1395
      Left            =   360
      TabIndex        =   8
      Top             =   2220
      Width           =   3975
      Begin VB.ComboBox CmbTelaF 
         BackColor       =   &H00FFFFC0&
         Height          =   315
         Left            =   2100
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   420
         Width           =   1635
      End
      Begin VB.CommandButton BtnTela 
         Caption         =   "Generar Reporte por Clave de Tela"
         Height          =   480
         Left            =   660
         TabIndex        =   5
         Top             =   840
         Width           =   2670
      End
      Begin VB.ComboBox CmbTela 
         BackColor       =   &H00FFFFC0&
         Height          =   315
         Left            =   180
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   420
         Width           =   1755
      End
   End
   Begin VB.Frame Frm1 
      Caption         =   "Selecciona el rango de Modelos"
      Height          =   1635
      Left            =   360
      TabIndex        =   6
      Top             =   360
      Width           =   3975
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   195
         Index           =   0
         Left            =   540
         OleObjectBlob   =   "FrmImprimirMuestrarioModelo.frx":0000
         TabIndex        =   9
         Top             =   360
         Width           =   1095
      End
      Begin VB.ComboBox CmbModeloF 
         BackColor       =   &H00FFFFC0&
         Height          =   315
         Left            =   2100
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   600
         Width           =   1695
      End
      Begin VB.CommandButton BtnImprimirMod 
         Caption         =   "Generar Reporte por Modelo"
         Height          =   495
         Left            =   780
         TabIndex        =   2
         Top             =   1020
         Width           =   2475
      End
      Begin VB.ComboBox CmbModelo 
         BackColor       =   &H00FFFFC0&
         Height          =   315
         Left            =   180
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   600
         Width           =   1695
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   195
         Index           =   1
         Left            =   2520
         OleObjectBlob   =   "FrmImprimirMuestrarioModelo.frx":007A
         TabIndex        =   10
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.CommandButton BtnCerrar 
      Caption         =   "Cerrar"
      Height          =   360
      Left            =   3300
      TabIndex        =   7
      Top             =   3720
      Width           =   990
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   600
      OleObjectBlob   =   "FrmImprimirMuestrarioModelo.frx":00F0
      Top             =   3660
   End
   Begin ActiveResizer.SSResizer SSResizer1 
      Left            =   60
      Top             =   3660
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   4680
      DesignHeight    =   4185
   End
End
Attribute VB_Name = "FrmImprimirMuestrarioModelo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long
Private Const CB_FINDSTRING = &H14C
Private Const CB_ERR = (-1)
Private m_bEditFromCode As Boolean
Dim usersesion   As New Procesos
Dim mi_conexion  As ADODB.Connection
Dim mi_recordset As ADODB.Recordset
Dim Query        As String
Dim mi_comando   As Command
Dim Error        As Boolean
Dim registro     As Integer
Dim vnNumAgente  As Integer
Dim ModeloI As String
Dim ModeloF As String
Dim TelaI As String
Dim TelaF As String

Private Sub BtnCerrar_Click()
Unload Me
End Sub

Private Sub BtnImprimirMod_Click()
Dim vsparametros As String
ModeloI = CmbModelo.ItemData(CmbModelo.ListIndex)
ModeloF = CmbModeloF.ItemData(CmbModeloF.ListIndex)
If ModeloI > ModeloF Then
MsgBox "La Tela inicial es mayor a la Tela final, corrige el rango de selección", Box_Exclamacion, "UNIFORMES ALTIMA"
Exit Sub

End If

    vsparametros = "'" & ModeloI & "', '" & ModeloF & "'"
  
    Call ImprimirDocumento(Me, 92, vsparametros)


End Sub
Private Sub BtnTela_Click()
Dim vsparametros As String

TelaI = CmbTela.Text
TelaF = CmbTelaF.Text

If TelaI > TelaF Then
MsgBox "El modelo inicial es mayor al modelo final, corrige el rango de selección", Box_Exclamacion, "UNIFORMES ALTIMA"
Exit Sub

End If

    vsparametros = "'" & TelaI & "', '" & TelaF & "'"
  
    Call ImprimirDocumento(Me, 93, vsparametros)
End Sub



Private Sub CmbModelo_Change()
 'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long
    Dim strPartial As String, strTotal As String

    If CmbModelo <> "" Then

        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False
            Exit Sub
        End If

        With CmbModelo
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

            Else
                MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With

    End If

End Sub

Private Sub CmbModeloF_Change()
 'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long
    Dim strPartial As String, strTotal As String

    If CmbModeloF <> "" Then

        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False
            Exit Sub
        End If

        With CmbModeloF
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

            Else
                MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With

    End If

End Sub

Private Sub CmbTela_Change()
 'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long
    Dim strPartial As String, strTotal As String

    If CmbTela <> "" Then

        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False
            Exit Sub
        End If

        With CmbTela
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

            Else
                MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With

    End If

End Sub

Private Sub CmbTelaF_Change()
 'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long
    Dim strPartial As String, strTotal As String

    If CmbTelaF <> "" Then

        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False
            Exit Sub
        End If

        With CmbTelaF
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'Privatefound, append unmatched characters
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

            Else
                MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With

    End If

End Sub

Private Sub Form_Load()
    If CompruebaError Then
        On Error GoTo EtiquetaError
    End If
    Aplicar_skin Me
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
    Call LlenaModelosM
    Call LlenaModelosMF
    Call LlenaTelaM
    Call LlenaTelaMF
    Exit Sub
EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
End Sub

Private Sub LlenaModelosM()
    xQuery = "Execute ComboModeloM"
  
    With CmbModelo
        .Clear
    
        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)

   
        
        If Not mi_recordset.EOF Then
        
            Do While Not mi_recordset.EOF
                .AddItem Trim$(mi_recordset.Fields("Modelo"))
              .ItemData(.NewIndex) = mi_recordset.Fields("Modelo")

                mi_recordset.MoveNext
            Loop

        End If
        mi_recordset.Close
        Set mi_recordset = Nothing
       CmbModelo.ListIndex = 0
        
    End With

End Sub

Private Sub LlenaModelosMF()
    xQuery = "Execute ComboModeloM"
  
    With CmbModeloF
        .Clear
    
        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)
        
        ''.AddItem "TODOS"
        ''.ItemData(.NewIndex) = 0
   
        
        If Not mi_recordset.EOF Then
        
            Do While Not mi_recordset.EOF
                .AddItem Trim$(mi_recordset.Fields("Modelo"))
              .ItemData(.NewIndex) = mi_recordset.Fields("Modelo")

                mi_recordset.MoveNext
            Loop

        End If
        mi_recordset.Close
        Set mi_recordset = Nothing
       CmbModeloF.ListIndex = 0
        
    End With

End Sub

Private Sub LlenaTelaM()
    xQuery = "Execute ComboTelaM"
  
    With CmbTela
        .Clear
    
        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)

        If Not mi_recordset.EOF Then
        
            Do While Not mi_recordset.EOF
                .AddItem Trim$(mi_recordset.Fields("TELA"))
                ''.ItemData(.NewIndex) = mi_recordset.Fields("TELA")

                mi_recordset.MoveNext
            Loop

        End If

        mi_recordset.Close
        Set mi_recordset = Nothing
        CmbTela.ListIndex = 0
        
    End With

End Sub

Private Sub LlenaTelaMF()
    xQuery = "Execute ComboTelaM"
  
    With CmbTelaF
        .Clear
    
        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)

        If Not mi_recordset.EOF Then
        
            Do While Not mi_recordset.EOF
                .AddItem Trim$(mi_recordset.Fields("TELA"))
                ''.ItemData(.NewIndex) = mi_recordset.Fields("TELA")

                mi_recordset.MoveNext
            Loop

        End If

        mi_recordset.Close
        Set mi_recordset = Nothing
        CmbTelaF.ListIndex = 0
        
    End With

End Sub

