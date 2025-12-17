VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form CALENDARIO 
   BackColor       =   &H00E0D3C5&
   Caption         =   "Calendario"
   ClientHeight    =   5070
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6720
   LinkTopic       =   "Form1"
   ScaleHeight     =   5070
   ScaleWidth      =   6720
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.TextBox txtYear 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   1
      EndProperty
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
      Left            =   120
      MaxLength       =   5
      TabIndex        =   7
      Top             =   360
      Width           =   1650
   End
   Begin VB.CommandButton cmdCalc 
      BackColor       =   &H00C6AC82&
      Caption         =   "Visualizar el calendario"
      Height          =   348
      Left            =   4800
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   120
      Width           =   1740
   End
   Begin VB.ComboBox cmbMonth 
      BackColor       =   &H00E0D3C5&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      ItemData        =   "frmprueba.frx":0000
      Left            =   120
      List            =   "frmprueba.frx":0002
      TabIndex        =   4
      Top             =   960
      Width           =   1650
   End
   Begin VB.CommandButton cmdToday 
      BackColor       =   &H00C6AC82&
      Caption         =   "Hoy"
      Height          =   300
      Left            =   5400
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   480
      Width           =   540
   End
   Begin VB.CommandButton cmdPrevMonth 
      BackColor       =   &H00C6AC82&
      Caption         =   "<<"
      Height          =   300
      Left            =   4800
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   480
      Width           =   540
   End
   Begin VB.CommandButton cmdNextMonth 
      BackColor       =   &H00C6AC82&
      Caption         =   ">>"
      Height          =   300
      Left            =   6000
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   480
      Width           =   540
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00C6AC82&
      Caption         =   "Salir"
      Height          =   396
      Left            =   4800
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   840
      Width           =   1740
   End
   Begin MSFlexGridLib.MSFlexGrid grdResult 
      Height          =   1545
      Left            =   120
      TabIndex        =   5
      Top             =   1320
      Width           =   6465
      _ExtentX        =   11404
      _ExtentY        =   2725
      _Version        =   393216
      Rows            =   4
      Cols            =   7
      FixedCols       =   0
      BackColor       =   15329769
      ForeColor       =   0
      BackColorFixed  =   10679033
      ForeColorFixed  =   15801612
      AllowBigSelection=   0   'False
      TextStyle       =   3
      FocusRect       =   2
      GridLines       =   2
      ScrollBars      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00D2D2D2&
      BackStyle       =   0  'Transparent
      Caption         =   "Introduce el año:"
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   120
      TabIndex        =   15
      Top             =   120
      Width           =   1620
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H00D2D2D2&
      BackStyle       =   0  'Transparent
      Caption         =   "Selecciona el mes:"
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   120
      TabIndex        =   14
      Top             =   720
      Width           =   1620
   End
   Begin VB.Label lblText 
      BackColor       =   &H00C6AC82&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Index           =   0
      Left            =   1920
      TabIndex        =   13
      Top             =   600
      Width           =   2715
   End
   Begin VB.Label lblText 
      BackColor       =   &H00C0BCC0&
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   390
      Index           =   1
      Left            =   1920
      TabIndex        =   12
      Top             =   960
      Width           =   2505
   End
   Begin VB.Label lblText 
      BackColor       =   &H00C0BCC0&
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   390
      Index           =   2
      Left            =   1920
      TabIndex        =   11
      Top             =   960
      Width           =   2505
   End
   Begin VB.Label lblText 
      BackColor       =   &H00C0BCC0&
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Index           =   3
      Left            =   765
      TabIndex        =   10
      Top             =   1710
      Width           =   2505
   End
   Begin VB.Label lblText 
      BackColor       =   &H00C0BCC0&
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Index           =   4
      Left            =   765
      TabIndex        =   9
      Top             =   1605
      Width           =   2505
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Label3"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   375
      Left            =   120
      TabIndex        =   8
      Top             =   3120
      Width           =   6495
   End
End
Attribute VB_Name = "CALENDARIO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const WEEKS As Integer = 6
Const DAYS_INWEEK As Integer = 7
Const REFORMATION_YEAR As Integer = 1582

Dim MonthAr(WEEKS - 1, DAYS_INWEEK - 1) As Integer


Private Sub cmbMonth_Click()
    cmdCalc.Enabled = True
End Sub



Private Sub cmdCalc_Click()
Dim year, Month, Day As Double
Dim Century As Double
Dim B, C, D, X As Double
Dim JulianDate As Double
Dim intNumDays As Integer
Dim blnBeforeReformat As Boolean

On Error Resume Next

blnBeforeReformat = False
year = txtYear.Text
Month = cmbMonth.ListIndex + 1  ' txtMonth.Text
Day = 1

If Month = 1 Or Month = 2 Then
year = year - 1
Month = Month + 12
End If

If CInt(txtYear.Text) < REFORMATION_YEAR Then
    If cmbMonth.ListIndex + 1 < 11 Then
        blnBeforeReformat = True
    End If
End If

If blnBeforeReformat = False Then
    Century = year / 100
    Century = Fix(Century)
    B = 2 - Century + Fix(Century / 4)
Else
    B = 0
End If

If year < 0 Then
    C = Fix((365.25 * year) - 0.75)
Else
    C = Fix(365.25 * year)
End If

D = Fix(30.6001 * (Month + 1))
JulianDate = B + C + D + Day + 1720994.5
X = (JulianDate + 1.5) / 7

Dim dan As Double
Dim intMaxDays As Integer

dan = X - Fix(X)
dan = dan * 7
dan = CLng(dan)

    ' Number of days in the month
    intMaxDays = _
    NumberDays((cmbMonth.ListIndex + 1), CInt(txtYear.Text))
  '  NumberDays(CInt(txtMonth.Text), CInt(txtYear.Text))  ' to find the number of days in a month

If intMaxDays = 0 Then
    Err.Number = 1
    ReportError ("Error calculating number of days in a month!")
Else
    If (CInt(txtYear.Text) = REFORMATION_YEAR And _
    (cmbMonth.ListIndex + 1) = 10) Then
        Call FillGregYear       ' special case: abolished days in 1582 year
    Else
        Call FillMonth(dan, intMaxDays)     ' fill array with days
    End If
    Call FillGrid(intMaxDays)
End If

Call DisplayText    ' Text in label
cmdCalc.Enabled = False

If Err.Number Then
    ReportError ("Error in cmbCalc_Click")
End If

End Sub

Private Sub FillMonth(DayNumber As Double, MaxDays As Integer)
    Dim I As Integer
    Dim j As Integer
    Dim blnFlag As Boolean
    Dim Day As Integer
    
    On Error Resume Next
    
    Day = 1 ' initial value
    
        
    For I = 0 To WEEKS - 1
        For j = 0 To DAYS_INWEEK - 1
             If (blnFlag = False And j < DayNumber) Then
                MonthAr(I, j) = 0
             Else
                blnFlag = True
                MonthAr(I, j) = Day   'DayNumber
                Day = Day + 1
                
                If Day > MaxDays Then   'All days already in the array
                    Exit For
                End If
            End If
        Next j
    Next I
 
 If Err.Number Then
    ReportError ("Error in FillMonth")
End If
    
End Sub

Private Sub cmdExit_Click()
    Unload Me
End Sub


Private Sub FillGrid(MaxDays As Integer)
 Dim I As Integer          ' counter
 Dim j As Integer
 Dim strText As String
 Dim strHeader As String
 Dim blnFlag As Boolean
 Dim N As Integer
 
    On Error Resume Next
   
    grdResult.Clear
    grdResult.Visible = False
     
   
    grdResult.Cols = 7
   ' to clear a grid before adding data
   ' otherwise it will have an empty
   ' the very first row
   grdResult.Rows = 1
   
   I = 0
   
    ' to clear the grid
    grdResult.Clear
    
    Do While (blnFlag = False)
        strText = ""
      For j = 0 To 6
         If MonthAr(I, j) = 0 Then
            strText = strText & "" & Chr(9)     ' make empty sell if the number = 0
         Else
            If MonthAr(I, j) = MaxDays Then
                strText = strText & MonthAr(I, j) & "" _
                & Chr(9)
                blnFlag = True
                Exit For
            Else
                strText = strText & MonthAr(I, j) & "" _
                & Chr(9)
            End If
         End If
      Next j
        
      grdResult.AddItem strText
      j = 0
      I = I + 1
    Loop
          
      ' the Headline for first column - "Number"
     strHeader = "<Dom|<Lun|<Mar|<Mié|<Jue|<Vie|>Sáb"
        
         With grdResult
            ' color of headings
            .BackColorFixed = RGB(161, 188, 190)
            .FormatString = strHeader
               'to highlight text in a sell
            .HighLight = flexHighlightAlways
           
            .Visible = True
            For N = 0 To 6
                .ColAlignment(N) = 2
                .ColWidth(N) = (grdResult.Width / 7)
            Next N
            
            For N = 0 To I
                .RowHeight(N) = 300
            Next N
               .Height = 1.03 * grdResult.RowHeight(0) * (I + 1)
         End With
      
    If Err.Number Then
    ReportError ("Error in FillGrid")
End If

End Sub

' function to calculate number of days in a month
Private Function NumberDays(Month As Integer, _
intYear As Integer) As Integer
Dim numD As Integer

Select Case Month
    Case 1, 3, 5, 7, 8, 10, 12: numD = 31

    Case 4, 6, 9, 11: numD = 30

    Case 2: numD = February(intYear)  ' Find number of days for Febr

    Case Else: numD = 0 ' error

End Select

NumberDays = numD

End Function

    ' calculate number of days in February
Private Function February(year As Integer) As Integer
    Dim number_days As Integer
    
    If (year < REFORMATION_YEAR) Then
            ' Leap year at Julian Calendar
      If (year Mod 4 = 0) Then
         number_days = 29
      Else
         number_days = 28
      End If
   Else
   
       If (year Mod 4 = 0 And year Mod 100 <> 0) Then 'Common leap year
          number_days = 29
       ElseIf (year Mod 4 = 0 And year Mod 100 = 0 And (year Mod 400) = 0) Then
         number_days = 29
       Else
         number_days = 28   'Not a leap year
       End If
   End If
   
   February = number_days
End Function

    ' special case - 1582 year
Private Function FillGregYear()
    
    
    Dim I As Integer
    Dim j As Integer
    Dim count As Integer
    Dim start As Integer
      
    count = 1
    start = 1    ' First day: Monday

   For I = 0 To WEEKS - 1      ' count <=31; i++)
   
      For j = start To DAYS_INWEEK - 1 ' count <=31; j++)
         If (count = 5) Then
            count = 15      ' Skip abolished days
         End If
         
         MonthAr(I, j) = count
         
         If count >= 31 Then
            Exit For
         End If
         
         count = count + 1
      Next j
      
      start = 0
      
      If count > 31 Then
            Exit For
      End If
      
   Next I
   
End Function

Private Sub cmdNextMonth_Click()
    If cmbMonth.ListIndex < cmbMonth.ListCount - 1 Then
        cmbMonth.ListIndex = cmbMonth.ListIndex + 1
        cmdCalc_Click
    Else
        cmbMonth.ListIndex = 0
        txtYear.Text = CLng(txtYear.Text) + 1
        cmdCalc_Click
        
        If CLng(txtYear.Text) > 9999 Then
            txtYear.Text = 9999
            cmdCalc_Click
        End If
    End If
End Sub

Private Sub cmdPrevMonth_Click()
    
    If cmbMonth.ListIndex > 0 Then
        cmbMonth.ListIndex = cmbMonth.ListIndex - 1
        cmdCalc_Click
    Else
        cmbMonth.ListIndex = cmbMonth.ListCount - 1
        txtYear.Text = CLng(txtYear.Text) - 1
        cmdCalc_Click
        
        If CLng(txtYear.Text) < -4172 Then
            txtYear.Text = -4172
            cmdCalc_Click
        End If
    End If
End Sub

Private Sub cmdToday_Click()
    Call Today
End Sub

Private Sub Form_Load()
    lblText(1).Left = lblText(0).Left + 23
    lblText(1).Top = lblText(0).Top + 23
    lblText(2).Left = lblText(0).Left
    lblText(2).Top = lblText(0).Top
    lblText(4).Left = lblText(2).Left + 22
    lblText(4).Top = lblText(2).Top + 22
    lblText(3).Left = lblText(4).Left + 15
    lblText(3).Top = lblText(4).Top + 15
    FillCombo   ' Month names in Combo
    Call Today
End Sub



Private Sub grdResult_Click()
Dim fecha As Date
Dim dias As Integer
If grdResult.TextMatrix(grdResult.Row, grdResult.Col) <> "" Then
    dias = grdResult.TextMatrix(grdResult.Row, grdResult.Col)
    fecha = Format$(dias & "/" & cmbMonth & "/" & txtYear)
    Label3 = Format$(fecha, "long date")
Else
    Label3 = ""
End If
End Sub

Private Sub txtYear_Change()
    If txtYear.Text = "" Or txtYear.Text = "-" Then
        cmdCalc.Enabled = False
    Else
        If (CLng(txtYear.Text) > 9999 Or CLng(txtYear.Text) < -4172) Then
            cmdCalc.Enabled = False
        Else
            cmdCalc.Enabled = True
        End If
    End If
End Sub

Private Sub txtYear_GotFocus()
     HighlightText txtYear
End Sub

Private Sub txtYear_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = Asc("-") And txtYear.SelStart > 0 Then KeyAscii = 0
    If KeyAscii = Asc("-") Or KeyAscii = vbKeyBack Then Exit Sub
    If Not (IsNumeric(Chr(KeyAscii))) Then KeyAscii = 0
End Sub

    
    ' displaying todays date
Public Sub Today()
    txtYear.Text = CStr(year(Now))
    cmbMonth.ListIndex = CStr(Month(Now)) - 1
    cmdCalc_Click
End Sub

Private Sub DisplayText()
    Dim I As Integer
    
    For I = 0 To 4
        lblText(I).Caption = cmbMonth.Text & ", " & txtYear.Text
    Next I
    
End Sub

Private Sub FillCombo()
    cmbMonth.AddItem "Enero"
    cmbMonth.AddItem "Febrero"
    cmbMonth.AddItem "Marzo"
    cmbMonth.AddItem "Abril"
    cmbMonth.AddItem "Mayo"
    cmbMonth.AddItem "Junio"
    cmbMonth.AddItem "Julio"
    cmbMonth.AddItem "Agosto"
    cmbMonth.AddItem "Septiembre"
    cmbMonth.AddItem "Octubre"
    cmbMonth.AddItem "Noviembre"
    cmbMonth.AddItem "Diciembre"
End Sub

