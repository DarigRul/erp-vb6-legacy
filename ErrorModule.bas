Attribute VB_Name = "ErrorModule"
Option Explicit

Public Function ErrorFree(Optional UserCaption)
    '**************************************************************************
    ' Description  : Returns True if there is NO error,
    '                False otherwise.
    ' Parameters   : UserCaption - optional caption which user wants
    ' Comments     : Opposite logic to ReportError!
    '**************************************************************************

    ErrorFree = Not ReportError(UserCaption)
   
End Function

Public Function ReportError(Optional UserCaption)
    '**************************************************************************
    ' Description : Returns True if there is an error message,
    '               False otherwise.
    ' Parameters  : UserCaption - optional caption which user wants
    ' Comments    : Displays the error message in a dialog box, based on
    '               Err.Description
    '**************************************************************************
    
    ' If an error condition exists, Err.Number will be non zero
    If Err.Number Then
        ReportError = True  ' An error is to be reported

        Dim Caption$

        If IsMissing(UserCaption) Then
            ' No user supplied caption - default caption is the error number
            Caption$ = "ERROR # " & Str$(Err.Number)
        Else
            ' Optional parameters have to be variants.  Convert to a string
            Caption$ = CStr(UserCaption) & "ERROR # " & Str$(Err.Number)
        End If
        
        If Err.Number <> 32755 Then
            ' Display the error dialogue box
            MsgBox Err.Description, vbCritical, Caption$
        End If

    Else
        ReportError = False  ' No errors
    End If

End Function

