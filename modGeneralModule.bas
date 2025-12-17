Attribute VB_Name = "modGeneralModule"
Option Explicit

Public Function DigitsOnly(KeyAscii As Integer, Optional bWarn)
    '**************************************************************************
    ' Description:    Checks user input and rejects all but digits and
    '                 backspace (for editing).
    ' Parameters in:  KeyAscii, the key pressed by the user
    '                 bWarn, if True beeps if key rejected.  Defaults to false.
    ' Parameters out: KeyAscii, possibly modified if the key is to be
    '                 rejected.
    ' Comment:        Call from the KeyPress event for a text box where only integers
    '                 are acceptable.
    '**************************************************************************
    ' I renamed from Sub to function
 
    Select Case KeyAscii

        Case Asc("0") To Asc("9")
            DigitsOnly = KeyAscii

        Case vbKeyBack
            DigitsOnly = KeyAscii

        Case Else
            'KeyAscii = 0
            Beep
    End Select
    
    ' Warn user if required
    WarnUser KeyAscii, bWarn
    
End Function

'Public Sub NumbersOnly(txtControl As Control, KeyAscii As Integer, _
'                                                Optional bWarn)

Public Function NumbersOnly(txtControl As Control, KeyAscii As Integer, Optional bWarn)

    '**************************************************************************
    ' Description:    Checks user input and rejects all but digits and
    '                 backspace (for editing).  Allows 1 decimal point.
    ' Parameters in:  txtControl the TextBox (or other control with a Text property)
    '                 being checked
    '                 KeyAscii, the key pressed by the user
    '                 bWarn, if True beeps if key rejected.  Defaults to false.
    ' Parameters out: KeyAscii, possibly modified if the key is to be
    '                 rejected.
    ' Comment:        Call from the KeyPress event for a text box where numbers
    '                 are acceptable.
    '**************************************************************************
    If KeyAscii = Asc(".") Then

        ' ONE decimal point is allowed - but that is all.
        On Error Resume Next

        ' This wiill fail if control has no text property
        If InStr(txtControl, ".") <> 0 Then
            'KeyAscii = 0
            Beep
            ' Warn user if required
            WarnUser KeyAscii, bWarn
        Else
            NumbersOnly = KeyAscii
        End If

    Else
        ' Otherwise just call DigitsOnly
        NumbersOnly = DigitsOnly(KeyAscii, bWarn)
    End If
    
End Function

Public Sub PasteOnlyNumbers(txtControl As Control, _
                            KeyCode As Integer, _
                            Shift As Integer, _
                            Optional bWarn)
    '**************************************************************************
    ' Description:    Checks to see if data to be pasted to a text box
    '                 is valid.  If not, cancels the key stroke.
    ' Parameters in:  txtControl the TextBox (or other control with a Text property)
    '                 being checked
    '                 KeyCode, Shift - as passed to KeyDown event.
    '                 bWarn, if True beeps if action rejected.  Defaults to false.
    ' Parameters out: KeyCode As Integer
    ' Comment:        Call from the KeyDown event for a text box where only integers
    '                 are acceptable.
    '**************************************************************************
  
    ' Is the user pressing Shift Insert?
    If KeyCode = vbKeyInsert And (Shift And vbShiftMask) = vbShiftMask Then

        ' Yes! Check the clipboard.  Decimal point may be allowed - check first.
        On Error Resume Next

        ' This wiill fail if control has no text property
        If InvalidCharOnClipboard(DecimalPointAllowed(txtControl)) Then
            KeyCode = 0
            WarnUser KeyCode, bWarn
        End If
    End If

End Sub

Public Sub PasteOnlyDigits(KeyCode As Integer, Shift As Integer, Optional bWarn)
    '**************************************************************************
    ' Description:    Checks to see if data to be pasted to a text box
    '                 is valid.  If not, cancels the key stroke.
    ' Parameters in:  KeyCode, Shift - as passed to KeyDown event.
    '                 bWarn, if True beeps if action rejected.  Defaults to false.
    ' Parameters out: KeyCode As Integer
    ' Comment:        Call from the KeyDown event for a text box where only integers
    '                 are acceptable.
    '**************************************************************************
  
    ' Is the user pressing Shift Insert?
    If KeyCode = vbKeyInsert And (Shift And vbShiftMask) = vbShiftMask Then

        ' Yes! Check the clipboard.
        ' Yes! Check the clipboard.
        If InvalidCharOnClipboard(False) Then ' Decimal point not allowed
            KeyCode = 0
            WarnUser KeyCode, bWarn
        End If
    
    End If

End Sub

Private Function InvalidCharOnClipboard(bDPOK As Boolean) As Boolean

    ' Purpose:   Checks text on the clipboard to see if it contains any
    '            invalid characters.  Digits are valid, text is not.
    ' Params in: bDPOK, if True, ONE decimal point is OK.  If false, decimal
    '            points are not valid.
    ' Returns:   True if it finds any invalid character, OR if there is no
    '            text on the clipboard
    '******************************************************************************
    On Error Resume Next
    
    If Clipboard.GetFormat(vbCFText) Then

        Dim ClipText$, i%

        Dim ErrCode As Boolean
        
        ClipText$ = Clipboard.GetText(vbCFText)
        
        ' Is the text numeric?  Allow only digits or possibly a decimal point
        Do
            i = i + 1

            Select Case Mid$(ClipText$, i, 1)

                Case "0" To "9"

                Case "."

                    If bDPOK Then
                        bDPOK = False  ' One decimal point found - any more are not valid
                    Else
                        ErrCode = True
                    End If

                Case Else
                    ErrCode = True
            End Select

        Loop Until i = Len(ClipText$) Or ErrCode = True

        InvalidCharOnClipboard = ErrCode  ' True if an error
    Else
        InvalidCharOnClipboard = True ' No text at all
    End If

End Function

Private Sub WarnUser(Code%, Optional bWarn)
    ' Purpose:   Warns user of code is zero, if bWarn is true
    ' Params in: Code%, may be KeyAscii or KeyCode parameter.
    '            bWarn, defaults to False. If true, user wants a beep
    '***************************************************************************

    If Not IsMissing(bWarn) Then
        If bWarn And Code = 0 Then Beep
    End If

End Sub

Private Function DecimalPointAllowed(txtControl As Control)
    ' Purpose:   Checks to see if a decimal point may be inserted in the text
    '            of a text box
    ' Params in: txtControl the TextBox (or other control with a Text property)
    ' Returns:   True if the decimal point is allowed
    ' Comment:   Decimal point acceptable if there is no point there already, or if
    '            an existing point is highlighted and will be replaced by pasting.
    '            Used by PasteOnlyNumbers
    '********************************************************************************

    Dim Pos%
    
    DecimalPointAllowed = True ' Defaults to being allowed
    
    On Error Resume Next

    ' This wiill fail if control has no text property
    Pos% = InStr(txtControl.Text, ".")
    
    If Err.Number = 0 Then
        If Pos% > 0 Then
            If txtControl.SelLength = 0 Or Pos <= txtControl.SelStart Or Pos > (txtControl.SelStart + txtControl.SelLength) Then
                DecimalPointAllowed = False ' Decimal point NOT in selected area
            End If
        End If

    Else
        DecimalPointAllowed = False
    End If
    
End Function

Public Sub HighlightText(txtBox As Control)
    ' Purpose   :  Highlights all the text in a text box
    ' Params in :  txtBox, a text box
    '**********************************************************************
    
    On Error Resume Next

    ' If control does not have a text property this will
    ' not work!
    txtBox.SelStart = 0
    txtBox.SelLength = Len(txtBox.Text)
    
End Sub

Public Function Only_Number(intParameter As Integer) As Integer
    
    If InStr("1234567890" & Chr(8), Chr(intParameter)) > 0 Then
        Only_Number = intParameter
    Else
        Only_Number = 0
    End If

End Function

