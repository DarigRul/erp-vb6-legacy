Attribute VB_Name = "Mail"

Private poSendMail  As vbSendMail.clsSendMail

Private FinDelEnvio As Boolean

Public Sub EnviarEmail(pRemitente As String, _
                       pDisplayRemitente As String, _
                       pDestinatario As String, _
                       pConCopia As String, _
                       pTitulo As String, _
                       pMensaje As String, _
                       pArchivoAdjunto As String)
    
    Set poSendMail = New vbSendMail.clsSendMail
    FinDelEnvio = False

    With poSendMail

        ' **************************************************************************
        ' Optional properties for sending email, but these should be set first
        ' if you are going to use them
        ' **************************************************************************

        .SMTPHostValidation = VALIDATE_NONE         ' Optional, default = VALIDATE_HOST_DNS
        .EmailAddressValidation = VALIDATE_SYNTAX   ' Optional, default = VALIDATE_SYNTAX
        .Delimiter = ";"                            ' Optional, default = ";" (semicolon)

        ' **************************************************************************
        ' Basic properties for sending email
        ' **************************************************************************
        
        .SMTPHost = "mail.uniformes-altima.com.mx"   ' Required the fist time, optional thereafter
        .From = pRemitente                           ' Required the fist time, optional thereafter
        .FromDisplayName = pDisplayRemitente          ' Optional, saved after first use
        .Recipient = pDestinatario & pConCopia    ' Required, separate multiple entries with delimiter character
        
        '.RecipientDisplayName = txtToName.Text     ' Optional, separate multiple entries with delimiter character
        '.CcRecipient = pConCopia                       ' Optional, separate multiple entries with delimiter character
        '.CcDisplayName = txtCcName                 ' Optional, separate multiple entries with delimiter character
        '.BccRecipient = txtBcc                     ' Optional, separate multiple entries with delimiter character
        '.ReplyToAddress = txtFrom.Text             ' Optional, used when different than 'From' address
        
        .Subject = pTitulo                          ' Optional
        .Message = pMensaje                         ' Optional
        .Attachment = pArchivoAdjunto               ' Optional, separate multiple entries with delimiter character

        ' **************************************************************************
        ' Additional Optional properties, use as required by your application / environment
        ' **************************************************************************
        
        '        .AsHTML = False                             ' Optional, default = FALSE, send mail as html or plain text
        '        .ContentBase = ""                           ' Optional, default = Null String, reference base for embedded links
        '        .EncodeType = MIME_ENCODE                   ' Optional, default = MIME_ENCODE
        '        '.Priority = PRIORITY_NORMAL                ' Optional, default = PRIORITY_NORMAL
        '        .Receipt = False                            ' Optional, default = FALSE
        .UseAuthentication = True                    ' SMTP autentificado          ' Optional, default = FALSE
        '        .UsePopAuthentication = False               ' Optional, default = FALSE
        .UserName = "notificaciones@uniformes-altima.com.mx" ' Optional, default = Null String
        '.Password = "K3*=t_{a[4_k"
        
        .Password = "noti@altima"                       ' Optional, default = Null String, value is NOT saved
        '        .POP3Host = ""
        '        .MaxRecipients = 100                        ' Optional, default = 100, recipient count before error is raised
        
        ' **************************************************************************
        ' Advanced Properties, change only if you have a good reason to do so.
        ' **************************************************************************
        
        ' .ConnectTimeout = 10                      ' Optional, default = 10
        ' .ConnectRetry = 5                         ' Optional, default = 5
        ' .MessageTimeout = 60                      ' Optional, default = 60
        ' .PersistentSettings = True                ' Optional, default = TRUE
        .SMTPPort = 26                            ' Optional, default = 25

        ' **************************************************************************
        ' OK, all of the properties are set, send the email...
        ' **************************************************************************
        
        ' .Connect                                  ' Optional, use when sending bulk mail
        .send                                       ' Required
        ' .Disconnect                               ' Optional, use when sending bulk mail
    End With
    
    'Espera a que termine
    '    While Not FinDelEnvio
    '        DoEvents
    '    Wend
    
    poSendMail.Disconnect
    'pausa (1)
End Sub

