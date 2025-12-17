Attribute VB_Name = "mdlCodificacion"
Option Explicit

'Estas llaves se utilizan para Encriptar y Desencriptar las cadenas.

Private Const csPublicKey  As String = "<RSAKeyValue><Modulus>s73iQ8Q8WtUuZTTSmQRwk2FWlgdWQFuOxMvPfcGUL2iD/mvFlaYRhOuoWn0yILPJy+Q0nqR5W5e+mQHJ38YjUw==</Modulus><Exponent>AQAB</Exponent></RSAKeyValue>"

Private Const csPrivateKey As String = "<RSAKeyValue><Modulus>s73iQ8Q8WtUuZTTSmQRwk2FWlgdWQFuOxMvPfcGUL2iD/mvFlaYRhOuoWn0yILPJy+Q0nqR5W5e+mQHJ38YjUw==</Modulus><Exponent>AQAB</Exponent><P>wI0JeXxB3N1cOXf36Oh2zjTIJ6MZw2s26arES42++90=</P><Q>7vhONhMhl/7kK6TXEAZ2XLa/0IJqLBYxot3BVd1NAO8=</Q><DP>YVQpMN5NUH4YCviIOJOg0hS+A8Me17fPFwf5lxM8MYU=</DP><DQ>uDo9MXr2PxOGHA9srTIONdO9dKXV7D7/7StATU3ae4k=</DQ><InverseQ>Y93HYiJq/WIcJKeTrE8gg3N1JimPbrqUcPieo2eSOAg=</InverseQ><D>cCiaC01lmAyU0eR/UaqakOzZee8EHE7FrPm89S0ZSebxyMgG4ksotHuCDvgrimr1cu07cx4hxztSE0VWfVg3eQ==</D></RSAKeyValue>"

Dim oRsa                   As New ChilkatRsa

Dim oRsaDecryptor          As New ChilkatRsa

Dim oRsaEncryptor          As New ChilkatRsa

Dim vlUsePrivateKey        As Long

Dim vlSuccess              As Long

Public Function EncriptaCadena(psCadena As String) As String
    vlSuccess = oRsa.UnlockComponent(CK_KEY)

    If (vlSuccess <> 1) Then
        MsgBox "RSA component unlock failed"

        Exit Function

    End If
  
    '******************************************************
    'Para generar nuevas llaves. NO BORRAR ESTE CODIGO
    '
    '  success = rsa.GenerateKey(512)
    '  If (success <> 1) Then
    '      MsgBox rsa.LastErrorText
    '      Exit Function
    '  End If
    '
    '  privateKey = rsa.ExportPrivateKey()
    '  publicKey = rsa.ExportPublicKey()
    '
    '******************************************************

    oRsaEncryptor.EncodingMode = "md5"
    oRsaEncryptor.ImportPublicKey csPublicKey
  
    vlUsePrivateKey = 0
  
    EncriptaCadena = oRsaEncryptor.EncryptStringENC(psCadena, vlUsePrivateKey)
  
End Function

Public Function DesencriptaCadena(psCadena As String) As String
    vlSuccess = oRsa.UnlockComponent(CK_KEY)

    If (vlSuccess <> 1) Then
        MsgBox "RSA component unlock failed"

        Exit Function

    End If
  
    oRsaDecryptor.EncodingMode = "md5"
    oRsaDecryptor.ImportPrivateKey csPrivateKey
  
    vlUsePrivateKey = 1
  
    DesencriptaCadena = oRsaDecryptor.DecryptStringENC(psCadena, vlUsePrivateKey)
End Function
