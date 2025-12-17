Attribute VB_Name = "Skin"

Public Sub Aplicar_skin(ByVal Formulario As Form)

    Formulario.Skin1.LoadSkin App.path & "\KOZ.skn"
    Formulario.Skin1.ApplySkin Formulario.hwnd
End Sub

