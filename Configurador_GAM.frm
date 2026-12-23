VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Configurador_GAM 
   Caption         =   "GAM"
   ClientHeight    =   8960.001
   ClientLeft      =   -70
   ClientTop       =   -280
   ClientWidth     =   7900
   OleObjectBlob   =   "Configurador_GAM.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "Configurador_GAM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub UserForm_Initialize()
    'Tama?o de la ventana
    Me.Height = 570
    Me.Width = 932
     ' Centrar en la pantalla
    Me.StartUpPosition = 0  ' Manual, para poder controlar posici?n
    Me.Top = (Application.Height - Me.Height) / 2
    Me.Left = (Application.Width - Me.Width) / 2
    msgbox Dato1 
    if Dato1 = "01" then 
        Me.OptionButton1.Value = True
        Me.OptionButton7.Value = True
        Me.OptionButton9.Value = True
        Me.OptionButton10.Value = True
        Me.OptionButton12.Value = True

        Me.OptionButton27.Enabled = false
        Me.OptionButton28.Enabled = false
        Me.OptionButton29.Enabled = false
        Me.OptionButton30.Enabled = false
    elseif Dato1 = "02" then 
        Me.OptionButton27.Value = True
        Me.OptionButton28.Value = True
        Me.OptionButton28.Value = True
        Me.OptionButton30.Value = True

        Me.OptionButton1.Enabled = false
        Me.OptionButton2.Enabled = false
        Me.OptionButton3.Enabled = false
        Me.OptionButton4.Enabled = false
        Me.OptionButton5.Enabled = false
        Me.OptionButton12.Enabled = false
        Me.OptionButton13.Enabled = false
    end if
End Sub

Private Sub SetRef(ByVal isChecked As Boolean, _
                    ByRef refCtl As MSForms.Label, _
                    ByRef ctCtl As MSForms.Label, _
                    ByVal refValue As String, _
                    ByVal ctValue As String)
    If isChecked Then
        refCtl.Caption = refValue
        ctCtl.Caption = ctValue
    Else
        refCtl.Caption = ""
        ctCtl.Caption = ""
    End If
End Sub
'============= A)
    Private Sub OptionButton14_Click()
        SetRef OptionButton14.Value, Me.Rf2, Me.Ct2, "KIT-TH110-01", "1"
    End Sub
    Private Sub OptionButton15_Click()
        SetRef OptionButton15.Value, Me.Rf2, Me.Ct2, "", ""
    End Sub
'============= B)
    Private Sub OptionButton16_Click()
        SetRef OptionButton16.Value, Me.Rf3, Me.Ct3, "ZBRTT1", "1"
    End Sub
    Private Sub OptionButton17_Click()
        SetRef OptionButton17.Value, Me.Rf3, Me.Ct3, "", ""
    End Sub
'============= C)
    Private Sub OptionButton18_Click()
        SetRef OptionButton18.Value, Me.Rf4, Me.Ct4, "KIT-ZOCALO-400-SM6-24", "1"
    End Sub
    Private Sub OptionButton19_Click()
        SetRef OptionButton19.Value, Me.Rf4, Me.Ct4, "KIT-ZOCALO-600-SM6-24", "1"
    End Sub
    Private Sub OptionButton20_Click()
        SetRef OptionButton20.Value, Me.Rf4, Me.Ct4, "", ""
    End Sub
'============= 2)
    Private Sub OptionButton21_Click()
        if Dato1 = "01" then
            SetRef OptionButton21.Value, Me.Rf1, Me.Ct1, "SE-GAM-0-24KV", "1"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton21.Value, Me.Rf1, Me.Ct1, "SE-GAM-0-36KV", "1"
        end if 
    End Sub
    Private Sub OptionButton22_Click()
        if Dato1 = "01" then
            SetRef OptionButton22.Value, Me.Rf1, Me.Ct1, "SE-GAM-2-24KV", "1"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton22.Value, Me.Rf1, Me.Ct1, "SE-GAM-2-36KV", "1"
        end if 
    End Sub
    Private Sub OptionButton23_Click()
        if Dato1 = "01" then
            SetRef OptionButton23.Value, Me.Rf1, Me.Ct1, "SM61DAJHJ6Z7CGAM0", "1"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton23.Value, Me.Rf1, Me.Ct1, "SM62DA0DJ5R6BGAM0", "1"
        end if 
    End Sub
    Private Sub OptionButton24_Click()
        if Dato1 = "01" then
            SetRef OptionButton24.Value, Me.Rf1, Me.Ct1, "SM61G2JHJ6Z7CGAM2", "1"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton24.Value, Me.Rf1, Me.Ct1, "SM62G10DJ6R6BGAM2", "1"
        end if 
    End Sub
Private Sub Registar_Click()
    With ThisWorkbook.Sheets("FT GAM 24kV")
        '============= 1)
            If Me.OptionButton1.Value = True Then 'Voltaje nominal
                .Range("CZ32").Value = "17.5 kV"
            ElseIf Me.OptionButton2.Value = True Then
                .Range("CZ32").Value = "24 kV"
            ElseIf Me.OptionButton27.Value = True Then
                .Range("CZ32").Value = "36 kV"
            End If
        '============= 2)
            If Me.OptionButton3.Value = True Then 'Voltaje de operacion
                .Range("CZ36").Value = "11.4 kV"
            ElseIf Me.OptionButton4.Value = True Then
                .Range("CZ36").Value = "13.2  kV"
            ElseIf Me.OptionButton5.Value = True Then
                .Range("CZ36").Value = "13.8 kV"
            ElseIf Me.OptionButton28.Value = True Then
                .Range("CZ36").Value = "34,5 kV"
            End If
        '============= 3)
            If Me.OptionButton6.Value = True Then 'Corriente
                .Range("CZ40").Value = "630 A"
            ElseIf Me.OptionButton7.Value = True Then
                .Range("CZ40").Value = "1250 A"
            End If
        '============= 4)
            If Me.OptionButton8.Value = True Then 'corriente corto
                .Range("CZ52").Value = "20 kA/1s"
            ElseIf Me.OptionButton9.Value = True Then
                .Range("CZ52").Value = "25 kA/1S"
            End If
        '============= 6)
            If Me.OptionButton12.Value = True Then
                .Range("DA114").Value = "AC-AFL 12,5kA/1s"
            ElseIf Me.OptionButton13.Value = True Then
                .Range("DA114").Value = "IAC-AFLR 12,5kA/1s"
            ElseIf Me.OptionButton30.Value = True Then
                .Range("DA114").Value = "IAC-AFL 16kA/1s"
            ElseIf Me.OptionButton29.Value = True Then
                .Range("DA114").Value = "IAC-AFLR 116kA/1s"
            End If
        ' adicionales que no dependen de la seleccion 
            IF Dato1 = "01" then
                .Range("DA86").Value = "1600mm"
                .Range("DA86").Value = "375mm"
                .Range("DA86").Value = "1500mm"
                .Range("DA98").Value = "200KG"
            elseif Dato2 = "02" then 
                .Range("DA86").Value = "1600mm"
                .Range("DA86").Value = "375mm"
                .Range("DA86").Value = "1500mm"
                .Range("DA98").Value = "200KG"
            end if
        '============= Columna destino según posicion (H1=HE, H2=HG ... H9=HU)
            Dim nPos As Long, col As Long
            nPos = Val(Replace(UCase(CStr(posicion)), "H", ""))   'acepta 1..9 o "H1".."H9"
            If nPos < 1 Or nPos > 9 Then
                MsgBox "Valor de posición no válido: " & posicion, vbExclamation
                Exit Sub
            End If
            col = .Range("HE1").Column + (nPos - 1) * 2
        '============= A)
            If Me.OptionButton14.Value = True Then
                .Cells(153, col).Value = "Incluido"
            ElseIf Me.OptionButton15.Value = True Then
            .Cells(153, col).Value = "No Incluido"
            End If
        '============= B)
            If Me.OptionButton16.Value = True Then
                .Cells(154, col).Value = "Incluido"
            ElseIf Me.OptionButton17.Value = True Then
                .Cells(154, col).Value = "No Incluido"
            End If
        '============= C)
            If Me.OptionButton18.Value = True Then
                .Cells(166, col).Value = "Incluido"
            ElseIf Me.OptionButton19.Value = True Then 
                .Cells(166, col).Value = "No Incluido"
            End If
        '===== REFERENCIA
        .Cells(171, col).Value = Me.Rf1.Caption
    End With
    MsgBox "Datos Cargados a la ficha tecnica", vbInformation, "Aviso"
    Codigo_unifilar
    Oferta_Tecnica 
    'cerrar el formulario
    Unload Me
End Sub
Public Sub Codigo_unifilar()
    Dim codigo_GAM As String
    Dato2 = "01"
    If Me.OptionButton25.Value = True Then
        Dato3 = "02"
    ElseIf Me.OptionButton26.Value = True Then
        Dato3 = "01"
    End If
    If  Me.OptionButton21.Value = True Or Me.OptionButton22.Value = True Or Me.OptionButton23.Value = True Then
        Dato4 = "01"
    ElseIf  Me.OptionButton24.Value = True Then
        Dato4 = "02"
    End If
    codigo_GAM = "UN_" & Dato1 & Dato2 & Dato3 & Dato4
    If PosicionUnifilarActual = 0 Then
        MsgBox "No se ha definido la posicion (H1-H9) para este bloque.", vbExclamation
        Exit Sub
    End If
    Asignar_Posicion_Unifilar PosicionUnifilarActual, codigo_GAM, 17
    msgbox codigo_GAM
End Sub
Private Function HayActivoEnRango(desde As Integer, hasta As Integer) As Boolean
    Dim i As Integer
    For i = desde To hasta
        If Me.Controls("OptionButton" & i).Value = True Then
            HayActivoEnRango = True
            Exit Function
        End If
    Next i
    HayActivoEnRango = False
End Function
'========== Registrar en OFERTA TECNICA
Public Sub Oferta_Tecnica()
    Const TOTAL_REFS As Long = 4           ' Rf1 (celda) ... Rf4 (zocalo)
    Dim refs() As String, cants() As String, i As Long

    ReDim refs(1 To TOTAL_REFS)
    ReDim cants(1 To TOTAL_REFS)
    For i = 1 To TOTAL_REFS
        refs(i) = CaptionDe("Rf" & i)
        cants(i) = CaptionDe("Ct" & i)
    Next i

    ' Sin lineas por defecto: solo la celda + accesorios seleccionados
    RegistrarCeldaEnOferta DescripcionCelda(), refs, cants
End Sub
' Descripcion de la celda principal (fila n.1)
Private Function DescripcionCelda() As String
    Dim kV As String, amp As String, kA As String, Tipo as string

     If Me.OptionButton27.Value Then
        kV = "36kV"
    ElseIf Me.OptionButton2.Value Then
        kV = "24kV"
    Else
        kV = "17.5kV"
    End If
    amp = IIf(Me.OptionButton6.Value, "630A", "1250A")
    kA = IIf(Me.OptionButton8.Value, "20kA", "25kA")

    if Me.OptionButton21.Value Then
        Tipo = "sin barraje GAM-0 CTS "
    Elseif Me.OptionButton23.Value Then
        Tipo = "sin barraje tipo SM6 GAM-0 "
    Elseif Me.OptionButton22.Value Then
        Tipo = "con barraje GAM-2 CTS "
    Elseif Me.OptionButton24.Value Then
        Tipo = "con barraje tipo SM6 GAM-2 "
    End if 

    DescripcionCelda = "Celda Remonte de cables " & kV & ", " & amp & ", " & kA
End Function
' Lee el Caption de un control; si el control no existe devuelve ""
Private Function CaptionDe(ByVal nombre As String) As String
    On Error Resume Next
    CaptionDe = Trim$(Me.Controls(nombre).Caption)
End Function

    

