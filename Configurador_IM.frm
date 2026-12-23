VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Configurador_IM 
   ClientHeight    =   8960.001
   ClientLeft      =   -3100
   ClientTop       =   -420
   ClientWidth     =   7900
   OleObjectBlob   =   "Configurador_IM.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "Configurador_IM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub UserForm_Initialize()
    ' Tama�o de la ventana
    Me.Height = 650
    Me.Width = 932
     ' Centrar en la pantalla
    Me.StartUpPosition = 0  ' Manual, para poder controlar posici?n
    Me.Top = (Application.Height - Me.Height) / 2
    Me.Left = (Application.Width - Me.Width) / 2
   ' MsgBox Dato1

   ' If Resultado_IM = "1" Then
        IF Dato1 = "01" then
            Me.OptionButton1.Value = True
            Me.OptionButton7.Value = True
            Me.OptionButton9.Value = True
            Me.OptionButton10.Value = True
            Me.OptionButton12.Value = True
            Me.OptionButton15.Value = True
            Me.OptionButton17.Value = True
            Me.OptionButton19.Value = True
            Me.OptionButton23.Value = True
            Me.OptionButton25.Value = True
            Me.OptionButton27.Value = True
            Me.OptionButton30.Value = True
            Me.OptionButton66.Value = True ' conexion a al izquierda
            Me.Rf1.Caption = "SM61N3JHC6Z7CIMES"
            Me.Ct1.Caption = "1"
            Me.OptionButton69.Enabled = false
            Me.OptionButton70.Enabled = false
            Me.OptionButton71.Enabled = false
            Me.OptionButton72.Enabled = false
            Me.OptionButton73.Enabled = false
            Me.OptionButton74.Enabled = false
        ElseIf Dato1 = "02" Then 
            Me.OptionButton1.Value = false
            Me.OptionButton69.Value = True
            Me.OptionButton70.Value = True
            Me.OptionButton12.Enabled = false
            Me.OptionButton13.Enabled = false
            Me.OptionButton71.Value = True
            Me.OptionButton72.Value = True
            Me.OptionButton23.Value = false
            Me.OptionButton20.Enabled = false
            Me.OptionButton21.Enabled = false
            Me.OptionButton22.Enabled = false
            Me.OptionButton23.Enabled = false
            Me.OptionButton74.Value = True
            Me.Rf1.Caption = "SM62N70DC6Z7CIMES"
            Me.Ct1.Caption = "1"
            Me.OptionButton1.Enabled = false
            Me.OptionButton2.Enabled = false
            Me.OptionButton3.Enabled = false
            Me.OptionButton4.Enabled = false
            Me.OptionButton5.Enabled = false
            Me.OptionButton12.Enabled = false
            Me.OptionButton13.Enabled = false
            Me.OptionButton20.Enabled = false
            Me.OptionButton21.Enabled = false
            Me.OptionButton22.Enabled = false
            Me.OptionButton23.Enabled = false
        end if 
    'End If
    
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
        SetRef OptionButton14.Value, Me.Rf2, Me.Ct2, "KIT-CONT-B-01", "1"
    End Sub
    Private Sub OptionButton15_Click()
        SetRef OptionButton15.Value, Me.Rf2, Me.Ct2, "", ""
    End Sub
'============= B)
    Private Sub OptionButton16_Click()
        SetRef OptionButton16.Value, Me.Rf3, Me.Ct3, "KIT-TH110-01", "1"
    End Sub
    Private Sub OptionButton17_Click()
        SetRef OptionButton17.Value, Me.Rf3, Me.Ct3, "", ""
    End Sub
'============= C)
    Private Sub OptionButton18_Click()
        SetRef OptionButton18.Value, Me.Rf4, Me.Ct4, "ZBRTT1", "1"
    End Sub
    Private Sub OptionButton19_Click()
        SetRef OptionButton19.Value, Me.Rf4, Me.Ct4, "", ""
    End Sub
'============= D)
    Private Sub OptionButton20_Click()
        SetRef OptionButton20.Value, Me.Rf5, Me.Ct5, "VPI62403", "1"
    End Sub
    Private Sub OptionButton21_Click()
        SetRef OptionButton21.Value, Me.Rf5, Me.Ct5, "VPI62404", "1"
    End Sub
    Private Sub OptionButton22_Click()
        SetRef OptionButton22.Value, Me.Rf5, Me.Ct5, "VPI62405", "1"
    End Sub
    Private Sub OptionButton73_Click()
        SetRef OptionButton73.Value, Me.Rf5, Me.Ct5, "VPI62404", "1"
    End Sub
    Private Sub OptionButton23_Click()
        SetRef OptionButton23.Value, Me.Rf5, Me.Ct5, "", ""
    End Sub
    Private Sub OptionButton74_Click()
        SetRef OptionButton74.Value, Me.Rf5, Me.Ct5, "", ""
    End Sub
'============= E)
    Private Sub OptionButton24_Click()
        SetRef OptionButton24.Value, Me.Rf6, Me.Ct6, "GAB-CONT-MT", "1"
    End Sub
    Private Sub OptionButton25_Click()
        SetRef OptionButton25.Value, Me.Rf6, Me.Ct6, "", ""
    End Sub
'============= F)
    Private Sub OptionButton26_Click()
        SetRef OptionButton26.Value, Me.Rf7, Me.Ct7, "KIT-MCH-IM-120V", "1"
    End Sub
    Private Sub OptionButton27_Click()
        SetRef OptionButton27.Value, Me.Rf7, Me.Ct7, "", ""
    End Sub
'============= G)
    Private Sub OptionButton28_Click()
        SetRef OptionButton28.Value, Me.Rf8, Me.Ct8, "KIT-ZOCALO-400-SM6-24", "1"
    End Sub
    Private Sub OptionButton29_Click()
        SetRef OptionButton29.Value, Me.Rf8, Me.Ct8, "KIT-ZOCALO-600-SM6-24", "1"
    End Sub
    Private Sub OptionButton30_Click()
        SetRef OptionButton30.Value, Me.Rf8, Me.Ct8, "", ""
    End Sub
Private Sub Registar_Click()
    With ThisWorkbook.Sheets("FT IM")
        '============= 1)
            If Me.OptionButton1.Value = True Then 'Voltaje nominal
                .Range("CZ32").Value = "17.5 kV"
            ElseIf Me.OptionButton2.Value = True Then
                .Range("CZ32").Value = "24 kV"
            ElseIf Me.OptionButton69.Value = True Then
                .Range("CZ32").Value = "36 kV"
            End If
        '============= 2)
            If Me.OptionButton3.Value = True Then 'Voltaje de operacion
                .Range("CZ36").Value = "11.4 kV"
            ElseIf Me.OptionButton4.Value = True Then
                .Range("CZ36").Value = "13.2  kV"
            ElseIf Me.OptionButton5.Value = True Then
                .Range("CZ36").Value = "13.8 kV"
            ElseIf Me.OptionButton70.Value = True Then
                .Range("CZ36").Value = "34.5 kV"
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
            ElseIf Me.OptionButton71.Value = True Then
                .Range("DA114").Value = "IAC-AFL 16kA/1s"
            ElseIf Me.OptionButton72.Value = True Then
                .Range("DA114").Value = "IAC-AFLR 16kA/1s"
            End If
        '======ADICIONAL FUERA DE SELECCION 
            IF Dato1 = "01" then
                .Range("N9").Value = "Ficha técnica celda de proteccion IM 24KV"
                .Range("CZ56").value = "95KV"
                .Range("CZ68").value = "38KV"
                .Range("CZ68").value = "52KA"
                .Range("DA86").value = "1600mm"
                .Range("DA90").value = "375mm"
                .Range("DA94").value = "940mm"
                .Range("DA98").value = "120kg"
            ElseIf Dato1 = "02" Then
                .Range("N9").Value = "Ficha técnica celda de proteccion IM 36KV"
                .Range("CZ56").value = "170 KV"
                .Range("CZ68").value = "70 KV"
                .Range("CZ68").value = "41 KA"
                .Range("DA86").value = "2250 mm"
                .Range("DA90").value = "750 mm"
                .Range("DA94").value = "1400 mm"
                .Range("DA98").value = "310kg"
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
                .Cells(152, col).Value = "Incluido"
            ElseIf Me.OptionButton15.Value = True Then
                .Cells(152, col).Value = "No Incluido"
            End If
        '============= B)
            If Me.OptionButton16.Value = True Then
                .Cells(153, col).Value = "sensores TH110 x3"
            ElseIf Me.OptionButton17.Value = True Then
                .Cells(153, col).Value = "No Incluido"
            End If
        '============= C)
            If Me.OptionButton18.Value = True Then
                .Cells(154, col).Value = "Sensor CL110"
            ElseIf Me.OptionButton19.Value = True Then
                .Cells(154, col).Value = "No Incluido"
            End If
        '============= D)
            If Me.OptionButton20.Value = True Then
                .Cells(155, col).Value = "(2 - 4) KV"
            ElseIf Me.OptionButton21.Value = True Then
                .Cells(155, col).Value = "(3,4 - 6,3)KV"
            ElseIf Me.OptionButton22.Value = True Then
                .Cells(155, col).Value = "(4-8)KV"
            ElseIf Me.OptionButton23.Value = True Then
                .Cells(155, col).Value = "(9-17)kV"
            ElseIf Me.OptionButton73.Value = True Then
                .Cells(155, col).Value = "(13-24) kV"
            ElseIf Me.OptionButton74.Value = True Then
                .Cells(155, col).Value = "(26-50) Kv"
            End If
        '============= E)
            If Me.OptionButton24.Value = True Then
               .Cells(163, col).Value = "Incluido"
            ElseIf Me.OptionButton25.Value = True Then
               .Cells(163, col).Value = "No Incluido"
            End If
        '============= F)
            If Me.OptionButton26.Value = True Then
                .Cells(164, col).Value = "Motorizado 120VAC IM"
            ElseIf Me.OptionButton27.Value = True Then
                .Cells(164, col).Value = "No Incluido"
            End If
        '============= G)
            If Me.OptionButton28.Value = True Then
                .Cells(166, col).Value = "400mm"
            ElseIf Me.OptionButton29.Value = True Then
                .Cells(166, col).Value = "600mm" 
            ElseIf Me.OptionButton30.Value = True Then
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
    Dim codigo_IM As String
    
    Debug.Print "Dato1 al entrar: [" & Dato1 & "]"
    
    If Dato1 = "" Then
        MsgBox "Dato1 está vacío. Seleccione primero el tipo (SM624...).", vbExclamation
        Exit Sub
    End If

    Dato2 = "02"
    If Me.OptionButton17.Value = True Then
        Dato3 = "01"
    ElseIf Me.OptionButton16.Value = True Then
        Dato3 = "02"
    End If

    IF Me.OptionButton66.Value = True Then
        Dato4 = "01"
    ElseIf Me.OptionButton67.Value = True Then
        Dato4 = "02"
    ElseIf Me.OptionButton68.Value = True Then
        Dato4 = "03"
    Else
        Dato4 = ""
    End If

    if Me.OptionButton26.Value = True Then
        Dato5 = "02"
    elseif Me.OptionButton27.Value = True Then
        Dato5 = "01"
    end if 

    If PosicionUnifilarActual = 0 Then
        MsgBox "No se ha definido la posicion (H1-H9) para este bloque.", vbExclamation
        Exit Sub
    End If
    ' Ancho del bloque segun Dato1
    Dim anchoBloque As Long
    Select Case Dato1
        Case "01": anchoBloque = 17
        Case "02": anchoBloque = 34
        Case Else
            MsgBox "Dato1 no valido (" & Dato1 & "). No se puede determinar el ancho del bloque.", vbExclamation
            Exit Sub
    End Select
    codigo_IM = "UN_" & Dato1 & Dato2 & Dato3 & Dato4 & Dato5
    Asignar_Posicion_Unifilar PosicionUnifilarActual, codigo_IM, anchoBloque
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
    Const TOTAL_REFS As Long = 8           ' Rf1 (celda) ... Rf8 (zocalo)
    Dim refs() As String, cants() As String, i As Long

    ReDim refs(1 To TOTAL_REFS)
    ReDim cants(1 To TOTAL_REFS)
    For i = 1 To TOTAL_REFS
        refs(i) = CaptionDe("Rf" & i)
        cants(i) = CaptionDe("Ct" & i)
    Next i

    ' Sin lineas por defecto: solo la celda + accesorios seleccionados
    RegistrarCeldaEnOferta DescripcionCelda(), refs, cants, LineasPorDefecto()
End Sub

' Descripcion de la celda principal (fila n.1)
Private Function DescripcionCelda() As String
    Dim kV As String, amp As String, kA As String
    If Me.OptionButton69.Value Then
        kV = "36kV"
    ElseIf Me.OptionButton2.Value Then
        kV = "24kV"
    Else
        kV = "17.5kV"
    End If
    amp = IIf(Me.OptionButton7.Value, "630A", "1250A")
    kA = IIf(Me.OptionButton9.Value, "20kA", "25kA")

    DescripcionCelda = "Celda de proteccion tipo SM6 IM " & kV & ", " & amp & ", " & kA
End Function

' Lee el Caption de un control; si el control no existe devuelve ""
Private Function CaptionDe(ByVal nombre As String) As String
    On Error Resume Next
    CaptionDe = Trim$(Me.Controls(nombre).Caption)
End Function 
' Lineas de la configuracion por defecto que siguen activas (solo descripcion)
Private Function LineasPorDefecto() As Collection
    Dim c As New Collection
    IF Dato1 = "01" then
        If Me.OptionButton17.Value Then c.Add "3 Sensores TH110"
        If Me.OptionButton23.Value Then c.Add "Indicador de tensión Easergy VPIS (9-17) KV"
    elseif Dato1 = "02" then
        If Me.OptionButton17.Value Then c.Add "3 Sensores TH110"
        If Me.OptionButton74.Value Then c.Add "Indicador de tensión Easergy VPIS (26-50)kV"
    end if 
    Set LineasPorDefecto = c
End Function