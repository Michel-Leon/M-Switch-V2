VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Configurador_QM 
   Caption         =   "QM"
   ClientHeight    =   4740
   ClientLeft      =   -460
   ClientTop       =   -120
   ClientWidth     =   5260
   OleObjectBlob   =   "Configurador_QM.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "Configurador_QM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False



Private Sub UserForm_Initialize()
    'Tama?o de la ventana
    Me.Height = 700
    Me.Width = 932
     ' Centrar en la pantalla
    Me.StartUpPosition = 0  ' Manual, para poder controlar posici?n
    Me.Top = (Application.Height - Me.Height) / 2
    Me.Left = (Application.Width - Me.Width) / 2
    'msgbox Dato1
    if Dato1 = "01" THEN  
        Me.OptionButton1.Value = True
        Me.OptionButton7.Value = True
        Me.OptionButton9.Value = True
        Me.OptionButton10.Value = True
        Me.OptionButton12.Value = True
        Me.OptionButton15.Value = True
        Me.OptionButton17.Value = True
        Me.OptionButton19.Value = True
        Me.OptionButton23.Value = True
        Me.OptionButton45.Value = True
        Me.OptionButton39.Value = True
        Me.OptionButton41.Value = True
        Me.OptionButton44.Value = True
        Me.OptionButton45.Value = True
        Me.OptionButton66.Value = True
        Me.Rf1.Caption = "SM61Q3JHH6Z7CQMES"
        Me.Ct1.Caption = "1"
        Me.OptionButton81.Enabled = false
        Me.OptionButton82.Enabled = false
        Me.OptionButton83.Enabled = false
        Me.OptionButton84.Enabled = false
        Me.OptionButton85.Enabled = false
        Me.OptionButton86.Enabled = false
        Me.OptionButton87.Enabled = false
        'CAMBIAR CAPTION E)
        Me.OptionButton24.Caption = "6.3 Amp 10-24kV"
        Me.OptionButton25.Caption = "10 Amp 10-24kV"
        Me.OptionButton26.Caption = "16 Amp 10-24kV"
        Me.OptionButton27.Caption = "20 Amp 10-24kV"
        Me.OptionButton28.Caption = "25 Amp 10-24kV"
        Me.OptionButton29.Caption = "31,5 Amp 10-24kV"
        Me.OptionButton30.Caption = "40 Amp 10-24kV"
        Me.OptionButton31.Caption = "50 Amp 10-24kV"
        Me.OptionButton32.Caption = "63 Amp 10-24kV"
        Me.OptionButton33.Caption = "80 Amp 10-24kV"
        Me.OptionButton34.Caption = "100 Amp 10-24kV"
        Me.OptionButton35.Caption = "125 Amp 10-24kV"
        Me.OptionButton36.Caption = "160 Amp 10-24kV"
        Me.OptionButton37.Caption = "200 Amp 10-24kV"
        Me.OptionButton45.Caption = "Suministrado del cliente"

    ElseIf Dato1 = "02" Then
        Me.OptionButton1.Value = false
        Me.OptionButton10.Value = false
        Me.OptionButton12.Value = false

        Me.OptionButton1.Enabled = false
        Me.OptionButton2.Enabled = false
        Me.OptionButton3.Enabled = false
        Me.OptionButton4.Enabled = false
        Me.OptionButton5.Enabled = false
        Me.OptionButton10.Enabled = false
        Me.OptionButton12.Enabled = false
        Me.OptionButton13.Enabled = false
        Me.OptionButton20.Enabled = false
        Me.OptionButton21.Enabled = false
        Me.OptionButton22.Enabled = false
        Me.OptionButton23.Enabled = false

        Me.OptionButton35.Value = True
        Me.OptionButton81.Value = True
        Me.OptionButton82.Value = True
        Me.OptionButton83.Value = True
        Me.OptionButton84.Value = True
        Me.OptionButton87.Value = True
        Me.Rf1.Caption = "SM62Q70DH6Z7CQMES"
        Me.Ct1.Caption = "1"

        Me.OptionButton24.Caption = "6.3 Amp 20-36kV"
        Me.OptionButton25.Caption = "10 Amp 20-36kV"
        Me.OptionButton26.Caption = "16 Amp 20-36kV"
        Me.OptionButton27.Caption = "20 Amp 20-36kV"
        Me.OptionButton28.Caption = "25 Amp 20-36kV"
        Me.OptionButton29.Caption = "31,5 Amp 20-36kV"
        Me.OptionButton30.Caption = "40 Amp 20-36kV"
        Me.OptionButton31.Caption = "50 Amp 20-36kV"
        Me.OptionButton32.Caption = "63 Amp 20-36kV"
        Me.OptionButton33.Caption = "80 Amp 20-36kV"
        Me.OptionButton34.Caption = "100 Amp 20-36kV"

        Me.OptionButton35.Caption = "Suministrado del cliente"
        Me.OptionButton36.visible = false 
        Me.OptionButton37.visible = false
        Me.OptionButton45.visible = false
    END IF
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
        SetRef OptionButton16.Value, Me.Rf4, Me.Ct4, "ZBRTT1", "1"
    End Sub
    Private Sub OptionButton17_Click()
        SetRef OptionButton17.Value, Me.Rf4, Me.Ct4, "", ""
    End Sub
'============= C)
    Private Sub OptionButton18_Click()
        SetRef OptionButton18.Value, Me.Rf3, Me.Ct3, "KIT-TH110-01", "1"
    End Sub
    Private Sub OptionButton19_Click()
        SetRef OptionButton19.Value, Me.Rf3, Me.Ct3, "", ""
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
    Private Sub OptionButton23_Click()
        SetRef OptionButton23.Value, Me.Rf5, Me.Ct5, "", ""
    End Sub
    Private Sub OptionButton86_Click()
        SetRef OptionButton86.Value, Me.Rf5, Me.Ct5, "VPI62404", "1"
    End Sub
'============= E)
    Private Sub OptionButton24_Click()
        if Dato1 = "01" Then
            SetRef OptionButton24.Value, Me.Rf6, Me.Ct6, "2050151000003", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton24.Value, Me.Rf6, Me.Ct6, "2050151000202", "3"
        end if 
    End Sub
    Private Sub OptionButton25_Click()
        if Dato1 = "01" Then
            SetRef OptionButton25.Value, Me.Rf6, Me.Ct6, "2050151000004", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton25.Value, Me.Rf6, Me.Ct6, "2050151000204", "3"
        End if 
    End Sub
    Private Sub OptionButton26_Click()
        if Dato1 = "01" Then
            SetRef OptionButton26.Value, Me.Rf6, Me.Ct6, "2050151000005", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton26.Value, Me.Rf6, Me.Ct6, "2050151000205", "3"
        end if 
    End Sub
    Private Sub OptionButton27_Click()
        if Dato1 = "01" Then
            SetRef OptionButton27.Value, Me.Rf6, Me.Ct6, "2050151000006", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton27.Value, Me.Rf6, Me.Ct6, "2050151000006", "3"
        end if 
    End Sub
    Private Sub OptionButton28_Click()
        if Dato1 = "01" Then
            SetRef OptionButton28.Value, Me.Rf6, Me.Ct6, "2050151000007", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton28.Value, Me.Rf6, Me.Ct6, "2050151000206", "3"
        end if 
    End Sub
    Private Sub OptionButton29_Click()
        if Dato1 = "01" Then
            SetRef OptionButton29.Value, Me.Rf6, Me.Ct6, "2050151000008", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton29.Value, Me.Rf6, Me.Ct6, "2050151000208", "3"
            end if 
    End Sub
    Private Sub OptionButton30_Click()
        if Dato1 = "01" Then
            SetRef OptionButton30.Value, Me.Rf6, Me.Ct6, "2050151000009", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton30.Value, Me.Rf6, Me.Ct6, "2050151000209", "3"
        end if 
    End Sub
    Private Sub OptionButton31_Click()
        if Dato1 = "01" Then
            SetRef OptionButton31.Value, Me.Rf6, Me.Ct6, "2050151000010", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton31.Value, Me.Rf6, Me.Ct6, "2050151000210", "3"
        end if 
    End Sub
    Private Sub OptionButton32_Click()
        if Dato1 = "01" Then
            SetRef OptionButton32.Value, Me.Rf6, Me.Ct6, "2050151000011", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton32.Value, Me.Rf6, Me.Ct6, "2050151000211", "3"
        end if 
    End Sub
    Private Sub OptionButton33_Click()
        if Dato1 = "01" Then
            SetRef OptionButton33.Value, Me.Rf6, Me.Ct6, "2050151000012", "3"
        ElseIf Dato1 = "02" Then
             SetRef OptionButton33.Value, Me.Rf6, Me.Ct6, "2050151000212", "3"
        end if 
    End Sub
    Private Sub OptionButton34_Click()
        if Dato1 = "01" Then
            SetRef OptionButton34.Value, Me.Rf6, Me.Ct6, "2050151000013", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton34.Value, Me.Rf6, Me.Ct6, "2050151000213", "3"
        end if 
    End Sub
    Private Sub OptionButton35_Click()
        if Dato1 = "01" THEN 
            SetRef OptionButton35.Value, Me.Rf6, Me.Ct6, "2050151000014", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton35.Value, Me.Rf6, Me.Ct6, "", ""
        end if 
    End Sub
    Private Sub OptionButton36_Click()
        SetRef OptionButton36.Value, Me.Rf6, Me.Ct6, "2050151000015", "3"
        
    End Sub
    Private Sub OptionButton37_Click()
        SetRef OptionButton37.Value, Me.Rf6, Me.Ct6, "2050151000016", "3"
    End Sub
    private Sub OptionButton45_Click()
        SetRef OptionButton45.Value, Me.Rf6, Me.Ct6, "", ""
    End Sub
'============= F)
    Private Sub OptionButton38_Click()
        SetRef OptionButton38.Value, Me.Rf9, Me.Ct9, "GAB-CONT-MT", "1"
    End Sub
    Private Sub OptionButton39_Click()
        SetRef OptionButton39.Value, Me.Rf9, Me.Ct9, "", ""
    End Sub
'============= G)
    Private Sub OptionButton40_Click()
        SetRef OptionButton40.Value, Me.Rf10, Me.Ct10, "KIT-MCH-QM-120V", "1"

    End Sub
    Private Sub OptionButton41_Click()
        SetRef OptionButton41.Value, Me.Rf10, Me.Ct10, "", ""
    End Sub
'============= H)
    Private Sub OptionButton42_Click()
        SetRef OptionButton42.Value, Me.Rf11, Me.Ct11, "KIT-ZOCALO-400-SM6-24", "1"
    End Sub
    Private Sub OptionButton43_Click()
        SetRef OptionButton43.Value, Me.Rf11, Me.Ct11, "KIT-ZOCALO-600-SM6-24", "1"
    End Sub
    Private Sub OptionButton44_Click()
        SetRef OptionButton44.Value, Me.Rf11, Me.Ct11, "", ""
    End Sub
Private Sub Registar_Click()
    With ThisWorkbook.Sheets("FT QM")
        '============= 1)
            If Me.OptionButton1.Value = True Then 'Voltaje nominal
                .Range("CZ32").Value = "17.5 kV"
            ElseIf Me.OptionButton2.Value = True Then
                .Range("CZ32").Value = "24 kV"
            Elseif Me.OptionButton81.Value = True Then
                .Range("CZ32").Value = "36 kV"
            End If
        '============= 2)
            If Me.OptionButton3.Value = True Then 'Voltaje de operacion
                .Range("CZ36").Value = "11.4 kV"
            ElseIf Me.OptionButton4.Value = True Then
                .Range("CZ36").Value = "13.2  kV"
            ElseIf Me.OptionButton5.Value = True Then
                .Range("CZ36").Value = "13.8 kV"  
            Elseif Me.OptionButton82.Value = True Then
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
        '============= 5)
            If Me.OptionButton10.Value = True Then 'corriente corto
                .Range("CZ56").Value = "95 kV"
            ElseIf Me.OptionButton83.Value = True Then
                .Range("CZ56").Value = "170 KV"
            End If
        'adicionales que no depende de la seleccion
            IF Dato1 = "01" then 
                .Range("N9").Value = "Ficha técnica celda de proteccion QM 24KV"
                .Range("CZ68").Value = "38kV"
                .Range("CZ72").Value = "52KA"
                .Range("DA86").Value = "1600 mm"
                .Range("DA90").Value = "375 mm"
                .Range("DA94").Value = "940 mm"
                .Range("DA98").Value = "130 kg"
            ElseIf Dato1 = "02" Then
                .Range("N9").Value = "Ficha técnica celda de proteccion QM 36KV"
                .Range("CZ68").Value = "70 KV"
                .Range("CZ72").Value = "41 KA"
                .Range("DA86").Value = "2250 mm"
                .Range("DA90").Value = "750 mm"
                .Range("DA94").Value = "1400 mm"
                .Range("DA98").Value = "400 KG"
            end if 
        '============= 6)
            If Me.OptionButton12.Value = True Then
                .Range("DA114").Value = "AC-AFL 12,5kA/1s"
            ElseIf Me.OptionButton13.Value = True Then
                .Range("DA114").Value = "IAC-AFLR 12,5kA/1s"
            ElseIf Me.OptionButton84.Value = True Then
                .Range("DA114").Value = "IAC-AFL 16kA/1s"
            ElseIf Me.OptionButton85.Value = True Then
                .Range("DA114").Value = "IAC-AFLR 16kA/1s"
            End If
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
        '============= C)
            If Me.OptionButton18.Value = True Then
                .Cells(153, col).Value = "sensores TH110 x3"
            ElseIf Me.OptionButton19.Value = True Then
                .Cells(153, col).Value = "No Incluido"
            End If
        '============= B)
            If Me.OptionButton16.Value = True Then
                .Cells(154, col).Value = "Sensor CL110"
            ElseIf Me.OptionButton17.Value = True Then
                .Cells(154, col).Value = "No Incluido"
            End If
        '============= D)
            If Me.OptionButton20.Value = True Then
                .Cells(155, col).Value = "VPIS (2 - 4) KV"
            ElseIf Me.OptionButton21.Value = True Then
                .Cells(155, col).Value = "VPIS (3,4 - 6,3)KV - VPIS (13 - 24kV)"
            ElseIf Me.OptionButton22.Value = True Then
                .Cells(155, col).Value = "VPIS (4-8)KV"
            ElseIf Me.OptionButton23.Value = True Then
                .Cells(155, col).Value = "(9-17)kV"
            End If
        '============= E)
            If Dato1 = "01" then
                If Me.OptionButton24.Value = True Then
                    .Cells(160, col).Value = "6.3 Amp 10-24kV"
                ElseIf Me.OptionButton25.Value = True Then
                    .Cells(160, col).Value = "10 Amp 10-24kV"
                ElseIf Me.OptionButton26.Value = True Then
                    .Cells(160, col).Value = "16 Amp 10-24kV"
                ElseIf Me.OptionButton27.Value = True Then
                    .Cells(160, col).Value = "20 Amp 10-24kV"
                ElseIf Me.OptionButton28.Value = True Then
                    .Cells(160, col).Value = "25 Amp 10-24kV"
                ElseIf Me.OptionButton29.Value = True Then
                    .Cells(160, col).Value = "31,5 Amp 10-24kV"
                ElseIf Me.OptionButton30.Value = True Then
                    .Cells(160, col).Value = "40 Amp 10-24kV"
                ElseIf Me.OptionButton31.Value = True Then
                    .Cells(160, col).Value = "50 Amp 10-24kV"
                ElseIf Me.OptionButton32.Value = True Then
                    .Cells(160, col).Value = "63 Amp 10-24kV"
                ElseIf Me.OptionButton33.Value = True Then
                    .Cells(160, col).Value = "80 Amp 10-24kV"
                ElseIf Me.OptionButton34.Value = True Then
                    .Cells(160, col).Value = "100 Amp 10-24kV"
                ElseIf Me.OptionButton35.Value = True Then
                    .Cells(160, col).Value = "125 Amp 10-24kV"
                ElseIf Me.OptionButton36.Value = True Then
                    .Cells(160, col).Value = "160 Amp 10-24kV"
                ElseIf Me.OptionButton37.Value = True Then
                    .Cells(160, col).Value = "200 Amp 10-24kV"
                End If
            Elseif Dato1 = "02" then
                If Me.OptionButton24.Value = True Then
                    .Cells(160, col).Value = "6.3 Amp 10-36kV"
                ElseIf Me.OptionButton25.Value = True Then
                    .Cells(160, col).Value = "10 Amp 10-36kV"
                ElseIf Me.OptionButton26.Value = True Then
                    .Cells(160, col).Value = "16 Amp 10-36kV"
                ElseIf Me.OptionButton27.Value = True Then
                    .Cells(160, col).Value = "20 Amp 10-36kV"
                ElseIf Me.OptionButton28.Value = True Then
                    .Cells(160, col).Value = "25 Amp 10-36kV"
                ElseIf Me.OptionButton29.Value = True Then
                    .Cells(160, col).Value = "31,5 Amp 10-36kV"
                ElseIf Me.OptionButton30.Value = True Then
                    .Cells(160, col).Value = "40 Amp 10-36kV"
                ElseIf Me.OptionButton31.Value = True Then
                    .Cells(160, col).Value = "50 Amp 10-36kV"
                ElseIf Me.OptionButton32.Value = True Then
                    .Cells(160, col).Value = "63 Amp 10-36kV"
                ElseIf Me.OptionButton33.Value = True Then
                    .Cells(160, col).Value = "80 Amp 10-36kV"
                ElseIf Me.OptionButton34.Value = True Then
                    .Cells(160, col).Value = "100 Amp 10-36kV"
                ElseIf Me.OptionButton34.Value = True Then
                    .Cells(160, col).Value = "suministrado por el cliente"
                end if
            End if
        '============= F)
            If Me.OptionButton38.Value = True Then
                .Cells(163, col).Value = "Incluido"
            ElseIf Me.OptionButton39.Value = True Then
                .Cells(163, col).Value = "No Incluido"
            End If
        '============= G)
            If Me.OptionButton40.Value = True Then
                .Cells(164, col).Value = "Motorizado 120VAC QM"
            ElseIf Me.OptionButton41.Value = True Then
                .Cells(164, col).Value = "No Incluido"
            End If
        '============= H)
            If Me.OptionButton42.Value = True Then
                .Cells(166, col).Value = "400mm"
            ElseIf Me.OptionButton43.Value = True Then
                .Cells(166, col).Value = "600mm"
            ElseIf Me.OptionButton44.Value = True Then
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
    Dim codigo_QM As String
    Dato2 = "03"
    'SENSORES
    If Me.OptionButton18.Value = True Then
        Dato3 = "02"
    ElseIf Me.OptionButton19.Value = True Then
        Dato3 = "01"
    End If
    'ORIENTACION
    if Me.OptionButton66.Value = True Then
        Dato4 = "01"
    elseIf Me.OptionButton67.Value = True Then
        Dato4 = "02"
    elseIf Me.OptionButton68.Value = True Then
        Dato4 = "03"
    else
        Dato4 = ""
    End If
    ' MOTORIZADO
    If  Me.OptionButton40.Value = True Then
        Dato5 = "02"
    Elseif Me.OptionButton41.Value = True Then
        Dato5 = "01"
    end if 

    codigo_QM = "UN_" & Dato1 & Dato2 & Dato3 & Dato4 & Dato5
    If PosicionUnifilarActual = 0 Then
        MsgBox "No se ha definido la posicion (H1-H9) para este bloque.", vbExclamation
        Exit Sub
    End If

    Asignar_Posicion_Unifilar PosicionUnifilarActual, codigo_QM, 17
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
    RegistrarCeldaEnOferta DescripcionCelda(), refs, cants
End Sub

' Descripcion de la celda principal (fila n.1)
Private Function DescripcionCelda() As String
    Dim kV As String, amp As String, kA As String
    kV = IIf(Me.OptionButton2.Value, "24kV", "17.5kV")
    amp = IIf(Me.OptionButton6.Value, "630A", "1250A")
    kA = IIf(Me.OptionButton8.Value, "20kA", "25kA")

    DescripcionCelda = "Celda de medida tipo SM6 QM " & kV & ", " & amp & ", " & kA
End Function

' Lee el Caption de un control; si el control no existe devuelve ""
Private Function CaptionDe(ByVal nombre As String) As String
    On Error Resume Next
    CaptionDe = Trim$(Me.Controls(nombre).Caption)
End Function


