VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Configurador_DM1A 
   Caption         =   "DM1A"
   ClientHeight    =   8960.001
   ClientLeft      =   -170
   ClientTop       =   -860
   ClientWidth     =   7900
   OleObjectBlob   =   "Configurador_DM1A.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "Configurador_DM1A"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub UserForm_Initialize()
    'Tama?o de la ventana
    Me.Height = 700
    Me.Width = 932
     ' Centrar en la pantalla
    Me.StartUpPosition = 0  ' Manual, para poder controlar posici?n
    Me.Top = (Application.Height - Me.Height) / 2
    Me.Left = (Application.Width - Me.Width) / 2
    if Dato1 = "01" then 
            Me.OPtionButton53.Visible = true
            Me.OPtionButton71.Visible = true
            Me.OPtionButton77.Visible = true
            Me.OPtionButton75.Visible = true
            Me.OPtionButton70.Visible = true
            Me.OPtionButton51.Visible = true
            Me.OPtionButton74.Visible = true
            Me.OPtionButton76.Visible = true
            Me.OPtionButton69.Visible = true
        ' solo se habilitran en 36
            Me.OptionButton94.Enabled = false
            Me.OptionButton95.Enabled = false
            Me.OptionButton96.Enabled = false
            Me.OptionButton97.Enabled = false
            Me.OptionButton98.Enabled = false
            Me.OptionButton99.Enabled = false
            Me.OptionButton100.Enabled = false
        ' Cambia el contenido de los option button segun la celda
            'G
                Me.OptionButton42.Caption = "LPCT's 5-1250A / 22.5mV Cl 5P250"
                Me.OptionButton43.Caption = "50/5A Clase 5P20 10VA 17,5kV"
                Me.OptionButton44.Caption = "50/5A Clase 10P20 10VA 17,5kV"
                Me.OptionButton45.Caption = "50/5A N1: 0.5S N2:5P20 10VA 17,5kV"
                Me.OptionButton46.Caption = "50/5A N1: 0.5S N2:10P20 10VA 17,5kV"
                Me.OptionButton47.Caption = "100/5A Clase 5P20 10VA 17,5kV"
                Me.OptionButton48.Caption = "100/5A Clase 10P20 10VA 17,5kV"
                Me.OptionButton81.Caption = "100/5A N1: 0.5S N2:5P20 10VA 17,5kV"
                Me.OptionButton82.Caption = "100/5A N1: 0.5S N2:10P20 10VA 17,5kV"
                Me.OptionButton83.Caption = "150/5A Clase 5P20 10VA 17,5kV"
                Me.OptionButton84.Caption = "150/5A Clase 10P20 10VA 17,5kV"
                Me.OptionButton85.Caption = "150/5A N1: 0.5S N2:5P20 10VA 17,5kV"
                Me.OptionButton86.Caption = "150/5A N1: 0.5S N2:10P20 10VA 17,5kV"
                Me.OptionButton87.Caption = "200/5A Clase 5P20 10VA 17,5kV"
                Me.OptionButton88.Caption = "200/5A Clase 10P20 10VA 17,5kV"
                Me.OptionButton89.Caption = "200/5A N1: 0.5S N2:5P20 10VA 17,5kV"
                Me.OptionButton90.Caption = "200/5A N1: 0.5S N2:10P20 10VA 17,5kV"
            'H
                Me.OptionButton49.Caption = "13200√3/120√3 CL 0.2 10VA 17,5kV"
                Me.OptionButton52.Caption = "13200√3/120√3 N1:CL 0.2 N2:3P 10VA"
                Me.OptionButton72.Caption = "13200√3/120√3 CL 0.5 10VA"
                Me.OptionButton78.Caption = "13200√3/120√3 N1: 0.5 N2:3P 10VA"
                Me.OPtionButton73.Caption = "11400√3/120√3 CL 3P 10VA"
                Me.OPtionButton50.Caption = "13200√3/120√3 CL 0.5 10VA"
                Me.OPtionButton53.Caption = "13800√3/120√3 N1:CL 0.2 N2:3P 10VA"
                Me.OPtionButton71.Caption = "13800√3/120√3 CL 3P 10VA"
                Me.OPtionButton77.Caption = "11400√3/120√3 N1:CL 0.2 N2:3P 10VA"
                Me.OPtionButton75.Caption = "11400√3/120√3 CL 0.2 10VA"
                Me.OPtionButton70.Caption = "13800√3/120√3 N1:CL 0.2 N2:3P 10VA"
                Me.OPtionButton51.Caption = "13200√3/120√3 CL 3P 10VA"
                Me.OPtionButton74.Caption = "11400√3/120√3 CL 0.5 10VA"
                Me.OPtionButton76.Caption = "11400√3/120√3 CL 0.2 10VA"
                Me.OPtionButton69.Caption = "13800√3/120√3 CL 0.2 10VA"
        '---------------------------------------
            Me.OptionButton94.Value = false
            Me.OptionButton95.Value = false
            Me.OptionButton1.Value = True
            Me.OptionButton6.Value = True
            Me.OptionButton9.Value = True
            Me.OptionButton10.Value = True
            Me.OptionButton12.Value = True
            Me.OptionButton15.Value = True
            Me.OptionButton17.Value = True
            Me.OptionButton19.Value = True
            Me.OptionButton23.Value = True
            Me.OptionButton27.Value = True 
            Me.OptionButton30.Value = True
            Me.OptionButton42.Value = True
            Me.OptionButton54.Value = True
            Me.OptionButton58.Value = True
            Me.OptionButton60.Value = True
            Me.OptionButton62.Value = True
            Me.OptionButton65.Value = True
            Me.OptionButton66.Value = false 'conexion a al izquierda
            Me.OptionButton79.Value = True
            Me.Rf1.Caption = "SM61D1JHD6X7CDM1A"
            Me.Ct1.Caption = "1"
    elseif  Dato1 = "02"  then
        
        ' solo se habilitran en 24
            Me.OptionButton1.enabled = false
            Me.OptionButton2.enabled = false
            Me.OptionButton3.enabled = false
            Me.OptionButton4.enabled = false
            Me.OptionButton5.enabled = false
            Me.OptionButton10.enabled = false
            Me.OptionButton12.enabled = false
            Me.OptionButton13.enabled = false
            Me.OptionButton20.enabled = false
            Me.OptionButton21.enabled = false
            Me.OptionButton22.enabled = false
            Me.OptionButton23.enabled = false
            '------------------------------
            Me.OptionButton94.Enabled = True
            Me.OptionButton95.Enabled = True
            Me.OptionButton96.Enabled = True
            Me.OptionButton97.Enabled = True
            Me.OptionButton98.Enabled = True
            Me.OptionButton99.Enabled = True
            Me.OptionButton100.Enabled = True
        ' Cambia el contenido de los option button segun la celda
            'G
            Me.OptionButton42.Caption = "LPCT's 5-1250A / 22.5mV Cl 5P250"
            Me.OptionButton43.Caption = "50/5A Clase 5P20 10VA 34,5kV"
            Me.OptionButton44.Caption = "50/5A Clase 10P20 10VA 34,5kV"
            Me.OptionButton45.Caption = "50/5A N1: 0.5S N2:5P20 10VA 34,5kV"
            Me.OptionButton46.Caption = "50/5A N1: 0.5S N2:10P20 10VA 34,5kV"
            Me.OptionButton47.Caption = "100/5A Clase 5P20 10VA 34,5kV"
            Me.OptionButton48.Caption = "100/5A Clase 10P20 10VA 34,5kV"
            Me.OptionButton81.Caption = "100/5A N1: 0.5S N2:5P20 10VA 34,5kV"
            Me.OptionButton82.Caption = "100/5A N1: 0.5S N2:10P20 10VA 34,5kV"
            Me.OptionButton83.Caption = "150/5A Clase 5P20 10VA 34,5kV"
            Me.OptionButton84.Caption = "150/5A Clase 10P20 10VA 34,5kV"
            Me.OptionButton85.Caption = "150/5A N1: 0.5S N2:5P20 10VA 34,5kV"
            Me.OptionButton86.Caption = "150/5A N1: 0.5S N2:10P20 10VA 34,5kV"
            Me.OptionButton87.Caption = "200/5A Clase 5P20 10VA 34,5kV"
            Me.OptionButton88.Caption = "200/5A Clase 10P20 10VA 34,5kV"
            Me.OptionButton89.Caption = "200/5A N1: 0.5S N2:5P20 10VA 34,5kV"
            Me.OptionButton90.Caption = "200/5A N1: 0.5S N2:10P20 10VA 34,5kV"
            'H
            Me.OptionButton49.Caption = "34500√3/120√3V CL0.2 10VA 36kV"
            Me.OptionButton52.Caption = "34500√3/120√3 V N1:0.2 N2:3P 10VA36kV"
            Me.OptionButton72.Caption = "34500√3/120√3V CL0.5 10VA 36kV"
            Me.OptionButton78.Caption = "34500√3/120√3V CL3P 10VA 36kV"
            Me.OPtionButton73.Caption = "34500√3/120√3V N1: 0.5 N2:3P 10VA 36kV"
            Me.OPtionButton50.Caption = "NO"

            Me.OPtionButton53.Visible = false
            Me.OPtionButton71.Visible = false
            Me.OPtionButton77.Visible = false
            Me.OPtionButton75.Visible = false
            Me.OPtionButton70.Visible = false
            Me.OPtionButton51.Visible = false
            Me.OPtionButton74.Visible = false
            Me.OPtionButton76.Visible = false
            Me.OPtionButton69.Visible = false
            Me.OPtionButton54.Visible = false
            
        '---------------------------------------
        Me.OptionButton10.Value = FALSE
        Me.OPtionButton54.VALUE = false
        Me.OptionButton94.Value = True
        Me.OptionButton95.Value = True
        Me.OptionButton6.Value = True
        Me.OptionButton9.Value = True
        Me.OptionButton100.Value = True
        Me.OptionButton96.Value = True
        Me.OptionButton15.Value = True
        Me.OptionButton17.Value = True
        Me.OptionButton19.Value = True
        Me.OptionButton99.Value = True
        Me.OptionButton27.Value = True 
        Me.OptionButton30.Value = True
        Me.OptionButton42.Value = True

        Me.OptionButton54.Value = True
        Me.OptionButton58.Value = True
        Me.OptionButton60.Value = True
        Me.OptionButton62.Value = True
        Me.OptionButton65.Value = True
        Me.OptionButton66.Value = false 'conexion a al izquierda
        Me.OptionButton79.Value = True
        Me.Rf1.Caption = "SM62D20DD6X7CDM1A"
        Me.Ct1.Caption = "1"
    end if
    'MSGBOX posicion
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
    Private Sub OptionButton23_Click()
        SetRef OptionButton23.Value, Me.Rf5, Me.Ct5, "", ""
    End Sub
    '36
    Private Sub OptionButton98_Click()
        SetRef OptionButton98.Value, Me.Rf5, Me.Ct5, "VPI62404", "1"
    End Sub
    Private Sub OptionButton99_Click()
        SetRef OptionButton99.Value, Me.Rf5, Me.Ct5, "", ""
    End Sub
    
'============= E)
    Private Sub OptionButton24_Click()
        SetRef OptionButton24.Value, Me.Rf6, Me.Ct6, "KIT-P3U30", "1"
    End Sub
    Private Sub OptionButton25_Click()
        SetRef OptionButton25.Value, Me.Rf6, Me.Ct6, "KIT-P3T32", "1"
    End Sub
    Private Sub OptionButton26_Click()
        SetRef OptionButton26.Value, Me.Rf6, Me.Ct6, "KIT-P5U20", "1"
    End Sub
    Private Sub OptionButton27_Click()
        SetRef OptionButton27.Value, Me.Rf6, Me.Ct6, "", ""
    End Sub
    Private Sub OptionButton93_Click()
        SetRef OptionButton93.Value, Me.Rf6, Me.Ct6, "KIT-P5F30", "1"
    End Sub
'============= F)
    Private Sub OptionButton28_Click()
        SetRef OptionButton28.Value, Me.Rf7, Me.Ct7, "KIT-SYNC-MT-01", "1"
    End Sub
    Private Sub OptionButton29_Click()
        SetRef OptionButton29.Value, Me.Rf7, Me.Ct7, "KIT-ATS-MT-01", "1"
    End Sub
    Private Sub OptionButton30_Click()
        SetRef OptionButton30.Value, Me.Rf7, Me.Ct7, "", ""
    End Sub
'============= G)
    Private Sub OptionButton42_Click()
        SetRef OptionButton42.Value, Me.Rf8, Me.Ct8, "", ""
    End Sub
    Private Sub OptionButton43_Click()
        if Dato1 = "01" then
            SetRef OptionButton43.Value, Me.Rf8, Me.Ct8, "CTMT_17,5_50/5_5P20_BR", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton43.Value, Me.Rf8, Me.Ct8, "CTMT_34,5_50/5_5P20_BR", "3"
        end if 
    End Sub
    Private Sub OptionButton44_Click()
        if Dato1 = "01" then
            SetRef OptionButton44.Value, Me.Rf8, Me.Ct8, "CTMT_17,5_50/5_10P20_BR", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton44.Value, Me.Rf8, Me.Ct8, "CTMT_34,5_50/5_10P20_BR", "3"
        end if 
    End Sub
    Private Sub OptionButton45_Click()
        if Dato1 = "01" then
            SetRef OptionButton45.Value, Me.Rf8, Me.Ct8, "CTMT_17,5_50/5_0.5S_5P20_BR", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton45.Value, Me.Rf8, Me.Ct8, "CTMT_34,5_50/5_0.5S_5P20_BR", "3"
        End if 
    End Sub
    Private Sub OptionButton46_Click()
        if Dato1 = "01" then
            SetRef OptionButton46.Value, Me.Rf8, Me.Ct8, "CTMT_17,5_50/5_0.5S_10P20_BR", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton46.Value, Me.Rf8, Me.Ct8, "CTMT_34,5_50/5_0.5S_10P20_BR", "3"
        end if 
    End Sub
    Private Sub OptionButton47_Click()
        if Dato1 = "01" then
            SetRef OptionButton47.Value, Me.Rf8, Me.Ct8, "CTMT_17,5_100/5_5P20_BR", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton47.Value, Me.Rf8, Me.Ct8, "CTMT_34,5_100/5_5P20_BR", "3"
        end if 
    End Sub
    Private Sub OptionButton48_Click()
        if Dato1 = "01" then
            SetRef OptionButton48.Value, Me.Rf8, Me.Ct8, "CTMT_17,5_100/5_10P20_BR", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton48.Value, Me.Rf8, Me.Ct8, "CTMT_34,5_100/5_10P20_BR", "3" 
        end if 
    End Sub
    Private Sub OptionButton81_Click()
        if Dato1 = "01" then
            SetRef OptionButton81.Value, Me.Rf8, Me.Ct8, "CTMT_17,5_100/5_0.5S_5P20_BR", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton81.Value, Me.Rf8, Me.Ct8, "CTMT_34,5_100/5_0.5S_5P20_BR", "3"
        end if 
    End Sub
    Private Sub OptionButton82_Click()
        if Dato1 = "01" then
            SetRef OptionButton82.Value, Me.Rf8, Me.Ct8, "CTMT_17,5_100/5_0.5S_10P20_BR", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton82.Value, Me.Rf8, Me.Ct8, "CTMT_34,5_100/5_0.5S_10P20_BR", "3"
        end if 
    End Sub
    Private Sub OptionButton83_Click()
        if Dato1 = "01" then
            SetRef OptionButton83.Value, Me.Rf8, Me.Ct8, "CTMT_17,5_150/5_5P20_BR", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton83.Value, Me.Rf8, Me.Ct8, "CTMT_34,5_150/5_5P20_BR", "3"
        end if 
    End Sub
    Private Sub OptionButton84_Click()
        if Dato1 = "01" then
            SetRef OptionButton84.Value, Me.Rf8, Me.Ct8, "CTMT_17,5_150/5_10P20_BR", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton84.Value, Me.Rf8, Me.Ct8, "CTMT_34,5_150/5_10P20_BR", "3"
        end if
    End Sub
    Private Sub OptionButton85_Click()
        if Dato1 = "01" then
            SetRef OptionButton85.Value, Me.Rf8, Me.Ct8, "CTMT_17,5_150/5_0.5S_5P20_BR", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton85.Value, Me.Rf8, Me.Ct8, "CTMT_34,5_150/5_0.5S_5P20_BR", "3"
        end if 
    End Sub
    Private Sub OptionButton86_Click()
        if Dato1 = "01" then
            SetRef OptionButton86.Value, Me.Rf8, Me.Ct8, "CTMT_17,5_150/5_0.5S_10P20_BR", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton86.Value, Me.Rf8, Me.Ct8, "CTMT_34,5_150/5_0.5S_10P20_BR", "3"
        End if 
    End Sub
    Private Sub OptionButton87_Click()
        if Dato1 = "01" then
            SetRef OptionButton87.Value, Me.Rf8, Me.Ct8, "CTMT_17,5_200/5_5P20_BR", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton87.Value, Me.Rf8, Me.Ct8, "CTMT_34,5_200/5_5P20_BR", "3"
        End if
    End Sub
    Private Sub OptionButton88_Click()
        if Dato1 = "01" then
            SetRef OptionButton88.Value, Me.Rf8, Me.Ct8, "CTMT_17,5_200/5_10P20_BR", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton87.Value, Me.Rf8, Me.Ct8, "CTMT_34,5_200/5_10P20_BR", "3"
        end if 
    End Sub
    Private Sub OptionButton89_Click()
        if Dato1 = "01" then
            SetRef OptionButton89.Value, Me.Rf8, Me.Ct8, "CTMT_17,5_200/5_0.5S_5P20_BR", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton89.Value, Me.Rf8, Me.Ct8, "CTMT_34,5_200/5_0.5S_5P20_BR", "3"
        end if 
    End Sub
    Private Sub OptionButton90_Click()
        if Dato1 = "01" then
            SetRef OptionButton90.Value, Me.Rf8, Me.Ct8, "CTMT_17,5_200/5_0.5S_10P20_BR", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton90.Value, Me.Rf8, Me.Ct8, "CTMT_34,5_200/5_0.5S_10P20_BR", "3"
        end if 
    End Sub
    Private Sub OptionButton91_Click()
        SetRef OptionButton91.Value, Me.Rf8, Me.Ct8, "", ""
    End Sub
    

'============= H)
    Private Sub OptionButton49_Click()
        if Dato1 = "01" then
            SetRef OptionButton49.Value, Me.Rf9, Me.Ct9, "PTMT_17,5_13,2/120_0.2_BR", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton49.Value, Me.Rf9, Me.Ct9, "PTMT_34,5_13,2/120_0.2_AL", "3"
        end if 
    End Sub
    Private Sub OptionButton50_Click()
        if Dato1 = "01" then
            SetRef OptionButton50.Value, Me.Rf9, Me.Ct9, "PTMT_17,5_13,2/120_0.5_BR", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton50.Value, Me.Rf9, Me.Ct9, "", ""
        end if 
    End Sub
    Private Sub OptionButton51_Click()
        SetRef OptionButton51.Value, Me.Rf9, Me.Ct9, "PTMT_17,5_13,2/120_3P_BR", "3"
    End Sub
    Private Sub OptionButton52_Click()
        if Dato1 = "01" then
            SetRef OptionButton52.Value, Me.Rf9, Me.Ct9, "PTMT_17,5_13,2/120_0.5_3P_BR", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton50.Value, Me.Rf9, Me.Ct9, "PTMT_34,5_13,2/120_0.2_3P_BR", "3"
        end if
        
    End Sub
    Private Sub OptionButton53_Click()
        SetRef OptionButton53.Value, Me.Rf9, Me.Ct9, "PTMT_17,5_13,2/120_0.2_3P_BR", "3"
    End Sub
    Private sub OptionButton69_Click()
        SetRef OptionButton69.Value, Me.Rf9, Me.Ct9, "PTMT_17,5_13,8/120_0.2_BR", "3"
    End Sub
    Private Sub OptionButton70_Click()
        SetRef OptionButton70.Value, Me.Rf9, Me.Ct9, "PTMT_17,5_13,8/120_0.2_3P_BR", "3"
    End Sub
    Private Sub OptionButton71_Click()
        SetRef OptionButton71.Value, Me.Rf9, Me.Ct9, "PTMT_17,5_13,8/120_3P_BR", "3"
    End Sub
    Private Sub OptionButton72_Click()
        if Dato1 = "01"
            SetRef OptionButton72.Value, Me.Rf9, Me.Ct9, "PTMT_17,5_13,8/120_0.5_BR", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton51.Value, Me.Rf9, Me.Ct9, "PTMT_34,5_13,2/120_0.5_AL", "3"
        end if 
    End Sub
    Private Sub OptionButton73_Click()
        if Dato1 = "01"
            SetRef OptionButton73.Value, Me.Rf9, Me.Ct9, "PTMT_17,5_11,4/120_3P_BR", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton53.Value, Me.Rf9, Me.Ct9, "PTMT_34,5_13,2/120_0.5_3P_BR", "3"
        end if
    End Sub
    Private Sub OptionButton74_Click()
        SetRef OptionButton74.Value, Me.Rf9, Me.Ct9, "PTMT_17,5_11,4/120_0.5_BR", "3"
    End Sub
    Private Sub OptionButton75_Click()
        SetRef OptionButton75.Value, Me.Rf9, Me.Ct9, "PTMT_17,5_11,4/120_0.2_BR", "3"
    End Sub
    Private Sub OptionButton76_Click()
        SetRef OptionButton76.Value, Me.Rf9, Me.Ct9, "PTMT_17,5_11,4/120_0.2_3P_BR", "3"
    End Sub
    private Sub OptionButton77_Click()
        SetRef OptionButton77.Value, Me.Rf9, Me.Ct9, "PTMT_17,5_11,4/120_0.5_3P_BR", "3"
    End Sub
    private Sub OptionButton78_Click()
        if Dato1 = "01"
            SetRef OptionButton78.Value, Me.Rf9, Me.Ct9, "PTMT_17,5_13,8/120_0.5_3P_BR", "3"
        ElseIf Dato1 = "02" Then
            SetRef OptionButton52.Value, Me.Rf9, Me.Ct9, "PTMT_34,5_13,2/120_3P_AL", "3"
        end if 
    End Sub
    Private Sub OptionButton54_Click()
        SetRef OptionButton54.Value, Me.Rf9, Me.Ct9, "", ""
    End Sub
'============= I)  
    Private Sub OptionButton80_Click()
        SetRef OptionButton80.Value, Me.Rf10, Me.Ct10, "KIT-BARRAJE-MT", "1"
    End Sub
    Private Sub OptionButton79_Click()
        SetRef OptionButton79.Value, Me.Rf10, Me.Ct10, "", ""
    End Sub
'============= J)
    Private Sub OptionButton55_Click()
        SetRef OptionButton55.Value, Me.Rf11, Me.Ct11, "KIT-AR-01", "1"
    End Sub
    Private Sub OptionButton56_Click()
        SetRef OptionButton56.Value, Me.Rf11, Me.Ct11, "KIT-AR-02", "1"
    End Sub
    Private Sub OptionButton57_Click()
        SetRef OptionButton57.Value, Me.Rf11, Me.Ct11, "KIT-AR-03", "1"
    End Sub
    Private Sub OptionButton58_Click()
        SetRef OptionButton58.Value, Me.Rf11, Me.Ct11, "", ""
    End Sub
'============= K)
    Private Sub OptionButton59_Click()
        SetRef OptionButton59.Value, Me.Rf12, Me.Ct12, "GAB-CONT-MT", "1"
    End Sub
    Private Sub OptionButton60_Click()
        SetRef OptionButton60.Value, Me.Rf12, Me.Ct12, "", ""
    End Sub
'============= L)
    Private Sub OptionButton61_Click()
        SetRef OptionButton61.Value, Me.Rf13, Me.Ct13, "EMS59572", "1"
    End Sub
    Private Sub OptionButton62_Click()
        SetRef OptionButton62.Value, Me.Rf13, Me.Ct13, "", ""
    End Sub
'============= M)
    Private Sub OptionButton63_Click()
        SetRef OptionButton63.Value, Me.Rf14, Me.Ct14, "KIT-ZOCALO-400-SM6-24", "1"
    End Sub
    Private Sub OptionButton64_Click()
        SetRef OptionButton64.Value, Me.Rf14, Me.Ct14, "KIT-ZOCALO-600-SM6-24", "1"
    End Sub
    Private Sub OptionButton65_Click()
        SetRef OptionButton65.Value, Me.Rf14, Me.Ct14, "", ""
    End Sub


Private Sub Registar_Click()
    With ThisWorkbook.Sheets("FT DM1A")
        '============= 1)
            If Me.OptionButton1.Value = True Then 'Voltaje nominal
                .Range("CZ32").Value = "17.5 kV"
            ElseIf Me.OptionButton2.Value = True Then
                .Range("CZ32").Value = "24 kV"
            ElseIF  Me.OptionButton94.Value = True Then
                .Range("CZ32").Value = "36 kV"
            End If
        '============= 2)
            If Me.OptionButton3.Value = True Then 'Voltaje de operacion
                .Range("CZ36").Value = "11.4 kV"
            ElseIf Me.OptionButton4.Value = True Then
                .Range("CZ36").Value = "13.2  kV"
            ElseIf Me.OptionButton5.Value = True Then
                .Range("CZ36").Value = "13.8 kV"
            ElseIf Me.OptionButton95.Value = True Then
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
            ElseIf Me.OptionButton100.Value = True Then
                .Range("CZ56").Value = "170 kV"
            End If
        '============= 6)
            If Me.OptionButton12.Value = True Then
                .Range("DA114").Value = "AC-AFL 12,5kA/1s"
            ElseIf Me.OptionButton13.Value = True Then
                .Range("DA114").Value = "IAC-AFLR 12,5kA/1s"
            ElseIf Me.OptionButton96.Value = True Then
                .Range("DA114").Value = "IAC-AFL 16 kA/1s"
            ElseIf Me.OptionButton97.Value = True Then
                .Range("DA114").Value = "IAC-AFLR 16 kA/1s"
            End If
        ' ============ ADICIONALES QUE DEPENDEN DEL TIPO DE CELDA
            If Dato1 = "01" Then
                .Range("N9").Value = "Ficha técnica celda de protección DM1-A  24KV"
                .Range("CZ68").Value = "38KV"
                .Range("CZ72").Value = "41 KA"
                .Range("DA86").Value = "2050mm"
                .Range("DA90").Value = "750 mm"
                .Range("DA94").Value = "1140 mm"
                .Range("DA98").Value = "300 kg"

            Else 
                .Range("N9").Value = "Ficha técnica celda de protección DM1-A  36KV"
                .Range("CZ68").Value = "70 KV"
                .Range("CZ72").Value = "52KA"
                .Range("DA86").Value = "2250 mm"
                .Range("DA90").Value = "1000 mm"
                .Range("DA94").Value = "1800 mm"
                .Range("DA98").Value = "600 kg"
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
            ElseIf Me.OptionButton98.Value = True Then
                .Cells(155, col).Value = "(13 - 24kV)"
            ElseIf Me.OptionButton99.Value = True Then
                .Cells(155, col).Value = "(26-50) KV"
            End If
        '============= E)
            If Me.OptionButton24.Value = True Then
                .Cells(156, col).Value = "P3U30-6AAA2BCAA"
            ElseIf Me.OptionButton25.Value = True Then
                .Cells(156, col).Value = "P3T32-CGG1A-AA1NA-BBAAA"
            ElseIf Me.OptionButton26.Value = True Then
                .Cells(156, col).Value = "P5U20-AABD-IABAA-BAEI"
            ElseIf Me.OptionButton27.Value = True Then
                .Cells(156, col).Value = "No Incluido"
            End If
        '============= F)
            If Me.OptionButton28.Value = True Then
                .Cells(157, col).Value = "AGC-150"
            ElseIf Me.OptionButton29.Value = True Then
                .Cells(157, col).Value = "ATS-270 Comap"
            ElseIf Me.OptionButton30.Value = True Then
                .Cells(157, col).Value = "No Incluido"
            End If
        '============= G)
            IF Dato1 = "01" then
                If Me.OptionButton43.Value = True Then
                    .Cells(158, col).Value = "50/5A Cl 5P20 10VA 17.5kV"
                ElseIf Me.OptionButton47.Value = True Then
                    .Cells(158, col).Value = "100/5A Cl 5P20 10VA 17.5kV"
                ElseIf Me.OptionButton83.Value = True Then
                    .Cells(158, col).Value = "150/5A Cl 5P20 10VA 17.5kV"
                ElseIf Me.OptionButton87.Value = True Then
                    .Cells(158, col).Value = "200/5A Cl 5P20 10VA 17.5kV"
                ElseIf Me.OptionButton44.Value = True Then
                    .Cells(158, col).Value = "50/5A Cl 10P20 10VA 17.5kV"
                ElseIf Me.OptionButton48.Value = True Then
                    .Cells(158, col).Value = "100/5A Cl 10P20 10VA 17.5kV"
                ElseIf Me.OptionButton84.Value = True Then
                    .Cells(158, col).Value = "150/5A Cl 10P20 10VA 17.5kV"
                ElseIf Me.OptionButton88.Value = True Then
                    .Cells(158, col).Value = "200/5A Cl 10P20 10VA 17.5kV"
                ElseIf Me.OptionButton45.Value = True Then
                    .Cells(158, col).Value = "50/5A N1: 0.5S N2:5P20 10VA 17.5kV"
                ElseIf Me.OptionButton81.Value = True Then
                    .Cells(158, col).Value = "100/5A N1: 0.5S N2:5P20 10VA 17.5kV"
                ElseIf Me.OptionButton85.Value = True Then
                    .Cells(158, col).Value = "150/5A N1: 0.5S N2:5P20 10VA 17.5kV"
                ElseIf Me.OptionButton89.Value = True Then
                    .Cells(158, col).Value = "200/5A N1: 0.5S N2:5P20 10VA 17.5kV"
                ElseIf Me.OptionButton46.Value = True Then
                    .Cells(158, col).Value = "50/5A N1: 0.5S N2:10P20 10VA 17.5kV"
                ElseIf Me.OptionButton82.Value = True Then
                    .Cells(158, col).Value = "100/5A N1: 0.5S N2:10P20 10VA 17.5kV"
                ElseIf Me.OptionButton86.Value = True Then
                    .Cells(158, col).Value = "150/5A N1: 0.5S N2:10P20 10VA 17.5kV"
                ElseIf Me.OptionButton90.Value = True Then
                    .Cells(158, col).Value = "200/5A N1: 0.5S N2:10P20 10VA 17.5kV"
                ElseIf Me.OptionButton42.Value = True Then
                    .Cells(158, col).Value = "LPCT's 5-1250A / 22.5mV Cl 5P250"
                ElseIf Me.OptionButton91.Value = True Then
                    .Cells(158, col).Value = "No Incluido"
                End If
            elseif Dato1 = "02" Then 
                If Me.OptionButton43.Value = True Then
                    .Cells(158, col).Value = "50/5A Cl 5P20 10VA 34.5kV"
                ElseIf Me.OptionButton47.Value = True Then
                    .Cells(158, col).Value = "100/5A Cl 5P20 10VA 34.5kV"
                ElseIf Me.OptionButton83.Value = True Then
                    .Cells(158, col).Value = "150/5A Cl 5P20 10VA 34.5kV"
                ElseIf Me.OptionButton87.Value = True Then
                    .Cells(158, col).Value = "200/5A Cl 5P20 10VA 34.5kV"
                ElseIf Me.OptionButton44.Value = True Then
                    .Cells(158, col).Value = "50/5A Cl 10P20 10VA 34.5kV"
                ElseIf Me.OptionButton48.Value = True Then
                    .Cells(158, col).Value = "100/5A Cl 10P20 10VA 34.5kV"
                ElseIf Me.OptionButton84.Value = True Then
                    .Cells(158, col).Value = "150/5A Cl 10P20 10VA 34.5kV"
                ElseIf Me.OptionButton88.Value = True Then
                    .Cells(158, col).Value = "200/5A Cl 10P20 10VA 34.5kV"
                ElseIf Me.OptionButton45.Value = True Then
                    .Cells(158, col).Value = "50/5A N1: 0.5S N2:5P20 10VA 34.5kV"
                ElseIf Me.OptionButton81.Value = True Then
                    .Cells(158, col).Value = "100/5A N1: 0.5S N2:5P20 10VA 34.5kV"
                ElseIf Me.OptionButton85.Value = True Then
                    .Cells(158, col).Value = "150/5A N1: 0.5S N2:5P20 10VA 34.5kV"
                ElseIf Me.OptionButton89.Value = True Then
                    .Cells(158, col).Value = "200/5A N1: 0.5S N2:5P20 10VA 34.5kV"
                ElseIf Me.OptionButton46.Value = True Then
                    .Cells(158, col).Value = "50/5A N1: 0.5S N2:10P20 10VA 34.5kV"
                ElseIf Me.OptionButton82.Value = True Then
                    .Cells(158, col).Value = "100/5A N1: 0.5S N2:10P20 10VA 34.5kV"
                ElseIf Me.OptionButton86.Value = True Then
                    .Cells(158, col).Value = "150/5A N1: 0.5S N2:10P20 10VA 34.5kV"
                ElseIf Me.OptionButton90.Value = True Then
                    .Cells(158, col).Value = "200/5A N1: 0.5S N2:10P20 10VA 34.5kV"
                ElseIf Me.OptionButton42.Value = True Then
                    .Cells(158, col).Value = "LPCT's 5-1250A / 22.5mV Cl 5P250"
                ElseIf Me.OptionButton91.Value = True Then
                    .Cells(158, col).Value = "No Incluido"
                End If
            End if 
        '============= H)
            if Dato1 = "01"
                If Me.OptionButton49.Value = True Then
                    .Cells(159, col).Value = "13200√3/120√3 CL 0.2 10VA 17,5kV"
                ElseIf Me.OptionButton52.Value = True Then
                    .Cells(159, col).Value = "13200√3/120√3 N1: 0.5 N2:3P 10VA"
                ElseIf Me.OptionButton72.Value = True Then
                    .Cells(159, col).Value = "13800√3/120√3 CL 0.5 10VA"
                ElseIf Me.OptionButton78.Value = True Then
                    .Cells(159, col).Value = "13800√3 : 120√3 N1: CL0.5 N2: 3P 10VA"
                ElseIf Me.OptionButton73.Value = True Then
                    .Cells(159, col).Value = "11400√3/120√3 CL 3P 10VA "
                ElseIf Me.OptionButton50.Value = True Then
                    .Cells(159, col).Value = "13200√3/120√3 CL 0.5 10VA"
                ElseIf Me.OptionButton53.Value = True Then
                    .Cells(159, col).Value = "13200√3/120√3 N1:CL 0.2 N2:3P 10VA"
                ElseIf Me.OptionButton71.Value = True Then
                    .Cells(159, col).Value = "13800√3/120√3 CL 3P 10VA"
                ElseIf Me.OptionButton77.Value = True Then
                    .Cells(159, col).Value = "11400√3/120√3 N1:CL 0.2 N2:3P 10VA"
                ElseIf Me.OptionButton75.Value = True Then
                    .Cells(159, col).Value = "11400√3/120√3 CL 0.2 10VA "
                ElseIf Me.OptionButton70.Value = True Then
                    .Cells(159, col).Value = "13800√3/120√3 N1:CL 0.2 N2:3P 10VA"
                ElseIf Me.OptionButton51.Value = True Then
                    .Cells(159, col).Value = "13200√3/120√3 CL 3P 10VA"
                ElseIf Me.OptionButton74.Value = True Then
                    .Cells(159, col).Value = "11400√3/120√3 CL 0.5 10VA"
                ElseIf Me.OptionButton76.Value = True Then
                    .Cells(159, col).Value = "11400√3/120√3 CL 0.2 10VA"
                ElseIf Me.OptionButton69.Value = True Then
                    .Cells(159, col).Value = "13800√3/120√3 CL 0.2 10VA"
                ElseIf Me.OptionButton54.Value = True Then
                    .Cells(159, col).Value = "No Incluido"
                End If
            elseif Dato = "02"
                If Me.OptionButton49.Value = True Then
                    .Cells(159, col).Value = "34500√3/120√3V CL0.2 10VA 36kV"
                ElseIf Me.OptionButton52.Value = True Then
                    .Cells(159, col).Value = "34500√3/120√3 V N1:0.2 N2:3P 10VA36kV"
                ElseIf Me.OptionButton72.Value = True Then
                    .Cells(159, col).Value = " 34500√3/120√3V CL0.5 10VA 36kV"
                ElseIf Me.OptionButton78.Value = True Then
                    .Cells(159, col).Value = "34500√3/120√3V CL3P 10VA 36kV"
                ElseIf Me.OptionButton73.Value = True Then
                    .Cells(159, col).Value = "34500√3/120√3V N1: 0.5 N2:3P 10VA 36kV"
                ElseIf Me.OptionButton50.Value = True Then
                    .Cells(159, col).Value = "No Incluido"
                end if 
            end if    
        '============= I)   (fila asumida: 167)
            If Me.OptionButton79.Value = True Then
                .Cells(167, col).Value = "No Incluido"
            ElseIf Me.OptionButton80.Value = True Then
                .Cells(167, col).Value = "KIT-BARRAJE-MT"
            End If
        '============= J)
            If Me.OptionButton55.Value = True Then
                .Cells(161, col).Value = "PM5340"
            ElseIf Me.OptionButton56.Value = True Then
                .Cells(161, col).Value = "PM5560"
            ElseIf Me.OptionButton57.Value = True Then
                .Cells(161, col).Value = "PM8240"
            ElseIf Me.OptionButton58.Value = True Then
                .Cells(161, col).Value = "No Incluido"
            End If
        '============= K)
            If Me.OptionButton59.Value = True Then
                .Cells(165, col).Value = "Incluido"
            ElseIf Me.OptionButton60.Value = True Then
                .Cells(165, col).Value = "No Incluido"
            End If
        '============= L)
            If Me.OptionButton61.Value = True Then
                .Cells(163, col).Value = "Incluido"
            ElseIf Me.OptionButton62.Value = True Then
                .Cells(163, col).Value = "No Incluido"
            End If
        '============= M)
            If Me.OptionButton63.Value = True Then
                .Cells(166, col).Value = "400mm"
            ElseIf Me.OptionButton64.Value = True Then
                .Cells(166, col).Value = "600mm"
            ElseIf Me.OptionButton65.Value = True Then
                .Cells(166, col).Value = "No Incluido"
            End If
        'referencia
            .Cells(171, col).Value = Me.Rf1.Caption
    End With
   
    MsgBox "Datos Cargados a la ficha tecnica", vbInformation, "Aviso"
    Codigo_unifilar
    Oferta_Tecnica 
    'cerrar el formulario
    Unload Me
End Sub
' tomar valores para codigo bloque unifilar
Public Sub Codigo_unifilar()
    Dim codigo_DM1A As String
    Dim Cond1 As Boolean, Cond2 As Boolean, Cond3 As Boolean
    Dato2 = "04"
    If Me.OptionButton17.Value = True Then
        Dato3 = "01"
    ElseIf Me.OptionButton16.Value = True Then
        Dato3 = "02"
    End If
    ' Condición 1
    Cond1 = HayActivoEnLista(42,43,44,45,46,47,48,81,82,83,84,85,86,87,88,89,90)
    ' Condición 2 (el 54 = "No", por eso no está en la lista)
    Cond2 = HayActivoEnLista(49, 50, 51, 52, 53, 69, 72, 71, 70, 78, 75, 74, 73, 77, 76)
    ' Condición 3 (el 58 = "No", por eso no está en la lista)
    Cond3 = HayActivoEnLista(55, 56, 57)
    If Cond1 And Cond2 And Cond3 Then
        Dato4 = "03"
    ElseIf Cond1 And Cond2 Then
        Dato4 = "02"
    ElseIf Cond1 Then
        Dato4 = "01"
    Else
        Dato4 = ""
    End If
    if Me.OptionButton66.Value = True Then
        Dato5 = "01"
    elseIf Me.OptionButton67.Value = True Then
        Dato5 = "02"
    elseIf Me.OptionButton68.Value = True Then
        Dato5 = "03"
    Else
        Dato5 = ""    
    End If
        'MsgBox "Dato1 = [" & Dato1 & "]" & vbCrLf & _
           "Dato2 = [" & Dato2 & "]" & vbCrLf & _
           "Dato3 = [" & Dato3 & "]" & vbCrLf & _
           "Dato4 = [" & Dato4 & "]" & vbCrLf & _
           "Dato5 = [" & Dato5 & "]" & vbCrLf & vbCrLf & _
           "Codigo = " & codigo_DM1A, vbInformation, "Revision de variables"
    codigo_DM1A = "UN_" & Dato1 & Dato2 & Dato3 & Dato4 & Dato5
    If PosicionUnifilarActual = 0 Then
        MsgBox "No se ha definido la posicion (H1-H9) para este bloque.", vbExclamation
        Exit Sub
    End If
    ' Ancho del bloque segun Dato1
    Dim anchoBloque As Long
    Select Case Dato1
        Case "01": anchoBloque = 34
        Case "02": anchoBloque = 51
        Case Else
            MsgBox "Dato1 no valido (" & Dato1 & "). No se puede determinar el ancho del bloque.", vbExclamation
            Exit Sub
    End Select
    Asignar_Posicion_Unifilar PosicionUnifilarActual, codigo_DM1A, anchoBloque
End Sub

Private Function HayActivoEnLista(ParamArray numeros() As Variant) As Boolean
    Dim n As Variant
    For Each n In numeros
        If Me.Controls("OptionButton" & n).Value = True Then
            HayActivoEnLista = True
            Exit Function
        End If
    Next n
    HayActivoEnLista = False
End Function
'========== Registrar en OFERTA TECNICA
Public Sub Oferta_Tecnica()
    Const TOTAL_REFS As Long = 14          ' Rf1 ... Rf14
    Dim refs() As String, cants() As String, i As Long

    ReDim refs(1 To TOTAL_REFS)
    ReDim cants(1 To TOTAL_REFS)
    For i = 1 To TOTAL_REFS
        refs(i) = CaptionDe("Rf" & i)
        cants(i) = CaptionDe("Ct" & i)
    Next i

        RegistrarCeldaEnOferta DescripcionCelda(), refs, cants, LineasPorDefecto()
End Sub

' Descripcion de la celda principal (fila n.1) segun las opciones elegidas
Private Function DescripcionCelda() As String
    Dim kV As String, amp As String, kA As String

    ' Tension segun el boton seleccionado
    If Me.OptionButton94.Value Then
        kV = "36kV"
    ElseIf Me.OptionButton2.Value Then
        kV = "24kV"
    Else
        kV = "17.5kV"
    End If

    amp = IIf(Me.OptionButton6.Value, "630A", "1250A")
    kA = IIf(Me.OptionButton9.Value, "20kA", "25kA")

    DescripcionCelda = "Celda interruptor tipo SM6 DM1-A " & kV & ", " & amp & _
                       ", " & kA & ". Motor 120Vac"

    ' LPCT: si se marca el boton 47, o siempre cuando Dato1 = "02"
    If Me.OptionButton47.Value Or Dato1 = "02" Then
        DescripcionCelda = DescripcionCelda & " + LPCT"
    End If
End Function
' Lineas de la configuracion por defecto que siguen activas (solo descripcion)
Private Function LineasPorDefecto() As Collection
    Dim c As New Collection
    IF Dato1 = "01" then
        If Me.OptionButton17.Value Then c.Add "3 Sensores TH110"
        If Me.OptionButton23.Value Then c.Add "Indicador de tensión Easergy VPIS (9-17) KV"
        If Me.OptionButton27.Value Then c.Add "Relé de protección P3U30-7AAA2CCAA"
        If Me.OptionButton42.Value Then c.Add "3 LPCT's 5-1250A / 22.5mV Cl 5P250"
    elseif Dato1 = "02" then
        If Me.OptionButton17.Value Then c.Add "3 Sensores TH110"
        If Me.OptionButton99.Value Then c.Add "Indicador de tensión Easergy VPIS (26-50)kV"
        If Me.OptionButton27.Value Then c.Add "Relé de protección P3U30-7AAA2CCAA"
        If Me.OptionButton42.Value Then c.Add "3 LPCT's 5-1250A / 22.5mV Cl 5P250"
    end if 
    Set LineasPorDefecto = c
End Function

' Lee el Caption de un control; si el control no existe devuelve ""
Private Function CaptionDe(ByVal nombre As String) As String
    On Error Resume Next
    CaptionDe = Trim$(Me.Controls(nombre).Caption)
End Function 

