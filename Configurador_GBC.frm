VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Configurador_GBC 
   Caption         =   "GBC"
   ClientHeight    =   5970
   ClientLeft      =   -1640
   ClientTop       =   -460
   ClientWidth     =   5260
   OleObjectBlob   =   "Configurador_GBC.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "Configurador_GBC"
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
    msgbox Dato1 
    If Dato1 = "01" then
        Me.OptionButton1.Value = True
        Me.OptionButton7.Value = True
        Me.OptionButton9.Value = True
        Me.OptionButton10.Value = True
        Me.OptionButton12.Value = True
        Me.OptionButton85.Enabled = False
        Me.OptionButton86.Enabled = False
        Me.OptionButton87.Enabled = False
        Me.OptionButton88.Enabled = False
        'A)
            Me.OptionButton14.Caption = "5/5A Clase 0.5s 10VA 17,5kV"
            Me.OptionButton15.Caption = "7.5/5A Clase 0.5s10VA 17,5kV"
            Me.OptionButton16.Caption = "10/5A Clase 0.5s 10VA 17,5kV"
            Me.OptionButton17.Caption = "15/5A Clase 0.5s 10VA 17,5kV"
            Me.OptionButton18.Caption = "20/5A Clase 0.5s 10VA 17,5kV"
            Me.OptionButton19.Caption = "25/5A Clase 0.5s 10VA 17,5kV"
            Me.OptionButton20.Caption = "30/5A Clase 0.5s 10VA 17,5kV"
            Me.OptionButton21.Caption = "40/5A Clase 0.5s 10VA 17,5kV"
            Me.OptionButton22.Caption = "50/5A Clase 0.5s 10VA 17,5kV"
            Me.OptionButton23.Caption = "60/5A Clase 0.5s 10VA 17,5kV"
            Me.OptionButton24.Caption = "70/5A Clase 0.5s 10VA 17,5kV"
            Me.OptionButton25.Caption = "80/5A Clase 0.5s 10VA 17,5kV"
            Me.OptionButton26.Caption = "100/5A Clase 0.5s 10VA 17,5kV"
            Me.OptionButton27.Caption = "5/5A Clase 0.2s 10VA 17,5kV"
            Me.OptionButton28.Caption = "7.5/5A Clase 0.2s10VA 17,5kV"
            Me.OptionButton29.Caption = "10/5A Clase 0.2s 10VA 17,5kV"
            Me.OptionButton30.Caption = "15/5A Clase 0.2s 10VA 17,5kV"
            Me.OptionButton31.Caption = "20/5A Clase 0.2s 10VA 17,5kV"
            Me.OptionButton32.Caption = "25/5A Clase 0.2s 10VA 17,5kV"
            Me.OptionButton33.Caption = "30/5A Clase 0.2s 10VA 17,5kV"
            Me.OptionButton34.Caption = "40/5A Clase 0.2s 10VA 17,5kV"
            Me.OptionButton35.Caption = "50/5A Clase 0.2s 10VA 17,5kV"
            Me.OptionButton36.Caption = "60/5A Clase 0.2s 10VA 17,5kV"
            Me.OptionButton37.Caption = "70/5A Clase 0.2s 10VA 17,5kV"
            Me.OptionButton38.Caption = "80/5A Clase 0.2s 10VA 17,5kV"
            Me.OptionButton39.Caption = "100/5A Clase 0.2s 10VA 17,5kV"
            Me.OptionButton40.Caption = "NO"
        'B) 
            Me.OptionButton41.Caption = "13200√3/120√3 CL 0.2 10VA 17,5kV"
            Me.OptionButton42.Caption = "13200√3/120√3 CL 0.5 10VA "
            Me.OptionButton43.Caption = "13200√3/120√3 CL 3P 10VA "
            Me.OptionButton44.Caption = "13200√3/120√3 N1: 0.5 N2:3P 10VA "
            Me.OptionButton45.Caption = "13200v3/120v3 N1:CL 0.2 N2:3P 10VA "
            Me.OptionButton74.Caption = "13800√3/120√3 CL 0.2 10VA"
            Me.OptionButton75.Caption = "13800√3/120√3 CL 0.5 10VA "
            Me.OptionButton76.Caption = "13800√3/120√3 CL 3P 10VA "
            Me.OptionButton77.Caption = "13800√3/120√3 N1:CL 0.2 N2:3P 10VA "
            Me.OptionButton78.Caption = "13800√3 : 120√3 N1: CL0.5 N2: 3P 10VA"
            Me.OptionButton79.Caption = "11400√3/120√3 CL 0.2 10VA"
            Me.OptionButton80.Caption = "11400√3/120√3 CL 0.5 10VA"
            Me.OptionButton81.Caption = "11400√3/120√3 CL 3P 10VA"
            Me.OptionButton82.Caption = "11400√3/120√3 N1:CL 0.2 N2:3P 10VA"
            Me.OptionButton83.Caption = "11400√3/120√3 CL 0.2 10VA"
            Me.OptionButton40.Caption = "No"
    elseif Dato1 = "02" then
        Me.OptionButton1.enabled = false
        Me.OptionButton2.enabled = false
        Me.OptionButton3.enabled = false
        Me.OptionButton4.enabled = false
        Me.OptionButton5.enabled = false
        Me.OptionButton12.enabled = false
        Me.OptionButton13.enabled = false

        Me.OptionButton9.Value = True
        Me.OptionButton74.Value = True
        Me.OptionButton10.Value = True
        Me.OptionButton85.Value = True
        Me.OptionButton86.Value = True
        Me.OptionButton87.Value = True
        'A)
            Me.OptionButton14.Caption = "5/5A Clase 0.5s 10VA 36kV"
            Me.OptionButton15.Caption = "7.5/5A Clase 0.5s10VA 36kV"
            Me.OptionButton16.Caption = "10/5A Clase 0.5s 10VA 36kV"
            Me.OptionButton17.Caption = "15/5A Clase 0.5s 10VA 36kV"
            Me.OptionButton18.Caption = "20/5A Clase 0.5s 10VA 36kV"
            Me.OptionButton19.Caption = "25/5A Clase 0.5s 10VA 36kV"
            Me.OptionButton20.Caption = "30/5A Clase 0.5s 10VA 36kV"
            Me.OptionButton21.Caption = "40/5A Clase 0.5s 10VA 36kV"
            Me.OptionButton22.Caption = "50/5A Clase 0.5s 10VA 36kV"
            Me.OptionButton23.Caption = "60/5A Clase 0.5s 10VA 36kV"
            Me.OptionButton24.Caption = "70/5A Clase 0.5s 10VA 36kV"
            Me.OptionButton25.Caption = "80/5A Clase 0.5s 10VA 36kV"
            Me.OptionButton26.Caption = "100/5A Clase 0.5s 10VA 36kV"
            Me.OptionButton27.Caption = "5/5A Clase 0.2s 10VA 36kV"
            Me.OptionButton28.Caption = "7.5/5A Clase 0.2s10VA 36kV"
            Me.OptionButton29.Caption = "10/5A Clase 0.2s 10VA 36kV"
            Me.OptionButton30.Caption = "15/5A Clase 0.2s 10VA 36kV"
            Me.OptionButton31.Caption = "20/5A Clase 0.2s 10VA 36kV"
            Me.OptionButton32.Caption = "25/5A Clase 0.2s 10VA 36kV"
            Me.OptionButton33.Caption = "30/5A Clase 0.2s 10VA 36kV"
            Me.OptionButton34.Caption = "40/5A Clase 0.2s 10VA 36kV"
            Me.OptionButton35.Caption = "50/5A Clase 0.2s 10VA 36kV"
            Me.OptionButton36.Caption = "60/5A Clase 0.2s 10VA 36kV"
            Me.OptionButton37.Caption = "70/5A Clase 0.2s 10VA 36kV"
            Me.OptionButton38.Caption = "80/5A Clase 0.2s 10VA 36kV"
            Me.OptionButton39.Caption = "100/5A Clase 0.2s 10VA 36kV"
            Me.OptionButton40.Caption = "NO"
        'B) 
            Me.OptionButton41.Caption = "34500√3/120√3V CL0.2 10VA 36kV"
            Me.OptionButton42.Caption = " 34500√3/120√3V CL0.5 10VA 36kV"
            Me.OptionButton43.Caption = "34500√3/120√3V CL3P 10VA 36kV"
            Me.OptionButton44.Caption = "34500√3/120√3V N1: 0.5 N2:3P 10VA 36kV"
            Me.OptionButton45.Caption = "34500√3/120√3 V N1:0.2 N2:3P 10VA36kV"
            Me.OptionButton74.Caption = "NO"
            Me.OptionButton75.Visible = false
            Me.OptionButton76.Visible = false
            Me.OptionButton77.Visible = false
            Me.OptionButton78.Visible = false
            Me.OptionButton79.Visible = false
            Me.OptionButton80.Visible = false
            Me.OptionButton81.Visible = false
            Me.OptionButton82.Visible = false
            Me.OptionButton83.Visible = false
            Me.OptionButton40.Visible = false
            Me.OptionButton46.Visible = false
           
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
'============= 1)
    Private Sub OptionButton68_Click()
        if Dato1 = "01" then
            SetRef OptionButton68.Value, Me.Rf1, Me.Ct1, "SE-GBC-A-24KV", "1"
        elseif Dato1 = "02" then
            SetRef OptionButton68.Value, Me.Rf1, Me.Ct1, "SE-GBC-A-36KV", "1"
        end if 
    End Sub
    Private Sub OptionButton69_Click()
        if Dato1 = "01" then
            SetRef OptionButton69.Value, Me.Rf1, Me.Ct1, "SE-GBC-B-24KV", "1"
        elseif Dato1 = "02" then
            SetRef OptionButton69.Value, Me.Rf1, Me.Ct1, "SE-GBC-B-36KV", "1"
        end if 
    End Sub
    Private Sub OptionButton70_Click() 
        if Dato1 = "01" then
            SetRef OptionButton70.Value, Me.Rf1, Me.Ct1, "SE-GBC-C-24KV", "1"
        elseif Dato1 = "02" then
            SetRef OptionButton70.Value, Me.Rf1, Me.Ct1, "SE-GBC-C-36KV", "1"
        end if 
    End Sub
    Private Sub OptionButton71_Click()
        if Dato1 = "01" then
            SetRef OptionButton71.Value, Me.Rf1, Me.Ct1, "SE-GBC-D-24KV", "1"
        elseif Dato1 = "02" then
            SetRef OptionButton71.Value, Me.Rf1, Me.Ct1, "SE-GBC-C-36KV", "1"
        end if 
    End Sub
'============= A)
    Private Sub OptionButton14_Click()
        if Dato1 = "01" then 
            setRef optionButton14.value, Me.Rf2, Me.Ct2,"CTMT_17,5_5/5_0.5S_BR","3"
        elseif Dato1 = "02" then
            setRef optionButton14.value, Me.Rf2, Me.Ct2,"CTMT_34,5_5/5_0.5S_BR","3"
        end if 
    end sub
    Private Sub OptionButton15_Click()
        if Dato1 = "01" then 
            setRef optionButton15.value, Me.Rf2, Me.Ct2,"CTMT_17,5_7.5/5_0.5S_BR","3"
        elseif Dato1 = "02" then
            setRef optionButton15.value, Me.Rf2, Me.Ct2,"CTMT_34,5_7.5/5_0.5S_BR","3"
        end if 
    end sub
    Private Sub OptionButton16_Click()
        if Dato1 = "01" then 
            setRef optionButton16.value, Me.Rf2, Me.Ct2,"CTMT_17,5_10/5_0.5S_BR","3"
        elseif Dato1 = "02" then
            setRef optionButton16.value, Me.Rf2, Me.Ct2,"CTMT_34,5_10/5_0.5S_BR","3"
        end if 
    end sub
    Private Sub OptionButton17_Click()
        if Dato1 = "01" then 
            setRef optionButton17.value, Me.Rf2, Me.Ct2,"CTMT_17,5_15/5_0.5S_BR","3"
        elseif Dato1 = "02" then
            setRef optionButton17.value, Me.Rf2, Me.Ct2,"CTMT_34,5_15/5_0.5S_BR","3"
        end if 
    end sub
    Private Sub OptionButton18_Click()
        if Dato1 = "01" then 
            setRef optionButton18.value, Me.Rf2, Me.Ct2,"CTMT_17,5_20/5_0.5S_BR","3"
        elseif Dato1 = "02" then
            setRef optionButton18.value, Me.Rf2, Me.Ct2,"CTMT_34,5_20/5_0.5S_BR","3"
        end if 
    end sub
    Private Sub OptionButton19_Click()
        if Dato1 = "01" then 
            setRef optionButton19.value, Me.Rf2, Me.Ct2,"CTMT_17,5_25/5_0.5S_BR","3"
        elseif Dato1 = "02" then
            setRef optionButton19.value, Me.Rf2, Me.Ct2,"CTMT_34,5_25/5_0.5S_BR","3"
        end if 
    end sub
    Private Sub OptionButton20_Click()
        if Dato1 = "01" then 
            setRef optionButton20.value, Me.Rf2, Me.Ct2,"CTMT_17,5_30/5_0.5S_BR","3"
        elseif Dato1 = "02" then
            setRef optionButton20.value, Me.Rf2, Me.Ct2,"CTMT_34,5_30/5_0.5S_BR","3"
        end if 
    end sub
    Private Sub OptionButton21_Click()
        if Dato1 = "01" then 
            setRef optionButton21.value, Me.Rf2, Me.Ct2,"CTMT_17,5_40/5_0.5S_BR","3"
        elseif Dato1 = "02" then
            setRef optionButton21.value, Me.Rf2, Me.Ct2,"CTMT_34,5_40/5_0.5S_BR","3"
        end if 
    end sub
    Private Sub OptionButton22_Click()
        if Dato1 = "01" then 
            setRef optionButton22.value, Me.Rf2, Me.Ct2,"CTMT_17,5_50/5_5P20_BR","3"
        elseif Dato1 = "02" then
            setRef optionButton22.value, Me.Rf2, Me.Ct2,"CTMT_34,5_50/5_0.5S_BR","3"
        end if 
    end sub
    Private Sub OptionButton23_Click()
        if Dato1 = "01" then 
            setRef optionButton23.value, Me.Rf2, Me.Ct2,"CTMT_17,5_60/5_0.5S_BR","3"
        elseif Dato1 = "02" then
            setRef optionButton23.value, Me.Rf2, Me.Ct2,"CTMT_34,5_60/5_0.5S_BR","3"
        end if 
    end sub
    Private Sub OptionButton24_Click()
        if Dato1 = "01" then 
            setRef optionButton24.value, Me.Rf2, Me.Ct2,"CTMT_17,5_70/5_0.5S_BR","3"
        elseif Dato1 = "02" then
            setRef optionButton24.value, Me.Rf2, Me.Ct2,"CTMT_34,5_70/5_0.5S_BR","3"
        end if 
    end sub
    Private Sub OptionButton25_Click()
        if Dato1 = "01" then 
            setRef optionButton25.value, Me.Rf2, Me.Ct2,"CTMT_17,5_80/5_0.5S_BR","3"
        elseif Dato1 = "02" then
            setRef optionButton25.value, Me.Rf2, Me.Ct2,"CTMT_34,5_80/5_0.5S_BR","3"
        end if 
    end sub
    Private Sub OptionButton26_Click()
        if Dato1 = "01" then 
            setRef optionButton26.value, Me.Rf2, Me.Ct2,"CTMT_17,5_100/5_0.2S_BR","3"
        elseif Dato1 = "02" then
            setRef optionButton26.value, Me.Rf2, Me.Ct2,"CTMT_34,5_100/5_0.5S_BR","3"
        end if 
    end sub
    Private Sub OptionButton27_Click()
        if Dato1 = "01" then 
            SetRef OptionButton27.Value, Me.Rf2, Me.Ct2, "CTMT_17,5_100/5_0.5S_BR", "3"
        elseif Dato1 = "02" then
            setRef optionButton27.value, Me.Rf2, Me.Ct2, "CTMT_34,5_100/5_0.5S_BR","3"
        end if 
    End Sub
    Private Sub OptionButton28_Click()
        if Dato1 = "01" then 
            SetRef OptionButton28.Value, Me.Rf2, Me.Ct2, "CTMT_17,5_7.5/5_0.2s_BR", "3"
        elseif Dato1 = "02" then
            setRef optionButton28.value, Me.Rf2, Me.Ct2, "CTMT_34,5_5/5_0.2S_BR","3"
        end if 
    End Sub
    Private Sub OptionButton29_Click()
        if Dato1 = "01" then 
            SetRef OptionButton29.Value, Me.Rf2, Me.Ct2, "CTMT_17,5_10/5_0.2s_BR", "3"
        elseif Dato1 = "02" then
            setRef optionButton29.value, Me.Rf2, Me.Ct2, "CTMT_34,5_10/5_0.2S_BR", "3"
        end if 
    End Sub
    Private Sub OptionButton30_Click()
        if Dato1 = "01" then 
            SetRef OptionButton30.Value, Me.Rf2, Me.Ct2, "CTMT_17,5_15/5_0.2s_BR", "3"
        elseif Dato1 = "02" then
            setRef optionButton30.value, Me.Rf2, Me.Ct2, "CTMT_34,5_20/5_0.2S_BR","3"
        end if 
    End Sub
    Private Sub OptionButton31_Click()
        if Dato1 = "01" then 
            SetRef OptionButton31.Value, Me.Rf2, Me.Ct2, "CTMT_17,5_20/5_0.2s_BR", "3"
        elseif Dato1 = "02" then
            setRef optionButton31.value, Me.Rf2, Me.Ct2, "CTMT_34,5_25/5_0.2S_BR","3"
        end if 
    End Sub
    Private Sub OptionButton32_Click()
        if Dato1 = "01" then 
            SetRef OptionButton32.Value, Me.Rf2, Me.Ct2, "CTMT_17,5_25/5_0.2s_BR", "3"
        elseif Dato1 = "02" then
            setRef optionButton32.value, Me.Rf2, Me.Ct2, "CTMT_34,5_30/5_0.2S_BR","3"
        end if 
    End Sub
    Private Sub OptionButton33_Click()
        if Dato1 = "01" then 
            SetRef OptionButton33.Value, Me.Rf2, Me.Ct2, "CTMT_17,5_30/5_0.2s_BR", "3"
        elseif Dato1 = "02" then
            setRef optionButton33.value, Me.Rf2, Me.Ct2, "CTMT_34,5_40/5_0.2S_BR","3"
        end if
    End Sub
    Private Sub OptionButton34_Click()
        if Dato1 = "01" then 
            SetRef OptionButton34.Value, Me.Rf2, Me.Ct2, "CTMT_17,5_40/5_0.2s_BR", "3"
        elseif Dato1 = "02" then
            setRef optionButton34.value, Me.Rf2, Me.Ct2, "CTMT_34,5_40/5_0.2S_BR","3"
        end if
    End Sub
    Private Sub OptionButton35_Click()
        if Dato1 = "01" then 
            SetRef OptionButton35.Value, Me.Rf2, Me.Ct2, "CTMT_17,5_50/5_0.2s_BR", "3"
        elseif Dato1 = "02" then
            setRef optionButton35.value, Me.Rf2, Me.Ct2, "CTMT_34,5_50/5_0.2S_BR","3"
        end if
    End Sub
    Private Sub OptionButton36_Click()
        if Dato1 = "01" then 
            SetRef OptionButton36.Value, Me.Rf2, Me.Ct2, "CTMT_17,5_60/5_0.2s_BR", "3"
        elseif Dato1 = "02" then
            setRef optionButton36.value, Me.Rf2, Me.Ct2,"CTMT_34,5_60/5_0.2S_BR", "3"
        end if
    End Sub
    Private Sub OptionButton37_Click()
        if Dato1 = "01" then 
            SetRef OptionButton37.Value, Me.Rf2, Me.Ct2, "CTMT_17,5_70/5_0.2s_BR", "3"
        elseif Dato1 = "02" then
            setRef optionButton37.value, Me.Rf2, Me.Ct2,"CTMT_34,5_70/5_0.2S_BR","3"
        end if
    End Sub
    Private Sub OptionButton38_Click()
        if Dato1 = "01" then 
            SetRef OptionButton38.Value, Me.Rf2, Me.Ct2, "CTMT_17,5_80/5_0.2s_BR", "3"
        elseif Dato1 = "02" then
            SetRef OptionButton38.Value, Me.Rf2, Me.Ct2, "CTMT_34,5_80/5_0.2S_BR", "3"
        end if
    End Sub
    Private Sub OptionButton39_Click()
        if Dato1 = "01" then 
            SetRef OptionButton39.Value, Me.Rf2, Me.Ct2, "CTMT_17,5_100/5_0.2s_BR", "3"
        elseif Dato1 = "02" then
            SetRef OptionButton39.Value, Me.Rf2, Me.Ct2, "CTMT_34,5_100/5_0.2S_BR", "3"
        end if
    End Sub
    Private Sub OptionButton40_Click()
        if Dato1 = "01" then 
            SetRef OptionButton40.Value, Me.Rf2, Me.Ct2, "", ""
        elseif Dato1 = "02" then
            SetRef OptionButton40.Value, Me.Rf2, Me.Ct2, "", ""
        end if
    End Sub
'============= B)
    Private Sub OptionButton41_Click()
        if Dato1 = "01" then
            SetRef OptionButton41.Value, Me.Rf3, Me.Ct3, "PTMT_17,5_13,2/120_0.2_BR", "3"
        elseif Dato1 ="02" then
            SetRef OptionButton41.Value, Me.Rf3, Me.Ct3, "PTMT_34,5_13,2/120_0.2_AL", "3"
        end if 
    End Sub
    Private Sub OptionButton42_Click()
        if Dato1 = "01" then
            SetRef OptionButton42.Value, Me.Rf3, Me.Ct3, "PTMT_17,5_13,2/120_0.5_BR", "3"
        elseif Dato1 = "02" then
            SetRef OptionButton42.Value, Me.Rf3, Me.Ct3, "PTMT_34,5_13,2/120_0.5_AL", "3"
        end if
    End Sub
    Private Sub OptionButton43_Click()
        if Dato1 = "01" then
            SetRef OptionButton43.Value, Me.Rf3, Me.Ct3, "PTMT_17,5_13,2/120_3P_BR", "3"
        elseif Dato1 = "02" then
            SetRef OptionButton43.Value, Me.Rf3, Me.Ct3, "PTMT_34,5_13,2/120_3P_BR", "3"
        end if 
    End Sub
    Private Sub OptionButton44_Click()
        if Dato1 = "01" then
            SetRef OptionButton44.Value, Me.Rf3, Me.Ct3, "PTMT_17,5_13,2/120_0.5_3P_BR", "3"
        elseif Dato1 = "02" then
            SetRef OptionButton44.Value, Me.Rf3, Me.Ct3, "PTMT_34,5_13,2/120_3P_AL", "3"
        end if 
    End Sub
    Private Sub OptionButton45_Click()
        if Dato1 = "01" then
            SetRef OptionButton45.Value, Me.Rf3, Me.Ct3, "PTMT_17,5_13,2/120_0.2_3P_BR", "3"
        elseif Dato1 = "02" then
           SetRef OptionButton45.Value, Me.Rf3, Me.Ct3, "PTMT_34,5_13,2/120_0.5_3P_BR", "3" 
        end if
    End Sub
    Private Sub OptionButton74_Click()
        if Dato1 = "01" then 
            SetRef OptionButton74.Value, Me.Rf3, Me.Ct3, "PTMT_17,5_13,8/120_0.2_BR", "3"
        elseif Dato1 = "02" then
            SetRef OptionButton74.Value, Me.Rf3, Me.Ct3, "", ""
        end if 
    End Sub
    private Sub OptionButton75_Click()
        SetRef OptionButton75.Value, Me.Rf3, Me.Ct3, "PTMT_17,5_13,8/120_0.5_BR", "3"
    End Sub
    private Sub OptionButton76_Click()
        SetRef OptionButton76.Value, Me.Rf3, Me.Ct3, "PTMT_17,5_13,8/120_3P_BR", "3"
    End Sub
    private Sub OptionButton77_Click()
        SetRef OptionButton77.Value, Me.Rf3, Me.Ct3, "PTMT_17,5_13,8/120_0.2_3P_BR", "3"
    End Sub
    private Sub OptionButton78_Click()
        SetRef OptionButton78.Value, Me.Rf3, Me.Ct3, "PTMT_17,5_13,8/120_0.5_3P_BR", "3"
    End Sub
    private Sub OptionButton79_Click()
        SetRef OptionButton79.Value, Me.Rf3, Me.Ct3, "PTMT_17,5_11,4/120_0.2_BR", "3"
    End Sub
    private Sub OptionButton80_Click()
        SetRef OptionButton80.Value, Me.Rf3, Me.Ct3, "PTMT_17,5_11,4/120_0.5_BR", "3"
    End Sub
    private Sub OptionButton81_Click()
        SetRef OptionButton81.Value, Me.Rf3, Me.Ct3, "PTMT_17,5_11,4/120_3P_BR", "3"
    End Sub
    private Sub OptionButton82_Click()
        SetRef OptionButton82.Value, Me.Rf3, Me.Ct3, "PTMT_17,5_11,4/120_0.5_3P_BR", "3"
    End Sub
    private Sub OptionButton83_Click()
        SetRef OptionButton83.Value, Me.Rf3, Me.Ct3, "PTMT_17,5_11,4/120_0.2_3P_BR", "3"
    End Sub
    Private Sub OptionButton46_Click()
        SetRef OptionButton46.Value, Me.Rf3, Me.Ct3, "", ""
    End Sub
'============= C)
    Private Sub OptionButton47_Click()
        SetRef OptionButton47.Value, Me.Rf4, Me.Ct4, "2010472000012", "1"
    End Sub
    Private Sub OptionButton48_Click()
        SetRef OptionButton48.Value, Me.Rf4, Me.Ct4, "2010472000023", "1"
    End Sub
    Private Sub OptionButton49_Click()
        SetRef OptionButton49.Value, Me.Rf4, Me.Ct4, "2010472000030", "1"
    End Sub
    Private Sub OptionButton50_Click()
        SetRef OptionButton50.Value, Me.Rf4, Me.Ct4, "2010060000003", "1"
    End Sub
    Private Sub OptionButton51_Click()
        SetRef OptionButton51.Value, Me.Rf4, Me.Ct4, "2010665000005", "1"
    End Sub
    Private Sub OptionButton52_Click()
        SetRef OptionButton52.Value, Me.Rf4, Me.Ct4, "2010401000006", "1"
    End Sub
    Private Sub OptionButton53_Click()
        SetRef OptionButton53.Value, Me.Rf4, Me.Ct4, "2010451000001", "1"
    End Sub
    Private Sub OptionButton54_Click()
        SetRef OptionButton54.Value, Me.Rf4, Me.Ct4, "METSEION7400", "1"
    End Sub
    Private Sub OptionButton55_Click()
        SetRef OptionButton55.Value, Me.Rf4, Me.Ct4, "", ""
    End Sub
'============= D)
    Private Sub OptionButton56_Click()
        SetRef OptionButton56.Value, Me.Rf5, Me.Ct5, "2010472000012", "1"
    End Sub
    'Private Sub OptionButton57_Click()
    ' SetRef OptionButton57.Value, Me.Rf5, Me.Ct5, "2010472000030", "1"
    'End Sub
    Private Sub OptionButton58_Click()
        SetRef OptionButton58.Value, Me.Rf5, Me.Ct5, "2010472000030", "1"
    End Sub
    Private Sub OptionButton59_Click()
        SetRef OptionButton59.Value, Me.Rf5, Me.Ct5, "2010060000003", "1"
    End Sub
    Private Sub OptionButton60_Click()
        SetRef OptionButton60.Value, Me.Rf5, Me.Ct5, "2010665000005", "1"
    End Sub
    Private Sub OptionButton61_Click()
        SetRef OptionButton61.Value, Me.Rf5, Me.Ct5, "2010401000006", "1"
    End Sub
    Private Sub OptionButton62_Click()
        SetRef OptionButton62.Value, Me.Rf5, Me.Ct5, "2010451000001", "1"
    End Sub
    Private Sub OptionButton63_Click()
        SetRef OptionButton63.Value, Me.Rf5, Me.Ct5, "METSEION7400", "1"
    End Sub
    Private Sub OptionButton64_Click()
        SetRef OptionButton64.Value, Me.Rf5, Me.Ct5, "Suministrado Cliente", "1"
    End Sub
    Private sub optionbutton84_click()
        SetRef OptionButton84.Value, Me.Rf5, Me.Ct5, "2010472000023", "1"
    End sub
'============= E)
    Private Sub OptionButton65_Click()
        SetRef OptionButton65.Value, Me.Rf6, Me.Ct6, "KIT-ZOCALO-400-SM6-24", "1"
    End Sub
    Private Sub OptionButton66_Click()
        SetRef OptionButton66.Value, Me.Rf6, Me.Ct6, "KIT-ZOCALO-600-SM6-24", "1"
    End Sub
    Private Sub OptionButton67_Click()
        SetRef OptionButton67.Value, Me.Rf6, Me.Ct6, "", ""
    End Sub
Private Sub Registar_Click()
    With ThisWorkbook.Sheets("FT GBC")
        '============= 1)
            If Me.OptionButton1.Value = True Then 'Voltaje nominal
                .Range("CZ32").Value = "17.5 kV"
            ElseIf Me.OptionButton2.Value = True Then
                .Range("CZ32").Value = "24 kV"
            elseif Me.OptionButton85.Value = True Then
                .Range("CZ32").Value = "36 kV"
            End If
        '============= 2)
            If Me.OptionButton3.Value = True Then 'Voltaje de operacion
                .Range("CZ36").Value = "11.4 kV"
            ElseIf Me.OptionButton4.Value = True Then
                .Range("CZ36").Value = "13.2  kV"
            ElseIf Me.OptionButton5.Value = True Then
                .Range("CZ36").Value = "13.8 kV"
            ElseIf Me.OptionButton86.Value = True Then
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
            ElseIf Me.OptionButton88.Value = True Then
                .Range("DA114").Value = "IAC-AFL 16A/1s"
            ElseIf Me.OptionButton87.Value = True Then
                .Range("DA114").Value = "IAC-AFLR 16kA/1s"
            End If
        '=== ADICIONALES QUE NO DEPENDEN DE LA SELECCION
            IF Dato1 = "01" then
                .Range("N9").Value = "Ficha técnica celda de medida GBC 24KV"
                .Range("CZ68").Value = "38KV"
                .Range("CZ72").Value = "52KA"
                .Range("DA86").Value = "2000 mm"
                .Range("DA86").Value = "750 mm"
                .Range("DA86").Value = "1400 mm"
                .Range("DA98").Value = ""
            elseif Dato2 = "02" then 
                .Range("N9").Value = "Ficha técnica celda de medida GBC 36KV"
                .Range("CZ68").Value = "70 KV"
                .Range("CZ72").Value = "41 KA"
                .Range("DA86").Value = "2250 mm"
                .Range("DA86").Value = "750 mm"
                .Range("DA86").Value = "1750 mm"
                .Range("DA98").Value = "400 KG"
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
            if Dato1 = "01" then 
                If Me.OptionButton14.Value = True Then
                    .Cells(158, col).Value = "5A Clase 0.5s 10VA 17,5kV"
                ElseIf Me.OptionButton15.Value = True Then
                    .Cells(158, col).Value = "7.5/5A Clase 0.5s10VA 17,5kV"
                ElseIf Me.OptionButton16.Value = True Then
                    .Cells(158, col).Value = "10/5A Clase 0.5s10VA 17,5kV"
                ElseIf Me.OptionButton17.Value = True Then
                    .Cells(158, col).Value = "15/5A Clase 0.5s10VA 17,5kV"
                ElseIf Me.OptionButton18.Value = True Then
                    .Cells(158, col).Value = "20/5A Clase 0.5s10VA 17,5kV"
                ElseIf Me.OptionButton19.Value = True Then
                    .Cells(158, col).Value = "25/5A Clase 0.5s10VA 17,5kV"
                ElseIf Me.OptionButton20.Value = True Then
                    .Cells(158, col).Value = "30/5A Clase 0.5s10VA 17,5kV"
                ElseIf Me.OptionButton21.Value = True Then
                    .Cells(158, col).Value = "40/5A Clase 0.5s10VA 17,5kV"
                ElseIf Me.OptionButton22.Value = True Then
                    .Cells(158, col).Value = "50/5A Clase 0.5s10VA 17,5kV"
                ElseIf Me.OptionButton23.Value = True Then
                    .Cells(158, col).Value = "60/5A Clase 0.5s10VA 17,5kV"
                ElseIf Me.OptionButton24.Value = True Then
                    .Cells(158, col).Value = "70/5A Clase 0.5s10VA 17,5kV"
                ElseIf Me.OptionButton25.Value = True Then
                    .Cells(158, col).Value = "80/5A Clase 0.5s10VA 17,5kV"
                ElseIf Me.OptionButton26.Value = True Then
                    .Cells(158, col).Value = "100/5A Clase 0.5s10VA 17,5kV"
                ElseIf Me.OptionButton27.Value = True Then
                    .Cells(158, col).Value = "5/5A Clase 0.2s 10VA 17,5kV"
                ElseIf Me.OptionButton28.Value = True Then
                    .Cells(158, col).Value = "7.5/5A Clase 0.2s10VA 17,5kV"
                ElseIf Me.OptionButton29.Value = True Then
                    .Cells(158, col).Value = "10/5A Clase 0.2s10VA 17,5kV"
                ElseIf Me.OptionButton30.Value = True Then
                    .Cells(158, col).Value = "15/5A Clase 0.2s10VA 17,5kV"
                ElseIf Me.OptionButton31.Value = True Then
                    .Cells(158, col).Value = "20/5A Clase 0.2s10VA 17,5kV"
                ElseIf Me.OptionButton32.Value = True Then
                    .Cells(158, col).Value = "25/5A Clase 0.2s10VA 17,5kV"
                ElseIf Me.OptionButton33.Value = True Then
                    .Cells(158, col).Value = "30/5A Clase 0.2s10VA 17,5kV"
                ElseIf Me.OptionButton34.Value = True Then
                    .Cells(158, col).Value = "40/5A Clase 0.2s10VA 17,5kV"
                ElseIf Me.OptionButton35.Value = True Then
                    .Cells(158, col).Value = "50/5A Clase 0.2s10VA 17,5kV"
                ElseIf Me.OptionButton36.Value = True Then
                    .Cells(158, col).Value = "60/5A Clase 0.2s10VA 17,5kV"
                ElseIf Me.OptionButton37.Value = True Then
                    .Cells(158, col).Value = "70/5A Clase 0.2s10VA 17,5kV"
                ElseIf Me.OptionButton38.Value = True Then
                    .Cells(158, col).Value = "80/5A Clase 0.2s10VA 17,5kV"
                ElseIf Me.OptionButton39.Value = True Then
                    .Cells(158, col).Value = "100/5A Clase 0.2s10VA 17,5kV"
                ElseIf Me.OptionButton40.Value = True Then
                    .Cells(158, col).Value = "No Incluido"
                End If
            elseif Dato1 = "02" then
                If Me.OptionButton14.Value = True Then
                    .Cells(158, col).Value = "5A Clase 0.5s 10VA 36kV"
                ElseIf Me.OptionButton15.Value = True Then
                    .Cells(158, col).Value = "7.5/5A Clase 0.5s10VA 36kV"
                ElseIf Me.OptionButton16.Value = True Then
                    .Cells(158, col).Value = "10/5A Clase 0.5s10VA 36kV"
                ElseIf Me.OptionButton17.Value = True Then
                    .Cells(158, col).Value = "15/5A Clase 0.5s10VA 36kV"
                ElseIf Me.OptionButton18.Value = True Then
                    .Cells(158, col).Value = "20/5A Clase 0.5s10VA 36kV"
                ElseIf Me.OptionButton19.Value = True Then
                    .Cells(158, col).Value = "25/5A Clase 0.5s10VA 36kV"
                ElseIf Me.OptionButton20.Value = True Then
                    .Cells(158, col).Value = "30/5A Clase 0.5s10VA 36kV"
                ElseIf Me.OptionButton21.Value = True Then
                    .Cells(158, col).Value = "40/5A Clase 0.5s10VA 36kV"
                ElseIf Me.OptionButton22.Value = True Then
                    .Cells(158, col).Value = "50/5A Clase 0.5s10VA 36kV"
                ElseIf Me.OptionButton23.Value = True Then
                    .Cells(158, col).Value = "60/5A Clase 0.5s10VA 36kV"
                ElseIf Me.OptionButton24.Value = True Then
                    .Cells(158, col).Value = "70/5A Clase 0.5s10VA 36kV"
                ElseIf Me.OptionButton25.Value = True Then
                    .Cells(158, col).Value = "80/5A Clase 0.5s10VA 36kV"
                ElseIf Me.OptionButton26.Value = True Then
                    .Cells(158, col).Value = "100/5A Clase 0.5s10VA 36kV"
                ElseIf Me.OptionButton27.Value = True Then
                    .Cells(158, col).Value = "5/5A Clase 0.2s 10VA 36kV"
                ElseIf Me.OptionButton28.Value = True Then
                    .Cells(158, col).Value = "7.5/5A Clase 0.2s10VA 36kV"
                ElseIf Me.OptionButton29.Value = True Then
                    .Cells(158, col).Value = "10/5A Clase 0.2s10VA 36kV"
                ElseIf Me.OptionButton30.Value = True Then
                    .Cells(158, col).Value = "15/5A Clase 0.2s10VA 36kV"
                ElseIf Me.OptionButton31.Value = True Then
                    .Cells(158, col).Value = "20/5A Clase 0.2s10VA 36kV"
                ElseIf Me.OptionButton32.Value = True Then
                    .Cells(158, col).Value = "25/5A Clase 0.2s10VA 36kV"
                ElseIf Me.OptionButton33.Value = True Then
                    .Cells(158, col).Value = "30/5A Clase 0.2s10VA 36kV"
                ElseIf Me.OptionButton34.Value = True Then
                    .Cells(158, col).Value = "40/5A Clase 0.2s10VA 36kV"
                ElseIf Me.OptionButton35.Value = True Then
                    .Cells(158, col).Value = "50/5A Clase 0.2s10VA 36kV"
                ElseIf Me.OptionButton36.Value = True Then
                    .Cells(158, col).Value = "60/5A Clase 0.2s10VA 36kV"
                ElseIf Me.OptionButton37.Value = True Then
                    .Cells(158, col).Value = "70/5A Clase 0.2s10VA 36kV"
                ElseIf Me.OptionButton38.Value = True Then
                    .Cells(158, col).Value = "80/5A Clase 0.2s10VA 36kV"
                ElseIf Me.OptionButton39.Value = True Then
                    .Cells(158, col).Value = "100/5A Clase 0.2s10VA 36kV"
                ElseIf Me.OptionButton40.Value = True Then
                    .Cells(158, col).Value = "No Incluido"
                End If
            end if 
        '============= B)
            if Dato1 = "01"
                If Me.OptionButton41.Value = True Then
                    .Cells(159, col).Value = "13200√3/120√3 CL 0.2 10VA 17,5kV"
                ElseIf Me.OptionButton42.Value = True Then
                    .Cells(159, col).Value = "13200√3/120√3 CL 0.5 10VA"
                ElseIf Me.OptionButton43.Value = True Then
                    .Cells(159, col).Value = "13200√3/120√3 CL 3P 10VA"
                ElseIf Me.OptionButton44.Value = True Then
                    .Cells(159, col).Value = "13200√3/120√3 N1: 0.5 N2:3P 10VA"
                ElseIf Me.OptionButton45.Value = True Then
                    .Cells(159, col).Value = "13200v3/120v3 N1:CL 0.2 N2:3P 10VA"
                ElseIf Me.OptionButton74.Value = True Then
                    .Cells(159, col).Value = "13800√3/120√3 CL 0.2 10VA"
                ElseIf Me.OptionButton75.Value = True Then
                    .Cells(159, col).Value = "13800√3/120√3 CL 0.5 10VA"
                ElseIf Me.OptionButton76.Value = True Then
                    .Cells(159, col).Value = "13800√3/120√3 CL 3P 10VA"
                ElseIf Me.OptionButton77.Value = True Then
                    .Cells(159, col).Value = "13800√3/120√3 N1:CL 0.2 N2:3P 10VA"
                ElseIf Me.OptionButton78.Value = True Then
                    .Cells(159, col).Value = "13800√3 : 120√3 N1: CL0.5 N2: 3P 10VA"
                ElseIf Me.OptionButton79.Value = True Then
                    .Cells(159, col).Value = "11400√3/120√3 CL 0.2 10VA"
                ElseIf Me.OptionButton80.Value = True Then
                    .Cells(159, col).Value = "11400√3/120√3 CL 0.5 10VA"
                ElseIf Me.OptionButton81.Value = True Then
                    .Cells(159, col).Value = "11400√3/120√3 CL 3P 10VA"
                ElseIf Me.OptionButton82.Value = True Then
                    .Cells(159, col).Value = "11400√3/120√3 N1:CL 0.2 N2:3P 10VA"
                ElseIf Me.OptionButton83.Value = True Then
                    .Cells(159, col).Value = "11400√3/120√3 CL 0.2 10VA"

                ElseIf Me.OptionButton46.Value = True Then
                    .Cells(159, col).Value = "No Incluido"
                End If
            elseif Dato1 = "02" then
                If Me.OptionButton41.Value = True Then
                    .Cells(159, col).Value = "34500√3/120√3V CL0.2 10VA 36kV"
                ElseIf Me.OptionButton42.Value = True Then
                    .Cells(159, col).Value = " 34500√3/120√3V CL0.5 10VA 36kV"
                ElseIf Me.OptionButton43.Value = True Then
                    .Cells(159, col).Value = "34500√3/120√3V CL3P 10VA 36kV"
                ElseIf Me.OptionButton44.Value = True Then
                    .Cells(159, col).Value = "34500√3/120√3V N1: 0.5 N2:3P 10VA 36kV"
                ElseIf Me.OptionButton45.Value = True Then
                    .Cells(159, col).Value = "34500√3/120√3 V N1:0.2 N2:3P 10VA36kV"
                ElseIf Me.OptionButton46.Value = True Then
                    .Cells(159, col).Value = "No Incluido"
                End If
            end if 
        '============= C)
            If Me.OptionButton47.Value = True Then
                .Cells(162, col).Value = "Landis Clase 0.5s RS485"
            ElseIf Me.OptionButton48.Value = True Then
                .Cells(162, col).Value = "Landis Clase 0.5s RS485 + Ethernet"
            ElseIf Me.OptionButton49.Value = True Then
                .Cells(162, col).Value = "Landis Clase 0.2s RS485 + Ethernet"
            ElseIf Me.OptionButton50.Value = True Then
                .Cells(162, col).Value = "Microstar Clase 0.5s RS485"
            ElseIf Me.OptionButton51.Value = True Then
                .Cells(162, col).Value = "Inhemeter Clase 0.5s RS485"
            ElseIf Me.OptionButton52.Value = True Then
                .Cells(162, col).Value = "Itron Clase 0.5s RS485"
            ElseIf Me.OptionButton53.Value = True Then
                .Cells(162, col).Value = "Itron Clase 0.2s RS485"
            ElseIf Me.OptionButton54.Value = True Then
                .Cells(162, col).Value = "ION7400"
            ElseIf Me.OptionButton55.Value = True Then
                .Cells(162, col).Value = "Suministro Cliente"
            End If
        '============= D)
            If Me.OptionButton56.Value = True Then
                .Cells(168, col).Value = "Landis Clase 0.5s RS485"
            'ElseIf Me.OptionButton57.Value = True Then
                '.Cells(168, col).Value = "Landis Clase 0.5s RS485 + Ethernet"
            ElseIf Me.OptionButton58.Value = True Then
                .Cells(168, col).Value = "Landis Clase 0.2s RS485 + Ethernet"
            ElseIf Me.OptionButton59.Value = True Then
                .Cells(168, col).Value = "Microstar Clase 0.5s RS485"
            ElseIf Me.OptionButton60.Value = True Then
                .Cells(168, col).Value = "Inhemeter Clase 0.5s RS485"
            ElseIf Me.OptionButton61.Value = True Then
                .Cells(168, col).Value = "Itron Clase 0.5s RS485"
            ElseIf Me.OptionButton62.Value = True Then
                .Cells(168, col).Value = "Itron Clase 0.2s RS485"
            ElseIf Me.OptionButton63.Value = True Then
                .Cells(168, col).Value = "ION7400"
            ElseIf Me.OptionButton64.Value = True Then
                .Cells(168, col).Value = "Suministro Cliente"
            End If
        '============= E)
            If Me.OptionButton65.Value = True Then
                .Cells(166, col).Value = "400mm"
            ElseIf Me.OptionButton66.Value = True Then
                .Cells(166, col).Value = "600mm"
            ElseIf Me.OptionButton67.Value = True Then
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
    Dim codigo_GBC As String
    Dim Cond1 As Boolean, Cond2 As Boolean, Cond3 As Boolean

    Dato2 = "05"
    ' VERIFICO CONFIGURACION
    If Me.OptionButton68.Value = True Then
        Dato3 = "01"
    ElseIf Me.OptionButton69.Value = True Then
        Dato3 = "02"
    ElseIf Me.OptionButton70.Value = True Then
        Dato3 = "03"
    ElseIf Me.OptionButton71.Value = True Then
        Dato3 = "04"
    End If
    ' VERIFICO ORIENTACION
    If Me.OptionButton72.Value = True Then
        Dato4 = "01"
    ElseIf Me.OptionButton73.Value = True Then
        Dato4 = "02"
    End If

    ' Condición 1
    Cond1 = HayActivoEnLista(47, 48, 49, 50, 51, 51, 53, 54, 55)

    ' Condición 2 (el 54 = "No", por eso no está en la lista)
    Cond2 = HayActivoEnLista(56, 58, 61, 84, 53, 59, 62, 60, 63)

    ' Condición 3 (el 58 = "No", por eso no está en la lista)
    'Cond3 = HayActivoEnLista(55, 56, 57)
    'VERIFICO MEDIDORES 
    IF Cond1 And Cond2 ThEN
        Dato5 = "02"
    ELSEIF Cond1 Then
        Dato5 = "01"
    END IF 
    
    codigo_GBC = "UN_" & Dato1 & Dato2 & Dato3 & Dato4 & Dato5

    If PosicionUnifilarActual = 0 Then
        MsgBox "No se ha definido la posicion (H1-H9) para este bloque.", vbExclamation
        Exit Sub
    End If

    Asignar_Posicion_Unifilar PosicionUnifilarActual, codigo_GBC, 34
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
    Dim kV As String, amp As String, kA As String, Tipo as string
    
    If Me.OptionButton85.Value Then
        kV = "36kV"
    ElseIf Me.OptionButton2.Value Then
        kV = "24kV"
    Else
        kV = "17.5kV"
    End If

    amp = IIf(Me.OptionButton6.Value, "630A", "1250A")
    kA = IIf(Me.OptionButton8.Value, "20kA", "25kA")

    if Me.OptionButton71.Value Then
        Tipo = "-D (Entrada por barra - salida por cable) S-Energy "
    Elseif Me.OptionButton70.Value Then
        Tipo = "-C (Entrada por cable - salida por cable) S-Energy "
    Elseif Me.OptionButton69.Value Then
        Tipo = "-B (Entrada por barra - salida por barra) S-Energy "
    Elseif Me.OptionButton68.Value Then
        Tipo = "-A (Entrada por cable - salida por barra S-Energy "
    End if 
    DescripcionCelda = "Celda de medida GBC" & Tipo  & amp & ", " & kV 
End Function

' Lee el Caption de un control; si el control no existe devuelve ""
Private Function CaptionDe(ByVal nombre As String) As String
    On Error Resume Next
    CaptionDe = Trim$(Me.Controls(nombre).Caption)
End Function
