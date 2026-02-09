VERSION 5.00
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Begin VB.Form Form3 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Guben S.A. Formulario D.G.A.C. 337 (Busqueda)"
   ClientHeight    =   4200
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7455
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   ScaleHeight     =   4200
   ScaleWidth      =   7455
   StartUpPosition =   2  'CenterScreen
   Begin MSDBGrid.DBGrid DBGrid1 
      Bindings        =   "337-3.frx":0000
      Height          =   1815
      Left            =   240
      OleObjectBlob   =   "337-3.frx":0010
      TabIndex        =   5
      Top             =   1560
      Width           =   6975
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H80000018&
      Caption         =   "Buscar"
      Height          =   255
      Left            =   3240
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1080
      Width           =   975
   End
   Begin VB.Data Data2 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   "D:\337\337.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   0
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   0  'Table
      RecordSource    =   "337"
      Top             =   0
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H80000018&
      Caption         =   "Aceptar"
      Height          =   375
      Left            =   3240
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   3600
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   0
      Left            =   3840
      TabIndex        =   0
      Top             =   720
      Width           =   975
   End
   Begin VB.Line Line2 
      BorderWidth     =   2
      X1              =   2520
      X2              =   5040
      Y1              =   1440
      Y2              =   1440
   End
   Begin VB.Line Line4 
      BorderWidth     =   2
      X1              =   2520
      X2              =   5040
      Y1              =   600
      Y2              =   600
   End
   Begin VB.Line Line3 
      BorderWidth     =   2
      X1              =   5040
      X2              =   5040
      Y1              =   600
      Y2              =   1440
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   2520
      X2              =   2520
      Y1              =   600
      Y2              =   1440
   End
   Begin VB.Label Label 
      Alignment       =   2  'Center
      BackColor       =   &H008080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Busqueda"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   43
      Left            =   3105
      TabIndex        =   3
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Matricula"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   22
      Left            =   2760
      TabIndex        =   1
      Top             =   720
      Width           =   975
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H80000001&
      BackStyle       =   1  'Opaque
      Height          =   615
      Left            =   3120
      Top             =   3480
      Width           =   1215
   End
End
Attribute VB_Name = "Form3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
 
 Form1.Data1.Recordset.Index = "matricula"
 Form1.Data1.Recordset.Seek "=", Data2.Recordset("mat"), Data2.Recordset("fecha")
 
 On Error Resume Next
 Form1.Combo(0).text = Form1.Data1.Recordset("mat")
 Form1.text(0).text = Form1.Data1.Recordset("fecha")
 Form1.text(29).text = Form1.Data1.Recordset("atdn")
 Form1.text(30).text = Form1.Data1.Recordset("acdn")
 Form1.text(31).text = Form1.Data1.Recordset("atdu")
 Form1.text(32).text = Form1.Data1.Recordset("acdu")
 If Form1.Data1.Recordset("ahab") = "12:01:54 a.m." Then
  Form1.text(33).text = ""
 Else
 Form1.text(33).text = Form1.Data1.Recordset("ahab")
 End If
 Form1.text(74).text = Form1.Data1.Recordset("ahabh")
 Form1.text(34).text = Form1.Data1.Recordset("mtdn1")
 Form1.text(35).text = Form1.Data1.Recordset("mcdn1")
 Form1.text(36).text = Form1.Data1.Recordset("mtdu1")
 Form1.text(37).text = Form1.Data1.Recordset("mcdu1")
 If Form1.Data1.Recordset("mhab1") = "12:01:54 a.m." Then
  Form1.text(38).text = ""
 Else
  Form1.text(38).text = Form1.Data1.Recordset("mhab1")
 End If
 Form1.text(75).text = Form1.Data1.Recordset("mhabh1")
 Form1.text(44).text = Form1.Data1.Recordset("mtdn2")
 Form1.text(45).text = Form1.Data1.Recordset("mcdn2")
 Form1.text(46).text = Form1.Data1.Recordset("mtdu2")
 Form1.text(47).text = Form1.Data1.Recordset("mcdu2")
 If Form1.Data1.Recordset("mhab2") = "12:01:54 a.m." Then
  Form1.text(48).text = ""
 Else
  Form1.text(48).text = Form1.Data1.Recordset("mhab2")
 End If
 Form1.text(76).text = Form1.Data1.Recordset("mhabh2")
 Form1.text(54).text = Form1.Data1.Recordset("mtdn3")
 Form1.text(55).text = Form1.Data1.Recordset("mcdn3")
 Form1.text(56).text = Form1.Data1.Recordset("mtdu3")
 Form1.text(57).text = Form1.Data1.Recordset("mcdu3")
 If Form1.Data1.Recordset("mhab3") = "12:01:54 a.m." Then
  Form1.text(58).text = ""
 Else
  Form1.text(58).text = Form1.Data1.Recordset("mhab3")
 End If
 Form1.text(77).text = Form1.Data1.Recordset("mhabh3")
 Form1.text(64).text = Form1.Data1.Recordset("mtdn4")
 Form1.text(65).text = Form1.Data1.Recordset("mcdn4")
 Form1.text(66).text = Form1.Data1.Recordset("mtdu4")
 If Form1.Data1.Recordset("mhab4") = "12:01:54 a.m." Then
  Form1.text(68).text = ""
 Else
  Form1.text(68).text = Form1.Data1.Recordset("mhab4")
 End If
 Form1.text(78).text = Form1.Data1.Recordset("mhabh4")
 Form1.text(39).text = Form1.Data1.Recordset("htdn1")
 Form1.text(40).text = Form1.Data1.Recordset("hcdn1")
 Form1.text(41).text = Form1.Data1.Recordset("htdu1")
 Form1.text(42).text = Form1.Data1.Recordset("hcdu1")
 If Form1.Data1.Recordset("hhab1") = "12:01:54 a.m." Then
  Form1.text(43).text = ""
 Else
  Form1.text(43).text = Form1.Data1.Recordset("hhab1")
 End If
 Form1.text(79).text = Form1.Data1.Recordset("hhabh1")
 Form1.text(59).text = Form1.Data1.Recordset("htdn2")
 Form1.text(50).text = Form1.Data1.Recordset("hcdn2")
 Form1.text(51).text = Form1.Data1.Recordset("htdu2")
 Form1.text(52).text = Form1.Data1.Recordset("hcdu2")
 If Form1.Data1.Recordset("hhab2") = "12:01:54 a.m." Then
  Form1.text(53).text = ""
 Else
  Form1.text(53).text = Form1.Data1.Recordset("hhab2")
 End If
 Form1.text(80).text = Form1.Data1.Recordset("mhabh2")
 Form1.text(69).text = Form1.Data1.Recordset("htdn3")
 Form1.text(60).text = Form1.Data1.Recordset("hcdn3")
 Form1.text(61).text = Form1.Data1.Recordset("htdu3")
 Form1.text(62).text = Form1.Data1.Recordset("hcdu3")
 If Form1.Data1.Recordset("hhab3") = "12:01:54 a.m." Then
  Form1.text(63).text = ""
 Else
  Form1.text(63).text = Form1.Data1.Recordset("hhab3")
 End If
 Form1.text(81).text = Form1.Data1.Recordset("mhabh3")
 Form1.text(69).text = Form1.Data1.Recordset("htdn4")
 Form1.text(70).text = Form1.Data1.Recordset("hcdn4")
 Form1.text(71).text = Form1.Data1.Recordset("htdu4")
 Form1.text(72).text = Form1.Data1.Recordset("hcdu4")
 If Form1.Data1.Recordset("hhab4") = "12:01:54 a.m." Then
  Form1.text(73).text = ""
 Else
  Form1.text(73).text = Form1.Data1.Recordset("hhab4")
 End If
 Form1.text(82).text = Form1.Data1.Recordset("mhabh4")
 Form2.text(3).text = Form1.Data1.Recordset("item")
 If Form1.Data1.Recordset("estinsp") = "X" Then
  Form1.Check(13).Value = 1
 Else
  Form1.Check(13).Value = 0
 End If
 If Form1.Data1.Recordset("estalt") = "X" Then
  Form1.Check(14).Value = 1
 Else
  Form1.Check(14).Value = 0
 End If
 If Form1.Data1.Recordset("estrec") = "X" Then
  Form1.Check(15).Value = 1
 Else
  Form1.Check(15).Value = 0
 End If
 If Form1.Data1.Recordset("estrep") = "X" Then
  Form1.Check(16).Value = 1
 Else
  Form1.Check(16).Value = 0
 End If
 If Form1.Data1.Recordset("minsp1") = "X" Then
  Form1.Check(17).Value = 1
 Else
  Form1.Check(17).Value = 0
 End If
 If Form1.Data1.Recordset("malt1") = "X" Then
  Form1.Check(18).Value = 1
 Else
  Form1.Check(18).Value = 0
 End If
 If Form1.Data1.Recordset("mrec1") = "X" Then
  Form1.Check(19).Value = 1
 Else
  Form1.Check(19).Value = 0
 End If
 If Form1.Data1.Recordset("mrep1") = "X" Then
  Form1.Check(20).Value = 1
 Else
  Form1.Check(20).Value = 0
 End If
 If Form1.Data1.Recordset("minsp2") = "X" Then
  Form1.Check(25).Value = 1
 Else
  Form1.Check(25).Value = 0
 End If
 If Form1.Data1.Recordset("malt2") = "X" Then
  Form1.Check(26).Value = 1
 Else
  Form1.Check(26).Value = 0
 End If
 If Form1.Data1.Recordset("mrec2") = "X" Then
  Form1.Check(27).Value = 1
 Else
 Form1.Check(27).Value = 0
 End If
 If Form1.Data1.Recordset("mrep2") = "X" Then
  Form1.Check(28).Value = 1
 Else
  Form1.Check(28).Value = 0
 End If
 If Form1.Data1.Recordset("minsp3") = "X" Then
  Form1.Check(33).Value = 1
 Else
  Form1.Check(33).Value = 0
 End If
 If Form1.Data1.Recordset("malt3") = "X" Then
  Form1.Check(34).Value = 1
 Else
  Form1.Check(34).Value = 0
 End If
 If Form1.Data1.Recordset("mrec3") = "X" Then
  Form1.Check(35).Value = 1
 Else
   Form1.Check(35).Value = 0
 End If
 If Form1.Data1.Recordset("mrep3") = "X" Then
  Form1.Check(36).Value = 1
 Else
  Form1.Check(36).Value = 0
 End If
 If Form1.Data1.Recordset("minsp4") = "X" Then
  Form1.Check(41).Value = 1
 Else
  Form1.Check(41).Value = 0
 End If
 If Form1.Data1.Recordset("malt4") = "X" Then
  Form1.Check(42).Value = 1
 Else
  Form1.Check(42).Value = 0
 End If
 If Form1.Data1.Recordset("mrec4") = "X" Then
  Form1.Check(43).Value = 1
 Else
  Form1.Check(43).Value = 0
 End If
 If Form1.Data1.Recordset("mrep4") = "X" Then
  Form1.Check(44).Value = 1
 Else
  Form1.Check(44).Value = 0
 End If
 If Form1.Data1.Recordset("hinsp1") = "X" Then
  Form1.Check(21).Value = 1
 Else
  Form1.Check(21).Value = 0
 End If
 If Form1.Data1.Recordset("halt1") = "X" Then
  Form1.Check(22).Value = 1
 Else
  Form1.Check(22).Value = 0
 End If
 If Form1.Data1.Recordset("hrec1") = "X" Then
  Form1.Check(23).Value = 1
 Else
  Form1.Check(23).Value = 0
 End If
 If Form1.Data1.Recordset("hrep1") = "X" Then
  Form1.Check(24).Value = 1
 Else
  Form1.Check(24).Value = 0
 End If
 If Form1.Data1.Recordset("hinsp2") = "X" Then
  Form1.Check(29).Value = 1
 Else
  Form1.Check(29).Value = 0
 End If
 If Form1.Data1.Recordset("halt2") = "X" Then
  Form1.Check(30).Value = 1
 Else
  Form1.Check(30).Value = 0
 End If
 If Form1.Data1.Recordset("hrec2") = "X" Then
   Form1.Check(31).Value = 1
 Else
  Form1.Check(31).Value = 0
 End If
 If Form1.Data1.Recordset("hrep2") = "X" Then
  Form1.Check(32).Value = 1
 Else
  Form1.Check(32).Value = 0
 End If
 If Form1.Data1.Recordset("hinsp3") = "X" Then
  Form1.Check(37).Value = 1
 Else
  Form1.Check(37).Value = 0
 End If
 If Form1.Data1.Recordset("halt3") = "X" Then
  Form1.Check(38).Value = 1
 Else
  Form1.Check(38).Value = 0
 End If
 If Form1.Data1.Recordset("hrec3") = "X" Then
  Form1.Check(39).Value = 1
 Else
  Form1.Check(39).Value = 0
 End If
 If Form1.Data1.Recordset("hrep3") = "X" Then
  Form1.Check(40).Value = 1
 Else
  Form1.Check(40).Value = 0
 End If
 If Form1.Data1.Recordset("hinsp4") = "X" Then
  Form1.Check(45).Value = 1
 Else
  Form1.Check(45).Value = 0
 End If
 If Form1.Data1.Recordset("halt4") = "X" Then
  Form1.Check(46).Value = 1
 Else
  Form1.Check(46).Value = 0
 End If
 If Form1.Data1.Recordset("hrec4") = "X" Then
  Form1.Check(47).Value = 1
 Else
  Form1.Check(47).Value = 0
 End If
 If Form1.Data1.Recordset("hrep4") = "X" Then
  Form1.Check(48).Value = 1
 Else
  Form1.Check(48).Value = 0
 End If
 If Form1.Data1.Recordset("acinsp") = "X" Then
  Form1.Check(49).Value = 1
 Else
  Form1.Check(49).Value = 0
 End If
 If Form1.Data1.Recordset("acalt") = "X" Then
  Form1.Check(50).Value = 1
 Else
  Form1.Check(50).Value = 0
 End If
 If Form1.Data1.Recordset("acrec") = "X" Then
  Form1.Check(51).Value = 1
 Else
  Form1.Check(51).Value = 0
 End If
 If Form1.Data1.Recordset("acrep") = "X" Then
  Form1.Check(52).Value = 1
 Else
  Form1.Check(52).Value = 0
 End If
 If Form1.Data1.Recordset("talluru") = "X" Then
  Form2.Check(3).Value = 1
 Else
  Form2.Check(3).Value = 0
 End If
 If Form1.Data1.Recordset("tallhomo") = "X" Then
  Form2.Check(4).Value = 1
 Else
  Form2.Check(4).Value = 0
 End If
 If Form1.Data1.Recordset("fab") = "X" Then
  Form2.Check(5).Value = 1
 Else
  Form2.Check(5).Value = 0
 End If
 If Form1.Data1.Recordset("per") = "X" Then
  Form2.Check(6).Value = 1
 Else
  Form2.Check(6).Value = 0
 End If
 If Form1.Data1.Recordset("apr") = "X" Then
  Form2.Check(1).Value = 1
  Else
 Form2.Check(1).Value = 0
 End If
 If Form1.Data1.Recordset("rech") = "X" Then
  Form2.Check(2).Value = 1
 Else
  Form2.Check(2).Value = 0
 End If
 If Form1.Data1.Recordset("porinsp") = "X" Then
  Form2.Check(7).Value = 1
 Else
  Form2.Check(7).Value = 0
 End If
 If Form1.Data1.Recordset("pordel") = "X" Then
  Form2.Check(8).Value = 1
 Else
 Form2.Check(8).Value = 0
 End If
 If Form1.Data1.Recordset("porfab") = "X" Then
  Form2.Check(9).Value = 1
 Else
  Form2.Check(9).Value = 0
 End If
 If Form1.Data1.Recordset("portallrep") = "X" Then
  Form2.Check(10).Value = 1
 Else
  Form2.Check(10).Value = 0
 End If
 If Form1.Data1.Recordset("portallext") = "X" Then
  Form2.Check(11).Value = 1
 Else
  Form2.Check(11).Value = 0
 End If
 If Form1.Data1.Recordset("porper") = "X" Then
  Form2.Check(12).Value = 1
 Else
  Form2.Check(12).Value = 0
 End If
 Form1.text(2).text = Form1.Data1.Recordset("canthoj")
 Form1.text(1).text = Form1.Data1.Recordset("desctrab")
 Form1.Combo(3).text = Form1.Data1.Recordset("amar")
 Form1.text(7).text = Form1.Data1.Recordset("amod")
 Form1.text(8).text = Form1.Data1.Recordset("catuso")
 Form1.text(9).text = Form1.Data1.Recordset("aser")
 Form1.text(10).text = Form1.Data1.Recordset("tip")
 Form1.text(5).text = Form1.Data1.Recordset("nom")
 Form1.text(6).text = Form1.Data1.Recordset("dir")
 Form1.Combo(4).text = Form1.Data1.Recordset("loc")
 Form1.Combo(1).text = Form1.Data1.Recordset("mmar")
 Form1.text(11).text = Form1.Data1.Recordset("mmod1")
 Form1.text(15).text = Form1.Data1.Recordset("mmod2")
 Form1.text(19).text = Form1.Data1.Recordset("mmod3")
 Form1.text(23).text = Form1.Data1.Recordset("mmod4")
 Form1.text(12).text = Form1.Data1.Recordset("mser1")
 Form1.text(16).text = Form1.Data1.Recordset("mser2")
 Form1.text(20).text = Form1.Data1.Recordset("mser3")
 Form1.text(24).text = Form1.Data1.Recordset("mser4")
 Form1.Combo(2).text = Form1.Data1.Recordset("hmar")
 Form1.text(13).text = Form1.Data1.Recordset("hmod1")
 Form1.text(17).text = Form1.Data1.Recordset("hmod2")
 Form1.text(21).text = Form1.Data1.Recordset("hmod3")
 Form1.text(25).text = Form1.Data1.Recordset("hmod4")
 Form1.text(14).text = Form1.Data1.Recordset("hser1")
 Form1.text(18).text = Form1.Data1.Recordset("hser2")
 Form1.text(22).text = Form1.Data1.Recordset("hser3")
 Form1.text(26).text = Form1.Data1.Recordset("hser4")
 Form1.text(27).text = Form1.Data1.Recordset("actip")
 Form1.text(28).text = Form1.Data1.Recordset("acfab")
 Form1.text(83).text = Form1.Data1.Recordset("acmod")
 Form1.text(84).text = Form1.Data1.Recordset("acser")
 Form3.Hide
 Form1.Show
 text(0).text = ""

End Sub

Private Sub Command2_Click()

text(0).text = UCase(text(0).text)
Form3.Data2.Recordset.Index = "matri"
Form3.Data2.Recordset.Seek "=", text(0).text
If Form3.Data2.Recordset.NoMatch Then
 y = MsgBox("No existe registro con esa matricula", , "Guben S.A. Formulario D.G.A.C. 337")
End If
DBGrid1.SetFocus
Form3.Data2.Refresh

End Sub

Private Sub DBGrid1_KeyPress(KeyAscii As Integer)

Command1_Click

End Sub

Private Sub text_KeyPress(Index As Integer, KeyAscii As Integer)

If text(Index).Index = 0 And KeyAscii = 13 Then
 text(0).text = UCase(text(0).text)
 Form3.Data2.Recordset.Index = "matri"
 Form3.Data2.Recordset.Seek "=", text(0).text
 If Form3.Data2.Recordset.NoMatch Then
 y = MsgBox("No existe registro con esa matricula", , "Guben S.A. Formulario D.G.A.C. 337")
End If
 DBGrid1.SetFocus
End If

End Sub

