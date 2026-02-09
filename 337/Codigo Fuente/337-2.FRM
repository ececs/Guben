VERSION 5.00
Begin VB.Form Form2 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Form2"
   ClientHeight    =   3480
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   8655
   LinkTopic       =   "Form2"
   ScaleHeight     =   3480
   ScaleWidth      =   8655
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command11 
      BackColor       =   &H80000018&
      Caption         =   "Salir"
      Height          =   375
      Left            =   1200
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   2640
      Width           =   855
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Taller reparador nacional"
      Height          =   255
      Index           =   10
      Left            =   5520
      TabIndex        =   13
      Top             =   720
      Value           =   1  'Checked
      Width           =   2895
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Persona con licencias nacionales o extranjeras aprobadas por la D.G.A.C."
      Height          =   615
      Index           =   6
      Left            =   240
      TabIndex        =   12
      Top             =   1680
      Width           =   2895
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Fabricante"
      Height          =   255
      Index           =   5
      Left            =   240
      TabIndex        =   11
      Top             =   1320
      Width           =   2895
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Taller de reapración homologado"
      Height          =   255
      Index           =   4
      Left            =   240
      TabIndex        =   10
      Top             =   960
      Width           =   2895
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Taller de reparación certif. uruguayo"
      Height          =   255
      Index           =   3
      Left            =   240
      TabIndex        =   9
      Top             =   600
      Value           =   1  'Checked
      Width           =   2895
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Rechazada"
      Height          =   375
      Index           =   2
      Left            =   6960
      TabIndex        =   8
      Top             =   2520
      Width           =   1335
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Aprovada"
      Height          =   375
      Index           =   1
      Left            =   5520
      TabIndex        =   7
      Top             =   2520
      Value           =   1  'Checked
      Width           =   1335
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Fabricante"
      Height          =   375
      Index           =   9
      Left            =   3480
      TabIndex        =   6
      Top             =   1560
      Width           =   1935
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Delegado por D.G.A.C."
      Height          =   375
      Index           =   8
      Left            =   3480
      TabIndex        =   5
      Top             =   1080
      Width           =   1935
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Persona con licencias nacionales o, extr. aprovadas por la D.G.A.C."
      Height          =   375
      Index           =   12
      Left            =   5520
      TabIndex        =   4
      Top             =   1560
      Width           =   2895
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Taller reparador extranjero autorizado"
      Height          =   375
      Index           =   11
      Left            =   5520
      TabIndex        =   3
      Top             =   1080
      Width           =   2895
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Inspector de D.G.A.C."
      Height          =   255
      Index           =   7
      Left            =   3480
      TabIndex        =   2
      Top             =   720
      Width           =   1935
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   3
      Left            =   3480
      TabIndex        =   1
      Text            =   "1 y 3"
      Top             =   2760
      Width           =   1575
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   4
      Left            =   5280
      TabIndex        =   0
      Top             =   2040
      Width           =   3255
   End
   Begin VB.Shape Shape3 
      BackColor       =   &H80000001&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   615
      Left            =   720
      Top             =   2520
      Width           =   1815
   End
   Begin VB.Line Line6 
      BorderWidth     =   2
      X1              =   8640
      X2              =   8640
      Y1              =   0
      Y2              =   3480
   End
   Begin VB.Line Line5 
      BorderWidth     =   2
      X1              =   3240
      X2              =   8760
      Y1              =   3480
      Y2              =   3480
   End
   Begin VB.Line Line4 
      BorderWidth     =   2
      X1              =   0
      X2              =   8640
      Y1              =   0
      Y2              =   0
   End
   Begin VB.Line Line3 
      BorderWidth     =   2
      X1              =   0
      X2              =   0
      Y1              =   0
      Y2              =   3480
   End
   Begin VB.Line Line2 
      BorderWidth     =   2
      X1              =   0
      X2              =   3240
      Y1              =   3480
      Y2              =   3480
   End
   Begin VB.Line Line1 
      X1              =   3240
      X2              =   3240
      Y1              =   0
      Y2              =   3480
   End
   Begin VB.Label Label 
      Alignment       =   2  'Center
      BackColor       =   &H008080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Tipo de reparador"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   43
      Left            =   960
      TabIndex        =   17
      Top             =   240
      Width           =   1575
   End
   Begin VB.Label Label 
      Alignment       =   2  'Center
      BackColor       =   &H008080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Aprovación para el retorno al servicio"
      ForeColor       =   &H8000000E&
      Height          =   495
      Index           =   44
      Left            =   5040
      TabIndex        =   16
      Top             =   120
      Width           =   1575
   End
   Begin VB.Label Label 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Items"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   47
      Left            =   3480
      TabIndex        =   15
      Top             =   2520
      Width           =   1575
   End
   Begin VB.Label Label 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Otro (Especificar)"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   48
      Left            =   3480
      TabIndex        =   14
      Top             =   2040
      Width           =   1575
   End
End
Attribute VB_Name = "Form2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command11_Click()
Form2.Hide
End Sub
