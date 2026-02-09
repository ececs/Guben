VERSION 5.00
Begin VB.Form frmSplash 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Guben S.A. Sistema Informatico V 1.0"
   ClientHeight    =   4260
   ClientLeft      =   255
   ClientTop       =   1695
   ClientWidth     =   7560
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   4260
   ScaleWidth      =   7560
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H80000000&
      Height          =   4170
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   7320
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         Caption         =   "AM 100"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   255
         Left            =   5040
         TabIndex        =   8
         Top             =   3240
         Width           =   1095
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         Caption         =   "Primer Taller Aeronautico Certificado por la D.G.A.C. en el Uuguay"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000D&
         Height          =   495
         Left            =   4320
         TabIndex        =   6
         Top             =   2760
         Width           =   2655
      End
      Begin VB.Label lblPlatform 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         Caption         =   "Sistema Informatico V 1.0"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   600
         TabIndex        =   2
         Top             =   3480
         Width           =   3630
      End
      Begin VB.Label lblCompanyProduct 
         AutoSize        =   -1  'True
         BackColor       =   &H00C0C0C0&
         Caption         =   "Guben S.A."
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   525
         Left            =   2280
         TabIndex        =   3
         Top             =   240
         Width           =   1935
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         Caption         =   "Eudaldo Cal Lafargue"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   12.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2880
         TabIndex        =   5
         Top             =   840
         Width           =   2415
      End
      Begin VB.Label Label4 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Eudaldo Cal Saúl"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400000&
         Height          =   255
         Left            =   5760
         TabIndex        =   7
         Top             =   3840
         Width           =   1455
      End
      Begin VB.Label lblCompany 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Programador: "
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   4680
         TabIndex        =   1
         Top             =   3840
         Width           =   975
      End
      Begin VB.Image Image1 
         Height          =   2445
         Left            =   600
         Picture         =   "frmSplash.frx":0000
         Top             =   840
         Width           =   5910
      End
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Guben S.A."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   3240
      TabIndex        =   4
      Top             =   2160
      Width           =   1965
   End
End
Attribute VB_Name = "frmSplash"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Sub tiempo(X As Single)
Dim tiempoespera As Single
tiempoespera = Timer
Do Until (Timer - tiempoespera) > X
Loop
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    Unload Me
    Form1.Show
End Sub

Private Sub Frame1_Click()
    Unload Me
    Form1.Show
End Sub

Private Sub Image1_Click()
    Unload Me
    Form1.Show
End Sub

Private Sub Label2_Click()
    Unload Me
    Form1.Show
End Sub

Private Sub Label3_Click()
    Unload Me
    Form1.Show
End Sub

Private Sub Label4_Click()
    Unload Me
    Form1.Show
End Sub

Private Sub lblCompany_Click()
    Unload Me
    Form1.Show
End Sub

Private Sub lblCompanyProduct_Click()
    Unload Me
    Form1.Show
End Sub

Private Sub lblPlatform_Click()
    Unload Me
    Form1.Show
 
End Sub

