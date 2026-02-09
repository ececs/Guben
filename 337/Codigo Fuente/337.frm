VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#4.6#0"; "CRYSTL32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.1#0"; "COMDLG32.OCX"
Begin VB.Form Form1 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Guben S.A. Formulario D.G.A.C. 337"
   ClientHeight    =   8490
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   Moveable        =   0   'False
   ScaleHeight     =   8490
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   1560
      Top             =   840
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   327680
   End
   Begin Crystal.CrystalReport CrystalReport2 
      Left            =   960
      Top             =   840
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   262150
      ReportFileName  =   "D:\337\Form back.rpt"
      Destination     =   1
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   360
      Top             =   840
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   262150
      ReportFileName  =   "D:\337\Form front.rpt"
      Destination     =   1
   End
   Begin VB.TextBox text 
      Height          =   525
      Index           =   1
      Left            =   1800
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   188
      Top             =   7680
      Width           =   7575
   End
   Begin VB.Data Data3 
      Caption         =   "Data3"
      Connect         =   "Access"
      DatabaseName    =   "D:\337\337.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   2520
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   0  'Table
      RecordSource    =   "Aeronave"
      Top             =   840
      Visible         =   0   'False
      Width           =   1860
   End
   Begin VB.CommandButton Command12 
      BackColor       =   &H80000018&
      Caption         =   "Busqueda"
      Height          =   375
      Left            =   360
      Style           =   1  'Graphical
      TabIndex        =   191
      Top             =   2400
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   2
      Left            =   10920
      TabIndex        =   190
      Text            =   "0"
      Top             =   7680
      Width           =   615
   End
   Begin VB.CommandButton Command10 
      BackColor       =   &H80000018&
      Caption         =   "Salir"
      Height          =   495
      Left            =   2040
      Style           =   1  'Graphical
      TabIndex        =   186
      Top             =   2880
      Width           =   975
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Insp."
      Height          =   255
      Index           =   17
      Left            =   3240
      TabIndex        =   181
      Top             =   5040
      Width           =   735
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Repar."
      Height          =   255
      Index           =   18
      Left            =   3240
      TabIndex        =   180
      Top             =   5280
      Width           =   855
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Alter."
      Height          =   255
      Index           =   19
      Left            =   4200
      TabIndex        =   179
      Top             =   5040
      Width           =   1095
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Reconst."
      Height          =   255
      Index           =   20
      Left            =   4200
      TabIndex        =   178
      Top             =   5280
      Width           =   1095
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Insp."
      Height          =   255
      Index           =   21
      Left            =   5760
      TabIndex        =   177
      Top             =   5040
      Width           =   855
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Repar."
      Height          =   255
      Index           =   22
      Left            =   5760
      TabIndex        =   176
      Top             =   5280
      Width           =   855
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Alter."
      Height          =   255
      Index           =   23
      Left            =   6720
      TabIndex        =   175
      Top             =   5040
      Width           =   975
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Reconst."
      Height          =   255
      Index           =   24
      Left            =   6720
      TabIndex        =   174
      Top             =   5280
      Width           =   975
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Reconst."
      Height          =   255
      Index           =   32
      Left            =   6720
      TabIndex        =   173
      Top             =   5280
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Alter."
      Height          =   255
      Index           =   31
      Left            =   6720
      TabIndex        =   172
      Top             =   5040
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Repar."
      Height          =   255
      Index           =   30
      Left            =   5760
      TabIndex        =   171
      Top             =   5280
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Insp."
      Height          =   255
      Index           =   29
      Left            =   5760
      TabIndex        =   170
      Top             =   5040
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Reconst."
      Height          =   255
      Index           =   28
      Left            =   4200
      TabIndex        =   169
      Top             =   5280
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Alter."
      Height          =   255
      Index           =   27
      Left            =   4200
      TabIndex        =   168
      Top             =   5040
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Repar."
      Height          =   255
      Index           =   26
      Left            =   3240
      TabIndex        =   167
      Top             =   5280
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Insp."
      Height          =   255
      Index           =   25
      Left            =   3240
      TabIndex        =   166
      Top             =   5040
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Insp."
      Height          =   255
      Index           =   33
      Left            =   3240
      TabIndex        =   165
      Top             =   5040
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Repar."
      Height          =   255
      Index           =   34
      Left            =   3240
      TabIndex        =   164
      Top             =   5280
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Alter."
      Height          =   255
      Index           =   35
      Left            =   4200
      TabIndex        =   163
      Top             =   5040
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Reconst."
      Height          =   255
      Index           =   36
      Left            =   4200
      TabIndex        =   162
      Top             =   5280
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Insp."
      Height          =   255
      Index           =   37
      Left            =   5760
      TabIndex        =   161
      Top             =   5040
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Repar."
      Height          =   255
      Index           =   38
      Left            =   5760
      TabIndex        =   160
      Top             =   5280
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Alter."
      Height          =   255
      Index           =   39
      Left            =   6720
      TabIndex        =   159
      Top             =   5040
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Reconst."
      Height          =   255
      Index           =   40
      Left            =   6720
      TabIndex        =   158
      Top             =   5280
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Reconst."
      Height          =   255
      Index           =   48
      Left            =   6720
      TabIndex        =   157
      Top             =   5280
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Alter."
      Height          =   255
      Index           =   47
      Left            =   6720
      TabIndex        =   156
      Top             =   5040
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Repar."
      Height          =   255
      Index           =   46
      Left            =   5760
      TabIndex        =   155
      Top             =   5280
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Insp."
      Height          =   255
      Index           =   45
      Left            =   5760
      TabIndex        =   154
      Top             =   5040
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Reconst."
      Height          =   255
      Index           =   44
      Left            =   4200
      TabIndex        =   153
      Top             =   5280
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Alter."
      Height          =   255
      Index           =   43
      Left            =   4200
      TabIndex        =   152
      Top             =   5040
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Repar."
      Height          =   255
      Index           =   42
      Left            =   3240
      TabIndex        =   151
      Top             =   5280
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Insp."
      Height          =   255
      Index           =   41
      Left            =   3240
      TabIndex        =   150
      Top             =   5040
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   14
      Left            =   6720
      TabIndex        =   148
      Top             =   4680
      Width           =   1215
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   13
      Left            =   6720
      TabIndex        =   147
      Top             =   4320
      Width           =   1215
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   17
      Left            =   6720
      TabIndex        =   146
      Top             =   4320
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   18
      Left            =   6720
      TabIndex        =   145
      Top             =   4680
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   22
      Left            =   6720
      TabIndex        =   144
      Top             =   4680
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   21
      Left            =   6720
      TabIndex        =   143
      Top             =   4320
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   25
      Left            =   6720
      TabIndex        =   142
      Top             =   4320
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   26
      Left            =   6720
      TabIndex        =   141
      Top             =   4680
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.ComboBox Combo 
      Height          =   315
      Index           =   2
      Left            =   6720
      Sorted          =   -1  'True
      TabIndex        =   140
      Top             =   3960
      Width           =   1215
   End
   Begin VB.OptionButton Option1 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000001&
      Caption         =   "Piston"
      Height          =   255
      Index           =   1
      Left            =   1320
      TabIndex        =   139
      Top             =   6600
      Value           =   -1  'True
      Width           =   735
   End
   Begin VB.OptionButton Option1 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000001&
      Caption         =   "Turbina"
      Height          =   255
      Index           =   0
      Left            =   1200
      TabIndex        =   138
      Top             =   6360
      Width           =   855
   End
   Begin VB.CommandButton Command11 
      BackColor       =   &H80000018&
      Caption         =   "Información del Taller"
      Height          =   495
      Left            =   840
      Style           =   1  'Graphical
      TabIndex        =   137
      Top             =   2880
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   84
      Left            =   9360
      TabIndex        =   134
      Top             =   5040
      Width           =   1095
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   83
      Left            =   9360
      TabIndex        =   133
      Top             =   4680
      Width           =   1095
   End
   Begin VB.Data Data2 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   "D:\337\337.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   4320
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "imprimir"
      Top             =   840
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   82
      Left            =   10080
      TabIndex        =   132
      Top             =   6840
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   81
      Left            =   10080
      TabIndex        =   131
      Top             =   6840
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   80
      Left            =   10080
      TabIndex        =   130
      Top             =   6840
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   79
      Left            =   10080
      TabIndex        =   129
      Top             =   6840
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   78
      Left            =   6960
      TabIndex        =   128
      Top             =   6840
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   77
      Left            =   6960
      TabIndex        =   127
      Top             =   6840
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   76
      Left            =   6960
      TabIndex        =   126
      Top             =   6840
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   75
      Left            =   6960
      TabIndex        =   125
      Top             =   6840
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   74
      Left            =   4440
      TabIndex        =   124
      Top             =   6840
      Width           =   975
   End
   Begin VB.ComboBox Combo 
      Height          =   315
      Index           =   4
      ItemData        =   "337.frx":0000
      Left            =   5520
      List            =   "337.frx":0002
      Sorted          =   -1  'True
      TabIndex        =   119
      TabStop         =   0   'False
      Text            =   "Montevideo"
      Top             =   2400
      Width           =   2295
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Reconst."
      Height          =   255
      Index           =   52
      Left            =   10680
      TabIndex        =   50
      Top             =   5040
      Width           =   975
   End
   Begin VB.ComboBox Combo 
      Height          =   315
      Index           =   3
      Left            =   9840
      Sorted          =   -1  'True
      TabIndex        =   118
      Top             =   1680
      Width           =   1335
   End
   Begin VB.ComboBox Combo 
      Height          =   315
      Index           =   1
      Left            =   4200
      Sorted          =   -1  'True
      TabIndex        =   117
      Top             =   3960
      Width           =   1215
   End
   Begin VB.ComboBox Combo 
      Height          =   315
      Index           =   0
      Left            =   1440
      Sorted          =   -1  'True
      TabIndex        =   1
      Top             =   1800
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   24
      Left            =   4200
      TabIndex        =   115
      Top             =   4680
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   23
      Left            =   4200
      TabIndex        =   114
      Top             =   4320
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   72
      Left            =   10080
      TabIndex        =   113
      Top             =   6480
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   73
      Left            =   10080
      MaxLength       =   10
      TabIndex        =   112
      Top             =   7200
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   69
      Left            =   10080
      TabIndex        =   111
      Top             =   6120
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   70
      Left            =   10080
      TabIndex        =   110
      Top             =   6120
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   71
      Left            =   10080
      TabIndex        =   109
      Top             =   6480
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   67
      Left            =   6960
      TabIndex        =   108
      Top             =   6480
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   68
      Left            =   6960
      TabIndex        =   107
      Top             =   7200
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   64
      Left            =   6960
      TabIndex        =   106
      Top             =   6120
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   65
      Left            =   6960
      TabIndex        =   105
      Top             =   6120
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   66
      Left            =   6960
      TabIndex        =   104
      Top             =   6480
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "D:\337\337.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   6120
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   0  'Table
      RecordSource    =   "337"
      Top             =   840
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   56
      Left            =   6960
      TabIndex        =   103
      Top             =   6480
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   55
      Left            =   6960
      TabIndex        =   102
      Top             =   6120
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   54
      Left            =   6960
      TabIndex        =   101
      Top             =   6120
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   58
      Left            =   6960
      TabIndex        =   100
      Top             =   7200
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   57
      Left            =   6960
      TabIndex        =   99
      Top             =   6480
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   61
      Left            =   10080
      TabIndex        =   98
      Top             =   6480
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   60
      Left            =   10080
      TabIndex        =   97
      Top             =   6120
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   59
      Left            =   10080
      TabIndex        =   96
      Top             =   6120
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   63
      Left            =   10080
      MaxLength       =   10
      TabIndex        =   95
      Top             =   7200
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   62
      Left            =   10080
      TabIndex        =   94
      Top             =   6480
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   19
      Left            =   4200
      TabIndex        =   93
      Top             =   4320
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   20
      Left            =   4200
      TabIndex        =   92
      Top             =   4680
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   16
      Left            =   4200
      TabIndex        =   91
      Top             =   4680
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   15
      Left            =   4200
      TabIndex        =   90
      Top             =   4320
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   52
      Left            =   10080
      TabIndex        =   89
      Top             =   6480
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   53
      Left            =   10080
      MaxLength       =   10
      TabIndex        =   88
      Top             =   7200
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   49
      Left            =   10080
      TabIndex        =   75
      Top             =   6120
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   50
      Left            =   10080
      TabIndex        =   87
      Top             =   6120
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   51
      Left            =   10080
      TabIndex        =   86
      Top             =   6480
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   47
      Left            =   6960
      TabIndex        =   85
      Top             =   6480
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   48
      Left            =   6960
      TabIndex        =   84
      Top             =   7200
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   44
      Left            =   6960
      TabIndex        =   83
      Top             =   6120
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   45
      Left            =   6960
      TabIndex        =   82
      Top             =   6120
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   46
      Left            =   6960
      TabIndex        =   81
      Top             =   6480
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   0
      Left            =   1440
      TabIndex        =   80
      Top             =   1440
      Width           =   975
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H80000018&
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   1440
      Style           =   1  'Graphical
      TabIndex        =   79
      Top             =   2400
      Width           =   1095
   End
   Begin VB.CommandButton Command4 
      BackColor       =   &H80000018&
      Caption         =   "Eliminar"
      Height          =   375
      Left            =   2640
      Style           =   1  'Graphical
      TabIndex        =   78
      Top             =   1920
      Width           =   1095
   End
   Begin VB.CommandButton Command5 
      BackColor       =   &H80000018&
      Caption         =   "Imprimir"
      Height          =   375
      Left            =   2640
      Style           =   1  'Graphical
      TabIndex        =   77
      Top             =   2400
      Width           =   1095
   End
   Begin VB.CommandButton Command3 
      BackColor       =   &H80000018&
      Caption         =   "Guardar"
      Height          =   375
      Left            =   2640
      Style           =   1  'Graphical
      TabIndex        =   76
      Top             =   1440
      Width           =   1095
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   36
      Left            =   6960
      TabIndex        =   6
      Top             =   6480
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   35
      Left            =   6960
      TabIndex        =   69
      Top             =   6120
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   34
      Left            =   6960
      TabIndex        =   3
      Top             =   6120
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   38
      Left            =   6960
      TabIndex        =   9
      Top             =   7200
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   37
      Left            =   6960
      TabIndex        =   68
      Top             =   6480
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   41
      Left            =   10080
      TabIndex        =   7
      Top             =   6480
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   40
      Left            =   10080
      TabIndex        =   62
      Top             =   6120
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   39
      Left            =   10080
      TabIndex        =   4
      Top             =   6120
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   43
      Left            =   10080
      MaxLength       =   10
      TabIndex        =   10
      Top             =   7200
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   42
      Left            =   10080
      TabIndex        =   61
      Top             =   6480
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   32
      Left            =   4440
      TabIndex        =   0
      Top             =   6480
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   33
      Left            =   4440
      TabIndex        =   8
      Top             =   7200
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   29
      Left            =   4440
      TabIndex        =   2
      Top             =   6120
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   30
      Left            =   4440
      TabIndex        =   11
      Top             =   6120
      Width           =   975
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   31
      Left            =   4440
      TabIndex        =   5
      Top             =   6480
      Width           =   975
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Insp."
      Height          =   255
      Index           =   49
      Left            =   10680
      TabIndex        =   53
      Top             =   3960
      Width           =   735
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Alter."
      Height          =   255
      Index           =   51
      Left            =   10680
      TabIndex        =   51
      Top             =   4680
      Width           =   975
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Insp."
      Height          =   255
      Index           =   13
      Left            =   600
      TabIndex        =   49
      Top             =   4200
      Value           =   1  'Checked
      Width           =   855
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Repar."
      Height          =   255
      Index           =   15
      Left            =   600
      TabIndex        =   48
      Top             =   4440
      Width           =   855
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Alter."
      Height          =   255
      Index           =   14
      Left            =   1560
      TabIndex        =   47
      Top             =   4200
      Width           =   975
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Reconst."
      Height          =   255
      Index           =   16
      Left            =   1560
      TabIndex        =   46
      Top             =   4440
      Width           =   975
   End
   Begin VB.CommandButton Command7 
      BackColor       =   &H80000018&
      Caption         =   "2"
      Height          =   255
      Left            =   1080
      Style           =   1  'Graphical
      TabIndex        =   40
      Top             =   5160
      Width           =   495
   End
   Begin VB.CommandButton Command8 
      BackColor       =   &H80000018&
      Caption         =   "3"
      Height          =   255
      Left            =   1680
      Style           =   1  'Graphical
      TabIndex        =   39
      Top             =   5160
      Width           =   495
   End
   Begin VB.CommandButton Command9 
      BackColor       =   &H80000018&
      Caption         =   "4"
      Height          =   255
      Left            =   2280
      Style           =   1  'Graphical
      TabIndex        =   38
      Top             =   5160
      Width           =   495
   End
   Begin VB.CommandButton Command6 
      BackColor       =   &H80000018&
      Caption         =   "1"
      Height          =   255
      Left            =   480
      Style           =   1  'Graphical
      TabIndex        =   37
      Top             =   5160
      Width           =   495
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   27
      Left            =   9360
      TabIndex        =   34
      Top             =   3960
      Width           =   1095
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   28
      Left            =   9360
      TabIndex        =   33
      Top             =   4320
      Width           =   1095
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   11
      Left            =   4200
      TabIndex        =   29
      Top             =   4320
      Width           =   1215
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   12
      Left            =   4200
      TabIndex        =   28
      Top             =   4680
      Width           =   1215
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   315
      Index           =   6
      Left            =   5520
      TabIndex        =   59
      Top             =   2040
      Width           =   2295
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   5
      Left            =   5520
      TabIndex        =   55
      Top             =   1680
      Width           =   2295
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   8
      Left            =   9840
      TabIndex        =   22
      Text            =   "Normal"
      Top             =   2400
      Width           =   1335
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   10
      Left            =   9840
      TabIndex        =   20
      Text            =   "Avión"
      Top             =   3120
      Width           =   1335
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   7
      Left            =   9840
      TabIndex        =   18
      Top             =   2040
      Width           =   1335
   End
   Begin VB.TextBox text 
      Alignment       =   2  'Center
      Height          =   285
      Index           =   9
      Left            =   9840
      TabIndex        =   16
      Top             =   2760
      Width           =   1335
   End
   Begin VB.CheckBox Check 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Repar."
      Height          =   255
      Index           =   50
      Left            =   10680
      TabIndex        =   52
      Top             =   4320
      Width           =   855
   End
   Begin VB.Line Line10 
      BorderWidth     =   2
      X1              =   120
      X2              =   11880
      Y1              =   7560
      Y2              =   7560
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H008080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Cant. de hojas anexadas"
      ForeColor       =   &H8000000E&
      Height          =   495
      Index           =   35
      Left            =   9720
      TabIndex        =   189
      Top             =   7680
      Width           =   1095
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H008080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Descripción del tarbajo realizado"
      ForeColor       =   &H8000000E&
      Height          =   495
      Index           =   33
      Left            =   360
      TabIndex        =   187
      Top             =   7680
      Width           =   1335
   End
   Begin VB.Line Line9 
      X1              =   3120
      X2              =   3120
      Y1              =   3480
      Y2              =   7560
   End
   Begin VB.Line Line8 
      X1              =   5640
      X2              =   5640
      Y1              =   3480
      Y2              =   7560
   End
   Begin VB.Line Line6 
      X1              =   8160
      X2              =   8160
      Y1              =   1200
      Y2              =   7560
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H008080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Tipo de Motor"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   31
      Left            =   960
      TabIndex        =   185
      Top             =   5760
      Width           =   1335
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   120
      X2              =   11880
      Y1              =   1200
      Y2              =   1200
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Nº de serie"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   30
      Left            =   5760
      TabIndex        =   184
      Top             =   4680
      Width           =   855
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Modelo"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   29
      Left            =   5760
      TabIndex        =   183
      Top             =   4320
      Width           =   855
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Marca"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   28
      Left            =   5760
      TabIndex        =   182
      Top             =   3960
      Width           =   855
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H008080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Helice 1"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   13
      Left            =   6240
      TabIndex        =   149
      Top             =   3600
      Width           =   1215
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H80000001&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H80000001&
      Height          =   495
      Left            =   1200
      Top             =   6360
      Width           =   855
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Nº de serie"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   52
      Left            =   8400
      TabIndex        =   136
      Top             =   5040
      Width           =   855
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Modelo"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   51
      Left            =   8400
      TabIndex        =   135
      Top             =   4680
      Width           =   855
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Ven. (Cs, Hs)"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   25
      Left            =   5805
      TabIndex        =   123
      Top             =   6840
      Width           =   1095
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Ven. (Cs, Hs)"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   24
      Left            =   8880
      TabIndex        =   122
      Top             =   6840
      Width           =   1095
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Hab. (Cs, Hs)"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   23
      Left            =   3240
      TabIndex        =   121
      Top             =   6840
      Width           =   1095
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Localidad"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   8
      Left            =   4320
      TabIndex        =   120
      Top             =   2400
      Width           =   1095
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H80000001&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H80000001&
      Height          =   495
      Left            =   360
      Top             =   5040
      Width           =   2535
   End
   Begin VB.Line Line7 
      BorderWidth     =   2
      X1              =   11880
      X2              =   11880
      Y1              =   8280
      Y2              =   1200
   End
   Begin VB.Line Line5 
      BorderWidth     =   2
      X1              =   120
      X2              =   11880
      Y1              =   8280
      Y2              =   8280
   End
   Begin VB.Line Line4 
      BorderWidth     =   2
      X1              =   120
      X2              =   11880
      Y1              =   5640
      Y2              =   5640
   End
   Begin VB.Line Line3 
      BorderWidth     =   2
      X1              =   120
      X2              =   11880
      Y1              =   3480
      Y2              =   3480
   End
   Begin VB.Line Line2 
      BorderWidth     =   2
      X1              =   120
      X2              =   120
      Y1              =   1200
      Y2              =   8280
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Marca"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   50
      Left            =   3240
      TabIndex        =   116
      Top             =   3960
      Width           =   855
   End
   Begin VB.Label label 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "T.D.U.R.G.:"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   42
      Left            =   5805
      TabIndex        =   74
      Top             =   6480
      Width           =   1095
   End
   Begin VB.Label label 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "C.D.N.:"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   41
      Left            =   5805
      TabIndex        =   73
      Top             =   6120
      Width           =   1095
   End
   Begin VB.Label label 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "T.D.N.:"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   40
      Left            =   5805
      TabIndex        =   72
      Top             =   6120
      Width           =   1095
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Ven. (Fecha)"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   39
      Left            =   5805
      TabIndex        =   71
      Top             =   7200
      Width           =   1095
   End
   Begin VB.Label label 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "C.D.U.R.G.:"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   38
      Left            =   5805
      TabIndex        =   70
      Top             =   6480
      Width           =   1095
   End
   Begin VB.Label label 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "T.D.U.R.G.:"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   37
      Left            =   8880
      TabIndex        =   67
      Top             =   6480
      Width           =   1095
   End
   Begin VB.Label label 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "C.D.N.:"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   36
      Left            =   8880
      TabIndex        =   66
      Top             =   6120
      Width           =   1095
   End
   Begin VB.Label label 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "T.D.N.:"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   35
      Left            =   8880
      TabIndex        =   65
      Top             =   6120
      Width           =   1095
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Ven. (Fecha)"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   34
      Left            =   8880
      TabIndex        =   64
      Top             =   7200
      Width           =   1095
   End
   Begin VB.Label label 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "C.D.U.R.G.:"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   31
      Left            =   8880
      TabIndex        =   63
      Top             =   6480
      Width           =   1095
   End
   Begin VB.Label label 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "C.D.U.R.G.:"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   33
      Left            =   3240
      TabIndex        =   60
      Top             =   6480
      Width           =   1095
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Hab.(Fecha)"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   32
      Left            =   3240
      TabIndex        =   58
      Top             =   7200
      Width           =   1095
   End
   Begin VB.Label label 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "T.D.N.:"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   30
      Left            =   3240
      TabIndex        =   57
      Top             =   6120
      Width           =   1095
   End
   Begin VB.Label label 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "C.D.N.:"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   29
      Left            =   3240
      TabIndex        =   56
      Top             =   6120
      Width           =   1095
   End
   Begin VB.Label label 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "T.D.U.R.G.:"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   28
      Left            =   3240
      TabIndex        =   54
      Top             =   6480
      Width           =   1095
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H008080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Motor 1"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   27
      Left            =   6405
      TabIndex        =   45
      Top             =   5760
      Width           =   975
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H008080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Helice o accesorios 1"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   26
      Left            =   9000
      TabIndex        =   44
      Top             =   5760
      Width           =   1935
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H008080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Aeronave"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   14
      Left            =   3840
      TabIndex        =   43
      Top             =   5760
      Width           =   975
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H008080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Estructura"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   12
      Left            =   960
      TabIndex        =   42
      Top             =   3600
      Width           =   1335
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Fecha"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   22
      Left            =   360
      TabIndex        =   41
      Top             =   1440
      Width           =   975
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Fabricante"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   21
      Left            =   8400
      TabIndex        =   36
      Top             =   4320
      Width           =   855
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Tipo"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   20
      Left            =   8400
      TabIndex        =   35
      Top             =   3960
      Width           =   855
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H008080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Accesorio"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   19
      Left            =   9360
      TabIndex        =   32
      Top             =   3600
      Width           =   1095
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Modelo"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   16
      Left            =   3240
      TabIndex        =   31
      Top             =   4320
      Width           =   855
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Nº de serie"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   15
      Left            =   3240
      TabIndex        =   30
      Top             =   4680
      Width           =   855
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H008080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Planta de poder 1"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   11
      Left            =   3600
      TabIndex        =   27
      Top             =   3600
      Width           =   1455
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H008080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Propietario"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   10
      Left            =   5400
      TabIndex        =   26
      Top             =   1320
      Width           =   1575
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H008080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Aeronave"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   9
      Left            =   9240
      TabIndex        =   25
      Top             =   1320
      Width           =   1335
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Dirección"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   7
      Left            =   4320
      TabIndex        =   24
      Top             =   2040
      Width           =   1095
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Nombre"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   6
      Left            =   4320
      TabIndex        =   23
      Top             =   1680
      Width           =   1095
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Tipo"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   5
      Left            =   8640
      TabIndex        =   21
      Top             =   3120
      Width           =   1095
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Cat. de uso"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   4
      Left            =   8640
      TabIndex        =   19
      Top             =   2400
      Width           =   1095
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Modelo"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   3
      Left            =   8640
      TabIndex        =   17
      Top             =   2040
      Width           =   1095
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Nº de serie"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   2
      Left            =   8640
      TabIndex        =   15
      Top             =   2760
      Width           =   1095
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Marca"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   1
      Left            =   8640
      TabIndex        =   14
      Top             =   1680
      Width           =   1095
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackColor       =   &H00E0E0E0&
      Caption         =   "Formulario D.G.A.C. 337"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   375
      Left            =   3720
      TabIndex        =   13
      Top             =   360
      Width           =   4455
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Matricula"
      ForeColor       =   &H8000000E&
      Height          =   255
      Index           =   0
      Left            =   360
      TabIndex        =   12
      Top             =   1800
      Width           =   975
   End
   Begin VB.Shape Shape3 
      BackColor       =   &H80000001&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   2295
      Left            =   120
      Top             =   1200
      Width           =   3855
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim X As Single
Dim rell As String
Private Sub relleno()

rell = text(1).text + vbCrLf & "" _
& vbCrLf & "" _
& vbCrLf & "" _
& vbCrLf & "" _
& vbCrLf & "" _
& vbCrLf & "" _
& vbCrLf & "" _
& vbCrLf & "" _
& vbCrLf & "" _
& vbCrLf & "" _
& vbCrLf & "" _
& vbCrLf & "" _
& vbCrLf & "" _
& vbCrLf & "" _
& vbCrLf & "" _
& vbCrLf & "" _
& vbCrLf & "" _
& vbCrLf & "" _
& vbCrLf & ""
rell = rell + vbCrLf & "" _
& vbCrLf & "" _
& vbCrLf & "" _
& vbCrLf & "" _
& vbCrLf & "" _
& vbCrLf & "" _
& vbCrLf & "" _
& vbCrLf & "" _
& vbCrLf & "" _
& vbCrLf & "" _
& vbCrLf & ""

End Sub

Private Sub impr()
    Command3_Click
    If Combo(0).text = "" Then
    Else
    imprimir
    Dim BeginPage, EndPage, NumCopies, i
    CommonDialog1.CancelError = True
    On Error GoTo ErrHandler
    CommonDialog1.ShowPrinter
    BeginPage = CommonDialog1.FromPage
    EndPage = CommonDialog1.ToPage
    NumCopies = CommonDialog1.Copies
   CrystalReport1.PrinterCopies = NumCopies
   CrystalReport1.PrintReport
   X = MsgBox("Cuando haya dado vuelta la hoja y este listo para imprimir el dorso presione Aceptar", vbOKOnly, "Guben S.A. Formulario D.G.A.C. 337")
   CrystalReport2.PrinterCopies = NumCopies
   CrystalReport2.PrintReport
    Exit Sub
ErrHandler:
    Exit Sub
End If
End Sub

Private Sub guardardata()
 
Select Case Mid(Combo(0).text, 1, 2)
 Case "CX"
  Form1.Data1.Recordset("nac") = "Uruguaya"
 Case "LV"
  Form1.Data1.Recordset("nac") = "Argentina"
 Case "PT"
  Form1.Data1.Recordset("nac") = "Brasilera"
End Select
Form1.Data1.Recordset("mat") = Form1.Combo(0).text
Form1.Data1.Recordset("amar") = Form1.Combo(3).text
Form1.Data1.Recordset("amod") = Form1.text(7).text
Form1.Data1.Recordset("catuso") = Form1.text(8).text
Form1.Data1.Recordset("aser") = Form1.text(9).text
Form1.Data1.Recordset("tip") = Form1.text(10).text
Form1.Data1.Recordset("nom") = Form1.text(5).text
Form1.Data1.Recordset("dir") = Form1.text(6).text
Form1.Data1.Recordset("loc") = Form1.Combo(4).text
Form1.Data1.Recordset("mmar") = Form1.Combo(1).text
Form1.Data1.Recordset("mmod1") = Form1.text(11).text
Form1.Data1.Recordset("mmod2") = Form1.text(15).text
Form1.Data1.Recordset("mmod3") = Form1.text(19).text
Form1.Data1.Recordset("mmod4") = Form1.text(23).text
Form1.Data1.Recordset("mser1") = Form1.text(12).text
Form1.Data1.Recordset("mser2") = Form1.text(16).text
Form1.Data1.Recordset("mser3") = Form1.text(20).text
Form1.Data1.Recordset("mser4") = Form1.text(24).text
Form1.Data1.Recordset("hmar") = Form1.Combo(2).text
Form1.Data1.Recordset("hmod1") = Form1.text(13).text
Form1.Data1.Recordset("hmod2") = Form1.text(17).text
Form1.Data1.Recordset("hmod3") = Form1.text(21).text
Form1.Data1.Recordset("hmod4") = Form1.text(25).text
Form1.Data1.Recordset("hser1") = Form1.text(14).text
Form1.Data1.Recordset("hser2") = Form1.text(18).text
Form1.Data1.Recordset("hser3") = Form1.text(22).text
Form1.Data1.Recordset("hser4") = Form1.text(26).text
Form1.Data1.Recordset("actip") = Form1.text(27).text
Form1.Data1.Recordset("acfab") = Form1.text(28).text
Form1.Data1.Recordset("acmod") = Form1.text(83).text
Form1.Data1.Recordset("acser") = Form1.text(84).text
Form1.Data1.Recordset("fecha") = Form1.text(0).text
Form1.Data1.Recordset("mat") = Form1.Combo(0).text
Form1.Data1.Recordset("atdn") = Form1.text(29).text
Form1.Data1.Recordset("acdn") = Form1.text(30).text
Form1.Data1.Recordset("atdu") = Form1.text(31).text
Form1.Data1.Recordset("acdu") = Form1.text(32).text
If Form1.text(33).text = "" Then
 Form1.Data1.Recordset("ahab") = 30 / 12 / 1899
Else
 Form1.Data1.Recordset("ahab") = Form1.text(33).text
End If
Form1.Data1.Recordset("ahabh") = Form1.text(74).text
Form1.Data1.Recordset("mtdn1") = Form1.text(34).text
Form1.Data1.Recordset("mcdn1") = Form1.text(35).text
Form1.Data1.Recordset("mtdu1") = Form1.text(36).text
Form1.Data1.Recordset("mcdu1") = Form1.text(37).text
If Form1.text(38).text = "" Then
 Form1.Data1.Recordset("mhab1") = 30 / 12 / 1899
Else
 Form1.Data1.Recordset("mhab1") = Form1.text(38)
End If
Form1.Data1.Recordset("mhabh1") = Form1.text(75).text
Form1.Data1.Recordset("mtdn2") = Form1.text(44).text
Form1.Data1.Recordset("mcdn2") = Form1.text(45).text
Form1.Data1.Recordset("mtdu2") = Form1.text(46).text
Form1.Data1.Recordset("mcdu2") = Form1.text(47).text
If Form1.text(48).text = "" Then
 Form1.Data1.Recordset("mhab2") = 30 / 12 / 1899
Else
 Form1.Data1.Recordset("mhab2") = Form1.text(48)
End If
Form1.Data1.Recordset("mhabh2") = Form1.text(76).text
Form1.Data1.Recordset("mtdn3") = Form1.text(54).text
Form1.Data1.Recordset("mcdn3") = Form1.text(55).text
Form1.Data1.Recordset("mtdu3") = Form1.text(56).text
Form1.Data1.Recordset("mcdu3") = Form1.text(57).text
If Form1.text(58).text = "" Then
 Form1.Data1.Recordset("mhab3") = 30 / 12 / 1899
Else
 Form1.Data1.Recordset("mhab3") = Form1.text(58)
End If
Form1.Data1.Recordset("mhabh3") = Form1.text(77).text
Form1.Data1.Recordset("mtdn4") = Form1.text(64).text
Form1.Data1.Recordset("mcdn4") = Form1.text(65).text
Form1.Data1.Recordset("mtdu4") = Form1.text(66).text
Form1.Data1.Recordset("mcdu4") = Form1.text(67).text
If Form1.text(68).text = "" Then
 Form1.Data1.Recordset("mhab4") = 30 / 12 / 1899
Else
 Form1.Data1.Recordset("mhab4") = Form1.text(68)
End If
Form1.Data1.Recordset("mhabh4") = Form1.text(78).text
Form1.Data1.Recordset("htdn1") = Form1.text(39).text
Form1.Data1.Recordset("hcdn1") = Form1.text(40).text
Form1.Data1.Recordset("htdu1") = Form1.text(41).text
Form1.Data1.Recordset("hcdu1") = Form1.text(42).text
Form1.Data1.Recordset("hhab1") = Form1.text(43)
Form1.Data1.Recordset("hhabh1") = Form1.text(79).text
Form1.Data1.Recordset("htdn2") = Form1.text(49).text
Form1.Data1.Recordset("hcdn2") = Form1.text(50).text
Form1.Data1.Recordset("htdu2") = Form1.text(51).text
Form1.Data1.Recordset("hcdu2") = Form1.text(52).text
Form1.Data1.Recordset("hhab2") = Form1.text(53)
Form1.Data1.Recordset("hhabh2") = Form1.text(80).text
Form1.Data1.Recordset("htdn3") = Form1.text(59).text
Form1.Data1.Recordset("hcdn3") = Form1.text(60).text
Form1.Data1.Recordset("htdu3") = Form1.text(61).text
Form1.Data1.Recordset("hcdu3") = Form1.text(62).text
Form1.Data1.Recordset("hhab3") = Form1.text(63)
Form1.Data1.Recordset("hhabh3") = Form1.text(81).text
Form1.Data1.Recordset("htdn4") = Form1.text(69).text
Form1.Data1.Recordset("hcdn4") = Form1.text(70).text
Form1.Data1.Recordset("htdu4") = Form1.text(71).text
Form1.Data1.Recordset("hcdu4") = Form1.text(72).text
Form1.Data1.Recordset("hhab4") = Form1.text(73)
Form1.Data1.Recordset("hhabh4") = Form1.text(82).text
Form1.Data1.Recordset("item") = Form2.text(3).text
If Check(13).Value = 1 Then
 Form1.Data1.Recordset("estinsp") = "X"
Else
 Form1.Data1.Recordset("estinsp") = ""
End If
If Check(14).Value = 1 Then
 Form1.Data1.Recordset("estalt") = "X"
Else
 Form1.Data1.Recordset("estalt") = ""
End If
If Check(15).Value = 1 Then
 Form1.Data1.Recordset("estrec") = "X"
Else
 Form1.Data1.Recordset("estrec") = ""
End If
If Check(16).Value = 1 Then
 Form1.Data1.Recordset("estrep") = "X"
Else
 Form1.Data1.Recordset("estrep") = ""
End If
If Check(17).Value = 1 Then
 Form1.Data1.Recordset("minsp1") = "X"
Else
 Form1.Data1.Recordset("minsp1") = ""
End If
If Check(18).Value = 1 Then
 Form1.Data1.Recordset("malt1") = "X"
Else
 Form1.Data1.Recordset("malt1") = ""
End If
If Check(19).Value = 1 Then
 Form1.Data1.Recordset("mrec1") = "X"
Else
 Form1.Data1.Recordset("mrec1") = ""
End If
If Check(20).Value = 1 Then
 Form1.Data1.Recordset("mrep1") = "X"
Else
 Form1.Data1.Recordset("mrep1") = ""
End If
If Check(25).Value = 1 Then
 Form1.Data1.Recordset("minsp2") = "X"
Else
 Form1.Data1.Recordset("minsp2") = ""
End If
If Check(26).Value = 1 Then
 Form1.Data1.Recordset("malt2") = "X"
Else
 Form1.Data1.Recordset("malt2") = ""
End If
If Check(27).Value = 1 Then
 Form1.Data1.Recordset("mrec2") = "X"
Else
 Form1.Data1.Recordset("mrec2") = ""
End If
If Check(28).Value = 1 Then
 Form1.Data1.Recordset("mrep2") = "X"
Else
 Form1.Data1.Recordset("mrep2") = ""
End If
If Check(33).Value = 1 Then
 Form1.Data1.Recordset("minsp3") = "X"
Else
 Form1.Data1.Recordset("minsp3") = ""
End If
If Check(34).Value = 1 Then
 Form1.Data1.Recordset("malt3") = "X"
Else
 Form1.Data1.Recordset("malt3") = ""
End If
If Check(35).Value = 1 Then
 Form1.Data1.Recordset("mrec3") = "X"
Else
  Form1.Data1.Recordset("mrec3") = ""
End If
If Check(36).Value = 1 Then
 Form1.Data1.Recordset("mrep3") = "X"
Else
 Form1.Data1.Recordset("mrep3") = ""
End If
If Check(41).Value = 1 Then
 Form1.Data1.Recordset("minsp4") = "X"
Else
 Form1.Data1.Recordset("minsp4") = ""
End If
If Check(42).Value = 1 Then
 Form1.Data1.Recordset("malt4") = "X"
Else
 Form1.Data1.Recordset("malt4") = ""
End If
If Check(43).Value = 1 Then
 Form1.Data1.Recordset("mrec4") = "X"
Else
 Form1.Data1.Recordset("mrec4") = ""
End If
If Check(44).Value = 1 Then
 Form1.Data1.Recordset("mrep4") = "X"
Else
 Form1.Data1.Recordset("mrep4") = ""
End If
If Check(21).Value = 1 Then
 Form1.Data1.Recordset("hinsp1") = "X"
Else
 Form1.Data1.Recordset("hinsp1") = ""
End If
If Check(22).Value = 1 Then
 Form1.Data1.Recordset("halt1") = "X"
Else
 Form1.Data1.Recordset("halt1") = ""
End If
If Check(23).Value = 1 Then
 Form1.Data1.Recordset("hrec1") = "X"
Else
 Form1.Data1.Recordset("hrec1") = ""
End If
If Check(24).Value = 1 Then
 Form1.Data1.Recordset("hrep1") = "X"
Else
 Form1.Data1.Recordset("hrep1") = ""
End If
If Check(29).Value = 1 Then
 Form1.Data1.Recordset("hinsp2") = "X"
Else
 Form1.Data1.Recordset("hinsp2") = ""
End If
If Check(30).Value = 1 Then
 Form1.Data1.Recordset("halt2") = "X"
Else
 Form1.Data1.Recordset("halt2") = ""
End If
If Check(31).Value = 1 Then
 Form1.Data1.Recordset("hrec2") = "X"
Else
 Form1.Data1.Recordset("hrec2") = ""
End If
If Check(32).Value = 1 Then
 Form1.Data1.Recordset("hrep2") = "X"
Else
 Form1.Data1.Recordset("hrep2") = ""
End If
If Check(37).Value = 1 Then
 Form1.Data1.Recordset("hinsp3") = "X"
Else
 Form1.Data1.Recordset("hinsp3") = ""
End If
If Check(38).Value = 1 Then
 Form1.Data1.Recordset("halt3") = "X"
Else
 Form1.Data1.Recordset("halt3") = ""
End If
If Check(39).Value = 1 Then
 Form1.Data1.Recordset("hrec3") = "X"
Else
 Form1.Data1.Recordset("hrec3") = ""
End If
If Check(40).Value = 1 Then
 Form1.Data1.Recordset("hrep3") = "X"
Else
 Form1.Data1.Recordset("hrep3") = ""
End If
If Check(45).Value = 1 Then
 Form1.Data1.Recordset("hinsp4") = "X"
Else
 Form1.Data1.Recordset("hinsp4") = ""
End If
If Check(46).Value = 1 Then
 Form1.Data1.Recordset("halt4") = "X"
Else
 Form1.Data1.Recordset("halt4") = ""
End If
If Check(47).Value = 1 Then
 Form1.Data1.Recordset("hrec4") = "X"
Else
 Form1.Data1.Recordset("hrec4") = ""
End If
If Check(48).Value = 1 Then
 Form1.Data1.Recordset("hrep4") = "X"
Else
 Form1.Data1.Recordset("hrep4") = ""
End If
If Check(49).Value = 1 Then
 Form1.Data1.Recordset("acinsp") = "X"
Else
 Form1.Data1.Recordset("acinsp") = ""
End If
If Check(50).Value = 1 Then
 Form1.Data1.Recordset("acalt") = "X"
Else
 Form1.Data1.Recordset("acalt") = ""
End If
If Check(51).Value = 1 Then
 Form1.Data1.Recordset("acrec") = "X"
Else
 Form1.Data1.Recordset("acrec") = ""
End If
If Check(52).Value = 1 Then
 Form1.Data1.Recordset("acrep") = "X"
Else
 Form1.Data1.Recordset("acrep") = ""
End If
If Form2.Check(3).Value = 1 Then
 Form1.Data1.Recordset("talluru") = "X"
Else
 Form1.Data1.Recordset("talluru") = ""
End If
If Form2.Check(4).Value = 1 Then
 Form1.Data1.Recordset("tallhomo") = "X"
Else
 Form1.Data1.Recordset("tallhomo") = ""
End If
If Form2.Check(5).Value = 1 Then
 Form1.Data1.Recordset("fab") = "X"
Else
 Form1.Data1.Recordset("fab") = ""
End If
If Form2.Check(6).Value = 1 Then
 Form1.Data1.Recordset("per") = "X"
Else
 Form1.Data1.Recordset("per") = ""
End If
If Form2.Check(1).Value = 1 Then
 Form1.Data1.Recordset("apr") = "X"
Else
 Form1.Data1.Recordset("apr") = ""
End If
If Form2.Check(2).Value = 1 Then
 Form1.Data1.Recordset("rech") = "X"
Else
 Form1.Data1.Recordset("rech") = ""
End If
If Form2.Check(7).Value = 1 Then
 Form1.Data1.Recordset("porinsp") = "X"
Else
  Form1.Data1.Recordset("porinsp") = ""
End If
If Form2.Check(8).Value = 1 Then
 Form1.Data1.Recordset("pordel") = "X"
Else
 Form1.Data1.Recordset("pordel") = ""
End If
If Form2.Check(9).Value = 1 Then
 Form1.Data1.Recordset("porfab") = "X"
Else
 Form1.Data1.Recordset("porfab") = ""
End If
If Form2.Check(10).Value = 1 Then
 Form1.Data1.Recordset("portallrep") = "X"
Else
 Form1.Data1.Recordset("portallrep") = ""
End If
 If Form2.Check(11).Value = 1 Then
 Form1.Data1.Recordset("portllext") = "X"
Else
 Form1.Data1.Recordset("portallext") = ""
End If
If Form2.Check(12).Value = 1 Then
 Form1.Data1.Recordset("porper") = "X"
Else
 Form1.Data1.Recordset("porper") = ""
End If
Form1.Data1.Recordset("canthoj") = text(2).text
Form1.Data1.Recordset("desctrab") = text(1).text
For X = 43 To 63 Step 10
 If text(Index).Index = X And KeyAscii = 13 Then
  text(X).text = Format(text(X).text, "short date")
 End If
Next X
 
End Sub
Private Sub guardar()

Form1.Data3.Recordset.Index = "matricula"
Form1.Data3.Recordset.Seek "=", Combo(0).text
Data3.Recordset.Edit
Select Case Mid(Combo(0).text, 1, 2)
 Case "CX"
  Form1.Data3.Recordset("nac") = "Uruguaya"
 Case "LV"
  Form1.Data3.Recordset("nac") = "Argentina"
 Case "PT"
  Form1.Data3.Recordset("nac") = "Brasilera"
End Select
Form1.Data3.Recordset("mat") = Form1.Combo(0).text
Form1.Data3.Recordset("amar") = Form1.Combo(3).text
Form1.Data3.Recordset("amod") = Form1.text(7).text
Form1.Data3.Recordset("catuso") = Form1.text(8).text
Form1.Data3.Recordset("aser") = Form1.text(9).text
Form1.Data3.Recordset("tip") = Form1.text(10).text
Form1.Data3.Recordset("nom") = Form1.text(5).text
Form1.Data3.Recordset("dir") = Form1.text(6).text
Form1.Data3.Recordset("loc") = Form1.Combo(4).text
Form1.Data3.Recordset("mmar") = Form1.Combo(1).text
Form1.Data3.Recordset("mmod1") = Form1.text(11).text
Form1.Data3.Recordset("mmod2") = Form1.text(15).text
Form1.Data3.Recordset("mmod3") = Form1.text(19).text
Form1.Data3.Recordset("mmod4") = Form1.text(23).text
Form1.Data3.Recordset("mser1") = Form1.text(12).text
Form1.Data3.Recordset("mser2") = Form1.text(16).text
Form1.Data3.Recordset("mser3") = Form1.text(20).text
Form1.Data3.Recordset("mser4") = Form1.text(24).text
Form1.Data3.Recordset("hmar") = Form1.Combo(2).text
Form1.Data3.Recordset("hmod1") = Form1.text(13).text
Form1.Data3.Recordset("hmod2") = Form1.text(17).text
Form1.Data3.Recordset("hmod3") = Form1.text(21).text
Form1.Data3.Recordset("hmod4") = Form1.text(25).text
Form1.Data3.Recordset("hser1") = Form1.text(14).text
Form1.Data3.Recordset("hser2") = Form1.text(18).text
Form1.Data3.Recordset("hser3") = Form1.text(22).text
Form1.Data3.Recordset("hser4") = Form1.text(26).text
Form1.Data3.Recordset("actip") = Form1.text(27).text
Form1.Data3.Recordset("acfab") = Form1.text(28).text
Form1.Data3.Recordset("acmod") = Form1.text(83).text
Form1.Data3.Recordset("acser") = Form1.text(84).text
Data3.Recordset.Update

End Sub
Private Sub imprimir()

Data2.Recordset.Edit
Select Case Mid(Combo(0).text, 1, 2)
 Case "CX"
  Form1.Data2.Recordset("nac") = "Uruguaya"
 Case "LV"
  Form1.Data2.Recordset("nac") = "Argentina"
 Case "PT"
  Form1.Data2.Recordset("nac") = "Brasilera"
End Select
Form1.Data2.Recordset("fecha") = Form1.text(0).text
Form1.Data2.Recordset("mat") = Form1.Combo(0).text
Form1.Data2.Recordset("amar") = Form1.Combo(3).text
Form1.Data2.Recordset("amod") = Form1.text(7).text
Form1.Data2.Recordset("catuso") = Form1.text(8).text
Form1.Data2.Recordset("aser") = Form1.text(9).text
Form1.Data2.Recordset("tip") = Form1.text(10).text
Form1.Data2.Recordset("nom") = Form1.text(5).text
Form1.Data2.Recordset("dir") = Form1.text(6).text
Form1.Data2.Recordset("loc") = Form1.Combo(4).text
Form1.Data2.Recordset("mmar") = Form1.Combo(1).text
Form1.Data2.Recordset("mmod1") = Form1.text(11).text
Form1.Data2.Recordset("mmod2") = Form1.text(15).text
Form1.Data2.Recordset("mmod3") = Form1.text(19).text
Form1.Data2.Recordset("mmod4") = Form1.text(23).text
Form1.Data2.Recordset("mser1") = Form1.text(12).text
Form1.Data2.Recordset("mser2") = Form1.text(16).text
Form1.Data2.Recordset("mser3") = Form1.text(20).text
Form1.Data2.Recordset("mser4") = Form1.text(24).text
Form1.Data2.Recordset("hmar") = Form1.Combo(2).text
Form1.Data2.Recordset("hmod1") = Form1.text(13).text
Form1.Data2.Recordset("hmod2") = Form1.text(17).text
Form1.Data2.Recordset("hmod3") = Form1.text(21).text
Form1.Data2.Recordset("hmod4") = Form1.text(25).text
Form1.Data2.Recordset("hser1") = Form1.text(14).text
Form1.Data2.Recordset("hser2") = Form1.text(18).text
Form1.Data2.Recordset("hser3") = Form1.text(22).text
Form1.Data2.Recordset("hser4") = Form1.text(26).text
Form1.Data2.Recordset("actip") = Form1.text(27).text
Form1.Data2.Recordset("acfab") = Form1.text(28).text
Form1.Data2.Recordset("acmod") = Form1.text(83).text
Form1.Data2.Recordset("acser") = Form1.text(84).text
Form1.Data2.Recordset("atdn") = Form1.text(29).text
Form1.Data2.Recordset("acdn") = Form1.text(30).text
Form1.Data2.Recordset("atdu") = Form1.text(31).text
Form1.Data2.Recordset("acdu") = Form1.text(32).text
If Form1.text(33).text = "" Then
 Form1.Data2.Recordset("ahab") = 30 / 12 / 1899
Else
 Form1.Data2.Recordset("ahab") = Form1.text(33).text
End If
Form1.Data2.Recordset("ahabh") = Form1.text(74).text
Form1.Data2.Recordset("mtdn1") = Form1.text(34).text
Form1.Data2.Recordset("mcdn1") = Form1.text(35).text
Form1.Data2.Recordset("mtdu1") = Form1.text(36).text
Form1.Data2.Recordset("mcdu1") = Form1.text(37).text
If Form1.text(38).text = "" Then
 Form1.Data2.Recordset("mhab1") = 30 / 12 / 1899
Else
 Form1.Data2.Recordset("mhab1") = Form1.text(38)
End If
Form1.Data2.Recordset("mhabh1") = Form1.text(75).text
Form1.Data2.Recordset("mtdn2") = Form1.text(44).text
Form1.Data2.Recordset("mcdn2") = Form1.text(45).text
Form1.Data2.Recordset("mtdu2") = Form1.text(46).text
Form1.Data2.Recordset("mcdu2") = Form1.text(47).text
If Form1.text(48).text = "" Then
 Form1.Data2.Recordset("mhab2") = 30 / 12 / 1899
Else
 Form1.Data2.Recordset("mhab2") = Form1.text(48)
End If
Form1.Data2.Recordset("mhabh2") = Form1.text(76).text
Form1.Data2.Recordset("mtdn3") = Form1.text(54).text
Form1.Data2.Recordset("mcdn3") = Form1.text(55).text
Form1.Data2.Recordset("mtdu3") = Form1.text(56).text
Form1.Data2.Recordset("mcdu3") = Form1.text(57).text
If Form1.text(58).text = "" Then
 Form1.Data2.Recordset("mhab3") = 30 / 12 / 1899
Else
 Form1.Data2.Recordset("mhab3") = Form1.text(58)
End If
Form1.Data2.Recordset("mhabh3") = Form1.text(77).text
Form1.Data2.Recordset("mtdn4") = Form1.text(64).text
Form1.Data2.Recordset("mcdn4") = Form1.text(65).text
Form1.Data2.Recordset("mtdu4") = Form1.text(66).text
Form1.Data2.Recordset("mcdu4") = Form1.text(67).text
If Form1.text(68).text = "" Then
 Form1.Data2.Recordset("mhab4") = 30 / 12 / 1899
Else
  Form1.Data2.Recordset("mhab4") = Form1.text(68)
End If
Form1.Data2.Recordset("mhabh4") = Form1.text(78).text
Form1.Data2.Recordset("htdn1") = Form1.text(39).text
Form1.Data2.Recordset("hcdn1") = Form1.text(40).text
Form1.Data2.Recordset("htdu1") = Form1.text(41).text
Form1.Data2.Recordset("hcdu1") = Form1.text(42).text
Form1.Data2.Recordset("hhab1") = Form1.text(43)
Form1.Data2.Recordset("hhabh1") = Form1.text(79).text
Form1.Data2.Recordset("htdn2") = Form1.text(49).text
Form1.Data2.Recordset("hcdn2") = Form1.text(50).text
Form1.Data2.Recordset("htdu2") = Form1.text(51).text
Form1.Data2.Recordset("hcdu2") = Form1.text(52).text
Form1.Data2.Recordset("hhab2") = Form1.text(53)
Form1.Data2.Recordset("hhabh2") = Form1.text(80).text
Form1.Data2.Recordset("htdn3") = Form1.text(59).text
Form1.Data2.Recordset("hcdn3") = Form1.text(60).text
Form1.Data2.Recordset("htdu3") = Form1.text(61).text
Form1.Data2.Recordset("hcdu3") = Form1.text(62).text
Form1.Data2.Recordset("hhab3") = Form1.text(63)
Form1.Data2.Recordset("hhabh3") = Form1.text(81).text
Form1.Data2.Recordset("htdn4") = Form1.text(69).text
Form1.Data2.Recordset("hcdn4") = Form1.text(70).text
Form1.Data2.Recordset("htdu4") = Form1.text(71).text
Form1.Data2.Recordset("hcdu4") = Form1.text(72).text
Form1.Data2.Recordset("hhab4") = Form1.text(73)
Form1.Data2.Recordset("hhabh4") = Form1.text(82).text
Form1.Data2.Recordset("item") = Form2.text(3).text
If Check(13).Value = 1 Then
 Form1.Data2.Recordset("estinsp") = "X"
Else
 Form1.Data2.Recordset("estinsp") = ""
End If
If Check(14).Value = 1 Then
 Form1.Data2.Recordset("estalt") = "X"
Else
 Form1.Data2.Recordset("estalt") = ""
End If
If Check(15).Value = 1 Then
 Form1.Data2.Recordset("estrec") = "X"
Else
 Form1.Data2.Recordset("estrec") = ""
End If
If Check(16).Value = 1 Then
 Form1.Data2.Recordset("estrep") = "X"
Else
 Form1.Data2.Recordset("estrep") = ""
End If
If Check(17).Value = 1 Then
 Form1.Data2.Recordset("minsp1") = "X"
Else
 Form1.Data2.Recordset("minsp1") = ""
End If
If Check(18).Value = 1 Then
 Form1.Data2.Recordset("malt1") = "X"
Else
 Form1.Data2.Recordset("malt1") = ""
End If
If Check(19).Value = 1 Then
 Form1.Data2.Recordset("mrec1") = "X"
Else
 Form1.Data2.Recordset("mrec1") = ""
End If
If Check(20).Value = 1 Then
 Form1.Data2.Recordset("mrep1") = "X"
Else
 Form1.Data2.Recordset("mrep1") = ""
End If
If Check(25).Value = 1 Then
 Form1.Data2.Recordset("minsp2") = "X"
Else
 Form1.Data2.Recordset("minsp2") = ""
End If
If Check(26).Value = 1 Then
 Form1.Data2.Recordset("malt2") = "X"
Else
 Form1.Data2.Recordset("malt2") = ""
End If
If Check(27).Value = 1 Then
 Form1.Data2.Recordset("mrec2") = "X"
Else
 Form1.Data2.Recordset("mrec2") = ""
End If
If Check(28).Value = 1 Then
 Form1.Data2.Recordset("mrep2") = "X"
Else
 Form1.Data2.Recordset("mrep2") = ""
End If
If Check(33).Value = 1 Then
 Form1.Data2.Recordset("minsp3") = "X"
Else
 Form1.Data2.Recordset("minsp3") = ""
End If
If Check(34).Value = 1 Then
 Form1.Data2.Recordset("malt3") = "X"
Else
 Form1.Data2.Recordset("malt3") = ""
End If
If Check(35).Value = 1 Then
 Form1.Data2.Recordset("mrec3") = "X"
Else
 Form1.Data2.Recordset("mrec3") = ""
End If
If Check(36).Value = 1 Then
 Form1.Data2.Recordset("mrep3") = "X"
Else
 Form1.Data2.Recordset("mrep3") = ""
End If
If Check(41).Value = 1 Then
 Form1.Data2.Recordset("minsp4") = "X"
Else
 Form1.Data2.Recordset("minsp4") = ""
End If
If Check(42).Value = 1 Then
 Form1.Data2.Recordset("malt4") = "X"
Else
 Form1.Data2.Recordset("malt4") = ""
End If
If Check(43).Value = 1 Then
 Form1.Data2.Recordset("mrec4") = "X"
Else
 Form1.Data2.Recordset("mrec4") = ""
End If
If Check(44).Value = 1 Then
 Form1.Data2.Recordset("mrep4") = "X"
Else
 Form1.Data2.Recordset("mrep4") = ""
End If
If Check(21).Value = 1 Then
 Form1.Data2.Recordset("hinsp1") = "X"
Else
 Form1.Data2.Recordset("hinsp1") = ""
End If
If Check(22).Value = 1 Then
 Form1.Data2.Recordset("halt1") = "X"
Else
 Form1.Data2.Recordset("halt1") = ""
End If
If Check(23).Value = 1 Then
 Form1.Data2.Recordset("hrec1") = "X"
Else
 Form1.Data2.Recordset("hrec1") = ""
End If
If Check(24).Value = 1 Then
 Form1.Data2.Recordset("hrep1") = "X"
Else
 Form1.Data2.Recordset("hrep1") = ""
End If
If Check(29).Value = 1 Then
 Form1.Data2.Recordset("hinsp2") = "X"
Else
 Form1.Data2.Recordset("hinsp2") = ""
End If
If Check(30).Value = 1 Then
 Form1.Data2.Recordset("halt2") = "X"
Else
 Form1.Data2.Recordset("halt2") = ""
End If
If Check(31).Value = 1 Then
 Form1.Data2.Recordset("hrec2") = "X"
Else
 Form1.Data2.Recordset("hrec2") = ""
End If
If Check(32).Value = 1 Then
 Form1.Data2.Recordset("hrep2") = "X"
Else
 Form1.Data2.Recordset("hrep2") = ""
End If
If Check(37).Value = 1 Then
 Form1.Data2.Recordset("hinsp3") = "X"
Else
 Form1.Data2.Recordset("hinsp3") = ""
End If
If Check(38).Value = 1 Then
 Form1.Data2.Recordset("halt3") = "X"
Else
 Form1.Data2.Recordset("halt3") = ""
End If
If Check(39).Value = 1 Then
 Form1.Data2.Recordset("hrec3") = "X"
Else
 Form1.Data2.Recordset("hrec3") = ""
End If
If Check(40).Value = 1 Then
 Form1.Data2.Recordset("hrep3") = "X"
Else
 Form1.Data2.Recordset("hrep3") = ""
End If
If Check(45).Value = 1 Then
 Form1.Data2.Recordset("hinsp4") = "X"
Else
 Form1.Data2.Recordset("hinsp4") = ""
End If
If Check(46).Value = 1 Then
 Form1.Data2.Recordset("halt4") = "X"
Else
 Form1.Data2.Recordset("halt4") = ""
End If
If Check(47).Value = 1 Then
 Form1.Data2.Recordset("hrec4") = "X"
Else
 Form1.Data2.Recordset("hrec4") = ""
End If
If Check(48).Value = 1 Then
 Form1.Data2.Recordset("hrep4") = "X"
Else
 Form1.Data2.Recordset("hrep4") = ""
End If
If Check(49).Value = 1 Then
 Form1.Data2.Recordset("acinsp") = "X"
Else
 Form1.Data2.Recordset("acinsp") = ""
End If
If Check(50).Value = 1 Then
 Form1.Data2.Recordset("acalt") = "X"
Else
 Form1.Data2.Recordset("acalt") = ""
End If
If Check(51).Value = 1 Then
 Form1.Data2.Recordset("acrec") = "X"
Else
 Form1.Data2.Recordset("acrec") = ""
End If
If Check(52).Value = 1 Then
 Form1.Data2.Recordset("acrep") = "X"
Else
 Form1.Data2.Recordset("acrep") = ""
End If
If Form2.Check(3).Value = 1 Then
 Form1.Data2.Recordset("talluru") = "X"
Else
 Form1.Data2.Recordset("talluru") = ""
End If
If Form2.Check(4).Value = 1 Then
 Form1.Data2.Recordset("tallhomo") = "X"
Else
 Form1.Data2.Recordset("tallhomo") = ""
End If
If Form2.Check(5).Value = 1 Then
 Form1.Data2.Recordset("fab") = "X"
Else
 Form1.Data2.Recordset("fab") = ""
End If
If Form2.Check(6).Value = 1 Then
 Form1.Data2.Recordset("per") = "X"
Else
 Form1.Data2.Recordset("per") = ""
End If
If Form2.Check(1).Value = 1 Then
 Form1.Data2.Recordset("apr") = "X"
Else
  Form1.Data2.Recordset("apr") = ""
End If
If Form2.Check(2).Value = 1 Then
 Form1.Data2.Recordset("rech") = "X"
Else
 Form1.Data2.Recordset("rech") = ""
End If
If Form2.Check(7).Value = 1 Then
 Form1.Data2.Recordset("porinsp") = "X"
Else
 Form1.Data2.Recordset("porinsp") = ""
End If
If Form2.Check(8).Value = 1 Then
 Form1.Data2.Recordset("pordel") = "X"
Else
 Form1.Data2.Recordset("pordel") = ""
End If
If Form2.Check(9).Value = 1 Then
 Form1.Data2.Recordset("porfab") = "X"
Else
 Form1.Data2.Recordset("porfab") = ""
End If
If Form2.Check(10).Value = 1 Then
 Form1.Data2.Recordset("portallrep") = "X"
Else
 Form1.Data2.Recordset("portallrep") = ""
End If
If Form2.Check(11).Value = 1 Then
 Form1.Data2.Recordset("portallext") = "X"
Else
 Form1.Data2.Recordset("portallext") = ""
End If
If Form2.Check(12).Value = 1 Then
 Form1.Data2.Recordset("porper") = "X"
Else
 Form1.Data2.Recordset("porper") = ""
End If
Form1.Data2.Recordset("canthoj") = text(2).text
relleno
Form1.Data2.Recordset("desctrab") = rell
Data2.Recordset.Update
For X = 43 To 63 Step 10
 If text(Index).Index = X And KeyAscii = 13 Then
  text(X).text = Format(text(X).text, "short date")
 End If
Next X

End Sub
Private Sub borrado()

Dim X As Single
For X = 0 To 3
 Combo(X) = ""
Next X
For X = 5 To 7
 text(X) = ""
Next X
For X = 11 To 84
 text(X) = ""
Next X
 text(9) = ""
For X = 14 To 17
 Check(X).Value = 0
Next X
For X = 18 To 21
 Check(X).Value = 0
Next X
For X = 22 To 52
 Check(X).Value = 0
Next X
For X = 4 To 9
 Form2.Check(X).Value = 0
Next X
Combo(4).text = "Montevideo"
Check(13).Value = 1
Form2.Check(3).Value = 1
Form2.Check(1).Value = 1
Form2.Check(10).Value = 1
Form2.Check(11).Value = 0
Form2.Check(12).Value = 0
Form2.Check(2).Value = 0
Form2.text(3).text = "1 y 3"
Form2.text(4).text = ""
text(1).text = "Inspección de 100 horas según normas y boletines del fabricante." _
& vbCrLf & "Orden de trabajo Nº"
text(0).text = Date + 1
text(2).text = "0"

End Sub

Private Sub carga()

On Error Resume Next
Form1.Combo(3).text = Form1.Data3.Recordset("amar")
Form1.text(7).text = Form1.Data3.Recordset("amod")
Form1.text(8).text = Form1.Data3.Recordset("catuso")
Form1.text(9).text = Form1.Data3.Recordset("aser")
Form1.text(10).text = Form1.Data3.Recordset("tip")
Form1.text(5).text = Form1.Data3.Recordset("nom")
Form1.text(6).text = Form1.Data3.Recordset("dir")
Form1.Combo(4).text = Form1.Data3.Recordset("loc")
Form1.Combo(1).text = Form1.Data3.Recordset("mmar")
Form1.text(11).text = Form1.Data3.Recordset("mmod1")
Form1.text(15).text = Form1.Data3.Recordset("mmod2")
Form1.text(19).text = Form1.Data3.Recordset("mmod3")
Form1.text(23).text = Form1.Data3.Recordset("mmod4")
Form1.text(12).text = Form1.Data3.Recordset("mser1")
Form1.text(16).text = Form1.Data3.Recordset("mser2")
Form1.text(20).text = Form1.Data3.Recordset("mser3")
Form1.text(24).text = Form1.Data3.Recordset("mser4")
Form1.Combo(2).text = Form1.Data3.Recordset("hmar")
Form1.text(13).text = Form1.Data3.Recordset("hmod1")
Form1.text(17).text = Form1.Data3.Recordset("hmod2")
Form1.text(21).text = Form1.Data3.Recordset("hmod3")
Form1.text(25).text = Form1.Data3.Recordset("hmod4")
Form1.text(14).text = Form1.Data3.Recordset("hser1")
Form1.text(18).text = Form1.Data3.Recordset("hser2")
Form1.text(22).text = Form1.Data3.Recordset("hser3")
Form1.text(26).text = Form1.Data3.Recordset("hser4")
Form1.text(27).text = Form1.Data3.Recordset("actip")
Form1.text(28).text = Form1.Data3.Recordset("acfab")
Form1.text(83).text = Form1.Data3.Recordset("acmod")
Form1.text(84).text = Form1.Data3.Recordset("acser")

End Sub



Private Sub Combo_Click(Index As Integer)

If Combo(Index).Index = 0 Then
 Dim X As Single
 For X = 1 To 3
  Combo(X) = ""
 Next X
 For X = 5 To 7
  text(X) = ""
 Next X
 For X = 11 To 84
  text(X) = ""
 Next X
  text(9) = ""
 For X = 14 To 17
  Check(X).Value = 0
 Next X
 For X = 18 To 21
  Check(X).Value = 0
 Next X
 For X = 22 To 52
  Check(X).Value = 0
 Next X
 For X = 4 To 9
  Form2.Check(X).Value = 0
 Next X
 Combo(4).text = "Montevideo"
 Check(13).Value = 1
 Form2.Check(3).Value = 1
 Form2.Check(1).Value = 1
 Form2.Check(10).Value = 1
 Form2.Check(11).Value = 0
 Form2.Check(12).Value = 0
 Form2.Check(2).Value = 0
 Form2.text(3).text = "1 y 3"
 Form2.text(4).text = ""
 text(1).text = "Inspección de 100 horas según normas y boletines del fabricante." _
 & vbCrLf & "Orden de trabajo Nº "
 text(0).text = Date + 1
End If
If Combo(Index).Index = 0 Then Command1_Click

End Sub

Private Sub Combo_KeyPress(Index As Integer, KeyAscii As Integer)

If KeyAscii = 13 Then
 If Combo(Index).Index = 0 Then Command1_Click
 Combo(0).text = UCase(Combo(0).text)
 If Combo(0).text <> "" Then
  If (text(5) = "" Or text(6) = "") Then
   text(5).SetFocus
  Else
   text(29).SetFocus
  End If
 End If
End If
If KeyAscii = 13 Then
 If Combo(Index).Index = 4 Then Combo(3).SetFocus
 If Combo(Index).Index = 3 Then text(7).SetFocus
 If Combo(Index).Index = 1 Then text(11).SetFocus
 If Combo(Index).Index = 2 Then text(13).SetFocus
End If
If KeyAscii = 27 Then
 If Combo(Index).Index = 1 Then text(10).SetFocus
 If Combo(Index).Index = 2 Then text(12).SetFocus
 If Combo(Index).Index = 4 Then text(6).SetFocus
 If Combo(Index).Index = 3 Then Combo(4).SetFocus
End If

End Sub

Private Sub Combo_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)

If Combo(Index).Index = 0 Then
 Dim X As Single
 For X = 1 To 3
  Combo(X) = ""
 Next X
 For X = 5 To 7
  text(X) = ""
 Next X
 For X = 11 To 84
  text(X) = ""
 Next X
  text(9) = ""
 For X = 14 To 17
  Check(X).Value = 0
 Next X
 For X = 18 To 21
  Check(X).Value = 0
 Next X
 For X = 22 To 52
  Check(X).Value = 0
 Next X
 For X = 4 To 9
  Form2.Check(X).Value = 0
 Next X
 Combo(4).text = "Montevideo"
 Check(13).Value = 1
 Form2.Check(3).Value = 1
 Form2.Check(1).Value = 1
 Form2.Check(10).Value = 1
 Form2.Check(11).Value = 0
 Form2.Check(12).Value = 0
 Form2.Check(2).Value = 0
 Form2.text(3).text = "1 y 3"
 Form2.text(4).text = ""
 text(1).text = "Inspección de 100 horas según normas y boletines del fabricante." _
 & vbCrLf & "Orden de trabajo Nº "
 text(0).text = Date + 1
 text(2).text = "0"
 Data3.Recordset.Index = "matricula"
 Data3.Recordset.Seek "=", Combo(0).text
End If

End Sub

Private Sub Command1_Click()

If Combo(0).text = "" Then
 y = MsgBox("No hay registro activo", , "Guben S.A. Formulario D.G.A.C. 337")
Else
 Data3.Recordset.Index = "matricula"
 Data3.Recordset.Seek "=", Combo(0).text
 Combo(0).text = UCase(Combo(0).text)
 If Data3.Recordset.NoMatch Then
  If MsgBox("Ese registro no existe. Desea agregarlo?", vbYesNo, "Guben S.A. Formulario D.G.A.C. 337") = vbYes Then
   Data3.Recordset.AddNew
   Data3.Recordset("mat") = Combo(0).text
   Data3.Recordset.Update
   Data3.Recordset.Index = "matricula"
   Data3.Recordset.Seek "=", Combo(0).text
   Combo(0).AddItem (UCase(Combo(0).text))
  Else
   Combo(0).text = ""
  End If
 Else
  carga
 End If
 If text(11).text <> "" Then
  Check(17).Value = 1
  Check(21).Value = 1
 End If
 If text(15).text <> "" Then
  Check(25).Value = 1
  Check(29).Value = 1
 End If
 If text(19).text <> "" Then
  Check(33).Value = 1
  Check(37).Value = 1
 End If
 If text(23).text <> "" Then
  Check(41).Value = 1
  Check(45).Value = 1
 End If
 If text(11).text = "" Then
  Check(17).Value = 0
  Check(21).Value = 0
 End If
 If text(15).text = "" Then
  Check(25).Value = 0
  Check(29).Value = 0
 End If
 If text(19).text = "" Then
  Check(33).Value = 0
  Check(37).Value = 0
 End If
 If text(23).text = "" Then
  Check(41).Value = 0
  Check(45).Value = 0
 End If
 If (text(5) = "" Or text(6) = "") Then
  text(5).SetFocus
 Else
  If Option1(0).Value = False Then
   text(29).SetFocus
  Else
   text(30).SetFocus
  End If
 End If
End If
End Sub

Private Sub Command10_Click()

End

End Sub

Private Sub Command11_Click()

Form2.Show

End Sub

Private Sub Command12_Click()

Form3.Show
borrado
Form3.Data2.Refresh
Form3.text(0).SetFocus

End Sub

Private Sub Command2_Click()

borrado

End Sub

Private Sub Command3_Click()

If Combo(0).text = "" Then
 y = MsgBox("Faltan datos necesarios", , "Guben S.A. Formulario D.G.A.C. 337")
Else
 Select Case MsgBox("Para guardar el registro 337 precione Si" _
  & vbCrLf & "Para guardar el registro de aeronave precione No" _
  & vbCrLf & "Para no guardar registros precione Cancel", vbYesNoCancel, "Guben S.A. Formulario D.G.A.C. 337")
 Case vbYes
  Form1.Data1.Recordset.Index = "matricula"
  Form1.Data1.Recordset.Seek "=", Combo(0).text, text(0).text
  If Form1.Data1.Recordset.NoMatch Then
   Data1.Recordset.AddNew
   guardardata
   Data1.Recordset.Update
   y = MsgBox("Registro 337 guardado con exito", , "Guben S.A. Formulario D.G.A.C. 337")
  Else
   Select Case MsgBox("Ya existe un registro 337 con esa matricula y fecha" _
   & vbCrLf & "Desea Remplasarlo?", vbYesNo, "Guben S.A. Formulario D.G.A.C. 337")
   Case vbYes
   Data1.Recordset.Edit
   guardardata
   Data1.Recordset.Update
   y = MsgBox("Registro 337 guardado con exito", , "Guben S.A. Formulario D.G.A.C. 337")
   Case vbNo
   End Select
  End If
 Case vbNo
  guardar
  y = MsgBox("Registro de aeronave guardado con exito", , "Guben S.A. Formulario D.G.A.C. 337")
 Case vbCancel
 End Select
End If


End Sub

Private Sub Command4_Click()

If Combo(0).text = "" Or text(0).text = "" Then
 y = MsgBox("No hay registro activo", , "Guben S.A. Formulario D.G.A.C. 337")
Else
 Select Case MsgBox("Para borrar el registro 337 precione Si" _
  & vbCrLf & "Para borrar el registro de aeronave precione No" _
  & vbCrLf & "Para no borrar ningún regitro precione Cancelar", vbYesNoCancel, "Guben S.A. Formulario D.G.A.C. 337")
 Case vbNo
  Form1.Data3.Recordset.Index = "matricula"
  Form1.Data3.Recordset.Seek "=", Combo(0).text
  Data3.Recordset.Delete
  Data3.Recordset.MovePrevious
  y = MsgBox("Registro borrado con exito", , "Guben S.A. Formulario D.G.A.C. 337")
  borrado
  Combo(0).Clear
  Form1.Data3.Recordset.MoveFirst
  While Not Form1.Data3.Recordset.EOF
   Form1.Combo(0).AddItem (Form1.Data3.Recordset("mat"))
   Form1.Data3.Recordset.MoveNext
  Wend
 Case vbYes
  Form1.Data1.Recordset.Index = "matricula"
  Form1.Data1.Recordset.Seek "=", Combo(0).text, text(0).text
  If Form1.Data1.Recordset.NoMatch Then
  y = MsgBox("No hay registro 337 activo", , "Guben S.A. Formulario D.G.A.C. 337")
  Else
  Data1.Recordset.Delete
  Data1.Recordset.MovePrevious
  y = MsgBox("Registro borrado con exito", , "Guben S.A. Formulario D.G.A.C. 337")
  borrado
  End If
 Case vbCancel
 End Select
End If

End Sub

Private Sub Command5_Click()

impr

End Sub

Private Sub Command6_Click()

If Option1(1).Value = True Then
 text(34).Visible = True
 text(36).Visible = True
 text(39).Visible = True
 text(41).Visible = True
Else
 text(35).Visible = True
 text(37).Visible = True
 text(40).Visible = True
 text(42).Visible = True
End If
text(75).Visible = True
text(79).Visible = True
text(11).Visible = True
text(12).Visible = True
text(13).Visible = True
text(14).Visible = True
text(38).Visible = True
text(43).Visible = True
Check(17).Visible = True
Check(18).Visible = True
Check(19).Visible = True
Check(20).Visible = True
Check(21).Visible = True
Check(22).Visible = True
Check(23).Visible = True
Check(24).Visible = True
Label3(11).Caption = "Planta de poder" + " " + "1"
Label3(13).Caption = "Helice" + " " + "1"
Label3(27).Caption = "Motor" + " " + "1"
Label3(26).Caption = "Helice o accesorios" + " " + "1"
If Option1(1).Value = True Then
 text(35).Visible = False
 text(37).Visible = False
 text(40).Visible = False
 text(42).Visible = False
Else
 text(34).Visible = False
 text(36).Visible = False
 text(39).Visible = False
 text(41).Visible = False
End If
text(78).Visible = False
text(82).Visible = False
text(77).Visible = False
text(81).Visible = False
text(76).Visible = False
text(80).Visible = False
text(15).Visible = False
text(16).Visible = False
text(17).Visible = False
text(18).Visible = False
text(44).Visible = False
text(45).Visible = False
text(46).Visible = False
text(47).Visible = False
text(48).Visible = False
text(49).Visible = False
text(50).Visible = False
text(51).Visible = False
text(52).Visible = False
text(53).Visible = False
Check(25).Visible = False
Check(26).Visible = False
Check(27).Visible = False
Check(28).Visible = False
Check(29).Visible = False
Check(30).Visible = False
Check(31).Visible = False
Check(32).Visible = False
text(19).Visible = False
text(20).Visible = False
text(21).Visible = False
text(22).Visible = False
text(54).Visible = False
text(55).Visible = False
text(56).Visible = False
text(57).Visible = False
text(58).Visible = False
text(59).Visible = False
text(60).Visible = False
text(61).Visible = False
text(62).Visible = False
text(63).Visible = False
Check(33).Visible = False
Check(34).Visible = False
Check(35).Visible = False
Check(36).Visible = False
Check(37).Visible = False
Check(38).Visible = False
Check(39).Visible = False
Check(40).Visible = False
text(23).Visible = False
text(24).Visible = False
text(25).Visible = False
text(26).Visible = False
text(64).Visible = False
text(65).Visible = False
text(66).Visible = False
text(67).Visible = False
text(68).Visible = False
text(69).Visible = False
text(70).Visible = False
text(71).Visible = False
text(72).Visible = False
text(73).Visible = False
Check(41).Visible = False
Check(42).Visible = False
Check(43).Visible = False
Check(44).Visible = False
Check(45).Visible = False
Check(46).Visible = False
Check(47).Visible = False
Check(48).Visible = False
If Combo(1).text = "" Then
 Combo(1).SetFocus
Else
 If Option1(1).Value = True Then
  text(34).SetFocus
 Else
  text(35).SetFocus
 End If
End If

End Sub

Private Sub Command7_Click()

If Option1(1).Value = True Then
 text(44).Visible = True
 text(46).Visible = True
 text(49).Visible = True
 text(51).Visible = True
Else
 text(45).Visible = True
 text(47).Visible = True
 text(50).Visible = True
 text(52).Visible = True
End If
text(76).Visible = True
text(80).Visible = True
text(15).Visible = True
text(16).Visible = True
text(17).Visible = True
text(18).Visible = True
text(48).Visible = True
text(53).Visible = True
Check(25).Visible = True
Check(26).Visible = True
Check(27).Visible = True
Check(28).Visible = True
Check(29).Visible = True
Check(30).Visible = True
Check(31).Visible = True
Check(32).Visible = True
Label3(11).Caption = "Planta de poder" + " " + "2"
Label3(13).Caption = "Helice" + " " + "2"
Label3(27).Caption = "Motor" + " " + "2"
Label3(26).Caption = "Helice o accesorios" + " " + "2"
If Option1(1).Value = True Then
 text(45).Visible = False
 text(47).Visible = False
 text(50).Visible = False
 text(52).Visible = False
Else
 text(44).Visible = False
 text(46).Visible = False
 text(49).Visible = False
 text(51).Visible = False
End If
text(78).Visible = False
text(82).Visible = False
text(77).Visible = False
text(81).Visible = False
text(75).Visible = False
text(79).Visible = False
text(11).Visible = False
text(12).Visible = False
text(13).Visible = False
text(14).Visible = False
text(34).Visible = False
text(35).Visible = False
text(36).Visible = False
text(37).Visible = False
text(38).Visible = False
text(39).Visible = False
text(40).Visible = False
text(41).Visible = False
text(42).Visible = False
text(43).Visible = False
Check(17).Visible = False
Check(18).Visible = False
Check(19).Visible = False
Check(20).Visible = False
Check(21).Visible = False
Check(22).Visible = False
Check(23).Visible = False
Check(24).Visible = False
text(19).Visible = False
text(20).Visible = False
text(21).Visible = False
text(22).Visible = False
text(54).Visible = False
text(55).Visible = False
text(56).Visible = False
text(57).Visible = False
text(58).Visible = False
text(59).Visible = False
text(60).Visible = False
text(61).Visible = False
text(62).Visible = False
text(63).Visible = False
Check(33).Visible = False
Check(34).Visible = False
Check(35).Visible = False
Check(36).Visible = False
Check(37).Visible = False
Check(38).Visible = False
Check(39).Visible = False
Check(40).Visible = False
text(23).Visible = False
text(24).Visible = False
text(25).Visible = False
text(26).Visible = False
text(64).Visible = False
text(65).Visible = False
text(66).Visible = False
text(67).Visible = False
text(68).Visible = False
text(69).Visible = False
text(70).Visible = False
text(71).Visible = False
text(72).Visible = False
text(73).Visible = False
Check(41).Visible = False
Check(42).Visible = False
Check(43).Visible = False
Check(44).Visible = False
Check(45).Visible = False
Check(46).Visible = False
Check(47).Visible = False
Check(48).Visible = False
If text(15).text = "" Then
 text(15).SetFocus
Else
 text(44).SetFocus
End If

End Sub

Private Sub Command8_Click()

If Option1(1).Value = True Then
 text(54).Visible = True
 text(56).Visible = True
 text(59).Visible = True
 text(61).Visible = True
Else
 text(55).Visible = True
 text(57).Visible = True
 text(60).Visible = True
 text(62).Visible = True
End If
text(77).Visible = True
text(81).Visible = True
text(19).Visible = True
text(20).Visible = True
text(21).Visible = True
text(22).Visible = True
text(58).Visible = True
text(63).Visible = True
Check(33).Visible = True
Check(34).Visible = True
Check(35).Visible = True
Check(36).Visible = True
Check(37).Visible = True
Check(38).Visible = True
Check(39).Visible = True
Check(40).Visible = True
Label3(11).Caption = "Planta de poder" + " " + "3"
Label3(13).Caption = "Helice" + " " + "3"
Label3(27).Caption = "Motor" + " " + "3"
Label3(26).Caption = "Helice o accesorios" + " " + "3"
If Option1(1).Value = True Then
 text(55).Visible = False
 text(57).Visible = False
 text(60).Visible = False
 text(62).Visible = False
Else
 text(54).Visible = False
 text(56).Visible = False
 text(59).Visible = False
 text(61).Visible = False
End If
text(78).Visible = False
text(82).Visible = False
text(75).Visible = False
text(79).Visible = False
text(76).Visible = False
text(80).Visible = False
text(11).Visible = False
text(12).Visible = False
text(13).Visible = False
text(14).Visible = False
text(34).Visible = False
text(35).Visible = False
text(36).Visible = False
text(37).Visible = False
text(38).Visible = False
text(39).Visible = False
text(40).Visible = False
text(41).Visible = False
text(42).Visible = False
text(43).Visible = False
Check(17).Visible = False
Check(18).Visible = False
Check(19).Visible = False
Check(20).Visible = False
Check(21).Visible = False
Check(22).Visible = False
Check(23).Visible = False
Check(24).Visible = False
text(15).Visible = False
text(16).Visible = False
text(17).Visible = False
text(18).Visible = False
text(44).Visible = False
text(45).Visible = False
text(46).Visible = False
text(47).Visible = False
text(48).Visible = False
text(49).Visible = False
text(50).Visible = False
text(51).Visible = False
text(52).Visible = False
text(53).Visible = False
Check(25).Visible = False
Check(26).Visible = False
Check(27).Visible = False
Check(28).Visible = False
Check(29).Visible = False
Check(30).Visible = False
Check(31).Visible = False
Check(32).Visible = False
text(23).Visible = False
text(24).Visible = False
text(25).Visible = False
text(26).Visible = False
text(64).Visible = False
text(65).Visible = False
text(66).Visible = False
text(67).Visible = False
text(68).Visible = False
text(69).Visible = False
text(70).Visible = False
text(71).Visible = False
text(72).Visible = False
text(73).Visible = False
Check(41).Visible = False
Check(42).Visible = False
Check(43).Visible = False
Check(44).Visible = False
Check(45).Visible = False
Check(46).Visible = False
Check(47).Visible = False
Check(48).Visible = False
If text(19).text = "" Then
 text(19).SetFocus
Else
 text(54).SetFocus
End If

End Sub

Private Sub Command9_Click()

If Option1(1).Value = True Then
 text(64).Visible = True
 text(66).Visible = True
 text(69).Visible = True
 text(71).Visible = True
Else
 text(65).Visible = True
 text(67).Visible = True
 text(70).Visible = True
 text(72).Visible = True
End If
text(78).Visible = True
text(82).Visible = True
text(23).Visible = True
text(24).Visible = True
text(25).Visible = True
text(26).Visible = True
text(68).Visible = True
text(73).Visible = True
Check(41).Visible = True
Check(42).Visible = True
Check(43).Visible = True
Check(44).Visible = True
Check(45).Visible = True
Check(46).Visible = True
Check(47).Visible = True
Check(48).Visible = True
Label3(11).Caption = "Planta de poder" + " " + "4"
Label3(13).Caption = "Helice" + " " + "4"
Label3(27).Caption = "Motor" + " " + "4"
Label3(26).Caption = "Helice o accesorios" + " " + "4"
If Option1(1).Value = True Then
 text(65).Visible = False
 text(67).Visible = False
 text(70).Visible = False
 text(72).Visible = False
Else
 text(64).Visible = False
 text(66).Visible = False
 text(69).Visible = False
 text(71).Visible = False
End If
text(77).Visible = False
text(81).Visible = False
text(75).Visible = False
text(79).Visible = False
text(76).Visible = False
text(80).Visible = False
text(11).Visible = False
text(12).Visible = False
text(13).Visible = False
text(14).Visible = False
text(34).Visible = False
text(35).Visible = False
text(36).Visible = False
text(37).Visible = False
text(38).Visible = False
text(39).Visible = False
text(40).Visible = False
text(41).Visible = False
text(42).Visible = False
text(43).Visible = False
Check(17).Visible = False
Check(18).Visible = False
Check(19).Visible = False
Check(20).Visible = False
Check(21).Visible = False
Check(22).Visible = False
Check(23).Visible = False
Check(24).Visible = False
text(15).Visible = False
text(16).Visible = False
text(17).Visible = False
text(18).Visible = False
text(44).Visible = False
text(45).Visible = False
text(46).Visible = False
text(47).Visible = False
text(48).Visible = False
text(49).Visible = False
text(50).Visible = False
text(51).Visible = False
text(52).Visible = False
text(53).Visible = False
Check(25).Visible = False
Check(26).Visible = False
Check(27).Visible = False
Check(28).Visible = False
Check(29).Visible = False
Check(30).Visible = False
Check(31).Visible = False
Check(32).Visible = False
text(19).Visible = False
text(20).Visible = False
text(21).Visible = False
text(22).Visible = False
text(54).Visible = False
text(55).Visible = False
text(56).Visible = False
text(57).Visible = False
text(58).Visible = False
text(59).Visible = False
text(60).Visible = False
text(61).Visible = False
text(62).Visible = False
text(63).Visible = False
Check(33).Visible = False
Check(34).Visible = False
Check(35).Visible = False
Check(36).Visible = False
Check(37).Visible = False
Check(38).Visible = False
Check(39).Visible = False
Check(40).Visible = False
If text(23).text = "" Then
 text(23).SetFocus
Else
 text(64).SetFocus
End If

End Sub

Private Sub Form_Initialize()

On Error Resume Next
Form1.Data3.Recordset.MoveFirst
While Not Form1.Data3.Recordset.EOF
 Form1.Combo(0).AddItem (Form1.Data3.Recordset("mat"))
 Form1.Data3.Recordset.MoveNext
Wend

End Sub


Private Sub Form_Load()

text(0) = Date + 1
Combo(3).AddItem ("Cessna")
Combo(3).AddItem ("Beechcraft")
Combo(3).AddItem ("Piper")
Combo(3).AddItem ("Gruman")
Combo(3).AddItem ("Mooney")
Combo(1).AddItem ("Teledyne Continental")
Combo(1).AddItem ("Lycoming")
Combo(1).AddItem ("Pratt & Whitney")
Combo(2).AddItem ("Hartzell")
Combo(2).AddItem ("Mc Cauley")
Combo(2).AddItem ("Sensenich")
Combo(4).AddItem ("Montevideo")
Combo(4).AddItem ("Artigas")
Combo(4).AddItem ("Salto")
Combo(4).AddItem ("Paysandu")
Combo(4).AddItem ("Rivera")
Combo(4).AddItem ("Rio Negro")
Combo(4).AddItem ("Soriano")
Combo(4).AddItem ("Colonia")
Combo(4).AddItem ("San José")
Combo(4).AddItem ("Florida")
Combo(4).AddItem ("Flores")
Combo(4).AddItem ("Tacuarembo")
Combo(4).AddItem ("Rocha")
Combo(4).AddItem ("Treinta y Tres")
Combo(4).AddItem ("Canelones")
Combo(4).AddItem ("Durazno")
Combo(4).AddItem ("Maldonado")
Combo(4).AddItem ("Minas")
Combo(4).AddItem ("Cerro Largo")
text(75).Visible = True
text(79).Visible = True
text(76).Visible = False
text(80).Visible = False
text(77).Visible = False
text(81).Visible = False
text(78).Visible = False
text(82).Visible = False
label(30).Visible = True
label(28).Visible = True
label(40).Visible = True
label(42).Visible = True
label(35).Visible = True
label(37).Visible = True
For X = 29 To 69 Step 5
 text(X).Visible = True
Next X
For X = 31 To 71 Step 5
 text(X).Visible = True
Next X
If Option1(1).Value = True Then
 text(34).Visible = True
 text(36).Visible = True
 text(39).Visible = True
 text(41).Visible = True
Else
 text(35).Visible = True
 text(37).Visible = True
 text(40).Visible = True
 text(42).Visible = True
End If
text(75).Visible = True
text(79).Visible = True
text(11).Visible = True
text(12).Visible = True
text(13).Visible = True
text(14).Visible = True
text(38).Visible = True
text(43).Visible = True
Check(17).Visible = True
Check(18).Visible = True
Check(19).Visible = True
Check(20).Visible = True
Check(21).Visible = True
Check(22).Visible = True
Check(23).Visible = True
Check(24).Visible = True
Label3(11).Caption = "Planta de poder" + " " + "1"
Label3(13).Caption = "Helice" + " " + "1"
Label3(27).Caption = "Motor" + " " + "1"
Label3(26).Caption = "Helice o accesorios" + " " + "1"
If Option1(1).Value = True Then
text(35).Visible = False
text(37).Visible = False
text(40).Visible = False
text(42).Visible = False
Else
text(34).Visible = False
text(36).Visible = False
text(39).Visible = False
text(41).Visible = False
End If
text(78).Visible = False
text(82).Visible = False
text(77).Visible = False
text(81).Visible = False
text(76).Visible = False
text(80).Visible = False
text(15).Visible = False
text(16).Visible = False
text(17).Visible = False
text(18).Visible = False
text(44).Visible = False
text(45).Visible = False
text(46).Visible = False
text(47).Visible = False
text(48).Visible = False
text(49).Visible = False
text(50).Visible = False
text(51).Visible = False
text(52).Visible = False
text(53).Visible = False
Check(25).Visible = False
Check(26).Visible = False
Check(27).Visible = False
Check(28).Visible = False
Check(29).Visible = False
Check(30).Visible = False
Check(31).Visible = False
Check(32).Visible = False
text(19).Visible = False
text(20).Visible = False
text(21).Visible = False
text(22).Visible = False
text(54).Visible = False
text(55).Visible = False
text(56).Visible = False
text(57).Visible = False
text(58).Visible = False
text(59).Visible = False
text(60).Visible = False
text(61).Visible = False
text(62).Visible = False
text(63).Visible = False
Check(33).Visible = False
Check(34).Visible = False
Check(35).Visible = False
Check(36).Visible = False
Check(37).Visible = False
Check(38).Visible = False
Check(39).Visible = False
Check(40).Visible = False
text(23).Visible = False
text(24).Visible = False
text(25).Visible = False
text(26).Visible = False
text(64).Visible = False
text(65).Visible = False
text(66).Visible = False
text(67).Visible = False
text(68).Visible = False
text(69).Visible = False
text(70).Visible = False
text(71).Visible = False
text(72).Visible = False
text(73).Visible = False
Check(41).Visible = False
Check(42).Visible = False
Check(43).Visible = False
Check(44).Visible = False
Check(45).Visible = False
Check(46).Visible = False
Check(47).Visible = False
Check(48).Visible = False
label(29).Visible = False
label(41).Visible = False
label(36).Visible = False
label(33).Visible = False
label(38).Visible = False
label(31).Visible = False
For X = 30 To 65 Step 5
 text(X).Visible = False
Next X
For X = 32 To 72 Step 5
 text(X).Visible = False
Next X
text(1).text = "Inspección de 100 horas según normas y boletines del fabricante." _
& vbCrLf & "Orden de trabajo Nº "

End Sub

Private Sub Option1_Click(Index As Integer)

Select Case Option1(1).Value
Case True
 label(30).Visible = True
 label(28).Visible = True
 label(40).Visible = True
 label(42).Visible = True
 label(35).Visible = True
 label(37).Visible = True
 For X = 29 To 69 Step 5
  text(X).Visible = True
 Next X
 For X = 31 To 71 Step 5
  text(X).Visible = True
 Next X
 Command6_Click
 label(29).Visible = False
 label(41).Visible = False
 label(36).Visible = False
 label(33).Visible = False
 label(38).Visible = False
 label(31).Visible = False
 text(37).Visible = False
 For X = 30 To 65 Step 5
  text(X).Visible = False
 Next X
 For X = 32 To 72 Step 5
  text(X).Visible = False
 Next X
Case False
 label(29).Visible = True
 label(41).Visible = True
 label(36).Visible = True
 label(33).Visible = True
 label(38).Visible = True
 label(31).Visible = True
 For X = 30 To 65 Step 5
  text(X).Visible = True
 Next X
 For X = 32 To 72 Step 5
  text(X).Visible = True
 Next X
 Command6_Click
 label(30).Visible = False
 label(28).Visible = False
 label(40).Visible = False
 label(42).Visible = False
 label(35).Visible = False
 label(37).Visible = False
 For X = 29 To 69 Step 5
  text(X).Visible = False
 Next X
 For X = 31 To 71 Step 5
  text(X).Visible = False
 Next X
End Select


End Sub

Private Sub text_Click(Index As Integer)

text(7).text = UCase(text(7))
text(9).text = UCase(text(9))
For X = 11 To 26
 text(X).text = UCase(text(X))
Next X
For X = 83 To 84
 text(X).text = UCase(text(X))
Next X
For X = 43 To 63 Step 10
 text(X).text = Format(text(X).text, "short date")
Next X


End Sub

Private Sub text_KeyPress(Index As Integer, KeyAscii As Integer)

Dim X As Single
If text(Index).Index = 5 And KeyAscii = 13 Then text(6).SetFocus
If text(Index).Index = 6 And KeyAscii = 13 Then Combo(4).SetFocus
If text(Index).Index = 7 And KeyAscii = 13 Then text(8).SetFocus
If text(Index).Index = 8 And KeyAscii = 13 Then text(9).SetFocus
If text(Index).Index = 9 And KeyAscii = 13 Then text(10).SetFocus
If text(Index).Index = 10 And KeyAscii = 13 Then Combo(1).SetFocus
If text(Index).Index = 11 And KeyAscii = 13 Then text(12).SetFocus
If text(Index).Index = 12 And KeyAscii = 13 Then Combo(2).SetFocus
If text(Index).Index = 13 And KeyAscii = 13 Then text(14).SetFocus
If text(Index).Index = 14 And KeyAscii = 13 Then text(27).SetFocus
If text(Index).Index = 27 And KeyAscii = 13 Then text(28).SetFocus
If text(Index).Index = 28 And KeyAscii = 13 Then text(83).SetFocus
If text(Index).Index = 83 And KeyAscii = 13 Then text(84).SetFocus
If Label3(11) = "Planta de poder 1" Then
If Option1(1).Value = True Then
  If text(Index).Index = 84 And KeyAscii = 13 Then text(29).SetFocus
  If text(Index).Index = 29 And KeyAscii = 13 Then text(31).SetFocus
  If text(Index).Index = 31 And KeyAscii = 13 Then text(74).SetFocus
  If text(Index).Index = 74 And KeyAscii = 13 Then text(33).SetFocus
  If text(Index).Index = 33 And KeyAscii = 13 Then text(34).SetFocus
  If text(Index).Index = 34 And KeyAscii = 13 Then text(36).SetFocus
  If text(Index).Index = 36 And KeyAscii = 13 Then text(75).SetFocus
  If text(Index).Index = 75 And KeyAscii = 13 Then text(38).SetFocus
  If text(Index).Index = 38 And KeyAscii = 13 Then text(39).SetFocus
  If text(Index).Index = 39 And KeyAscii = 13 Then text(41).SetFocus
  If text(Index).Index = 41 And KeyAscii = 13 Then text(79).SetFocus
  If text(Index).Index = 79 And KeyAscii = 13 Then text(43).SetFocus
  If text(Index).Index = 43 And KeyAscii = 13 Then text(2).SetFocus
  If text(Index).Index = 2 And KeyAscii = 13 Then text(1).SetFocus
 Else
  If text(Index).Index = 84 And KeyAscii = 13 Then text(30).SetFocus
  If text(Index).Index = 30 And KeyAscii = 13 Then text(32).SetFocus
  If text(Index).Index = 32 And KeyAscii = 13 Then text(74).SetFocus
  If text(Index).Index = 74 And KeyAscii = 13 Then text(33).SetFocus
  If text(Index).Index = 33 And KeyAscii = 13 Then text(35).SetFocus
  If text(Index).Index = 35 And KeyAscii = 13 Then text(37).SetFocus
  If text(Index).Index = 37 And KeyAscii = 13 Then text(75).SetFocus
  If text(Index).Index = 75 And KeyAscii = 13 Then text(38).SetFocus
  If text(Index).Index = 38 And KeyAscii = 13 Then text(40).SetFocus
  If text(Index).Index = 40 And KeyAscii = 13 Then text(42).SetFocus
  If text(Index).Index = 42 And KeyAscii = 13 Then text(79).SetFocus
  If text(Index).Index = 79 And KeyAscii = 13 Then text(43).SetFocus
 End If
End If
If Label3(11) = "Planta de poder 2" Then
 If text(Index).Index = 15 And KeyAscii = 13 Then text(16).SetFocus
 If text(Index).Index = 16 And KeyAscii = 13 Then text(17).SetFocus
 If text(Index).Index = 17 And KeyAscii = 13 Then text(18).SetFocus
 If Option1(1).Value = True Then
  If text(Index).Index = 18 And KeyAscii = 13 Then text(44).SetFocus
  If text(Index).Index = 44 And KeyAscii = 13 Then text(46).SetFocus
  If text(Index).Index = 46 And KeyAscii = 13 Then text(76).SetFocus
  If text(Index).Index = 76 And KeyAscii = 13 Then text(48).SetFocus
  If text(Index).Index = 48 And KeyAscii = 13 Then text(49).SetFocus
  If text(Index).Index = 49 And KeyAscii = 13 Then text(51).SetFocus
  If text(Index).Index = 51 And KeyAscii = 13 Then text(80).SetFocus
  If text(Index).Index = 80 And KeyAscii = 13 Then text(53).SetFocus
 Else
  If text(Index).Index = 18 And KeyAscii = 13 Then text(45).SetFocus
  If text(Index).Index = 45 And KeyAscii = 13 Then text(47).SetFocus
  If text(Index).Index = 47 And KeyAscii = 13 Then text(76).SetFocus
  If text(Index).Index = 76 And KeyAscii = 13 Then text(48).SetFocus
  If text(Index).Index = 48 And KeyAscii = 13 Then text(50).SetFocus
  If text(Index).Index = 50 And KeyAscii = 13 Then text(52).SetFocus
  If text(Index).Index = 52 And KeyAscii = 13 Then text(80).SetFocus
  If text(Index).Index = 80 And KeyAscii = 13 Then text(53).SetFocus
 End If
End If
If Label3(11) = "Planta de poder 3" Then
 If text(Index).Index = 19 And KeyAscii = 13 Then text(20).SetFocus
 If text(Index).Index = 20 And KeyAscii = 13 Then text(21).SetFocus
 If text(Index).Index = 21 And KeyAscii = 13 Then text(22).SetFocus
 If Option1(1).Value = True Then
  If text(Index).Index = 22 And KeyAscii = 13 Then text(54).SetFocus
  If text(Index).Index = 54 And KeyAscii = 13 Then text(56).SetFocus
  If text(Index).Index = 56 And KeyAscii = 13 Then text(77).SetFocus
  If text(Index).Index = 77 And KeyAscii = 13 Then text(58).SetFocus
  If text(Index).Index = 58 And KeyAscii = 13 Then text(59).SetFocus
  If text(Index).Index = 59 And KeyAscii = 13 Then text(61).SetFocus
  If text(Index).Index = 61 And KeyAscii = 13 Then text(81).SetFocus
  If text(Index).Index = 81 And KeyAscii = 13 Then text(63).SetFocus
 Else
  If text(Index).Index = 22 And KeyAscii = 13 Then text(55).SetFocus
  If text(Index).Index = 55 And KeyAscii = 13 Then text(57).SetFocus
  If text(Index).Index = 57 And KeyAscii = 13 Then text(77).SetFocus
  If text(Index).Index = 77 And KeyAscii = 13 Then text(58).SetFocus
  If text(Index).Index = 58 And KeyAscii = 13 Then text(60).SetFocus
  If text(Index).Index = 60 And KeyAscii = 13 Then text(62).SetFocus
  If text(Index).Index = 62 And KeyAscii = 13 Then text(81).SetFocus
  If text(Index).Index = 81 And KeyAscii = 13 Then text(63).SetFocus
 End If
End If
If Label3(11) = "Planta de poder 4" Then
 If text(Index).Index = 23 And KeyAscii = 13 Then text(24).SetFocus
 If text(Index).Index = 24 And KeyAscii = 13 Then text(25).SetFocus
 If text(Index).Index = 25 And KeyAscii = 13 Then text(26).SetFocus
 If Option1(1).Value = True Then
  If text(Index).Index = 26 And KeyAscii = 13 Then text(64).SetFocus
  If text(Index).Index = 64 And KeyAscii = 13 Then text(66).SetFocus
  If text(Index).Index = 66 And KeyAscii = 13 Then text(78).SetFocus
  If text(Index).Index = 78 And KeyAscii = 13 Then text(68).SetFocus
  If text(Index).Index = 68 And KeyAscii = 13 Then text(69).SetFocus
  If text(Index).Index = 69 And KeyAscii = 13 Then text(71).SetFocus
  If text(Index).Index = 71 And KeyAscii = 13 Then text(82).SetFocus
  If text(Index).Index = 82 And KeyAscii = 13 Then text(73).SetFocus
 Else
  If text(Index).Index = 26 And KeyAscii = 13 Then text(65).SetFocus
  If text(Index).Index = 65 And KeyAscii = 13 Then text(67).SetFocus
  If text(Index).Index = 67 And KeyAscii = 13 Then text(78).SetFocus
  If text(Index).Index = 78 And KeyAscii = 13 Then text(68).SetFocus
  If text(Index).Index = 68 And KeyAscii = 13 Then text(70).SetFocus
  If text(Index).Index = 70 And KeyAscii = 13 Then text(72).SetFocus
  If text(Index).Index = 72 And KeyAscii = 13 Then text(82).SetFocus
  If text(Index).Index = 82 And KeyAscii = 13 Then text(73).SetFocus
 End If
End If
For X = 11 To 26
 If text(Index).Index = X And KeyAscii = 13 Then
  text(X).text = UCase(text(X))
 End If
Next X
For X = 83 To 84
 If text(Index).Index = X And KeyAscii = 13 Then
  text(X).text = UCase(text(X))
 End If
Next X
If text(Index).Index = 7 And KeyAscii = 13 Then
 text(7).text = UCase(text(7))
End If
If text(Index).Index = 9 And KeyAscii = 13 Then
 text(9).text = UCase(text(9))
End If
If text(Index).Index = 84 And KeyAscii = 27 Then text(83).SetFocus
If text(Index).Index = 83 And KeyAscii = 27 Then text(28).SetFocus
If text(Index).Index = 28 And KeyAscii = 27 Then text(27).SetFocus
If text(Index).Index = 27 And KeyAscii = 27 Then text(14).SetFocus
If text(Index).Index = 14 And KeyAscii = 27 Then text(13).SetFocus
If text(Index).Index = 13 And KeyAscii = 27 Then Combo(2).SetFocus
If text(Index).Index = 12 And KeyAscii = 27 Then text(11).SetFocus
If text(Index).Index = 11 And KeyAscii = 27 Then Combo(1).SetFocus
If text(Index).Index = 10 And KeyAscii = 27 Then text(9).SetFocus
If text(Index).Index = 9 And KeyAscii = 27 Then text(8).SetFocus
If text(Index).Index = 8 And KeyAscii = 27 Then text(7).SetFocus
If text(Index).Index = 7 And KeyAscii = 27 Then Combo(3).SetFocus
If text(Index).Index = 6 And KeyAscii = 27 Then text(5).SetFocus
If text(Index).Index = 5 And KeyAscii = 27 Then Combo(0).SetFocus
If Label3(11) = "Planta de poder 1" Then
If Option1(1).Value = True Then
  If text(Index).Index = 1 And KeyAscii = 27 Then text(2).SetFocus
  If text(Index).Index = 2 And KeyAscii = 27 Then text(43).SetFocus
  If text(Index).Index = 43 And KeyAscii = 27 Then text(79).SetFocus
  If text(Index).Index = 79 And KeyAscii = 27 Then text(41).SetFocus
  If text(Index).Index = 41 And KeyAscii = 27 Then text(39).SetFocus
  If text(Index).Index = 39 And KeyAscii = 27 Then text(38).SetFocus
  If text(Index).Index = 38 And KeyAscii = 27 Then text(75).SetFocus
  If text(Index).Index = 75 And KeyAscii = 27 Then text(36).SetFocus
  If text(Index).Index = 36 And KeyAscii = 27 Then text(34).SetFocus
  If text(Index).Index = 34 And KeyAscii = 27 Then text(33).SetFocus
  If text(Index).Index = 33 And KeyAscii = 27 Then text(74).SetFocus
  If text(Index).Index = 74 And KeyAscii = 27 Then text(31).SetFocus
  If text(Index).Index = 31 And KeyAscii = 27 Then text(29).SetFocus
  If text(Index).Index = 29 And KeyAscii = 27 Then text(84).SetFocus
 Else
  If text(Index).Index = 43 And KeyAscii = 27 Then text(79).SetFocus
  If text(Index).Index = 79 And KeyAscii = 27 Then text(42).SetFocus
  If text(Index).Index = 42 And KeyAscii = 27 Then text(40).SetFocus
  If text(Index).Index = 40 And KeyAscii = 27 Then text(38).SetFocus
  If text(Index).Index = 38 And KeyAscii = 27 Then text(75).SetFocus
  If text(Index).Index = 75 And KeyAscii = 27 Then text(37).SetFocus
  If text(Index).Index = 37 And KeyAscii = 27 Then text(35).SetFocus
  If text(Index).Index = 35 And KeyAscii = 27 Then text(33).SetFocus
  If text(Index).Index = 33 And KeyAscii = 27 Then text(74).SetFocus
  If text(Index).Index = 74 And KeyAscii = 27 Then text(32).SetFocus
  If text(Index).Index = 32 And KeyAscii = 27 Then text(30).SetFocus
  If text(Index).Index = 30 And KeyAscii = 27 Then text(84).SetFocus
 End If
End If
If Label3(11) = "Planta de poder 2" Then
 If text(Index).Index = 18 And KeyAscii = 27 Then text(17).SetFocus
 If text(Index).Index = 17 And KeyAscii = 27 Then text(16).SetFocus
 If text(Index).Index = 16 And KeyAscii = 27 Then text(15).SetFocus
 If Option1(1).Value = True Then
  If text(Index).Index = 53 And KeyAscii = 27 Then text(80).SetFocus
  If text(Index).Index = 80 And KeyAscii = 27 Then text(51).SetFocus
  If text(Index).Index = 51 And KeyAscii = 27 Then text(49).SetFocus
  If text(Index).Index = 49 And KeyAscii = 27 Then text(48).SetFocus
  If text(Index).Index = 48 And KeyAscii = 27 Then text(76).SetFocus
  If text(Index).Index = 76 And KeyAscii = 27 Then text(46).SetFocus
  If text(Index).Index = 46 And KeyAscii = 27 Then text(44).SetFocus
  If text(Index).Index = 44 And KeyAscii = 27 Then text(18).SetFocus
 Else
  If text(Index).Index = 53 And KeyAscii = 27 Then text(80).SetFocus
  If text(Index).Index = 80 And KeyAscii = 27 Then text(52).SetFocus
  If text(Index).Index = 52 And KeyAscii = 27 Then text(50).SetFocus
  If text(Index).Index = 50 And KeyAscii = 27 Then text(48).SetFocus
  If text(Index).Index = 48 And KeyAscii = 27 Then text(76).SetFocus
  If text(Index).Index = 76 And KeyAscii = 27 Then text(47).SetFocus
  If text(Index).Index = 47 And KeyAscii = 27 Then text(45).SetFocus
  If text(Index).Index = 45 And KeyAscii = 27 Then text(18).SetFocus
 End If
End If
If Label3(11) = "Planta de poder 3" Then
 If text(Index).Index = 22 And KeyAscii = 27 Then text(21).SetFocus
 If text(Index).Index = 21 And KeyAscii = 27 Then text(20).SetFocus
 If text(Index).Index = 20 And KeyAscii = 27 Then text(19).SetFocus
 If Option1(1).Value = True Then
  If text(Index).Index = 63 And KeyAscii = 27 Then text(81).SetFocus
  If text(Index).Index = 81 And KeyAscii = 27 Then text(61).SetFocus
  If text(Index).Index = 61 And KeyAscii = 27 Then text(59).SetFocus
  If text(Index).Index = 59 And KeyAscii = 27 Then text(58).SetFocus
  If text(Index).Index = 58 And KeyAscii = 27 Then text(77).SetFocus
  If text(Index).Index = 77 And KeyAscii = 27 Then text(56).SetFocus
  If text(Index).Index = 56 And KeyAscii = 27 Then text(54).SetFocus
  If text(Index).Index = 54 And KeyAscii = 27 Then text(22).SetFocus
 Else
  If text(Index).Index = 63 And KeyAscii = 27 Then text(81).SetFocus
  If text(Index).Index = 81 And KeyAscii = 27 Then text(62).SetFocus
  If text(Index).Index = 62 And KeyAscii = 27 Then text(60).SetFocus
  If text(Index).Index = 60 And KeyAscii = 27 Then text(58).SetFocus
  If text(Index).Index = 58 And KeyAscii = 27 Then text(77).SetFocus
  If text(Index).Index = 77 And KeyAscii = 27 Then text(57).SetFocus
  If text(Index).Index = 57 And KeyAscii = 27 Then text(55).SetFocus
  If text(Index).Index = 55 And KeyAscii = 27 Then text(22).SetFocus
 End If
End If
If Label3(11) = "Planta de poder 4" Then
 If text(Index).Index = 26 And KeyAscii = 27 Then text(25).SetFocus
 If text(Index).Index = 25 And KeyAscii = 27 Then text(24).SetFocus
 If text(Index).Index = 24 And KeyAscii = 27 Then text(23).SetFocus
 If Option1(1).Value = True Then
  If text(Index).Index = 73 And KeyAscii = 27 Then text(82).SetFocus
  If text(Index).Index = 82 And KeyAscii = 27 Then text(71).SetFocus
  If text(Index).Index = 71 And KeyAscii = 27 Then text(69).SetFocus
  If text(Index).Index = 69 And KeyAscii = 27 Then text(68).SetFocus
  If text(Index).Index = 68 And KeyAscii = 27 Then text(78).SetFocus
  If text(Index).Index = 78 And KeyAscii = 27 Then text(66).SetFocus
  If text(Index).Index = 66 And KeyAscii = 27 Then text(64).SetFocus
  If text(Index).Index = 64 And KeyAscii = 27 Then text(26).SetFocus
 Else
  If text(Index).Index = 73 And KeyAscii = 27 Then text(82).SetFocus
  If text(Index).Index = 82 And KeyAscii = 27 Then text(72).SetFocus
  If text(Index).Index = 72 And KeyAscii = 27 Then text(70).SetFocus
  If text(Index).Index = 70 And KeyAscii = 27 Then text(68).SetFocus
  If text(Index).Index = 68 And KeyAscii = 27 Then text(78).SetFocus
  If text(Index).Index = 78 And KeyAscii = 27 Then text(67).SetFocus
  If text(Index).Index = 67 And KeyAscii = 27 Then text(65).SetFocus
  If text(Index).Index = 65 And KeyAscii = 27 Then text(26).SetFocus
 End If
End If
For X = 11 To 26
 If text(Index).Index = X And KeyAscii = 27 Then
  text(X).text = UCase(text(X))
 End If
Next X
For X = 83 To 84
 If text(Index).Index = X And KeyAscii = 27 Then
  text(X).text = UCase(text(X))
 End If
Next X
If text(Index).Index = 7 And KeyAscii = 27 Then
 text(7).text = UCase(text(7))
End If
If text(Index).Index = 9 And KeyAscii = 27 Then
 text(9).text = UCase(text(9))
End If
For X = 43 To 63 Step 10
 If text(Index).Index = X And KeyAscii = 13 Then
  text(X).text = Format(text(X).text, "short date")
 End If
Next X
For X = 29 To 32
 If text(Index).Index = X And (KeyAscii <> 13 And KeyAscii <> 8 And KeyAscii <> 48 And KeyAscii <> 49 And KeyAscii <> 50 And KeyAscii <> 51 And KeyAscii <> 52 And KeyAscii <> 53 And KeyAscii <> 54 And KeyAscii <> 55 And KeyAscii <> 56 And KeyAscii <> 57 And KeyAscii <> 46) Then
  KeyAscii = 0
 End If
Next X
For X = 34 To 64 Step 10
 If text(Index).Index = X And (KeyAscii <> 13 And KeyAscii <> 8 And KeyAscii <> 48 And KeyAscii <> 49 And KeyAscii <> 50 And KeyAscii <> 51 And KeyAscii <> 52 And KeyAscii <> 53 And KeyAscii <> 54 And KeyAscii <> 55 And KeyAscii <> 56 And KeyAscii <> 57 And KeyAscii <> 46) Then
  KeyAscii = 0
 End If
Next X
For X = 35 To 65 Step 10
 If text(Index).Index = X And (KeyAscii <> 13 And KeyAscii <> 8 And KeyAscii <> 48 And KeyAscii <> 49 And KeyAscii <> 50 And KeyAscii <> 51 And KeyAscii <> 52 And KeyAscii <> 53 And KeyAscii <> 54 And KeyAscii <> 55 And KeyAscii <> 56 And KeyAscii <> 57 And KeyAscii <> 46) Then
  KeyAscii = 0
 End If
Next X
 For X = 36 To 66 Step 10
 If text(Index).Index = X And (KeyAscii <> 13 And KeyAscii <> 8 And KeyAscii <> 48 And KeyAscii <> 49 And KeyAscii <> 50 And KeyAscii <> 51 And KeyAscii <> 52 And KeyAscii <> 53 And KeyAscii <> 54 And KeyAscii <> 55 And KeyAscii <> 56 And KeyAscii <> 57 And KeyAscii <> 46) Then
 KeyAscii = 0
 End If
Next X
For X = 37 To 67 Step 10
 If text(Index).Index = X And (KeyAscii <> 13 And KeyAscii <> 8 And KeyAscii <> 48 And KeyAscii <> 49 And KeyAscii <> 50 And KeyAscii <> 51 And KeyAscii <> 52 And KeyAscii <> 53 And KeyAscii <> 54 And KeyAscii <> 55 And KeyAscii <> 56 And KeyAscii <> 57 And KeyAscii <> 46) Then
  KeyAscii = 0
 End If
Next X
For X = 74 To 78
 If text(Index).Index = X And (KeyAscii <> 13 And KeyAscii <> 8 And KeyAscii <> 48 And KeyAscii <> 49 And KeyAscii <> 50 And KeyAscii <> 51 And KeyAscii <> 52 And KeyAscii <> 53 And KeyAscii <> 54 And KeyAscii <> 55 And KeyAscii <> 56 And KeyAscii <> 57 And KeyAscii <> 46) Then
  KeyAscii = 0
 End If
Next X
For X = 39 To 69 Step 10
 If text(Index).Index = X And (KeyAscii <> 13 And KeyAscii <> 8 And KeyAscii <> 48 And KeyAscii <> 49 And KeyAscii <> 50 And KeyAscii <> 51 And KeyAscii <> 52 And KeyAscii <> 53 And KeyAscii <> 54 And KeyAscii <> 55 And KeyAscii <> 56 And KeyAscii <> 57 And KeyAscii <> 46) Then
  KeyAscii = 0
 End If
Next X
For X = 40 To 70 Step 10
 If text(Index).Index = X And (KeyAscii <> 13 And KeyAscii <> 8 And KeyAscii <> 48 And KeyAscii <> 49 And KeyAscii <> 50 And KeyAscii <> 51 And KeyAscii <> 52 And KeyAscii <> 53 And KeyAscii <> 54 And KeyAscii <> 55 And KeyAscii <> 56 And KeyAscii <> 57 And KeyAscii <> 46) Then
  KeyAscii = 0
 End If
Next X
For X = 41 To 71 Step 10
 If text(Index).Index = X And (KeyAscii <> 13 And KeyAscii <> 8 And KeyAscii <> 48 And KeyAscii <> 49 And KeyAscii <> 50 And KeyAscii <> 51 And KeyAscii <> 52 And KeyAscii <> 53 And KeyAscii <> 54 And KeyAscii <> 55 And KeyAscii <> 56 And KeyAscii <> 57 And KeyAscii <> 46) Then
  KeyAscii = 0
 End If
Next X
For X = 42 To 72 Step 10
 If text(Index).Index = X And (KeyAscii <> 13 And KeyAscii <> 8 And KeyAscii <> 48 And KeyAscii <> 49 And KeyAscii <> 50 And KeyAscii <> 51 And KeyAscii <> 52 And KeyAscii <> 53 And KeyAscii <> 54 And KeyAscii <> 55 And KeyAscii <> 56 And KeyAscii <> 57 And KeyAscii <> 46) Then
  KeyAscii = 0
 End If
Next X

End Sub

Private Sub text_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)

If text(11).text <> "" Then
 Check(17).Value = 1
Else
 Check(17).Value = 0
End If
If text(13).text <> "" Then
 Check(21).Value = 1
Else
 Check(21).Value = 0
End If
If text(15).text <> "" Then
 Check(25).Value = 1
Else
 Check(25).Value = 0
End If
If text(17).text <> "" Then
 Check(29).Value = 1
Else
 Check(29).Value = 0
End If
If text(19).text <> "" Then
 Check(33).Value = 1
Else
 Check(33).Value = 0
End If
If text(21).text <> "" Then
 Check(37).Value = 1
Else
 Check(37).Value = 0
End If
If text(23).text <> "" Then
 Check(41).Value = 1
Else
 Check(41).Value = 0
End If
If text(25).text <> "" Then
 Check(45).Value = 1
Else
 Check(45).Value = 0
End If

End Sub

