VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form DataDocket 
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   60
   ClientWidth     =   4875
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   12
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   3195
   ScaleWidth      =   4875
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Caption         =   "Select dates to view Dockets ;"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2175
      Left            =   360
      TabIndex        =   0
      Top             =   600
      Width           =   4095
      Begin VB.CommandButton Command2 
         Caption         =   "&Cancel"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   2280
         TabIndex        =   2
         Top             =   1440
         Width           =   1335
      End
      Begin VB.CommandButton Command1 
         Caption         =   "C&reate"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   480
         TabIndex        =   1
         Top             =   1440
         Width           =   1335
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   375
         Left            =   360
         TabIndex        =   4
         Top             =   600
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         _Version        =   393216
         Format          =   24510465
         CurrentDate     =   37686
      End
      Begin MSComCtl2.DTPicker DTPicker2 
         Height          =   375
         Left            =   2160
         TabIndex        =   5
         Top             =   600
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         _Version        =   393216
         Format          =   24510465
         CurrentDate     =   37686
      End
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00C0C000&
      Caption         =   "View Dockets"
      BeginProperty Font 
         Name            =   "Bookman Old Style"
         Size            =   14.25
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   375
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   4935
   End
End
Attribute VB_Name = "DataDocket"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim WithEvents Dockets As Recordset
Attribute Dockets.VB_VarHelpID = -1
Dim db As Connection


Private Sub Command1_Click()
  Dim sdate, edate As String
  sdate = str(Year(DTPicker1.Value)) & "/" & Format(Month(DTPicker1.Value), "00") & "/" & Format(Day(DTPicker1.Value), "00")
  edate = str(Year(DTPicker2.Value)) & "/" & Format(Month(DTPicker2.Value), "00") & "/" & Format(Day(DTPicker2.Value), "00")
  Set Dockets = New Recordset
  Dockets.Open "select Complain_No, Subscriber_No, Nature_of_Complain, Receiver_Name, Attendent_Name, Attendent_Date, Remarks, Complain_Date from Subscriber_Docket_Details where Complain_Date >= cdate('" & sdate & "') and Complain_Date <= cdate('" & edate & "') ", db, adOpenStatic, adLockOptimistic
  Docket.Sections("section2").Controls("label10").Caption = CDate(sdate)
  Docket.Sections("section2").Controls("label11").Caption = CDate(edate)
  Set Docket.DataSource = Dockets
  Docket.Show
End Sub

Private Sub Command2_Click()
  Unload Me
End Sub

Private Sub Form_Load()
  Set db = New Connection
  db.CursorLocation = adUseClient
  db.Open "PROVIDER=MSDASQL;dsn=NewCable;uid=;pwd=;"
  DTPicker1.Value = Date
  DTPicker2.Value = Date
End Sub
