VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form SubDetails 
   ClientHeight    =   4050
   ClientLeft      =   60
   ClientTop       =   60
   ClientWidth     =   5925
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   4050
   ScaleWidth      =   5925
   StartUpPosition =   2  'CenterScreen
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   375
      Left            =   360
      Top             =   3720
      Visible         =   0   'False
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   661
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\New Cable\NewCable.mdb;Persist Security Info=False"
      OLEDBString     =   "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\New Cable\NewCable.mdb;Persist Security Info=False"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "Select Distinct(Subscriber_Zone) from Subscriber_Master"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Close"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2400
      TabIndex        =   2
      Top             =   3360
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H8000000A&
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   0.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2055
      Left            =   720
      TabIndex        =   1
      Top             =   1080
      Width           =   4575
      Begin MSDataListLib.DataList DataList1 
         Bindings        =   "SubDetails.frx":0000
         DataField       =   "Subscriber_Zone"
         DataSource      =   "Adodc1"
         Height          =   1560
         Left            =   240
         TabIndex        =   4
         Top             =   240
         Width           =   4095
         _ExtentX        =   7223
         _ExtentY        =   2752
         _Version        =   393216
         ListField       =   "Subscriber_Zone"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Select Subscriber Zone"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   1680
      TabIndex        =   3
      Top             =   600
      Width           =   2820
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00C0C000&
      Caption         =   "Sudscrber Information (Zonewise)"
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
      TabIndex        =   0
      Top             =   0
      Width           =   6015
   End
End
Attribute VB_Name = "SubDetails"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Dim WithEvents SubDet As Recordset
Attribute SubDet.VB_VarHelpID = -1
Dim db As Connection

Private Sub Command1_Click()
    Unload Me
End Sub

Private Sub DataList1_Click()
  Set SubDet = New Recordset
  
  SubDet.Open "select Subscriber_No, Subscriber_Name, Subscriber_Address, Installation_Date, Connection_Id from Subscriber_Master where trim(Subscriber_Zone) = '" & Trim(DataList1.Text) & "' ", db, adOpenStatic, adLockBatchOptimistic ', adLockOptimistic
  'SubDet.Open "select Subscriber_No, Subscriber_Name, Subscriber_Address, Installation_Date, Connection_Id from Subscriber_Master ", db, adOpenStatic, adLockBatchOptimistic ', adLockOptimistic
  Set SubsInfo.DataSource = SubDet
  SubsInfo.Sections("section2").Controls("label9").Caption = DataList1.Text
  SubsInfo.Show
End Sub

Private Sub Form_Load()
 'Set db = New Connection
  'db.CursorLocation = adUseClient
  'db.Open "PROVIDER=Microsoft.Jet.OLEDB.3.51;Data Source=d:\BaguiatiShopSW\newDepartmentalstore\DetpStore.mdb;"
  
  Set db = New Connection
  db.CursorLocation = adUseClient
  db.Open "PROVIDER=MSDASQL;dsn=NewCable;uid=;pwd=;"
End Sub
