VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form Bill 
   ClientHeight    =   4725
   ClientLeft      =   60
   ClientTop       =   60
   ClientWidth     =   7245
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   4725
   ScaleWidth      =   7245
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   0.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3315
      Left            =   120
      TabIndex        =   0
      Top             =   600
      Width           =   6975
      Begin VB.ListBox List2 
         DataSource      =   "Adodc1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1230
         Left            =   240
         TabIndex        =   10
         Top             =   1920
         Width           =   4815
      End
      Begin VB.ListBox List3 
         DataSource      =   "Adodc1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1230
         Left            =   5160
         TabIndex        =   8
         Top             =   1920
         Width           =   1575
      End
      Begin MSDataListLib.DataList DataList1 
         Bindings        =   "Bill.frx":0000
         DataSource      =   "Adodc2"
         Height          =   1035
         Left            =   240
         TabIndex        =   2
         Top             =   480
         Width           =   3255
         _ExtentX        =   5741
         _ExtentY        =   1826
         _Version        =   393216
         ListField       =   "subscriber_zone"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.ListBox List1 
         DataSource      =   "Adodc1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1035
         ItemData        =   "Bill.frx":0015
         Left            =   3600
         List            =   "Bill.frx":0017
         Sorted          =   -1  'True
         TabIndex        =   1
         Top             =   480
         Width           =   3135
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Month"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   5160
         TabIndex        =   9
         Top             =   1560
         Width           =   1575
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Subscriber Zone"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   5
         Top             =   120
         Width           =   3255
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Subscriber Name"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3600
         TabIndex        =   4
         Top             =   120
         Width           =   3135
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Subscriber Address :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   3
         Top             =   1560
         Width           =   4815
      End
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   375
      Left            =   4440
      Top             =   1680
      Visible         =   0   'False
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   661
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   2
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
      RecordSource    =   "Subscriber_Master"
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
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Close"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   2400
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   4080
      Width           =   2055
   End
   Begin VB.Timer Timer1 
      Interval        =   400
      Left            =   0
      Top             =   0
   End
   Begin MSAdodcLib.Adodc Adodc2 
      Height          =   330
      Left            =   840
      Top             =   1680
      Visible         =   0   'False
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   582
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
      RecordSource    =   "Select distinct(Subscriber_Zone) from Subscriber_Master order by Subscriber_Zone"
      Caption         =   "Adodc2"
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
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00C0C000&
      BeginProperty Font 
         Name            =   "Bookman Old Style"
         Size            =   14.25
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   7335
   End
End
Attribute VB_Name = "Bill"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim s_no, s_Month(12) As String
Dim WithEvents Bill As Recordset
Attribute Bill.VB_VarHelpID = -1
Dim cnn As New ADODB.Connection

Private Sub Command1_Click()
   Unload Me
End Sub

Private Sub DataList1_Click()
  Dim s_name As String
  List1.Clear
  List2.Clear
  List3.Clear
  ss1$ = "select  distinct(Subscriber_name), subscriber_Zone  from subscriber_MASTER where  subscriber_ZONE ='" + Trim(DataList1.Text) + "'"
  Adodc1.Recordset.Close
  Adodc1.Recordset.Open ss1$, Adodc1.ConnectionString, adOpenDynamic 'adLockOptimistic
  If Adodc1.Recordset.RecordCount > 0 Then
     Adodc1.Recordset.MoveFirst
  End If
  While Not Adodc1.Recordset.EOF
     s_name = Adodc1.Recordset.Fields("subscriber_Name")
     List1.AddItem s_name
   Adodc1.Recordset.MoveNext
  Wend
End Sub

Private Sub Form_Load()
  Dim a As Integer
  
  cnn.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\New Cable\NewCable.mdb;Persist Security Info=False"
  
  s_Month(0) = "JAN"
  s_Month(1) = "FEB"
  s_Month(2) = "MAR"
  s_Month(3) = "APR"
  s_Month(4) = "MAY"
  s_Month(5) = "JUN"
  s_Month(6) = "JUL"
  s_Month(7) = "AUG"
  s_Month(8) = "SEP"
  s_Month(9) = "OCT"
  s_Month(10) = "NOV"
  s_Month(11) = "DEC"
  
End Sub

Private Sub Form_Unload(Cancel As Integer)
  cnn.Close
End Sub

Private Sub List1_Click()
  Dim s_add As String
  List2.Clear
  ss1$ = "select  *  from subscriber_MASTER where  trim(subscriber_Name) ='" + Trim(List1.Text) + "'"
  Adodc1.Recordset.Close
  Adodc1.Recordset.Open ss1$, Adodc1.ConnectionString, adOpenDynamic 'adLockOptimistic
  If Adodc1.Recordset.RecordCount > 0 Then
     Adodc1.Recordset.MoveFirst
  End If
  While Not Adodc1.Recordset.EOF
     s_add = Adodc1.Recordset.Fields("subscriber_Address")
     List2.AddItem s_add
   Adodc1.Recordset.MoveNext
  Wend
End Sub

Private Sub List2_Click()
  Dim a As Integer
  a = 0
  List3.Clear
   With List3
    While a < 12
      .AddItem s_Month(a)
      a = a + 1
    Wend
  End With
End Sub

Private Sub List3_Click()
  Set Bill = New Recordset
  Bill.Open "select  m.Subscriber_no, m.Subscriber_Name, m.Subscriber_Zone, d.month, d.due_Amount, d.bill_no, d.Amount_payable from Subscriber_Master as m, Subscriber_details as d where  trim(m.Subscriber_Zone) ='" + Trim(DataList1.Text) + "' and trim(m.Subscriber_Name) = '" + Trim(List1.Text) + "' and trim(m.Subscriber_Address) = '" + Trim(List2.Text) + "' and m.subscriber_no = d.subscriber_no and trim(d.Month) = '" + Trim(List3.Text) + "'", cnn, adOpenStatic, adLockOptimistic
  BillReport.Sections("section1").Controls("label3").Caption = Year(Date)
  'BillReport.Sections("section1").Controls("label15").Caption = Val(BillReport.Sections("section1")Text) + Val(BillReport.text7.Text)
  Set BillReport.DataSource = Bill
  BillReport.Show
End Sub

Private Sub Timer1_Timer()
   Dim a As String
   Static s
   If s > 150 Then
   s = 0
   End If
   a = Space(s) + " Subscriber Bill"
   s = s + 150
   Label1.Caption = a
End Sub
