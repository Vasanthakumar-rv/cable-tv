VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form EmpPayment 
   BackColor       =   &H8000000C&
   ClientHeight    =   6900
   ClientLeft      =   60
   ClientTop       =   60
   ClientWidth     =   5925
   ControlBox      =   0   'False
   ForeColor       =   &H00E0E0E0&
   LinkTopic       =   "Form1"
   ScaleHeight     =   6900
   ScaleWidth      =   5925
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer Timer1 
      Interval        =   400
      Left            =   0
      Top             =   0
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H80000013&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   1.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5415
      Left            =   480
      TabIndex        =   1
      Top             =   720
      Width           =   4815
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFC0FF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   1.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4935
         Left            =   240
         TabIndex        =   2
         Top             =   240
         Width           =   4335
         Begin VB.ListBox List2 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   1035
            Left            =   1440
            TabIndex        =   8
            Top             =   3600
            Width           =   1695
         End
         Begin VB.ListBox List1 
            DataSource      =   "Adodc2"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   780
            Left            =   360
            TabIndex        =   3
            Top             =   2280
            Width           =   3615
         End
         Begin MSDataListLib.DataList DataList1 
            Bindings        =   "EmpPayment.frx":0000
            DataSource      =   "Adodc1"
            Height          =   1260
            Left            =   360
            TabIndex        =   4
            Top             =   480
            Width           =   3615
            _ExtentX        =   6376
            _ExtentY        =   2223
            _Version        =   393216
            ForeColor       =   12582912
            ListField       =   "Emp_Name"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "Month"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   120
            TabIndex        =   7
            Top             =   3120
            Width           =   4095
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "Employee Name"
            BeginProperty Font 
               Name            =   "Book Antiqua"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Left            =   120
            TabIndex        =   6
            Top             =   80
            Width           =   4095
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "Employee Address"
            BeginProperty Font 
               Name            =   "Book Antiqua"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Left            =   120
            TabIndex        =   5
            Top             =   1800
            Width           =   4095
         End
      End
   End
   Begin VB.CommandButton CmClose 
      BackColor       =   &H80000001&
      Caption         =   "&Close"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1920
      MaskColor       =   &H00FFFF00&
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   6240
      Width           =   1815
   End
   Begin MSAdodcLib.Adodc Adodc2 
      Height          =   330
      Left            =   1800
      Top             =   3360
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
      CommandType     =   2
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   3
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "DSN=NewCable"
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   "NewCable"
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "Employee_Master"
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
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   1680
      Top             =   1560
      Visible         =   0   'False
      Width           =   1815
      _ExtentX        =   3201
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
      ConnectStringType=   3
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "DSN=NewCable"
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   "NewCable"
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "Select Distinct(Emp_Name) from Employee_Master"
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
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackColor       =   &H00FF8080&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080C0FF&
      Height          =   375
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   6015
   End
End
Attribute VB_Name = "EmpPayment"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim cnn As New ADODB.Connection
Dim WithEvents Payment As Recordset
Attribute Payment.VB_VarHelpID = -1
Dim s_Month(12) As String
Dim a As Integer

Private Sub CmClose_Click()
   Unload Me
End Sub

Private Sub DataList1_Click()
  Dim e_add As String
  List1.Clear
  If Adodc2.Recordset.RecordCount > 0 Then
     Adodc2.Recordset.MoveFirst
  End If
  While Not Adodc2.Recordset.EOF
   If Adodc2.Recordset.Fields("Emp_name") = DataList1.Text Then
     e_add = Adodc2.Recordset.Fields("Emp_Address")
     List1.AddItem e_add
    End If
   Adodc2.Recordset.MoveNext
  Wend
End Sub

Private Sub Form_Load()
'  cnn.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\New Cable\NewCable.mdb;Persist Security Info=False"
cnn.Open "dsn=NewCable"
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
  
  a = 0
  List2.Clear
   With List2
    While a < 12
      .AddItem s_Month(a)
      a = a + 1
    Wend
  End With
End Sub

Private Sub List2_Click()
  Set Payment = New Recordset
  Payment.Open "select  m.Emp_Code, m.Emp_Name, m.Emp_Address, d.month, d.Total_Days, d.Daily_Wages, d.Allowences, d.Deduction, d.Total_Pay  from Employee_Master as m, Employee_details as d where  trim(m.Emp_Name) ='" + DataList1.Text + "' and trim(m.Emp_Address) = '" + List1.Text + "' and m.Emp_Code = d.Emp_Code and trim(d.Month) = '" + List2.Text + "'", cnn, adOpenStatic, adLockOptimistic
  'PaymentReport.Sections("section1").Controls("label11").Caption = Date
  Set PaymentReport.DataSource = Payment
  PaymentReport.Show
End Sub

