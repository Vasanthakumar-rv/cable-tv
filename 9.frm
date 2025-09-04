VERSION 5.00
Begin VB.Form EmpPayment 
   BackColor       =   &H8000000C&
   ClientHeight    =   9705
   ClientLeft      =   60
   ClientTop       =   60
   ClientWidth     =   11430
   ControlBox      =   0   'False
   ForeColor       =   &H00E0E0E0&
   LinkTopic       =   "Form1"
   ScaleHeight     =   9705
   ScaleWidth      =   11430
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
      Left            =   4200
      TabIndex        =   1
      Top             =   2160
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
         Begin VB.ListBox DataList1 
            DataField       =   "Emp_Name"
            DataSource      =   "Adodc1"
            Height          =   840
            Left            =   480
            TabIndex        =   9
            Top             =   600
            Width           =   3615
         End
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
            TabIndex        =   7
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
            TabIndex        =   6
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
            TabIndex        =   5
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
            TabIndex        =   4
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
      Left            =   2040
      MaskColor       =   &H00FFFF00&
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   8160
      Width           =   1815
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
      Left            =   360
      TabIndex        =   8
      Top             =   960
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
cnn.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source= " _
          & App.Path & "\NewCable.mdb"
 Dim rs As New ADODB.Recordset
rs.Open "Select * from Employee_Master where Emp_Name='" + DataList1.Text + "'", cnn, adOpenKeyset, adLockPessimistic
Dim Count As Integer
Count = rs.RecordCount
For i = 1 To Count
List1.AddItem rs(0)
rs.MoveNext
Next
cnn.Close
End Sub

Private Sub Form_Load()
'  cnn.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\New Cable\NewCable.mdb;Persist Security Info=False"
cnn.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source= " _
          & App.Path & "\NewCable.mdb"
'cnn.Open "dsn=NewCable"
Dim rs As New ADODB.Recordset
rs.Open "Select Distinct(Emp_Name) from Employee_Master", cnn, adOpenKeyset, adLockPessimistic
Dim Count As Integer
Count = rs.RecordCount
For i = 1 To Count
DataList1.AddItem rs(0)
rs.MoveNext
Next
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
  cnn.Close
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
cnn.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source= " _
          & App.Path & "\NewCable.mdb"
  Set Payment = New Recordset
  Payment.Open "select  m.Emp_Code, m.Emp_Name, m.Emp_Address, d.month, d.Total_Days, d.Daily_Wages, d.Allowences, d.Deduction, d.Total_Pay  from Employee_Master as m, Employee_details as d where  trim(m.Emp_Name) ='" + DataList1.Text + "' and trim(m.Emp_Address) = '" + List1.Text + "' and m.Emp_Code = d.Emp_Code and trim(d.Month) = '" + List2.Text + "'", cnn, adOpenStatic, adLockOptimistic
  'PaymentReport.Sections("section1").Controls("label11").Caption = Date
  Set PaymentReport.DataSource = Payment
  PaymentReport.Show
 ' Payment.Close
 ' cnn.Close
End Sub

