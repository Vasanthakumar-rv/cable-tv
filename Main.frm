VERSION 5.00
Begin VB.Form Main 
   BackColor       =   &H00FF00FF&
   Caption         =   "Main"
   ClientHeight    =   8145
   ClientLeft      =   165
   ClientTop       =   450
   ClientWidth     =   10635
   LinkTopic       =   "Form1"
   ScaleHeight     =   8145
   ScaleWidth      =   10635
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.Timer Timer1 
      Interval        =   100
      Left            =   0
      Top             =   0
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FF00FF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   1.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   0
      TabIndex        =   1
      Top             =   7080
      Width           =   12135
      Begin VB.Label Label6 
         BackColor       =   &H00FF00FF&
         Height          =   925
         Left            =   -240
         TabIndex        =   7
         Top             =   10
         Width           =   495
      End
      Begin VB.Label Label5 
         BackColor       =   &H00FF00FF&
         Height          =   495
         Left            =   11760
         TabIndex        =   6
         Top             =   240
         Width           =   495
      End
      Begin VB.Label Label2 
         BackColor       =   &H00FF80FF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00004080&
         Height          =   495
         Left            =   -2040
         TabIndex        =   3
         Top             =   240
         Width           =   17295
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FF00FF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   1.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   -120
      TabIndex        =   0
      Top             =   0
      Width           =   12255
      Begin VB.Label Label4 
         BackColor       =   &H00FF80FF&
         Height          =   495
         Left            =   -120
         TabIndex        =   5
         Top             =   240
         Width           =   495
      End
      Begin VB.Label Label3 
         BackColor       =   &H00FF00FF&
         Height          =   495
         Left            =   11880
         TabIndex        =   4
         Top             =   240
         Width           =   495
      End
      Begin VB.Label Label1 
         BackColor       =   &H00FF80FF&
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   21.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00004080&
         Height          =   495
         Left            =   -5640
         TabIndex        =   2
         Top             =   240
         Width           =   33135
      End
   End
   Begin VB.Image Image1 
      Height          =   6255
      Left            =   1080
      Picture         =   "Main.frx":0000
      Stretch         =   -1  'True
      Top             =   960
      Width           =   9615
   End
   Begin VB.Menu Master 
      Caption         =   "&Master"
      Begin VB.Menu connection_master 
         Caption         =   "Connection Master"
      End
      Begin VB.Menu Subscriber_Master 
         Caption         =   "Subscriber Master"
      End
      Begin VB.Menu Employee_Master 
         Caption         =   "Employee Master"
      End
   End
   Begin VB.Menu Details 
      Caption         =   "&Details"
      Begin VB.Menu Employee_Details 
         Caption         =   "Employee Details"
      End
      Begin VB.Menu SubscriberDocketDetails 
         Caption         =   "Subscriber Docket Details"
      End
   End
   Begin VB.Menu Report 
      Caption         =   "&Report"
      Begin VB.Menu Receipt 
         Caption         =   "Receipt"
      End
      Begin VB.Menu EmployeePayment 
         Caption         =   "Employee Payment"
      End
   End
   Begin VB.Menu Count 
      Caption         =   "&Count"
      Begin VB.Menu Subscriber 
         Caption         =   "Subscriber"
      End
      Begin VB.Menu Employee 
         Caption         =   "Employee"
      End
   End
   Begin VB.Menu Exit 
      Caption         =   "&Exit"
   End
End
Attribute VB_Name = "Main"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub connection_master_Click()
   Dim f1 As New connection_master
   f1.Show
End Sub

Private Sub Employee_Click()
   Dim f1 As New Emp_Count
   f1.Show
End Sub

Private Sub Employee_Details_Click()
   Dim f1 As New Employee_Details
    f1.Show
End Sub

Private Sub Employee_Master_Click()
    Dim f1 As New Employee_Master
    f1.Show
End Sub

Private Sub EmployeePayment_Click()
   EmpPayment.Show
End Sub

Private Sub EmployeeRe_Click()
   EmpReport.Show
End Sub

Private Sub Exit_Click()
    Dim aa As String
    aa = MsgBox("We are going to Close the Programme", vbQuestion + vbYesNo, "Exit Window")
    If aa = vbNo Then
     Exit Sub
    ElseIf aa = vbYes Then
     End
    End If
End Sub

Private Sub Receipt_Click()
  Dim f1 As New Receipt
   f1.Show
End Sub

Private Sub Subscriber_Click()
   Dim f1 As New Subs_Count
   f1.Show
End Sub

Private Sub subscriber_details_Click()
   Dim f1 As New Subscriber_Details1
   f1.Show
End Sub

Private Sub Subscriber_Master_Click()
   Dim f1 As New Subscriber_Master
   f1.Show
End Sub

Private Sub SubscriberDocketDetails_Click()
  Dim f1 As New Subscriber_Docket_Details1
  f1.Show
End Sub



Private Sub Subscribers_ZoneWise_Click()
  DataReport1.Show
End Sub


End Sub

