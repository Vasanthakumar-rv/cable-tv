VERSION 5.00
Begin VB.Form start 
   BackColor       =   &H80000009&
   ClientHeight    =   8355
   ClientLeft      =   1860
   ClientTop       =   60
   ClientWidth     =   8025
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   Picture         =   "start.frx":0000
   ScaleHeight     =   8355
   ScaleWidth      =   8025
   Begin VB.Frame Frame2 
      Caption         =   "Frame2"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   1.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   9015
      Left            =   -120
      TabIndex        =   0
      Top             =   -120
      Width           =   8175
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   1.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   7695
         Left            =   480
         TabIndex        =   1
         Top             =   405
         Width           =   7335
         Begin VB.Image Image2 
            Height          =   510
            Left            =   120
            Picture         =   "start.frx":0046
            Stretch         =   -1  'True
            Top             =   120
            Width           =   7095
         End
         Begin VB.Image Image1 
            Height          =   5640
            Left            =   960
            Picture         =   "start.frx":F550
            Stretch         =   -1  'True
            Top             =   720
            Width           =   5160
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H80000009&
            Caption         =   "SAJAL MITRA"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   13.5
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   375
            Left            =   720
            TabIndex        =   2
            Top             =   5160
            Width           =   6015
         End
      End
   End
   Begin VB.Timer Timer1 
      Interval        =   900
      Left            =   840
      Top             =   1560
   End
End
Attribute VB_Name = "start"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub Timer1_Timer()
  Unload Me
  Main.Show
End Sub
 
