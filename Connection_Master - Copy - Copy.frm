VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form Connection_Master 
   BackColor       =   &H00C0E0FF&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4605
   ClientLeft      =   1095
   ClientTop       =   45
   ClientWidth     =   8070
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   9.75
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4605
   ScaleWidth      =   8070
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BackColor       =   &H00C0E0FF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   1.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1815
      Left            =   240
      TabIndex        =   9
      Top             =   520
      Width           =   6015
      Begin VB.Frame Frame1 
         BackColor       =   &H0080C0FF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   1.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1575
         Left            =   240
         TabIndex        =   10
         Top             =   120
         Width           =   5535
         Begin VB.CommandButton Command2 
            BackColor       =   &H00E0E0E0&
            Caption         =   "<"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   540
            Left            =   4440
            Picture         =   "Connection_Master.frx":0000
            TabIndex        =   16
            ToolTipText     =   "Previous  Record"
            Top             =   840
            Width           =   615
         End
         Begin VB.CommandButton Command1 
            BackColor       =   &H00E0E0E0&
            Caption         =   ">"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   540
            Left            =   4440
            MaskColor       =   &H00FFFFFF&
            Picture         =   "Connection_Master.frx":0442
            TabIndex        =   15
            ToolTipText     =   "Next Record"
            Top             =   240
            Width           =   615
         End
         Begin VB.TextBox txtFields 
            DataField       =   "Installation_charge"
            DataSource      =   "datPrimaryRS"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Index           =   3
            Left            =   2280
            TabIndex        =   14
            Top             =   1140
            Width           =   1575
         End
         Begin VB.TextBox txtFields 
            DataField       =   "Connection_Amount"
            DataSource      =   "datPrimaryRS"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Index           =   2
            Left            =   2280
            TabIndex        =   13
            Top             =   825
            Width           =   1575
         End
         Begin VB.TextBox txtFields 
            DataField       =   "No_of_Connection"
            DataSource      =   "datPrimaryRS"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Index           =   1
            Left            =   2280
            Locked          =   -1  'True
            TabIndex        =   12
            Top             =   495
            Width           =   1575
         End
         Begin VB.TextBox txtFields 
            DataField       =   "connection_id"
            DataSource      =   "datPrimaryRS"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Index           =   0
            Left            =   2280
            Locked          =   -1  'True
            TabIndex        =   11
            Top             =   180
            Width           =   1575
         End
         Begin VB.TextBox Text1 
            DataSource      =   "Adodc1"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   2640
            TabIndex        =   17
            Top             =   185
            Visible         =   0   'False
            Width           =   1215
         End
         Begin VB.Label lblLabels 
            BackStyle       =   0  'Transparent
            Caption         =   "Installation Charge:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   3
            Left            =   360
            TabIndex        =   21
            Top             =   1140
            Width           =   1815
         End
         Begin VB.Label lblLabels 
            BackStyle       =   0  'Transparent
            Caption         =   "Connection Amount:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   2
            Left            =   360
            TabIndex        =   20
            Top             =   825
            Width           =   1815
         End
         Begin VB.Label lblLabels 
            BackStyle       =   0  'Transparent
            Caption         =   "No of Connection:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   1
            Left            =   360
            TabIndex        =   19
            Top             =   495
            Width           =   1815
         End
         Begin VB.Label lblLabels 
            BackStyle       =   0  'Transparent
            Caption         =   "Connection Id:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   0
            Left            =   360
            TabIndex        =   18
            Top             =   180
            Width           =   1815
         End
      End
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   2160
      Top             =   3960
      Visible         =   0   'False
      Width           =   2175
      _ExtentX        =   3836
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
      Connect         =   $"Connection_Master.frx":0884
      OLEDBString     =   $"Connection_Master.frx":09DE
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select max(val(mid(connection_id,2,len(connection_id)-1)))  from connection_master "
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
   Begin VB.PictureBox picButtons 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0E0FF&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   540
      Left            =   0
      ScaleHeight     =   540
      ScaleWidth      =   6375
      TabIndex        =   0
      Top             =   2400
      Width           =   6375
      Begin VB.CommandButton cmdClose 
         Appearance      =   0  'Flat
         BackColor       =   &H80000008&
         Caption         =   "&Close"
         Height          =   420
         Left            =   4800
         MaskColor       =   &H00C0E0FF&
         TabIndex        =   5
         Top             =   0
         Width           =   1215
      End
      Begin VB.CommandButton cmdRefresh 
         Caption         =   "&Refresh"
         DisabledPicture =   "Connection_Master.frx":0B38
         Height          =   420
         Left            =   3360
         Picture         =   "Connection_Master.frx":3076
         TabIndex        =   4
         Top             =   0
         Width           =   1215
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "&Delete"
         Height          =   300
         Left            =   3600
         TabIndex        =   3
         Top             =   120
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "&Add"
         Height          =   420
         Left            =   480
         TabIndex        =   1
         Top             =   0
         Width           =   1215
      End
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Update"
         Height          =   420
         Left            =   480
         TabIndex        =   2
         Top             =   0
         Width           =   1215
      End
      Begin VB.CommandButton CmdEdit 
         Caption         =   "&EDIT"
         Height          =   420
         Left            =   1920
         TabIndex        =   6
         Top             =   0
         Width           =   1215
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Cancel"
         Height          =   420
         Left            =   1920
         TabIndex        =   7
         Top             =   0
         Width           =   1215
      End
   End
   Begin VB.Timer Timer1 
      Interval        =   400
      Left            =   960
      Top             =   3480
   End
   Begin MSAdodcLib.Adodc datPrimaryRS 
      Height          =   330
      Left            =   1200
      Top             =   3240
      Visible         =   0   'False
      Width           =   6255
      _ExtentX        =   11033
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
      Connect         =   $"Connection_Master.frx":55B4
      OLEDBString     =   $"Connection_Master.frx":5736
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   $"Connection_Master.frx":58B8
      Caption         =   " "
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
      BackColor       =   &H00FF00FF&
      Caption         =   "Connection Master"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   375
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   6495
   End
End
Attribute VB_Name = "Connection_Master"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdCancel_Click()
  datPrimaryRS.Recordset.CancelUpdate
  cmdAdd.Visible = True
  'cmdDelete.Visible = True
  cmdRefresh.Visible = True
  cmdClose.Visible = True
  cmdEdit.Visible = True
  Command1.Enabled = True
  Command2.Enabled = True
End Sub

Private Sub cmdEdit_Click()
  cmdAdd.Visible = False
  cmdDelete.Visible = False
  cmdRefresh.Visible = False
  cmdClose.Visible = False
  cmdEdit.Visible = False
  Command1.Enabled = False
  Command2.Enabled = False
End Sub


Private Sub Command1_Click()
   If datPrimaryRS.Recordset.RecordCount > 0 And datPrimaryRS.Recordset.EOF = False Then
     datPrimaryRS.Recordset.MoveNext
      If datPrimaryRS.Recordset.EOF = True Then
         datPrimaryRS.Recordset.MoveLast
      End If
   End If
   
End Sub

Private Sub Command2_Click()
   If datPrimaryRS.Recordset.RecordCount > 0 And datPrimaryRS.Recordset.BOF = False Then
       datPrimaryRS.Recordset.MovePrevious
       If datPrimaryRS.Recordset.BOF = True Then
          cmdRefresh_Click
       End If
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
  Screen.MousePointer = vbDefault
End Sub

Private Sub datPrimaryRS_Error(ByVal ErrorNumber As Long, Description As String, ByVal Scode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, fCancelDisplay As Boolean)
  'This is where you would put error handling code
  'If you want to ignore errors, comment out the next line
  'If you want to trap them, add code here to handle them
  MsgBox "Data error event hit err:" & Description
End Sub

Private Sub datPrimaryRS_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
  'This will display the current record position for this recordset
  datPrimaryRS.Caption = "Record: " & CStr(datPrimaryRS.Recordset.AbsolutePosition)
End Sub

Private Sub datPrimaryRS_WillChangeRecord(ByVal adReason As ADODB.EventReasonEnum, ByVal cRecords As Long, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
  'This is where you put validation code
  'This event gets called when the following actions occur
  Dim bCancel As Boolean

  Select Case adReason
  Case adRsnAddNew
  Case adRsnClose
  Case adRsnDelete
  Case adRsnFirstChange
  Case adRsnMove
  Case adRsnRequery
  Case adRsnResynch
  Case adRsnUndoAddNew
  Case adRsnUndoDelete
  Case adRsnUndoUpdate
  Case adRsnUpdate
  End Select

  If bCancel Then adStatus = adStatusCancel
End Sub

Private Sub cmdAdd_Click()
  On Error GoTo AddErr
  cmdRefresh_Click
  Dim sql As String
  If datPrimaryRS.Recordset.RecordCount > 0 Then
     datPrimaryRS.Recordset.MoveLast
     datPrimaryRS.Recordset.AddNew
     sql = "SELECT max(val(mid(Connection_ID,2,len(Connection_ID)-1))) FROM Connection_Master "
     Adodc1.Recordset.Close
     Adodc1.Recordset.Open sql, Adodc1.ConnectionString, adOpenDynamic, adLockOptimistic
     Text1.Refresh
     Text1.Text = Adodc1.Recordset.Fields("Expr1000")
     txtFields(0).Text = "C" + CStr((Val(Text1.Text) + 1))
     txtFields(1).Text = CStr((Val(Text1.Text) + 1))
  Else
     datPrimaryRS.Recordset.AddNew
     txtFields(0).Text = "C1"
     txtFields(1).Text = "1"
  End If
  
  cmdAdd.Visible = False
  cmdDelete.Visible = False
  cmdRefresh.Visible = False
  cmdClose.Visible = False
  cmdEdit.Visible = False
  Command1.Enabled = False
  Command2.Enabled = False
  
  Exit Sub
AddErr:
  MsgBox err.Description
End Sub

Private Sub cmdDelete_Click()
  On Error GoTo DeleteErr
  With datPrimaryRS.Recordset
    .Delete
    .MoveNext
    If .EOF Then .MoveLast
  End With
  Exit Sub
DeleteErr:
  MsgBox err.Description
End Sub

Private Sub cmdRefresh_Click()
  'This is only needed for multi user apps
  On Error GoTo RefreshErr
  datPrimaryRS.Refresh
  'MsgBox " Add Record Successfully"
  Exit Sub
RefreshErr:
  MsgBox err.Description
End Sub

Private Sub cmdUpdate_Click()
  On Error GoTo UpdateErr
  cmdAdd.Visible = True
  'cmdDelete.Visible = True
  cmdRefresh.Visible = True
  cmdClose.Visible = True
  cmdEdit.Visible = True
  datPrimaryRS.Recordset.UpdateBatch adAffectCurrent
  cmdRefresh_Click
  Command1.Enabled = True
  Command2.Enabled = True
  Exit Sub
UpdateErr:
  MsgBox err.Description
End Sub

Private Sub cmdClose_Click()
  Unload Me
End Sub


