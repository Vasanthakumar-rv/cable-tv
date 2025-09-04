VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form Subscriber_Details1 
   BackColor       =   &H00FFC0FF&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6615
   ClientLeft      =   1095
   ClientTop       =   45
   ClientWidth     =   8730
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6615
   ScaleWidth      =   8730
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame3 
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
      Height          =   1815
      Left            =   120
      TabIndex        =   10
      Top             =   2190
      Width           =   8535
      Begin MSDataGridLib.DataGrid DG1 
         Bindings        =   "Sudscribe_Details1.frx":0000
         Height          =   1575
         Left            =   120
         TabIndex        =   11
         Top             =   120
         Width           =   8295
         _ExtentX        =   14631
         _ExtentY        =   2778
         _Version        =   393216
         AllowUpdate     =   0   'False
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   7
         BeginProperty Column00 
            DataField       =   "subscriber_no"
            Caption         =   "subscriber_no"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "bill_date"
            Caption         =   "bill_date"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column02 
            DataField       =   "month"
            Caption         =   "month"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column03 
            DataField       =   "Amount_payable"
            Caption         =   "Amount_payable"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "Amount_paid"
            Caption         =   "Amount_paid"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column05 
            DataField       =   "due_Amount"
            Caption         =   "due_Amount"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column06 
            DataField       =   "bill_no"
            Caption         =   "bill_no"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
               Object.Visible         =   0   'False
               ColumnWidth     =   1140.095
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   1739.906
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1230.236
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   1484.787
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   1305.071
            EndProperty
            BeginProperty Column05 
               ColumnWidth     =   1019.906
            EndProperty
            BeginProperty Column06 
               ColumnWidth     =   1140.095
            EndProperty
         EndProperty
      End
      Begin MSAdodcLib.Adodc Adodc4 
         Height          =   375
         Left            =   3120
         Top             =   960
         Visible         =   0   'False
         Width           =   2655
         _ExtentX        =   4683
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
         RecordSource    =   "connection_master"
         Caption         =   "connection_master"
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
      Begin VB.TextBox Text1 
         DataSource      =   "Adodc4"
         Height          =   285
         Left            =   5160
         TabIndex        =   38
         Text            =   "Text1"
         Top             =   960
         Visible         =   0   'False
         Width           =   150
      End
      Begin MSAdodcLib.Adodc Adodc5 
         Height          =   330
         Left            =   1800
         Top             =   720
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
         RecordSource    =   "subscriber_details"
         Caption         =   "Adodc5"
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
      Begin VB.TextBox Text2 
         DataSource      =   "Adodc5"
         Height          =   285
         Left            =   3120
         TabIndex        =   39
         Text            =   "Text2"
         Top             =   720
         Visible         =   0   'False
         Width           =   150
      End
   End
   Begin VB.CommandButton cmdNext 
      Height          =   375
      Left            =   7320
      Picture         =   "Sudscribe_Details1.frx":0015
      Style           =   1  'Graphical
      TabIndex        =   43
      Top             =   6030
      UseMaskColor    =   -1  'True
      Width           =   465
   End
   Begin VB.CommandButton cmdLast 
      Height          =   375
      Left            =   7800
      Picture         =   "Sudscribe_Details1.frx":0357
      Style           =   1  'Graphical
      TabIndex        =   42
      Top             =   6030
      UseMaskColor    =   -1  'True
      Width           =   465
   End
   Begin VB.CommandButton cmdFirst 
      Height          =   375
      Left            =   480
      Picture         =   "Sudscribe_Details1.frx":0699
      Style           =   1  'Graphical
      TabIndex        =   41
      Top             =   6030
      UseMaskColor    =   -1  'True
      Width           =   465
   End
   Begin VB.CommandButton cmdPrevious 
      Height          =   375
      Left            =   945
      Picture         =   "Sudscribe_Details1.frx":09DB
      Style           =   1  'Graphical
      TabIndex        =   40
      Top             =   6030
      UseMaskColor    =   -1  'True
      Width           =   465
   End
   Begin VB.Frame Frame4 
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
      Height          =   1815
      Left            =   120
      TabIndex        =   20
      Top             =   4080
      Width           =   8535
      Begin VB.Frame Frame2 
         BackColor       =   &H008080FF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   1.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1575
         Left            =   120
         TabIndex        =   21
         Top             =   120
         Width           =   8295
         Begin VB.ComboBox Combo3 
            DataSource      =   "Adodc3"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            ItemData        =   "Sudscribe_Details1.frx":0D1D
            Left            =   6000
            List            =   "Sudscribe_Details1.frx":0D45
            TabIndex        =   36
            Top             =   155
            Visible         =   0   'False
            Width           =   1815
         End
         Begin VB.TextBox txtFields 
            DataField       =   "bill_no"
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
            Index           =   6
            Left            =   1920
            Locked          =   -1  'True
            TabIndex        =   28
            Top             =   240
            Width           =   1815
         End
         Begin VB.TextBox txtFields 
            DataField       =   "due_Amount"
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
            Index           =   5
            Left            =   6000
            Locked          =   -1  'True
            TabIndex        =   27
            Top             =   1125
            Width           =   1815
         End
         Begin VB.TextBox txtFields 
            DataField       =   "Amount_paid"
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
            Index           =   4
            Left            =   6000
            Locked          =   -1  'True
            TabIndex        =   26
            Top             =   795
            Width           =   1815
         End
         Begin VB.TextBox txtFields 
            DataField       =   "Amount_payable"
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
            Left            =   6000
            Locked          =   -1  'True
            TabIndex        =   25
            Top             =   480
            Width           =   1815
         End
         Begin VB.TextBox txtFields 
            DataField       =   "month"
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
            Left            =   6000
            Locked          =   -1  'True
            TabIndex        =   24
            Top             =   165
            Width           =   1815
         End
         Begin VB.TextBox txtFields 
            DataField       =   "subscriber_no"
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
            Left            =   1920
            Locked          =   -1  'True
            TabIndex        =   22
            Top             =   600
            Width           =   1815
         End
         Begin MSComCtl2.DTPicker DTPicker1 
            Height          =   285
            Left            =   1920
            TabIndex        =   37
            Top             =   915
            Visible         =   0   'False
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   503
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   106299393
            CurrentDate     =   37522
         End
         Begin VB.TextBox txtFields 
            DataField       =   "bill_date"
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
            Left            =   1920
            Locked          =   -1  'True
            TabIndex        =   23
            Top             =   915
            Width           =   1815
         End
         Begin VB.Label lblLabels 
            Caption         =   "Bill No:"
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
            Index           =   6
            Left            =   360
            TabIndex        =   35
            Top             =   240
            Width           =   1575
         End
         Begin VB.Label lblLabels 
            Caption         =   "Due Amount:"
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
            Index           =   5
            Left            =   4200
            TabIndex        =   34
            Top             =   1125
            Width           =   1455
         End
         Begin VB.Label lblLabels 
            Caption         =   "Amount Paid:"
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
            Index           =   4
            Left            =   4200
            TabIndex        =   33
            Top             =   795
            Width           =   1455
         End
         Begin VB.Label lblLabels 
            Caption         =   "Amount Payable:"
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
            Left            =   4200
            TabIndex        =   32
            Top             =   480
            Width           =   1455
         End
         Begin VB.Label lblLabels 
            Caption         =   "Month:"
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
            Left            =   4200
            TabIndex        =   31
            Top             =   165
            Width           =   1335
         End
         Begin VB.Label lblLabels 
            Caption         =   "Bill Date:"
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
            TabIndex        =   30
            Top             =   915
            Width           =   1335
         End
         Begin VB.Label lblLabels 
            Caption         =   "Subscriber No:"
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
            TabIndex        =   29
            Top             =   600
            Width           =   1335
         End
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H008080FF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   1.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1640
      Left            =   120
      TabIndex        =   12
      Top             =   480
      Width           =   8535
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
         ItemData        =   "Sudscribe_Details1.frx":0D85
         Left            =   3480
         List            =   "Sudscribe_Details1.frx":0D87
         Sorted          =   -1  'True
         TabIndex        =   14
         Top             =   480
         Width           =   3135
      End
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
         Height          =   1035
         Left            =   6720
         TabIndex        =   13
         Top             =   480
         Width           =   1695
      End
      Begin MSDataListLib.DataList DataList1 
         Bindings        =   "Sudscribe_Details1.frx":0D89
         DataSource      =   "Adodc2"
         Height          =   1035
         Left            =   120
         TabIndex        =   15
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
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         BackColor       =   &H0080C0FF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Subscriber No"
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
         Left            =   6720
         TabIndex        =   18
         Top             =   120
         Width           =   1695
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackColor       =   &H0080C0FF&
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
         Left            =   3480
         TabIndex        =   17
         Top             =   120
         Width           =   3135
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H0080C0FF&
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
         Left            =   120
         TabIndex        =   16
         Top             =   120
         Width           =   3255
      End
   End
   Begin VB.Timer Timer1 
      Interval        =   400
      Left            =   120
      Top             =   2160
   End
   Begin VB.PictureBox picStatBox 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   300
      Left            =   1920
      ScaleHeight     =   300
      ScaleWidth      =   5010
      TabIndex        =   0
      Top             =   6840
      Width           =   5010
      Begin VB.Label lblStatus 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Left            =   720
         TabIndex        =   1
         Top             =   0
         Width           =   3360
      End
   End
   Begin MSAdodcLib.Adodc Adodc3 
      Height          =   330
      Left            =   600
      Top             =   3120
      Visible         =   0   'False
      Width           =   2655
      _ExtentX        =   4683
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
      RecordSource    =   "subscriber_details"
      Caption         =   "subscriber_details"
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
      Left            =   600
      Top             =   3480
      Visible         =   0   'False
      Width           =   2655
      _ExtentX        =   4683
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
      RecordSource    =   "Subscriber_Master"
      Caption         =   "Subscriber_Master"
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
   Begin MSAdodcLib.Adodc Adodc2 
      Height          =   330
      Left            =   3240
      Top             =   3480
      Visible         =   0   'False
      Width           =   2655
      _ExtentX        =   4683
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
      RecordSource    =   "Select distinct(Subscriber_Zone) from Subscriber_Master order by Subscriber_Zone"
      Caption         =   "Subscriber_Zone"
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
      BackColor       =   &H80000001&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   1440
      ScaleHeight     =   375
      ScaleWidth      =   5715
      TabIndex        =   2
      Top             =   6030
      Width           =   5715
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Close"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   4675
         TabIndex        =   7
         Top             =   0
         Width           =   1095
      End
      Begin VB.CommandButton cmdReceipt 
         Caption         =   "&Receipt"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3521
         TabIndex        =   6
         Top             =   0
         Width           =   1095
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "&Delete"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2367
         TabIndex        =   5
         Top             =   0
         Width           =   1095
      End
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Update"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   59
         TabIndex        =   8
         Top             =   0
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "&Edit"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1213
         TabIndex        =   4
         Top             =   0
         Width           =   1095
      End
      Begin VB.CommandButton cmdCancel 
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
         Height          =   375
         Left            =   1213
         TabIndex        =   9
         Top             =   0
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "&Add"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   59
         TabIndex        =   3
         Top             =   0
         Width           =   1095
      End
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   375
      Left            =   0
      TabIndex        =   19
      Top             =   0
      Width           =   8775
   End
End
Attribute VB_Name = "Subscriber_Details1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim WithEvents adoPrimaryRS As Recordset
Attribute adoPrimaryRS.VB_VarHelpID = -1
Dim mbChangedByCode As Boolean
Dim mvBookMark As Variant
Dim mbEditFlag As Boolean
Dim mbAddNewFlag As Boolean
Dim mbDataChanged As Boolean
Dim cnn As New ADODB.Connection
Dim cnn1 As New ADODB.Connection
Dim str, s_no, s_id, s_Month(12), c_no, eFind As String
Dim Due As Integer

Private Sub Combo3_Change()
   txtFields(2).Text = Combo3.Text
End Sub

Private Sub Combo3_Click()
   txtFields(2).Text = Combo3.Text
End Sub

Private Sub DataList1_Click()
  Dim cltr As String
  Dim p_id As String
  List1.Clear
  List2.Clear
  cltr = DataList1.Text
  Adodc1.Refresh
  Dim ss1 As String
  ss1 = "select  distinct subscriber_name,Subscriber_Zone from subscriber_MASTER where  subscriber_ZONE ='" + DataList1.Text + "'"
  Adodc1.Recordset.Close
  Adodc1.Recordset.Open ss1, Adodc2.ConnectionString, adOpenDynamic 'adLockOptimistic
  cnn.Execute ss1$
  'MsgBox Adodc1.Recordset.RecordCount
   
  While Not Adodc1.Recordset.EOF
   If Adodc1.Recordset.Fields("Subscriber_Zone") = cltr Then
     p_id = Adodc1.Recordset.Fields("Subscriber_Name")
     List1.AddItem p_id
   End If
   Adodc1.Recordset.MoveNext
  Wend
  

End Sub



Private Sub DTPicker1_Change()
  txtFields(1).Text = DTPicker1.Value
End Sub

Private Sub DTPicker1_Click()
  txtFields(1).Text = DTPicker1.Value
End Sub

Private Sub Form_Load()
  Dim db As Connection
  Set db = New Connection
  db.CursorLocation = adUseClient
  db.Open "PROVIDER=MSDASQL;dsn=NewCable;uid=;pwd=;"

  Set adoPrimaryRS = New Recordset
  adoPrimaryRS.Open "select subscriber_no,bill_date,month,Amount_payable,Amount_paid,due_Amount,bill_no from subscriber_details", db, adOpenStatic, adLockOptimistic

  Dim oText As TextBox
  'Bind the text boxes to the data provider
  For Each oText In Me.txtFields
    Set oText.DataSource = adoPrimaryRS
  Next
  
  cnn1.Open "dsn=NewCable"
  str = "select  *  from subscriber_docket_details where  subscriber_No ='" + List2.Text + "'"
  Adodc3.Recordset.Close
  Adodc3.Recordset.Open str, Adodc3.ConnectionString, adOpenDynamic 'adLockOptimistic
  
  cnn.Open "dsn=NewCable"
  Dim sql As String
  sql = "select  *  from subscriber_MASTER where  subscriber_ZONE ='" + DataList1.Text + "'"
  Adodc1.Recordset.Close
  Adodc1.Recordset.Open sql, Adodc1.ConnectionString, adOpenDynamic 'adLockOptimistic
   'MsgBox Adodc1.Recordset.RecordCount
  mbDataChanged = False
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
 ' DTPicker1.Value = Date
  eFind = " "
  adoPrimaryRS.Find "subscriber_no = '" & eFind & "'"
End Sub



Private Sub Form_Resize()
  On Error Resume Next
  'lblStatus.Width = Me.Width - 1500
  'cmdNext.Left = lblStatus.Width + 700
  'cmdLast.Left = cmdNext.Left + 340
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
  If mbEditFlag Or mbAddNewFlag Then Exit Sub

  Select Case KeyCode
    Case vbKeyEscape
      cmdClose_Click
    Case vbKeyEnd
      cmdLast_Click
    Case vbKeyHome
      cmdFirst_Click
    Case vbKeyUp, vbKeyPageUp
      If Shift = vbCtrlMask Then
        cmdFirst_Click
      Else
        cmdPrevious_Click
      End If
    Case vbKeyDown, vbKeyPageDown
      If Shift = vbCtrlMask Then
        cmdLast_Click
      Else
        cmdNext_Click
      End If
  End Select
End Sub

Private Sub Form_Unload(Cancel As Integer)
  Screen.MousePointer = vbDefault
End Sub

Private Sub adoPrimaryRS_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
  'This will display the current record position for this recordset
  lblStatus.Caption = "Record: " & CStr(adoPrimaryRS.AbsolutePosition)
End Sub

Private Sub adoPrimaryRS_WillChangeRecord(ByVal adReason As ADODB.EventReasonEnum, ByVal cRecords As Long, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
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
  'On Error GoTo AddErr
  Due = 0
  If s_id = "" Then
    MsgBox "Please First Choose an Subscriber No Above, Then Click Add", vbInformation + vbOKOnly, "Employee Information"
    Exit Sub
  Else
    'MsgBox "Add Record of Subscriber Code: " + s_id '+ " of Subscriber Name: " + DataList1.Text
  End If
  
  With adoPrimaryRS
    If .RecordCount > 0 Then
       .MoveFirst
    End If
    If Not (.BOF And .EOF) Then
      mvBookMark = .Bookmark
    End If
    .MoveLast
    .AddNew
    lblStatus.Caption = "Add record"
    mbAddNewFlag = True
    SetButtons False
  End With
  
  '*******************Calculate Due
  If Adodc3.Recordset.RecordCount > 0 Then
     Adodc3.Recordset.MoveLast
     Due = Adodc3.Recordset.Fields("due_amount")
  End If
     
  ss1$ = "select  *  from subscriber_MASTER where  subscriber_name ='" + Trim(List1.Text) + "'"
  Adodc1.Recordset.Close
  Adodc1.Recordset.Open ss1$, Adodc1.ConnectionString, adOpenDynamic 'adLockOptimistic
  cnn.Execute ss1$
  If Adodc1.Recordset.RecordCount > 0 Then
    Adodc1.Recordset.MoveFirst
    While Not Adodc1.Recordset.EOF
      If Trim(Adodc1.Recordset.Fields("subscriber_no")) = Trim(s_id) Then
         c_no = Adodc1.Recordset.Fields("Connection_Id")
      End If
      Adodc1.Recordset.MoveNext
    Wend
  End If
  
  
  ss1$ = "Select * From Connection_Master Where trim(Connection_Id)='" + Trim(c_no) + "'"
  Adodc4.Recordset.Close
  Adodc4.Recordset.Open ss1$, Adodc4.ConnectionString, adOpenDynamic
  cnn.Execute ss1$
  Due = Due + Adodc4.Recordset.Fields("Connection_Amount")
  txtFields(3).Text = Due
  '*************************end Calculate Due
  
  '***********Calculate Bill No
  ss1$ = "SELECT max(val(mid(bill_No,2,len(bill_No)-1))) FROM subscriber_Details  "
  Adodc5.Recordset.Close
  Adodc5.Recordset.Open ss1$, Adodc5.ConnectionString, adOpenDynamic 'adLockOptimistic
  'cnn.Execute ss1$
  txtFields(6).Text = "B" + CStr((Val(Adodc5.Recordset.Fields("Expr1000")) + 1))
  '************************
  
  txtFields(0).Text = s_id
  Combo3.Text = s_Month(Month(Date) - 1)
  txtFields(2).Text = Combo3.Text
  DTPicker1.Value = Date
  txtFields(1).Text = DTPicker1.Value
  Exit Sub
AddErr:
  MsgBox err.Description
End Sub

Private Sub cmdDelete_Click()
  On Error GoTo DeleteErr
  With adoPrimaryRS
    .Delete
    .MoveNext
    If .EOF Then .MoveLast
  End With
  Exit Sub
DeleteErr:
  MsgBox err.Description
End Sub

Private Sub cmdReceipt_Click()
  On Error GoTo RefreshErr
  Receipt.Show
  Exit Sub
RefreshErr:
  MsgBox err.Description
End Sub

Private Sub cmdEdit_Click()
  On Error GoTo EditErr

  lblStatus.Caption = "Edit record"
  mbEditFlag = True
  SetButtons False
  Combo3.Text = txtFields(2).Text
  DTPicker1.Value = txtFields(1).Text
  Exit Sub

EditErr:
  MsgBox err.Description
End Sub
Private Sub cmdCancel_Click()
  On Error Resume Next

  SetButtons True
  mbEditFlag = False
  mbAddNewFlag = False
  adoPrimaryRS.CancelUpdate
  If mvBookMark > 0 Then
    adoPrimaryRS.Bookmark = mvBookMark
  Else
    adoPrimaryRS.MoveFirst
  End If
  mbDataChanged = False
  eFind = " "
  adoPrimaryRS.Find "subscriber_no = '" & eFind & "'"
End Sub

Private Sub cmdUpdate_Click()
  On Error GoTo UpdateErr

  adoPrimaryRS.UpdateBatch adAffectAll

  If mbAddNewFlag Then
    adoPrimaryRS.MoveLast              'move to the new record
  End If

  mbEditFlag = False
  mbAddNewFlag = False
  SetButtons True
  mbDataChanged = False
  eFind = " "
  adoPrimaryRS.Find "subscriber_no = '" & eFind & "'"
  Exit Sub
UpdateErr:
  MsgBox err.Description
End Sub

Private Sub cmdClose_Click()
  Unload Me
End Sub

Private Sub cmdFirst_Click()
  On Error GoTo GoFirstError

  adoPrimaryRS.MoveFirst
  mbDataChanged = False

  Exit Sub

GoFirstError:
  MsgBox err.Description
End Sub

Private Sub cmdLast_Click()
  On Error GoTo GoLastError

  adoPrimaryRS.MoveLast
  mbDataChanged = False

  Exit Sub

GoLastError:
  MsgBox err.Description
End Sub

Private Sub cmdNext_Click()
  On Error GoTo GoNextError

  If Not adoPrimaryRS.EOF Then adoPrimaryRS.MoveNext
  If adoPrimaryRS.EOF And adoPrimaryRS.RecordCount > 0 Then
    Beep
     'moved off the end so go back
    adoPrimaryRS.MoveLast
  End If
  'show the current record
  mbDataChanged = False

  Exit Sub
GoNextError:
  MsgBox err.Description
End Sub

Private Sub cmdPrevious_Click()
  On Error GoTo GoPrevError

  If Not adoPrimaryRS.BOF Then adoPrimaryRS.MovePrevious
  If adoPrimaryRS.BOF And adoPrimaryRS.RecordCount > 0 Then
    Beep
    'moved off the end so go back
    adoPrimaryRS.MoveFirst
  End If
  'show the current record
  mbDataChanged = False

  Exit Sub

GoPrevError:
  MsgBox err.Description
End Sub

Private Sub SetButtons(bVal As Boolean)
  cmdAdd.Visible = bVal
  cmdEdit.Visible = bVal
  cmdUpdate.Visible = Not bVal
  cmdCancel.Visible = Not bVal
  cmdDelete.Visible = bVal
  cmdClose.Visible = bVal
  cmdReceipt.Visible = bVal
  cmdNext.Enabled = bVal
  cmdFirst.Enabled = bVal
  cmdLast.Enabled = bVal
  cmdPrevious.Enabled = bVal
  Combo3.Visible = Not bVal
  DTPicker1.Visible = Not bVal
  txtFields(4).Locked = bVal
End Sub

Private Sub List1_Click()
   Dim cltr As String
  Dim s_id As String
  List2.Clear
  cltr = List1.Text
  Adodc1.Refresh
  Dim ss1 As String
  ss1 = "select  *  from subscriber_MASTER where  subscriber_name ='" + List1.Text + "'"
  Adodc1.Recordset.Close
  Adodc1.Recordset.Open ss1, Adodc1.ConnectionString, adOpenDynamic 'adLockOptimistic
  cnn.Execute ss1$
  'MsgBox Adodc1.Recordset.RecordCount
   
  While Not Adodc1.Recordset.EOF
   If Adodc1.Recordset.Fields("Subscriber_name") = cltr Then
     s_id = Adodc1.Recordset.Fields("Subscriber_No")
     List2.AddItem s_id
    End If
   Adodc1.Recordset.MoveNext
  Wend
  If Adodc1.Recordset.RecordCount = 1 Then
     s_no = s_id
     List2_Click
  Else
     s_no = ""
  End If
  
End Sub

Private Sub List2_Click()
   If s_no = "" Then
       s_no = List2.Text
   End If
   Dim date1 As Date
   'date1 = Date
   str = "select * from subscriber_details where  trim(subscriber_no) ='" + s_no + "' order by (day(bill_date)+ (month(bill_date)*30) + (year(bill_date) * 365)) "
   Adodc3.Recordset.Close
   Adodc3.Recordset.Open str, Adodc3.ConnectionString, adOpenDynamic 'adLockOptimistic
   DG1.ClearFields
   DG1.ReBind
   DG1.Columns(0).Visible = False
   DG1.Columns(1).Width = 1200
   DG1.Columns(2).Width = 950
   DG1.Columns(3).Width = 1530
   DG1.Columns(4).Width = 1340
   DG1.Columns(5).Width = 1640
   DG1.Columns(6).Width = 1340
   s_id = s_no
   s_no = ""

End Sub


Private Sub txtFields_Change(Index As Integer)
  txtFields(5).Text = Val(txtFields(3).Text) - Val(txtFields(4).Text)
End Sub
