VERSION 5.00
Begin VB.Form Frmdelete 
   Caption         =   "frmdelete"
   ClientHeight    =   10110
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   19230
   LinkTopic       =   "Form2"
   ScaleHeight     =   10110
   ScaleWidth      =   19230
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.CommandButton cmdback 
      Caption         =   "Back"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   17.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   840
      TabIndex        =   8
      Top             =   8520
      Width           =   1455
   End
   Begin VB.CommandButton cmddlt 
      Caption         =   "Delete"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   510
      Left            =   12120
      TabIndex        =   6
      Top             =   2520
      Width           =   2415
   End
   Begin VB.ComboBox Combodelte 
      Height          =   315
      Left            =   7080
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   2640
      Width           =   3735
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   0  'None
      Height          =   1575
      Left            =   0
      TabIndex        =   3
      Top             =   10680
      Width           =   23055
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "DESIGN AND DEVELOPED BY NANDINI R. RAUT"
         BeginProperty Font 
            Name            =   "Segoe Script"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Index           =   0
         Left            =   6720
         TabIndex        =   4
         Top             =   360
         Width           =   9735
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   0  'None
      Caption         =   "EventsEvents"
      Height          =   1575
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   23415
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Guided By:- Smita Patil"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   18960
         TabIndex        =   2
         Top             =   1080
         Width           =   3735
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "DIGITAL DIARY INFORMATION SYSTEM"
         BeginProperty Font 
            Name            =   "Segoe Script"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1215
         Left            =   6000
         TabIndex        =   1
         Top             =   480
         Width           =   10695
      End
   End
   Begin VB.Label Lbldlt 
      Height          =   495
      Left            =   7080
      TabIndex        =   7
      Top             =   4320
      Width           =   3735
   End
   Begin VB.Image Image1 
      Height          =   11280
      Left            =   -240
      Picture         =   "Frmdelete.frx":0000
      Stretch         =   -1  'True
      Top             =   -1200
      Width           =   23055
   End
End
Attribute VB_Name = "Frmdelete"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim conn As New ADODB.Connection
Dim ors As New ADODB.Recordset
 
Dim sqlQuery, vID, vevent, vmeetings, vremainnders, vroutine, vtime As String
Dim vimagedata() As Byte


Private Sub cmdback_Click()
Frmadminmodule.Show
Frmdelete.Hide
End Sub

Private Sub cmddlt_Click()
Dim vTxtID As Date
vTxtID = Combodelte.Text
sqlQuery = "DELETE * FROM tblname WHERE date_time='" & vTxtID & "';"

conn.Open
conn.Execute sqlQuery
conn.Close
'MsgBox "Data Deleted"
Lbldlt.Caption = "record deleted successfully"
End Sub

Private Sub Form_Load()
conn = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\" & "\database\rd.mdb;Persist Security Info=False"


sqlQuery = "SELECT * FROM tblname;"

conn.Open
       ors.Open sqlQuery, conn, adOpenForwardOnly, adLockReadOnly
  Do Until ors.EOF
    If Not IsNull(ors.Fields("date_time").Value) Then
        vtime = ors.Fields("date_time").Value
        Combodelte.AddItem vtime
    End If
    ors.MoveNext
Loop


  
conn.Close
End Sub
