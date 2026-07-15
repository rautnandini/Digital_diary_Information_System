VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form Frmreport 
   ClientHeight    =   11070
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   19890
   LinkTopic       =   "Form2"
   ScaleHeight     =   11070
   ScaleWidth      =   19890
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
      Height          =   615
      Left            =   360
      TabIndex        =   19
      Top             =   360
      Width           =   1335
   End
   Begin VB.CommandButton cmdprint 
      Caption         =   "Print"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   16680
      TabIndex        =   18
      Top             =   9120
      Width           =   1455
   End
   Begin MSComDlg.CommonDialog Comdilog 
      Left            =   17880
      Top             =   7440
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   0  'None
      Height          =   1575
      Left            =   0
      TabIndex        =   5
      Top             =   10440
      Width           =   23175
      Begin VB.Label Label6 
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
         Index           =   1
         Left            =   6720
         TabIndex        =   6
         Top             =   360
         Width           =   9735
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   0  'None
      Height          =   1575
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   23415
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Guided By:- Shweta Uplenchwar"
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
         TabIndex        =   4
         Top             =   1080
         Width           =   3735
      End
      Begin VB.Label Label5 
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
         Index           =   1
         Left            =   7320
         TabIndex        =   3
         Top             =   240
         Width           =   10695
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "SEARCH"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   12840
      TabIndex        =   1
      Top             =   2760
      Width           =   2415
   End
   Begin VB.ComboBox Combooo 
      Height          =   315
      Left            =   8280
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   2880
      Width           =   3735
   End
   Begin VB.Label Lblremainders 
      Height          =   495
      Left            =   9600
      TabIndex        =   17
      Top             =   6120
      Width           =   6135
   End
   Begin VB.Label Lblevents 
      Height          =   495
      Left            =   9600
      TabIndex        =   16
      Top             =   4200
      Width           =   6135
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   " Search By Date and Time"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   7200
      TabIndex        =   15
      Top             =   1680
      Width           =   12255
   End
   Begin VB.Image Imggg 
      Height          =   2175
      Left            =   16200
      Stretch         =   -1  'True
      Top             =   4920
      Width           =   3255
   End
   Begin VB.Label Label3 
      BackColor       =   &H00C0FFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "Meetings"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Index           =   4
      Left            =   4800
      TabIndex        =   14
      Top             =   5040
      Width           =   2895
   End
   Begin VB.Label Label3 
      BackColor       =   &H00C0FFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "Events"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Index           =   3
      Left            =   4800
      TabIndex        =   13
      Top             =   4200
      Width           =   2895
   End
   Begin VB.Label Label3 
      BackColor       =   &H00C0FFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "Remainders"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Index           =   0
      Left            =   4800
      TabIndex        =   12
      Top             =   6120
      Width           =   2895
   End
   Begin VB.Label Label3 
      BackColor       =   &H00C0FFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "Time and Date"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Index           =   1
      Left            =   4680
      TabIndex        =   11
      Top             =   8160
      Width           =   6495
   End
   Begin VB.Label Label3 
      BackColor       =   &H00C0FFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "Routine"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Index           =   2
      Left            =   4800
      TabIndex        =   10
      Top             =   7080
      Width           =   2775
   End
   Begin VB.Label Lbltime 
      Height          =   495
      Left            =   9600
      TabIndex        =   9
      Top             =   8160
      Width           =   6135
   End
   Begin VB.Label Lblroutine 
      Height          =   495
      Left            =   9600
      TabIndex        =   8
      Top             =   7200
      Width           =   6135
   End
   Begin VB.Label Lblmeetings 
      Height          =   495
      Left            =   9600
      TabIndex        =   7
      Top             =   5160
      Width           =   6135
   End
   Begin VB.Image Imaggg 
      Height          =   9600
      Left            =   0
      Picture         =   "Frmreport.frx":0000
      Stretch         =   -1  'True
      Top             =   1800
      Width           =   23415
   End
End
Attribute VB_Name = "Frmreport"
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
Frmreport.Hide
Frmadminmodule.Show

End Sub

Private Sub cmdprint_Click()
PrintForm

End Sub

Private Sub Command1_Click()
Dim vTxtID As Date
vTxtID = Combooo.Text
sqlQuery = "SELECT * FROM tblname WHERE date_time='" & vTxtID & "';"

'MsgBox sqlQuery
conn.Open
    ors.Open sqlQuery, conn, adOpenForwardOnly, adLockReadOnly
    If ors.EOF = True Then
     Lblevents.Caption = "Record Not Found"
     Lblmeetings.Caption = "Record Not Found"
     Lblremainders.Caption = "Record Not Found"
     Lblroutine.Caption = "Record Not Found"
     Lbltime.Caption = "Record Not Found"
     
    Else
     vevent = ors.Fields("events").Value
     vmeetings = ors.Fields("meetings").Value
     vremainnders = ors.Fields("remainders").Value
     vroutine = ors.Fields("Routine").Value
     vtime = ors.Fields("date_time").Value
     vimagedata = ors.Fields("imgg").GetChunk(ors.Fields("imgg").ActualSize)
     
     Lblevents = vevent
     Lblmeetings = vmeetings
     Lblremainders = vremainnders
     Lblroutine = vroutine
     Lbltime = vtime
     Imggg.Picture = LoadPicture(vimagedata)
     
     
    End If
  
conn.Close
Lblevents.Caption = ""
Lblmeetings.Caption = ""
Lblremainders.Caption = ""
Lblroutine.Caption = ""
Lbltime.Caption = ""
Combooo.Text = ""
End Sub

Private Sub Command2_Click(Index As Integer)
Frmreport.Hide
FrmHome.Show

End Sub

Private Sub Form_Load()
conn = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\" & "\database\rd.mdb;Persist Security Info=False"


sqlQuery = "SELECT * FROM tblname;"

conn.Open
       ors.Open sqlQuery, conn, adOpenForwardOnly, adLockReadOnly
  Do Until ors.EOF
    If Not IsNull(ors.Fields("date_time").Value) Then
        vtime = ors.Fields("date_time").Value
        Combooo.AddItem vtime
    End If
    ors.MoveNext
Loop


  
conn.Close
End Sub
