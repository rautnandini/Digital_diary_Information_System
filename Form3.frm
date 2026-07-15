VERSION 5.00
Begin VB.Form FrmSearch 
   Caption         =   "frmsearch"
   ClientHeight    =   9390
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   9960
   LinkTopic       =   "Form3"
   ScaleHeight     =   12375
   ScaleWidth      =   22800
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.TextBox txttime 
      Height          =   375
      Left            =   11160
      TabIndex        =   18
      Top             =   7920
      Width           =   2415
   End
   Begin VB.TextBox txtroutine 
      Height          =   375
      Left            =   11040
      TabIndex        =   16
      Top             =   7080
      Width           =   2655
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
      Left            =   14040
      TabIndex        =   14
      Top             =   3120
      Width           =   2415
   End
   Begin VB.TextBox txtremainders 
      Height          =   375
      Left            =   11040
      TabIndex        =   13
      Top             =   6240
      Width           =   2535
   End
   Begin VB.TextBox txtmeetings 
      Height          =   375
      Left            =   11040
      TabIndex        =   11
      Top             =   5280
      Width           =   2415
   End
   Begin VB.TextBox txtevent 
      Height          =   375
      Left            =   11040
      TabIndex        =   9
      Top             =   4320
      Width           =   2535
   End
   Begin VB.ComboBox Combosearch 
      Height          =   315
      Left            =   9120
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   3120
      Width           =   3735
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H00FFC0C0&
      Caption         =   "HOME"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   2520
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   2520
      Width           =   1215
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   0  'None
      Height          =   1575
      Left            =   0
      TabIndex        =   3
      Top             =   10560
      Width           =   23175
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "DESIGN AND DEVELOPED BY :-  Nandinee , Radha, samiksha."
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
         Left            =   6720
         TabIndex        =   4
         Top             =   360
         Width           =   13695
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   0  'None
      Height          =   1575
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   23415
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
         Left            =   6000
         TabIndex        =   2
         Top             =   240
         Width           =   10695
      End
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
         TabIndex        =   1
         Top             =   1080
         Width           =   3735
      End
   End
   Begin VB.Image Imgshow 
      Height          =   2055
      Left            =   15720
      Stretch         =   -1  'True
      Top             =   4800
      Width           =   3015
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
      Index           =   4
      Left            =   6600
      TabIndex        =   17
      Top             =   7920
      Width           =   3375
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
      Left            =   6720
      TabIndex        =   15
      Top             =   7080
      Width           =   2775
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
      Index           =   3
      Left            =   6720
      TabIndex        =   12
      Top             =   6240
      Width           =   2895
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
      Index           =   0
      Left            =   6720
      TabIndex        =   10
      Top             =   5160
      Width           =   2655
   End
   Begin VB.Label Label2 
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
      Left            =   6840
      TabIndex        =   8
      Top             =   4200
      Width           =   2895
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
      Left            =   7920
      TabIndex        =   6
      Top             =   1680
      Width           =   12255
   End
   Begin VB.Image Image1 
      Height          =   10095
      Left            =   -240
      Picture         =   "Form3.frx":0000
      Stretch         =   -1  'True
      Top             =   1680
      Width           =   23415
   End
End
Attribute VB_Name = "FrmSearch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim conn As New ADODB.Connection
Dim ors As New ADODB.Recordset
 
Dim sqlQuery, vID, vevent, vmeetings, vremainnders, vroutine, vtime As String
Dim vimagedata() As Byte



Private Sub Command1_Click()
Dim vTxtID As Date
vTxtID = Combosearch.Text
sqlQuery = "SELECT * FROM tblname WHERE date_time='" & vTxtID & "';"

'MsgBox sqlQuery
conn.Open
    ors.Open sqlQuery, conn, adOpenForwardOnly, adLockReadOnly
    If ors.EOF = True Then
     txtevent.Text = "Record Not Found"
     txtmeetings.Text = "Record Not Found"
     txtremainders.Text = "Record Not Found"
     txtroutine.Text = "Record Not Found"
     txttime.Text = "Record Not Found"
     
    Else
     vevent = ors.Fields("events").Value
     vmeetings = ors.Fields("meetings").Value
     vremainnders = ors.Fields("remainders").Value
     vroutine = ors.Fields("Routine").Value
     vtime = ors.Fields("date_time").Value
     vimagedata = ors.Fields("imgg").GetChunk(ors.Fields("imgg").ActualSize)
     
     txtevent = vevent
     txtmeetings = vmeetings
     txtremainders = vremainnders
     txtroutine = vroutine
     txttime = vtime
     Imgshow.Picture = LoadPicture(vimagedata)
     
     
    End If
  
conn.Close

End Sub

Private Sub Command2_Click()
FrmSearch.Hide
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
        Combosearch.AddItem vtime
    End If
    ors.MoveNext
Loop


  
conn.Close
End Sub

