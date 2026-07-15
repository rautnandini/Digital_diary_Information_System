VERSION 5.00
Begin VB.Form Frmshowall 
   ClientHeight    =   10170
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   21600
   LinkTopic       =   "Form1"
   ScaleHeight     =   10170
   ScaleWidth      =   21600
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.PictureBox Picture1 
      Height          =   8655
      Left            =   -120
      Picture         =   "Form1.frx":0000
      ScaleHeight     =   8595
      ScaleWidth      =   23115
      TabIndex        =   7
      Top             =   1560
      Width           =   23175
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   0  'None
      Height          =   2295
      Left            =   0
      TabIndex        =   3
      Top             =   10200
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
         Height          =   855
         Left            =   6720
         TabIndex        =   4
         Top             =   840
         Width           =   9735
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
      Begin VB.CommandButton Command1 
         Caption         =   "Show All Record"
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
         Left            =   3000
         TabIndex        =   6
         Top             =   360
         Width           =   1815
      End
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
         Left            =   720
         TabIndex        =   5
         Top             =   360
         Width           =   1335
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
         TabIndex        =   2
         Top             =   240
         Width           =   10695
      End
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
         TabIndex        =   1
         Top             =   1080
         Width           =   3735
      End
   End
End
Attribute VB_Name = "Frmshowall"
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
Frmshowall.Hide
Frmadminmodule.Show

End Sub

Private Sub Command1_Click()
sqlQuery = "SELECT * FROM tblname;"

conn.Open
    ors.Open sqlQuery, conn, adOpenForwardOnly, adLockReadOnly
    Dim vDataShow As String
vDataShow = "Id" & vbTab & "Events" & vbTab & vbTab & vbTab & "Meetings" & vbTab & vbTab & vbTab & "Remainders" & vbTab & vbTab & vbTab & "Routine" & vbTab & vbTab & vbTab & "Time_date" & vbCrLf

    Do Until ors.EOF
     vevent = ors.Fields("events").Value
     vmeetings = ors.Fields("meetings").Value
     vremainnders = ors.Fields("remainders").Value
     vroutine = ors.Fields("Routine").Value
     vtime = ors.Fields("date_time").Value
     vimagedata = ors.Fields("imgg").GetChunk(ors.Fields("imgg").ActualSize)
     vDataShow = vDataShow & vID & vbTab & vevent & vbTab & vmeetings & vbTab & vremainnders & vbTab & vroutine & vbTab & vtime & vbTab & vbCrLf
     ors.MoveNext
     
    Loop
  Picture1.Print vDataShow
conn.Close
End Sub

Private Sub Form_Load()
conn = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\" & "\database\rd.mdb;Persist Security Info=False"


sqlQuery = "SELECT * FROM tblname;"

conn.Open
       ors.Open sqlQuery, conn, adOpenForwardOnly, adLockReadOnly
  Do Until ors.EOF
    If Not IsNull(ors.Fields("date_time").Value) Then
        vtime = ors.Fields("date_time").Value
        'Combosearch.AddItem vtime
    End If
    ors.MoveNext
Loop


  
conn.Close
End Sub

