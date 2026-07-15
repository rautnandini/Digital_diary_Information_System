VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form Frmupdate 
   Caption         =   "Frmupdate"
   ClientHeight    =   10155
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   19845
   LinkTopic       =   "Form1"
   ScaleHeight     =   10155
   ScaleWidth      =   19845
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
      TabIndex        =   21
      Top             =   600
      Width           =   1335
   End
   Begin MSComDlg.CommonDialog CommonDialogupd 
      Left            =   17640
      Top             =   6240
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.TextBox txttime 
      Height          =   525
      Left            =   8640
      TabIndex        =   20
      Top             =   7560
      Width           =   3015
   End
   Begin VB.TextBox txtroutine 
      Height          =   495
      Left            =   8640
      TabIndex        =   19
      Top             =   6720
      Width           =   3135
   End
   Begin VB.TextBox txtreaminders 
      Height          =   495
      Left            =   8640
      TabIndex        =   18
      Top             =   6000
      Width           =   3135
   End
   Begin VB.TextBox txtmeetings 
      Height          =   525
      Left            =   8640
      TabIndex        =   17
      Top             =   5160
      Width           =   3135
   End
   Begin VB.TextBox txtevent 
      Height          =   495
      Left            =   8640
      TabIndex        =   16
      Top             =   4320
      Width           =   3135
   End
   Begin VB.CommandButton Command6 
      BackColor       =   &H00FFFF80&
      Caption         =   "Update Record"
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
      Left            =   7920
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   9000
      Width           =   2415
   End
   Begin VB.CommandButton Cmdloadimage 
      BackColor       =   &H00FFFF80&
      Caption         =   "Update Image"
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
      Left            =   14880
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   7680
      Width           =   1815
   End
   Begin VB.CommandButton Cmdsearchupdate 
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
      Height          =   510
      Left            =   12000
      TabIndex        =   9
      Top             =   2520
      Width           =   2415
   End
   Begin VB.ComboBox Combosearchupd 
      Height          =   315
      Left            =   7800
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   2640
      Width           =   3735
   End
   Begin VB.CommandButton Command5 
      BackColor       =   &H00C0C0C0&
      Caption         =   "CONTACT US"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Index           =   4
      Left            =   19800
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1680
      Width           =   1695
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   0  'None
      Height          =   1575
      Left            =   0
      TabIndex        =   3
      Top             =   10560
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
         TabIndex        =   2
         Top             =   480
         Width           =   10695
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Guided By:- Smiita Patil"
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
      Left            =   14160
      Stretch         =   -1  'True
      Top             =   5040
      Width           =   3015
   End
   Begin VB.Label time_date 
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
      Left            =   5160
      TabIndex        =   13
      Top             =   7680
      Width           =   3375
   End
   Begin VB.Label routine 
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
      Left            =   5160
      TabIndex        =   12
      Top             =   6840
      Width           =   2775
   End
   Begin VB.Label remainders 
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
      Left            =   5160
      TabIndex        =   11
      Top             =   6000
      Width           =   2895
   End
   Begin VB.Label events 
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
      Index           =   1
      Left            =   5160
      TabIndex        =   10
      Top             =   4320
      Width           =   2895
   End
   Begin VB.Label updateinfo 
      BackStyle       =   0  'Transparent
      Caption         =   "Update Diary Information"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Index           =   0
      Left            =   480
      TabIndex        =   7
      Top             =   2400
      Width           =   6255
   End
   Begin VB.Label meetings 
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
      Left            =   5160
      TabIndex        =   6
      Top             =   5160
      Width           =   2655
   End
   Begin VB.Image Img 
      Height          =   9000
      Left            =   -120
      Picture         =   "Frmupdate.frx":0000
      Stretch         =   -1  'True
      Top             =   1560
      Width           =   23535
   End
End
Attribute VB_Name = "Frmupdate"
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

End Sub

Private Sub Command2_Click(Index As Integer)
Frmupdate.Hide
FrmHome.Show

End Sub

Private Sub Command3_Click(Index As Integer)
Frmupdate.Hide
FrmSearch.Show

End Sub

Private Sub Command4_Click(Index As Integer)
Frmupdate.Hide
Frmabout.Show
End Sub






Private Sub cmdback_Click()
Frmupdate.Hide
Frmadminmodule.Show
End Sub

Private Sub Cmdloadimage_Click()
With CommonDialogupd
    .DialogTitle = "Search daily picture"
    .Filter = "JPEG (Jpeg (*.jpg)|*.jpg|*.bmp)|*.bmp|Gif (*.gif)|*.gif|All Files (*.*)|*.*"
    .Flags = cdlOFNHideReadOnly + cdlOFNOverwritePrompt + cdlOFNPathMustExist
    .ShowOpen
    .FilterIndex = 1
    .CancelError = False
Imgshow.Picture = LoadPicture(.FileName)
End With

End Sub

Private Sub Cmdsearchupdate_Click()
Dim vTxtID As Date
vTxtID = Combosearchupd.Text
sqlQuery = "SELECT * FROM tblname WHERE date_time='" & vTxtID & "';"

'MsgBox sqlQuery
conn.Open
    ors.Open sqlQuery, conn, adOpenForwardOnly, adLockReadOnly
    If ors.EOF = True Then
     txtevent.Text = "Record Not Found"
     txtmeetings.Text = "Record Not Found"
     txtreaminders.Text = "Record Not Found"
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
     txtreaminders = vremainnders
     txtroutine = vroutine
     txttime = vtime
     Imgshow.Picture = LoadPicture(vimagedata)
     
     
    End If
  
conn.Close

End Sub



Private Sub Command6_Click()
Dim vTxtID As String
'Dim cmbID As ComboBox
vTxtID = Combosearchupd.Text
sqlQuery = "SELECT * FROM tblname WHERE date_time='" & vTxtID & "';"
conn.Open
    ors.Open sqlQuery, conn, adOpenDynamic, adLockOptimistic

If ors.EOF Or ors.BOF Then
    MsgBox "No matching records found."
Else
    ors.Update "events", txtevent.Text
    ors.Update "meetings", txtmeetings.Text
    ors.Update "remainders", txtreaminders.Text
    ors.Update "Routine", txtroutine.Text
    ors.Update "date_time", txttime.Text
    'ors.Update "flowerimage", (CommonDialog1.FileName)
    With ors
        If Imgshow <> "" Then
            .Fields("imgg").AppendChunk CommonDialogupd.FileName
            .Update
        End If
    End With

    MsgBox "Record Updated Successfully", , "Update Record"
End If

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
        Combosearchupd.AddItem vtime
    End If
    ors.MoveNext
Loop


  
conn.Close
End Sub


