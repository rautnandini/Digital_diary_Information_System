VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form AddDiaryInfo 
   Caption         =   "Adddiary"
   ClientHeight    =   9780
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   18720
   LinkTopic       =   "Form2"
   ScaleHeight     =   9780
   ScaleWidth      =   18720
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.CommandButton Cmdloadimage 
      BackColor       =   &H00FFFF80&
      Caption         =   "Load Image"
      Height          =   615
      Left            =   15360
      Style           =   1  'Graphical
      TabIndex        =   21
      Top             =   6840
      Width           =   1815
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H00FFFF80&
      Caption         =   "Back"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   11520
      Style           =   1  'Graphical
      TabIndex        =   19
      Top             =   8640
      Width           =   2295
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00FFFF80&
      Caption         =   "Submit"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   7200
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   8640
      Width           =   2295
   End
   Begin VB.CommandButton cmdtime 
      BackColor       =   &H00FFC0FF&
      Caption         =   "Add Current Time and Date"
      Height          =   615
      Left            =   9120
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   7440
      Width           =   1935
   End
   Begin VB.TextBox txttime 
      Height          =   495
      Left            =   8040
      TabIndex        =   16
      Top             =   6720
      Width           =   5055
   End
   Begin VB.TextBox txtroutine 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   8040
      TabIndex        =   14
      Top             =   5760
      Width           =   5055
   End
   Begin VB.TextBox txtremainders 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   8040
      TabIndex        =   12
      Top             =   4920
      Width           =   5055
   End
   Begin VB.TextBox txtmeetings 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   8040
      TabIndex        =   10
      Top             =   4080
      Width           =   5055
   End
   Begin VB.TextBox txtevent 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   8040
      TabIndex        =   8
      Top             =   3120
      Width           =   5055
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   0  'None
      Height          =   1575
      Left            =   0
      TabIndex        =   4
      Top             =   10560
      Width           =   23055
      Begin VB.Label Label11 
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
         Left            =   6720
         TabIndex        =   5
         Top             =   360
         Width           =   9735
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   0  'None
      Height          =   1575
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   23415
      Begin VB.Label Label10 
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
         TabIndex        =   3
         Top             =   240
         Width           =   10695
      End
      Begin VB.Label Label9 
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
         TabIndex        =   2
         Top             =   1080
         Width           =   3735
      End
   End
   Begin MSComDlg.CommonDialog CommDlg_Path 
      Left            =   15960
      Top             =   6120
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Image Image_Diary 
      Height          =   2610
      Left            =   13800
      Picture         =   "AddDairyInfo.frx":0000
      Stretch         =   -1  'True
      Top             =   3360
      Width           =   4605
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Image"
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
      Left            =   15240
      TabIndex        =   20
      Top             =   2640
      Width           =   2055
   End
   Begin VB.Label lbltime 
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
      Left            =   4320
      TabIndex        =   15
      Top             =   6600
      Width           =   3375
   End
   Begin VB.Label Label6 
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
      Height          =   735
      Left            =   4440
      TabIndex        =   13
      Top             =   5640
      Width           =   2775
   End
   Begin VB.Label Label5 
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
      Left            =   4440
      TabIndex        =   11
      Top             =   4800
      Width           =   3735
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Meetings  "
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
      Left            =   4440
      TabIndex        =   9
      Top             =   3960
      Width           =   2895
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Events      "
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
      Left            =   4440
      TabIndex        =   7
      Top             =   3120
      Width           =   2655
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFF80&
      BackStyle       =   0  'Transparent
      Caption         =   "                                    Add Diary Information"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   22.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   3480
      TabIndex        =   6
      Top             =   2040
      Width           =   12975
   End
   Begin VB.Image Image1 
      Height          =   9000
      Left            =   0
      Picture         =   "AddDairyInfo.frx":042F
      Stretch         =   -1  'True
      Top             =   1560
      Width           =   22935
   End
   Begin VB.Label Label3 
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
      Left            =   9240
      TabIndex        =   0
      Top             =   3960
      Width           =   3855
   End
End
Attribute VB_Name = "AddDiaryInfo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim ocon As New ADODB.Connection
Dim ors As New ADODB.Recordset
Dim checkValid As Integer
Dim ans



Private Sub Cmdloadimage_Click()
With CommDlg_Path
    .DialogTitle = "Search Employee picture"
    .Filter = "JPEG (Jpeg (*.jpg)|*.jpg|*.bmp)|*.bmp|Gif (*.gif)|*.gif|All Files (*.*)|*.*"
    .Flags = cdlOFNHideReadOnly + cdlOFNOverwritePrompt + cdlOFNPathMustExist
    .ShowOpen
    .FilterIndex = 1
    .CancelError = False
Image_Diary.Picture = LoadPicture(.FileName)
End With
End Sub

Private Sub cmdtime_Click()
txttime.Text = Time & "    " & Date

End Sub

Private Sub Command1_Click()
checkValid = 0
'Validation
If Len(txtevent.Text) = 0 Then
MsgBox "your event should Not be Empty", , "Events"
txtevent.SetFocus
Exit Sub
End If
If Len(txtmeetings.Text) = 0 Then
MsgBox "your meetings should Not be Empty", , "Meetings"
txtmeetings.SetFocus
Exit Sub
End If

If Len(txtremainders.Text) = 0 Then
MsgBox "your remainders should Not be Empty", , "Remainders"
txtremainders.SetFocus
Exit Sub
End If
If Len(txtroutine.Text) = 0 Then
MsgBox "your routine should Not be Empty", , "routine"
txtroutine.SetFocus
Exit Sub
End If

If IsNumeric(txtevent.Text) = True Then
MsgBox "your event should contain Alphabet"
txtevent.Text = ""
txtevent.SetFocus
checkValid = checkValid + 1
End If

If IsNumeric(txtmeetings.Text) = True Then
MsgBox "your meetings should contain Alphabet"
txtmeetings.Text = ""
txtmeetings.SetFocus
checkValid = checkValid + 1
End If
If IsNumeric(txtremainders.Text) = True Then
MsgBox "your remainders should contain Alphabet"
txtremainders.Text = ""
txtremainders.SetFocus
checkValid = checkValid + 1
End If
If IsNumeric(txtroutine.Text) = True Then
MsgBox "your routine should contain Alphabet"
txtroutine.Text = ""
txtroutine.SetFocus
checkValid = checkValid + 1
End If


If checkValid = 0 Then
If MsgBox("Add New Diary.", vbQuestion + vbYesNo) = vbYes Then
Dim ssql1 As String
    ocon.Open
    ssql1 = ssql1 & "INSERT INTO tblname(events,meetings,remainders,Routine,imgg,date_time)"
    ssql1 = ssql1 & " values("
    
    ssql1 = ssql1 & "'" & ((txtevent.Text)) & "',"
    ssql1 = ssql1 & "'" & ((txtmeetings.Text)) & "',"
    ssql1 = ssql1 & "'" & ((txtremainders.Text)) & "',"
    ssql1 = ssql1 & "'" & ((txtroutine.Text)) & "',"
    ssql1 = ssql1 & "'" & ((CommDlg_Path.FileName)) & "',"
    ssql1 = ssql1 & "'" & Now() & "');"


'MsgBox ssql1

ocon.Execute ssql1
ocon.Close
MsgBox "Recordset added successfully"
txtevent.Text = ""
txtmeetings.Text = ""
txtremainders.Text = ""
txtroutine.Text = ""
txttime.Text = ""

Image_Diary.Picture = Nothing

End If
End If


End Sub

Private Sub Command2_Click()
AddDiaryInfo.Hide
Frmadminmodule.Show
End Sub


Private Sub Form_Load()
ocon = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\" & "\database\rd.mdb;Persist Security Info=False"
CommDlg_Path.FileName = App.Path & "\white.JPG"

 
End Sub
