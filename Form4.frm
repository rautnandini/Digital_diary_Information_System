VERSION 5.00
Begin VB.Form Loginform 
   Caption         =   "Loginform"
   ClientHeight    =   10080
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   13305
   LinkTopic       =   "Form4"
   ScaleHeight     =   12375
   ScaleWidth      =   22800
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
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
      Left            =   18120
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   1680
      Width           =   1695
   End
   Begin VB.CommandButton Command4 
      BackColor       =   &H00C0C0C0&
      Caption         =   "ABOUT"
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
      Index           =   3
      Left            =   9840
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   1680
      Width           =   1695
   End
   Begin VB.CommandButton Command3 
      BackColor       =   &H00C0C0C0&
      Caption         =   "SEARCH"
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
      Index           =   2
      Left            =   2400
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   1680
      Width           =   1695
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   0  'None
      Height          =   1575
      Left            =   0
      TabIndex        =   10
      Top             =   10320
      Width           =   23055
      Begin VB.Label Label2 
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
         Height          =   2175
         Index           =   1
         Left            =   5760
         TabIndex        =   11
         Top             =   480
         Width           =   12975
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   0  'None
      Height          =   1575
      Left            =   0
      TabIndex        =   7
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
         Index           =   1
         Left            =   6000
         TabIndex        =   9
         Top             =   480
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
         Index           =   1
         Left            =   18960
         TabIndex        =   8
         Top             =   1080
         Width           =   3735
      End
   End
   Begin VB.CommandButton cmdcancel 
      BackColor       =   &H0080FF80&
      Caption         =   "cancel"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   11640
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   9720
      Width           =   1215
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H00C0FFC0&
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
      Index           =   0
      Left            =   2160
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   9600
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H0080FF80&
      Caption         =   "LOGIN"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   10920
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   8640
      Width           =   2535
   End
   Begin VB.TextBox txtPassword 
      BorderStyle     =   0  'None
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
      IMEMode         =   3  'DISABLE
      Left            =   9840
      PasswordChar    =   "*"
      TabIndex        =   3
      Top             =   7320
      Width           =   4335
   End
   Begin VB.TextBox txtUserName 
      BorderStyle     =   0  'None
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
      Left            =   9840
      TabIndex        =   1
      Top             =   5160
      Width           =   4335
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "PASSWORD"
      BeginProperty Font 
         Name            =   "Segoe Script"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Index           =   0
      Left            =   11280
      TabIndex        =   2
      Top             =   6360
      Width           =   3015
   End
   Begin VB.Image Image4 
      Height          =   735
      Left            =   9840
      Picture         =   "Form4.frx":0000
      Stretch         =   -1  'True
      Top             =   6240
      Width           =   735
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "USERNAME"
      BeginProperty Font 
         Name            =   "Segoe Script"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Index           =   0
      Left            =   11160
      TabIndex        =   0
      Top             =   4440
      Width           =   2895
   End
   Begin VB.Image Image3 
      Height          =   615
      Left            =   9840
      Picture         =   "Form4.frx":4FC4
      Stretch         =   -1  'True
      Top             =   4320
      Width           =   735
   End
   Begin VB.Image Image2 
      Height          =   975
      Left            =   10080
      Picture         =   "Form4.frx":69FE
      Stretch         =   -1  'True
      Top             =   2520
      Width           =   3375
   End
   Begin VB.Image Image1 
      Height          =   8775
      Left            =   -360
      Picture         =   "Form4.frx":AEB3
      Stretch         =   -1  'True
      Top             =   1560
      Width           =   26895
   End
End
Attribute VB_Name = "Loginform"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim conn As New ADODB.Connection
Dim ors As New ADODB.Recordset
Dim sqlQuery As String

Public LoginSucceeded As Boolean
Public vUsername As String
Public vPassword As String

Private Sub cmdcancel_Click()
LoginSucceeded = False
    Me.Hide
    End
End Sub

Private Sub Command1_Click()
vUsername = txtUserName.Text
vPassword = txtPassword.Text

sqlQuery = "SELECT * FROM tbllogin WHERE username='" & vUsername & "' and password='" & vPassword & "';"

conn.Open
    ors.Open sqlQuery, conn, adOpenForwardOnly, adLockReadOnly
    If ors.EOF = True Then
     LoginSucceeded = False
    Else
     LoginSucceeded = True
    End If
  
conn.Close

    If LoginSucceeded = True Then
        Me.Hide
        'Admin Form Show Here
        Frmadminmodule.Show vbModal
        
        ElseIf Len(txtUserName.Text) = 0 Then
        MsgBox "Enter User Name", , "User Name"
        txtUserName.SetFocus
        ElseIf Len(txtPassword.Text) = 0 Then
        MsgBox "Enter Password", , "Password"
        txtPassword.SetFocus
        
        
    ElseIf LoginSucceeded = False Then
        MsgBox "Invalid Username or Password, try again!", , "Login"
        txtPassword.SetFocus
         
    End If
    If txtUserName.Text = "" Then
    txtUserName.SetFocus
    ElseIf txtPassword.Text = "" Then
    txtPassword.SetFocus
    End If
    
    If LoginSucceeded = True Then
    txtUserName.Text = ""
    txtPassword.Text = ""
    End If
End Sub

Private Sub Command2_Click(Index As Integer)
Loginform.Hide
FrmHome.Show
End Sub

Private Sub Command3_Click(Index As Integer)
Loginform.Hide
FrmSearch.Show
End Sub

Private Sub Command4_Click(Index As Integer)
Loginform.Hide
Frmabout.Show
End Sub

Private Sub Command5_Click(Index As Integer)
Loginform.Hide
Frmcontact.Show
End Sub

Private Sub Form_Load()
conn = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & App.Path & "\" & "\database\daily.mdb;Persist Security Info=False"

End Sub



Private Sub txtUserName_KeyPress(KeyAscii As Integer)
If Not KeyAscii >= 65 And KeyAscii <= 90 And KeyAscii = 7 Then
KeyAscii = 0
End If
End Sub
