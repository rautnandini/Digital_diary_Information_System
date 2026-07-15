VERSION 5.00
Begin VB.Form Frmcontact 
   BackColor       =   &H00808080&
   Caption         =   "Contacts"
   ClientHeight    =   9270
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   9960
   LinkTopic       =   "Form4"
   ScaleHeight     =   13547.98
   ScaleMode       =   0  'User
   ScaleWidth      =   22800
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   0  'None
      Height          =   1575
      Left            =   0
      TabIndex        =   10
      Top             =   10560
      Width           =   23055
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
         TabIndex        =   11
         Top             =   360
         Width           =   14655
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   0  'None
      Height          =   1575
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   23055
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
         TabIndex        =   9
         Top             =   240
         Width           =   10695
      End
      Begin VB.Label Label9 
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
         TabIndex        =   8
         Top             =   1080
         Width           =   3735
      End
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0C0FF&
      Caption         =   "HOME"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   3120
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   2400
      Width           =   1455
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "OR DROP US A MESSAGE , RIGHT HERE!"
      BeginProperty Font 
         Name            =   "Segoe Script"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   8640
      TabIndex        =   6
      Top             =   9360
      Width           =   5775
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "https://DailyDairy.org/"
      BeginProperty Font 
         Name            =   "Segoe Script"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   9480
      TabIndex        =   4
      Top             =   8400
      Width           =   3735
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "1 , Kondhwa Rd , Ambedkar Nagar , Kondhwa , Pune , Maharaashtra 411048....."
      BeginProperty Font 
         Name            =   "Segoe Script"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1815
      Left            =   9360
      TabIndex        =   3
      Top             =   6120
      Width           =   4815
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "EMAIL : thedailyjournal@gmail.com"
      BeginProperty Font 
         Name            =   "Segoe Script"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   9360
      TabIndex        =   2
      Top             =   5040
      Width           =   5415
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "PHONE : +91-9443566658 "
      BeginProperty Font 
         Name            =   "Segoe Script"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   9480
      TabIndex        =   1
      Top             =   3840
      Width           =   4335
   End
   Begin VB.Image Image6 
      Height          =   735
      Left            =   8400
      Picture         =   "Frmcontact.frx":0000
      Stretch         =   -1  'True
      Top             =   8160
      Width           =   735
   End
   Begin VB.Image Image5 
      Height          =   615
      Left            =   8160
      Picture         =   "Frmcontact.frx":142F
      Stretch         =   -1  'True
      Top             =   6240
      Width           =   735
   End
   Begin VB.Image Image4 
      Height          =   615
      Left            =   8160
      Picture         =   "Frmcontact.frx":3224
      Stretch         =   -1  'True
      Top             =   4920
      Width           =   735
   End
   Begin VB.Image Image3 
      Height          =   735
      Left            =   8160
      Picture         =   "Frmcontact.frx":478D
      Stretch         =   -1  'True
      Top             =   3720
      Width           =   735
   End
   Begin VB.Image Image2 
      Height          =   1815
      Left            =   8160
      Picture         =   "Frmcontact.frx":6EA8
      Stretch         =   -1  'True
      Top             =   1800
      Width           =   6015
   End
   Begin VB.Label R 
      BackStyle       =   0  'Transparent
      Caption         =   "DIGITAL DIARY INFORMATION SYSTEM"
      BeginProperty Font 
         Name            =   "Segoe Script"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   7920
      TabIndex        =   0
      Top             =   600
      Width           =   9495
   End
   Begin VB.Image Image1 
      Height          =   11055
      Left            =   0
      Picture         =   "Frmcontact.frx":93CE
      Stretch         =   -1  'True
      Top             =   480
      Width           =   22935
   End
End
Attribute VB_Name = "Frmcontact"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Frame3_DragDrop(Source As Control, X As Single, Y As Single)

End Sub

Private Sub Text1_Change()

End Sub

Private Sub Command1_Click()
Frmcontact.Hide
FrmHome.Show

End Sub

