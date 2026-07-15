VERSION 5.00
Begin VB.Form FrmHome 
   BackColor       =   &H00FFFFFF&
   Caption         =   "FrmHome"
   ClientHeight    =   9420
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   10095
   LinkTopic       =   "Form1"
   ScaleHeight     =   12375
   ScaleWidth      =   22800
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   0  'None
      Height          =   1575
      Left            =   0
      TabIndex        =   9
      Top             =   10560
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
         Height          =   495
         Left            =   6720
         TabIndex        =   10
         Top             =   360
         Width           =   14415
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   0  'None
      Height          =   1575
      Left            =   -120
      TabIndex        =   6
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
         TabIndex        =   8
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
         TabIndex        =   7
         Top             =   240
         Width           =   10695
      End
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
      Height          =   855
      Index           =   4
      Left            =   4680
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   7680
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
      Height          =   855
      Index           =   3
      Left            =   4680
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   6000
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
      Height          =   855
      Index           =   2
      Left            =   4680
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   4200
      Width           =   1695
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H00C0C0C0&
      Caption         =   "ADMIN LOGIN"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Index           =   1
      Left            =   4680
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   2520
      Width           =   1695
   End
   Begin VB.Frame Frame5 
      Caption         =   "Frame5"
      Height          =   15
      Left            =   360
      TabIndex        =   0
      Top             =   12240
      Width           =   15
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Description :-"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   8040
      TabIndex        =   11
      Top             =   3600
      Width           =   2055
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   $"FrmHome.frx":0000
      BeginProperty Font 
         Name            =   "Segoe Print"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4575
      Left            =   8040
      TabIndex        =   5
      Top             =   4440
      Width           =   9495
   End
   Begin VB.Image Image1 
      Height          =   9255
      Left            =   0
      Picture         =   "FrmHome.frx":01BF
      Stretch         =   -1  'True
      Top             =   1560
      Width           =   23520
   End
End
Attribute VB_Name = "FrmHome"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click(Index As Integer)
FrmHome.Hide
Loginform.Show
End Sub

Private Sub Command2_Click(Index As Integer)
FrmHome.Hide
Loginform.Show

End Sub

Private Sub Command3_Click(Index As Integer)
FrmHome.Hide
FrmSearch.Show

End Sub

Private Sub Command4_Click(Index As Integer)
FrmHome.Hide
Frmabout.Show

End Sub

Private Sub Command5_Click(Index As Integer)
FrmHome.Hide
Frmcontact.Show
End Sub

