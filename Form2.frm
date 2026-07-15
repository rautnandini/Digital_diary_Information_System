VERSION 5.00
Begin VB.Form Frmadminmodule 
   BackColor       =   &H00FFC0C0&
   Caption         =   "k"
   ClientHeight    =   9390
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   10095
   LinkTopic       =   "Form2"
   ScaleHeight     =   12375
   ScaleWidth      =   22800
   StartUpPosition =   2  'CenterScreen
   WhatsThisHelp   =   -1  'True
   WindowState     =   2  'Maximized
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0C0FF&
      Caption         =   "Show All Record"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   8040
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   8400
      Width           =   1695
   End
   Begin VB.CommandButton Command12 
      BackColor       =   &H00C0C0FF&
      Caption         =   "Logout"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   14880
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   8400
      Width           =   1695
   End
   Begin VB.CommandButton Command11 
      BackColor       =   &H00C0C0FF&
      Caption         =   "Report"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   11520
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   8400
      Width           =   1695
   End
   Begin VB.CommandButton Command10 
      BackColor       =   &H00C0C0FF&
      Caption         =   "Delete Information"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   14880
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   6360
      Width           =   1695
   End
   Begin VB.CommandButton Command9 
      BackColor       =   &H00C0C0FF&
      Caption         =   "Update Information"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   11520
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   6360
      Width           =   1695
   End
   Begin VB.CommandButton Command8 
      BackColor       =   &H00C0C0FF&
      Caption         =   "Add Information"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   8040
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   6360
      Width           =   1695
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   0  'None
      Height          =   1575
      Left            =   0
      TabIndex        =   10
      Top             =   10560
      Width           =   23175
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "DESIGN AND DEVELOPED BY :-  Nandinee , Radha, samiksha"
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
         Width           =   15135
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   0  'None
      Height          =   1575
      Left            =   0
      TabIndex        =   7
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
         TabIndex        =   9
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
         Left            =   6000
         TabIndex        =   8
         Top             =   240
         Width           =   10695
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFC0FF&
      BorderStyle     =   0  'None
      Height          =   9480
      Left            =   0
      TabIndex        =   0
      Top             =   1440
      Width           =   5145
      Begin VB.CommandButton Command7 
         BackColor       =   &H00C0FFFF&
         Caption         =   "Show All Record "
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   675
         Left            =   1560
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   6120
         Width           =   1935
      End
      Begin VB.CommandButton Command6 
         BackColor       =   &H00C0FFFF&
         Caption         =   "Logout"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   1560
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   8640
         Width           =   1935
      End
      Begin VB.CommandButton Command5 
         BackColor       =   &H00C0FFFF&
         Caption         =   "Report"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   1560
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   7440
         Width           =   1935
      End
      Begin VB.CommandButton Command4 
         BackColor       =   &H00C0FFFF&
         Caption         =   "Delete Information"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   675
         Left            =   1560
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   4920
         Width           =   1935
      End
      Begin VB.CommandButton Command3 
         BackColor       =   &H00C0FFFF&
         Caption         =   "Update Information"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   675
         Left            =   1560
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   3840
         Width           =   1935
      End
      Begin VB.CommandButton Command2 
         BackColor       =   &H00C0FFFF&
         Caption         =   "Add Information"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   675
         Left            =   1560
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   2880
         Width           =   1935
      End
      Begin VB.Line Line6 
         X1              =   0
         X2              =   5160
         Y1              =   8280
         Y2              =   8280
      End
      Begin VB.Line Line5 
         X1              =   -360
         X2              =   5040
         Y1              =   7080
         Y2              =   7080
      End
      Begin VB.Line Line4 
         X1              =   0
         X2              =   5160
         Y1              =   5880
         Y2              =   5880
      End
      Begin VB.Line Line3 
         X1              =   0
         X2              =   5160
         Y1              =   4680
         Y2              =   4680
      End
      Begin VB.Line Line2 
         X1              =   0
         X2              =   5160
         Y1              =   3720
         Y2              =   3720
      End
      Begin VB.Line Line1 
         Index           =   1
         X1              =   0
         X2              =   3240
         Y1              =   0
         Y2              =   0
      End
      Begin VB.Line Line1 
         Index           =   0
         X1              =   0
         X2              =   5160
         Y1              =   2640
         Y2              =   2640
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Nandini Ravindra Raut"
         BeginProperty Font 
            Name            =   "Segoe UI Symbol"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   1320
         TabIndex        =   1
         Top             =   2280
         Width           =   2415
      End
      Begin VB.Image Image1 
         Height          =   1950
         Left            =   1320
         Picture         =   "Form2.frx":0000
         Stretch         =   -1  'True
         Top             =   240
         Width           =   2280
      End
   End
   Begin VB.Label Label2 
      BackColor       =   &H00C0FFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "Welcome To Admin Dashboard"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   8760
      TabIndex        =   12
      Top             =   1920
      Width           =   5775
   End
   Begin VB.Image Image2 
      Height          =   3120
      Left            =   8040
      Picture         =   "Form2.frx":A5EB
      Stretch         =   -1  'True
      Top             =   2640
      Width           =   8520
   End
   Begin VB.Image Image3 
      Height          =   10575
      Left            =   -3360
      Picture         =   "Form2.frx":15B3B
      Stretch         =   -1  'True
      Top             =   1320
      Width           =   27735
   End
End
Attribute VB_Name = "Frmadminmodule"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdlogout_Click()
Frmadminmodule.Hide
FrmHome.Show
End Sub

Private Sub Command1_Click()
Frmshowall.Show
Frmadminmodule.Hide

End Sub

Private Sub Command10_Click()
Frmadminmodule.Hide
Frmdelete.Show
End Sub

Private Sub Command11_Click()
Frmadminmodule.Hide
Frmreport.Show

End Sub

Private Sub Command12_Click()
Frmadminmodule.Hide
FrmHome.Show
End Sub

Private Sub Command2_Click()
Frmadminmodule.Hide
AddDiaryInfo.Show
End Sub

Private Sub Command3_Click()
Frmadminmodule.Hide
Frmupdate.Show

End Sub

Private Sub Command4_Click()
Frmadminmodule.Hide
Frmdelete.Show
End Sub

Private Sub Command5_Click()
Frmadminmodule.Hide
Frmreport.Show

End Sub

Private Sub Command6_Click()
Frmadminmodule.Hide
FrmHome.Show
End Sub

Private Sub Command7_Click()
Frmshowall.Show
Frmadminmodule.Hide

End Sub

Private Sub Command8_Click()
Frmadminmodule.Hide
AddDiaryInfo.Show
End Sub

Private Sub Command9_Click()
Frmadminmodule.Hide
Frmupdate.Show

End Sub
