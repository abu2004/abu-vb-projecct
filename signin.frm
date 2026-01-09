VERSION 5.00
Begin VB.Form signin 
   BackColor       =   &H00C0C000&
   Caption         =   "1"
   ClientHeight    =   8460
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   14430
   ControlBox      =   0   'False
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8460
   ScaleWidth      =   14430
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancel 
      Caption         =   "CANCEL"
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
      Left            =   7920
      TabIndex        =   6
      Top             =   6240
      Width           =   2175
   End
   Begin VB.CommandButton cmdsignin 
      Caption         =   "SIGN IN"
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
      Left            =   5280
      TabIndex        =   5
      Top             =   6240
      Width           =   2295
   End
   Begin VB.TextBox txtPassword 
      Height          =   525
      Left            =   7680
      TabIndex        =   4
      Top             =   4800
      Width           =   2415
   End
   Begin VB.TextBox txtUsername 
      Height          =   615
      Left            =   7680
      TabIndex        =   3
      Top             =   3960
      Width           =   2415
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "PASSWORD"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   3720
      TabIndex        =   2
      Top             =   4920
      Width           =   2655
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "USER NAME"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   3720
      TabIndex        =   1
      Top             =   3960
      Width           =   2655
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "HUMAN RESOURCE MANAGEMENT SYSTEM"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   2760
      TabIndex        =   0
      Top             =   2280
      Width           =   10935
   End
End
Attribute VB_Name = "signin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public db As Database
Public rs As Recordset
Private Sub cmdCancel_Click()
End
End Sub

Private Sub cmdsignin_Click()
rs.MoveFirst
Dim i As Integer
i = 0
While Not rs.EOF = True
If rs.Fields(0).Value = txtUsername.Text And rs.Fields(1).Value = txtPassword.Text Then
i = i + 1
signin.Hide
MDIForm1.Show
End If
rs.MoveNext
Wend
If i = 0 Then
MsgBox ("your Login is incorrect Please try Again......!!!!!!!")
End If
End Sub

Private Sub Form_Load()
Set db = OpenDatabase("D:\HRMS.ABU\signin.mdb")
Set rs = db.OpenRecordset("select *from signin")
signin.WindowState = 2
End Sub
