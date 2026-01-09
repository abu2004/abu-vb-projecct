VERSION 5.00
Begin VB.MDIForm MDIForm1 
   BackColor       =   &H00400040&
   Caption         =   "MDIForm1"
   ClientHeight    =   9240
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   14550
   LinkTopic       =   "MDIForm1"
   Begin VB.Menu frmempfile 
      Caption         =   "empfile"
      Begin VB.Menu newemployee 
         Caption         =   "employee"
      End
   End
   Begin VB.Menu frmcompany 
      Caption         =   "company"
      Begin VB.Menu frmcompanies 
         Caption         =   "companies"
      End
   End
   Begin VB.Menu frmpayroll 
      Caption         =   "payroll"
      Begin VB.Menu FRMSALARY 
         Caption         =   "SALARY"
      End
      Begin VB.Menu frmATTENDANCE 
         Caption         =   "ATTENDANCE"
      End
   End
   Begin VB.Menu frmTRAINING 
      Caption         =   "TRAINING"
   End
   Begin VB.Menu frmreprtpage 
      Caption         =   "reportpage"
   End
   Begin VB.Menu frmSIGNOUT 
      Caption         =   "SIGNOUT"
      NegotiatePosition=   3  'Right
   End
End
Attribute VB_Name = "MDIForm1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub frmAttendance_Click()
ATTENDANCE.Show
End Sub

Private Sub frmcompanies_Click()
companies.Show
End Sub

Private Sub frmreprtpage_Click()
reportpage.Show
End Sub

Private Sub frmSALARY_Click()
SALARY.Show
End Sub

Private Sub frmTRAINING_Click()
TRAINING.Show
End Sub

Private Sub frmSIGNOUT_Click()
SIGNOUT.Show
End Sub

Private Sub MDIForm_Load()
Me.Height = 50000
Me.Width = 50000
Me.Left = 0
Me.Top = 0
End Sub

Private Sub newemployee_Click()
employee.Show
End Sub



