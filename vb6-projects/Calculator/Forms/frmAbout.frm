VERSION 5.00
Begin VB.Form frmAbout 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "About"
   ClientHeight    =   2175
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6645
   ClipControls    =   0   'False
   Icon            =   "frmAbout.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2175
   ScaleWidth      =   6645
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.PictureBox picIcon 
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
      BorderStyle     =   0  'None
      ClipControls    =   0   'False
      Height          =   2250
      Left            =   0
      Picture         =   "frmAbout.frx":000C
      ScaleHeight     =   2250
      ScaleMode       =   0  'User
      ScaleWidth      =   6750
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   0
      Width           =   6750
      Begin VB.Image imgIcon 
         Appearance      =   0  'Flat
         Height          =   900
         Left            =   240
         Top             =   660
         Width           =   840
      End
      Begin VB.Label lblTitle 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "Title"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   525
         Left            =   840
         TabIndex        =   3
         Tag             =   "Application Title"
         Top             =   660
         Width           =   5655
      End
      Begin VB.Label lblAuthor 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "M. Perunoviæ"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   9.75
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   255
         Left            =   4380
         TabIndex        =   5
         Tag             =   "Author"
         Top             =   1740
         Width           =   2055
      End
      Begin VB.Label lblDescription 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Description"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0080C0FF&
         Height          =   255
         Left            =   1080
         TabIndex        =   1
         Top             =   1140
         Width           =   5295
      End
      Begin VB.Label lblDate 
         BackStyle       =   0  'Transparent
         Caption         =   "Date"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   238
            Weight          =   400
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   120
         TabIndex        =   4
         Top             =   60
         Width           =   915
      End
      Begin VB.Label lblVersion 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Version"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   5160
         TabIndex        =   2
         Tag             =   "Version"
         Top             =   60
         Width           =   1275
      End
      Begin VB.Label lblTitle2 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "Title"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   18
            Charset         =   238
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   525
         Left            =   870
         TabIndex        =   6
         Tag             =   "Application Title"
         Top             =   690
         Width           =   5655
      End
   End
End
Attribute VB_Name = "frmAbout"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Form_Load()
  
  imgIcon.Picture = frmMain.imlIcons.ListImages("About").Picture
  lblTitle.Caption = App.Title
  lblTitle2.Caption = App.Title
  lblVersion.Caption = App.Major & "." & App.Minor & "." & App.Revision
  lblDescription.Caption = App.FileDescription
'  lblAuthor.Caption = App.CompanyName
  lblDate.Caption = App.Comments
  lblCopyright = App.LegalCopyright
  
  '12.06.2005.
  Select Case frmMain.sLanguage
  Case "MNL", "SRL"
    Me.Caption = "O programu"
  Case Else
    Me.Caption = "About"
  End Select
    
End Sub

Private Sub picIcon_Click()
  UnLoad Me
End Sub

Private Sub picIcon_KeyUp(KeyCode As Integer, Shift As Integer)
  If KeyCode = 27 Then UnLoad Me
End Sub
