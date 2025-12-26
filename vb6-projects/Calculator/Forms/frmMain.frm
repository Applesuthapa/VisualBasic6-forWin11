VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmMain 
   BackColor       =   &H00C5D0E0&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "JSP_Calculator"
   ClientHeight    =   5325
   ClientLeft      =   5295
   ClientTop       =   3420
   ClientWidth     =   3915
   Icon            =   "frmMain.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   5325
   ScaleWidth      =   3915
   Begin VB.TextBox txtFormat 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   1320
      Locked          =   -1  'True
      TabIndex        =   95
      Text            =   "FMT"
      Top             =   150
      Width           =   435
   End
   Begin VB.TextBox txtDisplay2 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Height          =   2715
      Left            =   4020
      TabIndex        =   94
      Top             =   120
      Width           =   3795
   End
   Begin VB.TextBox txtRpt 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   720
      Locked          =   -1  'True
      TabIndex        =   93
      Text            =   "K"
      Top             =   150
      Width           =   195
   End
   Begin VB.TextBox txtMemo 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   540
      Locked          =   -1  'True
      TabIndex        =   53
      Text            =   "M"
      Top             =   150
      Width           =   195
   End
   Begin VB.TextBox txtInv 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   180
      Locked          =   -1  'True
      TabIndex        =   52
      Text            =   "INV"
      Top             =   150
      Width           =   315
   End
   Begin VB.TextBox txtAngl 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   900
      Locked          =   -1  'True
      TabIndex        =   51
      Text            =   "ANG"
      Top             =   150
      Width           =   375
   End
   Begin VB.TextBox txtMode 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   2940
      Locked          =   -1  'True
      TabIndex        =   50
      Text            =   "MODE"
      Top             =   150
      Width           =   795
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00E0F0F0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   43
      Left            =   3180
      Style           =   1  'Graphical
      TabIndex        =   49
      Top             =   1200
      Width           =   555
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00E0F0F0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   42
      Left            =   2580
      Style           =   1  'Graphical
      TabIndex        =   48
      Top             =   1200
      Width           =   555
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00E0F0F0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   41
      Left            =   1980
      Style           =   1  'Graphical
      TabIndex        =   47
      Top             =   1200
      Width           =   555
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00A0F0F0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   40
      Left            =   1380
      Style           =   1  'Graphical
      TabIndex        =   46
      Top             =   1200
      Width           =   555
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00A0F0F0&
      Caption         =   "MODE"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   39
      Left            =   780
      Style           =   1  'Graphical
      TabIndex        =   45
      Top             =   1200
      Width           =   555
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00F0F0F0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   38
      Left            =   180
      Style           =   1  'Graphical
      TabIndex        =   44
      Top             =   1200
      Width           =   555
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00E0F0F0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   37
      Left            =   3180
      Style           =   1  'Graphical
      TabIndex        =   43
      Top             =   1680
      Width           =   555
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00E0F0F0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   36
      Left            =   2580
      Style           =   1  'Graphical
      TabIndex        =   42
      Top             =   1680
      Width           =   555
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00E0F0F0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   35
      Left            =   1980
      Style           =   1  'Graphical
      TabIndex        =   41
      Top             =   1680
      Width           =   555
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00E0F0F0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   34
      Left            =   1380
      Style           =   1  'Graphical
      TabIndex        =   40
      Top             =   1680
      Width           =   555
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00E0F0F0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   33
      Left            =   780
      Style           =   1  'Graphical
      TabIndex        =   39
      Top             =   1680
      Width           =   555
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00E0F0F0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   32
      Left            =   180
      Style           =   1  'Graphical
      TabIndex        =   38
      Top             =   1680
      Width           =   555
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00E0F0F0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   31
      Left            =   3180
      Style           =   1  'Graphical
      TabIndex        =   37
      Top             =   2160
      Width           =   555
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00E0F0F0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   30
      Left            =   2580
      Style           =   1  'Graphical
      TabIndex        =   36
      Top             =   2160
      Width           =   555
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00E0F0F0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   29
      Left            =   1980
      Style           =   1  'Graphical
      TabIndex        =   35
      Top             =   2160
      Width           =   555
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00E0F0F0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   28
      Left            =   1380
      Style           =   1  'Graphical
      TabIndex        =   34
      Top             =   2160
      Width           =   555
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00E0F0F0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   27
      Left            =   780
      Style           =   1  'Graphical
      TabIndex        =   33
      Top             =   2160
      Width           =   555
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00E0F0F0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   26
      Left            =   180
      Style           =   1  'Graphical
      TabIndex        =   32
      Top             =   2160
      Width           =   555
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00E0F0F0&
      Caption         =   "MR"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   25
      Left            =   3180
      Style           =   1  'Graphical
      TabIndex        =   31
      Top             =   2640
      Width           =   555
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00E0F0F0&
      Caption         =   "Min"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   24
      Left            =   2580
      Style           =   1  'Graphical
      TabIndex        =   30
      Top             =   2640
      Width           =   555
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00E0F0F0&
      Caption         =   ")"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   23
      Left            =   1980
      Style           =   1  'Graphical
      TabIndex        =   29
      Top             =   2640
      Width           =   555
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00E0F0F0&
      Caption         =   "("
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   22
      Left            =   1380
      Style           =   1  'Graphical
      TabIndex        =   28
      Top             =   2640
      Width           =   555
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00E0F0F0&
      Caption         =   "X-Y"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   21
      Left            =   780
      Style           =   1  'Graphical
      TabIndex        =   27
      Top             =   2640
      Width           =   555
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00E0F0F0&
      Caption         =   "+/-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   20
      Left            =   180
      Style           =   1  'Graphical
      TabIndex        =   26
      Top             =   2640
      Width           =   555
   End
   Begin VB.TextBox txtDisplay 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   18
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   435
      Left            =   180
      Locked          =   -1  'True
      TabIndex        =   0
      Text            =   "0"
      Top             =   360
      Width           =   3555
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H0070B0F0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12.75
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   19
      Left            =   3120
      Style           =   1  'Graphical
      TabIndex        =   21
      Top             =   3180
      Width           =   615
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H0070B0F0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12.75
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   18
      Left            =   2400
      Style           =   1  'Graphical
      TabIndex        =   20
      Top             =   3180
      Width           =   615
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00C0C0C0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12.75
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   17
      Left            =   1620
      Style           =   1  'Graphical
      TabIndex        =   19
      Top             =   3180
      Width           =   615
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00C0C0C0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12.75
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   16
      Left            =   900
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   3180
      Width           =   615
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00C0C0C0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12.75
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   15
      Left            =   180
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   3180
      Width           =   615
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00B0C0E0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12.75
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   14
      Left            =   3120
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   3720
      Width           =   615
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00B0C0E0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12.75
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   13
      Left            =   2400
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   3720
      Width           =   615
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00C0C0C0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12.75
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   12
      Left            =   1620
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   3720
      Width           =   615
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00C0C0C0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12.75
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   11
      Left            =   900
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   3720
      Width           =   615
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00C0C0C0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12.75
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   10
      Left            =   180
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   3720
      Width           =   615
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00B0C0E0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12.75
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   9
      Left            =   3120
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   4260
      Width           =   615
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00B0C0E0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12.75
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   8
      Left            =   2400
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   4260
      Width           =   615
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00C0C0C0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12.75
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   7
      Left            =   1620
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   4260
      Width           =   615
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00C0C0C0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12.75
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   6
      Left            =   900
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   4260
      Width           =   615
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00C0C0C0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12.75
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   5
      Left            =   180
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   4260
      Width           =   615
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00B0C0E0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12.75
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   4
      Left            =   3120
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   4800
      Width           =   615
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00B0C0E0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12.75
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   3
      Left            =   2400
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   4800
      Width           =   615
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00C0C0C0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12.75
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   2
      Left            =   1620
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   4800
      Width           =   615
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00C0C0C0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12.75
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   1
      Left            =   900
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   4800
      Width           =   615
   End
   Begin VB.CommandButton cmdKey 
      BackColor       =   &H00C0C0C0&
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12.75
         Charset         =   238
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   0
      Left            =   180
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   4800
      Width           =   615
   End
   Begin MSComctlLib.ImageList imlIcons 
      Left            =   1020
      Top             =   5040
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   2
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":08CA
            Key             =   "Systray"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmMain.frx":11A4
            Key             =   "About"
         EndProperty
      EndProperty
   End
   Begin VB.Timer tmrPowerOff 
      Interval        =   60000
      Left            =   3180
      Top             =   5040
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   43
      Left            =   3180
      TabIndex        =   92
      Top             =   1020
      Width           =   555
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   42
      Left            =   2580
      TabIndex        =   91
      Top             =   1020
      Width           =   555
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   41
      Left            =   1980
      TabIndex        =   90
      Top             =   1020
      Width           =   555
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   40
      Left            =   1380
      TabIndex        =   89
      Top             =   1020
      Width           =   555
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   39
      Left            =   780
      TabIndex        =   88
      Top             =   1020
      Width           =   555
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   38
      Left            =   180
      TabIndex        =   87
      Top             =   1020
      Width           =   555
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   37
      Left            =   3180
      TabIndex        =   86
      Top             =   1500
      Width           =   555
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   36
      Left            =   2580
      TabIndex        =   85
      Top             =   1500
      Width           =   555
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   35
      Left            =   1980
      TabIndex        =   84
      Top             =   1500
      Width           =   555
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   34
      Left            =   1380
      TabIndex        =   83
      Top             =   1500
      Width           =   555
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   33
      Left            =   780
      TabIndex        =   82
      Top             =   1500
      Width           =   555
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   32
      Left            =   180
      TabIndex        =   81
      Top             =   1500
      Width           =   555
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   31
      Left            =   3180
      TabIndex        =   80
      Top             =   1980
      Width           =   555
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   30
      Left            =   2580
      TabIndex        =   79
      Top             =   1980
      Width           =   555
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   29
      Left            =   1980
      TabIndex        =   78
      Top             =   1980
      Width           =   555
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   28
      Left            =   1380
      TabIndex        =   77
      Top             =   1980
      Width           =   555
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   27
      Left            =   780
      TabIndex        =   76
      Top             =   1980
      Width           =   555
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   26
      Left            =   180
      TabIndex        =   75
      Top             =   1980
      Width           =   555
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   25
      Left            =   3180
      TabIndex        =   74
      Top             =   2460
      Width           =   555
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   24
      Left            =   2580
      TabIndex        =   73
      Top             =   2460
      Width           =   555
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   23
      Left            =   1980
      TabIndex        =   72
      Top             =   2460
      Width           =   555
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   22
      Left            =   1380
      TabIndex        =   71
      Top             =   2460
      Width           =   555
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   21
      Left            =   780
      TabIndex        =   70
      Top             =   2460
      Width           =   555
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   20
      Left            =   180
      TabIndex        =   69
      Top             =   2460
      Width           =   555
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   19
      Left            =   3120
      TabIndex        =   68
      Top             =   3000
      Width           =   615
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   18
      Left            =   2400
      TabIndex        =   67
      Top             =   3000
      Width           =   615
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   17
      Left            =   1620
      TabIndex        =   66
      Top             =   3000
      Width           =   615
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   16
      Left            =   900
      TabIndex        =   65
      Top             =   3000
      Width           =   615
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   15
      Left            =   180
      TabIndex        =   64
      Top             =   3000
      Width           =   615
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   14
      Left            =   3120
      TabIndex        =   63
      Top             =   3540
      Width           =   615
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   13
      Left            =   2400
      TabIndex        =   62
      Top             =   3540
      Width           =   615
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   12
      Left            =   1620
      TabIndex        =   61
      Top             =   3540
      Width           =   615
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   11
      Left            =   900
      TabIndex        =   60
      Top             =   3540
      Width           =   615
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   10
      Left            =   180
      TabIndex        =   59
      Top             =   3540
      Width           =   615
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   9
      Left            =   3120
      TabIndex        =   58
      Top             =   4080
      Width           =   615
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   8
      Left            =   2400
      TabIndex        =   57
      Top             =   4080
      Width           =   615
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   7
      Left            =   1620
      TabIndex        =   56
      Top             =   4080
      Width           =   615
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   6
      Left            =   900
      TabIndex        =   55
      Top             =   4080
      Width           =   615
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   5
      Left            =   180
      TabIndex        =   54
      Top             =   4080
      Width           =   615
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   4
      Left            =   3120
      TabIndex        =   25
      Top             =   4620
      Width           =   615
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   3
      Left            =   2400
      TabIndex        =   24
      Top             =   4620
      Width           =   615
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Index           =   2
      Left            =   1620
      TabIndex        =   23
      Top             =   4620
      Width           =   615
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   1
      Left            =   900
      TabIndex        =   22
      Top             =   4620
      Width           =   615
   End
   Begin VB.Shape Shape1 
      BorderColor     =   &H00404040&
      FillColor       =   &H00E0E0E0&
      FillStyle       =   0  'Solid
      Height          =   735
      Left            =   120
      Top             =   120
      Width           =   3675
   End
   Begin VB.Label lblKey 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   238
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   195
      Index           =   0
      Left            =   180
      TabIndex        =   1
      Top             =   4620
      Width           =   615
   End
   Begin VB.Shape Shape2 
      FillColor       =   &H00404040&
      FillStyle       =   0  'Solid
      Height          =   975
      Left            =   0
      Top             =   0
      Width           =   3915
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Begin VB.Menu mnuFileExit 
         Caption         =   "E&xit"
      End
   End
   Begin VB.Menu mnuEdit 
      Caption         =   "&Edit"
      Begin VB.Menu mnuEditCopy 
         Caption         =   "&Copy"
      End
      Begin VB.Menu mnuEditPaste 
         Caption         =   "&Paste"
      End
   End
   Begin VB.Menu mnuHelp 
      Caption         =   "&Help"
      Begin VB.Menu mnuHelpContents 
         Caption         =   "&Contents"
      End
      Begin VB.Menu mnuHelpAbout 
         Caption         =   "&About"
      End
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public sLanguage As String
Public lLocaleID As Long
Public lTmr As Long
Public lAutoOff As Long

Private Sub Form_Load()
  ' ***** LOAD SETTINGS *****
  sLanguage = "Auto."
  SetAppLanguage
  Me.Caption = App.Title
  Me.Width = 4005
  Me.Height = 6075
  Me.Left = Val(LoadSett("Settings", "Main Form - Left", Str((Screen.Width - Me.Width) / 2)))
  Me.Top = Val(LoadSett("Settings", "Main Form - Top", Str((Screen.Height - Me.Height) / 2)))
  
  lAutoOff = Val(Trim(LoadSett("Settings", "Main - PowerOff Timer", "5")))
  Show
  DisplayShow LoadSett("Settings", "Calculator - Mode", "CALC")
  DisplayShow LoadSett("Settings", "Calculator - Angl", "DEG")
  CalcFormatSet LoadSett("Settings", "Calculator - Format", "DEC")
  CalcMemoSet Val2(Trim(LoadSett("Settings", "Calculator - Memo", "0")), 0)
  DisplayShow "AC"
End Sub

Private Sub Form_Unload(Cancel As Integer)
  ' ***** SAVE SETTINGS *****
  If Me.WindowState <> vbMinimized Then
    If Me.WindowState <> vbMaximized Then
      SaveSett "Settings", "Main Form - Left", Trim(Str(Me.Left))
      SaveSett "Settings", "Main Form - Top", Trim(Str(Me.Top))
    End If
    SaveSett "Settings", "Main Form - WindowState", Trim(Str(Me.WindowState))
  End If
  SaveSett "Settings", "Calculator - Mode", CalcMode
  SaveSett "Settings", "Calculator - Angl", CalcAngl
  SaveSett "Settings", "Calculator - Format", CalcFormat
  SaveSett "Settings", "Calculator - Memo", Trim(Str2(CalcMemo, 0))
End Sub

Private Sub tmrPowerOff_Timer()
  lTmr = lTmr - 1
  If lTmr < 1 Then mnuFileExit_Click
End Sub

Public Sub TMR()
  lTmr = lAutoOff
  tmrPowerOff.Enabled = False
  tmrPowerOff.Enabled = True
End Sub


Private Sub mnuFileExit_Click()
  Unload Me
End Sub

Private Sub mnuHelpAbout_Click()
  frmAbout.Show vbModal, Me
End Sub


Private Sub txtDisplay_KeyPress(KeyAscii As Integer)
  Dim sChr As String
  sChr = Chr(KeyAscii)
  If KeyAscii = 27 Then sChr = "AC"
  If KeyAscii = 13 Then sChr = "="
  If sChr = "_" Then sChr = "INV"
  If sChr = "(" Then sChr = "(---"
  If sChr = ")" Then sChr = "---)"
  If sChr = "x" Then sChr = "EXP"
  If sChr = "," Then sChr = "."
  If sChr = "*" Then sChr = "×"
  If sChr = "/" Then sChr = "÷"
  If sChr = "!" Then sChr = "_MR"
  DisplayShow sChr
End Sub

Private Sub txtDisplay_KeyDown(KeyCode As Integer, Shift As Integer)
  Dim sChr As String
  If KeyCode = 115 Then 'F4
    If CalcAngl = "DEG" Then
      sChr = "RAD"
    ElseIf CalcAngl = "RAD" Then
      sChr = "GRA"
    Else
      sChr = "DEG"
    End If
  End If
  If KeyCode = 46 Then sChr = "CE" ' Delete
  If KeyCode = 77 And Shift = 2 Then sChr = "M in" ' Ctrl+M
  If KeyCode = 82 And Shift = 2 Then sChr = "MR" ' Ctrl+R
  If KeyCode = 80 And Shift = 2 Then sChr = "M+" ' Ctrl+P
  If sChr <> "" Then DisplayShow sChr
End Sub

Private Sub cmdKey_Click(Index As Integer)
  DisplayShow cmdKey(Index).Tag
End Sub

Private Sub DisplayShow(sKey As String)
  TMR
  txtDisplay.Text = CalcFunc(sKey)
  txtInv.Text = IIf(CalcInv, "INV", "")
  txtMode.Text = CalcMode
  txtMemo.Text = IIf(CalcMemo <> 0, "M", "")
  txtRpt.Text = IIf(CalcRpt, "K", "")
  txtAngl.Text = IIf(InStr(1, "BINOCTHEX", CalcFormat) > 0, "", CalcAngl)
  txtFormat.Text = Left(IIf(CalcFormat = "DEC", "", CalcFormat), 3)
  txtDisplay.SetFocus
  txtDisplay.SelStart = Len(txtDisplay.Text)
End Sub


Public Sub SetAppLanguage()
  '12.06.2005.
  sLanguage = LoadSett("Settings", "Main - Language", "Auto.")
  If sLanguage = "Auto." Then sLanguage = GetLocLanguage
  lLocaleID = LocaleID(sLanguage)
  
  Select Case sLanguage
  Case "MNL", "SRL"
'    mnuSystrayShow.Caption = "&Prikaži"
'    mnuSystrayExit.Caption = "&Izlaz"
    mnuFile.Caption = "&Fajl"
    mnuFileExit.Caption = "&Izlaz"
    mnuEdit.Caption = "&Ureðivanje"
'    mnuEditCut.Caption = "&Isjeci"
    mnuEditCopy.Caption = "&Kopiraj"
    mnuEditPaste.Caption = "&Nalijepi"
    mnuHelp.Caption = "&Pomoæ"
    mnuHelpContents.Caption = "&Sadržaj..."
    mnuHelpAbout.Caption = "&O..."
  Case Else
'    mnuSystrayShow.Caption = "&Show"
'    mnuSystrayExit.Caption = "E&xit"
    mnuFile.Caption = "&File"
    mnuFileExit.Caption = "E&xit"
    mnuEdit.Caption = "&Edit"
'    mnuEditCut.Caption = "Cu&t"
    mnuEditCopy.Caption = "&Copy"
    mnuEditPaste.Caption = "&Paste"
    mnuHelp.Caption = "&Help"
    mnuHelpContents.Caption = "&Contents..."
    mnuHelpAbout.Caption = "&About..."
  End Select
  
End Sub

