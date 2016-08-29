VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmMega 
   Caption         =   "Mega Sena - Apostas"
   ClientHeight    =   2265
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10890
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   2265
   ScaleWidth      =   10890
   StartUpPosition =   3  'Windows Default
   Begin MSComctlLib.ProgressBar PB 
      Height          =   255
      Left            =   60
      TabIndex        =   9
      Top             =   1425
      Width           =   10785
      _ExtentX        =   19024
      _ExtentY        =   450
      _Version        =   393216
      BorderStyle     =   1
      Appearance      =   0
      Min             =   1e-4
      Max             =   100
      Scrolling       =   1
   End
   Begin VB.TextBox txtAposta 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   510
      Left            =   5895
      TabIndex        =   0
      Top             =   1710
      Width           =   4965
   End
   Begin VB.CommandButton cmdRodar 
      Caption         =   "RODAR"
      Default         =   -1  'True
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   75
      TabIndex        =   1
      Top             =   1740
      Width           =   2190
   End
   Begin VB.TextBox txtNumeros 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "DigifaceWide"
         Size            =   48
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   1290
      Index           =   6
      Left            =   9315
      Locked          =   -1  'True
      TabIndex        =   8
      TabStop         =   0   'False
      Text            =   "00"
      Top             =   45
      Width           =   1545
   End
   Begin VB.TextBox txtNumeros 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "DigifaceWide"
         Size            =   48
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   1290
      Index           =   5
      Left            =   7770
      TabIndex        =   7
      TabStop         =   0   'False
      Text            =   "00"
      Top             =   45
      Width           =   1545
   End
   Begin VB.TextBox txtNumeros 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "DigifaceWide"
         Size            =   48
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   1290
      Index           =   4
      Left            =   6225
      TabIndex        =   6
      TabStop         =   0   'False
      Text            =   "00"
      Top             =   45
      Width           =   1545
   End
   Begin VB.TextBox txtNumeros 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "DigifaceWide"
         Size            =   48
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   1290
      Index           =   3
      Left            =   4680
      TabIndex        =   5
      TabStop         =   0   'False
      Text            =   "00"
      Top             =   45
      Width           =   1545
   End
   Begin VB.TextBox txtNumeros 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "DigifaceWide"
         Size            =   48
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   1290
      Index           =   2
      Left            =   3135
      TabIndex        =   4
      TabStop         =   0   'False
      Text            =   "00"
      Top             =   45
      Width           =   1545
   End
   Begin VB.TextBox txtNumeros 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "DigifaceWide"
         Size            =   48
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   1290
      Index           =   1
      Left            =   1590
      TabIndex        =   3
      TabStop         =   0   'False
      Text            =   "00"
      Top             =   45
      Width           =   1545
   End
   Begin VB.TextBox txtNumeros 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "DigifaceWide"
         Size            =   48
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   1290
      Index           =   0
      Left            =   45
      TabIndex        =   2
      TabStop         =   0   'False
      Text            =   "00"
      Top             =   45
      Width           =   1545
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "APOSTA:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   4485
      TabIndex        =   10
      Top             =   1800
      Width           =   1305
   End
End
Attribute VB_Name = "frmMega"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit



Private Sub cmdRodar_Click()
    Dim Num As Integer
    Dim X As Integer
    Dim J As Integer
    Dim Y As Integer
    Dim Z As Integer
    For X = 0 To txtNumeros.Count - 1
        txtNumeros(X).ForeColor = vbWhite
    Next
    For X = 0 To txtNumeros.Count - 1
        Randomize
        J = Rnd() * 999
        PB.Min = 0
        PB.Max = J
        For Y = 0 To J
            Randomize
            Num = Rnd() * 60
            PB.Value = Y
            txtNumeros(X).Text = Right("00" & Trim(Str(Num)), 2)
            DoEvents
        Next
        For Z = X - 1 To 0 Step -1
            If InStr(1, txtNumeros(Z).Text, Right("00" & Trim(Str(Num)), 2)) Then
                X = X - 1
                Exit For
            End If
        Next
    Next
    For X = 0 To txtNumeros.Count - 1
        If InStr(1, txtAposta.Text, txtNumeros(X).Text) Then
            txtNumeros(X).ForeColor = vbRed
        End If
    Next
End Sub
