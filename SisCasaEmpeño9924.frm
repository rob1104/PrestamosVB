VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MJCapturaNotaMostrador 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - JOYERIA - Nota de Mostrador"
   ClientHeight    =   1770
   ClientLeft      =   6000
   ClientTop       =   885
   ClientWidth     =   4425
   Icon            =   "SisCasaEmpeño9924.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1770
   ScaleWidth      =   4425
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FPeriodo 
      Height          =   1755
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   4395
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   3600
         Picture         =   "SisCasaEmpeño9924.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   240
         Width           =   315
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   420
         Index           =   0
         Left            =   2340
         TabIndex        =   2
         Top             =   600
         Width           =   1935
      End
      Begin VB.CommandButton Cancelar 
         Caption         =   "&Cancelar"
         Height          =   495
         Left            =   2280
         TabIndex        =   4
         Top             =   1140
         Width           =   1995
      End
      Begin VB.CommandButton Aceptar 
         Caption         =   "&Aceptar"
         Height          =   495
         Left            =   120
         TabIndex        =   3
         Top             =   1140
         Width           =   2115
      End
      Begin MSMask.MaskEdBox Fecha 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
         Height          =   315
         Index           =   0
         Left            =   2340
         TabIndex        =   0
         Top             =   240
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label LFecha 
         Caption         =   "Fecha de Nota de Mostrador:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   7
         Top             =   300
         Width           =   2715
      End
      Begin VB.Label Label1 
         Caption         =   "Nota de Mostrador:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   6
         Top             =   660
         Width           =   2895
      End
   End
End
Attribute VB_Name = "MJCapturaNotaMostrador"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MJCapturaNotaMostrador
'   ARCHIVO     : SisCasaEmpeño9924.frm
'   FUNCION     : OPCIONES: JOYERIA: CAPTURA DE NOTA DE MOSTRADOR
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Aceptar_Click()
    '----- Acepto la Nota de Mostrador
    SwESCAPE = True
    FolioPASO = Val(Campo(0).Text)
    FechaNotaPASO = Fecha(0).Text
    Unload Me
End Sub
Private Sub Campo_GotFocus(Index As Integer)
    Campo(Index).BackColor = YELLOW
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
End Sub
Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       FolioPASO = 0
       FechaNotaPASO = ""
       Unload Me
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Cancelar_Click()
    '----- Cancelar
    FolioPASO = 0
    FechaNotaPASO = ""
    Unload Me
End Sub
Private Sub CatFechas_Click(Index As Integer)
    '----- Captura de Fecha por medio de Calendario
    FechaPASO = Fecha(Index).Text
    MBCapturaFecha.Show 1
    If Vacio(FechaPASO) = "S" Then
       Fecha(Index).SetFocus
       Exit Sub
    End If
    Fecha(Index).Text = FechaPASO
    Fecha(Index).SetFocus
    Sendkeys "{Tab}"
End Sub
Private Sub Fecha_GotFocus(Index As Integer)
    Fecha(Index).BackColor = YELLOW
    Fecha(Index).SelStart = 0
    Fecha(Index).SelLength = Len(Fecha(Index).Text)
    ValorFirst = Fecha(Index).Text
End Sub
Private Sub Fecha_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       Fecha(Index).Text = ValorFirst
    End If
    If KeyCode = KEY_F4 Then
       KeyCode = 0
       CatFechas_Click Index
    End If
End Sub
Private Sub Fecha_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If ValidaFecha(Fecha(Index).Text) = "N" Then
          MensajeError "Fecha Inválida"
          Fecha(Index).Text = ValorFirst
          Fecha(Index).SetFocus
          Exit Sub
       End If
       Sendkeys "{Tab}"
    End If
End Sub
Private Sub Fecha_LostFocus(Index As Integer)
    Fecha(Index).BackColor = WHITE
    If ValidaFecha(Fecha(Index).Text) = "N" Then
       MensajeError "Fecha Inválida"
       Fecha(Index).SetFocus
       Fecha(Index).Text = ValorFirst
       Exit Sub
    End If
End Sub
Private Sub Form_Load()
    '----- Defino Longitudes Máximas
    Campo(0).MaxLength = 12
    '----- Inicializo Campos
    Campo(0).Text = "0"
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
End Sub
