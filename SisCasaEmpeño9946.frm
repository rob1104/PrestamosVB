VERSION 5.00
Begin VB.Form MBCambioPlanPago 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Cambio de Plan de Pago"
   ClientHeight    =   3015
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5415
   Icon            =   "SisCasaEmpeño9946.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3015
   ScaleWidth      =   5415
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FPeriodo 
      Height          =   3015
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   5415
      Begin VB.CommandButton Cancelar 
         Caption         =   "&Cancelar"
         Height          =   495
         Left            =   1260
         TabIndex        =   3
         Top             =   2400
         Width           =   1035
      End
      Begin VB.CommandButton Aceptar 
         Caption         =   "&Aceptar"
         Height          =   495
         Left            =   180
         TabIndex        =   2
         Top             =   2400
         Width           =   1035
      End
      Begin VB.ComboBox Plazos 
         Height          =   315
         Index           =   1
         Left            =   1620
         TabIndex        =   1
         Top             =   1440
         Width           =   3555
      End
      Begin VB.ComboBox Plazos 
         Height          =   315
         Index           =   0
         Left            =   1620
         TabIndex        =   0
         Top             =   1080
         Width           =   3555
      End
      Begin VB.Image Image1 
         Height          =   660
         Left            =   900
         Picture         =   "SisCasaEmpeño9946.frx":030A
         Top             =   240
         Width           =   3630
      End
      Begin VB.Label Label9 
         Caption         =   "Tipo de Pago:"
         Height          =   195
         Index           =   0
         Left            =   240
         TabIndex        =   8
         Top             =   1500
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Plazo:"
         Height          =   195
         Index           =   1
         Left            =   240
         TabIndex        =   7
         Top             =   1140
         Width           =   1875
      End
      Begin VB.Label Pagos 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   1620
         TabIndex        =   5
         Top             =   1800
         Width           =   615
      End
      Begin VB.Label Label9 
         Caption         =   "Número de Pagos:"
         Height          =   195
         Index           =   2
         Left            =   240
         TabIndex        =   6
         Top             =   1860
         Width           =   1875
      End
   End
End
Attribute VB_Name = "MBCambioPlanPago"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCambioPlanPago
'   ARCHIVO     : SisCasaEmpeño9946.frm
'   FUNCION     : OPCIONES: BOLETAS: CAMBIO DEL PLAN DE PAGO
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Aceptar_Click()
    '----- Acepto el Cambio de Plan de Pago
    PlazoPASO = Val(Left(Plazos(0).Text, 2))
    TipoPagoPASO = Val(Left(Plazos(1).Text, 1))
    NumeroPagoPASO = Val(Pagos.Caption)
    SwESCAPE = True
    Unload Me
End Sub
Private Sub Cancelar_Click()
    '----- Cancelar
    SwESCAPE = False
    Unload Me
End Sub
Private Sub Form_Load()
    '----- Cargo Meses de Préstamo
    Plazos(0).AddItem "01 MESES"
    Plazos(0).AddItem "02 MESES"
    Plazos(0).AddItem "03 MESES"
    Plazos(0).AddItem "04 MESES"
    Plazos(0).AddItem "05 MESES"
    Plazos(0).AddItem "06 MESES"
    Plazos(0).AddItem "07 MESES"
    Plazos(0).AddItem "08 MESES"
    Plazos(0).AddItem "09 MESES"
    Plazos(0).AddItem "10 MESES"
    Plazos(0).AddItem "11 MESES"
    Plazos(0).AddItem "12 MESES"
    Plazos(0).ListIndex = 0
    '----- Cargo Períodos de Préstamo
    Plazos(1).AddItem "1 SEMANAL"
    Plazos(1).AddItem "2 QUINCENAL"
    Plazos(1).AddItem "3 MENSUAL"
    Plazos(1).ListIndex = 0
End Sub
Private Sub Plazos_Click(Index As Integer)
    '----- Recalculo la Cantidad de Pagos
    Select Case Val(Left(Plazos(1).Text, 1))
           Case Is = 1
                '----- Semanal
                Pagos.Caption = Val(Left(Plazos(0).Text, 2)) * 4
           Case Is = 2
                '----- Quincenal
                Pagos.Caption = Val(Left(Plazos(0).Text, 2)) * 2
           Case Is = 3
                '----- Mensual
                Pagos.Caption = Val(Left(Plazos(0).Text, 2)) * 1
    End Select
End Sub
Private Sub Plazos_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Plazos_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub

