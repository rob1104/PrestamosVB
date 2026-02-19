VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form MBConfiguracionRespaldo 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Configuración de Resplado de Base de Datos"
   ClientHeight    =   2445
   ClientLeft      =   150
   ClientTop       =   435
   ClientWidth     =   11235
   Icon            =   "SisCasaEmpeño9966.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2445
   ScaleWidth      =   11235
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Boton 
      Height          =   315
      Index           =   3
      Left            =   10860
      Picture         =   "SisCasaEmpeño9966.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   7
      TabStop         =   0   'False
      ToolTipText     =   "Selección de Ruta de Acceso"
      Top             =   2040
      Width           =   315
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   2
      Left            =   2220
      TabIndex        =   4
      Top             =   1680
      Width           =   8550
   End
   Begin VB.CommandButton Boton 
      Height          =   315
      Index           =   2
      Left            =   10860
      Picture         =   "SisCasaEmpeño9966.frx":0614
      Style           =   1  'Graphical
      TabIndex        =   5
      TabStop         =   0   'False
      ToolTipText     =   "Selección de Ruta de Acceso"
      Top             =   1680
      Width           =   315
   End
   Begin VB.TextBox Campo 
      Height          =   315
      IMEMode         =   3  'DISABLE
      Index           =   3
      Left            =   2220
      TabIndex        =   6
      Top             =   2040
      Width           =   8565
   End
   Begin VB.CommandButton Boton 
      Height          =   315
      Index           =   1
      Left            =   10860
      Picture         =   "SisCasaEmpeño9966.frx":091E
      Style           =   1  'Graphical
      TabIndex        =   3
      TabStop         =   0   'False
      ToolTipText     =   "Selección de Ruta de Acceso"
      Top             =   1320
      Width           =   315
   End
   Begin VB.CommandButton Boton 
      Height          =   315
      Index           =   0
      Left            =   10860
      Picture         =   "SisCasaEmpeño9966.frx":0C28
      Style           =   1  'Graphical
      TabIndex        =   1
      TabStop         =   0   'False
      ToolTipText     =   "Selección de Ruta de Acceso"
      Top             =   960
      Width           =   315
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   1200
      Top             =   3000
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   1
      Left            =   2220
      TabIndex        =   2
      Top             =   1320
      Width           =   8550
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   0
      Left            =   2220
      TabIndex        =   0
      Top             =   960
      Width           =   8550
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   10
      Top             =   0
      Width           =   11235
      _ExtentX        =   19817
      _ExtentY        =   1588
      ButtonWidth     =   3122
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "       F6 Confirmar       "
            Object.ToolTipText     =   "Confirmar"
            ImageIndex      =   12
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   13
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   420
      Top             =   3000
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   13
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9966.frx":0F32
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9966.frx":180C
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9966.frx":1B26
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9966.frx":1E40
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9966.frx":215A
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9966.frx":2474
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9966.frx":278E
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9966.frx":2AA8
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9966.frx":2DC2
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9966.frx":30DC
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9966.frx":33F6
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9966.frx":3710
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9966.frx":3B62
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Label Label9 
      Caption         =   "Ruta RESPALDO 1:"
      Height          =   195
      Left            =   120
      TabIndex        =   12
      Top             =   1380
      Width           =   2355
   End
   Begin VB.Label Label4 
      Caption         =   "Ruta RESPALDO 3"
      Height          =   225
      Left            =   120
      TabIndex        =   11
      Top             =   2100
      Width           =   3045
   End
   Begin VB.Label Label11 
      Caption         =   "Ruta RESPALDO 2"
      Height          =   195
      Left            =   120
      TabIndex        =   9
      Top             =   1740
      Width           =   3045
   End
   Begin VB.Label Label2 
      Caption         =   "ORIGEN de Base de Datos:"
      Height          =   240
      Left            =   120
      TabIndex        =   8
      Top             =   1020
      Width           =   3285
   End
   Begin VB.Menu Mnu_Opciones 
      Caption         =   "&Opciones"
      Begin VB.Menu Mnu_Opciones_Confirmar 
         Caption         =   "Confirmar"
         Shortcut        =   {F6}
      End
      Begin VB.Menu Mnu_Opciones_Salir 
         Caption         =   "Salir"
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MBConfiguracionRespaldo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBConfiguracionRespaldo
'   ARCHIVO     : SisCasaEmpeño9966.frm
'   FUNCION     : OPCIONES: BOLETAS: CONFIGURACION DE RESPALDO DE BASE DE DATOS
'   FECHA INICIO: 24-JUN-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Boton_Click(Index As Integer)
    On Error GoTo ErrorDisco
    '----- Rutas de Acceso
    PathActual = ""
    If Vacio(Campo(Index).Text) = "N" Then
       If ValidoRuta(Campo(Index).Text) = "S" Then
          PathActual = Campo(Index).Text
       End If
    End If
    MBSeleccionaRuta.Show 1
    DoEvents
    If DDD <> "" Then
       Campo(Index).Text = Format(DDD, ">")
    End If
    Campo(Index).SetFocus
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
    Exit Sub
ErrorDisco:
    Screen.MousePointer = 0
    If Err = 32755 Or Err = 75 Then
       '----- Cancel Was Selected
       Campo(Index).SetFocus
       Exit Sub
    End If
End Sub
Private Sub Campo_GotFocus(Index As Integer)
    Campo(Index).BackColor = YELLOW
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
    ValorFirst = Campo(Index).Text
End Sub
Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       Campo(Index).Text = ValorFirst
    End If
    If KeyCode = KEY_F4 And (Index = 0 Or Index = 1 Or Index = 2 Or Index = 3) Then
       KeyCode = 0
       Boton_Click (Index)
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
       Exit Sub
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "10")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "10")
    If Index = 2 Then KeyAscii = SetKey(KeyAscii, "10")
    If Index = 3 Then KeyAscii = SetKey(KeyAscii, "10")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Form_Load()
    '----- Defino Longitudes de Campos
    Campo(0).MaxLength = 180
    Campo(1).MaxLength = 180
    Campo(2).MaxLength = 180
    Campo(3).MaxLength = 180
    '----- Defino Valores por Default
    If SwESCAPE = True Then
       Campo(0).Text = "C:\SISTEMA DE CASA DE EMPEÑO\BASE DE DATOS\"
       Campo(1).Text = "C:\RESPALDO BASE DE DATOS\"
       Campo(2).Text = "E:\RESPALDO BASE DE DATOS\"
       Campo(3).Text = ""
    End If
End Sub
Private Sub Mnu_Opciones_Confirmar_Click()
    On Error GoTo ErrorConfig
    '----- Verifico Ruta de Origen de BASE DE DATOS
    If Vacio(Campo(0).Text) = "S" Then
       MensajeError "NO se ha dado la Ruta Origen de la BASE DE DATOS"
       Campo(0).SetFocus
       Exit Sub
    End If
    If ValidoRuta(Campo(0).Text) = "N" Then
       MensajeError "Ruta de Acceso a la BASE DE DATOS Origen Inválida"
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Verifico Ruta de RESPALDO 1
    If Vacio(Campo(1).Text) = "S" Then
       MensajeError "NO se ha dado la Ruta del RESPALDO 1"
       Campo(1).SetFocus
       Exit Sub
    End If
    If ValidoRuta(Campo(1).Text) = "N" Then
       MensajeError "Ruta de Acceso al RESPALDO 1 Inválida"
       Campo(1).SetFocus
       Exit Sub
    End If
    '----- Verifico Ruta de RESPALDO 2
    If Vacio(Campo(2).Text) = "N" Then
       If ValidoRuta(Campo(2).Text) = "N" Then
          MensajeError "Ruta de Acceso al RESPALDO 2 Inválida"
          Campo(2).SetFocus
          Exit Sub
       End If
    End If
    '----- Verifico Ruta de RESPALDO 3
    If Vacio(Campo(3).Text) = "N" Then
       If ValidoRuta(Campo(3).Text) = "N" Then
          MensajeError "Ruta de Acceso al RESPALDO 3 Inválida"
          Campo(3).SetFocus
          Exit Sub
       End If
    End If
    '----- Grabo Archivo de Configuración de Respaldos
    Open "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-RESPALDO.TXT" For Output As #5
    Write #5, Campo(0).Text
    Write #5, Campo(1).Text
    Write #5, Campo(2).Text
    Write #5, Campo(3).Text
    Close #5
    Unload Me
    Exit Sub
ErrorConfig:
    If Err.Number = 76 Then
       Mensaje "NO Existe la Carpeta de Configuración del Sistema de Casas de Empeño SICAE" & Salto & _
               "C:\CONFIGURACION SICAE\" & Salto & _
               "Favor de Comunicarse con el Proveedor de su Sistema"
       Close
       End
    End If
    Mensaje "ERROR: " & Err.Number & Salto & "DESCRIPCION: " & Err.Description
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    Close
    End
    Unload Me
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1 '----- Confirmar
                Mnu_Opciones_Confirmar_Click
           Case Is = 2 '----- Salir
                Mnu_Opciones_Salir_Click
    End Select
End Sub
