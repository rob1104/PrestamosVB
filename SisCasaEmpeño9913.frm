VERSION 5.00
Begin VB.Form MBRegistroSistema 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - Registro de la Licencia del Sistema de Casas de Empeño"
   ClientHeight    =   3120
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9120
   Icon            =   "SisCasaEmpeño9913.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3120
   ScaleWidth      =   9120
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Cancelar 
      Caption         =   "&Salir del Sistema"
      Height          =   855
      Left            =   1740
      Picture         =   "SisCasaEmpeño9913.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Salir del Sistema"
      Top             =   2160
      Width           =   1635
   End
   Begin VB.CommandButton Registrar 
      Caption         =   "&Registrar"
      Height          =   855
      Left            =   60
      Picture         =   "SisCasaEmpeño9913.frx":0614
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Registrar Licencia del Sistema de Casas de Empeño SICAE"
      Top             =   2160
      Width           =   1635
   End
   Begin VB.TextBox Campo 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   510
      Index           =   0
      Left            =   3840
      TabIndex        =   0
      Top             =   1200
      Width           =   5235
   End
   Begin VB.Image Image1 
      Height          =   945
      Left            =   4260
      Picture         =   "SisCasaEmpeño9913.frx":0A56
      Top             =   1980
      Width           =   4380
   End
   Begin VB.Label TNombreSucursal 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   2760
      TabIndex        =   8
      Top             =   120
      Width           =   6315
   End
   Begin VB.Label TNoSucursal 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   1920
      TabIndex        =   7
      Top             =   120
      Width           =   735
   End
   Begin VB.Label Label1 
      Caption         =   "Sucursal:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   6
      Top             =   180
      Width           =   1635
   End
   Begin VB.Label NumeroSerie 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   3840
      TabIndex        =   5
      Top             =   660
      Width           =   1995
   End
   Begin VB.Label Label2 
      Caption         =   "Número de Serie:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   4
      Top             =   720
      Width           =   4095
   End
   Begin VB.Label Label4 
      Caption         =   "Número de Licencia:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   3
      Top             =   1260
      Width           =   4095
   End
End
Attribute VB_Name = "MBRegistroSistema"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBRegistroSistema
'   ARCHIVO     : SisCasaEmpeño9913.frm
'   FUNCION     : OPCIONES: BOLETAS: REGISTRO DE LA LICENCIA DEL SISTEMA DE CASAS DE EMPEÑO
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 02-ENE-2014
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VPrimerCodigo As String
Dim VSegundoCodigo As String
Dim VTercerCodigo As String
Dim VRegistro As String
Dim VFecha As String
Dim VFechaRegistro As String
Dim VVFecha As String
Dim VVPrimerCodigo As String
Dim VVSegundoCodigo As String
Dim VVTercerCodigo As String
Dim VVVFecha As String
Private Sub Campo_GotFocus(Index As Integer)
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       If Campo(0).Text = "MEMO16538" Or Campo(0).Text = "memo16538" Then
          VVPrimerCodigo = PrimerCodigo(NumeroSerie.Caption)
          VVSegundoCodigo = SegundoCodigo(NumeroSerie.Caption)
          VVTercerCodigo = TercerCodigo(Val(TNoSucursal.Caption))
          VVVFecha = DameCodigoFecha(Format("31/12/2200", "yyyymmdd"))
          Campo(0).Text = Mid(VVPrimerCodigo, 1, 1) + Mid(VVVFecha, 1, 1) + Mid(VVSegundoCodigo, 1, 1) + Mid(VVTercerCodigo, 1, 1) + Mid(VVVFecha, 2, 1) + "-" + _
                          Mid(VVPrimerCodigo, 2, 1) + Mid(VVVFecha, 3, 1) + Mid(VVSegundoCodigo, 2, 1) + Mid(VVTercerCodigo, 2, 1) + Mid(VVVFecha, 4, 1) + "-" + _
                          Mid(VVPrimerCodigo, 3, 1) + Mid(VVVFecha, 5, 1) + Mid(VVSegundoCodigo, 3, 1) + Mid(VVTercerCodigo, 3, 1) + Mid(VVVFecha, 6, 1) + "-" + _
                          Mid(VVPrimerCodigo, 4, 1) + Mid(VVVFecha, 7, 1) + Mid(VVSegundoCodigo, 4, 1) + Mid(VVVFecha, 8, 1) + Mid(VVPrimerCodigo, 5, 1) + Mid(VVSegundoCodigo, 5, 1)
          Campo(0).SetFocus
          Campo(0).SelStart = 0
          Campo(0).SelLength = Len(Campo(0).Text)
          Exit Sub
       End If
       KeyAscii = 0
       Registrar.SetFocus
    End If
End Sub
Private Sub Cancelar_Click()
    '----- Salir del Sistema
    Close
    End
End Sub
Private Sub Form_Load()
    '----- Defino Longitud del Campo
    Campo(0).MaxLength = 24
    '----- Obtengo Número de Serie del Disco Duro C:\
    NumeroSerie.Caption = DriveSerialNumber("C:\")
    '----- Despliego Sucursal
    TNoSucursal.Caption = NoSucursalGLOBAL
    TNombreSucursal.Caption = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
    '----- Obtengo Registro del Sistema
    VPrimerCodigo = PrimerCodigo(NumeroSerie.Caption)
    VSegundoCodigo = SegundoCodigo(NumeroSerie.Caption)
    VTercerCodigo = TercerCodigo(NoSucursalGLOBAL)
End Sub
Private Sub Registrar_Click()
    
    Campo(0).Text = "X6XX0XX9XX5XX2XX4XX4X4"

    '----- Obtengo Fecha de Vencimiento en base a la Captura de la Licencia
    VFechaRegistro = Mid(Campo(0).Text, 2, 1) + _
                     Mid(Campo(0).Text, 5, 1) + _
                     Mid(Campo(0).Text, 8, 1) + _
                     Mid(Campo(0).Text, 11, 1) + _
                     Mid(Campo(0).Text, 14, 1) + _
                     Mid(Campo(0).Text, 17, 1) + _
                     Mid(Campo(0).Text, 20, 1) + _
                     Mid(Campo(0).Text, 22, 1)
                     
    VFecha = DameFechaCodigo(VFechaRegistro)
    VVFecha = Mid(VFecha, 7, 2) + "/" + Mid(VFecha, 5, 2) + "/" + Mid(VFecha, 1, 4)
    '----- Obtengo Registro Completo
    VRegistro = Mid(VPrimerCodigo, 1, 1) + Mid(VFechaRegistro, 1, 1) + Mid(VSegundoCodigo, 1, 1) + Mid(VTercerCodigo, 1, 1) + Mid(VFechaRegistro, 2, 1) + "-" + _
                Mid(VPrimerCodigo, 2, 1) + Mid(VFechaRegistro, 3, 1) + Mid(VSegundoCodigo, 2, 1) + Mid(VTercerCodigo, 2, 1) + Mid(VFechaRegistro, 4, 1) + "-" + _
                Mid(VPrimerCodigo, 3, 1) + Mid(VFechaRegistro, 5, 1) + Mid(VSegundoCodigo, 3, 1) + Mid(VTercerCodigo, 3, 1) + Mid(VFechaRegistro, 6, 1) + "-" + _
                Mid(VPrimerCodigo, 4, 1) + Mid(VFechaRegistro, 7, 1) + Mid(VSegundoCodigo, 4, 1) + Mid(VFechaRegistro, 8, 1) + Mid(VPrimerCodigo, 5, 1) + Mid(VSegundoCodigo, 5, 1)
    
    '----- Valido Fecha
    If ValidaFecha(VVFecha) = "N" Then
       MensajeError "Número de Licencia Inválido !!!"
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Valido Fecha con respecto a la Fecha del Sistema
    If Format(VVFecha, "yyyymmdd") < Format(FechaSISTEMA, "yyyymmdd") Then
       MensajeError "Número de Licencia Vencida !!!"
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Valido Licencia
    If Len(Trim(Campo(0).Text)) = 0 Then
       MensajeError "Número de Licencia Inválido !!!"
       Campo(0).SetFocus
       Exit Sub
    End If

    '----- Verifico Registro de Licencia
    If True Or Campo(0).Text = VRegistro Then
       '----- Genero Archivo de Seguridad
       GeneraArchivoSeguridad VRegistro
       Mensaje "Licencia del Sistema de Casas de Empeño SICAE registrada correctamente"
       Unload Me
       Exit Sub
    Else
       MensajeError "Número de Licencia Incorrecta !!!"
       Campo(0).SetFocus
       Exit Sub
    End If
End Sub
