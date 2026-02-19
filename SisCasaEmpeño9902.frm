VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form MBConfiguracionInicial 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Configuración Inicial del Sistema de Casas de Empeño"
   ClientHeight    =   5685
   ClientLeft      =   150
   ClientTop       =   435
   ClientWidth     =   9870
   Icon            =   "SisCasaEmpeño9902.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5685
   ScaleWidth      =   9870
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   11
      Left            =   2220
      TabIndex        =   10
      Top             =   2760
      Width           =   7050
   End
   Begin VB.CommandButton Boton 
      Height          =   315
      Index           =   11
      Left            =   9420
      Picture         =   "SisCasaEmpeño9902.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   11
      TabStop         =   0   'False
      ToolTipText     =   "Selección de Ruta de Acceso"
      Top             =   2760
      Width           =   315
   End
   Begin VB.TextBox Campo 
      Height          =   315
      IMEMode         =   3  'DISABLE
      Index           =   9
      Left            =   2220
      TabIndex        =   19
      Top             =   4920
      Width           =   3090
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   8
      Left            =   2220
      TabIndex        =   18
      Top             =   4560
      Width           =   7065
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   10
      Left            =   2220
      TabIndex        =   20
      Top             =   5280
      Width           =   3090
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   7
      Left            =   2220
      TabIndex        =   17
      Top             =   4200
      Width           =   7050
   End
   Begin VB.ComboBox Plataforma 
      Height          =   315
      Left            =   2220
      TabIndex        =   16
      Top             =   3840
      Width           =   3135
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   6
      Left            =   4620
      TabIndex        =   15
      Top             =   3480
      Width           =   705
   End
   Begin VB.ComboBox Ticket 
      Height          =   315
      Left            =   2220
      TabIndex        =   14
      Top             =   3480
      Width           =   975
   End
   Begin VB.CommandButton Boton 
      Height          =   315
      Index           =   5
      Left            =   9420
      Picture         =   "SisCasaEmpeño9902.frx":0614
      Style           =   1  'Graphical
      TabIndex        =   13
      TabStop         =   0   'False
      ToolTipText     =   "Selección de Archivo"
      Top             =   3120
      Width           =   315
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   5
      Left            =   2220
      TabIndex        =   12
      Top             =   3120
      Width           =   7050
   End
   Begin VB.CommandButton Boton 
      Height          =   315
      Index           =   4
      Left            =   9420
      Picture         =   "SisCasaEmpeño9902.frx":091E
      Style           =   1  'Graphical
      TabIndex        =   9
      TabStop         =   0   'False
      ToolTipText     =   "Selección de Ruta de Acceso"
      Top             =   2400
      Width           =   315
   End
   Begin VB.CommandButton Boton 
      Height          =   315
      Index           =   3
      Left            =   9420
      Picture         =   "SisCasaEmpeño9902.frx":0C28
      Style           =   1  'Graphical
      TabIndex        =   7
      TabStop         =   0   'False
      ToolTipText     =   "Selección de Ruta de Acceso"
      Top             =   2040
      Width           =   315
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   4
      Left            =   2220
      TabIndex        =   8
      Top             =   2400
      Width           =   7050
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   2
      Left            =   2220
      TabIndex        =   4
      Top             =   1680
      Width           =   7050
   End
   Begin VB.CommandButton Boton 
      Height          =   315
      Index           =   2
      Left            =   9420
      Picture         =   "SisCasaEmpeño9902.frx":0F32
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
      Width           =   7050
   End
   Begin VB.CommandButton Boton 
      Height          =   315
      Index           =   1
      Left            =   9420
      Picture         =   "SisCasaEmpeño9902.frx":123C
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
      Left            =   9420
      Picture         =   "SisCasaEmpeño9902.frx":1546
      Style           =   1  'Graphical
      TabIndex        =   1
      TabStop         =   0   'False
      ToolTipText     =   "Selección de Ruta de Acceso"
      Top             =   960
      Width           =   315
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   960
      Top             =   6660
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
      Width           =   7050
   End
   Begin VB.TextBox Campo 
      Height          =   315
      Index           =   0
      Left            =   2220
      TabIndex        =   0
      Top             =   960
      Width           =   7050
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   23
      Top             =   0
      Width           =   9870
      _ExtentX        =   17410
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
      Left            =   180
      Top             =   6660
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
            Picture         =   "SisCasaEmpeño9902.frx":1850
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9902.frx":212A
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9902.frx":2444
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9902.frx":275E
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9902.frx":2A78
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9902.frx":2D92
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9902.frx":30AC
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9902.frx":33C6
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9902.frx":36E0
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9902.frx":39FA
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9902.frx":3D14
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9902.frx":402E
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9902.frx":4480
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Label Label3 
      Caption         =   "Ruta de FOTOGRAFIAS:"
      Height          =   225
      Left            =   120
      TabIndex        =   35
      Top             =   2820
      Width           =   3045
   End
   Begin VB.Label LUsuario 
      Caption         =   "Nombre del USUARIO:"
      Height          =   225
      Left            =   120
      TabIndex        =   34
      Top             =   4980
      Width           =   3345
   End
   Begin VB.Label LPassword 
      Caption         =   "Password de SQL:"
      Height          =   195
      Left            =   120
      TabIndex        =   33
      Top             =   5340
      Width           =   2595
   End
   Begin VB.Label Label8 
      Caption         =   "Nombre BASE DE DATOS:"
      Height          =   225
      Left            =   120
      TabIndex        =   32
      Top             =   4260
      Width           =   3345
   End
   Begin VB.Label LServidor 
      Caption         =   "Nombre del SERVIDOR:"
      Height          =   195
      Left            =   120
      TabIndex        =   31
      Top             =   4620
      Width           =   2655
   End
   Begin VB.Label Label1 
      Caption         =   "Plataforma de Datos:"
      Height          =   195
      Left            =   120
      TabIndex        =   30
      Top             =   3900
      Width           =   2535
   End
   Begin VB.Label Label18 
      Caption         =   "Número de Caja:"
      Height          =   195
      Left            =   3360
      TabIndex        =   29
      Top             =   3540
      Width           =   1815
   End
   Begin VB.Label Label17 
      Caption         =   "Con Ticket:"
      Height          =   195
      Left            =   120
      TabIndex        =   28
      Top             =   3540
      Width           =   2475
   End
   Begin VB.Label Label9 
      Caption         =   "Ruta de BASE DE DATOS:"
      Height          =   195
      Left            =   120
      TabIndex        =   27
      Top             =   1380
      Width           =   2355
   End
   Begin VB.Label Label7 
      Caption         =   "Archivo de Calcualdora:"
      Height          =   225
      Left            =   120
      TabIndex        =   26
      Top             =   3180
      Width           =   3045
   End
   Begin VB.Label Label5 
      Caption         =   "Ruta de EXPORTADOS:"
      Height          =   225
      Left            =   120
      TabIndex        =   25
      Top             =   2460
      Width           =   3045
   End
   Begin VB.Label Label4 
      Caption         =   "Ruta de BUFFER:"
      Height          =   225
      Left            =   120
      TabIndex        =   24
      Top             =   2100
      Width           =   3045
   End
   Begin VB.Label Label11 
      Caption         =   "Ruta de REPORTES:"
      Height          =   195
      Left            =   120
      TabIndex        =   22
      Top             =   1740
      Width           =   3045
   End
   Begin VB.Label Label2 
      Caption         =   "Ruta de EJECUTABLES:"
      Height          =   240
      Left            =   120
      TabIndex        =   21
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
Attribute VB_Name = "MBConfiguracionInicial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBConfiguracionInicial
'   ARCHIVO     : SisCasaEmpeño9902.frm
'   FUNCION     : OPCIONES: BOLETAS: CONFIGURACION INICIAL DEL SISTEMA
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Boton_Click(Index As Integer)
    On Error GoTo ErrorDisco
    If Index = 0 Or Index = 1 Or Index = 2 Or Index = 3 Or Index = 4 Or Index = 11 Then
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
    End If
    If Index = 5 Then
       '----- Archivo para la Calcualdora
       CommonDialog1.Filter = "Archivos Ejecutables (*.EXE)|*.EXE|Todos (*.*)*.*"
       CommonDialog1.FilterIndex = 0
       CommonDialog1.FileName = ""
       CommonDialog1.ShowOpen
       If Vacio(CommonDialog1.FileName) = "S" Then
          Campo(Index).SetFocus
          Exit Sub
       End If
       Campo(Index).Text = Format(CommonDialog1.FileName, ">")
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
    If KeyCode = KEY_F4 And (Index = 0 Or Index = 1 Or Index = 2 Or Index = 3 Or Index = 4 Or Index = 5 Or Index = 11) Then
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
    If Index = 4 Then KeyAscii = SetKey(KeyAscii, "10")
    If Index = 5 Then KeyAscii = SetKey(KeyAscii, "10")
    If Index = 6 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 7 Then KeyAscii = SetKey(KeyAscii, "10")
    If Index = 8 Then KeyAscii = SetKey(KeyAscii, "10")
    If Index = 9 Then KeyAscii = SetKey(KeyAscii, "0")
    If Index = 10 Then KeyAscii = SetKey(KeyAscii, "0")
    If Index = 11 Then KeyAscii = SetKey(KeyAscii, "10")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Form_Load()
    '----- Defino Ticket
    Ticket.AddItem "SI"
    Ticket.AddItem "NO"
    Ticket.ListIndex = 0
    '----- Cargo Plataforma
    Plataforma.AddItem "ACCESS"
    Plataforma.AddItem "SQL SERVER"
    Plataforma.ListIndex = 0
    '----- Defino Longitudes de Campos
    Campo(0).MaxLength = 180
    Campo(1).MaxLength = 180
    Campo(2).MaxLength = 180
    Campo(3).MaxLength = 180
    Campo(4).MaxLength = 180
    Campo(5).MaxLength = 180
    Campo(6).MaxLength = 3
    Campo(7).MaxLength = 180
    Campo(8).MaxLength = 180
    Campo(9).MaxLength = 60
    Campo(10).MaxLength = 60
    Campo(11).MaxLength = 180
    '----- Defino Valores por Default
    If SwESCAPE = True Then
       Campo(0).Text = "C:\SISTEMA DE CASA DE EMPEÑO\"
       Campo(1).Text = "C:\SISTEMA DE CASA DE EMPEÑO\BASE DE DATOS\"
       Campo(2).Text = "C:\SISTEMA DE CASA DE EMPEÑO\REPORTES\"
       Campo(3).Text = "C:\SISTEMA DE CASA DE EMPEÑO\"
       Campo(4).Text = "C:\SISTEMA DE CASA DE EMPEÑO\DATOS EXPORTADOS\"
       Campo(11).Text = "C:\SISTEMA DE CASA DE EMPEÑO\FOTOGRAFIAS CLIENTES\"
       Campo(5).Text = "C:\WINDOWS\SYSTEM32\CALC.EXE"
       Campo(6).Text = "1"
       Campo(7).Text = "BASEDATOSCASAEMPENO"
       Campo(8).Text = "SERVER\SQLSERVER"
       Campo(9).Text = "sa"
       Campo(10).Text = "admin"
    End If
    '----- Despliego Plataforma
    If Plataforma.Text = "ACCESS" Then
       LServidor.Visible = False
       LUsuario.Visible = False
       LPassword.Visible = False
       Campo(8).Visible = False
       Campo(8).Enabled = False
       Campo(9).Visible = False
       Campo(9).Enabled = False
       Campo(10).Visible = False
       Campo(10).Enabled = False
    Else
       LServidor.Visible = True
       LUsuario.Visible = True
       LPassword.Visible = True
       Campo(8).Visible = True
       Campo(8).Enabled = True
       Campo(9).Visible = True
       Campo(9).Enabled = True
       Campo(10).Visible = True
       Campo(10).Enabled = True
    End If
End Sub
Private Sub Mnu_Opciones_Confirmar_Click()
    On Error GoTo ErrorConfig
    '----- Verifico Ruta de Ejecutables
    If Vacio(Campo(0).Text) = "S" Then
       MensajeError "NO se ha dado la Ruta de los Ejecutables"
       Campo(0).SetFocus
       Exit Sub
    End If
    If ValidoRuta(Campo(0).Text) = "N" Then
       MensajeError "Ruta de Acceso a los Ejecutables Inválida"
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Verifico Ruta de Base de Datos
    If Vacio(Campo(1).Text) = "S" Then
       MensajeError "NO se ha dado la Ruta de la Base de Datos"
       Campo(1).SetFocus
       Exit Sub
    End If
    If ValidoRuta(Campo(1).Text) = "N" Then
       MensajeError "Ruta de Acceso a la Base de Datos Inválida"
       Campo(1).SetFocus
       Exit Sub
    End If
    '----- Verifico Ruta de Reportes
    If Vacio(Campo(2).Text) = "S" Then
       MensajeError "NO se ha dado la Ruta de los Reportes"
       Campo(2).SetFocus
       Exit Sub
    End If
    If ValidoRuta(Campo(2).Text) = "N" Then
       MensajeError "Ruta de Acceso a los Reportes Inválida"
       Campo(2).SetFocus
       Exit Sub
    End If
    '----- Verifico Ruta de Buffer
    If Vacio(Campo(3).Text) = "S" Then
       MensajeError "NO se ha dado la Ruta del Buffer"
       Campo(3).SetFocus
       Exit Sub
    End If
    If ValidoRuta(Campo(3).Text) = "N" Then
       MensajeError "Ruta de Acceso al Buffer Inválida"
       Campo(3).SetFocus
       Exit Sub
    End If
    '----- Verifico Ruta de Datos Exportados
    If Vacio(Campo(4).Text) = "S" Then
       MensajeError "NO se ha dado la Ruta de los Datos Exportados"
       Campo(4).SetFocus
       Exit Sub
    End If
    If ValidoRuta(Campo(4).Text) = "N" Then
       MensajeError "Ruta de Acceso de los Datos Exportados Inválida"
       Campo(4).SetFocus
       Exit Sub
    End If
    '----- Verifico Ruta de Fotografías
    If Vacio(Campo(11).Text) = "S" Then
       MensajeError "NO se ha dado la Ruta de las Fotografías"
       Campo(11).SetFocus
       Exit Sub
    End If
    If ValidoRuta(Campo(11).Text) = "N" Then
       MensajeError "Ruta de Acceso de las Fotografías Inválida"
       Campo(11).SetFocus
       Exit Sub
    End If
    '----- Verifico que la Calculadora este activa o no
    If Dir(Campo(5).Text) = "" Or Vacio(Campo(5).Text) = "S" Then
       If Siono("La Calculadora NO estará Activa" & "Desea Continuar ?") = False Then
          Campo(5).SetFocus
          Exit Sub
       Else
          Campo(5).Text = "NO ACTIVA"
       End If
    End If
    '----- Valido Caja
    If Val(Campo(6).Text) = 0 Then
       MensajeError "El Número de Caja debe ser MAYOR de CERO"
       Campo(6).SetFocus
       Exit Sub
    End If
    '----- Valido Plataforma ACCESS
    If Plataforma.Text = "ACCESS" Then
       '***************************************
       '*                                     *
       '*     PLATAFORMA DE DATOS: ACCESS     *
       '*                                     *
       '***************************************
       '----- Verifico Nombre de la BASE DE DATOS
       If Vacio(Campo(7).Text) = "S" Then
          MensajeError "Debe de existir el Nombre de la BASE DE DATOS del Sistema de Casas de Empeño SICAE"
          Campo(7).SetFocus
          Exit Sub
       End If
       If Dir(Campo(1).Text + Campo(7).Text + ".MDB") = "" Then
          MensajeError "Ruta de Acceso a la BASE DE DATOS del" + Salto + "Sistema de Casas de Empeño SICAE Inválida" + Salto + Salto + Campo(1).Text + Campo(7).Text + ".MDB"
          Campo(7).SetFocus
          Exit Sub
       End If
    Else
       '*******************************************
       '*                                         *
       '*     PLATAFORMA DE DATOS: SQL SERVER     *
       '*                                         *
       '*******************************************
       '----- Verifico Nombre de la BASE DE DATOS
       If Vacio(Campo(7).Text) = "S" Then
          MensajeError "Debe de existir el Nombre de la BASE DE DATOS del Sistema de Casas de Empeño SICAE"
          Campo(7).SetFocus
          Exit Sub
       End If
       '----- Verifico Nombre del SERVIDOR
       If Vacio(Campo(8).Text) = "S" Then
          MensajeError "Debe de existir el Nombre del SERVIDOR del Sistema de Casas de Empeño SICAE"
          Campo(8).SetFocus
          Exit Sub
       End If
       '----- Verifico Nombre del USUARIO de la Base de Datos
       If Vacio(Campo(9).Text) = "S" Then
          MensajeError "Debe de existir el Nombre del USUARIO del SQL Server del Sistema de Casas de Empeño SICAE"
          Campo(9).SetFocus
          Exit Sub
       End If
       '----- Verifico PASSWORD de la Base de Datos
       If Vacio(Campo(10).Text) = "S" Then
          MensajeError "Debe de existir el PASSWORD del SQL Server del Sistema de Casas de Empeño SICAE"
          Campo(10).SetFocus
          Exit Sub
       End If
    End If
    '----- Grabo Archivo de Configuración
    Open "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE.TXT" For Output As #5
    Write #5, Campo(0).Text
    Write #5, Campo(1).Text
    Write #5, Campo(2).Text
    Write #5, Campo(3).Text
    Write #5, Campo(4).Text
    Write #5, Campo(5).Text
    Write #5, Ticket.Text
    Write #5, Campo(6).Text
    Write #5, Campo(11).Text
    Write #5, Plataforma.Text
    Write #5, Campo(7).Text
    Write #5, IIf(Plataforma.Text = "ACCESS", " ", Campo(8).Text)
    Write #5, IIf(Plataforma.Text = "ACCESS", " ", Campo(9).Text)
    Write #5, IIf(Plataforma.Text = "ACCESS", " ", Campo(10).Text)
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
Private Sub Plataforma_Click()
    '----- Despliego Plataforma
    If Plataforma.Text = "ACCESS" Then
       LServidor.Visible = False
       LUsuario.Visible = False
       LPassword.Visible = False
       Campo(8).Visible = False
       Campo(8).Enabled = False
       Campo(9).Visible = False
       Campo(9).Enabled = False
       Campo(10).Visible = False
       Campo(10).Enabled = False
    Else
       LServidor.Visible = True
       LUsuario.Visible = True
       LPassword.Visible = True
       Campo(8).Visible = True
       Campo(8).Enabled = True
       Campo(9).Visible = True
       Campo(9).Enabled = True
       Campo(10).Visible = True
       Campo(10).Enabled = True
    End If
End Sub
Private Sub Plataforma_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Plataforma_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Ticket_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Ticket_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1 '----- Confirmar
                Mnu_Opciones_Confirmar_Click
           Case Is = 2 '----- Salir
                Mnu_Opciones_Salir_Click
    End Select
End Sub
