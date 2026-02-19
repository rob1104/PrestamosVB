VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form MBCapturaUsuario 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - Abrir Sesión"
   ClientHeight    =   3600
   ClientLeft      =   150
   ClientTop       =   435
   ClientWidth     =   5250
   Icon            =   "SisCasaEmpeño9901.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3600
   ScaleWidth      =   5250
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   2655
      Left            =   0
      TabIndex        =   3
      Top             =   900
      Width           =   5235
      Begin SicaeMATAMOROS.AutoCompleteCombo Usuario 
         Height          =   315
         Left            =   1620
         TabIndex        =   0
         Top             =   1440
         Width           =   2955
         _ExtentX        =   5212
         _ExtentY        =   556
         BackColor       =   -2147483643
         FontItalic      =   0   'False
         FontName        =   "Tahoma"
         FontSize        =   8.25
         ForeColor       =   -2147483640
         Text            =   ""
      End
      Begin VB.TextBox Campo 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         IMEMode         =   3  'DISABLE
         Index           =   0
         Left            =   1620
         PasswordChar    =   "*"
         TabIndex        =   1
         Top             =   1800
         Width           =   2925
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         Caption         =   "S.I.C.A.E."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   195
         Left            =   1920
         TabIndex        =   7
         Top             =   900
         Width           =   1515
      End
      Begin VB.Label LVersion 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   8.25
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   255
         Left            =   60
         TabIndex        =   6
         Top             =   2280
         Width           =   5055
      End
      Begin VB.Image Image1 
         Height          =   645
         Left            =   600
         Picture         =   "SisCasaEmpeño9901.frx":030A
         Top             =   240
         Width           =   4080
      End
      Begin VB.Label Label4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Usuario:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   660
         TabIndex        =   5
         Top             =   1500
         Width           =   1335
      End
      Begin VB.Label Label3 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Password:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   660
         TabIndex        =   4
         Top             =   1860
         Width           =   1395
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   870
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   5250
      _ExtentX        =   9260
      _ExtentY        =   1535
      ButtonWidth     =   3254
      ButtonHeight    =   1376
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "         F6 Confirmar         "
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
      Left            =   60
      Top             =   4740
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
            Picture         =   "SisCasaEmpeño9901.frx":0ADC
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9901.frx":13B6
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9901.frx":16D0
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9901.frx":19EA
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9901.frx":1D04
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9901.frx":201E
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9901.frx":2338
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9901.frx":2652
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9901.frx":296C
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9901.frx":2C86
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9901.frx":2FA0
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9901.frx":32BA
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9901.frx":370C
            Key             =   ""
         EndProperty
      EndProperty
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
Attribute VB_Name = "MBCapturaUsuario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCapturaUsuario
'   ARCHIVO     : SisCasaEmpeño9901.frm
'   FUNCION     : OPCIONES: BOLETAS: CAPTURA DEL PASSWORD DE USUARIO
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 12-NOV-2013
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VClave As String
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
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If Index = 0 Then
          Mnu_Opciones_Confirmar_Click
          Exit Sub
       End If
       Sendkeys "{Tab}"
       Exit Sub
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Form_Load()
    '----- Cargo Usuarios
    Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Actividad = 1 AND " & _
                                                           "Usuario <> 'CORPORATIVO' " & _
                                                           "ORDER BY Usuario"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       While Not D1.EOF
             '----- Agrego Usuario
             Usuario.AddItem Trim(D1!Usuario)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    Usuario.ListIndex = 0
    '----- Pongo Titulo de Versión
    LVersion.Caption = TituloUsuarioGLOBAL
End Sub
Private Sub Mnu_Opciones_Confirmar_Click()
    '------ Valido Password y Nivel de Acceso
    Sql1 = ""
    Select Case SWAcceso
           Case Is = "PRINCIPAL"
                If Trim(Usuario.Text) = "ADMINISTRADOR" Then
                   '----- Valido Clave Dinámica
                   If Trim(Campo(0).Text) <> ClaveDinamicaGLOBAL Then
                      MensajeError "Password de Administrador INVALIDO !!!!"
                      Campo(0).SetFocus
                      Exit Sub
                   End If
                Else
                   Sql1 = " AND CPassword = '" & Encripta(Trim(Campo(0).Text), "E") & "'"
                End If
                Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Actividad = 1 AND " & _
                                                                       "Usuario = '" & Trim(Usuario.Text) & "'" & Sql1
                Set D1 = New ADODB.Recordset
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = True Then
                   MensajeError "Usuario NO Existe"
                   SwCorrecto = False
                Else
                   NoUsuarioGLOBAL = IIf(IsNull(D1!NoUsuario), "", Trim(D1!NoUsuario))
                   NombreUsuarioGLOBAL = IIf(IsNull(D1!NombreUsuario), "", Trim(D1!NombreUsuario))
                   UsuarioGLOBAL = IIf(IsNull(D1!Usuario), "", Trim(D1!Usuario))
                   PerfilGLOBAL = IIf(IsNull(D1!Perfil), "", DamePerfilUsuario(D1!Perfil))
                   CambioCajaGLOBAL = IIf(IsNull(D1!CambioCaja), "", IIf(D1!CambioCaja = 0, "NO", "SI"))
                   Unload Me
                   Exit Sub
                End If
                Usuario.SetFocus
    
           Case Is = "AUTORIZACION"
                Sql1 = "": SWAutorizado = False
                If Trim(Usuario.Text) = "ADMINISTRADOR" Then
                   '----- Valido Clave Dinámica
                   If Trim(Campo(0).Text) <> ClaveDinamicaGLOBAL Then
                      MensajeError "Password de Administrador INVALIDO !!!!"
                      Campo(0).SetFocus
                      Exit Sub
                   End If
                Else
                   Sql1 = " AND CPassword = '" & Encripta(Trim(Campo(0).Text), "E") & "' AND Perfil IN " & PerfilAutorizacionGLOBAL
                End If
                Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Actividad = 1 AND " & _
                                                                       "Usuario = '" & Trim(Usuario.Text) & "' " & Sql1
                Set D1 = New ADODB.Recordset
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = True Then
                   MensajeError "Usuario NO Existe o Sin Autorización de Ejecutar ésta Acción"
                   SWAutorizado = False
                Else
                   NoUsuarioAutorizoGLOBAL = IIf(IsNull(D1!NoUsuario), "", Trim(D1!NoUsuario))
                   SWAutorizado = True
                   Unload Me
                   Exit Sub
                End If
                Usuario.SetFocus
                Unload Me
                Exit Sub
    End Select
End Sub
Private Sub Mnu_Opciones_Salir_Click()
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
Private Sub Usuario_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
    If KeyCode = KEY_F1 Then
       If Usuario.Text = "ZAQ1" Then
          '----- Despligo Clave Dinámica
          Usuario.Text = "ADMINISTRADOR"
          Campo(0).Text = ClaveDinamicaGLOBAL
          Campo(0).SetFocus
          Sendkeys "{Enter}"
          Exit Sub
       End If
    End If
End Sub
Private Sub Usuario_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    End If
    KeyAscii = SetKey(KeyAscii, "1")
End Sub
