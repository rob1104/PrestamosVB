VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasReimpresionDolares 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Reimpresión de Tickets: Flujo de Dólares"
   ClientHeight    =   4260
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8880
   Icon            =   "SisCasaEmpeño0208010705.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4260
   ScaleWidth      =   8880
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FBoleta 
      Height          =   2535
      Left            =   60
      TabIndex        =   6
      Top             =   1680
      Width           =   8775
      Begin VB.Label LUsuarioOrigen 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   5400
         TabIndex        =   15
         Top             =   240
         Width           =   3255
      End
      Begin VB.Label LUsuarioDestino 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   5400
         TabIndex        =   14
         Top             =   600
         Width           =   3255
      End
      Begin VB.Label LFecha 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1260
         TabIndex        =   12
         Top             =   960
         Width           =   1815
      End
      Begin VB.Label LMotivo 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1260
         TabIndex        =   11
         Top             =   1320
         Width           =   7395
      End
      Begin VB.Label LObservacion 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1260
         TabIndex        =   10
         Top             =   1680
         Width           =   7395
      End
      Begin VB.Label LImporte 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1260
         TabIndex        =   9
         Top             =   2040
         Width           =   1815
      End
      Begin VB.Label LSucursalOrigen 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1260
         TabIndex        =   8
         Top             =   240
         Width           =   3255
      End
      Begin VB.Label LSucursalDestino 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1260
         TabIndex        =   7
         Top             =   600
         Width           =   3255
      End
      Begin VB.Label Label9 
         Caption         =   "Origen:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   16
         Top             =   300
         Width           =   1575
      End
      Begin VB.Label Label13 
         Caption         =   "Destino:"
         Height          =   195
         Left            =   120
         TabIndex        =   17
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   13
         Top             =   1020
         Width           =   1755
      End
      Begin VB.Label Label9 
         Caption         =   "Motivo:"
         Height          =   195
         Index           =   4
         Left            =   120
         TabIndex        =   18
         Top             =   1380
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Observación:"
         Height          =   195
         Index           =   7
         Left            =   120
         TabIndex        =   20
         Top             =   1740
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Importe:"
         Height          =   195
         Index           =   8
         Left            =   120
         TabIndex        =   19
         Top             =   2100
         Width           =   1875
      End
      Begin VB.Label Label3 
         Caption         =   "Usuario:"
         Height          =   195
         Left            =   4680
         TabIndex        =   21
         Top             =   300
         Width           =   855
      End
      Begin VB.Label Label4 
         Caption         =   "Usuario:"
         Height          =   195
         Left            =   4680
         TabIndex        =   22
         Top             =   660
         Width           =   855
      End
   End
   Begin VB.Frame FFolio 
      Height          =   795
      Left            =   60
      TabIndex        =   2
      Top             =   900
      Width           =   8775
      Begin VB.ComboBox TipoMovimiento 
         Height          =   315
         Left            =   1740
         TabIndex        =   0
         Top             =   300
         Width           =   1875
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   0
         Left            =   5160
         TabIndex        =   1
         Top             =   300
         Width           =   1335
      End
      Begin VB.Label Label5 
         Caption         =   "Tipo de Movimiento:"
         Height          =   195
         Left            =   180
         TabIndex        =   5
         Top             =   360
         Width           =   2055
      End
      Begin VB.Label TFolio 
         Caption         =   "Folio Aportación:"
         Height          =   195
         Left            =   3840
         TabIndex        =   3
         Top             =   360
         Width           =   1695
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   8880
      _ExtentX        =   15663
      _ExtentY        =   1588
      ButtonWidth     =   3281
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "        F6 Confirmar        "
            Object.ToolTipText     =   "Reimpresión de Tickets de Flujo de Dólares"
            ImageIndex      =   22
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   20
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   21
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   240
      Top             =   4500
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   22
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010705.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010705.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010705.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010705.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010705.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010705.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010705.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010705.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010705.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010705.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010705.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010705.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010705.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010705.frx":425C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010705.frx":4576
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010705.frx":4890
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010705.frx":4BAA
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010705.frx":4EC4
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010705.frx":51DE
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010705.frx":54F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010705.frx":5DD2
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010705.frx":60EC
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu Mnu_Principal 
      Caption         =   "&Opciones"
      Begin VB.Menu Opciones 
         Caption         =   "Confirmar"
         Index           =   1
         Shortcut        =   {F6}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Limpiar Datos"
         Index           =   2
         Shortcut        =   {F7}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Salir"
         Index           =   3
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MBUtileriasReimpresionDolares"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasReimpresionDolares
'   ARCHIVO     : SisCasaEmpeño0208010705.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: REIMPRESION DE TICKETS: APOR Y RET DOLARES
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 06-MAY-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim B100 As Long
Dim B50 As Long
Dim B20 As Long
Dim B10 As Long
Dim B5 As Long
Dim B1 As Long
Dim VBillete As Double
Dim VTotal As Double
Dim VCajaCorporativo As Integer
Dim VCaja As Integer
Dim VUsuario As String
Private Sub Campo_GotFocus(Index As Integer)
    Campo(Index).BackColor = YELLOW
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
    ValorFirst = Campo(Index).Text
End Sub
Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       Campo(Index).Text = ValorFirst
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       If Index = 0 Then
          KeyAscii = 0
          '----- Valido que exista el Folio de Aportación o Retiro
          Set D1 = New ADODB.Recordset
          If TipoMovimiento.Text = "APORTACION" Then
             Sql = "SELECT * FROM SICAEAportacionesDolares WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                "FolioAportacion = " & Val(Campo(0).Text) & " AND " & _
                                                                "Estatus = 'A'"
          Else
             Sql = "SELECT * FROM SICAERetirosDolares WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                           "FolioRetiro = " & Val(Campo(0).Text) & " AND " & _
                                                           "Estatus = 'A'"
          End If
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = True Then
             If TipoMovimiento.Text = "APORTACION" Then
                MensajeError "El Número de Folio de Aportación NO Existe"
             Else
                MensajeError "El Número de Folio de Retiro NO Existe"
             End If
             Limpiar
             TipoMovimiento.SetFocus
             Exit Sub
          Else
             '----- Despliego valores del Folio de Aportación o Retiro
             LUsuarioOrigen.Caption = IIf(IsNull(D1!NoUsuarioOrigen), "", DameUsuario(D1!NoUsuarioOrigen))
             LUsuarioDestino.Caption = IIf(IsNull(D1!NoUsuarioDestino), "", DameUsuario(D1!NoUsuarioDestino))
             LSucursalOrigen.Caption = IIf(IsNull(D1!NoSucursalOrigen), "", DameSucursal(D1!NoSucursalOrigen))
             LSucursalDestino.Caption = IIf(IsNull(D1!NoSucursalDestino), "", DameSucursal(D1!NoSucursalDestino))
             If TipoMovimiento.Text = "APORTACION" Then
                LFecha.Caption = IIf(IsNull(D1!FechaAportacion), "", Format(Mid(D1!FechaAportacion, 7, 2) + "/" + Mid(D1!FechaAportacion, 5, 2) + "/" + Mid(D1!FechaAportacion, 1, 4), "dd-mmm-yyyy"))
             Else
                LFecha.Caption = IIf(IsNull(D1!FechaRetiro), "", Format(Mid(D1!FechaRetiro, 7, 2) + "/" + Mid(D1!FechaRetiro, 5, 2) + "/" + Mid(D1!FechaRetiro, 1, 4), "dd-mmm-yyyy"))
             End If
             LMotivo.Caption = IIf(IsNull(D1!Motivo), "", DameMotivoAportacionRetiro(D1!Motivo, Trim(TipoMovimiento.Text), "DLS"))
             LObservacion.Caption = IIf(IsNull(D1!Observacion), "", D1!Observacion)
             LImporte.Caption = IIf(IsNull(D1!Importe), "$0.00", Format(D1!Importe, "$##,###,##0.00"))
             B100 = IIf(IsNull(D1!B100), 0, D1!B100)
             B50 = IIf(IsNull(D1!B50), 0, D1!B50)
             B20 = IIf(IsNull(D1!B20), 0, D1!B20)
             B10 = IIf(IsNull(D1!B10), 0, D1!B10)
             B5 = IIf(IsNull(D1!B5), 0, D1!B5)
             B1 = IIf(IsNull(D1!B1), 0, D1!B1)
             VCajaCorporativo = IIf(IsNull(D1!CajaCorporativo), 0, D1!CajaCorporativo)
             VCaja = IIf(IsNull(D1!Caja), 0, D1!Caja)
             VUsuario = IIf(IsNull(D1!NoUsuario), "", DameUsuario(D1!NoUsuario))
             '----- Calculo Total de Billetes
             VBillete = B100 + B50 + B20 + B10 + B5 + B1
             '----- Establezco Controles
             TipoMovimiento.Enabled = False
             Campo(0).Enabled = False
             Campo(0).BackColor = WHITE
             Exit Sub
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Form_Load()
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 8
    '----- Cargo Tipos de Movimientos
    TipoMovimiento.AddItem "APORTACION"
    TipoMovimiento.AddItem "RETIRO"
    TipoMovimiento.ListIndex = 0
    '----- Inicializo Valores
    Limpiar
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Valido si el Sistema esta configurado para Tickets
                If ConTICKET = "NO" Then
                   Mensaje "El Sistema de Casas de Empeño SICAE no está" & Salto & _
                           "configurado para imprimir Tickets" & Salto & Salto & _
                           "Intente más Tarde"
                   Limpiar
                   TipoMovimiento.SetFocus
                   Exit Sub
                End If
                '----- Verifico si se tecleo el Folio de la Aportación o Retiro
                If Val(Campo(0).Text) = 0 Then
                   MensajeError "Favor de Teclear el Número de Folio"
                   Limpiar
                   TipoMovimiento.SetFocus
                   Exit Sub
                End If
                '----- Verifico Usuario Origen
                If Vacio(LUsuarioOrigen.Caption) = "S" Then
                   MensajeError "Usuario Origen Inválido"
                   Limpiar
                   TipoMovimiento.SetFocus
                   Exit Sub
                End If
                '----- Verifico Usuario Destino
                If Vacio(LUsuarioDestino.Caption) = "S" Then
                   MensajeError "Usuario Destino Inválido"
                   Limpiar
                   TipoMovimiento.SetFocus
                   Exit Sub
                End If
                '----- Verifico Sucursal Origen
                If Vacio(LSucursalOrigen.Caption) = "S" Then
                   MensajeError "Sucursal Origen Inválido"
                   Limpiar
                   TipoMovimiento.SetFocus
                   Exit Sub
                End If
                '----- Verifico Sucursal Destino
                If Vacio(LSucursalDestino.Caption) = "S" Then
                   MensajeError "Sucursal Destino Inválido"
                   Limpiar
                   TipoMovimiento.SetFocus
                   Exit Sub
                End If
                '----- Confirmar la ReImpresión del Ticket de la Aportación o Retiro de Dólares
                If Siono("Desea Reimprimir el Ticket ?") = True Then
                   Screen.MousePointer = 11
                   '----- ReImpresión del Ticket de Aportación o Retiro de Dólares
                   ImprimeTicketAportacionRetiro Val(Campo(0).Text)
                   '----- Despliego Mensaje de Final
                   If TipoMovimiento.Text = "APORTACION" Then
                      Mensaje "ReImpresión del Ticket de Aportación de Dólares realizado con Exito"
                   Else
                      Mensaje "ReImpresión del Ticket de Retiro de Dólares realizado con Exito"
                   End If
                   Screen.MousePointer = 0
                End If
                '----- Limpio Campos
                Limpiar
                TipoMovimiento.SetFocus
                
           Case Is = 2
                '----- Limpiar Datos
                Limpiar
                TipoMovimiento.SetFocus
                Exit Sub
                
           Case Is = 3
                Unload Me
                Exit Sub
    End Select
End Sub
Private Sub TipoMovimiento_Click()
    If TipoMovimiento.Text = "APORTACION" Then
       TFolio.Caption = "Folio Aportación: "
    Else
       TFolio.Caption = "Folio Retiro: "
    End If
End Sub
Private Sub TipoMovimiento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub TipoMovimiento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- ReImpresión de Ticket de Aportaciones y Retiros de Dólares
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3 '----- Salir
                Opciones_Click 3
    End Select
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    LUsuarioOrigen.Caption = ""
    LUsuarioDestino.Caption = ""
    LSucursalOrigen.Caption = ""
    LSucursalDestino.Caption = ""
    LFecha.Caption = ""
    LMotivo.Caption = ""
    LObservacion.Caption = ""
    LImporte.Caption = ""
    Campo(0).Text = ""
    TipoMovimiento.Enabled = True
    TipoMovimiento.ListIndex = 0
    TFolio.Caption = "Folio Aportación: "
    Campo(0).Enabled = True
End Sub
Private Sub ImprimeTicketAportacionRetiro(F As Long)
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
    '----- Determino Fuentes y Tipos
    Printer.FontName = "Courier New"
    Printer.FontSize = 14
    Printer.FontBold = True
    '----- Imprimo Encabezado del Ticket
    Printer.Print " " + AjustaCentro("====================", 20)
    Printer.Print " " + AjustaCentro(NombreSucursalGLOBAL, 20)
    If Vacio(NombreSucursalAdicionalGLOBAL) = "N" Then
       Printer.Print " " + AjustaCentro(NombreSucursalAdicionalGLOBAL, 20)
    End If
    Printer.Print " " + AjustaCentro("====================", 20)
    If TicketGLOBAL = "LARGO" Then
       Printer.FontBold = False: Printer.FontSize = 10
       Printer.Print DatosTicketGLOBAL
       Printer.FontBold = True
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 14
    Printer.Print " " + AjustaCentro(Trim(TipoMovimiento.Text), 20)
    Printer.Print " " + AjustaCentro("D O L A R E S", 20)
    If VCajaCorporativo = 1 Then
       Printer.Print " " + AjustaCentro("CORPORATIVO", 20)
    Else
       Printer.Print " " + AjustaCentro("I N T E R N A", 20)
    End If
    Printer.Print " " + AjustaCentro("=== C O P I A ===", 20)
    Printer.FontSize = 5: Printer.FontSize = 18
    Printer.Print " " + AjustaCentro("FOLIO " & F, 16)
    Printer.FontSize = 5: Printer.Print " "
    Printer.FontBold = False
    Printer.FontSize = 10
    Printer.Print " ORIGEN : " + LSucursalOrigen.Caption
    Printer.Print "          " + LUsuarioOrigen.Caption
    Printer.Print " DESTINO: " + LSucursalDestino.Caption
    Printer.Print "          " + LUsuarioDestino.Caption
    Printer.Print " MOTIVO : " + LMotivo.Caption
    Printer.Print " IMPORTE: " + LImporte.Caption + " DLLS"
    If Vacio(LObservacion.Caption) = "N" Then
       Printer.Print " OBSERVACION: "
       Printer.Print " " + Mid(LObservacion.Caption, 1, 30)
       If Vacio(Mid(LObservacion.Caption, 31, 30)) = "N" Then
          Printer.Print " " + Mid(LObservacion.Caption, 31, 30)
       End If
    End If
    Printer.Print " "
    Printer.Print "      DENOMINACION BILLETES    "
    Printer.Print " ------- ------- --------------"
    Printer.Print "  B $100 " + AjustaDer(Format(B100, "###,##0"), 7) + " " + AjustaDer(Format(B100 * 100, "$##,###,##0.00"), 14)
    Printer.Print "  B  $50 " + AjustaDer(Format(B50, "###,##0"), 7) + " " + AjustaDer(Format(B50 * 50, "$##,###,##0.00"), 14)
    Printer.Print "  B  $20 " + AjustaDer(Format(B20, "###,##0"), 7) + " " + AjustaDer(Format(B20 * 20, "$##,###,##0.00"), 14)
    Printer.Print "  B  $10 " + AjustaDer(Format(B10, "###,##0"), 7) + " " + AjustaDer(Format(B10 * 10, "$##,###,##0.00"), 14)
    Printer.Print "  B   $5 " + AjustaDer(Format(B5, "###,##0"), 7) + " " + AjustaDer(Format(B5 * 5, "$##,###,##0.00"), 14)
    Printer.Print "  B   $1 " + AjustaDer(Format(B1, "###,##0"), 7) + " " + AjustaDer(Format(B1 * 1, "$##,###,##0.00"), 14)
    Printer.Print " ------- ------- --------------"
    Printer.Print " TOTALES " + AjustaDer(Format(VBillete, "###,##0"), 7) + " " + AjustaDer(LImporte.Caption, 14)
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro("F I R M A", 30)
    Printer.Print " " + AjustaCentro(LUsuarioOrigen.Caption, 30)
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro("F I R M A", 30)
    Printer.Print " " + AjustaCentro(LUsuarioDestino.Caption, 30)
    Printer.Print " "
    Printer.Print " CAJA : " + AjustaIzq(VUsuario, 15) + " " + Format(VCaja, "000")
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub


