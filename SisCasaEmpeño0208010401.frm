VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasFlujoMonedaNacional 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Flujo de Caja: Moneda Nacional"
   ClientHeight    =   4305
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8340
   Icon            =   "SisCasaEmpeño0208010401.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4305
   ScaleWidth      =   8340
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FBoleta 
      Height          =   2535
      Left            =   60
      TabIndex        =   15
      Top             =   1740
      Width           =   8235
      Begin VB.ComboBox Caja 
         Height          =   315
         Left            =   3660
         TabIndex        =   9
         Top             =   2040
         Width           =   4455
      End
      Begin VB.ComboBox Sociedad 
         Height          =   315
         Left            =   1260
         TabIndex        =   6
         Top             =   1320
         Width           =   6855
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   0
         Left            =   1260
         TabIndex        =   7
         Top             =   1680
         Width           =   6855
      End
      Begin VB.ComboBox Motivo 
         Height          =   315
         Left            =   1260
         TabIndex        =   5
         Top             =   960
         Width           =   6855
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   1
         Left            =   1260
         TabIndex        =   8
         Top             =   2040
         Width           =   1635
      End
      Begin SicaeMATAMOROS.AutoCompleteCombo SucursalOrigen 
         Height          =   315
         Left            =   1260
         TabIndex        =   1
         Top             =   240
         Width           =   2715
         _ExtentX        =   4789
         _ExtentY        =   556
         BackColor       =   -2147483643
         FontItalic      =   0   'False
         FontName        =   "Tahoma"
         FontSize        =   8.25
         ForeColor       =   -2147483640
         Text            =   ""
      End
      Begin SicaeMATAMOROS.AutoCompleteCombo SucursalDestino 
         Height          =   315
         Left            =   1260
         TabIndex        =   3
         Top             =   600
         Width           =   2715
         _ExtentX        =   4789
         _ExtentY        =   556
         BackColor       =   -2147483643
         FontItalic      =   0   'False
         FontName        =   "Tahoma"
         FontSize        =   8.25
         ForeColor       =   -2147483640
         Text            =   ""
      End
      Begin SicaeMATAMOROS.AutoCompleteCombo UsuarioOrigen 
         Height          =   315
         Left            =   4920
         TabIndex        =   2
         Top             =   240
         Width           =   3195
         _ExtentX        =   5636
         _ExtentY        =   556
         BackColor       =   -2147483643
         FontItalic      =   0   'False
         FontName        =   "Tahoma"
         FontSize        =   8.25
         ForeColor       =   -2147483640
         Text            =   ""
      End
      Begin SicaeMATAMOROS.AutoCompleteCombo UsuarioDestino 
         Height          =   315
         Left            =   4920
         TabIndex        =   4
         Top             =   600
         Width           =   3195
         _ExtentX        =   5636
         _ExtentY        =   556
         BackColor       =   -2147483643
         FontItalic      =   0   'False
         FontName        =   "Tahoma"
         FontSize        =   8.25
         ForeColor       =   -2147483640
         Text            =   ""
      End
      Begin VB.Label Label7 
         Caption         =   "Caja:"
         Height          =   195
         Left            =   3120
         TabIndex        =   24
         Top             =   2100
         Width           =   1635
      End
      Begin VB.Label Label10 
         Caption         =   "Usuario:"
         Height          =   195
         Left            =   4140
         TabIndex        =   23
         Top             =   660
         Width           =   795
      End
      Begin VB.Label Label9 
         Caption         =   "Usuario:"
         Height          =   195
         Left            =   4140
         TabIndex        =   22
         Top             =   300
         Width           =   795
      End
      Begin VB.Label Label8 
         Caption         =   "Sociedad:"
         Height          =   195
         Left            =   180
         TabIndex        =   21
         Top             =   1380
         Width           =   2115
      End
      Begin VB.Label Label6 
         Caption         =   "Importe:"
         Height          =   195
         Left            =   180
         TabIndex        =   20
         Top             =   2100
         Width           =   1575
      End
      Begin VB.Label Label5 
         Caption         =   "Observación:"
         Height          =   195
         Left            =   180
         TabIndex        =   19
         Top             =   1740
         Width           =   1575
      End
      Begin VB.Label LMotivo 
         Caption         =   "Motivo:"
         Height          =   195
         Left            =   180
         TabIndex        =   18
         Top             =   1020
         Width           =   2115
      End
      Begin VB.Label Label3 
         Caption         =   "Origen:"
         Height          =   195
         Left            =   180
         TabIndex        =   17
         Top             =   300
         Width           =   1755
      End
      Begin VB.Label Label4 
         Caption         =   "Destino:"
         Height          =   195
         Left            =   180
         TabIndex        =   16
         Top             =   660
         Width           =   1575
      End
   End
   Begin VB.Frame FFolio 
      Height          =   855
      Left            =   60
      TabIndex        =   10
      Top             =   900
      Width           =   8235
      Begin VB.ComboBox TipoMovimiento 
         Height          =   315
         Left            =   1500
         TabIndex        =   0
         Top             =   300
         Width           =   1575
      End
      Begin VB.Label LFechaPago 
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
         Left            =   3840
         TabIndex        =   14
         Top             =   300
         Width           =   4215
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha:"
         Height          =   195
         Left            =   3240
         TabIndex        =   12
         Top             =   360
         Width           =   2055
      End
      Begin VB.Label Label1 
         Caption         =   "Tipo Movimiento:"
         Height          =   195
         Left            =   180
         TabIndex        =   11
         Top             =   360
         Width           =   1335
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   13
      Top             =   0
      Width           =   8340
      _ExtentX        =   14711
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
            Object.ToolTipText     =   "Guarda Movimiento de Flujo de Moneda Nacional"
            ImageIndex      =   16
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   17
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   18
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   300
      Top             =   4680
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   18
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010401.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010401.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010401.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010401.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010401.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010401.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010401.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010401.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010401.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010401.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010401.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010401.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010401.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010401.frx":3C9C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010401.frx":4576
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010401.frx":4890
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010401.frx":4CE2
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010401.frx":55BC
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
Attribute VB_Name = "MBUtileriasFlujoMonedaNacional"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasFlujoMonedaNacional
'   ARCHIVO     : SisCasaEmpeño0208010401.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: FLUJO DE CAJA: MONEDA NACIONAL
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 14-SEP-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VTotal As Double
Dim VBillete As Double
Dim FolioSiguiente As Long
Dim VCajaCorporativo As Integer
Dim FechaPROCESO As String
Dim CLetras As String
Private Sub Caja_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Caja_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Campo_GotFocus(Index As Integer)
    If Index = 1 Then
       Campo(1).Text = Format(Campo(1).Text, "############0.00")
    End If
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
       KeyAscii = 0
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "3")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
    If Index = 1 Then
       Campo(1).Text = Format(Campo(1).Text, "$###,###,###0.00")
    End If
End Sub
Private Sub Form_Activate()
    '----- Valido si hay Usuarios Capturados
    If Vacio(UsuarioOrigen.Text) = "S" Then
       Mensaje "NO puede haber Aportaciones o Retiros si no existe al menos un Usuario" & Salto & _
               "dado de alta en el Catálogo de Usuarios"
       Unload Me
       Exit Sub
    End If
    If Vacio(UsuarioDestino.Text) = "S" Then
       Mensaje "NO puede haber Aportaciones o Retiros si no existe al menos un Usuario" & Salto & _
               "dado de alta en el Catálogo de Usuarios"
       Unload Me
       Exit Sub
    End If
    '----- Valido si hay Sucursales Capturadas
    If Vacio(SucursalOrigen.Text) = "S" Then
       Mensaje "NO puede haber Aportaciones o Retiros si no existe al menos una Sucursal" & Salto & _
               "dada de alta en el Catálogo de Sucursales"
       Unload Me
       Exit Sub
    End If
    If Vacio(SucursalDestino.Text) = "S" Then
       Mensaje "NO puede haber Aportaciones o Retiros si no existe al menos una Sucursal" & Salto & _
               "dada de alta en el Catálogo de Sucursales"
       Unload Me
       Exit Sub
    End If
    '----- Valido si hay Sociedades Capturadas
    If Vacio(Sociedad.Text) = "S" Then
       Mensaje "NO puede haber Aportaciones o Retiros si no existe al menos una Sociedad" & Salto & _
               "dada de alta en el Catálogo de Sociedades"
       Unload Me
       Exit Sub
    End If
    '----- Valido si hay Cajas Capturadas
    If Vacio(Caja.Text) = "S" Then
       Mensaje "NO puede haber Aportaciones o Retiros si no existe al menos una Caja" & Salto & _
               "dada de Alta en el Catálogo de Cajas"
       Unload Me
       Exit Sub
    End If
End Sub
Private Sub Form_Load()
    '----- Determino Fecha de Proceso
    FechaPROCESO = FechaSISTEMA
    '----- Determino Fecha de Movimiento
    LFechaPago.Caption = Format(FechaPROCESO, "dddd, mmmm dd yyyy")
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 60
    Campo(1).MaxLength = 15
    '----- Cargo Tipos de Movimiento
    TipoMovimiento.AddItem "APORTACION"
    TipoMovimiento.AddItem "RETIRO"
    TipoMovimiento.ListIndex = 0
    '----- Cargo Motivos
    CargoMotivos
    '----- Cargo Usuarios
    CargoUsuarios
    '----- Cargo Sucursales
    CargoSucursales
    '----- Cargo Sociedades
    CargoSociedades
    '----- Cargo Cajas
    CargoCajas
    '----- Inicializo Valores
    Limpiar
End Sub
Private Sub LFechaPago_DblClick()
    '----- Determino Fecha de Movimiento
    If PrimerCierre() = "NO" Then
       If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "NO" Then
          If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
             '----- Verifico Autorización de Cambio de Fecha
             SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(2,4,11)"
             SWAutorizado = False
             NoUsuarioAutorizoGLOBAL = 0
             MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización de Cambio de Fecha"
             MBCapturaUsuario.Show 1
             DoEvents
             If SWAutorizado = False Then
                Mensaje "Usted NO está autorizado para Cambiar la Fecha"
                Exit Sub
             End If
             '----- Retrocedo 1 día la Fecha de Proceso
             FechaPROCESO = FechaSISTEMACierre
          Else
             FechaPROCESO = FechaSISTEMA
          End If
       Else
          FechaPROCESO = FechaSISTEMA
       End If
    Else
       FechaPROCESO = FechaSISTEMA
    End If
    '----- Despliego Fecha de Proceso
    LFechaPago.Caption = Format(FechaPROCESO, "dddd, mmmm dd yyyy")
End Sub
Private Sub Motivo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Motivo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Valido si ya se hizo la Transacción
                If SucursalOrigen.Enabled = False Then
                   TipoMovimiento.SetFocus
                   Exit Sub
                End If
                '----- Valido Fecha Cerrada
                If ValidaCierre(Format(FechaPROCESO, "yyyymmdd")) = "SI" Then
                   MensajeError "Fecha CERRADA, Movimiento NO Procede"
                   Limpiar
                   TipoMovimiento.SetFocus
                   Exit Sub
                End If
                '----- Valido que Exista un Importe
                If Val(Format(Campo(1).Text, "00000000000000.00")) = 0 Then
                   MensajeError "El Importe es Inválido"
                   Campo(1).SetFocus
                   Exit Sub
                End If
                '----- Valido Importe con más de 1 Punto DECIMAL
                If ValidaPuntos(Campo(1).Text) = "SI" Then
                   MensajeError "El Importe es Inválido porque tiene más de 1 Punto Decimal"
                   Campo(1).BackColor = YELLOW
                   Campo(1).SelStart = 0
                   Campo(1).SelLength = Len(Campo(1).Text)
                   Campo(1).SetFocus
                   Exit Sub
                End If
                '----- Valido Sucursal Origen
                Sql = "SELECT * FROM SICAEDatosSucursales WHERE NombreSucursal = '" & SucursalOrigen.Text & "'"
                Set D1 = New ADODB.Recordset
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = True Then
                   MensajeError "El Nombre de Sucursal Origen NO Existe"
                   SucursalOrigen.SetFocus
                   Exit Sub
                End If
                '----- Valido Sucursal Destino
                Sql = "SELECT * FROM SICAEDatosSucursales WHERE NombreSucursal = '" & SucursalDestino.Text & "'"
                Set D1 = New ADODB.Recordset
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = True Then
                   MensajeError "El Nombre de Sucursal Destino NO Existe"
                   SucursalDestino.SetFocus
                   Exit Sub
                End If
                '----- Valido Usuario Origen
                Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Actividad = 1 AND " & _
                                                                       "Usuario = '" & UsuarioOrigen.Text & "'"
                Set D1 = New ADODB.Recordset
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = True Then
                   MensajeError "El Usuario Origen NO Existe"
                   UsuarioOrigen.SetFocus
                   Exit Sub
                End If
                '----- Valido Usuario Destino
                Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Actividad = 1 AND " & _
                                                                       "Usuario = '" & UsuarioDestino.Text & "'"
                Set D1 = New ADODB.Recordset
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = True Then
                   MensajeError "El Usuario Destino NO Existe"
                   UsuarioDestino.SetFocus
                   Exit Sub
                End If
                '----- Valido Sucursal Origen CORPORATIVO
                If SucursalOrigen.Text = "CORPORATIVO" And UsuarioOrigen.Text <> "CORPORATIVO" Then
                   Mensaje "Si la Sucursal Origen es CORPORATIVO el Usuario Origen tambien debe de serlo"
                   UsuarioOrigen.SetFocus
                   Exit Sub
                End If
                '----- Valido Sucursal Destino CORPORATIVO
                If SucursalDestino.Text = "CORPORATIVO" And UsuarioDestino.Text <> "CORPORATIVO" Then
                   Mensaje "Si la Sucursal Destino es CORPORATIVO el Usuario Destino tambien debe de serlo"
                   UsuarioDestino.SetFocus
                   Exit Sub
                End If
                '----- Valido Transacción INTERNA
                If SucursalDestino.Text = SucursalOrigen.Text Then
                   If SucursalOrigen.Text <> "CORPORATIVO" And SucursalDestino.Text <> "CORPORATIVO" Then
                      If UsuarioDestino.Text = "CORPORATIVO" Or UsuarioOrigen.Text = "CORPORATIVO" Then
                         Mensaje "La Transacción es INTERNA, ninguno de los usuarios puede ser" & Salto & _
                                 "CORPORATIVO"
                         UsuarioDestino.SetFocus
                         Exit Sub
                      End If
                   End If
                End If
                '----- Valido Caja Corporativo
                If SucursalDestino.Text = "CORPORATIVO" Or SucursalOrigen.Text = "CORPORATIVO" Or UsuarioDestino.Text = "CORPORATIVO" Or UsuarioOrigen.Text = "CORPORATIVO" Then
                   VCajaCorporativo = 1
                Else
                   VCajaCorporativo = 0
                End If
                '----- Confirmar Movimiento de Aportación o Retiro de Moneda Nacional
                If Siono("Desea Confirmar el Movimiento ?") = True Then
                   Screen.MousePointer = 11
                   '----- Obtengo Folio Siguiente
                   FolioSiguiente = DameNumeroFolioSiguienteAportacionRetiroMN(NoSucursalGLOBAL, Trim(TipoMovimiento.Text))
                   If TipoMovimiento.Text = "APORTACION" Then
                      '----- Grabo Aportación de Moneda Nacional
                      Sql = "INSERT INTO SICAEAportacionesMonedaNacional(NoSucursal, FolioAportacion, FechaAportacion, NoUsuarioOrigen, NoUsuarioDestino, Motivo, Observacion, Importe, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, NoSucursalOrigen, NoSucursalDestino, Sociedad, CajaCorporativo, Caja) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", '" & Format(FechaPROCESO, "yyyymmdd") & "', " & DameNumeroUsuario(UsuarioOrigen.Text) & ", " & DameNumeroUsuario(UsuarioDestino.Text) & ", " & Val(Left(Motivo.Text, 3)) & ", '" & Campo(0).Text & "', " & Val(Format(Campo(1).Text, "00000000000000.00")) & ", 'A', " & _
                            NoUsuarioGLOBAL & ", 0, '*', ' ', ' ', " & DameNumeroSucursal(SucursalOrigen.Text) & ", " & DameNumeroSucursal(SucursalDestino.Text) & ", " & DameNumeroSociedad(Sociedad.Text) & ", " & VCajaCorporativo & ", " & DameNumeroCaja(Caja.Text) & ")"
                      SCONEXION.Execute (Sql)
                   Else
                      '----- Grabo Retiro de Moneda Nacional
                      Sql = "INSERT INTO SICAERetirosMonedaNacional(NoSucursal, FolioRetiro, FechaRetiro, NoUsuarioOrigen, NoUsuarioDestino, Motivo, Observacion, Importe, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, NoSucursalOrigen, NoSucursalDestino, Sociedad, CajaCorporativo, Caja) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", '" & Format(FechaPROCESO, "yyyymmdd") & "', " & DameNumeroUsuario(UsuarioOrigen.Text) & ", " & DameNumeroUsuario(UsuarioDestino.Text) & ", " & Val(Left(Motivo.Text, 3)) & ", '" & Campo(0).Text & "', " & Val(Format(Campo(1).Text, "00000000000000.00")) & ", 'A', " & _
                            NoUsuarioGLOBAL & ", 0, '*', ' ', ' ', " & DameNumeroSucursal(SucursalOrigen.Text) & ", " & DameNumeroSucursal(SucursalDestino.Text) & ", " & DameNumeroSociedad(Sociedad.Text) & ", " & VCajaCorporativo & ", " & DameNumeroCaja(Caja.Text) & ")"
                      SCONEXION.Execute (Sql)
                   End If
                   '----- Captura Denominación de BILLETE / MONEDA
                   Screen.MousePointer = 0
                   CantidadImportePASO = Val(Format(Campo(1).Text, "00000000000000.00"))
                   CambioPASO = 0
                   MensajePASO = "SI"
                   NoCajaPASO = DameNumeroCaja(Caja.Text)
                   If TipoMovimiento.Text = "APORTACION" Then
                      ProvienePASO = "APORTACIONES DE MONEDA NACIONAL"
                      TipoPASO = "ENTRADA"
                      SignoPASO = "+"
                   Else
                      ProvienePASO = "RETIROS DE MONEDA NACIONAL"
                      TipoPASO = "SALIDA"
                      SignoPASO = "-"
                   End If
                   FolioMovimientoPASO = FolioSiguiente
                   PagoPASO = 0
                   MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & DameNumeroCaja(Caja.Text)
                   MBCapturaDenominacion.LImporte.Caption = Format(Campo(1).Text, "$###,###,##0.00")
                   MBCapturaDenominacion.Show 1
                   DoEvents
                   '----- Imprimo Ticket de Aportación o Retiro
                   If ConTICKET = "SI" Then
                      ImprimeTicketAportacionRetiro FolioSiguiente
                   End If
                End If
           
           Case Is = 2
                '----- Limpiar Datos
                Limpiar
                TipoMovimiento.SetFocus
                Exit Sub
                
           Case Is = 3
                Unload Me
                Exit Sub
    End Select
    '----- Limpio Campos
    Limpiar
    TipoMovimiento.SetFocus
End Sub
Private Sub Sociedad_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Sociedad_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub SucursalDestino_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub SucursalDestino_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       '----- Valido Sucursal Destino
       Sql = "SELECT * FROM SICAEDatosSucursales WHERE NombreSucursal = '" & SucursalDestino.Text & "'"
       Set D1 = New ADODB.Recordset
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = True Then
          MensajeError "El Nombre de Sucursal Destino NO Existe"
          SucursalDestino.SetFocus
          Exit Sub
       End If
       Sendkeys "{Tab}"
    End If
    KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub SucursalOrigen_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub SucursalOrigen_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       '----- Valido Sucursal Origen
       Sql = "SELECT * FROM SICAEDatosSucursales WHERE NombreSucursal = '" & SucursalOrigen.Text & "'"
       Set D1 = New ADODB.Recordset
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = True Then
          MensajeError "El Nombre de Sucursal Origen NO Existe"
          SucursalOrigen.SetFocus
          Exit Sub
       End If
       Sendkeys "{Tab}"
    End If
    KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub TipoMovimiento_Click()
    CargoMotivos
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
       TipoMovimiento.Enabled = False
       UsuarioOrigen.Enabled = True
       UsuarioDestino.Enabled = True
       SucursalOrigen.Enabled = True
       SucursalDestino.Enabled = True
       Sociedad.Enabled = True
       Motivo.Enabled = True
       Caja.Enabled = True
       For I = 0 To 1: Campo(I).Enabled = True: Next I
       SucursalOrigen.SetFocus
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Guardar Movimiento de Aportación o Retiro
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3  '----- Salir
                Opciones_Click 3
    End Select
End Sub
Private Sub UsuarioDestino_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub UsuarioDestino_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       '----- Valido Usuario Destino
       Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Actividad = 1 AND " & _
                                                              "Usuario = '" & UsuarioDestino.Text & "'"
       Set D1 = New ADODB.Recordset
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = True Then
          MensajeError "El Usuario Destino NO Existe"
          UsuarioDestino.SetFocus
          Exit Sub
       End If
       Sendkeys "{Tab}"
    End If
    KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub UsuarioOrigen_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub UsuarioOrigen_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       '----- Valido Usuario Origen
       Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Actividad = 1 AND " & _
                                                              "Usuario = '" & UsuarioOrigen.Text & "'"
       Set D1 = New ADODB.Recordset
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = True Then
          MensajeError "El Usuario Origen NO Existe"
          UsuarioOrigen.SetFocus
          Exit Sub
       End If
       Sendkeys "{Tab}"
    End If
    KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    Campo(0).Text = ""
    Campo(1).Text = "0.00"
    TipoMovimiento.Enabled = True
    UsuarioOrigen.Enabled = False
    UsuarioDestino.Enabled = False
    SucursalOrigen.Enabled = False
    SucursalDestino.Enabled = False
    Sociedad.Enabled = False
    Motivo.Enabled = False
    Caja.Enabled = False
    For I = 0 To 1: Campo(I).Enabled = False: Next I
    TipoMovimiento.ListIndex = 0
    If Vacio(UsuarioOrigen.Text) = "N" Then UsuarioOrigen.ListIndex = 0
    If Vacio(UsuarioDestino.Text) = "N" Then UsuarioDestino.ListIndex = 0
    If Vacio(SucursalOrigen.Text) = "N" Then SucursalOrigen.ListIndex = 0
    If Vacio(SucursalDestino.Text) = "N" Then SucursalDestino.ListIndex = 0
    If Vacio(Sociedad.Text) = "N" Then Sociedad.ListIndex = 0
    If Vacio(Caja.Text) = "N" Then Caja.ListIndex = 0
    SucursalOrigen.Text = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
    SucursalDestino.Text = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
    Motivo.ListIndex = 0
    FechaPROCESO = FechaSISTEMA
    LFechaPago.Caption = Format(FechaPROCESO, "dddd, mmmm dd yyyy")
End Sub
Private Sub CargoMotivos()
    '----- Cargo Motivos
    Motivo.Clear
    If TipoMovimiento.Text = "APORTACION" Then
       Motivo.AddItem "001: PRESTAMO"
       Motivo.AddItem "002: REPOSICION"
       Motivo.AddItem "003: OTROS"
    Else
       Motivo.AddItem "001: EXCEDENTE EN EL DIA"
       Motivo.AddItem "002: EXCEDENTE FINAL"
       Motivo.AddItem "003: VOUCHER"
       Motivo.AddItem "004: CHEQUES"
       Motivo.AddItem "005: OTROS"
    End If
    Motivo.ListIndex = 0
End Sub
Private Sub CargoUsuarios()
    '----- Cargo Usuarios
    Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Actividad = 1 AND " & _
                                                           "Usuario <> 'ADMINISTRADOR' " & _
                                                           "ORDER BY Usuario"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       UsuarioOrigen.Clear
       UsuarioDestino.Clear
       While Not D1.EOF
             '----- Agrego Usuario
             UsuarioOrigen.AddItem Trim(D1!Usuario)
             UsuarioDestino.AddItem Trim(D1!Usuario)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       UsuarioOrigen.ListIndex = 0
       UsuarioDestino.ListIndex = 0
    End If
End Sub
Private Sub CargoSucursales()
    '----- Cargo Sucursales
    Sql = "SELECT * FROM SICAEDatosSucursales ORDER BY NombreSucursal"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       SucursalOrigen.Clear
       SucursalDestino.Clear
       While Not D1.EOF
             '----- Agrego Sucursales
             SucursalOrigen.AddItem Trim(D1!NombreSucursal)
             SucursalDestino.AddItem Trim(D1!NombreSucursal)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       SucursalOrigen.Text = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
       SucursalDestino.Text = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
    End If
End Sub
Private Sub CargoSociedades()
    '----- Cargo Sociedades
    Sql = "SELECT * FROM SICAEDatosSocios ORDER BY NombreSocio"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       Sociedad.Clear
       While Not D1.EOF
             '----- Agrego Socios
             Sociedad.AddItem Trim(D1!NombreSocio)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       Sociedad.ListIndex = 0
    End If
End Sub
Private Sub CargoCajas()
    '----- Cargo Cajas
    Sql = "SELECT * FROM SICAECatalogoCajas ORDER BY NombreCaja"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       Caja.Clear
       While Not D1.EOF
             '----- Agrego Caja
             Caja.AddItem Trim(D1!NombreCaja)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       Caja.ListIndex = 0
    End If
End Sub
Private Sub ImprimeTicketAportacionRetiro(F As Long)
    '----- Cantidad en Letras
    CLetras = Left(MNLetters(Val(Format(Campo(1).Text, "00000000000000.00"))), 120)
    '----- Mantengo Valores Anteriores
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
    Printer.Print " " + AjustaCentro("MONEDA NACIONAL", 20)
    If VCajaCorporativo = 1 Then
       Printer.Print " " + AjustaCentro("CORPORATIVO", 20)
    Else
       Printer.Print " " + AjustaCentro("I N T E R N A", 20)
    End If
    Printer.FontSize = 5: Printer.FontSize = 18
    Printer.Print " " + AjustaCentro("FOLIO " & F, 16)
    Printer.FontSize = 5: Printer.Print " "
    Printer.FontBold = False
    Printer.FontSize = 10
    Printer.Print " ORIGEN : " + Mid(SucursalOrigen.Text, 1, 21)
    Printer.Print "          " + Mid(UsuarioOrigen.Text, 1, 21)
    Printer.Print " DESTINO: " + Mid(SucursalDestino.Text, 1, 21)
    Printer.Print "          " + Mid(UsuarioDestino.Text, 1, 21)
    Printer.Print " MOTIVO : " + Mid(Motivo.Text, 6, 21)
    Printer.Print " CAJA   : " + Caja.Text
    Printer.Print " IMPORTE: " + Format(Val(Format(Campo(1).Text, "00000000000000.00")), "$###,###,##0.00")
    Printer.FontSize = 8
    Printer.Print " "
    Printer.Print " " + Trim(Mid(CLetras, 1, 35))
    If Val(Len(Mid(CLetras, 36, 35))) <> 0 Then
       Printer.Print " " + Trim(Mid(CLetras, 36, 35))
    End If
    If Val(Len(Mid(CLetras, 71, 35))) <> 0 Then
       Printer.Print " " + Trim(Mid(CLetras, 71, 35))
    End If
    If Val(Len(Mid(CLetras, 106, 35))) <> 0 Then
       Printer.Print " " + Trim(Mid(CLetras, 106, 35))
    End If
    Printer.FontSize = 10
    If Vacio(Campo(0).Text) = "N" Then
       Printer.Print " OBSERVACION: "
       Printer.Print " " + Mid(Campo(0).Text, 1, 30)
       If Vacio(Mid(Campo(0).Text, 31, 30)) = "N" Then
          Printer.Print " " + Mid(Campo(0).Text, 31, 30)
       End If
    End If
    Printer.FontSize = 10
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro("F I R M A", 30)
    Printer.Print " " + AjustaCentro(Trim(UsuarioOrigen.Text), 30)
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro("F I R M A", 30)
    Printer.Print " " + AjustaCentro(Trim(UsuarioDestino.Text), 30)
    Printer.Print " "
    Printer.Print " CAJA : " + AjustaIzq(UsuarioGLOBAL, 15) + " " + Format(NumeroCAJA, "000")
    Printer.Print " FECHA: " + Format(FechaPROCESO, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub

