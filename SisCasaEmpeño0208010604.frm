VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasCancelacionesMonedaNacional 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Cancelaciones: Flujo de Moneda Nacional"
   ClientHeight    =   5070
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8880
   Icon            =   "SisCasaEmpeño0208010604.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5070
   ScaleWidth      =   8880
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FFolio 
      Height          =   795
      Left            =   60
      TabIndex        =   4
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
         TabIndex        =   16
         Top             =   360
         Width           =   2055
      End
      Begin VB.Label TFolio 
         Caption         =   "Folio Aportación:"
         Height          =   195
         Left            =   3840
         TabIndex        =   5
         Top             =   360
         Width           =   1695
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   3375
      Left            =   60
      TabIndex        =   3
      Top             =   1680
      Width           =   8775
      Begin VB.TextBox Campo 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   1
         Left            =   1140
         TabIndex        =   2
         Top             =   2700
         Width           =   7035
      End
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
         TabIndex        =   20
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
         TabIndex        =   19
         Top             =   600
         Width           =   3255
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
         Left            =   1200
         TabIndex        =   18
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
         Left            =   1200
         TabIndex        =   17
         Top             =   600
         Width           =   3255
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
         Left            =   1200
         TabIndex        =   14
         Top             =   2040
         Width           =   1815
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
         Left            =   1200
         TabIndex        =   12
         Top             =   1680
         Width           =   7455
      End
      Begin VB.Shape Shape1 
         BorderWidth     =   2
         Height          =   675
         Left            =   300
         Top             =   2520
         Width           =   8175
      End
      Begin VB.Label Label 
         Caption         =   "Motivo:"
         Height          =   195
         Left            =   540
         TabIndex        =   11
         Top             =   2760
         Width           =   2115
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
         Left            =   1200
         TabIndex        =   9
         Top             =   1320
         Width           =   7455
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
         Left            =   1200
         TabIndex        =   8
         Top             =   960
         Width           =   1815
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   7
         Top             =   1020
         Width           =   1755
      End
      Begin VB.Label Label9 
         Caption         =   "Motivo:"
         Height          =   195
         Index           =   4
         Left            =   120
         TabIndex        =   10
         Top             =   1380
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Importe:"
         Height          =   195
         Index           =   8
         Left            =   120
         TabIndex        =   15
         Top             =   2100
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Observación:"
         Height          =   195
         Index           =   7
         Left            =   120
         TabIndex        =   13
         Top             =   1740
         Width           =   1875
      End
      Begin VB.Label Label13 
         Caption         =   "Destino:"
         Height          =   195
         Left            =   120
         TabIndex        =   22
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Origen:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   21
         Top             =   300
         Width           =   1575
      End
      Begin VB.Label Label4 
         Caption         =   "Usuario:"
         Height          =   195
         Left            =   4680
         TabIndex        =   24
         Top             =   660
         Width           =   855
      End
      Begin VB.Label Label3 
         Caption         =   "Usuario:"
         Height          =   195
         Left            =   4680
         TabIndex        =   23
         Top             =   300
         Width           =   855
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   6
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
            Object.ToolTipText     =   "Cancelación de Flujo de Moneda Nacional"
            ImageIndex      =   18
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   19
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   20
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   180
      Top             =   5340
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   20
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010604.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010604.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010604.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010604.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010604.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010604.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010604.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010604.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010604.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010604.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010604.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010604.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010604.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010604.frx":425C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010604.frx":4576
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010604.frx":4890
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010604.frx":4BAA
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010604.frx":4EC4
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010604.frx":5316
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010604.frx":5BF0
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
Attribute VB_Name = "MBUtileriasCancelacionesMonedaNacional"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*********************************************************************************************************
'
'   FORMA       : MBUtileriasCancelacionesMonedaNacional
'   ARCHIVO     : SisCasaEmpeño0208010604.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: CANCELACIONES: APORTACIONES Y RETIROS DE MONEDA NACIONAL
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 14-SEP-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'*********************************************************************************************************
Option Explicit
Dim VFecha As String
Dim VCaja As Integer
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
             Sql = "SELECT * FROM SICAEAportacionesMonedaNacional WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                       "FolioAportacion = " & Val(Campo(0).Text) & " AND " & _
                                                                       "Estatus = 'A'"
          Else
             Sql = "SELECT * FROM SICAERetirosMonedaNacional WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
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
                VFecha = IIf(IsNull(D1!FechaAportacion), "", D1!FechaAportacion)
             Else
                LFecha.Caption = IIf(IsNull(D1!FechaRetiro), "", Format(Mid(D1!FechaRetiro, 7, 2) + "/" + Mid(D1!FechaRetiro, 5, 2) + "/" + Mid(D1!FechaRetiro, 1, 4), "dd-mmm-yyyy"))
                VFecha = IIf(IsNull(D1!FechaRetiro), "", D1!FechaRetiro)
             End If
             LMotivo.Caption = IIf(IsNull(D1!Motivo), "", DameMotivoAportacionRetiro(D1!Motivo, Trim(TipoMovimiento.Text), "MN"))
             LObservacion.Caption = IIf(IsNull(D1!Observacion), "", D1!Observacion)
             LImporte.Caption = IIf(IsNull(D1!Importe), "$0.00", Format(D1!Importe, "$##,###,##0.00"))
             VCaja = IIf(IsNull(D1!Caja), 0, D1!Caja)
             '----- Valido Cierre Diario
             If ValidaCierre(VFecha) = "SI" Then
                Mensaje "Fecha de Movimiento CERRADA, Cancelación NO Procede"
                Limpiar
                Campo(0).SetFocus
                Exit Sub
             End If
             '----- Valido que Fecha de Movimiento sea Hoy
             If Val(VFecha) <> Val(Format(FechaSISTEMA, "yyyymmdd")) Then
                '----- Obtengo Días hacia atrás
                Numero6 = CDate(FechaSISTEMA) - CDate(Mid(VFecha, 7, 2) + "/" + Mid(VFecha, 5, 2) + "/" + Mid(VFecha, 1, 4))
                '----- Solicito Número de Cancelación
                Autorizacion = InputBox("Por Favor solicite el Número de Autorización de Cancelación" & Salto & Salto & "Introduzcalo para Continuar", "Solicitud de Autorización de Cancelación", "")
                '----- Valido si Cancelaron o es menor de la Longitud Definida
                If Len(Trim(Autorizacion)) <> 19 Then
                   Mensaje "Número de Autorización para Cancelación Inválido" & Salto & Salto & _
                           "Por Favor intente de Nuevo"
                   Limpiar
                   TipoMovimiento.SetFocus
                   Exit Sub
                End If
                '----- Obtengo Número de Autorización
                Numero1 = NumeroAutorizacion(ConvierteFecha(Format(FechaSISTEMA, "yyyymmdd")))
                Numero2 = NumeroFolio(Campo(0).Text)
                '----- Dias de Cancelación
                Numero3 = Mid(Autorizacion, 15, 1) + Mid(Autorizacion, 17, 1)
                '----- Número de Sucursal Real
                Numero4 = Format(NoSucursalGLOBAL, "000")
                '----- Número de Sucursal Capturada
                Numero7 = Mid(Autorizacion, 4, 1) + Mid(Autorizacion, 8, 1) + Mid(Autorizacion, 19, 1)
                '----- Número de Folio Capturado
                Numero8 = Mid(Autorizacion, 14, 1) + Mid(Autorizacion, 16, 1) + Mid(Autorizacion, 18, 1) + Mid(Autorizacion, 5, 1) + Mid(Autorizacion, 12, 1)
                Numero5 = Mid(Numero1, 1, 3) + Mid(Numero4, 1, 1) + Mid(Numero2, 4, 1) + "-" + _
                          Mid(Numero1, 4, 3) + Mid(Numero4, 2, 1) + Mid(Numero1, 7, 1) + Mid(Numero2, 5, 1) + "-" + _
                          Mid(Numero2, 1, 1) + Mid(Numero3, 1, 1) + Mid(Numero2, 2, 1) + Mid(Numero3, 2, 1) + Mid(Numero2, 3, 1) + Mid(Numero4, 3, 1)
                '----- Valido Días de Cancelación
                If Numero6 > Val(Numero3) Then
                   Mensaje "La Cantidad de Días para Cancelar es MAYOR que la Autorizada: " & Numero6 & Salto & Salto & _
                           "Cancelación NO Procede"
                   Limpiar
                   TipoMovimiento.SetFocus
                   Exit Sub
                End If
                '----- Valido Número de Sucursal
                If Val(Numero4) <> Val(Numero7) Then
                   Mensaje "Número de Sucursal de Autorización Inválida: " & Val(Numero7) & Salto & Salto & _
                           "Cancelación NO Procede"
                   Limpiar
                   TipoMovimiento.SetFocus
                   Exit Sub
                End If
                '----- Valido Número de Folio
                If Val(Numero2) <> Val(Numero8) Then
                   Mensaje "Número de Folio a Cancelar Inválido" & Salto & Salto & _
                           "Cancelación NO Procede"
                   Limpiar
                   TipoMovimiento.SetFocus
                   Exit Sub
                End If
                '----- Valido Número de Autorización
                If Trim(Numero5) <> Trim(Autorizacion) Then
                   Mensaje "Número de Autorización Inválido" & Salto & Salto & _
                           "Cancelación NO Procede"
                   Limpiar
                   TipoMovimiento.SetFocus
                   Exit Sub
                End If
             End If
             '----- Habilito Motivo de Cancelación de Aportación o Retiro
             TipoMovimiento.Enabled = False
             Campo(0).Enabled = False
             Campo(0).BackColor = WHITE
             Campo(1).Enabled = True
             Campo(1).SetFocus
             Exit Sub
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Form_Load()
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 8
    Campo(1).MaxLength = 60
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
                '----- Verifico si se tecleo el Folio de la Aportación o Retiro
                If Val(Campo(0).Text) = 0 Then
                   MensajeError "Favor de Teclear el Número de Folio"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido Usuario Origen
                If Vacio(LUsuarioOrigen.Caption) = "S" Then
                   MensajeError "Usuario Origen Inválido"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido Usuario Destino
                If Vacio(LUsuarioDestino.Caption) = "S" Then
                   MensajeError "Usuario Destino Inválido"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido Sucursal Origen
                If Vacio(LSucursalOrigen.Caption) = "S" Then
                   MensajeError "Sucursal Origen Inválida"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido Sucursal Destino
                If Vacio(LSucursalDestino.Caption) = "S" Then
                   MensajeError "Sucursal Destino Inválida"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Verifico el Motivo de la Cancelación
                If Vacio(Campo(1).Text) = "S" Then
                   MensajeError "Favor de Teclear el Motivo de la Cancelación"
                   Campo(1).SetFocus
                   Exit Sub
                End If
                '----- Pido Autorización para Cancelar Aportación o Retiro
                SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(2,4,11)"
                SWAutorizado = False
                NoUsuarioAutorizoGLOBAL = 0
                MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización Cancelación Aportaciones o Retiros"
                MBCapturaUsuario.Show 1
                DoEvents
                If SWAutorizado = False Then
                   Mensaje "Usted NO tiene permiso para Cancelar Aportaciones o Retiros de Moneda Nacional"
                   Limpiar
                   TipoMovimiento.SetFocus
                   Exit Sub
                End If
                '----- Establezco Colores
                Campo(1).BackColor = WHITE
                '----- Confirmar la Cancelación de la Aportación o Retiro
                If Siono(IIf(TipoMovimiento.Text = "APORTACION", "Desea Cancelar la Aportación ?", "Desea Cancelar el Retiro ?")) = True Then
                   Screen.MousePointer = 11
                   If TipoMovimiento.Text = "APORTACION" Then
                      '----- Cancelo Aportación de Moneda Nacional
                      Sql = "UPDATE SICAEAportacionesMonedaNacional SET Estatus = 'C', " & _
                                                                       "NoUsuarioCancelacion = " & NoUsuarioAutorizoGLOBAL & ", " & _
                                                                       "MotivoCancelacion = '" & Campo(1).Text & "', " & _
                                                                       "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                                       "HoraCancelacion = '" & DeterminaHoraServidor() & "' " & _
                                                                       "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                             "FolioAportacion = " & Val(Campo(0).Text) & " AND " & _
                                                                             "Estatus = 'A'"
                      SCONEXION.Execute (Sql)
                      '----- Afecto Salida de Billete/Moneda
                      AfectaInventarioBilleteMonedaGENERAL NoSucursalGLOBAL, Val(Campo(0).Text), "ENTRADA", VFecha, VCaja, "APORTACIONES DE MONEDA NACIONAL", "-", 0
                   Else
                      '----- Cancelo Retiro de Moneda Nacional
                      Sql = "UPDATE SICAERetirosMonedaNacional SET Estatus = 'C', " & _
                                                                  "NoUsuarioCancelacion = " & NoUsuarioAutorizoGLOBAL & ", " & _
                                                                  "MotivoCancelacion = '" & Campo(1).Text & "', " & _
                                                                  "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                                  "HoraCancelacion = '" & DeterminaHoraServidor() & "' " & _
                                                                  "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                        "FolioRetiro = " & Val(Campo(0).Text) & " AND " & _
                                                                        "Estatus = 'A'"
                      SCONEXION.Execute (Sql)
                      '----- Afecto Entrada de Billete/Moneda
                      AfectaInventarioBilleteMonedaGENERAL NoSucursalGLOBAL, Val(Campo(0).Text), "SALIDA", VFecha, VCaja, "RETIROS DE MONEDA NACIONAL", "+", 0
                   End If
                   Screen.MousePointer = 0
                   '----- Despliego Mensaje de Final
                   If TipoMovimiento.Text = "APORTACION" Then
                      Mensaje "Aportación de Moneda Nacional Cancelada con Exito"
                   Else
                      Mensaje "Retiro de Moneda Nacional Cancelado con Exito"
                   End If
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
           Case Is = 1  '----- Cancelar Aportaciones y Retiros de Moneda Nacional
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
    Campo(1).Text = ""
    TipoMovimiento.Enabled = True
    TipoMovimiento.ListIndex = 0
    TFolio.Caption = "Folio Aportación: "
    Campo(0).Enabled = True
    Campo(1).Enabled = False
End Sub
