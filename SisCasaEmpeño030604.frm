VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBSoporteAdministrativoReconstruirDoalres 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "   SICAE - BOLETAS - Configuración: Soporte Administrativo: Reconstruir Saldos de Dólares"
   ClientHeight    =   2265
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   9105
   Icon            =   "SisCasaEmpeño030604.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2265
   ScaleWidth      =   9105
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FFolio 
      Height          =   1335
      Left            =   60
      TabIndex        =   4
      Top             =   900
      Width           =   9015
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   2520
         Picture         =   "SisCasaEmpeño030604.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   300
         Width           =   315
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   1
         Left            =   5280
         Picture         =   "SisCasaEmpeño030604.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   300
         Width           =   315
      End
      Begin VB.PictureBox Avance 
         AutoRedraw      =   -1  'True
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   180
         ScaleHeight     =   315
         ScaleWidth      =   8595
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   780
         Width           =   8655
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
         Left            =   1260
         TabIndex        =   0
         Top             =   300
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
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
         Index           =   1
         Left            =   4020
         TabIndex        =   2
         Top             =   300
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
         Caption         =   "Fecha Inicial:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   8
         Top             =   360
         Width           =   1695
      End
      Begin VB.Label LFecha 
         Caption         =   "Fecha Final:"
         Height          =   195
         Index           =   1
         Left            =   3060
         TabIndex        =   7
         Top             =   360
         Width           =   1695
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   9105
      _ExtentX        =   16060
      _ExtentY        =   1588
      ButtonWidth     =   3360
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "        F6 Confirmar         "
            Object.ToolTipText     =   "Proceso de Construcción de Saldos de Moneda Nacional"
            ImageIndex      =   19
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   20
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   240
      Top             =   2460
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
            Picture         =   "SisCasaEmpeño030604.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030604.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030604.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030604.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030604.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030604.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030604.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030604.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030604.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030604.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030604.frx":33A2
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030604.frx":3C7C
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030604.frx":3F96
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030604.frx":42B0
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030604.frx":45CA
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030604.frx":48E4
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030604.frx":4BFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030604.frx":4F18
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030604.frx":57F2
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030604.frx":5C44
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
         Caption         =   "Salir"
         Index           =   2
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MBSoporteAdministrativoReconstruirDoalres"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'**************************************************************************************************************
'
'   FORMA       : MBSoporteAdministrativoReconstruirDoalres
'   ARCHIVO     : SisCasaEmpeño030604.frm
'   FUNCION     : OPCIONES: BOLETAS: CONFIGURACION: SOPORTE ADMINISTRATIVO: RECONSTRUIR SALDOS DE DOLARES
'   FECHA INICIO: 05-MAR-2011
'   FECHA U.MOD.: 02-MAR-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'*************************************************************************************************************
Option Explicit
Dim VFechaCierre As String
Dim IDias As Integer
Dim VFechaDolares As String
Dim VSaldoInicial As Double
Dim VSaldoFinal As Double
Dim VCantidades(80) As Double
Dim VFechaBuscar As String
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
    '----- Determino Fecha de Inicio y Termino
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    Fecha(1).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Valido Fechas de Selección
                If CDate(Fecha(1).Text) < CDate(Fecha(0).Text) Then
                   MensajeError "Rango de Fechas Inválido"
                   Fecha(0).SetFocus
                   Exit Sub
                End If
                '----- Construir Saldos de Dólares
                If Siono("Desea Continuar con el Proceso de" & Salto & "Reconstrucción de Saldos de Dólares ?") = True Then
                   '----- Establezco Controles
                   Fecha(0).Enabled = False
                   Fecha(1).Enabled = False
                   Fecha(0).BackColor = WHITE
                   Fecha(1).BackColor = WHITE
                   CatFechas(0).Enabled = False
                   CatFechas(1).Enabled = False
                   DoEvents
                   Screen.MousePointer = 11
                   '********************************************
                   '*                                          *
                   '*     PROCESO DE CORRIMIENTO DE SALDOS     *
                   '*                                          *
                   '*               D O L A R E S              *
                   '*                                          *
                   '********************************************
                   '----- Determino Fecha Inicial de Dólares
                   VFechaDolares = Format(Fecha(0).Text, "dd/mm/yyyy")
                   '----- Determino Fecha Final de Cierre
                   VFechaCierre = Format(Fecha(1).Text, "dd/mm/yyyy")
                   '----- Determino Saldo Inicial
                   VSaldoInicial = DameSaldosDolares(NoSucursalGLOBAL, Format(CDate(VFechaDolares) - 1, "yyyymmdd"))
                   '----- Calculo Días de Funcionamiento de la Sucursal
                   Registros = CDate(Format(VFechaCierre, "dd/mm/yyyy")) - CDate(VFechaDolares)
                   VSaldoFinal = 0
                   Avance.Cls
                   '----- Recorro todos los Días necesarios
                   For IDias = 0 To Registros
                       '----- Barra de Avance
                       If Registros <> 0 Then
                          UpdateStatus NARANJA, "GENERACION DOLARES  ", Avance, IDias / Registros, True
                       End If
                       '----- Inicializo Cantidades
                       For I = 1 To 10: VCantidades(I) = 0: Next I
                       '----- Determio Fecha
                       If IDias = 0 Then
                          VFechaBuscar = Format(VFechaDolares, "yyyymmdd")
                          VCantidades(1) = VSaldoInicial
                       Else
                          VFechaBuscar = Format(CDate(VFechaDolares) + IDias, "yyyymmdd")
                          VCantidades(1) = VSaldoFinal
                       End If
                       '----- Obtengo Venta de Dólares
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(CantidadDolares) AS SVentaDolares FROM SICAEDolares " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "TipoMovimiento = 2 AND " & _
                                   "Estatus = 'A' AND " & _
                                   "Fecha = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(2) = IIf(IsNull(D1!SVentaDolares), 0, D1!SVentaDolares)
                       End If
                       '----- Obtengo Aportaciones de Dólares
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(Importe) AS SAportaciones FROM SICAEAportacionesDolares " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "Estatus = 'A' AND " & _
                                   "CajaCorporativo = 1 AND " & _
                                   "FechaAportacion = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(3) = IIf(IsNull(D1!SAportaciones), 0, D1!SAportaciones)
                       End If
                       '----- Obtengo Compra de Dólares
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(CantidadDolares) AS SCompraDolares FROM SICAEDolares " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "TipoMovimiento = 1 AND " & _
                                   "Estatus = 'A' AND " & _
                                   "Fecha = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(4) = IIf(IsNull(D1!SCompraDolares), 0, D1!SCompraDolares)
                       End If
                       '----- Obtengo Retiro de Dólares
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT Sum(Importe) AS SRetiros FROM SICAERetirosDolares " & _
                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                   "Estatus = 'A' AND " & _
                                   "CajaCorporativo = 1 AND " & _
                                   "FechaRetiro = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = False Then
                          VCantidades(5) = IIf(IsNull(D1!SRetiros), 0, D1!SRetiros)
                       End If
                       '----- Calculo Saldo Final
                       VSaldoFinal = VCantidades(1) + VCantidades(3) - VCantidades(5) + VCantidades(4) - VCantidades(2)
                       '----- Guardo Saldos del Día
                       Set D1 = New ADODB.Recordset
                       Sql = "SELECT * FROM SICAESaldosDolares WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                    "Fecha = '" & VFechaBuscar & "'"
                       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                       If Datavacio(D1, "") = True Then
                          Sql = "INSERT INTO SICAESaldosDolares(NoSucursal, Fecha, SaldoInicial, SaldoFinal) " & _
                                "VALUES(" & NoSucursalGLOBAL & ", '" & VFechaBuscar & "', " & VCantidades(1) & ", " & VSaldoFinal & ")"
                       Else
                          Sql = "UPDATE SICAESaldosDolares SET SaldoInicial = " & VCantidades(1) & ", SaldoFinal = " & VSaldoFinal & " " & _
                                "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                      "Fecha = '" & VFechaBuscar & "'"
                       End If
                       SCONEXION.Execute (Sql)
                   Next IDias
                   '----- Despliego Proceso Terminado
                   Screen.MousePointer = 0
                   Mensaje "El Proceso de RECONSTRUCCION DE SALDOS DE DOLARES terminó Exitosamente"
                   Unload Me
                   Exit Sub
                End If
           
           Case Is = 2
                Unload Me
                Exit Sub
    End Select
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Reconstruir Saldos de Dólares
                Opciones_Click 1
           Case Is = 2  '----- Salir
                Opciones_Click 2
    End Select
End Sub
