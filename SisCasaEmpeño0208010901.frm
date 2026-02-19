VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form MBUtileriasChequesCaptura 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Cheques de la Federación: Captura"
   ClientHeight    =   7410
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   7365
   Icon            =   "SisCasaEmpeño0208010901.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7410
   ScaleWidth      =   7365
   StartUpPosition =   1  'CenterOwner
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   900
      Top             =   7740
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Data1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.Frame FCaptura 
      Height          =   735
      Left            =   60
      TabIndex        =   3
      Top             =   840
      Width           =   7275
      Begin VB.Label LFecha 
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
         Left            =   1860
         TabIndex        =   9
         Top             =   240
         Width           =   5235
      End
      Begin VB.Label Label1 
         Caption         =   "Fecha de Movimiento:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   6
         Top             =   300
         Width           =   1875
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   7365
      _ExtentX        =   12991
      _ExtentY        =   1588
      ButtonWidth     =   3149
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F6 Confirmar"
            Object.ToolTipText     =   "Confirmar Movimiento"
            ImageIndex      =   17
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "    F8 Limpiar Datos    "
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   18
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   19
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   240
      Top             =   7680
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
            Picture         =   "SisCasaEmpeño0208010901.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010901.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010901.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010901.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010901.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010901.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010901.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010901.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010901.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010901.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010901.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010901.frx":30A8
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010901.frx":33C2
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010901.frx":3C9C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010901.frx":4576
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010901.frx":4890
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010901.frx":516A
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010901.frx":55BC
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010901.frx":5E96
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010901.frx":61B0
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Frame FDatos 
      Height          =   5775
      Left            =   60
      TabIndex        =   5
      Top             =   1620
      Width           =   7275
      Begin VB.CommandButton Quitar 
         Caption         =   "&Quitar"
         Height          =   795
         Left            =   6000
         Picture         =   "SisCasaEmpeño0208010901.frx":64CA
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Eliminar Cheque"
         Top             =   1140
         Width           =   795
      End
      Begin VB.CommandButton Agregar 
         Caption         =   "&Agregar"
         Height          =   795
         Left            =   6000
         Picture         =   "SisCasaEmpeño0208010901.frx":67D4
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Agregar Cheques"
         Top             =   240
         Width           =   795
      End
      Begin MSDataGridLib.DataGrid Detalle 
         Bindings        =   "SisCasaEmpeño0208010901.frx":6ADE
         Height          =   3375
         Left            =   120
         TabIndex        =   0
         Top             =   240
         Width           =   5775
         _ExtentX        =   10186
         _ExtentY        =   5953
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   0
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   3
         BeginProperty Column00 
            DataField       =   "Consecutivo"
            Caption         =   "No."
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "0000"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "NoCheque"
            Caption         =   "No. de Cheque"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "0"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   1
            EndProperty
         EndProperty
         BeginProperty Column02 
            DataField       =   "Importe"
            Caption         =   "Importe"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   """$""#,##0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   2
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            MarqueeStyle    =   3
            ScrollBars      =   2
            Locked          =   -1  'True
            BeginProperty Column00 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   870.236
            EndProperty
            BeginProperty Column01 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1785.26
            EndProperty
            BeginProperty Column02 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   2459.906
            EndProperty
         EndProperty
      End
      Begin VB.Label LTotal 
         Alignment       =   1  'Right Justify
         Caption         =   "Total:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Index           =   1
         Left            =   840
         TabIndex        =   15
         Top             =   5220
         Width           =   2055
      End
      Begin VB.Label LTotales 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   14.25
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   435
         Left            =   3060
         TabIndex        =   14
         Top             =   5160
         Width           =   2835
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         Caption         =   "% Comisión:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   660
         TabIndex        =   13
         Top             =   4260
         Width           =   2235
      End
      Begin VB.Label LComisionPorcentaje 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   14.25
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   435
         Left            =   3060
         TabIndex        =   12
         Top             =   4200
         Width           =   2835
      End
      Begin VB.Label LSubTotal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   14.25
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   435
         Left            =   3060
         TabIndex        =   10
         Top             =   3720
         Width           =   2835
      End
      Begin VB.Label LComisionPesos 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   14.25
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   435
         Left            =   3060
         TabIndex        =   7
         Top             =   4680
         Width           =   2835
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "$ Comisión:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   1020
         TabIndex        =   8
         Top             =   4740
         Width           =   1875
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         Caption         =   "Sub Total:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   540
         TabIndex        =   11
         Top             =   3780
         Width           =   2415
      End
   End
   Begin VB.Menu Mnu_Principal 
      Caption         =   "&Opciones"
      Begin VB.Menu Opciones 
         Caption         =   "Nota de Mostrador"
         Index           =   1
         Shortcut        =   {F4}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Carga Nota de Mostrador"
         Index           =   2
         Shortcut        =   {F5}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Aceptar Pago"
         Index           =   3
         Shortcut        =   {F6}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Limpiar Datos"
         Index           =   4
         Shortcut        =   {F8}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Salir"
         Index           =   5
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MBUtileriasChequesCaptura"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasChequesCaptura
'   ARCHIVO     : SisCasaEmpeño0208010901.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: CHEQUES DE LA FEDERACION: CAPTURA
'   FECHA INICIO: 18-NOV-2011
'   FECHA U.MOD.: 03-DIC-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim Consecutivo As Integer
Dim FolioSiguiente As Long
Dim VImporteRecibido As Double
Dim FolioGastoSiguiente As Long
Dim CLetras As String
Private Sub Agregar_Click()
    '----- Agrego Cheque
    NoChequePASO = "0"
    ImportePASO = 0
    MBCapturaCheques.Show 1
    '----- Valido Captura
    If ImportePASO <> 0 Then
       '----- Obtengo siguiente número de movimiento
       Consecutivo = DameConsecutivoSiguienteCHEQUES()
       '----- Inserto Movimiento en el Buffer
       Sql = "INSERT INTO ChequesBUFFER(Consecutivo, NoCheque, Importe) " & _
             "VALUES(" & Consecutivo & ", '" & NoChequePASO & "', " & ImportePASO & ")"
       SBUFFER.Execute (Sql)
       '----- Refresco Buffer
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM ChequesBUFFER ORDER BY Consecutivo"
       D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       Set Data1.Recordset = D1
       '----- Posiciono último registro insertado
       Data1.Recordset.MoveFirst
       Data1.Recordset.Find "Consecutivo = " & Consecutivo
       DoEvents
       CalculaTotales
    End If
    Agregar.SetFocus
End Sub
Private Sub Detalle_GotFocus()
    Detalle.BackColor = YELLOW
    If Datavacio(Data1.Recordset, "") = True Then
       If Agregar.Enabled = True Then Agregar.SetFocus
       Exit Sub
    End If
End Sub
Private Sub Detalle_LostFocus()
    Detalle.BackColor = WHITE
End Sub
Private Sub Form_Load()
    '----- Despliego Fecha
    LFecha.Caption = Format(FechaSISTEMA, "dddd, mmmm dd yyyy")
    '----- Limpiar Datos
    Limpiar
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Valido Captura
                If Datavacio(Data1.Recordset, "") = True Then
                   MensajeError "NO hay ningún Cheque Capturado"
                   Agregar.SetFocus
                   Exit Sub
                End If
                '****************************************************
                '*                                                  *
                '*     C O N F I R M A R    M O V I M I E N T O     *
                '*                                                  *
                '****************************************************
                If Siono("Desea Confirmar el Movimiento ?") = True Then
                   '----- Obtegno Número de Remisión Siguiente
                   FolioSiguiente = DameNumeroFolioSiguienteCHEQUES(NoSucursalGLOBAL)
                   '----- Guardo Movimiento de Cheques
                   Sql = "INSERT INTO SICAEChequesGeneral(NoSucursal, NoMovimiento, FechaMovimiento, HoraMovimiento, SubTotal, ComisionPorcentaje, ComisionPesos, Total, FolioGasto, Estatus, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja, NoUsuario) " & _
                         "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "', " & Val(Format(LSubTotal.Caption, "000000000000000.00")) & ", " & Val(Format(LComisionPorcentaje.Caption, "000.00")) & ", " & _
                         Val(Format(LComisionPesos.Caption, "000000000000000.00")) & ", " & Val(Format(LTotales.Caption, "000000000000000.00")) & ", 0, 'A', 0, '*', ' ', ' ', " & NumeroCAJA & ", " & NoUsuarioGLOBAL & ")"
                   SCONEXION.Execute (Sql)
                   '----- Guardo Detalle de Movimiento de Cheques
                   GuardaDetalleMovimiento FolioSiguiente
                   '----- Impresión del Ticket
                   If ConTICKET = "SI" Then
                      ImprimeTicketMovimiento FolioSiguiente
                   End If
                   '----- Inserto Gasto General
                   FolioGastoSiguiente = DameFolioGastoGenetal(NoSucursalGLOBAL)
                   Sql = "INSERT INTO SICAEGastosGenerales(NoSucursal, FolioGasto, FechaGasto, HoraGasto, Observacion, Importe, Recibido, Entregado, Autorizo, NoConcepto, Valor01, Nombre01, GastoPorComprobar, FolioGXC, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja, Pagado, FolioEntrada) " & _
                         "VALUES(" & NoSucursalGLOBAL & ", " & FolioGastoSiguiente & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "', 'CHEQUE DE LA FEDERACION', " & Val(Format(LTotales.Caption, "000000000000000.00")) & ", '" & UsuarioGLOBAL & "', '" & UsuarioGLOBAL & "', '" & UsuarioGLOBAL & "', 100, ' ', '" & FolioSiguiente & "', 0, 0, 'A', " & NoUsuarioGLOBAL & ", 0, '*', ' ', ' ', " & NumeroCAJA & ", 'NO', 0)"
                   SCONEXION.Execute (Sql)
                   '----- Actualizo Folio de Gasto en Movimiento
                   Sql = "UPDATE SICAEChequesGeneral SET FolioGasto = " & FolioGastoSiguiente & " WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                                       "NoMovimiento = " & FolioSiguiente
                   SCONEXION.Execute (Sql)
                   '----- Captura Denominación de BILLETE / MONEDA
                   CantidadImportePASO = Val(Format(LTotales, "00000000000000.00"))
                   CambioPASO = 0
                   MensajePASO = "NO"
                   NoCajaPASO = NumeroCAJA
                   ProvienePASO = "PAGO DE CHEQUES DE LA FEDERACION"
                   TipoPASO = "SALIDA"
                   SignoPASO = "-"
                   FolioMovimientoPASO = FolioSiguiente
                   PagoPASO = 0
                   MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & NumeroCAJA
                   MBCapturaDenominacion.LImporte.Caption = LTotales.Caption
                   MBCapturaDenominacion.Show 1
                   DoEvents
                   '----- Muestro Folio
                   MBMuestraFolio.Caption = "   SICAE - BOLETAS - Muestra Número Movimiento"
                   MBMuestraFolio.TFolio.Caption = "Número de Movimiento"
                   MBMuestraFolio.LFolio.Caption = FolioSiguiente
                   MBMuestraFolio.Show 1
                   DoEvents
                End If
                '----- Limpiar Datos
                Limpiar
                Agregar.SetFocus
                
           Case Is = 2
                '**************************************
                '*                                    *
                '*     L I M P I A R    D A T O S     *
                '*                                    *
                '**************************************
                Limpiar
                Agregar.SetFocus
                
           Case Is = 3
                '*********************
                '*                   *
                '*     S A L I R     *
                '*                   *
                '*********************
                Unload Me
    End Select
End Sub
Private Sub Quitar_Click()
    '----- Quitar Movimiento de Detalle
    If Datavacio(Data1.Recordset, "") = False Then
       If Siono("Desea Eliminar este Cheque: " & Data1.Recordset!NoCheque & " ?") = True Then
          Data1.Recordset.Delete adAffectCurrent
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM ChequesBUFFER ORDER BY Consecutivo"
          D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
          Set Data1.Recordset = D1
          CalculaTotales
       End If
    End If
    Detalle.SetFocus
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Confirmar Movimiento
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3  '----- Salir
                Opciones_Click 3
    End Select
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    LFecha.Caption = Format(FechaSISTEMA, "dddd, mmmm dd yyyy")
    LSubTotal.Caption = "$0.00"
    LComisionPorcentaje.Caption = "0.00"
    LComisionPesos.Caption = "$0.00"
    LTotales.Caption = "$0.00"
    '----- Elimino Buffer de Captura
    SBUFFER.Execute ("DELETE FROM ChequesBUFFER")
    '----- Inicializo Detalle de Captura
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM ChequesBUFFER ORDER BY Consecutivo"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
End Sub
Private Sub CalculaTotales()
    Dim VSubTotal As Double
    Dim VComision As Double
    Dim VComisionPorcentaje As Double
    Dim VTotal As Double
    '----- Inicializo Valores
    VSubTotal = 0: VComision = 0: VComisionPorcentaje = 0: VTotal = 0
    '----- Calculo Totales del Movimiento
    Set D3 = New ADODB.Recordset
    Sql = "SELECT Sum(Importe) AS SumaImporte FROM ChequesBUFFER"
    D3.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D3, "") = False Then
       VSubTotal = IIf(IsNull(D3!SumaImporte), 0, D3!SumaImporte)
    End If
    '----- Calculo Comisión
    If VSubTotal > MinimoChequeGLOBAL Then
       VComision = Val(Format(VSubTotal * (PorcentajeChequeGLOBAL / 100), "00000000000000.00"))
       VComisionPorcentaje = PorcentajeChequeGLOBAL
    Else
       VComision = ComisionChequeGLOBAL
       VComisionPorcentaje = 0
    End If
    '----- Calculo Total Venta
    VTotal = Val(Format(VSubTotal - VComision, "000000000000000"))
    '----- Actualizo Valores
    LSubTotal.Caption = Format(VSubTotal, "$###,###,##0.00")
    LComisionPesos.Caption = Format(VComision, "$###,###,##0.00")
    LComisionPorcentaje.Caption = Format(VComisionPorcentaje, "##0.00")
    LTotales.Caption = Format(VTotal, "$###,###,##0.00")
    DoEvents
End Sub
Private Sub GuardaDetalleMovimiento(F As Long)
    '----- Guardo Detalle del Movimiento
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM ChequesBUFFER ORDER BY Consecutivo"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       D2.MoveFirst
       While Not D2.EOF
             '----- Inserto Detalle del Movimiento
             Sql = "INSERT INTO SICAEChequesDetalle(NoSucursal, NoMovimiento, Consecutivo, NoCheque, Importe, Estatus) " & _
                   "VALUES(" & NoSucursalGLOBAL & ", " & F & ", " & D2!Consecutivo & ", '" & D2!NoCheque & "', " & D2!Importe & ", 'A')"
             SCONEXION.Execute (Sql)
             '----- Siguiente Registro
             D2.MoveNext
       Wend
    End If
End Sub
Private Sub ImprimeTicketMovimiento(F As Long)
    '----- Imprime Ticket
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
    '----- Determino Importe en Letras
    CLetras = JustificaTexto(Left(MNLetters(Val(Format(LTotales.Caption, "00000000000000.00"))), 120), 40)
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
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 18
    Printer.Print " " + AjustaCentro("MOV: " & F, 16)
    Printer.FontBold = False
    Printer.FontSize = 10
    Printer.Print " "
    Printer.Print "  NO. CHEQUE      IMPORTE    "
    Printer.Print " ------------ ---------------"
    Set D3 = New ADODB.Recordset
    Sql = "SELECT * FROM ChequesBUFFER ORDER BY Consecutivo"
    D3.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D3, "") = False Then
       D3.MoveFirst
       While Not D3.EOF
             '----- Imprimo Cheque
             Printer.Print " " + AjustaDer(D3!NoCheque, 12) + " " + AjustaDer(Format(D3!Importe, "$###,###,##0.00"), 15)
             '----- Siguiente Registro
             D3.MoveNext
       Wend
    End If
    Printer.Print " ------------ ---------------"
    Printer.Print " SUB-TOTAL  : " + AjustaDer(LSubTotal.Caption, 15)
    Printer.Print " PORCENTAJE : " + AjustaDer(LComisionPorcentaje.Caption, 15)
    Printer.Print " COMISION   : " + AjustaDer(LComisionPesos.Caption, 15)
    Printer.Print "       TOTAL: " + AjustaDer(LTotales.Caption, 15)
    Printer.Print " "
    Printer.FontSize = 7
    Printer.FontBold = True
    Printer.Print " " + Trim(Mid(CLetras, 1, 40))
    If Val(Len(Mid(CLetras, 41, 40))) <> 0 Then
       Printer.Print " " + Trim(Mid(CLetras, 41, 40))
    End If
    If Val(Len(Mid(CLetras, 81, 40))) <> 0 Then
       Printer.Print " " + Trim(Mid(CLetras, 81, 40))
    End If
    Printer.FontSize = 10: Printer.Print " ": Printer.FontBold = False
    '----- Imprimo Final del Ticket
    Printer.Print " CAJA : " + AjustaIzq(DameUsuario(NoUsuarioGLOBAL), 15) + " " + Format(NumeroCAJA, "000")
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.Print " "
    Printer.Print " " + AjustaCentro("GRACIAS POR SU PREFERENCIA", 30)
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub
