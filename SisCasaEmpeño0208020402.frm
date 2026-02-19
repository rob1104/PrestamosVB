VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBReportesOperativosVencimientosBoletas 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Operativos: Vencimientos de Boletas"
   ClientHeight    =   2145
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   7320
   Icon            =   "SisCasaEmpeño0208020402.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2145
   ScaleWidth      =   7320
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   795
      Left            =   60
      TabIndex        =   4
      Top             =   900
      Width           =   7215
      Begin VB.ComboBox VMes 
         Height          =   315
         Left            =   1680
         TabIndex        =   1
         Top             =   300
         Width           =   2655
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   0
         Left            =   600
         TabIndex        =   0
         Top             =   300
         Width           =   495
      End
      Begin VB.Label Label1 
         Caption         =   "Mes:"
         Height          =   195
         Left            =   1260
         TabIndex        =   6
         Top             =   360
         Width           =   915
      End
      Begin VB.Label Label4 
         Caption         =   "Año:"
         Height          =   195
         Left            =   180
         TabIndex        =   5
         Top             =   360
         Width           =   1095
      End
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
      Left            =   60
      ScaleHeight     =   315
      ScaleWidth      =   7155
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   1740
      Width           =   7215
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   7320
      _ExtentX        =   12912
      _ExtentY        =   1588
      ButtonWidth     =   3440
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "         F6 Confirmar         "
            Object.ToolTipText     =   "Imprimir Reporte"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   11
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   2400
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   11
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020402.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020402.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020402.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020402.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020402.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020402.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020402.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020402.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020402.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020402.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020402.frx":2EC6
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu Mnu_Opciones 
      Caption         =   "&Opciones"
      Begin VB.Menu Mnu_Opciones_Imprimir 
         Caption         =   "Confirmar"
         Shortcut        =   {F6}
      End
      Begin VB.Menu Mnu_Opciones_Salir 
         Caption         =   "Salir"
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MBReportesOperativosVencimientosBoletas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBReportesOperativosVencimientosBoletas
'   ARCHIVO     : SisCasaEmpeño0208020402.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: OPERATIVOS: VENCIMIENTOS DE BOLETAS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VCantidadFijos As Long
Dim VCantidadTradicional As Long
Dim VFecha As String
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
       KeyAscii = 0
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Form_Load()
    '----- Cargo Meses
    VMes.AddItem "01: ENERO"
    VMes.AddItem "02: FEBRERO"
    VMes.AddItem "03: MARZO"
    VMes.AddItem "04: ABRIL"
    VMes.AddItem "05: MAYO"
    VMes.AddItem "06: JUNIO"
    VMes.AddItem "07: JULIO"
    VMes.AddItem "08: AGOSTO"
    VMes.AddItem "09: SEPTIEMBRE"
    VMes.AddItem "10: OCTUBRE"
    VMes.AddItem "11: NOVIEMBRE"
    VMes.AddItem "12: DICIEMBRE"
    VMes.ListIndex = Month(FechaSISTEMA) - 1
    '----- Defino Longitud de Campos
    Campo(0).MaxLength = 4
    '----- Defino Año por Default de la Fecha del Sistema
    Campo(0).Text = Year(FechaSISTEMA)
End Sub
Private Sub Form_Unload(Cancel As Integer)
    If SwSALIR <> 0 Then
       Cancel = True
    End If
End Sub
Private Sub Mnu_Opciones_Imprimir_Click()
    '----- Valido el Año
    If Val(Campo(0).Text) = 0 Then
       MensajeError "Año Inválido"
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Establezco Controles
    Mnu_Opciones.Enabled = False
    Toolbar1.Buttons(1).Enabled = False
    Toolbar1.Buttons(2).Enabled = False
    Campo(0).Enabled = False
    VMes.Enabled = False
    DoEvents
    Campo(0).BackColor = WHITE
    Screen.MousePointer = 11
    SwSALIR = 1
    '----- Elimino BUFFER
    SBUFFER.Execute ("DELETE FROM ReporteVencimientoBoletaBUFFER")
    '----- Selecciono Todos los Folios Vigentes
    Contador = 0
    For Registros = 1 To DiasMeses(Val(Left(VMes.Text, 2)))
        '----- Barra de Avance
        Contador = Contador + 1
        UpdateStatus NARANJA, "VENCIMIENTOS BOLETAS  ", Avance, Contador / Registros, True
        '----- Construyo Fecha
        VFecha = Format(Registros, "00") + "/" + Format(Left(VMes.Text, 2), "00") + "/" + Format(Campo(0).Text, "0000")
        '----- Obtengo Boletas Vencidas de Pagos
        VCantidadFijos = 0
        VCantidadTradicional = DameVencimientosTradicional(NoSucursalGLOBAL, Val(Campo(0).Text), Val(Left(VMes.Text, 2)), Registros)
        '----- Inserto Datos en el Buffer de Impresión
        If VCantidadTradicional <> 0 Then
           Sql = "INSERT INTO ReporteVencimientoBoletaBUFFER(Anio, Mes, Dia, DMes, Fecha, DFecha, CantidadFijos, CantidadTradicional) " & _
                 "VALUES(" & Val(Campo(0).Text) & ", " & Val(Left(VMes.Text, 2)) & ", " & Registros & ", '" & Trim(Mid(VMes.Text, 5, 15)) & "', '" & Format(VFecha, "yyyymmdd") & "', '" & Format(VFecha, "dd-mmm-yyyy") & "', " & VCantidadFijos & ", " & VCantidadTradicional & ")"
           SBUFFER.Execute (Sql)
        End If
    Next Registros
    Screen.MousePointer = 0
    '----- Verifico si hay Datos que Imprimir
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM ReporteVencimientoBoletaBUFFER ORDER BY Anio, Mes"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Vencimientos de Boletas
       Screen.MousePointer = 0
       SCRParametro = "": SCROrden = 0
       VCRParametros = 9
       VCRReporte = "Sicae0208020402.RPT"
       TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
       TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
       TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
       TCRParametros(4) = "Nombre": CRParametros(4) = "VENCIMIENTOS DE BOLETAS"
       TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
       TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
       TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
       TCRParametros(8) = "Mes": CRParametros(8) = Trim(Mid(VMes.Text, 5, 15))
       TCRParametros(9) = "Anio": CRParametros(9) = Campo(0).Text
       '----- Ejecuto Reporte
       MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: VENCIMIENTOS DE BOLETAS"
       MBReporteGeneral.Show 1
    Else
       MensajeError "No hay Datos para Imprimir"
    End If
    '----- Restablezco Controles
    Avance.Cls
    Mnu_Opciones.Enabled = True
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    Campo(0).Enabled = True
    VMes.Enabled = True
    SwSALIR = 0
    Campo(0).SetFocus
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    Unload Me
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Imprimir Reporte
                Mnu_Opciones_Imprimir_Click
           Case Is = 2  '----- Salir
                Mnu_Opciones_Salir_Click
    End Select
End Sub
Function DameVencimientosTradicional(S As Integer, A As Integer, M As Integer, D As Long) As Long
    Set D0 = New ADODB.Recordset
    '----- Obtengo Cantidad de Boletas Vencidas para Tradicional
    Sql = "SELECT COUNT(Folio) AS Cantidad FROM SICAEBoletasTradicional WHERE NoSucursal = " & S & " AND " & _
                                                                             "Estatus = 'PE' AND " & _
                                                                             "Mid(FechaVencimiento, 1, 4) = " & A & " AND " & _
                                                                             "Mid(FechaVencimiento, 5, 2) = " & M & " AND " & _
                                                                             "Mid(FechaVencimiento, 7, 2) = " & D
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       DameVencimientosTradicional = IIf(IsNull(D0!Cantidad), 0, D0!Cantidad)
    Else
       DameVencimientosTradicional = 0
    End If
    D0.Close
End Function

