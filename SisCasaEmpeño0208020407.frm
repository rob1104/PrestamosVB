VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBReportesOperativosCotizacionOro 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Operativos: Cotización de Oro"
   ClientHeight    =   1365
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   9990
   Icon            =   "SisCasaEmpeño0208020407.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1365
   ScaleWidth      =   9990
   StartUpPosition =   1  'CenterOwner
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
      ScaleWidth      =   9795
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   960
      Width           =   9855
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9990
      _ExtentX        =   17621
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
            Picture         =   "SisCasaEmpeño0208020407.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020407.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020407.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020407.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020407.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020407.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020407.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020407.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020407.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020407.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020407.frx":2EC6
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
Attribute VB_Name = "MBReportesOperativosCotizacionOro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBReportesOperativosCotizacionOro
'   ARCHIVO     : SisCasaEmpeño0208020407.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: OPERATIVOS: COTIZACION DE ORO
'   FECHA INICIO: 07-MAY-2011
'   FECHA U.MOD.: 08-AGO-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Form_Unload(Cancel As Integer)
    If SwSALIR <> 0 Then
       Cancel = True
    End If
End Sub
Private Sub Mnu_Opciones_Imprimir_Click()
    '----- Establezco Controles
    Mnu_Opciones.Enabled = False
    Toolbar1.Buttons(1).Enabled = False
    Toolbar1.Buttons(2).Enabled = False
    Screen.MousePointer = 11
    SwSALIR = 1
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM CatalogoCotizacionOroBUFFER")
    '----- Selecciono Datos
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECotizacionOro WHERE SysKey = 1"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "COTIZACION ORO  ", Avance, Contador / Registros, True
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO CatalogoCotizacionOroBUFFER(NoCotizacion, Nombre, Valor01, Valor02, Valor03, Valor04) " & _
                   "VALUES(1, '8 KILATES', " & D1!CG8K1 & ", " & D1!CG8K2 & ", " & D1!CG8K3 & ", " & D1!CG8K4 & ")"
             SBUFFER.Execute (Sql)
             Sql = "INSERT INTO CatalogoCotizacionOroBUFFER(NoCotizacion, Nombre, Valor01, Valor02, Valor03, Valor04) " & _
                   "VALUES(2, '10 KILATES', " & D1!CG10K1 & ", " & D1!CG10K2 & ", " & D1!CG10K3 & ", " & D1!CG10K4 & ")"
             SBUFFER.Execute (Sql)
             Sql = "INSERT INTO CatalogoCotizacionOroBUFFER(NoCotizacion, Nombre, Valor01, Valor02, Valor03, Valor04) " & _
                   "VALUES(3, '14 KILATES', " & D1!CG14K1 & ", " & D1!CG14K2 & ", " & D1!CG14K3 & ", " & D1!CG14K4 & ")"
             SBUFFER.Execute (Sql)
             Sql = "INSERT INTO CatalogoCotizacionOroBUFFER(NoCotizacion, Nombre, Valor01, Valor02, Valor03, Valor04) " & _
                   "VALUES(4, '18 KILATES', " & D1!CG18K1 & ", " & D1!CG18K2 & ", " & D1!CG18K3 & ", " & D1!CG18K4 & ")"
             SBUFFER.Execute (Sql)
             Sql = "INSERT INTO CatalogoCotizacionOroBUFFER(NoCotizacion, Nombre, Valor01, Valor02, Valor03, Valor04) " & _
                   "VALUES(5, '21 KILATES', " & D1!CG21K1 & ", " & D1!CG21K2 & ", " & D1!CG21K3 & ", " & D1!CG21K4 & ")"
             SBUFFER.Execute (Sql)
             Sql = "INSERT INTO CatalogoCotizacionOroBUFFER(NoCotizacion, Nombre, Valor01, Valor02, Valor03, Valor04) " & _
                   "VALUES(6, 'ORO FINO', " & D1!CGOroFino1 & ", " & D1!CGOroFino2 & ", " & D1!CGOroFino3 & ", " & D1!CGOroFino4 & ")"
             SBUFFER.Execute (Sql)
             Sql = "INSERT INTO CatalogoCotizacionOroBUFFER(NoCotizacion, Nombre, Valor01, Valor02, Valor03, Valor04) " & _
                   "VALUES(7, 'MEDALLA', " & D1!CGMedalla1 & ", " & D1!CGMedalla2 & ", " & D1!CGMedalla3 & ", " & D1!CGMedalla4 & ")"
             SBUFFER.Execute (Sql)
             Sql = "INSERT INTO CatalogoCotizacionOroBUFFER(NoCotizacion, Nombre, Valor01, Valor02, Valor03, Valor04) " & _
                   "VALUES(8, 'MONEDA 2 PESOS', " & D1!CM21 & ", " & D1!CM22 & ", " & D1!CM23 & ", " & D1!CM24 & ")"
             SBUFFER.Execute (Sql)
             Sql = "INSERT INTO CatalogoCotizacionOroBUFFER(NoCotizacion, Nombre, Valor01, Valor02, Valor03, Valor04) " & _
                   "VALUES(9, 'MONEDA 2.5 PESOS', " & D1!CM251 & ", " & D1!CM252 & ", " & D1!CM253 & ", " & D1!CM254 & ")"
             SBUFFER.Execute (Sql)
             Sql = "INSERT INTO CatalogoCotizacionOroBUFFER(NoCotizacion, Nombre, Valor01, Valor02, Valor03, Valor04) " & _
                   "VALUES(10, 'MONEDA 5 PESOS', " & D1!CM51 & ", " & D1!CM52 & ", " & D1!CM53 & ", " & D1!CM54 & ")"
             SBUFFER.Execute (Sql)
             Sql = "INSERT INTO CatalogoCotizacionOroBUFFER(NoCotizacion, Nombre, Valor01, Valor02, Valor03, Valor04) " & _
                   "VALUES(11, 'MONEDA 10 PESOS', " & D1!CM101 & ", " & D1!CM102 & ", " & D1!CM103 & ", " & D1!CM104 & ")"
             SBUFFER.Execute (Sql)
             Sql = "INSERT INTO CatalogoCotizacionOroBUFFER(NoCotizacion, Nombre, Valor01, Valor02, Valor03, Valor04) " & _
                   "VALUES(12, 'MONEDA 20 PESOS', " & D1!CM201 & ", " & D1!CM202 & ", " & D1!CM203 & ", " & D1!CM204 & ")"
             SBUFFER.Execute (Sql)
             Sql = "INSERT INTO CatalogoCotizacionOroBUFFER(NoCotizacion, Nombre, Valor01, Valor02, Valor03, Valor04) " & _
                   "VALUES(13, 'MONEDA 50 PESOS', " & D1!CM501 & ", " & D1!CM502 & ", " & D1!CM503 & ", " & D1!CM504 & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    Screen.MousePointer = 0
    '----- Verifico si hay datos que Imprimir
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM CatalogoCotizacionOroBUFFER"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = True Then
       Mnu_Opciones.Enabled = True
       Toolbar1.Buttons(1).Enabled = True
       Toolbar1.Buttons(2).Enabled = True
       SwSALIR = 0
       MensajeError "NO hay Datos que Imprimir"
       D2.Close
       Exit Sub
    End If
    D2.Close
    '----- Cotización del Oro
    Screen.MousePointer = 0
    SCRParametro = "": SCROrden = 0
    VCRParametros = 7
    VCRReporte = "Sicae0208020407.RPT"
    TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
    TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
    TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
    TCRParametros(4) = "Nombre": CRParametros(4) = "COTIZACION DE ORO"
    TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
    TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
    TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
    '----- Ejecuto Reporte
    MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: COTIZACION DE ORO"
    MBReporteGeneral.Show 1
    '----- Restablezco Controles
    Avance.Cls
    Mnu_Opciones.Enabled = True
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    SwSALIR = 0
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

