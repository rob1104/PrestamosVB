VERSION 5.00
Object = "{8767A745-088E-4CA6-8594-073D6D2DE57A}#9.2#0"; "crviewer9.dll"
Begin VB.Form MBReporteGeneral 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   8310
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11070
   Icon            =   "SisCasaEmpeño9912.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   8310
   ScaleWidth      =   11070
   StartUpPosition =   1  'CenterOwner
   WindowState     =   2  'Maximized
   Begin VB.Frame FImpresora 
      Height          =   1155
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   11055
      Begin VB.CommandButton Salir 
         Caption         =   "&Salir del Reporte"
         Height          =   795
         Left            =   120
         Picture         =   "SisCasaEmpeño9912.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   240
         Width           =   1635
      End
      Begin VB.CommandButton CambiarImpresora 
         Caption         =   "&Cambiar Impresora"
         Height          =   795
         Left            =   1800
         Picture         =   "SisCasaEmpeño9912.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   240
         Width           =   1635
      End
      Begin VB.Label Impresora 
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   795
         Left            =   3480
         TabIndex        =   3
         Top             =   240
         Width           =   7455
      End
   End
   Begin CRVIEWER9LibCtl.CRViewer9 NewCrystal 
      Height          =   7095
      Left            =   0
      TabIndex        =   0
      Top             =   1200
      Width           =   11055
      lastProp        =   500
      _cx             =   19500
      _cy             =   12515
      DisplayGroupTree=   0   'False
      DisplayToolbar  =   -1  'True
      EnableGroupTree =   0   'False
      EnableNavigationControls=   -1  'True
      EnableStopButton=   -1  'True
      EnablePrintButton=   -1  'True
      EnableZoomControl=   -1  'True
      EnableCloseButton=   0   'False
      EnableProgressControl=   -1  'True
      EnableSearchControl=   -1  'True
      EnableRefreshButton=   0   'False
      EnableDrillDown =   0   'False
      EnableAnimationControl=   0   'False
      EnableSelectExpertButton=   0   'False
      EnableToolbar   =   -1  'True
      DisplayBorder   =   -1  'True
      DisplayTabs     =   -1  'True
      DisplayBackgroundEdge=   -1  'True
      SelectionFormula=   ""
      EnablePopupMenu =   0   'False
      EnableExportButton=   -1  'True
      EnableSearchExpertButton=   0   'False
      EnableHelpButton=   0   'False
      LaunchHTTPHyperlinksInNewBrowser=   -1  'True
   End
End
Attribute VB_Name = "MBReporteGeneral"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBReporteGeneral
'   ARCHIVO     : SisCasaEmpeño9914.frm
'   FUNCION     : OPCIONES: BOLETAS: BASE DE TODOS LOS REPORTES DE CRYSTAL REPORT 9
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim crApp As New CRAXDRT.Application
Dim crReport As New CRAXDRT.Report
Dim crFormulaFields As CRAXDRT.FormulaFieldDefinitions
Dim IParam As Integer
Dim SwERROR As Integer
Dim SwInicio As Integer
Dim lhWnd As Long
Dim gsOrientation As Variant
Dim gsPrinterDriver As Variant
Dim gsPrinterName As Variant
Dim gsPortName As Variant
Dim gsPaperSize As Variant
Dim GVCRReporte As String
Dim xPrint As Printer
Private Sub CambiarImpresora_Click()
    '----- Cambio de Impresora
    crReport.PrinterSetup lhWnd
    gsOrientation = crReport.PaperOrientation
    Printer.Orientation = crReport.PaperOrientation
    crReport.SelectPrinter crReport.DriverName, crReport.PrinterName, crReport.PortName
    gsPrinterName = crReport.PrinterName
    gsPrinterDriver = crReport.DriverName
    gsPortName = crReport.PortName
    crReport.PaperOrientation = gsOrientation
    '----- Refresco Reporte
    NewCrystal.ReportSource = crReport
    NewCrystal.ViewReport
    If Len(Trim(gsPrinterName)) = 0 Then
       Impresora.Caption = ImpresoraPredeterminada
    Else
       Impresora.Caption = gsPrinterName
    End If
    Impresora.Refresh
End Sub

Private Sub Form_Activate()
    If SwInicio = 0 Then
       SwInicio = 1
       '----- Valido que el Reporte se encuentre en el Directorio Correcto
       If SwERROR = 1 Then
          MensajeError "El Reporte: " & VCRReporte & Salto & "No puede ser Localizado"
          SwERROR = 0
          Unload Me
          Exit Sub
       End If
       '----- Despliego Reporte
       NewCrystal.ReportSource = crReport
       NewCrystal.ViewReport
    End If
End Sub
Private Sub Form_Load()
    On Error GoTo ErrorCarga
    SwERROR = 0
    SwInicio = 0
    Impresora.Caption = ImpresoraPredeterminada
    '----- Localizo Reporte
    GVCRReporte = RutaREPORTES + VCRReporte
    '----- Defino Reporte
    Set crReport = crApp.OpenReport(GVCRReporte, 1)
    Set crFormulaFields = crReport.FormulaFields
    '----- Parámetros del Reporte
    For IParam = 1 To VCRParametros
        crFormulaFields.GetItemByName(TCRParametros(IParam)).Text = "'" & CRParametros(IParam) & "'"
    Next IParam
    '----- Ordeno Campos
    If Vacio(SCRParametro) = "N" Then
       crReport.RecordSortFields.Add crReport.Database.Tables(1).Fields.GetItemByName(SCRParametro), SCROrden
    End If
    Exit Sub
ErrorCarga:
    If Err.Number = -2147206461 Then
       SwERROR = 1
       Exit Sub
    End If
    Mensaje "ERROR: " & Err.Number & Salto & "DESCRIPCION: " & Err.Description
End Sub
Private Sub Form_Resize()
    '----- Cambio Tamaño del Viewer
    NewCrystal.Top = 1260
    NewCrystal.Left = 0
    NewCrystal.height = ScaleHeight - FImpresora.height - 100
    NewCrystal.width = ScaleWidth
    FImpresora.Top = 0
    FImpresora.Left = 0
    FImpresora.width = ScaleWidth
    Impresora.width = FImpresora.width - CambiarImpresora.width - Salir.width - 250
End Sub
Private Sub Form_Unload(Cancel As Integer)
    '----- Salida del Reporte
    Set crApp = Nothing
    Set crReport = Nothing
    Set crFormulaFields = Nothing
End Sub
Private Sub Salir_Click()
    '----- Salir del Reporte
    Unload Me
End Sub
