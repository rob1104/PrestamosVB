VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBConfiguracionModificacionBaseDatos 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - CONFIGURACION - Modificación de Base de Datos"
   ClientHeight    =   3705
   ClientLeft      =   150
   ClientTop       =   435
   ClientWidth     =   8205
   Icon            =   "SisCasaEmpeño9970.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3705
   ScaleWidth      =   8205
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   2775
      Left            =   0
      TabIndex        =   5
      Top             =   900
      Width           =   8175
      Begin VB.CheckBox Modifica 
         Caption         =   "Modificación de Base de Datos     Versión 4.01.30"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   0
         Top             =   1140
         Width           =   7635
      End
      Begin VB.CheckBox Modifica 
         Caption         =   "Modificación de Base de Datos     Versión 2.05.27"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0C0C0&
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   3
         Top             =   840
         Width           =   4995
      End
      Begin VB.CheckBox Modifica 
         Caption         =   "Modificación de Base de Datos     Versión 2.05.20"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0C0C0&
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   2
         Top             =   540
         Width           =   4995
      End
      Begin VB.CheckBox Modifica 
         Caption         =   "Modificación de Base de Datos     Versión 2.05.08"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0C0C0&
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   4995
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   8205
      _ExtentX        =   14473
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
      Left            =   120
      Top             =   6360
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
            Picture         =   "SisCasaEmpeño9970.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9970.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9970.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9970.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9970.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9970.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9970.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9970.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9970.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9970.frx":24B4
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9970.frx":27CE
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9970.frx":2AE8
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9970.frx":2F3A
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
Attribute VB_Name = "MBConfiguracionModificacionBaseDatos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBConfiguracionModificacionBaseDatos
'   ARCHIVO     : SisCasaEmpeño9970.frm
'   FUNCION     : OPCIONES: BOLETAS: CONFIGURACION: MODIFICACION DE BASE DE DATOS
'   FECHA INICIO: 20-MAY-2012
'   FECHA U.MOD.: 31-ENE-2014
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VVersion As String
Private Sub Mnu_Opciones_Confirmar_Click()
    On Error GoTo ErrorBaseDatos
    If Siono("Desea Realizar la Modificación de la Base de Datos ? ") = True Then
       '----- Establezco Controles
       Modifica(0).Enabled = False
       Modifica(1).Enabled = False
       Modifica(2).Enabled = False
       Modifica(3).Enabled = False
       DoEvents
       '----- Verifico Modificación de la Versión 4.01.30
       If Modifica(3).Value = 1 Then
          VVersion = "4.01.30"
          Select Case PlataformaDATOS
                 Case Is = "ACCESS"
                      '----- Modifico Tabla SICAECatalogoClientes
                      Sql = "ALTER TABLE SICAECatalogoClientes ADD Ocupacion CHAR(60) NOT NULL"
                      SCONEXION.Execute (Sql)
                      '----- Lleno de CEROS Campos Anteriores
                      Sql = "UPDATE SICAECatalogoClientes SET Ocupacion = ' '"
                      SCONEXION.Execute (Sql)
                      '----- Modifico Tabla SICAECatalogoSucursales
                      Sql = "ALTER TABLE SICAECatalogoSucursales ADD MinimoPagoFacil DOUBLE NOT NULL"
                      SCONEXION.Execute (Sql)
                      '----- Lleno de CEROS Campos Anteriores
                      Sql = "UPDATE SICAECatalogoSucursales SET MinimoPagoFacil = 0"
                      SCONEXION.Execute (Sql)
                      '----- Modifico Tabla SICAEBoletas
                      Sql = "ALTER TABLE SICAEBoletas ADD AceptarPagoFacil CHAR(2) NOT NULL"
                      SCONEXION.Execute (Sql)
                      '----- Lleno Campos Anteriores
                      Sql = "UPDATE SICAEBoletas SET AceptarPagoFacil = 'SI' WHERE TipoPrestamo = 'TR' AND Prestamo >= 400 AND NoPromocion = 0 AND Periodo = 30"
                      SCONEXION.Execute (Sql)
                      '----- Lleno Campos Anteriores
                      Sql = "UPDATE SICAEBoletas SET AceptarPagoFacil = 'NO' WHERE TipoPrestamo = 'TR' AND NoPromocion <> 0"
                      SCONEXION.Execute (Sql)
                      '----- Lleno Campos Anteriores
                      Sql = "UPDATE SICAEBoletas SET AceptarPagoFacil = 'NO' WHERE TipoPrestamo = 'TR' AND Periodo <> 30"
                      SCONEXION.Execute (Sql)
                      '----- Lleno Campos Anteriores
                      Sql = "UPDATE SICAEBoletas SET AceptarPagoFacil = 'NO' WHERE TipoPrestamo = 'TR' AND Prestamo < 400"
                      SCONEXION.Execute (Sql)
                      '----- Lleno Campos Anteriores
                      Sql = "UPDATE SICAEBoletas SET AceptarPagoFacil = 'NO' WHERE TipoPrestamo = 'PF'"
                      SCONEXION.Execute (Sql)
                 
                 Case Is = "SQL SERVER"
                      '----- Modifico Tabla SICAECatalogoClientes
                      Sql = "ALTER TABLE SICAECatalogoClientes ADD Ocupacion CHAR(60) NOT NULL DEFAULT (' ')"
                      SCONEXION.Execute (Sql)
                      '----- Modifico Tabla SICAECatalogoSucursales
                      Sql = "ALTER TABLE SICAECatalogoSucursales ADD MinimoPagoFacil DECIMAL(18,2) NOT NULL DEFAULT (0)"
                      SCONEXION.Execute (Sql)
                      '----- Modifico Tabla SICAEBoletas
                      Sql = "ALTER TABLE SICAEBoletas ADD AceptarPagoFacil CHAR(2) NOT NULL DEFAULT ('  ')"
                      SCONEXION.Execute (Sql)
                      '----- Lleno Campos Anteriores
                      Sql = "UPDATE SICAEBoletas SET AceptarPagoFacil = 'SI' WHERE TipoPrestamo = 'TR' AND Prestamo >= 400 AND NoPromocion = 0 AND Periodo = 30"
                      SCONEXION.Execute (Sql)
                      '----- Lleno Campos Anteriores
                      Sql = "UPDATE SICAEBoletas SET AceptarPagoFacil = 'NO' WHERE TipoPrestamo = 'TR' AND NoPromocion <> 0"
                      SCONEXION.Execute (Sql)
                      '----- Lleno Campos Anteriores
                      Sql = "UPDATE SICAEBoletas SET AceptarPagoFacil = 'NO' WHERE TipoPrestamo = 'TR' AND Periodo <> 30"
                      SCONEXION.Execute (Sql)
                      '----- Lleno Campos Anteriores
                      Sql = "UPDATE SICAEBoletas SET AceptarPagoFacil = 'NO' WHERE TipoPrestamo = 'TR' AND Prestamo < 400"
                      SCONEXION.Execute (Sql)
                      '----- Lleno Campos Anteriores
                      Sql = "UPDATE SICAEBoletas SET AceptarPagoFacil = 'NO' WHERE TipoPrestamo = 'PF'"
                      SCONEXION.Execute (Sql)
          End Select
       End If
       '----- Verifico Modificación de la Versión 2.05.08
       If Modifica(0).Value = 1 Then
          VVersion = "2.05.08"
          Select Case PlataformaDATOS
                 Case Is = "ACCESS"
                      '----- Modifico Tabla SICAEBoletas
                      Sql = "ALTER TABLE SICAEBoletas ADD RecuperacionBonificacionExtemporanea DOUBLE NOT NULL"
                      SCONEXION.Execute (Sql)
                      '----- Modifico Tabla SICAEBoletas
                      Sql = "ALTER TABLE SICAEBoletas ADD RecuperacionRecargosExtemporanea DOUBLE NOT NULL"
                      SCONEXION.Execute (Sql)
                      '----- Lleno de CEROS Campos Anteriores
                      Sql = "UPDATE SICAEBoletas SET RecuperacionRecargosExtemporanea = 0, " & _
                                                    "RecuperacionBonificacionExtemporanea = 0"
                      SCONEXION.Execute (Sql)
                 
                 Case Is = "SQL SERVER"
                      '----- Modifico Tabla SICAEBoletas
                      Sql = "ALTER TABLE SICAEBoletas ADD RecuperacionBonificacionExtemporanea DECIMAL(18,2) NOT NULL DEFAULT (0)"
                      SCONEXION.Execute (Sql)
                      '----- Modifico Tabla SICAEBoletas
                      Sql = "ALTER TABLE SICAEBoletas ADD RecuperacionRecargosExtemporanea DECIMAL(18,2) NOT NULL DEFAULT (0)"
                      SCONEXION.Execute (Sql)
          End Select
       End If
       '----- Verifico Modificación de la Versión 2.05.20
       If Modifica(1).Value = 1 Then
          VVersion = "2.05.20"
          Select Case PlataformaDATOS
                 Case Is = "ACCESS"
                      '----- Modifico Tabla SICAEBoletasRecuperadas
                      Sql = "ALTER TABLE SICAEBoletasRecuperadas ADD Penalizacion DOUBLE NOT NULL"
                      SCONEXION.Execute (Sql)
                      '----- Lleno de CEROS Campos Anteriores
                      Sql = "UPDATE SICAEBoletasRecuperadas SET Penalizacion = 0"
                      SCONEXION.Execute (Sql)
                 
                 Case Is = "SQL SERVER"
                      '----- Modifico Tabla SICAEBoletasRecuperadas
                      Sql = "ALTER TABLE SICAEBoletasRecuperadas ADD Penalizacion DECIMAL(18,2) NOT NULL DEFAULT (0)"
                      SCONEXION.Execute (Sql)
          End Select
       End If
       '----- Verifico Modificación de la Versión 2.05.27
       If Modifica(2).Value = 1 Then
          VVersion = "2.05.27"
          Select Case PlataformaDATOS
                 Case Is = "ACCESS"
                      '----- Modifico Tabla SICAEBoletas
                      Sql = "ALTER TABLE SICAEBoletas ADD RecuperacionPenalizacionExtemporanea DOUBLE NOT NULL"
                      SCONEXION.Execute (Sql)
                      '----- Lleno de CEROS Campos Anteriores
                      Sql = "UPDATE SICAEBoletas SET RecuperacionPenalizacionExtemporanea = 0"
                      SCONEXION.Execute (Sql)
                 
                 Case Is = "SQL SERVER"
                      '----- Modifico Tabla SICAEBoletas
                      Sql = "ALTER TABLE SICAEBoletas ADD RecuperacionPenalizacionExtemporanea DECIMAL(18,2) NOT NULL DEFAULT (0)"
                      SCONEXION.Execute (Sql)
          End Select
       End If
    End If
    Unload Me
    Exit Sub
ErrorBaseDatos:
    If Err.Number = -2147217887 Or Err.Number = -2147217900 Then
       Resume Next
    End If
    Mensaje "ERROR: " & Err.Number & Salto & "DESCRIPCION: " & Err.Description
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    Close
    End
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
