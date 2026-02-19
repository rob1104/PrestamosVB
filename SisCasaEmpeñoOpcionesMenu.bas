Attribute VB_Name = "Module4"
'********************************************************************************************
'
'   FORMA       : Module4
'   ARCHIVO     : SisCasaEmpeñoOpcionesMenu.frm
'   FUNCION     : OCIONES DEL MENU PRINCIPAL
'   FECHA INICIO: 21-ENE-2014
'   FECHA U.MOD.: 19-FEB-2014
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Sub VerificaOpcionesSistemas()
    '----- Verifico si ya existen de alta las Opciones de Sistemas
    Set D5 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoOpcionesSistemas WHERE Sistema = 1"
    D5.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D5, "") = True Then
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 00, 00, 00, 00, 'OPCIONES:', 'S', 'S', 'S', 'S', 'S', 'S', 'S', 'S', 'S', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 01, 00, 00, 00, '   01. PRESTAMOS TRADICIONAL', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 02, 00, 00, 00, '   02. PRESTAMOS DE PAGOS', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 03, 00, 00, 00, '   03. MOVIMIENTOS DE TRADICIONAL', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 04, 00, 00, 00, '   04. MOVIMIENTOS DE PAGOS', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 05, 00, 00, 00, '   05. DOLARES', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 06, 00, 00, 00, '   06. VENTAS DE JOYERIA', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 07, 00, 00, 00, '   07. VENTAS DE ELECTRONICOS', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 00, 00, 00, '   08. MODULO DE BOLETAS', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 00, 00, '       01. UTILERIAS', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 01, 00, '           01. FOLIOS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 01, 01, '               01. COPIAR UN NUEVO FOLIO', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 01, 02, '               02. INCREMENTAR NUEVO FOLIO', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 02, 00, '           02. PLAZOS', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 02, 01, '               01. CAPTURA', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 02, 02, '               02. CANCELACION', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 02, 03, '               03. VERIFICAR PLAZOS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 02, 04, '               04. CAMBIO DE USUARIOS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 02, 05, '               05. REIMPRESION DE PLAZOS', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 03, 00, '           03. ADJUDICACION', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 03, 01, '               01. MANUAL', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 03, 02, '               02. AUTOMATICA', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 03, 03, '               03. HABILITACION', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 03, 04, '               04. RECUPERACION DE ADJUDICADAS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 03, 05, '               05. CANCELACION DE RECUPERACION', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 03, 06, '               06. HABILITACION DE SEPARADO', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 03, 07, '               07. EXTEMPORANEAS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 03, 08, '               08. CANCELACION DE EXTEMPORANEAS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 03, 09, '               09. PROVEEDORES DE ADJUDICACIONES', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 03, 10, '               10. RECUPERACION DE EXTEMPORANEAS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 04, 00, '           04. FLUJO DE CAJA', 'S', 'S', 'S', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 04, 01, '               01. MONEDA NACIONAL', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 04, 02, '               02. DOLARES', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 04, 03, '               03. ENTRADAS A CAJA', 'N', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 04, 04, '               04. SALIDAS DE CAJA', 'N', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 04, 05, '               05. CATALOGO DE CONCEPTOS DE FLUJO DE CAJA', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 04, 06, '               06. GASTOS GENERALES', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 04, 07, '               07. CANCELACION DE GASTOS POR COMPROBAR', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 04, 08, '               08. ENTRADA A INVENTARIO DE BILLETE/MONEDA', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 04, 09, '               09. SALIDA DE INVENTARIO DE BILLETE/MONEDA', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 04, 10, '               10. PAGOS MULTIPLES', 'N', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 05, 00, '           05. CORRECCIONES', 'N', 'S', 'S', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 05, 01, '               01. USUARIOS DE BOLETAS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 05, 02, '               02. USUARIOS DE DOLARES', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'N')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 05, 03, '               03. USUARIOS DE REPORTES DE EXTRAVIO', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 05, 04, '               04. BOLETAS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 05, 05, '               05. USUARIOS DE NOTAS DE CREDITO', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 05, 06, '               06. USUARIOS DE CAMBIO DE PLAN EN PAGOS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 05, 07, '               07. PAGO FACIL EXPRESS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 06, 00, '           06. CANCELACIONES', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 06, 01, '               01. MOVIMIENTOS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 06, 02, '               02. BOLETAS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 06, 03, '               03. REPORTES DE EXTRAVIO', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 06, 04, '               04. FLUJO DE MONEDA NACIONAL', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 06, 05, '               05. FLUJO DE DOLARES', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 06, 06, '               06. FLUJO DE ENTRADAS A CAJA', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 06, 07, '               07. FLUJO DE SALIDAS DE CAJA', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 06, 08, '               08. DOLARES', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 06, 09, '               09. MOVIMIENTOS ESPECIALES TRADICIONAL', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 06, 10, '               10. MOVIMIENTOS ESPECIALES PAGOS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 06, 11, '               11. CANCELACION DE BOLETAS RECUPERADAS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 06, 12, '               12. FLUJO DE GASTOS GENERALES', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 06, 13, '               13. NOTAS DE CREDITO', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 06, 14, '               14. ABONITOS APLICADOS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 06, 15, '               15. ABONITOS NO APLICADOS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 07, 00, '           07. REIMPRESION DE TICKETS', 'S', 'S', 'S', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 07, 01, '               01. MOVIMIENTOS TRADICIONAL', 'S', 'S', 'S', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 07, 02, '               02. DOLARES', 'S', 'S', 'S', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'N')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 07, 03, '               03. REPORTES DE ESTRAVIO', 'S', 'S', 'S', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 07, 04, '               04. FLUJO DE MONEDA NACIONAL', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 07, 05, '               05. FLUJO DE DOLARES', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 07, 06, '               06. FLUJO DE ENTRADAS A CAJA', 'S', 'S', 'S', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 07, 07, '               07. FLUJO DE SALIDAS DE CAJA', 'S', 'S', 'S', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 07, 08, '               08. IDENTIFICACION DE APARATOS', 'S', 'S', 'S', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 07, 09, '               09. MOVIMIENTOS TRADICIONAL', 'S', 'S', 'S', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 07, 10, '               10. NOTAS DE CREDITO', 'S', 'S', 'S', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 07, 11, '               11. VENCIMIENTOS DE BOLETAS DE PAGOS', 'S', 'S', 'S', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 07, 12, '               12. FLUJO DE GASTOS GENERALES', 'S', 'S', 'S', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 07, 13, '               13. COMPRA DE ORO, PLATA Y APARATOS', 'S', 'S', 'S', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 07, 14, '               14. PRESTAMO TRADICIONAL', 'S', 'S', 'S', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 07, 15, '               15. ABONITOS', 'S', 'S', 'S', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 07, 16, '               16. EXTEMPORANEAS RECUPERADAS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 07, 17, '               17. ADJUDICADAS RECUPERADAS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 08, 00, '           08. PROCESOS', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 08, 01, '               01. REPORTES DE EXTRAVIO', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 08, 02, '               02. HISTORIAL DEL CLIENTE', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 08, 03, '               03. PERFILES DE USUARIO', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 08, 04, '               04. BLOQUEO DE BOLETAS', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 08, 05, '               05. SALDOS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 08, 06, '               06. NOTAS DE CREDITO', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 08, 07, '               07. CIERRE DIARIO', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 08, 08, '               08. CLIENTES BOLETINADOS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 09, 00, '           09. CHEQUES DE LA FEDERACION', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 09, 01, '               01. CAPTURA', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 09, 02, '               02. LISTADO DE CHEQUES', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 09, 03, '               03. CANCELACION', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 01, 09, 04, '               04. REIMPRESION DE TICKET', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 00, 00, '        02. REPORTES', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 01, 00, '           01. DIARIOS', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 01, 01, '               01. MOVIMIENTOS', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 01, 02, '               02. FLUJO DE CAJA', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 01, 03, '               03. CARTERA', 'N', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 01, 04, '               04. PLAZOS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 01, 05, '               05. REPORTES DE EXTRAVIO', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 01, 06, '               06. CARTERA ACUMULADA', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 01, 07, '               07. CARTERA POR CATEGORIA', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 01, 08, '               08. GASTOS GENERALES PENDIENTES DE PAGO', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 01, 09, '               09. RESUMEN DE MOVIMIENTOS POR CAJA', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 01, 10, '               10. RELACION DE PAGOS PARA DEPOSITO', 'N', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 01, 11, '               11. RELACION DE REFRENDO PARA DEPOSITO', 'N', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 01, 12, '               12. RELACION DE BOLETAS DIARIAS', 'N', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 01, 13, '               13. INVENTARIO DE CARTERA POR BOLETA', 'N', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 01, 14, '               14. SALDOS DE BOLETAS', 'N', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 01, 15, '               15. ENTRADAS DE PRESTAMOS POR PAGAR', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 01, 16, '               16. MOVIMIENTOS EN EXCEL', 'N', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 01, 17, '               17. PRESTAMOS VIGENTES POR USUARIO', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 01, 18, '               18. RELACION DE BONIFICACIONES', 'N', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 01, 19, '               19. RELACION DE ABONITOS NO APLICADOS', 'N', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 01, 20, '               20. GASTOS REALIZADOS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 01, 21, '               21. ACUMULADO DE CLIENTES', 'N', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 01, 22, '               22. PRESTAMOS NUEVOS POR TIPO DE PRESTAMO', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 01, 23, '               23. BOLETAS EXTEMPORANEAS POR TIPO DE PRESTAMO', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 02, 00, '           02. ADJUDICACION', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 02, 01, '               01. ADJUDICACIONES', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 02, 02, '               02. BOLETAS VENCIDAS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 02, 03, '               03. EXTEMPORANEAS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 02, 04, '               04. FACTURAS DE ADJUDICACIONES', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 02, 05, '               05. EXTEMPORANEAS RECUPERADAS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 02, 06, '               06. ADJUDICACIONES Y EXTEMPORANEAS CON PRECIO DE VENTA', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 03, 00, '           03. AUDITORIA', 'N', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 03, 01, '               01. INVENTARIO DESGLOSADO', 'N', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 03, 02, '               02. HISTORIAL DEL CLIENTE', 'N', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 03, 03, '               03. PRESTAMOS MAYORES', 'N', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 03, 04, '               04. BOLETAS VIGENTES CON COTIZACION', 'N', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 03, 05, '               05. LIQUIDACIONES', 'N', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 03, 06, '               06. TASA PREFERENCIAL', 'N', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 03, 07, '               07. LISTADO DE PRESTAMOS PARA AUDITORIA', 'N', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 03, 08, '               08. BOLETAS ADJUDICADAS Y EXTEMPORANEAS CON HISTORIAL', 'N', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 04, 00, '           04. OPERATIVOS', 'N', 'N', 'N', 'S', 'S', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 04, 01, '               01. INVENTARIO DE BOLETAS', 'N', 'N', 'N', 'S', 'S', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 04, 02, '               02. VENCIMIENTOS DE BOLETAS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 04, 03, '               03. CAPITAL REFRENDADO', 'N', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 04, 04, '               04. CALCULO DE UTILIDAD CAMBIARIA', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 04, 05, '               05. PROMOCIONES POR BOLETA', 'N', 'N', 'N', 'S', 'S', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 04, 06, '               06. PROMOCIONES POR USUARIO', 'N', 'N', 'N', 'S', 'S', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 04, 07, '               07. COTIZACION ORO', 'N', 'N', 'N', 'S', 'S', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 02, 04, 08, '               08. COTIZACION PLATA', 'N', 'N', 'N', 'S', 'S', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 03, 00, 00, '       03. CATALOGOS', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 03, 01, 00, '           01. USUARIOS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 03, 02, 00, '           02. DIAS FESTIVOS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 03, 03, 00, '           03. CLIENTES', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 03, 04, 00, '           04. CONFIGURACION DE PARAMETROS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 03, 05, 00, '           05. COTIZACION DE ORO', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 03, 06, 00, '           06. CLASIFICACION DE APARATOS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 03, 07, 00, '           07. COTIZACION DE DOLARES', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 03, 08, 00, '           08. SUCURSALES', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 03, 09, 00, '           09. SOCIOS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 03, 10, 00, '           10. PROMOCIONES', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 03, 11, 00, '           11. COTIZACION DE PLATA', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 08, 03, 12, 00, '           12. CAJAS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 09, 00, 00, 00, '   09. MODULO DE VENTAS DE JOYERIA', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 09, 01, 00, 00, '       01. UTILERIAS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 09, 01, 01, 00, '           01. ENTRADAS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 09, 01, 02, 00, '           02. SALIDAS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 09, 01, 03, 00, '           03. INVENTARIO FISICO', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 09, 01, 04, 00, '           04. RESTAURACION DE INVENTARIO', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 09, 01, 05, 00, '           05. CANCELACION', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 09, 01, 06, 00, '           06. CORRECCION DE USUARIOS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 09, 01, 07, 00, '           07. REIMPRESION DE TICKETS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 09, 01, 08, 00, '           08. HISTORIAL', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 09, 02, 00, 00, '       02. REPORTES', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 09, 02, 01, 00, '           01. VENTAS DE JOYERIA', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 09, 02, 01, 01, '               01. VENTAS POR CATEGORIA Y CLASIFICACION', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 09, 02, 01, 02, '               02. VENTAS POR VENDEDOR', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 09, 02, 01, 03, '               03. INVENTARIO REAL', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 09, 02, 01, 04, '               04. INVENTARIO REAL CONTRA FISICO', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 09, 02, 01, 05, '               05. ENTRADAS A INVENTARIO', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 09, 02, 01, 06, '               06. SALIDAS DE INVENTARIO', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 09, 03, 00, 00, '       03. CATALOGOS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 09, 03, 01, 00, '           01. CATEGORIAS DE VENTAS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 09, 03, 02, 00, '           02. CLASIFICACIONES DE VENTAS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 09, 03, 03, 00, '           03. COTIZACION DE VENTAS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 09, 03, 04, 00, '           04. VENDEDORES', 'N', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 00, 00, 00, '   10. MODULO DE VENTAS DE ELECTRONICOS', 'S', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'S', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 01, 00, 00, '       01. ENTRADAS A INVENTARIO', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 02, 00, 00, '       02. SALIDAS DE INVENTARIO', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 03, 00, 00, '       03. DEVOLUCIONES DE INVENTARIO', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 04, 00, 00, '       04. INVENTARIO FISICO', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 05, 00, 00, '       05. UTILERIAS', 'S', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'S', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 05, 01, 00, '           01. INVENTARIO', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 05, 01, 01, '               01. REVALUACION DE PRECIOS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 05, 01, 02, '               02. RESTAURACION', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 05, 01, 03, '               03. CAMBIO DE CODIGOS DE PRODUCTO', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 05, 01, 04, '               04. CANCELACION DE SEPARADOS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 05, 02, 00, '           02. INTERFACES', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 05, 02, 01, '               01. EXPORTACION DE SALIDAS A INVENTARIO', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 05, 02, 02, '               02. IMPORTACION DE ENTRADAS A INVENTARIO', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 05, 03, 00, '           03. VENTAS DE ELECTRONICOS', 'S', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'S', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 05, 03, 01, '               01. CANCELACION DE VENTAS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 05, 03, 02, '               02. REIMPRESION DE TICKETS DE VENTAS', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 05, 03, 03, '               03. CORRECCION DE USUARIOS DE VENTAS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 05, 03, 04, '               04. ACTIVACION DE NOTAS DE MOSTRADOR', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 05, 03, 05, '               05. DEPURACION DE NOTAS DE MOSTRADOR', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 05, 03, 06, '               06. REIMPRESION DE NOTAS DE MOSTRADOR', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 05, 03, 07, '               07. HISTORIAL DE VENTAS', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 06, 00, 00, '       06. REPORTES', 'S', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'S', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 06, 01, 00, '           01. REPORTES DE CATALOGOS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 06, 01, 01, '               01. EMPRESAS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 06, 01, 02, '               02. CLASIFICACIONES', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 06, 01, 03, '               03. SUB CLASIFICACIONES', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 06, 01, 04, '               04. PROVEEDORES', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 06, 01, 05, '               05. UNIDADES DE MEDIDA', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 06, 01, 06, '               06. PRODUCTOS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 06, 02, 00, '           02. REPORTES OPERATIVOS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 06, 02, 01, '               01. INVENTARIO DE MOSTRADOR', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 06, 02, 02, '               02. INVENTARIO REAL .VS. FISICO', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 06, 02, 03, '               03. CONSUMO DETALLADO', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 06, 02, 04, '               04. CONSUMO CONSOLIDADO', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 06, 02, 05, '               05. LISTADO DE PRE-INVENTARIO', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 06, 02, 06, '               06. LISTADO DE ENTRADAS A INVENTARIO', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 06, 02, 07, '               07. LISTADO DE SALIDAS DE INVENTARIO', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 06, 02, 08, '               08. LISTADO DE DEVOLUCIONES DE INVENTARIO', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 06, 02, 09, '               09. CONSUMO POR PRODUCTO', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 06, 02, 10, '               10. REVALUACION DE INVENTARIO', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 06, 02, 11, '               11. LISTADO DE SEPARADOS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 06, 03, 00, '           03. REPORTES DE VENTAS DE ELECTRONICOS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 06, 03, 01, '               01. DETALLE DE VENTAS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 06, 03, 02, '               02. VENTAS POR VENDEDOR', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 07, 00, 00, '       07. CATALOGOS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 07, 01, 00, '           01. CLASIFICACIONES', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 07, 02, 00, '           02. SUB CLASIFICACIONES', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 07, 03, 00, '           03. PROVEEDORES', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 07, 04, 00, '           04. UNIDADES DE MEDIDA', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 07, 05, 00, '           05. PRODUCTOS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 07, 06, 00, '           06. EMPRESAS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 07, 07, 00, '           07. CLIENTES', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 07, 08, 00, '           08. USUARIOS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 10, 07, 09, 00, '           09. VENDEDORES', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 11, 00, 00, 00, '   11. MODULO DE SERVICIOS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 11, 01, 00, 00, '       01. CAPTURA DE SERVICIOS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 11, 02, 00, 00, '       02. UTILERIAS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 11, 02, 01, 00, '           01. CANCELACION DE NOTAS DE SERVICIOS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 11, 02, 02, 00, '           02. REIMPRESION DE TICKETS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 11, 02, 03, 00, '           03. CORRECCION DE USUARIOS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 11, 03, 00, 00, '       03. REPORTES', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 11, 03, 01, 00, '           01. REPORTES DE SERVICIOS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 11, 03, 01, 01, '               01. MOVIMIENTOS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 11, 03, 01, 02, '               02. CANCELACIONES', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 11, 04, 00, 00, '       04. CATALOGOS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 11, 04, 01, 00, '           01. SERVICIOS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 12, 00, 00, 00, '   12. MODULO DE ORO Y PLATA', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 12, 01, 00, 00, '       01. COMPRA DE ORO Y PLATA', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 12, 02, 00, 00, '       02. UTILERIAS', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 12, 02, 01, 00, '           01. CANCELACION DE COMPRA DE ORO Y PLATA', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 12, 02, 02, 00, '           02. REIMPRESION DE TICKETS', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 12, 02, 03, 00, '           03. CORRECCION DE USUARIOS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 12, 03, 00, 00, '       03. REPORTES', 'S', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 12, 03, 01, 00, '           01. REPORTE DE ORO Y PLATA VIGENTES', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 12, 03, 02, 00, '           01. REPORTE DE SALIDAS DE ORO Y PLATA', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 12, 04, 00, 00, '       04. PROCESOS', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 12, 04, 01, 00, '           01. SALIDAS DE ORO Y PLATA', 'N', 'N', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 12, 05, 00, 00, '       05. CATALOGOS', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 12, 05, 01, 00, '           01. ORO Y PLATA', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 13, 00, 00, 00, '   13. HISTORIAL DEL CLIENTE', 'S', 'S', 'S', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoOpcionesSistemas(Sistema, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Perfil01, Perfil02, Perfil03, Perfil04, Perfil05, Perfil06, Perfil07, Perfil08, Perfil09, Perfil10, Perfil11) " & _
             "VALUES(1, 02, 14, 00, 00, 00, '   14. CIERRE DIARIO', 'N', 'S', 'N', 'S', 'N', 'N', 'N', 'N', 'N', 'N', 'S')"
       SCONEXION.Execute (Sql)
    End If
    D5.Close
End Sub



