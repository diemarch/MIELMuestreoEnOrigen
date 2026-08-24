Imports System.Collections.Specialized
Imports BSC.Data
Imports System.Text

Module General

#Region "SQL Queries"

    Private Const QUERY_ONE_LOTE As String = "SELECT * FROM LoteOrigen WHERE uValue = {0}"
    Private Const QUERY_TAMBORES As String = _
        "SELECT NumCorela, NVL(ObsRechazo, ' ') as ObsRechazoTambor " & _
        "FROM MPesaje " & _
        "WHERE NumCorConc = {0}"
    Private Const QUERY_PROVINCIAS As String = _
        "SELECT CodPro, Nombre FROM TB_PROVI WHERE CodPro IS NOT NULL ORDER BY Nombre"
    Private Const QUERY_PROCEDENCIAS As String = _
        "SELECT Codigo, Nombre " & _
        "  FROM TB_Proce " & _
        " WHERE Nombre LIKE '%{0}%' " & _
        " ORDER BY Nombre"

    'Private Const QUERY_PROCEDENCIAS As String = _
    '    "SELECT LTRIM( TO_CHAR( codigo, '000000' )) || LTRIM( TO_CHAR( orden, '000' )) as codigo, Nombre " & _
    '      "FROM TB_local " & _
    '     "WHERE Nombre LIKE '%{0}%' " & _
    '     "ORDER BY Nombre"

    Private Const QUERY_DESTINOS As String = _
        "SELECT Planta, NomPlanta FROM Plantas ORDER BY NomPlanta"
    Private Const QUERY_CUENTA_NAME As String = "SELECT Nombre FROM Insu.MCuenta WHERE Cuenta = {0}"
#End Region

    Public Function CuentaName(ByVal Cuenta As String) As String
        Dim oData As New BSC.Data.DBTarea
        Dim cRtdo As String = oData.GetValue(String.Format(QUERY_CUENTA_NAME, Cuenta))
        If oData.HuboErrores Then
            poError = oData.ErrorInfo
            oData.Dispose()
            Helper.Redirect(Helper.pages.ErrorMostrar, True)
        Else
            Return cRtdo
        End If
    End Function
    Public Function CuentasFindByCuit(ByVal Cuit As String) As IDataReader
        Dim cSql As String = String.Format( _
            "SELECT a.Cuenta, a.Nombre " & _
            "FROM MCuenta a " & _
            "WHERE a.STipProvee = 54 AND Baja = 0 " & _
            "AND CtaMadre IN( SELECT CtaMadre " & _
                              "FROM MCuit " & _
                              "WHERE Cuit = '{0}' ) " & _
            "ORDER BY Nombre", Cuit.Trim.ToUpper)
        'System.Web.HttpContext.Current.Response.Write(cSql)
        'System.Web.HttpContext.Current.Response.Flush()
        Return DataGet(cSql)
    End Function

    Public Function UserCuentasList(ByVal ACAUserCuentasList As String) As IDataReader
        Dim cSql As String = String.Format( _
            "SELECT Cuenta, Nombre " & _
            "FROM MCuenta " & _
            "WHERE Cuenta IN( {0} )" & _
            "ORDER BY Nombre", ACAUserCuentasList)
        Return DataGet(cSql)
    End Function

    Public Function GetCuentasList(ByVal Nombre As String) As IDataReader
        Dim cSql As String = String.Format( _
            "SELECT Cuenta, Nombre " & _
            "FROM MCuenta " & _
            "WHERE STipProvee = 54 AND Baja = 0 " & _
            "AND UPPER( Nombre ) LIKE '%{0}%' " & _
            "ORDER BY Nombre", Nombre.Trim.ToUpper)
        Return DataGet(cSql)
    End Function

    Public Function CodigoBarraGenerar(ByVal Texto As String) As String
        Dim oRes As New System.Text.StringBuilder(Chr(33))
        Dim cTmp As String
        Dim nVal As Integer

        'El interleave 2 de 5 necesita que se le pasen una cantidad par de caracteres.
        If Texto.Length Mod 2 = 1 Then
            Texto = String.Format("0{0}", Texto)
        End If
        '
        For nInd As Integer = 0 To Texto.Length - 1 Step 2
            'nVal = Asc(Mid(Texto, nInd + 1, 2))
            nVal = Val(Mid(Texto, nInd + 1, 2))
            Select Case nVal
                Case 0 To 91 : cTmp = Chr(nVal + 35)
                    '
                    'Case 92 : cTmp = Chr(197) '-
                    'Case 93 To 99 : cTmp = Chr(nVal + 107) '-
                Case 92 : cTmp = Chr(196) '-
                Case 93 : cTmp = Chr(197) '-
                Case 94 : cTmp = Chr(199) 'Ã
                Case 95 : cTmp = Chr(201) '+
                Case 96 : cTmp = Chr(209) 'Ð
                Case 97 : cTmp = Chr(214) 'Í
                Case 98 : cTmp = Chr(220) '_
                Case 99 : cTmp = Chr(225) 'ß
            End Select
            oRes.Append(cTmp)
        Next nInd
        oRes.Append(Chr(34))
        Return oRes.ToString
    End Function
    Public Function SalaExtraccionExiste(ByVal Sala As String)
        Dim cSql As String = String.Format( _
            "SELECT COUNT(*) " & _
            "FROM SubCentCont " & _
            "WHERE CentroCosto = '{0}'", Sala.Trim.ToUpper)
        Dim oData As New DBTarea
        Dim nCant As Integer = oData.GetValue(cSql)
        If oData.HuboErrores Then
            plError = True
            poError = oData.ErrorInfo
            oData.Dispose()
        Else
            ErrorClear()
            Return (nCant > 0)
        End If
    End Function
    Private Function Numerar(ByVal Codigo As Integer) As Integer
        Dim nRes As Integer
        Dim cSql(1) As String

        cSql(0) = String.Format( _
            "UPDATE TB_Numer " & _
            "SET Numerador = Numerador + 1 " & _
            "WHERE Empresa = {0} AND Planta = {1} AND CodNume = {2} ", _
                Configuracion.GetConfig("Empresa"), Configuracion.GetConfig("Planta"), Codigo.ToString)
        cSql(1) = String.Format( _
            "SELECT Numerador " & _
            "FROM TB_Numer " & _
            "WHERE Empresa = {0} AND Planta = {1} AND CodNume = {2} ", _
                Configuracion.GetConfig("Empresa"), Configuracion.GetConfig("Planta"), Codigo.ToString)

        Dim oData As New DBSession
        If oData.Conectar() Then
            If oData.BeginTrans(IsolationLevel.Serializable) Then
                oData.Ejecutar(cSql(0))
                nRes = oData.GetValue(cSql(1))
                oData.Commit(False)
            End If
            oData.Desconectar()
        End If
        If oData.HuboErrores Then
            poError = oData.ErrorInfo
            plError = True
        Else
            ErrorClear()
        End If
        oData.Dispose()

        Return nRes
    End Function
    Private Function CosechaActual() As String
        Dim cSql As String = _
            "SELECT DatoAlfaNu " & _
            "FROM PS_Gral " & _
            "WHERE Codigo = 200000060000"

        Dim oData As New DBTarea
        Dim cRes As String = oData.GetValue(cSql)
        If oData.HuboErrores Then
            plError = False
            poError = oData.ErrorInfo
            oData.Dispose()
        Else
            ErrorClear()
            Return cRes
        End If
    End Function
    Public Function TamborObtenerNumeracion() As Integer
        Return Numerar(9995)
    End Function

    Public Function LoteConsultar(ByVal strFecDesde As String, ByVal strFecHasta As String) As IDataReader
        Dim oSql As New StringBuilder( _
            "SELECT lote, nvl( productor, 0 ) productor, nvl( nomproductor, ' ' ) NomProductor, " & _
                   "vendedor, nomvendedor, fecpedido, tambores, uvalue, confirmado " & _
              "FROM LoteOrigen ")
        Dim oWhere As New StringBuilder

        'Si elige productor (como puede digitar cualquier productor, incluso aquellos que no existan), filtra
        'solamente por vendedor.
        If Helper.SessionKey(Helper.Keys.EligeProductor) Then
            oSql.AppendFormat("WHERE Vendedor = {0} ", Helper.SessionKey(Helper.Keys.VendedorCode))
        Else
            oSql.AppendFormat("WHERE Vendedor = {0} AND Productor = {1} ", _
                Helper.SessionKey(Helper.Keys.VendedorCode), Helper.SessionKey(Helper.Keys.ProductorCode))
        End If
        If strFecDesde <> "" Then oSql.AppendFormat("AND FecPedido >= '{0}' ", strFecDesde)
        If strFecHasta <> "" Then oSql.AppendFormat("AND FecPedido <= '{0}' ", strFecHasta)
        oSql.Append(" ORDER BY lote")

        Dim DB As New DBTarea
        Dim outRdr As IDataReader = DB.GetDataReader(oSql.ToString())
        If DB.HuboErrores Then
            poError = DB.ErrorInfo
            plError = True
        Else
            ErrorClear()
            Return outRdr
        End If
        DB.Dispose()
    End Function

    Public Function LoteStatusList(ByVal estado As Integer, ByVal dFecha As String, ByVal hFecha As String) As IDataReader
        Dim cQuery As New StringBuilder(String.Format( _
            "SELECT * " & _
            "FROM LoteOrigen " & _
            "WHERE Confirmado = {0} ", estado))

        'Si elige productor (como puede digitar cualquier productor, incluso aquellos que no existan), filtra
        'solamente por vendedor.
        If Helper.SessionKey(Helper.Keys.EligeProductor) Then
            cQuery.AppendFormat("AND Vendedor = {0} ", Helper.SessionKey(Helper.Keys.VendedorCode))
        Else
            cQuery.AppendFormat("AND Vendedor = {0} AND Productor = {1} ", _
                Helper.SessionKey(Helper.Keys.VendedorCode), Helper.SessionKey(Helper.Keys.ProductorCode))
        End If
        If dFecha.Trim() <> String.Empty Then cQuery.AppendFormat("AND FecPedido >= '{0}' ", dFecha)
        If hFecha.Trim() <> String.Empty Then cQuery.AppendFormat("AND FecPedido <= '{0}' ", hFecha)

        cQuery.AppendFormat("ORDER BY NomProductor, NomVendedor, FecPedido ")

        Dim DB As New DBTarea
        Dim outRdr As IDataReader = DB.GetDataReader(cQuery.ToString())
        If DB.HuboErrores Then
            poError = DB.ErrorInfo
            plError = True
        Else
            ErrorClear()
            LoteStatusList = outRdr
        End If
        DB.Dispose()
    End Function
    Public Function LoteObtenerNumeracion(ByVal Vendedor As String) As Integer
        Dim oData As New DBSession
        Dim cSql As String
        Dim nRes As Integer

        If oData.Conectar() Then
            cSql = String.Format( _
                "SELECT COUNT(*) " & _
                "FROM TB_NUMER " & _
                "WHERE EMPRESA = {0} AND Planta = {1} AND CodNume = {2}", _
                Configuracion.GetConfig("Empresa"), _
                Configuracion.GetConfig("Planta"), Vendedor.ToString)
            If CInt(oData.GetValue(cSql)) = 0 Then
                Dim cDet As String = Mid(String.Format("Lotes Vend.: {0}", Vendedor), 1, 20)
                nRes = 1
                cSql = String.Format( _
                    "INSERT INTO TB_NUMER( EMPRESA, Planta, UniNego, CodNume, Detalle, Numerador, Interno )" & _
                    "VALUES( 1, 1001, NULL, {0}, '{1}', 1, 0 )", Vendedor, cDet)
                oData.Ejecutar(cSql)
            Else
                Dim cCad(1) As String
                cCad(0) = String.Format( _
                    "UPDATE TB_Numer " & _
                    "SET Numerador = Numerador + 1 " & _
                    "WHERE Empresa = {0} AND Planta = {1} AND CodNume = {2} ", _
                        Configuracion.GetConfig("Empresa"), Configuracion.GetConfig("Planta"), Vendedor.ToString)
                cCad(1) = String.Format( _
                    "SELECT Numerador " & _
                    "FROM TB_Numer " & _
                    "WHERE Empresa = {0} AND Planta = {1} AND CodNume = {2} ", _
                        Configuracion.GetConfig("Empresa"), Configuracion.GetConfig("Planta"), Vendedor.ToString)

                If oData.BeginTrans(IsolationLevel.Serializable) Then
                    oData.Ejecutar(cCad(0))
                    nRes = oData.GetValue(cCad(1))
                    oData.Commit(False)
                End If
            End If
        End If
        If oData.HuboErrores Then
            poError = oData.ErrorInfo
            plError = True
        Else
            ErrorClear()
        End If
        oData.Desconectar()
        oData.Dispose()
        Return nRes
    End Function
    Public Function LoteGrabar(ByVal Lote As LoteInfo, ByVal Tambores As TamborInfo()) As Boolean
        Dim oScripts As New SQLScripts
        Dim oSql As New System.Text.StringBuilder
        Dim cCos As String = CosechaActual()
        If plError Then
            Return False
        End If

        oSql.Append("INSERT INTO LoteOrigen( UValue, Empresa, UniNego, Zona, Planta, Grano, Siglo, " & _
            "Cosecha, FecPedido, FecEnvio, Cuenta, Vendedor, NomVendedor, Productor, " & _
            "NomProductor, Procede, NomProcede, Destin, NomDestin, Lote, Renapa, SalaExtraccion, " & _
            "Tambores, PropApicultor, Observaciones, MuestraEnProp, Status ) VALUES( ")

        oSql.Append(":UValueLote, ")                                        'UValue
        oSql.AppendFormat("{0}, ", Configuracion.GetConfig("Empresa"))      'Empresa
        oSql.AppendFormat("'{0}', ", Configuracion.GetConfig("UniNego"))    'UniNego
        oSql.AppendFormat("'{0}', ", Configuracion.GetConfig("Zona"))       'Zona
        oSql.AppendFormat("'{0}', ", Configuracion.GetConfig("Planta"))     'Planta
        oSql.AppendFormat("'{0}', ", Configuracion.GetConfig("CodigoMiel")) 'Grano
        oSql.Append("1, ")                                                  'Siglo
        oSql.AppendFormat("'{0}', ", cCos)                                  'Cosecha
        oSql.AppendFormat("'{0}', ", _
            Format(Lote.FecPed, Configuracion.GetConfig("DateFormat")))     'FecPedido
        oSql.AppendFormat("'{0}', ", _
            Format(Lote.FecPed, Configuracion.GetConfig("DateFormat")))     'FecEnvio
        oSql.Append("100002, ")                                             'Cuenta del exportador (ACA)
        oSql.AppendFormat("'{0}', ", Lote.Vended.Codigo)                    'Vendedor (Codigo)
        oSql.AppendFormat("'{0}', ", Mid(Lote.Vended.Nombre, 1, 28))        'Vendedor (Nombre)
        oSql.AppendFormat("'{0}', ", Lote.Produc.Codigo)                    'Productor (Codigo)
        oSql.AppendFormat("'{0}', ", Mid(Lote.Produc.Nombre, 1, 28))        'Productor (Nombre)
        oSql.AppendFormat("'{0}', ", Lote.Proced.Codigo)                    'Procedencia (Codigo)
        oSql.AppendFormat("'{0}', ", Mid(Lote.Proced.Nombre, 1, 28))        'Procedencia (Nombre)
        oSql.AppendFormat("'{0}', ", Lote.Destin.Codigo)                    'Destino (Codigo)
        oSql.AppendFormat("'{0}', ", Mid(Lote.Destin.Nombre, 1, 28))        'Destino (Nombre)
        oSql.AppendFormat("'{0}', ", Lote.NroLot)                           'Número de Lote
        oSql.AppendFormat("'{0}', ", Lote.Renapa)                           'Renapa
        oSql.AppendFormat("'{0}', ", Lote.SalExt)                           'Sala de extracción
        oSql.AppendFormat("'{0}', ", Lote.Tambor)                           'Tambores
        oSql.AppendFormat("'{0}', ", IIf(Lote.Propio, "0", "1"))            'RENAPA Propio
        oSql.AppendFormat("'{0}', ", Lote.Observ)                           'Observaciones
        oSql.AppendFormat("{0},", IIf(Lote.MEnPro, "1", "0"))               'Muestra tomada en propiedad del apicultor
        oSql.Append("'PEND') ")                                             'Status


        Dim oScript As New SQLScript(oSql.ToString, True)
        oScript.Secuencias.Add(New Secuencia(":UValueLote", "UValue", True))
        oScripts.Add(oScript)

        For nInd As Integer = 0 To Tambores.Length - 1
            oSql = New System.Text.StringBuilder( _
                "INSERT INTO MPesaje( Numcorrel, NumCorela, NumCorConc, Empresa, UniNego, Zona, Cuenta," & _
                "Vendedor, Corredor, Planta, Grano, Siglo, Cosecha, Procede, NomProcede, Destin, NomDestin, Status, " & _
                "CodiMovi, Etiquetas, ContOrig, NumVagon, PAnalisis, STProceso, ObsRechazo, Cargador, OrigenMovim, Campo6, " & _
                "UValueEmbar, NroLogExpToRec, TDocVend, CodigoRecBalanza, DetAco, Campo1, TipoMerca ) VALUES( ")

            oSql.AppendFormat("{0}, ", Numerar(9999))                           'NumCorrel
            oSql.AppendFormat("{0}, ", Tambores(nInd).Numero)                   'NumCorela
            oSql.Append(":UValueLote, ")                                        'NumCorConc
            oSql.AppendFormat("{0}, ", Configuracion.GetConfig("Empresa"))      'Empresa
            oSql.AppendFormat("'{0}', ", Configuracion.GetConfig("UniNego"))    'UniNego
            oSql.AppendFormat("'{0}', ", Configuracion.GetConfig("Zona"))       'Zona
            oSql.AppendFormat("'{0}', ", Configuracion.GetConfig("Cuenta"))     'Cuenta
            oSql.AppendFormat("{0}, ", Lote.Vended.Codigo)                      'Vendedor

            'LMF: 22/06/2009: Tamaro pidió que:
            '1. si se ha digitado el check Digita Productor:
            '   La cuenta que digita el usuario va como cuenta vendedora y la cuenta del usuario actual
            '   debe ir como cuenta corredora
            '2. si no se ha digitado el check, corredor y vendedor deben llevar la misma cuenta
            oSql.AppendFormat("'{0}', ", _
                IIf(Lote.DigPro, Helper.SessionKey(Helper.Keys.ProductorCode), Lote.Vended.Codigo))

            oSql.AppendFormat("'{0}', ", Configuracion.GetConfig("Planta"))     'Planta
            oSql.AppendFormat("'{0}', ", Configuracion.GetConfig("CodigoMiel")) 'Grano
            oSql.Append("1, ")                                                  'Siglo
            oSql.AppendFormat("'{0}', ", cCos)                                  'Cosecha
            oSql.AppendFormat("'{0}', ", Lote.Proced.Codigo)                    'Procedencia (Codigo)
            oSql.AppendFormat("'{0}', ", Mid(Lote.Proced.Nombre, 29))           'Procedencia (Nombre)
            oSql.AppendFormat("'{0}', ", Lote.Destin.Codigo)                    'Destino (Codigo)
            oSql.AppendFormat("'{0}', ", Mid(Lote.Destin.Nombre, 29))           'Destino (Nombre)
            oSql.Append("0,")                                                   'Status
            oSql.Append("11,")                                                  'CodiMovi
            oSql.Append("0,")                                                   'Etiquetas
            oSql.AppendFormat("'{0}', ", Lote.Renapa)                           'ContOrigen
            oSql.AppendFormat("'{0}', ", Lote.SalExt)                           'NumVagon
            oSql.AppendFormat("N_Date( '{0}' ), ", _
                Format(Lote.FecPed, Configuracion.GetConfig("DateFormat")))     'PAnalisis
            oSql.Append("'PEND', ")                                             'STProceso
            oSql.AppendFormat("'{0}', ", Tambores(nInd).Observ)                 'Procedencia (Codigo)
            oSql.AppendFormat("{0}, ", Lote.Produc.Codigo)                      'Cargador
            oSql.AppendFormat("0, ")                                            'OrigenMovim
            oSql.AppendFormat("0,")                                             'Campo6
            oSql.Append("0, ")                                                  'UValueEmbar
            oSql.Append("0, ")                                                  'NROLOGEXPTOREC 
            oSql.Append("0, ")                                                  'TDOCVEND
            oSql.Append("0, ")                                                  'CodigoRecBalanza
            oSql.AppendFormat("'{0}',", Lote.LotExt)                            'DetAco - Lote de extracción
            oSql.AppendFormat("{0},", Lote.AnoExt)                              'Campo1 - Año de extracción
            oSql.Append("0)")                                                   'Tipo Merca
            oScripts.Add(oSql.ToString, False)
        Next nInd

        Dim oData As New DBTarea
        If oData.Ejecutar(oScripts) < 0 Then
            poError = oData.ErrorInfo
            plError = True
        Else
            ErrorClear()
        End If
        oScripts.Dispose()
        oData.Dispose()
        Return Not plError
    End Function
    Public Function LoteActualizar(ByVal Lote As LoteInfo, ByVal Tambores As TamborInfo(), ByVal Clave As String) As Boolean
        Dim oScripts As New System.Collections.Specialized.StringCollection
        Dim oSql As New System.Text.StringBuilder
        If plError Then
            Return False
        End If

        oSql.Append("UPDATE LoteOrigen SET ")
        'oSql.AppendFormat("fecPedido='{0}', ", Format(Lote.FecPed, Configuracion.GetConfig("DateFormat"))) 'fecPedido
        'oSql.AppendFormat("Vendedor='{0}', ", Lote.Vended.Codigo)                    'Vendedor (Codigo)
        'oSql.AppendFormat("NomVendedor='{0}', ", Mid(Lote.Vended.Nombre, 1, 28))        'Vendedor (Nombre)
        oSql.AppendFormat("Productor='{0}', ", Lote.Produc.Codigo)                    'Productor (Codigo)
        oSql.AppendFormat("NomProductor='{0}', ", Mid(Lote.Produc.Nombre, 1, 28))        'Productor (Nombre)
        oSql.AppendFormat("Procede='{0}', ", Lote.Proced.Codigo)                    'Procedencia (Codigo)
        oSql.AppendFormat("NomProcede='{0}', ", Mid(Lote.Proced.Nombre, 1, 28))        'Procedencia (Nombre)
        oSql.AppendFormat("Destin='{0}', ", Lote.Destin.Codigo)                    'Destino (Codigo)
        oSql.AppendFormat("NomDestin='{0}', ", Mid(Lote.Destin.Nombre, 1, 28))        'Destino (Nombre)       
        oSql.AppendFormat("Renapa='{0}', ", Lote.Renapa)                           'Renapa
        oSql.AppendFormat("SalaExtraccion='{0}', ", Lote.SalExt)                           'Sala de extracción
        oSql.AppendFormat("Tambores='{0}', ", Lote.Tambor)                           'Tambores
        oSql.AppendFormat("PropApicultor='{0}', ", IIf(Lote.Propio, "0", "1"))            'RENAPA Propio
        oSql.AppendFormat("Observaciones='{0}', ", Lote.Observ)                           'Observaciones
        oSql.AppendFormat("MuestraEnProp= {0}", IIf(Lote.MEnPro, "1", "0"))
        oSql.AppendFormat("WHERE uValue='{0}'", Clave)
        oScripts.Add(oSql.ToString)

        For nInd As Integer = 0 To Tambores.Length - 1
            oSql = New System.Text.StringBuilder( _
                "UPDATE MPesaje SET ")
            'oSql.AppendFormat("Vendedor='{0}', ", Lote.Vended.Codigo)                  'Vendedor
            oSql.AppendFormat("Procede='{0}', ", Lote.Proced.Codigo)                    'Procedencia (Codigo)
            oSql.AppendFormat("NomProcede='{0}', ", Mid(Lote.Proced.Nombre, 29))        'Procedencia (Nombre)
            oSql.AppendFormat("Destin='{0}', ", Lote.Destin.Codigo)                     'Destino (Codigo)
            oSql.AppendFormat("NomDestin='{0}', ", Mid(Lote.Destin.Nombre, 29))         'Destino (Nombre)
            oSql.AppendFormat("ContOrig='{0}', ", Lote.Renapa)                          'ContOrigen
            oSql.AppendFormat("NumVagon='{0}', ", Lote.SalExt)                          'NumVagon
            oSql.AppendFormat("Cargador={0}, ", Lote.Produc.Codigo)                     'Cargador
            oSql.AppendFormat("DetAco='{0}', ", Lote.LotExt)
            oSql.AppendFormat("Campo1={0},", Lote.AnoExt)                               'Año de extracción
            'oSql.AppendFormat("PAnalisis='{0}', ", Format(Lote.FecPed, Configuracion.GetConfig("DateFormat"))) 'PAnalisis
            oSql.AppendFormat("ObsRechazo='{0}' ", Tambores(nInd).Observ)               'Observacion
            oSql.AppendFormat("WHERE NumCorConc='{0}' And NumCorela='{1}'", Clave, Tambores(nInd).Numero)
            oScripts.Add(oSql.ToString)
        Next nInd

        Dim oData As New DBTarea
        Try
            oData.Ejecutar(oScripts)
            ErrorClear()
        Catch ex As Exception
            poError = oData.ErrorInfo
            plError = True
        Finally
            oData.Dispose()
        End Try
        Return Not plError
    End Function
    Public Function LoteConfirmar(ByVal UValues As String) As Boolean
        Dim oScripts As New System.Collections.Specialized.StringCollection
        Dim cSql As String

        cSql = String.Format( _
            "UPDATE LoteOrigen " & _
            "SET Confirmado = 1 " & _
            "WHERE UValue IN( {0} )", UValues.Replace("|", ","))
        oScripts.Add(cSql)
        cSql = String.Format( _
            "UPDATE MPesaje " & _
            "SET OrigenMovim = 1 " & _
            "WHERE NumCorConc IN( {0} )", UValues.Replace("|", ","))
        oScripts.Add(cSql)

        Dim DB As New DBTarea
        DB.Ejecutar(oScripts)

        If DB.HuboErrores Then
            plError = True
            poError = DB.ErrorInfo
        Else
            ErrorClear()
            LoteConfirmar = True
        End If
    End Function
    Public Function LoteLeer(ByVal UValue As String) As LoteInfo
        Dim DB As New DBTarea
        Dim Reader As IDataReader = DB.GetDataReader(String.Format(QUERY_ONE_LOTE, UValue))
        Dim oLote As LoteInfo

        If Not DB.HuboErrores AndAlso Reader.Read Then
            With oLote
                .FecPed = Reader("FecPedido")
                .MEnPro = (Reader("MuestraEnProp") = "1")
                .NroLot = Reader("Lote")
                .Propio = (Reader("propApicultor") = "1")
                .Renapa = Reader("Renapa")
                .SalExt = Reader("SalaExtraccion")
                .ExisSE = True
                .Tambor = Reader("Tambores")
                If Not Reader.IsDBNull(Reader.GetOrdinal("Procede")) Then .Proced.Codigo = Reader("Procede")
                If Not Reader.IsDBNull(Reader.GetOrdinal("NomProcede")) Then .Proced.Nombre = Reader("NomProcede")
                .Produc.Codigo = Reader("Productor")
                .Produc.Nombre = Reader("NomProductor")
                .Vended.Codigo = Reader("Vendedor")
                .Vended.Nombre = Reader("NomVendedor")
                .Destin.Codigo = Reader("destin")
                .Destin.Nombre = Reader("NomDestin")
                If Not Reader.IsDBNull(Reader.GetOrdinal("Observaciones")) Then .Observ = Reader("Observaciones")

                Dim oLotExtRdr As IDataReader = DB.GetDataReader(String.Format( _
                    "SELECT NVL(DetAco,0) LotExt, NVL(Campo1,0) AnoExt " & _
                    "FROM MPesaje " & _
                    "WHERE NumCorConc = {0}", UValue), True)
                If (Not DB.HuboErrores) Then
                    If (oLotExtRdr.Read()) Then
                        .LotExt = Convert.ToInt32(oLotExtRdr("LotExt"))
                        .AnoExt = Convert.ToInt32(oLotExtRdr("AnoExt"))
                    End If
                    oLotExtRdr.Close()
                    oLotExtRdr.Dispose()
                End If
            End With
            If Not Reader Is Nothing Then
                Reader.Close()
                Reader.Dispose()
            End If
        End If
        LoteLeer = oLote
    End Function
    Public Function LoteLeerTambores(ByVal UValue As String, ByVal Cantid As Integer) As TamborInfo()
        Dim oInfo() As TamborInfo

        Dim DB As New DBTarea
        Dim Reader As IDataReader = DB.GetDataReader(String.Format(QUERY_TAMBORES, UValue))
        If Not DB.HuboErrores Then
            Dim i As Integer = 0
            Do While Reader.Read
                ReDim Preserve oInfo(i)
                With oInfo(i)
                    .Numero = Reader("numcorela")
                    .Observ = Reader("ObsRechazoTambor")
                End With
                i += 1
            Loop
            Reader.Close()
            Reader.Dispose()
        End If
        LoteLeerTambores = oInfo
    End Function
    Public Function LoteLeerTamboresAsString(ByVal UValue As String) As String
        Dim Tambores() As TamborInfo = LoteLeerTambores(UValue, 8)
        LoteLeerTamboresAsString = LoteLeerTamboresAsString(Tambores)
    End Function
    Public Function LoteLeerTamboresAsString(ByVal Tambores() As TamborInfo) As String
        Dim sb As New System.Text.StringBuilder
        For nInd As Integer = 0 To Tambores.Length - 1
            sb.AppendFormat("{0}{1}", CodigoBarraGenerar(Tambores(nInd).Numero), Chr(226))
        Next nInd
        sb.Remove(sb.Length - 1, 1)
        LoteLeerTamboresAsString = sb.ToString()
    End Function
    Public Function LoteBorrar(ByVal UValue As String) As Boolean
        Dim oSqls As New StringCollection

        oSqls.Add(String.Format("DELETE FROM MPESAJE WHERE NumCorConc = '{0}'", UValue))
        oSqls.Add(String.Format("DELETE FROM LoteOrigen WHERE UValue = {0}", UValue))

        Dim oDB As New DBTarea
        If oDB.Ejecutar(oSqls) < 0 Then
            poError = oDB.ErrorInfo
            plError = True
        Else
            ErrorClear()
        End If
        LoteBorrar = Not plError
    End Function

    'Public Function ImpresionPreparar(ByVal Lote As LoteInfo, ByVal Tambores As TamborInfo()) As String()
    '    Dim cSalExt As String = String.Format("{0} {1}", _
    '        IIf(Lote.ExisSE, "V", String.Empty), Lote.SalExt).Trim

    '    'ImpresionPreparar = String.Format("{0}@@{1}@@{2}@@{3}@@{4}@@{5}", _
    '    '    Lote.Vended.Codigo, Lote.Renapa, cSalExt, Lote.NroLot, LoteLeerTamboresAsString(Tambores), _
    '    '    IIf(Lote.MEnPro, "SI", "NO"))
    'End Function

    Public Function ImpresionPreparar(ByVal UValue As String) As String
        Dim Lote As LoteInfo = LoteLeer(UValue)
        Dim Tambores() As TamborInfo = LoteLeerTambores(UValue, Lote.Tambor)
        Return CrystalHelper.EtiquetasImprimir(Lote, Tambores)
    End Function

    Public Function ProvinciasObtener() As IDataReader
        Return DataGet(QUERY_PROVINCIAS)
    End Function
    Public Function ProcedenciasObtener(ByVal pattern As String) As IDataReader
        Return DataGet(String.Format(QUERY_PROCEDENCIAS, pattern.ToUpper()))
    End Function
    Public Function DestinosObtener() As IDataReader
        Return DataGet(QUERY_DESTINOS)
    End Function

    Private Function DataGet(ByVal cSql As String) As IDataReader
        Dim DB As New BSC.Data.DBTarea
        Dim rdr As IDataReader = DB.GetDataReader(cSql)
        If DB.HuboErrores Then
            poError = DB.ErrorInfo
            plError = True
        Else
            ErrorClear()
        End If
        Return rdr
    End Function
End Module
