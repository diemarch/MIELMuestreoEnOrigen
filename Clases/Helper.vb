Imports System.Web
Imports System.Web.SessionState
Imports BSC.Data


Public Class Helper
    Public Enum Keys
        CuentaCode      'Usuario ACABASE
        CuentaName      'Usuario ACABASE
        ProductorCode
        ProductorName
        VendedorCode
        VendedorName
        CuentasList
        Tambores
        EligeVendedor
        EligeProductor
        EligeCuentas
    End Enum

    Public Enum pages
        MainMenu
        ErrorMostrar
        ConfirmaPedidos
        ConsultaPedidos
        DatosTambores
        PedidoABM
        PedidoPrint3
        VendedorSeleccionar
        VendedorInternoSeleccionar
        ProductorSeleccionar
        OnlyMenu
    End Enum

    Public Enum ConfigKeys
        CodigoMiel
        NombreMiel
        Empresa
        UniNego
        Zona
        Planta
        Cuenta
        PathRaiz
        DefaultPlanta
        DateFormat
        ErrorParameter
        ErrorCuentaEmpty
        CuentaProductorInex
    End Enum

    Public Shared Property SessionKey(ByVal Key As Keys) As Object
        Get
            Return getCurrentSession.Item(Key.ToString())
        End Get
        Set(ByVal Value As Object)
            getCurrentSession().Add(Key.ToString(), Value)
        End Set
    End Property
    Private Shared Function getCurrentSession() As HttpSessionState
        getCurrentSession = HttpContext.Current.Session
    End Function

    Public Shared ReadOnly Property Url(ByVal dir As pages) As String
        Get
            Return String.Format("~\Paginas\{0}.aspx", dir.ToString())
        End Get
    End Property

    Public Shared Sub Redirect(ByVal page As pages)
        Redirect(page, False)
    End Sub
    Public Shared Sub Redirect(ByVal page As pages, ByVal endResponse As Boolean)
        getCurrentResponse.Redirect(Url(page), endResponse)
    End Sub
    Private Shared ReadOnly Property getCurrentResponse() As HttpResponse
        Get
            Return HttpContext.Current.Response
        End Get
    End Property

    Public Shared Function CreateTableRow() As HtmlTableRow
        Dim oRow = New HtmlTableRow
        oRow.Attributes("onclick") = "javascript:mClk(this);"
        oRow.Attributes("onmouseout") = "javascript:mOut(this,'');"
        oRow.Attributes("onmouseover") = "javascript:mOvr(this,'#F2F2F2');"
        Return oRow
    End Function

    Public Shared Function CfgRead(ByVal key As ConfigKeys) As String
        Return Configuracion.GetConfig(key.ToString())
    End Function
End Class
