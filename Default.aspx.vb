Imports BSC.Data

Public Class _Default
    Inherits System.Web.UI.Page

#Region " Código generado por el Diseñador de Web Forms "

    'El Diseñador de Web Forms requiere esta llamada.
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

    End Sub
    Protected WithEvents tblDatos As System.Web.UI.HtmlControls.HtmlTable
    Protected WithEvents hdnVendedCode As System.Web.UI.HtmlControls.HtmlInputHidden
    Protected WithEvents hdnVendedName As System.Web.UI.HtmlControls.HtmlInputHidden
    Protected WithEvents hdnCuentaCode As System.Web.UI.HtmlControls.HtmlInputHidden
    Protected WithEvents hdnCuentaName As System.Web.UI.HtmlControls.HtmlInputHidden

    'NOTA: el Diseñador de Web Forms necesita la siguiente declaración del marcador de posición.
    'No se debe eliminar o mover.
    Private designerPlaceholderDeclaration As System.Object

    Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
        'CODEGEN: el Diseñador de Web Forms requiere esta llamada de método
        'No la modifique con el editor de código.
        InitializeComponent()
    End Sub

#End Region

    Private Enum parameters
        xUsuario
        xNombre
        CuentaPedMiel
        EligeVendMiel
        EligeProdMiel
    End Enum

    Dim cUserCode As String
    Dim cUserName As String
    Dim cCuentas As String

    Dim lEligeVend As Boolean
    Dim lEligeProd As Boolean
    Dim lEligeCtas As Boolean


    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        'Response.redirect "http://10.15.0.87/pedidosmiel/default.aspx?xusuario=" & session("gusuario") & "&xnombre=" & session("xnombre") & "&CuentaPedMiel=" & session("CuentaPedMiel") & "&EligeVendMiel=" & session("EligeVendMiel") &"&EligeProdMiel="&session("EligeProdMiel")
        If Not IsPostBack Then
            ParametrosLeer()
            SessionGrabar()
            AnalizaCuenta()
        End If
        Select Case True
            Case lEligeCtas
                Response.Redirect(Helper.Url(Helper.pages.VendedorSeleccionar), True)
            Case lEligeVend
                Response.Redirect(Helper.Url(Helper.pages.VendedorInternoSeleccionar), True)
            Case Else
                Response.Redirect(Helper.Url(Helper.pages.OnlyMenu))
        End Select
    End Sub

    Private Sub AnalizaCuenta()
        If Not lEligeVend Then
            If cCuentas Is Nothing OrElse cCuentas.Trim().Length = 0 Then
                ErrorSet(Helper.ConfigKeys.ErrorParameter, Helper.ConfigKeys.ErrorCuentaEmpty)
                Response.Redirect(Helper.Url(Helper.pages.ErrorMostrar), True)
            End If
            If Not lEligeCtas Then
                Dim name As String = CuentaName(cCuentas)
                Helper.SessionKey(Helper.Keys.VendedorCode) = cCuentas
                Helper.SessionKey(Helper.Keys.VendedorName) = name
                Helper.SessionKey(Helper.Keys.ProductorCode) = cCuentas
                Helper.SessionKey(Helper.Keys.ProductorName) = name
            End If
        End If
    End Sub

    Private Sub ParametrosLeer()
        cUserCode = Request(parameters.xUsuario.ToString()).ToString()
        cUserName = Request(parameters.xNombre.ToString()).ToString()
        cCuentas = Request(parameters.CuentaPedMiel.ToString()).ToString()
        lEligeVend = (Request(parameters.EligeVendMiel.ToString()) = "S") 'Puerta 602 (Elige el vendedor (usuario interno) con el cual trabajar)
        lEligeProd = (Request(parameters.EligeProdMiel.ToString()) = "S") 'Puerta 603 (Permite digitar el productor)
        lEligeCtas = (cCuentas.Split("|").Length > 1)                     'Tiene más de una cuenta vendedor con la cual trabajar   
    End Sub

    Private Sub SessionGrabar()
        Helper.SessionKey(Helper.Keys.EligeProductor) = lEligeProd
        Helper.SessionKey(Helper.Keys.EligeVendedor) = lEligeVend
        Helper.SessionKey(Helper.Keys.EligeCuentas) = lEligeCtas
        Helper.SessionKey(Helper.Keys.CuentasList) = cCuentas
        Helper.SessionKey(Helper.Keys.CuentaCode) = cUserCode
        Helper.SessionKey(Helper.Keys.CuentaName) = cUserName
    End Sub
End Class
