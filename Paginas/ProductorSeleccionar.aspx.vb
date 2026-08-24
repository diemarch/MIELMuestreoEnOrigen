Public Class ProductorSeleccionar
    Inherits System.Web.UI.Page

#Region " Código generado por el Diseñador de Web Forms "

    'El Diseñador de Web Forms requiere esta llamada.
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

    End Sub
    Protected WithEvents hdnCuenta As System.Web.UI.HtmlControls.HtmlInputHidden
    Protected WithEvents hdnNombre As System.Web.UI.HtmlControls.HtmlInputHidden
    Protected WithEvents hdnExiste As System.Web.UI.HtmlControls.HtmlInputHidden
    Protected WithEvents lnkSiDefault As System.Web.UI.HtmlControls.HtmlAnchor
    Protected WithEvents lnkNoDefault As System.Web.UI.HtmlControls.HtmlAnchor

    'NOTA: el Diseñador de Web Forms necesita la siguiente declaración del marcador de posición.
    'No se debe eliminar o mover.
    Private designerPlaceholderDeclaration As System.Object

    Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
        'CODEGEN: el Diseñador de Web Forms requiere esta llamada de método
        'No la modifique con el editor de código.
        InitializeComponent()
    End Sub

#End Region

    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        Dim oRdr As IDataReader = General.CuentasFindByCuit(Request("NroCuit"))
        If plError Then
            Response.Redirect(Helper.Url(Helper.pages.ErrorMostrar), True)
        Else
            If oRdr.Read() Then
                hdnCuenta.Value = oRdr("Cuenta")
                hdnNombre.Value = oRdr("Nombre")
                hdnExiste.Value = "1"
            Else
                Dim script As String = String.Format( _
                    "confirma '{0}', '1'", Helper.CfgRead(Helper.ConfigKeys.CuentaProductorInex))
                hdnExiste.Value = "0"
                lnkSiDefault.Attributes.Add("onClick", script)
                lnkNoDefault.Attributes.Add("onClick", "confirma '0', '0'")
            End If
            oRdr.Close()
            oRdr.Dispose()
        End If
    End Sub
End Class
