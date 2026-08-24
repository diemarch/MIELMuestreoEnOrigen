Public Class PedidoPrint3
    Inherits System.Web.UI.Page

#Region " Código generado por el Diseñador de Web Forms "

    'El Diseñador de Web Forms requiere esta llamada.
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

    End Sub
    Protected WithEvents hdnPathRaiz As System.Web.UI.HtmlControls.HtmlInputHidden
    Protected WithEvents hdnPrintInfo As System.Web.UI.HtmlControls.HtmlInputHidden
    Protected WithEvents lblMensage As System.Web.UI.WebControls.Label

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
        If Not IsPostBack Then
            Dim uValue As String = Request("Clave")
            If uValue = String.Empty Then Exit Sub
            hdnPrintInfo.Value = General.ImpresionPreparar(uValue)
            hdnPathRaiz.Value = BSC.Data.Configuracion.GetConfig("PathRaiz", "")
        End If
    End Sub
End Class
