Public Class VendedorSeleccionar
    Inherits System.Web.UI.Page

#Region " Código generado por el Diseñador de Web Forms "

    'El Diseñador de Web Forms requiere esta llamada.
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

    End Sub
    Protected WithEvents tblDatos As System.Web.UI.HtmlControls.HtmlTable
    Protected WithEvents hdnVendedCode As System.Web.UI.HtmlControls.HtmlInputHidden
    Protected WithEvents hdnVendedName As System.Web.UI.HtmlControls.HtmlInputHidden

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
        If IsPostBack Then
            Helper.SessionKey(Helper.Keys.ProductorCode) = hdnVendedCode.Value
            Helper.SessionKey(Helper.Keys.ProductorName) = hdnVendedName.Value
            Helper.SessionKey(Helper.Keys.VendedorCode) = hdnVendedCode.Value
            Helper.SessionKey(Helper.Keys.VendedorName) = hdnVendedName.Value
            Helper.Redirect(Helper.pages.OnlyMenu)
        Else
            TablaCargar()
        End If
    End Sub

    Private Sub TablaCargar()
        Dim rdr As IDataReader = General.UserCuentasList(Me.GetCuentasList)
        If plError Then Helper.Redirect(Helper.pages.ErrorMostrar, True)

        Dim nPos As Integer = rdr.GetOrdinal("Nombre")
        Dim cNam As String

        Do While rdr.Read()
            Dim oRow As HtmlTableRow = Helper.CreateTableRow()
            If rdr.IsDBNull(nPos) Then
                cNam = String.Empty
            Else
                cNam = rdr.GetString(nPos).Replace(Chr(34), "")
            End If

            oRow.Cells.Add(New HtmlTableCell)
            oRow.Cells(0).InnerHtml = String.Format( _
                "<a href=""#"" onclick=""vbscript:Elegir '{0}', '{1}'"">{0}</a>", _
                rdr("Cuenta"), cNam)
            oRow.Cells(0).Align = "left"

            oRow.Cells.Add(New HtmlTableCell)
            oRow.Cells(1).InnerText = rdr("Nombre")

            tblDatos.Rows.Add(oRow)
        Loop
        rdr.Close()
        rdr.Dispose()
    End Sub

    Private ReadOnly Property GetCuentasList() As String
        Get
            Return CStr(Helper.SessionKey(Helper.Keys.CuentasList)).Replace("|", ", ")
        End Get
    End Property
End Class
