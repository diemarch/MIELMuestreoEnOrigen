Public Class DatosTambores
    Inherits System.Web.UI.Page

#Region " Código generado por el Diseñador de Web Forms "

    'El Diseñador de Web Forms requiere esta llamada.
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

    End Sub
    Protected WithEvents tblTambores As System.Web.UI.HtmlControls.HtmlTable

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
        Dim cSql As String = String.Format( _
                        "SELECT numcorela, Nvl(obsrechazo, '-----') AS obsrechazo " & _
                        "FROM MPesaje " & _
                        "WHERE numcorconc={0}", Request("Clave"))

        Dim oDB As New BSC.Data.DBTarea
        Dim oRdr As IDataReader = oDB.GetDataReader(cSql)
        If oDB.HuboErrores Then Response.Redirect(Helper.Url(Helper.pages.ErrorMostrar), True)

        tblTambores.Rows(0).Cells(0).InnerText = String.Format("Lote Nº: {0}", Request("Lote"))
        Do While oRdr.Read
            Dim oRow As New HtmlTableRow
            For i As Integer = 0 To oRdr.FieldCount - 1
                Dim oCell As New HtmlTableCell
                oCell.InnerText = CStr(oRdr(i))
                oRow.Cells.Add(oCell)
            Next i
            tblTambores.Rows.Add(oRow)
        Loop
        oRdr.Close()
        oRdr.Dispose()
    End Sub
End Class
