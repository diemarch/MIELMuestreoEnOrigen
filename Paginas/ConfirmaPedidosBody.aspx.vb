Imports BSC.Data.Configuracion

Public Class ConfirmaPedidosBody
    Inherits System.Web.UI.Page


#Region " Código generado por el Diseñador de Web Forms "

    'El Diseñador de Web Forms requiere esta llamada.
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

    End Sub
    Protected WithEvents tblDatos As System.Web.UI.HtmlControls.HtmlTable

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
        tblDatos.Visible = False
        DatosCargar(Request("Estado"), Request("DesFec"), Request("HasFec"))
        tblDatos.Visible = True
    End Sub

    Private Sub DatosCargar(ByVal estado As Integer, ByVal desFecha As String, ByVal hasFecha As String)
        Dim rdr As IDataReader = LoteStatusList(estado, desFecha, hasFecha)
        If plError Then Response.Redirect("ErrorMostrar.aspx", True)
        

        Dim cFmt As String = Helper.CfgRead(Helper.ConfigKeys.DateFormat)

        Do While rdr.Read
            Dim oRow As New HtmlTableRow
            Dim nCol As Long = 0
            oRow.Attributes("onclick") = "javascript:mClk(this);"
            oRow.Attributes("onmouseout") = "javascript:mOut(this,'');"
            oRow.Attributes("onmouseover") = "javascript:mOvr(this,'#F2F2F2');"

            'Columna Numero de Lote
            oRow.Cells.Add(New HtmlTableCell)
            oRow.Cells(nCol).Align = "Left"
            oRow.Cells(nCol).Width = "7%"
            If rdr("Confirmado") = 1 Then
                oRow.Cells(nCol).InnerText = rdr("lote")
            Else
                oRow.Cells(nCol).InnerHtml = String.Format( _
                    "<input type=""checkbox"" name=""chkSelect"" id=""{0}"" style=""CURSOR:hand;"">&nbsp;{1}", _
                    rdr("UValue"), rdr("lote"))
            End If

            'Columna Cuenta del productor
            nCol += 1
            oRow.Cells.Add(New HtmlTableCell)
            oRow.Cells(nCol).Width = "9%"
            oRow.Cells(nCol).Align = "left"
            oRow.Cells(nCol).InnerText = rdr("productor")

            'Columna nombre del productor
            nCol += 1
            oRow.Cells.Add(New HtmlTableCell)
            oRow.Cells(nCol).Width = "25%"
            If Convert.IsDBNull(rdr("NomProductor")) Then
                oRow.Cells(nCol).InnerHtml = "&nbsp;"
            Else
                oRow.Cells(nCol).InnerText = rdr("nomproductor")
            End If


            'Columna Cuenta del vendedor
            nCol += 1
            oRow.Cells.Add(New HtmlTableCell)
            oRow.Cells(nCol).Width = "9%"
            oRow.Cells(nCol).Align = "left"
            oRow.Cells(nCol).InnerText = rdr("vendedor")

            'Columna nombre del vendedor
            nCol += 1
            oRow.Cells.Add(New HtmlTableCell)
            oRow.Cells(nCol).Width = "25%"
            oRow.Cells(nCol).InnerText = rdr("nomvendedor")

            'Columna Fecha
            nCol += 1
            oRow.Cells.Add(New HtmlTableCell)
            oRow.Cells(nCol).Align = "center"
            oRow.Cells(nCol).Width = "12%"
            oRow.Cells(nCol).InnerText = Format(rdr("fecpedido"), cFmt)

            'Columna Cantidad de Tambores
            nCol += 1
            oRow.Cells.Add(New HtmlTableCell)
            oRow.Cells(nCol).Align = "center"
            oRow.Cells(nCol).Width = "3%"
            oRow.Cells(nCol).InnerHtml = String.Format( _
                "<a href=""#"" onclick=""vbscript:TamboresMostrar {0}, '{2}'"">{1}</a>", _
                rdr("uvalue"), rdr("tambores"), rdr("lote"))

            tblDatos.Rows.Add(oRow)
        Loop
        rdr.Close()
        rdr.Dispose()
    End Sub
End Class
