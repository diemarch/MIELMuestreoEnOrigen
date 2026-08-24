Imports System.Text

Public Class ConsultaPedidosBody
    Inherits System.Web.UI.Page

#Region " Código generado por el Diseñador de Web Forms "

    'El Diseñador de Web Forms requiere esta llamada.
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

    End Sub
    Protected WithEvents tblDatos As System.Web.UI.HtmlControls.HtmlTable
    Protected WithEvents hdnUValueToDelet As System.Web.UI.HtmlControls.HtmlInputHidden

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
        If hdnUValueToDelet.Value.Trim() <> String.Empty Then
            If LoteBorrar(hdnUValueToDelet.Value) Then
                hdnUValueToDelet.Value = String.Empty
            Else
                Helper.Redirect(Helper.pages.ErrorMostrar, True)
            End If
        End If
        tblDatos.Visible = False
        DatosCargar(Request("CtaProd").Trim.ToUpper, Request("FecDesde"), Request("FecHasta"))
        tblDatos.Visible = True
    End Sub

    Private Sub DatosCargar(ByVal strCtaProd As String, ByVal strFecDesde As String, ByVal strFecHasta As String)
        Dim oRdr As IDataReader = LoteConsultar(strFecDesde, strFecHasta)
        If plError Then Helper.Redirect(Helper.pages.ErrorMostrar, True)

        Do While oRdr.Read
            Dim i As Long = 0
            Dim oRow As HtmlTableRow = Helper.CreateTableRow()

            'Columna Numero de Lote
            oRow.Cells.Add(New HtmlTableCell)
            oRow.Cells(i).Align = "right"
            oRow.Cells(i).Width = "3%"
            If oRdr("Confirmado") = 0 Then
                oRow.Cells(i).InnerHtml = String.Format( _
                     "<a target=""_parent"" href=""PedidoABM.aspx?Modificacion=1&Clave={0}&CtaProd={1}&FecDesde={2}&FecHasta={3}"">" & _
                        "{4}&nbsp;<img src=""..\imagenes\Modif.gif"" border=""0"" title=""Modificar"">" & _
                     "</a>", _
                     oRdr("uvalue"), strCtaProd, strFecDesde, strFecHasta, oRdr("lote"))

            Else
                oRow.Cells(i).InnerHtml = String.Format( _
                     "<a target=""_parent"" href=""PedidoABM.aspx?Consulta=1&Clave={0}&CtaProd={1}&FecDesde={2}&FecHasta={3}"">" & _
                        "{4}&nbsp;<img src=""..\imagenes\lupa.gif"" border=""0"" title=""Consultar"">" & _
                     "</a>", _
                     oRdr("uvalue"), strCtaProd, strFecDesde, strFecHasta, oRdr("lote"))
                'oRow.Cells(i).InnerText = oRdr("lote")
            End If

            'Columna de Espacio
            i += 1
            oRow.Cells.Add(New HtmlTableCell)
            oRow.Cells(i).Width = "1%"

            'Columna Cuenta del productor
            i += 1
            oRow.Cells.Add(New HtmlTableCell)
            oRow.Cells(i).Width = "9%"
            oRow.Cells(i).Align = "left"
            oRow.Cells(i).InnerText = oRdr("productor")

            'Columna nombre del productor
            i += 1
            oRow.Cells.Add(New HtmlTableCell)
            oRow.Cells(i).Width = "24%"
            oRow.Cells(i).InnerText = oRdr("nomproductor")

            'Columna Cuenta del vendedor
            i += 1
            oRow.Cells.Add(New HtmlTableCell)
            oRow.Cells(i).Width = "9%"
            oRow.Cells(i).Align = "left"
            oRow.Cells(i).InnerText = oRdr("vendedor")

            'Columna nombre del vendedor
            i += 1
            oRow.Cells.Add(New HtmlTableCell)
            oRow.Cells(i).Width = "24%"
            oRow.Cells(i).InnerText = oRdr("nomvendedor")

            'Columna Fecha
            i += 1
            oRow.Cells.Add(New HtmlTableCell)
            oRow.Cells(i).Align = "center"
            oRow.Cells(i).Width = "9%"
            oRow.Cells(i).InnerText = oRdr("fecpedido")

            'Columna Cantidad de Tambores
            i += 1
            oRow.Cells.Add(New HtmlTableCell)
            oRow.Cells(i).Align = "center"
            oRow.Cells(i).Width = "4%"
            oRow.Cells(i).InnerHtml = String.Format( _
                "<a href=""#"" onclick=""vbScript:TamboresMostrar {0}, '{2}'"">{1}</a>", _
                oRdr("uvalue"), oRdr("tambores"), oRdr("lote"))

            'Columna Status del pedido
            i += 1
            oRow.Cells.Add(New HtmlTableCell)
            oRow.Cells(i).Align = "center"
            oRow.Cells(i).Width = "5%"
            If oRdr("Confirmado") = 0 Then
                Dim oCT As New StringBuilder( _
                    "<img border=""0"" src=""../imagenes/noconfirmado.gif"">")
                If Helper.SessionKey(Helper.Keys.EligeProductor) Then
                    oCT.Append("&nbsp;")
                    oCT.AppendFormat("<a href=""#"" onClick=""vbscript:LoteBorrar {0}"" " & _
                        "title=""Borra el Lote"">" & _
                        "<img border=""0"" src=""../imagenes/borrarlote.gif"" width=""13"" height=""13"" >", _
                        oRdr("uvalue"))
                End If
                oRow.Cells(i).InnerHtml = oCT.ToString()
            Else
                oRow.Cells(i).InnerHtml = _
                    "<img border=""0"" src=""../imagenes/confirmado.gif"" >"
            End If

            'Columna Icono de Reimpresion
            i += 1
            oRow.Cells.Add(New HtmlTableCell)
            oRow.Cells(i).Align = "center"
            oRow.Cells(i).Width = "4%"
            oRow.Cells(i).InnerHtml = String.Format( _
                "<a href=""#"" onclick=""vbscript:TamboresImprimir '{0}',{1}"">" & _
                "<img border=""0"" src=""../imagenes/reimprimir.gif"" >" & _
                "</a>", oRdr("uvalue"), oRdr("tambores"))
            tblDatos.Rows.Add(oRow)
        Loop
        oRdr.Close()
        oRdr.Dispose()
    End Sub
End Class
