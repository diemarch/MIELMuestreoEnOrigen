Public Class PedidoPrint2
    Inherits System.Web.UI.Page

#Region " Código generado por el Diseñador de Web Forms "

    'El Diseñador de Web Forms requiere esta llamada.
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

    End Sub
    Protected WithEvents tblEtique As System.Web.UI.HtmlControls.HtmlTable
    Protected WithEvents tblEtique2 As System.Web.UI.HtmlControls.HtmlTable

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
            'Dim Tambores() As TamborInfo = Session("Tambores")
            'Dim cTambor As String
            'Session.Remove("Tambores")

            Dim Tambores() As TamborInfo
            Dim cTambor As String

            If Request("Origen") <> "" Then
                If Request("Origen").ToUpper = "CONSULTAPEDIDOSBODY" Then
                    Dim TareaTemp As New BSC.Data.DBTarea
                    Dim strConsulta As String = String.Format( _
                                "SELECT numcorela " & _
                                "FROM MPesaje " & _
                                "WHERE numcorconc={0}", Request("Clave"))
                    Dim ReaderTemp As IDataReader = TareaTemp.GetDataReader(strConsulta)
                    Dim intTambIndice As Integer = 0

                    If TareaTemp.HuboErrores Then Response.Redirect("ErrorMostrar.aspx", True)
                    While ReaderTemp.Read
                        ReDim Preserve Tambores(intTambIndice)
                        Tambores(intTambIndice).Numero = ReaderTemp("numcorela")
                        intTambIndice += 1
                    End While
                    ReaderTemp.Close()
                    ReaderTemp.Dispose()
                End If
            Else
                Tambores = Session("Tambores")
                Session.Remove("Tambores")
            End If

            If Tambores Is Nothing Then Exit Sub


            'Para la impresion de codigos de barras en hojas de tamaño 14x21 probar con las sig. fuentes y tamaños:
            'fuente:IntHrP72DmTt; tamaño=250
            'fuente:IntHrP72DlTt; tamaño=250
            'fuente:IntHrP60DmTt; tamaño=250
            'fuente:IntHrP60DlTt; tamaño=250
            'Todas generan codigos de barras de igual altura pero el ancho de las barras varia de una a otra
            'siendo las Dl mas gruesas que las Dm y las 60 mas gruesas que las 72.
            Dim oRow As HtmlTableRow
            Dim oCell As HtmlTableCell
            For nInd As Integer = 0 To Tambores.Length - 1
                'Agregar Espacio
                tblEtique.Rows.Add(NewRowCell("15.8mm"))
                'Agregar Encabezado
                oRow = NewRowCell("10mm")
                oRow.Cells(0).Attributes("style") = String.Format( _
                    "FONT-SIZE: 30px; FONT-FAMILY: Tahoma;{0}", _
                    oRow.Cells(0).Attributes("style"))
                oRow.Cells(0).InnerHtml = "ASOCIACION DE COOPERATIVAS ARGENTINAS"
                tblEtique.Rows.Add(oRow)
                'Agregar Espacio
                tblEtique.Rows.Add(NewRowCell("12.5mm"))
                'Agregar Codigo de Barras
                cTambor = CodigoBarraGenerar(Tambores(nInd).Numero)
                oRow = NewRowCell("87.3mm")
                'oRow.Cells(0).Attributes("style") = String.Format( _
                '    "FONT-SIZE: 87.3mm; TEXT-TRANSFORM: uppercase; FONT-FAMILY: IntHrP60DmTt;{0}", _
                '    oRow.Cells(0).Attributes("style"))
                oRow.Cells(0).Attributes("style") = String.Format( _
                    "FONT-SIZE: 87.3mm;{0}", _
                    oRow.Cells(0).Attributes("style"))
                oRow.Cells(0).InnerHtml = String.Format( _
                            "<font face=""IntHrP60DmTt"">{0}</font>", cTambor)
                tblEtique.Rows.Add(oRow)
                'Agrega un espacio para generar un salto de pagina.
                If nInd Mod 2 = 1 Then
                    'Agregar Espacio
                    'tblEtique.Rows.Add(NewRowCell("1mm"))
                End If
            Next nInd
            'Impresion de las etiquetas chicas.
            For nInd As Integer = 0 To Tambores.Length - 1
                cTambor = CodigoBarraGenerar(Tambores(nInd).Numero)
                oRow = New HtmlTableRow
                For nCol As Integer = 0 To 1
                    oCell = New HtmlTableCell
                    With oCell
                        .Align = "center"
                        .VAlign = "center"
                        .Attributes("style") = "HEIGHT: 25mm; FONT-SIZE: 15mm"
                        .InnerHtml = String.Format( _
                                    "<font face=""IntHrP60DmTt"">{0}</font>", cTambor)
                    End With
                    oRow.Cells.Add(oCell)
                Next nCol
                tblEtique2.Rows.Add(oRow)
            Next nInd
        End If
    End Sub

    Private Function NewRowCell(ByVal strHeight As String) As HtmlTableRow
        'Esta funcion crea una fila con una celda dentro.
        'Algunas de las propiedades de la celda son seteadas, y la celda se coloca con la altura especificada 
        'como parametro.
        Dim oCell As HtmlTableCell = New HtmlTableCell
        Dim oRow As HtmlTableRow = New HtmlTableRow

        oCell.Attributes("style") = String.Format("HEIGHT: {0}", strHeight)
        oCell.Align = "center"
        oCell.VAlign = "center"
        oRow.Cells.Add(oCell)
        Return oRow
    End Function
End Class
