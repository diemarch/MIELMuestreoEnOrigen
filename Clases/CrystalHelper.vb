Imports CrystalDecisions.CrystalReports.Engine
Imports CrystalDecisions.Shared
Imports System.IO
Imports System.Text
Imports System.Web

Class CrystalHelper
    Public Const EXPORT_FOLDER = "PDFExportFiles"

    Private _Lote As LoteInfo
    Private _Data As DataSet

    Private _MainReport As ReportDocument
    Private _ExportPath As String

    Public Shared Function EtiquetasImprimir(ByVal Lote As LoteInfo, ByVal Tambores() As TamborInfo) As String
        Dim hlp As New CrystalHelper
        hlp.EtiquetasGenerar(Lote, Tambores)
        Return hlp.ServerLinkPath
    End Function

    Public Shared Sub TempFilesBorrar(ByVal SessionId As String)
        Dim cFilter As String = String.Format("{0}\{0}*.*", EXPORT_FOLDER, SessionId)
        Dim files As String() = Directory.GetFiles(cFilter)
        For i As Integer = 0 To files.Length - 1
            File.Delete(files(i))
        Next i
    End Sub

    Public ReadOnly Property PathToFileName() As String
        Get
            Return String.Format("{0}{1}", _ExportPath, FileName)
        End Get
    End Property

    Private Sub EtiquetasGenerar(ByVal Lote As LoteInfo, ByVal Tambores() As TamborInfo)
        _Lote = Lote
        _Data = GenerateXmlSource(Tambores)

        ReportOpen()
        SubReportOpen("EtiquetasChicas.rpt")
        If Lote.MEnPro Then SubReportOpen("EtiquetasFajas.rpt")
        ReportExport()
        ResourceClear()
    End Sub

    Private Function GenerateXmlSource(ByVal Tambores() As TamborInfo) As DataSet
        Dim outDS As New DataSet("Tambores")
        Dim dt As DataTable = outDS.Tables.Add("Tambor")
        dt.Columns.Add("numero", GetType(String))
        For i As Integer = 0 To Tambores.Length - 1
            Dim values As Object() = {CodigoBarraGenerar(Tambores(i).Numero)}
            dt.Rows.Add(values)
        Next i
        Return outDS
    End Function

    Private Sub ReportOpen()
        _MainReport = New EtiquetasGrandes
        _MainReport.PrintOptions.PaperSize = CrystalDecisions.Shared.PaperSize.PaperA4
        SetReportParameters(_MainReport, False)
    End Sub

    Private Sub SubReportOpen(ByVal reportName As String)
        Dim SubReport As ReportDocument = _MainReport.OpenSubreport(reportName)
        SetReportParameters(SubReport, True)
    End Sub

    Private Sub SetReportParameters(ByVal rep As ReportDocument, ByVal onlyData As Boolean)
        If onlyData Then
            rep.RecordSelectionFormula = ""
        Else
            With _Lote
                Dim cSalExt As String = String.Format("{0} {1}", _
                        IIf(_Lote.ExisSE, "V", String.Empty), _Lote.SalExt).Trim
                Dim cAnoExt As String
                If (IsNothing(.AnoExt) OrElse .AnoExt = 0) Then
                    cAnoExt = "."
                Else
                    cAnoExt = String.Format("Año: {0}", .AnoExt.ToString("00"))
                End If
                rep.SetParameterValue("Productor", .Produc.Codigo)
                rep.SetParameterValue("NumeroRenapa", .Renapa)
                rep.SetParameterValue("SalaExtraccion", cSalExt)
                rep.SetParameterValue("NumeroLote", .NroLot)
                rep.SetParameterValue("SeñalFaja", .MEnPro)
                rep.SetParameterValue("AnoExtraccion", cAnoExt)
            End With
        End If
        rep.SetDataSource(_Data)
    End Sub

    Private Sub ReportExport()
        ExportDirectoryCheck()
        GeneratePDFFile()
    End Sub

    Private Sub ExportDirectoryCheck()
        With HttpContext.Current.Request
            _ExportPath = .PhysicalApplicationPath + EXPORT_FOLDER + "\"
            If Not Directory.Exists(_ExportPath) Then
                Directory.CreateDirectory(.PhysicalApplicationPath + "Exports\")
            End If
        End With
    End Sub

    Private Sub GeneratePDFFile()
        Dim mt As MemoryStream = _MainReport.ExportToStream(ExportFormatType.PortableDocFormat)
        Dim fs As FileStream = File.Open(PathToFileName, FileMode.Create)
        fs.Write(mt.ToArray(), 0, mt.Length)
        fs.Close()
    End Sub

    Public ReadOnly Property ServerLinkPath() As String
        Get
            Return String.Format("../{0}/{1}", EXPORT_FOLDER, FileName)
        End Get
    End Property

    Private ReadOnly Property FileName() As String
        Get
            Return String.Format("{0}.pdf", HttpContext.Current.Session.SessionID)
        End Get
    End Property

    Private Sub ResourceClear()
        _MainReport.Close()
        _MainReport.Dispose()
        _Data.Dispose()
    End Sub
End Class





