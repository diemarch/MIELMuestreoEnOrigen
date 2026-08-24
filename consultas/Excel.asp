<SCRIPT LANGUAGE="VBScript">
<!--
dim xlApp
dim xlBook
dim xlSheet
dim xlCenter
dim xlNone
dim xlContinuous
dim xlThin
dim xlAutomatic
dim xlDiagonalDown
dim xlDiagonalUp
dim xVersion

Set xlApp = createobject("Excel.Application")
CantidadDeHojas = xlApp.SheetsInNewWorkbook
xlApp.SheetsInNewWorkbook = 1

xVersion = xlApp.version
xVersion = Mid(xVersion, 1, InStr(xVersion, ".") - 1)

Set xlBook = xlApp.Workbooks.Add
Set xlSheet = xlapp.Sheets("Hoja1")
xlapp.Sheets("Hoja1").Select
xlApp.Sheets("Hoja1").Name = "Datos"
if clng(xVersion) >= 10 then
	xlapp.Sheets.Add
	Set xlSheet2 = xlapp.Sheets("Hoja2")
	xlapp.Sheets("Hoja2").Select
	xlApp.Sheets("Hoja2").Name = "Consulta"
end if
xlapp.Sheets("Datos").Select

Barra1.min = 0
Barra1.max = document.all.item("xmlListado").documentelement.childNodes.length 
Barra1.value = 0
xlCenter = -4108
xlNone = -4142
xlContinuous = 1
xlThin = 2
xlAutomatic = -4105
xlDiagonalDown = 5
xlDiagonalUp = 6
xlRowField = 1
xlColumnField = 2
xlPageField = 3
xlSum = -4157
'---------------------------------------------------
'sistema de fecha 1900
xlApp.ActiveWorkbook.PrecisionAsDisplayed = False



if clng(xVersion) >= 10 then
	With xlapp.SpellingOptions
    	.IgnoreMixedDigits = False
	End With

	'formato de numeros
	With xlApp
    	.DecimalSeparator = "."
	    .ThousandsSeparator = ","
    	.UseSystemSeparators = False
	End With

end if
'---------------------------------------------------
xlapp.Cells.Select
xlapp.Selection.Columns.AutoFit

xlapp.Cells.Select
With xlapp.Selection.Font
        .Name = "Arial"
        .Size = 8
End With

for i=0 to document.all.item("xmlListado").documentelement.childNodes.length -1

dim PivotDesdeFila
dim PivotHastaFila
dim PivotLetraHasta

'FORMATO DEL TITULO
 	if document.all.item("xmlListado").documentelement.childNodes(i).tagname = "Titulo" then
		xlapp.range("A" & i+1 & ":" & chr(document.all.item("xmlListado").documentelement.childNodes(i).childNodes.length + 64) & i+1).select
        xlapp.Selection.MergeCells = True
	    xlapp.Selection.Font.Size = 12
	    xlapp.Selection.HorizontalAlignment = xlCenter
	    xlapp.Selection.Font.Bold = True
	end if

'FORMATO DE LA CABECERA
 	if document.all.item("xmlListado").documentelement.childNodes(i).tagname = "Cabecera" then
 		
 		PivotDesdeFila =  i + 1
 		
		xlapp.range("A" & i+1 & ":" & chr(document.all.item("xmlListado").documentelement.childNodes(i).childNodes.length + 64) & i+1).select
	    xlapp.Selection.Font.Bold = True
	    xlapp.Selection.Borders(xlDiagonalDown).LineStyle = xlNone
    	xlapp.Selection.Borders(xlDiagonalUp).LineStyle = xlNone

		'no se le puede poner borde entre celdas cuando tengo seleccionada una sola
		if document.all.item("xmlListado").documentelement.childNodes(i).childNodes.length = 1 then
			hasta = 10
		else
			hasta = 11
		end if
    	for x = 7 to hasta
			with xlapp.Selection.Borders(x)
		        .LineStyle = xlContinuous
        		.Weight = xlThin
		        .ColorIndex = xlAutomatic
			end with    	
    	next
	end if

'FORMATO DE LA FILA DESTACADA
 	if document.all.item("xmlListado").documentelement.childNodes(i).tagname = "Destacado" then
		xlapp.range("A" & i+1 & ":" & chr(document.all.item("xmlListado").documentelement.childNodes(i).childNodes.length + 64) & i+1).select
	    xlapp.Selection.Font.Bold = True
	end if

 	if document.all.item("xmlListado").documentelement.childNodes(i).tagname = "Row" then
		PivotHastaFila = i + 1
	end if

	for ii=0 to document.all.item("xmlListado").documentelement.childNodes(i).childNodes.length -1
		xlSheet.Cells(i+1, ii+1).Value = document.all.item("xmlListado").documentelement.childNodes(I).childNodes(II).Text
		if document.all.item("xmlListado").documentelement.childNodes(I).childNodes(II).attributes.length <> 0 then
			if document.all.item("xmlListado").documentelement.childNodes(I).childNodes(II).attributes.getNamedItem("tipo").text = "fecha" then
				xlSheet.Cells(i+1, ii+1).NumberFormat = "dd/mm/yyyy;@"
			end if
			if document.all.item("xmlListado").documentelement.childNodes(I).childNodes(II).attributes.getNamedItem("tipo").text = "numero" then
				xlSheet.Cells(i+1, ii+1).NumberFormat = "0.00"
			end if
		end if
'ACA SE LLENAN LAS CELDAS CON UN BLANCO PARA QUE NO SOBREPASE EL TEXTO DE LA CELDA ANTERIOR
		if trim(document.all.item("xmlListado").documentelement.childNodes(I).childNodes(II).Text) = "" AND document.all.item("xmlListado").documentelement.childNodes(i).tagname = "Row" then
			xlSheet.Cells(i+1, ii+1).Value = " "
		end if
	next
   	Barra1.value = Barra1.value + 1
next

	xlapp.Sheets("Datos").Select
	xlapp.ActiveWorkbook.ActiveSheet.cells(1,1).select
xlapp.visible=true
xlapp.usercontrol=true

xlApp.SheetsInNewWorkbook = CantidadDeHojas

Set xlApp = Nothing
Set xlBook = Nothing
Set xlSheet = Nothing
history.back
-->
</SCRIPT>