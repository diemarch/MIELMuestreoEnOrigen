<!--#include file="controlautentica.inc"-->
<!--#include file="SacaEspecial.asp"-->

<%
dim oconect
dim orecord
set oconect = server.createobject("ADODB.connection")
set orecord = server.createobject("ADODB.recordset")

oconect.open Application("DSN"), Application("user"), Application("passw")

dim strsql
	strsql = "" 
	strsql = strsql & " select A.NOMCTA, A.CUENTA, A.CUITVEND, A.PLANTA, A.NOMPLANTA, "
	strsql = strsql & " Decode(A.TDOCVEND,0,'ALTO',1,'PETISO') as TIPOTAMBOR, "
	strsql = strsql & " A.NOMGRANO as Producto,"
	strsql = strsql & " A.COMCUENTA as CExportador, A.COMNOMBRE as Exportador, A.CUITCOMP, "   'Datos de ACA
	strsql = strsql & " A.COMPROB as NCOMPROBANTE, A.NOMCOMPROB as Comprobante, "
	strsql = strsql & " A.PATCHASIS as PATCHASIS, A.PATACOPL as PATACOPL, "
	strsql = strsql & " to_char(nvl(A.ORIBRUTO,0)-nvl(A.ORITARA,0)) as KGS_ORIGEN, "
	strsql = strsql & " A.CARPORTE as CARPORTE, A.REMITO, A.LOTENUME, "
	strsql = strsql & " to_char(A.FECING, 'DD/MM/YYYY') as FECING, A.CONTORIG, "
	strsql = strsql & " to_char(A.FECPEDIDO, 'DD/MM/YYYY') as FECPEDIDO, "
	strsql = strsql & " A.GRADO as GRADO, "
	strsql = strsql & " Decode(A.GRADO,0,'',1,'APROBADO',2,'RECHAZADO') as NITROF, A.NITROFURANO, "
	strsql = strsql & " A.CODPROCEDE, A.NOMPROCEDE as Procedencia, A.NUMVAGON, A.ROMANEO, "
	strsql = strsql & " to_char(nvl(A.KGSBRUTOS,0)) as KGSBRUTOS, "
	strsql = strsql & " to_char(nvl(A.KGSNETOS,0)) as KGSNETOS, "
	strsql = strsql & " A.OBSCALIDAD as OBSCALIDAD, "
	strsql = strsql & " STATUS as STATUS, "
'	strsql = strsql & " CASE A.NITROFURANO WHEN NULL THEN 'SIN RESULTADO' ELSE 'CON RESULTADO' END as NITRORESU, "
	strsql = strsql & " NVL2(nitrofurano,to_char(DECODE( SIGN(151 - TO_NUMBER(NITROFURANO)),1,0,(NITROFURANO/1000))),'SIN RESULTADO') as NITRORESU, "
'	strsql = strsql & " Decode(A.NITROFURANO,NULL,'SIN RESULTADO',0,NITROFURANO) as NITRORESU, "
	strsql = strsql & " Decode(A.STATUS,0,'PENDIENTE DE DESCARGA',80,'SIN CALIDAD',200,'CON CALIDAD') as STATUSNOM, "
	strsql = strsql & " A.NUMCORELA, A.LOTENRO, "
	strsql = strsql & " to_char(A.UVALUEEMBAR,'999,999,999') as UVALUEEMBAR, "
	strsql = strsql & " Decode(A.OBSCALIDAD,1,'CONFORME',2,'RECHAZADO',3,'FUERA DE CONDICION',9,'BAJA') as TAMBORESTADO, "
	strsql = strsql & " to_char(nvl(A.KGSVOLATIL,0)) as KGSVOLATIL, "
	strsql = strsql & " A.NUMCORREL as NUMCORREL, A.NUMANALISIS, A.COLOR, A.TIPOANA, "
	strsql = strsql & " nvl(A.PORHUME,0) as PORHUME, "	
	strsql = strsql & " B.Nombre as Procedencia "	
	strsql = strsql & " from VMPESAJEMIEL A, TB_Proce B"
	strsql = strsql & " WHERE (TIPOANA=1 OR TIPOANA IS NULL)"
	strsql = strsql & " AND B.CODIGO (+)= A.CODPROCEDE "
	
	if request("xselect")=1 then ' se compara contra fecha de creación de lote, condición(status) y cuenta

		if trim(request("xstatus"))<>"S" then ' CON RESULTADO O SIN FILTRO lo compara con la fecha de pedido
			strsql = strsql & " AND to_date(to_char(FECPEDIDO,'dd/mm/yyyy'),'dd/mm/yyyy') >= to_date('" & request("xper1") & "','dd/mm/yyyy') "
			strsql = strsql & " AND to_date(to_char(FECPEDIDO,'dd/mm/yyyy'),'dd/mm/yyyy') <= to_date('" & request("xper2") & "','dd/mm/yyyy') "

		else ' SIN RESULTADO lo compara con la fecha de ingreso
			strsql = strsql & " AND to_date(to_char(FECING,'dd/mm/yyyy'),'dd/mm/yyyy') >= to_date('" & request("xper1") & "','dd/mm/yyyy') "
			strsql = strsql & " AND to_date(to_char(FECING,'dd/mm/yyyy'),'dd/mm/yyyy') <= to_date('" & request("xper2") & "','dd/mm/yyyy') "
		end if

		if trim(request("xstatus"))<>"" then
			strsql = strsql & " AND (trim(NVL2(NITROFURANO,'C','S'))) = '" &(trim(request("xstatus")))& "'"   ' La segunda opción es si es NULO
		end if

		if trim(request("zcuenta"))<>"" then
			strsql = strsql & "AND ((upper(trim(CUENTA)))  LIKE '" &(ucase(trim(request("zcuenta"))))& "%'"
			strsql = strsql & "OR  (upper(trim(CUITVEND))) LIKE '" &(ucase(trim(request("zcuenta"))))& "%'"
			strsql = strsql & "OR  (upper(trim(NOMCTA)))   LIKE '" &(ucase(TRIM(request("zcuenta"))))& "%')" 
		end if

	end if

	if request("xselect")=2 then ' compara contra Lote DESDE HASTA

		if trim(request("xloted"))<>"" then
			strsql = strsql & " AND ((LOTENRO)) >= " &(request("xloted"))& ""
		end if
	
		if trim(request("xloteh"))<>"" then
			strsql = strsql & " AND ((LOTENRO)) <= " &(request("xloteh"))& ""
		end if

	end if	
	

	if request("xselect")=3 then ' compara contra Tambor
	
		if trim(request("xtambor"))<>"" then
			strsql = strsql & " AND ((NUMCORELA)) = " &(request("xtambor"))& ""
		end if
	
	end if

	if request("xselect")=4 then ' compara contra Análisis
	
		if trim(request("xanalisis"))<>"" then
			strsql = strsql & " AND ((NUMANALISIS)) = " &(request("xanalisis"))& ""
		end if

	end if
				
	if session("filtrocuentas") <> "" then
		strsql = strsql & " AND (A.CUENTA IN " & session("filtrocuentas") & ") "
	end if
	strsql = strsql & " ORDER BY A.NUMCORELA, A.FECPEDIDO "
	
	orecord.open strsql, oconect
	
%>
<html>

<head>
<meta http-equiv="Content-Type" content="text/html; charset=windows-1252">
<meta name="GENERATOR" content="Microsoft FrontPage 6.0">
<meta name="ProgId" content="FrontPage.Editor.Document">
<title>Consulta Tambores de Miel</title>
<link rel="stylesheet" type="text/css" href="estilo_normal.css">
<meta name="Microsoft Border" content="none">
</head>
<body topmargin="0" leftmargin="0" >
<table  cellpadding="0" cellspacing="0" style="border-collapse: collapse" bordercolor="#111111" width="100%" id="AutoNumber1">
	<tr>
		<td width="33%">&nbsp;</td>
		<td width="33%">&nbsp;</td>
		<td width="34%">&nbsp;</td>
	</tr>
	<tr>
		<td width="33%">&nbsp;</td>
		<td width="33%">&nbsp;</td>
		<td width="34%">&nbsp;</td>
	</tr>
	<tr>
		<td width="33%">&nbsp;</td>
		<td width="33%">
			<p align="center">
    		<object classid="clsid:35053A22-8589-11D1-B16A-00C0F0283628" 
			id="Barra1" 
			CODEBASE="http://basweb.acacoop.com.ar/CommonObject/mscomctl.cab"
			width="148" 
			height="14">
				<param name="_ExtentX" value="3916">
				<param name="_ExtentY" value="370">
				<param name="_Version" value="393216">
				<param name="BorderStyle" value="0">
				<param name="Appearance" value="1">
				<param name="MousePointer" value="0">
				<param name="Enabled" value="1">
				<param name="OLEDropMode" value="0">
				<param name="Min" value="0">
				<param name="Max" value="100">
				<param name="Orientation" value="0">
				<param name="Scrolling" value="1">
			</object>
		</td>
		<td width="34%">&nbsp;</td>
	</tr>
	<tr>
		<td width="33%"></td>
		<td width="33%">&nbsp;</td>
		<td width="34%">&nbsp;</td>
	</tr>
	<tr>
		<td width="33%">&nbsp;</td>
		<td width="33%">&nbsp;</td>
		<td width="34%">&nbsp;</td>
	</tr>
</table>

<%if orecord.eof then
%>
	<xml id="xmlListado">
	<?xml version="1.0"?>
		<Rows>
			<Row>
				<a></a>
				<b></b>
				<c></c>
				<d></d>
			</Row>
			<Destacado>
				<a>*** No se registran movimientos ***</a>
				<b></b>
				<c></c>
				<d></d>
			</Destacado>
		</Rows>
	</xml>

<%else
dim xtambor
xtambor=request("xtambor")
%>

<xml id="xmlListado">
<?xml version="1.0" encoding="ISO-8859-1"?>
<Rows>
	<Titulo><a>Consulta Tambores de Miel 
			</a><b></b><c></c><d></d><e></e><f></f><g></g><h></h><i></i><j></j><k></k><l></l><m></m><n></n><o></o><p></p><q></q><r></r></Titulo><Rows><a></a><b></b><c></c><d></d><e></e><f></f><g></g><h></h><i></i><j></j><k></k><l></l><m></m><n></n><o></o><p></p><q></q><r></r></Rows><Destacado><%if request("xselect")="1" then%><a>Fecha Desde: <%=request("xper1")
			%></a><b></b><c>Hasta <%=request("xper2")
			%></c><%else%><a></a><b></b><c></c><%end if%><d></d><%if request("xstatus")="" AND request("xselect")="1" then%><e><%
			%></e><%end if%><%if request("xstatus")="C" AND request("xselect")="1" then%><e>Status: CON RESULTADO <%
			%></e><%end if%><%if request("xstatus")="S" AND request("xselect")="1" then%><e>Status: SIN RESULTADO <%
			%></e><%end if%><f></f><%if trim(request("xcuenta"))<>"" AND request("xselect")="1" then%><g>Cuenta: <%=request("xcuenta")
			%></g><%else%><g></g><%end if%><h></h><%if trim(request("xtambor"))<>"" AND request("xselect")="3" then%><i>Nro. Tambor: <%=request("xtambor")
			%></i><%else%><i></i><%end if%><j></j><%if trim(request("xanalisis"))<>"" AND request("xselect")="4" then%><k>Análisis: <%=request("xanalisis")
			%></k><%else%><k></k><%end if%><l></l><%if trim(request("xloted"))<>"" AND request("xselect")="2" then%><m>Lote Desde:<%=request("xloted")
			%></m><%else%><k></k><%end if%><n></n><%if trim(request("xloteh"))<>"" AND request("xselect")="2" then%><o>Hasta:<%=request("xloteh")
			%></o><%else%><o></o><%end if%><p></p><q></q><r></r></Destacado><Rows><a></a><b></b><c></c><d></d><e></e><f></f><g></g><h></h><i></i><j></j><k></k><l></l><m></m><n></n><o></o><p></p><q></q><r></r></Rows><Cabecera><a>Cuenta
			</a><b>Fecha
			</b><%if session("OcultaCondicion")="N" then %><c>Condición
			</c><%end if%><d>Tambor
			</d><e>Nº Lote
			</e><%if session("supervisor") = "Y" OR session("interno") = "Y" OR session("veMiel") = "Y" then%><f>Color
			</f><g>Humedad
			</g><%end if%><h>Nitrofurano
			</h><i>Estado Tambor
			</i><j>Procedencia
			</j><k>Destino
			</k><l>Renapa
			</l><m>Tipo Tambor
			</m><n>Sala Extracción
			</n><o>Sala Homog.
			</o><p>Romaneo
			</p><%if session("supervisor") = "Y" OR session("interno") = "Y" OR session("veMiel") = "Y" then%><q>Embarque
			</q><%end if%></Cabecera><%
dim NomCta
dim FecIng
dim StatusNom
dim Tambor
dim KGS_Origen
dim Color
dim PorHume
dim Nitrofurano
dim TamborEstado
dim NomProcede
dim NomDestino
dim ContOrig
dim TipoTambor
dim SalaExtr
dim SalaHomo
'dim Lote
dim Romaneo
dim Embarque

	
do while not orecord.eof
	NomCta		= orecord("NOMCTA")
	FecIng		= orecord("FECPEDIDO")
	StatusNom	= orecord("NITRORESU")
	Tambor		= orecord("NUMCORELA")
	KGS_Origen	= orecord("LOTENRO")
	Color		= orecord("COLOR")
	PorHume		= FORMATNUMBER(orecord("PORHUME"),2)
	Nitrofurano	= orecord("NITROF")
	TamborEstado= orecord("TAMBORESTADO")
	NomProcede	= orecord("CODPROCEDE")&" - "&orecord("PROCEDENCIA")
	NomDestino	= orecord("PLANTA")&" - "&orecord("NOMPLANTA")
	ContOrigen	= orecord("CONTORIG")
	TipoTambor	= orecord("TIPOTAMBOR")
	if orecord("NCOMPROBANTE")="11" then
		SalaExtr	= orecord("NUMVAGON")
		SalaHomo	= ""
	end if
	if orecord("NCOMPROBANTE")="12" then
		SalaExtr	= ""
		SalaHomo	= orecord("NUMVAGON")
	end if
	'Lote		= orecord("LOTENRO")
	Romaneo		= orecord("ROMANEO")
	Embarque	= orecord("UVALUEEMBAR")
	orecord.movenext
	
%><Row><a><%=NomCta
	%></a><b><%=FecIng
	%></b><%if session("OcultaCondicion")="N" then %><c><%=StatusNom
	%></c><%end if%><d><%=Tambor
	%></d><e><%=KGS_Origen
	%></e><%if session("supervisor") = "Y" OR session("interno") = "Y" OR session("veMiel") = "Y" then%><f><%=Color
	%></f><g><%=PorHume
	%></g><%end if%><h><%=Nitrofurano
	%></h><i><%=TamborEstado
	%></i><j><%=NomProcede
	%></j><k><%=NomDestino
	%></k><l><%=ContOrigen
	%></l><m><%=TipoTambor
	%></m><n><%=SalaExtr
	%></n><o><%=SalaHomo
	%></o><p><%=Romaneo
	%></p><%if session("supervisor") = "Y" OR session("interno") = "Y" OR session("veMiel") = "Y" then%><q><%=Embarque
	%></q><%end if%></Row><%
loop%></Rows></xml>
<%
end if
orecord.close
set orecord = nothing%>
<!--#include file="Excel.asp"-->
</body>
</html>