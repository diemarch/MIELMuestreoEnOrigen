<!--#include file="controlautentica.inc"-->
<%controlautentica()%>
<!--#include file="../SacaEspecial.asp"-->
<%session("visualizacion") = "E"%>
<%dim oconect
dim orecord
dim strSQL
set oconect = server.createobject("ADODB.connection")
set orecord = server.createobject("ADODB.recordset")

oconect.open  Application("DSN"),Application("usuario"),Application("pass")

If Request("xMuestra") = "CC" Then
	strSQL = "SELECT (d.FRYE1 || d.FRPE1) AS dperiodo,"
	strSQL = strSQL & " d.FRYE1 as Danio, d.FRPE1 as Dmes,"
	strSQL = strSQL & " (k.FRYE1 || k.FRPE1) AS kperiodo," 
	strSQL = strSQL & " k.FRYE1 as kanio, k.FRPE1 as kmes"
	strSQL = strSQL & " FROM"
	strSQL = strSQL & " (SELECT FRYE1, FRPE1 FROM xT001B WHERE MANDT=300 AND RRCTY=0 AND BUKRS=1 AND MKOAR IN ('D')) D,"
	strSQL = strSQL & " (SELECT FRYE1, FRPE1 FROM xT001B WHERE MANDT=300 AND RRCTY=0 AND BUKRS=1 AND MKOAR IN ('K')) K"
	orecord.open strsql , oconect
	if orecord("dperiodo") <= orecord("kperiodo") then
		mesactual = orecord("kmes")
		anioactual = orecord("kanio")
	else
		mesactual = orecord("dmes")
		anioactual = orecord("danio")
	end if

	orecord.close


	strSQL = "SELECT xda_periodo_ant(300, "
	strSQL = strSQL & " substr(xda_mes(300, " & anioactual & "," & mesactual & "),length(xda_mes(300, " & anioactual & "," & mesactual & "))-3,4),"
	strSQL = strSQL & " substr(xda_mes(300, " & anioactual & "," & mesactual & "),1,length(xda_mes(300, " & anioactual & "," & mesactual & ")) - 4))" 
	strSQL = strSQL & " as periodoant FROM dual"
	orecord.open strSQL , oconect
	anioanterior = mid(orecord("periodoant"),1,4)
	mesanterior = mid(orecord("periodoant"),5,2)
	orecord.close
	
	strSQL = "SELECT TO_CHAR(calculasaldo(300, " & session("gcuenta") 
	strSQL = strSQL & " ," & anioanterior & "," & mesanterior & "),'999,999,999,999.99')"
	strSQL = strSQL & "	as saldoanterior "
	strSQL = strSQL & "	FROM dual"
	orecord.open strSQL , oconect
	dim SaldoAnterior
	SaldoAnterior = 0
	if not orecord.eof then
		session.lcid=1033
		SaldoAnterior = ccur(orecord("SaldoAnterior"))
	end if
	orecord.close
End If

session.lcid = 11274
strSQL = "SELECT to_date(substr(budat,7,2) || '/' || substr(budat,5,2) || '/' || substr(budat,1,4))  - TO_DATE('01/01/1900','DD/MM/YYYY') + 2 as fechaorigen,"
strSQL = strSQL & " to_date(substr(zfbdt,7,2) || '/' || substr(zfbdt,5,2) || '/' || substr(zfbdt,1,4)) - TO_DATE('01/01/1900','DD/MM/YYYY') + 2 as fechavalor,"
strSQL = strSQL & " blart as tipo,"
strSQL = strSQL & " belnr as numinterno,"
strSQL = strSQL & " xblnr as numexterno,"
strSQL = strSQL & " sgtxt as detalle,"
strSQL = strSQL & " dmbtr as moneda,"
strSQL = strSQL & " DECODE(shkzg,'S',TO_CHAR(dmbtr,'999,999,999,990.00'),'0') as debe,"
strSQL = strSQL & " DECODE(shkzg,'H',TO_CHAR(dmbtr,'999,999,999,990.00'),'0') as haber,"
strSQL = strSQL & " vertn as contrato,"
strSQL = strSQL & " waers as moneda, TO_CHAR(DECODE(shkzg,'S', NVL(wrbtr,0), NVL(wrbtr,0) * -1),'999,999,999,990.00') as importe," 
strSQL = strSQL & " to_date(sysdate,'dd/mm/yyyy') as fechaactual,"
strSQL = strSQL & " to_date(substr(zfbdt,7,2) || '/' || substr(zfbdt,5,2) || '/' || substr(zfbdt,1,4)) as fechavalor2,"
strSQL = strSQL & " to_date(substr(cpudt,7,2) || '/' || substr(cpudt,5,2) || '/' || substr(cpudt,1,4) || ' ' ||"
strSQL = strSQL & " substr(cputm,1,2) || ':' || substr(cputm,3,2) || ':' || substr(cputm,5,2),'dd/mm/yyyy HH24:MI:SS') as fechaorigen2,"
strSQL = strSQL & " augbl as comprobantecompensacion,"
strSQL = strSQL & " DECODE(augdt, '00000000', ' ',to_date(substr(augdt,7,2) || '/' || substr(augdt,5,2) || '/' || substr(augdt,1,4)) - TO_DATE('01/01/1900','DD/MM/YYYY') + 2) as fechacompensacion2,"
strSQL = strSQL & " awkey, nrointerno"
strSQL = strSQL & " FROM xmovcta"
strSQL = strSQL & " WHERE"
strSQL = strSQL & " umskz = ' ' " 'condicion para que sean movimientos de cuenta corriente
'strSQL = strSQL & " AND GJAHR||MONAT = '200405' or GJAHR||MONAT = '200404'"
strSQL = strSQL & " AND cuenta = ltrim(to_char('" & session("gcuenta") & "','0000000000')) "
strSQL = strSQL & " AND sessionid = " & session.sessionid

if session("VerApuntes") = "N" then
	strSQL = strSQL & " AND bstat <> 'S'"
end if	
if session("VerAnulados") = "N" then
	strSQL = strSQL & " AND stblg = ' '"
end if	

If Request("xMuestra") = "CERT" Then
	strSQL = strSQL & " AND blart IN ('XP','XF')" 
End If	

strSQL = strSQL & " ORDER BY budat, blart, xblnr, case when budat > '20040714' then length(trim(sgtxt)) end desc" 
orecord.open strSQL , session("oconect")%>

<html>

<head>
<meta http-equiv="Content-Type" content="text/html; charset=windows-1252">
<meta name="GENERATOR" content="Microsoft FrontPage 6.0">
<meta name="ProgId" content="FrontPage.Editor.Document">
<title>Resúmen de Cuenta Corriente</title>
<link rel="stylesheet" type="text/css" href="../estilo_normal.css">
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
    <td width="33%">
        &nbsp;</td>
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
    <td width="33%">
        &nbsp;</td>
    <td width="34%">&nbsp;</td>
  </tr>
  <tr>
    <td width="33%">&nbsp;</td>
    <td width="33%">
        &nbsp;</td>
    <td width="34%">&nbsp;</td>
  </tr>
  
</table>

<%if orecord.eof then%>
<xml id="xmlListado">
<?xml version="1.0"?>
	<Rows>
		<Row>
			<a></a>
			<b></b>
			<c></c>
			<d></d>
			<e></e>
			<f></f>
		</Row>
		<Destacado>
			<a>*** No se registran movimientos ***</a>
			<b></b>
			<c></c>
			<d></d>
			<e></e>
			<f></f>
		</Destacado>
	</Rows>
</xml>
<%else%>
<xml id="xmlListado">
<?xml version="1.0" encoding="ISO-8859-1"?>
		<Rows>
		<Titulo>
			<a>
	<%If Request("xMuestra") = "CERT" Then%>
	   CERTIFICADOS DE RETENCIÓN al <%=right("0" & day(date()),2) & "/" & right("0" & month(date()),2) & "/" & year(date())%><%Else%>
	   RESUMEN DE CUENTA CORRIENTE al <%=right("0" & day(date()),2) & "/" & right("0" & month(date()),2) & "/" & year(date())%><%End If%></a><b></b><c></c><d></d><e></e><f></f><g></g><h></h><i></i><j></j><k></k><l></l></Titulo><Rows><a></a><b></b><c></c><d></d><e></e><f></f><g></g><h></h><i></i><j></j><k></k><l></l></Rows><Destacado><a>Cuenta:<%=session("gcuenta")%> - Nombre: <%=sacaespecial(session("gnombre"))%></a><b></b><c></c><d></d><e></e><f></f><g></g><h></h><i></i><j></j><k></k><l></l></Destacado><Rows><a></a><b></b><c></c><d></d><e></e><f></f><g></g><h></h><i></i><j></j><k></k><l></l></Rows><%If Request("xMuestra") = "CC" Then%><Saldo><a tipo="numero">Saldo Anterior: <%=saldoanterior%></a><b></b><c></c><d></d><e></e><f></f><g></g><h></h><i></i><j></j><k></k><l></l></Saldo><%End If%><Rows><a></a><b></b><c></c><d></d><e></e><f></f><g></g><h></h><i></i><j></j><k></k><l></l></Rows><Cabecera><a>Fecha</a><b>Fecha Valor</b><c>Registro</c><d>Tipo</d><e>Número</e><f>Detalle</f><g>Importe</g><h>Contrato</h><i>Moneda</i><j>Imp.Origen</j><k>Fec.Compensación</k><l>Comp.Compensación</l></Cabecera><%session.lcid = 1033
dim Saldo
dim TotDebe
dim TotHaber
Saldo = SaldoAnterior 
TotDebe=0
TotHaber=0
dim NumExterno
dim FechaOrigen
dim FechaOrigen2
dim FechaValor
dim FechaValor2
dim fechaactual
dim NumInterno
dim NroInterno
dim Tipo
dim Detalle
dim Debe
dim Haber
if trim(orecord("contrato")) = "" then
	contrato = "0"
else
	Contrato = orecord("Contrato") 
end if	
dim moneda
dim Importe
dim awkey
dim fechacompensacion
dim diferencia
dim TotalTotalFilas
diferencia = 0
TotalTotalFilas=0
NumExterno=""
do while not orecord.eof
	FechaOrigen = orecord("fechaorigen")
	FechaOrigen2 = orecord("FechaOrigen2")  
	FechaValor = orecord("FechaValor") 
	FechaValor2 = orecord("FechaValor2") 
	fechaactual = orecord("fechaactual") 
	NumInterno = orecord("NumInterno") 
	NumExterno = orecord("NumExterno") 
	NroInterno = orecord("nrointerno")
	Tipo = orecord("Tipo") 
	Detalle = orecord("Detalle") 
	if trim(orecord("contrato")) = "" then
		contrato = "0"
	else
		Contrato = orecord("Contrato") 
	end if	
	Moneda = orecord("moneda") 
	fechacompensacion2 = orecord("fechacompensacion2")
	ComCompensacion = orecord("comprobantecompensacion")
	awkey = orecord("awkey")
	Debe=0
	Haber=0
	Importe=0
	TotalTotalFilas=TotalTotalFilas+1
	if session("VerDesagrupados") = "N" AND NOT (trim(right("0000" & session("TIPPROVEE"),4)) = "0051" AND tipo = "CI") then
		if tipo = "CI" then 'solo aqui en cte cte se agrupan todos los carga inicial
			do while orecord("tipo") = "CI"
				Saldo = Saldo + orecord("debe") - orecord("haber")
				Debe=Debe + orecord("debe")
				Haber=Haber + orecord("haber")
				Importe=Importe + orecord("importe")
				orecord.movenext
				if orecord.eof then
					exit do
				end if
			loop
			NumInterno = "" 
			NumExterno = ""
			Detalle = "Carga Inicial" 
			contrato = 0
		else
			do while orecord("numexterno") = NumExterno AND orecord("tipo") = tipo
				Saldo = Saldo + orecord("debe") - orecord("haber")
				Debe=Debe + orecord("debe")
				Haber=Haber + orecord("haber")
				Importe=Importe + orecord("importe")
				orecord.movenext
				if TRIM(numexterno) = "" OR TRIM(numexterno) = "-" then
					exit do
				end if
				if orecord.eof then
					exit do
				end if
			loop
		end if
		diferencia = debe - haber
		if diferencia > 0 then
			TotDebe = TotDebe + diferencia 
		end if			
		if diferencia < 0 then
			TotHaber = TotHaber + diferencia
		end if	
	else
		if orecord("debe") <> "0" then
			Saldo = Saldo + orecord("debe")
			TotDebe = TotDebe + orecord("debe")
		else	
			Saldo = Saldo - orecord("haber")
			TotHaber = TotHaber + orecord("haber")
		end if
		Debe=Debe + orecord("debe")
		Haber=Haber + orecord("haber")
		Importe=Importe + orecord("importe")
		orecord.movenext
	end if%><Row><a tipo="fecha"><%=fechaorigen%></a><b tipo="fecha"><%=fechavalor%></b><c><%=numinterno%></c><d><%=tipo%></d><e><%=numexterno%></e><f><%=SacaEspecial(detalle)%></f><%if session("VerDesagrupados") = "N" AND NOT (trim(right("0000" & session("TIPPROVEE"),4)) = "0051" AND tipo = "CI") then%><g tipo="numero"><%=diferencia%></g><%else%><g tipo="numero"><%if debe <> "0" then%><%=debe%><%else%><%=haber*-1%><%end if%></g><%end if%><h><%if isnumeric(contrato) then
				if clng(contrato) <> 0 then%><%=clng(contrato)%><%end if
			else%><%=contrato%><%end if%></h><i><%=moneda%></i><j tipo="numero"><%=importe%></j><k tipo="fecha"><%=fechacompensacion2%></k><l><%=ComCompensacion%></l></Row><%loop%><%If Request("xMuestra") = "CC" Then%><Destacado><a>Saldo Actual</a><b></b><c></c><d></d><e></e><f></f><g tipo="numero"><%=saldo%></g><h></h><i></i><j></j><k></k><l></l></Destacado><%End If%><%'orecord.close
		strSQL = "SELECT waers as moneda,"
		strSQL = strSQL & " TO_CHAR(SUM(DECODE(shkzg,'S', NVL(wrbtr,0), NVL(wrbtr,0) * -1)),'999,999,999,990.00') as importe" 
		strSQL = strSQL & " FROM xmovcta"
		strSQL = strSQL & " WHERE "
		strSQL = strSQL & " umskz = ' ' " 'condicion para que sean movimientos de cuenta corriente
		if session("VerApuntes") = "N" then
			strSQL = strSQL & " AND bstat <> 'S'"
		end if	
		if session("VerAnulados") = "N" then
			strSQL = strSQL & " AND stblg = ' '"
		end if	
		strSQL = strSQL & " AND cuenta = ltrim(to_char('" & session("gcuenta") & "','0000000000')) "
		strSQL = strSQL & " AND sessionid = " & session.sessionid
		strSQL = strSQL & " GROUP BY waers" 
		strSQL = strSQL & " ORDER BY waers" 
		'orecord.open strSQL , session("oconect")
		%></Rows></xml>

<%end if
orecord.close
set orecord = nothing
TipoResumen = "ctacte" ' para saber que campos tiene que tomar la tabla pivot%>
<!--#include file="../Excel.asp"-->
</body>
</html>