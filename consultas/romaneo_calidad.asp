<%
xnumcorrel=request("xnumcorrel")
xdividecomer=request("xdividecomer")
xnumcorela=request("xnumcorela")
xobscalidad=request("xobscalidad")
xtamborestado=request("xtamborestado")
xtipoana=request("xtipoana")
xfecha=request("xfecha")
%>
<html>

<head>
	<meta http-equiv="Content-Language" content="es">
	<meta http-equiv="Content-Type" content="text/html; charset=windows-1252">
	<meta name="GENERATOR" content="Microsoft FrontPage 6.0">
	<meta name="ProgId" content="FrontPage.Editor.Document">
	<title>Consulta Tambores de Miel</title>
	<link rel="stylesheet" type="text/css" href="nuevo_puertos.css">
</head>

<body topmargin="0">
<!--form method="POST" action="romaneo_calidad.asp" style="float: left" name="formcalidad"-->
<%
' **** Crea Objeto para conectarse a BD Oracle
dim oconect
dim orecord
set oconect = server.createobject("ADODB.connection")
set orecord = server.createobject("ADODB.recordset")
' *** el nombre de la conexion creada en el DSN de ODBC 
' *** utiliza el odbc de microsoft para conectarse a Oracle
oconect.open Application("DSN"), Application("user"), Application("passw")

'b.codzaranda,b.detzaranda,b.PORVOLAT
dim strsql

' *** Crea SQL, en la primer carga de la página se muestra el tipoana = 1 y luego los que se van seleccionando abajo
strsql=""
'strsql = strsql & " SELECT to_char(a.FECHABOLANALISIS) as FECHABOLANALISIS, a.NUMCORELA, a.DETALLE, a.BONIREBA, a.RESULTADO, a.NUMBOLANALISIS"
'strsql = strsql & " FROM VMPESAJECALIDADMIEL a, (select grano,numcorela from mpesaje group by grano,numcorela) b"
'strsql = strsql & " WHERE  a.NUMCORELA ='"&xnumcorela&"' "
'strsql = strsql & " AND a.TIPOANA = "&xtipoana&" "
'strsql = strsql & " AND b.grano = a.grano AND b.numcorela = a.numcorela"
'if xtipoana<>1 then
'	'strsql = strsql & " AND ((trim(NDATE_C(a.FECHABOLANALISIS)))= trim(NDATE_C(to_date('"&xfecha&"','dd/mm/yyyy HH24:Mi:SS'))) ) "
'	strsql = strsql & " AND ((trim(a.uvalue))= trim('"&request("xuvalue")&"') ) "
'end if

strsql = strsql & " SELECT to_char(a.FECHABOLANALISIS,'dd/mm/yyyy HH:MI:SS') as FECHABOLANALISIS, a.NUMCORELA, a.DETALLE, a.BONIREBA, a.RESULTADO, a.NUMBOLANALISIS,"
strsql = strsql & "decode(orden,3,NVL2(RESULTADO,to_char(DECODE( SIGN(151 - TO_NUMBER(RESULTADO)),1,0,(RESULTADO/1000)),'00.000'),'SIN RESULTADO'),a.RESULTADO) as NITRORESU "
strsql = strsql & " FROM VMPESAJECALIDADMIEL a"
strsql = strsql & " WHERE  a.NUMCORELA ='"&xnumcorela&"' "
strsql = strsql & " AND a.TIPOANA = "&xtipoana&" "

if (session("supervisor") = "N" OR session("veMiel") = "N") then ' si no es supervisor o usuario interno entonces no muestra la humedad y el color
	strsql = strsql & " AND (a.ORDEN<>1 AND a.ORDEN<>2) "
end if					

if xtipoana<>1 then
	'strsql = strsql & " AND ((trim(NDATE_C(a.FECHABOLANALISIS)))= trim(NDATE_C(to_date('"&xfecha&"','dd/mm/yyyy HH24:Mi:SS'))) ) "
	strsql = strsql & " AND ((trim(a.uvalue))= trim('"&request("xuvalue")&"') ) "
end if

'response.write strsql

orecord.open strsql, oconect
%>



<div align="center">
	<center>
		<table BORDER="0" width="85%" cellspacing="0" style="border-collapse: collapse" bordercolor="#111111" cellpadding="0">
			<tr>
				<td valign="bottom" align="right"  class="td_titulo" colspan="3">
					<img border="0" src="images/item_.gif" width="6" height="6">Calidad 
					de Tambor:&nbsp;<%=xnumcorela%>
					<input type="hidden" name="xejecutar" value="1">       
				</td>
				<% if orecord.eof then %>
					<center>
							<tr>
								<td width="99%" colspan="3">
									<p align="center">
									<font face="Arial" color="#3D1993">
										<span lang="es">***** </span>No hay 
									Datos <span lang="es">*****</span>
									</font>
								</td>
							</tr>
					</center>
				<%else%>
					<tr>
						<td width="50%" class="txt_azulb"><%=orecord("FECHABOLANALISIS")%></td>
						<td width="50%" align="right"  <%if xobscalidad="2" then%> class="txt_rojob" <%else%> class="txt_azulb"<%end if%>><%=xtamborestado%></td>
					</tr>
			</tr>
		</table>
	</center>
</div>
<center>

<div align="center">
<center>
	<table border="0" cellpadding="0" width="85%" >
		<tr>
			<td valign="top" style="border: 1 solid #9FA3A5">
				<table border="0" cellpadding="0" width="100%" style="border-collapse: collapse" bordercolor="#111111" cellspacing="2">
					<tr>
						<td  align="left" class="encab_tabla10">Detalle</td>
						<td  align="left" class="encab_tabla10">Análisis</td>
						<td  align="left" class="encab_tabla10">Bon/Reb.</td>
					</tr>
					<% Do while not orecord.eof%>
						<%'if ((ucase(orecord("DETALLE")) <> "COLOR") AND (ucase(orecord("DETALLE")) <> "HUMEDAD")) then%>
						<%'if (session("supervisor") = "Y" OR session("interno") = "Y" OR session("veMiel") = "Y")%>						
						<tr>
							<td style="border-bottom:medium none #C0C0C0; border-left-style:none; border-left-width:medium; border-top-style:none; border-top-width:medium; border-right-style:none; border-right-width:medium" bgcolor="#FFFFFF">
								<font size="2" face="Arial">
									&nbsp;<%=orecord("DETALLE")%>
								</font>
							</td>
							<td style="border-bottom:medium none #C0C0C0; border-top-style:none; border-top-width:medium; border-left-style:none; border-left-width:medium; border-right-style:none; border-right-width:medium" bgcolor="#FFFFFF">
								<p align="right">
								<font size="2" face="Arial">
									&nbsp;<%=orecord("NITRORESU")%>
								</font>
							</td>
							<td style="border-bottom:medium none #C0C0C0; border-right-style:none; border-right-width:medium; border-top-style:none; border-top-width:medium; border-left-style:none; border-left-width:medium" bgcolor="#FFFFFF">
								<font size="2" face="Arial">
									&nbsp;<%=orecord("bonireba")%>
								</font>
							</td>
						</tr>
						<%'end if%>
						<% orecord.MoveNext
					Loop%>
				</table>
			</center>
		</td>
	</tr>
</table>
<%end if%>

<%orecord.close
' *** Crea SQL para los TIPOANA que se van seleccionando abajo
strsql=""
strsql = strsql & " SELECT a.FECHABOLANALISIS, a.uvalue, "
strsql = strsql & " a.TIPOANA, Decode(a.TIPOANA,0,'',1,'CALIDAD ACTUAL',2,'CONSULTA BRIDA') as TIPOANALISIS "
strsql = strsql & " FROM MPCalidad a "
strsql = strsql & " WHERE  a.NUMCORELA ='"&xnumcorela&"' "

'strsql = strsql & " SELECT a.FECHABOLANALISIS, a.uvalue, "
'strsql = strsql & " a.TIPOANA, Decode(a.TIPOANA,0,'',1,'CALIDAD ACTUAL',2,'CONSULTA BRIDA') as TIPOANALISIS "
'strsql = strsql & " FROM MPCalidad a, (select grano,numcorela from mpesaje group by grano,numcorela) b"
'strsql = strsql & " WHERE  a.NUMCORELA ='"&xnumcorela&"' "
'strsql = strsql & " AND b.numcorela = a.numcorela"


orecord.open strsql, oconect

if orecord.eof then%>
<div align="center">
	<center>
		<table BORDER="0" width="85%" cellspacing="0" style="border-collapse: collapse" bordercolor="#111111" cellpadding="0">
			<tr>
				<td >
					<p align="center">
					<font face="Arial" color="#3D1993">
						<span lang="es">***** </span>No hay Datos <span lang="es">******</span>
					</font>
				</td>
			</tr>
       </table>
	</center>
</div>
<%end if%>
<div align="center">
<center>
	<table border="0" cellpadding="0" width="85%" >
		<tr>
			<td valign="top" style="border: 1 solid #9FA3A5">
				<table border="0" cellpadding="0" width="100%" style="border-collapse: collapse" bordercolor="#111111" cellspacing="2">
					<tr>
						<td align="left" class="encab_tabla10" colspan="2">Análisis de Calidad Históricos</td>
					</tr>
					<% Do while not orecord.eof%>
						<tr>
							<td style="border-bottom:medium none #C0C0C0; border-right-style:none; border-right-width:medium; border-top-style:none; border-top-width:medium; border-left-style:none; border-left-width:medium" bgcolor="#FFFFFF">
								<a href="romaneo_calidad.asp?xnumcorela=<%=xnumcorela%>&xtipoana=<%=orecord("TIPOANA")%>&xobscalidad=<%=xobscalidad%>&xtamborestado=<%=xtamborestado%>&xfecha=<%=orecord("FECHABOLANALISIS")%>&xuvalue=<%=orecord("uvalue")%>">
								<font size="2" face="Arial">
									&nbsp;<%=orecord("FECHABOLANALISIS")%>
								</font>
								</a>
							</td>
							<td style="border-bottom:medium none #C0C0C0; border-right-style:none; border-right-width:medium; border-top-style:none; border-top-width:medium; border-left-style:none; border-left-width:medium" bgcolor="#FFFFFF">
								<%=orecord("TIPOANALISIS")%></td>
						</tr>
						<% orecord.MoveNext
					Loop%>
				</table>
			</center>
		</td>
	</tr>
</table>

</center>
<%
oconect.close
set oconect = nothing
set orecord = nothing
%>

</div>
<!--/form-->
</body>
</html>