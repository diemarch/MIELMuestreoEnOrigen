<%

xnumcorrel=request("xnumcorrel")
xdividecomer=request("xdividecomer")
xfecha =request("xfecha")
xproducto=request("xproducto")
xcomprob=request("xcomprob")
xStatusplaya=request("xStatusplaya")
xrechazo =request("xrechazo")

' **** Crea Objeto para conectarse a BD Oracle
dim oconect
dim orecord
dim strsql

%>
<html>

<head>
	<meta http-equiv="Content-Language" content="es">
	<meta http-equiv="Content-Type" content="text/html; charset=windows-1252">
	<meta name="GENERATOR" content="Microsoft FrontPage 6.0">
	<meta name="ProgId" content="FrontPage.Editor.Document">
	<title>Consulta Puertos</title>
	<link rel="stylesheet" type="text/css" href="../nuevo_puertos.css">
</head>

<body topmargin="0" leftmargin="0">

<%

set oconect = server.createobject("ADODB.connection")
oconect.open Application("DSN"), Application("user"), Application("passw")
set orecord = server.createobject("ADODB.recordset")

' *** Crea SQL
strsql=""
strsql = strsql & " SELECT EMPRESA, NOMEMP, UNINEGO, NOMUNINEGO, ZONA, NOMZONA, ZONACOMERCIAL, NUMCORELA,"
strsql = strsql & " NOMZONACOMERCIAL, CUENTA, NOMCTA, CTAINTEXT, GRANO, SIGLO, COSECHA, GRASICOS, "
strsql = strsql & " NOMGRANO, TIPPROD, COMCUENTA, COMNOMBRE, COMINTEXT, CORCUENTA, CORNOMBRE, "
strsql = strsql & " CORINTEXT, ENTCUENTA, ENTNOMBRE, COMPROB, NOMCOMPROB, PATCHASIS, PATACOPL, "
strsql = strsql & " ORIBRUTO, ORITARA, ORIPORHUME, ROMANEO, CARPORTE, TURNO, FECING, FECSAL, "
strsql = strsql & " GRADO, FACTOR, CODPROCEDE, NOMPROCEDE, CODDESTINO, NOMDESTINO, PLANTA, "
strsql = strsql & " NOMPLANTA, KGSBRUTOS, KGSNETOS, KGSAPLICADOS, KGSPENDAPLI, PORHUME, PESOBRUTO, PESOEGRE, "
strsql = strsql & " KGSHUMEDAD, PORZARANDEO, KGSZARANDEO, KGSVOLATIL, PORMERCAL, KGSMERCAL, "
strsql = strsql & " to_char(FECCANCELA,'DD/MM/YYYY') as FECCANCELA, NOMGRANO as producto, "
strsql = strsql & " KGSMERSERV, KGSTOTMERSER, KGSTOTMERMAS, OBSCALIDAD, SILO, STATUSPLAYA, RECHAZO, STATUS,"
strsql = strsql & " Decode(Tiporela,1,'Pool',2,'Cuenta y Orden',3,'Anagrafico',4,'Desvios',5,'Fraccionado','Movimiento Unico') as tiporela, "
strsql = strsql & " NUMCORREL, CODMOVIE, TIPOROMA, KMSREC, IMPFLET, CTATRANSPOR, NOMCONDUC,OBSRECHAZO,tiporela codtiporela "
'strsql = strsql & "  "
strsql = strsql & " from VMPESAJEPUERTO2 "
strsql = strsql & " WHERE (NUMCORREL = '"&xNUMCORREL&"')"

orecord.open strsql, oconect

'response.write orecord("NOMCOMPROB")
'response.end

if NOT orecord.eof then
if orecord("codtiporela")=5 then	
	dim arecord
		set arecord = server.createobject("ADODB.recordset")
		
		if trim(orecord("NUMCORELA")) <> trim(xnumcorrel) then 'ES UNA CARTA DE PORTE DIVIDIDA
			arecord.open "SELECT carporte FROM mpesaje WHERE numcorrel = " & orecord("numcorela") , oconect
		else
			arecord.open "SELECT carporte FROM mpesaje WHERE numcorela<>numcorrel AND numcorela = " & orecord("numcorrel") , oconect
		end if	
		
		if not arecord.eof then
		
			dim xNumCarPorte
			xNumCarPorte = arecord("carporte")
		end if
		arecord.close
		set arecord=nothing
	
end if
xcporte=orecord("CARPORTE")
%>
        
<div align="center">
<center>  
<table border="0" cellpadding="0" cellspacing="0" width="95%" style="border-collapse: collapse; font-family:Arial; font-size:8pt" bordercolor="#111111">
	<tr>
		<td valign="bottom" class="td_titulo">
			&nbsp;<img border="0" src="../images/item_.gif" width="6" height="6"> Detalle del Movimiento
		</td>
	</tr>
</table>
<table width="95%" style="border-collapse: collapse; font-family:Arial; font-size:8pt" bordercolor="#111111" cellpadding="0" cellspacing="0">
	<tr>
		<td valign="bottom" class="td_lineaV" >
			<b>Exportador: <%=orecord("COMCUENTA")&" - "&orecord("COMNOMBRE")%></b>
		</td>
		<td valign="bottom" colspan="3" class="td_lineaV">
			<b>Producto: <%=orecord("GRANO")&" - "&orecord("PRODUCTO")%></b> 
		</td>
	<tr>
		<td valign="bottom"  colspan="3"class="td_lineaV">
			<b>Cargador: <%=orecord("CUENTA")&" - "&orecord("nomcta")%></b>
		</td>
	</tr>
	<tr>
		<td valign="bottom" class="td_lineaV" colspan="2">
			<b>Corredor: </b><%=orecord("CORCUENTA")&" - "&orecord("CORNOMBRE")%></font>
		</td>
		<td valign="bottom" class="td_lineaV">
			<b>Entregador:</b> <%=orecord("ENTCUENTA")&" - "&orecord("ENTNOMBRE")%>
		</td>
	</tr>
</table>
</center>
<table width="95%" style="border-collapse: collapse; font-family:Arial; font-size:9pt" bordercolor="#111111" cellpadding="0" cellspacing="0">
	<tr>
		<td valign="bottom" class="td_lineaV">
			<b>Comprob.:</b> <%=orecord("NOMCOMPROB")%>
		</td>
		<td valign="bottom" class="td_lineaV">
			<b>Status:</b> <%=mid(orecord("STATUSPLAYA"),3,20)%> /<%=orecord("STATUS")%>
		</td>
		<td valign="bottom" class="td_lineaV">
			<b>Turno:</b> <%=orecord("TURNO")%>
		</td>
		<td valign="bottom" class="td_lineaV">
			<b>Planta:</b> <%=orecord("NOMPLANTA")%>
		</td>
	</tr>
</table>
</center>
</div>
<div align="center">
<center>
	<table width="95%" cellspacing="0" style="border-collapse: collapse" bordercolor="#111111" cellpadding="0">
		<tr>
			<td style="border:1px solid #9FA3A5; padding:1; " valign="top" width="49%">
				<table border="0" cellpadding="0" cellspacing="0" width="100%">
					<tr>
						<td  width="30%" class="linea_resa">&nbsp;</td>
						<td align="left" class="td_linea" >
							<b><font face="Arial" size="2">Fecha</font></b>
						</td>
					</tr>
					<tr>
						<td  width="30%" class="linea_resaB">
							<b>Entrada</b>
						</td>
						<td align="left" class="td_linea">
							<font face="Arial" size="2"><%=orecord("FECING")%> </font>
						</td>
					</tr>
					<tr>
						<td  width="30%" class="linea_resaB">
							<b>Salida</b>
						</td>
						<td align="left" class="td_linea">
							<%if orecord("FECSAL")<>orecord("FECING") then%>
								<font face="Arial" size="2"> <%=orecord("FECSAL")%></font></td>
							<%end if%>
					</tr>
				</table>
				<table border="0" cellpadding="0" width="100%">
					<tr>
						<td  width="30%" class="td_linea10">Procedencia:</td>
						<td align="left" class="td_linea10"><%=orecord("CODPROCEDE")&" - "&orecord("NOMPROCEDE")%></td>
					</tr>
					<tr>
						<td  width="30%" class="td_linea10">Destino:</td>
						<td align="left"  class="td_linea10"><%=orecord("CODDESTINO")&" - "&orecord("NOMDESTINO")%></td>
					</tr>
					<tr>
						<td  width="30%"  class="td_linea10">Silo</td>
						<td align="right" width="6" class="td_linea10"><%=orecord("SILO")%></td>
					</tr>
			</table>
			<table width="100%" cellpadding="0">
				<tr>
					<td  colspan="2" class="encab_tabla10">Datos del Conductor</td>
				</tr>
				<tr>
					<td  class="td_linea10">Conductor</td>
					<td align="left" class="td_linea10"><%=orecord("NOMCONDUC")%></td>
				</tr>
				<tr>
					<td  class="td_linea10">Patente Chasis</td>
					<td align="left"  class="td_linea10"><%=orecord("PATCHASIS")%></td>
				</tr>
				<tr>
					<td  class="td_linea10">Patente Acoplado</td>
					<td align="left"  class="td_linea10"><%=orecord("PATACOPL")%></td>
				</tr>
				<tr>
					<td class="td_linea10">Seguro</td>
					<td align="left"  class="td_linea10"></td>
				</tr>
				<tr>
					<td  class="td_linea10">Km. Recorridos</td>
					<td align="right"  class="td_linea10"><%=orecord("KMSREC")%></td>
				</tr>
				<tr>
					<td  class="td_linea10">Importe Flete</td>
					<td align="right"  class="td_linea10"><%=orecord("impflet")%></td>
				</tr>
			</table>
			<table border="0" cellpadding="0" width="100%">
				<tr>
					<td width="100%" colspan="2" class="encab_tabla10">Numeradores</td>
				</tr>
				<tr>
					<td  class="td_linea10">Romaneo</td>
					<td align="right" class="td_linea10"><%=orecord("romaneo")%></td>
				</tr>
				<tr>
					<td  class="td_linea10">C.Porte</td>
					<td align="right"  class="td_linea10"><%=orecord("carporte")%></td>
				</tr>
			</table>
		</td>
		<td valign="top" width="1%">&nbsp;</td>
		<td valign="top" style="border:1px solid #9FA3A5; padding:1; " width="49%">
			<table border="0" width="100%" cellpadding="0">
				<tr>
					<td  colspan="2" class="encab_tabla10">Datos Origen</td>
				</tr>
				<tr>
					<td class="td_linea10">Peso Bruto  </td>
					<td align="right"  class="td_linea10"><%=FORMATNUMBER(orecord("ORIBRUTO"),0)%></td>
				</tr>
				<tr>
					<td  class="td_linea10">Tara  </td>
					<td align="right" class="td_linea10"><%=FORMATNUMBER(orecord("ORITARA"),0)%></td>
				</tr>
				<tr>
					<td  class="td_linea10"><b>Kilos Brutos</b></td> 
					<td align="right"  class="td_linea10">
						<b><%=FORMATNUMBER(cdbl(orecord("ORIBRUTO"))-cdbl(orecord("ORITARA")),0)%></b>
					</td>
				</tr>
				<tr>
					<td class="td_linea10">Humedad  </td> 
					<td align="right"  class="td_linea10"><%=FORMATNUMBER(orecord("Oriporhume"),0)%></td>
				</tr>
				<tr>
					<td  colspan="2"  class="encab_tabla10">Kilos Puerto</td>
				</tr>
				<tr>
					<td class="td_linea10">Peso Bruto  </td>
					<td align="right"  class="td_linea10"><%=FORMATNUMBER(orecord("PESOBRUTO"),0)%></td>
				</tr>
				<tr>
					<td class="td_linea10">Tara      </td>
					<td align="right" class="td_linea10"><%=FORMATNUMBER(orecord("PESOEGRE"),0)%></td>
				</tr>
				<tr>
					<td  class="td_linea10"><b>Kilos Brutos</b></td> 
					<td align="right" class="td_linea10"><b><%=FORMATNUMBER(orecord("KGSBRUTOS"),0)%></b></td>
				</tr>
				<tr>
					<td  class="td_linea10">Mermas Varias</td>
					<td align="right"class="td_linea10"><%=FORMATNUMBER(orecord("KGSTOTMERMAS"),0)%></td>
				</tr>
				<tr>
					<td  class="totales">Neto      </td>
					<td align="right"  class="totales"><%=FORMATNUMBER(orecord("KGSNETOS"),0)%></td>
				</tr>
				<tr>
					<td bgcolor="#FFFFFF" style="border-bottom:1px solid #FFF4DF; "></td> 
					<td align="right" bgcolor="#FFFFFF" style="border-bottom:1px solid #FFF4DF; "></td>
				</tr>
				<tr>
					<td  class="td_linea10">Volátil       </td> 
					<td align="right"  class="td_linea10"><%=FORMATNUMBER(orecord("KGSVOLATIL"),0)%></td>
				</tr>
				<tr>
					<td  class="dividir">
						<span lang="es"><b><font face="Arial" size="2">Relación</font></b></span>
						<font face="Arial" size="2" color="green"><b><%=orecord("tiporela")%></b></font> 
					</td> 
					<% if xNumCarPorte<>"" then%>
					<td  class="dividir"><b>
						<font face="Arial" size="2">C.P.Relacionada Nº </font>
						</b><font face="Arial" size="2" color="green"><b><%=xNumCarPorte%></b></font></span> 
					</td>
					<%else%>
					<td  class="dividir">&nbsp;</td>
					<%end if%>
				</tr>
				<tr>
					<td class="border10_A">Observaciones Lab. Calidad</td> 
					<td align="right" class="border10_A">
						<%if orecord("rechazo")="1" then
    						response.write("Aceptado")
						end if%>
						<%if orecord("rechazo")="2" then%>
							<font color="red"><%response.write("Rechazado")%></font>
						<%end if%>
						<%if orecord("rechazo")="3" then%>
							<font color="orange"><%response.write("Condicional")%></font>
						<%end if%>
						<%if orecord("rechazo")="4" then%>
							<font color="green"><%response.write("En Consulta")%></font>
						<%end if%>
						</b></font>
					</td>
				</tr>
				<tr>
					<td bgcolor="#FFFFFF" colspan="2" valign="top">
						<font face="Arial" size="2"><b><%=orecord("OBSRECHAZO")%></b></font>
					</td>
				</tr>
			</table>
		</td>
	</tr>
	<center>
	</center>
	<center>
</table>
	</center>
</div>
</div>
<div align="center">
<center>
<table width="95%" cellspacing="0" cellpadding="0" style="border-collapse: collapse" bordercolor="#111111">
	<tr>
		<td width="55%"><font face="Arial" size="2">&nbsp;<span lang="es">Fecha de Cancelación: <% if orecord("FECCANCELA")<>"28/12/1800" then
			response.write(orecord("FECCANCELA"))
			end if%></span>
			</font>
		</td>
		<td>
			<% if session("gcuenta") = "0" then %>
				<p align="right"><font size="2" face="Verdana">
				<a href="auditoria.asp?xnumcorrel=<%=orecord("NUMCORREL")%>">Ver Auditoria</a></font>
			<%end if%>
		</td>
		<td>
			<p align="right"><font size="2" face="Verdana">
			<a href="romaneo_calidad.asp?xcarporte=<%=orecord("carporte")%>&xnumcorrel=<%=orecord("NUMCORREL")%>">Ver
			Calidad</a></font>
		</td>
	</tr>
</table>
</center>
</div>
</div>

<div align="center">&nbsp;
	<table border="0" cellpadding="0" cellspacing="0" width="95%" style="border-collapse: collapse; font-family:Arial; font-size:8pt" bordercolor="#111111">
		<tr>
			<td valign="bottom" class="td_titulo" >
				&nbsp;<img border="0" src="../images/item_.gif" width="6" height="6"> Cuenta y orden
			</td>
		</tr>
	</table>

<center>
<%
orecord.close
set orecord = server.createobject("ADODB.recordset")

strsql=""
strsql = strsql & " SELECT VMPESAJEPUERTO.fecsal,VMPESAJEPUERTO.TIPORELA,MPCTAORD.NOMBRE FROM VMPESAJEPUERTO, MPCTAORD "
strsql = strsql & " where (VMPESAJEPUERTO.TIPORELA <>5 OR VMPESAJEPUERTO.TIPORELA IS NULL) "
strsql = strsql & " AND VMPESAJEPUERTO.NUMCORREL=MPCTAORD.NUMCORREL(+) "
strsql = strsql & " AND (VMPESAJEPUERTO.NUMCORREL = '"&xNUMCORREL&"')"
strsql = strsql & " order by fecsal "
orecord.open strsql, oconect
if not orecord.eof then
%>

<table border="0" cellspacing="0" width="95%">
	<%Do while not orecord.eof%>
		<tr>
			<td width="50%"><font face="Verdana" size="2"><%=orecord("nombre")%></td>
		</tr>
		<% orecord.MoveNext
	loop
	%>
</table>
<%end if%>

<table width="95%" cellspacing="0" cellpadding="0" style="border-collapse: collapse" bordercolor="#111111">
	<tr>
		<td align="center" colspan="2">&nbsp;</td>
	</tr>
	<tr>
		<td align="center">
			<p align="left"><span lang="es">
			<font size="2">&nbsp;</font>
			<font face="Verdana" size="1">
				<a HREF="JavaScript:void(0)" onClick="history.go(-1)">&lt; Volver</a> | 
			</font>
			<font face="Verdana" size="2"> <a href="JavaScript:print()">
				<font face="Verdana" size="1" color="#000066">Imprimir</font></a>
			<font size="1">
			</font>
		</td>
		<td align="center">&nbsp;</td>
	</tr>
</table>

<%
end if
orecord.close
oconect.close
set oconect = nothing
set orecord = nothing
%>

</center>
</div>
</body>

</html>