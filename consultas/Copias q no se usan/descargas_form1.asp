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
strsql = strsql & " NUMCORREL, CODMOVIE, TIPOROMA, KMSREC, IMPFLET, CTATRANSPOR, NOMCONDUC,OBSRECHAZO,tiporela codtiporela, "
strsql = strsql & " CODPROCEDE, TIPOCOMP, NUMVAGON, COLOR, REMITO, CARPORTE, CONTORIG, TIPOCOMP,"
strsql = strsql & " Decode(STATUS,0,'PENDIENTE DE DESCARGA',80,'SIN CALIDAD',200,'CON CALIDAD') as STATUSNOM, "
strsql = strsql & " Decode(CODIGORECBALANZA,1,'CONFORME',2,'RECHAZADO') as TAMBORESTADO "
strsql = strsql & " from VMPESAJEMIEL "
strsql = strsql & " WHERE (NUMCORREL = '"&xNUMCORREL&"')"

orecord.open strsql, oconect

response.write orecord("TIPOCOMP")
'response.write "   ----------   "
'response.write orecord("carporte")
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
		<td valign="bottom" class="td_titulo">&nbsp;<img border="0" src="../images/item_.gif" width="6" height="6"> Descarga Tambores	</td>
	</tr>
</table>

<table width="95%" style="border-collapse: collapse; font-family:Arial; font-size:8pt" bordercolor="#111111" cellpadding="0" cellspacing="0">
	<tr width="100%">
		<td valign="bottom" class="td_lineaV" height="20">
			<b>Producto: <%=orecord("GRANO")&" - "&orecord("PRODUCTO")%></b>
		</td>
	</tr>
	<tr width="100%">
		<td valign="bottom" class="td_lineaV"  height="20">
			<b>Exportador: <%=orecord("COMCUENTA")&" - "&orecord("COMNOMBRE")%></b>
		</td>
	</tr>
	<tr width="100%">
		<td valign="bottom"  colspan="3"class="td_lineaV" height="20" width="100%">
			<b>Entregador: <%=orecord("CUENTA")&" - "&orecord("NOMCTA")%></b>
		</td>
	</tr>
</table>
</center>
<table width="95%" style="border-collapse: collapse; font-family:Arial; font-size:9pt" bordercolor="#111111" cellpadding="0" cellspacing="0">
	<tr>
		<td valign="bottom" class="td_lineaV" height="20"><b>Comprob.:</b> <%=orecord("NOMCOMPROB")%></td>
    	<td valign="bottom" class="td_linea" height="20"><b>Status:   </b><%=orecord("STATUSNOM")%> / <%=orecord("STATUS")%></td>
		<td valign="bottom" class="td_lineaV" height="20"><b>Turno:</b> <%=orecord("TURNO")%></td>
		<td valign="bottom" class="td_lineaV" height="20"><b>Planta:</b> <%=orecord("NOMPLANTA")%></td>
	</tr>
</table>
</center>
</div>
<table><tr><td></td></tr></table>
<div>
<center>
	<table width="95%" style="border:1px solid #9FA3A5; padding:1; border-collapse: collapse; font-family:Arial; font-size:8pt" bordercolor="#111111" cellpadding="0" cellspacing="0">
		<tr>
			<td  width="30%" class="td_linea10">
				<input id="Negocios" type="checkbox" name="Negocios" value=1<%if application("NEGOC") = 1 then%> checked <%end if%>>
				<input id="xx" type="radio" name="R1" value="C.Porte" width="45%"<%if orecord("TIPOCOMP")=2 then%> checked <%end if%>>
				<input id="yy" type="radio" name="R2"<%if orecord("TIPOCOMP")=1 then%> checked <%end if%>><b>Remito</b>
			</td>
			<td><%=orecord("CARPORTE")%></td>
			<td  align="right" class="td_linea10" width="30%"><b>Fecha CP/Remito:&nbsp;&nbsp;</b></td>
			<td  align="left"  class="td_linea10"><%=mid(orecord("FECING"),1,10)%></td>
			<td  align="right" class="td_linea10" width="30%" ><b>Fecha Descarga:&nbsp;&nbsp;</b></td>
			<td  align="left"  class="td_linea10">FALTA</td>
		</tr>	
		<tr>	
			<td  width="30%" class="td_linea10"><b>Observaciones</b></td>
			<td  align="left" class="td_linea10">FALTA</td>
		</tr>
	</table>
</center>
</div>
<table><tr><td></td></tr></table>
<div align="center">
<center>
	<table width="95%" cellspacing="0" style="border-collapse: collapse" bordercolor="#111111" cellpadding="0">
		<tr>
			<td valign="top" width="50%">
				<table style="border:1px solid #9FA3A5; padding:1; " border="0" cellpadding="0" width="100%">
					<tr>
						<td  width="30%" class="td_linea10">Procedencia:</td>
						<td align="left" class="td_linea10"><%=orecord("CODPROCEDE")&" - "&orecord("NOMPROCEDE")%></td>
					</tr>
					<tr>
						<td  width="30%" class="td_linea10">Destino:</td>
						<td align="left"  class="td_linea10"><%=orecord("CODDESTINO")&" - "&orecord("NOMDESTINO")%></td>
					</tr>
				<tr>
					<td width="30%" class="td_linea10">Patente Chasis</td>
					<td align="left"  class="td_linea10"><%=orecord("PATCHASIS")%></td>
				</tr>
				<tr>
					<td width="30%" class="td_linea10">Patente Acoplado</td>
					<td width="70%"align="left"  class="td_linea10"><%=orecord("PATACOPL")%></td>
				</tr>
				<tr>
					<td width="30%" class="td_linea10">Kilos</td>
					<td align="right"  class="td_linea10"><%=orecord("KGSNETOS")%></td>
				</tr>
				<tr>
					<td width="30%" class="td_linea10">Tambores</td>
					<td align="left"  class="td_linea10"></td>
				</tr>
			</table>
			<table><tr><td></td></tr></table>
			<table style="border:1px solid #9FA3A5; padding:1; " class="encab_tabla10" width="100%">
				<tr >
					<td colspan="2">Tambor 1:</td>
					<td colspan="2" align="right"><%=orecord("NUMCORELA")%></td>
				</tr>			
			</table>
			<table><tr><td></td></tr></table>
			<table height="164" width="462">
				<tr>
					<td width="231">
						<table style="border:1px solid #9FA3A5; padding:1; " border="0" cellpadding="0" width="100%">
							<tr>
								<td class="td_linea10">Bruto:</td>
								<td align="right"  class="td_linea10"><%=FORMATNUMBER(orecord("PESOBRUTO"),0)%></td>
							</tr>
							<tr>
								<td class="td_linea10">Tara:</td>
								<td align="right"  class="td_linea10"><%=FORMATNUMBER(orecord("PESOEGRE"),0)%></td>
							</tr>	
							<tr>
								<td class="td_linea10">Neto:</td>
								<td align="right"  class="td_linea10"><%=(FORMATNUMBER(orecord("PESOBRUTO"),0) - FORMATNUMBER(orecord("PESOEGRE"),0))%></td>
							</tr>			
							<tr>
								<td class="td_linea10">Remito:</td>
								<td align="right"  class="td_linea10"><%=orecord("REMITO")%></td>
							</tr>
							<tr>
								<td class="td_linea10">Renapa:</td>
								<td align="right"  class="td_linea10"><%=orecord("CONTORIG")%></td>
							</tr>
							<tr>
								<td class="td_linea10">Sala Extrac.:</td>
								<td align="right"  class="td_linea10"><%=orecord("NUMVAGON")%></td>
							</tr>
							<tr>
								<td class="td_linea10">Sala Homog.:</td>
								<td align="right"  class="td_linea10">FALTA</td>
							</tr>
							<tr>
								<td class="td_linea10">Estado:</td>
								<td align="right"  class="td_linea10"><%=orecord("TAMBORESTADO")%></td>
							</tr>
						</table>
					</td>
					<td>
						<table style="border:1px solid #9FA3A5; padding:1; " border="0" cellpadding="0" width="220" >
							<tr>
								<td class="td_linea10">
									<fieldset style="padding: 2">
										<legend>Tipo de Tambor</legend>
											<input type="radio" value="V1" name="R2">Alto
											<input type="radio" value="V1" name="R3">Petiso
									</fieldset>
								</td>
							</tr>
							<tr><td>Observaciones:</td></tr>
							<tr>
								<td><textarea name="obse" cols="23" rows="5" disabled="true"></textarea></td>
							</tr>
						</table>
					</td>
				</tr>
			</table>
		</td>
		<td valign="top" width="1%">&nbsp;</td>
		<td valign="top" style="border:1px solid #9FA3A5; padding:1; " width="49%">
			<table border="0" width="100%" cellpadding="0">
				<tr>
					<td  colspan="2" class="encab_tabla10">INGRESO</td>
				</tr>
				<tr>
					<td  class="td_linea10">Fecha</td> 
					<td align="right"  class="td_linea10"><%=orecord("FECING")%></td>
				</tr>
				<tr>
					<td class="td_linea10">Romaneo</td> 
					<td align="right"  class="td_linea10"><%=orecord("ROMANEO")%></td>
				</tr>
				<tr>
					<td class="td_linea10">% Humedad</td> 
					<td align="right"  class="td_linea10"><%=orecord("PORHUME")%></td>
				</tr>
				<tr>
					<td class="td_linea10">Color</td> 
					<td align="right"  class="td_linea10"><%=orecord("COLOR")%></td>
				</tr>
				<tr>
					<td class="td_linea10">Lote</td> 
					<td align="right"  class="td_linea10">FALTA</td>
				</tr>
				<tr>
					<td class="td_linea10">Color Lote</td> 
					<td align="right"  class="td_linea10">FALTA</td>
				</tr>
				<tr>
					<td  colspan="2"  class="encab_tabla10">EGRESO</td>
				</tr>
				<tr>
					<td  class="td_linea10">Fecha</td> 
					<td align="right"  class="td_linea10"><%=orecord("FECSAL")%></td>
				</tr>
				<tr>
					<td class="td_linea10">Romaneo</td> 
					<td align="right"  class="td_linea10">FALTA</td>
				</tr>
				<tr>
					<td class="td_linea10">Embarque</td> 
					<td align="right"  class="td_linea10">FALTA</td>
				</tr>

				<tr>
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
			<a href="romaneo_calidad.asp?xtambor=<%=orecord("NUMCORELA")%>&xnumcorrel=<%=orecord("NUMCORREL")%>">Ver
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