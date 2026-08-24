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
	<title>Consulta Tambores de Miel</title>
	<link rel="stylesheet" type="text/css" href="nuevo_puertos.css">
</head>

<body topmargin="0" leftmargin="0">

<%

set oconect = server.createobject("ADODB.connection")
oconect.open Application("DSN"), Application("user"), Application("passw")
set orecord = server.createobject("ADODB.recordset")

' *** Crea SQL
strsql=""
strsql = strsql & " SELECT A.NUMCORELA, A.LOTENRO, "
strsql = strsql & " Decode(A.GRADO,0,'',1,'APROBADO',2,'RECHAZADO') as NITROF, "
strsql = strsql & " A.CUENTA, A.NOMCTA, A.CTAINTEXT, A.TIPPROD, A.COMCUENTA, A.COMNOMBRE, A.CUITVEND, "
strsql = strsql & " A.GRANO, A.NOMGRANO as producto, "
strsql = strsql & " A.COMPROB, A.NOMCOMPROB, "
strsql = strsql & " NVL(A.PATCHASIS,'') as PATCHASIS, "
strsql = strsql & " NVL(A.PATACOPL,'') as PATACOPL, "
strsql = strsql & " A.ROMANEO, A.CARPORTE, A.FECING,"
strsql = strsql & " decode( to_char( A.fecsal ), '0000-00-00 00:00:00', null, to_char(A.fecsal,'dd/mm/yyyy') ) fecsalida , " 
strsql = strsql & " A.GRADO, A.FACTOR, A.CODPROCEDE, A.NOMPROCEDE, A.CODDESTINO, A.NOMDESTINO, A.PLANTA, "
strsql = strsql & " nvl(A.KGSTOTMERMAS,0) as KGSTOTMERMAS, "
strsql = strsql & " A.NOMPLANTA, TO_NUMBER(NITROFURANO) as N, "
strsql = strsql & " nvl(A.KGSBRUTOS,0) as KGSBRUTOS, " 
strsql = strsql & " nvl(A.KGSNETOS,0) as KGSNETOS, "
strsql = strsql & " nvl(A.PESOBRUTO,0) as PESOBRUTO, "
strsql = strsql & " nvl(A.PESOEGRE,0) as PESOEGRE, "
strsql = strsql & " A.STATUS, A.COLORLOTE, "
strsql = strsql & " A.NUMCORREL, A.CODMOVIE, A.TIPOROMA, "
strsql = strsql & " A.TIPOCOMP, A.COLOR, A.CONTORIG, A.TIPOCOMP, A.TDOCVEND, "
strsql = strsql & " NVL2(nitrofurano,to_char(DECODE( SIGN(151 - TO_NUMBER(NITROFURANO)),1,0,(NITROFURANO/1000)),'0.000'),'SIN RESULTADO') as NITRORESU, "
strsql = strsql & " Decode(A.TDOCVEND,0,'ALTO',1,'PETISO') as TIPOTAMBOR, "
strsql = strsql & " NVL(A.NUMVAGON,'') as NUMVAGON, "
strsql = strsql & " to_char(A.UVALUEEMBAR,'999,999,999') as UVALUEEMBAR, "
strsql = strsql & " A.OBSERVAC, A.NITROFURANO, A.LOTE, A.NROLOGEXPTOREC,"
strsql = strsql & " Decode(A.TIPOCOMP,1,'Remito:',2,'Carta de Porte:') as TIPOCOMPROBANTE, "
strsql = strsql & " Decode(A.TIPOCOMP,1,TO_CHAR(A.REMITO,'000000000000'),2,TO_CHAR(A.CARPORTE,'000000000000')) as COMPNUME, "
'strsql = strsql & " TO_CHAR(A.REMITO,'000000000000') as REMITO, TO_CHAR(A.CARPORTE,'000000000000') as CARPORTE, "
strsql = strsql & " Decode(A.STATUS,0,'PENDIENTE DE DESCARGA',80,'SIN CALIDAD',200,'CON CALIDAD') as STATUSNOM, "
strsql = strsql & " A.OBSCALIDAD, Decode(A.OBSCALIDAD,1,'CONFORME',2,'RECHAZADO',3,'FUERA DE CONDICION',9,'BAJA') as TAMBORESTADO, "
strsql = strsql & " nvl(A.PORHUME,0) as PORHUME, "
strsql = strsql & " Decode(A.PALEO,0,'NO',1,'SI') as TAPAINSPECCION, "
strsql = strsql & " Decode(A.ETIQUETAS,0,'NO',1,'SI') as ETIQUETAS, "
strsql = strsql & " B.Nombre as Procedencia "	
strsql = strsql & " from VMPESAJEMIEL A, TB_Proce B "
strsql = strsql & " WHERE (A.NUMCORREL = '"&xNUMCORREL&"')"
strsql = strsql & " AND B.CODIGO (+)= A.CODPROCEDE "

orecord.open strsql, oconect


if NOT orecord.eof then
%>
        
<div align="center">
<center>  
<table border="0" cellpadding="0" cellspacing="0" width="95%" style="border-collapse: collapse; font-family:Arial; font-size:8pt" bordercolor="#111111">
	<tr>
		<td valign="bottom" class="td_titulo">&nbsp;
			<img border="0" src="images/item_.gif" width="6" height="6"> 
			Nro. de Tambor	&nbsp; <%=orecord("NUMCORELA")%>
		</td>
		<td align="right" valign="bottom" <%if orecord("OBSCALIDAD")="2" then%> class="td_titulo_rojo" <%else%> class="td_titulo_azul"<%end if%>><%=orecord("TAMBORESTADO")%></td>
	</tr>
</table>

<table width="95%" style="border-collapse: collapse; font-family:Arial; font-size:8pt" bordercolor="#111111" cellpadding="0" cellspacing="0">

	<tr width="100%">
		<td valign="bottom" class="td_lineaV"  height="20">
			<b>Exportador: <%=orecord("COMCUENTA")&" - "&orecord("COMNOMBRE")%></b>
		</td>
		<td align="right" valign="bottom" class="td_lineaV" height="20">
			<b>Producto: <%=orecord("GRANO")&" - "&orecord("PRODUCTO")%></b>
		</td>
	</tr>
	<tr width="100%">
		<td valign="bottom"  colspan="3"class="td_lineaV" height="20" width="100%">
			<b>Vendedor: <%=orecord("CUENTA")&" - "&orecord("NOMCTA")%></b>
		</td>
	</tr>
</table>
</center>
<table width="95%" style="border-collapse: collapse; font-family:Arial; font-size:9pt" bordercolor="#111111" cellpadding="0" cellspacing="0">
	<tr>
		<td valign="bottom" class="td_lineaV" height="20"><b>Comprob.:</b> <%=orecord("NOMCOMPROB")%></td>
    	<td valign="bottom" class="td_linea" height="20" width="268"><b>Status:   </b><%=orecord("STATUSNOM")%> / <%=orecord("STATUS")%></td>
		<td align="right" valign="bottom" class="td_lineaV" height="20" width="238"><b>Planta:</b> <%=orecord("NOMPLANTA")%></td>
	</tr>
</table>
</center>
</div>
<table><tr><td></td></tr></table>
<div>
<center>
	<table width="95%" style="border:1px solid #9FA3A5; padding:1; border-collapse: collapse; font-family:Arial; font-size:8pt" bordercolor="#111111" cellpadding="0" cellspacing="0">
	<tr>
	<td>
		<table width="99%" >
			<tr>
				<td  class="td_linea10"><b><%=orecord("TIPOCOMPROBANTE")%></b></td>
				<td align="left" class="td_linea10" width="114"><%=mid(orecord("COMPNUME"),1,5)%>-<%=mid(orecord("COMPNUME"),6,12)%></td>
				<td  align="right" class="td_linea10"><b>Fecha Descarga:</b>&nbsp;<%=mid(orecord("FECING"),1,10)%>&nbsp;</td>

			</tr>	
		</table>
		<table width="565" >
			<tr>
				<td colspan="4" class="td_linea10" width="20%"><b>Observaciones:</b></td>
				<td align="left">&nbsp;<%=orecord("OBSERVAC")%>&nbsp;</td>
			</tr>
		</table>
	</td>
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
					<tr >
						<td colspan="2" class="encab_tabla10">Datos de Procedencia</td>
					</tr>	
					<tr>
						<td  width="30%" class="td_linea10">Procedencia:</td>
						<td align="left" class="td_linea10"><%=orecord("CODPROCEDE")&" - "&orecord("PROCEDENCIA")%></td>
					</tr>
					<tr>
						<td  width="30%" class="td_linea10">Destino:</td>
						<td align="left"  class="td_linea10"><%=orecord("PLANTA")&" - "&orecord("NOMPLANTA")%></td>
					</tr>
				<tr>
					<td width="30%" class="td_linea10">Patente Chasis:</td>
					<td align="left"  class="td_linea10"><%=orecord("PATCHASIS")%>&nbsp;</td>
				</tr>
				<tr>
					<td width="30%" class="td_linea10">Patente Acoplado:</td>
					<td width="70%"align="left"  class="td_linea10"><%=orecord("PATACOPL")%>&nbsp;</td>
				</tr>
			</table>
			<table><tr><td></td></tr></table>
			<table style="border:1px solid #9FA3A5; padding:1; " border="0" cellpadding="0" width="100%">
				<tr>
					<td width="243">
						<table width="275">
							<tr>
								<td class="td_linea10">Kilos Bruto:</td>
								<td align="right"  class="td_linea10"><%=FORMATNUMBER(orecord("PESOBRUTO"),0)%></td>
							</tr>
							<tr>
								<td class="td_linea10">Kilos Tara:</td>
								<td align="right"  class="td_linea10"><%=FORMATNUMBER(orecord("PESOEGRE"),0)%></td>
							</tr>	
							<tr>
								<td class="td_linea10">Kilos Neto:</td>
								<td align="right"  class="td_linea10"><%=(FORMATNUMBER(orecord("PESOBRUTO"),0) - FORMATNUMBER(orecord("PESOEGRE"),0))%></td>
							</tr>			
							<tr>
								<td class="td_linea10">Renapa:</td>
								<td align="right"  class="td_linea10"><%=orecord("CONTORIG")%></td>
							</tr>
							<tr>
								<td class="td_linea10">Sala Extrac.:</td>	
								<td align="right"  class="td_linea10" <%if orecord("COMPROB")="11" then%>>&nbsp;<%=orecord("NUMVAGON")%><%else%>&nbsp;<%end if%></td>
							</tr>
							<tr>
								<td class="td_linea10">Sala Homog.:</td>
								<td align="right"  class="td_linea10" <%if orecord("COMPROB")="12" then%>>&nbsp;<%=orecord("NUMVAGON")%><%else%>&nbsp;<%end if%></td>
							</tr>
							<tr>
								<td class="td_linea10">Estado:</td>
								<td align="right"  class="td_linea10"><%=orecord("TAMBORESTADO")%></td>
							</tr>
							<tr>
								<td class="td_linea10" >Tipo de Tambor:</td>
								<td align="right"  class="td_linea10"><%=orecord("TIPOTAMBOR")%></td>
							</tr>
							<tr>
								<td class="td_linea10">Tapa de Inspección:</td>
								<td align="right" class="td_linea10"><%=orecord("TAPAINSPECCION")%></td>
							</tr>
						</table>

					</td>
					<td>
						<table width="182" height="179">
							<tr><td height="19"><b>Observaciones:</b></td></tr>
							<tr>
								<td valign="top" class="tdborder"><%=orecord("OBSERVAC")%>&nbsp;&nbsp; </td>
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
					<td class="td_linea10">Romaneo:</td> 
					<td align="right"  class="td_linea10"><%=orecord("ROMANEO")%></td>
				</tr>
				<%if session("supervisor") = "Y" OR session("interno") = "Y" OR session("veMiel") = "Y" then%>
				<tr>
					<td class="td_linea10">% Humedad:</td> 
					<td align="right"  class="td_linea10"><%=FORMATNUMBER(orecord("PORHUME"),2)%></td>
				</tr>
				<tr>
					<td class="td_linea10">Color:</td> 
					<td align="right"  class="td_linea10"><%=orecord("COLOR")%></td>
				</tr>
				<%end if%>
				<tr>
					<td class="td_linea10">Nitrofurano:</td> 
					<td align="right"  class="td_linea10">&nbsp;<%=orecord("NITROF")%></td>
				</tr>
				<tr>
					<td class="td_linea10">Lote:</td> 
					<td align="right"  class="td_linea10"><%=orecord("LOTENRO")%></td>
				</tr>
				<%if session("supervisor") = "Y" OR session("interno") = "Y" OR session("veMiel") = "Y" then%>
				<tr>
					<td class="td_linea10">Color Lote:</td> 
					<td align="right"  class="td_linea10"><%=orecord("COLORLOTE")%></td>
				</tr>
				<%end if%>
				<tr>
					<td class="td_linea10">Total Mermas:</td> 
					<td align="right"  class="td_linea10"><%=orecord("KGSTOTMERMAS")%></td>
				</tr>
				<tr>
					<td align="left" class="td_linea10">Imprimió Etiqueta:</td>
					<td align="right" class="td_linea10"><%=orecord("ETIQUETAS")%></td>
				</tr>
				<tr>
					<td  colspan="2"  class="encab_tabla10" height="24">EGRESO</td>
				</tr>
				<tr>
					<td  class="td_linea10">Fecha</td> 
					<td align="right"  class="td_linea10">&nbsp;<%=orecord("FECSALIDA")%></td>
					
				</tr>
				<tr>
					<td class="td_linea10">Romaneo</td> 
					<td align="right"  class="td_linea10"><%=orecord("NROLOGEXPTOREC")%></td>
				</tr>
				<%if session("supervisor") = "Y" OR session("interno") = "Y" OR session("veMiel") = "Y" then%>
				<tr>
					<td class="td_linea10">Embarque</td> 
					<td align="right"  class="td_linea10"><%=orecord("UVALUEEMBAR")%></td>
				</tr>
				<%end if%>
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
		<td>
			<p align="right"><font size="2" face="Verdana">
			<%if request("xTipoAna")="" then%>
			<%else%>
			<a href="romaneo_calidad.asp?xnumcorela=<%=orecord("NUMCORELA")%>&xtipoana=1&xobscalidad=<%=orecord("OBSCALIDAD")%>&xtamborestado=<%=orecord("TAMBORESTADO")%>">Ver
			Calidad</a></font>
			<%end if%>
		</td>
	</tr>
</table>
</center>
</div>
<%
end if
orecord.close
oconect.close
set oconect = nothing
set orecord = nothing
%>

</body>

</html>