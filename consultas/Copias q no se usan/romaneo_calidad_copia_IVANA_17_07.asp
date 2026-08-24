<%

xnumcorrel=request("xnumcorrel")
xdividecomer=request("xdividecomer")
xcarporte=request("xcarporte")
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

<body topmargin="0">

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

' *** Crea SQL
strsql=""
strsql = strsql & " SELECT b.ROMANEO, b.CARPORTE,a.DETALLE, a.BONIREBA, a.RESULTADO, a.NUMBOLANALISIS, "
strsql = strsql & " b.FACTOR, b.GRADO, nvl(b.KGSVOLATIL,0) KGSVOLATIL, b.TURNO, b.PORZARANDEO, b.PORHUME  "
strsql = strsql & " FROM VMPESAJECALIDAD2 A, VMPESAJEPUERTO2 B "
strsql = strsql & " WHERE  b.CARPORTE ='"&xcarporte&"' "
strsql = strsql & " AND (a.NUMCORELA= '"&xnumcorrel& "' ) "
strsql = strsql & " AND (a.NUMCORELA=b.NUMCORREL ) "
orecord.open strsql, oconect


If not orecord.eof then
xromaneo    = orecord("ROMANEO")
xgrado      = orecord("grado")
xfactor     = orecord("FACTOR")
xPORHUME    = orecord("PORHUME")
'xcodzaranda = orecord("CODZARANDA")
'xdetzaranda = orecord("detzaranda")
xPORZARAN   = orecord("PORZARANDEO")
xKGSVOLATIL   = orecord("KGSVOLATIL")
xCARPORTE   = orecord("CARPORTE")
xNunBolAnalisis= orecord("NUMBOLANALISIS")

end if
  %>


<div align="center">
	<center>
		<table BORDER="0" width="85%" cellspacing="0" style="border-collapse: collapse" bordercolor="#111111" cellpadding="0">
			<tr>
				<td class="td_titulo">
					&nbsp;<img border="0" src="../images/item_.gif" width="6" height="6"> Calidad&nbsp;     <%=xROMANEO%>
				</td>
				<td valign="bottom" align="right"  class="td_titulo">
					<img border="0" src="../images/item_.gif" width="6" height="6">Carta de Porte:&nbsp;      <%=xCARPORTE%>       
				</td>
				<td valign="bottom" align="right" class="td_titulo">
					<img border="0" src="../images/item_.gif" width="6" height="6">Certificado Cámara: <%=xNunBolAnalisis%>
				</td>
			</tr>
		</table>
	</center>
</div>
<% if orecord.eof then %>
<div align="center">
	<center>
		<table BORDER="0" width="85%" cellspacing="0" style="border-collapse: collapse" bordercolor="#111111" cellpadding="0">
			<tr>
				<td >
					<p align="center">
					<font face="Arial" color="#3D1993">
						<span lang="es">***** </span>No hay Datos <span lang="es">****</span>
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
						<td  align="left" class="encab_tabla10">Detalle</td>
						<td  align="left" class="encab_tabla10">Análisis</td>
						<td  align="left" class="encab_tabla10">Bon/Reb.</td>
					</tr>
					<% Do while not orecord.eof%>
						<tr>
							<td style="border-bottom:medium none #C0C0C0; border-left-style:none; border-left-width:medium; border-top-style:none; border-top-width:medium; border-right-style:none; border-right-width:medium" bgcolor="#FFFFFF">
								<font size="2" face="Arial">
									&nbsp;<%=orecord("DETALLE")%>
								</font>
							</td>
							<td style="border-bottom:medium none #C0C0C0; border-top-style:none; border-top-width:medium; border-left-style:none; border-left-width:medium; border-right-style:none; border-right-width:medium" bgcolor="#FFFFFF">
								<p align="right">
								<font size="2" face="Arial">
									&nbsp;<%=orecord("RESULTADO")%>
								</font>
							</td>
							<td style="border-bottom:medium none #C0C0C0; border-right-style:none; border-right-width:medium; border-top-style:none; border-top-width:medium; border-left-style:none; border-left-width:medium" bgcolor="#FFFFFF">
								<font size="2" face="Arial">
									&nbsp;<%=orecord("bonireba")%>
								</font>
							</td>
						</tr>
						<% orecord.MoveNext
					Loop%>
				</table>
			</center>
		</td>
		<td valign="top" style="border: 1 solid #9FA3A5">
			<div align="center">
				<center>
					<table border="0" cellpadding="0" width="100%" height="126" style="border-collapse: collapse" cellspacing="1" >
						<tr>
							<td width="50%"  height="16" class="linea_resaB">Grado</td>
							<td width="50%"  align="right" height="16" class="linea_resaB"><%=xgrado%></td>
						</tr>
						<tr>
							<td width="50%" height="16" class="linea_resaB">Factor</td>
							<td width="50%"  align="right" height="16" class="linea_resaB"><%=xfactor%></td>
						</tr>
						<tr>
							<td width="50%" height="16" class="linea_resaB">% Humedad</td>
							<td width="50%"  align="right" height="16" class="linea_resaB"><%=xPORHUME%></td>
						</tr>
						<tr>
							<td width="50%" height="16" class="linea_resaB">% Zarandeo</td>
							<td width="50%"  align="right" height="16" class="linea_resaB"><%=xPORZARAN%></td>
						</tr>
						<tr>
							<td width="50%" height="16" class="linea_resaB">Kgs. Volátil</td>
							<td width="50%"  align="right" height="16" class="linea_resaB"><%=xKGSVOLATIL%></td>
						</tr>
					</table>
				</center>
			</div>
		</td>
	</tr>
</table>
<% orecord.close
'set orecord = server.createobject("ADODB.recordset")
'strsql=""
'strsql = strsql & " select "
'strsql = strsql & " nvl(mpesaje.grucam,0), "
'strsql = strsql & " codgracam.detalle "
'strsql = strsql & " from mpesaje, codgracam "
'strsql = strsql & " where mpesaje.NUMCORREL ="&xnumcorrel
'strsql = strsql & " and (nvl(mpesaje.grucam,0) <> 0 "
'strsql = strsql & " and mpesaje.grucam = codgracam.codigo "
'strsql = strsql & " and mpesaje.grano = codgracam.grano) "


'orecord.open strsql, oconect
'if not orecord.eof then
%>
<!--table width="85%" style="font-family: Verdana; font-size: 10pt" cellspacing="0" cellpadding="0">

<tr>
        <td  width="648" class="td_titulo">
       &nbsp;<img border="0" src="images/item_.gif" width="6" height="6"> Motivo Envío a Cámara
		</td>
</tr>

<% 'do while not orecord.eof%>
<tr>
<TD width="648">
<%'=orecord("detalle")%>
</td>
</tr>
<%'orecord.movenext
'loop%>
</table-->


<%
'end if
'orecord.close
'set orecord = server.createobject("ADODB.recordset")

'strsql=""
'strsql = strsql & " select  tb_detan.orden as orden, "
'strsql = strsql & "  tb_detan.detaanali as detaanili, "
'strsql = strsql & "	 substr(mpesaje.elecam,(orden-1)+1,1) "
'strsql = strsql & " from tb_detan, mpesaje "
'strsql = strsql & " where (mpesaje.grucam = 0 or mpesaje.grucam is null ) "
'strsql = strsql & " and mpesaje.NUMCORREL ="&xnumcorrel
'strsql = strsql & " and mpesaje.grano=tb_detan.grano "
'strsql = strsql & " and substr(mpesaje.elecam,(orden-1)+1,1)=1 "
'strsql = strsql & " and (mpesaje.grano = tb_detan.grano ) "
'strsql = strsql & " order by orden "
'orecord.open strsql, oconect 
'if not orecord.eof then%>

<!--table width="85%" cellspacing="0" cellpadding="0">
<tr>
 <td  width="648" class="td_titulo">
       &nbsp;<img border="0" src="images/item_.gif" width="6" height="6"> Motivo Envío a Cámara
      
	</td>
</tr>
<%' do while not orecord.eof%>
<tr><TD width="648">

<%'=orecord("detaanili")%>
</td>
</tr>
<%'orecord.movenext
'loop%>
</table-->
<%
'end if
'orecord.close
oconect.close
set oconect = nothing
set orecord = nothing
%>


<div align="center">
	<center>
		<table width="85%" cellspacing="0" cellpadding="0" style="border-collapse: collapse" bordercolor="#111111">
			<tr>
				<td align="center" colspan="2">&nbsp;</td>
			</tr>
			<tr>
				<td align="center">
					<p align="left">
					<span lang="es"><font size="2">&nbsp;</font><font face="Verdana" size="1">
					<a href="descargas_form.asp?xnumcorrel=<%=xnumcorrel%>">
					&lt; Volver</a> | <a href="JavaScript:print()"><font face="Verdana" size="1" color="#000066">Imprimir</font></a><font size="2">
					</font>
				</td>
				<td align="center">&nbsp;</td>
			</tr>
		</table>
	</center>
</div>
</div>
</body>
</html>