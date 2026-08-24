<%

xnumcorrel=request("xnumcorrel")
xdividecomer=request("xdividecomer")
xtambor=request("xtambor")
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

' *** Crea SQL para los TIPOANA=1
strsql=""
strsql = strsql & " SELECT TipoAna, NumCorela, Resultado "
strsql = strsql & " FROM mpcalidad"
strsql = strsql & " WHERE NumCorela>11000 AND NumCorela<11500"

'strsql = strsql & " SELECT TipoAna, NumCorrel "
'strsql = strsql & " FROM mpesaje"
'strsql = strsql & " WHERE NumCorela>11000 AND NumCorela<11500"

orecord.open strsql, oconect
'response.write strsql

%>

<form method="POST" action="romaneo_calidad_prueba.asp" style="float: left" name="formcalidad">

<div align="center">
	<center>
		<table BORDER="0" width="85%" cellspacing="0" style="border-collapse: collapse" bordercolor="#111111" cellpadding="0">
			<tr>
				<td valign="bottom" align="right"  class="td_titulo">
					<img border="0" src="images/item_.gif" width="6" height="6">Tambor:&nbsp;      <%=xtambor%>       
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
						<td  align="left" class="encab_tabla10">Tambor</td>
						<td  align="left" class="encab_tabla10">Tipo Análisis</td>
						<td  align="left" class="encab_tabla10">Resultados</td>
					</tr>
					<% Do while not orecord.eof%>
						<tr>
							<td style="border-bottom:medium none #C0C0C0; border-left-style:none; border-left-width:medium; border-top-style:none; border-top-width:medium; border-right-style:none; border-right-width:medium" bgcolor="#FFFFFF">
								<font size="2" face="Arial">
									&nbsp;<%=orecord("NUMCORELA")%>
								</font>
							</td>
							<td style="border-bottom:medium none #C0C0C0; border-top-style:none; border-top-width:medium; border-left-style:none; border-left-width:medium; border-right-style:none; border-right-width:medium" bgcolor="#FFFFFF">
								<p align="right">
								<font size="2" face="Arial">
									&nbsp;<%=orecord("TIPOANA")%>
								</font>
							</td>
							<!--td style="border-bottom:medium none #C0C0C0; border-top-style:none; border-top-width:medium; border-left-style:none; border-left-width:medium; border-right-style:none; border-right-width:medium" bgcolor="#FFFFFF">
								<p align="right">
								<font size="2" face="Arial">
									&nbsp;<%=orecord("RESULTADO")%>
								</font>
							</td-->
						</tr>
						<% orecord.MoveNext
					Loop%>
				</table>
			</center>
		</td>
	</tr>
</table>

<%orecord.close%>
</div>
</div>
</body>
</html>