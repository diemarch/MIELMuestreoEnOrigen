<html>

<head>
<meta http-equiv="Content-Type" content="text/html; charset=windows-1252">
<meta http-equiv="Content-Language" content="es">
<title>Busca Descargas</title>
<meta name="GENERATOR" content="Microsoft FrontPage 6.0">
<meta name="ProgId" content="FrontPage.Editor.Document">
<link rel="stylesheet" type="text/css" href="../nuevo_puertos.css">

	<script>
		function mOvr(src,clrOver) {
			if (!src.contains(event.fromElement)) {
				src.style.cursor = 'default';
				src.bgColor = clrOver;
			}
		}
		function mOut(src,clrIn) {
			if (!src.contains(event.toElement)) {
				src.style.cursor = 'default';
				src.bgColor = clrIn;
			}
		}
		function mClk(src) {
			if(event.srcElement.tagName=='TR'){
				src.children.tags('A')[0].click();
			}
		}
	</script>

</head>

<body topmargin="0" leftmargin="0">
<%
zcuenta=request("zcuenta")
ztambor=request("ztambor")
zanalisis=request("zanalisis")
zstatus=request("zstatus")

xejecutar=request("xejecutar")

KGSVOLATIL =0
KGS_ORIGEN =0
KGSNETOS=0

dim oconect
dim orecord
dim strsql
dim nTotMovimientos

set oconect = server.createobject("ADODB.connection")
oconect.open Application("DSN"), Application("user"), Application("passw")


%>

<%
'FECHA
If request("per1") = "" Then
	Per1 = Date()
	Per2 = Per1
Else
	Per1 = request("per1")
	Per2 = request("per2")
End If
session.LCID = 11274
%>

<div align="center">
<center>
<table cellpadding="0" width="100%" cellspacing="0" border="0" style="font-family: Arial; font-size: 8 pt; border-collapse:collapse" bordercolor="#111111">
	<tr>
		<td  colspan="2" class="td_titulo">
			</center>
			&nbsp;<img border="0" src="../images/item_.gif" width="6" height="6"> Consulta de Tambores de Miel</td></tr>
	<tr>
		<td  width="15">&nbsp;</td>
		<td align="center">&nbsp;</td>
	</tr>
</table>
<%if session("gcuenta") <> "0" then%>
	<table border="0" cellpadding="0" cellspacing="0" width="100%" style="font-family: Arial; font-size: 10 pt; border-collapse:collapse" bordercolor="#111111">
		<!--tr>
			<td class="linea_resaB"><b><font size="2" face="Verdana">&nbsp;<%=session("gnombre")%></font></b></td>
		</tr-->
		<tr>
		<td align="center" bgcolor="#FFFFFF">
			<form method="POST" action="descargas_buscar_copia_IVANA_17_07.asp" style="float: left" name="formulario1">
				<table width="100%" class="linea_resaB" style="font-family: Arial; font-size: 10 pt; border-collapse:collapse" bordercolor="#111111">
					<tr>
						<td><b>Fecha Desde:</b></td>
						<td><p><input type="text" name="per1" size="20" value="<%=(per1)%>"></p></td>
						<td><b>Hasta:</b></td>
						<td><p><input type="text" name="per2" size="20" value="<%=(per2)%>"></p></td>
						<td><%if session("FiltroCuentas") = "" then%><b>Cuenta:</b><%end if%></td>
						<td><%if session("FiltroCuentas") = "" then%><p><input type="text" name="zcuenta" size="20" value="<%=zcuenta%>"></p><%end if%></td>
					</tr>
					<tr>
						<td><b>Nro. Tambor:</b></td>
						<td><p><input type="text" name="ztambor" size="20" value="<%=ztambor%>"></p></td>
						<td><b>Análisis:</b></td>
						<td><p><input type="text" name="zanalisis" size="20" value="<%=zanalisis%>"></p></td>
						<td><b>Status:</b></td>
						<td>
							<select size="1" name="zstatus">
								<option VALUE="" <%if zstatus = "" then%>selected<%end if%>></option>
								<option VALUE="0" <%if zstatus = "0" then%>selected<%end if%>>PENDIENTE DE DESCARGA</option>
								<option VALUE="80" <%if zstatus = "80" then%>selected<%end if%>>SIN CALIDAD</option>
								<option VALUE="200" <%if zstatus = "200" then%>selected<%end if%>>CON CALIDAD</option>
							</select>
						</td>
						<td><td><input type="submit"  align="right" value="Buscar" name="B1"></td></td>
					</tr>
					<!--tr>
						<td></td>
						<td></td>
						<td></td>
						<td></td>
						<td></td>
						<td><input type="submit"  align="right" value="Buscar" name="B1"></td>
					</tr-->
					<input type="hidden" name="xejecutar" value="1">
				</table>
			</form>
		</td>
		</tr>
	</table>
<% end if%>
<div align="center">
<center>
<%
if xejecutar="1" then
	set orecord = server.createobject("ADODB.recordset")
	strsql = "" 
	strsql = strsql & " select NOMCTA, "
	strsql = strsql & " NOMGRANO as Producto, "
	strsql = strsql & " COMCUENTA as CExportador, "
	strsql = strsql & " COMNOMBRE as Exportador, "
	strsql = strsql & " CORCUENTA as CCorredor, "
	strsql = strsql & " CORNOMBRE as Corredor, "
	strsql = strsql & " COMPROB as NCOMPROBANTE, "
	strsql = strsql & " NOMCOMPROB as Comprobante, "
	strsql = strsql & " PATCHASIS as PATCHASIS, "
	strsql = strsql & " PATACOPL as PATACOPL, "
	strsql = strsql & " to_char(nvl(ORIBRUTO,0)-nvl(ORITARA,0)) as KGS_ORIGEN, "
	strsql = strsql & " CARPORTE as CARPORTE, "
	strsql = strsql & " TURNO as TURNO, "
	strsql = strsql & " to_char(FECING, 'DD/MM/YYYY') as FECING, "
	strsql = strsql & " GRADO as GRADO, "
	strsql = strsql & " NOMPROCEDE as Procedencia, "
	strsql = strsql & " to_char(nvl(KGSBRUTOS,0)) as KGSBRUTOS, "
	strsql = strsql & " to_char(nvl(KGSNETOS,0)) as KGSNETOS, "
	strsql = strsql & " OBSCALIDAD as OBSCALIDAD, "
	strsql = strsql & " STATUS as STATUS, "
	strsql = strsql & " CODIGORECBALANZA as CODIGORECBALANZA, NUMCORELA,"
	strsql = strsql & " to_char(nvl(KGSVOLATIL,0)) as KGSVOLATIL, "
	strsql = strsql & " NUMCORREL as NUMCORREL "	
	strsql = strsql & " from VMPESAJEPUERTO2 "
	strsql = strsql & " WHERE to_date(to_char(FECING,'dd/mm/yyyy'),'dd/mm/yyyy') >= to_date('" & per1 & "','dd/mm/yyyy') "
	strsql = strsql & " AND to_date(to_char(FECING,'dd/mm/yyyy'),'dd/mm/yyyy') < to_date('" & per2 & "','dd/mm/yyyy') "
	
	
	if trim(zcuenta)<>"" then
		strsql = strsql & "AND (upper(trim(CUENTA))) = '" &(ucase(trim(zcuenta)))& "'"
	end if

	if trim(ztambor)<>"" then
		strsql = strsql & " AND (trim(NUMCORELA)) = '" &(trim(ztambor))& "'"
	end if

	'if trim(ztambor)<>"" then
	'	strsql = strsql & " AND (trim(TIPOANA)) = '" &(trim(zanalisis))& "'"
	'end if
	
	if trim(zstatus)<>"" then
		strsql = strsql & " AND (trim(STATUS)) = '" &(trim(zstatus))& "'"
	end if
				
	if session("filtrocuentas") <> "" then
		strsql = strsql & " AND (CUENTA IN " & session("filtrocuentas") & ") "
	end if

	
	orecord.open strsql, oconect
	
	if orecord.eof then%>
	<div align="center">
	<center>
	<table cellpadding="0" width="100%" cellspacing="0" border="0" style="font-family: Arial; font-size: 8 pt; border-collapse:collapse" bordercolor="#111111">
		<tr>
		</tr>
		<tr>
			<td align="center" bgcolor="#FFFFFF">
				<p><font face="Verdana" size="2" color="#000066"><b>
				<span lang="es">&nbsp;******&nbsp;</span>No se encontraron datos que coincidan con su búsqueda</span>
				<span lang="es">******</span></td>
				</tr>
	   
	</table>
	<% end if
	
	if not orecord.eof then %>
	
	<table border="0" cellpadding="0" cellspacing="2" width="100%" style="font-family: Arial; font-size: 8 pt; border-collapse:collapse" bordercolor="#111111">
		<tr>
			<td  align="center" class="encab_tabla">Cuenta</td>
			<td  align="center" class="encab_tabla">Fecha</td>
			<td  align="center" class="encab_tabla">Status</td>
			<td  align="center" class="encab_tabla">Tambor</td>
			<td  align="center" class="encab_tabla">Kilos</td>
			<td  align="center" class="encab_tabla">Nitrofurano</td>
			<td  align="center" class="encab_tabla">Estado del Tambor</td>
		</tr>
	<%nTotMovimientos = 0
		do while not orecord.eof
	%>
	
		<tr onclick="mClk(this);" onmouseout="mOut(this,'#ffffff');" onmouseover="mOvr(this,'#F2F2F2');">
		    <td valign="top" class="td_linea"><%=mid(orecord("NOMCTA"),1,50)%></td>
		    <td valign="top" class="td_linea"><%=mid(orecord("FECING"),1,15)%></td>
		    <%SELECT CASE ucase(trim(orecord("STATUS")))
				CASE "0"%>
			    	<td valign="top" class="td_linea"><%="PENDIENTE DE DESCARGA"%></td>
		    	<%CASE "80"%>
			    	<td valign="top" class="td_linea"><%="SIN CALIDAD"%></td>
			    <%CASE "200"%>
				    <td valign="top" class="td_linea"><%="CON CALIDAD"%></td>
			<%END SELECT%>
		    <td valign="top" class="td_linea">
		    	<a HREF="descargas_form.asp?xnumcorrel=<%=orecord("NUMCORREL")%>"><%=orecord("NUMCORELA")%></a>
			</td>
		    <td valign="top" align="right" class="td_linea"><%=FORMATNUMBER(orecord("KGS_ORIGEN"),0)%></td>
		    <%SELECT CASE ucase(trim(orecord("GRADO")))
				CASE "0"%>
			    	<td valign="top" class="td_linea"><%=""%></td>
		    	<%CASE "1"%>
			    	<td valign="top" class="td_linea"><%="APROBADO"%></td>
			    <%CASE "2"%>
				    <td valign="top" class="td_linea"><%="RECHAZADO"%></td>
			<%END SELECT%>
			<%SELECT CASE ucase(trim(orecord("CODIGORECBALANZA")))
				CASE "1"%>
			    	<td valign="top" class="td_linea"><%="CONFORME"%></td>
		    	<%CASE "2"%>
			    	<td valign="top" class="td_linea"><%="RECHAZADO"%></td>
			<%END SELECT%>

		</tr>
	  <%
		'*** Acumulados
		KGS_ORIGEN = KGS_ORIGEN + orecord("KGS_ORIGEN")
		'KGSNETOS= KGSNETOS + orecord("KGSNETOS")
		nTotMovimientos = nTotMovimientos + 1
		orecord.MoveNext
	loop
	%>
		<!--tr>
			<td valign="TOP" colspan="8" class="totales">Totales</td>
			<td valign="TOP" align="right" class="totales"><%=FORMATNUMBER((KGS_ORIGEN),0)%></td>
		</tr-->
		<tr>
			<td valign="TOP" colspan="8" class="totales" height="10"></td>
		</tr>
	
	<%orecord.close
	set orecord = nothing
	oconect.close
	set oconect = nothing%>
	  
		<tr>
			<td valign="TOP" colspan="10">
				<font size="2"><span lang="es">&nbsp;</span>Movimientos: <%=nTotMovimientos%></font>
			</td>
		</tr>
	</table>
	<%end if
end if%>

<div align="center">
<center>
<table width="98%" cellspacing="0" cellpadding="0" style="border-collapse: collapse" bordercolor="#111111">
	<tr>
		<td align="center" colspan="2">&nbsp;</td>
	</tr>
	<tr>
		<td align="center">
			<p align="left">
			<span lang="es"><font size="2">&nbsp;</font><font face="Verdana" size="1"><a target="_top" href="../existencia.asp">&lt; 
			Volver</a> | <a href="JavaScript:print()"><font face="Verdana" size="1" color="#000066">Imprimir</font></a><font size="2">
			</font>
		</td>
		<td align="center">
			<p align="right"><span lang="es"><font size="1" face="Verdana">&nbsp;</font></span><font face="Verdana"><span lang="es"><font size="1">Información 
			en línea con el sistema de administración de ACA</font></span></font>
		</td>
	</tr>
</table>
</center>
</div>

</div>
</div>
</div>
</div>
</body>

<script language="VbScript">
	on error resume next
		
	formulario1.per1.focus()
	on error goto 0
	Function Formulario1_OnSubmit()
		'*****PRIMER PERIODO
		if trim(formulario1.per1.value) = "" then
			msgbox "Ingrese el periodo desde el cual desea consultar",	48, "Atención"
			formulario1.per1.focus
			formulario1.per1.value = Date()
			Formulario1_OnSubmit = false
		else
			per1 = trim(formulario1.per1.value)
		end if
		
		'*****SEGUNDO PERIODO
		if trim(formulario1.per2.value) = "" then
			msgbox "Ingrese el periodo hasta el cual desea consultar",	48, "Atención"
			formulario1.per2.focus
			formulario1.per2.value = Date()
			Formulario1_OnSubmit = false
		else
			per2 = trim(formulario1.per2.value)	
		end if
	End Function
</script>

</html>