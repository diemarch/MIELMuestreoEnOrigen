<html>

<head>
<meta http-equiv="Content-Type" content="text/html; charset=windows-1252">
<meta http-equiv="Content-Language" content="es">
<title>Busca Descargas</title>
<meta name="GENERATOR" content="Microsoft FrontPage 6.0">
<meta name="ProgId" content="FrontPage.Editor.Document">
<link rel="stylesheet" type="text/css" href="nuevo_puertos.css">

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
zexportar=request("zexportar")

zloted=request("zloted")
zloteh=request("zloteh")

zselect = request("zselect")

'response.write "Supervisor: "
'response.write session("supervisor")
'response.write "Interno: "
'response.write session("interno")
'response.write "Ve Miel: "
'response.write session("veMiel")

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
			&nbsp;<img border="0" src="images/item_.gif" width="6" height="6"> Consulta Tambores de Miel</td></tr>
	<tr>
		<td  width="15">&nbsp;</td>
		<td align="center">&nbsp;</td>
	</tr>
</table>
<%if session("gcuenta") <> "0" then%>
<%if session("supervisor") = "Y" OR session("interno") = "Y" OR session("veMiel") = "Y" then%>
	<table border="0" cellpadding="0" cellspacing="0" width="100%" style="font-family: Arial; font-size: 10 pt; border-collapse:collapse" bordercolor="#111111">
		<tr>
		<td align="center" bgcolor="#FFFFFF">
			<form method="POST" action="descargas_buscar.asp" style="float: left" name="formulario1">
					<input type="hidden" name="xejecutar" value="1">
					<table width="100%" class="linea_resaB" style="font-family: Arial; font-size: 10 pt; border-collapse:collapse" bordercolor="#111111">
					<tr bordercolor=#003366>
						<td width="15%"><b>
							<input  id="select1"
									type="radio" 
									value="1" 
									name="zselect" <%if zselect=1 OR xejecutar<>1 then%> checked <%end if%>>Fecha creación lote</b>
						</td>
						<td width="5%"><b>Desde:</b></td>
						<td width="10%"><input type="text" name="per1" size="10" value="<%=(per1)%>"></td>
						<td width="5%"><b>Hasta:</b></td>
						<td width="10%"><input type="text" name="per2" size="10" value="<%=(per2)%>"></td>
						<%if session("OcultaCondicion")="N" then %>
						<td width="10%"><b>Condición:</b></td>						
						<td width="20%">
							<select size="1" name="zstatus">
								<option VALUE=""  <%if zstatus = "" then%>selected<%end if%>></option>
								<option VALUE="S" <%if zstatus = "S" then%>selected<%end if%>>SIN RESULTADO</option>
								<option VALUE="C" <%if zstatus = "C" then%>selected<%end if%>>CON RESULTADO</option>
							</select>
						</td>
						<%end if%>
						<td width="5%">
							<%if session("supervisor") = "Y" OR session("interno") = "Y" OR session("veMiel") = "Y" then%><b>Cuenta:</b><%end if%>
						</td>
						<td width="10%">
							<%if session("supervisor") = "Y" OR session("interno") = "Y" OR session("veMiel") = "Y"then%><p><input type="text" name="zcuenta" size="10" value="<%=zcuenta%>"></p><%end if%>
						</td>
					</tr>
					<tr>
						<td width="15%"><b>
							<input 	id="select2"
									type="radio" 
									value="2" 
									name="zselect" 
									alt="Sólo podrá filtrar por número de lotes (Desde/Hasta)"
									<%if zselect=2 then%> checked <%end if%>
									>Nº de Lote</b>
						</td>
						<td width="5%"><b>Desde:</b></td>
						<td width="10%"><p><input type="text" name="zloted" size="10" value="<%=zloted%>"></p></td>
						<td width="5%"><b>Hasta:</b></td>
						<td width="10%"><p><input type="text" name="zloteh" size="10" value="<%=zloteh%>"></p></td>
						<td width="10%"><b>
							<input	id="select3"
									type="radio" 
									value="3" 
									alt="Sólo podrá filtrar por número de Tambor"
									name="zselect" <%if zselect=3 then%> checked <%end if%>>Tambor:</b>
						</td>
						<td width="20%"><p><input type="text" name="ztambor" size="10" value=<%=ztambor%>></p></td>
						<td width="5%"><b>
							<input 	id="select4"
									type="radio" 
									value="4" 
									name="zselect"
									alt="Sólo podrá filtrar por número de análisis"
									<%if zselect=4 then%> checked <%end if%>>Análisis:</b>
						</td>
						<td width="10%"><p><input type="text" name="zanalisis" size="10" value=<%=zanalisis%>></p></td>
					</tr>
					<tr>
						<td width="20%"></td>
						<td width="5%"></td>
						<td width="10%"></td>
						<td width="5%"></td>
						<td width="10%"></td>
						<td width="10%"></td>
						<td width="15%" colspan="2">
							<input id="zexportar" type="checkbox" name="zexportar" value=1<%if request("zexportar") = 1 then%> checked <%end if%>>
							<b>Exportar a Excel</b>
							<a href="#" OnClick="Verayudaexport()">
								<img border="0" src="images/exp_excel_help.gif" alt="Ayuda para utilizar la exportación a excel">
							</a>		
						</td>					
						<td width="5%"><input type="submit"  align="right" value="Buscar" name="B1"></td>
					</tr>
				</table>
			</form>
		</td>
		</tr>
	</table>
<%else%>
	<table border="0" cellpadding="0" cellspacing="0" width="100%" style="font-family: Arial; font-size: 10 pt; border-collapse:collapse" bordercolor="#111111">
		<tr>
		<td align="center" bgcolor="#FFFFFF">
			<form method="POST" action="descargas_buscar.asp" style="float: left" name="formulario1">
					<input type="hidden" name="xejecutar" value="1">
					<table width="100%" class="linea_resaB" style="font-family: Arial; font-size: 10 pt; border-collapse:collapse" bordercolor="#111111">
					<tr bordercolor=#003366>
						<td width="20%"><b>
							<input  id="select1"
									type="radio" 
									value="1" 
									name="zselect" <%if zselect=1 OR xejecutar<>1 then%> checked <%end if%>>Fecha creación lote</b>
						</td>
						<td width="5%"><b>Desde:</b></td>
						<td width="10%"><input type="text" name="per1" size="10" value="<%=(per1)%>"></td>
						<td width="5%"><b>Hasta:</b></td>
						<td width="10%"><input type="text" name="per2" size="10" value="<%=(per2)%>"></td>
						<td width="10%"><b>
							<input	id="select3"
									type="radio" 
									value="3" 
									alt="Sólo podrá filtrar por número de Tambor"
									name="zselect" <%if zselect=3 then%> checked <%end if%>>Tambor:</b>
						</td>
						<td width="10%"><p><input type="text" name="ztambor" size="10" value=<%=ztambor%>></p></td>
					</tr>
					<tr>
						<td width="15%"><b>
							<input 	id="select2"
									type="radio" 
									value="2" 
									name="zselect" 
									alt="Sólo podrá filtrar por número de lotes (Desde/Hasta)"
									<%if zselect=2 then%> checked <%end if%>
									>Nº de Lote</b>
						</td>
						<td width="5%"><b>Desde:</b></td>
						<td width="10%"><p><input type="text" name="zloted" size="10" value="<%=zloted%>"></p></td>
						<td width="5%"><b>Hasta:</b></td>
						<td width="10%"><p><input type="text" name="zloteh" size="10" value="<%=zloteh%>"></p></td>

						<td width="19%" colspan="2">
							<input id="zexportar" type="checkbox" name="zexportar" value=1<%if request("zexportar") = 1 then%> checked <%end if%>>
							<b>Exportar a Excel</b>
							<a href="#" OnClick="Verayudaexport()">
								<img border="0" src="images/exp_excel_help.gif" alt="Ayuda para utilizar la exportación a excel">
							</a>		
						</td>					
						<td width="5%"><input type="submit"  align="right" value="Buscar" name="B1"></td>
						<input type=hidden id="select4">
					</tr>
				</table>
			</form>
		</td>
		</tr>
	</table>

<%end if%>
<% end if%>
<div align="center">
<center>
<%

if xejecutar="1" AND zexportar<>"1" then
	set orecord = server.createobject("ADODB.recordset")
	strsql = "" 
	strsql = strsql & " select NOMCTA, CUENTA, CUITVEND,"
	strsql = strsql & " NOMGRANO as Producto,"
	strsql = strsql & " COMCUENTA as CExportador, COMNOMBRE as Exportador, CUITCOMP, "   'Datos de ACA
	strsql = strsql & " COMPROB as NCOMPROBANTE, NOMCOMPROB as Comprobante, "
	strsql = strsql & " PATCHASIS as PATCHASIS, PATACOPL as PATACOPL, "
	strsql = strsql & " to_char(nvl(ORIBRUTO,0)-nvl(ORITARA,0)) as KGS_ORIGEN, "
	strsql = strsql & " CARPORTE as CARPORTE, REMITO, LOTENUME, "
	strsql = strsql & " to_char(FECING, 'DD/MM/YYYY') as FECING, "
	strsql = strsql & " to_char(FECPEDIDO, 'DD/MM/YYYY') as FECPEDIDO, "
	strsql = strsql & " GRADO as GRADO, "
	strsql = strsql & " Decode(GRADO,0,'',1,'APROBADO',2,'RECHAZADO') as NITROF, NITROFURANO, "
	strsql = strsql & " CODPROCEDE, NOMPROCEDE as Procedencia, NUMVAGON, ROMANEO, "
	strsql = strsql & " to_char(nvl(KGSBRUTOS,0)) as KGSBRUTOS, "
	strsql = strsql & " to_char(nvl(KGSNETOS,0)) as KGSNETOS, "
	strsql = strsql & " OBSCALIDAD as OBSCALIDAD, "
	strsql = strsql & " STATUS as STATUS, "
'	strsql = strsql & " CASE NITROFURANO WHEN NULL THEN 'SIN RESULTADO' ELSE 'CON RESULTADO' END as NITRORESU, "
	strsql = strsql & " NVL2(nitrofurano,to_char(DECODE( SIGN(151 - TO_NUMBER(NITROFURANO)),1,0,(NITROFURANO)/1000),'0.000'),'SIN RESULTADO') as NITRORESU, "
'	strsql = strsql & "NVL2(NITROFURANO,DECODE( SIGN(150 - TO_NUMBER(NITROFURANO)),1,0,NITROFURANO),'SIN RESULTADO') as Resu1, "
'	strsql = strsql & " Decode(NITROFURANO,NULL,'CON RESULTADO',0,NITROFURANO) as NITRORESU, "
	strsql = strsql & " Decode(STATUS,0,'PENDIENTE DE DESCARGA',80,'SIN CALIDAD',200,'CON CALIDAD') as STATUSNOM, "
	strsql = strsql & " NUMCORELA, LOTENRO, "
	strsql = strsql & " to_char(UVALUEEMBAR,'999,999,999') as UVALUEEMBAR, "
	strsql = strsql & " Decode(OBSCALIDAD,1,'CONFORME',2,'RECHAZADO',3,'FUERA DE CONDICION',9,'BAJA') as TAMBORESTADO, "
	strsql = strsql & " to_char(nvl(KGSVOLATIL,0)) as KGSVOLATIL, "
	strsql = strsql & " NUMCORREL as NUMCORREL, NUMANALISIS, COLOR, TIPOANA, "
	strsql = strsql & " nvl(PORHUME,0) as PORHUME "	
	strsql = strsql & " from VMPESAJEMIEL "
	strsql = strsql & " WHERE (TIPOANA=1 OR TIPOANA IS NULL)"
	
	if zselect=1 then ' se compara contra fecha de creación de lote, condición(status) y cuenta

		if trim(zstatus)<>"S" then ' CON RESULTADO O SIN FILTRO lo compara con la fecha de pedido
			strsql = strsql & " AND to_date(to_char(FECPEDIDO,'dd/mm/yyyy'),'dd/mm/yyyy') >= to_date('" & per1 & "','dd/mm/yyyy') "
			strsql = strsql & " AND to_date(to_char(FECPEDIDO,'dd/mm/yyyy'),'dd/mm/yyyy') <= to_date('" & per2 & "','dd/mm/yyyy') "

		else ' SIN RESULTADO lo compara con la fecha de ingreso
			strsql = strsql & " AND to_date(to_char(FECING,'dd/mm/yyyy'),'dd/mm/yyyy') >= to_date('" & per1 & "','dd/mm/yyyy') "
			strsql = strsql & " AND to_date(to_char(FECING,'dd/mm/yyyy'),'dd/mm/yyyy') <= to_date('" & per2 & "','dd/mm/yyyy') "
		end if

		if trim(zstatus)<>"" then
			strsql = strsql & " AND (trim(NVL2(NITROFURANO,'C','S'))) = '" &(trim(zstatus))& "'"   ' La segunda opción es si es NULO
		end if

		if trim(zcuenta)<>"" then
			strsql = strsql & "AND ((upper(trim(CUENTA)))  LIKE '" &(ucase(trim(zcuenta)))& "%'"
			strsql = strsql & "OR  (upper(trim(CUITVEND))) LIKE '" &(ucase(trim(zcuenta)))& "%'"
			strsql = strsql & "OR  (upper(trim(NOMCTA)))   LIKE '" &(ucase(TRIM(zcuenta)))& "%')" 
		end if

	end if

	if zselect=2 then ' compara contra Lote DESDE HASTA

		if trim(zloted)<>"" then
			strsql = strsql & " AND ((LOTENRO)) >= " &(zloted)& ""
		end if
	
		if trim(zloteh)<>"" then
			strsql = strsql & " AND ((LOTENRO)) <= " &(zloteh)& ""
		end if

	end if	
	

	if zselect=3 then ' compara contra Tambor
	
		if trim(ztambor)<>"" then
			strsql = strsql & " AND ((NUMCORELA)) = " &(ztambor)& ""
		end if
	
	end if

	if zselect=4 then ' compara contra Análisis
	
		if trim(zanalisis)<>"" then
			strsql = strsql & " AND ((NUMANALISIS)) = " &(zanalisis)& ""
		end if

	end if
				
	if session("filtrocuentas") <> "" then
		strsql = strsql & " AND (CUENTA IN " & session("filtrocuentas") & ") "
	end if
	strsql = strsql & " ORDER BY NUMCORELA, FECPEDIDO "
	
	
	orecord.open strsql, oconect
	
'response.write strsql
%>
	
	<%if orecord.eof then%>
	<div align="center">
	<center>
	<table cellpadding="0" width="100%" cellspacing="0" border="0" style="font-family: Arial; font-size: 8 pt; border-collapse:collapse" bordercolor="#111111">
		<tr>
		</tr>
		<tr>
			<td align="center" bgcolor="#FFFFFF">
				<p><font face="Verdana" size="2" color="#000066"><b>
				<span lang="es">&nbsp;******&nbsp;</span>No se encontraron datos que coincidan con su búsqueda</span>
				<span lang="es">******</span>
			</td>
		</tr>
	</table>
	<% end if
	
	if not orecord.eof then %>
	
	<table border="0" cellpadding="0" cellspacing="2" width="100%" style="font-family: Arial; font-size: 8 pt; border-collapse:collapse" bordercolor="#111111">
		<tr>
			<td  align="center" class="encab_tabla">Vendedor</td>
			<td  align="center" class="encab_tabla">Fecha</td>
			<%if session("OcultaCondicion")="N" then %>
				<td  align="center" class="encab_tabla">Condición</td>
			<%end if%>
			<td  align="center" class="encab_tabla">Tambor</td>
			<td  align="center" class="encab_tabla">Nº Lote</td>
			<%if session("supervisor") = "Y" OR session("interno") = "Y" OR session("veMiel") = "Y" then%>
				<td  align="center" class="encab_tabla">Color</td>
				<td  align="center" class="encab_tabla">Humedad</td>
			<%end if%>
			<td  align="center" class="encab_tabla">Nitrof.</td>
			<td  align="center" class="encab_tabla">Estado Tambor</td>
			<%if session("supervisor") = "Y" OR session("interno") = "Y" OR session("veMiel") = "Y" then%>
				<td  align="center" class="encab_tabla">Embarque</td>
			<%end if%>
		</tr>
	<%nTotMovimientos = 0
		do while not orecord.eof
	%>
	
		<tr onclick="mClk(this);" onmouseout="mOut(this,'#ffffff');" onmouseover="mOvr(this,'#F2F2F2');">
		    <td width="27%" valign="top" class="td_linea"><%=mid(orecord("NOMCTA"),1,30)%></td>
		    <td width="10%" valign="top" class="td_linea"><%=mid(orecord("FECPEDIDO"),1,15)%></td>
		    <%if session("OcultaCondicion")="N" then %>
		    	<td width="13%" valign="top" class="td_linea"><%=orecord("NITRORESU")%></td>
		    <%end if%>
		    <td width="8%" valign="top" class="td_linea">
		    	<a HREF="descargas_form.asp?xnumcorrel=<%=orecord("NUMCORREL")%>&xtipoana=<%=orecord("TIPOANA")%>"><%=orecord("NUMCORELA")%></a>
			</td>
		    <td width="8%" valign="top" align="right" class="td_linea"><%=orecord("LOTENRO")%></td>
			<%if session("supervisor") = "Y" OR session("interno") = "Y" OR session("veMiel") = "Y" then%>
				<td width="5%" valign="top" align="right" class="td_linea"><%=orecord("COLOR")%></td>
				<td width="5%" valign="top" align="right" class="td_linea"><%=FORMATNUMBER(orecord("PORHUME"),2)%></td>
			<%end if%>
			<td width="13%" valign="top" class="td_linea"><%=orecord("NITROF")%></td>
			<td width="12%" valign="top" class="td_linea"><%=orecord("TAMBORESTADO")%></td>
			<%if session("supervisor") = "Y" OR session("interno") = "Y" OR session("veMiel") = "Y" then%>
				<td width="10%" valign="top" class="td_linea"><%=orecord("UVALUEEMBAR")%></td>
			<%end if%>

			<!--td width="10%" valign="top" class="td_linea"><%'=orecord("nitrofurano")%></td-->

		</tr>
	  <%
		'*** Acumulados
		nTotMovimientos = nTotMovimientos + 1
		orecord.MoveNext
	loop
	%>

		<tr>
		
			<td valign="TOP" <%if session("supervisor") = "Y" OR session("interno") = "Y" OR session("veMiel") = "Y" then%>
				colspan="10" <%else%> colspan="9" <%end if%> class="totales">Total de Registros:  <%=nTotMovimientos%></td>
		</tr>
	<%orecord.close
	set orecord = nothing
	oconect.close
	set oconect = nothing%>
	  
	</table>
	<%end if
end if%>

<% ' EXPORTAR A EXCEL
if xejecutar="1" AND zexportar="1" then
	strsql = ""
	cDirecc = "exportar_excel.asp?xper1=" & per1 & "&xper2=" & per2 & "&xcuenta=" & zcuenta & "&xtambor=" & ztambor & "&xanalisis=" & zanalisis & "&xstatus=" & zstatus & "&xloted=" & zloted & "&xloteh=" & zloteh & "&xselect=" & zselect                     
	response.redirect (cDirecc)
end if	

%>


<div align="center">
<center>
<table width="98%" cellspacing="0" cellpadding="0" style="border-collapse: collapse" bordercolor="#111111">
	<tr>
		<td align="center" colspan="2">&nbsp;</td>
	</tr>
	<tr>
		<td align="center">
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
		if formulario1.select1.checked then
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
		end if
		
		if formulario1.select2.checked then
			if trim(formulario1.zloted.value)="" AND trim(formulario1.zloteh.value)="" then
				msgbox "Debe ingresar número de lote a consultar",	48, "Atención"
				Formulario1_OnSubmit = false
			else
				'if trim(formulario1.zloted.value)<>"" AND len(trim(formulario1.zloted.value))<3 then
				'	msgbox "Debe ingresar como mínimo tres caracteres en el lote",	48, "Atención"
				'	Formulario1_OnSubmit = false
				'else
				'	if trim(formulario1.zloteh.value)<>"" AND len(trim(formulario1.zloteh.value))<3 then
				'		msgbox "Debe ingresar como mínimo tres caracteres en el lote",	48, "Atención"
				'		Formulario1_OnSubmit = false
				'	end if				
				'end if
			end if
		end if
		
		if formulario1.select3.checked then
			if trim(formulario1.ztambor.value)="" then
				msgbox "Debe ingresar número de tambor a consultar",	48, "Atención"
				Formulario1_OnSubmit = false
			end if
		end if

		if formulario1.select4.checked then
			if trim(formulario1.zanalisis.value)="" then
				msgbox "Debe ingresar número de análisis a consultar",	48, "Atención"
				Formulario1_OnSubmit = false
			end if
		end if
		
	End Function
</script>

<script language="VbScript">
Function Verayudaexport()
	window.open "ayuda/Conf_sitiosdeconf.asp", "Ayuda", "dependent=yes,scrollbars=yes,status=yes,width=600,height=400"
end function
  </script>
</html>