<!--#include file="controlautentica.inc"-->
<%controlautentica()%>
<%session("visualizacion") = "H"
%>
<html>

<head>
<meta http-equiv="Content-Type" content="text/html; charset=windows-1252">
<meta name="GENERATOR" content="Microsoft FrontPage 6.0">
<meta name="ProgId" content="FrontPage.Editor.Document">
<title><%If Request("xMuestra") = "CERT" Then%>Certificados de Retención<%Else%>Resúmen de Cuenta Corriente<%End If%></title>
<link rel="stylesheet" type="text/css" href="../estilo_normal.css">
<meta name="Microsoft Border" content="none">
</head>
<body topmargin="0" leftmargin="0" >

<div align="center">
  <center>
    
<table border="0" width="98%" cellspacing="1">
  <tr>
   <td class="tdhead">
	<%If Request("xMuestra") = "CERT" Then%>
	   CERTIFICADOS DE RETENCIÓN al 
	<%Else%>
	   RESUMEN DE CUENTA CORRIENTE al 
	<%End If%>
	<%=right("0" & day(date()),2) & "/" & right("0" & month(date()),2) & "/" & year(date())%>
   </td>
  </tr>
</table> 
 
<table BORDER="0" width="98%" cellspacing="1" >
<tr>
     <td class="tdfondoamar" colspan=2><%=session("gcuenta")%> - <%=session("gnombre")%></td>
  </tr>
</table>
<table BORDER="0" width="98%" cellspacing="1" >
  <!--#include file="referencias.asp"-->
</table>
<TABLE BORDER="0" width="98%" cellspacing="0" style="border-collapse: collapse" bordercolor="#111111" cellpadding="0">
        <TR>
        <td class="tdfiltro" >
         <form method="POST" action="Mov_ctacte.asp" name="Formulario1" target="_self" style="float: left">
           &nbsp;Ingrese las fechas <font size="1">(dd/mm/yyyy) </font>
           Desde
           <input type="text" name="FechaDesde" size="11" value="<%=request("fechadesde")%>">&nbsp; 
           Hasta
           <input type="text" name="FechaHasta" size="11" value="<%=request("fechahasta")%>"><input type="submit" value="Ver" name="B1">
           <input type="hidden" name="xejecutar" value="1">
           <input type="hidden" name="xMuestra" value="<%=Request("xMuestra")%>">
           <input type="hidden" name="xdesde" value="<%=request("xdesde")%>">
             <br> <span style="font-weight: 400"><font size="1">&nbsp;Para ver 
         todos los movimientos del período actual, deje los campos en blanco
         </font></span>
           </form>
       
         </td>
        </TR>
<%if request("xejecutar") = "1" then

dim oconect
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

oconect.execute "alter session set nls_date_format='dd/mm/yyyy HH24:MI:SS'"
dim FechaProceso
strSQL = "SELECT TO_DATE(DECODE(fec_proc_fin, NULL, sysdate, fec_proc_fin),'dd/mm/yyyy HH24:MI:SS') as fechaproceso FROM xdtimeproc"
orecord.open strsql , oconect
if not orecord.eof then
	FechaProceso = orecord("fechaproceso")
end if
orecord.close

If Request("xMuestra") = "CC" Then
	if trim(request("fechadesde")) <> "" then
		session.lcid = 11274
		strSQL = "SELECT TO_CHAR(SUM(DECODE(shkzg,'S',dmbtr,dmbtr*-1)),'999,999,999,990.00')  as saldofecha"
		strSQL = strSQL & " FROM xmovcta"
		strSQL = strSQL & " WHERE"
		strSQL = strSQL & " umskz = ' ' " 'condicion para que sean movimientos de cuenta corriente
		if session("VerApuntes") = "N" then
			strSQL = strSQL & " AND bstat <> 'S'"
		end if	
		if session("VerAnulados") = "N" then
			strSQL = strSQL & " AND stblg = ' '"
		end if	
		strSQL = strSQL & " AND cuenta = " & session("gcuenta")
		strSQL = strSQL & " AND sessionid = " & session.sessionid
	
		strSQL = strSQL & " AND budat < '" & year(request("fechadesde"))
		strSQL = strSQL & right("0" & month(request("fechadesde")),2)
		strSQL = strSQL & right("0" & day(request("fechadesde")),2) & "'"
	
		orecord.open strsql , session("oconect")
		session.lcid = 1033
		if not orecord.eof and trim(orecord("saldofecha")) <> "" then	
			SaldoAnterior = SaldoAnterior + ccur(orecord("saldofecha"))
		end if	
		orecord.close
	end if
End If
oconect.close
session.lcid = 11274
strSQL = "SELECT substr(budat,7,2) || '/' || substr(budat,5,2) || '/' || substr(budat,1,4) as fechaorigen,"
strSQL = strSQL & " substr(zfbdt,7,2) || '/' || substr(zfbdt,5,2) || '/' || substr(zfbdt,1,4) as fechavalor,"
strSQL = strSQL & " budat as fechaorigen3,"
strSQL = strSQL & " blart as tipo,"
strSQL = strSQL & " belnr as numinterno,"
strSQL = strSQL & " xblnr as numexterno,"
strSQL = strSQL & " sgtxt as detalle,"
strSQL = strSQL & " dmbtr as moneda,"
strSQL = strSQL & " gjahr as periodopdf,"
strSQL = strSQL & " awtyp as opreferencia,"
strSQL = strSQL & " DECODE(shkzg,'S',TO_CHAR(dmbtr,'999,999,999,990.00'),'0') as debe,"
strSQL = strSQL & " DECODE(shkzg,'H',TO_CHAR(dmbtr,'999,999,999,990.00'),'0') as haber,"
strSQL = strSQL & " vertn as contrato,"
strSQL = strSQL & " waers as moneda, TO_CHAR(DECODE(shkzg,'S', NVL(wrbtr,0), NVL(wrbtr,0) * -1),'999,999,999,990.00') as importe," 
strSQL = strSQL & " to_date(sysdate,'dd/mm/yyyy') as fechaactual,"
strSQL = strSQL & " to_date(substr(zfbdt,7,2) || '/' || substr(zfbdt,5,2) || '/' || substr(zfbdt,1,4)) as fechavalor2,"
strSQL = strSQL & " to_date(substr(cpudt,7,2) || '/' || substr(cpudt,5,2) || '/' || substr(cpudt,1,4) || ' ' ||"
strSQL = strSQL & " substr(cputm,1,2) || ':' || substr(cputm,3,2) || ':' || substr(cputm,5,2),'dd/mm/yyyy HH24:MI:SS') as fechaorigen2,"
strSQL = strSQL & " augdt as fechacompensacion, awkey,"
strSQL = strSQL & " SUBSTR(awref || aworg,1,3) as sistema,"
strSQL = strSQL & " awref || aworg as numinsumo,"
strSQL = strSQL & " substr(awref || aworg,5,15) as numinternobitliq,"
strSQL = strSQL & " substr(awref || aworg,10,10) as numinternobitcert,"
strSQL = strSQL & " bktxt"
strSQL = strSQL & " FROM xmovcta"
strSQL = strSQL & " WHERE"
strSQL = strSQL & " umskz = ' ' " 'condicion para que sean movimientos de cuenta corriente
'strSQL = strSQL & " AND GJAHR||MONAT = '200405' or GJAHR||MONAT = '200404'"

strSQL = strSQL & " AND cuenta = ltrim(to_char('" & session("gcuenta") & "','0000000000'))"
strSQL = strSQL & " AND sessionid = " & session.sessionid

if session("VerApuntes") = "N" then
	strSQL = strSQL & " AND bstat <> 'S'"
end if	
if session("VerAnulados") = "N" then
	strSQL = strSQL & " AND stblg = ' '"
end if	
If Request("xMuestra") = "CERT" Then
	strSQL = strSQL & " AND (blart IN ('XP','XF') And awtyp <> 'ZINT')" 
End If	
if trim(request("fechadesde")) <> "" then
	strSQL = strSQL & " AND budat > = '" & year(request("fechadesde"))
	strSQL = strSQL & right("0" & month(request("fechadesde")),2)
	strSQL = strSQL & right("0" & day(request("fechadesde")),2) & "'"
end if
if trim(request("fechahasta")) <> "" then
	strSQL = strSQL & " AND budat < = '" & year(request("fechahasta"))
	strSQL = strSQL & right("0" & month(request("fechahasta")),2)
	strSQL = strSQL & right("0" & day(request("fechahasta")),2) & "'"
end if

strSQL = strSQL & " ORDER BY budat, blart, xblnr, case when budat > '20040714' then length(trim(sgtxt)) end desc" 
orecord.open strSQL , session("oconect")%>

<TABLE BORDER="0" width="98%" cellspacing="1">
<%if orecord.eof then%>
        <TR>
        <td align="center" colspan="14">
		<b>*** No se registran movimientos *** </b>
		</td>
        </TR>

<%else%>

	<%If Request("xMuestra") = "CC" Then%>
        <TR>
        <td colspan="10" align="right" class="tdborder">        
		 
         <a href="Mov_Ctacte_Historicos.asp">
         SALDO ANTERIOR:
         </a>
         </td>
        <td align="right" class="tdtotales"><%=formatnumber(saldoanterior,2)%></td>
         <td align="center" colspan="3" class="tdborder">&nbsp;</td>

        </TR>
	<%End If%>
        <TR>
<!--LO QUE VA EN ESTE TD SE ESCRIBE EN EL SCRIPT MAS ABAJO-->
        <td align="left" colspan="4" id="TotalReg">
        </td>
        <td align="center" colspan="4" class="tdtotales">Comprobante</td>
        <td colspan="6"></td>
        </TR>

        <TR>
        <td colspan="2" align="center" class="tdtotales">Fecha</td>
        <td align="center" class="tdtotales">Fecha Valor</td>
        <td align="center" class="tdtotales">Registro</td>
        <td align="center" class="tdtotales">Tipo</td>
        <td align="center" class="tdtotales">Número</td>
        <td align="center" class="tdtotales">&nbsp;</td>
        <td align="center" class="tdtotales">Detalle</td>
        <td align="center" class="tdtotales">Debe</td>
        <td align="center" class="tdtotales">Haber</td>
        <td align="center" class="tdtotales">Saldo</td>
        <td align="center" class="tdtotales">Contrato</td>
        <td align="center" class="tdtotales" colspan="2">Imp.Origen</td>
        </TR>
<%session.lcid = 1033
dim xCompPDF
dim xCompPDF2
dim Saldo
dim TotDebe
dim TotHaber
Saldo = SaldoAnterior 
TotDebe=0
TotHaber=0
dim NumExterno
dim FechaOrigen
dim FechaOrigen2
dim FechaOrigen3
dim FechaValor
dim FechaValor2
dim fechaactual
dim NumInterno
dim NumInsumo
dim Sistema
dim Tipo
dim Detalle
dim Debe
dim Haber
dim moneda
dim Importe
dim awkey
dim NumInternoBitLiq
dim NumInternoBitCert
dim fechacompensacion
dim diferencia
dim PeriodoPDF
dim TotalTotalFilas
dim opReferencia
dim bktxt
diferencia = 0
TotalTotalFilas=0
NumExterno=""
do while not orecord.eof
	FechaOrigen = orecord("fechaorigen")
	FechaOrigen2 = orecord("FechaOrigen2")  
	FechaOrigen3 = orecord("FechaOrigen3")  
	FechaValor = orecord("FechaValor") 
	FechaValor2 = orecord("FechaValor2") 
	fechaactual = orecord("fechaactual") 
	NumInterno = orecord("NumInterno") 
	NumExterno = orecord("NumExterno") 
	NumInsumo = orecord("numinsumo")
	sistema = orecord("sistema")
	Tipo = orecord("Tipo") 
	Detalle = orecord("Detalle") 
	PeriodoPDF = oRecord("periodopdf")
	bktxt = oRecord("bktxt")
	if trim(orecord("contrato")) = "" then
		contrato = "0"
	else
		Contrato = orecord("Contrato") 
	end if	
	Moneda = orecord("moneda") 
	fechacompensacion = orecord("fechacompensacion")
	awkey = orecord("awkey")
	NumInternoBitLiq = oRecord("NumInternoBitLiq")
	NumInternoBitCert = oRecord("NumInternoBitCert")
	opReferencia = orecord("opreferencia")
	Debe=0
	Haber=0
	Importe=0
	TotalTotalFilas=TotalTotalFilas+1
	'SE SACA LA AGRUPACION PARA LOS CERTIFICADOS HASTA VER COMO SE IDENTIFICAN
	Dim Desagrupados
	If Request("xMuestra") = "CC" Then
		Desagrupados = session("VerDesagrupados")
	Else
		Desagrupados = "S"
	End If
'	if session("VerDesagrupados") = "N" AND NOT (trim(right("0000" & session("TIPPROVEE"),4)) = "0051" AND tipo = "CI") then
	if Desagrupados = "N" AND NOT (trim(right("0000" & session("TIPPROVEE"),4)) = "0051" AND tipo = "CI") then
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
			TotHaber = TotHaber + ABS(diferencia)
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
	end if%>
        <TR <%if (cdate(fechaorigen2) >= cdate(fechaproceso)) AND request("xdesde") = "GER" then%> style="background-color:#E5E5E5" <%end if%>>
        <TD valign=top>
		<%if clng(fechacompensacion) = 0 then%>
		   <img border="0" src="../../../images/m_abiertos.gif">
		<%else%>
		   <img border="0" src="../../../images/m_compensados.gif">
		<%end if%>
	    </TD>
        <TD valign=top><%=fechaorigen%></TD>
        <TD valign=top><%=fechavalor%>
	    <%if cdate(fechaactual) > cdate(fechavalor2) then%>
		    <img border="0" src="../../../images/red.gif">
	    <%end if%>
	    <%if cdate(fechaactual) = cdate(fechavalor2) then%>
		    <img border="0" src="../../../images/yellow.jpg">
	    <%end if%>
	    <%if cdate(fechaactual) < cdate(fechavalor2) then%>
		    <img border="0" src="../../../images/green.gif">
	    <%end if%>
        </TD>
        <TD valign=top><%=numinterno%></TD>
        <TD valign=top>
        <a Onclick="javascript:window.open('referencias_comprob.asp#<%=tipo%>', 'Comprobantes', 'dependent=yes,scrollbars=yes,status=yes,width=350,height=120,resizable=1');" style="cursor:hand">
        <font color="#0000FF"><%=tipo%></font></a>
        </TD>
        <TD valign=top>
        <%if (awkey = "AC" or awkey = "CO" OR sistema = "INY" OR sistema = "MDE" OR sistema = "CAR" OR sistema = "LAB" OR sistema = "PUE" Or sistema = "ALB") AND trim(numexterno) <> "" then
	        if isnumeric(numexterno) then
    	    	xnumexterno = numexterno
        	else
        		If Trim(numexterno) <> "" AND Len(numexterno) > 5 Then
        			xnumexterno = MID(numexterno,1,4) & MID(numexterno,6,len(numexterno) - 5)
        		Else
        			xnumexterno = ""
        		End If
	        end if
	        if awkey = "AC" then%>
	        	<%if session("vacopio")="Y" then%> 
		 	       <%if tipo = "CA" then 'es un certificado%>
				        <a target="_blank" href="../Comprobantes/Acopio/certificado_detalle.asp?xcominterno=<%=NumInternoBitCert%>&xTipo=<%=tipo%>&xNumero=<%=numexterno%>">
					<%else 'es una liquidacion%>
				        <a target="_blank" href="../Comprobantes/Acopio/Liquidaciones_detalle.asp?xordenliquid=<%=NumInternoBitLiq%>&xTipo=<%=tipo%>&xNumero=<%=numexterno%>">
					<%end if%>
				<%end if%>	
		    <%end if%>    
	       <%if awkey="CO" then%>
			 	<%if session("vcorretaje")="Y" then%> 
 		        	<a target="_blank" href="../Comprobantes/Corretaje/liquidaciones_detalle.asp?xordenliquid=<%=NumInternoBitLiq%>&xTipo=<%=tipo%>&xNumero=<%=numexterno%>">
				<%end if%>		        	
	    	<%end if%>
 	       <%if sistema = "INY" OR sistema = "MDE" OR sistema = "CAR" OR sistema = "LAB" OR sistema = "PUE" Or sistema = "ALB" then%>
          	    <a target="_blank" href="../Comprobantes/Insumos/detalle_movfact.asp?xnrointerno=<%=numinsumo%>&xTipo=<%=tipo%>&xNumero=<%=numexterno%>">
		   <%end if%>
	    <%end if%>    
        <%=numexterno%>
        <%if (awkey = "AC" OR awkey = "CO" OR sistema = "INY" OR sistema = "MDE" OR sistema = "CAR" OR sistema = "LAB" OR sistema = "PUE" Or sistema = "ALB") AND trim(numexterno) <> "" then%>
	        </a>
	    <%end if%>    
        </TD>
        <TD valign=top>
		<%xCompPDF = ""
		xCompPDF2 = ""
'		 If ((fechaorigen3 >= "20050801" AND fechaorigen3 < "20051101") OR fechaorigen3 >= "20051108" ) AND (Tipo = "AC" Or Tipo = "AD" Or Tipo = "AG" Or Tipo = "GD" Or Tipo = "DR" Or Tipo = "ZP" Or Tipo = "KZ" Or Tipo = "CS" Or Tipo = "DZ" Or Tipo = "CE" Or Tipo = "TR") Then

		 If fechaorigen3 >= "20050801" AND (Tipo = "AC" Or Tipo = "AG" Or Tipo = "GD" Or Tipo = "DR" Or Tipo = "ZP" Or Tipo = "KZ" Or Tipo = "CS" Or Tipo = "DZ" Or Tipo = "CE" Or Tipo = "TR" Or (Tipo = "AD" And opReferencia <> "ZINT")) Then%>
			<%xCompPDF = numinterno & "ACA" & PeriodoPDF%>
			<%If Tipo = "AD" And fechaorigen3 >= "20050819" Then
				If Trim(bktxt) <> "" Then
					If Mid(Trim(bktxt),1,2) = "33" Then
						xCompPDF2=bktxt
					End If	
				End If
			End If
			If Tipo = "TR" Then
				xCompPDF = ""
				If Trim(bktxt) <> "" Then
					If Mid(Trim(bktxt),1,2) = "15" Or Mid(Trim(bktxt),1,2) = "20" Then
						xCompPDF=bktxt
					End If	
				End If
			End If
			If Tipo = "ZP" Then
				xCompPDF2 = xCompPDF & "R"
			End If
			If Tipo = "KZ" Then
				xCompPDF2 = xCompPDF & "R"
			End If
			%>
			<%If xCompPDF <> "" Then%>
			<a target="_blank" href="DireccionaComprobante.asp?xCompPDF=<%=xCompPDF%>&xCompPDF2=<%=xCompPDF2%>">
				<img border="0" src="../../../images/MostrarComprobante.gif">
			</a>
			<%End If%>
		<%End If%>
        </TD>
        <TD valign=top>
        <%=detalle%>
		</TD>
		<%'if session("VerDesagrupados") = "N" AND NOT (trim(right("0000" & session("TIPPROVEE"),4)) = "0051" AND tipo = "CI") then
		if Desagrupados = "N" AND NOT (trim(right("0000" & session("TIPPROVEE"),4)) = "0051" AND tipo = "CI") then%>
	        <TD align="right" valign=top>
    	    <%if diferencia > 0 then%>
        	    <%=formatnumber(diferencia,2)%>
	        <%end if%>
    	    </TD>
        	<TD align="right" valign=top>
	        <%if diferencia < 0 then%>
    	        <%=formatnumber(ABS(diferencia),2)%>
        	<%end if%>
	        </TD>
		<%else%>
	        <TD align="right" valign=top>
    	    <%if debe <> "0" then%>
        	    <%=formatnumber(debe,2)%>
	        <%end if%>
    	    </TD>
        	<TD align="right" valign=top>
	        <%if haber <> "0" then%>
    	        <%=formatnumber(haber,2)%>
        	<%end if%>
	        </TD>
		<%end if%>
        <TD align="right" valign=top><%=formatnumber(Saldo,2)%></TD>
        <TD align="right" valign=top>
        <%if awkey = "AC" then%>
        	<%if session("vacopio")="Y" And session("EsProductor") = "N" then%> 
		        <a target="_blank" href="../Comprobantes/Acopio/Negocio_detalle.asp?xcontratoacabase=<%=contrato%>">
		    <%end if%>    
        <%else%>
        	<%if session("vcorretaje")="Y" then%> 
		        <a target="_blank" href="../Comprobantes/Corretaje/Negocio_detalle.asp?xcontratoacabase=<%=contrato%>">
		    <%end if%>    
	    <%end if%>    
		<%if isnumeric(contrato) then
			if clng(contrato) <> 0 then%>
        		<%=clng(contrato)%>
			<%end if
		else%>
       		<%=contrato%>
		<%end if%>
        </a></TD>
        <TD align="right" valign=top><%=moneda%></TD>
        <TD align="right" valign=top>
        <%if importe <> "0" then%>
            <%=formatnumber(importe,2)%>
        <%end if%>
        </TD>
        </TR>
	<%loop%>
	<%If Request("xMuestra") = "CC" Then%>
        <TR>
        <TD colspan="8" class="tdbordergris">Totales</TD>
        <TD align="right" class="tdtotales"><%=formatnumber(TotDebe,2)%></TD>
        <TD align="right" class="tdtotales"><%=formatnumber(ABS(TotHaber),2)%></TD>
        <TD align="right" class="tdtotales">&nbsp;</TD>
        <TD colspan="3" class="tdbordergris">&nbsp;</TD>
        </TR>
        <tr>
        <td colspan="10" class="tdborder">       
        SALDO ACTUAL&nbsp;&nbsp;
   		</td>
        <td align="right" class="tdtotales"><%=formatnumber(saldo,2)%></td>
        <td align="center" colspan="3" class="tdborder">&nbsp;</td>
        </tr>
    <%End If%>    
<script language="VbScript">
	on error resume next
    document.all.item("TotalReg").innertext = "Cant.Total Reg.: " & <%=(TotalTotalFilas)%>
    on error goto 0
</script>
<%	'orecord.close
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
	strSQL = strSQL & " AND cuenta = ltrim(to_char('" & session("gcuenta") & "','0000000000'))"
	strSQL = strSQL & " AND sessionid = " & session.sessionid
	strSQL = strSQL & " GROUP BY waers" 
	strSQL = strSQL & " ORDER BY waers" 
'	orecord.open strSQL , session("oconect")
%>
<!--
	<tr><td colspan=13 class="tdtotales" align="right">TOTALES POR MONEDA</td></tr>
	<%'do while not orecord.eof%>
	<tr>
	<td colspan=11 ></td>
		<td class="tdborder"><%'=orecord("moneda")%></td>
		<td align="right" class="tdborder"><%'=orecord("importe")%></td>
	</tr>
	-->
	<%'orecord.movenext
	'loop%>
</table>
	</td>
	</tr>

<%
end if%>	
    </TABLE>

<%orecord.close
set orecord = nothing
end if%>
</TABLE>

  </center>
</div>


</body>
</html>

<script language="VbScript">
on error resume next
formulario1.fechadesde.focus()
on error goto 0
Function Formulario1_OnSubmit()
if trim(Formulario1.fechadesde.value) <> "" AND isdate(Formulario1.fechadesde.value) = false then
	msgbox "Por favor ingrese una fecha válida en el campo Fecha Desde",48,"ACABase"
    Formulario1.fechadesde.focus()
    Formulario1_onsubmit = False
    Exit Function
end if
if trim(Formulario1.fechahasta.value) <> "" AND isdate(Formulario1.fechahasta.value) = false then
	msgbox "Por favor ingrese una fecha válida en el campo Fecha Hasta",48,"ACABase"
    Formulario1.fechahasta.focus()
    Formulario1_onsubmit = False
    Exit Function
end if
End Function
</script>




















