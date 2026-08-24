<!--#include file="controlautentica.inc"-->
<%controlautentica()%>

<%xllama=request("xllama")%>

<html>

<head>
<meta http-equiv="Content-Type" content="text/html; charset=windows-1252">
<meta name="GENERATOR" content="Microsoft FrontPage 6.0">
<meta name="ProgId" content="FrontPage.Editor.Document">
<title>Consulta Puertos</title>
</head>

<frameset framespacing="0" border="0" frameborder="0" rows="53,*">
	<frame name="titular" scrolling="no" target="contenido" src="encab.asp" marginwidth="1" marginheight="1">
	<frameset cols="162,*">
    <!--<frame name="contenido" target="principal" src="menu.asp?xLlama=<%=xLlama%>">-->
    <%
    Dim aMnu
    Dim cPar
    If Session( "Supervisor" ) = "Y" Or (Session( "SupervisorPuerto" ) = "Y" AND session("gcuenta")="0") Then
    	cPar = "Supervisor=1"
    Else
    	cPar = "Supervisor=0"
    End If
    
    aMnu = Split( Session( "MenuConsultas"),"|")
    If UBound( aMnu ) <> 0 Then
    	cPar = cPar & "&VariosPuertos=1" 
    Else
    	cPar = cPar & "&VariosPuertos=0" 
    End If
    cPar = cPar & "&xLlama=" & xLlama
    cPar = cPar & "&gUsuario=" & session("gusuario")
    %>
    
	<frame name="contenido" target="principal" src="MenuTree/trvMenu.aspx?<%=cPar%>" marginwidth="5" scrolling="auto" style="border-right-style: outset; border-right-width: 2px">
	<frame name="principal" scrolling="auto" 
    <%If xLlama=1 or xLlama=3 Then %> src="existencia.asp" <%End If%>
    <%if xLlama=2 then%> src="rbscweb/eautentica.asp?usuario=<%=session("gusuario")%>&desde=PUERTO" <%End If%> target="_self"
      
     >
   
	</frameset>
	<noframes>
<body>

	<p>Esta página usa marcos, pero su explorador no los admite.</p>

</body>
</noframes>
</frameset>

</html>