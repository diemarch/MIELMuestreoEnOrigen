<HTML>
<HEAD>
<TITLE>ADMIS RBSCWeb</TITLE>
<META HTTP-EQUIV="Content-Type" CONTENT="text/html; charset=iso-8859-1">
<base target="_parent">
<link rel="stylesheet" type="text/css" href="../estilo_normal.css">

<style>
<!--
a:active     { font-family: verdana; font-size: 8pt; color: #003399 }
a:hover      { font-family: verdana; font-size: 8pt; color: #808080 }
a:link       { font-family: verdana; font-size: 8pt; color: #808080 }
a:visited    { font-family: verdana; font-size: 8pt; color: #333333 }
-->
</style>
</HEAD>
<BODY BGCOLOR=#FFFFFF LEFTMARGIN=0 TOPMARGIN=0 MARGINWIDTH=0 MARGINHEIGHT=0>

<TABLE WIDTH="100%" BORDER=0 CELLPADDING=0 CELLSPACING=0 style="border-collapse: collapse" bordercolor="#111111" id="table1">
	<TR>
		<TD bgcolor="#203C98">
			<img border="0" src="../images/RBSCWeb-encabezado1.jpg" usemap="#FPMap0" width="800" height="33"></TD>
	</TR>
	<TR>
		<TD class="tdfondo" height="20" align="center">
			<a target="_top" href="../marco_menu.asp?src=Reportes/BrowReportes.asp" style="font-family: verdana; font-size: 8pt; color: #808080" >
			Menú principal</a> |<%If session("CargaReportes")="S" Then%> 
		    <a href="opciones_de_debug.asp"  style="font-family: verdana; font-size: 8pt; color: #808080">Opciones de Debug</a> 
			|<%End If%> 
			<a href="help/Conf_sitiosdeconf.asp"  target="Cuerpo"  style="font-family: verdana; font-size: 8pt; color: #808080">Ayuda para Exportar a Excel</a> |
	        <a target="_top" href="<%If session("usu_puertas")="900" Then%>cierra_sesion.asp<%Else%>../Logout.asp<%End If%>" style="font-family: verdana; font-size: 8pt; color: #808080" >Cerrar Sesión</a>
		</TD>
	</TR>
</TABLE>
</BODY>
</HTML>