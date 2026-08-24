<%
Select Case Request.ServerVariables("HTTP_host")

	CASE "10.2.1.80" 
 			xURL=("http://10.2.1.80")
 			xIMG="102180.jpg"
	CASE "10.5.1.55" 
 			xURL=("http://10.5.1.55")
 			xIMG="105155.jpg"
	CASE "10.7.0.80" 
 			xURL=("http://10.7.0.80")
 			xIMG="107080.jpg"
	CASE "10.41.0.80" 
 			xURL =("http://10.41.0.80")
 			xIMG="1041080.jpg"
	CASE "basweb.acacoop.com.ar" 
 			xURL =("http://basweb.acacoop.com.ar")
 			xIMG="basweb.jpg"
 	CASE "rosweb.acacoop.com.ar" 
 			xURL =("http://rosweb.acacoop.com.ar")
 			xIMG="rosweb.jpg"
 	CASE "slweb.acacoop.com.ar" 
 			xURL =("http://slweb.acacoop.com.ar")
 			xIMG="slweb.jpg"
	CASE "necoweb.acacoop.com.ar" 
 			xURL =("http://necoweb.acacoop.com.ar")
 			xIMG="necoweb.jpg"
	CASE "www.acabase.com.ar" 
 			xURL =("http://www.acabase.com.ar")
 			xIMG="acabase.jpg"
 	end SELECT
 		'response.redirect ("http://200.32.93.210/soportebit")



%>
<html>

<head>
<meta http-equiv="Content-Language" content="es">
<meta name="GENERATOR" content="Microsoft FrontPage 6.0">
<meta name="ProgId" content="FrontPage.Editor.Document">
<meta http-equiv="Content-Type" content="text/html; charset=windows-1252">
<title>Ayuda ACAbase</title>
</head>

<body leftmargin="0">

<table border="1" cellpadding="0" cellspacing="0" style="border-collapse: collapse; border-width: 0" bordercolor="#111111" width="100%" id="AutoNumber1">
  <tr>
    <td width="100%" style="border-bottom:medium none #FFCC66; border-left-style: none; border-left-width: medium; border-right-style: none; border-right-width: medium; border-top-style: none; border-top-width: medium; ">
    <p style="margin-left: 10">
    <img border="0" src="help.jpg" width="11" height="13"> <b>
    <font face="Verdana" size="2">Ayuda ACAbase</font></b></td>
  </tr>
  <tr>
    <td width="100%" style="border-left-style: none; border-left-width: medium; border-right-style: none; border-right-width: medium; border-top-color:#FFCC66; border-bottom-color:#FFCC66" bgcolor="#FFFAF0">
    <p style="margin-left: 10; margin-right: 10">
    <b><font size="2" face="Arial"><br>
    </font><font color="#0033CC" face="Verdana" size="2">Como configurar el 
    navegador para utilizar la exportación a Excel  </font></b></p>
    <ol>
      <li>
    <p style="margin-left: 10; margin-right: 10"><font face="Verdana" size="2">
    En el Internet Explorer ir al menú Herramientas y elegir Opciones de 
    Internet </font></li>
      <li>
    <p style="margin-left: 10; margin-right: 10"><font face="Verdana" size="2">
    En el cuadro de diálogo de Opciones de Internet hacer clic en la solapa 
    Seguridad </font></li>
      <li>
    <p style="margin-left: 10; margin-right: 10"><font face="Verdana" size="2">
    Hacer clic sobre el icono Sitios de Confianza <br>
    Hacer Clic sobre el Botón Sitios… <br>
    <br>
    <img border="0" src="../images/Conf_s1.jpg" width="382" height="323"><br>
    <br>
    En el cuadro de dialogo ingresar las siguientes direcciones: <b>
	<a href="http://10.*.*.*">http://10.*.*.*</a> y
	<a href="http://*.acacoop.com.ar">http://*.acacoop.com.ar</a> <%=xURL%></b>, 
    sacar el tilde de la opción Requerir Comprobación del Servidor (https: ) 
    para todos los sitios de esta zona. <br>
&nbsp;</font></li>
      <li>
    <p style="margin-left: 10; margin-right: 10"><font face="Verdana" size="2">
    Luego hacer clic en Aceptar Vuelve al cuadro de dialogo:<br>
    <br>
&nbsp;<img border="0" src="../images/image004.jpg" width="373" height="382"><br>
    <br>
&nbsp;</font></li>
      <li>
    <p style="margin-left: 10; margin-right: 10"><font face="Verdana" size="2">
    Verificar que este seleccionado el icono Sitios de confianza y hacer clic en 
    el botón Nivel Personalizado… <br>
    En el Cuadro de Diálogo que se presenta buscar la opción Controles y 
    complementos de ActiveX. </font>
    <p style="margin-left: 10; margin-right: 10">
    <img border="0" src="../images/image006.jpg"><font face="Verdana" size="2"><br>
    Allí activar las siguiente opciones: </font>
      <ul>
        <li>
    <p style="margin-left: 10; margin-right: 10"><font face="Verdana" size="2">
    Descargar los controles no firmados para ActiveX </font></li>
        <li>
    <p style="margin-left: 10; margin-right: 10"><font face="Verdana" size="2">
    Inicializar y activar la secuencia de comandos de los controles de ActiveX 
    no marcados como seguros </font></li>
      </ul>
      </li>
      <li>
    <p style="margin-left: 10; margin-right: 10"><font face="Verdana" size="2">
    Hacer clic en Aceptar y cerrar todos los cuadros.</font><font face="Verdana">
    <br>
    <br>
&nbsp;</font></li>
    </ol>
    </td>
  </tr>
  <tr>
    <td width="100%" style="border-top:medium none #FFCC66; border-left-style: none; border-left-width: medium; border-right-style: none; border-right-width: medium; border-bottom-style: none; border-bottom-width: medium">
    <p align="right" style="margin-right: 10"><font face="Verdana"><font size="1">
    <a HREF="#" onClick="window.close(self)" style="text-decoration: none">Cerrar</a></font><a HREF="#" onClick="window.close(self)" style="text-decoration: none">
    <img border="0" src="../images/eliminar.gif" width="11" height="11"></a></font></td>
  </tr>
</table>

</body>

</html>