<%
Public Function controlautentica()
     if SESSION("autent")<>"1" then
        response.redirect "../../../login.asp"
     end if
End Function
%>

