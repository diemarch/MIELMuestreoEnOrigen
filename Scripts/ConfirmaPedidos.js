/*
*Reimplementamos el metodo WriteSelection(), definido en ConfirmaPedidos.vbs, en javaScript
*debido a que ocurria un error al confirmar en la pagina
*/

function WriteSelection() {

    var k="";
    var table = window.ifmDatos.document.all.item("tblDatos");
    var f = window.ifmDatos.document.all.item("Form1");

    /*si existe chkSelect en el form,consulta NoConfirm, si no consulta Confirm*/
    if ((table != null) & (window.ifmDatos.document.getElementsByName("chkSelect").length != 0))
    {
            if (table.rows.length > 1)
            {
                for (var i = 0; (i < table.rows.length) ; i++) {
                    if (f.chkSelect[i].checked) {
                        if (k.length > 0) { k = k + "|"; }
                        k = k + f.chkSelect[i].id;
                    }                    
                }
            } else if (table.rows.length == 1)
            {
                if (f.chkSelect.checked)
                {
                    k = f.chkSelect.id;
                }
            }
        }
        if (k.length == 0)
        {
            alert("Debe seleccionar algún lote para confirmar");
        }else if (confirm("Esta seguro de confirmar el(los) lote(s) seleccionado(s)"))
        {
            Form1.hdnClaves.value = k;
            Form1.submit;
        }
 }
