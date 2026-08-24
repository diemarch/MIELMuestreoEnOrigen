Module Estructuras
    Public Structure Entidad
        Public Codigo As String
        Public Nombre As String
    End Structure

    Public Structure TamborInfo
        Public Numero As String
        Public Kilos As Integer
        Public Observ As String
    End Structure

    Public Structure LoteInfo
        Public FecPed As Date
        Public Vended As Entidad
        Public Observ As String
        Public Produc As Entidad
        Public Proced As Entidad
        Public Destin As Entidad
        Public NroLot As String
        Public Renapa As String
        Public SalExt As String
        Public LotExt As Integer    'Lote de extracción
        Public AnoExt As Integer    'Año de extracción
        Public ExisSE As Boolean    'Existe sala de extracción
        Public Propio As Boolean
        Public MEnPro As Boolean    'Muestra tomada en la propiead del apicultor
        Public Tambor As Integer
        Public DigPro As Boolean    'Indica si la señal de digitar o no un productor está activo
    End Structure
End Module
