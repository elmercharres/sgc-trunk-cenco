#include 'GeneralSha\Libs\Comun.H'
#include 'GeneralBiz\Libs\BizEnt.H'
             
**************************************************************************************
define class BizGFGPr as CBizDetalleEnt
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = 'GFGPr'
	DataServer = 'FAC'
	PrefijoSp  = 'FACGFGPr_'
             
	*===================================================================
	Function CrearCursorPartes()
	*===================================================================
		Create Cursor Partes(idb I, IdMov I, TS C(24))

		With This.Res.GetRs(This.NomTabla)
			If .RecordCount() > 0
				.Movefirst
				DO while Not .Eof
					Select Partes
					Append Blank
					Replace idb 	with .fields("idbpr").value
					Replace idmov 	with .Fields("Idmovpr").value
					Replace Ts	 	with .Fields("TS").value
					.MoveNext
				EndDo
			EndIf
		EndWith
	EndFunc
		
	*===================================================================
	Function GenerarXMLPartes(lcNombreCursor)
	*===================================================================
		Local lcXmlPartes

		If Not Used("Partes")
			This.CrearCursorPartes()
		EndIf
		With This.Global.GetResource()
			.AddCursor("Partes", lcNombreCursor)
			.ReqFormats = "TS.ATT"
			lcXmlPartes	= .Save(lcNombreCursor)
		EndWith
		Return Iif(This.IsOk, lcXmlPartes, null)
	EndFunc
		
EndDefine
