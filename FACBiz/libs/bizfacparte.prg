* Clases para manejo de una entidad:
* Damián Palumbo 13/3/2002

#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"

**************************************************************************************
define class BizFACParte as CBizDetalleEnt
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	DataServer = "FAC"
	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANFACParte_"

	Protected MANModificado 
	MANModificado = "E"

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
					Replace TS		with .Fields("TS").Value
					.MoveNext
				EndDo
			EndIf
		EndWith
		
		Return This.IsOk
	EndFunc
		
	*===================================================================
	Function GenerarXMLPartes(lcNombreCursor)
	*===================================================================
		Local lcXmlPartes

		If Used("Partes")
			USE in Partes
		EndIf

		This.CrearCursorPartes()

		With This.Global.GetResource()
			.AddCursor("Partes", lcNombreCursor)
			.ReqFormats = "TS.ATT"
			lcXmlPartes	= .Save(lcNombreCursor)
		EndWith

		If Used("Partes")
			USE in Partes
		EndIf

		Return Iif(This.IsOk, lcXmlPartes, null)
	EndFunc
		
	*===================================================================
	Function InsertarTmpSubEnt(lnIdTipoComp, lnIdb, lnIdMov)
	*===================================================================
	* Override
		Local loRs As ADODB.Recordset 

		loRs = This.Res.GetRs(This.NomTabla)
		If loRs.RecordCount > 0
			loRs.UpdateBatch
			With This.Global.GetCmd( This.DataServerMan, This.PrefijoSPMan)
		    	If Not .ExecuteWithRs( "InsertarXML", loRs, This.IdTemp, lnIdTipoComp, lnIdb, lnIdMov, This.MANModificado )
		    		This.Err.SetFrom( .Err, .Err.Value)
		   		EndIf
			EndWith
		Endif

		loRs = null

		Return Iif(This.IsOk, '', NULL)
	EndFunc
	
**************************************************************************************
EndDefine
**************************************************************************************