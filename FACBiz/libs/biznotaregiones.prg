#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"

**************************************************************************************
define class BizNotaRegiones as CBizDetalleEnt
**************************************************************************************
	DataServer = "FAC"
	PrefijoSp  = "FACNotaRegiones_"
	NomEntidad = "NotaRegiones"

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANRegiones_"	

	Protected MANModificado 
	MANModificado = "N"
	
	*===================================================================
	Function InsertarTmpSubEnt(lnIdTipoComp, lnIdb, lnIdMov)
	*===================================================================
	* Override
		Local loRs as Adodb.Recordset
		If This.IsOK
			loRs = This.Res.GetRs(This.NomTabla)
			If loRs.RecordCount > 0
				loRs.UpdateBatch
				With This.Global.GetCmd( This.DataServerMan, This.PrefijoSPMan)
			    	If Not .ExecuteWithRs( "InsertarXML", loRs, This.IdTemp, lnIdTipoComp, lnIdb, lnIdMov, This.MANModificado)
			    		This.Err.SetFrom( .Err, .Err.Value)
			   		EndIf
				EndWith
			EndIf
		Endif

		loRs = Null
		
		Return Iif(This.IsOk, '', NULL)
	EndFunc
	

	**********************************************************************************
	Function AsignarClave(lnIdTipoComp, lnIdb, lnIdInterno)
	**********************************************************************************
		Local loRsDet, loSubEnt
		If This.IsOk and This.Res.IsTable(This.NomTabla)
			loRsDet = This.Res.GetRs(This.NomTabla)
			If loRsDet.RecordCount > 0
				loRsDet.MoveFirst
				Do while not loRsDet.EOF
					loRsDet.Fields("IdTipoComp").Value  = lnIdTipoComp 
					loRsDet.Fields("Idb").Value 		= lnIdb 
					loRsDet.Fields("IdNota").Value 		= lnIdInterno 
					loRsDet.MoveNext
				EndDo
			EndIf 
		EndIf
			
		loRsDet = Null
		
		*----------------------------------------------------------------------------------
		*-- Asigna Id recursivamente                                                       
		*----------------------------------------------------------------------------------
		*-- completa clave hdr a los detalles que se agregen                               
		If This.IsOk And This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				loSubEnt.AsignarClave(lnIdTipoComp, lnIdb, lnIdInterno, lnIdRegion) 
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				EndIf
			Next
		Endif

		loSubEnt = Null
		*----------------------------------------------------------------------------------
	EndFunc

	
EndDefine
             
             