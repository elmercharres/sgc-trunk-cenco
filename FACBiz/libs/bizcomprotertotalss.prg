#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
define class BizComproTerTotalSS as CBizDetalleEnt
**************************************************************************************
	NomEntidad = "ComproTerTotalSS"
	DataServer = "FAC"
	PrefijoSp  = "FACComproTerToSS_"

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANFACValTotalSS_"	

	Protected MANModificado
	MANModificado = "E"

	*===================================================================		
	Function LeerN(lnIdTipoComp, lnIdb, lnIdMov)
	*===================================================================		
		This.ProcLeer( "LeerN", lnIdTipoComp, lnIdb, lnIdMov)
		Return This.IsOk
	EndFunc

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
			loRs = Null
		Endif

		Return Iif(This.IsOk, '', NULL)
	EndFunc

EndDefine

