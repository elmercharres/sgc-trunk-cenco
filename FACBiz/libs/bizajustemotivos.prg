#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"
             
**************************************************************************************
define class BizAjusteMotivos as  CBizDetalleEnt
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = 'AjusteMotivos'
	DataServer = 'FAC'
	PrefijoSp  = 'FACAjusteMotivos_'

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANMotivoCom_"	

	Protected MANModificado 
	MANModificado = "E"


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
	
EndDefine
             