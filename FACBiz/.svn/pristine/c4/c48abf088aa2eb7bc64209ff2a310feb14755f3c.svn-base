#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "GeneralBiz\Libs\Facturacion.H"

**************************************************************************************
Define Class BizComprotertotalcont As CBizDetalleEnt
	**************************************************************************************
	NomEntidad = "Comprotertotalcont"
	DataServer = "FAC"
	PrefijoSp  = "FACTerTotalCont_"

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANTotalCont_"

	Protected MANModificado
	MANModificado = "E"


	*===================================================================
	Function InsertarTmpSubEnt(lnIdTipoComp, lnIdb, lnIdMov)
	*===================================================================
	* Override
		Local loRs As Adodb.Recordset

		If This.IsOK
			loRs = This.Res.GetRs(This.NomTabla)
			If loRs.RecordCount > 0
				loRs.UpdateBatch
				With This.Global.GetCmd( This.DataServerMAN, This.PrefijoSpMAN)
					If Not .ExecuteWithRs( "InsertarXML", loRs, This.IdTemp, lnIdTipoComp, lnIdb, lnIdMov, This.MANModificado)
						This.Err.SetFrom( .Err, .Err.Value)
					Endif
				Endwith
			Endif
		Endif
		loRs = Null
		
		Return Iif(This.IsOK, '', Null)
	ENDFUNC
	*===================================================================
	FUNCTION ModificarReal(lcMetodo)
	
	ENDFUNC	
	*===================================================================
	

Enddefine





