#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "GeneralBiz\Libs\Facturacion.H"

**************************************************************************************
Define Class BizComproTerDoc As CBizDetalleEnt
	**************************************************************************************
	NomEntidad = "ComproTerDoc"
	DataServer = "FAC"
	PrefijoSp  = "FACCompTerDoc_"

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANDocAsoc_"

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
	Endfunc

	**********************************************************************************
	Function AsignarClave(lnIdTipoComp, lnIdb, lnIdInterno) 
	**********************************************************************************
		Local loRsDet, loSubEnt
SET STEP ON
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
				loSubEnt.AsignarClave(lnIdTipoComp, lnIdb, lnIdInterno) 
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				EndIf
			Next
		Endif

		loSubEnt = Null
		*----------------------------------------------------------------------------------
	ENDFUNC
	**********************************************************************************
	FUNCTION ModificarReal(lcmetodo)
		RETURN .t.
	ENDFUNC
	**********************************************************************************
	
Enddefine





