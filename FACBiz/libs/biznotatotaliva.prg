#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
define class BizNotaTotalIVA as CBizDetalleEnt
**************************************************************************************
	NomEntidad = "NotaTotalIVA"
	DataServer = "FAC"
	PrefijoSp  = "FACNotaTotalIVA_"

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANFACValTotalIVA_"	

	Protected MANModificado
	MANModificado = "N"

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

		Return This.IsOk
	EndFunc
	

	*===================================================================
	Function CotizaraBase(pnCotizacion)
	*===================================================================
		
		Local loRs as Adodb.Recordset
		Local LCCAMPOIMPBASE, LCCAMPOIMP
		
		If pnCotizacion = 0
			This.err.SetNew( 240, "La Cotización no pueder ser 0" )
		Endif
		
		If This.IsOk
			loRs 	= this.res.getRs(this.Nomtabla)
			
*!*				If loRs.RecordCount > 0
*!*					loRs.MoveFirst
*!*					DO while not loRs.EOF
*!*						loRs.Fields("ImporteBase").value = Round( loRs.Fields("Importe").value * pnCotizacion, REDONDEO_TOTAL )
*!*						loRs.Movenext
*!*					EndDo
*!*				EndIf

			If loRs.RecordCount > 0
				loRs.MoveFirst
				DO while not loRs.EOF
					For Each loCampo in loRs.Fields
						If Lower(right(Alltrim(locampo.Name),4)) == 'base'
							lcCampoImpBase 							= Alltrim(locampo.name)
							lcCampoImp 								= Left(lcCampoImpBase, Len(lcCampoImpBase) - 4)
							loRs.Fields(lcCampoImpBase).value 	= Round( loRs.Fields(lcCampoImp).value * pnCotizacion, REDONDEO_TOTAL )
						EndIf
					Next
					loRs.MoveNext 
				EndDo
			Endif

			* destruye los recordsets
			loRs	= Null
		EndIf

		Return This.IsOk
	EndFunc
	
	*===================================================================
	Function Redondear()
	*===================================================================
		Local loRs as Adodb.Recordset

		If This.IsOk
			loRs = this.res.getRs(this.Nomtabla)

			If loRs.RecordCount > 0
				loRs.MoveFirst
				DO while not loRs.EOF
					loRs.Fields("ImporteBase").value 	= Round(loRs.Fields("ImporteBase").value, REDONDEO_TOTAL )
					loRs.Fields("Importe").value 		= Round(loRs.Fields("Importe").value, REDONDEO_TOTAL )
					loRs.MoveNext
				EndDo
			EndIf
		EndIf

		* destruye los recordsets
		loRs = Null

		Return This.IsOk
				
	EndFunc


	*===================================================================
	Function CalcularTotal()
	*===================================================================
		Return .T.
	EndFunc

	*===================================================================	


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
				loSubEnt.AsignarClave(lnIdTipoComp, lnIdb, lnIdInterno) 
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


