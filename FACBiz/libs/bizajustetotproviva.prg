#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
define class BizAjusteTotProvIVA as BizFACTotValorizacion
**************************************************************************************
	NomEntidad = "AjusteTotProvIVA"
	DataServer = "FAC"
	PrefijoSp  = "FACAjusTotProvIVA_"

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANFACValTotalIVA_"	

	NomTablaFijo = ""
	NomTablaVariable = ""

	Protected MANModificado
	MANModificado = "P"

	*===================================================================		
	Function LeerN(lnIdTipoComp, lnIdb, lnIdMov)
	*===================================================================		
		If Not This.ProcLeer( "LeerN", lnIdTipoComp, lnIdb, lnIdMov)
			This.Err.SetFrom( .Err)
		EndIf 

		Return This.IsOk
	EndFunc
	
	*===================================================================
	Function CotizaraBase(pnCotizacion)
	*===================================================================
		Local loRs as Adodb.Recordset
		Local lcCampoImp, lcCampoImpBase
		Local loCampo as ADODB.Field
		Local loSubEnt

		If pnCotizacion = 0
			This.err.SetNew( 200, "La Cotización no pueder ser 0" )
		Endif
		
		If This.IsOk
			*Cargo recorsets
			lors = this.res.getRs(this.Nomtabla)

			* Por cada campo que tiene como sufijo 'Base' calculo el nuevo valor
			** no olvidarme de copiar los movimientos previos (eof, etc)
			If loRs.RecordCount > 0
				loRs.MoveFirst
				DO while not loRs.EOF
					For Each loCampo in loRs.Fields
						If Lower(right(Alltrim(locampo.Name),4)) == 'base'
							lcCampoImpBase 							= Alltrim(locampo.name)
							lcCampoImp 								= Left(lcCampoImpBase, Len(lcCampoImpBase) - 4)
							loRs.Fields(lcCampoImpBase).value 		= Round( loRs.Fields(lcCampoImp).value * pnCotizacion, REDONDEO_TOTAL )
						EndIf
					Next
					loRs.MoveNext 
				EndDo
			Endif
		EndIf

		* destruye los recordsets
		loCampo		= Null
		loRs		= Null

		If This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				loSubEnt.CotizaraBase(pnCotizacion)
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				EndIf
			Next
		EndIf

		loSubEnt = Null

		Return This.IsOk
				
	EndFunc
	*===================================================================
	Function CalcularTotal()
	*===================================================================
		Return This.IsOk
	EndFunc
	
	*===================================================================		
	Function EliminarReal(lnIdTipoComp, lnIdb, lnIdMov)
	*===================================================================		
	* Override
		Return This.IsOk
	EndFunc
	
EndDefine


