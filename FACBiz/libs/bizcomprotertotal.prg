#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
define class BizComproTerTotal as BizFACTotValorizacion
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE

	NomEntidad = "ComproTerTotal"
	DataServer = "FAC"
	PrefijoSp = "FACTercTotal_"

	NomTablaFijo = "ComproTerTotalFijo"
	NomTablaVariable = "ComproTerTotalVar"

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANFACValTotal_"
	MANModificado = "E"

	ForzarSubEnt = "ComproTerArti,ComproTerTotalSS"
	
	* Array de nombres de las subentidades POSIBLES
	Protected NomSubEnt[2]
	NomSubEnt[1] = "ComproTerArti"
	NomSubEnt[2] = "ComproTerTotalSS"

	*===================================================================		
	Function NuevoVInterco()
	*===================================================================		
		If This.IsOk
			With This.CrearSubEnt("ComproTerTotalSS")  && crea subentidad, le asocia Res, etc
				If not .LeerN(null, null, null )
					This.Err.SetFrom( .Err)
				EndIf
			EndWith
		EndIf
	ENDFUNC
	*====================================================================
	FUNCTION Actualizar()
		*-- Realiza las eliminaciones, pero no procesa para el Objeto Actual.
		If This.IsOk And This.SubEntCount > 0
			*-- itera invocando al mismo método en las Subentidades
			For Each loSubEnt In This.SubEnt
				loSubEnt.ActEliminar()
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				Endif
			Next
		Endif

		*-- Realiza las Inserciones y modificaciones
		If This.IsOk
			If This.IsOk And This.SubEntCount > 0
			*-- itera invocando al mismo método en las Subentidades
			For Each loSubEnt In This.SubEnt
				loSubEnt.ActInsMod()
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				Endif
			Next
			Endif
		ENDIF
		
		Return Iif(This.IsOk, '', Null)
	ENDFUNC
	*====================================================================
	FUNCTION ModificarReal(lcMetodo)
	SET STEP ON
		IF This.IsOk
			This.Subent[1].ModificarReal(lcMetodo)
		ENDIF
	ENDFUNC
	*====================================================================
	
EndDefine

