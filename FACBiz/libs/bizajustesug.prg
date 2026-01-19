#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
define class BizAjusteSug as  CBizDetalleEnt
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = 'AjusteSug'
	DataServer = 'FAC'
	PrefijoSp  = 'FACSugAjuste_'

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANSugAjuste_"

	ProcesarSugerencias = .T.

	*===================================================================
	Function PrepGuardar( lnTipoVal)
	*===================================================================	
		Local loRs as adodb.recordset, loEnt, lnIdMovSug
		
		loEnt = This.CrearNuevaEnt("Contador")
		If Not loEnt.IsOk
			This.Err.SetFrom( .Err )
		EndIf
		If This.IsOk		
			loRs = This.RES.GetRs(This.NomTabla)
			If loRs.RecordCount > 0
				loRs.MoveFirst
				DO While This.IsOk And Not loRs.Eof
					*!* Verificación de Id del Artículo distinto de 0 
					If loRs.Fields("Id").Value = 0 then
						This.Err.SetNew( , "No se puede guardar un artículo con Id en 0" ) 
						Exit
					EndIf
					*!* Verificación de la Cantidad Sugerida distinta de 0 
					If loRs.Fields("CantidadSug").Value = 0 then
						This.Err.SetNew( , "No se puede guardar una sugerencia con cantidad en 0" ) 
						Exit
					EndIf
					*!* Fin Verificaciones 
					lnIdMovSug = loEnt.ObtenerIdMovSugAj(loRs.Fields("Idb").Value)
					If Not loEnt.IsOk
						This.Err.SetFrom( loEnt.Err, loEnt.Err.Value)
					EndIf
					loRs.Fields("IdMovSugAj").Value  	= lnIdMovSug
					loRs.Fields("Estado").Value 		= "P"
					loRs.Fields("Responsable").Value 	= This.Global.Usuario
					loRs.MoveNext
				EndDo
				loRs.MoveFirst 
			EndIf
		EndIf
		loRs = Null
		loEnt = Null
		
		Return This.IsOk
	Endfunc
	*===================================================================	

	*===================================================================
	Function InsertarTmpSubEnt(lnIdTipoComp, lnIdb, lnIdMov)
	*===================================================================
		If This.ProcesarSugerencias
			With This.Global.GetDsc( This.ClaseDsc, This.DataServerMan, This.PrefijoSpMan, This.idTemp)
				.Insertar(This.Res, This.NomTabla, "Insertar")
				If Not .IsOk
					This.Err.SetFrom( .Err, .Err.Value)
				EndIf
			EndWith
		EndIf
		Return Iif(This.IsOk, '', NULL)
	EndFunc

	*===================================================================
	Function RechazarPendientes(lnIdbAj, lnIdMovAj)
	*===================================================================
		This.ProcEjecutar("RechazarPend", lnIdbAj, lnIdMovAj)
		If Not This.IsOk
			This.Err.SetFrom( This.err, This.err.value)
		EndIf
		Return This.IsOk
	EndFunc
	
EndDefine

