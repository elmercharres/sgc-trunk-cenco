* CBizEnt_Pag.Prg
* Clases genéricas para manejo de Entidades (Business Objects)

#Include "GeneralSha\Libs\Comun.H"
#Include "GeneralBiz\Libs\BizEnt.H"
#Include "GeneralSha\Libs\Ado.h"

**************************************************************************************
Define class CBizEntPpalConId as CBizEntPpal
* CBizEntPpal: Clase base de entidades principales
**********************************************************************************
	Function Insertar()
		* [STANDARD] Puede reemplazarse, por ej. para especificar un SP diferente
		* Inserta la entidad cuyos datos se encuentran en el Res
		* (independientemente de su EditMode)
		* - Esta implementacion default recorre la lista de subentidades
		*   invocando al correspondiente método Insertar de las mismas
		* - Supone que en el método i_ (o t_) ya se invocó a PrepararSubEnt()
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loSubEnt, lcRet, lnId
		
		*-- procesa para el objeto actual
		lcRet = This.ProcInsertar()
		lnId = Val(lcRet)

		*-- itera invocando al mismo método en las Subentidades
		If This.IsOk and This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				loSubEnt.AsignarId(lnId)
				loSubEnt.Insertar()
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				EndIf
			Next
		EndIf
		Return Iif(This.IsOk, lcRet, NULL)
	EndFunc

**************************************************************************************
	Function Modificar()

		* [STANDARD] Puede reemplazarse, por ej. para especificar un SP diferente
		* Modifica la entidad cuyos datos se encuentran en el Res
		* (independientemente de su EditMode)
		* Este procedimiento se usa para MODIFICAR UN REGISTRO INDIVIDUAL,
		* para actualización (A,B,M) sobre uno o múltiples regs. se
		* utiliza Actualizar
		* - Esta implementacion default recorre la lista de subentidades
		*   invocando al método ACTUALIZAR de las mismas
		* - Supone que en el método i_ (o t_) ya se invocó a PrepararSubEnt()
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loSubEnt, lcRet,lnId

		*-- procesa para el objeto actual
		lcRet = This.ProcModificar()
		lnId = Val(lcRet)
		
		*-- itera invocando al método ACTUALIZAR en las Subentidades
		If This.IsOk and This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				loSubEnt.AsignarId(lnId)
				loSubEnt.Actualizar()
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				EndIf
			Next
		EndIf
		Return Iif(This.IsOk, lcRet, NULL)
	EndFunc
EndDefine



**************************************************************************************

Define class CBizDetalleEntConId as CBizDetalleEnt
* CBizEntPpal: Clase base de entidades principales
**********************************************************************************

**********************************************************************************
Function AsignarId (lnId) 
**********************************************************************************
	Local loRsDet,lnCantSubEnt,i

	*-- completa clave hdr a los detalles que se agregen
	If This.IsOk and This.Res.IsTable(This.NomEntidad)
		loRsDet = This.Res.GetRs(This.NomEntidad)
		*loRsDet.Filter = adFilterPendingRecords
		If loRsDet.RecordCount > 0
			loRsDet.MoveFirst
			Do while not loRsDet.EOF
				If loRsDet.EditMode = 2  && adEditAdd
					loRsDet.Fields(0).Value = lnId
				endif
				loRsDet.MoveNext
			EndDo
		EndIf 
		loRsDet.Filter = ""
	EndIf
		
	*----------------------------------------------------------------------------------
	*-- Asigna Id recursivamente
	*----------------------------------------------------------------------------------		
	For i=1 to This.SubEntCount
		If This.IsOk
			With This.CrearSubEnt(This.NomSubEnt[i])  && crea subentidad, le asocia Res, etc
				If not .AsignarId(lnId)
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf		
	Next
	*----------------------------------------------------------------------------------
EndFunc

EndDefine

