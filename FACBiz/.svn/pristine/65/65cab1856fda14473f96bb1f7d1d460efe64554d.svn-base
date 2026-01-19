#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
define class BizComproTerArti as BizFacArtValorizacion
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = 'ComproTerArti'
	DataServer = 'FAC'
	PrefijoSp  = 'FACTercArti_'

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANFACTerArti_"
*!*		PrefijoSpMAN = "MANFACValArtiIC_"
	MANModificado = "E"
	
	UsaManliba = .T.
	CampoIdInterno = "IdFact"
*!*		NomTablaFijo = "ComproTerArtiFijo"
*!*		NomTablaVariable = ""
	ForzarSubent = "FACArtValorizacion"
	Protected nomsubent[1]
	nomsubent[1] = "FACArtValorizacion"
*====================================================================================            
	Function ActEliminar()
		* Creado : M.Yoo
		Local loSubEnt
		Local lcOldDataServer, lcOldPrefijoSp
		lcOldDataServer = This.DataServer
		lcOldPrefijoSp = This.PrefijoSP
SET STEP ON
		*--Cambio Temporalmente para que apunte a Manliba
		This.DataServer = This.DataServerMan
		This.PrefijoSP = This.PrefijoSpMan
		
		If This.IsOk
			*-- procesa para el objeto actual
			This.ProcActualizar( , , ,'E')
		ENDIF
		
		*-- Realiza las eliminaciones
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

		*--Vuelvo al original
		This.DataServer = lcOldDataServer
		This.PrefijoSP = lcOldPrefijoSp

		Return Iif(This.IsOk, '', Null)
	Endfunc         
*============================================================================================
    Function ActInsMod()
		* Creado : M.Yoo
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loSubEnt
		Local lcOldDataServer, lcOldPrefijoSp
		
		lcOldDataServer = This.DataServer
		lcOldPrefijoSp = This.PrefijoSP

		*--Cambio Temporalmente para que apunte a Manliba
		This.DataServer = This.DataServerMan
		This.PrefijoSP = This.PrefijoSpMan
		
		*-- procesa para el objeto actual
		This.ProcActualizar( , , ,'IM')

		*-- Realiza las Inserciones y Modificaciones
		If This.IsOk and This.SubEntCount > 0
			*-- itera invocando al mismo método en las Subentidades
			For Each loSubEnt In This.SubEnt
				loSubEnt.ActInsMod()
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				EndIf
			Next
		EndIf 
		
		*--Vuelvo al original
		This.DataServer = lcOldDataServer
		This.PrefijoSP = lcOldPrefijoSp

		Return Iif(This.IsOk, '', Null)
	ENDFUNC
	
*==========================================================================================
	Function EliminarTmp()
		* overread
		Local loSubEnt

		With This.Global.GetCmd( This.DataServerMan, This.PrefijoSpMan)
			If Not .Execute("EliminarTmp" , This.IdTemp)
				If Empty(This.err.Value)
					This.Err.SetFrom( .Err, .Err.Value)
				Else
					This.Err.SetNew(-1, Alltrim(This.Err.Msg) + ' - ' + Alltrim(.Err.Msg))
				Endif
			Endif
		EndWith
		Return This.IsOk
	EndFunc
*=========================================================================================
	FUNCTION ModificarReal(lcMetodo)
	* Creado : M.Yoo	
	Local loSubEnt, lcRet
		
	*-- Si el parametro esta vacio asume como default el metodo INSERTAR
	If(Vartype(lcMetodo) == 'L')
		This.ProcModificar()
	Else
		*-- procesa para el objeto actual
		This.ProcEjecutar(lcMetodo, This.IdTemp)
	EndIf
		
	*-- itera invocando al método ACTUALIZAR en las Subentidades
	If This.IsOk and This.SubEntCount > 0
		For Each loSubEnt In This.SubEnt
			loSubEnt.ModificarReal("ModificarReal")
			If Not loSubEnt.IsOk
				This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
				Exit
			EndIf
		Next
	EndIf
	Return Iif(This.IsOk, '', NULL)
	
	ENDFUNC
*=========================================================================================	
    Function InsertarReal(lcMetodo)
	* Creado : M.Yoo
	
	Local loSubEnt, lcRet

	*-- Si el parametro esta vacio asume como default el metodo INSERTAR
	If(Vartype(lcMetodo) == 'L')
		This.ProcInsertar()
	Else
		*-- procesa para el objeto actual
		This.ProcEjecutar(lcMetodo, This.IdTemp)
	EndIf         
    
    ENDFUNC
*=========================================================================================
            
ENDDEFINE
           