#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
define class BizNotaTotal as BizFACTotValorizacion
**************************************************************************************
	NomEntidad = "NotaTotal"
	DataServer = "FAC"
	PrefijoSp  = "FACNotaTotal_"

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANFACVaToProv_"	

	NomTablaFijo = "FACNotaFijo"
	NomTablaVariable = "FACNotaVar"
	MANModificado = "N"
	
	ForzarSubEnt = "NotaTotalSS,NotaTotalIVA"
	* Array de nombres de las subentidades POSIBLES
	Protected NomSubEnt[2]
	NomSubEnt[1] = "NotaTotalSS"
	NomSubEnt[2] = "NotaTotalIVA"
	
	*===================================================================	
	Function EliminarPercepciones()
	*===================================================================	
		Local lnIdConcepto
		With This.Res.GetRs(This.NomTablaVariable)
			If .RecordCount > 0
				.MoveFirst
				DO While Not .Eof
					lnIdConcepto = .Fields("IdConcepto").Value
					If This.Es_Impuesto(lnIdConcepto)
						Select ImpItem
						Seek lnIdConcepto
						If Not Found()
							.Fields("Importe").Value = 0
							.Fields("ImporteBase").Value = 0							
						EndIf
					EndIf
					.MoveNext
				EndDo
			EndIf
		EndWith

		Return This.IsOk	
	EndFunc


	**********************************************************************************
	Function AsignarClave(lnIdTipoComp, lnIdb, lnIdInterno) 
	**********************************************************************************
		Local loRsDet, loSubEnt

		If This.IsOk and This.Res.IsTable(This.NomTablaFijo)
			loRsDet = This.Res.GetRs(This.NomTablaFijo)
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
		
		If This.IsOk and This.Res.IsTable(This.NomTablaVariable)
			loRsDet = This.Res.GetRs(This.NomTablaVariable)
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
	FUNCTION InsertarCompTotalxSS()
	**********************************************************************************
	* Diego Piña - 10/09/08 - Proceso automático de prorrateo de Total por SS
	*-------------------------------------------------------------------
	
		This.PrepararSubEnt()

		IF This.IsOk
			With This.SubEnt[1] && NotaTotalSS
				.InsertarCompTotalxSS()
				If Not .IsOk
					This.Err.SetFrom(.Err, .Err.Value )
				EndIf
			ENDWITH
		ENDIF
		
		Return Iif(This.IsOk, "", Null) 
	ENDFUNC
	
EndDefine


