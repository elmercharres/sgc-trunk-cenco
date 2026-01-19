#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
define class BizNotaTotalSS as CBizDetalleEnt
**************************************************************************************
	NomEntidad = "NotaTotalSS"
	DataServer = "FAC"
	PrefijoSp  = "FACNotaTotalSS_"

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANFACValTotalSS_"	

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

		Return Iif(This.IsOk, '', NULL)
	EndFunc
	

	*===================================================================
	Function CotizaraBase(pnCotizacion)
	*===================================================================
		Local loRs as Adodb.Recordset

		If pnCotizacion = 0
			This.err.SetNew( 240, "La Cotización no pueder ser 0" )
		Endif
		
		If This.IsOk
			loRs 	= this.res.getRs(this.Nomtabla)
			
			If loRs.RecordCount > 0
				loRs.MoveFirst
				DO while not loRs.EOF
					loRs.Fields("ImporteBase").value = Round( loRs.Fields("Importe").value * pnCotizacion, REDONDEO_TOTAL )
* 					
					loRs.Fields("ImpIntBase").value = Round( loRs.Fields("ImpInt").value * pnCotizacion, REDONDEO_TOTAL ) 
					loRs.Fields("IVAExentoBase").value = Round( loRs.Fields("IVAExento").value * pnCotizacion, REDONDEO_TOTAL ) 
					loRs.Movenext
				EndDo
			EndIf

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
	ENDFUNC
	
	**********************************************************************************
	FUNCTION InsertarCompTotalxSS ()
	**********************************************************************************
	* Diego Piña - 10/09/08 - Proceso automático de prorrateo de Total por SS
	*-------------------------------------------------------------------
	
		If Not This.procejecutar("InsertarCompTotalxSS")
			This.Err.SetFrom( This.Err, This.Err.Value)
		ENDIF
		
		Return Iif(This.IsOk, '', Null)
		
	ENDFUNC
	
	*================================================================================================================
	Function ListarDatosSS(lcXml, lcTagXml)
	*================================================================================================================
	* 22/09/2008 Leonardo Bevacqua - Lista para Notas la valorización según empresa agrupada por Sector/Sección.
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.Res.ReqFormats = "TS.ATT"
		This.ProcListar("ListarDatosSSxXml", lcXml, lcTagXml )
		Return Iif(This.IsOk, This.res.save(), Null) 
	ENDFUNC
	
EndDefine


