* Clases para manejo de una entidad:
* Damián Palumbo 13/3/2002

#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
define class BizFACArtValorizacion as CBizDetalleEnt
**************************************************************************************
	NomEntidad = 'ComproTerArtiFijo'
	DataServer = "FAC"
	PrefijoSp = "FACValArtiIC_"
	
	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANFACValArtiIC_"
	MANModificado = "E"
	
	NomTablaFijo = "ComproTerArtiFijo"
	NomTablaVariable = ""
	
*!*		NomTablaFijo = ""
*!*		NomTablaVariable = ""
*!*		Protected MANModificado 
*!*		MANModificado = ""

	*===================================================================
	Function InsertarTmpSubEnt(lnIdTipoComp, lnIdb, lnIdMov)
	*===================================================================
	* Override
		Local loRs as ADODB.Recordset 
		
		lcOldDataServer = This.DataServer
		lcOldPrefijoSp = This.PrefijoSP
		
		This.DataServerMAN = "MAN"
		This.PrefijoSPMAN = "MANFACValArtiIC_"
		
		If This.IsOk
			IF NOT EMPTY(This.NomTablaFijo)
				loRs = This.Res.GetRs(This.NomTablaFijo)
				If loRs.RecordCount > 0
					loRs.UpdateBatch 
					With This.Global.GetCmd( This.DataServerMan, This.PrefijoSPMan)
				    	If Not .ExecuteWithRs( "InsertarXML", loRs, This.IdTemp, lnIdTipoComp, lnIdb, lnIdMov, This.MANModificado)
				    		This.Err.SetFrom( .Err, .Err.Value)
				   		EndIf
					EndWith
				EndIf
				loRs = null
			ELSE
				loRs = This.Res.GetRs(this.NomTabla)
				IF loRs.RecordCount > 0
					loRs.UpdateBatch
					WITH this.global.getCmd(this.DataServerMan, This.PrefijoSPMan)
						If Not .ExecuteWithRs( "InsertarXMLCab", loRs, This.IdTemp, lnIdTipoComp, lnIdb, lnIdMov, This.MANModificado)
				    		This.Err.SetFrom( .Err, .Err.Value)
				   		EndIf
					EndWith
				EndIf
				loRs = null
			ENDIF
		EndIf

		If This.IsOk
			IF NOT EMPTY(This.NomTablaVariable)
				loRs = This.Res.GetRs(This.NomTablaVariable)		
				If loRs.RecordCount > 0
					loRs.UpdateBatch 
					With This.Global.GetCmd( This.DataServerMan, This.PrefijoSPMan)
				    	If Not .ExecuteWithRs( "InsertarVarXML", loRs, This.IdTemp, lnIdTipoComp, lnIdb, lnIdMov, This.MANModificado)
				    		This.Err.SetFrom( .Err, .Err.Value)
				   		EndIf
					EndWith
				EndIf
				loRs = null
			ENDIF
		ENDIF
		
		This.DataServer = lcOldDataServer
		This.PrefijoSP = lcOldPrefijoSp
		
		Return Iif(This.IsOk, '', NULL)
	EndFunc


	*===================================================================		
	Function LeerN(lnIdTipoComp, lnIdb, lnIdMov)
	*===================================================================		
		Local lcNomTabla
		
		If This.IsOk
			This.ProcLeer( "LeerN", lnIdTipoComp, lnIdb, lnIdMov)
		EndIf
		
		
		lcNomTabla = This.NomTabla
		If This.IsOK
			IF NOT EMPTY(This.NomTablaFijo)
				This.NomTabla = This.NomTablaFijo
				This.ProcLeer( "LeerNxFijo", lnIdTipoComp, lnIdb, lnIdMov)
			endif
		Endif
		If This.IsOK
			IF NOT EMPTY(this.NomTablaVariable)
				This.NomTabla = This.NomTablaVariable			
				This.ProcLeer( "LeerNxVar", lnIdTipoComp, lnIdb, lnIdMov)
			ENDIF
		Endif
		This.NomTabla = lcNomTabla
		
		Return This.IsOk
	EndFunc


	*===================================================================
	Function EliminarConcepto(lnIdConcepto)
	*===================================================================
		IF NOT EMPTY(This.NomTablaVariable)
			With This.Res.GetRs(This.NomTablaVariable)
				.Filter = "IdConcepto = " + Alltrim(Str(lnIdConcepto))
				If .RecordCount > 0
					.MoveFirst
					DO While Not .Eof
						.Fields("Importe").Value 		= 0
						.Fields("ImporteBase").Value 	= 0
						.MoveNext
					EndDo
				EndIf
				.Filter = ""
			ENDWITH
		ENDIF
		
		Return This.IsOk
	EndFunc

	*===================================================================
	Function ProrrateoFijoImp(laCoeficiente, lcFijoOrig)
	*===================================================================
		External array laCoeficiente
		* Array laCoeficiente
		* 1 Campo a Prorratear
		* 2 Campo Denominador
		* 3 Valor Numerador
		* 4 Valor Denominador
		* 5 Sumatoria Control ( Vacío es esta rutina )
		
		Local loRsFijoArt as adodb.recordset, loRsFijoArtOrig as ADODB.Recordset
		Local i, lnSuma, lnDif
		Local loCampo As ADODB.Field
		
		loRsFijoArt 	= This.Res.GetRs(This.NomTablaFijo)
		loRsFijoArtOrig	= This.Res.GetRs(lcFijoOrig)

		If loRsFijoArtOrig.RecordCount > 0
			loRsFijoArtOrig.MoveFirst
			DO While Not loRsFijoArtOrig.Eof
				loRsFijoArt.AddNew 
				loRsFijoArt.Fields("Id").Value 			= loRsFijoArtOrig.Fields("Id").Value
				loRsFijoArt.Fields("Scanning").Value 	= loRsFijoArtOrig.Fields("Scanning").Value
				loRsFijoArt.Fields("UxB").Value 		= loRsFijoArtOrig.Fields("UxB").Value
				loRsFijoArt.Fields("SS").Value 			= loRsFijoArtOrig.Fields("SS").Value
				loRsFijoArt.Fields("Cantidad").Value	= 0
				loRsFijoArt.Fields("IdImpIva").Value 	= loRsFijoArtOrig.Fields("IdImp").Value
				For Each loCampo in loRsFijoArt.Fields
					If Lower(right(Alltrim(locampo.Name),3)) == 'imp'
						loRsFijoArt.Fields(locampo.Name).Value = 0
					EndIf
				Next
				For i = 1 to Alen(laCoeficiente, 1)
					loRsFijoArt.Fields(laCoeficiente[i,1]).Value = Round( loRsFijoArtOrig.Fields(laCoeficiente[i,2]).Value * laCoeficiente[i,3] / laCoeficiente[i,4], REDONDEO_ARTICULO )
					laCoeficiente[i,5] = laCoeficiente[i,5] + loRsFijoArt.Fields(laCoeficiente[i,1]).Value 
				Next
				loRsFijoArtOrig.MoveNext
			EndDo
			If loRsFijoArt.RecordCount > 0
				* Asignar la diferencia de redondeo al último registro
				loRsFijoArt.MoveLast 
				For i = 1 to Alen(laCoeficiente, 1)
					lnDif = laCoeficiente[i,3] - laCoeficiente[i,5]
					loRsFijoArt.Fields(laCoeficiente[i,1]).Value = Round( loRsFijoArt.Fields(laCoeficiente[i,1]).Value, REDONDEO_ARTICULO ) + lnDif
				Next
			EndIf
		EndIf

		loCampo			= Null
		loRsFijoArt 	= Null
		loRsFijoArtOrig	= Null

		Return This.IsOk
	EndFunc
	
	*===================================================================
	Function ProrrateoVariableImp(lnIdConcepto, lnNumerador, lnDenominador, lcVarOrig)
	*===================================================================
		Local lnAjuste, lnSuma, lnDif
		Local loRsVarArt as ADODB.recordset, loRsVarArtOrig as ADODB.Recordset 
		
		loRsVarArt 		= This.Res.GetRs(This.NomTablaVariable)

		lnSuma = 0
		loRsVarArtOrig	= This.Res.GetRs(lcVarOrig)
		loRsVarArtOrig.Filter = "IdConcepto = " + Alltrim(Str(lnIdConcepto))
		If loRsVarArtOrig.RecordCount > 0
			loRsVarArtOrig.MoveFirst
			DO While Not loRsVarArtOrig.Eof
				If loRsVarArtOrig.Fields("Importe").Value <> 0
					lnAjuste 	= Round( loRsVarArtOrig.Fields("Importe").Value * lnNumerador / lnDenominador, REDONDEO_ARTICULO )
					lnSuma 		= lnSuma + lnAjuste
					loRsVarArt.AddNew 
					loRsVarArt.Fields("Id").Value 			= loRsVarArtOrig.Fields("Id").Value
					loRsVarArt.Fields("Scanning").Value 	= loRsVarArtOrig.Fields("Scanning").Value
					loRsVarArt.Fields("UxB").Value 			= loRsVarArtOrig.Fields("UxB").Value
					loRsVarArt.Fields("SS").Value 			= loRsVarArtOrig.Fields("SS").Value					
					loRsVarArt.Fields("IdConcepto").Value 	= lnIdConcepto
					loRsVarArt.Fields("Importe").Value 		= lnAjuste
					loRsVarArt.Fields("ImporteBase").Value 	= 0
				EndIf
				loRsVarArtOrig.MoveNext
			EndDo
			lnDif = lnNumerador - lnSuma
			If lnDif > 0 And loRsVarArt.RecordCount > 0
				loRsVarArt.MoveLast 
				loRsVarArt.Fields("Importe").Value 		= Round( loRsVarArt.Fields("Importe").Value, REDONDEO_ARTICULO ) + lnDif
			Endif
		EndIf
		loRsVarArtOrig.Filter = ""
		
		loRsVarArt		= Null
		loRsVarArtOrig 	= Null
		
		Return This.IsOk
	EndFunc

	*===================================================================
	Function ProrrateoVarFijoImp(lnIdConcepto, lnNumerador, lnDenominador, lcFijoOrig)
	*===================================================================
		Local lnAjuste
		Local loRsVarArt as ADODB.recordset, loRsFijoArtOrig as ADODB.Recordset 
		Local lnSuma , lnDif 
		
		
		loRsVarArt 		= This.Res.GetRs(This.NomTablaVariable)

		lnSuma = 0
		
		loRsFijoArtOrig	= This.Res.GetRs(lcFijoOrig)
		
		If loRsFijoArtOrig.RecordCount > 0
			loRsFijoArtOrig.MoveFirst
			DO While Not loRsFijoArtOrig.Eof
				If loRsFijoArtOrig.Fields("CPRECIOIMP").Value <> 0
					lnAjuste = Round( loRsFijoArtOrig.Fields("CPRECIOIMP").Value * lnNumerador / lnDenominador, REDONDEO_ARTICULO )
					lnSuma 		= lnSuma + lnAjuste					
					loRsVarArt.AddNew 
					loRsVarArt.Fields("Id").Value 			= loRsFijoArtOrig.Fields("Id").Value
					loRsVarArt.Fields("Scanning").Value 	= loRsFijoArtOrig.Fields("Scanning").Value
					loRsVarArt.Fields("UxB").Value 			= loRsFijoArtOrig.Fields("UxB").Value
					loRsVarArt.Fields("SS").Value 			= loRsFijoArtOrig.Fields("SS").Value
					loRsVarArt.Fields("IdConcepto").Value 	= lnIdConcepto
					loRsVarArt.Fields("Importe").Value 		= lnAjuste
					loRsVarArt.Fields("ImporteBase").Value 	= 0
				EndIf
				loRsFijoArtOrig.MoveNext
			EndDo
			
			lnDif = lnNumerador - lnSuma
			
			If lnDif > 0 And loRsVarArt.RecordCount > 0
				loRsVarArt.MoveLast 
				loRsVarArt.Fields("Importe").Value 		= Round( loRsVarArt.Fields("Importe").Value, REDONDEO_ARTICULO ) + lnDif
			Endif
		EndIf
		
		loRsVarArt			= Null
		loRsFijoArtOrig 	= Null
		
		Return This.IsOk
	EndFunc

	*===================================================================
	Function CotizaraBase(pnCotizacion)
	*===================================================================
		Local loRsFijo as Adodb.Recordset, loRsVariable as Adodb.Recordset
		Local lcCampoImp, lcCampoImpBase
		Local loCampo As ADODB.Field

		If pnCotizacion = 0
			This.err.SetNew( 160, "La Cotización no pueder ser 0" )
		Endif
		
		If This.IsOk
			*Cargo recorsets
			loRsFijo 		= this.res.getRs(this.NomtablaFijo)
			loRsVariable 	= this.res.getRs(this.NomtablaVariable)
			
			* Para fijos, por cada campo que tiene como sufijo 'Base' calculo el nuevo valor
			If loRsFijo.RecordCount > 0
				loRsFijo.MoveFirst
				DO While Not loRsFijo.EOF
					For Each loCampo in loRsFijo.Fields
						If Lower(right(Alltrim(locampo.Name),4)) == 'base'
							lcCampoImpBase 							= Alltrim(locampo.name)
							lcCampoImp 								= Left(lcCampoImpBase, Len(lcCampoImpBase) - 4)
							lorsFijo.Fields(lcCampoImpBase).value 	= Round( lorsFijo.Fields(lcCampoImp).value * pnCotizacion, REDONDEO_ARTICULO )
						EndIf
					Next
					loRsFijo.MoveNext 
				EndDo
			Endif

			If loRsVariable.RecordCount > 0
				loRsVariable.MoveFirst
				DO while not loRsVariable.EOF
					loRsVariable.Fields("ImporteBase").value = Round( loRsVariable.Fields("Importe").value * pnCotizacion, REDONDEO_ARTICULO )
					loRsvariable.Movenext
				EndDo
			EndIf

			* destruye los recordsets
			loCampo			= Null
			loRsFijo		= Null
			loRsVariable	= Null
		EndIf

		Return This.IsOk
	EndFunc
	
	*===================================================================
	Function Redondear()
	*===================================================================
		Local loRsFijo as Adodb.Recordset, loRsVariable as Adodb.Recordset
		Local lnTotalBase, lnTotalImp, lnId, lcScanning, lnUxb
		Local loCampo As ADODB.Field		

		If This.IsOk
			lorsFijo 		= this.res.getRs(this.NomtablaFijo)
			lorsVariable 	= this.res.getRs(this.NomtablaVariable)

			* Para fijos, por cada campo que tiene como sufijo 'Base' calculo el nuevo valor
			** no olvidarme de copiar los movimientos previos (eof, etc)
			If loRsFijo.RecordCount > 0
				loRsFijo.MoveFirst
				DO While Not loRsFijo.EOF 

					lnTotalBase 	= 0
					lnTotalImp		= 0

					For Each loCampo in loRsFijo.Fields
						If locampo.Type = 6 && adcurrency
							locampo.value = Round(locampo.value, REDONDEO_ARTICULO )
						EndIf
					Next
					lnTotalBase = 	loRsFijo.Fields("CFACTSIMPIMPBASE").value + ;
									loRsFijo.Fields("IVAIMPBASE").value	+ 		;
									loRsFijo.Fields("IMPINTIMPBASE").value

					lnTotalImp = 	loRsFijo.Fields("CFACTSIMPIMP").value + ;
									loRsFijo.Fields("IVAIMP").value	+ 		;
									loRsFijo.Fields("IMPINTIMP").value
									

					lnId		= loRsFijo.Fields("ID").value
					lcScanning	= loRsFijo.Fields("SCANNING").value
					lnUxb		= loRsFijo.Fields("UXB").value
					
					loRsVariable.Filter = "Id = " + Alltrim(Str(lnId)) + " And " + ;
									"Scanning = '" + lcScanning + "' And " + ;
									"Uxb = " + Alltrim(Str(lnUxb))
					
					
					If loRsVariable.RecordCount > 0
						loRsVariable.MoveFirst
						DO while not loRsvariable.EOF
							loRsVariable.Fields("ImporteBase").value 	= Round(loRsVariable.Fields("ImporteBase").value, REDONDEO_ARTICULO )
							loRsVariable.Fields("Importe").value 		= Round(loRsVariable.Fields("Importe").value, REDONDEO_ARTICULO )
							If This.Es_Impuesto(loRsVariable.Fields("IdConcepto").value)
								lnTotalBase = lnTotalBase + loRsVariable.Fields("ImporteBase").value
								lnTotalImp	= lnTotalImp  + loRsVariable.Fields("Importe").value
							EndIf
							loRsvariable.MoveNext
						EndDo
					EndIf
					loRsVariable.Filter = ""

					loRsFijo.Fields("TOTALIMPBASE").value 	= lnTotalBase
					loRsFijo.Fields("TOTALIMP").value 		= lnTotalImp
									
					loRsFijo.MoveNext 
				EndDo
			Endif
							
		EndIf

		* destruye los recordsets
		loCampo		= Null
		loRsFijo	= Null
		loRsVariable = Null

		Return This.IsOk
	EndFunc


	*===================================================================
	Function CalcularTotal()
	*===================================================================
		Local loRsFijo as Adodb.Recordset, loRsVariable as Adodb.Recordset
		Local lnTotalBase, lnTotalImp, lnId, lcScanning, lnUxb

		If This.IsOk
			lorsFijo 		= this.res.getRs(this.NomtablaFijo)
			lorsVariable 	= this.res.getRs(this.NomtablaVariable)

			If loRsFijo.RecordCount > 0
				loRsFijo.MoveFirst
				DO While Not loRsFijo.EOF 

					lnTotalBase 	= 0
					lnTotalImp		= 0

					lnTotalBase = 	loRsFijo.Fields("CFACTSIMPIMPBASE").value + ;
									loRsFijo.Fields("IVAIMPBASE").value	+ 		;
									loRsFijo.Fields("IMPINTIMPBASE").value

					lnTotalImp = 	loRsFijo.Fields("CFACTSIMPIMP").value + ;
									loRsFijo.Fields("IVAIMP").value	+ 		;
									loRsFijo.Fields("IMPINTIMP").value
									
					lnId		= loRsFijo.Fields("ID").value
					lcScanning	= loRsFijo.Fields("SCANNING").value
					lnUxb		= loRsFijo.Fields("UXB").value
					
					loRsVariable.Filter = "Id = " + Alltrim(Str(lnId)) + " And " + ;
									"Scanning = '" + lcScanning + "' And " + ;
									"Uxb = " + Alltrim(Str(lnUxb))
					
					If loRsVariable.RecordCount > 0
						loRsVariable.MoveFirst
						DO while not loRsvariable.EOF
							If This.Es_Impuesto(loRsVariable.Fields("IdConcepto").value)
								lnTotalBase = lnTotalBase + loRsVariable.Fields("ImporteBase").value
								lnTotalImp	= lnTotalImp  + loRsVariable.Fields("Importe").value
							EndIf
							loRsvariable.MoveNext
						EndDo
					EndIf
					loRsVariable.Filter = ""

					loRsFijo.Fields("TOTALIMPBASE").value 	= lnTotalBase
					loRsFijo.Fields("TOTALIMP").value 		= lnTotalImp
									
					loRsFijo.MoveNext 
				EndDo
			Endif
							
		EndIf

		* destruye los recordsets
		loRsFijo	= Null
		loRsVariable = Null

		Return This.IsOk
	EndFunc

	
	*===================================================================
	Function Es_Impuesto(lnIdConcepto)
	*===================================================================
		Return lnIdConcepto < CONCEPTO_MAXIMO_IMPUESTOS OR lnIdConcepto >= CONCEPTO_MINIMO_IMPUESTOS
	EndFunc
	
	*===================================================================		
	Function EliminarReal(lnIdTipoComp, lnIdb, lnIdMov)
	*===================================================================		
		Return This.ProcEjecutar("EliminarReal", lnIdTipoComp, lnIdb, lnIdMov)
	ENDFUNC
	*==========================================================================================
	Function ActInsMod()
		* Creado : M.yoo
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcOldDataServer, lcOldPrefijoSp

		lcOldDataServer = This.DataServer
		lcOldPrefijoSp  = This.PrefijoSP

		*--Cambio Temporalmente para que apunte a Manliba
		This.DataServer = This.DataServerMan
		This.PrefijoSP  = This.PrefijoSpMan

		If Isnull(DoDefault())
			*--Vuelvo al original
			This.DataServer = lcOldDataServer
			This.PrefijoSP  = lcOldPrefijoSp
			Return Null
		Endif

		*--Vuelvo al original
		This.DataServer = lcOldDataServer
		This.PrefijoSP  = lcOldPrefijoSp

		Return Iif(This.IsOk, '', Null)
	ENDFUNC
	*============================================================================
	Function ActEliminar()
		*Creado : M.yoo
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loSubEnt
		Local lcOldDataServer, lcOldPrefijoSp
		lcOldDataServer = This.DataServer
		lcOldPrefijoSp = This.PrefijoSP

		*--Cambio Temporalmente para que apunte a Manliba
		This.DataServer = This.DataServerMan
		This.PrefijoSP = This.PrefijoSpMan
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

		If This.IsOk
			*-- procesa para el objeto actual
			This.ProcActualizar( , , ,'E')
		Endif

		*--Vuelvo al original
		This.DataServer = lcOldDataServer
		This.PrefijoSP = lcOldPrefijoSp

		Return Iif(This.IsOk, '', Null)
	Endfunc         
	*==============================================================================			
*!*		FUNCTION AsignaId(lnId, lcNomCampoID, llSoloCabecera)
*!*		
*!*		ENDFUNC
	*==============================================================================			
	FUNCTION InsertarReal(lcMetodo)
	*Creado : M.yoo
		RETURN .t.
	ENDFUNC
	*==============================================================================			
	FUNCTION AsignaId(lnId, lcNomCampoID, llSoloCabecera)
	*Creado : M.yoo
	&&No tiene el campo IdFact por ende no es necesario asignar el IdFact
		RETURN .t.
	ENDFUNC 
EndDefine
