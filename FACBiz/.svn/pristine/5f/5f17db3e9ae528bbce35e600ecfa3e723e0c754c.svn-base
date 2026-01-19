#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
define class BizFACTotValorizacion as CBizDetalleEnt
**************************************************************************************

	NomTablaFijo = ""
	NomTablaVariable = ""

	Protected MANModificado 
	MANModificado = ""

	*===================================================================
	Function InsertarTmpSubEnt(lnIdTipoComp, lnIdb, lnIdMov)
	*===================================================================
	* Override
		Local loSubEnt
		Local loRs as Adodb.Recordset
		
		If This.IsOK
			If Not Empty(This.NomTablaFijo)
				loRs = This.Res.GetRs(This.NomTablaFijo)
				If loRs.RecordCount > 0
					loRs.UpdateBatch
					With This.Global.GetCmd( This.DataServerMan, This.PrefijoSPMan)
				    	If Not .ExecuteWithRs( "InsertarXML", loRs, This.IdTemp, lnIdTipoComp, lnIdb, lnIdMov, This.MANModificado)
				    		This.Err.SetFrom( .Err, .Err.Value)
				   		EndIf
					EndWith
				EndIf
				loRs = Null
			Else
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
			EndIf			
		Endif

		If This.IsOK
			If Not Empty (This.NomTablaVariable)
				loRs = This.Res.GetRs(This.NomTablaVariable)
				If loRs.RecordCount > 0
					loRs.UpdateBatch		
					With This.Global.GetCmd( This.DataServerMan, This.PrefijoSPMan)
				    	If Not .ExecuteWithRs( "InsertarVarXML", loRs, This.IdTemp, lnIdTipoComp, lnIdb, lnIdMov, This.MANModificado)
				    		This.Err.SetFrom( .Err, .Err.Value)
				   		EndIf
					EndWith
				EndIf
				loRs = Null
			EndIf
		Endif

		If This.IsOk And This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				loSubEnt.InsertarTmpSubEnt(lnIdTipoComp, lnIdb, lnIdMov)
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				EndIf
			Next
		Endif

		loRs = Null
		loSubEnt = Null

		Return Iif(This.IsOk, '', NULL)
	EndFunc

	*===================================================================		
	Function LeerN(lnIdTipoComp, lnIdb, lnIdMov)
	*===================================================================		
		Local lcNomTabla , lnCantSubEnt

		lcNomTabla = This.NomTabla
		If This.IsOK
			If Not Empty (This.NomTablaFijo)
				This.NomTabla = This.NomTablaFijo
				This.ProcLeer( "LeerNxFijo", lnIdTipoComp, lnIdb, lnIdMov)
			EndIf
		Endif
		If This.IsOK
			If Not Empty (This.NomTablaVariable)
				This.NomTabla = This.NomTablaVariable			
				This.ProcLeer( "LeerNxVar", lnIdTipoComp, lnIdb, lnIdMov)
			EndIf
		Endif
		This.NomTabla = lcNomTabla

		If This.HayNomSubEnt()
			lnCantSubEnt = Alen(This.NomSubEnt)
			For i=1 to lnCantSubEnt
				If This.IsOk
					With This.CrearSubEnt(This.NomSubEnt[i])  && crea subentidad, le asocia Res, etc
						If not .LeerN(lnIdTipoComp, lnIdb, lnIdMov )
							This.Err.SetFrom( .Err)
						EndIf 
					EndWith
				EndIf		
			Next
		Endif

		Return This.IsOk

	*===================================================================		
	Function NuevoV()
	*===================================================================		
		Return This.LeerN(Null, Null, Null)
	EndFunc
		

	*===================================================================
	Function CotizaraBase(pnCotizacion)
	*===================================================================
		Local loRsFijo as Adodb.Recordset, loRsVariable as Adodb.Recordset
		Local lcCampoImp, lcCampoImpBase
		Local loCampo as ADODB.Field
		Local loSubEnt

		If pnCotizacion = 0
			This.err.SetNew( 200, "La Cotización no pueder ser 0" )
		Endif
		
		If This.IsOk
			*Cargo recorsets
			lorsFijo 		= this.res.getRs(this.NomtablaFijo)
			lorsVariable 	= this.res.getRs(this.NomtablaVariable)
			
			* Para fijos, por cada campo que tiene como sufijo 'Base' calculo el nuevo valor
			** no olvidarme de copiar los movimientos previos (eof, etc)
			If loRsFijo.RecordCount > 0
				loRsFijo.MoveFirst
				For Each loCampo in loRsFijo.Fields
					If Lower(right(Alltrim(locampo.Name),4)) == 'base'
						lcCampoImpBase 							= Alltrim(locampo.name)
						lcCampoImp 								= Left(lcCampoImpBase, Len(lcCampoImpBase) - 4)
						loRsFijo.Fields(lcCampoImpBase).value 	= Round( loRsFijo.Fields(lcCampoImp).value * pnCotizacion, REDONDEO_TOTAL )
					EndIf
				Next
			Endif

			If loRsVariable.RecordCount > 0
				loRsVariable.MoveFirst
				DO while not loRsvariable.EOF
					loRsVariable.Fields("ImporteBase").value = Round( loRsVariable.Fields("Importe").value * pnCotizacion, REDONDEO_TOTAL )
					loRsvariable.movenext
				EndDo
			EndIf
		EndIf

		* destruye los recordsets
		loCampo		= Null
		loRsFijo	= Null
		loRsVariable = Null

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
	Function Redondear()
	*===================================================================
		Local loRsFijo as Adodb.Recordset, loRsVariable as Adodb.Recordset
		Local lnTotalBase, lnTotalImp
		Local loCampo as ADODB.Field
		Local loSubEnt 

		If This.IsOk
			lnTotalBase 	= 0
			lnTotalImp		= 0
			lorsFijo 		= this.res.getRs(this.NomtablaFijo)
			lorsVariable 	= this.res.getRs(this.NomtablaVariable)
			
			* Para fijos, por cada campo que tiene como sufijo 'Base' calculo el nuevo valor
			** no olvidarme de copiar los movimientos previos (eof, etc)
			If loRsFijo.RecordCount > 0
				loRsFijo.MoveFirst
				For Each loCampo in loRsFijo.Fields
					If loCampo.Type = 6 && adcurrency
						locampo.value = Round(locampo.value, REDONDEO_TOTAL )
					EndIf
				Next
				lnTotalBase = 	loRsFijo.Fields("CFACTSIMPIMPBASE").value + ;
								loRsFijo.Fields("IVAIMPBASE").value	+ 		;
								loRsFijo.Fields("IMPINTIMPBASE").value

				lnTotalImp = 	loRsFijo.Fields("CFACTSIMPIMP").value + ;
								loRsFijo.Fields("IVAIMP").value	+ 		;
								loRsFijo.Fields("IMPINTIMP").value
								
			Endif

			If loRsVariable.RecordCount > 0
				loRsVariable.MoveFirst
				DO while not loRsvariable.EOF
					loRsVariable.Fields("ImporteBase").value 	= Round(loRsVariable.Fields("ImporteBase").value, REDONDEO_TOTAL )
					loRsVariable.Fields("Importe").value 		= Round(loRsVariable.Fields("Importe").value, REDONDEO_TOTAL )
					If This.Es_Impuesto(loRsVariable.Fields("IdConcepto").value)
						lnTotalBase = lnTotalBase + loRsVariable.Fields("ImporteBase").value
						lnTotalImp	= lnTotalImp  + loRsVariable.Fields("Importe").value
					EndIf
					loRsvariable.MoveNext
				EndDo
			EndIf
					
			If loRsFijo.RecordCount > 0
				loRsFijo.Fields("TOTALIMPBASE").value 	= lnTotalBase
				loRsFijo.Fields("TOTALIMP").value 		= lnTotalImp
			EndIf
							
		EndIf

		* destruye los recordsets
		loCampo		= Null
		loRsFijo	= Null
		loRsVariable = Null

		If This.IsOk And This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				loSubEnt.Redondear()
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
	Function EliminarCantidadCero()
	*===================================================================
		Local loRsTotFijo as Adodb.Recordset, loRsTotVariable as Adodb.Recordset
		Local loRsArtFijo as Adodb.Recordset, loRsArtVariable as Adodb.Recordset
		Local lnId, lcScanning, lnUxb, lcCond , lnIdConcepto , lnImporte , lnImporteBase
		Local loCampo as ADODB.Field

		If This.IsOk
			loRsTotFijo 	= this.res.getRs(this.NomtablaFijo)
			loRsTotVariable	= this.res.getRs(this.NomtablaVariable)
			loRsArtFijo		= this.res.getRs(This.Subent[1].NomtablaFijo)
			loRsArtVariable	= this.res.getRs(This.Subent[1].NomtablaVariable)

			loRsArtFijo.Filter = "Cantidad = 0"
			If loRsArtFijo.RecordCount > 0
				loRsArtFijo.MoveFirst 
				DO While Not loRsArtFijo.EOF
					For Each loCampo in loRsTotFijo.Fields
						If loCampo.Type = 6
							loCampo.Value = loCampo.Value - loRsArtFijo.Fields(loCampo.Name).value
						EndIf
					Next
					
					lnId = loRsArtFijo.Fields("Id").value
					lcScanning = loRsArtFijo.Fields("Scanning").value
					lnUxb = loRsArtFijo.Fields("Uxb").value
					lcCond = "Id = " + Alltrim(Str(lnId)) + " And Scanning = '" + Alltrim(lcScanning) + "' And UxB = " + Alltrim(Str(lnUxb))
					
					loRsArtVariable.Filter = lcCond
					If loRsArtVariable.RecordCount > 0
						loRsArtVariable.MoveFirst
						DO while not loRsArtVariable.EOF
							lnIdConcepto 	= loRsArtVariable.Fields("IdConcepto").Value
							lnImporte 		= loRsArtVariable.Fields("Importe").Value
							lnImporteBase	= loRsArtVariable.Fields("ImporteBase").Value
							loRsTotVariable.Filter = "IdConcepto = " + Alltrim(Str(lnIdConcepto))
							If loRsTotVariable.RecordCount > 0
								loRsTotVariable.Fields("Importe").Value = loRsTotVariable.Fields("Importe").Value - lnImporte
								loRsTotVariable.Fields("ImporteBase").Value = loRsTotVariable.Fields("ImporteBase").Value - lnImporteBase
							EndIf
							loRsTotVariable.Filter = ""
							
							loRsArtVariable.Delete 
							loRsArtVariable.MoveNext
						EndDo
					EndIf
					loRsArtVariable.Filter = ""

					loRsArtFijo.Delete 
					loRsArtFijo.MoveNext 
				EndDo
			EndIf
			loRsArtFijo.Filter = ""
			
		EndIf

		* destruye los recordsets
		loCampo = Null
		loRsTotFijo	= Null
		loRsTotVariable = Null
		loRsArtFijo	= Null
		loRsArtVariable = Null

		Return This.IsOk
	EndFunc


	*===================================================================
	Function CalcularTotal()
	*===================================================================
		Local loRsFijo as Adodb.Recordset, loRsVariable as Adodb.Recordset
		Local lnTotalBase, lnTotalImp
		Local loSubEnt

		If This.IsOk
			lnTotalBase 	= 0
			lnTotalImp		= 0
			lorsFijo 		= this.res.getRs(this.NomtablaFijo)
			lorsVariable 	= this.res.getRs(this.NomtablaVariable)
			If loRsFijo.RecordCount > 0
				loRsFijo.MoveFirst
				lnTotalBase = 	loRsFijo.Fields("CFACTSIMPIMPBASE").value + ;
								loRsFijo.Fields("IVAIMPBASE").value	+ 		;
								loRsFijo.Fields("IMPINTIMPBASE").value
				lnTotalImp = 	loRsFijo.Fields("CFACTSIMPIMP").value + ;
								loRsFijo.Fields("IVAIMP").value	+ 		;
								loRsFijo.Fields("IMPINTIMP").value
			Endif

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

			If loRsFijo.RecordCount > 0
				loRsFijo.Fields("TOTALIMPBASE").value 	= lnTotalBase
				loRsFijo.Fields("TOTALIMP").value 		= lnTotalImp
			EndIf
		EndIf

		* destruye los recordsets
		loRsFijo	= Null
		loRsVariable = Null

		If This.IsOk And This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				loSubEnt.CalcularTotal()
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
	Function Es_Impuesto(lnIdConcepto)
	*===================================================================
		Return (lnIdConcepto > 0) And (lnIdConcepto < CONCEPTO_MAXIMO_IMPUESTOS OR lnIdConcepto >= CONCEPTO_MINIMO_IMPUESTOS)
	EndFunc

	*===================================================================
	Function Es_Cero()
	*===================================================================
		Local loRsFijo as Adodb.Recordset, loRsVariable as Adodb.Recordset
		Local llEsCero, i

		llEsCero = .T.
		
		If This.IsOk
			lorsFijo 		= this.res.getRs(this.NomtablaFijo)
			lorsVariable 	= this.res.getRs(this.NomtablaVariable)
			
			* Para fijos, por cada campo que tiene como sufijo 'Base' calculo el nuevo valor
			** no olvidarme de copiar los movimientos previos (eof, etc)
			If loRsFijo.RecordCount > 0
				loRsFijo.MoveFirst
				i = 0
				DO While i < loRsFijo.Fields.Count and llEsCero
					If Lower(right(Alltrim(loRsFijo.Fields(i).name),4)) == 'base' or ;
						Lower(right(Alltrim(loRsFijo.Fields(i).name),3)) == 'imp'
						If loRsFijo.Fields(i).value <> 0
							llEsCero = .F.
						Endif
					EndIf
					i = i + 1
				EndDo
			Endif

			If llEsCero
				If loRsVariable.RecordCount > 0
					loRsVariable.MoveFirst
					DO while not loRsvariable.EOF and llEsCero
						If loRsVariable.Fields("ImporteBase").value <> 0 or ;
							loRsVariable.Fields("Importe").value <> 0
							llEscero = .F.
						EndIf
						loRsvariable.MoveNext
					EndDo
				EndIf
			Endif
		EndIf

		* destruye los recordsets
		loRsFijo	= Null
		loRsVariable = Null

		Return llEsCero
				
	EndFunc

	**********************************************************************************
	Function CopiarDatos(loResOrig, lcFijoOrig, lcVarOrig, lnSigno, lbClave, lnIdTipoComp, lnIdb, lnIdInterno)
	**********************************************************************************	
		* Copiar los Datos que se graban del Proveedor a partir de los datos
		* Recuperados de la Proforma
		Local loRsFijo as adodb.recordset, loRsOrigFijo as ADODB.Recordset 
		Local loRsVar as adodb.recordset, loRsOrigVar as ADODB.Recordset
		Local loCampo as ADODB.Field
		
		If Empty(lnSigno)
			lnSigno = 1
		EndIf
		
		If This.isOk
			loRsOrigFijo 	= loResOrig.GetRs(lcFijoOrig)
			loRsOrigVar		= loResOrig.GetRs(lcVarOrig)
			loRsFijo 		= This.Res.GetRs(This.NomTablaFijo)
			loRsVar	 		= This.Res.GetRs(This.NomTablaVariable)
		Endif

		If This.IsOK
			* Carga el RS de Conceptos Fijos del Proveedor
			If loRsOrigFijo.RecordCount > 0
				loRsOrigFijo.MoveFirst 
				loRsFijo.AddNew 
				If lbClave
					loRsFijo.Fields("IdTipoComp").Value = lnIdTipocomp
					loRsFijo.Fields("Idb").Value 		= lnIdb
					loRsFijo.Fields("IdNota").Value 	= lnIdInterno
				Endif
				For Each loCampo in loRsFijo.Fields 
					If loCampo.Type = 6 && adcurrency
						loRsFijo.Fields(loCampo.Name).Value = lnSigno * loRsOrigFijo.Fields(loCampo.Name).Value
					EndIf
				Next
			EndIf
		Endif

		If This.IsOk
			If loRsOrigVar.RecordCount > 0
				loRsOrigVar.MoveFirst 
				DO While Not loRsOrigVar.EOF
					loRsVar.AddNew 
					If lbClave
						loRsVar.Fields("IdTipoComp").Value 	= lnIdTipocomp
						loRsVar.Fields("Idb").Value 		= lnIdb
						loRsVar.Fields("IdNota").Value 		= lnIdInterno
					Endif
					loRsVar.Fields("IdConcepto").Value 		= loRsOrigVar.Fields("IdConcepto").Value
					loRsVar.Fields("Importe").Value 		= lnSigno * loRsOrigVar.Fields("Importe").Value
					loRsVar.Fields("ImporteBase").Value 	= lnSigno * loRsOrigVar.Fields("ImporteBase").Value 
					loRsOrigVar.MoveNext 
				Enddo
			EndIf
		EndIf
		
		loCampo		= Null
		loRsFijo 	= Null
		loRsVar		= Null
		loRsOrigFijo= Null
		loRsOrigVar	= Null
		
		Return This.IsOk
	EndFunc

	*===================================================================
	Function ProrrateoImportes(lnIdb, lnIdMov, lcFijoOrig, lcVarOrig, lcFijoArtOrig, lcVarArtOrig)
	*===================================================================
		Local loRsFijo as Adodb.Recordset, loRsVariable as Adodb.Recordset
		Local loRsFijoOrig as Adodb.Recordset, loRsVariableOrig as Adodb.Recordset		
		Local lnNumerador, lnDenominador, lnCoeficiente, lnIdConcepto
		Local laCoeficiente, i
		Local loCampo as ADODB.Field

		If This.IsOk
			*Cargo recorsets
			lorsFijo 		= this.res.getRs(this.NomtablaFijo)
			lorsVariable 	= this.res.getRs(this.NomtablaVariable)
			
			lorsFijoOrig 		= This.res.getRs(lcFijoOrig)
			lorsVariableOrig 	= This.res.getRs(lcVarOrig)
		EndIf
		
		If This.isOk	
			* Para fijos, por cada campo que tiene como sufijo 'Base' calculo el nuevo valor
			** no olvidarme de copiar los movimientos previos (eof, etc)
			If loRsFijo.RecordCount > 0
				loRsFijo.MoveFirst
				i = 0 
				For Each loCampo in loRsFijo.Fields
					If Lower(right(Alltrim(locampo.Name),3)) == 'imp'
						lnNumerador = lorsFijo.Fields(locampo.Name).value 
						If lnNumerador <> 0
							i = i + 1
							* Array laCoeficiente
							* 1 Campo a Prorratear
							* 2 Campo Denominador
							* 3 Valor Numerador
							* 4 Valor Denominador
							* 5 Sumatoria Control ( Vacío es esta rutina )
							Dimension laCoeficiente[i,5]
							laCoeficiente[i,1] = locampo.Name
							If loRsFijoOrig.Fields(locampo.Name).Value <> 0
								laCoeficiente[i,2] = locampo.Name
							Else
								laCoeficiente[i,2] = "CPRECIOIMP"
							EndIf
							lnDenominador = loRsFijoOrig.Fields(laCoeficiente[i,2]).Value 
							laCoeficiente[i,3] = lnNumerador
							laCoeficiente[i,4] = lnDenominador
							laCoeficiente[i,5] = Ntom(0)
						endif
					EndIf
				Next	
				If i > 0
					This.SubEnt[1].ProrrateoFijoImp(@laCoeficiente, lcFijoArtOrig)
				Endif
			Endif

			If loRsVariable.RecordCount > 0
				loRsVariable.MoveFirst
				DO while not loRsVariable.EOF
					lnNumerador 	= loRsVariable.Fields("Importe").value
					If lnNumerador <> 0
						lnIdConcepto 	= loRsVariable.Fields("IdConcepto").value
						If loRsVariableOrig.RecordCount > 0
							loRsVariableOrig.MoveFirst 
							loRsVariableOrig.Find("IdConcepto = " + Alltrim(Str(lnIdConcepto)))
							If Not loRsVariableOrig.Eof
								If loRsVariableOrig.Fields("Importe").Value <> 0
									lnDenominador = loRsVariableOrig.Fields("Importe").Value
									This.SubEnt[1].ProrrateoVariableImp(lnIdConcepto, lnNumerador, lnDenominador, lcVarArtOrig)
								Else
									lnDenominador = loRsFijoOrig.Fields("CPRECIOIMP").Value 
									This.SubEnt[1].ProrrateoVarFijoImp(lnIdConcepto, lnNumerador, lnDenominador, lcFijoArtOrig)
								EndIf
							Else
								lnDenominador = loRsFijoOrig.Fields("CPRECIOIMP").Value 
								This.SubEnt[1].ProrrateoVarFijoImp(lnIdConcepto, lnNumerador, lnDenominador, lcFijoArtOrig)
							EndIf
						Endif
					EndIf
					loRsVariable.MoveNext 
				EndDo
			EndIf
		EndIf

		* destruye los recordsets
		loCampo			= Null
		loRsFijo		= Null
		loRsVariable 	= Null
		loRsFijoOrig 		= Null
		loRsVariableOrig 	= Null

		Return This.IsOk
	EndFunc


	*===================================================================		
	Function TraerValorizacion(lnIdTipoComp, lnIdb, lnIdMov, lcFijo, lcVar, lcFijoArt, lcVarArt)
	*===================================================================		
		If NOT(This.Res.IsTable(This.NomTablaFijo) and This.Res.IsTable(This.NomTablaVariable))
			This.LeerN(lnIdTipoComp, lnIdb, lnIdMov)
		Endif
		lcFijo	= This.NomTablaFijo
		lcVar	= This.NomTablaVariable
		With This.CrearSubEnt(This.NomSubEnt[1])
			lcFijoArt 	= .NomTablaFijo
			lcVarArt	= .NomTablaVariable
		EndWith
		Return This.IsOk
	Endfunc

	
	*===================================================================
	Function EliminarConcepto(lnIdConcepto)
	*===================================================================	
		With This.Res.GetRs(This.NomTablaVariable)
			.Fields("Importe").Value = 0
			.Fields("ImporteBase").Value = 0
			This.SubEnt[1].EliminarConcepto(lnIdConcepto)
		EndWith
		Return This.IsOk
	EndFunc

	*===================================================================		
	Function EliminarReal(lnIdTipoComp, lnIdb, lnIdMov)
	*===================================================================		
		Local loSubEnt
	
		This.ProcEjecutar("EliminarReal", lnIdTipoComp, lnIdb, lnIdMov)

		If This.IsOk And This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				If Not loSubEnt.EliminarReal(lnIdTipoComp, lnIdb, lnIdMov)
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				EndIf
			Next
		EndIf

		loSubEnt = Null
		
		Return This.IsOk
	EndFunc
				
EndDefine


