#Include "GeneralBiz\Libs\Valoriza.H"

**************************************************************************************
Define class cBizValoriza as cBizEnt 
*///*BASE: Calculos genéricos de valorizacion.
	**********************************************************************************

*-/-* NOTAS
	*  aXX = alicuota de XX
	*  XXq = concepto XX * cantidad (q)
	
	*// variables comunes 
	
	*// variables internas
	Protected idPais
	
	Protected oResInfo as cRes
	oResInfo = .Null.
	
*v*			Protected DescPor	&& descuentos en %
*v*			DescPor = 1.0000	&& fuerzo la precision.
*v*			Protected DescMon	&& descuentos en $
*v*			DescMon = 0.0000	&& fuerzo la precision.

	*///////////////////////////////////////////////////////////////////
	*
	*	Hook's para subclases
	*
	*===================================================================
*X* BORRAR
*!*		Function CalcularIMPxPais()
*!*			*/*/*/* aca van los calculos detallados de impuestos x pais
*!*			*/-/* todos son en base al CFSIq
*!*		EndFunc 
		
	*///////////////////////////////////////////////////////////////////
	*
	*	Funciones 'Default'
	*
	*===================================================================
	*===================================================================
	Function ObtenerImpuestosCom(lnaImpInt, lnaIVAComp, llExento, lnId)
		Local loRsI
		Local lnaIvaCompra

		lnaImpInt = 0
		lnaIvaCompra = 0
		llExento = .F.

		loRsI = This.oResInfo.GetRs('artiimpuestos')
		With loRsI
			.Filter = 'ID=' + Transform(lnId)

*!*				lnaIVAComp = 0
*!*				.Find('idimptipo = 1') && ivacompra
*!*				If !loRsi.Eof
					lnaIVAComp = 0 && .Fields('alicuota').Value 	
*!*				EndIf

			*-- FRZ - 18-9 - Fernando
			*-- IVA Venta Cons. Final
			.Filter = 'ID=' + Transform(lnId) + ' and idimptipo = 2 and idimp=1'
			If .Eof
				*-- IVA Venta Otros Conusmidores
				.Filter = 'ID=' + Transform(lnId) + ' and idimptipo = 2 and idimp=2'
			EndIf
			*-- Fin FRZ - 18-9 - Fernando
			If !.Eof
				If .Fields('alicuota').Value = 0
					llExento = .T.
				EndIf
			EndIf
			.Filter = 'ID=' + Transform(lnId)
			
			lnaImpInt = 0
*!*				.Find('idimptipo = 3') && iimpuesto interno
*!*				If !.Eof
*!*					lnaImpInt = .Fields('alicuota').Value
*!*				EndIf
			.Filter = ''
		EndWith
		loRsI = Null
	EndFunc
	*===================================================================
	Function ObtenerImpuestos(lnaImpInt, lnaIVAComp, llExento, lnId)
		Local loRsI
		Local lnaIvaCompra

		lnaImpInt = 0
		lnaIvaCompra = 0
		llExento = .F.

		loRsI = This.oResInfo.GetRs('artiimpuestos')
		With loRsI
			.Filter = 'ID=' + Transform(lnId)

			lnaIVAComp = 0
			.Find('idimptipo = 1') && ivacompra
			If !loRsi.Eof
				lnaIVAComp = .Fields('alicuota').Value 	
			EndIf

			*-- FRZ - 18-9 - Fernando
			*-- IVA Venta Cons. Final
			.Filter = 'ID=' + Transform(lnId) + ' and idimptipo = 2 and idimp=1'
			If .Eof
				*-- IVA Venta Otros Conusmidores
				.Filter = 'ID=' + Transform(lnId) + ' and idimptipo = 2 and idimp=2'
			EndIf
			*-- Fin FRZ - 18-9 - Fernando
			If !.Eof
				If .Fields('alicuota').Value = 0
					llExento = .T.
				EndIf
			EndIf
			.Filter = 'ID=' + Transform(lnId)
			
			lnaImpInt = 0
			.Find('idimptipo = 3') && iimpuesto interno
			If !.Eof
				lnaImpInt = .Fields('alicuota').Value
			EndIf
			.Filter = ''
		EndWith
		loRsI = Null
	EndFunc
	
	*===================================================================
	Function ObtenerImportado(lnid)
		Local llImport

		llImport = .F.

		With This.oResInfo.GetRs('ArtiCom')
			.Find('id='+ Transform(lnid))
			If !.Eof
				llImport = (.Fields('importado').Value = 'S')
			EndIf
		EndWith
		Return llImport
	EndFunc
	
	*===================================================================
	Function EsComodato(lnid)
		Local lcComodato
		lcComodato = 'N'
		With This.oResInfo.GetRs('ArtiCom')
			.Find('id='+ Transform(lnid))
			*-- Si es Envase o Esqueleto y Administra Envase (2), entonces es Comodato
			*--If !.Eof And (.Fields('idtipoarticulo').Value = 'E' Or .Fields('idtipoarticulo').Value = 'N') And lnAdministraEnvase = 2
			If !.Eof
				lcComodato = .Fields('consignacion').Value
			EndIf
		EndWith
		Return lcComodato
	EndFunc
	
	*===================================================================
	Function ConvertirAMonedaCompra( loRes, lnValorConv)
	***	 $ 3 = u$s 1 		(1 / 3)
		*/* datos a convertir
		Local loRs as ADODB.Recordset
		Local lnid , lcsca , lnuxb, lnsca 
		Local lnF
		
		loRs = loRes.GetRs(0)
		
		With loRs 
			lnid  = .Fields('id').Value
			lnsca = .Fields('scanning').Value
			lnuxb = .Fields('uxb').Value
			
			For lnf = 0 to loRs.Fields.Count -1
				DO Case
				Case InList(Lower(.Fields(lnf).Name),'cbruto','otrosgastos','cneto','cfact','cprecio')
					.Fields(lnf).Value = .Fields(lnf).Value / lnValorConv
				EndCase
			Next
		EndWith

		loRs = Null
		loRs = loRes.GetRs(1)
		With loRs
			.Filter = "id="+ Transform(lnid) + " and scanning='"+ lnsca + "' and uxb=" + Transform(lnuxb)
			DO while !.Eof
				*H*CHECK: por las dudas no lo filtro asi me queda posicionado... 
				If (.Fields('Tipo').Value <> "P")
					.Fields('Monto').Value = .Fields('Monto').Value / lnValorConv
				EndIf 
				.MoveNext()
			EndDo 
			.MoveFirst()
			.Filter = ''
		EndWith
		loRs = Null
	EndFunc

	*===================================================================
	Function AcumulaDtos(loRES, lnIdAplica, lnDtosPorc, lnDtosMonto)
		*/* ver si va por variables internas o por parametros x referencia (@lndespor,@lndescmon)
		*/* para un id-sca-uxb / id-idint
		
*!*			lnIdAplica = 1	&&:  Costo Facturado	(idmaterializa = 1)
*!*			lnIdAplica = 2	&&:  Costo Neto			(1 >= idmaterializa  >= 4)
*!*			lnIdAplica = 3	&&:	 Costo Precio		(afectactoprecio='S')

		Local loRsArti as ADODB.Recordset ,loRsDesc as ADODB.recordset 
		
		Local lnid , lcsca , lnuxb , lcaux
		
 		lnDtosPorc  = 1.00
 		lnDtosMonto = 0.00
 		
 		loRsArti = loRes.GetRs(0)
 		If loRes.IsTable(1)			&& por las dudas que no haya descuentos.
	 		loRsDesc = loRes.GetRs(1)
	 	Else
	 		*/* si no hay descuentos paso de largo. (oc especiales¿?) devuelvo 1 y 0
	 		Return .T.
	 	EndIf 
 		
 		*/* tomo los datos del arti que estamos mirando.
 		With loRsArti
 			lnid  = .Fields("id").Value
 			lcsca = .Fields("scanning").Value
 			lnuxb = .Fields("uxb").Value
 		EndWith 
 		loRsArti = Null
 		With loRsDesc
 		*/* los Filter cambian según el 'costo' que calculamos!!!!
		*&& 		*C* CHECK: filtros
 			DO Case
 				Case lnIdAplica  = APLICACF
 					lcaux   =  "id=" + Transform(lnid)
 					lcaux   =  lcaux + " and scanning='" + lcsca + "'"
 					lcaux   =  lcaux + " and uxb="+ Transform(lnuxb)
 					lcaux   =  lcaux + " and idmaterializa=1"
 					.Filter = lcaux
 				Case lnIdAplica  = APLICACN
 					lcaux   =  "id=" + Transform(lnid)
 					lcaux   =  lcaux + " and scanning='" + lcsca + "'"
 					lcaux   =  lcaux + " and uxb="+ Transform(lnuxb)
 					lcaux   =  lcaux + " and idmaterializa<=4"
 					.Filter = lcaux
 				Case lnIdAplica  = APLICACP
 					lcaux   =  "id=" + Transform(lnid)
 					lcaux   =  lcaux + " and scanning='" + lcsca + "'"
 					lcaux   =  lcaux + " and uxb="+ Transform(lnuxb)
 					lcaux   =  lcaux + " and afectactoprecio='S'" 
 					.Filter = lcaux
 			EndCase
 			*/* recorro el RS
	 		DO while !.Eof and !.Bof
				If (.Fields('tipo').Value = 'P')
					*/* es porcentaje => productoria 
					lnDtosPorc = lnDtosPorc * (1 - .Fields('porcentaje').Value /100)
				Else
					*/* es monto => sumatoria
					lnDtosMonto = lnDtosMonto + .Fields('monto').Value
				EndIf
				*/* que pase el que sigue.
				.MoveNext() 
			EndDo 
			*/* ya terminé, limpio el filtro.
			.Filter = ''
*R*				lndescpor = Round(lndescpor,2)
*R*				lndescmon = Round(lndescmon,2)
		EndWith
		loRsDesc = Null
	EndFunc
	
	*===================================================================
	Function CalcularCostoBruto(loRes)
		Local loRs, lcCampo
		lcCampo = 'cbruto'
		loRs = This.oResInfo.getrs('rsConceptosFijos')
		With loRes.GetRs(0)
			loRs.Fields(lcCampo).Value = .Fields(lcCampo).Value
		EndWith 
		loRs = Null
	EndFunc
	
	*===================================================================
	Function CalcularOtrosGastos(loRes)
		Local loRs, lcCampo
		lcCampo = 'otrosgastos'
		loRs = This.oResInfo.GetRs('rsConceptosFijos')
		With loRes.GetRs(0)
			*loRs.Fields(lcCampo).Value = .Fields(lcCampo).Value * (1 + .Fields('RecFin').Value / 100)
			loRs.Fields(lcCampo).Value = .Fields(lcCampo).Value
		EndWith
		loRs = Null
	EndFunc
	
	*===================================================================
	Function CalcularRecargo(loRes)
		Local loRs, lcCampo 
		lcCampo = 'Rec'
		loRs = This.oResInfo.GetRs('rsConceptosFijos')
		With loRes.GetRs(0)
			*loRs.Fields(lcCampo).Value = .Fields('cbruto').Value * .Fields(lcCampo).Value / 100 * (1 + .Fields('RecFin').Value / 100)
			loRs.Fields(lcCampo).Value = (.Fields('cbruto').Value + .Fields('otrosgastos').Value ) * .Fields(lcCampo).Value / 100 
		EndWith
		loRs = Null
	EndFunc
	
	*===================================================================
	Function CalcularRecargoFin(loRes)
		Local loRs, lcCampo
		lcCampo = 'RecFin'
		loRs = This.oResInfo.GetRs('rsConceptosFijos')
		With loRes.GetRs(0)
			*loRs.Fields(lcCampo).Value = .Fields('cbruto').Value * .Fields(lcCampo).Value / 100
			loRs.Fields(lcCampo).Value = (.Fields('cbruto').Value + .Fields('otrosgastos').Value ) * (1 + .Fields('rec').Value / 100) * (.Fields(lcCampo).Value / 100)
		EndWith
		loRs = Null
	EndFunc

	*===================================================================
	Function CalcularDtoCaja(loRes)
		Local loRs, lcCampo, lndtosporc, lndtosmonto, lnDC
		
	
*!*		This.AcumulaDtos(loRes, APLICACN, @lndtosporc , @lndtosmonto)

		lcCampo = 'DtoCaja'
		loRs = This.oResInfo.GetRs('rsConceptosFijos')
		With loRes.GetRs(0)
			lnDC = loRs.Fields('CFactsimp').Value * (.Fields(lcCampo).Value / 100)
*!*				DO case
*!*				Case !llimportado and !llexentoiva
*!*					lnDC = lnDC * (1 + lnaimpint / 100)
*!*				Case !llimportado and llexentoiva
*!*					lnDC = lnDC * (1 + (lnaivacompra+ lnaimpint / 100))
*!*				EndCase
		EndWith
		loRs.Fields(lcCampo).Value = lnDC
		loRs = Null
	EndFunc
	
	*===================================================================
	Function CalcularDescuentos(loRes, lcDtosCalcula, lcTipoDto, lndtosporc, lndtosmonto)
		Local loRs, lcaux, loRsRecargos, loRsFijo
		Local lnId, lcScanning, lnUxB
		Local loRsCostos
		Local lndtosporCN, lndtosporCF, lndtosporCP, LnDescCalc, lnIdAplica
		
		lndtosporCN = 1
		lndtosporCF = 1
		lndtosporCP = 1
		LnDescCalc = 0
		lndtosporc = 0 
		lndtosmonto = 0

 		If Not loRes.IsTable(1)			&& por las dudas que no haya descuentos.
	 		*/* si no hay descuentos paso de largo. (oc especiales¿?) devuelvo 1 y 0
	 		Return .T.
	 	EndIf 
	 	
		With loRes.GetRs(0)
			lnId 	   = .Fields("id").Value
			lcScanning = .Fields("scanning").Value
			lnUxB	   = .Fields("UxB").Value
		EndWith

		*-- Primero se calculan los Descuentos que apliquen al Costo Precio que se necesitan para los demás		
		loRs = This.oResInfo.GetRs('rsConceptosVariables')
		loRsCostos = loRes.GetRs(0)		


		With loRes.GetRs(1)
			DO Case 
				Case lcTipoDto = 'P'  && Descuento del Costo Precio.
				
					lnIdAplica  = APLICACP
					lcaux   =  "id=" + Transform(lnid)
		 			lcaux   =  lcaux + " and scanning='" + lcScanning + "'"
		 			lcaux   =  lcaux + " and uxb="+ Transform(lnuxb)
		 			lcaux   =  lcaux + " and afectactoprecio='S'"
		 			.Filter = lcaux

					DO while Not .Eof
						loRs.AddNew
						If (.Fields("Tipo").Value = "P")
							*loRs.Fields("importe").Value = loRsCostos.Fields('cbruto').Value * lndtosporCP  * .Fields("porcentaje").Value / 100 * (1 + loRsCostos.Fields('Rec').Value / 100)  * (1 + loRsCostos.Fields('RecFin').Value / 100) 
							loRs.Fields("importe").Value = (loRsCostos.Fields('cbruto').Value + loRsCostos.Fields('otrosgastos').Value ) * (1 + loRsCostos.Fields('rec').Value / 100) * (1 + loRsCostos.Fields('recfin').Value / 100) * (lndtosporCP)  * (.Fields("porcentaje").Value / 100)
							
							lndtosporCP = lndtosporCP * (1 -  .Fields("porcentaje").Value / 100)
							lndtosporc = lndtosporc + loRs.Fields("importe").Value
						Else
							*loRs.Fields("importe").Value = .Fields("monto").Value * (1 + loRsCostos.Fields('RecFin').Value / 100)
							loRs.Fields("importe").Value = .Fields("monto").Value 
							lndtosmonto = lndtosmonto + loRs.Fields("importe").Value
						EndIf
						loRs.Fields("id").Value	         = lnId
						loRs.Fields("idConcepto").Value	 = .Fields('idConcepto').Value
						loRs.Fields("porcentaje").Value  = .Fields("porcentaje").Value
						.MoveNext()
					EndDo
			
				Case lcTipoDto = 'F'  && Descuento del Costo Facturado.
					loRsFijo = This.oResInfo.GetRs('rsConceptosFijos')

					lcaux   =  "id=" + Transform(lnid)
		 			lcaux   =  lcaux + " and scanning='" + lcscanning + "'"
		 			lcaux   =  lcaux + " and uxb="+ Transform(lnuxb)
		 			loRsFijo.Filter = lcaux

					.Filter =  ''
			 		lnIdAplica  = APLICACF
					lcaux   =  "id=" + Transform(lnid)
					lcaux   =  lcaux + " and scanning='" + lcscanning + "'"
					lcaux   =  lcaux + " and uxb="+ Transform(lnuxb)
					lcaux   =  lcaux + " and idmaterializa=1"
					lcaux   =  lcaux + " and afectactoprecio='N'"
	 				.Filter = lcaux
	 				DO while Not .Eof
						loRs.AddNew
						If (.Fields("Tipo").Value = "P")
							*loRs.Fields("importe").Value = loRsCostos.Fields('cbruto').Value * lndtosporCF  * .Fields("porcentaje").Value / 100 * lndtosporCP *(1 + loRsCostos.Fields('Rec').Value / 100)  * (1 + loRsCostos.Fields('RecFin').Value / 100) 
							*lndtosporCF = lndtosporCF * (1 -  .Fields("porcentaje").Value / 100)
							loRs.Fields("importe").Value = loRsFijo.Fields('cPrecioSI').Value * .Fields("porcentaje").Value / 100
							lndtosporc = lndtosporc + loRs.Fields("importe").Value
						Else
							*loRs.Fields("importe").Value = .Fields("monto").Value * (1 + loRsCostos.Fields('RecFin').Value / 100)
							loRs.Fields("importe").Value = .Fields("monto").Value
							lndtosmonto = lndtosmonto + loRs.Fields("importe").Value
						EndIf
						loRs.Fields("id").Value	         = lnId
						loRs.Fields("idConcepto").Value	 = .Fields('idConcepto').Value
						loRs.Fields("porcentaje").Value  = .Fields("porcentaje").Value
						.MoveNext()
					EndDo

				Case lcTipoDto = 'N'  && Descuento del Costo Neto.
					loRsFijo = This.oResInfo.GetRs('rsConceptosFijos')

					lcaux   =  "id=" + Transform(lnid)
		 			lcaux   =  lcaux + " and scanning='" + lcscanning + "'"
		 			lcaux   =  lcaux + " and uxb="+ Transform(lnuxb)
		 			loRsFijo.Filter = lcaux

				 	.Filter = ''
				 	lnIdAplica  = APLICACN
					lcaux   =  "id=" + Transform(lnid)
	 				lcaux   =  lcaux + " and scanning='" + lcscanning + "'"
	 				lcaux   =  lcaux + " and uxb="+ Transform(lnuxb)
	 				lcaux   =  lcaux + " and idmaterializa>=2 and idmaterializa<=4"
	 				lcaux   =  lcaux + " and afectactoprecio='N'"
	 				.Filter = lcaux
	 				DO while Not .Eof
						loRs.AddNew
						If (.Fields("Tipo").Value = "P")
							* LnDescCalc = loRsCostos.Fields('cFactSImp').Value * .Fields("porcentaje").Value / 100 * lndtosporCF * lndtosporCP *(1 + loRsCostos.Fields('Rec').Value / 100)  * (1 + loRsCostos.Fields('RecFin').Value / 100) 
							* lndtosporCN = lndtosporCN * (1 -  .Fields("porcentaje").Value / 100)
							LnDescCalc = loRsFijo.Fields('cFactSImp').Value * .Fields("porcentaje").Value / 100
							lndtosporc = lndtosporc + LnDescCalc 
						Else
							*LnDescCalc = .Fields("monto").Value * (1 + loRsCostos.Fields('RecFin').Value / 100)
							LnDescCalc = .Fields("monto").Value
							lndtosmonto = lndtosmonto + LnDescCalc 
						EndIf
	*!*						DO case
	*!*							Case !llimportado and !llexentoiva
	*!*								LnDescCalc = LnDescCalc * (1 + lnaimpint / 100)
	*!*							Case !llimportado and llexentoiva
	*!*								LnDescCalc = LnDescCalc * (1 + (lnaivacompra + lnaimpint)/100)		
	*!*						EndCase						

						loRs.Fields("importe").Value     = LnDescCalc
						loRs.Fields("id").Value	         = lnId
						loRs.Fields("idConcepto").Value	 = .Fields('idConcepto').Value
						loRs.Fields("porcentaje").Value  = .Fields("porcentaje").Value

						.MoveNext()
					EndDo
			EndCase
		EndWith
		loRsCostos = Null
		loRS = Null
	EndFunc
	
	*===================================================================
	Function CalcularImpInt(loRes , llexentoiva , llimportado, lnaivacompra , lnaimpint )
		
		With This.oResInfo.GetRs('rsConceptosFijos')
			If llimportado
				.Fields('ImpInt').Value = 0
			Else
				.Fields('ImpInt').Value = (.Fields('cFactsImp').Value * lnaImpInt )/(100)
*!*					If llexentoiva
*!*						.Fields('ImpInt').Value = (.Fields('cFact').Value * lnaImpInt )/(100 + lnaimpint + lnaivacompra)
*!*					Else
*!*						.Fields('ImpInt').Value = (.Fields('cFact').Value * lnaImpInt )/(100 + lnaimpint)
*!*					EndIf
			EndIf
		EndWith
	EndFunc
	*===================================================================
	*= Calculo del impuesto interno para los partes de rececpión. Ahora 
	*= se debe calcular el impuesto interno para los articulo importados.
	*= En la OC de articulo importados se cargara a nivel Art. el 
	*= importe unitario correspondiente al impuesto.
	Function CalcularImpIntPRP(loRes , llexentoiva , llimportado, lnaivacompra , lnaimpint )
		LOCAL loOC, lcAux, lnregistro 

		With This.oResInfo.GetRs('rsConceptosFijos')
			If llimportado
				* Solo si el articulo es importado tomo el valor unitario 
				* del impuesto del detalle de la OC.
				loOC = loRes.GetRs('OCArticulos')

				* Me guarod el registro en el que estoy parado.
				lnRegistro = loOC.AbsolutePosition

				* Genero el string de filtro.
				lcAux = "Id=" + Transform(.Fields('id').Value)
				lcAux = lcAux + " and Scanning='" + .Fields('scanning').Value + "'"
				lcAux = lcAux + " and Uxb=" + Transform(.Fields('uxb').Value)
				
				* Establesco el filtro.
				loOC.Filter = lcAux

				.Fields('ImpIntImpCompra').Value = loOC.Fields('ImpIntImpCompra').Value
				.Fields('ImpInt').Value = 0

				* Limpio el Filtro.
				loOC.Filter = ''

				* Vuelvo a la posición original.
				loOC.AbsolutePosition = lnRegistro
			Else
				.Fields('ImpInt').Value = (.Fields('cFactsImp').Value * lnaImpInt )/(100)
			EndIf
		EndWith
	EndFunc
	*===================================================================
	Function CalcularImpIntInterco (llimportado, lnaimpint )
		*-- Calcula Impuesto interno para transferencias intercompany		

		With This.oResInfo.GetRs('rsConceptosFijos')
			If llimportado
				.Fields('ImpInt').Value = 0
			Else
				.Fields('ImpInt').Value = (.Fields('cPrecioSi').Value * lnaImpInt ) / 100
			EndIf
		EndWith
	EndFunc
	
	*===================================================================
	Function CalcularIVAexento( loRes, llExentoIva, llImportado, lnaIvaCompra, lnaImpInt)

		With This.oResInfo.GetRs('rsConceptosFijos')
			If !llExentoIva
				.Fields('IvaExento').Value = 0
			Else
				.Fields('IvaExento').Value = (.Fields('cfactsimp').Value * lnaIvaCompra )/(100)
*!*					If !llImportado
*!*						.Fields('IvaExento').Value = (.Fields('cfact').Value * lnaIvaCompra )/(100 + lnaImpInt + lnaIvaCompra)
*!*					Else
*!*						.Fields('IvaExento').Value = (.Fields('cfact').Value * lnaIvaCompra )/(100 + lnaIvaCompra)
*!*					EndIf
			EndIf
		EndWith
	EndFunc
	
	*===================================================================
	Function CalcularIVAExentoInterco ( llExentoIva, lnaIvaCompra)
		*-- Calcula iva Exento para transferencias intercompany
		With This.oResInfo.GetRs('rsConceptosFijos')
			If !llExentoIva
				.Fields('IvaExento').Value = 0
			Else
				.Fields('IvaExento').Value = (.Fields('cPrecioSi').Value * lnaIvaCompra ) / 100
			EndIf
		EndWith
	EndFunc
	
	*===================================================================
	Function CalcularIVAFac( loRes , lnaivacompra)
		With This.oResInfo.GetRs('rsConceptosFijos')
			.Fields('IvaFacturado').Value = (.Fields('cFactsImp').Value * lnaivacompra )/(100)
		EndWith
	EndFunc

	*===================================================================
	Function CalcularIVAFacInterco ( lnaivacompra)
		*-- Calcula iva facturado para transferencias intercompany
		With This.oResInfo.GetRs('rsConceptosFijos')
			.Fields('IvaFacturado').Value = (.Fields('cPrecioSi').Value * lnaivacompra )/(100)
		EndWith
	EndFunc
	
	*===================================================================
	Function CalcularCostoFact(loRes , lndtosPf ,lndtosMf ,llexentoiva, llimportado , lnaivacompra , lnaimpint )

		Local lnCFtemp

*!*			With loRes.GetRs(0)
*!*				lnCFtemp = .Fields('Cbruto').Value
*!*				lnCFtemp = lnCFtemp * ( lndtosPf * (1 + .Fields('Rec').Value /100)) + (.Fields('OtrosGastos').Value) - lndtosMf
*!*				lnCFtemp = lnCFtemp * ( 1 + .Fields('RecFin').Value / 100)
*!*			EndWith

		With This.oResInfo.GetRs('rsConceptosFijos')
			lnCFtemp = .Fields('cfactsimp').Value	
		
			DO Case
			Case !llimportado And !llexentoiva
				lnCFtemp = lnCFtemp + .Fields('ImpInt').Value
			Case !llimportado And llexentoiva
				lnCFtemp = lnCFtemp + .Fields('ImpInt').Value + .Fields('IvaExento').Value
			Case llimportado And !llexentoiva
	*!*				lnCFtemp = lnCFtemp && queda igual
			Case llimportado And llexentoiva
				lnCFtemp = lnCFtemp + .Fields('IvaExento').Value
			EndCase
			.Fields('CFact').Value = lnCFTemp

		EndWith

	EndFunc
	
	*===================================================================
	Function CalcularCostoNeto(loRes , lndtosPf ,lndtosMf ,llexentoiva, llimportado )	
		Local lnCNtemp, loRsInfo 

*!*			With loRes.GetRs(0)
*!*				lnCNtemp = .Fields('Cbruto').Value
*!*				lnCNtemp = lnCNtemp * ( lndtosPf * (1+ .Fields('Rec').Value /100)*(1- .Fields('dtocaja').Value /100)) + (.Fields('OtrosGastos').Value) - lndtosMf
*!*				lnCNtemp = lnCNtemp * ( 1 + .Fields('RecFin').Value / 100)
*!*			EndWith
	
		With This.oResInfo.GetRs('rsConceptosFijos')
			lnCNtemp = .Fields('CNetoSi').Value
			DO Case
			Case !llimportado And !llexentoiva
				lnCNtemp = lnCNtemp + .Fields('ImpInt').Value
			Case !llimportado And llexentoiva
				lnCNtemp = lnCNtemp + .Fields('ImpInt').Value + .Fields('IvaExento').Value
			Case llimportado And !llexentoiva
	*!*				lnCNtemp = lnCNtemp && queda igual
			Case llimportado And llexentoiva
				lnCNtemp = lnCNtemp + .Fields('IvaExento').Value
			EndCase
			
			.Fields('CNeto').Value = lnCNtemp
		EndWith

	EndFunc
	
	*===================================================================
	Function CalcularCostoPrecio(loRes , lndtosPf ,lndtosMf ,llexentoiva, llimportado )
		Local lnCPtemp
		
				
*!*			With loRes.GetRs(0)
*!*				lnCPtemp = .Fields('Cbruto').Value
*!*				lnCPtemp = lnCPtemp * ( lndtosPf * (1+ .Fields('Rec').Value /100)) + (.Fields('OtrosGastos').Value) - lndtosMf
*!*				lnCPtemp = lnCPtemp * ( 1 + .Fields('RecFin').Value / 100)
*!*			EndWith
			
		With This.oResInfo.GetRs('rsConceptosFijos')
			lnCPtemp= .Fields('CPrecioSi').Value
			DO Case
			Case !llimportado and !llexentoiva
				lnCPtemp = lnCPtemp + .Fields('ImpInt').Value
			Case !llimportado and llexentoiva
				lnCPtemp = lnCPtemp + .Fields('ImpInt').Value + .Fields('IvaExento').Value
			Case llimportado and !llexentoiva
	*!*				lnCPtemp = lnCPtemp && queda igual
			Case llimportado and llexentoiva
				lnCPtemp = lnCPtemp + .Fields('IvaExento').Value
			EndCase

			.Fields('CPrecio').Value = lnCPtemp
		EndWith

	EndFunc
	
	*===================================================================
	Function CalcularCostoPrecioSimp(loRes, lndtosPp ,lndtosMp)
*!*			Local lnCprecio	
*!*			With This.oResInfo.GetRs('rsConceptosFijos')
*!*				lnCprecio = .Fields('CPrecio').Value
*!*				*-- Calcula el costo precio sin impuestos por diferencia para intercompany
*!*				.Fields('CPrecioSimp').Value = lnCprecio - .Fields('ImpInt').Value - .Fields('IvaExento').Value
*!*			EndWith
		
		Local lnCprecio, loRs
		
		loRs = This.oResInfo.GetRs('rsConceptosFijos')
		
		With loRes.GetRs(0)
			lnCprecio = .Fields('Cbruto').Value
			lnCprecio = lnCprecio + loRs.Fields('OtrosGastos').Value + loRs.Fields('Rec').Value + loRs.Fields('RecFin').Value
			lnCprecio = lnCprecio - lndtosPp - lndtosMp
		EndWith

		*-- Calcula el costo precio sin impuestos por diferencia para intercompany
		loRs.Fields('CPrecioSi').Value = lnCprecio 

	EndFunc

	*===================================================================
	Function CalcularCostoFactSImp(loRes, lndtosPf ,lndtosMf)
*!*			*-- CFSIq = CFSI * q
*!*			Local lnCFtemp
*!*			With loRes.GetRs(0)
*!*				lnCFtemp = .Fields('Cbruto').Value
*!*				lnCFtemp = lnCFtemp * ( lndtosPf * (1+ .Fields('Rec').Value /100)) + (.Fields('OtrosGastos').Value) - lndtosMf
*!*				lnCFtemp = lnCFtemp * ( 1 + .Fields('RecFin').Value / 100)
*!*			EndWith
*!*			
*!*			With This.oResinfo.GetRs('rsConceptosFijos')
*!*				.Fields('CFactsimp').Value = lnCFTemp
*!*			EndWith
		
		*-- CFSIq = CFSI * q
		Local lnCFtemp
		
		With This.oResInfo.GetRs('rsConceptosFijos')
			*-- Calcula el costo precio sin impuestos por diferencia para intercompany
			lnCFtemp = .Fields('CPrecioSi').Value 
		EndWith		
		
		With loRes.GetRs(0)
			lnCFtemp = lnCFtemp - lndtosPf - lndtosMf
		EndWith
		
		With This.oResinfo.GetRs('rsConceptosFijos')
			.Fields('CFactsimp').Value = lnCFTemp
		EndWith		
	EndFunc
	*===================================================================
	Function CalcularCostoNetoSImp(loRes, lndtosPn ,lndtosMn)
		
		Local lnCNtemp, lnDtoCaja
		
		With This.oResInfo.GetRs('rsConceptosFijos')
			lnCNtemp= .Fields('CFactsimp').Value 
			lnDtoCaja = .Fields('DtoCaja').Value 
		EndWith		
		
		With loRes.GetRs(0)
			lnCNtemp= lnCNtemp- lndtosPn - lndtosMn - lnDtoCaja
		EndWith
		
		With This.oResinfo.GetRs('rsConceptosFijos')
			.Fields('CNetoSI').Value = lnCNtemp
		EndWith		
	EndFunc
	*===================================================================
	
	*///////////////////////////////////////////////////////////////////
	*
	*	Funciones internas
	*
	*===================================================================
	Function SetResInfo(loRes)
		This.oResInfo = loRes
	EndFunc

	*///////////////////////////////////////////////////////////////////
	*
	*	Otros métodos de uso interno (auxiliares)
	*
	*===================================================================
*X* BORRAR:
*!*		Procedure Init( loGlobal, loRes)
*!*			* Si se especifica un Res existente (ya creado por otro objeto)
*!*			* le asigna ese, en caso contrario se crea un Res propio.
*!*			*SUBCLASS:  ademas crea un res interno
*!*			*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*			If Not DoDefault( loGlobal, loRes)
*!*				Return .F.
*!*			EndIf 
*!*			This.CrearResInt()
*!*		EndProc 
EndDefine

**************************************************************************************
Define class BizValorizaARG as cBizValoriza
*///* Calculos de valorización por país. (impositivos) Argentina
	**********************************************************************************
	idPais = 'ARG'
&& calculos impositivos x UNIDAD
	
	Protected EmpresaIva && para acordarme si la empresa aplica percepcion iva (agentepercepcion='N')
	EmpresaIva = .Null.
	
	*===================================================================
	Function CalcularPercepIIBBCerveza(llEsPorArti, lnMontoImponible, lnId)
		Local lnPercepIIbbCerveza
		lnPercepIIbbCerveza = 0

		If (llEsPorArti)
			With This.oResInfo.GetRs('artiimpuestos')
				.Filter = 'idimptipo=4 And Id='+ Transform(lnId) 
				If !.Eof
					lnPercepIIbbCerveza = lnMontoImponible * .Fields("alicuota").Value / 100
					*/* agregarconceptoactual(lnmonto)
				EndIf
				.Filter = ''
			EndWith
		Else
			*-- Si calculo por total aplico la primer alicuota que encuentro en los artículos
			With This.oResInfo.GetRs('artiimpuestos')
				.Filter = 'idimptipo=4'
				If !.Eof
					lnPercepIIbbCerveza = lnMontoImponible * .Fields("alicuota").Value / 100
					*/* agregarconceptoactual(lnmonto)
				EndIf
				.Filter = ''
			EndWith
		EndIf
		Return lnPercepIIbbCerveza
	EndFunc
	*===================================================================
	Function CalcularPercepIIBBGenerico(llEsPorArti, lnMontoImponible, lnId, lnIdImpTipo )
		Local lnPercepIIbb
		lnPercepIIbb = 0
		If (llEsPorArti)
			With This.oResInfo.GetRs('artiimpuestos')
				.Filter = 'idimptipo='+transform(lnIdImpTipo)+' And Id='+ Transform(lnId) 
				If !.Eof
					lnPercepIIbb = lnMontoImponible * .Fields("alicuota").Value / 100
				EndIf
				.Filter = ''
			EndWith
		Else
			*-- Si calculo por total aplico la primer alicuota que encuentro en los artículos
			With This.oResInfo.GetRs('artiimpuestos')
				.Filter = 'idimptipo=' + transform(lnIdImpTipo)
				If !.Eof
					lnPercepIIbb = lnMontoImponible * .Fields("alicuota").Value / 100
				EndIf
				.Filter = ''
			EndWith
		EndIf
		Return lnPercepIIbb
	EndFunc
	*===================================================================
	Function CalcularTasaAbasto( lnMontoImponible)
	*-- Calcula el costo facturado sin impuestos
		Local lnImporte, loRsArtiTasas
		loRsArtiTasas = This.oResInfo.GetRs("ArtiImpTasaAbasto")

		*-- Cambio de fórmula -- Fernando -- 26/8/2002 
**		lnImporte = lnMontoImponible * loRsArtiTasas.Fields("Equivalencia").Value * loRsArtiTasas.Fields("Tasa").Value / 100
		lnImporte = loRsArtiTasas.Fields("Equivalencia").Value * loRsArtiTasas.Fields("Tasa").Value

		loRsArtiTasas = Null
		Return lnImporte
	EndFunc
	
	*===================================================================
	Function CalcularPercepIIBBProvinciales(llEsPorArti , lnMontoImponible)
		Local lnMonto
		
		With This.oResInfo.GetRs('provdivimp')
			If llEsPorArti
				If !.Eof
					lnMonto = lnMontoImponible * .Fields("alicuota").Value / 100
				EndIf
			Else
				If (lnMontoImponible > .Fields("montomin").Value)
					lnMonto = lnMontoImponible * .Fields("alicuota").Value / 100
				Else
					lnMonto = 0
				EndIf
			EndIf
		EndWith
		
		Return lnMonto
	EndFunc
	
	*===================================================================
	Function CalcularPercepIVA(lnEsPorArti , lnMontoImponible)
		Local lnMonto , loRsEmp , llEmpresaIVA

		If IsNull(This.EmpresaIva) && si es NULL, lo busco la primera vez solamente!!!!
			loRsEmp = This.oResInfo.GetRs('empresa')
			loRsEmp.Filter = 'idimptipo=52'
			If !loRsEmp.Eof()
				This.EmpresaIva = (loRsEmp.Fields('percepcion').value = 'N')
			EndIf 
			loRsEmp.filter = ''
			loRsEmp = Null
		EndIf 
		lnMonto = 0
		If This.EmpresaIva
			With This.oResInfo.GetRs('provdivimp')
				If llEsPorArti
					If !.Eof
						lnMonto = lnMontoImponible * .Fields("alicuota").Value / 100
					EndIf
				Else
					lnMonto = lnMontoImponible * .Fields("alicuota").Value / 100
					If (lnMonto <= .Fields("montomin"))
						lnMonto = 0
					EndIf
				EndIf
			EndWith
		EndIf
		Return lnMonto
	EndFunc
	
	*===================================================================
	Function CalcularPercepPACIS(lnEsPorArti , lnMontoImponible)
		Local lnMonto
		With This.oResInfo.GetRs('provdivimp')
			If llEsPorArti
				If !.Eof
					lnMonto = lnMontoImponible * .Fields("alicuota").Value / 100
				EndIf
			Else
				If (lnMontoImponible > .Fields("montomin"))
					lnMonto = lnMontoImponible * .Fields("alicuota").Value / 100
				Else
					lnMonto = 0
				EndIf
			EndIf
		EndWith
		
		Return lnMonto
	EndFunc

	*===================================================================
	Function CalcularComisionFaena(toResFaena, tnCFacSImpTot)
		Local lnImporte
		With toResFaena.GetRs(0)
			lnImporte = tnCFacSImpTot * (.Fields('PorcentajeCom').Value / 100)
		EndWith

		Return lnImporte
	EndFunc
	*===================================================================
	Function CalcularTasaAbastoFaena(toResFaena, tnCFacSImpTot)
		Local lnImporte

		*-- tnCFacSImpTot no se utiliza, ya que viene el valor no en porcentaje, sino en valor.
		With toResFaena.GetRs(0)
			lnImporte = .Fields('TasaAbasto').Value
		EndWith

		Return lnImporte
	EndFunc
	*===================================================================
	Function CalcularFleteFaena(toResFaena, tnCFacSImpTot)
		Local lnImporte

		*-- tnCFacSImpTot no se utiliza, ya que viene el valor no en porcentaje, sino en valor.

		With toResFaena.GetRs(0)
			lnImporte = .Fields('Flete').Value
		EndWith

		Return lnImporte
	EndFunc
	*===================================================================

	Function CalcularIVAFacFaena( loRes , lnaivacompra)
		*- Calcula el IVA Facturado de la Recepción y Ajustes de OC de Faena
		Local loRsFaena
		
		loRsFaena = loRes.GetRs(0)
		
		With This.oResInfo.GetRs('rsConceptosFijos')
			.Fields('IvaFacturado').Value = (.Fields('cfactsImp').Value * (1 + (loRsFaena.Fields('PorcentajeCom').Value / 100)) * lnaivacompra )/(100)
		EndWith
		
		loRsFaena = Null
	EndFunc		
	*===================================================================	
	Function CalcularIVAExentoFaena( loRes, llExentoIva, llImportado, lnaIvaCompra, lnaImpInt)
		*- Calcula el IVA Exento de la Recepción y Ajustes de OC de Faena
		Local loRsFaena
		
		loRsFaena = loRes.GetRs(0)

		With This.oResInfo.GetRs('rsConceptosFijos')
			If !llExentoIva
				.Fields('IvaExento').Value = 0
			Else
				If Vartype(.Fields('cfact').Value) = 'L' or IsNull(.Fields('cfact').Value)
					*-- 31-07-2006. Se Cambia el campo 'cfact' por 'cfactsimp'.
					If !llImportado
						.Fields('IvaExento').Value = (.Fields('cfactsimp').Value * (1 + (loRsFaena.Fields('PorcentajeCom').Value / 100)) * lnaIvaCompra )/(100 + lnaImpInt + lnaIvaCompra)
					Else
						.Fields('IvaExento').Value = (.Fields('cfactsimp').Value * (1 + (loRsFaena.Fields('PorcentajeCom').Value / 100)) * lnaIvaCompra )/(100 + lnaIvaCompra)
					EndIf
				Else
					If !llImportado
						.Fields('IvaExento').Value = (.Fields('cfact').Value * (1 + (loRsFaena.Fields('PorcentajeCom').Value / 100)) * lnaIvaCompra )/(100 + lnaImpInt + lnaIvaCompra)
					Else
						.Fields('IvaExento').Value = (.Fields('cfact').Value * (1 + (loRsFaena.Fields('PorcentajeCom').Value / 100)) * lnaIvaCompra )/(100 + lnaIvaCompra)
					EndIf							
				EndIf
			EndIf 
		EndWith
	EndFunc	
	
	*///////////////////////////////////////////////////////////////////
	*
	*	Funciones internas
	*
	*===================================================================

EndDefine