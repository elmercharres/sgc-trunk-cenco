#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
define class BizFacProv as BizFACCabValorizacion
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = 'FacProv'
	DataServer = 'FAC'
	PrefijoSp  = 'FACProv_'
	CampoIdInterno = 'IdMovP'

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANFacProv_"
	UsaManliba = .T.

	ForzarSubEnt = "FACProvPR,FACProvTotal,FACProvTotProv"	
	
	IdTipoComp = TIPOCOMP_BOLETOPAGO

	UsarBts2004 = .T. 
	Protected Estado
		             
	* Array de nombres de las subentidades POSIBLES
	Protected NomSubEnt[3]
	NomSubEnt[1] = 'FacProvPR'
	NomSubEnt[2] = 'FacProvTotal'
	NomSubEnt[3] = 'FacProvTotProv'
	
	*===================================================================
	Function i_LeerCompleto(lnIdb, lnIdMovP )
	*===================================================================
		*-- retorna XML
		This.LeerCompleto(lnIdb, lnIdMovP)
		Return Iif(This.IsOk, This.Res.Save(), Null)
	EndFunc

	*===================================================================
	Function LeerCompleto(lnIdb, lnIdMovP )
	*===================================================================
		* Devuelve una entidad existente con sus detalles
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		*-- Lee cabecera
	 	This.Leer(lnIdb, lnIdMovP)
		*-- Lee Detalle

		If This.IsOk
			With This.CrearSubEnt(This.NomSubEnt[1])
				If not .LeerN(lnIdb,lnIdMovP)
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf
		
		If This.IsOk
			With This.CrearSubEnt(This.NomSubEnt[2])
				If not .LeerN(This.IdTipoComp, lnIdb, lnIdMovP)
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf
			
		If This.IsOK
			With This.CrearSubEnt(This.NomSubEnt[3])
				If not .LeerN(This.IdTipoComp, lnIdb, lnIdMovP)
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf

		*-- retorna XML
		Return This.IsOk
	Endfunc

	*===================================================================
	Function i_LeerCompletoPartes(lnIdb, lnIdMovP )
	*===================================================================
		* Devuelve una entidad existente con sus detalles
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		*-- Lee cabecera
	 	This.Leer(lnIdb, lnIdMovP)
		*-- Lee Detalle

		If This.IsOk
			With This.CrearSubEnt(This.NomSubEnt[1])
				If not .LeerN(lnIdb,lnIdMovP)
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf
             
		*-- retorna XML
		Return Iif(This.IsOk, This.Res.Save(), Null)
	Endfunc

	*===================================================================
	Function i_NuevoCompleto()
	*===================================================================
		* Devuelve una entidad nueva (en blanco) con sus detalles (estruc.vacia)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		*-- Lee cabecera
		This.Nuevo()
		If This.IsOk
			With This.CrearSubEnt(This.NomSubEnt[1])
				If not .NuevoV()
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf
		If This.IsOk
			With This.CrearSubEnt(This.NomSubEnt[3])
				If not .NuevoV()
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf             
		*-- retorna XML
		Return Iif(This.IsOk, This.Res.Save(), Null)
	Endfunc

	*===================================================================
	Function Nuevo()
	*===================================================================	
		Local ldFechaSvr
		
		ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))

		If This.ProcLeer( , Null) Then
			*-- inserta registro en blanco
			With This.Res.GetRs(This.NomTabla) 
				.AddNew	  && agrega registro en blanco
				.Fields("FhGeneracion").value 	= ldFechaSvr
*	Eliminado por JPR a las 3 de la matina				
*				.Fields("FhImpContable").value 	= ldFechaSvr
				.Fields("Responsable").value	= This.Global.Usuario
				.Fields("Estado").value			= ESTADO_BP_CORRECTO
				.Fields("Emitido").value		= "N"
				.UpdateBatch  && para que no considere modificaciones hasta acá
			Endwith
		EndIf
		Return This.IsOk
	Endfunc

	*===================================================================
	Function ObtenerIdInterno()
	*===================================================================
		Local lors As adodb.recordset
		lors = This.res.getrs(This.nomentidad)

		With This.CrearNuevaEnt('Contador')
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			Else
				*-- Obtiene Nro de MovP
				This.Idb		= lors.Fields("Idb").Value
				This.IdInterno 	= .ObtenerIdMovP(This.Idb)
				If Not .IsOk
					This.Err.SetFrom( .Err, .Err.Value)
				EndIf
			Endif	
		EndWith			
		
		loRs = null
		
		Return This.isOk
	EndFunc


	*=================================================================================
*!*		Function BPCorrectoPreparar(lnIdb, lnIdMov, ;
*!*									lnIdTempDescOc, lnidTempDtoCaja, lnIdTempDescarga,;
*!*									lcXmlDescOc, lcXmlDtoCaja, lcXmlDescarga,;
*!*									lcXmlCtaCte, lcXmlAsiento, llDebitoAjuste)
	Function BPCorrectoPreparar(lnIdb, lnIdMov, lnIdTempND, lcXmlND, lcXmlCtaCteND, lcXmlAsientoND, ;
								lcXmlCtaCte, lcXmlAsiento, llDebitoAjuste)
	*=================================================================================
		Local lcFacturaAjuste, lnPrecioBulto, lnPorcBulto, lcNDGenerar, lcEstadoCtaCte, llNumeracionLegal
		* Si Viene de Ajuste, el estado está en blanco y debe ser ESTADO_BP_CORRECTOAJUSTE
		If Empty(This.Estado)
			This.Estado = ESTADO_BP_CORRECTOAJUSTE
			lcFacturaAjuste = "A"
		Else
			lcFacturaAjuste = "F"
		EndIf
		
		If llDebitoAjuste 
			lcNDGenerar = "A"
		Else
			lcNDGenerar = ""
		EndIf
		
		If This.IsOk
			This.GenerarCursorDescuentosOC()
		EndIf

		If This.IsOk And This.HayDescOc()
			lcNDGenerar = lcNDGenerar + "O"
		EndIf
		If This.IsOk And This.HayDtoCaja()
			lcNDGenerar = lcNDGenerar + "C"
		EndIf

		If This.IsOk And This.HayDescarga(@lnPrecioBulto, @lnPorcBulto)
			lcNDGenerar = lcNDGenerar + "D"
		EndIf

		*!* 
		If This.IsOk and Not Empty(lcNDGenerar) 
			With This.CrearNuevaEnt("NDNCEMP")
				If Not .PrepararND(This.Res, lcNDGenerar, @lcXmlND, @lcXmlCtaCteND, @lcXmlAsientoND, "ARG", lnPrecioBulto, lnPorcBulto)
					This.err.setfrom( .err, .err.value )
				EndIf
				If not Empty(lcXmlND)
					lnIdTempND = .IdTemp
					llNumeracionLegal = .NumeracionLegal
				Else && NO devolvió ninguna nota
					lcNDGenerar = ""
				EndIf
			EndWith
		EndIf
		*!* 

** 01/11/2006 Alejandro Valente paso como parámetro lcNDGenerar para saber si tengo que bloquear el comprobante
		If This.IsOk
*			lcXmlAsiento = This.GenerarXmlAsiento(lcFacturaAjuste)
			lcXmlAsiento = This.GenerarXmlAsiento(lcFacturaAjuste, lcNDGenerar)
		EndIf
		If This.IsOK 
			If Empty(lcNDGenerar) or llNumeracionLegal
				lcEstadoCtaCte = "A"
			Else
				lcEstadoCtaCte = "I"
			EndIf
			lcXmlCtaCte = This.PrepararCtaCte(lcEstadoCtaCte)
		Endif
	
		If Used("Descuentos")
			USE in Descuentos
		EndIf

		Return .T.
		
	EndFunc

	*=================================================================================
	Function BPCorrectoActualizar(lnIdTempND, lcXmlND, lcXmlCtaCteND, lcXmlAsientoND, lcXmlCtaCte, lcXmlAsiento)
	*=================================================================================
		Local lcXml 
		
		lcXml = '' 

		*-- Agregar a la Cuenta Corriente
		If This.IsOk
			With This.CrearNuevaEnt('CtaCte')
				.i_Reemplazar(lcXmlCtaCte)			
				If Not .IsOk
					This.Err.SetFrom( .Err )
				Endif
			EndWith
		EndIf
		*-- Fin Agregar a la Cuenta Corriente
		
		*-- Asiento Contable --*
		IF This.IsOk
			This.InsertarAsiento(lcXmlAsiento)
		ENDIF
		*-- Fin Asiento Contable --*

		If This.IsOk And Not Empty(lnIdTempND)
			With This.CrearNuevaEnt("NDNCEMP")
				lcXml = .ActualizarND(lnIdTempND, lcXmlND, lcXmlCtaCteND, lcXmlAsientoND)
				If not .IsOk
					This.err.setfrom( .err, .err.value )
				EndIf
			EndWith
		EndIf
		
		* Return This.IsOk
		Return Iif(This.IsOk, lcXml, null)
	EndFunc

	*=================================================================================
	Function BPCorrectoEliminarTMP(lnIdTemp)
	*=================================================================================
		If Not Empty(lnIdTemp)
			This.EliminarTmpDebito(lnIdTemp)
		Endif
		Return This.IsOk
	EndFunc


	*=================================================================
	Function EliminarTmpDebito(lnIdTemp)
	*=================================================================
		With This.CrearNuevaEnt("NDNCEMP")
			If .IsOk
				.EliminarManliba(lnIdTemp)
			EndIf
			If Not .IsOk
				This.Err.SetFrom(.err,.err.value)
			EndIf
		EndWith
		
		Return This.IsOk
	EndFunc		

	*=================================================================
	Function HayDescOc()
	*=================================================================
		Local llHayDesc, lnIdConcepto 

		llHayDesc = .F.
		With This.Res.GetRs("TraerTotalValVar")
			If .Recordcount > 0
				.MoveFirst
				DO while Not .Eof And Not llHayDesc
					lnIdConcepto = .Fields("IdConcepto").Value
					Select Descuentos
					Seek lnIdConcepto
					llHayDesc = Found()
					.MoveNext
				EndDo
			EndIf
		EndWith
		Return llHayDesc
	EndFunc

	*=================================================================
	Function HayDtoCaja()
	*=================================================================
		Local llResultado

		With This.Res.GetRs("TraerTotalVal")
			If .RecordCount > 0
				llResultado = Not Empty(.Fields("DTOCAJAIMP").Value)
			Else
				llResultado = .F.
			EndIf
		EndWith
		Return llResultado
	EndFunc

	*=================================================================
	Function HayDescarga(lnPrecioBulto, lnPorcBulto)
	*=================================================================
		Local lnIdp, lnDivision, lnIdEmpresa, lnIdRegion, lnIdb, lcDescarga
		Local loRes
		
		With This.Res.GetRs(This.NomTabla)
			lnIdp		= .Fields("Idp").Value
			lnDivision	= .Fields("Division").Value
			lnIdEmpresa	= .Fields("IdEmpresa").Value
			lnIdRegion	= .Fields("IdRegion").Value
			lnIdb		= .Fields("Idb").Value
		EndWith
		
		lnPrecioBulto = 0
		lnPorcBulto = 0
		lcDescarga = "N"
				
		loRes = This.Global.GetResource()

		If This.IsOk
			This.InvocarOtraApp( loRes, "MNP", "ProvDivCom", "LeerDatosDefault", lnIdp, lnDivision, lnIdEmpresa, lnIdRegion)
		EndIf
		
		If This.IsOk
			With loRes.GetRs("ProvDivCom")
				If .RecordCount > 0
					lcDescarga = .Fields("DescDAIH").Value
				EndIf
			EndWith
		EndIf
		
		If This.IsOk And lcDescarga == "S"
			This.InvocarOtraApp( loRes, "MNL", "CCDeposito", "Leer", lnIdb)
			If This.IsOk
				With loRes.GetRs("CCDeposito")
					If .RecordCount > 0
						If Not IsNull(.fields("ValorBultoDesc").value)
							lnPrecioBulto = .fields("ValorBultoDesc").value
						EndIf
						If Not IsNull(.fields("PorcBultoDesc").value)
							lnPorcBulto = .fields("PorcBultoDesc").value
						EndIf
					EndIf
				EndWith
			EndIf
		EndIf
		
		loRes = Null

		Return ((lcDescarga == "S") And (lnpreciobulto <> 0 or lnporcbulto <> 0))
	EndFunc

	*=================================================================
	Function GenerarXmlAsiento(lcFacturaAjuste, lcNDGenerar)
	*=================================================================
		Local loRs as adodb.Recordset
		Local loRsEmpFijo as adodb.recordset, loRsEmpVar as Adodb.Recordset
		Local loRsProFijo as adodb.recordset, loRsProVar as Adodb.Recordset		
		Local loRsEmpFijoAj as ADODB.Recordset, loRsEmpFijoArtAj as ADODB.Recordset 
		Local loRsProFijoAj as ADODB.Recordset
		Local loRsEmpFijoArt as ADODB.Recordset 
		Local loRsIVA as ADODB.Recordset, loRsPR as ADODB.Recordset, loRsReten as ADODB.Recordset
		LOCAL loRsFacProvArti as ADODB.Recordset
		
		Local lnIdEmpresa, lnIdRegion, lnIdb, lnIdbAdm , lcEstado
		Local lnIdTipoCompDet, lnIdTipoComp
		Local lnFAR, lnImpuestos, lnIVACredFiscal, lnProveedores, lnDebitoProv
		Local lnDiferenciaIVA, lnDifIvaSS, lnTotDifIvaSS, lnIvaExentoSS, lnTotIvaExento
		Local lcCuentaContable
		Local lnIdConcepto
		Local lnTotalSSB, lnFarAjuste, lnSSant, lnSumaSSB
		Local ldFhImpContable, lnIdEmpresa
		Local lcXml, loRes

		* Variables para la estructura de Asientos SAP 
		Local lnNroLinea	&& Variable que indica el nro línea de un determinado asiento contable.
		Local lcTexto 		&& Variable utilizada para informar el campo Texto a SAP.
		Local lcPrefijo			&& Para concatenar con lcCUIT
		Local lcDespuesPrefijo	&& Para concatenar con lcCUIT		
		Local lcCUIT 			&& Variable utilizada para informar el nro de CUIT (Sin último digito) como Cuenta Contable a SAP.
		Local lcAlicuota
		Local lnAlicuota 
		Local lcIndImp		&& Variable que setea las constantes de indicador de impuestos.
		Local lnNroAsiento	&& Variable que indica el nro asiento
		Local lcReferencia, lcTexto, lnCAI, lcMoneda, lnTipoCambio, ldFhConversion, lcCalcBaseImp
		Local lnIdCuentaSap && Cuenta SAP
		Local ldFhDoc && Fecha del Documento
		Local loResOC
		Local lcSector, lcSeccion && Sector-Seccion
		Local lcDC && Débito-Crédito
		Local lcCeco, lcCebe, lcAsignacion 
		Local lcBloqueoPago, lcCondPag, lcViaPago, ldFhValor, IdentRet, ldFhVenc, lcCalcImp
		Local loResProv, lcXmlIdp, lcParamStructIdp
		Local lnTotImpInt 
		Local lcXmlTipoCompDet, lcParamStructTipoCompDet, lcletra
		Local loRsProValIva, lnIvaAjuste, lnTotalIVAB, lnSumaIVAB
		Local LNIVAANT
		LOCAL lcSSBP, lcDivision, lcDenominacion, lcXmlProvDivision
		
		IF VARTYPE(lcNDGenerar) = 'L'
			lcNDGenerar = ''
		EndIf

		* Agregado por Daniel Lacunza el 03/07/2006		
		* Esta variable contador sirve para definir la cuenta proveedor en primer lugar. 
		* --------------------												
		Local lnNroLineaProv		
		* --------------------	
		
		*Agregado por Daniel Lacunza el 27/10/2006
		* Esta variable se agregó por el tema del concepto TASA DE ABASTO, ya que el mismo
		* debe informar como Iva Exento y no con el concepto.
		*-----------------------------------------
		Local lcIdentImp 
		*-----------------------------------------
					
		* Fin Variables SAP
	
		* 06/11/06 para corrección de Asiento no Salda
		Local lnDebe, lnHaber, lnDifAsiento, lnDebeAj, lnHaberAj, lnNroLineaAJ

		If This.IsOk
			loRs 		= This.Res.GetRs(This.NomTabla)
			loRsEmpFijo = This.Res.GetRs("TraerTotalVal")
			loRsProFijo	= This.Res.GetRs("FACProvTotalProvFijo")

			loRsEmpVar	= This.Res.GetRs("TraerTotalValVar")
			loRsProVar	= This.Res.GetRs("FACProvTotalProvVar")
			
			loRsIVA 	= This.Res.GetRs("TraerTotalIva")
			
			lnIdEmpresa = loRs.Fields("IdEmpresa").Value
			lnIdRegion	= loRs.Fields("IdRegion").Value
			
			loRsPR		= This.Res.GetRs("FACProvPR")
			loRsReten 	= This.Res.GetRs("FACProvTotProvReten")
			
			*!* 15/05/2008 LB
			*!* Para agregar el primer Sector/Seccion del BP.
			loRsFacProvArti = This.Res.GetRs("TraerxArtVal")
		EndIf

		If This.IsOk
			lnIdbAdm = This.ObtenerAdminReg(lnIdEmpresa, lnIdRegion)
		EndIf

		If This.IsOk
			ldFhImpContable = This.ObtenerFhImpContable(lnIdbAdm)
			ldFhDoc			= loRs.Fields("FhComprobante").Value
		EndIf

		If This.IsOk
			If loRs.RecordCount > 0 
				loRs.Fields("FhImpContable").Value = ldFhImpContable
			EndIf
		EndIf

		If This.IsOk 
			lnIdTipoCompDet		= loRs.Fields("IdTipoCompDet").Value
			lnIdb				= loRs.Fields("Idb").Value
			lcEstado			= loRs.Fields("Estado").Value 
			lnIdEmpresa			= loRs.Fields("IdEmpresa").Value 
			lnIdTipoComp		= This.IdTipoComp
			lnFAR 				= loRsEmpFijo.Fields("CFactSimpImpBase").Value + ;
									loRsEmpFijo.Fields("ImpIntImpBase").Value + ;
									loRsEmpFijo.Fields("IvaExentoImpBase").Value
			** Para calcular el iva exento
			lnTotIvaExento 		= loRsEmpFijo.Fields("IvaExentoImpBase").Value

			** Para el detalle de Impuestos Internos SAP		
			lnTotImpInt = loRsEmpFijo.Fields("ImpIntImpBase").Value

			If This.IsOk
				If loRsProFijo.Fields("IVAImpBase").Value >= loRsEmpFijo.Fields("IvaExentoImpBase").Value
					lnIVACredFiscal 	= loRsProFijo.Fields("IvaImpBase").Value - ;
											loRsEmpFijo.Fields("IvaExentoImpBase").Value
					lnDiferenciaIVA		= 0
				Else
					lnIVACredFiscal		= loRsEmpFijo.Fields("IvaImpBase").Value - loRsEmpFijo.Fields("IvaExentoImpBase").Value
					lnDiferenciaIVA		= loRsEmpFijo.Fields("IvaImpBase").Value - loRsProFijo.Fields("IvaImpBase").Value
				EndIf
			EndIf
	
			If This.IsOk			
				lnProveedores 		= loRsProFijo.Fields("TotalImpBase").Value 
			EndIf
		EndIf

		* Esta validación se puso temporalmente porque la implementación a SAP va a ser
		* el 01/07/2006, por lo que va a haber asientos que seguirán pasando información
		* a JDEdwards.
	    If DATE() < {^2006-05-01} && Cambiado a 01/05/2006 para Pruebas previas
			If This.IsOk 
				*-- Asiento Contable --*
				WITH This.CrearNuevaEnt("ASCAsiento")
					.AsientoVacio()
					
					If This.IsOk
						This.AscCab(1, lnIdb, lnIdTipoCompDet, lnIdEmpresa, ldFhImpContable)
					EndIf
									
					*-- Detalle de los Asientos Contables --*
					If This.IsOk
						This.AscDet(1, lnIdbAdm, "FAR", "D", lnFAR)
					EndIf

					If This.IsOK and loRsProVar.RecordCount > 0	then
						loRsProVar.MoveFirst 
						DO while Not loRsProVar.EOF			
							lnIdConcepto = loRsProVar.Fields("IdConcepto").Value 
							If This.Es_Impuesto(lnIdConcepto)
								lcCuentaContable = Alltrim(Impuestos.CuentaContable)
								If IsNull(lcCuentaContable) or Empty(lcCuentaContable) then 
									This.Err.SetNew( 147, "No se encuentra cargada la cuenta contable en la tabla de impuestos para alguno de los impuestos seleccionados" ) 
									Exit
								Else
									lnImpuestos =  loRsProVar.Fields("ImporteBase").Value 
									If Impuestos.DestinoImputacion = 'A'
										This.AscDet(1, lnIdbAdm, lcCuentaContable, "D", lnImpuestos)
									Else && Impuestos.DestinoImputacion = 'C' Comisión Faena
										This.AscDet(1, lnIdb, lcCuentaContable, "D", lnImpuestos)
									EndIf
								EndIf
							EndIf
							loRsProVar.MoveNext 
						EndDo
					EndIf

					** Agrega el IVA al Asiento y en caso de haber una diferencia de IVA
					** lo manda a Ganancias, pero si lndiferenciaiva = 0 no se incluye 
					** en el asiento porque está trapeado en ASCDET que no agrega conceptos en cero.
					If This.IsOk
						This.AscDet(1, lnIdbAdm, "IVA CF", "D", lnIVACredFiscal)
					EndIf
					
	*!*					If This.IsOk
	*!*						This.AscDet(1, lnIdbAdm, "AJUSTE CP POSITIVO", "H", lnDiferenciaIVA)
	*!*					EndIf
						
					If This.IsOk
						This.AscDet(1, lnIdbAdm, "PROVEEDORES", "H", lnProveedores)
					EndIf
					
					If This.IsOk
						If This.Estado == ESTADO_BP_CORRECTOAJUSTE

							With This.Res.GetRs("Ajuste")
								If .RecordCount > 0 
									.Fields("FhImpContable").Value = ldFhImpContable
								EndIf
							EndWith

							lnTotalSSB = 0
							lnFarAjuste	= 0
							lnTotDifIvaSS = 0
							lnDebitoProv = 0
							
				
							loRsProFijoAj = This.Res.GetRs("AjusteTotProvVal")
		
							If This.IsOk			
								If loRsProFijoAj.RecordCount > 0
									lnDebitoProv = loRsProFijoAj.Fields("CFactSimpImpBase").Value + ;
													loRsProFijoAj.Fields("ImpIntImpBase").Value 
								EndIf
								If This.IsOk
									This.AscDet(1, lnIdbAdm, "FAR", "D", Abs(lnDebitoProv))
								EndIf
							EndIf
							
							If This.IsOk
								loRsEmpFijoAj = This.Res.GetRs("AjusteTotalVal")
								If loRsEmpFijoAj.RecordCount > 0
									lnFarAjuste = loRsEmpFijoAj.Fields("CFactSimpImpBase").Value + ;
													loRsEmpFijoAj.Fields("ImpIntImpBase").Value 
								EndIf
							EndIf
							
							If This.IsOk	
								loRsEmpFijoArtAj = This.Res.GetRs("AjusteArtiFijo")
								loRsEmpFijoArtAj.Sort = "SS ASC"
								If This.IsOk							
									If loRsEmpFijoArtAj.RecordCount > 0
										loRsEmpFijoArtAj.MoveFirst 
										DO While Not loRsEmpFijoArtAj.Eof
											lnSSant = loRsEmpFijoArtAj.Fields("SS").Value 
											lnSumaSSB = 0
											DO While (Not loRsEmpFijoArtAj.EOF) And (loRsEmpFijoArtAj.Fields("SS").Value = lnSSant)
												lnSumaSSB  = lnSumaSSB  + ;
															loRsEmpFijoArtAj.Fields("CFactSimpImpBase").Value + ;
															loRsEmpFijoArtAj.Fields("ImpIntImpBase").Value 
												loRsEmpFijoArtAj.MoveNext 
											EndDo
											lnSumaSSB = Round(lnSumaSSB,REDONDEO_TOTAL)
											lnTotalSSB = lnTotalSSB + lnSumaSSB
											If loRsEmpFijoArtAj.EOF
												lnSumaSSB = lnSumaSSB + lnFarAjuste - lnTotalSSB
											EndIf
											If lcFacturaAjuste = "F"
												lcCuentaContable = "AJUSTE AUTOMATICO " + Iif(lnSumaSSB > 0,"POSITIVO","NEGATIVO")
											Else && lcFacturaAjuste = "A"
												lcCuentaContable = Iif(lnSumaSSB > 0,"AJUSTE CP NEGATIVO","AJUSTE CP POSITIVO")
											EndIf
											If This.IsOk
												This.AscDet(1, lnIdb, lcCuentaContable, ;
															Iif(lnSumaSSB > 0,"D","H"), Abs(lnSumaSSB), , , ;
															INT(lnSSant / 10) , MOD(lnSSant,10)) 
											EndIf
										EndDo
									EndIf
								EndIf
							EndIf

							If This.IsOk and not Empty(lnDiferenciaIVA)
								loRsEmpFijoArt = This.Res.GetRs("TraerxArtVal")
								loRsEmpFijoArt.Sort = "SS ASC"
								If This.IsOk							
									If loRsEmpFijoArt.RecordCount > 0
										loRsEmpFijoArt.MoveFirst 
										DO While Not loRsEmpFijoArt.Eof
											lnSSant = loRsEmpFijoArt.Fields("SS").Value 
											lnIvaExentoSS = 0
											DO While (Not loRsEmpFijoArt.EOF) And (loRsEmpFijoArt.Fields("SS").Value = lnSSant)
												lnIvaExentoSS = lnIvaExentoSS + loRsEmpFijoArt.Fields("IvaExentoImpBase").Value 
												loRsEmpFijoArt.MoveNext 
											EndDo
											lnIvaExentoSS = Round(lnIvaExentoSS,REDONDEO_TOTAL)
											If lnTotIvaExento > 0
												lnDifIvaSS = Round(lnDiferenciaIva * lnIvaExentoSS / lnTotIvaExento, REDONDEO_TOTAL)
											Else
												lnDifIvaSS = 0
											EndIf
											lnTotDifIvaSS = lnTotDifIvaSS + lnDifIvaSS
											If loRsEmpFijoArt.EOF
												lnDifIvaSS = lnDifIvaSS + lnDiferenciaIVA - lnTotDifIvaSS
											EndIf
											If This.IsOk
												This.AscDet(1, lnIdb, "AJUSTE CP POSITIVO", "H", lnDifIVASS, , , ;
															INT(lnSSant / 10) , MOD(lnSSant,10)) 
											EndIf										
										EndDo
									EndIf
								EndIf
							EndIf						
						EndIf
					EndIf
					
					If This.IsOk
						loRes = this.Global.GetResource()
						loRes.AddCursor ("ASCAsientos", "ASCAsientos")
						loRes.AddCursor ("ASCAsientosDet", "ASCAsientosDet")
						lcXML = loRes.Save()	
						Use in AscAsientos
						Use in AscAsientosDet
						lcXML = .PrepararInsertar(lcXML,.T.)
						If .Err.Value <> 0
							this.Err.SetNew( , .Err.Msg)
						EndIf
					EndIf
				endwith
					*-- Fin Asiento Contable --*
			EndIf
		Else
			* ESTRUCTURA DE ASIENTOS SAP 
			*	AscCabSAP( lnNroAsc, ldFhImpContable, lnIdb, lnIdTipoCompDet, ldFhImpContable, lcReferencia, 
			*				lcTexto, lnCAI, lcMoneda, lnTipoCambio, ldFhConversion)
			*	AscDetSAP( lnNroAsc, lnNroLinea, lnClaveCont, lnIdb, lcAsc, lnIdcuenta, lcSector, lcSeccion, 
			*				lnIdSubCuenta, lcDH, lnImporte, lcTexto, lcCeCo, lcCeBe, lcAsignacion, lcIdentImp, 
			*			lcBaseImponible, CuentaSAP, TipoCtaSAP)
			*	AscCabDetComSAP( lnNroAsc, lnNroLinea, lcCondPag, lcBloqueoPag, lcViaPago, ldFhValor,  
			*				IdentRet,ldFhVenc)
			*	AscCabDetCliSAP( lnNroAsc, lcNomCli, lcLocCli, lcPaisCli, lcTipoDoc, lcNroDoc, lcTipoImp) 
		
			If This.IsOk			
				** Para el detalle de Proveedores SAP
				lnProveedores = loRsProFijo.Fields("TotalImp").Value 

				** Para el detalle de Impuestos Internos SAP		
				lnTotImpInt = loRsEmpFijo.Fields("ImpIntImp").Value
			EndIf			


			If This.IsOk
				* Completo con datos para SAP. Hay que incluir la letra del comprobante
				lcXmlTipoCompDet = This.InvocarOtraAPP( , "MNL", "TipoCompDet", "ListarDocCtaCte")
				If This.IsOk
					lcParamStructTipoCompDet = "IdTipoCompDet I, Descrip C(100), Categoria C(1), ;
													IdTipoComp I, Letra C(1), Descrip3 C(3)"
					With This.Global.GetResource()
						.SetTableDef( 0, , ,"TipoCompDet", lcParamStructTipoCompDet)
						.defaulttabletype = 'C'
						.ReqFormats = 'TS.ATT'
						.Load(lcXmlTipoCompDet)

						If Not .IsOk
							This.Err.SetFrom(.Err, .Err.Value )
						Else
							If Used ('TipoCompDet') 
								Select 'TipoCompDet'
								Locate for IdTipoCompDet = lnIdTipoCompDet
								If Found()
									lcletra = Alltrim(TipoCompDet.Letra)
								EndIf
							EndIf
						EndIf
					EndWith
				EndIf
					
				lcReferencia = Substr(Padl(Alltrim(Str(loRs.Fields("NroComp").Value,13)),13,'0'),1,4) + lcletra + ;
									Substr(Padl(Alltrim(Str(loRs.Fields("NroComp").Value,13)),13,'0'),5,8)

				*//Modificado por Daniel Lacunza el 05/07/2006
				* Se pide que entre la secuencia y la OC no esté separado por '-'
				* --------------------------------------------
				&& lcTexto = IDOCSAP + SGC+SecBP+NroOC
				lcTexto = Iif (lcFacturaAjuste = "A", ; 
								Alltrim(Str(IDOC_SAP_FACTURA_AJUSTE_MANUAL)), ;
								Alltrim(Str(IDOC_SAP_FACTURA_CORRECTA))) + '-' + ;
							'SGC' + RIGHT('00'+ ALLTRIM(Str(IdTipoComp)),2) + ;
									RIGHT('0000'+ ALLTRIM(Str(this.ObtenerCC(loRs.Fields("Idb").Value))),4) + ;
									RIGHT('00000000'+ ALLTRIM(Str(loRs.Fields("IdMovP").Value)),8) 
				* --------------------------------------------					
				
				*//Comentado por Daniel Lacunza el 31/08/2006	
				*Se pidió no informar el NroOC en la cabecera del asiento.							
				*-----------------------------------------------------
*!*					If This.IsOk
*!*						loResOC = This.Global.GetResource()
*!*						&& Número de la Orden de Compra	
*!*						If lors.Fields("EsFaena").Value = "N"
*!*							This.InvocarOtraAPP( loResOC, "COM", "OCCabe", "LeerFac", lors.Fields("IdOc").Value) 	
*!*							If This.IsOk
*!*								With loResOC.GetRs("OCCabe")
*!*									If .RecordCount = 1
*!*										lcTexto = lcTexto + Alltrim(Str(.Fields("Nro").Value))
*!*									Else
*!*										This.Err.SetNew( ,"Error al Obtener el Nro de OC")
*!*									Endif
*!*								Endwith
*!*							EndIf
*!*						Else
*!*						 	This.InvocarOtraAPP( loResOC, "COM", "OCFaena", "Leer", lors.Fields("IdOc").Value)
*!*							If This.IsOk
*!*								With loResOC.GetRs("OCFaena")
*!*									If .RecordCount = 1
*!*										lcTexto = lcTexto + Alltrim(Str(.Fields("Nro").Value))
*!*									Else
*!*										This.Err.SetNew( ,"Error al Obtener el Nro de OC")
*!*									Endif						
*!*								EndWith
*!*							EndIf
*!*						EndIf
*!*						loResOC = Null
*!*						&&
*!*					EndIf
				*-----------------------------------------------------
								
				lnCAI = 0
				lcMoneda = loRs.Fields("IdMonedaComp").Value
				lnTipoCambio = loRs.Fields("ValorConv").Value 
				ldFhConversion = {^1900-01-01} && No se informa	
			EndIf
			
			
			If This.IsOk 
			
				lnNroAsiento = 1
				* Agregado por Daniel Lacunza el 03/07/2006		
				* Defino la cuenta proveedor en primer lugar. 
				* --------------------												
				lnNroLineaProv = 1		
				*lnNroLinea = 1
				lnNroLinea = lnNroLineaProv + 1
				* --------------------					
				
				*-- Asiento Contable --*
				WITH This.CrearNuevaEnt("ASCAsientoSAP")
					.AsientoVacio()
					
				** CABECERA
					If This.IsOk
						This.AscCabSAP( lnNroAsiento, ldFhDoc, lnIdb, lnIdTipoCompDet, ldFhImpContable, lcReferencia, ; 
									lcTexto, lnCAI, lcMoneda, lnTipoCambio, ldFhConversion)
					EndIf
									
				*------------------

				** PROVISION E IVA APERTURADOS POR TIPO DE IVA
					If This.IsOk
						lcTexto = '/'
						lcSector = '/'
						lcSeccion = '/'
						lcDC = "D"
						lcCeco = '/'
						lcCebe = '/'
						*//Modificado por Daniel Lacunza el 04/07/2006
						* Se pidió que el parte de recepción tenga el siguiente formato:
						* 15-XXXX-XXXXXXXX
						*//-------------------------------------------
						*lcAsignacion = Padl(Alltrim(Str(this.ObtenerCC(loRsPR.Fields("IdbPR").Value))),4,'0') +;
										Padl(Alltrim(Str(loRsPR.Fields("IdMovPR").Value)),8,'0') && Nro Parte
						lcAsignacion = ALLTRIM(str(TIPOCOMP_PR))+'-'+Padl(Alltrim(Str(this.ObtenerCC(loRsPR.Fields("IdbPR").Value))),4,'0') +'-'+ ;
										Padl(Alltrim(Str(loRsPR.Fields("IdMovPR").Value)),8,'0') && Nro Parte
						*//-------------------------------------------				
						lcCuentaContable = 'FAR'
						lnIdCuentaSap = 0
						lcCalcBaseImp = '/'
						
						If This.IsOk and loRsIVA.RecordCount > 0
							loRsIVA.MoveFirst 
							DO While Not loRsIVA.EOF 
								This.InsertarAsientoIVA(loRsIVA.Fields("IdImp").Value, ;
									loRsIVA.Fields("Importe").Value,lnNroAsiento,lnNroLinea,lcCuentaContable,;
									lnIdCuentaSap,lnIdb,lcSector,lcSeccion,lcDC,lcTexto, ;
									lcCeco,lcCebe,lcAsignacion,loRsIVA.Fields("IVA").Value,lcCalcBaseImp)

								IF (loRsIVA.Fields("Importe").Value + loRsIVA.Fields("IVA").Value) > 0	
									lnNroLinea = lnNroLinea + 1	
								endif
																						
								loRsIVA.MoveNext			
							EndDo						
						EndIf
					EndIf
				
				** IMPUESTOS INTERNOS (PROVISION)
					If This.IsOk
						lcTexto = "Impuestos Internos"			
						lcSector = '/'
						lcSeccion = '/'
						lcDC = "D"
						lcCeco = '/'
						lcCebe = '/'
						*//Modificado por Daniel Lacunza el 04/07/2006
						* Se pidió que el parte de recepción tenga el siguiente formato:
						* 15-XXXX-XXXXXXXX
						*//-------------------------------------------						
						lcAsignacion = ALLTRIM(STR(TIPOCOMP_PR))+'-'+Padl(Alltrim(Str(this.ObtenerCC(loRsPR.Fields("IdbPR").Value))),4,'0') +'-'+ ;
										Padl(Alltrim(Str(loRsPR.Fields("IdMovPR").Value)),8,'0') && Nro Parte
						*//-------------------------------------------				
						lcCuentaContable = 'FAR'
						lnIdCuentaSap = 0
						lcCalcBaseImp = '/'
						
						This.AscDetSAP( lnNroAsiento, lnNroLinea, 0, lnIdb, lcCuentaContable, ;
															0, lnIdCuentaSap, lcSector, lcSeccion, 0, ;
															lcDC, lnTotImpInt, lcTexto, lcCeCo, lcCeBe, lcAsignacion, ;
															Padl(Alltrim(Str(IDIMPTIPO_IMP_INT_NAC)),4,'0') + ;
															Padl(Alltrim(Str(2)),4,'0'); 
															,lcCalcBaseImp, '','/','O', 0)
						If Not Empty(lnTotImpInt)
							lnNroLinea = lnNroLinea + 1	
						EndIf
					EndIf

				*------------------
					
				** PERCEPCIONES
					lcDC = "D"
					lcTexto = '/'
					lcSector = '/'
					lcSeccion = '/'
					lcCeco = '/'
					lcCebe = '/'
					lcAsignacion = '/' 
					lnIdCuentaSap = 0
					lcCalcBaseImp = 'X'
					
					If This.IsOK and loRsProVar.RecordCount > 0	then
						loRsProVar.MoveFirst 
						DO while Not loRsProVar.EOF			
							lnIdConcepto = loRsProVar.Fields("IdConcepto").Value 
							If This.Es_Impuesto(lnIdConcepto)
								lcCuentaContable = Alltrim(Impuestos.CuentaContable)
								If IsNull(lcCuentaContable) or Empty(lcCuentaContable) then 
									This.Err.SetNew( 147, "No se encuentra cargada la cuenta contable en la tabla de impuestos para alguno de los impuestos seleccionados" ) 
									Exit
								Else
									lnImpuestos =  loRsProVar.Fields("Importe").Value 
									
									*Agregado por Daniel Lacunza el 27/10/2006
									*-----------------------------------------
									lcIdentImp = Padl(Alltrim(Str(lnIdConcepto)),4,'0')+'0000'
									*-----------------------------------------

									*!* Modificado el 09/10/2006 lo que impute a Comisión de Faena tiene que informar
									*!* CeCo y Sector-Sección correspondiente a Carnes.

										*Agregado por Daniel Lacunza el 25/10/2006
										*Caso particular para el concepto "Tasa de Abasto", ya que el mismo
										*debe tener asignado el sector/sección 00 (genérico) 
										*//---------------------------------------													
*!*											If Upper(Alltrim(lcCuentaContable)) = 'COMISION FAENA'
*!*												lcSector = '2'
*!*												lcSeccion = '2'
*!*												lcCeco = 'X'
*!*												lcCalcBaseImp = '/'													
*!*											ELSE 
*!*												If Upper(Alltrim(lcCuentaContable)) = 'IMPUESTOS Y TASAS' OR Upper(Alltrim(lcCuentaContable)) = 'TASA DE ABASTO'
*!*													lcSector = '0'
*!*													lcSeccion = '0'
*!*													lcCeco = 'X'
*!*													lcCalcBaseImp = '/'							
*!*													*Agregado por Daniel Lacunza el 27/10/2006
*!*													*Se pidió particularmente para este caso informar el IVA Exento(AA).
*!*													*-----------------------------------------
*!*													lcIdentImp = Padl(Alltrim(Str(TIPOIMP_IVA_COMPRAS)),4,'0') + Padl(Alltrim(Str(TIPOIMP_IVA_COMPRAS_EX)),4,'0')
*!*													*-----------------------------------------
*!*												Else
*!*													lcSector = '/'
*!*													lcSeccion = '/'
*!*													lcCeco = '/'										
*!*													lcCalcBaseImp = 'X'
*!*												EndIf													
*!*											Endif	

											DO Case												
												Case Inlist(Upper(Alltrim(lcCuentaContable)),'IMPUESTOS Y TASAS','TASA DE ABASTO')
													lcSector = '0'
													lcSeccion = '0'
													lcCeco = 'X'
													lcCalcBaseImp= '/'
													*Agregado por Daniel Lacunza el 27/10/2006
													*Se pidió particularmente para este caso informar el IVA Exento(AA).
													*-----------------------------------------
													lcIdentImp = Padl(Alltrim(Str(TIPOIMP_IVA_COMPRAS)),4,'0') + Padl(Alltrim(Str(TIPOIMP_IVA_COMPRAS_EX)),4,'0')
													*-----------------------------------------
												Case Upper(Alltrim(lcCuentaContable)) = 'YERBA MATE. ESTAMPILLADO'
													lcSector = '1'
													lcSeccion = '1'
													lcCeco = 'X'
													lcIdentImp = Padl(Alltrim(Str(TIPOIMP_IVA_COMPRAS)),4,'0') + Padl(Alltrim(Str(TIPOIMP_IVA_COMPRAS_EX)),4,'0')
													lcCalcBaseImp = '/'																																														
												Otherwise
													lcSector = '/'
													lcSeccion = '/'
													lcCeco = '/'										
													lcCalcBaseImp = 'X'
											EndCase

										*//---------------------------------------									
									
									If Impuestos.DestinoImputacion = 'A'
*!*											This.AscDetSAP( lnNroAsiento, lnNroLinea, 0, lnIdb, lcCuentaContable, ;
*!*																0, lnIdCuentaSap, lcSector, lcSeccion, 0, ;
*!*																lcDC, lnImpuestos, lcTexto, lcCeCo, lcCeBe, lcAsignacion, ;
*!*																Padl(Alltrim(Str(lnIdConcepto)),4,'0')+'0000', lcCalcBaseImp, '','/','O', 0)
															
											This.AscDetSAP( lnNroAsiento, lnNroLinea, 0, lnIdb, lcCuentaContable, ;
															0, lnIdCuentaSap, lcSector, lcSeccion, 0, ;
															lcDC, lnImpuestos, lcTexto, lcCeCo, lcCeBe, lcAsignacion, ;
															lcIdentImp, lcCalcBaseImp, '','/','O', 0)
															
									Else && Impuestos.DestinoImputacion = 'C' Comisión Faena
*!*											This.AscDetSAP( lnNroAsiento, lnNroLinea, 0, lnIdb, lcCuentaContable, ;
*!*																0, lnIdCuentaSap, lcSector, lcSeccion, 0, ;
*!*																lcDC, lnImpuestos, lcTexto, lcCeCo, lcCeBe, lcAsignacion, ;
*!*																Padl(Alltrim(Str(lnIdConcepto)),4,'0')+'0000', lcCalcBaseImp, '','/','O', 0)																
															
											If Upper(Alltrim(lcCuentaContable)) = 'COMISION FAENA'
												lcSector = '2'
												lcSeccion = '2'
												lcCeco = 'X'
												lcCalcBaseImp = '/'			
												lcIdentImp = Padl(Alltrim(Str(TIPOIMP_IVA_COMPRAS)),4,'0') + Padl(Alltrim(Str(TIPOIMP_IVA_COMPRAS_EX)),4,'0')										
												This.AscDetSAP( lnNroAsiento, lnNroLinea, 0, lnIdb, '', ;
																0, CUENTASAP_COMISION_FAENA, lcSector, lcSeccion, 0, ;
																lcDC, lnImpuestos, lcTexto, lcCeCo, lcCeBe, lcAsignacion, ;
																lcIdentImp, lcCalcBaseImp, '','/','O', 0)																
												
											ELSE
												This.AscDetSAP( lnNroAsiento, lnNroLinea, 0, lnIdb, lcCuentaContable, ;
																0, lnIdCuentaSap, lcSector, lcSeccion, 0, ;
																lcDC, lnImpuestos, lcTexto, lcCeCo, lcCeBe, lcAsignacion, ;
																lcIdentImp, lcCalcBaseImp, '','/','O', 0)																
											ENDIF																																	

									EndIf
									If Not Empty(lnImpuestos)
										lnNroLinea = lnNroLinea + 1	
									EndIf
								EndIf
							EndIf
							loRsProVar.MoveNext 
						EndDo
					EndIf

				*------------------

				** PROVEEDORES
					lcDC = "H"
					If Not Empty(loRs.Fields("Cai").Value) 
						*//Modificado por Daniel Lacunza el 29/06/2006
						*Se pidió que el formato de FhVto sea ddmmyyyy.
						*---------------------------------------------
						*lcTexto = Padl(Alltrim(Str(loRs.Fields("Cai").Value,14,0)),14,'0') + ;
									*Padl(Alltrim(Str(Year(loRs.Fields("FhVtoCai").Value))),4,'0')+ ;
									*Padl(Alltrim(Str(Month(loRs.Fields("FhVtoCai").Value))),2,'0')+ ;
									*Padl(Alltrim(Str(Day(loRs.Fields("FhVtoCai").Value))),2,'0')

						lcTexto = Padl(Alltrim(Str(loRs.Fields("Cai").Value,14,0)),14,'0') + ;
									Padl(Alltrim(Str(Day(loRs.Fields("FhVtoCai").Value))),2,'0')+ ;			
									Padl(Alltrim(Str(Month(loRs.Fields("FhVtoCai").Value))),2,'0')+ ;
									Padl(Alltrim(Str(Year(loRs.Fields("FhVtoCai").Value))),4,'0')
						*---------------------------------------------				
						*!* 15/05/2008 LB
						*!* Se Modifica el campo Texto agregando el primer Sector/Sección y la División del Proveedor.

						*!* Obtengo el primer Sector/Seccion
						IF This.IsOk AND loRsFacProvArti.RecordCount > 0
							loRsFacProvArti.Sort = "SS ASC"
							loRsFacProvArti.MoveFirst 
							lcSSBP = loRsFacProvArti.Fields("SS").Value 
						EndIf
						
						*!* Obtengo Division y Denominacion
						IF This.IsOk AND loRs.Fields("Idp").Value <> 0 ;
											AND loRs.Fields("Division").Value <> 0												
							Create Cursor ProvDivision (Idp I, Division I)
							Insert Into ProvDivision Values (loRs.Fields("Idp").Value, loRs.Fields("Division").Value)
							With This.global.getresource()
								.reqformats = "TS.ATT"
								.AddCursor("ProvDivision")
								lcXmlProvDivision = .save()
							EndWith
							USE in ProvDivision
							lcXmlProvDivision = This.InvocarOtraAPP( , "MNP", "ProvDiv", "ListarDesc", lcXmlProvDivision, "ProvDivision")
							If This.IsOk
								lcParamStructIdp = "Idp I, Division I, RazonSocial C(50), Denominacion C(50), CodigoProv I"
								loResProv = This.Global.GetResource()
								With loResProv
									.SetTableDef( 0, , ,"ProvDiv", lcParamStructIdp)
									.defaulttabletype = 'C'
									.ReqFormats = 'TS.ATT'
									.Load(lcXmlProvDivision)

									If Not loResProv.IsOk
										This.Err.SetFrom(.Err, .Err.Value )
									Else
										 lcDivision = ProvDiv.Division
										 lcDenominacion = ProvDiv.Denominacion
									EndIf
								EndWith
							EndIf
						ENDIF
						
						IF This.IsOk
						*!* El campo lcTexto = CAI(14) + FhVtoCAI(8) + Blancos(6) + "-" + Sector/Seccion(2)+ "-" + 
						*!*						Division(2) + Blanco(1) + Denominacion(15)
							lcTexto = lcTexto + REPLICATE(" ",6) + "-" +  ;
										PADL(ALLTRIM(IIF(VARTYPE(lcSSBP)='N',STR(lcSSBP),'00')),2,'0') + "-" + ;
										PADL(ALLTRIM(IIF(VARTYPE(lcDivision)='N', STR(lcDivision), '00')),2,'0') + REPLICATE(" ",1) + ;
										IIF(VARTYPE(lcDenominacion)='C', SUBSTR(LTRIM(lcDenominacion),1,15), REPLICATE(" ",15))
										
						ENDIF
						*!* Fin 15/05/2008 LB
						*---------------------------------------------				
					ELSE
						* 30/04/2009 - 20090414_ERS-Express_FAC_Aforo - Pasquini M. AT - INICIO
						*lcTexto = '/'
						
						*!* Obtengo el primer Sector/Seccion
						IF This.IsOk AND loRsFacProvArti.RecordCount > 0
							loRsFacProvArti.Sort = "SS ASC"
							loRsFacProvArti.MoveFirst 
							lcSSBP = loRsFacProvArti.Fields("SS").Value 
						EndIf
						
						*!* Obtengo Division y Denominacion
						IF This.IsOk AND loRs.Fields("Idp").Value <> 0 ;
											AND loRs.Fields("Division").Value <> 0												
							Create Cursor ProvDivision (Idp I, Division I)
							Insert Into ProvDivision Values (loRs.Fields("Idp").Value, loRs.Fields("Division").Value)
							With This.global.getresource()
								.reqformats = "TS.ATT"
								.AddCursor("ProvDivision")
								lcXmlProvDivision = .save()
							EndWith
							USE in ProvDivision
							lcXmlProvDivision = This.InvocarOtraAPP( , "MNP", "ProvDiv", "ListarDesc", lcXmlProvDivision, "ProvDivision")
							If This.IsOk
								lcParamStructIdp = "Idp I, Division I, RazonSocial C(50), Denominacion C(50), CodigoProv I"
								loResProv = This.Global.GetResource()
								With loResProv
									.SetTableDef( 0, , ,"ProvDiv", lcParamStructIdp)
									.defaulttabletype = 'C'
									.ReqFormats = 'TS.ATT'
									.Load(lcXmlProvDivision)

									If Not loResProv.IsOk
										This.Err.SetFrom(.Err, .Err.Value )
									Else
										 lcDivision = ProvDiv.Division
										 lcDenominacion = ProvDiv.Denominacion
									EndIf
								EndWith
							EndIf
						ENDIF
						
						IF This.IsOk
						*!* El campo lcTexto = CAI(14) + FhVtoCAI(8) + Blancos(6) + "-" + Sector/Seccion(2)+ "-" + 
						*!*						Division(2) + Blanco(1) + Denominacion(15)
							lcTexto = 	REPLICATE(" ",6) + "-" +  ;
										PADL(ALLTRIM(IIF(VARTYPE(lcSSBP)='N',STR(lcSSBP),'00')),2,'0') + "-" + ;
										PADL(ALLTRIM(IIF(VARTYPE(lcDivision)='N', STR(lcDivision), '00')),2,'0') + REPLICATE(" ",1) + ;
										IIF(VARTYPE(lcDenominacion)='C', SUBSTR(LTRIM(lcDenominacion),1,15), REPLICATE(" ",15))
										
						ENDIF
						* 30/04/2009 - 20090414_ERS-Express_FAC_Aforo - Pasquini M. AT - FIN
					EndIf
					
					lcSector = '/'
					lcSeccion = '/'
					lcCeco = '/'
					lcCebe = '/'
					*//Modificado por Daniel Lacunza el 28/06/2006
					*//Se pidió formatear la división a 4 digitos
					*lcAsignacion = Alltrim(Str(loRs.Fields("Division").Value)) && Division del Proveedor 
					lcAsignacion = RIGHT('0000'+Alltrim(Str(loRs.Fields("Division").Value)),4) && Division del Proveedor 
					lcCuit  = ''
					
					** Cuit del Proveedor 
					Create Cursor Idp (Idp I)
					Insert Into Idp Values (lors.Fields("Idp").Value)
					With This.global.getresource()
						.reqformats = "TS.ATT"
						.AddCursor("Idp")
						lcXmlIdp = .save()
					EndWith
					USE in Idp
					lcXmlIdp = This.InvocarOtraAPP( , "MNP", "Prov", "ListarCuitRsocProv", lcXmlIdp, "Idp")
					If This.IsOk
						lcParamStructIdp = "Idp I, CUIT c(13), Razon C(50)"
						loResProv = This.Global.GetResource()
						With loResProv
							.SetTableDef( 0, , ,"ProvCuitRSoc", lcParamStructIdp)
							.defaulttabletype = 'C'
							.ReqFormats = 'TS.ATT'
							.Load(lcXmlIdp)

							If Not loResProv.IsOk
								This.Err.SetFrom(.Err, .Err.Value )
							Else
								lcCuit = ProvCuitRSoc.Cuit
							EndIf
						EndWith
					EndIf
					
					lcCuit = Substr(Strtran(lcCuit,'-',''),1,10)
					loResProv = null
					** Fin Cuit del Proveedor 

					lcCuentaContable = ""
					lnIdCuentaSap = 0
					lcCalcBaseImp = '/'
					
					** AscCabDetComSAP
					*lcBloqueoPago = Iif(lcFacturaAjuste <> "A", '/', 'G')
					** 01/11/2006 Alejandro Valente Si genero nota tengo que bloquear el comprobante
					If Empty(lcNdGenerar)
						lcBloqueoPago = '/'
					Else
						lcBloqueoPago = 'G'
					EndIf
					
					lcCondPag = Right('0000' + Alltrim(Str(loRs.Fields("PeriEntregaOp").Value + loRs.Fields("DiasFinancieros").Value)),4)
					lcViaPago = '/'
					ldFhValor = {^1900-01-01}
					IdentRet = '' && se concatenan las retenciones
					ldFhVenc = Iif((ldFhImpContable - Ttod(loRs.Fields("FhUltRecepcion").Value)) > 5, ;
										ldFhImpContable, Ttod(loRs.Fields("FhUltRecepcion").Value))
					lcCalcImp = '/'
					**

					If This.IsOk
						This.AscDetSAP( lnNroAsiento, lnNroLineaProv, 0, lnIdb, lcCuit, ;
										0, lnIdCuentaSap, lcSector, lcSeccion, 0, ;
										lcDC, lnProveedores, lcTexto, lcCeCo, lcCeBe, lcAsignacion, ;
										'/', lcCalcBaseImp, lcCuit,'/','P', 0)

				** RETENCIONES						
						If This.IsOk and loRsReten.RecordCount > 0
							loRsReten.MoveFirst 
							DO While Not loRsReten.EOF 
								IdentRet = IdentRet + Iif(IdentRet == '', '','_') + ;
											Padl(Alltrim(Str(loRsReten.Fields("IdImpTipo").Value)),4,'0') + ;
											Padl(Alltrim(Str(loRsReten.Fields("IdImp").Value)),4,'0')
								loRsReten.MoveNext 
							EndDo						
						EndIf	
						
						* Modificado el 04/12/2006 Se graba el resto de datos aunque no tenga retenciones.
		
						If IdentRet == ''
								IdentRet = '/'
						EndIf
						
						If This.IsOk	
							This.AscCabDetComSAP( lnNroAsiento, lnNroLineaProv, lcCondPag, lcBloqueoPago, lcViaPago, ;
												ldFhValor, IdentRet, ldFhVenc, lcCalcImp)
						EndIf
						
						*If Not Empty(lnProveedores)
						*	lnNroLinea = lnNroLinea + 1	
						*EndIf
					EndIf

				*------------------
					If This.IsOk
						If This.Estado == ESTADO_BP_CORRECTOAJUSTE

							With This.Res.GetRs("Ajuste")
								If .RecordCount > 0 
									.Fields("FhImpContable").Value = ldFhImpContable
								EndIf
							EndWith

							lnTotalSSB = 0
							lnTotalIVAB = 0
							lnFarAjuste	= 0
							lnIvaAjuste = 0

							loRsProFijoAj = This.Res.GetRs("AjusteTotProvVal")
							loRsProValIva = This.Res.GetRs("AjusteTotProvIva")
							
				** CUENTA CONTROL		
							lcDC = "" 
							lcTexto = '/'	
							lcSector = '/'
							lcSeccion = '/'
							lcCeco = '/'
							lcCebe = '/'
							*//Modificado por Daniel Lacunza el 04/07/2006
							* Se pidió que el parte de recepción tenga el siguiente formato:
							* 15-XXXX-XXXXXXXX
							*//-------------------------------------------							
							lcAsignacion = ALLTRIM(STR(TIPOCOMP_PR))+'-'+Padl(Alltrim(Str(this.ObtenerCC(loRsPR.Fields("IdbPR").Value))),4,'0') +'-'+ ;
											Padl(Alltrim(Str(loRsPR.Fields("IdMovPR").Value)),8,'0') && Nro Parte 
							*//-------------------------------------------				
							lcCuentaContable = ""
							lnIdCuentaSap = CUENTASAP_CTA_CONTROL
							lcCalcBaseImp = '/'

							If This.IsOk and loRsProValIva.RecordCount > 0
								loRsProValIva.MoveFirst 
								Do While Not loRsProValIva.EOF 
									
									lcDC = Iif (((loRsProValIva.Fields("Importe").Value) + ;
													(loRsProValIva.Fields("IVA").Value)) < 0, "D", "H")  
			
									If (Abs(loRsProValIva.Fields("Importe").Value) + Abs(loRsProValIva.Fields("IVA").Value)) > 0	
												
										This.InsertarAsientoIVA(loRsProValIva.Fields("IdImp").Value, ;
											Abs(loRsProValIva.Fields("Importe").Value),lnNroAsiento,lnNroLinea,lcCuentaContable,;
											lnIdCuentaSap,lnIdb,lcSector,lcSeccion,lcDC,lcTexto, ;
											lcCeco,lcCebe,lcAsignacion,Abs(loRsProValIva.Fields("IVA").Value),lcCalcBaseImp)
				
										lnNroLinea = lnNroLinea + 1	
									EndIf
																							
									loRsProValIva.MoveNext			
								EndDo						
							EndIf

				** IMPUESTOS INTERNOS (CUENTA CONTROL)
							If This.IsOk
								
								lnTotImpInt = 0
								
								If loRsProFijoAj.RecordCount > 0
									lnTotImpInt = loRsProFijoAj.Fields("ImpIntImp").Value && Impuestos Internos
								EndIf
								
								lcDC = "D"
								lcTexto = "Impuestos Internos"
								lcSector = '/'
								lcSeccion = '/'
								lcCeco = '/'
								lcCebe = '/'
								*//Modificado por Daniel Lacunza el 04/07/2006
								* Se pidió que el parte de recepción tenga el siguiente formato:
								* 15-XXXX-XXXXXXXX
								*//-------------------------------------------								
								lcAsignacion = ALLTRIM(STR(TIPOCOMP_PR))+'-'+Padl(Alltrim(Str(this.ObtenerCC(loRsPR.Fields("IdbPR").Value))),4,'0') +'-'+ ;
												Padl(Alltrim(Str(loRsPR.Fields("IdMovPR").Value)),8,'0') && Nro Parte
								*//-------------------------------------------																				
								lcCuentaContable = ""
								lnIdCuentaSap = CUENTASAP_CTA_CONTROL
								lcCalcBaseImp = '/'

								If This.IsOk and Abs(lnTotImpInt) <> 0
									This.AscDetSAP( lnNroAsiento, lnNroLinea, 0, lnIdb, lcCuentaContable, ;
									0, lnIdCuentaSap, lcSector, lcSeccion, 0, ;
									lcDC, Abs(lnTotImpInt), lcTexto, lcCeCo, lcCeBe, lcAsignacion, ;
									Padl(Alltrim(Str(IDIMPTIPO_IMP_INT_NAC)),4,'0') + ;
									Padl(Alltrim(Str(2)),4,'0');
									, lcCalcBaseImp, '','/','O', 0)
									
									lnNroLinea = lnNroLinea + 1	
								EndIf
							EndIf

				*------------------

							If This.IsOk
								
								lnFarAjuste = 0
								lnTotImpInt = 0
								lnIvaAjuste = 0
								
								loRsEmpFijoAj = This.Res.GetRs("AjusteTotalVal")
								If loRsEmpFijoAj.RecordCount > 0
									lnFarAjuste = loRsEmpFijoAj.Fields("CFactSimpImp").Value 
									lnTotImpInt = loRsEmpFijoAj.Fields("ImpIntImp").Value 
									lnIvaAjuste = loRsEmpFijoAj.Fields("IvaImp").Value
								EndIf
							EndIf
							
				** AJUSTE AL BP
							If This.IsOk	

								lcDC = ""
								lcTexto = "/"	
								lcSector = '/'
								lcSeccion = '/'
								lcCeco = 'X'
								lcCebe = '/'
								lcAsignacion = '/'
								lcCuentaContable = "/"
								lnIdCuentaSap = CUENTASAP_AJUSTE_BP
								lcCalcBaseImp = '/'

								loRsEmpFijoArtAj = This.Res.GetRs("AjusteArtiFijo")
								loRsEmpFijoArtAj.Sort = "SS ASC"

								If This.IsOk							
									If loRsEmpFijoArtAj.RecordCount > 0
										* Si tiene ajuste automatico se actualiza el texto de la cabecera con el IDOC SAP
										* que corresponde 
										If lcFacturaAjuste = "F"
											Replace Texto with Alltrim(Str(IDOC_SAP_FACTURA_AJUSTE_AUTOM)) + ;
												Substr(Texto,4,50) ;
											 In AscAsientoCab
										EndIf
																			
										loRsEmpFijoArtAj.MoveFirst 
										DO While Not loRsEmpFijoArtAj.Eof
											lnSSant	 = loRsEmpFijoArtAj.Fields("SS").Value 
											lnIVAant = loRsEmpFijoArtAj.Fields("IdImpIva").Value
											lnSumaSSB = 0
											lnSumaIVAB = 0
											DO While (Not loRsEmpFijoArtAj.EOF) And ;
														(loRsEmpFijoArtAj.Fields("SS").Value = lnSSant) And ;
														(loRsEmpFijoArtAj.Fields("IdImpIva").Value = lnIVAant) 							
												lnSumaSSB  = lnSumaSSB  + ;
															loRsEmpFijoArtAj.Fields("CFactSimpImp").Value 
												lnSumaIVAB = lnSumaIVAB + ;
															loRsEmpFijoArtAj.Fields("IvaImp").Value 											
												loRsEmpFijoArtAj.MoveNext 
											EndDo
											lnSumaSSB = Round(lnSumaSSB,REDONDEO_TOTAL)
											lnSumaIVAB = Round(lnSumaIVAB,REDONDEO_TOTAL)
											
											lnTotalSSB = lnTotalSSB + lnSumaSSB
											lnTotalIVAB = lnTotalIVAB + lnSumaIVAB
											
											If loRsEmpFijoArtAj.EOF
												lnSumaSSB = lnSumaSSB + lnFarAjuste - lnTotalSSB
												lnSumaIVAB = lnSumaIVAB + lnIvaAjuste - lnTotalIVAB 
											EndIf

											If This.IsOk
												lcSector = Alltrim(Str(INT(lnSSant / 10)))
												lcSeccion = Alltrim(Str(MOD(lnSSant,10)))

												If Not Empty(lcSector) and Not Empty(lcSeccion) and ;
													Not Empty(lnSumaSSB + lnSumaIVAB)

														lcDC = Iif((lnSumaSSB +  lnSumaIVAB) > 0,"D","H")
														
														This.InsertarAsientoIVA(lnIVAant, ;
															Abs(lnSumaSSB),lnNroAsiento,;
															lnNroLinea,lcCuentaContable,lnIdCuentaSap,;
															lnIdb,lcSector,lcSeccion,lcDC,lcTexto, ;
															lcCeco,lcCebe,lcAsignacion, ;
															Abs(lnSumaIVAB), lcCalcBaseImp)

														lnNroLinea = lnNroLinea + 1	
												EndIf
											EndIf
										EndDo
									EndIf
								EndIf
								loRsEmpFijoArtAj = Null
							EndIf

				** IMPUESTOS INTERNOS (AJUSTE AL BP)
							If This.IsOk and Not Empty(lnTotImpInt)
								lnTotalSSB = 0
								lcDC = ""
								lcTexto = "Impuestos Internos"	
								lcSector = '/'
								lcSeccion = '/'
								lcCeco = 'X'
								lcCebe = '/'
								lcAsignacion = '/'
								lcCuentaContable = "/"
								lnIdCuentaSap = CUENTASAP_AJUSTE_BP
								lcCalcBaseImp = '/'

								loRsEmpFijoArtAj = This.Res.GetRs("AjusteArtiFijo")
								loRsEmpFijoArtAj.Sort = "SS ASC"

								If loRsEmpFijoArtAj.RecordCount > 0
									loRsEmpFijoArtAj.MoveFirst 
									Do While Not loRsEmpFijoArtAj.Eof			
										lnSSant	 = loRsEmpFijoArtAj.Fields("SS").Value 
										lnSumaSSB = 0
										DO While (Not loRsEmpFijoArtAj.EOF) And ;
													(loRsEmpFijoArtAj.Fields("SS").Value = lnSSant)
											lnSumaSSB  = lnSumaSSB  + ;
														loRsEmpFijoArtAj.Fields("ImpIntImp").Value 
											loRsEmpFijoArtAj.MoveNext 
										EndDo
										lnSumaSSB = Round(lnSumaSSB,REDONDEO_TOTAL)			
										lnTotalSSB = lnTotalSSB + lnSumaSSB
																
										If loRsEmpFijoArtAj.EOF
											lnSumaSSB = lnSumaSSB + lnTotImpInt - lnTotalSSB
										EndIf

										If This.IsOk
											lcSector = Alltrim(Str(INT(lnSSant / 10)))
											lcSeccion = Alltrim(Str(MOD(lnSSant,10)))

											If Not Empty(lcSector) and Not Empty(lcSeccion) and ;
												Not Empty(lnSumaSSB)

													lcDC = Iif((lnSumaSSB) > 0,"D","H")

													This.AscDetSAP( lnNroAsiento, lnNroLinea, 0, lnIdb, ;
														lcCuentaContable, 0, lnIdCuentaSap, lcSector, lcSeccion, 0, ;
														lcDC, Abs(lnSumaSSB), lcTexto, lcCeCo, lcCeBe, lcAsignacion, ;
														Padl(Alltrim(Str(IDIMPTIPO_IMP_INT_NAC)),4,'0') + ;
														Padl(Alltrim(Str(2)),4,'0');
														, lcCalcBaseImp, '','/','O', 0)

													lnNroLinea = lnNroLinea + 1	
											EndIf
										EndIf	
									EndDo
								EndIf								
							EndIf
							
						EndIf
					EndIf

			*------------------		
			* Modificado el 06/11/2006 Por problemas con el Asiento no Salda.
			* La diferencia se envia a la cuenta "Ajuste cuadratura compras - Dif. precios".
			* Solo para diferencias menores a la definida por parametro.

					If This.IsOk
						Select ASCAsientoDet
						
						Sum Importe + DatIVA All For DH == 'D' To lnDebe   
						Sum Importe + DatIVA All For DH == 'H' To lnHaber
						
						If lnDebe <> lnHaber
							
							* Buscar límite de Diferencias en Asientos
							If This.IsOk
								With This.CrearNuevaEnt("ParametrosImp")
									lnDifAsiento = Val(.ObtenerParam(7))
									If NOT .IsOk
										This.Err.Setfrom( .err, .err.value )
									EndIf
								EndWith
							EndIf
						
							* Solo si la diferencia es menor o igual al límite establecido
							If Abs(lnDebe - lnHaber) <= lnDifAsiento
							
								* Buscar si ya tiene ajuste 
								Locate for IdCuentaSAP = CUENTASAP_AJUSTE_BP and Texto = "/"
								
								If Found()
									* Si existe un ajuste mayor al límite le aplica la diferencia
									Locate for IdCuentaSAP = CUENTASAP_AJUSTE_BP and Texto = "/" ;
													and Importe > lnDifAsiento
									If Found()
										lnNroLineaAJ = ASCAsientoDet.NroLinea
										
										Sum Importe For DH == 'D' and NroLinea = lnNroLineaAJ To lnDebeAj 
										Sum Importe For DH == 'H' and NroLinea = lnNroLineaAJ To lnHaberAj
										
										Replace DH With Iif((lnDebe - lnDebeAj) > (lnHaber - lnHaberAj), 'H', 'D') ;
											Importe with Abs((lnDebe - lnDebeAj) - (lnHaber - lnHaberAj)) ; 
											For NroLinea = lnNroLineaAJ
										
									Else
										* Si no existe un ajuste mayor al límite
										Locate for IdCuentaSAP = CUENTASAP_AJUSTE_BP and Texto = "/" ;
														and Importe <= lnDifAsiento
														
										If Found()
											lnNroLineaAJ = ASCAsientoDet.NroLinea

											Sum Importe + DatIVA For DH == 'D' and NroLinea = lnNroLineaAJ To lnDebeAj 
											Sum Importe + DatIVA For DH == 'H' and NroLinea = lnNroLineaAJ To lnHaberAj
											
											Replace DH With Iif((lnDebe - lnDebeAj) > (lnHaber - lnHaberAj), 'H', 'D') ;
												Importe with Abs((lnDebe - lnDebeAj) - (lnHaber - lnHaberAj)) ;
												DatIva with 0 ;
												IdentImp With Padl(Alltrim(Str(TIPOIMP_IVA_COMPRAS)),4,'0') + ;
															Padl(Alltrim(Str(TIPOIMP_IVA_COMPRAS_EX)),4,'0') ;
												For NroLinea = lnNroLineaAJ
										EndIf
									EndIf
									
								Else
									* Se inserta el Ajuste 
									lcDC = Iif (lnDebe > lnHaber, 'H', 'D')
									lcTexto = "/"	
									lcSector = '0'
									lcSeccion = '0'
									lcCeco = 'X'
									lcCebe = '/'
									lcAsignacion = '/'
									lcCuentaContable = "/"
									lnIdCuentaSap = CUENTASAP_AJUSTE_BP
									lcCalcBaseImp = '/'
								
									This.AscDetSAP( lnNroAsiento, lnNroLinea, 0, lnIdb, ;
														lcCuentaContable, 0, lnIdCuentaSap, lcSector, lcSeccion, 0, ;
														lcDC, Abs(lnDebe - lnHaber), lcTexto, lcCeCo, lcCeBe, lcAsignacion, ;
														Padl(Alltrim(Str(TIPOIMP_IVA_COMPRAS)),4,'0') + ;
														Padl(Alltrim(Str(TIPOIMP_IVA_COMPRAS_EX)),4,'0') ;
														, lcCalcBaseImp, '','/','O', 0) 
														
									lnNroLinea = lnNroLinea + 1	
								
								
								EndIf
							EndIf	
						Endif
					EndIf
			*------------------

					If This.IsOk
						** PrepararInsertar(llDevolverDSADO, llUsarInterAreaAuto)
						** Traer TS.ATT y sin Interarea

						lcXML = .PrepararInsertar()

						If .Err.Value <> 0
							this.Err.SetNew( , .Err.Msg)
						EndIf
					EndIf	
					*-- Fin Asiento Contable --*
				EndWith
			EndIf
			
		EndIf
		
		loRs 				= null
		loRsEmpFijo 		= null
		loRsProFijo			= null
		loRsEmpVar			= null
		loRsProVar			= null
		loRsEmpFijoAj		= null
		loRsEmpFijoArtAj	= null
		loRsProFijoAj 		= null
		loRsEmpFijoArt		= null
		loRes				= null
		loRsIVA				= null
		loRsPR				= null
		loRsReten			= null
		loRsProValIva		= null
		loRsFacProvArti 	= null
		
		Return Iif(This.IsOk, lcXML, null)
	EndFunc

	* //////////////////////////////////////////////////////////////////
	*===================================================================	
	Procedure InsertarAsientoIVA(tnIdImp,tnImporte,tnNroAsiento,tnNroLinea,tcCuentaContable,tnIdCuentaSap,tnIdbAdm,tcSector,tcSeccion,tcDC,tcTexto, tcCeco, tcCebe, tcAsignacion, tnIVA, tcCalcBaseImp)
	*===================================================================	

		Local lcIndImp
		
		lcIndImp = Padl(Alltrim(Str(TIPOIMP_IVA_COMPRAS)),4,'0') + Padl(Alltrim(Str(tnIdImp)),4,'0')
					 	
		This.AscDetSAP(tnNroAsiento, tnNroLinea, 0, ;
				tnIdbAdm,tcCuentaContable,0,tnIdCuentaSap, tcSector, tcSeccion,0, tcDC, ;
				tnImporte, tcTexto, tcCeco, tcCebe, tcAsignacion, lcIndImp, tcCalcBaseImp, '','/','O',tnIVA)		

	EndProc
	*===================================================================	
	* //////////////////////////////////////////////////////////////////	

	*===================================================================	
	*	Function InsertarAsiento(lcXml, lnIdMov)
	Function InsertarAsiento(lcXml)
	*===================================================================	
		* Esta validación se puso temporalmente porque la implementación a SAP va a ser
		* el 01/07/2006, por lo que va a haber asientos que seguirán pasando información
		* a JDEdwards.
		If DATE() < {^2006-05-01} && Cambiado a 01/05/2006 para Pruebas previas
			With This.CrearNuevaEnt("ASCAsiento") 
	*			.InsertarAsientos(lcXML, lnIdMov)
				.InsertarAsientos(lcXML)
				If Not .IsOk
					This.Err.SetFrom( .err, .err.value)
				Endif
			EndWith
		Else
			With This.CrearNuevaEnt("ASCAsientoSAP") 
				.InsertarAsientos(lcXML)
				If Not .IsOk
					This.Err.SetFrom( .err, .err.value)
				Endif
			EndWith
		EndIf
		Return This.IsOk
	EndFunc

	*===================================================================
	Function PrepararCtaCte(lcEstadoCtaCte)
	*===================================================================
		Local lcXmlCtaCte 
		Local loRsCab as adodb.recordset, loRsCtaCte as adodb.recordset
		Local loRsPR as adodb.recordset, loRsReemp as ADODB.Recordset
		Local loRsCabTot as adodb.recordset, loRes
		Local lnCC, lcCC, lnIdNro

		If This.IsOk
			loRsCab = This.Res.GetRs(This.NomTabla)
			loRsCabTot = This.Res.GetRs('Facprovtotalprovfijo')
		Endif

		If This.IsOk
			This.InvocarOtraApp( This.Res, "MNL", "CC", "LeerxIdb", loRsCab.Fields("Idb").Value)
			If This.IsOk
				With This.Res.GetRs("CC")
					If .RecordCount > 0
						lnCC = .Fields("CC").Value
					Else
						This.Err.SetNew( 180, "No se puede obtener el CC" )
					Endif
				EndWith
			Endif
		EndIf

		If This.isOk
			With This.CrearNuevaEnt('CtaCte')
				lcXmlCtaCte = .i_CrearCursoresReemp()			
				If Not .IsOk
					This.Err.SetFrom( .Err )
				EndIf
				If This.IsOk
					lnIdNro = .ObtenerIdInterno()
			
					*--26/11 
					If Not .IsOk
						This.Err.SetFrom( .Err )
					EndIf
							
				EndIf
			EndWith
		EndIf	
			
		
		If This.IsOk
			This.XmltoRes(lcxmlCtaCte)
			loRsCtaCte = This.Res.GetRs("CtaCte")	
			With loRsCtaCte
				.AddNew
				.Fields("IdNro").value			= lnIdNro
				.Fields("IdEmpresa").value		= loRsCab.Fields("IdEmpresa").Value 
				.Fields("IdRegion").value 		= loRsCab.Fields("IdRegion").Value 
				.Fields("IdP").value 			= loRsCab.Fields("IdP").Value 
				.Fields("Division").value 		= loRsCab.Fields("Division").Value 
				.Fields("Estado").value 		= lcEstadoCtaCte
				.Fields("CC").value 			= lnCC
				.Fields("IdTipoCompInt").value 	= This.IdTipoComp 
				.Fields("IdbCompInt").value 	= loRsCab.Fields("Idb").Value 
				.Fields("IdMovInt").value 		= loRsCab.Fields("IdMovP").Value 
*				Cambio fecha de Generacion para que guarde en el campo la fecha de ultima recepcion
*				.Fields("FhGener").value 		= loRsCab.Fields("FhGeneracion").Value 
				.Fields("FhGener").value 		= loRsCab.Fields("FhUltRecepcion").Value 
*				Fin modificacion -> Andy 06/12/2002
				.Fields("IdTipoCompExt").value 	= loRsCab.Fields("IdTipoCompDet").Value 
				.Fields("NroCompExt").value 	= loRsCab.Fields("NroComp").Value
				.Fields("FhVto").value 			= loRsCab.Fields("FhVtoBoleto").Value 
				.Fields("FhImpCont").value 		= loRsCab.Fields("FhImpContable").Value 
				.Fields("Moneda").value 		= loRsCab.Fields("IdMonedaComp").Value
				.Fields("CoefMoneda").value 	= loRsCab.Fields("ValorConv").Value
				.Fields("MontoMonedaOrigen").value= (-1) * loRsCabTot.Fields("TotalImp").Value 
				.Fields("MontoActual").value 	= (-1) * loRsCabTot.Fields("TotalImpBase").Value 
				.Fields("MontoNeto").value 		= (-1) * loRsCabTot.Fields("CFactSimpImpBase").Value 
				.Fields("Impuestos").value 		= (-1) * (loRsCabTot.Fields("TotalImpBase").Value - loRsCabTot.Fields("CFactSimpImpBase").Value)
				.Fields("MontoBruto").value 	= (-1) * loRsCabTot.Fields("TotalImpBase").Value 
			EndWith
		Endif

		If This.IsOk
			loRsPR 		= This.Res.GetRs(This.NomSubEnt[1])
			loRsReemp 	= This.Res.GetRs("CtaCteReemp")

			If loRsPR.RecordCount > 0
				loRsPR.MoveFirst 
				DO while Not loRsPR.EOF
					loRsReemp.AddNew
					loRsReemp.Fields("IdNro").value			= lnIdNro
					loRsReemp.Fields("IdTipoCompReem").Value= TIPOCOMP_PR
					loRsReemp.Fields("IdMovReem").Value 	= loRsPR.Fields("IdMovPR").Value 
					loRsReemp.Fields("IdbCompReem").Value 	= loRsPR.Fields("IdbPR").Value 
					loRsReemp.Fields("FhReem").Value 		= loRsCab.Fields("FhImpContable").Value 
					loRsPR.MoveNext
				EndDo
			EndIf
		Endif

		loRsCab 	= null
		loRsCtaCte 	= null
		loRsPR 		= null
		loRsReemp 	= null
		loRsCabTot 	= null
		
		Return Iif(This.IsOk, This.Res.Save("CtaCte,CtaCteReemp"), null)
	
	EndFunc

	*===================================================================	
	Function ObtenerXMLPartes(lcNombreCursor, lnIdb, lnIdMovP)
	*===================================================================	
		Local lcXml
		With This.CrearSubEnt(This.NomSubEnt[1])  && FACProv
			If not .LeerN(lnIdb, lnIdMovP)
				This.Err.SetFrom( .Err )
			EndIf
			If .IsOK
				lcXml = .GenerarXMLPartes(lcNombreCursor)
				If Not .IsOk
					This.Err.SetFrom( .Err)
				EndIf
			EndIf
		EndWith
		Return Iif(This.IsOk, lcXml, Null)
	EndFunc

	*===================================================================
	Function BuscarUBPxArt(lcXml, lcTag) 
	*===================================================================
		* Devuelve una lista XML de registros de Boletos de Pago 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistar("BuscarUBPxArt",lcXml, lcTag) 
			Return This.res.Save() 
		EndIf 
		Return Iif(This.isok, '', Null) 
	EndFunc 

	*===================================================================
	Function i_ModificarFhVto(lnTipoComp, lnIdb, lnIdMovComp, ldFhVto)
	*===================================================================
		* Actualiza la fecha de vencimiento
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.ProcEjecutar("ModificarFhVto",lnTipoComp, lnIdb, lnIdMovComp, ldFhVto)
		Return Iif( This.IsOk, '', Null )	
	EndFunc
	
	*===================================================================
	Function i_ListarConceptos()
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistar("ListarConceptos")
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc

	*===================================================================
	Function i_ListarXCompNro(lnIdp, lnDivision, lnTipoCompDet,lnNroComp)
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistarex("ListarXCompNro",lnIdp, lnDivision, lnTipoCompDet, lnNroComp)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc

	*===================================================================
	Function i_TraerxDocProv(lnIdp,lnDivision,lcTipoCompDet,lnNroCompDet)
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistar("TraerxDocProv",lnIdp,lnDivision,lcTipoCompDet,lnNroCompDet)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc

	*===================================================================
	Function i_ListarxCod(lnIdb,lnIdMovP,lnEmpresa, lnRegion)
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistar("ListarxCod", lnIdb, lnIdMovP, lnEmpresa, lnRegion)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc

	*===================================================================
	Function i_ListarxFechaGen(ldFhGenerDesde,ldFhGenerHasta,lnIdbEmpresa,lnIdRegion)
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistarEx("ListarxFechaGen",ldFhGenerDesde,ldFhGenerHasta,lnIdbEmpresa,lnIdRegion)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc
	
	*===================================================================
	Function i_ListarxFechaVto(lnIdbEmpresa,lnIdRegion,ldFhDesdeVto,ldFhHastaVto,cEstado1,cEstado2,cEstado3)
	*===================================================================
		If This.proclistarEx("ListarxFechaVto",lnIdbEmpresa,lnIdRegion,ldFhDesdeVto,ldFhHastaVto,cEstado1,cEstado2,cEstado3)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc
	
	*===================================================================
	Function i_ListarxDocProv(lnIdbEmpresa,lnIdRegion,lcTipoDoc,lnNroDoc,cEstado1,cEstado2,cEstado3)	
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistarEx("ListarxDocProv",lnIdbEmpresa,lnIdRegion,lcTipoDoc,lnNroDoc,cEstado1,cEstado2,cEstado3)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc

	*===================================================================
	Function i_ListarxOc(lnNroOc,lnIdbEmpresa,lnIdRegion)
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistar("ListarxOc",lnNroOc,lnIdbEmpresa,lnIdRegion)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc

	*===================================================================
	Function i_ListarxCCFechaGen(lnIdCC,ldFechaDesde,ldFechaHasta,lnEmpresa, lnRegion)
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistarEx("ListarxCCFechaGen",lnIdCC,ldFechaDesde,ldFechaHasta,lnEmpresa, lnRegion)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc
	
	*===================================================================
	Function i_ListarxEstadoFecha(lcEstado, lfDesdeEstado, lfHastaEstado, lnEmpresa, lnRegion)
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistarEx("ListarxEstadoFecha",lcEstado, lfDesdeEstado, lfHastaEstado, lnEmpresa, lnRegion)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc
	
	*===================================================================
	Function i_ListarxPendAcep(lnEmpresa,lnRegion,lnIdb)
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistarEx("ListarxPendAcep",lnEmpresa,lnRegion,lnIdb)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc

	*===================================================================
	Function i_ListarxPendConf(lnEmpresa,lnRegion,lnIdb)
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local ldFechaSvr
		ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))
		ldFechaSvr = ldFechaSvr - 2
		If This.proclistarEx("ListarxPendConf",lnEmpresa,lnRegion,lnIdb,ldFechaSvr)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc

	*===================================================================
	Function i_ListarxProvDivFhGen(lnEmpresa, lnRegion, lnProveedor, lnDivision, lfDesdeProv, lfHastaProv)
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistarEx("ListarxProvDivFhGen",lnEmpresa, lnRegion, lnProveedor, lnDivision, lfDesdeProv, lfHastaProv)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc

	*===================================================================
	Function i_ListarxProvDivFhImp(lnEmpresa,lnRegion,lnIdb,lnIdp,lnDivision,ldFechaDesde,ldFechaHasta) 
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistarEx("ListarxProvDivFhImp",lnEmpresa,lnRegion,lnIdb,lnIdp,lnDivision,ldFechaDesde,ldFechaHasta) 
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc

	*===================================================================	
	Function EliminarReempCtaCte(lnIdb,lnIdMovP)
	*===================================================================
		If This.IsOk
			With This.CrearNuevaEnt('CtaCte')
				If Not .IsOk
					This.Err.SetFrom( .Err, .Err.Value)
				EndIf
				If .IsOk
					.i_EliminarReemp(TIPOCOMP_BOLETOPAGO, lnIdb, lnIdMovP)
					If Not .IsOk
						This.Err.SetFrom( .err, .err.value )
					Endif
				Endif														
			EndWith
		EndIf
		Return This.IsOk
	EndFunc

	*===================================================================
	Function CambiarEstadoPendienteConfirmacion(lnIdb, lnIdMovP, lcTS)
	*===================================================================
		Return This.CambiarEstado(lnIdb, lnIdMovP, lcTS, 'N')
	EndFunc 

	*===================================================================
	Function CambiarEstadoCorrectaManual(lnIdb, lnIdMovP, lcTS, ldFhImpContable, ldFhVtoBP, liDiasFinancieros, liPeriEntregaOp)
	*===================================================================
		Return This.CambiarEstadoFecha(lnIdb, lnIdMovP, lcTS, 'M', ldFhImpContable, ldFhVtoBP, liDiasFinancieros, liPeriEntregaOp)
	EndFunc 

	*===================================================================
	Function CambiarEstadoPendienteAceptacion(lnIdb, lnIdMovP, lcTS)
	*===================================================================
		Return This.CambiarEstado(lnIdb, lnIdMovP, lcTS, 'E')
	EndFunc 

	*===================================================================
	Function CambiarEstadoAnulada(lnIdb, lnIdMovP, lcTS)
	*===================================================================
		Return This.CambiarEstado(lnIdb, lnIdMovP, lcTS, 'A')
	EndFunc 

	*===================================================================
	Function i_CambiarEstadoImpreso(lnIdb, lnIdMovP, lcTS)
	*===================================================================
		Return This.CambiarEstado(lnIdb, lnIdMovP, lcTS, 'I')
	EndFunc 

	*===================================================================
	Function CambiarEstado(lnIdb, lnIdMovP, lcTS, lcEstado)
	*===================================================================
		If Not This.ProcEjecutar( "CambiarEstado", lnIdb, lnIdMovP, lcTS, lcEstado)
			This.Err.SetNew( 4, 'No se pudo cambiar el estado de la Factura')
		EndIf
		Return Iif(This.IsOk, '', Null)
	EndFunc	
	
	*===================================================================
	Function i_CambiarEstadoEmitido(lnIdb, lnIdMovP, lcEstado)
	*===================================================================
		If Not This.ProcEjecutar( "CambiarEmitido", lnIdb, lnIdMovP, lcEstado)
			This.Err.SetNew( 182, 'No se pudo cambiar el estado de la Factura')
		EndIf
		Return Iif(This.IsOk, '', Null)
	EndFunc	

	*===================================================================
	Function CambiarEstadoFecha(lnIdb, lnIdMovP, lcTS, lcEstado, ldFhImpContable, ldFhVtoBP, liDiasFinancieros, liPeriEntregaOp)
	*===================================================================
		If Not This.ProcEjecutar( "CambiarEstadoFecha", lnIdb, lnIdMovP, lcTS, lcEstado, ldFhImpContable, ldFhVtoBP, liDiasFinancieros, liPeriEntregaOp)
			This.Err.SetNew( 4, 'No se pudo cambiar el estado de la Factura')
		EndIf
		Return Iif(This.IsOk, '', Null)
	EndFunc	

	*===================================================================
	Function i_CambiarEstado(lnIdb,lnIdMovP,cEstado)
		Return This.InvocarT( "t_CambiarEstado", lnIdb,lnIdMovP,cEstado)
	EndFunc 

	*===================================================================	
	Function t_CambiarEstado(lnIdb,lnIdMovP,cEstado)
		If Not This.ProcEjecutar( "CambiarEstado" ,lnIdb,lnIdMovP,cEstado)
			This.Err.SetNew( 4,'No se pudo cambiar el estado de la Factura')
		EndIf

		Return Iif(This.IsOk, '', Null)
	EndFunc	
	*===================================================================	


	*===================================================================
	Function i_Anular(lnIdb, lnIdMovP, lcTS, lcEstado)
	*===================================================================
		Local lcXmlPartes

		If This.IsOk
			With This.CrearSubEnt("FacProvPR")
				If .IsOk
					.LeerN(lnIdb, lnIdMovP)
					If Not .IsOk
						This.Err.SetFrom( .err, .err.value )
					EndIf
				Endif
				If .IsOk
					lcXmlPartes = .GenerarXMLPartes("Partes")
					If Not .IsOk
						This.Err.SetFrom(.err)
					EndIf
				Endif
			EndWith
		Endif

		If This.IsOk
			This.InvocarT( "t_Anular", lnIdb ,lnIdMovP, lcTS, lcXmlPartes ,"Partes", lcEstado)
		EndIf
		
		lcXmlPartes = Null
		
		Return Iif(This.IsOk,'',null)
	
	EndFunc 


	*===================================================================	
	Function t_Anular(lnIdb, lnIdMovP, lcTS, lcXml, lcTagXml, lcEstado)
	*===================================================================	

		If This.IsOK
			This.CambiarEstadoAnulada(lnIdb, lnIdMovP, lcTS)
		Endif
		If This.IsOk
			This.InvocarOtraApp( , "SGL", "Recepcion", "AnularEstadoFac", lcXml, lcTagXml)
		ENDIF
		
		*!*	Grabo el BP anulado en el log
		If This.IsOK
			If This.IsOk
				This.InsertarLogAnulados(TIPOCOMP_BOLETOPAGO, lnIdb, lnIdMovP, lcEstado)
			Endif
		ENDIF
		
		Return Iif(This.IsOk, '', Null)
	EndFunc	

	*===================================================================
	Function i_AnularCorrecta(lnIdEmpresa, lnIdRegion, lnIdb, lnIdTipoCompDet, lnIdMovP, lnNroComp, lcTS, lcEstado, ldFhImpContable)
	*===================================================================
		Local lcXmlPartes
		Local LCXMLNOTASREL

		If This.IsOk
			With This.CrearSubEnt("FacProvPR")
				If .IsOk
					.LeerN(lnIdb, lnIdMovP)
					If Not .IsOk
						This.Err.SetFrom( .err, .err.value )
					EndIf
				Endif
				If .IsOk
					lcXmlPartes = .GenerarXMLPartes("Partes")
					If Not .IsOk
						This.Err.SetFrom(.err)
					EndIf
				Endif
			EndWith
		Endif

		* Llamo al servicio que me trae las Notas relacionadas al BP en un Xml
		
		If This.IsOk
			myresRel = This.Global.GetResource()
			myresRel.DefaultTableType = "C"
			myresRel.ReqFormats = 'TS.ATT'
			With This.CrearNuevaEnt("Nota", myresRel)
				**29/10/08 SCJ: Cambiamos por un nuevo servicio que busque el BP por secuencia
				*lcXmlNotasRel = .i_ListarxNroAsoc( lnIdEmpresa, lnIdRegion, null,null , TIPOCOMP_BOLETOPAGO, 0, lnNroComp, NULL, NULL )
				lcXmlNotasRel = .i_ListarxSecuencia(16,lnIdb,lnIdMovP)
				If Not .IsOk
					This.Err.SetFrom( .Err )
				EndIf
			EndWith
		Endif

		If This.IsOk
			This.InvocarT( "t_AnularCorrecta", lnIdEmpresa, lnIdRegion, lnIdb , lnIdTipoCompDet, lnIdMovP, lnNroComp, lcTS, lcXmlPartes , "Partes", lcEstado, ldFhImpContable, lcXmlNotasRel)
		EndIf
		
		lcXmlPartes = Null
		
		Return Iif(This.IsOk,'',null)
	
	EndFunc 

	*===================================================================	
	Function t_AnularCorrecta(lnIdEmpresa, lnIdRegion, lnIdb, lnIdTipoCompDet, lnIdMovP, lnNroComp, lcTS, lcXml, lcTagXml, lcEstado, ldFhImpContable, lcXmlNotasRel)
	*04/06/2013 ERS 2774  Leonardo Ranieli, Baufest Declaración de Variables: LnEstado
	*===================================================================	
		Local lcXml
		Local lcPrefijoSp, lcReqFormats , cXml1
		LOCAL ldFechaSvr
		Local Lnestado

		*!*	04/12/2006 Alejandro Valente
		*!*	Anulación de BP Correctos / Correctos con Ajuste
		This.AnularBP(lnIdEmpresa, lnIdRegion, lnIdb, lnIdTipoCompDet, lnIdMovP, lnNroComp, lcTS, lcXml, lcTagXml, lcEstado, ldFhImpContable,lcXmlNotasRel)
		If This.IsOk
			IF This.IsOk
*				IF lcEstado = 'M'
					myresRel = This.Global.GetResource()
					myresRel.DefaultTableType = "C"
					myresRel.ReqFormats = 'TS.ATT'

					If This.IsOk and Not Empty(lcXmlNotasRel) 
						myresRel.SetTableDef(0, , , "FacNdNc", ;
							"Idb I, IdNota I, IdTipoComp I, TipoNota I, TS c(24), Estado c(1)")
						myresRel.Load(lcXmlNotasRel)
						
					EndIf

					myresRel = null

					** Llamo al Servicio que anula las notas, se agrega el campo Estado Ale.
					If This.IsOk
						lnEstado = 'S'
						SELECT FacNdNc
						
						Scan
							With This.CrearNuevaEnt("Nota")
						
								.i_AnularNota(FacNdNc.Idb, FacNdNc.IdNota, FacNdNc.IdTipoComp, ldFhImpContable, FacNdNc.TS, FacNdNc.TipoNota)
								If Not .IsOk
									This.Err.SetFrom( .Err )
								Else
								*!*	Grabo la Nota anulada en el log
									This.InsertarLogAnulados(FacNdNc.IdTipoComp, FacNdNc.Idb, FacNdNc.IdNota,FacNdNc.Estado)
								ENDIF
							
								If This.IsOk
									This.i_CambiarEstadoASC(FacNdNc.Idb, FacNdNc.TipoNota, FacNdNc.IdNota,lnEstado)
								ENDIF
														
							Endwith
						Endscan
					EndIf
				*Endif
			Endif
		ENDIF
		
		*!*	Grabo el BP anulado en el log
		If This.IsOK
			If This.IsOk
				This.InsertarLogAnulados(TIPOCOMP_BOLETOPAGO, lnIdb, lnIdMovP, lcEstado)
			Endif
		Endif

		Return Iif(This.IsOk, '', Null)
	EndFunc	

	*===================================================================
	Function InsertarLogAnulados(tnIdTipoComp, tnIdb, tnIdMov, lcEstado)
	*===================================================================
	* Grabo el Log de Comprobantes Anulados
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.ProcEjecutar( "InsertarLogAnulados", tnIdTipoComp, tnIdb, tnIdMov, lcEstado)
		
		Return Iif(This.IsOk, '', Null) 
	
	EndFunc


	*===================================================================
	Function i_RPTListarBoleto(lnEmpresa,lnRegion,lnSeleccion,lnTipoImp,lnRango,lcEstado,lcUsuario,;
							  lnCC,ldDesde,ldHasta,lnProv,lnDivision,lnTipo,lnDocumento,lnCC,lnIdMov)
		*-- Servicio q invoca datos para Reporte de Boletos
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("RPTListarBoleto",lnEmpresa,lnRegion,lnSeleccion,lnTipoImp,lnRango,;
												lcEstado,lcUsuario,lnCC,ldDesde,ldHasta,lnProv,;
												lnDivision,lnTipo,lnDocumento,lnCC,lnIdMov)
			Return This.Res.Save()
		EndIf
		Return null
	EndFunc
	*===================================================================	

	*===================================================================
	Function i_ListarxIdbIdMov(lcXml, lcXmlTag)
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistar( "ListarxIdbIdMov", lcXml, lcXmlTag)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	Endfunc

	*===================================================================
	Function i_ListarxPr(IdbPr, IdMovPr)
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistar( "ListarxPr", IdbPr, IdMovPr)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	Endfunc

	*===================================================================
	Function i_Percepciones(lIdEmpresa, lIdOrden, lPeriodo, lcXml, lcxmltag)
	*===================================================================
		Local ldFechadesde, ldFechahasta, lcSetDate , lcCentury
		
		lcCentury =	Set("century")
		lcSetDate = Set("DATE")
		Set Date to DMY
		ldFechadesde = Ctod("01/" + Left(lPeriodo,2) + "/" + Right(lPeriodo,4))
		ldFechahasta = (Gomonth(ldFechadesde,1) - 1)
		
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.proclistarex( "Percepciones", lIdEmpresa, lIdOrden, ldFechadesde, ldFechahasta, lcXml, lcxmltag)
		Set Date to &lcSetDate
		Set Century &lcCentury

		Return Iif(This.isok, This.res.Save(), Null)
	Endfunc
	*===================================================================
	Function i_RPTListarRetenciones(lxUpdaGram,lcXMLTag)
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistar( "RPTListarRetenciones", lxUpdaGram,lcXMLTag)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc
	*--------------------------------------------------------------------------
	*===================================================================
	Function i_RPTListarCompProv(lxProv,lcTAGProv,lnIdEmpresa,lnIdRegion,ldGDesde,ldGHasta,lnDetalle)
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistarEx( "RPTListarCompProv",lxProv,lcTAGProv,lnIdEmpresa,lnIdRegion,ldGDesde,ldGHasta,lnDetalle)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc
	*--------------------------------------------------------------------------
	*===================================================================
	Function i_RPTListarDeudProv(lxProv,lcTAGProv,lnIdEmpresa,lnIdRegion,ldGHasta,lnDetalle, lnCC)
	*===================================================================
		*-- 27/12/2006 Agregado del parametro CC,Gabriel Gonzalez
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		*-- Agranda el TimeOut a 5 minutos
		This.Global.DefaultTimeOut = 300
		If This.ProcListarEx( "RPTListarDeudProv",lxProv,lcTAGProv,lnIdEmpresa,lnIdRegion,ldGHasta,lnDetalle, lnCC)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc

*!*		*===================================================================
*!*		Function i_ModificarNroComp(lcXml)
*!*		*===================================================================
*!*			If This.XmlToRes(lcXml)
*!*				This.ProcModificar()
*!*			EndIf
*!*			Return Iif(This.isok, '', Null)
*!*		EndFunc

	*===================================================================
	Function i_ModificarNroComp(lcXml, lcCtaCteTs, lcRPTs, lnIdMovPR, llActualizaSGL) 
	*===================================================================
		Local loRs As adodb.recordset 
		Local lnIdb, lnIdMovP, lnNroComp , lcResult 
		Local ldFhComprobante
		LOCAL lnIdEmpresa, lnIdRegion, lnIdTipoCompDet
		
		This.XmlToRes(lcXml)
		
		If This.IsOk
			*-- obtengo datos .... 
			loRs = This.Res.GetRs(This.NomTabla)
			If loRs.RecordCount = 0
				This.Err.SetNew( , "No hay registros")
			Else
				lnIdb 		 	= loRs.Fields("Idb").Value 
				lnIdMovP		= loRs.Fields("IdMovP").Value 
				lnNroComp 		= loRs.Fields("NroComp").Value 
				ldFhComprobante = loRs.Fields("FhComprobante").Value 
				*!* Modif. Diego Piña - 20/11/2006
				*!* Motivo: Chequea que el comprobante no haya sido enviado a SAP.
				lnIdEmpresa		= loRs.Fields("IdEmpresa").Value
				lnIdRegion		= loRs.Fields("IdRegion").Value
				lnIdTipoCompDet	= loRs.Fields("IdTipoCompDet").Value
				*!* FIN PIÑA
			Endif
		ENDIF

		*!* Modif. Diego Piña - 20/11/2006
		*!* Motivo: Chequea que el comprobante no haya sido enviado a SAP.
		*!* Modif. Diego Piña - 25/04/2007
		*!* Motivo: Deja de chequear si el comprobante fue enviado a SAP.
*!*			With This.CrearNuevaEnt('SAPCompEnvioProvCab')
*!*				If Not .IsOk
*!*					This.Err.SetFrom( .Err, .Err.Value)
*!*				Else
*!*					IF .ComprobanteEnviado(lnIdEmpresa, lnIdRegion, lnIdb , lnIdMovP, lnIdTipoCompDet) = ''
					lcResult = This.InvocarT("t_ModificarNroComp", lcXml, lnIdb, lnIdMovP, lnNroComp, ldFhComprobante, lcCtaCteTs, lcRPTs, lnIdMovPR, llActualizaSGL) 
*!*					ELSE
*!*						This.Err.SetFrom( .Err, .Err.Value)
*!*					EndIf
*!*				Endif	
*!*			EndWith		
		*!* FIN PIÑA
			
*!*			*-- invoca al componente transaccional y retorna
*!*			If This.IsOk 
*!*				lcResult = This.InvocarT("t_ModificarNroComp", lcXml, lnIdb, lnIdMovP, lnNroComp, ldFhComprobante, lcCtaCteTs, lcRPTs, lnIdMovPR, llActualizaSGL) 
*!*			EndIf 
		
		loRs = 		null 
		
		
		Return Iif(This.IsOk, lcResult, Null)
	EndFunc

	*===================================================================
	Function t_ModificarNroComp( lcXml, lnIdb, lnIdMovP, lnNroComp, ldFhComprobante, lcCtaCteTs, lcRPTs, lnIdMovPR, llActualizaSGL) 
	*===================================================================
		* Modifica la entidad cuyos datos (no updategram) se especifican
		* (un solo registro)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		If This.XmlToRes(lcXml)
			This.ProcModificar()
		ENDIF
		
		*-- actualizo la CtaCte
		If This.IsOk and !Empty(lcCtaCteTs) 
			With This.CrearNuevaEnt('CtaCte')
				.i_ActualizarNroCompExt(TIPOCOMP_BOLETOPAGO, lnIdb, lnIdMovP, lnNroComp, lcCtaCteTs) 
				If Not .IsOk
					This.Err.SetFrom( .Err )
				ENDIF
*!*					IF This.IsOk
*!*						.i_ActualizarNroCompExt(15, lnIdb, lnIdMovPR, lnNroComp, "") 
*!*						If Not .IsOk
*!*							This.Err.SetFrom( .Err )
*!*						ENDIF
*!*					ENDIF
			EndWith
		EndIf

		*-- actualizo en SGL
		If This.IsOk and llActualizaSGL
			This.InvocarOtraAPP( , "SGL", "RecepProv", "CambiarDocProv", lnIdb, lnIdMovPR, lnNroComp, ldFhComprobante, lcRPTs)
		ENDIF
		
		Return Iif(This.IsOk, '', Null)
	Endfunc

*!*		*===================================================================
*!*		Function i_ModificarNroComp( lcXml)
*!*		*===================================================================
*!*			* Modifica la entidad cuyos datos (no updategram) se especifican
*!*			* (un solo registro)
*!*			*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*			*-- prepara datos y subentidades
*!*			If This.XmlToRes( lcXml)
*!*				This.PrepararSubEnt()
*!*			EndIf 
*!*			*-- valida
*!*			If This.IsOk 
*!*				This.Validar( beTipoValModi)
*!*			EndIf 
*!*			*-- prepara para guardar (insercion en temp.)
*!*			If This.IsOk 
*!*				This.PrepGuardar( beTipoValModi)
*!*			EndIf 
*!*			*-- si corresponde genera mensaje para BizTalk del evento actual
*!*			If This.IsOk and This.AutoGenerarMsgBts
*!*				This.GenerarMsgBtsFromTables( lcXml, "Upsert", "U")
*!*			EndIf
*!*			*-- Solo si esta grabando en tablas temporales ...
*!*			If This.IsOk And This.UsaManliba
*!*				*-- Prepara para grabar en tablas temporales ...
*!*				This.PrepGuardarMAN(beTipoValModi)
*!*				*-- Llamo al insertar de detalles en Manliba ...
*!*				If This.IsOk
*!*					This.ModificarTmp()
*!*				EndIf
*!*			EndIf
*!*			*-- invoca al componente transaccional y retorna
*!*			If This.IsOk 
*!*				lcResult = This.InvocarT("t_ModificarNroComp", lcXml)
*!*			EndIf 
*!*			*-- Elimina las tablas de Manliba .... para no dejar basura aunqie triga error
*!*			If This.UsaManliba
*!*				This.EliminarTmp()
*!*			EndIf
*!*			
*!*			Return Iif(This.IsOk, lcResult, Null)
*!*		EndFunc

*!*		*===================================================================
*!*		Function t_ModificarNroComp( lcXml)
*!*		*===================================================================
*!*			* Modifica la entidad cuyos datos (no updategram) se especifican
*!*			* (un solo registro)
*!*			*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*			Local lcRet
*!*			
*!*			lcRet = Null
*!*			
*!*			*-- prepara datos y subentidades
*!*			If This.XmlToRes( lcXml)
*!*				This.PrepararSubEnt()
*!*			EndIf 
*!*			*-- revalida
*!*			If This.IsOk 
*!*				This.Revalidar( beTipoValModi)
*!*			EndIf 
*!*			*-- realiza la accion
*!*			If This.IsOk 
*!*				If This.UsaManliba
*!*					lcRet = This.ModificarReal()
*!*					If This.IsOk
*!*						This.PostModificarReal()
*!*					EndIf
*!*				Else
*!*					lcRet = This.Modificar()
*!*				EndIf
*!*			EndIf 
*!*			
*!*			Return lcRet
*!*		Endfunc

	*===================================================================
	Function CrearCursorSAPModificar() 
		Return this.i_CrearCursorSAPModificar() 
	EndFunc
	*===================================================================

	*===================================================================
	Function i_CrearCursorSAPModificar() 
	*===================================================================
	* Crea el cursor para Modificar 
		Local loRes, lcXml 

		*!* Modificado 21/09/2006 Log de errores de proceso
		*!* Se agrego el campo NumeroSAP
		*-- Se modifico la estructura de la fecha Gabriel Gonzalez
*!*			Create Cursor CurFacturasModificar( ; 
*!*				Idb I,;
*!*				IdMovP I,;
*!*				NroComp N(15,0),;
*!*				FhGeneracion T,;
*!*				FhImpContable T,;
*!*				FhVtoBoleto T,;
*!*				NumeroSAP C(18);   
*!*				)

		Create Cursor CurFacturasModificar( ; 
			Idb 		  I,;
			IdMovP 		  I,;
			NroComp 	  N(15,0),;
			FhGeneracion  C(10),;
			FhImpContable C(10),;
			FhVtoBoleto   C(10),;
			NumeroSAP     C(18);   
			)


		loRes = This.Global.GetResource()
		loRes.SetReqFormats("DS.ADO")
 		loRes.AddCursor ("CurFacturasModificar", "FacProvModificar") 

		lcXml = loRes.Save()

		Use In CurFacturasModificar 

		loRes = Null 
		
		Return lcXml 
	EndFunc 

	*================================================================
	Function SAPModificar(lcXml, lcOrigen) 
	*===================================================================
		*- Modifico Facturas de la Interfaz de SAP 

		Local loRs As adodb.recordset

		Local lcRet

		lcRet = Null

		This.NomTabla = 'FacProvModificar' 

		*-- prepara datos y subentidades
*!*			If This.XmlToRes( lcXml)
		If This.IsOk 
			This.XmlToRes( lcXml) 
		EndIf 
*!*				This.PrepararSubEnt()
*!*			EndIf 

		*-- revalida
		If This.IsOk 
			This.Revalidar( beTipoValInse)
		EndIf 

		If This.IsOk 
			loRs = This.Res.GetRs(This.NomTabla) 
		EndIf 

		*-- realiza la accion
*!*			If This.IsOk
		If This.IsOk And loRs.RecordCount > 0
			loRs.MoveFirst
			Do While Not loRs.Eof
				* lcRet = This.ProcModificar() 
				lcRet =	This.ProcEjecutarRet("SAPModificar", loRs.Fields("Idb").Value,; 
																loRs.Fields("IdMovP").Value,; 
																loRs.Fields("NroComp").Value,; 
																loRs.Fields("FhGeneracion").Value,; 
																loRs.Fields("FhImpContable").Value,; 
																loRs.Fields("FhVtoBoleto").Value; 
																) 
				* loRsCab.Fields("MontoPendiente").Value && Nro. de parámetro 9. No es posible enviarlo, 
				* por lo que le pego el MontoOriginal, que es el mismo valor 
				If Not This.IsOk
					*!* Modificado 22/09/2006 Log de errores de proceso
					If This.err.value = 2 && Registro Inexistente
						*This.err.Reset
						This.Err.SetFrom( This.Err, This.Err.value)
						With This.CrearNuevaEnt('SAPCtaCte') 
							.CargarErrorLogProceso(loRs.Fields("NumeroSAP").Value, ;
													"Registro Inexistente para Modificar en FACdFacturasTerceros", ;
													 "D", lcOrigen,null,null,null,null,32) 
							If Not .IsOk
								This.Err.SetFrom( .Err )
								Exit
							Endif
						EndWith
					Else 
						This.Err.SetFrom( This.Err, This.Err.value)
						With This.CrearNuevaEnt('SAPCtaCte') 
							.CargarErrorLogProceso(loRs.Fields("NumeroSAP").Value, ;
													"Función = BizFacProv.SAPModificar \ " + This.err.Msg, ;
													 "T", lcOrigen,null,null,null,null,3) 
							If Not .IsOk
								This.Err.SetFrom( .Err )
								Exit
							Endif
						EndWith
						Exit
					EndIf			
				Endif
				loRs.MoveNext
			Enddo

*!*				*-- itera invocando al mismo método en las Subentidades 
*!*				If This.IsOk and This.SubEntCount > 0
*!*					For Each loSubEnt In This.SubEnt
*!*						loSubEnt.Insertar()
*!*						If Not loSubEnt.IsOk
*!*							This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
*!*							Exit
*!*						EndIf
*!*					Next
*!*				EndIf
		EndIf 
		
		loRs = null 

*!*			Return lcRet
		Return Iif(This.IsOk, lcRet, Null) 
	EndFunc 

	*===================================================================
	Function CrearCursorSAPInsertar() 
		Return this.i_CrearCursorSAPInsertar() 
	EndFunc
	*===================================================================

	*===========================================================
	Function i_CrearCursorSAPInsertar() 
		*===========================================================
		* Crea el cursor para Insertar 
		Local loRes, lcXml 
		
		*!* Modificado 21/09/2006 Log de errores de proceso
		*!* Se agrego el campo NumeroSAP
		*-- 08-01-2007 Se cambiaron los campos fecha por caracter por inversion en el SQL Gabriel Gonzalez
		*              Excepto FhComprobante que se le graba 0
		
		Create Cursor CurFacturasInsertar( ; 
		Idb 			I,; 
		IdMovP 			I,; 
		IdTipoCompDet 	I,; 
		FhGeneracion 	C(19),; 
		IdEmpresa 		I,; 
		IdRegion 		I,; 
		IDoc 			I,; 
		NroTropita 		N(18) Null,; 
		Idp 			I,; 
		Division 		I,; 
		NroComp 		C(13),; 
		FhComprobante 	T,; 
		Cai 			N(18,0) Null,; 
		FhVtoCai 		T NULL,; 
		FhImpContable 	C(19),; 
		FhUltRecepcion 	T Null,; 
		IdbFp 			I Null,; 
		idmovFP 		I Null,; 
		Paginas 		I,; 
		FhVtoBoleto 	C(19),; 
		Estado 			C(1),; 
		IdMonedaComp 	I Null,; 
		ValorConv 		Y Null,; 
		EsFaena 		C(1),; 
		Responsable 	C(50),; 
		Emitido 		C(1) Null,; 
		DiasFinancieros I Null,; 
		PeriEntregaOp 	I Null,;
		NumeroSAP 		C(18))

*!*			Create Cursor CurFacturasInsertar( ; 
*!*			Idb I,; 
*!*			IdMovP I,; 
*!*			IdTipoCompDet I,; 
*!*			FhGeneracion T,; 
*!*			IdEmpresa I,; 
*!*			IdRegion I,; 
*!*			IDoc I,; 
*!*			NroTropita N(18) Null,; 
*!*			Idp I,; 
*!*			Division I,; 
*!*			NroComp C(12),; 
*!*			FhComprobante T,; 
*!*			Cai N(18,0) Null,; 
*!*			FhVtoCai T NULL,; 
*!*			FhImpContable T,; 
*!*			FhUltRecepcion T Null,; 
*!*			IdbFp I Null,; 
*!*			idmovFP I Null,; 
*!*			Paginas I,; 
*!*			FhVtoBoleto T,; 
*!*			Estado C(1),; 
*!*			IdMonedaComp I Null,; 
*!*			ValorConv Y Null,; 
*!*			EsFaena C(1),; 
*!*			Responsable C(50),; 
*!*			Emitido C(1) Null,; 
*!*			DiasFinancieros I Null,; 
*!*			PeriEntregaOp I Null,;
*!*			NumeroSAP C(18))


		loRes = This.Global.GetResource()
		loRes.SetReqFormats("DS.ADO")
 		loRes.AddCursor ("CurFacturasInsertar", "FacProvInsertar") 

		lcXml = loRes.Save()

		Use In CurFacturasInsertar 

		loRes = Null 
		
		Return lcXml 
	EndFunc 

	*===================================================================
	Function SAPInsertar(lcXml, lcOrigen) 
	*===================================================================
		*- Inserto Facturas de la Interfaz de SAP 

		Local loRs As adodb.recordset

		Local lcRet

		lcRet = Null

		This.NomTabla = 'FacProvInsertar' 

		*-- prepara datos y subentidades
*!*			If This.XmlToRes( lcXml)
		If This.IsOk 
			This.XmlToRes( lcXml) 
		EndIf 
*!*				This.PrepararSubEnt()
*!*			EndIf 

		*-- revalida
		If This.IsOk 
			This.Revalidar( beTipoValInse)
		EndIf 

		If This.IsOk 
			loRs = This.Res.GetRs(This.NomTabla) 
		EndIf 

		*-- realiza la accion
*!*			If This.IsOk
		If This.IsOk And loRs.RecordCount > 0
			loRs.MoveFirst
			Do While Not loRs.Eof

				lcRet = This.ProcInsertar() 
				If Not This.IsOk
					This.Err.SetFrom( This.Err, This.Err.value)

					*!* Modificado 22/09/2006 Log de errores de proceso
					With This.CrearNuevaEnt('SAPCtaCte') 
						.CargarErrorLogProceso(loRs.Fields("NumeroSAP").Value, ;
												"Función = BizFacProv.SAPInsertar \ " + This.err.Msg, ;
												 "T", lcOrigen,null,null,null,null,3) 
						If Not .IsOk
							This.Err.SetFrom( .Err )
							Exit
						Endif
					EndWith
					Exit
				Endif
				loRs.MoveNext
			Enddo

*!*				*-- itera invocando al mismo método en las Subentidades 
*!*				If This.IsOk and This.SubEntCount > 0
*!*					For Each loSubEnt In This.SubEnt
*!*						loSubEnt.Insertar()
*!*						If Not loSubEnt.IsOk
*!*							This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
*!*							Exit
*!*						EndIf
*!*					Next
*!*				EndIf
		EndIf 
		
		loRs = null 

*!*			Return lcRet
		Return Iif(This.IsOk, lcRet, Null) 

	EndFunc 

	*===================================================================	
	Function AnularBP(lnIdEmpresa, lnIdRegion, lnIdb, lnIdTipoCompDet, lnIdMovP, lnNroComp, lcTS, lcXml, lcTagXml, lcEstado, ldFhImpContable,lcXmlNotasRel)
	*04/06/2013 ERS 2774  Leonardo Ranieli, Baufest Declaración de Variables: Lnestado, Lores, Lcxmlnotas
	*===================================================================
			Local Lnestado, Lores, Lcxmlnotas
			*!*	Cambio el estado al boleto
			If This.IsOK
		
				This.CambiarEstadoAnulada(lnIdb, lnIdMovP, lcTS)
			Endif

			*!*	Cambio el estado al parte
			If This.IsOk
				This.InvocarOtraApp( , "SGL", "Recepcion", "AnularEstadoFac", lcXml, lcTagXml)
			Endif
			
			*!*	Revierto la cta cte del PR
			IF This.IsOk
				
				With This.CrearNuevaEnt("CtaCte")
					.RevertirReemplazar(TIPOCOMP_BOLETOPAGO, lnIdb, lnIdMovP)
					If Not .IsOk
						This.Err.SetFrom( .err, .err.value )
					EndIf
				EndWith
			EndIF

*!*				*!*	Elimino el Asiento se comenta con la modificacion de ,... ta que el asiento se debe marcar como anulado
*!*				If This.IsOK
*!*					With This.CrearNuevaEnt("ASCAsientoAnulado")
*!*						.BorrarxIdbFechaIdMov('FAC', lnIdb, ldFhImpContable, lnIdTipoCompDet, lnIdMovP)
*!*						If Not .IsOk
*!*							This.Err.SetFrom( .err, .err.value )
*!*						EndIf
*!*					EndWith
*!*				ENDIF

				*!*	Marco el asiento de Bp como anulado
			If This.IsOK
				lnEstado = 'S'
			
				This.i_CambiarEstadoASC(lnIdb, lnIdTipoCompDet, lnIdMovP,lnEstado)
			ENDIF
			
			
			*!* Resguardo los datos a una tabla de anulados- Ale
			If This.IsOK
					loRes = This.Global.GetResource()
					loRes.Reset
					loRes.ReqFormats    = 'TS.ATT'
					loRes.DefaultTableType = 'C'
					loRes.SetTableDef (0, , ,"FacNdNc" ,"Idb I, IdNota I, IdTipoComp I,TS C(24),TipoNota I,Estado C(1)") 
					CREATE CURSOR FacNdNc (Idb I, IdNota I, IdTipoComp I,TS C(24),TipoNota I,Estado C(1))
					LoRes.Load(lcXmlNotasRel , .F., 'FacNdNc')
					
					
					SELECT 	FacNdNc
					APPEND BLANK 
					replace IdB 		WITH lnIdb;
							IdNota 		WITH lnIdMovP;
							IdTipoComp 	WITH TIPOCOMP_BOLETOPAGO;
							TS 			WITH lcTS;
							TipoNota    WITH 0; 
							Estado 		WITH lcEstado	
					
								
					lcXmlNotas = loRes.Save()
				
					This.InsertarAnulados(lcXmlNotas, 'FacNdNc')
			Endif
			
		

			*!*	Elimino de la Cta Cte
			If This.IsOK
				WITH This.CrearNuevaEnt("CtaCte")
					.EliminarCtaActual(TIPOCOMP_BOLETOPAGO, lnIdb, lnIdMovP)
					If Not .IsOk
						This.Err.SetFrom( .err, .err.value )
					EndIf
				EndWith
			Endif
			Return This.IsOk
	ENDFUNC
	
	*--------------------------------------------------------------------------
	*===================================================================
	Function i_RPTListarBpAnulados(lnIdEmpresa,lnIdRegion,ldGDesde,ldGHasta)
	*===================================================================
		*-05-06-08 Silvio Justiniano. 
		* Devuelve una lista XML de registros con los boletos anulados entre dos fechas determinadas
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistarEx( "RPTListarBpAnulados",lnIdEmpresa,lnIdRegion,ldGDesde,ldGHasta)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc
	
	*===================================================================
	Function RPTListarIvaExento(tnIdEmpresa,tnIdRegion,tdDesde,tdHasta)
	*===================================================================
		*-26-08-08 Silvio Justiniano. 
		*-Reporte de IVA Exento para liquidaciones impositivas y Contables		
		If This.proclistarEx( "RPTListarIvaExento",tnIdEmpresa,tnIdRegion,tdDesde,tdHasta)	
			_cliptext = This.res.Save()
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc


	*================================================================================================================
	Function InsertarCompTotalxSS()
	*================================================================================================================
	* 10/09/2008 Leonardo Bevacqua - Insertar para Boletos la valorización según empresa agrupada por Sector/Sección.
	* Llamado desde Procesos Automáticos.
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.ProcEjecutar("InsertarCompTotalxSS")
		Return This.IsOk
	EndFunc
	*================================================================================================================
	Function ListarDatosSS(lcXml, lcTagXml)
	*================================================================================================================
	* 22/09/2008 Leonardo Bevacqua - Lista para Boletos la valorización según empresa agrupada por Sector/Sección.
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.Res.ReqFormats = "TS.ATT"
		This.ProcListar("ListarDatosSSxXml", lcXml, lcTagXml )
		Return Iif(This.IsOk, This.res.save(), Null) 
	EndFunc

	Function InsertarAnulados(lcXmlNotas, lcTagXml)
	*================================================================================================================
	* 23/06/2009 Alejandra Ruiz(Accenture) - Inserta las Bp y Notas asociadas que seran anuladas.
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.ProcEjecutar("InsertarAnulados", lcXmlNotas, lcTagXml)
		Return This.IsOk
	ENDFUNC
	
	*================================================================================================================
	*!*	29/06/2009 Alejandra Ruiz Cambia estado de las ordenes y Bp anulados
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Function i_CambiarEstadoASC(tnIdb, tnTipoNota, tnIdNota,lnEstado)
	If Not This.ProcEjecutar( "CambiarEstadoASC", tnIdb, tnTipoNota, tnIdNota,lnEstado)
			This.Err.SetNew( 4, 'No se pudo cambiar el estado')
	EndIf
	Return Iif(This.IsOk, '', Null)
	EndFunc 
	
	*================================================================================================================
	* 29/06/2009 Alejandra Ruiz(Accenture) - Restaura el el comprobante anulado
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Function RestaurarAnulados(lcXmlNotas, lcTagXml)
		If NOT This.ProcEjecutar("RestaurarAnulados", lcXmlNotas, lcTagXml)
			This.Err.SetNew( 4, 'No se pudo Restaurar el Comprobante')
		EndIf
		Return This.IsOk
	ENDFUNC
	
	*================================================================================================================
	* 29/06/2009 Alejandra Ruiz(Accenture) - restaura la recepcion
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Function RestaurarRecepcion(lnTipoComp,lnIdb,lnIdMovP)
		This.ProcEjecutar("RestaurarRecepcion",lnTipoComp,lnIdb,lnIdMovP)
		Return This.IsOk
	ENDFUNC
	
	*================================================================================================================
	* 29/06/2009 Alejandra Ruiz(Accenture) - Recupera el estado del comprobante anulado
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Function ListarLogAnulados(lcXmlNotas, lcTagXml)
		THIS.res.REQFORMATS='TS.ATT'
		If This.ProcListar("ListarLogAnulados",lcXmlNotas, lcTagXml)
			Return Iif(This.IsOk, This.Res.Save(), Null)
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc
	*================================================================================================================
	* 29/06/2009 Alejandra Ruiz(Accenture) - Elimina la Bp y Notas del LogAnulados
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Function EliminarLogAnulados(lcXmlNotas, lcTagXml)
		This.ProcEjecutar("EliminarLogAnulados", lcXmlNotas, lcTagXml)
		Return This.IsOk
	ENDFUNC
	*================================================================================================================
	* 29/06/2009 Alejandra Ruiz(Accenture) - Verifica que el comprobante fue enviado a SAP
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Function ValidarEnvioSaP(lcXmlNotas, lcTagXml,lnIdEmpresa, lnIdRegion)
		THIS.res.REQFORMATS='TS.ATT'
		This.res.reset()
		If This.ProcListar("ValidarEnvioSaP", lcXmlNotas, lcTagXml,lnIdEmpresa, lnIdRegion)
			Return Iif(This.IsOk, This.Res.Save(), Null)
		ENDIF
		Return Iif(This.isok, '', Null)
	ENDFUNC
	
	*================================================================================================================
	* 06/07/2009 Alejandra Ruiz(Accenture) - Verifica que el comprobante fue enviado a SAP
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Function ListarParte(lcXmlPartes, lcTagXml)
		THIS.res.REQFORMATS='TS.ATT'
		This.res.reset()
  		IF This.ProcListar("ListarParte",lcXmlPartes, lcTagXml)
  			Return Iif(This.IsOk, This.Res.Save(), Null)
		Endif
		Return Iif(This.isok, '', Null)
	ENDFUNC
	
	
	*================================================================================================================
	*!*	29/06/2009 Alejandra Ruiz
	Function i_RestaurarAnulada(lnIdEmpresa, lnIdRegion, lnIdb, lnIdTipoCompDet, lnIdMovP, lnNroComp, lcTS, lcEstado, ldFhImpContable)
	*04/06/2013 ERS 2774  Leonardo Ranieli, Baufest Declaración de Variables: Lores, Lcxmlnotas, Lcxmlcabaux, Lctagcab
	*===================================================================
		Local lcXmlPartes
		Local LCXMLNOTASREL,lcXmlCab
		LOCAL envio,lcXml,lcXmlEnvioSAP
		LOCAL loResAux,	lnIdEmpresa, lnIdRegion, lntsd,	lntst,lcReemTST
		Local Lores, Lcxmlnotas, Lcxmlcabaux, Lctagcab

		
		If This.IsOk
			With This.CrearSubEnt("FacProvPR")
				If .IsOk
					.LeerN(lnIdb, lnIdMovP)
					If Not .IsOk
						This.Err.SetFrom( .err, .err.value )
					EndIf
				Endif
				If .IsOk
					lcXmlPartes = .GenerarXMLPartes("Partes")
					If Not .IsOk
						This.Err.SetFrom(.err)
					EndIf
				Endif
			EndWith
		Endif
		
		*Listo el Ts del Parte 
		IF this.Isok
			XmlParteRec=This.ListarParte(lcXmlPartes , "Partes")

		ENDIF 
		
		If This.IsOk
			myresRel = This.Global.GetResource()
			myresRel.DefaultTableType = "C"
			myresRel.ReqFormats = 'TS.ATT'
			With This.CrearNuevaEnt("Nota", myresRel)
				lcXmlNotasRel = .i_ListarxSecuencia(16,lnIdb,lnIdMovP)
				If Not .IsOk
					This.Err.SetFrom( .Err )
				EndIf
			EndWith
		ENDIF
			
			
		*!* Genero el xml con los datos del Bp y notas asociadas
		If This.IsOK
				loRes = This.Global.GetResource()
				loRes.Reset
				loRes.ReqFormats    = 'TS.ATT'
				loRes.DefaultTableType = 'C'
				loRes.SetTableDef (0, , ,"FacNdNc" ,"Idb I, IdNota I, IdTipoComp I,TS C(24),TipoNota I,Estado C(1)") 
				CREATE CURSOR FacNdNc (Idb I, IdNota I, IdTipoComp I,TS C(24),TipoNota I,Estado C(1))
				LoRes.Load(lcXmlNotasRel , .F., 'FacNdNc')
		ENDIF
			
		If This.IsOK		
				SELECT 	FacNdNc
				APPEND BLANK 
				replace IdB 		WITH lnIdb;
						IdNota 		WITH lnIdMovP;
						IdTipoComp 	WITH TIPOCOMP_BOLETOPAGO;
						TS 			WITH lcTS;
						TipoNota    WITH lnIdTipoCompDet; 
						Estado 		WITH lcEstado		
			
				SELECT IdB,	IdNota as idmov , IdTipoComp, TS, TipoNota ,Estado FROM FacNdNc insert INTO CURSOR FacNdNc readwrite
				
		 		lcXmlNotas = loRes.Save()
		ENDIF 

		*!*	Verifica si el comprobante viajo a SAP
		If This.IsOK

			lcXmlEnvioSAP=This.ValidarEnvioSaP(lcXmlNotas, 'FacNdNc',lnIdEmpresa, lnIdRegion)
			*verifica si devolvio algun cmpobante para enviar a SAP
			If !ISNULL(lcXmlEnvioSAP) 

			*!*	Preparo en XML de BizTalk
				If This.IsOK
					WITH This.CrearNuevaEnt("SapCompEnvioProvCAB")
						lcXmlCab=.i_LeerCompRes(lcXmlEnvioSAP, 'EnvioSAP')
							IF .IsOK	
								.i_PrepararDatos(lcXmlCab)
								
								If  .IsOk
									lcXml=.i_PrepararComprobante(lnIdEmpresa, lnIdRegion)	
						
									If !ISNULL(lcXml) 
																
										*Preparo el XmlCab para enviar al metodo InsetControl								
										loResAux = This.Global.GetResource() 
										loResAux.SetReqFormats( "TS.ATT" ) 
										loResAux.DefaultTableType = 'C' 
										loResAux.AddCursor( "SAPCompEnvioProvCAB" ) 
										lcXmlCABAux = loResAux.Save("SAPCompEnvioProvCAB") 
										lcTagCAB = "SAPCompEnvioProvCAB"
										loResAux.Reset() 
										loResAux = Null 
										
																		
									*-- Genera el mensaje para BizTalk
										If .IsOk And This.UsarBts2004
											This.NomEntidadBts = "Cierre Modulo"
											This.GenerarMsgBtsFromTables( lcXml, "Upsert", "I")
										ENDIF
									ENDIF 
								ENDIF
							ENDIF
						ENDWITH	
					ENDIF
				ENDIF
			ENDIF
	
		
		If This.IsOk
			lcReemTST=This.InvocarT( "t_RestaurarAnulada", lnIdEmpresa, lnIdRegion, lnIdb , lnIdTipoCompDet, lnIdMovP, lnNroComp, lcTS, lcXmlPartes , "Partes", lcEstado, ldFhImpContable,lcXmlNotas ,XmlParteRec,lcXmlEnvioSAP,lcXml )
	
		EndIf
		
	
		*!*Envio XML de Control a BizTalk
		
		If This.IsOk AND !ISNULL(lcXmlEnvioSAP) AND  !ISNULL(lcXml)
			WITH This.CrearNuevaEnt("SapCompEnvioProvCAB")
				.i_PrepararControl(lcReemTST)
			ENDWITH 
		ENDIF
			
		lcXmlPartes = Null
		
		Return Iif(This.IsOk,'',null)
	
	EndFunc 

	*===================================================================	
	*!*	29/06/2009 Alejandra Ruiz
	Function t_RestaurarAnulada(lnIdEmpresa, lnIdRegion, lnIdb, lnIdTipoCompDet, lnIdMovP, lnNroComp, lcTS, lcXml, lcTagXml, lcEstado, ldFhImpContable,lcXmlNotas ,XmlParteRec,lcXmlEnvioSAP,lcXml )
	*===================================================================	
		Local lcXml, lcRet,lcReemTST
		Local lcPrefijoSp, lcReqFormats , cXml1
		LOCAL ldFechaSvr
		
		*!*	Restauracion de BP Anulados se debe crear el servicio para q pase los datos de la anulados a la actual
		lcReemTST=This.RestaurarBP(lnIdEmpresa, lnIdRegion, lnIdb, lnIdTipoCompDet, lnIdMovP, lnNroComp, lcTS, lcXml, lcTagXml, lcEstado, ldFhImpContable,lcXmlNotas ,XmlParteRec,lcXmlEnvioSAP,lcXml)
		Return Iif(This.isok, lcReemTST, Null)
	EndFunc	

	*===================================================================	
	*!*	29/06/2009 Alejandra Ruiz
	Function RestaurarBP(lnIdEmpresa, lnIdRegion, lnIdb, lnIdTipoCompDet, lnIdMovP, lnNroComp, lcTS, lcXml, lcTagXml, lcEstado, ldFhImpContable,lcXmlNotas ,XmlParteRec,lcXmlEnvioSAP,lcXml)
	*04/06/2013 ERS 2774  Leonardo Ranieli Baufest Declaración de Variables: Lores, Lnestado, Loresanulados, Loresaux, Lntsd, Lntst, Ldtsenviado, Lctag
	*===================================================================
		Local loResLogAnulados,lcReemTST
		Local Lores, Lnestado, Loresanulados, Loresaux, Lntsd, Lntst, Ldtsenviado, Lctag
		
		*!*	Guardo el parte en el historial
		If This.IsOK
			This.RestaurarRecepcion(TIPOCOMP_BOLETOPAGO,lnIdb,lnIdMovP)
		Endif

		*!*	Cambio el estado al parte
			
		If This.IsOk

			This.InvocarOtraApp( , "SGL", "Recepcion", "AsignarEstadoFac", XmlParteRec, 'ParteRecepcion')
		Endif
		
SET STEP ON 
		*!*Cargo el cursor
		If This.IsOK
				loRes = This.Global.GetResource()
				loRes.Reset
				loRes.ReqFormats    = 'TS.ATT'
				loRes.DefaultTableType = 'C'
				loRes.SetTableDef (0, , ,"FacNdNc" ,"Idb I, idmov I, IdTipoComp I,TS C(24),TipoNota I,Estado C(1)") 
				CREATE CURSOR FacNdNc (Idb I, idmov I, IdTipoComp I,TS C(24),TipoNota I,Estado C(1))
				LoRes.Load(lcXmlNotas , .F., 'FacNdNc')
				SELECT IdB,	idmov , IdTipoComp, TS, TipoNota ,Estado FROM FacNdNc insert INTO CURSOR FacNdNc readwrite
		ENDIF
 

		*!* Restauro los datos de la Bp y sus notas anuladas
		If This.IsOK
		
				This.RestaurarAnulados(lcXmlNotas, 'FacNdNc')
		ENDIF
		
		
		*!*	Cambio el estado del asiento	
		If This.IsOK
			SELECT FacNdNc
			lnEstado = 'N'
			Scan
				This.i_CambiarEstadoASC(FacNdNc.Idb, FacNdNc.TipoNota, FacNdNc.idmov ,lnEstado)
			ENDSCAN
		ENDIF
		
	
		*!* Restauro el estado de la factura y las notas anterior a la anulacion
		If This.IsOK
		
			XmlAnulados=This.ListarLogAnulados(lcXmlNotas, 'FacNdNc')
					If !ISNULL(XmlAnulados) 
					CREATE CURSOR LogAnulados (Idb I, IdTipoComp I, IdMov I, EstadoAnt C(1),TS C(24))
																
					loResAnulados = This.Global.GetResource()
					loResAnulados.Reset
					loResAnulados.ReqFormats = 'TS.ATT'
					loResAnulados.DefaultTableType = 'C'
					loResAnulados.Load(XmlAnulados, .F., 'LogAnulados ')
					
					*Restauro el estado del comprobante antes de la anulacion
					SELECT LogAnulados
						IF RECCOUNT('LogAnulados') > 0
							SCAN 
								IF LogAnulados.IdTipoComp   = 16 
									This.CambiarEstado(LogAnulados.Idb , LogAnulados.IdMov  , LogAnulados.Ts, LogAnulados.EstadoAnt  )
								ELSE
									With This.CrearNuevaEnt("Nota")
										.ModificarEstado(LogAnulados.IdTipoComp ,LogAnulados.Idb,LogAnulados.IdMov,LogAnulados.EstadoAnt,LogAnulados.TS)
									ENDWITH
								ENDIF
							ENDSCAN
						ELSE
							This.Err.SetNew( 4,"No se puedo modificar el estado del comprobante")

						ENDIF 
				ENDIF 
			ENDIF 
		
		
		
		*!*	Elimina el Log de Anulados
		If This.IsOK
			this.EliminarLogAnulados(lcXmlNotas, 'FacNdNc')
		ENDIF 	
				
			*!*Tomo los datos de SapCompEnvioProvCAB
			*!* Guardo el asiento que fue enviado a SAP
			If This.IsOk AND !ISNULL(lcXmlEnvioSAP) AND  !ISNULL(lcXml)
				this.XmltoRes(lcXml)
										
				loResaux  = this.res.GetRs("SapCompEnvioProvCAB") && Recupero la res 					
				loResAux.MoveFirst  && Me posiciono en el 1 registro
				lnIdEmpresa = loResAux.Fields("IdEmpresa").Value &&Tomo el valor
				lnIdRegion = loResAux.Fields("IdRegion").Value &&Tomo el valor
				lntsd = loResAux.Fields("tsd").Value &&Tomo el valor
				lntst = loResAux.Fields("tst").Value &&Tomo el valor
											
				ldTsEnviado= lntsd  + ' ' + SUBSTR(lntst,1,13)
				lcTag='SAPCompEnvioProvCAB'
				
				WITH This.CrearNuevaEnt("SapCompEnvioProvCAB")
					lcReemTST=.i_InsertControl(lnIdEmpresa,lnIdRegion,ldTsEnviado,lcXmlCABAux,lcTag,lntst)	
				ENDWITH
				This.ReplaceFieldBTS("SAPCompEnvioProvCAB", "tst", lcReemTST)
			ELSE 
				lcReemTST= ''
			ENDIF
			
	Return Iif(This.isok, lcReemTST, Null)
			
	ENDFUNC
	
	*--------------------------------------------------------------------------
	
	
	
	
	
EndDefine


**************************************************************************************
define class FacProv as CWrapper olepublic
**************************************************************************************
	*===================================================================
	Function Listar(lcXmlErr,lcTerminal,lcReqFormats)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Listar();
			))
	EndFunc
	*===================================================================
	Function Leer(lcXmlErr,lcTerminal,lcReqFormats,lnIdb,lnIdMovP)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Leer(lnIdb,lnIdMovP);
			))
	EndFunc
	*===================================================================
	Function LeerxNro(lcXmlErr,lcTerminal,lcReqFormats,lnIpd, lnDivision, lcTipoCompDet,lnNroComp,ldFhCAI)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_LeerxNro(lnIpd, lnDivision, lcTipoCompDet,lnNroComp,ldFhCAI);
			))
	EndFunc
	*===================================================================
	Function LeerCompleto(lcXmlErr,lcTerminal,lcReqFormats,lnIdb,lnIdMovP)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_LeerCompleto(lnIdb,lnIdMovP);
			))
	EndFunc
	*===================================================================	
	Function Nuevo(lcXmlErr,lcTerminal,lcReqFormats)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Nuevo();
			))
	EndFunc
	*===================================================================

	Function Eliminar(lcXmlErr,lcTerminal,lcReqFormats,lnId)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Eliminar(lnId);
			))
	EndFunc
	*===================================================================
	Function Modificar(lcXmlErr,lcTerminal,lcReqFormats,lcXml)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Modificar(lcXml);
			))
	EndFunc
	*===================================================================
	Function ListarXCompNro(lcXmlErr,lcTerminal,lcReqFormats,lnIdp, lnDivision, lnTipoCompDet,lnNroComp)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
				this.bizent.i_ListarXCompNro(lnIdp, lnDivision, lnTipoCompDet,lnNroComp);
			))
	Endfunc
	*===================================================================
	Function TraerxDocProv(lcXmlErr,lcTerminal,lcReqFormats,lnIdp,lnDivision,lcTipoCompDet,lnNroCompDet)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
				this.bizent.i_TraerxDocProv(lnIdp,lnDivision,lcTipoCompDet,lnNroCompDet);
			))
	Endfunc
	*===================================================================

	*===================================================================
	Function ListarxCod(lcXmlErr,lcTerminal,lcReqFormats,lnIdb,lnIdMovP,lnEmpresa, lnRegion)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
				this.bizent.i_ListarxCod(lnIdb,lnIdMovP,lnEmpresa,lnRegion);
			))
	Endfunc
	*===================================================================
	
	*===================================================================
	Function ListarxFechaGen(lcXmlErr,lcTerminal,lcReqFormats,ldFhGenerDesde,ldFhGenerHasta,lnIdbEmpresa,lnIdRegion)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
				this.bizent.i_ListarxFechaGen(ldFhGenerDesde,ldFhGenerHasta,lnIdbEmpresa,lnIdRegion);
			))
	Endfunc
	*===================================================================
	*===================================================================
	Function ListarxOc(lcXmlErr,lcTerminal,lcReqFormats,lnNroOc,lnIdbEmpresa,lnIdRegion)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
				this.bizent.i_ListarxOc(lnNroOc,lnIdbEmpresa,lnIdRegion);
			))
	Endfunc
	*===================================================================
	
	*===================================================================
	Function ListarxCCFechaGen(lcXmlErr,lcTerminal,lcReqFormats,lnIdCC,ldFechaDesde,ldFechaHasta,lnEmpresa, lnRegion)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
				this.bizent.i_ListarxCCFechaGen(lnIdCC,ldFechaDesde,ldFechaHasta,lnEmpresa, lnRegion);
			))
	Endfunc

	*===================================================================

	*===================================================================
	Function ListarxEstadoFecha(lcXmlErr,lcTerminal,lcReqFormats,lcEstado, lfDesdeEstado, lfHastaEstado, lnEmpresa, lnRegion)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
				this.bizent.i_ListarxEstadoFecha(lcEstado, lfDesdeEstado, lfHastaEstado, lnEmpresa, lnRegion);
			))
	Endfunc
	*===================================================================

	*===================================================================
	Function ListarxPendAcep(lcXmlErr,lcTerminal,lcReqFormats,lnEmpresa,lnRegion,lnIdb)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
				this.bizent.i_ListarxPendAcep(lnEmpresa,lnRegion,lnIdb);
			))
	Endfunc
	*===================================================================

	*===================================================================
	Function ListarxPendConf(lcXmlErr,lcTerminal,lcReqFormats,lnEmpresa,lnRegion,lnIdb)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
				this.bizent.i_ListarxPendConf(lnEmpresa,lnRegion,lnIdb);
			))
	Endfunc
	*===================================================================

	*===================================================================
	Function ListarxProvDivFhGen(lcXmlErr,lcTerminal,lcReqFormats,lnEmpresa, lnRegion,lnProveedor, lnDivision, lfDesdeProv, lfHastaProv)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
				this.bizent.i_ListarxProvDivFhGen(lnEmpresa, lnRegion, lnProveedor, lnDivision, lfDesdeProv, lfHastaProv);
			))
	Endfunc
	*===================================================================

	*===================================================================
	Function ListarxProvDivFhImp(lcXmlErr,lcTerminal,lcReqFormats,lnEmpresa,lnRegion,lnIdb,lnIdp,lnDivision,ldFechaDesde,ldFechaHasta) 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
				this.bizent.i_ListarxProvDivFhImp(lnEmpresa,lnRegion,lnIdb,lnIdp,lnDivision,ldFechaDesde,ldFechaHasta); 
			))
	Endfunc
	*===================================================================

	*===================================================================
	Function ListarConceptos(lcXmlErr,lcTerminal,lcReqFormats)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarConceptos();
			))
	EndFunc
	*===================================================================
	*===================================================================
	Function ListarxDocProv(lcXmlErr,lcTerminal,lcReqFormats,lnEmpresa, lnRegion,lcTipoDoc,lnNroDoc,cEstado1,cEstado2,cEstado3)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
				this.bizent.i_ListarxDocProv(lnEmpresa, lnRegion,lcTipoDoc,lnNroDoc,cEstado1,cEstado2,cEstado3);
			))
	Endfunc
	*===================================================================
	*===================================================================
	Function ListarxFechaVto(lcXmlErr,lcTerminal,lcReqFormats,lnEmpresa, lnRegion,lfDesdeVto, lfHastaVto,cEstado1,cEstado2,cEstado3)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
				this.bizent.i_ListarxFechaVto(lnEmpresa, lnRegion,lfDesdeVto, lfHastaVto,cEstado1,cEstado2,cEstado3);
			))
	Endfunc
	*===================================================================

	*===================================================================
	Function ModificarFhVto(lcXmlErr, lcTerminal, lcReqFormats, lnTipoComp, lnIdb, lnIdMovComp, ldFhVto)
	*===================================================================
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ModificarFhVto(lnTipoComp, lnIdb, lnIdMovComp, ldFhVto);
			))
	EndFunc
	*===================================================================
	
	*===================================================================
	Function Anular(lcXmlErr, lcTerminal, lcReqFormats, lnIdb, lnIdMovP, lcTS, lcEstado)
	*===================================================================
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Anular(lnIdb, lnIdMovP, lcTS, lcEstado);
			))
	EndFunc
	*===================================================================

	*===================================================================
	Function AnularCorrecta(lcXmlErr, lcTerminal, lcReqFormats, lnIdEmpresa, lnIdRegion, lnIdb, lnIdTipoCompDet, lnIdMovP, lnNroComp, lcTS, lcEstado, ldFhImpContable)
	*===================================================================
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_AnularCorrecta(lnIdEmpresa, lnIdRegion, lnIdb, lnIdTipoCompDet, lnIdMovP, lnNroComp, lcTS, lcEstado, ldFhImpContable);
			))
	EndFunc
	*===================================================================

	*===================================================================
	Function CambiarEstado(lcXmlErr,lcTerminal,lcReqFormats,nIdb,nIdMovP,cEstado)
	*===================================================================
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_CambiarEstado(nIdb,nIdMovP,cEstado);
			))
	EndFunc
	*===================================================================
	
	*===================================================================	
	Function TraerValorizacionTotal(lcXmlErr, lcTerminal, lcReqFormats, lnIdb, lnIdMovP)
	*===================================================================
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_TraerValorizacionTotal(lnIdb, lnIdMovP);
			))
	EndFunc

	*===================================================================
	Function RPTListarBoleto(lcXmlErr,lcTerminal,lcReqFormats,lnEmpresa,lnRegion,lnSeleccion,;
							lnTipoImp,lnRango,lcEstado,lcUsuario,lnCC,ldDesde,ldHasta,lnProv,;
							lnDivision,lnTipo,lnDocumento,lnCC,lnIdMov)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarBoleto(lnEmpresa,lnRegion,lnSeleccion,lnTipoImp,lnRango,;
											lcEstado,lcUsuario,lnCC,ldDesde,ldHasta,lnProv,lnDivision,;
											lnTipo,lnDocumento,lnCC,lnIdMov);
			))
	EndFunc
	*===================================================================
	*===================================================================
	Function ListarxIdbIdMov(lcXmlErr,lcTerminal,lcReqFormats,lcXml,lcXmlTag)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarxIdbIdMov(lcXml,lcXmlTag);
			))
	EndFunc
	*===================================================================
	*===================================================================
	Function ListarxPr(lcXmlErr,lcTerminal,lcReqFormats, IdbPr, IdMovPr)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarxPr(IdbPr, IdMovPr);
			))
	EndFunc
	*===================================================================
	*===================================================================
	Function Percepciones(lcXmlErr,lcTerminal,lcReqFormats, lIdEmpresa, lIdOrden, lPeriodo, lcXml, lcxmltag)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Percepciones(lIdEmpresa, lIdOrden, lPeriodo, lcXml, lcxmltag);
			))
	EndFunc
	*===================================================================
	Function RPTListarRetenciones(lcXmlErr,lcTerminal,lcReqFormats,lxUpdaGram,lcXMLTag)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarRetenciones(lxUpdaGram,lcXMLTag);
			))
	EndFunc
	*===================================================================	
	Function RPTListarCompProv(lcXmlErr,lcTerminal,lcReqFormats,lxProv,lcTAGProv,lnIdEmpresa,lnIdRegion,ldGDesde,ldGHasta,lnDetalle)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarCompProv(lxProv,lcTAGProv,lnIdEmpresa,lnIdRegion,ldGDesde,ldGHasta,lnDetalle);
			))
	EndFunc
	*===================================================================
	Function RPTListarDeudProv(lcXmlErr,lcTerminal,lcReqFormats,lxProv,lcTAGProv,lnIdEmpresa,lnIdRegion,ldGHasta,lnDetalle, lnCC)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	*-- 27/12/2006 Agregado del parametro del CC Gabriel Gonzalez
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarDeudProv(lxProv,lcTAGProv,lnIdEmpresa,lnIdRegion,ldGHasta,lnDetalle, lnCC);
			))
	EndFunc
	*===================================================================
	*===================================================================
	Function ModificarNroComp(lcXmlErr, lcTerminal, lcReqFormats, lcXml, lcCtaCteTs, lcRPTs, lnIdMovPR, llActualizaSGL)
	*===================================================================
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ModificarNroComp(lcXml, lcCtaCteTs, lcRPTs, lnIdMovPR, llActualizaSGL);
			))
	EndFunc

	*===================================================================
	Function CambiarEstadoImpreso(lcXmlErr, lcTerminal, lcReqFormats,lnIdb, lnIdMovP, lcTS)
	*===================================================================
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_CambiarEstadoImpreso(lnIdb, lnIdMovP, lcTS);
			))
	EndFunc
	*===================================================================
	Function CambiarEstadoEmitido(lcXmlErr, lcTerminal, lcReqFormats,lnIdb, lnIdMovP, lcEstado)
	*===================================================================
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_CambiarEstadoEmitido(lnIdb, lnIdMovP, lcEstado);
			))
	EndFunc

	Function RPTListarBpAnulados(lcXmlErr,lcTerminal,lcReqFormats,lnIdEmpresa,lnIdRegion,ldGDesde,ldGHasta)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarBpAnulados(lnIdEmpresa,lnIdRegion,ldGDesde,ldGHasta);
			))
	EndFunc

	*===============================================================================================
	*26/08/2008 - Silvio Jutiniano: Reporte de IVA Exento para liquidaciones impositivas y Contables
	*===============================================================================================
	Function RPTListarIvaExento(lcXmlErr,lcTerminal,lcReqFormats,tnIdEmpresa,tnIdRegion,tdDesde,tdHasta)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.RPTListarIvaExento(tnIdEmpresa,tnIdRegion,tdDesde,tdHasta)))
	EndFunc

	*================================================================================================================
	* 10/09/2008 Leonardo Bevacqua - Insertar para Boletos la valorización según empresa agrupada por Sector/Sección.
	Function InsertarCompTotalxSS(lcXmlErr,lcTerminal,lcReqFormats)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - 
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.InsertarCompTotalxSS();
			))
	EndFunc
	*================================================================================================================
	* 22/09/2008 Leonardo Bevacqua - Insertar para Boletos la valorización según empresa agrupada por Sector/Sección.
	Function ListarDatosSS(lcXmlErr,lcTerminal,lcReqFormats,lcXml,lcTagXml)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - 
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.InsertarCompTotalxSS(lcXml, lcTagXml);
			))
	ENDFUNC
	
	
	*===================================================================
	Function RestaurarAnulada(lcXmlErr, lcTerminal, lcReqFormats, lnIdEmpresa, lnIdRegion, lnIdb, lnIdTipoCompDet, lnIdMovP, lnNroComp, lcTS, lcEstado, ldFhImpContable)
	*===================================================================
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RestaurarAnulada(lnIdEmpresa, lnIdRegion, lnIdb, lnIdTipoCompDet, lnIdMovP, lnNroComp, lcTS, lcEstado, ldFhImpContable);
			))
	ENDFUNC
	
EndDefine

