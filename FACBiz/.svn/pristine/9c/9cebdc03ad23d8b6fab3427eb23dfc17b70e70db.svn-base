**************************************************************************************
* BizSAPCtaCte.prg 
* Clase Base para la recepción de información desde SAP 
* a la Cuenta Corriente de Clientes, y a la Cuenta Corriente de Proveedores 
**************************************************************************************
#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"
**************************************************************************************
Define class BizSAPCtaCte as CBizEntPpal 
**************************************************************************************

	NomEntidad = "SAPCtaCte" 
	DataServer = "FAC"
	PrefijoSp  = "SAPCtaCte_" 
	
	* Array de nombres de las subentidades 
	* Protected nomsubent[1] 
	* nomsubent[1] = "SAPCtaCte..." 

	*!* Flags para saber si hubo algún error de datos en el proceso
	*!* Por definición solo se loguea cuando se están procesando comprobantes individuales, es 
	*!* decir no se utiliza para metodos generales
	ErrorDatosActual   = .F.
	ErrorDatosAnterior = .F.
	lnLongPrefijo = 4
	*===================================================================	
	Function GenerarCursorTipoCompDet() 
	*===================================================================
		* Obtengo el Cursor TipoCompDet 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local lcXmlTipoCompDet 
		
		If Used("TipoCompDet") 
			Use In  TipoCompDet 
		EndIf 

 		Create Cursor TipoCompDet(IdTipoCompDet I, IdTipoComp I) 
 					
		lcXmlTipoCompDet = This.InvocarOtraApp( , "MNL", "TipoCompDet", "Listar" ) 

		If This.IsOk
			With This.Global.GetResource()
				.DefaultTableType = "C"
				.Load(lcXmlTipoCompDet) 
			Endwith
		EndIf

		If This.IsOk
			If Used("TipoCompDet") 
				* Select * From TipoCompDet Where InList(IdTipoComp, 5, 7, 8, 16, 38, 39, 40) into cursor TipoCompDet &&Readwrite 
				REPLACE idtipocomp WITH 8 FOR idtipocomp = 37 && Los ProForma los transformo en ND porque de esa forma llega de SAP.
				Select * From TipoCompDet Where InList(IdTipoComp, TIPOCOMPFACTURAS, TIPOCOMPNOTAS_CREMP, TIPOCOMPNOTAS_DBEMP, TIPOCOMP_BOLETOPAGO, TIPOCOMPNOTAS_CRPROV, TIPOCOMPNOTAS_DBPROV, TIPOCOMP_OP) into cursor TipoCompDet &&Readwrite 
				Index On IdTipoCompDet tag Ppal 
			Else
				This.Err.SetNew( 2, "No se pudieron obtener los TipoCompDet" ) 
			EndIf
		EndIf

		lcXmlTipoCompDet = Null 
		
		Return Iif(This.IsOk, '', null) 
	EndFunc
	
	*===================================================================	
	Function ObtenerIdTipoComp(lnIdTipoCompDet, lcNumeroSAP, lcOrigen, lcNumeroSAPComp) 
	*===================================================================
		* Obtengo el IdTipoComp 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		*!* Modificado 15/09/2006 Log de errores de proceso

		Local lnIdTipoComp, llErrorTipoComp, lcmensaje
		
		lnIdTipoComp     = 0
		llErrorTipoComp = .F.
		
*!*			If Used("TipoCompDet") 
*!*				Select TipoCompDet 
*!*				Seek lnIdTipoCompDet 
*!*				lnIdTipoComp = IdTipoComp 
*!*			Else
*!*				If Empty (lcNumeroSAP)
*!*					This.Err.SetNew( 2, "No se pudo obtener el TipoComp correspondiente al TipoCompDet: " + Alltrim(Str(lnIdTipoCompDet))) 
*!*				Else
*!*					This.ErrorDatosActual = .T.
*!*					This.CargarErrorLogProceso (lcNumeroSAP, ;
*!*						"No se pudo obtener el TipoComp correspondiente al TipoCompDet: " + Str(lnIdTipoCompDet), ;
*!*						"D", lcOrigen)
*!*				EndIf
*!*			EndIf
		** 26/09/2006 Alejandro Valente: Logueo si el tipocomp es inválido o está vacío
		If Used("TipoCompDet")
			Select TipoCompDet
			Seek lnIdTipoCompDet 
			lnIdTipoComp = IdTipoComp 
			If Empty(lnIdTipoComp)
				llErrorTipoComp = .T.
			EndIf
		Else
			llErrorTipoComp = .T.
		EndIf

		IF EMPTY(lcNumeroSAPComp)
			lcNumeroSAPComp = Null
		ENDIF

		* Modificado el 22/02/2007 se incorpora NumeroSAP del comprobante
		lcmensaje = Iif (IsNull(lcNumeroSAPComp), "", "NumeroSAPComp: " + Alltrim(lcNumeroSAPComp) + " ")
		
		IF llErrorTipoComp
			If Empty (lcNumeroSAP)
				This.Err.SetNew( 2, "No se pudo obtener el TipoComp correspondiente al TipoCompDet: " + Alltrim(Str(lnIdTipoCompDet))) 
			ELSE
				** 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
				This.ErrorDatosActual = .T.
				This.CargarErrorLogProceso (lcNumeroSAP, ;
					lcmensaje + "No se pudo obtener el TipoComp correspondiente al TipoCompDet: " + ALLTRIM(Str(lnIdTipoCompDet)), ;
					"D", lcOrigen, lcNumeroSAPComp, null, null, null, 1)
			ENDIF
		EndIf

		Return Iif(This.IsOk, lnIdTipoComp , null) 
	EndFunc

	*===================================================================
	Function ObtenerDebitoCredito(lnIdTipoComp) 
	*===================================================================
		* Obtengo el Signo 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcDC 

		* If InList(lnIdTipoComp, 5, 8, 16, 39) 
		If InList(lnIdTipoComp, TIPOCOMPFACTURAS, TIPOCOMPNOTAS_DBEMP, TIPOCOMP_BOLETOPAGO, TIPOCOMPNOTAS_DBPROV) 
			lcDC = "D"
		Else && 7 
			lcDC = "C"
		Endif
		
		* Return lcDC
		Return Iif(This.IsOk, lcDC, null) 
	EndFunc

	*===================================================================	
	Function ObtenerDatosCC(lnCC, lnIdb, lnIdEmpresa, lnIdRegion, lcNumeroSAP, lcOrigen) 
	*===================================================================
		* Obtengo el Idb, IdEmpresa y IdRegion a partir de un CC 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		*!* Modificado 18/09/2006 Log de errores de proceso
	
		Local loRes, lnIdb, lnIdEmpresa, lnIdRegion 
		
		loRes = This.Global.GetResource()
		
		If This.IsOk
			This.InvocarOtraApp( loRes, "MNL", "CC", "LeerxCCTipo", lnCC) 
		EndIf

		If This.IsOk
			With loRes.GetRs("CC")
				If .RecordCount > 0
					lnIdb 			= .Fields("Idb").Value 
					lnIdEmpresa 	= .Fields("IdEmpresa").Value 
					lnIdRegion 		= .Fields("IdRegion").Value 
				Else
					If Empty (lcNumeroSAP)
						This.Err.SetNew( 2, "No se pudo obtener el Idb correspondiente al CC: " + Str(lnCC) ) 
					Else
						This.ErrorDatosActual = .T.
						This.CargarErrorLogProceso (lcNumeroSAP, "No se pudo obtener el Idb correspondiente al CC: " + Alltrim(Str(lnCC)), ;
								 						"D", lcOrigen, null, null, null, null, 2)
					EndIf
				Endif
			EndWith
		ELSE
			** 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
			If Not Empty (lcNumeroSAP)
				This.ErrorDatosActual = .T.
				This.CargarErrorLogProceso (lcNumeroSAP, "Función = ObtenerDatosCC / " + Alltrim(This.err.Msg), "T", lcOrigen, ;
											null, null, null, null, 3)
			EndIf
		EndIf

		loRes = Null
		
		Return Iif(This.IsOk, '', null) 
	EndFunc

	*===================================================================	
	Function ObtenerDatosCliente(lnCodigo, lnSubCodigo, lnIdCliente, lnIdSucursal, lcNumeroSAP, lcOrigen) 
	*===================================================================
		* Obtengo el IdCliente y el Idsucursal a partir de un Número de Cliente y un Número de Sucursal 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		*!* Modificado 18/09/2006 Log de errores de proceso
		** 25/08/2008 Diego Piña: Se agregan campos al logue de errores.

		Local loRes, lnIdCliente, lnIdSucursal 
		
		loRes = This.Global.GetResource()

		If This.IsOk
			This.InvocarOtraApp( loRes, "MNC", "Cliente", "LeerxNroCliSuc", lnCodigo, lnSubCodigo) 
		EndIf

		If This.IsOk 
			With loRes.GetRs("ClienteSuc") 
				If .RecordCount > 0
					lnIdCliente		= .Fields("IdCliente").Value 
					lnIdSucursal 	= .Fields("IdSucursal").Value 
				Else
					If Empty (lcNumeroSAP)
						This.Err.SetNew( 2, "No se pudo obtener el Cliente - Sucursal correspondiente al Codigo: " + Alltrim(Str(lnCodigo)) + " - SubCodigo: " + Alltrim(Str(lnSubCodigo)) ) 
					Else
						This.ErrorDatosActual = .T.
						This.CargarErrorLogProceso (lcNumeroSAP, "No se pudo obtener el Cliente - Sucursal correspondiente al Codigo: " + Alltrim(Str(lnCodigo)) + " - SubCodigo: " + Alltrim(Str(lnSubCodigo)), ;
							 						"D", lcOrigen, null, null, null, null, 4) 
					EndIf
				Endif
			EndWith
		Else
			If This.err.value = 10 && El nro Cliente no es valido.
				If Not Empty (lcNumeroSAP)
					This.err.reset
					This.ErrorDatosActual = .T.
					This.CargarErrorLogProceso (lcNumeroSAP, "El nro Cliente: " + Alltrim(Str(lnCodigo)) + " - Sucursal " + Alltrim(Str(lnSubCodigo))  + " no es valido. ", "D", lcOrigen, ;
												null, null, null, null, 44)
				EndIf
			Else 
				If Not Empty (lcNumeroSAP)
					This.ErrorDatosActual = .T.
					This.CargarErrorLogProceso (lcNumeroSAP, "Función = ObtenerDatosCliente / " + Alltrim(This.err.Msg), "T", lcOrigen, ;
												null, null, null, null, 3)
				EndIf
			Endif
		EndIf

		loRes = Null
		
		Return Iif(This.IsOk, '', null) 
	ENDFUNC
	
	*===================================================================	
	Function ObtenerIdClienteIdSucursalxIdP(lnCodigo, lnSubCodigo, lnEmpresa, lnIdCliente, lnIdSucursal, lcNumeroSAP, lcOrigen) 
	*===================================================================
		* Obtengo el IdCliente y el Idsucursal a partir del Idp, Division, Empresa y prioridad de MNP
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		*!* Modificado 20/09/2006 Log de errores de proceso

		Local loRes, lnIdCliente, lnIdSucursal 

		loRes = This.Global.GetResource()

		If This.IsOk
			This.InvocarOtraApp( loRes, "MNP", "ProvCLI", "LeerClienteSucursal", lnCodigo, lnSubCodigo, lnEmpresa) 
		EndIf

		If This.IsOk
			With loRes.GetRs("ProvCli") 
				If .RecordCount > 0
					lnIdCliente		= .Fields("IdCliente").Value 
					lnIdSucursal 	= .Fields("IdSucursal").Value 
				Else
					If Empty (lcNumeroSAP)
						This.Err.SetNew( 2, "No se pudo obtener el Cliente - Sucursal correspondiente al Idp: " + Alltrim(Str(lnCodigo)) + " - División: " + Alltrim(Str(lnSubCodigo)) + " - Empresa: " + Alltrim(STR(lnEmpresa))) 
					Else
						This.ErrorDatosActual = .T.
						This.CargarErrorLogProceso (lcNumeroSAP, ;
						"No se pudo obtener el Cliente - Sucursal correspondiente al Idp: " + Alltrim(Str(lnCodigo)) + " - División: " + Alltrim(Str(lnSubCodigo)) + " - Empresa: " + Alltrim(STR(lnEmpresa)), ;
						"D", lcOrigen, null, null, null, null, 5) 
					EndIf				
				Endif
			EndWith
		Else
			If Not Empty (lcNumeroSAP)
				This.ErrorDatosActual = .T.
				This.CargarErrorLogProceso (lcNumeroSAP, "Función = ObtenerIdClienteIdSucursalxIdP / " + Alltrim(This.err.Msg), "T", lcOrigen, ;
											null, null, null, null, 3)
			EndIf	
		EndIf

		loRes = Null
		
		Return Iif(This.IsOk, '', null) 
	EndFunc

	*===================================================================	
	Function ObtenerIdProveedor(lnCodigo, lcNumeroSAP, lcOrigen) 
	*===================================================================
		* Obtengo el IdP de un Proveedor a partir del Número de Proveedor 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		* Local loRes, lnIdP 
		Local lnIdP 

		*!* Modificado 20/09/2006 Log de errores de proceso
		
		* loRes = This.Global.GetResource()
		
		If This.IsOk
			lnIdP = Val(This.InvocarOtraApp( , "MNP", "Prov", "LeerIdpxCod", lnCodigo)) 
		EndIf

		If This.IsOk
		* 	With loRes.GetRs("Prov") 
		* 		If .RecordCount > 0
		* 			lnIdP 		= .Fields("IdP").Value 
		* 		Else
			If lnIdp = 0 
				If Empty (lcNumeroSAP)
					This.Err.SetNew( 2, "No se pudo obtener el Proveedor correspondiente al Codigo: " + Alltrim(Str(lnCodigo))) 
				Else
					This.ErrorDatosActual = .T.
					This.CargarErrorLogProceso (lcNumeroSAP, "No se pudo obtener el Proveedor correspondiente al Codigo: " + Alltrim(Str(lnCodigo)), ;
						 						"D", lcOrigen, null, null, null, null, 6) 
				EndIf
			EndIf 
		
		* 		Endif
		* 	EndWith
		Else 
			If Not Empty (lcNumeroSAP)
				This.ErrorDatosActual = .T.
				This.CargarErrorLogProceso (lcNumeroSAP, "Función = ObtenerIdProveedor / " + Alltrim(This.err.Msg), "T", lcOrigen, ;
											null, null, null, null, 3)
			EndIf
		EndIf

		* loRes = Null
		
		Return Iif(This.IsOk, lnIdP, null) 
	EndFunc

	*===================================================================	
	Function ObtenerDatosProveedorxCliente(lnCodigo, lnSubCodigo, lnIdP, lnDivision) 
	*===================================================================
		* Obtengo el IdP y la Division a partir de un Número de Cliente y un Número de Sucursal 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local loRes, lnIdP, lnDivision 
		
		loRes = This.Global.GetResource()

		If This.IsOk
			This.InvocarOtraApp( loRes, "MNC", "Cliente", "LeerIdpDivxNroClienteSuc", lnCodigo, lnSubCodigo) 
		EndIf

		If This.IsOk
			With loRes.GetRs("ProvCli") 
				If .RecordCount > 0
					lnIdP 		= .Fields("IdP").Value 
					lnDivision 	= .Fields("Division").Value 
				Else
					This.Err.SetNew( 2, "No se pudo obtener el Proveedor del Cliente correspondiente al Codigo: " + Str(lnCodigo)  + " - SubCodigo: " + Str(lnSubCodigo) ) 
				Endif
			EndWith
		EndIf

		loRes = Null
		
		Return Iif(This.IsOk, '', null) 
	EndFunc

	*===================================================================	
	Function ObtenerSecuenciaCompCtaCte(lnIdTipoCompInt, lnIdEmpresa, lcNroCompExt, lnIdP, lnIdbCompInt, lnIdMovInt, lcNumeroSAP, lcOrigen, lcNumeroSAPComp) 
	*===================================================================
		* Obtengo la Secuencia de la OP de la Cta. Cte. Actual por IdTipoCompInt, IdEmpresa y Número Legal 
		* Modificado el 04-06-2007 por Diego Piña
		* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
			Local lnIdbCompInt, lnIdMovInt 
			Local loRsCtaCte 	as ADODB.RecordSet 
			Local loRes, lcmensaje
 
			*!* Modificado 25/09/2006 Log de errores de proceso
			
			loRes = This.Global.GetResource() 
			
						
			* Modificado el 22/02/2007 se incorpora NumeroSAP del comprobante
			If lnIdTipoCompInt <> TIPOCOMP_OP
				lcmensaje = Iif (Empty(lcNumeroSAPComp), "", "NumeroSAPComp: " + Alltrim(lcNumeroSAPComp) + " ")
			ELSE
				lcmensaje = "" 
			EndIf
			
			If This.IsOk 
				With This.CrearNuevaEnt('CtaCte', loRes) 
					If Not .IsOk
						If Not Empty (lcNumeroSAP)
							This.ErrorDatosActual = .T.
							This.CargarErrorLogProceso (lcNumeroSAP, lcmensaje + "Función = ObtenerSecuenciaCompCtaCte / NroComp: " + Alltrim(lcNroCompExt) + " " + Alltrim(.err.Msg), "T", lcOrigen, ;
														null, null, null, null, 3)
							This.Err.SetFrom( .Err, .Err.Value)
						Else
							This.Err.SetFrom( .Err, .Err.Value)						
						EndIf
					Else
						.LeerxTCIntEmpNroComp(lnIdTipoCompInt, lnIdEmpresa, lcNroCompExt, lnIdp, lcNumeroSAPComp) 
						If Not .IsOk
							If Not Empty (lcNumeroSAP)
								This.ErrorDatosActual = .T.
								This.CargarErrorLogProceso (lcNumeroSAP, lcmensaje + "Función = ObtenerSecuenciaCompCtaCte / NroComp: " + Alltrim(lcNroCompExt) + " " + Alltrim(.err.Msg), "T", lcOrigen, ;
															null, null, null, null, 3)
								This.Err.SetFrom( .Err, .Err.Value)
							Else
								This.Err.SetFrom( .Err, .Err.Value)
							EndIf
						Else 
							If Not loRes.IsTable("CtaCte") 
								This.Err.setnew( 2, "No existe la tabla CtaCte" ) 								
								If Not Empty (lcNumeroSAP)
									This.ErrorDatosActual = .T.
									This.CargarErrorLogProceso (lcNumeroSAP, lcmensaje + "Función = ObtenerSecuenciaCompCtaCte / NroComp: " + Alltrim(lcNroCompExt) + " " + Alltrim(This.err.Msg), "T", lcOrigen, ;
																null, null, null, null, 3)
								EndIf
							Else 								
								loRsCtaCte = loRes.GetRs("CtaCte") 
								If loRsCtaCte.RecordCount > 0 
									lnIdbCompInt 	= loRsCtaCte.Fields("IdbCompInt").Value 
									lnIdMovInt 		= loRsCtaCte.Fields("IdMovInt").Value 
								Else 
									If Not Empty (lcNumeroSAP)
										IF EMPTY(lcNumeroSAPComp)
											lcNumeroSAPComp = Null
										ENDIF
										This.ErrorDatosActual = .T.
										This.CargarErrorLogProceso (lcNumeroSAP, lcmensaje + "No se pudo obtener la Secuencia del Comprobante TipoComp: " + Alltrim(Str(lnIdTipoCompInt)) + " - Empresa : " + Alltrim(Str(lnIdEmpresa)) + " Número: " + Alltrim(lcNroCompExt), ;
						 							"D", lcOrigen, lcNumeroSAPComp, null, null, null, 7) 
									Else
										This.Err.SetNew( 2, "No se pudo obtener la Secuencia del Comprobante TipoComp: " + Alltrim(Str(lnIdTipoCompInt)) + " - Empresa : " + Alltrim(Str(lnIdEmpresa)) + " Número: " + Alltrim(lcNroCompExt)) 
									EndIf
								EndIf 
							EndIf 
						EndIf 
					EndIf 
				EndWith 
			EndIf 
			
			loRes 		= null 
			loRsCtaCte 	= null 
			
		Return Iif(This.IsOk, '', null) 
	EndFunc
	*===================================================================	
	Function ObtenerIdb(lnCC, lcNumeroSAP, lcOrigen, lcNumeroSAPComp) 
	*===================================================================
		* Obtengo el Idb a partir de un CC 
		* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local loRes, lnIdb, lcmensaje
		
		*!* Modificado 25/09/2006 Log de errores de proceso

		loRes = This.Global.GetResource()
		
		If This.IsOk
			This.InvocarOtraApp( loRes, "MNL", "CC", "LeerxCCTipo", lnCC) 
		EndIf
		
		* Modificado el 22/02/2007 se incorpora NumeroSAP del comprobante
		lcmensaje = Iif (Empty(lcNumeroSAPComp), "", "NumeroSAPComp: " + Alltrim(lcNumeroSAPComp) + " ")

		If This.IsOk
			With loRes.GetRs("CC")
				If .RecordCount > 0
					lnIdb 			= .Fields("Idb").Value 
				Else 
					If Not Empty (lcNumeroSAP)
						IF EMPTY(lcNumeroSAPComp)
							lcNumeroSAPComp = Null
						ENDIF
						This.ErrorDatosActual = .T.
						This.CargarErrorLogProceso (lcNumeroSAP, lcmensaje + "No se pudo obtener el Idb correspondiente al CC: " + Alltrim(Str(lnCC)),;
							"D", lcOrigen, lcNumeroSAPComp, null, null, null, 2)
					Else
						This.Err.SetNew( 2, "No se pudo obtener el Idb correspondiente al CC: " + Alltrim(Str(lnCC)))				
					EndIf
				Endif
			EndWith
		Else 
			If Not Empty (lcNumeroSAP)
				IF EMPTY(lcNumeroSAPComp)
					lcNumeroSAPComp = Null
				ENDIF
				This.ErrorDatosActual = .T.
				This.CargarErrorLogProceso (lcNumeroSAP, lcmensaje + "Función = ObtenerIdb / " + Alltrim(This.err.Msg), "T", lcOrigen, ;
											lcNumeroSAPComp, null, null, null, 3)
			EndIf
		EndIf

		loRes = Null
		
		Return Iif(This.IsOk, lnIdb, null) 
	EndFunc

	*===================================================================	
	Function ObtenerIdEmpresa(lnCC, lcNumeroSAP, lcOrigen) 
	*===================================================================
		* Obtengo el IdEmpresa a partir de un CC 
		* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local loRes, lnIdEmpresa 

		*!* Modificado 25/09/2006 Log de errores de proceso
		
		loRes = This.Global.GetResource()
		
		If This.IsOk
			This.InvocarOtraApp( loRes, "MNL", "CC", "LeerxCCTipo", lnCC) 
		EndIf

		If This.IsOk
			With loRes.GetRs("CC")
				If .RecordCount > 0
					lnIdEmpresa 		= .Fields("IdEmpresa").Value 
				Else
					If Not Empty (lcNumeroSAP)
						This.ErrorDatosActual = .T.
						This.CargarErrorLogProceso (lcNumeroSAP, "No se pudo obtener la Empresa correspondiente al CC: " + Alltrim(Str(lnCC)), ;
						 								"D", lcOrigen, null, null, null, null, 8) 
					Else
						This.Err.SetNew( 2, "No se pudo obtener la Empresa correspondiente al CC: " + Alltrim(Str(lnCC))) 
					EndIf
				Endif
			EndWith
		Else 
			If Not Empty (lcNumeroSAP)
				This.ErrorDatosActual = .T.
				This.CargarErrorLogProceso (lcNumeroSAP, "Función = ObtenerIdEmpresa / " + Alltrim(This.err.Msg), "T", lcOrigen, ;
											null, null, null, null, 3)
			EndIf
		EndIf

		loRes = Null
		
		Return Iif(This.IsOk, lnIdEmpresa, null) 
	EndFunc

*!*		*===================================================================	
*!*		Function ObtenerPrefijoInternoCC(lnIdb) 
*!*		*===================================================================
*!*			Local lnPrefijoInterno, loRes 
*!*			
*!*			loRes = This.Global.GetResource()
*!*			
*!*			If This.IsOk
*!*				This.InvocarOtraApp( loRes, "MNL", "CC", "LeerPrefijo", lnIdb)
*!*			EndIf
*!*			
*!*			If This.IsOk
*!*				With loRes.GetRs("CC")
*!*					If .RecordCount > 0
*!*						lnPrefijoInterno = .Fields("PrefInterno").Value
*!*					Else
*!*						This.Err.SetNew( , "No se pudo obtener el prefijo interno" ) 
*!*					Endif
*!*				EndWith
*!*			EndIf
*!*			
*!*			loRes = Null
*!*			
*!*			Return Iif(This.IsOk, lnPrefijoInterno, null)
*!*		EndFunc

*!*		*===================================================================
*!*		Function TraerDatosImpCC(lnIdb) 
*!*		*===================================================================
*!*			Local lcXmlDatosImp
*!*			Local lcXmlStruct
*!*			Local myres

*!*			lcXmlDatosImp = This.InvocarOtraAPP( "TS.ATT", "MNL", "CC", "ListarDatosImp", lnIdb)

*!*			If This.IsOk
*!*				lcXmlStruct = "Idb I, CC I, Descrip C(30), IdEmpresa I, IdRegion I, FhInicioActividades D, " ;
*!*					+ "Calle C(40), Nro C(10), Piso C(5), Oficina C(5), Dpto C(3), CPostal C(15), IdOrden I, " ;
*!*					+ "IIBB I, IIII I, IdTipoComp I, IdTipoCompDet I, TipoCAI C(1), CAI I, FhDesde D, FhHasta D, " ;
*!*					+ "CalleBoca C(40), NroBoca C(10), PisoBoca C(5), OficinaBoca C(5), CPostalBoca C(15), IdOrdenBoca I, PD C(1), IdTipo C(1)"
*!*				myres = This.Global.GetResource()
*!*				myres.settabledef( 0, , ,"DatosImp", lcXmlStruct)
*!*				myres.DefaultTableType = 'C'
*!*				myres.ReqFormats = 'TS.ATT'
*!*				myres.Load(lcXmlDatosImp)
*!*			Else
*!*				This.Err.setnew( , "No se pudieron obtener los datos impositivos del CC" ) 
*!*			Endif

*!*			lcXmlDatosImp 	= Null
*!*			myres			= Null

*!*			Return Iif(This.IsOk, '', Null)
*!*		Endfunc

	*===================================================================
	* Prov Function SAPPrepararFacturasTercerosModificar() 
	Function SAPPrepararFacturasTercerosModificar(lcTabla, lcOrigen) 
	*===================================================================
		* Preprara el Xml de la Cabecera de Facturas (Modificar) 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		Local lcXmlFacTerceros 
		Local loRsCab 		as ADODB.RecordSet 
		Local loRsFacTerceros as ADODB.RecordSet 
		Local loFacTerceros	as Object 
		* Local lnIdFact 
		Local lnIdTipoComp 
		Local lnCCAnt &&, lnCodigoAnt, lnSubCodigoAnt 
		Local lnIdb, lnIdEmpresa, lnIdRegion, lnIdCliente, lnIdSucursal 
		* Local lnPrefijo 
		Local lcOldMark    
		Local lcOldSetDate 
		
		*-- 25/10/2006 Configuracion del formato de fecha para que tome AAAA-MM-DD 
		*   en lugar del formato convencional con '/' Gabriel González
		
		lcOldMark    = Set('MARK')
		lcOldSetDate = SET('DATE')
		Set Mark TO '/'
	    Set Date to french  && Formato dd/mm/aa


		lnCCAnt = 0 
		*  lnCodigoAnt = 0 
		*  lnSubCodigoAnt = 0 

		If This.IsOk 
			* Prov loRsCab 		= This.Res.GetRs("SAPCtaCteCli") 
			loRsCab 		= This.Res.GetRs(lcTabla) 
			loRSCab.Filter 	= 'Origen =' + "'A'" 
		EndIf 

		If This.IsOk
			loFacTerceros = This.CrearNuevaEnt('FacComprobaTer') 
			If This.IsOk
				lcXmlFacTerceros = loFacTerceros.CrearCursorSAPModificar() 
				If Not loFacTerceros.IsOk 
					This.Err.SetFrom( loFacTerceros.Err ) 
				EndIf
			EndIf
		EndIf 
		
		If This.IsOk
			This.XmltoRes(lcXmlFacTerceros) 

			If This.Res.IsTable("FacComprobaTerModificar") 
				loRsFacTerceros = This.Res.GetRs("FacComprobaTerModificar") 
			EndIf 
		EndIf

		*!* Modificado 18/09/2006 Log de errores de proceso		
		This.ErrorDatosActual = .F.
		This.ErrorDatosAnterior = .F.
	
		If This.IsOk and loRsCab.RecordCount > 0 
			loRsCab.MoveFirst 
			DO While Not loRsCab.EOF And This.IsOk
			
				If This.IsOk 
					* lnIdTipoComp = This.ObtenerIdTipoComp(loRsCab.Fields("IdTipoCompDet").Value) 
					lnIdTipoComp = Val(Left(loRsCab.Fields("NroSecuenciaSGC").Value, 2)) 
				Endif 
				
				* If InList(lnIdTipoComp, 5, 7, 8) 
				If InList(lnIdTipoComp, TIPOCOMPFACTURAS, TIPOCOMPNOTAS_CREMP, TIPOCOMPNOTAS_DBEMP) 
					* Obtengo el Idb a partir del CC 
					
					*!* Modificado 18/09/2006 Log de errores de proceso
					If This.IsOk and (loRsCab.Fields("CC").Value <> lnCCAnt or This.ErrorDatosAnterior) 
						This.ObtenerDatosCC(loRsCab.Fields("CC").Value, @lnIdb, @lnIdEmpresa, @lnIdRegion, ;
												loRsCab.Fields("NumeroSAP").Value, lcOrigen) 

						* If This.IsOk 
						* 	lnPrefijo = This.ObtenerPrefijoInternoCC(lnIdb) 
						* EndIf 

						If This.IsOk and Not This.ErrorDatosActual
							lnCCAnt = loRsCab.Fields("CC").Value 
						Endif 
					EndIf

					*  Obtengo el IdCliente a partir del NroCliente 
					*  If This.IsOk and ((loRsCab.Fields("Codigo").Value <> lnCodigoAnt) or (loRsCab.Fields("SubCodigo").Value <> lnSubCodigoAnt)) 
					*  	This.ObtenerDatosCliente(loRsCab.Fields("Codigo").Value, loRsCab.Fields("SubCodigo").Value, @lnIdCliente, @lnIdSucursal) 
					*  	If This.IsOk 
					*  		lnCodigoAnt = loRsCab.Fields("Codigo").Value 
					*  		lnSubCodigoAnt = loRsCab.Fields("SubCodigo").Value 
					*  	EndIf 
					*  EndIf

					* If This.IsOk 
					* 	With This.CrearNuevaEnt('Contador') 
					* 		If Not .IsOk
					* 			This.Err.SetFrom( .Err, .Err.Value)
					* 		Else
					* 			lnIdFact = .ObtenerIdFact(lnIdb, lnIdTipoComp) 
					* 			If Not .IsOk
					* 				This.Err.SetFrom( .Err, .Err.Value)
					* 			Endif
					* 		Endif
					* 	Endwith
					* Endif 

					*!* Modificado 18/09/2006 Log de errores de proceso
					*-- 06/11/2006 Gabriel Gonzalez Cambio el formato de la fecha porque invierte el dia por el mes
					If This.IsOk and Not This.ErrorDatosActual 
						With loRsFacTerceros 
							.AddNew
							.Fields("IdTipoComp").value 		= lnIdTipoComp 
							.Fields("Idb").value 				= lnIdb 
							.Fields("IdFact").value 			= Right(loRsCab.Fields("NroSecuenciaSGC").Value, 8) 
							.Fields("Prefijo").value 			= Left(loRsCab.Fields("NroComp").Value, this.lnLongPrefijo) &&Rollback Prefijos Left(loRsCab.Fields("NroComp").Value, this.lnLongPrefijo)
							.Fields("NroFactura").value 		= Right(loRsCab.Fields("NroComp").Value, 8) 
							*--cambiado el 06/11/06 GG
							*.Fields("FhGeneracion").value 		= loRsCab.Fields("FhGeneracion").Value 
							*.Fields("FhImpContable").value 		= loRsCab.Fields("FhImpContable").Value 
							*
							.Fields("FhGeneracion").value 		= Right(loRsCab.Fields("FhGeneracion").Value,4) + '-' + Substr(loRsCab.Fields("FhGeneracion").Value,4,2)+ '-' + Left(loRsCab.Fields("FhGeneracion").Value,2) 
							.Fields("FhImpContable").value 		= Right(loRsCab.Fields("FhImpContable").Value,4) + '-' + Substr(loRsCab.Fields("FhImpContable").Value,4,2) + '-' +Left(loRsCab.Fields("FhImpContable").Value,2)
							*-- fin 06/11/06
							.Fields("MontoPendiente").value 	= loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value 
							.Fields("MontoOriginal").value 		= loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value 

							*!* Modificado 15/09/2006 Log de errores de proceso
							.Fields("NumeroSAP").value			= loRsCab.Fields("NumeroSAP").Value

						EndWith 
					EndIf 
				EndIf
				loRsCab.MoveNext 
				
				*!* Modificado 18/09/2006 Log de errores de proceso
				This.ErrorDatosAnterior = This.ErrorDatosActual
				This.ErrorDatosActual = .F.	
			EndDo
		EndIf

		If This.IsOk 
			loRSCab.Filter 	= '' 
		EndIf 
		
		If This.IsOk 
			loRsFacTerceros.UpdateBatch 
		EndIf 
		
		loRsCab 			= null 
		loFacTerceros		= null 
		loRsFacTerceros 	= null 
		lcXmlFacTerceros	= null 

		Set Mark to &lcOldMark.
	    Set Date to &lcOldSetDate.

		Return Iif(This.IsOk, This.Res.Save("FacComprobaTerModificar"), null) 
	EndFunc	

	*===================================================================
	Function LeerNodo_XmlControl(lcXml) 
	*===================================================================
		* Busca el nodo indicado dentro del Xml, y lo convierte en cursor mediante la función XmlToCursor 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	
		*-- parsea el XML a un DOM (no genera tablas ni RS)
		If not This.Res.LoadAny( lcXml) 
			This.Err.SetFrom( This.Res.Err, This.Res.Err.Value)
		EndIf 

		*-- genera cursor/es por cada tabla contenida en el XML
		If This.IsOk
			If not This.Res.NodeToCursor("//cabecera", "SAPXmlControlCab",; 
				"Schemas\SAPXmlControl_Cab.xsd") 
					This.Err.SetFrom( This.Res.Err, This.Res.Err.Value)
			EndIf 
		EndIf 

		*-- genera cursor/es por cada tabla contenida en el XML
		If This.IsOk
			If not This.Res.NodeToCursor("//detalle", "SAPXmlControlDet",; 
				"Schemas\SAPXmlControl_Det.xsd") 
					This.Err.SetFrom( This.Res.Err, This.Res.Err.Value)
			EndIf 
		EndIf 

 		Return Iif(This.IsOk, '', null ) 
	EndFunc 

	*===================================================================
	Function GenerarXmlControlAux() 
	*===================================================================
		* Arma el Xml con los Cursores (SAPXmlControlCab y SAPXmlControlDet) 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local lcXml 
		Local lcTablas 
		Local loResAux as ADODB.RecordSet 

		*-- armo el Xml con los Cursores (SAPXmlControlCab y SAPXmlControlDet) 
		If This.IsOk 
			If Used("SAPXmlControlCab") and Used("SAPXmlControlDet") 
				lcTablas = "SAPXmlControlCab,SAPXmlControlDet" 
				
				loResAux = This.Global.GetResource() 
				loResAux.SetReqFormats( "DS.ADO" ) 
				loResAux.DefaultTableType = 'R' 
				loResAux.AddCursor( "SAPXmlControlCab" ) 
				loResAux.AddCursor( "SAPXmlControlDet" ) 
				lcXml = loResAux.Save(lcTablas) 
				loResAux.Reset() 
				loResAux = Null 
				
				Use in SAPXmlControlCab 
				Use in SAPXmlControlDet 
			Else 
				If Used("SAPXmlControlDet") 
					This.Err.setnew( 2, "No se pudo crear la tabla SAPXmlControlCab" ) 
				Else 
					If Used("SAPXmlControlCab") 
						This.Err.setnew( 2, "No se pudo crear la tabla SAPXmlControlDet" ) 
					Else 
						This.Err.setnew( 2, "No se pudieron crear las tablas SAPXmlControlCab y SAPXmlControlDet" ) 
					EndIf 
				EndIf 
			EndIf 
		EndIf 

		lcTablas 		= null 
	
 		Return Iif(This.IsOk, lcXml, null ) 
	EndFunc 

	*===================================================================
	Function CrearCursorXmlControl() 
	*===================================================================
		* Crea el cursor para Insertar el XmlControl 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		Local loRes, lcXml 

		Create Cursor CurXmlControl( ; 
			IdControl C(10),; 
			TsControl D,; 
			NumeroSAP C(18); 
			)

		loRes = This.Global.GetResource()
		loRes.SetReqFormats("DS.ADO")
 		loRes.AddCursor ("CurXmlControl", "XmlControl") 

		lcXml = loRes.Save()

		Use In CurXmlControl 

		loRes = Null 
		
		Return lcXml 
	EndFunc 

	*===================================================================
	Function SAPPrepararXmlControl(lcIdControl, ldFecha) 
	*===================================================================
		* Preprara el Xml para Insertar el XmlControl 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		Local lcXmlControl 
		Local loRsCab 		as ADODB.RecordSet 
		Local loRsDet 		as ADODB.RecordSet 
		Local loRsXmlControl as ADODB.RecordSet 

		If This.IsOk 
			loRsCab 		= This.Res.GetRs("SAPXmlControlCab") 
		EndIf 

		If This.IsOk 
			loRsDet 		= This.Res.GetRs("SAPXmlControlDet") 
		EndIf 

		If This.IsOk
			lcXmlControl = This.CrearCursorXmlControl() 
		EndIf 
		
		If This.IsOk
			This.XmltoRes(lcXmlControl) 

			If This.Res.IsTable("XmlControl") 
				loRsXmlControl = This.Res.GetRs("XmlControl") 
			EndIf 
		EndIf

		If This.IsOk and loRsCab.RecordCount = 1 
			loRsCab.MoveFirst 
			lcIdControl 	= loRsCab.Fields("IdControl").Value 
			ldFecha 		= loRsCab.Fields("Fecha").Value 
		Else 
			This.Err.setnew( 2, "XmlControl sin Cabecera" ) 
		EndIf 

		If This.IsOk and loRsDet.RecordCount > 0 
			loRsDet.MoveFirst 
			DO While Not loRsDet.EOF And This.IsOk 
				With loRsXmlControl 
					.AddNew
					.Fields("IdControl").value 			= lcIdControl 
					.Fields("TsControl").value 			= ldFecha 
					.Fields("NumeroSAP").value 			= loRsDet.Fields("NumeroSAP").Value 
				EndWith 
				loRsDet.MoveNext 
			EndDo 
		Else 
			This.Err.setnew( 2, "XmlControl sin Detalle" ) 
		EndIf 
		
		loRsCab 		= null 
		loRsDet 		= null 
		loRsXmlControl 	= null 
		lcXmlControl 	= null 
	
		Return Iif(This.IsOk, This.Res.Save("XmlControl"), null) 
	EndFunc	

	*===================================================================
	Function SAPXmlControlInsertar(lcXml) 
	*===================================================================
		*- Inserto el XmlControl 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local lcPrefijoSp 
		Local loRs As adodb.recordset

		Local lcRet

		lcRet = Null

		This.NomTabla = 'XmlControl' 

		lcPrefijoSp 	= This.PrefijoSp 
		This.PrefijoSp 		= 'SAPCtaCte_' 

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

				lcRet = This.ProcInsertar("XmlControlInsertar") 
				If Not This.IsOk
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

		This.PrefijoSp 	= lcPrefijoSp 
		lcPrefijoSp  = null 
		
		loRs = null 

*!*			Return lcRet
		Return Iif(This.IsOk, lcRet, Null) 
	EndFunc 

	*===================================================================
	Function SAPEliminarCtrlErrorLog(lcXml, lcNomTabla, lcOrigen) 
	*===================================================================
		*- Elimina el/los registro/s por NumeroSAP, luego de que el Comprobante enviado desde SAP 
		*- se haya podido actualizar/grabar en la Cuenta Corriente Cliente/Proveedor 
		*- 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		*!* Modificado 22/09/2006 Log de errores de proceso

		Local lcNomTabla_Aux 

		Local lcPrefijoSp 
		Local loRs As adodb.recordset

		Local lcRet

		lcRet = Null

		lcNomTabla_Aux = This.NomTabla 
		This.NomTabla = lcNomTabla 

		lcPrefijoSp 	= This.PrefijoSp 
		This.PrefijoSp 		= 'SAPCtaCte_' 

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
				lcRet =	This.ProcEjecutarRet("EliminarCtrlErrorLog", loRs.Fields("NumeroSAP").Value) 
				If Not This.IsOk
					With This.CrearNuevaEnt('SAPCtaCte') 
						.CargarErrorLogProceso(loRs.Fields("NumeroSAP").Value, ;
												"Función = BizSAPCtaCte.SAPEliminarCtrlErrorLog \ " + This.err.Msg, ;
												 "T", lcOrigen, null, null, null, null, 3) 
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

		This.PrefijoSp 	= lcPrefijoSp 
		lcPrefijoSp  = null 

		This.NomTabla = lcNomTabla_Aux 
		lcNomTabla_Aux = null 
		
		loRs = null 

*!*			Return lcRet
		Return Iif(This.IsOk, lcRet, Null) 
	EndFunc 
	
	*===================================================================
	Function SAPEliminarRepositorio(lcXml, lcNomTabla) 
	*===================================================================
		*- Elimina del repositorio el/los registro/s por CC/NroComp, luego de que el 
		*- Comprobante enviado desde SAP se haya podido actualizar/grabar en 
		*- la Cuenta Corriente Cliente/Proveedor
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local lcNomTabla_Aux 

		Local lcPrefijoSp 
		Local loRs As adodb.recordset

		Local lcRet

		lcRet = Null

		lcNomTabla_Aux = This.NomTabla 
		This.NomTabla = lcNomTabla 

		lcPrefijoSp 	= This.PrefijoSp 
		This.PrefijoSp 		= 'SAPCtaCteProv_' 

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
				lcRet =	This.ProcEjecutarRet("EliminarxProvRep", loRs.Fields("CC").Value, loRs.Fields("NroComp").Value) 
				If Not This.IsOk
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

		This.PrefijoSp 	= lcPrefijoSp 
		lcPrefijoSp  = null 

		This.NomTabla = lcNomTabla_Aux 
		lcNomTabla_Aux = null 
		
		loRs = null 

*!*			Return lcRet
		Return Iif(This.IsOk, lcRet, Null) 
	EndFunc 

	*===============================================================================================================
	Function SAPPrepararMoviStock(lcXML) 
	*---------------------------------------------------------------------------------------------------------------	
	*-- (08/05/06) Hecho x Diego Piña: Especificación sacada de la reunión del día 7/11/2005 con el equipo de logística (Gerardo Colacce)
	*===============================================================================================================
		LOCAL lcEstructura
		LOCAL lcXmlStock, lcXmlNMS
		Local lcXmlFacturas, lcXmlArticulos, lcXMLIdb, lcXmlCC, lcXmlID, lxXmlArti, lcXMLArts 
		Local loRSArts as ADODB.RecordSet 
		LOCAL lcSeteoFecha
		
		lcSeteoFecha = SET('Date')
		SET DATE TO British
		
		If Used("FactArticulos") 
			Use In FactArticulos 
		EndIf 

		IF This.IsOk
			WITH This.Global.GetResource()
				.defaulttabletype = 'C'
				.ReqFormats = 'DS.ADO'
				.Load(lcXML) 
			Endwith
		Endif
		
		IF This.IsOk
*!*				SELECT idtipocomp, idb, idfact, nrofactura, prefijo, fhgeneracion, fhImpContable ; &&Se agrega el Campo fhImpcontable EFC 3886 
*!*				FROM FacComprobaTerModificar INTO CURSOR FactArticulos ReadWrite                   &&GJK 20131004
			SELECT idtipocomp, idb, idfact, nrofactura, prefijo, fhgeneracion ; &&Se elimina el Campo fhImpcontable EFC 4114 
			FROM FacComprobaTerModificar INTO CURSOR FactArticulos ReadWrite    &&GJK 20131111
		Endif
		
		*!* Busco los artículos de las facturas
		IF This.IsOk
			WITH This.Global.GetResource()
				.DefaultTableType = 'C'
				.ReqFormats = 'TS.ATT'
				.AddCursor('FactArticulos')
				lcXmlFacturas = .Save()
			ENDWITH
		Endif
		
		IF This.IsOk
			lcXmlArticulos = This.ListarArticulos(lcXmlFacturas, 'FactArticulos')
		Endif
		
		If This.IsOk
			WITH This.Global.GetResource()
*!*					lcEstructura = "idtipocomp I, idb I, idfact I, idtipocompdet I, fhgeneracion D, fhimpcontable D, prefijo C(4), "; &&Se agrega el Campo fhImpcontable EFC 3886 
*!*			      				 + "nrofactura C(8), id I, scanning C(20), uxb I, cantidad N(15,3), kilos N(18,3), "; &&GJK 20131004
*!*			      				 + "costounitario Y, Emision C(1)"
				lcEstructura = "idtipocomp I, idb I, idfact I, idtipocompdet I, fhgeneracion D, prefijo C(13), "; &&Se elimina el Campo fhImpcontable EFC 4114 
		      				 + "nrofactura C(8), id I, scanning C(20), uxb I, cantidad N(15,3), kilos N(18,3), "; &&GJK 20131111
		      				 + "costounitario Y, Emision C(1)"
				.DefaultTableType = 'C'
				.SetTableDef ("Articulos", , ,"Articulos", lcEstructura)
				.ReqFormats = 'DS.ADO'
				.load(lcxmlArticulos)
			Endwith
		Endif
		
		*!* Busco datos de los CC
		IF This.IsOk
			SELECT DISTINCT idb FROM Articulos INTO CURSOR idb
			WITH This.Global.GetResource()
				.DefaultTableType = 'C'
				.ReqFormats = 'TS.ATT'
				.AddCursor ('idb')
				lcXMLIdb = .save()
			Endwith
			
			IF This.IsOk
				lcXmlCC = This.InvocarOtraAPP( "TS.ATT", "MNL", "CC", "ListarxXmlIdb", lcXMLIdb, 'idb') 
			Endif
			
			IF This.IsOk
				WITH This.Global.GetResource()
					lcEstructura = "Idb I, CC I, PD c(1), IdTipo C(1)"
					.defaultTableType = 'C'
					.SetTableDef(0, , ,"CC", lcEstructura)
					.load(lcXmlCC)
				Endwith
			Endif
		Endif
		
		*!* Busco datos de los Artículos
		IF This.IsOk
			SELECT DISTINCT id FROM Articulos INTO CURSOR Arts

			WITH This.Global.GetResource()
				.DefaultTableType = 'C'
				.ReqFormats = 'TS.ATT'
				.AddCursor("Arts") 
				lcXmlID = .Save()
			Endwith
		
			IF This.IsOk
				lxXmlArti = This.InvocarOtraAPP( "TS.ATT", "MNA", "ArtiAtributos", "ListarXmlPesIngPiezasxId", lcXmlID, 'Arts') 
			Endif
			
			IF This.IsOk
				WITH This.Global.GetResource()
					lcEstructura = "id I, Pesable C(1), IngresoPiezas c(1)"
					.DefaultTableType = 'C'
					.ReqFormats = 'DS.ADO'
					.SetTableDef(0, , ,"CaractArti", lcEstructura)
					.load(lxXmlArti)
				Endwith
			Endif
		Endif
		
		*!* Armo el curosr final de donde voy a llenar los datos de la estructura para mover stock
		IF This.IsOk
			* Bianca Castro | Baufest: Matis 4680 - El proceso de Impacto de Comprobantes de SAP en CTA CTE está fallando.
			* Se pone una linea en blanco despues del comentario siguiente porque el mismo termina con ; lo cual invalida la instrucccion que esta a continuacion
*!*				SELECT a.idtipocomp, a.idb, a.idfact, a.nrofactura, a.prefijo, a.fhgeneracion, a.fhimpcontable, c.emision, c.idtipocompdet, ; &&Se agrega el Campo fhImpcontable EFC 3886 
*!*						b.PD, b.IdTipo, c.Scanning, c.id, c.Uxb, c.cantidad, c.costounitario, d.Pesable, d.IngresoPiezas ;                    &&GJK 20131004

			SELECT a.idtipocomp, a.idb, a.idfact, a.nrofactura, a.prefijo, a.fhgeneracion, c.emision, c.idtipocompdet, ; &&Se elimina el Campo fhImpcontable EFC 4114 
					b.PD, b.IdTipo, c.Scanning, c.id, c.Uxb, c.cantidad, c.costounitario, d.Pesable, d.IngresoPiezas ;   &&GJK 20131111
			FROM FacComprobaTerModificar a ;
			INNER JOIN CC b ON a.idb = b.idb ;
			INNER JOIN Articulos c ON a.idtipocomp = c.idtipocomp AND a.idb = c.idb AND a.idfact = c.idfact ;
			INNER JOIN CaractArti d ON d.id = c.id ;
			INTO CURSOR FactArticulos ReadWrite
			
*!*				this.res.reset()
*!*				this.Res.AddCursor("FactArticulos") 
*!*				If Not This.Res.IsTable("FactArticulos") 
*!*					This.Err.setnew( , "No existe la tabla SAPCtaCteCli en el Xml enviado por SAP" ) 
*!*				Endif

			With This.Global.GetResource()
				.DefaultTableType = 'C'
				.ReqFormats = 'DS.ADO'
				.AddCursor("FactArticulos")
				lcXMLArts = .save()
			Endwith

			With This.Global.GetResource()
				.DefaultTableType = 'R'
				.ReqFormats = 'DS.ADO'
				.Load(lcXMLArts)
				loRsArts = .GetRs("FactArticulos")
			EndWith
		Endif

		If This.IsOk
			* Create Cursor movistock(fecha d,idtipocompdet i,idbi i,idstockd i,idstockh i,Idb i,nrocomprobante i,idmov i,scanning c(20),uxb i,prefijo c(4),Id i,cantidad i,unidades i,motivo c(1),costorep N(15,3)	)
			lcXmlNMS = This.InvocarOtraAPP( "DS.ADO", "SGL", "MoviStock", "Nuevo")
			If This.IsOk
				With This.Global.GetResource()
					.ReqFormats = "DS.ADO"
					.DefaultTableType = "C"
					.Load(lcXmlNMS)
					Zap In MoviStock
				Endwith
			Endif
		Endif

		If This.IsOk And (loRSArts.RecordCount > 0)
			loRSArts.MoveFirst
			Do While Not loRSArts.Eof
*!*				IF loRsArts.Fields("IdTipo").Value # 'C' AND loRsArts.Fields("IdTipo").Value # 'D'
					IF loRsArts.Fields("Emision").Value = 'N'
						* Según las últimas definiciones, aunque sea PD mueve stock 
						* IF loRSArts.Fields("PD").Value = 'N'
							Select MoviStock
							Append Blank
							**Se cambia fhGeneracion x fhImpContable EFC 3886 GJK 20131004 
							*Replace fecha 			With	ctod(right(loRSArts.Fields("FhImpContable").Value,2) + '/' + substr(loRSArts.Fields("FhImpContable").Value,6,2) + '/' + left(loRSArts.Fields("FhImpContable").Value,4))
							**Se cambia  fhImpContable x fhGeneracion EFC 4114 GJK 20131111 
							Replace fecha 			With	ctod(right(loRSArts.Fields("FhGeneracion").Value,2) + '/' + substr(loRSArts.Fields("FhGeneracion").Value,6,2) + '/' + left(loRSArts.Fields("FhGeneracion").Value,4))
							Replace idtipocompdet 	With	loRSArts.Fields("IdTipoCompDet").Value
							Replace idbi 			With	loRSArts.Fields("Idb").Value
							IF loRSArts.fields("idtipocomp").Value = 7
								*-- DIEGO PIÑA: 09/11/2006
								*-- Se comenta porque Fede dijo que hay que hacerlo directamente cuando ser recibe el comp legal.
*!*								Replace idstockd 		With	8
								Replace idstockd 		With	0
								Replace idstockh 		With	1
							ELSE
								Replace idstockd 		With	8
								Replace idstockh 		With	0
							ENDIF
							Replace Idb 			With	loRSArts.Fields("Idb").Value
							Replace idmov 			With	loRSArts.Fields("IdFact").Value
							Replace prefijo 		With	Int(Val(loRSArts.Fields("Prefijo").Value))
							
							*-- Se completa en el t_insertar
							Replace nrocomprobante 	With	loRSArts.Fields("NroFactura").value 
							Replace Id 				With	loRSArts.Fields("Id").Value

							*-- Siempre va a ser PD, por lo tanto se tiene que completar el scanning y el uxb con lo que viene.
							*-- Si fuese local se tendría que completar el scanning en blanco y el uxb con 1
							IF LoRSArts.Fields("PD").value = 'S'
								Replace scanning 	With	loRSArts.Fields("Scanning").Value
								Replace uxb 		With	loRSArts.Fields("Uxb").Value && Si es PD, sino 1
							ELSE
								Replace scanning 	With	""
								Replace uxb 		With	1
							ENDIF
										
	*!*						IF loRSArts.Fields("Pesable").value = 'S'
								&& Si es Pesable o no, el dato viene en cantidad siempre.
								Replace cantidad	With	loRSArts.Fields("Cantidad").Value
	*!*						ELSE
	*!*							Replace Cantidad 	With	loRSArts.Fields("Cantidad").Value
	*!*						ENDIF

				*!*			Replace unidades 		With	IIF(loRSArts.fields("Kilos").value = 0, loRSArts.Fields("Cantidad").Value, 0)
							Replace motivo 			With	'E' && 'G' 
							Replace costorep		With	loRSArts.Fields("costounitario").Value
						* ENDIF
					ENDIF
*!*				ENDIF
				loRSArts.MoveNext
			ENDDO
			loRSArts.MoveFirst
		ENDIF
		If This.IsOk
			WITH This.Global.GetResource() 
				.ReqFormats = 'TS.ATT' 
				.AddCursor('MoviStock')
				lcXmlStock = .Save('MoviStock')
			Endwith
		Endif

		If Used("FactArticulos") 
			Use In FactArticulos 
		EndIf 

		If Used("Articulos") 
			Use In Articulos 
		EndIf 

		If Used("Idb") 
			Use In Idb 
		EndIf 

		If Used("CC") 
			Use In CC 
		EndIf 

		If Used("Arts") 
			Use In Arts 
		EndIf 

		If Used("CaractArti") 
			Use In CaractArti 
		EndIf 

		If Used("MoviStock")
			Use In MoviStock
		Endif

		If Used("FacComprobaTerModificar") 
			Use In FacComprobaTerModificar 
		EndIf 


		SET DATE TO &lcSeteoFecha

		loRsArts		= Null
		lcXmlNMS 		= null 
		lcXmlFacturas 	= null 
		lcXmlArticulos 	= null 
		lcXMLIdb 		= null 
		lcXmlCC 		= null 
		lcXmlID 		= null 
		lxXmlArti 		= null 
		lcEstructura 	= null 
		lcXMLArts 		= null 

		Return Iif(This.IsOk, lcXmlStock, Null)
	EndFunc 

	*===============================================================================================================
	Function ListarArticulos(lcXMLFacturas, lcTagXML)
	*---------------------------------------------------------------------------------------------------------------	
	*-- (08/05/06) Hecho x Diego Piña: Lista los artículos de las facturas de artículos que entran al SGC
	*===============================================================================================================	
		Local lcPrefijoSp 
		Local lcReqFormats 
		* Local lcXml 
		
		This.Res.Reset 
		
		lcPrefijoSp 	= This.PrefijoSp 
		lcReqFormats 	= This.Res.ReqFormats 
		
		This.PrefijoSp 		= 'SAPCtaCte_' 
		This.Res.ReqFormats = 'TS.ATT' 
		
		This.ProcListar("ListarArticulos", lcXMLFacturas, lcTagXML) 
		
		This.PrefijoSp 	= lcPrefijoSp 
		This.Res.ReqFormats = lcReqFormats 
		
		lcPrefijoSp  = null 
		lcReqFormats = null 
		
		* Return Iif(This.IsOk, This.Res.Save('Articulos'), Null) 
		Return Iif(This.IsOk, This.Res.Save(), Null) 
	EndFunc 

	*===================================================================
	Function CrearErrorLogProceso(lcNumeroSAP, lcDescrip, lcTipoError)
	** 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
	*===================================================================
		Create Cursor ErrorLogProc (NumeroSap C(18), Descrip C(254), TipoError C(1), Origen C(1), NumeroSAPComp C(18) NULL, ;
									IdTipoComp I NULL, IdB I NULL, IdMov I NULL, IdError I NULL)
	EndFunc

	*===================================================================
	Function CargarErrorLogProceso(lcNumeroSAP, lcDescrip, lcTipoError, lcOrigen, lcNumeroSAPComp, lnIdTipoComp, ;
									lnIdb, lnIdMov, lnIdError)
	** 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
	*===================================================================
		If Empty (lcNumeroSAP)
			This.err.setnew(2, "El Log de errores de proceso requiere un NumeroSAP")	
			Return null
		EndIf
		
		If Empty (lcDescrip)
			This.err.setnew(2, "El Log de errores de proceso requiere la descripción del error")		
			Return null
		EndIf
		
		If Empty (lcTipoError) or Not InList(lcTipoError, "D", "T")
			This.err.setnew(2, "El log de errores requiere un tipo de error valido")
			Return null
		EndIf
		
		If Empty (lcOrigen) or Not InList(lcOrigen, "P", "C", "O", "N")
			*!* "P" Proveedores, "C" Clientes, "O" Ordenes de Pago, "N" Confirmación de OP. 
			This.err.setnew(2, "El log de errores requiere un origen de error valido")
			Return null
		EndIf
		
		** 26/09/2006 Alejandro Valente: Verifico si existe el registro para no cargar duplicados
		** 25/08/2008 Diego Piña: Se agregan campos al logue de errores.

		Select ErrorLogProc
		Locate For ALLTRIM(NumeroSap) == ALLTRIM(lcNumeroSAP) AND ALLTRIM(Descrip) == ALLTRIM(lcDescrip) ;
			AND ALLTRIM(TipoError) == ALLTRIM(lcTipoError) AND ALLTRIM(Origen) == ALLTRIM(lcOrigen)
		IF Not Found()
			Insert Into ErrorLogProc Values (lcNumeroSAP, lcDescrip, lcTipoError, lcOrigen, lcNumeroSAPComp, lnIdTipoComp, ;
											 lnIdb, lnIdMov, lnIdError)
		ENDIF

	EndFunc

	*===================================================================
	Function i_CargarErrorLogProceso(lcNumeroSAP, lcDescrip, lcTipoError, lcOrigen, lcNumeroSAPComp, lnIdTipoComp, ;
									lnIdb, lnIdMov, lnIdError)
	** 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
	*===================================================================
		This.CargarErrorLogProceso(lcNumeroSAP, lcDescrip, lcTipoError, lcOrigen, lcNumeroSAPComp, lnIdTipoComp, ;
									lnIdb, lnIdMov, lnIdError)
		
		Return Iif(This.IsOk, '', null)
	EndFunc

	*===================================================================
	Function InsertarLogError(lcXml, lcTag) 
	*===================================================================
	* Grabo el Log de Error de Proceso
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcPrefijo

		lcPrefijo = This.PrefijoSp
		This.PrefijoSp = "SAPCtaCte_" 
		
		This.ProcEjecutar( "InsertarLogProceso", lcXml, lcTag) 
		
		This.PrefijoSp = lcPrefijo
		
		Return Iif(This.IsOk, '', Null) 
	
	EndFunc
	
	*===================================================================
	Function SAPEliminaModificaRepositorio(lcXml, lcNomTabla, lcSP, lcOrigen) 
	*===================================================================
		*- Elimina del repositorio el/los registro/s por CC/NroComp, luego de que el 
		*- Comprobante enviado desde SAP se haya podido actualizar/grabar en 
		*- la Cuenta Corriente Cliente/Proveedor
		*- 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local lcNomTabla_Aux 

		Local lcPrefijoSp 
		Local loRs As adodb.recordset

		Local lcRet
		Local lcPrefijo, loRes

		lcRet = Null

		lcNomTabla_Aux = This.NomTabla 
		This.NomTabla = lcNomTabla 

		*-- prepara datos y subentidades
*!*			If This.XmlToRes( lcXml)
		If This.IsOk 
			loRes = This.Global.GetResource()
			loRes.ReqFormats = "DS.ADO"
			loRes.DefaultTableType = "R"
			loRes.Load(lcXml)
			If Not This.IsOk
				This.err.setFrom (This.err)
			EndIf
			*This.XmlToRes( lcXml) 
		EndIf 
*!*				This.PrepararSubEnt()
*!*			EndIf 

		*-- revalida
		If This.IsOk 
			This.Revalidar( beTipoValInse)
		EndIf 

		If This.IsOk 
			loRs = loRes.GetRs(This.NomTabla)
			*loRs = This.Res.GetRs(This.NomTabla) 
		EndIf 

		lcPrefijo = This.PrefijoSp
		This.PrefijoSp = "SAPCtaCte_" 

		*-- realiza la accion
*!*			If This.IsOk
		If This.IsOk And loRs.RecordCount > 0
			loRs.MoveFirst
			Do While Not loRs.Eof
				lcRet =	This.ProcEjecutarRet(lcSP, loRs.Fields("NumeroSAP").Value) 
				If Not This.IsOk
					*!* Modificado 22/09/2006 Log de errores de proceso
					With This.CrearNuevaEnt('SAPCtaCte') 
						.CargarErrorLogProceso(loRs.Fields("NumeroSAP").Value, ;
												"Función = BizSAPCtaCte.SAPEliminaModificaRepositorio \ " + This.err.Msg, ;
												 "T", lcOrigen, null, null, null, null, 3) 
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

		This.PrefijoSp = lcPrefijo

		This.NomTabla = lcNomTabla_Aux 
		lcNomTabla_Aux = null 
		
		loRs = null 
		
		loRes = null
		
*!*			Return lcRet
		Return Iif(This.IsOk, lcRet, Null) 
	EndFunc 


	*===================================================================
	FUNCTION ListarErrores
	*===================================================================
		* Silvio Justiniano (Pantalla de control interfaces)
		* 26/08/08
		This.Res.ReqFormats = 'TS.ATT'
		This.ProcListar("ListarErrores") 
		Return Iif(This.IsOk, This.res.Save(), Null) 
	ENDFUNC
		
	*============================================================================================
	FUNCTION ListarLogErrxFhIdError(ldFechaDesde,ldFechahasta,lcOrigen,lnIdError,lnIdEstado)	
	*============================================================================================
		* Silvio Justiniano (Pantalla de control interfaces)
		* 26/08/08
		This.Res.ReqFormats = 'TS.ATT'
		This.ProcListarEx("ListarLogErrxFhIdError",ldFechaDesde,ldFechahasta,lcOrigen,lnIdError,lnIdEstado)	
		Return Iif(This.IsOk, This.res.Save(), Null) 
	ENDFUNC

	*============================================================================================
	FUNCTION ListarLogErrxFhNroSap(ldFechaDesde,ldFechahasta,lcOrigen,xmlNumeroSap,lcTag)	
	*============================================================================================
		* Silvio Justiniano (Pantalla de control interfaces)
		* 26/08/08
		This.Res.ReqFormats = 'TS.ATT'
		This.ProcListarEx("ListarLogErrxFhNroSAP",ldFechaDesde,ldFechahasta,lcOrigen,xmlNumeroSap,lcTag)	
		Return Iif(This.IsOk, This.res.Save(), Null) 
	ENDFUNC

	*============================================================================================
	FUNCTION ListarLogErrxFhSecuencia(ldFechaDesde,ldFechahasta,lcOrigen,xmlSecuencia,lcTag)	
	*============================================================================================
		* Silvio Justiniano (Pantalla de control interfaces)
		* 26/08/08
		This.Res.ReqFormats = 'TS.ATT'
		This.ProcListarEx("ListarLogErrxFhSecuencia",ldFechaDesde,ldFechahasta,lcOrigen,xmlSecuencia,lcTag)	
		Return Iif(This.IsOk, This.res.Save(), Null) 
	ENDFUNC

	*===================================================================
	FUNCTION ListarEstados
	*===================================================================
		* Silvio Justiniano (Pantalla de control interfaces)
		* 26/08/08
		This.Res.ReqFormats = 'TS.ATT'
		This.ProcListar("ListarEstados") 
		Return Iif(This.IsOk, This.res.Save(), Null) 
	ENDFUNC

	*===================================================================
	FUNCTION ListarEstadosErr
	*===================================================================
		* Silvio Justiniano (Pantalla de control interfaces)
		* 26/08/08
		This.Res.ReqFormats = 'TS.ATT'
		This.ProcListar("ListarEstadosErr") 
		Return Iif(This.IsOk, This.res.Save(), Null) 
	ENDFUNC
	
	*===================================================================
	FUNCTION UpdateEstadoError(tcXml, tcTag)
	*===================================================================
		* Silvio Justiniano (Pantalla de control interfaces)
		* 26/08/08
		This.ProcEjecutar("UpdateEstadoError", tcXml, tcTag) 
		Return Iif(This.IsOk, '', Null) 
	ENDFUNC

EndDefine 

Define Class SAPCtaCte As CWrapper Olepublic 

	*===============================================================================
	*(30/07/2008)Silvio Justiniano: Lista los tipos de error
	*===============================================================================
	Function ListarErrores(lcxmlerr,lcterminal,lcReqFormats) 
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.ListarErrores()))
	EndFunc 

	*======================================================================================
	*(30/07/2008)Silvio Justiniano: Lista lo errores logeados para el control de inetrfaces
	*======================================================================================
	Function ListarLogErrxFhIdError(lcxmlerr,lcterminal,lcReqFormats,ldFechaDesde,ldFechaHasta,lcOrigen,lnIdError, lnIdEstado) 

		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.ListarLogErrxFhIdError(ldFechaDesde,ldFechaHasta,lcOrigen,lnIdError,lnIdEstado)))
	EndFunc 

	Function ListarLogErrxFhNroSap(lcxmlerr,lcterminal,lcReqFormats,ldFechaDesde,ldFechaHasta,lcOrigen,xmlNumeroSap,lcTag) 
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.ListarLogErrxFhNroSap(ldFechaDesde,ldFechaHasta,lcOrigen,xmlNumeroSap,lcTag)))
	EndFunc 

	Function ListarLogErrxFhSecuencia(lcxmlerr,lcterminal,lcReqFormats,ldFechaDesde,ldFechaHasta,lcOrigen,xmlSecuencia,lcTag) 
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.ListarLogErrxFhSecuencia(ldFechaDesde,ldFechaHasta,lcOrigen,xmlSecuencia,lcTag)))
	EndFunc 
	
	
	*=====================================================================
	*(08/08/2008)Silvio Justiniano: Lista lo estdos posibles para un error
	*=====================================================================
	FUNCTION ListarEstados(lcxmlerr,lcterminal,lcReqFormats)
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.ListarEstados()))
	ENDFUNC

	*=========================================================================
	*(08/08/2008)Silvio Justiniano: Lista las relaciones entre estdos y errore
	*=========================================================================
	FUNCTION ListarEstadosErr(lcxmlerr,lcterminal,lcReqFormats)
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.ListarEstadosErr()))
	ENDFUNC

	*=========================================================
	*(13/08/2008)Silvio Justiniano: Actualiza estado de error
	*=========================================================
	FUNCTION UpdateEstadoError(lcxmlerr,lcterminal,lcReqFormats,tcXml,tcTag)
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.UpdateEstadoError(tcXml,tcTag)))
	ENDFUNC

EndDefine