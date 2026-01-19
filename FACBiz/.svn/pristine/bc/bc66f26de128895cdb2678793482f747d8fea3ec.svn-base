* BizProcAutom.Prg
* Clase Hija para manejo de procesos automáticos

#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
Define Class BizProcAutom As CBizEntPpal
**************************************************************************************
	* Propiedades de uso interno
	DataServer = "FAC"
	NomEntidad	= "FACProcAutom"
	PrefijoSP	= "FACProcAutom_"


	*===================================================================
	Function I_ProcesarDebitoDevDecom(lcParam) 
	*==================================================================
		Local lcXml, lcXmlDev, lcxmlresult 
		Local ldFhImpCont, lnContRegDev 
		Local lnIdEmpresa, lnIdRegion, lcAccion, lcResult, lcEstado, lcIdParam, llContinua, lcValor
		Local lnTipoNota, lnIdbAdm, lnIdbAnt 
		Local lnCont, lnCorte, lnPuntero  
		Local myres as Object, loEntNdNcEmp as Object
		LOCAL ltTimer
		
		ltTimer = DATETIME()
		* Separación de Parametro
		lnIdEmpresa = Int(Val(Substr(lcParam,1,2)))
		lnIdRegion  = Int(Val(Substr(lcParam,3,2)))
		lcIdPais	= Substr(lcParam,5,3)
		lcAccion	= Substr(lcParam,8,1)
		lcValor	= ""
		lcResult = ""
		lcIdParam = 3 && 'Generación de Sugerencias de ND x Devolución'
		* mantis 5422: mejorar Proceso de Devolución
		* Se agregan control de errores 
		*!*	Verifico si el mismo proceso se esta ejecutando, de ser así sale de la funcion.
				
		With This.CrearNuevaEnt("Parametros")

			lcValor = (.ObtenerParam(lcIdParam,lnIdEmpresa,lnIdRegion))
			
			IF this.IsOk && mantis 5422: mejorar Proceso de Devolución
	            *!* si devuelve 'N' = no se está ejecutando.  
	            IF lcValor = 'N'
	                *!* Cambio a 'S' porque ahora SI se esta ejecutando.
	                lcEstado = 'S'
	            	.Actualizar(lnIdEmpresa,lnIdRegion,lcIdParam,lcEstado)
					If Not .IsOk
						This.Err.SetFrom( .Err )
					EndIf            	
					llContinua = .T.
	            ELSE
					llContinua = .F.
	            ENDIF 
	        ELSE 
	        	*mantis 5422: mejorar Proceso de Devolución
	        	* se loguea el error
				this.InsertarNvoLogErrores ( ltTimer, "Parametros", lcValor, ;
									ALLTRIM(STR(lcIdParam)) + ALLTRIM(STR(lnIdEmpresa)) + ALLTRIM(STR(lnIdRegion)), ;
			 						This.Err.value, This.Err.msg, This.Err.callstack)	        
	            
	        ENDIF            
		ENDWITH
		
		IF this.IsOk && mantis 5422: mejorar Proceso de Devolución
			IF llContinua
				If This.IsOk
					lnIdbAdm = This.ObtenerAdminReg(lnIdEmpresa, lnIdRegion)
					
					IF NOT this.IsOk			
		        		*mantis 5422: mejorar Proceso de Devolución
		        		* se loguea el error
						this.InsertarNvoLogErrores ( ltTimer, "CC", lnIdbAdm, ;
											ALLTRIM(STR(lnIdEmpresa)) + ALLTRIM(STR(lnIdRegion)), ;
				 							This.Err.value, This.Err.msg, This.Err.callstack)	
			 		ENDIF 			
				EndIf

				If This.IsOk
					*!* Modificado por LB el 06/05/2011. Envío de las Devoluciones/Decomisos en forma electrónica al Provedor.	
					*!* Las ND se generan a medida que se van emitiendo.
					
					*!* ldFhImpCont = This.ObtenerFhImpContable(lnIdbAdm)
					ldFhImpCont = ltTimer
				
				
					*--Cambiado por Diego Piña 31/08/2005
					*--Motivo: Se le pasa al nuevo SP la fecha así trae el grupo de registros que corresponde.
					If This.IsOk
					*!*	lcXml = This.InvocarOtraAPP( , 'SGL','DevDecom','ListarXEmpRegEmitidos',lnIdEmpresa,lnIdRegion,null,null)
						lcXml = This.InvocarOtraAPP( , 'SGL','DevDecom','ListarXEmpRegFhEmis',lnIdEmpresa,lnIdRegion,null,null,ldFhImpCont)
								
						IF NOT this.IsOk			
			        		*mantis 5422: mejorar Proceso de Devolución
			        		* se loguea el error
							this.InsertarNvoLogErrores ( ldFhImpCont, "DevDecom", lcXml, ;
											ALLTRIM(STR(lnIdEmpresa)) + ALLTRIM(STR(lnIdRegion))+ALLTRIM(DTOC(ldFhImpCont)), ;
				 							This.Err.value, This.Err.msg, This.Err.callstack)	
				 		ENDIF 							
						
		            EndIf

				ENDIF
				
				* Acá ya tengo el cursor que con las Dev/Decom sin procesar (sin la Empresa - Región) 
				If This.IsOk
					myres = This.Global.GetResource()
					myres.DefaultTableType = "C"
					myres.SetTableDef(0, , , "ListaDevDecom", ; 
						"FhGeneracion D, FhEmision D, " ; 
						+ "Idb I, CC I, IdMov I, NroDevolucion I, IdTipoCompDet I, " ; 
						+ "CompDet C(20), Idp I, CodigoProv I, RazonSocial C(50), "	; 
						+ "Division I, Denominacion c(30), IdMotivo I, Motivo C(50), " ; 
						+ "IdMoneda I, ValorConv Y, Estado C(1), Manual C(1), Prefijo I, Ts C(24)") 
					myres.Load(lcXml) 
					myres = null 
					
				EndIf
				lcXml = Null

				* Borra los datos cuya fecha de emisión sea mayor a la fecha de imputación contable
				*--Seba Pregunta si existe el cursor
				*--05/01/2005
				IF This.IsOk && mantis 5422: mejorar Proceso de Devolución
					If Used('ListaDevDecom')
		*!*	Diego Piña, 31/08/2005: El SP trae ya los registros filtrados por Fecha.
		*!*				Select ListaDevDecom
		*!*				Delete For FhEmision > ldFhImpCont All
				
		*!*				lcResult = ""
						
						Select ListaDevDecom
						Count to lnContRegDev 
				
						If lcAccion = 'C' 
						* Verificación previa al cierre

							If lnContRegDev = 0
								lcResult = 'S'
							Else
								lcResult = 'N' + STR(lnContRegDev,8)
							EndIf
						EndIf

						IF this.IsOk && mantis 5422: mejorar Proceso de Devolución
							If lcAccion = 'G' and lnContRegDev > 0
								Create cursor ListaAux (IdEmpresa I, IdRegion I, FhGeneracion D, FhEmision D, Idb I, CC I, IdMov I, NroDevolucion I, ;
													IdTipoCompDet I, CompDet C(20), Idp I, CodigoProv I, RazonSocial C(50), ; 
													Division I, Denominacion c(30), IdMotivo I, Motivo C(50), ; 
													IdMoneda I, ValorConv Y, Estado C(1), Manual C(1), Prefijo I, Ts C(24) ) 

								Select ListaDevDecom
								Index On Str(Idb) + Str(IdMov) Tag Ppal 
								Go top
								SCAN
								
									
									loEntNdNcEmp = This.CrearNuevaEnt("NdNcEmp")
									
									If Not This.isok
			        					This.err.SetFrom(loEntNdNcEmp.err, loEntNdNcEmp.err.Value)
										
									Endif
			*!*						29/08/2005 por Diego Piña - El idb viene validado desde el SP. No hace falta fijarse que sea de la empresa región.
			*!*						IF this.isok
			*!*							loEntNdNcEmp.ValidarCCConEmpresaRegion(lnIdEmpresa, lnIdRegion, ListaDevDecom.Idb) 
			*!*						endif	

									IF this.isok
										Insert into ListaAux (idEmpresa, idRegion, FhGeneracion, FhEmision, ; 
											Idb, CC, IdMov, NroDevolucion, IdTipoCompDet, ; 
											CompDet, Idp, CodigoProv, RazonSocial, ; 
											Division, Denominacion, IdMotivo, Motivo, ; 
											Estado, Manual, Prefijo, Ts) ; 
										values(lnidempresa, lnidregion, ListaDevDecom.FhGeneracion, ListaDevDecom.FhEmision, ;
											ListaDevDecom.Idb, ListaDevDecom.CC, ListaDevDecom.IdMov, ListaDevDecom.NroDevolucion, ;
											ListaDevDecom.IdTipoCompDet, ListaDevDecom.CompDet, ListaDevDecom.Idp, ;
											ListaDevDecom.CodigoProv, ListaDevDecom.RazonSocial, ListaDevDecom.Division,;
											ListaDevDecom.Denominacion, ListaDevDecom.IdMotivo, ListaDevDecom.Motivo, ; 
											ListaDevDecom.Estado, ListaDevDecom.Manual, ListaDevDecom.Prefijo, ;
											ListaDevDecom.Ts) 

										myres = CREATEOBJECT("cRes")
										myres.ReqFormats = "TS.ATT"
										myres.AddCursor("ListaAux")
										lcXmlDev = myres.Save()
										myres.Reset()
										myres = null

										DELETE FROM ListaAux
										
									Endif

									* TRAPEO ERROR
									If This.isok 
										lcxmlresult = loEntNdNcEmp.I_InsertarDebitoDevDecom(lnIdEmpresa, lnIdRegion, ;
														ListaDevDecom.idb, ListaDevDecom.idMov, ListaDevDecom.idp, ;
														ListaDevDecom.division, ListaDevDecom.Ts, lcIdPais, lcXmlDev ) 
										IF loEntNdNcEmp.err.value <> 0
											this.GrabarLogErrores ( ldFhImpCont, "DevDecom", lcParam, ;
																STR(ListaDevDecom.idb,4) + " - " + STR(ListaDevDecom.idMov,8), ;
										 						loEntNdNcEmp.err.value, loEntNdNcEmp.err.msg, loEntNdNcEmp.err.callstack)
										ENDIF
										
										this.err.reset
													
										loEntNdNcEmp = Null
										lcXmlDev 	 = Null 

										IF USED("ListaDevDecom")
											Select ListaDevDecom
										ENDIF
										
										
										IF datetime() - ltTimer > TIMEOUT_PARA_HORA
											GO bottom
										endif							
										
									EndIf 
								EndScan
							ENDIF
						ENDIF 
					ENDIF
				ENDIF  
			ENDIF 
		ENDIF
		*mantis 5422: mejorar Proceso de Devolución
		* Se quieta fuera de la iteracion 
		*If Used('ListaDevDecom')
		*endif 
		* El siguiente Método
		With This.CrearNuevaEnt("Parametros")
            *!* Cambio a 'N' porque NO se esta ejecutando.
            lcEstado = 'N'
        	.Actualizar(lnIdEmpresa,lnIdRegion,lcIdParam,lcEstado)
			If Not .IsOk
				This.Err.SetFrom( .Err )
			EndIf            	
		EndWith
			*Endif
		*ENDIF
		Return Iif(This.isok, lcResult, Null) 
 	EndFunc

	*===================================================================
	Function I_ProcesarBPPendientes(lcParam) 
	*===================================================================
		Local lcXml
		Local ldFhImpCont, lnContBPPend 
		Local lnIdEmpresa, lnIdRegion, lcAccion, lcResult
		Local myres as Object, loEntFacProvS as Object
		LOCAL ltTimer
		LOCAL lcIdPais, lnIdb, lnIdMov, lnIdbAj, lnIdMovAj, lcTs 
			
		
		ltTimer = DATETIME()

		* Separación de Parametro
		lnIdEmpresa = Int(Val(Substr(lcParam,1,2)))
		lnIdRegion  = Int(Val(Substr(lcParam,3,2)))
		lcIdPais	= Substr(lcParam,5,3)
		lcAccion	= Substr(lcParam,8,1)
		lcResult	= ""
		
		This.res.ReqFormats = "TS.ATT"
		
		loEntFacProvS = This.CrearNuevaEnt("FacProvS",This.Res)
	
	
		*--29/11/2004 Seba
		*--Corregido-detectado en event log
			If This.isok
		
			lcXml = loEntFacProvS.I_ListarxPendConf(lnIdEmpresa, lnIdRegion, 0) 
		
			If Not loEntFacProvS.IsOk
				This.err.SetFrom(loEntFacProvS.err,loEntFacProvS.err.Value)
			Endif
		
		EndIf

		loEntFacProvS = Null

		* Acá ya tengo el cursor con los BP Pendientes de Confirmación 
		If This.IsOk
			myres = This.Global.GetResource()
			myres.DefaultTableType = "C"
			myres.SetTableDef(0, , , "FacturasProc", "Seleccion I, Idb I, IdMovP I, IdbAj I, IdMovAj I, FhGeneracion d, Idp I, " + ;
				"Division I, IdTipoCompDet I, NroComp N(13,0), Estado C(1), FhVtoBoleto d, " + ;
				"FhComprobante d, TS C(24), CC I, DescripCC C(40), NroOc I, " + ;
				"RazonSocial C(40), Denominacion C(40), DescripCD C(40), NomEstado C(30), CodigoProv I, Usuario C(50)")				
			myres.Load(lcXml) 
			myres = null 
		EndIf

		lcXml = Null
		
		IF USED("FacturasProc")
			*--Fuerzo el orden del cursor 06/07/2005 Seba
			Select * from FacturasProc Order By   CC, IdMovP Into Cursor FacturasProc  REadWrite			
		ENDIF
		
				
		*--05/01/2005 Seba 
		If Used("FacturasProc")
		
			Select FacturasProc
			Count to lnContBPPend 

			If lcAccion = 'C' 
			* Verificación previa al cierre

				If lnContBPPend = 0
					lcResult = 'S'
				Else
					lcResult = 'N' + STR(lnContBPPend,8)
				EndIf
			EndIf

			If lcAccion = 'G' and lnContBPPend > 0
			* Actualización de BPs
				Select FacturasProc
				Go top

				Scan
		
					lnidb 	= FacturasProc.idb
					lnidmov	= FacturasProc.idmovp
					lnidbaj	= FacturasProc.idbaj
					lnidmovaj = FacturasProc.idmovaj
					lcts	= FacturasProc.ts

					loEntFacProvS = This.CrearNuevaEnt("FacProvS")
					*--If Not This.isok
					*--	This.err.SetFrom(.err,.err.Value)
					*--Endif

					If This.isok
						lcxml = loEntFacProvS.I_Actualizar(lnidb, lnidmov, lnidbaj, lnidmovaj, lcts, lcidpais) 
						IF loEntFacProvS.err.value <> 0
							this.GrabarLogErrores ( DATE(), "Actualización BP", lcParam, ;
													STR(lnidb,4) + " - " + STR(lnidMov,8) + " // "+STR(lnidbaj,4) + " - " + STR(lnidMovAj,8), ;
							 						loEntFacProvS.err.value, loEntFacProvS.err.msg, loEntFacProvS.err.callstack)
						endif
					ENDIF
					loEntFacProvS = Null

					IF USED("FacturasProc")
						Select FacturasProc
					endif

					IF datetime() - ltTimer > TIMEOUT_PARA_15MIN
						GO bottom
					endif							
					
				EndScan

			EndIf
		
		Endif
				
 		Return Iif(This.isok, lcResult, Null) 
	
	EndFunc

	*===================================================================
	Function I_ProcesarInterCo(lcParam) 
	*===================================================================
		Local lcXml, lcXmlIC, lcxmlresult 
		Local ldFhImpCont, lnContRegIC 
		Local lnIdEmpresa, lnIdRegion, lcAccion, lcResult
		Local lnTipoNota, lnIdbAdm, lnIdbAnt 
		Local lnCont, lnCorte, lnPuntero  
		Local myres as Object, loEntNdNcEmp as Object
		LOCAL ltTimer
		LOCAL lnPosicion,lnIdEmpOrigen,lnIdEmpDestino,lnIdTipoComp
		LOCAL lnIdRegFactOrigen,lnIdRegFactDestino,lnIdbAdmEmpOrigen,lnIdbAdmEmpDestino 
		
		ltTimer = DATETIME()
		lnIdEmpresa = Int(Val(Substr(lcParam,1,2)))
		lnIdRegion  = Int(Val(Substr(lcParam,3,2)))
		lcIdPais	= Substr(lcParam,5,3)
		lcAccion	= Substr(lcParam,8,1)
		lcResult	= ""
		lnContRegIC = 0


		If This.IsOk
			lnIdbAdm = This.ObtenerAdminReg(lnIdEmpresa, lnIdRegion)
		EndIf

		If This.IsOk
			ldFhImpCont = This.ObtenerFhImpContable(lnIdbAdm)
		EndIf

		This.res.reqformats = "TS.ATT"

		If This.IsOk
*!*	Diego Piña, 31/08/2005: El nuevo SP trae los registros filtrados por fecha contable
*!*			lcXml = This.InvocarOtraAPP(, 'SGL','RecTransferencia','ListarAFacturar')
			lcXml = This.InvocarOtraAPP(, 'SGL','RecTransferencia','ListarAFacturarxFhEmis',ldFhImpCont )
		EndIf

		* Acá ya tengo el cursor que con las Dev/Decom sin procesar (sin la Empresa - Región) 
		If This.IsOk
			myres = This.Global.GetResource()
			myres.DefaultTableType = "C"
			myres.SetTableDef(0, , ,"RecepcionesAFacturar", ;
				"Idb I, CC I, IdMov I, IdTipoCompDet I, Descrip C(50), Descrip3 C(3), Fecha D, FhGeneracion D, " ;
				+ "IdbAsoc I, CCOrigen I, IdMovAsoc I, IdTipoCompDetAsoc I, DescripOrigen C(50), Descrip3Origen C(3), " ;
				+ "Manual C(1), Obs C(254), Ts C(24), idEmpOrigen I, idEmpDestino I")
			myres.Load(lcXml) 
			myres = null 
		EndIf
		lcXml = Null

		*!*	Valida que existan datos y que la fecha a procesar no sea mayor a la fecha contable
*!*			Diego Piña, 31/08/2005: El filtro fue aplicado en el SP
*!*			If Used('RecepcionesAFacturar') And This.IsOk
*!*				Select RecepcionesAFacturar 
*!*				Delete For Fecha > ldFhImpCont All
*!*			EndIf

		lcResult = ""
		
		If Used('RecepcionesAFacturar') And This.IsOk
			Select RecepcionesAFacturar
			Count to lnContRegIC
		ENDIF
			
		*--Corregido Event-log
		If lcAccion = 'C' And This.IsOk 
		* Verificación previa al cierre

			If lnContRegIC = 0
				lcResult = 'S'
			Else
				lcResult = 'N' + STR(lnContRegIC,8)
			EndIf
		EndIf

		If lcAccion = 'G' and lnContRegIC > 0

			If Used('RecepcionesAFacturar')
				SELECT idemporigen, idempdestino   ;
				FROM RecepcionesAFacturar          ;
				GROUP BY idemporigen, idempdestino ;
				INTO CURSOR Empresas 
				
				SELECT Empresas
				GO Top
				SCAN

					lnPosicion = This.DeterminarOrden(Empresas.IdEmpOrigen, Empresas.IdEmpDestino)
*-- Determino Cliente, Proveedor y Documento
					If This.IsOk
						If lnPosicion = 1 && Queda como está
*-- 	Asigno variables (Luego del Ranking!!!)
							lnIdEmpOrigen		= Empresas.IdEmpOrigen
							lnIdEmpDestino		= Empresas.IdEmpDestino
							lnIdTipoComp 		= TIPOCOMPNOTAS_CREMP 		&& 7
						else
							lnIdEmpOrigen		= Empresas.IdEmpDestino
							lnIdEmpDestino		= Empresas.IdEmpOrigen
							lnIdTipoComp		= TIPOCOMPFACTURAS 			&& 5
						endif
					Endif

*-- traigo el id de la región facturista de la empresa que emite
					If This.IsOk
						lnIdRegFactOrigen = This.ObtenerRegionFacturista(lnIdEmpOrigen)
					Endif

*-- traigo el id de la región facturista de la empresa que recibe el comprobante
					If This.IsOk
						lnIdRegFactDestino = This.ObtenerRegionFacturista(lnIdEmpDestino)
					Endif

*-- traigo el idb de la administración de la empresa que emite
*-- con la región facturista
					If This.IsOk
						lnIdbAdmEmpOrigen = This.ObtenerAdminReg(lnIdEmpOrigen, lnIdRegFactOrigen)
					Endif

*-- traigo el idb de la administración de la empresa que recibe el comprobante
*-- con la región facturista
					If This.IsOk
						lnIdbAdmEmpDestino = This.ObtenerAdminReg(lnIdEmpDestino, lnIdRegFactDestino)
					Endif

*------   RECEPCIONES DE TRANSFERENCIAS				
					SELECT idb, idmov, ts 	 				 ; 
					FROM RecepcionesAFacturar      			 ;
					WHERE idemporigen = Empresas.idemporigen ;
					AND idempdestino = Empresas.idempdestino ;
					AND idmov > 0							 ;
					INTO CURSOR Transferencias

					If Used('Transferencias')
						Select Transferencias
						Count to lnCont
					ENDIF

					IF lnCont > 0
						myres = CREATEOBJECT("cRes")
						myres.ReqFormats = "TS.ATT"
						myres.AddCursor("Transferencias")
						lcXmlTrans = myres.Save()
						myres.Reset()
						myres = null

						llEsTransferencia = .F.

						loEntFacComprobaTer = This.CrearNuevaEnt("FacComprobaTer")
						If Not This.isok
							This.err.SetFrom(loEntFacComprobaTer.err, loEntFacComprobaTer.err.Value)
						ENDIF
						IF This.isok
							loEntFacComprobaTer.i_generarinterco(lnIdbAdmEmpOrigen, lnIdbAdmEmpDestino, ;
								lnIdTipoComp, lcXmlTrans, "Transferencias", lcIdPais, "FAC", llEsTransferencia)

					* TRAPEO ERROR
							IF loEntFacComprobaTer.err.value <> 0
								this.GrabarLogErrores ( ldFhImpCont, "Comprobantes InterCo", lcParam, ;
														STR(RecepcionesAFacturar.Idb,4) + " - " + STR(RecepcionesAFacturar.IdMov,8)+ " // " + ;
														STR(RecepcionesAFacturar.IdbAsoc,4) + " - " + STR(RecepcionesAFacturar.IdMovAsoc,8), ;
								 						loEntFacComprobaTer.err.value, loEntFacComprobaTer.err.msg, loEntFacComprobaTer.err.callstack)
							endif
						endif
						loEntFacComprobaTer = Null

					endif

*------   TRANSFERENCIAS DE IMPUTACION CONTABLE (NO TIENEN RECEPCION)				

					SELECT idbasoc as idb, idmovasoc as idmov, ts  ; 
					FROM RecepcionesAFacturar      			 ;
					WHERE idemporigen = Empresas.idemporigen ;
					AND idempdestino = Empresas.idempdestino ;
					AND idmov = 0							 ;
					INTO CURSOR Transferencias

					If Used('Transferencias')
						Select Transferencias
						Count to lnCont
					ENDIF

					IF lnCont > 0
						myres = CREATEOBJECT("cRes")
						myres.ReqFormats = "TS.ATT"
						myres.AddCursor("Transferencias")
						lcXmlTrans = myres.Save()
						myres.Reset()
						myres = null

						llEsTransferencia = .T.

						loEntFacComprobaTer = This.CrearNuevaEnt("FacComprobaTer")
						If Not This.isok
							This.err.SetFrom(loEntFacComprobaTer.err, loEntFacComprobaTer.err.Value)
						ENDIF
						IF This.isok
							loEntFacComprobaTer.i_generarinterco(lnIdbAdmEmpOrigen, lnIdbAdmEmpDestino, lnIdTipoComp, lcXmlTrans, "Transferencias", lcIdPais, "FAC", llEsTransferencia)

					* TRAPEO ERROR
							IF loEntFacComprobaTer.err.value <> 0
								this.GrabarLogErrores ( ldFhImpCont, "Comprobantes InterCo", lcParam, ;
														STR(RecepcionesAFacturar.Idb,4) + " - " + STR(RecepcionesAFacturar.IdMov,8)+ " // " + ;
														STR(RecepcionesAFacturar.IdbAsoc,4) + " - " + STR(RecepcionesAFacturar.IdMovAsoc,8), ;
								 						loEntFacComprobaTer.err.value, loEntFacComprobaTer.err.msg, loEntFacComprobaTer.err.callstack)
							endif
						endif
						loEntFacComprobaTer = Null

					endif

					IF USED("Empresas")
						Select Empresas
					endif

					IF datetime() - ltTimer > TIMEOUT_PARA_HORA
						GO bottom
					endif							

				Endscan
			Endif
		EndIf

 		Return Iif(This.isok, lcResult, Null) 
	EndFunc
			
	*===================================================================
	Function I_ProcesarDebitoCuotaON(lcParam) 
	*==================================================================
		Local lcXml, lcXmlDev, lcxmlresult 
		Local ldFhImpCont, lnContRegDev 
		Local lnIdEmpresa, lnIdRegion, lcAccion, lcResult
		Local lnTipoNota, lnIdbAdm, lnIdbAnt 
		Local lnCont, lnCorte, lnPuntero  
		Local myres as Object, loEntNdNcEmp as Object
		LOCAL ltTimer
		LOCAL lcIdPais, lnIdMonedaAnt, lcXmlCuota, lcXmlCuotaDet
		
		
	
		ltTimer = DATETIME()
		* Separación de Parametro
		lnIdEmpresa = Int(Val(Substr(lcParam,1,2)))
		lnIdRegion  = Int(Val(Substr(lcParam,3,2)))
		lcIdPais	= Substr(lcParam,5,3)
		lcAccion	= Substr(lcParam,8,1)
		lcResult	= ""

		If This.IsOk
			ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))
		EndIf
		
		If This.IsOk
			lnIdbAdm = This.ObtenerAdminReg(lnIdEmpresa, lnIdRegion)
		EndIf

		If This.IsOk
			ldFhImpCont = This.ObtenerFhImpContable(lnIdbAdm)
		EndIf

		If This.IsOk
			lcXml = This.InvocarOtraAPP( , 'COM','ONCabe','ListarPend',lnIdEmpresa,lnIdRegion,0,0,0,0,'A')
		EndIf

		

		* Acá ya tengo el cursor que con las Dev/Decom sin procesar (sin la Empresa - Región) 
		If This.IsOk
			myres = This.Global.GetResource()
			myres.DefaultTableType = "C"
			myres.SetTableDef(0, , , "ListaCuotas", "FhDesde D, FhCuota D, IdCuota I, Importe Y, "	;
				+ "Nro I, IdTipoOn I, IdMoneda I, DescMoneda C(50), "		;
				+ "idMotivo I, DescMotivo C(50), DescTipoON C(50), "		;
				+ "IdCuenta I, IdON I, Estado C(1), TS C(24), IdSubCuenta I,"	;
				+ "Procesado I, ConfPrevEmi C(1), IdbAdmin I, IdMaterializa I," ;
				+ "Idp I, Division I, RazonSocial C(50), Denominacion C(50), CodigoProv I, " ; 
				+ "Sector C(1), Seccion C(1), SS I, CuentaObjeto c(10), idPeriodo I, DescripAcuerdo C(254)" )

			myres.SetTableDef(1, , , "ListaCuotasDet", "IdON I, IdCuota I, IdImp I, Importe Y"	)
			myres.Load(lcXml) 
			
			*--26/11 Corregido-detectado en event log
			If Not myres.Isok
				This.err.SetFrom(myres.err, myres.err.Value)
			Endif
			
			
			myres = null 
	
		EndIf
		
		
		lcXml = Null
		lcResult = ""
	
			
		If This.IsoK
			Select ListaCuotas
			Count to lnContRegCuota
		
			If lcAccion = 'C' 
				* Verificación previa al cierre

				If lnContRegCuota = 0
					lcResult = 'S'
				Else
					lcResult = 'N' + STR(lnContRegCuota,8)
				EndIf
			EndIf

			If lcAccion = 'G' and lnContRegCuota > 0

					Create cursor ListaAux (IdEmpresa I, IdRegion I, FhVigencia D, FhDesde D, FhCuota D, IdCuota I, Importe Y, ;
									Nro I, IdTipoOn I, IdMoneda I, DescMoneda C(50), ValorConv Y, idMotivo I,;
									DescMotivo C(50), DescTipoON C(50), IdCuenta I, IdON I, Estado C(1),;
									TS C(24), IdSubCuenta I, Procesado I, ConfPrevEmi C(1), IdbAdmin I,;
									IdMaterializa I, Idp I, Division I, RazonSocial C(50), Denominacion C(50),;
									CodigoProv I, Sector C(1), Seccion C(1), SS I, CuentaObjeto c(10),;
									idPeriodo I , DescripAcuerdo C(254))
				lnidMonedaAnt = 0

				Select ListaCuotas
				Index On STR(idMoneda) + DTOS(FhCuota) Tag Ppal 
				Go top
			
				Scan

					If This.IsOk
						loEntNdNcEmp = This.CrearNuevaEnt("NdNcEmp")
					Endif
						
					If This.IsOk
						IF lnidMonedaAnt <> ListaCuotas.IdMoneda
							lnValorConv = loEntNdNcEmp.TraerValorConvActualMoneda(ListaCuotas.IdMoneda) 
							If Not loEntNdNcEmp.IsOK
								This.err.SetFrom(loEntNdNcEmp.err, loEntNdNcEmp.err.Value)
							ELse
								lnidMonedaAnt = ListaCuotas.IdMoneda
							Endif
						Endif
					Endif
					
														
					If This.IsOK
						If listaCuotas.IdMaterializa = 4 &&& 2 = Debito  4 =  Facturas
							loEntTerc = This.CrearNuevaEnt("FacComprobaTer")
						Endif	
					Endif
							
						

					IF this.isok
						Insert into ListaAux (IdEmpresa, IdRegion, FhVigencia, FhDesde, FhCuota, IdCuota, Importe, ;
										Nro, IdTipoOn, IdMoneda, DescMoneda, ValorConv, idMotivo, ;
										DescMotivo, DescTipoON, IdCuenta, IdON, Estado,	TS, IdSubCuenta, ;
										Procesado, ConfPrevEmi, IdbAdmin, IdMaterializa, Idp, Division, ;
										RazonSocial, Denominacion, CodigoProv, Sector, Seccion, SS, ;
										CuentaObjeto, idPeriodo , DescripAcuerdo) ;
						values( lnidempresa, lnidregion, ldFechaSvr, ListaCuotas.FhDesde, ;
								ListaCuotas.FhCuota, ListaCuotas.IdCuota, ListaCuotas.Importe, ;
								ListaCuotas.Nro, ListaCuotas.IdTipoOn, ListaCuotas.IdMoneda, ;
								ListaCuotas.DescMoneda, lnValorConv, ListaCuotas.idMotivo, ;
								ListaCuotas.DescMotivo, ListaCuotas.DescTipoON, ;
								ListaCuotas.IdCuenta, ListaCuotas.IdON, ListaCuotas.Estado, ;
								ListaCuotas.TS, ListaCuotas.IdSubCuenta, ListaCuotas.Procesado, ;
								ListaCuotas.ConfPrevEmi, ListaCuotas.IdbAdmin, ;
								ListaCuotas.IdMaterializa, ListaCuotas.Idp, ListaCuotas.Division, ;
								ListaCuotas.RazonSocial, ListaCuotas.Denominacion, ;
								ListaCuotas.CodigoProv, ListaCuotas.Sector, ListaCuotas.Seccion, ;
								ListaCuotas.SS, ListaCuotas.CuentaObjeto, ListaCuotas.idPeriodo , ListaCuotas.DescripAcuerdo ) 

						SELECT IdON, IdCuota, IdImp, Importe ;
						FROM ListaCuotasDet ;
						WHERE ListaAux.IdON = ListaCuotasDet.IdON ;
				  		  AND ListaAux.IdCuota = ListaCuotasDet.IdCuota ;
						INTO CURSOR ListaAuxDet
					
						myres = CREATEOBJECT("cRes")
						myres.ReqFormats = "TS.ATT"
						myres.AddCursor("ListaAux")
						myres.AddCursor("ListaAuxDet")
						lcXmlCuota = myres.Save()
						myres.Reset()
						myres = null

						DELETE FROM ListaAux

					endif

					If This.isok 
						If listaCuotas.IdMaterializa = 2 &&&Debito
					
					
							lcxmlresult = loEntNdNcEmp.i_insertarDebitoON(lnIdEmpresa,lnIdRegion,lcXmlCuota) 
							* TRAPEO ERROR
												
							IF loEntNdNcEmp.err.value <> 0
								this.GrabarLogErrores ( ldFhImpCont, "Debitos Cuotas de ON", lcParam, ;
													STR(ListaCuotas.IdON,12) + " - " + STR(ListaCuotas.IdCuota,4), ;
						 							loEntNdNcEmp.err.value, loEntNdNcEmp.err.msg, loEntNdNcEmp.err.callstack)
							endif
						
						
						Else
						
							If listaCuotas.IdMaterializa = 4 &&&Factura
								*--Facturas tercetos
								
								lcxmlresult = loEntTerc.insertarFacturaON(lnIdEmpresa,lnIdRegion,lcXmlCuota) 
							
													
								IF loEntTerc.err.value <> 0
									this.GrabarLogErrores ( ldFhImpCont, "Facturas Cuotas de ON", lcParam, ;
														STR(ListaCuotas.IdON,12) + " - " + STR(ListaCuotas.IdCuota,4), ;
							 							loEntTerc.err.value, loEntTerc.err.msg, loEntTerc.err.callstack)
							
								Endif
							Endif							
						
						Endif
						
					EndIf

					this.err.reset

					loEntNdNcEmp = Null
					loEntTerc =  Null	
					lcXmlCuota	 = Null 
					lcXmlCuotaDet= Null 
			
					IF USED("ListaCuotas")
						Select ListaCuotas
					endif

					IF datetime() - ltTimer > TIMEOUT_PARA_HORA
						GO bottom
					endif							

				EndScan

			EndIf
		Endif
		
 		Return Iif(This.isok, lcResult, Null) 
	EndFunc

	*===================================================================
	Function I_ProcesarNotaAprobada(lcParam) 
	*==================================================================
		Local lcXml, lcXmlDev, lcxmlresult 
		Local ldFhImpCont, lnContRegDev 
		Local lnIdEmpresa, lnIdRegion, lcAccion, lcResult
		Local lnTipoNota, lnIdbAdm, lnIdbAnt 
		Local lnCont, lnCorte, lnPuntero  
		Local myres as Object, loEntNdNcEmp as Object
		LOCAL ltTimer, lcIdPais
		
		ltTimer = DATETIME()
		* Separación de Parametro
		lnIdEmpresa = Int(Val(Substr(lcParam,1,2)))
		lnIdRegion  = Int(Val(Substr(lcParam,3,2)))
		lcIdPais	= Substr(lcParam,5,3)
		
		lcAccion	= Substr(lcParam,8,1)
		lcResult	= ""

		This.res.ReqFormats = "TS.ATT"
		loEntNdNcEmp = This.CrearNuevaEnt("NdNcEmp",This.Res)
		If Not This.isok
			This.err.SetFrom(loEntNdNcEmp.err, loEntNdNcEmp.err.Value)
		Endif
		If This.isok
			lcxml = loEntNdNcEmp.I_ListarxAprobado(lnIdEmpresa, lnIdRegion) 
		EndIf
		loEntNdNcEmp = Null

		* Acá ya tengo el cursor que con las Dev/Decom sin procesar (sin la Empresa - Región) 
		If This.IsOk
			myres = This.Global.GetResource()
			myres.DefaultTableType = "C"
			myres.SetTableDef(0, , , "ListaNotasAprob", "IdTipoComp I, idb I, idNota I, Ts C(24)"	)
			myres.Load(lcXml) 
			myres = null 
		EndIf
		lcXml = Null

		lcResult = ""
	
		*--Seba 05/01/2005
			
		If Used("ListaNotasAprob")
		
			Select ListaNotasAprob
			Count to lnContRegNota
	
			If lcAccion = 'C' 
			* Verificación previa al cierre

				If lnContRegNota = 0
					lcResult = 'S'
				Else
					lcResult = 'N' + STR(lnContRegNota,8)
				EndIf
			EndIf

			If lcAccion = 'G' and lnContRegNota > 0

				Select ListaNotasAprob
				Index On STR(idTipoComp) + STR(idb) + STR(idNota) Tag Ppal 
				Go top
				Scan

					loEntNdNcEmp = This.CrearNuevaEnt("NdNcEmp")
					If Not This.isok
						This.err.SetFrom(loEntNdNcEmp.err, loEntNdNcEmp.err.Value)
					Endif

					If This.isok 
						lcXmlResult = loEntNdNcEmp.i_InsertarNotaAprobada(ListaNotasAprob.IdTipoComp,ListaNotasAprob.Idb,ListaNotasAprob.IdNota,ListaNotasAprob.TS,lcIdPais) 
					* TRAPEO ERROR
						IF loEntNdNcEmp.err.value <> 0
							this.GrabarLogErrores ( DATE(), "Notas Aprobadas", lcParam, ;
												STR(ListaNotasAprob.IdTipoComp,2) + "-" + STR(ListaNotasAprob.Idb,3) + "-" + STR(ListaNotasAprob.IdNota,8), ;
						 						loEntNdNcEmp.err.value, loEntNdNcEmp.err.msg, loEntNdNcEmp.err.callstack)
						endif
					EndIf

					this.err.reset

					loEntNdNcEmp = Null

					IF USED("ListaNotasAprob")
						Select ListaNotasAprob
					endif

					IF datetime() - ltTimer > TIMEOUT_PARA_15MIN
						GO bottom
					endif							

				EndScan

			EndIf
		
		Endif
		
		Return Iif(This.isok, lcResult, Null) 
	
	EndFunc


	*===================================================================	
	Function ObtenerAdminReg(lnIdEmpresa, lnIdRegion)
	*===================================================================
		Local loRes, lnIdbAdm

		loRes = This.Global.GetResource()

		If This.IsOk
			This.InvocarOtraApp( loRes, "MNL", "CC", "LeerAdminReg", lnIdEmpresa, lnIdRegion)
		EndIf
		
		If This.IsOk
			With loRes.GetRs("CC")
				If .RecordCount > 0
					lnIdbAdm = .Fields("Idb").Value
				Else
					This.Err.SetNew( 103, "No se puede obtener el CC de Administración" )
				Endif
			EndWith
		EndIf

		loRes = Null
		
		Return Iif(This.IsOk, lnIdbAdm, null)
	EndFunc

	*===================================================================	
	Function ObtenerFhImpContable(lnIdbAdm)
	*===================================================================
		Local loRes, ldFhImpContable
		loRes = This.Global.GetResource()

		If This.IsOk
			This.InvocarOtraApp( loRes, "CIE", "FechaContable", "Leer", lnIdbAdm, TIPOCOMP_BOLETOPAGO)
		EndIf
		
		If This.IsOk
			With loRes.GetRs("FechaContable")
				If .RecordCount > 0
					ldFhImpContable = .Fields("Fecha").Value
				Else
					This.Err.SetNew( 104, "El Centro de Costos de Administración no tiene la fecha de cierre cargada." )
				Endif
			EndWith
		EndIf
		
		If This.IsOK
			* Andy corrección Incidente 15/10/03 *
			* ldFhImpContable = Ttod(ldFhImpContable) + Iif( Dow(ldFhImpContable, 1) = 7, 2, 1)			
			ldFhImpContable = Ttod(ldFhImpContable) +  1			
		EndIf
		
		loRes = Null
		
		Return Iif(This.IsOk, ldFhImpContable, null)
	EndFunc

	*===================================================================	
	Function GrabarLogErrores(ldFhProceso, lcNombre, lcParametro, lcClave, lnCodError, lcDescrip, lcStack)
	*===================================================================
		Local loRs As adodb.recordset
		Local lOk 

*		lOk = This.Nuevo()

		If This.ProcLeer() Then
			loRs = This.Res.GetRs(This.nomentidad)
			loRs.AddNew 
			loRs.Fields("FhProceso").Value = ldFhProceso
			loRs.Fields("Nombre").Value = lcNombre
			loRs.Fields("Parametro").Value  = lcParametro
			loRs.Fields("Clave").Value = lcClave
			loRs.Fields("CodError").Value = lnCodError
			loRs.Fields("Descrip").Value = lcDescrip
			loRs.Fields("Stack").Value = lcStack

			This.ProcInsertar()

		EndIf

		loRs = Null
		
		Return This.IsOk
	EndFunc

*===================================================================
	Function DeterminarOrden(lnIdEmpresaOrigen, lnIdEmpresaDestino)
*===================================================================
	Local lnPosOrigen, lnPosDestino, lnPos

	lnPosOrigen = This.ObtenerPosicionRanking(lnIdEmpresaOrigen)
	lnPosDestino = This.ObtenerPosicionRanking(lnIdEmpresaDestino)

	If This.IsOk
		If lnPosOrigen < lnPosDestino
			lnPos = 1
		Else
			lnPos = 2
		Endif
	Endif

	Return Iif(This.IsOk, lnPos, Null)
	Endfunc

*===================================================================
	Function ObtenerPosicionRanking(lnIdEmpresa)
*===================================================================
	Local lnPos

	With This.CrearNuevaEnt('Ranking')
		If Not .IsOk
			This.Err.SetFrom( .Err, .Err.Value)
		Else
*-- Obtiene Posición de FacsRankingEmpresas
			lnPos = .i_LeerPos(lnIdEmpresa)
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			Endif
		Endif
	Endwith

	Return Iif(This.IsOk, lnPos, Null)
	Endfunc

*===================================================================
	Function ObtenerRegionFacturista(lnIdEmpresa)
*===================================================================
	Local lnIdRegion

	With This.CrearNuevaEnt('Ranking')
		If Not .IsOk
			This.Err.SetFrom( .Err, .Err.Value)
		Else
*-- Obtiene la Región Facturista de FacsRankingEmpresas
			lnIdRegion = .i_LeerRegionFact(lnIdEmpresa)
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			Endif
		Endif
	Endwith

	Return Iif(This.IsOk, lnIdRegion, Null)
	Endfunc
	*=======================================================================
	Function I_ProcesarPasajedeOPHist(lcParam)
	
	
		If This.IsOk
			This.ProcEjecutar("ProcPasajeOPHist")
		Endif
	
	
	Return Iif(This.IsOk, '', Null)
	
	Endfunc 	
	*========================================================================
	Function I_ProcesarEnvioSolicitudArti(lcParam)
	
		Local lnIdEmpresa, lnIdRegion, lcAccion, lcResult, lcIdPais
		LOCAL ltTimer, ldFechaSvr

		ltTimer = DATETIME()
		* Separación de Parametro
		lnIdEmpresa = Int(Val(Substr(lcParam,1,2)))
		lnIdRegion  = Int(Val(Substr(lcParam,3,2)))
		lcIdPais	= Substr(lcParam,5,3)
		lcAccion	= Substr(lcParam,8,1)
		lcResult	= ""

		ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))

		*-- Listo los comprobantes pendientes de envio
		If This.IsOk
			With This.CrearNuevaEnt('SAPCompEnvioCAB')
				*-- El último parámetro es para que busque las pendientes de envio
				lcResult = .LeerPendientes(lnIdEmpresa, lnIdRegion, lcAccion, , , 'P')
				IF NOT .IsOk
					This.Err.SetFrom(.Err, .Err.Value)
				ENDIF
			ENDWITH
		EndIf

 		Return Iif(This.isok, lcResult, Null) 

	Endfunc 	
	*========================================================================
	*========================================================================
	Function I_ProcesarEnvioCompProvSAP(lcParam)

		Local lnIdEmpresa, lnIdRegion, lcAccion, lcResult, lcIdPais
		LOCAL ltTimer, ldFechaSvr

		ltTimer = DATETIME()
		* Separación de Parametro
		lnIdEmpresa = Int(Val(Substr(lcParam,1,2)))
		lnIdRegion  = Int(Val(Substr(lcParam,3,2)))
		lcIdPais	= Substr(lcParam,5,3)
		lcAccion	= Substr(lcParam,8,1)
		lcResult	= ""

		ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))

		*-- Listo los comprobantes pendientes de envio
		If This.IsOk
			With This.CrearNuevaEnt('SAPCompEnvioProvCAB')
				*-- El último parámetro es para que busque las pendientes de envio
				*lcResult = .GenerarInterfaceProv(lnIdEmpresa, lnIdRegion)
				lcResult = .Leer_CompsNuevos(lnIdEmpresa, lnIdRegion)
				IF NOT .IsOk
					This.Err.SetFrom(.Err, .Err.Value)
				ENDIF
			ENDWITH
		EndIf

 		Return Iif(This.isok, lcResult, Null)

	Endfunc 	
	*========================================================================
	*========================================================================
	Function I_ProcesarEnvioCompProvSAPBlanco(lcParam)

		Local lnIdEmpresa, lnIdRegion, lcAccion, lcResult, lcIdPais, ldfhproceso
		LOCAL ltTimer, ldFechaSvr

		ltTimer = DATETIME()
		* Separación de Parametro
		lnIdEmpresa = Int(Val(Substr(lcParam,1,2)))
		lnIdRegion  = Int(Val(Substr(lcParam,3,2)))
		ldfhproceso = DATE()
		lcResult	= ""

		ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))

		*-- Listo los comprobantes pendientes de envio
		If This.IsOk
			With This.CrearNuevaEnt('SAPCompEnvioProvCAB')
				lcResult = .GenerarControlBlanco(lnIdEmpresa, lnIdRegion, ldfhproceso )
				IF NOT .IsOk
					This.Err.SetFrom(.Err, .Err.Value)
				ENDIF
			ENDWITH
		EndIf

 		Return Iif(This.isok, lcResult, Null)

	Endfunc 	
	*========================================================================
	*========================================================================
	Function I_ProcesarEnvioCompProvSAPLotes(lcParam)
		Local lnIdEmpresa, lnIdRegion, lcAccion, lcResult, lcIdPais, ldfhproceso
		LOCAL ltTimer, ldFechaSvr

		ltTimer = DATETIME()
		* Separación de Parametro
		lnIdEmpresa = Int(Val(Substr(lcParam,1,2)))
		lnIdRegion  = Int(Val(Substr(lcParam,3,2)))
		ldfhproceso = DATE()
		lcResult	= ""

		ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))

		*-- Listo los lotes de comprobantes enviados
		If This.IsOk
			With This.CrearNuevaEnt('SAPCompEnvioProvCAB')
				lcResult = .GenerarControlProvLotes(lnIdEmpresa, lnIdRegion, ldfhproceso )
				If NOT .IsOk
					This.Err.SetFrom(.Err, .Err.Value)
				Endif
			EndWith
		EndIf

 		Return Iif(This.isok, lcResult, Null)

	Endfunc 	
	*========================================================================
	*========================================================================
	Function I_ProcesarEnvioSugerencia(lcParam)
	
		Local lnIdEmpresa, lnIdRegion, lcOrigen, lcResult, lcIdPais, lcEstado
		LOCAL ltTimer, ldFechaSvr

		ltTimer = DATETIME()
		* Separación de Parametro
		lnIdEmpresa = Int(Val(Substr(lcParam,1,2)))
		lnIdRegion  = Int(Val(Substr(lcParam,3,2)))
		lcIdPais	= Substr(lcParam,5,3)
		lcOrigen	= Substr(lcParam,8,1)
		lcEstado	= Substr(lcParam,9,1)
		lcResult	= ""

		ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))

		*-- Listo los comprobantes pendientes de envio
		If This.IsOk
			With This.CrearNuevaEnt('SAPCompEnvioCAB')
				*-- El último parámetro es para que busque las pendientes de envio
				lcResult = .LeerPendientes(lnIdEmpresa, lnIdRegion, lcOrigen, null, null, lcEstado)
				IF NOT .IsOk
					This.Err.SetFrom(.Err, .Err.Value)
				ENDIF
			ENDWITH
		EndIf

 		Return Iif(This.isok, lcResult, Null) 

	Endfunc 	

	*========================================================================
	*--08/09/08: Silvio Justiniano: Dispara el control automatico de proveedores "Faltantes en sgc"
	Function I_ProcesarFaltantesEnSgc(lcParam)
	
		LOCAL ltTimer, ldFechaSvr

		ltTimer = DATETIME()
		lcResult	= ""

		ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))

		If This.IsOk
			With This.CrearNuevaEnt('SAPCtaCteProv')
				lcResult = .InsertarFaltantesEnSgc()
				IF NOT .IsOk
					This.Err.SetFrom(.Err, .Err.Value)
				ENDIF
			ENDWITH
		EndIf

 		Return Iif(This.isok, lcResult, Null) 

	Endfunc 	

	*========================================================================
	*--08/09/08: Silvio Justiniano: Dispara el control automatico de proveedores "Comp. enviados y no devueltos"
	Function I_ProcesarCompsProvNoDevueltos(lcParam)
	
		LOCAL ltTimer, ldFechaSvr

		ltTimer = DATETIME()
		lcResult	= ""

		ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))

		If This.IsOk
			With This.CrearNuevaEnt('SAPCtaCteProv')
				lcResult = .InsertarCompsProvNoDevueltos()
				IF NOT .IsOk
					This.Err.SetFrom(.Err, .Err.Value)
				ENDIF
			ENDWITH
		EndIf

 		Return Iif(This.isok, lcResult, Null) 

	Endfunc 	

	*===============================================================================
	*--09/09/08: Silvio Justiniano: Dispara la generación del archivo Secuencias.txt
	Function GenerarTxtCompsCliNoDevueltos(lcParam)
	
		LOCAL ltTimer, ldFechaSvr

		ltTimer = DATETIME()
		lcResult	= ""

		ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))

		If This.IsOk
			With This.CrearNuevaEnt('SAPCompEnvioCAB')
				lcResult = .CompsClienteNoDevueltos()
				IF NOT .IsOk
					This.Err.SetFrom(.Err, .Err.Value)
				ENDIF
			ENDWITH
		EndIf

 		Return Iif(This.isok, lcResult, Null) 

	Endfunc 	

	*===============================================================================
	*--09/09/08: Silvio Justiniano: Dispara la generación del archivo Fac.txt
	Function GenerarTxtCompsProvEnviados(lcParam)
	
		LOCAL ltTimer, ldFechaSvr

		ltTimer = DATETIME()
		lcResult	= ""

		ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))

		If This.IsOk
			With This.CrearNuevaEnt('SAPCompEnvioProvCAB')
				lcResult = .CompsProvEnviados()
				IF NOT .IsOk
					This.Err.SetFrom(.Err, .Err.Value)
				ENDIF
			ENDWITH
		EndIf

 		Return Iif(This.isok, lcResult, Null) 

	Endfunc 	
	
	*========================================================================
	FUNCTION NotasInsertarCompTotalxSS(lcParam)
	
		WITH This.CrearNuevaEnt('Nota')
			IF NOT .InsertarCompTotalxSS()
				This.Err.SetFrom(.Err, .Err.Value)
			ENDIF
		ENDWITH

 		RETURN IIF(This.isok, '', Null)

	ENDFUNC
	
	*========================================================================
	FUNCTION BPInsertarCompTotalxSS(lcParam)
	
		WITH This.CrearNuevaEnt('FacProv')
			IF NOT .InsertarCompTotalxSS()
				This.Err.SetFrom(.Err, .Err.Value)
			ENDIF
		ENDWITH

 		RETURN IIF(This.isok, '', Null)

	ENDFUNC
	*===================================================================	
	Function InsertarNvoLogErrores(ldFhProceso, lcNombre, lcParametro, lcClave, lnCodError, lcDescrip, lcStack)
	*===================================================================
		Local loRs As adodb.recordset
		Local lOk
		 
	    *mantis 5422: mejorar Proceso de Devolución
	    * se loguea el error
*		lOk = This.Nuevo()
		This.ProcLeer()
		
		loRs = This.Res.GetRs(This.nomentidad)
		loRs.AddNew 
		loRs.Fields("FhProceso").Value = ldFhProceso
		loRs.Fields("Nombre").Value = lcNombre
		loRs.Fields("Parametro").Value  = lcParametro
		loRs.Fields("Clave").Value = lcClave
		loRs.Fields("CodError").Value = lnCodError
		loRs.Fields("Descrip").Value = lcDescrip
		loRs.Fields("Stack").Value = lcStack

		This.ProcInsertar()

		loRs = Null
		
		Return This.IsOk
	EndFunc

Enddefine

**************************************************************************************
Define Class ProcAutom As cwrapper OlePublic
**************************************************************************************
	*===================================================================
	Function ProcesarDebitoDevDecom(lcXmlErr,lcTerminal,lcReqFormats, lcParam) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.I_ProcesarDebitoDevDecom(lcParam); 
			))
	Endfunc

	*===================================================================
	Function ProcesarBPPendientes(lcXmlErr,lcTerminal,lcReqFormats, lcParam) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.I_ProcesarBPPendientes(lcParam); 
			))
	Endfunc

	*===================================================================
	Function ProcesarInterCo(lcXmlErr,lcTerminal,lcReqFormats, lcParam) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.I_ProcesarInterCo(lcParam); 
			))
	Endfunc
	
	*===================================================================
	Function ProcesarDebitoCuotaON(lcXmlErr,lcTerminal,lcReqFormats, lcParam) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.I_ProcesarDebitoCuotaON(lcParam); 
			))
	EndFunc
	
	*===================================================================
	Function ProcesarNotaAprobada(lcXmlErr,lcTerminal,lcReqFormats, lcParam) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.I_ProcesarNotaAprobada(lcParam); 
			))
	Endfunc
	*===================================================================
	Function ProcesarPasajedeOPHist(lcXmlErr,lcTerminal,lcReqFormats,lcParam) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.I_ProcesarPasajedeOPHist(lcParam); 
			))
	Endfunc
	*===================================================================
	Function ProcesarEnvioSolicitudArti(lcXmlErr,lcTerminal,lcReqFormats,lcParam) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.I_ProcesarEnvioSolicitudArti(lcParam); 
			))
	Endfunc
	*===================================================================
	Function ProcesarEnvioCompProvSAP(lcXmlErr,lcTerminal,lcReqFormats,lcParam) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.I_ProcesarEnvioCompProvSAP(lcParam); 
			))
	Endfunc
	*===================================================================
	Function ProcesarEnvioCompProvSAPBlanco(lcXmlErr,lcTerminal,lcReqFormats,lcParam) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.I_ProcesarEnvioCompProvSAPBlanco(lcParam); 
			))
	Endfunc
	*===================================================================
	Function ProcesarEnvioCompProvSAPLotes(lcXmlErr,lcTerminal,lcReqFormats,lcParam) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.I_ProcesarEnvioCompProvSAPLotes(lcParam); 
			))
	Endfunc
	*===================================================================
	Function ProcesarEnvioSugerencia(lcXmlErr,lcTerminal,lcReqFormats,lcParam) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.I_ProcesarEnvioSugerencia(lcParam); 
			))
	Endfunc
	*===================================================================
	*--08/09/08: Silvio Justiniano: Dispara el contro automatico de proveedores "Faltantes en sgc"
	Function ProcesarFaltantesEnSGC(lcXmlErr,lcTerminal,lcReqFormats,lcParam) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.I_ProcesarFaltantesEnSGC(lcParam); 
			))
	ENDFUNC
	
	*===================================================================
	*--08/09/08: Silvio Justiniano: Dispara el contro automatico de proveedores "Comps. enviados y no devueltos"
	Function ProcesarCompsProvNoDevueltos(lcXmlErr,lcTerminal,lcReqFormats,lcParam) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.I_ProcesarCompsProvNoDevueltos(lcParam); 
			))
	ENDFUNC

	*===============================================================================
	*--09/09/08: Silvio Justiniano: Dispara la generación del archivo Secuencias.txt
	Function GenerarTxtCompsCliNoDevueltos(lcXmlErr,lcTerminal,lcReqFormats,lcParam) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.GenerarTxtCompsCliNoDevueltos(lcParam); 
			))
	ENDFUNC

	*===============================================================================
	*--09/09/08: Silvio Justiniano: Dispara la generación del archivo Fac.txt
	Function GenerarTxtCompsProvEnviados(lcXmlErr,lcTerminal,lcReqFormats,lcParam) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.GenerarTxtCompsProvEnviados(lcParam); 
			))
	ENDFUNC
	
	*===============================================================================
	*--10/09/08: Diego Piña: Proceso Automático para prorrateo de Total de Notas por SS.
	Function NotasInsertarCompTotalxSS(lcXmlErr,lcTerminal,lcReqFormats,lcParam) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.NotasInsertarCompTotalxSS(lcParam); 
			))
	ENDFUNC
	
	*===============================================================================
	*--10/09/08: Diego Piña: Proceso Automático para prorrateo de Total de BPs por SS.
	Function BPInsertarCompTotalxSS(lcXmlErr,lcTerminal,lcReqFormats,lcParam) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.BPInsertarCompTotalxSS(lcParam); 
			))
	ENDFUNC

Enddefine
