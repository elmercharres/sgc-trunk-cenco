* BizNumerador.Prg
* Clases para manejo de una entidad:
* Numeradores internos para tablas de Facturación
#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
define class BizRPTDiaPago as CBizEntSimple
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = "RPTDiaPago"
	DataServer = "FAC"
	PrefijoSp = "FACRPTDiaPago_"		&& Agregar el sufijo Int_ o Ext_, según corresponda
	


	*===================================================================
	Function LeerCabeceraxId(lnId)
	*===================================================================

			This.NomTabla = "RPTDiaPagoCab" 
	
			This.Procleer("LeerCabeceraxId", lnId)
			Return Iif(This.IsOk, This.Res.Save(), Null)
	EndFunc 
	
	*===================================================================
	Function LeerDetallexId(lnId)
	*===================================================================

			This.NomTabla = "RPTDiaPagoDet" 
	
			This.Procleer("LeerDetallexId", lnId)
			Return Iif(This.IsOk, This.Res.Save(), Null)
	EndFunc 


	*===========================================================================================
	Function PrepararDatosInsertar(lnIdEmpresa, lnIdRegion, lnIdp, lcFhVto, lcXmlDet, lcXmlTag)
	*===========================================================================================
		Local loRsDetComp As adodb.recordset, lcXmlBP, lcXmlNota, lcXmlBPSS, lcXmlNotaSS 
		Local lcFiltroNotas, lcXmlStructBP, lcXmlStructNota, lnCountId
		LOCAL loRsCab As adodb.recordset, loRsDet As adodb.recordset
		

		*-- Cargar estructura datos Cabecera
		If This.IsOk
			This.LeerCabeceraxId(null)
		Endif
		
		*-- Cargar estructura datos Detalle
		If This.IsOk
			This.LeerDetallexId(null)
		EndIf

		*-- Cargar al res los comprobantes 
		IF This.IsOk
			With This.Global.GetResource()
					.ReqFormats = 'DS.ADO'
					.Load(lcXmlDet)
					loRsDetComp = .Getrs("OPDetInsertar")							
				
					.ReqFormats = 'TS.ATT'
					loRsDetComp.UpdateBatch 
					
					*-- Filtro Boletos
					loRsDetComp.Filter = "IdTipoComp = " + STR(TIPOCOMP_BOLETOPAGO)
					lcXmlBP = .Save()
					
					loRsDetComp.Filter = ""
					
					*-- Filtro Notas
					lcFiltroNotas =  "IdTipoComp = " + ALLTRIM(STR(TIPOCOMPNOTAS_CREMP)) + " OR " + ;
											"IdTipoComp = " + ALLTRIM(STR(TIPOCOMPNOTAS_DBEMP)) + " OR " + ;
											"IdTipoComp = " + ALLTRIM(STR(TIPOCOMPNOTAS_CRPROV)) + " OR " + ;
											"IdTipoComp = " + ALLTRIM(STR(TIPOCOMPNOTAS_DBPROV))
											
					loRsDetComp.Filter = lcFiltroNotas 
					lcXmlNota = .Save()					

					If Not .IsOk
						This.Err.SetFrom( .Err )
					Endif
			EndWith
		EndIf
		

		IF This.IsOk		
			*-- Obtener montos de BP por SS
			If This.IsOk
				With This.CrearNuevaEnt('FACProv')
					lcXmlBPSS = .ListarDatosSS(lcXmlBP, lcXmlTag)			
					If Not .IsOk
						This.Err.SetFrom( .Err )
					Endif
				EndWith
			EndIf
			
			*-- Obtener montos de Notas por SS
			If This.IsOk
				With This.CrearNuevaEnt('NotaTotalSS')
					lcXmlNotaSS = .ListarDatosSS(lcXmlNota, lcXmlTag)			
					If Not .IsOk
						This.Err.SetFrom( .Err )
					Endif
				EndWith
			EndIf		
		Endif


		*-- Crear Cursor con Datos de Comprobantes por Sector/Seccion
		If This.IsOk

			lcXmlStructBP = "IdTipoComp I, Idb I, IdMov I, FhImpContable D, SS I, Total Y"
			lcXmlStructNota = "IdTipoComp I, Idb I, IdMov I, FhImpContable D, SS I, Total Y"
			
			With This.Global.GetResource()
				.DefaultTableType = 'C'
				.ReqFormats = 'TS.ATT'
				
				*-- Cursor con datos de BP
				.settabledef( 0, , ,"DatosBPxSS", lcXmlStructBP)
				.Load(lcXmlBPSS)		
				If Not .IsOk
					This.Err.SetFrom( .Err )
				Endif				

				*-- Cursor con datos de Notas
				If This.IsOk
					.settabledef( 1, , ,"DatosNotaxSS", lcXmlStructNota)
					.Load(lcXmlNotaSS)
					If Not .IsOk
						This.Err.SetFrom( .Err )
					Endif	
				Endif	
			
			EndWith
		Endif	

		*-- Crear Cursor con Signo por Tipo de Comprobante
		IF This.IsOk
			CREATE CURSOR SignoxIdTipoComp (IdTipoComp I, Signo I)
			
			INSERT INTO SignoxIdTipoComp VALUES (TIPOCOMP_BOLETOPAGO, 1)
			INSERT INTO SignoxIdTipoComp VALUES (TIPOCOMPNOTAS_CREMP, 1)
			INSERT INTO SignoxIdTipoComp VALUES (TIPOCOMPNOTAS_DBEMP, -1)
			INSERT INTO SignoxIdTipoComp VALUES (TIPOCOMPNOTAS_CRPROV, -1)
			INSERT INTO SignoxIdTipoComp VALUES (TIPOCOMPNOTAS_DBPROV, 1)
			
		EndIf

		If This.IsOk
			*-- Cursor Consolidado
			SELECT a.IdTipoComp, a.Idb, a.IdMov, a.FhImpContable, a.SS, a.Total * b.Signo as Total;
				From DatosBPxSS a ;
				Inner Join SignoxIdTipoComp b ON a.IdTipoComp = b.IdTipoComp ;
			UNION ;
			SELECT a.IdTipoComp, a.Idb, a.IdMov, a.FhImpContable, a.SS, a.Total * b.Signo as Total;
				From DatosNotaxSS a ;
				Inner Join SignoxIdTipoComp b ON a.IdTipoComp = b.IdTipoComp ;
			INTO CURSOR DatosConsxSS

			*-- Cursor Consolidado Agrupado					
			SELECT 0000000 as Id, Idb, FhImpContable, SS, Sum(Total) as Monto ;
			From DatosConsxSS ;
			Group by Idb, FhImpContable, SS ;
			INTO CURSOR DatosConsAgrupxSS READWRITE 
		
			IF USED("DatosBPxSS")
				USE IN DatosBPxSS
			ENDIF
			
			IF USED("DatosNotaxSS")
				USE IN DatosNotaxSS
			ENDIF
			
			IF USED("SignoxIdTipoComp")
				USE IN SignoxIdTipoComp
			ENDIF
		Endif	

		
		*-- Armar Cabecera
		If This.IsOk
			lnCountId = 0 
			
			loRsCab = This.Res.GetRs("RPTDiaPagoCab" )

			IF This.IsOk
				SELECT DatosConsAgrupxSS
				SCAN
					lnCountId = lnCountId + 1
					
					Replace Id WITH lnCountId

					With loRsCab 
						.AddNew
						.Fields("Id").value 				= lnCountId 
						.Fields("Idp").value 				= lnIdp
						.Fields("SS").value 				= DatosConsAgrupxSS.SS
						.Fields("FhImpContable").value 		= DatosConsAgrupxSS.FhImpContable
						.Fields("FhVto").value 			    = lcFhVto
						.Fields("Idb").value 				= DatosConsAgrupxSS.Idb
						.Fields("Monto").value 				= DatosConsAgrupxSS.Monto
					ENDWITH							
				ENDSCAN
			ENDIF
		
			IF This.IsOk
				loRsCab.UpdateBatch 
			ENDIF
		Endif	


		*-- Armar Detalle
		If This.IsOk
			
			loRsDet = This.Res.GetRs("RPTDiaPagoDet" )

			IF This.IsOk
				SELECT b.Id, a.IdTipoComp, a.Idb, a.IdMov, a.Total as Monto ;
				FROM DatosConsxSS a ;
				INNER JOIN DatosConsAgrupxSS b ON a.Idb = b.Idb AND a.SS = b.SS AND a.FhImpContable = b.FhImpContable ;
				INTO CURSOR DatosArmarDet 

				SELECT DatosArmarDet 
				
				SCAN				
					With loRsDet
						.AddNew
						.Fields("Id").value 			= DatosArmarDet.Id
						.Fields("IdTipoComp").value 	= DatosArmarDet.IdTipoComp
						.Fields("Idb").value 			= DatosArmarDet.Idb
						.Fields("IdMov").value 			= DatosArmarDet.IdMov
						.Fields("Monto").value 			= DatosArmarDet.Monto
					ENDWITH							
				ENDSCAN
			ENDIF
		
			IF This.IsOk
				loRsDet.UpdateBatch 
			ENDIF
		Endif	


		IF USED("DatosConsxSS")
			USE IN DatosConsxSS
		ENDIF
		
		IF USED("DatosConsAgrupxSS")
			USE IN DatosConsAgrupxSS
		ENDIF

		IF USED("DatosArmarDet")
			USE IN DatosArmarDet
		ENDIF

		
		lcXmlBP = Null
		lcXmlNota = Null
		lcXmlBPSS = Null
		lcXmlNotaSS = Null
		loRsDetComp = Null
		loRsCab = Null
		loRsDet = Null
		
		
		Return Iif(This.IsOk, This.Res.Save(), Null)
		
	EndFunc 
	
	*===================================================================
	FUNCTION InsertarCabDet(lcNumeroSAP, lcXmlReporteDiaPago, lcOrigen)
	*===================================================================
	* Inserta Cabecera y Detalle de los registros del Reporte día Pago.
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.ProcEjecutar("InsertarCabDet", lcXmlReporteDiaPago) 
		IF NOT This.IsOk
			With This.CrearNuevaEnt('SAPCtaCte') 
				.CargarErrorLogProceso(lcNumeroSAP, "Función = RPTDiaPago.InsertarCabDet \ " + This.err.Msg, ;
						"T", lcOrigen,null,null,null,null,3) 
				If Not .IsOk
					This.Err.SetFrom( .Err )
					Exit
				Endif
			ENDWITH
		ENDIF
				
		Return Iif(This.IsOk, '', Null) 
	ENDFUNC
	
	*===================================================================
	FUNCTION EliminarCabDet(lcNumeroSAP, lcXmlReporteDiaPago, lcOrigen)
	*===================================================================
	* Elimina Cabecera y Detalle de los registros del Reporte día Pago.
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.ProcEjecutar("EliminarCabDet", lcXmlReporteDiaPago) 
		IF NOT This.IsOk
			With This.CrearNuevaEnt('SAPCtaCte') 
				.CargarErrorLogProceso(lcNumeroSAP, "Función = RPTDiaPago.EliminarCabDet \ " + This.err.Msg, ;
						"T", lcOrigen,null,null,null,null,3) 
				If Not .IsOk
					This.Err.SetFrom( .Err )
					Exit
				Endif
			ENDWITH
		ENDIF
		
		Return Iif(This.IsOk, '', Null) 
	ENDFUNC
	
	*===================================================================
	FUNCTION PrepararDatosListar(lnIdEmpresa, lnIdRegion, ldFhDesde, ldFhHasta, lcTipoFecha, ;
							lcTipoProv, lcxmlProv, lcTagProv, lcTipoSS, lcxmlSS, lcTagSS, lcTipoCC, lcXmlCC, lcTagCC, lcTipoAgrup)
	*===================================================================
	* Lista y Agrupa datos principales del Reporte
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		LOCAL lcReqFormats, lcXmlDatos, lcXmlStructDatos, lnCount, lnDescripFija, lcXmlOut
			
		*-- Setear ReqFormats como TS.ATT
		lcReqFormats = This.Res.ReqFormats 
		This.Res.ReqFormats = "TS.ATT"

		*-- Dependiendo de la combinación de parametros invoca al SP correspondiente para obtener los datos
		IF lcTipoProv = "T" && Todos los Proveedores
			IF lcTipoSS = "T" && Todos los Sectores / Secciones	
				IF lcTipoCC = "T" && Todos los CC
					IF This.ProcListarEx ("ListarTodos", lnIdEmpresa, lnIdRegion, ldFhDesde, ldFhHasta, lcTipoFecha)
						lcXmlDatos = This.Res.save()
					ENDIF	
				ELSE && Rango de CC
					IF This.ProcListarEx ("ListarxCC", lnIdEmpresa, lnIdRegion, ldFhDesde, ldFhHasta, lcTipoFecha, ;							
																lcXmlCC, lcTagCC)
						lcXmlDatos = This.Res.save()
					ENDIF	
				ENDIF 						
			ELSE && Rango de Sectores / Secciones
				IF lcTipoCC = "T" && Todos los CC
					IF This.ProcListarEx ("ListarxSS", lnIdEmpresa, lnIdRegion, ldFhDesde, ldFhHasta, lcTipoFecha, ;							
																lcxmlSS, lcTagSS)
						lcXmlDatos = This.Res.save()
					ENDIF	
				ELSE && Rango de CC
					IF This.ProcListarEx ("ListarTodosProv", lnIdEmpresa, lnIdRegion, ldFhDesde, ldFhHasta, lcTipoFecha, ;							
																lcxmlSS, lcTagSS, lcXmlCC, lcTagCC)
						lcXmlDatos = This.Res.save()
					ENDIF	
				ENDIF 										
			ENDIF
		ELSE && Rango de Proveedores
			IF lcTipoSS = "T" && Todos los Sectores / Secciones	
				IF lcTipoCC = "T" && Todos los CC
					IF This.ProcListarEx ("ListarxProv", lnIdEmpresa, lnIdRegion, ldFhDesde, ldFhHasta, lcTipoFecha, ;							
																lcxmlProv, lcTagProv)
						lcXmlDatos = This.Res.save()
					ENDIF	
				ELSE && Rango de CC
					IF This.ProcListarEx ("ListarTodosSS", lnIdEmpresa, lnIdRegion, ldFhDesde, ldFhHasta, lcTipoFecha, ;							
																lcxmlProv, lcTagProv, lcXmlCC, lcTagCC)
						lcXmlDatos = This.Res.save()
					ENDIF	
				ENDIF 							
			ELSE && Rango de Sectores / Secciones
				IF lcTipoCC = "T" && Todos los CC
					IF This.ProcListarEx ("ListarTodosCC", lnIdEmpresa, lnIdRegion, ldFhDesde, ldFhHasta, lcTipoFecha, ;							
																lcxmlProv, lcTagProv, lcxmlSS, lcTagSS)
						lcXmlDatos = This.Res.save()
					ENDIF	
				ELSE && Rango de CC
					IF This.ProcListarEx ("ListarxXml", lnIdEmpresa, lnIdRegion, ldFhDesde, ldFhHasta, lcTipoFecha, ;							
																lcxmlProv, lcTagProv, lcxmlSS, lcTagSS, lcXmlCC, lcTagCC)
						lcXmlDatos = This.Res.save()
					ENDIF	
				ENDIF 						
			ENDIF
		ENDIF
		
		*-- Restaurar ReqFormats Original
		This.Res.ReqFormats = lcReqFormats
				
		*-- Agrupa Datos según corresponda
		IF This.IsOk
			lcXmlStructDatos = "IdEmpresa I, DesEmp C(30), IdRegion I, DesReg C(30), ; 
								 CodigoProv I, RazonSocial C(50), Cuit C(13), Sector C(1), DesSector C(30), ;
									Seccion C(1), DesSeccion C(30), CC I, DesCC C(50), ;
									FhImpContable D, FhVto D, Monto Y"
				
			WITH This.Global.GetResource()
				.DefaultTableType = 'C'
				.ReqFormats = 'TS.ATT'
				
				*-- Cursor con datos principales
				.settabledef( 0, , ,"RptDiaPagoDatosIn", lcXmlStructDatos)
				.Load(lcXmlDatos)		
				IF Not .IsOk
					This.Err.SetFrom( .Err )
				ENDIF 				
			ENDWITH 


			IF This.IsOk

				lnDescripFija = "Plazo Promedio Ponderado "

				IF USED("RptDiaPagoDatosIn")
					SELECT RptDiaPagoDatosIn
					COUNT TO lnCount 
					
					IF lnCount > 0 						
						*-- Cursor de Salida 
						*!* Modificado por Diego Piña 05/01/09: Se redondea a tres decimales el promedio de días.
						CREATE CURSOR RptDiaPagoDatosOut (IdEmpresa I, DesEmp C(100), IdRegion I, DesReg C(30), ; 
								 						CodigoProv I, RazonSocial C(50), Cuit C(13), Sector C(1), DesSector C(30), ;
														Seccion C(1), DesSeccion C(30), CC I, DesCC C(50), ;
														FhImpContable D, FhVto D, Monto Y, PlazoReal I, Participacion Y, PromedioDias N(10,3), ;
														TipoLinea C(1), PromedioDiasTot N(10,3))
						
						*-- Agrupa según selección										
						DO CASE
							CASE lcTipoAgrup = "E" && Agrupa por Empresa / Región							

								This.AgrupaEmpresaRegion (lnIdRegion, lnDescripFija)	

							CASE lcTipoAgrup = "P" && Agrupa por Proveedor

								This.AgrupaProveedor (lnDescripFija)	

							CASE lcTipoAgrup = "S" && Agrupa por Sector / Sección 

								This.AgrupaSectorSeccion (lnDescripFija)	

							CASE lcTipoAgrup = "C" && Agrupa por Centro de Costos

								This.AgrupaCC (lnDescripFija)	
							
						ENDCASE 
					ELSE
						This.Err.SetNew( 2, "No se han encontrado datos" ) 
					ENDIF
				ENDIF 	
			ENDIF 		
		ENDIF		
		
		*-- Retornar Xml de Cursor con datos agrupados
		IF This.IsOk
			WITH This.Global.GetResource()
				.ReqFormats = "TS.ATT"
				.AddCursor('RptDiaPagoDatosOut')
				lcXmlOut = .Save()			
			ENDWITH	
			IF USED('RptDiaPagoDatosIn')
				USE IN RptDiaPagoDatosIn
			ENDIF
			IF USED('RptDiaPagoDatosOut')
				USE IN RptDiaPagoDatosOut
			ENDIF 
		ENDIF

		RETURN IIF(This.IsOk, lcXmlOut, Null) 
	ENDFUNC

	
	*===================================================================
	FUNCTION AgrupaEmpresaRegion (lnIdRegion, lnDescripFija)
	*04/06/2013 ERS 2774  Leonardo Ranieli, Baufest Declaración de Variables: lnTotal
	*===================================================================
	*-- Agrupa por Empresa y todas o alguna Región
	*-- Deja el cursor agrupado RptDiaPagoDatosOut
		LOCAL lnant, lnTotalMonto, lnDescrip, lnClave, lnclave2
		Local lnTotal
		IF lnIdRegion = 0 && Si son todas las Regiones se agrupa por Empresa solamente 
								
			*-- Cursor auxiliar
			SELECT * ;
			FROM RptDiaPagoDatosIn ;
			ORDER BY IdEmpresa, IdRegion ;
			INTO CURSOR RptDiaPagoDatosAux READWRITE  
			
			*!* Agregado por Diego Piña (07/01/09): El total de promedio de días se basa en el monto total y no en 
			*!* los subtotales.
				SELECT sum(monto) as Monto From RptDiaPagoDatosAux INTO CURSOR Total ReadWrite
				
				lnTotal = Total.Monto
				
				USE IN Total
			*!* Fin Piña

			SELECT RptDiaPagoDatosAux

			lnant = 0
			lnTotalMonto = 0
			lnDescrip = "" 							
			lnClave = 0

			SCAN 
		 										
				*-- Inserto Total									
				IF NOT EMPTY(lnant) AND lnant <> RptDiaPagoDatosAux.IdEmpresa	 											

		 			lnDescrip = lnDescripFija + lnDescrip
		 											
		 			*-- Inserto Total 
		 			INSERT INTO RptDiaPagoDatosOut (IdEmpresa, DesEmp, PromedioDias, Monto, TipoLinea);
		 			VALUES (lnClave, lnDescrip, 0, lnTotalMonto, "T")
		 															
					*-- Actualizo valores calculados	
					*!* Modificado por Diego Piña 05/01/09: Redondeo a tres decimales (pedido por Pyñeiro)
					IF lnTotalMonto <> 0
						UPDATE RptDiaPagoDatosOut ; && Detalles 
						Set Participacion = ROUND(Monto / lnTotalMonto,3), ;
						 	PromedioDias = PlazoReal * ROUND(Monto / lnTotalMonto,3) ;
						WHERE TipoLinea = "D" AND IdEmpresa = lnClave 
					ENDIF
					
					SELECT Sum(PromedioDias) as PromedioDias;
					From RptDiaPagoDatosOut ;
					Where IdEmpresa = lnClave AND TipoLinea = "D" ;
					INTO CURSOR TotalPromedioDias 
					*!* Modificado por: Diego Piña (19/12/2008) - Piñeyro pidió que el subtotal tenga el campo EmpReg con datos.
*!*						UPDATE RptDiaPagoDatosOut ; && Total
*!*						SET IdEmpresa = 0, ; 
*!*							PromedioDias = TotalPromedioDias.PromedioDias ;								
*!*						Where TipoLinea = "T" AND IdEmpresa = lnClave 
					
					UPDATE RptDiaPagoDatosOut ; && Total
					SET PromedioDias = TotalPromedioDias.PromedioDias ;								
					Where TipoLinea = "T" AND IdEmpresa = lnClave 
					
					USE IN TotalPromedioDias
									
		 			lnTotalMonto = 0
					lnDescrip = ""
		 			lnClave = 0 									 	
		 		ENDIF 
				
				*!* Modificado por Diego Piña (07/01/09): El total de promedio de días se basa en el monto total y no en 
				*!* los subtotales.
				*-- Inserto Detalle
				INSERT INTO RptDiaPagoDatosOut ;
				VALUES (;
						RptDiaPagoDatosAux.IdEmpresa, RptDiaPagoDatosAux.DesEmp, RptDiaPagoDatosAux.IdRegion, ;
						RptDiaPagoDatosAux.DesReg, RptDiaPagoDatosAux.CodigoProv, RptDiaPagoDatosAux.RazonSocial, ;
						RptDiaPagoDatosAux.Cuit, RptDiaPagoDatosAux.Sector, RptDiaPagoDatosAux.DesSector, ; 
						RptDiaPagoDatosAux.Seccion, RptDiaPagoDatosAux.DesSeccion, RptDiaPagoDatosAux.CC, ;
						RptDiaPagoDatosAux.DesCC, RptDiaPagoDatosAux.FhImpContable, RptDiaPagoDatosAux.FhVto, ;
						RptDiaPagoDatosAux.Monto, RptDiaPagoDatosAux.FhVto - RptDiaPagoDatosAux.FhImpContable, 0, 0, "D", ;
						ROUND((RptDiaPagoDatosAux.FhVto - RptDiaPagoDatosAux.FhImpContable) * (RptDiaPagoDatosAux.Monto / lnTotal),3) )
				
				*-- Cambiar valor anterior
				lnant = RptDiaPagoDatosAux.IdEmpresa

				*-- Acumular Monto
				lnTotalMonto = lnTotalMonto + RptDiaPagoDatosAux.Monto
				
				*-- Setear nueva clave							
				IF EMPTY(lnClave)
					lnClave = RptDiaPagoDatosAux.IdEmpresa
				ENDIF 
 				
 				*-- Setear nueva descripción						
				IF EMPTY(lnDescrip)
					lnDescrip = "Empresa: " + ALLTRIM(RptDiaPagoDatosAux.DesEmp) + " "
				ENDIF
								
			ENDSCAN 

		 	lnDescrip = lnDescripFija + lnDescrip

		 	*-- Inserto Total 
			INSERT INTO RptDiaPagoDatosOut (IdEmpresa, DesEmp, PromedioDias, Monto, TipoLinea);
		 									VALUES (lnClave, lnDescrip, 0, lnTotalMonto, "T")
		 															
			*-- Actualizo valores calculados	
			*!* Modificado por Diego Piña 05/01/09: Redondeo a tres decimales (pedido por Pyñeiro)										
			IF lnTotalMonto <> 0
				UPDATE RptDiaPagoDatosOut ; && Detalles 
				Set Participacion = ROUND(Monto / lnTotalMonto,3), ;
				 	PromedioDias = PlazoReal * ROUND(Monto / lnTotalMonto,3) ;
				WHERE TipoLinea = "D" AND IdEmpresa = lnClave 
			ENDIF

			SELECT Sum(PromedioDias) as PromedioDias;
			From RptDiaPagoDatosOut ;
			Where IdEmpresa = lnClave AND TipoLinea = "D" ;
			INTO CURSOR TotalPromedioDias 
			
			*!* Modificado por: Diego Piña (19/12/2008) - Piñeyro pidió que el subtotal tenga el campo EmpReg con datos.
*!*				UPDATE RptDiaPagoDatosOut ; && Total
*!*				SET IdEmpresa = 0, ; 
*!*					PromedioDias = TotalPromedioDias.PromedioDias ;								
*!*				Where TipoLinea = "T" AND IdEmpresa = lnClave 
			
			UPDATE RptDiaPagoDatosOut ; && Total
			SET PromedioDias = TotalPromedioDias.PromedioDias ;								
			Where TipoLinea = "T" AND IdEmpresa = lnClave 
			
			*!* Modificado por Diego Piña (07/01/09): El Total de Prom Días se calcula con el monto total y no con el de subtotales.
			*!* Total de todos los registros
				SELECT sum(PromedioDiasTot) as PromedioDias, sum(monto) as Monto ;
				From RptDiaPagoDatosOut ;
				WHERE TipoLinea = "D" ;
				Into Cursor TotalReporte
				
				INSERT INTO RptDiaPagoDatosOut (CC, DesEmp, PromedioDias, Monto, TipoLinea);
			 	VALUES (0, "Total Reporte:", TotalReporte.PromedioDias, TotalReporte.Monto, "Z")
		 	*!* Fin Diego Piña (05/01/09)

			USE IN TotalPromedioDias
			USE IN RptDiaPagoDatosAux

		ELSE && Agrupa por Región

			*-- Cursor auxiliar
			SELECT * ;
			FROM RptDiaPagoDatosIn ;
			ORDER BY IdEmpresa, IdRegion ;
			INTO CURSOR RptDiaPagoDatosAux READWRITE  
			
			*!* Agregado por Diego Piña (07/01/09): El total de promedio de días se basa en el monto total y no en 
			*!* los subtotales.
				SELECT sum(monto) as Monto From RptDiaPagoDatosAux INTO CURSOR Total ReadWrite
				
				lnTotal = Total.Monto
				
				USE IN Total
			*!* Fin Piña

			SELECT RptDiaPagoDatosAux

			lnant = ""
			lnTotalMonto = 0
			lnDescrip = "" 							
			lnClave = 0
			lnclave2 = 0

			SCAN 
														
				*-- Inserto Total																						
				IF NOT EMPTY(lnant) AND lnant <> VAL(STR(RptDiaPagoDatosAux.IdEmpresa,1) + STR(RptDiaPagoDatosAux.IdRegion,1))
					 											
					lnDescrip = lnDescripFija + lnDescrip
		 											
					*-- Inserto Total 
					INSERT INTO RptDiaPagoDatosOut (IdEmpresa, DesEmp, IdRegion, PromedioDias, Monto, TipoLinea);
					VALUES (lnClave, lnDescrip, lnClave2, 0, lnTotalMonto, "T")
		 															
					*-- Actualizo valores calculados	
					*!* Modificado por Diego Piña 05/01/09: Redondeo a tres decimales (pedido por Pyñeiro)										
					IF lnTotalMonto <> 0
						UPDATE RptDiaPagoDatosOut ; && Detalles 
						Set Participacion = ROUND(Monto / lnTotalMonto,3), ;
						 	PromedioDias = PlazoReal * ROUND(Monto / lnTotalMonto,3) ;
						WHERE TipoLinea = "D" AND IdEmpresa = lnClave AND IdRegion = lnClave2 
					ENDIF
				
					SELECT Sum(PromedioDias) as PromedioDias;
					From RptDiaPagoDatosOut ;
					Where IdEmpresa = lnClave AND IdRegion = lnClave2 AND TipoLinea = "D" ;
					INTO CURSOR TotalPromedioDias 
					
					*!* Modificado por: Diego Piña (19/12/2008) - Piñeyro pidió que el subtotal tenga el campo EmpReg con datos.
*!*						UPDATE RptDiaPagoDatosOut ; && Total
*!*						SET IdEmpresa = 0, ;
*!*							IdRegion = 0, ; 
*!*							PromedioDias = TotalPromedioDias.PromedioDias ;								
*!*						Where TipoLinea = "T" AND IdEmpresa = lnClave AND IdRegion = lnClave2 

					UPDATE RptDiaPagoDatosOut ; && Total
					SET PromedioDias = TotalPromedioDias.PromedioDias ;								
					Where TipoLinea = "T" AND IdEmpresa = lnClave AND IdRegion = lnClave2 
					
					USE IN TotalPromedioDias
							
					lnTotalMonto = 0
					lnDescrip = ""
					lnClave = 0 
					lnClave2 = 0
		 											 	
				ENDIF 
				
				*!* Modificado por Diego Piña (07/01/09): El total de promedio de días se basa en el monto total y no en 
				*!* los subtotales.
				*-- Inserto Detalle
				INSERT INTO RptDiaPagoDatosOut ;
				VALUES (;
						RptDiaPagoDatosAux.IdEmpresa, RptDiaPagoDatosAux.DesEmp, RptDiaPagoDatosAux.IdRegion, ;
						RptDiaPagoDatosAux.DesReg, RptDiaPagoDatosAux.CodigoProv, RptDiaPagoDatosAux.RazonSocial, ;
						RptDiaPagoDatosAux.Cuit, RptDiaPagoDatosAux.Sector, RptDiaPagoDatosAux.DesSector, ; 
						RptDiaPagoDatosAux.Seccion, RptDiaPagoDatosAux.DesSeccion, RptDiaPagoDatosAux.CC, ;
						RptDiaPagoDatosAux.DesCC, RptDiaPagoDatosAux.FhImpContable, RptDiaPagoDatosAux.FhVto, ;
						RptDiaPagoDatosAux.Monto, RptDiaPagoDatosAux.FhVto - RptDiaPagoDatosAux.FhImpContable, 0, 0, "D", ;
						ROUND((RptDiaPagoDatosAux.FhVto - RptDiaPagoDatosAux.FhImpContable) * (RptDiaPagoDatosAux.Monto / lnTotal),3) )

				*-- Cambiar valor anterior
				lnant = VAL(STR(RptDiaPagoDatosAux.IdEmpresa,1) + STR(RptDiaPagoDatosAux.IdRegion,1))
				
				*-- Acumular Monto
				lnTotalMonto = lnTotalMonto + RptDiaPagoDatosAux.Monto
		 		
		 		*-- Setear nueva clave									
				IF EMPTY(lnClave)
					lnClave = RptDiaPagoDatosAux.IdEmpresa
 					lnclave2 = RptDiaPagoDatosAux.IdRegion
 				ENDIF 
 				
 				*-- Setear nueva descripción
 				IF EMPTY(lnDescrip)
 					lnDescrip = "Empresa: " + ALLTRIM(RptDiaPagoDatosAux.DesEmp) + " - " + ;
 								"Región: " + ALLTRIM(RptDiaPagoDatosAux.DesReg) + " "
 				ENDIF
 																
			ENDSCAN 

			lnDescrip = lnDescripFija + lnDescrip
	
			*-- Inserto Total 
		 	INSERT INTO RptDiaPagoDatosOut (IdEmpresa, DesEmp, IdRegion, PromedioDias, Monto, TipoLinea);
		 	VALUES (lnClave, lnDescrip, lnClave2, 0, lnTotalMonto, "T")
		 															
			*-- Actualizo valores calculados
			*!* Modificado por Diego Piña 05/01/09: Redondeo a tres decimales (pedido por Pyñeiro)											
			IF lnTotalMonto <> 0
				UPDATE RptDiaPagoDatosOut ; && Detalles 
				Set Participacion = ROUND(Monto / lnTotalMonto,3), ;
				 	PromedioDias = PlazoReal * ROUND(Monto / lnTotalMonto,3) ;
				WHERE TipoLinea = "D" AND IdEmpresa = lnClave AND IdRegion = lnClave2 
			ENDIF

			SELECT Sum(PromedioDias) as PromedioDias;
			From RptDiaPagoDatosOut ;
			Where IdEmpresa = lnClave AND IdRegion = lnClave2 AND TipoLinea = "D" ;
			INTO CURSOR TotalPromedioDias 

			*!* Modificado por: Diego Piña (19/12/2008) - Piñeyro pidió que el subtotal tenga el campo EmpReg con datos.
*!*				UPDATE RptDiaPagoDatosOut ; && Total
*!*				SET IdEmpresa = 0, ; 
*!*					IdRegion = 0, ;
*!*					PromedioDias = TotalPromedioDias.PromedioDias ;								
*!*				Where TipoLinea = "T" AND IdEmpresa = lnClave AND IdRegion = lnClave2 

			UPDATE RptDiaPagoDatosOut ; && Total
			SET PromedioDias = TotalPromedioDias.PromedioDias ;								
			Where TipoLinea = "T" AND IdEmpresa = lnClave AND IdRegion = lnClave2 
			
			*!* Modificado por Diego Piña (07/01/09): El Total de Prom Días se calcula con el monto total y no con el de subtotales.
			*!* Total de todos los registros
				SELECT sum(PromedioDiasTot) as PromedioDias, sum(monto) as Monto ;
				From RptDiaPagoDatosOut ;
				WHERE TipoLinea = "D" ;
				Into Cursor TotalReporte
				
				INSERT INTO RptDiaPagoDatosOut (CC, DesEmp, PromedioDias, Monto, TipoLinea);
			 	VALUES (0, "Total Reporte:", TotalReporte.PromedioDias, TotalReporte.Monto, "Z")
		 	*!* Fin Diego Piña (05/01/09)

			USE IN TotalPromedioDias
			USE IN RptDiaPagoDatosAux								
								
		ENDIF

	ENDFUNC

	*===================================================================
	FUNCTION AgrupaProveedor (lnDescripFija)
	*04/06/2013 ERS 2774  Leonardo Ranieli, Baufest Declaración de Variables: lnTotal
	*===================================================================
	*-- Agrupa por Proveedor 
	*-- Deja el cursor agrupado RptDiaPagoDatosOut
		LOCAL lnant, lnTotalMonto, lnDescrip, lnClave
		Local lnTotal

		*-- Cursor auxiliar
		SELECT * ;
		FROM RptDiaPagoDatosIn ;
		ORDER BY CodigoProv;
		INTO CURSOR RptDiaPagoDatosAux READWRITE  
		
		*!* Agregado por Diego Piña (07/01/09): El total de promedio de días se basa en el monto total y no en 
		*!* los subtotales.
			SELECT sum(monto) as Monto From RptDiaPagoDatosAux INTO CURSOR Total ReadWrite
			
			lnTotal = Total.Monto
			
			USE IN Total
		*!* Fin Piña

		SELECT RptDiaPagoDatosAux

		lnant = ""
		lnTotalMonto = 0
		lnDescrip = "" 							
		lnClave = 0

		SCAN 
		
			*-- Inserto Total																						
			IF NOT EMPTY(lnant) AND lnant <> RptDiaPagoDatosAux.CodigoProv
				 											
				lnDescrip = lnDescripFija + lnDescrip
	 											
				*-- Inserto Total 
				INSERT INTO RptDiaPagoDatosOut (CodigoProv, DesEmp, PromedioDias, Monto, TipoLinea);
				VALUES (lnClave, lnDescrip, 0, lnTotalMonto, "T")
	 															
				*-- Actualizo valores calculados
				*!* Modificado por Diego Piña 05/01/09: Redondeo a tres decimales (pedido por Pyñeiro)											
				IF lnTotalMonto <> 0
					UPDATE RptDiaPagoDatosOut ; && Detalles 
					Set Participacion = ROUND(Monto / lnTotalMonto,3), ;
					 	PromedioDias = PlazoReal * ROUND(Monto / lnTotalMonto,3) ;
					WHERE TipoLinea = "D" AND CodigoProv = lnClave 
				ENDIF
			
				SELECT Sum(PromedioDias) as PromedioDias;
				From RptDiaPagoDatosOut ;
				Where CodigoProv = lnClave AND TipoLinea = "D" ;
				INTO CURSOR TotalPromedioDias 
				
				*!* Modificado por: Diego Piña (19/12/2008) - Piñeyro pidió que el subtotal tenga el campo Prov con datos.
*!*					UPDATE RptDiaPagoDatosOut ; && Total
*!*					SET CodigoProv = 0, ; 
*!*						PromedioDias = TotalPromedioDias.PromedioDias ;								
*!*					Where TipoLinea = "T" AND CodigoProv = lnClave 

					UPDATE RptDiaPagoDatosOut ; && Total
					SET PromedioDias = TotalPromedioDias.PromedioDias ;								
					Where TipoLinea = "T" AND CodigoProv = lnClave 
				
				USE IN TotalPromedioDias
						
				lnTotalMonto = 0
				lnDescrip = ""
				lnClave = 0 
	 											 	
			ENDIF 
			
			*!* Modificado por Diego Piña (07/01/09): El total de promedio de días se basa en el monto total y no en 
			*!* los subtotales.
			*-- Inserto Detalle
			INSERT INTO RptDiaPagoDatosOut ;
			VALUES (;
					RptDiaPagoDatosAux.IdEmpresa, RptDiaPagoDatosAux.DesEmp, RptDiaPagoDatosAux.IdRegion, ;
					RptDiaPagoDatosAux.DesReg, RptDiaPagoDatosAux.CodigoProv, RptDiaPagoDatosAux.RazonSocial, ;
					RptDiaPagoDatosAux.Cuit, RptDiaPagoDatosAux.Sector, RptDiaPagoDatosAux.DesSector, ; 
					RptDiaPagoDatosAux.Seccion, RptDiaPagoDatosAux.DesSeccion, RptDiaPagoDatosAux.CC, ;
					RptDiaPagoDatosAux.DesCC, RptDiaPagoDatosAux.FhImpContable, RptDiaPagoDatosAux.FhVto, ;
					RptDiaPagoDatosAux.Monto, RptDiaPagoDatosAux.FhVto - RptDiaPagoDatosAux.FhImpContable, 0, 0, "D", ;
					ROUND((RptDiaPagoDatosAux.FhVto - RptDiaPagoDatosAux.FhImpContable) * (RptDiaPagoDatosAux.Monto / lnTotal),3) )
		
			*-- Cambiar valor anterior
			lnant = RptDiaPagoDatosAux.CodigoProv
											
			*-- Acumular Monto
			lnTotalMonto = lnTotalMonto + RptDiaPagoDatosAux.Monto
	 										
			*-- Setear nueva clave						
			IF EMPTY(lnClave)
				lnClave = RptDiaPagoDatosAux.CodigoProv
	 		ENDIF 
	 										
	 		*-- Setear nueva descripción
			IF EMPTY(lnDescrip)
				lnDescrip = "Proveedor: " + ALLTRIM(STR(RptDiaPagoDatosAux.CodigoProv)) + " - " + ;
 								ALLTRIM(RptDiaPagoDatosAux.RazonSocial) + " "
 			ENDIF

		ENDSCAN 

		lnDescrip = lnDescripFija + lnDescrip

		*-- Inserto Total 
	 	INSERT INTO RptDiaPagoDatosOut (CodigoProv, DesEmp, PromedioDias, Monto, TipoLinea);
	 	VALUES (lnClave, lnDescrip, 0, lnTotalMonto, "T")
	 															
		*-- Actualizo valores calculados
		*!* Modificado por Diego Piña 05/01/09: Redondeo a tres decimales (pedido por Pyñeiro)											
		IF lnTotalMonto <> 0
			UPDATE RptDiaPagoDatosOut ; && Detalles 
			Set Participacion = ROUND(Monto / lnTotalMonto,3), ;
			 	PromedioDias = PlazoReal * ROUND(Monto / lnTotalMonto,3) ;
			WHERE TipoLinea = "D" AND CodigoProv = lnClave 
		ENDIF

		SELECT Sum(PromedioDias) as PromedioDias;
		From RptDiaPagoDatosOut ;
		Where CodigoProv = lnClave AND TipoLinea = "D" ;
		INTO CURSOR TotalPromedioDias 

		*!* Modificado por: Diego Piña (19/12/2008) - Piñeyro pidió que el subtotal tenga el campo Prov con datos.
*!*			UPDATE RptDiaPagoDatosOut ; && Total
*!*			SET CodigoProv = 0, ; 
*!*				PromedioDias = TotalPromedioDias.PromedioDias ;								
*!*			Where TipoLinea = "T" AND CodigoProv = lnClave 
		
		UPDATE RptDiaPagoDatosOut ; && Total
		SET PromedioDias = TotalPromedioDias.PromedioDias ;								
		Where TipoLinea = "T" AND CodigoProv = lnClave 
		
		*!* Modificado por Diego Piña (07/01/09): El Total de Prom Días se calcula con el monto total y no con el de subtotales.
		*!* Total de todos los registros
			SELECT sum(PromedioDiasTot) as PromedioDias, sum(monto) as Monto ;
			From RptDiaPagoDatosOut ;
			WHERE TipoLinea = "D" ;
			Into Cursor TotalReporte
			
			INSERT INTO RptDiaPagoDatosOut (CC, DesEmp, PromedioDias, Monto, TipoLinea);
		 	VALUES (0, "Total Reporte:", TotalReporte.PromedioDias, TotalReporte.Monto, "Z")
	 	*!* Fin Diego Piña (05/01/09)

		USE IN TotalPromedioDias
		USE IN RptDiaPagoDatosAux								
								
	ENDFUNC

	*===================================================================
	FUNCTION AgrupaSectorSeccion (lnDescripFija)
	*04/06/2013 ERS 2774  Leonardo Ranieli, Baufest Declaración de Variables: lnTotal
	*===================================================================
	*-- Agrupa por Sector Sección
	*-- Deja el cursor agrupado RptDiaPagoDatosOut
		LOCAL lnant, lnTotalMonto, lnDescrip, lnClave, lnclave2
		Local lnTotal

		*-- Cursor auxiliar
		SELECT * ;
		FROM RptDiaPagoDatosIn ;
		ORDER BY Sector, Seccion;
		INTO CURSOR RptDiaPagoDatosAux READWRITE  
		
		*!* Agregado por Diego Piña (07/01/09): El total de promedio de días se basa en el monto total y no en 
		*!* los subtotales.
			SELECT sum(monto) as Monto From RptDiaPagoDatosAux INTO CURSOR Total ReadWrite
			
			lnTotal = Total.Monto
			
			USE IN Total
		*!* Fin Piña

		SELECT RptDiaPagoDatosAux

		lnant = ""
		lnTotalMonto = 0
		lnDescrip = "" 							
		lnClave = 0
		lnclave2 = 0

		SCAN 										
											
			*-- Inserto Total									
			IF NOT EMPTY(lnant) AND lnant <> VAL(ALLTRIM(RptDiaPagoDatosAux.Sector) + ALLTRIM(RptDiaPagoDatosAux.Seccion))
				 											
				lnDescrip = lnDescripFija + lnDescrip
	 											
				*-- Inserto Total 
				INSERT INTO RptDiaPagoDatosOut (Sector, DesEmp, Seccion, PromedioDias, Monto, TipoLinea);
				VALUES (lnClave, lnDescrip, lnClave2, 0, lnTotalMonto, "T")
	 															
				*-- Actualizo valores calculados	
				*!* Modificado por Diego Piña 05/01/09: Redondeo a tres decimales (pedido por Pyñeiro)										
				IF lnTotalMonto <> 0
					UPDATE RptDiaPagoDatosOut ; && Detalles 
					Set Participacion = ROUND(Monto / lnTotalMonto,3), ;
					 	PromedioDias = PlazoReal * ROUND(Monto / lnTotalMonto,3) ;
					WHERE TipoLinea = "D" AND Sector = lnClave AND Seccion = lnClave2 
				ENDIF
			
				SELECT Sum(PromedioDias) as PromedioDias;
				From RptDiaPagoDatosOut ;
				Where Sector = lnClave AND Seccion = lnClave2 AND TipoLinea = "D" ;
				INTO CURSOR TotalPromedioDias 
				
				*!* Modificado por: Diego Piña (19/12/2008) - Piñeyro pidió que el subtotal tenga el campo SS con datos.
*!*					UPDATE RptDiaPagoDatosOut ; && Total
*!*					SET Sector = '', ;
*!*						Seccion = '', ; 
*!*						PromedioDias = TotalPromedioDias.PromedioDias ;								
*!*					Where TipoLinea = "T" AND Sector = lnClave AND Seccion = lnClave2 

				UPDATE RptDiaPagoDatosOut ; && Total
				SET PromedioDias = TotalPromedioDias.PromedioDias ;								
				Where TipoLinea = "T" AND Sector = lnClave AND Seccion = lnClave2 
				
				USE IN TotalPromedioDias
						
				lnTotalMonto = 0
				lnDescrip = ""
				lnClave = 0 
				lnClave2 = 0
	 											 	
			ENDIF 
			
			*!* Modificado por Diego Piña (07/01/09): El total de promedio de días se basa en el monto total y no en 
			*!* los subtotales.
			*-- Inserto Detalle
			INSERT INTO RptDiaPagoDatosOut ;
			VALUES (;
					RptDiaPagoDatosAux.IdEmpresa, RptDiaPagoDatosAux.DesEmp, RptDiaPagoDatosAux.IdRegion, ;
					RptDiaPagoDatosAux.DesReg, RptDiaPagoDatosAux.CodigoProv, RptDiaPagoDatosAux.RazonSocial, ;
					RptDiaPagoDatosAux.Cuit, RptDiaPagoDatosAux.Sector, RptDiaPagoDatosAux.DesSector, ; 
					RptDiaPagoDatosAux.Seccion, RptDiaPagoDatosAux.DesSeccion, RptDiaPagoDatosAux.CC, ;
					RptDiaPagoDatosAux.DesCC, RptDiaPagoDatosAux.FhImpContable, RptDiaPagoDatosAux.FhVto, ;
					RptDiaPagoDatosAux.Monto, RptDiaPagoDatosAux.FhVto - RptDiaPagoDatosAux.FhImpContable, 0, 0, "D", ;
					ROUND((RptDiaPagoDatosAux.FhVto - RptDiaPagoDatosAux.FhImpContable) * (RptDiaPagoDatosAux.Monto / lnTotal),3) )
		
			*-- Cambiar valor anterior
			lnant = VAL(ALLTRIM(RptDiaPagoDatosAux.Sector) + ALLTRIM(RptDiaPagoDatosAux.Seccion))

			*-- Acumular Monto
			lnTotalMonto = lnTotalMonto + RptDiaPagoDatosAux.Monto
	 										
			*-- Setear nueva clave						
			IF EMPTY(lnClave)
				lnClave = ALLTRIM(RptDiaPagoDatosAux.Sector)
	 			lnclave2 = ALLTRIM(RptDiaPagoDatosAux.Seccion)
	 		ENDIF 
	 										
	 		*-- Setear nueva descripción
	 		IF EMPTY(lnDescrip)
	 			lnDescrip = "Sector: " + ALLTRIM(RptDiaPagoDatosAux.DesSector) + " - " + ;
	 						"Sección: " + ALLTRIM(RptDiaPagoDatosAux.DesSeccion) + " "
	 		ENDIF
	 										
		ENDSCAN 

		lnDescrip = lnDescripFija + lnDescrip

		*-- Inserto Total 
	 	INSERT INTO RptDiaPagoDatosOut (Sector, DesEmp, Seccion, PromedioDias, Monto, TipoLinea);
	 	VALUES (lnClave, lnDescrip, lnClave2, 0, lnTotalMonto, "T")
	 															
		*-- Actualizo valores calculados		
		*!* Modificado por Diego Piña 05/01/09: Redondeo a tres decimales (pedido por Pyñeiro)									
		IF lnTotalMonto <> 0
			UPDATE RptDiaPagoDatosOut ; && Detalles 
			Set Participacion = ROUND(Monto / lnTotalMonto,3), ;
			 	PromedioDias = PlazoReal * ROUND(Monto / lnTotalMonto,3) ;
			WHERE TipoLinea = "D" AND Sector = lnClave AND Seccion = lnClave2 
		ENDIF

		SELECT Sum(PromedioDias) as PromedioDias;
		From RptDiaPagoDatosOut ;
		Where Sector = lnClave AND Seccion = lnClave2 AND TipoLinea = "D" ;
		INTO CURSOR TotalPromedioDias 

		*!* Modificado por: Diego Piña (19/12/2008) - Piñeyro pidió que el subtotal tenga el campo SS con datos.
*!*			UPDATE RptDiaPagoDatosOut ; && Total
*!*			SET Sector = '', ;
*!*				Seccion = '', ; 
*!*				PromedioDias = TotalPromedioDias.PromedioDias ;								
*!*			Where TipoLinea = "T" AND Sector = lnClave AND Seccion = lnClave2 

		UPDATE RptDiaPagoDatosOut ; && Total
		SET PromedioDias = TotalPromedioDias.PromedioDias ;								
		Where TipoLinea = "T" AND Sector = lnClave AND Seccion = lnClave2 
		
		*!* Modificado por Diego Piña (07/01/09): El Total de Prom Días se calcula con el monto total y no con el de subtotales.
		*!* Total de todos los registros
			SELECT sum(PromedioDiasTot) as PromedioDias, sum(monto) as Monto ;
			From RptDiaPagoDatosOut ;
			WHERE TipoLinea = "D" ;
			Into Cursor TotalReporte
			
			INSERT INTO RptDiaPagoDatosOut (CC, DesEmp, PromedioDias, Monto, TipoLinea);
		 	VALUES (0, "Total Reporte:", TotalReporte.PromedioDias, TotalReporte.Monto, "Z")
	 	*!* Fin Diego Piña (05/01/09)

		USE IN TotalPromedioDias
		USE IN RptDiaPagoDatosAux								
								
	ENDFUNC	

	*===================================================================
	FUNCTION AgrupaCC (lnDescripFija)
	*===================================================================
	*-- Agrupa por Centro de Costos
	*-- Deja el cursor agrupado RptDiaPagoDatosOut
		LOCAL lnant, lnTotalMonto, lnDescrip, lnClave, lnTotal
		
		*-- Cursor auxiliar
		SELECT * ;
		FROM RptDiaPagoDatosIn ;
		ORDER BY CC ;
		INTO CURSOR RptDiaPagoDatosAux READWRITE  
		
		*!* Agregado por Diego Piña (07/01/09): El total de promedio de días se basa en el monto total y no en 
		*!* los subtotales.
			SELECT sum(monto) as Monto From RptDiaPagoDatosAux INTO CURSOR Total ReadWrite
			
			lnTotal = Total.Monto
			
			USE IN Total
		*!* Fin Piña

		SELECT RptDiaPagoDatosAux

		lnant = ""
		lnTotalMonto = 0
		lnDescrip = "" 							
		lnClave = 0

		SCAN  
	 										
			*-- Inserto Total									
			IF NOT EMPTY(lnant) AND lnant <> RptDiaPagoDatosAux.CC
				 											
				lnDescrip = lnDescripFija + lnDescrip
	 											
				*-- Inserto Total 
				INSERT INTO RptDiaPagoDatosOut (CC, DesEmp, PromedioDias, Monto, TipoLinea);
				VALUES (lnClave, lnDescrip, 0, lnTotalMonto, "T")
	 															
				*-- Actualizo valores calculados
				*!* Modificado por Diego Piña 05/01/09: Redondeo a tres decimales (pedido por Pyñeiro)											
				IF lnTotalMonto <> 0
					UPDATE RptDiaPagoDatosOut ; && Detalles 
					Set Participacion = ROUND(Monto / lnTotalMonto,3), ;
					 	PromedioDias = PlazoReal * ROUND(Monto / lnTotalMonto,3) ;
					WHERE TipoLinea = "D" AND CC = lnClave 
				ENDIF
			
				SELECT Sum(PromedioDias) as PromedioDias;
				From RptDiaPagoDatosOut ;
				Where CC = lnClave AND TipoLinea = "D" ;
				INTO CURSOR TotalPromedioDias 
				
				*!* Modificado por: Diego Piña (19/12/2008) - Piñeyro pidió que el subtotal tenga el campo CC con datos.
*!*					UPDATE RptDiaPagoDatosOut ; && Total
*!*					SET CC = 0, ; 
*!*						PromedioDias = TotalPromedioDias.PromedioDias ;								
*!*					Where TipoLinea = "T" AND CC = lnClave 
				
				UPDATE RptDiaPagoDatosOut ; && Total
				SET PromedioDias = TotalPromedioDias.PromedioDias ;								
				Where TipoLinea = "T" AND CC = lnClave 
				
				USE IN TotalPromedioDias
						
				lnTotalMonto = 0
				lnDescrip = ""
				lnClave = 0 
	 											 	
			ENDIF 
			
			*!* Modificado por Diego Piña (07/01/09): El total de promedio de días se basa en el monto total y no en 
			*!* los subtotales.
			*-- Inserto Detalle
			INSERT INTO RptDiaPagoDatosOut ;
			VALUES (;
					RptDiaPagoDatosAux.IdEmpresa, RptDiaPagoDatosAux.DesEmp, RptDiaPagoDatosAux.IdRegion, ;
					RptDiaPagoDatosAux.DesReg, RptDiaPagoDatosAux.CodigoProv, RptDiaPagoDatosAux.RazonSocial, ;
					RptDiaPagoDatosAux.Cuit, RptDiaPagoDatosAux.Sector, RptDiaPagoDatosAux.DesSector, ; 
					RptDiaPagoDatosAux.Seccion, RptDiaPagoDatosAux.DesSeccion, RptDiaPagoDatosAux.CC, ;
					RptDiaPagoDatosAux.DesCC, RptDiaPagoDatosAux.FhImpContable, RptDiaPagoDatosAux.FhVto, ;
					RptDiaPagoDatosAux.Monto, RptDiaPagoDatosAux.FhVto - RptDiaPagoDatosAux.FhImpContable, 0, 0, "D", ;
					ROUND((RptDiaPagoDatosAux.FhVto - RptDiaPagoDatosAux.FhImpContable) * (RptDiaPagoDatosAux.Monto / lnTotal),3) )
			
			*-- Cambiar valor anterior
			lnant = RptDiaPagoDatosAux.CC 
			
			*-- Acumular Monto
			lnTotalMonto = lnTotalMonto + RptDiaPagoDatosAux.Monto
			
			*-- Setear nueva clave						
			IF EMPTY(lnClave)
				lnClave = RptDiaPagoDatosAux.CC
	 		ENDIF 
	 		
	 		*-- Setear nueva descripción
			IF EMPTY(lnDescrip)
				lnDescrip = "CC: " + ALLTRIM(STR(RptDiaPagoDatosAux.CC)) + " - " + ;
 								ALLTRIM(RptDiaPagoDatosAux.DesCC) + " "
 			ENDIF
											
		ENDSCAN 

		lnDescrip = lnDescripFija + lnDescrip

		*-- Inserto Total 
	 	INSERT INTO RptDiaPagoDatosOut (CC, DesEmp, PromedioDias, Monto, TipoLinea);
	 	VALUES (lnClave, lnDescrip, 0, lnTotalMonto, "T")
	 															
		*-- Actualizo valores calculados		
		*!* Modificado por Diego Piña 05/01/09: Redondeo a tres decimales (pedido por Pyñeiro)									
		IF lnTotalMonto <> 0
			UPDATE RptDiaPagoDatosOut ; && Detalles 
			Set Participacion = ROUND(Monto / lnTotalMonto,3), ;
			 	PromedioDias = PlazoReal * ROUND(Monto / lnTotalMonto,3) ;
			WHERE TipoLinea = "D" AND CC = lnClave 
		ENDIF

		SELECT Sum(PromedioDias) as PromedioDias;
		From RptDiaPagoDatosOut ;
		Where CC = lnClave AND TipoLinea = "D" ;
		INTO CURSOR TotalPromedioDias 
		
		*!* Modificado por: Diego Piña (19/12/2008) - Piñeyro pidió que el subtotal tenga el campo CC con datos.
*!*			UPDATE RptDiaPagoDatosOut ; && Total
*!*			SET CC = 0, ; 
*!*				PromedioDias = TotalPromedioDias.PromedioDias ;								
*!*			Where TipoLinea = "T" AND CC = lnClave 
		
		UPDATE RptDiaPagoDatosOut ; && Total
		SET PromedioDias = TotalPromedioDias.PromedioDias ;								
		Where TipoLinea = "T" AND CC = lnClave 
		
		*!* Agregado por Diego Piña (05/01/09)
		*!* Modificado por Diego Piña (07/01/09): El Total de Prom Días se calcula con el monto total y no con el de subtotales.
		*!* Total de todos los registros
			SELECT sum(PromedioDiasTot) as PromedioDias, sum(monto) as Monto ;
			From RptDiaPagoDatosOut ;
			WHERE TipoLinea = "D" ;
			Into Cursor TotalReporte
			
			INSERT INTO RptDiaPagoDatosOut (CC, DesEmp, PromedioDias, Monto, TipoLinea);
		 	VALUES (0, "Total Reporte:", TotalReporte.PromedioDias, TotalReporte.Monto, "Z")
	 	*!* Fin Diego Piña (05/01/09)

		USE IN TotalPromedioDias
		USE IN RptDiaPagoDatosAux								
								
	ENDFUNC
		
ENDDEFINE 

**************************************************************************************
Define Class RPTDiaPago As cwrapper OlePublic
**************************************************************************************
	*===================================================================
	Function LeerCabeceraxId(lcxmlerr,lcterminal,lcreqformats,lnIdEmpresa, lnId)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.LeerCabeceraxId(lnId);
			))
	EndFunc	
	*===================================================================
	Function LeerDetallexId(lcxmlerr,lcterminal,lcreqformats,lnId)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.LeerDetallexId(lnId);
			))
	EndFunc
	*===================================================================
	Function PrepararDatosInsertar(lcxmlerr,lcterminal,lcreqformats,lnIdEmpresa, lnIdRegion, lnIdp, lcFhVto, lcXmlDet, lcXmlTag)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.PrepararDatosInsertar(lnIdEmpresa, lnIdRegion, lnIdp, lcFhVto, lcXmlDet, lcXmlTag);
			))
	ENDFUNC
	*===================================================================
	Function PrepararDatosListar(lcxmlerr,lcterminal,lcreqformats,lnIdEmpresa, lnIdRegion, ldFhDesde, ldFhHasta, lcTipoFecha, ;
							lcTipoProv, lcxmlProv, lcTagProv, lcTipoSS, lcxmlSS, lcTagSS, lcTipoCC, lcXmlCC, lcTagCC, lcTipoAgrup)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.PrepararDatosListar(lnIdEmpresa, lnIdRegion, ldFhDesde, ldFhHasta, lcTipoFecha, ;
							lcTipoProv, lcxmlProv, lcTagProv, lcTipoSS, lcxmlSS, lcTagSS, lcTipoCC, lcXmlCC, lcTagCC, lcTipoAgrup);
			))
	EndFunc
	*===================================================================

Enddefine

