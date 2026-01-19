**************************************************************************************
* BizSAPCtaCteProv.prg 
* Clase para la recepción de información desde SAP a la Cuenta Corriente de Proveedores 
**************************************************************************************
#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"
**************************************************************************************
* Define class BizSAPCtaCteProv as CBizEntPpal 
Define class BizSAPCtaCteProv as BizSAPCtaCte 
**************************************************************************************

	NomEntidad = "SAPCtaCteProv" 
	DataServer = "FAC"
	PrefijoSp  = "SAPCtaCteProv_" 
	
	lnLongPrefijo = 5
	* Array de nombres de las subentidades 
	* Protected nomsubent[1] 
	* nomsubent[1] = "SAPCtaCteProv..." 


	*===================================================================
	Function i_Insertar(lcXml, Interfaz, Tracking_ID) 
	*===================================================================
		* Inserta el Xml de SAP en la tabla de Repositorio de Proveedores
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		LOCAL lcResult
		lcResult = This.ProcEjecutar( "InsertarxXMLProvRep", lcXml)
		Return Iif(This.IsOk, " " , Null)
		
	EndFunc
		
	*===================================================================
	Function i_ProcesarProv(lcParam) 
	*===================================================================
		* Procesa los comprobantes del Repositorio de proveedores
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

* 		Local lcXmlInsertar, lcXmlCtaCte, lcXmlInsertar, lcXmlModificar 
		Local lcXmlNotaInsertar, lcXmlComprobaTerModificar 
		Local lcXmlCtaCteInsertar, lcXmlCtaCteModificar 
		Local lcXmlNotaModificar, lcXmlFacturasModificar 
		Local lcXmlMoviStock, lcXmlStruct
		
		Local lcXmlAux 
		Local loResAux as ADODB.RecordSet 
		
		Local lcXmlFacturasTercerosInsertar 
		
		Local lcXmlFacturasInsertar 
		Local lcXmlError, loRsError
		Local lcXmlErrorTec, lcTagErrorTec 
		Local lcXmlErrorLogProc
		
	 	Local LCOLDMARK, LCOLDSETDATE, LCXML

*!*			* Local loRsSAPCtaCteCli As ADODB.RecordSet 
*!*			Local lnCC 
*!*			Local lcOrigen 

		* Local ldFechaSvr 

		* ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}')) 

		*-- limpio el Cursor (SAPCtaCteProv) 
*!*			If Used("SAPCtaCteProv") 
*!*				Use in SAPCtaCteProv
*!*			EndIf 

*!*			*-- levanto el Xml de BTS a Cursor (SAPCtaCteProv) 
*!*			If This.IsOk 
*!*				This.LeerNodo_Insertar(lcXml) 
*!*			EndIf
		
		*-- armo el Xml con el Cursor (SAPCtaCteProv) 
*!*			If This.IsOk 
*!*				If Used("SAPCtaCteProv") 
*!*					loResAux = This.Global.GetResource() 
*!*					loResAux.SetReqFormats( "DS.ADO" ) 
*!*					loResAux.DefaultTableType = 'R' 
*!*					loResAux.AddCursor( "SAPCtaCteProv" ) 
*!*					lcXmlAux = loResAux.Save("SAPCtaCteProv") 
*!*					loResAux.Reset() 
*!*					loResAux = Null 
*!*					
*!*					Use in SAPCtaCteProv 
*!*				Else 
*!*					This.Err.setnew( 2, "No se pudo crear la tabla SAPCtaCteProv" ) 
*!*				EndIf 
*!*			EndIf 

************************************************************************
* AGREGADO POR EL DESARROLLO DEL REPOSITORIO - 2006/09/14
************************************************************************
		IF THIS.ISOK
			This.Res.ReqFormats = "TS.ATT"
			This.proclistarex("ListarxProvRep")
			This.Res.ReqFormats = "DS.ADO"
		ENDIF
		 
		IF This.IsOk
			lcXmlStruct = "CC I, Codigo I, SubCodigo I, FhGeneracion c(10), FhImpContable c(10), FhVto c(10), " ;
					+ "FhAnulacion c(10), IdTipoCompDet I, NroComp c(13), NroSecuenciaSGC c(14), MontoSIMP N(17,2), " ;
					+ "Impuestos N(17,2), Origen c(1), Estado c(1), NumeroSap c(18), Procesando c(1), Usuario c(50), " ;
					+ "Terminal c(15), Ts c(24)"
			With This.Global.GetResource()
				.ReqFormats = "DS.ADO"
				.DefaultTableType = 'C'
				.settabledef( 0, , ,"SAPCtaCteProv", lcXmlStruct)
				.Load(This.Res.save())
*				lcXmlAux = .save()
			ENDWITH
		ENDIF	

		IF This.IsOk
			This.res.reset
		ENDIF
		
		IF This.IsOk
			With This.Global.GetResource()
				.ReqFormats = "DS.ADO"
				.DefaultTableType = 'R'
				.AddCursor("SAPCtaCteProv")
				lcXmlAux = .save()
			ENDWITH
		ENDIF	
************************************************************************
* FIN AGREGADO POR EL DESARROLLO DEL REPOSITORIO - 2006/09/14
************************************************************************

		*-- prepara datos y subentidades
		If This.IsOk 
			* If This.XmlToRes( lcXml) 
			If This.XmlToRes( lcXmlAux) 
				This.PrepararSubEnt()
			EndIf 
		EndIf 

		*-- valida
		If This.IsOk 
			This.Validar( beTipoValInse)
		EndIf 

		*-- Valido que exista la Tabla en el Xml 
		If This.IsOk
			* If Not This.Res.IsTable("SAPCtaCteCli") 
			If Not This.Res.IsTable("SAPCtaCteProv") 
				* This.Err.setnew( , "No existe la tabla SAPCtaCteCli en el Xml enviado por SAP" ) 
				This.Err.setnew( 2, "No existe la tabla SAPCtaCteProv" ) 
			EndIf 
		EndIf 

*!*			If This.IsOk 
*!*				With This.Res.GetRs("SAPCtaCteCli") 
*!*					If .RecordCount > 0 
*!*						.MoveFirst 
*!*						DO While Not .Eof
*!*							* loRsCtaCteCliCancel.AddNew
*!*							* loRsCtaCteCliCancel.Fields("MontoCancel").Value 		= .Fields("ImpRecibido").Value 
*!*							lnCC 		= .Fields("CC").Value 
*!*							lcOrigen 	= .Fields("Origen").Value 
*!*							.MoveNext
*!*						EndDo
*!*					Endif
*!*				EndWith
*!*			EndIf 

*!*			*-- Para recuperar el IdInterno ...
*!*			If This.IsOk And !Empty(This.CampoIdInterno)
*!*				This.ObtieneyReemplazaIdInterno()
*!*			EndIf

		*-- prepara para guardar (insercion en temp.)
		If This.IsOk 
			This.PrepGuardar( beTipoValInse)
		EndIf 

		If This.IsOk 
			This.GenerarCursorTipoCompDet() 
		EndIf 
		
	
		*-- 26/10/2006 Configuracion del formato de fecha para que tome DD/MM/AAAA
		*   en lugar del formato convencional con '/' Gabriel González
		
		lcOldMark    = Set('MARK')
		lcOldSetDate = SET('DATE')
		Set Mark TO '/'
	    Set Date to french  && Formato dd/mm/aa


		*!* Modificado 21/09/2006 Log de errores de proceso					
		If This.IsOk
			This.CrearErrorLogProceso()
		EndIf

		*-- Preparar Insertar Notas 
		If This.IsOK
* 			 lcXmlInsertar = This.SAPPrepararFacturasTercerosInsertar() 
 			 lcXmlNotaInsertar = This.SAPPrepararNotaCreditoDebitoInsertar() 
		EndIf 

		*-- Preparar Insertar Facturas a Terceros 
		If This.IsOK
			lcXmlFacturasTercerosInsertar = This.SAPPrepararFacturasTercerosInsertar_Prov() 
		EndIf 

		*-- Preparar Insertar de Facturas 
		IF This.IsOk
			lcXmlFacturasInsertar = This.SAPPrepararFacturasInsertar()
		EndIF

		*-- Preparar Modificar Facturas/Notas de Servicios 
		If This.IsOK
			 * Prov lcXmlModificar = This.SAPPrepararFacturasTercerosModificar() 
 			 lcXmlComprobaTerModificar = This.SAPPrepararFacturasTercerosModificar("SAPCtaCteProv", "P") 
		EndIf 

		*-- Preparar Insertar CtaCteProv 
		If This.IsOK
			lcXmlCtaCteInsertar = This.SAPPrepararCtaCteProvInsertar() 
		EndIf 

		*-- Preparar Modificar CtaCteProv 
		If This.IsOK
			lcXmlCtaCteModificar = This.SAPPrepararCtaCteProvModificar() 
		EndIf 

		*-- Preparar Modificar Notas 
		If This.IsOK
			lcXmlNotaModificar = This.SAPPrepararNotaCreditoDebitoModificar() 
		EndIf 

		*-- Preparar Modificar Facturas 
		If This.IsOK
			lcXmlFacturasModificar = This.SAPPrepararFacturasModificar() 
		EndIf 
		
	 	*- Acá va el Preparar MoviStock 
		If This.IsOK
			lcXmlMoviStock = This.SAPPrepararMoviStock(lcXmlComprobaTerModificar) 
		EndIf 

		*-- si corresponde genera mensaje para BizTalk del evento actual
		If This.IsOk and This.AutoGenerarMsgBts
			This.GenerarMsgBtsFromTables( lcXml, "Upsert", "I")
		EndIf 

		*-- Solo si esta grabando en tablas temporales ...
		If This.IsOk And This.UsaManliba
			*-- Prepara para grabar en tablas temporales ...
			This.PrepGuardarMAN(beTipoValInse)
			*-- Llamo al insertar de detalles en Manliba ...
			If This.IsOk
				This.InsertarTmp()
			EndIf
		EndIf

		*-- Levanta el Res modificado y vuelve a realizar el SAVE ...
		*-- se hace depues de la inserrccion en manliba para poder utilizar 
		*-- PrepGuardarMAN para hacer otras modificaciones !!!
		If This.IsOk And !Empty(This.CampoIdInterno)
			This.Res.Reqformats     = 'DS.ADO'
			This.Res.ReqFormatsUpda = 'UP.ADO'
			lcXml = This.Res.Save(This.NomEntidad,'*')
		EndIf

		*-- invoca al componente transaccional y retorna
		If This.IsOk
			* lcResult = This.InvocarT("t_Insertar", lcXml) 
			* lcResult = This.InvocarT("t_Insertar", lcXmlCtaCte, lcXmlInsertar, lcXmlModificar, lcXmlMoviStock) 
* 			lcResult = This.InvocarT("t_Insertar", lcXmlCtaCte, lcXmlInsertar, lcXmlModificar) 
			*lcXmlError = This.InvocarT("t_Insertar", lcXmlNotaInsertar, lcXmlComprobaTerModificar, lcXmlCtaCteInsertar, lcXmlCtaCteModificar, lcXmlNotaModificar, lcXmlFacturasModificar, lcXmlFacturasTercerosInsertar, lcXmlFacturasInsertar, lcXmlMoviStock) 

			*!* Se realiza la transacción de a un comprobante
			If This.IsOk
				lcXmlErrorLogProc = This.CicloTransaccion (lcXmlNotaInsertar, lcXmlComprobaTerModificar, ;
											lcXmlCtaCteInsertar, lcXmlCtaCteModificar, lcXmlNotaModificar, ;
											lcXmlFacturasModificar, lcXmlFacturasTercerosInsertar, ;
											lcXmlFacturasInsertar, lcXmlMoviStock)
			EndIf
		EndIf

		*-- Elimina las tablas de Manliba .... para no dejar basura aunqie triga error
		If This.UsaManliba
			This.EliminarTmp()
		EndIf
		
		*!* Modificado 22/09/2006 Log de errores de proceso	
		*!* Se Invoca siempre sin controlar error
		If Not Empty(lcXmlErrorLogProc)
			This.InsertarLogError(lcXmlErrorLogProc, "ErrorLogProc")
		EndIf

		*!* Eliminar del repositorio todos los comprobantes que tuvieron error de datos	
		IF This.IsOk
			SELECT NumeroSAP from ErrorLogProc ;
			WHERE TipoError = 'D' INTO CURSOR ErrTecnicos
			
			With This.Global.GetResource()
				.ReqFormats = "DS.ADO"
				.DefaultTableType = 'R'
				.AddCursor("ErrTecnicos")
				lcXmlErrorTec = .save()
				lcTagErrorTec = "ErrTecnicos"
			ENDWITH
		ENDIF			
		
		*- Elimina registros del repositorio
		IF This.IsOk AND Not EMPTY(lcXmlErrorTec)
			This.SAPEliminaModificaRepositorio(lcXmlErrorTec, lcTagErrorTec, "EliminarxProvRep", "P")
			IF NOT This.IsOk
				This.Err.SetFrom(This.Res.Err, This.Res.Err.Value)
			ENDIF
		EndIf
			
		**************************
		*- UPDATE PROCESANDO
		**************************
		*!* Modificado 22/09/2006 Log de errores de proceso	
		*!* Se Invoca siempre sin controlar error
		If NOT EMPTY(lcXmlAux)
			This.SAPEliminaModificaRepositorio(lcXmlAux, 'SAPCtaCteProv', "ModificarxProvRep", "P")
			IF NOT This.IsOk
				This.Err.SetFrom(This.Res.Err, This.Res.Err.Value)
			ENDIF
		ENDIF
		**************************
		*- FIN UPDATE PROCESANDO
		**************************

		If Used("TipoCompDet")
			Use In TipoCompDet
		EndIf
		
		If Used ("ErrorLogProc")
			Use in ErrorLogProc
		EndIf		
		
		If Used ("ErrTecnicos")
			USE in ErrTecnicos
		EndIf
		
* 		lcXmlCtaCte  = null 
* 		lcXmlInsertar = null 
* 		lcXmlModificar = null 
		lcXmlNotaInsertar 			= null 
		lcXmlComprobaTerModificar 	= null 
		lcXmlCtaCteInsertar 		= null 
		lcXmlCtaCteModificar 		= null 
		lcXmlNotaModificar 			= null 
		lcXmlFacturasModificar 		= null 
		lcXmlMoviStock 				= null 

		lcXmlAux 					= null 
		
		lcXmlFacturasTercerosInsertar  = null 
		
		lcXmlFacturasInsertar 		= null 
		lcXmlError 					= null
		loRsError					= null

		lcXmlErrorLogProc 			= null
		
		Set Mark TO &lcOldMark.
		Set DATE TO &lcOldSetDate.

		Return Iif(This.IsOk, '', Null) 
	EndFunc

	*===================================================================
	Function CicloTransaccion (lcXmlNotaInsertar, lcXmlComprobaTerModificar, lcXmlCtaCteInsertar, lcXmlCtaCteModificar, lcXmlNotaModificar, lcXmlFacturasModificar, lcXmlFacturasTercerosInsertar, lcXmlFacturasInsertar, lcXmlMoviStock) 
	*===================================================================
		Local loRsTodos as adodb.Recordset, loRsNotaInsertar as ADODB.Recordset, loRsComprobaTerModificar as ADODB.Recordset 
		Local loRsCtaCteInsertar as ADODB.Recordset, loRsCtaCteModificar as ADODB.Recordset 
		Local loRsNotaModificar as adodb.Recordset, loRsFacturasModificar as ADODB.Recordset, loRsFacturasTercerosInsertar as ADODB.Recordset 
		Local loRsFacturasInsertar as ADODB.Recordset, loRsMoviStock as ADODB.Recordset 

		Local lcFilter, lcXmlError, loRsError
		Local lcXmlNotaInsertar_Aux, lcXmlComprobaTerModificar_Aux, lcXmlCtaCteInsertar_Aux, lcXmlCtaCteModificar_Aux 
		Local lcXmlNotaModificar_Aux, lcXmlFacturasModificar_Aux, lcXmlFacturasTercerosInsertar_Aux
		Local lcXmlFacturasInsertar_Aux, lcXmlMoviStock_Aux, lcXmlMoviStock_ADO
		Local loResTodos, lcXmlTodos
		Local LCESTRUCTURA
		
		Local lcXmlRet
		*!* Se envia a transaccion por comprobante

		*!* Para MoviStock			
		If This.IsOk
			WITH This.Global.GetResource()
				lcEstructura = "idbi I, fecha D, id I, scanning c(20), uxb I, idstockd I, idstockh I,idb I, " + ;
								"idtipocompdet I, idmov I, idbasoc I, cantidad N(15,3), " + ;
								"unidades N(15,3),  costorep Y, idmotivocomp I, " + ;
								"prefijo I, nrocomprobante I, motivo c(1), ts c(24)"
				.DefaultTableType = 'C'
				.SetTableDef ("MoviStock", , ,"MoviStock", lcEstructura)
				.ReqFormats = 'DS.ADO'
				.load(lcXmlMoviStock)	
				lcXmlMoviStock_ADO = .Save()
			Endwith
		EndIf
		
		With This.Global.GetResource()
			.Reqformats = "DS.ADO"
			.Defaulttabletype = "R"
			.Load (lcXmlNotaInsertar)
			.Load (lcXmlComprobaTerModificar)
			.Load (lcXmlCtaCteInsertar)
			.Load (lcXmlCtaCteModificar)
			.Load (lcXmlNotaModificar)
			.Load (lcXmlFacturasModificar)		
			.Load (lcXmlFacturasTercerosInsertar)
			.Load (lcXmlFacturasInsertar)	
			.Load(lcXmlMoviStock_ADO)
			
			If This.IsOk
				loRsNotaInsertar = .GetRs("NotaInsertar") 
				loRsComprobaTerModificar = .GetRs("FacComprobaTerModificar") 
				loRsCtaCteInsertar = .GetRs("CtaCte")
				loRsCtaCteModificar = .GetRs("CtaCteModificar")
				loRsNotaModificar = .GetRs("NotaModificar")
				loRsFacturasModificar = .GetRs("FacProvModificar")
				loRsFacturasTercerosInsertar = .GetRs("FacComprobaTerInsertar")
				loRsFacturasInsertar = .GetRs("FacProvInsertar")
				loRsMoviStock = .GetRs("MoviStock")
			EndIf
		EndWith 
		
		If This.IsOk

			Create Cursor Todos (numerosap C(18), idb I, idtipocompdet I, idmov I)

			With This.Global.GetResource()
				.SetReqFormats("DS.ADO")
				.AddCursor ("Todos", "Todos")
				lcXmlTodos = .Save()
			EndWith 

			loResTodos = This.Global.GetResource()
			loResTodos.SetReqFormats("DS.ADO")
			loResTodos.Defaulttabletype = "R"
			loResTodos.Load(lcXmlTodos)
			
			loRsTodos = loResTodos.GetRs("Todos")

			If This.IsOK and loResTodos.IsTable("Todos")
				
				If loRsCtaCteInsertar.RecordCount > 0
					loRsCtaCteInsertar.MoveFirst 					
					DO While This.IsOk and Not loRsCtaCteInsertar.EOF 
						loRsTodos.addnew
						loRsTodos.Fields("numerosap").Value = loRsCtaCteInsertar.Fields("numerosap").Value 
						loRsTodos.Fields("idtipocompdet").Value = loRsCtaCteInsertar.Fields("idtipocompext").Value
						loRsTodos.Fields("idb").Value = loRsCtaCteInsertar.Fields("idbcompint").Value
						loRsTodos.Fields("idmov").Value = loRsCtaCteInsertar.Fields("idmovint").Value 								
						loRsCtaCteInsertar.MoveNext 
					EndDo
				EndIf
				
				If This.IsOk 
					If loRsCtaCteModificar.RecordCount > 0
						loRsCtaCteModificar.MoveFirst 					
						DO While This.IsOk and Not loRsCtaCteModificar.EOF 
							loRsTodos.addnew
							loRsTodos.Fields("numerosap").Value = loRsCtaCteModificar.Fields("numerosap").Value 
							*!* Los comprobantes que modifican la ctacte no mueven stock
							loRsTodos.Fields("idtipocompdet").Value = 0
							loRsTodos.Fields("idb").Value = loRsCtaCteModificar.Fields("idbcompint").Value
							loRsTodos.Fields("idmov").Value = loRsCtaCteModificar.Fields("idmovint").Value 								
							loRsCtaCteModificar.MoveNext 
						EndDo
					EndIf
				EndIf									
			EndIf
				
			USE in Todos
		EndIf
		
		If This.IsOk
			*!* Modificado 18/09/2006 Log de errores de proceso					
			loRsError = This.Global.GetResource()
			loRsError.defaulttabletype = "C"
			loRsError.AddCursor("ErrorLogProc")
		EndIf
	
		lcXmlNotaInsertar_Aux = ''
		lcXmlComprobaTerModificar_Aux = ''
		lcXmlCtaCteInsertar_Aux = ''
		lcXmlCtaCteModificar_Aux = ''
		lcXmlNotaModificar_Aux = ''
		lcXmlFacturasModificar_Aux = ''
		lcXmlFacturasTercerosInsertar_Aux = ''
		lcXmlFacturasInsertar_Aux = ''
		lcXmlMoviStock_Aux = ''
	
		If This.IsOk and loRsTodos.RecordCount > 0
			loRsTodos.MoveFirst
			DO While Not loRsTodos.EOF
				
				lcNumeroSAP = loRsTodos.Fields("NumeroSAP").Value
								
				lcFilter = "NumeroSAP = '"  + loRsTodos.Fields("NumeroSAP").Value + "'"
			
				loRsNotaInsertar.Filter = lcFilter
				loRsComprobaTerModificar.Filter = lcFilter
				loRsCtaCteInsertar.Filter = lcFilter
				loRsCtaCteModificar.Filter = lcFilter
				loRsNotaModificar.Filter = lcFilter
				loRsFacturasModificar.Filter = lcFilter
				loRsFacturasTercerosInsertar.Filter = lcFilter
				loRsFacturasInsertar.Filter = lcFilter
				
				lcFilter = "IdTipoCompDet = " +  Alltrim(Str(loRsTodos.Fields("idtipocompdet").Value)) + ;
							" and Idbi = " + Alltrim(Str(loRsTodos.Fields("idb").Value)) + ;
							" and IdMov = " + Alltrim(Str(loRsTodos.Fields("idMov").Value)) 
				
				loRsMoviStock.Filter = lcFilter
			
				If This.IsOk
				
					If loRsCtaCteInsertar.RecordCount > 0 and ;
						(loRsNotaInsertar.RecordCount > 0 or loRsComprobaTerModificar.RecordCount > 0 or ;
						loRsNotaModificar.RecordCount > 0 or loRsFacturasModificar.RecordCount > 0 or ;
						loRsFacturasTercerosInsertar.RecordCount > 0 or loRsFacturasInsertar.RecordCount > 0)
						
						*!* CtaCteInsertar
						With This.Global.GetResource()
							.Reqformats = "DS.ADO"
							.Defaulttabletype = "R"
							.Addrs(loRsCtaCteInsertar, "CtaCte")
							lcXmlCtaCteInsertar_Aux = .Save("CtaCte")
						EndWith
					EndIf
					
					If loRsCtaCteModificar.RecordCount > 0 and ;
						(loRsNotaInsertar.RecordCount > 0 or loRsComprobaTerModificar.RecordCount > 0 or ;
						loRsNotaModificar.RecordCount > 0 or loRsFacturasModificar.RecordCount > 0 or ;
						loRsFacturasTercerosInsertar.RecordCount > 0 or loRsFacturasInsertar.RecordCount > 0)
						
						*!* CtaCteModificar
						With This.Global.GetResource()
							.Reqformats = "DS.ADO"
							.Addrs(loRsCtaCteModificar, "CtaCteModificar")
							lcXmlCtaCteModificar_Aux = .Save("CtaCteModificar")
						EndWith
					EndIf
						
					If loRsNotaInsertar.RecordCount > 0 and (loRsCtaCteInsertar.RecordCount > 0 or ;
																	loRsCtaCteModificar.RecordCount > 0)
						*!* NotaInsertar
						With This.Global.GetResource()
							.Reqformats = "DS.ADO"
							.Defaulttabletype = "R"
							.Addrs(loRsNotaInsertar, "NotaInsertar")
							lcXmlNotaInsertar_Aux = .Save("NotaInsertar")
						EndWith
					EndIf

					If loRsComprobaTerModificar.RecordCount > 0 and (loRsCtaCteInsertar.RecordCount > 0 or ;
																	loRsCtaCteModificar.RecordCount > 0)
						*!* ComprobaTerModificar
						With This.Global.GetResource()
							.Reqformats = "DS.ADO"
							.Defaulttabletype = "R"
							.Addrs(loRsComprobaTerModificar, "FacComprobaTerModificar")
							lcXmlComprobaTerModificar_Aux = .Save("FacComprobaTerModificar")
						EndWith
					EndIf
					
					If loRsNotaModificar.RecordCount > 0 and (loRsCtaCteInsertar.RecordCount > 0 or ;
																	loRsCtaCteModificar.RecordCount > 0)
						*!* NotaModificar
						With This.Global.GetResource()
							.Reqformats = "DS.ADO"
							.Addrs(loRsNotaModificar, "NotaModificar")
							lcXmlNotaModificar_Aux = .Save("NotaModificar")
						EndWith
					EndIf
						
					If loRsFacturasModificar.RecordCount > 0 and (loRsCtaCteInsertar.RecordCount > 0 or ;
																	loRsCtaCteModificar.RecordCount > 0)										
						*!* FacturasModificar
						With This.Global.GetResource()
							.Reqformats = "DS.ADO"
							.Addrs(loRsFacturasModificar, "FacProvModificar")
							lcXmlFacturasModificar_Aux = .Save("FacProvModificar")
						EndWith
					EndIf
					
					If loRsFacturasTercerosInsertar.RecordCount > 0 and (loRsCtaCteInsertar.RecordCount > 0 or ;
																	loRsCtaCteModificar.RecordCount > 0)
						*!* FacturasTercerosInsertar
						With This.Global.GetResource()
							.Reqformats = "DS.ADO"
							.Addrs(loRsFacturasTercerosInsertar, "FacComprobaTerInsertar")
							lcXmlFacturasTercerosInsertar_Aux = .Save("FacComprobaTerInsertar")
						EndWith
						
					EndIf
					
					If loRsFacturasInsertar.RecordCount > 0 and (loRsCtaCteInsertar.RecordCount > 0 or ;
																	loRsCtaCteModificar.RecordCount > 0)
						*!* FacturasInsertar
						With This.Global.GetResource()
							.Reqformats = "DS.ADO"
							.Addrs(loRsFacturasInsertar, "FacProvInsertar")
							lcXmlFacturasInsertar_Aux = .Save("FacProvInsertar")
						EndWith
					EndIf

					
					If loRsMoviStock.RecordCount > 0 and ;
						(loRsComprobaTerModificar.RecordCount > 0) and ;
						(loRsCtaCteInsertar.RecordCount > 0 or loRsCtaCteModificar.RecordCount > 0)
						*!* MoviStock
						With This.Global.GetResource()
							.Reqformats = "TS.ATT"
							.Addrs(loRsMoviStock, "MoviStock")
							lcXmlMoviStock_Aux = .Save("MoviStock")
						EndWith
					EndIf
					
				EndIf
				
				lcXmlError = ''
				
				*-- invoca al componente transaccional y retorna
				If This.IsOk
					lcXmlError = This.InvocarT("t_Insertar", lcXmlNotaInsertar_Aux, lcXmlComprobaTerModificar_Aux, ; 
												lcXmlCtaCteInsertar_Aux, lcXmlCtaCteModificar_Aux, ; 
												lcXmlNotaModificar_Aux, lcXmlFacturasModificar_Aux, ;
												lcXmlFacturasTercerosInsertar_Aux, lcXmlFacturasInsertar_Aux, ;
												lcXmlMoviStock_Aux, lcNumeroSAP)
				EndIf


				*!* Se envia el Xml con uno o mas errores mediante el This.err.Msg, porque el InvocarT con error retorna Null
				*If Not Empty(lcXmlError) and Not IsNull(lcXmlError)
				If Not This.IsOk and Not Empty (This.err.Msg)
					loRsError.Load(This.err.Msg, .T.)
				EndIf
								
				loRsTodos.MoveNext
					
				lcFilter = ""

				loRsNotaInsertar.Filter = lcFilter
				loRsComprobaTerModificar.Filter = lcFilter
				loRsCtaCteInsertar.Filter = lcFilter
				loRsCtaCteModificar.Filter = lcFilter
				loRsNotaModificar.Filter = lcFilter
				loRsFacturasModificar.Filter = lcFilter
				loRsFacturasTercerosInsertar.Filter = lcFilter
				loRsFacturasInsertar.Filter = lcFilter				
				loRsMoviStock.Filter = lcFilter
				
				lcXmlNotaInsertar_Aux = ''
				lcXmlComprobaTerModificar_Aux = ''
				lcXmlCtaCteInsertar_Aux = ''
				lcXmlCtaCteModificar_Aux = ''
				lcXmlNotaModificar_Aux = ''
				lcXmlFacturasModificar_Aux = ''
				lcXmlFacturasTercerosInsertar_Aux = ''
				lcXmlFacturasInsertar_Aux = ''
				lcXmlMoviStock_Aux = ''
				
				*!* Se resetea el error para que siga con el próximo
				This.err.Reset
			EndDo
		EndIF		
		
		lcXmlRet = ''
		
		If loRsError.IsTable("ErrorLogProc")
			loRsError.ReqFormats = "TS.ATT"
			lcXmlRet = loRsError.Save("ErrorLogProc")
		EndIf
						
		loRsTodos = null
		loRsNotaInsertar = null 
		loRsComprobaTerModificar = null 
		loRsCtaCteInsertar = null
		loRsCtaCteModificar = null
		loRsNotaModificar = null 
		loRsFacturasModificar = null
		loRsFacturasTercerosInsertar = null
		loRsFacturasInsertar = null
		loRsMoviStock = null
		lcFilter = null
		lcXmlError = null
		loRsError = null
		lcXmlNotaInsertar_Aux = null
		lcXmlComprobaTerModificar_Aux = null
		lcXmlCtaCteInsertar_Aux = null
		lcXmlCtaCteModificar_Aux = null
		lcXmlNotaModificar_Aux = null
		lcXmlFacturasModificar_Aux = null
		lcXmlFacturasTercerosInsertar_Aux = null
		lcXmlFacturasInsertar_Aux = null
		lcXmlMoviStock_Aux = null
		lcXmlMoviStock_ADO = null
		loResTodos = null
		lcXmlTodos = null
		
		Return Iif(This.IsOk, lcXmlRet, null)
			
	EndFunc	
	*===================================================================

	*===================================================================
	Function LeerNodo_Insertar(lcXml) 
	*===================================================================
		* Busca el nodo indicado dentro del Xml, y lo convierte en cursor mediante la función XmlToCursor 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	
		*-- parsea el XML a un DOM (no genera tablas ni RS)
		If not This.Res.LoadAny( lcXml) 
			This.Err.SetFrom( This.Res.Err, This.Res.Err.Value)
		EndIf 

		*-- genera cursor/es por cada tabla contenida en el XML
		If This.IsOk
			If not This.Res.NodeToCursor("//cabecera", "SAPCtaCteProv",; 
				"Schemas\SAPCtaCteProv_Insertar.xsd") 
					This.Err.SetFrom( This.Res.Err, This.Res.Err.Value)
			EndIf 
		EndIf 

 		Return Iif(This.IsOk, '', null ) 
	EndFunc 

	*===================================================================
	Function SAPPrepararNotaCreditoDebitoInsertar() 
	*===================================================================
		* Preprara el Xml de la Cabecera de Notas (Insertar) 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		* Local lcXmlCtaCte 	
		* Local lcXmlFacTerceros 
		Local lcXmlNotas 
		Local loRsCab 		as ADODB.RecordSet 
		* Local loRsCtaCte 	as ADODB.RecordSet 
		* Local loRsFacTerceros as ADODB.RecordSet 
		Local loRsNotas as ADODB.RecordSet 
		* Local loCtaCte		as Object 
		* Local loFacTerceros	as Object 
		Local loNotas as Object 
*!*			Local lnIdNro, lcDC, lnSigno 
		* Local lnIdFact 
		Local lnIdNota 
		Local lnIdTipoComp 
*!*			Local i 
		* Local lnCCAnt, lnCodigoAnt, lnSubCodigoAnt 
		Local lnCCAnt, lnCodigoAnt 
		* Local lnIdb, lnIdEmpresa, lnIdRegion, lnIdCliente, lnIdSucursal 
		Local lnIdb, lnIdEmpresa, lnIdRegion, lnIdP 
*!*			
*!*			i = 0 
		lnCCAnt = -1
		lnCodigoAnt = -1 
		* lnSubCodigoAnt = 0 

		If This.IsOk 
			* loRsCab 		= This.Res.GetRs("SAPCtaCteCli") 
			loRsCab 		= This.Res.GetRs("SAPCtaCteProv") 
			* loRSCab.Filter 	= 'Origen =' + "'S'" 
			loRSCab.Filter 	= 'Origen =' + "'P'" + ' OR Origen = ' + "'N'"
		EndIf 

		If This.IsOk
			* loCtaCte = This.CrearNuevaEnt('CtaCteCliente') 
			* loFacTerceros = This.CrearNuevaEnt('FacComprobaTer') 
			loNotas = This.CrearNuevaEnt('Nota') 
			If This.IsOk
				* lcXmlCtaCte = loCtaCte.CrearCursores() 
				* lcXmlFacTerceros = loFacTerceros.CrearCursorSAPInsertar() 
				lcXmlNotas = loNotas.CrearCursorSAPInsertar() 
				* If Not loCtaCte.IsOk 
				* If Not loFacTerceros.IsOk 
				If Not loNotas.IsOk 
					* This.Err.SetFrom( loCtaCte.Err ) 
					* This.Err.SetFrom( loFacTerceros.Err ) 
					This.Err.SetFrom( loNotas.Err ) 
				EndIf
			EndIf
		EndIf 

		If This.IsOk
			* This.XmltoRes(lcxmlCtaCte) 
			* This.XmltoRes(lcXmlFacTerceros) 
			This.XmltoRes(lcXmlNotas) 

			* If This.Res.IsTable("CtaCteCliente") 
			* If This.Res.IsTable("FacComprobaTerInsertar") 
			If This.Res.IsTable("NotaInsertar") 
			
				* loRsCtaCte = This.Res.GetRs("CtaCteCliente") 
				* loRsFacTerceros = This.Res.GetRs("FacComprobaTerInsertar") 
				loRsNotas = This.Res.GetRs("NotaInsertar") 
			EndIf 
		EndIf

*!*			If This.IsOk
*!*				lnIdNro = loCtaCte.ObtenerNroCtaCteCli(loRsCab.RecordCount) - loRsCab.RecordCount 
*!*			
*!*				If Not loCtaCte.IsOk
*!*					This.Err.SetFrom( loCtaCte.Err, loCtaCte.Err.Value)
*!*				EndIf
*!*			EndIf

		*!* Modificado 20/09/2006 Log de errores de proceso		
		This.ErrorDatosActual = .F.
		This.ErrorDatosAnterior = .F.

		If This.IsOk and loRsCab.RecordCount > 0 
			loRsCab.MoveFirst 
*!*				i = 1 
			DO While Not loRsCab.EOF And This.IsOk
			
				If This.IsOk 
					*!* Modificado 20/09/2006 Log de errores de proceso		
					lnIdTipoComp = This.ObtenerIdTipoComp(loRsCab.Fields("IdTipoCompDet").Value, ;
									loRsCab.Fields("NumeroSAP").Value, "P") 
				Endif 
			
				* If InList(lnIdTipoComp, 7, 8, 38, 39) And Empty(loRsCab.Fields("NroSecuenciaSGC").Value) 
				If InList(lnIdTipoComp, TIPOCOMPNOTAS_CREMP, TIPOCOMPNOTAS_DBEMP, TIPOCOMPNOTAS_CRPROV, TIPOCOMPNOTAS_DBPROV) And Empty(loRsCab.Fields("NroSecuenciaSGC").Value) 
*!*						lcDC 	= This.ObtenerDebitoCredito(lnIdTipoComp) 
*!*						lnSigno = IIf(lcDC == "D", 1, -1) 

					* Obtengo el Idb a partir del CC 
					*!* Modificado 20/09/2006 Log de errores de proceso		
					If This.IsOk and (loRsCab.Fields("CC").Value <> lnCCAnt or This.ErrorDatosAnterior) 
						*!* Modificado 20/09/2006 Log de errores de proceso		
						This.ObtenerDatosCC(loRsCab.Fields("CC").Value, @lnIdb, @lnIdEmpresa, @lnIdRegion, ;
												loRsCab.Fields("NumeroSAP").Value, "P")  
						If This.IsOk and Not This.ErrorDatosActual
							lnCCAnt = loRsCab.Fields("CC").Value 
						Endif 
					EndIf

					* Obtengo el Idp a partir del NroProveedor 
					* If This.IsOk and ((loRsCab.Fields("Codigo").Value <> lnCodigoAnt) or (loRsCab.Fields("SubCodigo").Value <> lnSubCodigoAnt)) 
					*!* Modificado 20/09/2006 Log de errores de proceso		
					If This.IsOk and ((loRsCab.Fields("Codigo").Value <> lnCodigoAnt or This.ErrorDatosAnterior))						
					* This.ObtenerDatosCliente(loRsCab.Fields("Codigo").Value, loRsCab.Fields("SubCodigo").Value, @lnIdCliente, @lnIdSucursal) 
						*!* Modificado 20/09/2006 Log de errores de proceso		
						lnIdP = This.ObtenerIdProveedor(loRsCab.Fields("Codigo").Value, ;
									loRsCab.Fields("NumeroSAP").Value, "P") 
						If This.IsOk and Not This.ErrorDatosActual
							lnCodigoAnt = loRsCab.Fields("Codigo").Value 
						EndIf 
					EndIf

					*!* Modificado 21/09/2006 Log de errores de proceso
					If This.IsOk and Not This.ErrorDatosActual
						With This.CrearNuevaEnt('Contador') 
							If Not .IsOk
								This.Err.SetFrom( .Err, .Err.Value)	
								*!* Modificado 21/09/2006 Log de errores de proceso	
								This.ErrorDatosActual = .T.
								* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
								This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, .Err.Msg, "T", "P", null, null, null, null, 3)
							ELSE
								
								* lnIdFact = .ObtenerIdFact(lnIdb, lnIdTipoComp) 
								lnIdNota = .ObtenerIdMovNota(lnIdb, lnIdTipoComp)
								
								If Not .IsOk
									*!* Modificado 21/09/2006 Log de errores de proceso	
									This.ErrorDatosActual = .T.
									* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
									This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, ;
																	"Función = SAPPrepararNotaCreditoDebitoInsertar.ObtenerIdFact / " + .Err.Msg, ;
																	"T", "P", null, null, null, null, 3)
									This.Err.SetFrom( .Err, .Err.Value)
								Endif
							Endif
						Endwith
					Endif 
					
								
					*!* Modificado 20/09/2006 Log de errores de proceso
					If This.IsOk and Not This.ErrorDatosActual
						* With loRsCtaCte 
						* With loRsFacTerceros 
						With loRsNotas 
							.AddNew
							.Fields("IdTipoComp").value 		= lnIdTipoComp 
							.Fields("Idb").value 				= lnIdb 
							.Fields("IdNota").value 			= lnIdNota 
							.Fields("TipoNota").value 			= 0 && Comprobante SAP 
							.Fields("IdEmpresa").value 			= lnIdEmpresa 
							.Fields("IdRegion").value 			= lnIdRegion 
							.Fields("IdTipoCompDet").value 		= loRsCab.Fields("IdTipoCompDet").Value 
							.Fields("Prefijo").value 			= Left(loRsCab.Fields("NroComp").Value, this.lnLongPrefijo) 
							.Fields("NroNota").value 			= Right(lorscab.Fields("NroComp").Value, 9) 
							*-- 05-01-2007 Cambio en el formato de la fecha por inversion en el SQL Gabriel Gonzalez
*!*								.Fields("FhGeneracion").value 		= loRsCab.Fields("FhGeneracion").Value 
							.Fields("Responsable").value 		= "Comprobante SAP" 
*!*								.Fields("FhVigencia").value 		= loRsCab.Fields("FhVto").Value 
*!*								.Fields("FhImpContable").value 		= loRsCab.Fields("FhImpContable").Value 

							.Fields("FhGeneracion").value 		= Right(loRsCab.Fields("FhGeneracion").Value ,4) + '-' + Substr(loRsCab.Fields("FhGeneracion").Value ,4,2) + '-' + Left(loRsCab.Fields("FhGeneracion").Value ,2)
							.Fields("FhVigencia").value 		= Right(loRsCab.Fields("FhVto").Value  ,4) + '-' + Substr(loRsCab.Fields("FhVto").Value  ,4,2) + '-' + Left(loRsCab.Fields("FhVto").Value ,2)
							.Fields("FhImpContable").value 		= Right(loRsCab.Fields("FhImpContable").Value   ,4) + '-' + Substr(loRsCab.Fields("FhImpContable").Value   ,4,2) + '-' + Left(loRsCab.Fields("FhImpContable").Value,2)
							*-- Fin 05-01-2007 GG
							.Fields("Idp").value 				= lnIdP 
							.Fields("Division").value 			= loRsCab.Fields("SubCodigo").Value 
*!*								.Fields("FhComprobante").value 		= loRsCab.Fields("FhImpContable").Value && Etapa 2 !!! 
							*.Fields("FhVtoCai").value 			= 0 
							.Fields("FhComprobante").value 		= Right(loRsCab.Fields("FhImpContable").Value ,4) + '-' + Substr(loRsCab.Fields("FhImpContable").Value ,4,2) + '-' + Left(loRsCab.Fields("FhImpContable").Value ,2)
							&& Etapa 2 !!! 

							.Fields("Estado").value 			= 'E' 
							*.Fields("IdMonedaComp").value 		= 1 
							*.Fields("ValorConv").value 			= 1 
							.Fields("Emision").value 			= 'A' && !!! 
							
							*!* Modificado 22/09/2006 Log de errores de proceso
							.Fields("NumeroSAP").value			= loRsCab.Fields("NumeroSAP").Value

						EndWith 
					EndIf 
*!*						i = i + 1 
				EndIf
				loRsCab.MoveNext 
				
				*!* Modificado 20/09/2006 Log de errores de proceso
				This.ErrorDatosAnterior = This.ErrorDatosActual
				This.ErrorDatosActual = .F.	
			EndDo
		EndIf
		
		If This.IsOk 
			loRSCab.Filter 	= '' 
		EndIf 

*!*			If Used("DatosImp")
*!*				Use In DatosImp
*!*			Endif
		
		loRsCab 			= null 
		* loCtaCte			= null 
		* loFacTerceros		= null 
		loNotas 			= null 
		* loRsCtaCte 		= null 
		* loRsFacTerceros 	= null 
		loRsNotas 			= null 
		* lcXmlCtaCte		= null 
		* lcXmlFacTerceros	= null 
		lcXmlNotas 			= null 
	
		* Return Iif(This.IsOk, This.Res.Save("CtaCteCliente"), null) 
		* Return Iif(This.IsOk, This.Res.Save("FacComprobaTerInsertar"), null) 
		Return Iif(This.IsOk, This.Res.Save("NotaInsertar"), null) 
	EndFunc	

	*===================================================================
	Function SAPPrepararFacturasTercerosInsertar_Prov() 
	*===================================================================
		* Preprara el Xml de la Cabecera de Facturas a Terceros (Insertar) 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - 
		* Modif. por: Diego Piña
		* Fecha		: 26/07/2006
		* Motivo	: El campo Origen para los comprobantes de ON será "N"
		*			  Ingresarán al a Cta Cte Proveedor comprobantes de 
		*			  servicios (y artículos generados en SAP con origen "S")
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - 
		
		Local lcXmlFacTerceros 
		Local loRsCab 		as ADODB.RecordSet 
		Local loRsFacTerceros as ADODB.RecordSet 
		Local loFacTerceros	as Object 
		Local lnIdFact 
		Local lnIdTipoComp 
		Local lnCCAnt, lnCodigoAnt, lnSubCodigoAnt 
		Local lnIdb, lnIdEmpresa, lnIdRegion, lnIdCliente, lnIdSucursal 
		LOCAL lnIdP

		Local lcFiltroCtaCteInsertar 

		*!*****************************
		*!* Prepara las facturas de ON
		*!*****************************
		lnCCAnt = -1 
		lnCodigoAnt = -1 
		lnSubCodigoAnt = -1 
		
		If This.IsOk
			loRsCab 		= This.Res.GetRs("SAPCtaCteProv") 

			lcFiltroCtaCteInsertar = 'Origen =' + "'N'"
			lcFiltroCtaCteInsertar = lcFiltroCtaCteInsertar + ' And NroSecuenciaSGC =' + "''" 

			loRSCab.Filter 	= lcFiltroCtaCteInsertar 
		EndIf

		If This.IsOk
			loFacTerceros = This.CrearNuevaEnt('FacComprobaTer') 
			If This.IsOk
				lcXmlFacTerceros = loFacTerceros.CrearCursorSAPInsertar() 
				If Not loFacTerceros.IsOk 
					This.Err.SetFrom( loFacTerceros.Err ) 
				EndIf
			EndIf
		EndIf 
		
		If This.IsOk
			This.XmltoRes(lcXmlFacTerceros) 

			If This.Res.IsTable("FacComprobaTerInsertar") 
				loRsFacTerceros = This.Res.GetRs("FacComprobaTerInsertar") 
			EndIf 
		EndIf

		*!* Modificado 20/09/2006 Log de errores de proceso		
		This.ErrorDatosActual = .F.
		This.ErrorDatosAnterior = .F.

		If This.IsOk and loRsCab.RecordCount > 0 
			loRsCab.MoveFirst 
			DO While Not loRsCab.EOF And This.IsOk
			
				If This.IsOk 
					*!* Modificado 20/09/2006 Log de errores de proceso		
					lnIdTipoComp = This.ObtenerIdTipoComp(loRsCab.Fields("IdTipoCompDet").Value, ;
									loRsCab.Fields("NumeroSAP").Value, "P")  
				Endif 
			
				* If InList(lnIdTipoComp, 5)
				If InList(lnIdTipoComp, TIPOCOMPFACTURAS) 

					* Obtengo el Idb a partir del CC 
					If This.IsOk and (loRsCab.Fields("CC").Value <> lnCCAnt or This.ErrorDatosAnterior) 
						*!* Modificado 20/09/2006 Log de errores de proceso		
						This.ObtenerDatosCC(loRsCab.Fields("CC").Value, @lnIdb, @lnIdEmpresa, @lnIdRegion, ;
							loRsCab.Fields("NumeroSAP").Value, "P")  
						
						If This.IsOk and Not This.ErrorDatosActual
							lnCCAnt = loRsCab.Fields("CC").Value 
						Endif 
					EndIf

					* 1) Obtengo el Idp a partir del NroProveedor 
					If This.IsOk and ((loRsCab.Fields("Codigo").Value <> lnCodigoAnt or This.ErrorDatosAnterior))
						*!* Modificado 20/09/2006 Log de errores de proceso		
						lnIdP = This.ObtenerIdProveedor(loRsCab.Fields("Codigo").Value, ;
															loRsCab.Fields("NumeroSAP").Value, "P") 		
						
						If This.IsOk and Not This.ErrorDatosActual
							lnCodigoAnt = loRsCab.Fields("Codigo").Value
						ENDIF
						
						

						* 2) Obtengo el IdCliente y el IdSucursal a partir del Idp, Division, Empresa y Region
						IF This.IsOk
							*!* Modificado 20/09/2006 Log de errores de proceso		
							This.ObtenerIdClienteIdSucursalxIdP(lnIdP, loRsCab.Fields("SubCodigo").Value, ;
																lnIdEmpresa, @lnIdCliente, @lnIdSucursal, ;
																loRsCab.Fields("NumeroSAP").Value, "P") 
						ENDIF
					ENDIF


					*!* Modificado 21/09/2006 Log de errores de proceso
					If This.IsOk and Not This.ErrorDatosActual
						With This.CrearNuevaEnt('Contador') 
							If Not .IsOk
								This.Err.SetFrom( .Err, .Err.Value)	
								*!* Modificado 21/09/2006 Log de errores de proceso	
								This.ErrorDatosActual = .T.
								* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
								This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, .Err.Msg, "T", "P", null, null, null, null, 3)
							Else
								lnIdFact = .ObtenerIdFact(lnIdb, lnIdTipoComp)
								
								If Not .IsOk
									*!* Modificado 21/09/2006 Log de errores de proceso	
									This.ErrorDatosActual = .T.
									* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
									This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, ;
																	"Función = SAPPrepararFacturasTercerosInsertar_Prov.ObtenerIdFact / " + .Err.Msg, ;
																	"T", "P", null, null, null, null, 3)
									This.Err.SetFrom( .Err, .Err.Value)
								Endif
							Endif
						Endwith
					Endif 
					
								
					*!* Modificado 20/09/2006 Log de errores de proceso
					*-- 08-01-2007 Cambio del formato de fecha Gabriel Gonzalez
					If This.IsOk and Not This.ErrorDatosActual
						With loRsFacTerceros 
							.AddNew
							.Fields("IdTipoComp").value 		= lnIdTipoComp 
							.Fields("Idb").value 				= lnIdb 
							.Fields("IdFact").value 			= lnIdFact 
							.Fields("IdEmpresa").value 			= lnIdEmpresa 
							.Fields("IdRegion").value 			= lnIdRegion 
							.Fields("IdTipoCompDet").value 		= loRsCab.Fields("IdTipoCompDet").Value 
							.Fields("NroFactura").value 		= Right(lorscab.Fields("NroComp").Value, 9) 
							*.Fields("FhGeneracion").value 		= loRsCab.Fields("FhGeneracion").Value 
							.Fields("FhGeneracion").value 		= Right(loRsCab.Fields("FhGeneracion").Value ,4) + '-' + Substr(loRsCab.Fields("FhGeneracion").Value ,4,2) + '-' + Left(loRsCab.Fields("FhGeneracion").Value ,2)
							.Fields("Responsable").value 		= "Comprobante SAP" 
							.Fields("IdCliente").value 			= lnIdCliente 
							* .Fields("Nombre").value 			= null && Dato del Cliente en MNC 
							* .Fields("Calle").value 			= null && Dato del Cliente en MNC 
							* .Fields("Nro").value 				= null && Dato del Cliente en MNC 
							* .Fields("Piso").value 			= null && Dato del Cliente en MNC 
							* .Fields("Dto").value 				= null && Dato del Cliente en MNC 
							* CM .Fields("IdOrden").value 			= 0 && Dato del Cliente en MNC 
							* CM .Fields("IdTipoDoc").value 		= 0 && Dato del Cliente en MNC 
							* .Fields("NroDocumento").value 	= null && Dato del Cliente en MNC 
							* .Fields("TipoResponsable").value 	= null && Dato del Cliente en MNC 
							.Fields("FhIniActEmp").value 		= 0 && Fecha de Inicio de Act. de la Empresa (Ver Actual) 
							*.Fields("FhImpContable").value 		= loRsCab.Fields("FhImpContable").Value 
							.Fields("FhImpContable").value 		= Right(loRsCab.Fields("FhImpContable").Value ,4) + '-' + Substr(loRsCab.Fields("FhImpContable").Value ,4,2) + '-' + Left(loRsCab.Fields("FhImpContable").Value ,2)
							* .Fields("IngBrutosEmp").value 	= null && Ver Actual 
							* .Fields("ImpInternosEmp").value 	= null && Ver Actual 
							.Fields("FhVtoCaiEmp").value 		= 0 && queda sin uso 
							*.Fields("NroCaiEmp").value 		= null && queda sin uso 
							.Fields("Paginas").value 			= 1 
							.Fields("Estado").value 			= "E" 
							.Fields("Prefijo").value 			= Left(loRsCab.Fields("NroComp").Value, this.lnLongPrefijo) 
							.Fields("MontoPendiente").value 	= loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value 
							.Fields("MontoOriginal").value 		= loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value 
							.Fields("Origen").value 			= "N" 
							* .Fields("IdTipoCompR").value 		= null 
							* .Fields("IdFactR").value 			= null 
							* .Fields("IdbR").value 			= null 
							* .Fields("Emision").value 			= null && Constante "A" Ver Actual 
							.Fields("Observaciones").value 		= "Comprobante SAP" 
							* .Fields("ComisionIC").value 		= null && constante Ver actual 
							* .Fields("IdTipoCompDoc").value 	= null && ver Actual 
							* .Fields("IdbDoc").value 			= null && ver Actual 
							* .Fields("IdmovDoc").value 		= null && ver Actual 
							.Fields("Division").value 			= loRsCab.Fields("SubCodigo").Value
							.Fields("TipoCobro").value 			= loRsCab.Fields("Estado").Value
							* .Fields("TipoCancel").value 		= null && Constante Ver Actual ??? 
							 .Fields("Idp").value 				= lnIdP 
							.Fields("NroCopia").value 			= 1 
							.Fields("IdSucursal").value 		= lnIdSucursal 
				
							*!* Modificado 22/09/2006 Log de errores de proceso
							.Fields("NumeroSAP").value			= loRsCab.Fields("NumeroSAP").Value

							
						EndWith 
					EndIf 
				EndIf
				loRsCab.MoveNext 
				
				*!* Modificado 20/09/2006 Log de errores de proceso
				This.ErrorDatosAnterior = This.ErrorDatosActual
				This.ErrorDatosActual = .F.	
			EndDo
		ENDIF
		*!****************************
		*!* FIN facturas de ON
		*!****************************
		
		
		*!***************************************
		*!* Prepara las FC, ND, NC de Servicios
		*!***************************************
		If This.IsOk 
			loRSCab.Filter 	= '' 
		EndIf 
		
		*!* Filtros
		If This.IsOk
			lcFiltroCtaCteInsertar = 'Origen =' + "'S'"
			lcFiltroCtaCteInsertar = lcFiltroCtaCteInsertar + ' And NroSecuenciaSGC =' + "''" 

			loRSCab.Filter 	= lcFiltroCtaCteInsertar 
		EndIf

		*!* Modificado 21/09/2006 Log de errores de proceso		
		This.ErrorDatosActual = .F.
		This.ErrorDatosAnterior = .F.

		If This.IsOk and loRsCab.RecordCount > 0 
			loRsCab.MoveFirst 
			DO While Not loRsCab.EOF And This.IsOk
			
				If This.IsOk 
					*!* Modificado 21/09/2006 Log de errores de proceso		
					lnIdTipoComp = This.ObtenerIdTipoComp(loRsCab.Fields("IdTipoCompDet").Value, ;
									loRsCab.Fields("NumeroSAP").Value, "P")   
				Endif 
			
				* If InList(lnIdTipoComp, 5, 7, 8)
				If InList(lnIdTipoComp, TIPOCOMPFACTURAS, TIPOCOMPNOTAS_CREMP, TIPOCOMPNOTAS_DBEMP)

					* Obtengo el Idb a partir del CC 
					If This.IsOk and (loRsCab.Fields("CC").Value <> lnCCAnt or This.ErrorDatosAnterior)
						*!* Modificado 21/09/2006 Log de errores de proceso		
						This.ObtenerDatosCC(loRsCab.Fields("CC").Value, @lnIdb, @lnIdEmpresa, @lnIdRegion, ;
							loRsCab.Fields("NumeroSAP").Value, "P")  
						If This.IsOk and Not This.ErrorDatosActual 
							lnCCAnt = loRsCab.Fields("CC").Value 
						Endif 
					ENDIF


					* 1) Obtengo el Idp a partir del NroProveedor 
					If This.IsOk and ((loRsCab.Fields("Codigo").Value <> lnCodigoAnt or This.ErrorDatosAnterior))
						*!* Modificado 21/09/2006 Log de errores de proceso		
						lnIdP = This.ObtenerIdProveedor(loRsCab.Fields("Codigo").Value, ;
								loRsCab.Fields("NumeroSAP").Value, "P") 
						If This.IsOk and Not This.ErrorDatosActual 
							lnCodigoAnt = loRsCab.Fields("Codigo").Value 
						ENDIF
						
						* 2) Obtengo el IdCliente y el IdSucursal a partir del Idp, Division, Empresa y Region
						*!* Modificado 21/09/2006 Log de errores de proceso		
						IF This.IsOk
							This.ObtenerIdClienteIdSucursalxIdP(lnIdP, loRsCab.Fields("SubCodigo").Value, lnIdEmpresa, ;
								@lnIdCliente, @lnIdSucursal, ;
								loRsCab.Fields("NumeroSAP").Value, "P") 
						ENDIF
					EndIf
							
					*!* Modificado 21/09/2006 Log de errores de proceso
					If This.IsOk and Not This.ErrorDatosActual
						With This.CrearNuevaEnt('Contador') 
							If Not .IsOk
								This.Err.SetFrom( .Err, .Err.Value)	
								*!* Modificado 21/09/2006 Log de errores de proceso	
								This.ErrorDatosActual = .T.
								* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
								This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, .Err.Msg, "T", "P", null, null, null, null, 3)
							Else
								lnIdFact = .ObtenerIdFact(lnIdb, lnIdTipoComp)								
								If Not .IsOk
									*!* Modificado 21/09/2006 Log de errores de proceso	
									This.ErrorDatosActual = .T.
									* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
									This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, ;
																	"Función = SAPPrepararFacturasTercerosInsertar_Prov.ObtenerIdFact / " + .Err.Msg, ;
																	"T", "P", null, null, null, null, 3)
									This.Err.SetFrom( .Err, .Err.Value)
								Endif
							Endif
						Endwith
					Endif 
					
					*!* Modificado 21/09/2006 Log de errores de proceso
					*-- 08-01-2007 Cambio en el formato de la Fecha Gabriel Gonzalez 
					If This.IsOk and Not This.ErrorDatosActual
						With loRsFacTerceros 
							.AddNew
							.Fields("IdTipoComp").value 		= lnIdTipoComp 
							.Fields("Idb").value 				= lnIdb 
							.Fields("IdFact").value 			= lnIdFact 
							.Fields("IdEmpresa").value 			= lnIdEmpresa 
							.Fields("IdRegion").value 			= lnIdRegion 
							.Fields("IdTipoCompDet").value 		= loRsCab.Fields("IdTipoCompDet").Value 
							.Fields("NroFactura").value 		= Right(lorscab.Fields("NroComp").Value, 9) 
							*.Fields("FhGeneracion").value 		= loRsCab.Fields("FhGeneracion").Value 
							.Fields("FhGeneracion").value 		= Right(loRsCab.Fields("FhGeneracion").Value ,4) + '-' + Substr(loRsCab.Fields("FhGeneracion").Value ,4,2) + '-' + Left(loRsCab.Fields("FhGeneracion").Value ,2)
							.Fields("Responsable").value 		= "Comprobante SAP" 
							.Fields("IdCliente").value 			= lnIdCliente
							* .Fields("Nombre").value 			= null && Dato del Cliente en MNC 
							* .Fields("Calle").value 			= null && Dato del Cliente en MNC 
							* .Fields("Nro").value 				= null && Dato del Cliente en MNC 
							* .Fields("Piso").value 			= null && Dato del Cliente en MNC 
							* .Fields("Dto").value 				= null && Dato del Cliente en MNC 
							* CM .Fields("IdOrden").value 			= 0 && Dato del Cliente en MNC 
							* CM .Fields("IdTipoDoc").value 		= 0 && Dato del Cliente en MNC 
							* .Fields("NroDocumento").value 	= null && Dato del Cliente en MNC 
							* .Fields("TipoResponsable").value 	= null && Dato del Cliente en MNC 
							.Fields("FhIniActEmp").value 		= 0 && Fecha de Inicio de Act. de la Empresa (Ver Actual) 
							*.Fields("FhImpContable").value 		= loRsCab.Fields("FhImpContable").Value 
							.Fields("FhImpContable").value 		= Right(loRsCab.Fields("FhImpContable").Value ,4) + '-' + Substr(loRsCab.Fields("FhImpContable").Value ,4,2) + '-' + Left(loRsCab.Fields("FhImpContable").Value ,2)
							* .Fields("IngBrutosEmp").value 	= null && Ver Actual 
							* .Fields("ImpInternosEmp").value 	= null && Ver Actual 
							.Fields("FhVtoCaiEmp").value 		= 0 && queda sin uso 
							* .Fields("NroCaiEmp").value 		= null && queda sin uso 
							.Fields("Paginas").value 			= 1 
							.Fields("Estado").value 			= "E" 
							.Fields("Prefijo").value 			= Left(loRsCab.Fields("NroComp").Value, this.lnLongPrefijo) 
							.Fields("MontoPendiente").value 	= loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value 
							.Fields("MontoOriginal").value 		= loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value 
							.Fields("Origen").value 			= "S" 
							* .Fields("IdTipoCompR").value 		= null 
							* .Fields("IdFactR").value 			= null 
							* .Fields("IdbR").value 			= null 
							* .Fields("Emision").value 			= null && Constante "A" Ver Actual 
							.Fields("Observaciones").value 		= "Comprobante SAP" 
							* .Fields("ComisionIC").value 		= null && constante Ver actual 
							* .Fields("IdTipoCompDoc").value 	= null && ver Actual 
							* .Fields("IdbDoc").value 			= null && ver Actual 
							* .Fields("IdmovDoc").value 		= null && ver Actual 
							* .Fields("Division").value 		= null 
							.Fields("TipoCobro").value 			= loRsCab.Fields("Estado").Value 
							* .Fields("TipoCancel").value 		= null && Constante Ver Actual ??? 
							.Fields("Idp").value 				= lnIdP 
							.Fields("NroCopia").value 			= 1 
							.Fields("IdSucursal").value 		= lnIdSucursal

							*!* Modificado 22/09/2006 Log de errores de proceso
							.Fields("NumeroSAP").value			= loRsCab.Fields("NumeroSAP").Value

							
						EndWith 
					EndIf 
				EndIf
				loRsCab.MoveNext 
				
				*!* Modificado 21/09/2006 Log de errores de proceso
				This.ErrorDatosAnterior = This.ErrorDatosActual
				This.ErrorDatosActual = .F.	
			EndDo
		ENDIF
		
		*!************************************
		*!* FIN FC, NC, ND de Servicios
		*!************************************	
		
		If This.IsOk 
			loRSCab.Filter 	= '' 
		EndIf 

		loRsCab 			= null 
		loFacTerceros		= null 
		loRsFacTerceros 	= null 
		lcXmlFacTerceros	= null 

		Return Iif(This.IsOk, This.Res.Save("FacComprobaTerInsertar"), null) 
	EndFunc	

	*===================================================================
	Function SAPPrepararFacturasInsertar() 
	*===================================================================
		* Prepara el Xml para Insertar en la Cabecera de Facturas 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		* Local lcXmlNotas 
		Local lcXmlFacturas 
		Local loRsCab 		as ADODB.RecordSet 
		* Local loRsNotas as ADODB.RecordSet 
		Local loRsFacturas as ADODB.RecordSet 
		* Local loNotas as Object 
		Local loFacturas as Object 
		* Local lnIdNota 
		Local lnIdMovP 
		Local lnIdTipoComp 
		Local lnCCAnt, lnCodigoAnt 
		Local lnIdb, lnIdEmpresa, lnIdRegion, lnIdP 
		
		Local lcFiltroFacturasInsertar 

		lnCCAnt = -1
		lnCodigoAnt = -1

		If This.IsOk 
			loRsCab 		= This.Res.GetRs("SAPCtaCteProv") 
		
			lcFiltroFacturasInsertar = 'Origen =' + "'P'" 
			lcFiltroFacturasInsertar = lcFiltroFacturasInsertar + ' And NroSecuenciaSGC =' + "''" 
		
			loRSCab.Filter 	= lcFiltroFacturasInsertar 
		EndIf 

		If This.IsOk
			* loNotas = This.CrearNuevaEnt('Nota') 
			loFacturas = This.CrearNuevaEnt('FacProv') 
			If This.IsOk
				* lcXmlNotas = loNotas.CrearCursorSAPInsertar() 
				lcXmlFacturas = loFacturas.CrearCursorSAPInsertar() 
				* If Not loNotas.IsOk 
				If Not loFacturas.IsOk 
					* This.Err.SetFrom( loNotas.Err ) 
					This.Err.SetFrom( loFacturas.Err ) 
				EndIf
			EndIf
		EndIf 

		If This.IsOk
			* This.XmltoRes(lcXmlNotas) 
			This.XmltoRes(lcXmlFacturas) 
			*If This.Res.IsTable("NotaInsertar") 
			If This.Res.IsTable("FacProvInsertar") 
				* loRsNotas = This.Res.GetRs("NotaInsertar") 
				loRsFacturas = This.Res.GetRs("FacProvInsertar") 
			EndIf 
		EndIf

		*!* Modificado 21/09/2006 Log de errores de proceso		
		This.ErrorDatosActual = .F.
		This.ErrorDatosAnterior = .F.

		If This.IsOk and loRsCab.RecordCount > 0 
			loRsCab.MoveFirst 
			DO While Not loRsCab.EOF And This.IsOk
				*!* Modificado 21/09/2006 Log de errores de proceso				
				If This.IsOk 
					lnIdTipoComp = This.ObtenerIdTipoComp(loRsCab.Fields("IdTipoCompDet").Value, ;
									loRsCab.Fields("NumeroSAP").Value, "P")   
				Endif 
			
				* If InList(lnIdTipoComp, 7, 8, 38, 39) And Empty(loRsCab.Fields("NroSecuenciaSGC").Value) 
				* If InList(lnIdTipoComp, TIPOCOMPNOTAS_CREMP, TIPOCOMPNOTAS_DBEMP, TIPOCOMPNOTAS_CRPROV, TIPOCOMPNOTAS_DBPROV) And Empty(loRsCab.Fields("NroSecuenciaSGC").Value) 
				* If InList(lnIdTipoComp, 16) And Empty(loRsCab.Fields("NroSecuenciaSGC").Value) 
				If InList(lnIdTipoComp, TIPOCOMP_BOLETOPAGO) And Empty(loRsCab.Fields("NroSecuenciaSGC").Value) 
					* Obtengo el Idb a partir del CC 
					If This.IsOk and (loRsCab.Fields("CC").Value <> lnCCAnt or This.ErrorDatosAnterior) 
						*!* Modificado 21/09/2006 Log de errores de proceso		
						This.ObtenerDatosCC(loRsCab.Fields("CC").Value, @lnIdb, @lnIdEmpresa, @lnIdRegion, ; 
							loRsCab.Fields("NumeroSAP").Value, "P")  
						If This.IsOk and Not This.ErrorDatosActual
							lnCCAnt = loRsCab.Fields("CC").Value 
						Endif 
					EndIf
					
					* Obtengo el Idp a partir del NroProveedor 
					If This.IsOk and ((loRsCab.Fields("Codigo").Value <> lnCodigoAnt or This.ErrorDatosAnterior))						
						*!* Modificado 21/09/2006 Log de errores de proceso		
						lnIdP = This.ObtenerIdProveedor(loRsCab.Fields("Codigo").Value, ;
								loRsCab.Fields("NumeroSAP").Value, "P") 						 
						If This.IsOk and Not This.ErrorDatosActual
							lnCodigoAnt = loRsCab.Fields("Codigo").Value 
						EndIf 
					EndIf

					*!* Modificado 21/09/2006 Log de errores de proceso
					If This.IsOk and Not This.ErrorDatosActual
						With This.CrearNuevaEnt('Contador') 
							If Not .IsOk
								This.Err.SetFrom( .Err, .Err.Value)	
								*!* Modificado 21/09/2006 Log de errores de proceso	
								This.ErrorDatosActual = .T.
								* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
								This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, .Err.Msg, "T", "P", null, null, null, null, 3)
							Else
								* lnIdNota = .ObtenerIdMovNota(lnIdb, lnIdTipoComp) 
								lnIdMovP = .ObtenerIdMovP(lnIdb) 								
								If Not .IsOk
									*!* Modificado 21/09/2006 Log de errores de proceso	
									This.ErrorDatosActual = .T.
									* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
									This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, ;
																	"Función = SAPPrepararFacturasInsertar.ObtenerIdMovP / " + .Err.Msg, "T", "P", ;
																	null, null, null, null, 3)							
									This.Err.SetFrom( .Err, .Err.Value)
								Endif
							Endif
						Endwith
					Endif 

					*!* Modificado 21/09/2006 Log de errores de proceso
					*-- 08/01/2007 Se modifico el formato de la fecha Gabriel Gonzalez 
					If This.IsOk and Not This.ErrorDatosActual
						* With loRsNotas 
						With loRsFacturas 
							.AddNew
							.Fields("Idb").value 				= lnIdb 
							.Fields("IdMovP").value 			= lnIdMovP 
							.Fields("IdTipoCompDet").value 		= loRsCab.Fields("IdTipoCompDet").Value 
							*.Fields("FhGeneracion").value 		= loRsCab.Fields("FhGeneracion").Value 
							.Fields("FhGeneracion").value 		= Right(loRsCab.Fields("FhGeneracion").Value ,4) + '-' + Substr(loRsCab.Fields("FhGeneracion").Value ,4,2) + '-' + Left(loRsCab.Fields("FhGeneracion").Value ,2)
							*-
							.Fields("IdEmpresa").value 			= lnIdEmpresa 
							.Fields("IdRegion").value 			= lnIdRegion 
							.Fields("IDoc").value 				= 0 
							* .Fields("NroTropita").value 		= 1 && null 
							.Fields("Idp").value 				= lnIdP 
							.Fields("Division").value 			= loRsCab.Fields("SubCodigo").Value 
							.Fields("NroComp").value 			= loRsCab.Fields("NroComp").Value 
							.Fields("FhComprobante").value 		= 0 
							* .Fields("Cai").value 				= 1 && null 
							*.Fields("FhVtoCai").value 			= 1 && null 						
							*.Fields("FhImpContable").value 	= loRsCab.Fields("FhImpContable").Value && null 
							.Fields("FhImpContable").value 		= Right(loRsCab.Fields("FhImpContable").Value ,4) + '-' + Substr(loRsCab.Fields("FhImpContable").Value ,4,2) + '-' + Left(loRsCab.Fields("FhImpContable").Value ,2) && null 
							*-
							*.Fields("FhUltRecepcion").value 	= 1 && null 
							*.Fields("IdbFp").value 			= 1 && null 
							*.Fields("idmovFP").value 			= 1 && null 
							.Fields("Paginas").value 			= 0 
							*.Fields("FhVtoBoleto").value 		= loRsCab.Fields("FhVto").Value && null 
							.Fields("FhVtoBoleto").value 		= Right(loRsCab.Fields("FhVto").Value ,4) + '-' + Substr(loRsCab.Fields("FhVto").Value ,4,2) + '-' + Left(loRsCab.Fields("FhVto").Value ,2) && null 
							*-							
							.Fields("Estado").value 			= "E" 
							* .Fields("IdMonedaComp").value 	= 1 && null 
							* .Fields("ValorConv").value 		= 1 && null 
							.Fields("EsFaena").value 			= "" 
							.Fields("Responsable").value 		= "SAP" 
							* .Fields("Emitido").value 			= 1 && null 
							* .Fields("DiasFinancieros").value 	= 1 && null 
							* .Fields("PeriEntregaOp").value 	= 1 && null 
							*-
							*!* Modificado 22/09/2006 Log de errores de proceso
							.Fields("NumeroSAP").value			= loRsCab.Fields("NumeroSAP").Value
							
						EndWith 
					EndIf 
				EndIf
				loRsCab.MoveNext 
								
				*!* Modificado 21/09/2006 Log de errores de proceso
				This.ErrorDatosAnterior = This.ErrorDatosActual
				This.ErrorDatosActual = .F.	
			EndDo
		EndIf
		
		If This.IsOk 
			loRSCab.Filter 	= '' 
		EndIf 

		loRsCab 			= null 
		* loNotas 				= null 
		loFacturas 			= null 
		* loRsNotas 			= null 
		loRsFacturas 		= null 
		* lcXmlNotas 			= null 
		lcXmlFacturas 		= null 
	
		Return Iif(This.IsOk, This.Res.Save("FacProvInsertar"), null) 
	EndFunc	

	*===================================================================
	Function SAPPrepararCtaCteProvInsertar() 
	*===================================================================
		* Prepara el Xml para Insetar en la Cuenta Corriente de Proveedores 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local lcXmlCtaCte 
		Local loRsCab 		as ADODB.RecordSet 
		Local loRsCtaCte 	as ADODB.RecordSet 
		Local loRsNotas as ADODB.RecordSet 
		Local loCtaCte		as Object 
		Local lnIdNro, lcDC, lnSigno 
		Local lnIdTipoComp 
		Local i 
		* Local lnCCAnt, lnCodigoAnt, lnSubCodigoAnt 
		Local lnCCAnt, lnCodigoAnt 
		Local lnSubCodigoAnt 
		* Local lnIdb, lnIdEmpresa, lnIdRegion, lnIdCliente, lnIdSucursal 
		Local lnIdb, lnIdEmpresa, lnIdRegion, lnIdP 
		Local lnDivision 

		Local lcFiltro, lnIdMovInt 
		Local lcFiltroCtaCteInsertar 
		
		Local lcFiltroCtaCteInsertar_Articulos 
		Local lnIdNro_Articulos
		LOCAL lnIdNro_Servicios
		LOCAL lnIdNro_ON
		Local i_Articulos
		LOCAL i_Servicios
		LOCAL i_ON

		Local loRsFacTerceros as ADODB.RecordSet 
		
		Local i_Facturas 
		Local lcFiltroCtaCteInsertarFacturas 
		Local lnIdNro_Facturas 
		
		Local loRsFacturas as ADODB.RecordSet 

		i = 0 
		i_Articulos = 0 
		
		i_Facturas 	= 0 

		lnCCAnt = -1 
		lnCodigoAnt = -1 
		lnSubCodigoAnt = -1 
	
		If This.IsOk
			* loRsCab 	= This.Res.GetRs("SAPCtaCteCli") 
			loRsCab 	= This.Res.GetRs("SAPCtaCteProv") 

			* lcFiltroCtaCteInsertar = 'Origen =' + "'P'" 
			* lcFiltroCtaCteInsertar = lcFiltroCtaCteInsertar + ' And NroSecuenciaSGC <> ' + "''" 

			lcFiltroCtaCteInsertar = 'Origen =' + "'P'"
			lcFiltroCtaCteInsertar = lcFiltroCtaCteInsertar + ' And NroSecuenciaSGC =' + "''" 
			
			* lcFiltroCtaCteInsertarB = 'Origen =' + "'A'" 
			
			* lcFiltroCtaCteInsertar 	= '(' + lcFiltroCtaCteInsertarA + ')' + ' or ' + '(' + lcFiltroCtaCteInsertarB + ')' 
			
			loRSCab.Filter 	= lcFiltroCtaCteInsertar 
			* loRSCab.Filter 	= 'Origen =' + "'P'" 
		EndIf

		* Levanto el RecordSet NotaInsertar para pegarle el IdNota en el IdMovInt de la Cta. Cte. 
		* para el caso de Notas SAP 
		If This.IsOk 
			If This.Res.IsTable("NotaInsertar") 
				loRsNotas = This.Res.GetRs("NotaInsertar") 
			EndIf 
		EndIf
		
		* Levanto el RecordSet FacComprobaTerInsertar para pegarle el IdFact en el IdMovInt de la Cta. Cte. 
		* para el caso de FC de ON 
		If This.IsOk 
			If This.Res.IsTable("FacComprobaTerInsertar") 
				loRsFacTerceros = This.Res.GetRs("FacComprobaTerInsertar") 
			EndIf 
		EndIf

		If This.IsOk
			loCtacte = This.CrearNuevaEnt('CtaCte') 
			* loCtaCte = This.CrearNuevaEnt('CtaCteCliente') 

			If This.IsOk
				*-- 07/11/2006 Gabriel Gonzalez Creacion de nueva Entidad (agregado de SAP)
				
				lcXmlCtaCte = loCtaCte.i_CrearCursoresSAP() 

				If Not loCtaCte.IsOk
					This.Err.SetFrom( loCtaCte.Err )
				EndIf
			EndIf
		EndIf 

		If This.IsOk
			This.XmltoRes(lcxmlCtaCte)

			If This.Res.IsTable("CtaCte") 
			* If This.Res.IsTable("CtaCteCliente") 
				loRsCtaCte = This.Res.GetRs("CtaCte") 
				* loRsCtaCte = This.Res.GetRs("CtaCteCliente") 
			EndIf 
			
		EndIf

*!*			If This.IsOk
*!*				lnIdNro = loCtaCte.ObtenerIdInternoNA(loRsCab.RecordCount) 
*!*				* lnIdNro = loCtaCte.ObtenerNroCtaCteCli(loRsCab.RecordCount) - loRsCab.RecordCount 

*!*				If Not loCtaCte.IsOk
*!*					This.Err.SetFrom( loCtaCte.Err, loCtaCte.Err.Value)
*!*				EndIf
*!*			EndIf				


		*!* Modificado 21/09/2006 Log de errores de proceso		
		This.ErrorDatosActual = .F.
		This.ErrorDatosAnterior = .F.

		If This.IsOk and loRsCab.RecordCount > 0
			
			If This.IsOk
				lnIdNro = loCtaCte.ObtenerIdInternoNA(loRsCab.RecordCount) 
				* lnIdNro = loCtaCte.ObtenerNroCtaCteCli(loRsCab.RecordCount) - loRsCab.RecordCount 

				If Not loCtaCte.IsOk
					This.Err.SetFrom( loCtaCte.Err, loCtaCte.Err.Value)
				EndIf
			EndIf				

			loRsCab.MoveFirst 
			i = 1 
			DO While Not loRsCab.EOF And This.IsOk
			
				If This.IsOk 
					* If loRsCab.Fields("Origen").Value = 'S' 
					*!* Modificado 21/09/2006 Log de errores de proceso				
					lnIdTipoComp = This.ObtenerIdTipoComp(loRsCab.Fields("IdTipoCompDet").Value, ;
									loRsCab.Fields("NumeroSAP").Value, "P")   
					* Else 
					* 	lnIdTipoComp = Val(Left(loRsCab.Fields("NroSecuenciaSGC").Value, 2)) 
					* Endif 
				Endif 
			
				* If (InList(loRsCab.Fields("IdTipoComp").Value,7,8) And This.GeneraCtaCte) or loRsCab.Fields("IdTipoComp").Value = 37 
				* If Not (InList(loRsCab.Fields("IdTipoComp").Value,7,8) And Not This.GeneraAsiento) 

				* If InList(lnIdTipoComp, 7, 8, 38, 39) 
				* If InList(lnIdTipoComp, TIPOCOMPNOTAS_CREMP, TIPOCOMPNOTAS_DBEMP, TIPOCOMPNOTAS_CRPROV, TIPOCOMPNOTAS_DBPROV) 
				* If InList(lnIdTipoComp, 5, 7, 8, 38, 39) 
				If InList(lnIdTipoComp, TIPOCOMPFACTURAS, TIPOCOMPNOTAS_CREMP, TIPOCOMPNOTAS_DBEMP, TIPOCOMPNOTAS_CRPROV, TIPOCOMPNOTAS_DBPROV) 
					* lcFiltro = "IdTipoComp = " + Rtrim(Str(loRsCab.Fields("IdTipoComp").Value))
					* lcFiltro = lcFiltro + " And Idb = " + Rtrim(Str(loRsCab.Fields("Idb").Value))
					* lcFiltro = lcFiltro + " And IdNota = " + Rtrim(Str(loRsCab.Fields("IdNota").Value))

					* lcIRA 	= This.CodigoIRA(loRsCab.Fields("TipoNota").Value)
					lcDC 	= This.ObtenerDebitoCredito(lnIdTipoComp) 
					lnSigno = IIf(lcDC == "D", 1, -1) 

					* Obtengo el Idb a partir del CC 
					* If This.isOk and (loRsCab.Fields("Idb").Value <> lnIdbAnt)
					If This.IsOk and (loRsCab.Fields("CC").Value <> lnCCAnt or This.ErrorDatosAnterior) 
						*!* Modificado 21/09/2006 Log de errores de proceso		
						* This.CC = This.ObtenerCC(loRsCab.Fields("Idb").Value)
						This.ObtenerDatosCC(loRsCab.Fields("CC").Value, @lnIdb, @lnIdEmpresa, @lnIdRegion, ;
							loRsCab.Fields("NumeroSAP").Value, "P")  						 
						If This.IsOk and Not This.ErrorDatosActual
							* lnIdbAnt = loRsCab.Fields("Idb").Value
							lnCCAnt = loRsCab.Fields("CC").Value 
						EndIf 
					ENDIF
					
					*!* Modificado por Piña el 01/08/2006
					*!* Valida que el CC no venga en cero
					IF this.isok
						*!* Modificado 21/09/2006 Log de errores de proceso		
						IF loRsCab.Fields("CC").Value = 0 &&OR loRsCab.Fields("CC").Value = ""
							*!*This.err.setnew (123, 'El Centro de Costo no puede ser cero')
							This.ErrorDatosActual = .T.
							* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
							This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, ;
															"El Centro de Costo no puede ser cero", "D", "P", null, null, null, null, 11)
						ENDIF
					ENDIF

					* Obtengo el Idp a partir del NroProveedor 
					* If This.IsOk and ((loRsCab.Fields("Codigo").Value <> lnCodigoAnt) or (loRsCab.Fields("SubCodigo").Value <> lnSubCodigoAnt)) 
					If This.IsOk and ((loRsCab.Fields("Codigo").Value <> lnCodigoAnt or This.ErrorDatosAnterior))						
					* This.ObtenerDatosCliente(loRsCab.Fields("Codigo").Value, loRsCab.Fields("SubCodigo").Value, @lnIdCliente, @lnIdSucursal) 
					*!* Modificado 21/09/2006 Log de errores de proceso		
						lnIdP = This.ObtenerIdProveedor(loRsCab.Fields("Codigo").Value, ;
								loRsCab.Fields("NumeroSAP").Value, "P") 						 						
						If This.IsOk and Not This.ErrorDatosActual
							lnCodigoAnt = loRsCab.Fields("Codigo").Value 
						EndIf 
					ENDIF
					
					*!* Modificado por Piña el 01/08/2006
					*!* Valida que el codigo no venga en cero
					IF this.isok
						*!* Modificado 21/09/2006 Log de errores de proceso		
						IF loRsCab.Fields("Codigo").Value = 0
							*!*This.err.setnew (123, 'El código del proveedor no puede ser cero')
							This.ErrorDatosActual = .T.
							* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
							This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, ;
															"El código del proveedor no puede ser cero", "D", "P", null, null, null, null, 10)
						ENDIF
					ENDIF

					*!* Modificado 21/09/2006 Log de errores de proceso
					If This.IsOk and Not This.ErrorDatosActual
						If lnIdTipoComp = 5 
							lcFiltro = "Prefijo = " + Left(loRsCab.Fields("NroComp").Value, this.lnLongPrefijo) 
							lcFiltro = lcFiltro + " And NroFactura = " + Right(loRsCab.Fields("NroComp").Value, 9) 

							loRsFacTerceros.Filter = lcFiltro 
							IF loRsFacTerceros.RecordCount > 0 
								lnIdMovInt = loRsFacTerceros.Fields("IdFact").Value 
							ELSE
								This.ErrorDatosActual = .T.
							ENDIF
							loRsFacTerceros.Filter = '' 
						Else 
							* If loRsCab.Fields("Origen").Value = 'S' 
								*lcFiltro = "Prefijo = " + Left(loRsCab.Fields("NroComp").Value, 4) 
								* lcFiltro = lcFiltro + " And NroFactura = " + Right(loRsCab.Fields("NroComp").Value, 8) 
								*lcFiltro = lcFiltro + " And NroNota = " + Right(loRsCab.Fields("NroComp").Value, 8) 
								
								lcFiltro = "NumeroSAP = " + loRsCab.Fields("NumeroSAP").Value

								* loRsFacTerceros.Filter = lcFiltro 
								loRsNotas.Filter = lcFiltro 
								* lnIdMovInt = loRsFacTerceros.Fields("IdFact").Value 
								IF lorsnotas.RecordCount > 0
									lnIdMovInt = loRsNotas.Fields("IdNota").Value 
								ELSE
									This.ErrorDatosActual = .T.
								ENDIF
								* loRsFacTerceros.Filter = '' 
								loRsNotas.Filter = '' 
							* Else 
							* 	lnIdMovInt = Right(loRsCab.Fields("NroSecuenciaSGC").Value, 8) 
							* EndIf 
						EndIf 
					EndIf 

					*!* Modificado 21/09/2006 Log de errores de proceso
					If This.IsOk and Not This.ErrorDatosActual
						With loRsCtaCte
							.AddNew
							.Fields("IdNro").value				= lnIdNro + i 
							.Fields("IdEmpresa").value			= lnIdEmpresa 
							.Fields("IdRegion").value 			= lnIdRegion 
							.Fields("IdP").value 				= lnIdP 
							.Fields("Division").value 			= loRsCab.Fields("SubCodigo").Value 
							.Fields("CC").value 				= loRsCab.Fields("CC").Value 
							.Fields("IdTipoCompInt").value 		= lnIdTipoComp 
							.Fields("IdbCompInt").value 		= lnIdb 
							.Fields("IdMovInt").value 			= lnIdMovInt 
*!*								.Fields("IdTipoCompAsoc").value		= null 
*!*								.Fields("IdbCompAsoc").value		= null 
*!*								.Fields("IdMovAsoc").value			= null 

							*-- 07/11/2006 Gabriel González Formateo la fecha como AAAA-mm-dd
							*              Este comentario es para todos los campos fecha
							*.Fields("FhGener").value 			= loRsCab.Fields("FhGeneracion").Value 
							.Fields("FhGener").value 			= Right(loRsCab.Fields("FhGeneracion").Value ,4) + '-' + Substr(loRsCab.Fields("FhGeneracion").Value ,4,2) + '-'+Left(loRsCab.Fields("FhGeneracion").Value ,2)
							.Fields("IdTipoCompExt").value 		= loRsCab.Fields("IdTipoCompDet").Value 
							.Fields("NroCompExt").value 		= loRsCab.Fields("NroComp").Value 
							*.Fields("FhVto").value 			= loRsCab.Fields("FhVto").Value
							*.Fields("FhImpCont").value			= loRsCab.Fields("FhImpContable").Value 
							.Fields("FhVto").value 				= Right(loRsCab.Fields("FhVto").Value,4) + '-' + Substr(loRsCab.Fields("FhVto").Value,4,2) + '-'+Left(loRsCab.Fields("FhVto").Value,2)
							.Fields("FhImpCont").value 			= Right(loRsCab.Fields("FhImpContable").Value,4) + '-' + Substr(loRsCab.Fields("FhImpContable").Value,4,2) + '-'+Left(loRsCab.Fields("FhImpContable").Value,2)
							.Fields("Moneda").value 			= 1
							.Fields("CoefMoneda").value 		= 1
							.Fields("MontoMonedaOrigen").value	= lnSigno * (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 
							.Fields("MontoActual").value 		= lnSigno * (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 
							.Fields("MontoNeto").value 			= lnSigno * loRsCab.Fields("MontoSImp").Value 
							.Fields("Impuestos").value 			= lnSigno * loRsCab.Fields("Impuestos").Value 
							.Fields("MontoBruto").value 		= lnSigno * (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 
							.Fields("Estado").value 			= "A" 
							
							.Fields("NumeroSAP").value 			= loRsCab.Fields("NumeroSAP").Value 
						Endwith
					Endif
					i = i + 1 
				EndIf
				loRsCab.MoveNext 

				*!* Modificado 21/09/2006 Log de errores de proceso
				This.ErrorDatosAnterior = This.ErrorDatosActual
				This.ErrorDatosActual = .F.	
			EndDo
		ENDIF
		
		
		
		
		*!* NC, ND ON
		If This.IsOk 
			i = 0 
			i_Articulos = 0 
			i_Facturas 	= 0 
			lnCCAnt = -1 
			lnCodigoAnt = -1 
			lnSubCodigoAnt = -1 
		Endif 
		
		If This.IsOk 
			* loRsCab.RecordCount 
			loRSCab.Filter 	= '' 
			* loRsCab.RecordCount 
			lcFiltroCtaCteInsertar = 'Origen =' + "'N'"
			lcFiltroCtaCteInsertar = lcFiltroCtaCteInsertar + ' And NroSecuenciaSGC =' + "''" 
			loRSCab.Filter 	= lcFiltroCtaCteInsertar
		EndIf
		
		
		*!* Modificado 21/09/2006 Log de errores de proceso		
		This.ErrorDatosActual = .F.
		This.ErrorDatosAnterior = .F.

		If This.IsOk and loRsCab.RecordCount > 0

			If This.IsOk
				lnIdNro = loCtaCte.ObtenerIdInternoNA(loRsCab.RecordCount) 
				* lnIdNro = loCtaCte.ObtenerNroCtaCteCli(loRsCab.RecordCount) - loRsCab.RecordCount 

				If Not loCtaCte.IsOk
					This.Err.SetFrom( loCtaCte.Err, loCtaCte.Err.Value)
				EndIf
			EndIf				

			loRsCab.MoveFirst 
			i = 1 
			DO While Not loRsCab.EOF And This.IsOk
			
				If This.IsOk 
					*!* Modificado 21/09/2006 Log de errores de proceso				
					lnIdTipoComp = This.ObtenerIdTipoComp(loRsCab.Fields("IdTipoCompDet").Value, ;
									loRsCab.Fields("NumeroSAP").Value, "P")   
				Endif 


				* If InList(lnIdTipoComp, 7, 8) 
				If InList(lnIdTipoComp, TIPOCOMPNOTAS_CREMP, TIPOCOMPNOTAS_DBEMP) 

					lcDC 	= This.ObtenerDebitoCredito(lnIdTipoComp) 
					lnSigno = IIf(lcDC == "D", 1, -1) 

					* Obtengo el Idb a partir del CC 
					If This.IsOk and (loRsCab.Fields("CC").Value <> lnCCAnt or This.ErrorDatosAnterior) 
						*!* Modificado 21/09/2006 Log de errores de proceso		
						This.ObtenerDatosCC(loRsCab.Fields("CC").Value, @lnIdb, @lnIdEmpresa, @lnIdRegion, ;
							loRsCab.Fields("NumeroSAP").Value, "P")  						 						 
						If This.IsOk and Not This.ErrorDatosActual
							lnCCAnt = loRsCab.Fields("CC").Value 
						EndIf 
					ENDIF

					* Obtengo el Idp a partir del NroProveedor 
					If This.IsOk and ((loRsCab.Fields("Codigo").Value <> lnCodigoAnt or This.ErrorDatosAnterior))						
						*!* Modificado 21/09/2006 Log de errores de proceso		
						lnIdP = This.ObtenerIdProveedor(loRsCab.Fields("Codigo").Value, ;
								loRsCab.Fields("NumeroSAP").Value, "P") 						 						
						
						If This.IsOk and Not This.ErrorDatosActual
							lnCodigoAnt = loRsCab.Fields("Codigo").Value 
						EndIf 
					EndIf
													
					*!* Modificado por Piña el 01/08/2006
					*!* Valida que el codigo no venga en cero
					IF this.isok
						*!* Modificado 21/09/2006 Log de errores de proceso		
						IF loRsCab.Fields("Codigo").Value = 0
							*!*This.err.setnew (123, 'El código del proveedor no puede ser cero')
							This.ErrorDatosActual = .T.
							* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
							This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, ;
															"El código del proveedor no puede ser cero", "D", "P", null, null, null, null, 10)
						ENDIF
					ENDIF

					*!* Modificado 21/09/2006 Log de errores de proceso
					If This.IsOk and Not This.ErrorDatosActual
						*lcFiltro = "Prefijo = " + Left(loRsCab.Fields("NroComp").Value, 4) 
						* lcFiltro = lcFiltro + " And NroFactura = " + Right(loRsCab.Fields("NroComp").Value, 8) 
						*lcFiltro = lcFiltro + " And NroNota = " + Right(loRsCab.Fields("NroComp").Value, 8) 

						lcFiltro = "NumeroSAP = " + loRsCab.Fields("NumeroSAP").Value

						* loRsFacTerceros.Filter = lcFiltro 
						loRsNotas.Filter = lcFiltro 
						* lnIdMovInt = loRsFacTerceros.Fields("IdFact").Value 
						IF lorsnotas.RecordCount > 0
							lnIdMovInt = loRsNotas.Fields("IdNota").Value 
						ELSE
							This.ErrorDatosActual = .T.
						ENDIF
						* loRsFacTerceros.Filter = '' 
						loRsNotas.Filter = '' 
					EndIf 

					*!* Modificado 21/09/2006 Log de errores de proceso
					If This.IsOk and Not This.ErrorDatosActual
						With loRsCtaCte
							.AddNew
							.Fields("IdNro").value				= lnIdNro + i 
							.Fields("IdEmpresa").value			= lnIdEmpresa 
							.Fields("IdRegion").value 			= lnIdRegion 
							.Fields("IdP").value 				= lnIdP 
							.Fields("Division").value 			= loRsCab.Fields("SubCodigo").Value 
							.Fields("CC").value 				= loRsCab.Fields("CC").Value 
							.Fields("IdTipoCompInt").value 		= lnIdTipoComp 
							.Fields("IdbCompInt").value 		= lnIdb 
							.Fields("IdMovInt").value 			= lnIdMovInt 
*!*								.Fields("IdTipoCompAsoc").value		= null 
*!*								.Fields("IdbCompAsoc").value		= null 
*!*								.Fields("IdMovAsoc").value			= null 
							*.Fields("FhGener").value 			= loRsCab.Fields("FhGeneracion").Value 
							.Fields("FhGener").value 			= Right(loRsCab.Fields("FhGeneracion").Value,4) + '-' + Substr(loRsCab.Fields("FhGeneracion").Value,4,2) + '-'+Left(loRsCab.Fields("FhGeneracion").Value,2)
							.Fields("IdTipoCompExt").value 		= loRsCab.Fields("IdTipoCompDet").Value 
							.Fields("NroCompExt").value 		= loRsCab.Fields("NroComp").Value 
							*.Fields("FhVto").value 				= loRsCab.Fields("FhVto").Value 
							*.Fields("FhImpCont").value 			= loRsCab.Fields("FhImpContable").Value 
							.Fields("FhVto").value 				= Right(loRsCab.Fields("FhVto").Value,4) + '-' + Substr(loRsCab.Fields("FhVto").Value,4,2) + '-'+Left(loRsCab.Fields("FhVto").Value,2)
							.Fields("FhImpCont").value 			= Right(loRsCab.Fields("FhImpContable").Value,4) + '-' + Substr(loRsCab.Fields("FhImpContable").Value,4,2) + '-'+Left(loRsCab.Fields("FhImpContable").Value,2)
							.Fields("Moneda").value 			= 1
							.Fields("CoefMoneda").value 		= 1
							.Fields("MontoMonedaOrigen").value	= lnSigno * (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 
							.Fields("MontoActual").value 		= lnSigno * (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 
							.Fields("MontoNeto").value 			= lnSigno * loRsCab.Fields("MontoSImp").Value 
							.Fields("Impuestos").value 			= lnSigno * loRsCab.Fields("Impuestos").Value 
							.Fields("MontoBruto").value 		= lnSigno * (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 
							.Fields("Estado").value 			= "A" 
							
							.Fields("NumeroSAP").value 			= loRsCab.Fields("NumeroSAP").Value 
						Endwith
					Endif
					i = i + 1 
				EndIf
				loRsCab.MoveNext 

				*!* Modificado 21/09/2006 Log de errores de proceso
				This.ErrorDatosAnterior = This.ErrorDatosActual
				This.ErrorDatosActual = .F.	
			EndDo
		EndIf
		*!* FIN ON
		
		

		* Ahora proceso 'Artículos' (Clientes), y lo tengo que procesar por separado, porque viene 
		* en el campo 'Codigo' Proveedores y Clientes indistintamente, y la Interfaz está ordenada 
		* por este campo y pueden coincidir 
		If This.IsOk 
			lnCCAnt = -1 
			lnCodigoAnt = -1 
			lnSubCodigoAnt = -1 
		Endif 
		
		If This.IsOk 
			* loRsCab.RecordCount 
			loRSCab.Filter 	= '' 
			* loRsCab.RecordCount 
			lcFiltroCtaCteInsertar_Articulos = 'Origen =' + "'A'" 
			loRSCab.Filter 	= lcFiltroCtaCteInsertar_Articulos 
		EndIf

		* Levanto el RecorSet FacComprobaTerInsertar para pegarle el IdFact en el IdMovInt de la Cta. Cte. 
		* para el caso de Artículos 
		* If This.IsOk 
		* 	If This.Res.IsTable("FacComprobaTerInsertar") 
		* 		loRsFacTerceros = This.Res.GetRs("FacComprobaTerInsertar") 
		* 	EndIf 
		* EndIf

*!*			If This.IsOk
*!*				lnIdNro_Articulos = loCtaCte.ObtenerIdInternoNA(loRsCab.RecordCount) 

*!*				If Not loCtaCte.IsOk
*!*					This.Err.SetFrom( loCtaCte.Err, loCtaCte.Err.Value)
*!*				EndIf
*!*			EndIf				

		*!* Modificado 21/09/2006 Log de errores de proceso		
		This.ErrorDatosActual = .F.
		This.ErrorDatosAnterior = .F.


		If This.IsOk and loRsCab.RecordCount > 0

			If This.IsOk
				lnIdNro_Articulos = loCtaCte.ObtenerIdInternoNA(loRsCab.RecordCount) 

				If Not loCtaCte.IsOk
					This.Err.SetFrom( loCtaCte.Err, loCtaCte.Err.Value)
				EndIf
			EndIf				

			loRsCab.MoveFirst 
			i_Articulos = 1 
			DO While Not loRsCab.EOF And This.IsOk

				If This.IsOk 
					*!* Modificado 21/09/2006 Log de errores de proceso				
					lnIdTipoComp = This.ObtenerIdTipoComp(loRsCab.Fields("IdTipoCompDet").Value, ; 
									loRsCab.Fields("NumeroSAP").Value, "P")   
				Endif 

				* If InList(lnIdTipoComp, 5, 7, 8) 
				If InList(lnIdTipoComp, TIPOCOMPFACTURAS, TIPOCOMPNOTAS_CREMP, TIPOCOMPNOTAS_DBEMP) 
					lcDC 	= This.ObtenerDebitoCredito(lnIdTipoComp) 
					lnSigno = IIf(lcDC == "D", 1, -1) 

					* Obtengo el Idb a partir del CC 
					If This.IsOk and (loRsCab.Fields("CC").Value <> lnCCAnt or This.ErrorDatosAnterior) 
						*!* Modificado 21/09/2006 Log de errores de proceso		
						This.ObtenerDatosCC(loRsCab.Fields("CC").Value, @lnIdb, @lnIdEmpresa, @lnIdRegion, ;
							loRsCab.Fields("NumeroSAP").Value, "P")  						 						 						 
						If This.IsOk and Not This.ErrorDatosActual
							lnCCAnt = loRsCab.Fields("CC").Value 
						EndIf 
					EndIf

					* 24/05/2006 Se cambió la definición: La Interfaz envía también para el caso de Artículos el Número del Proveedor 
					* Obtengo el Idp y la Division a partir del NroCliente y el NroSucursal 
					* If This.IsOk and ((loRsCab.Fields("Codigo").Value <> lnCodigoAnt) or (loRsCab.Fields("SubCodigo").Value <> lnSubCodigoAnt)) 
					* 	This.ObtenerDatosProveedorxCliente(loRsCab.Fields("Codigo").Value, loRsCab.Fields("SubCodigo").Value, @lnIdP, @lnDivision) 
					* 	If This.IsOk 
					* 		lnCodigoAnt = loRsCab.Fields("Codigo").Value 
					* 		lnSubCodigoAnt = loRsCab.Fields("SubCodigo").Value 
					* 	EndIf 
					* EndIf

					* Obtengo el Idp a partir del NroProveedor 
					* If This.IsOk and ((loRsCab.Fields("Codigo").Value <> lnCodigoAnt) or (loRsCab.Fields("SubCodigo").Value <> lnSubCodigoAnt)) 
					If This.IsOk and ((loRsCab.Fields("Codigo").Value <> lnCodigoAnt or This.ErrorDatosAnterior))						
					* This.ObtenerDatosCliente(loRsCab.Fields("Codigo").Value, loRsCab.Fields("SubCodigo").Value, @lnIdCliente, @lnIdSucursal) 
						*!* Modificado 21/09/2006 Log de errores de proceso		
						lnIdP = This.ObtenerIdProveedor(loRsCab.Fields("Codigo").Value, ;
							loRsCab.Fields("NumeroSAP").Value, "P")  						 						 						 
						If This.IsOk and Not This.ErrorDatosActual
							lnCodigoAnt = loRsCab.Fields("Codigo").Value 
						EndIf 
					EndIf
					* Fin cambio 24/05/2006 

					* If This.IsOk 
					* 	If loRsCab.Fields("Origen").Value = 'S' 
					* 		lcFiltro = "Prefijo = " + Left(loRsCab.Fields("NroComp").Value, 4) 
					* 		lcFiltro = lcFiltro + " And NroFactura = " + Right(loRsCab.Fields("NroComp").Value, 8) 

					* 		loRsFacTerceros.Filter = lcFiltro 
					* 		lnIdMovInt = loRsFacTerceros.Fields("IdFact").Value 
					* 		loRsFacTerceros.Filter = '' 
					* 	Else 
					* 		lnIdMovInt = Right(loRsCab.Fields("NroSecuenciaSGC").Value, 8) 
					* 	EndIf 
					* EndIf 

					*!* Modificado 21/09/2006 Log de errores de proceso
					If This.IsOk and Not This.ErrorDatosActual
						With loRsCtaCte
							.AddNew
							* .Fields("IdNro").value				= lnIdNro + i 
							.Fields("IdNro").value				= lnIdNro_Articulos + i_Articulos 
							.Fields("IdEmpresa").value			= lnIdEmpresa 
							.Fields("IdRegion").value 			= lnIdRegion 
							.Fields("IdP").value 				= lnIdP 
							.Fields("Division").value 			= loRsCab.Fields("SubCodigo").Value 
*!*							.Fields("Division").value 			= lnDivision
							.Fields("CC").value 				= loRsCab.Fields("CC").Value 
							.Fields("IdTipoCompInt").value 		= lnIdTipoComp 
							.Fields("IdbCompInt").value 		= lnIdb 
							* .Fields("IdMovInt").value 			= lnIdMovInt 
							.Fields("IdMovInt").value 			= Right(loRsCab.Fields("NroSecuenciaSGC").Value, 8) 
*!*								.Fields("IdTipoCompAsoc").value		= null 
*!*								.Fields("IdbCompAsoc").value		= null 
*!*								.Fields("IdMovAsoc").value			= null 
*!*								.Fields("FhGener").value 			= loRsCab.Fields("FhGeneracion").Value 
							.Fields("IdTipoCompExt").value 		= loRsCab.Fields("IdTipoCompDet").Value 
							.Fields("NroCompExt").value 		= loRsCab.Fields("NroComp").Value 
							*-- 05-01-2007 Modifica formato de Fecha Gabriel Gonzalez
*!*								.Fields("FhVto").value 				= loRsCab.Fields("FhVto").Value 
*!*								.Fields("FhImpCont").value 			= loRsCab.Fields("FhImpContable").Value 
							.Fields("FhGener").value 			= Right(loRsCab.Fields("FhGeneracion").Value ,4) + '-' + Substr(loRsCab.Fields("FhGeneracion").Value ,4,2) + '-'+Left(loRsCab.Fields("FhGeneracion").Value ,2)
							.Fields("FhVto").value 				= Right(loRsCab.Fields("FhVto").Value,4) + '-' + Substr(loRsCab.Fields("FhVto").Value ,4,2) + '-' + Left(loRsCab.Fields("FhVto").Value ,2)
							.Fields("FhImpCont").value 			= Right(loRsCab.Fields("FhImpContable").Value ,4) + '-' + Substr(loRsCab.Fields("FhImpContable").Value ,4,2) + '-' + Left(loRsCab.Fields("FhImpContable").Value,2)
							*-- Fin Modificacion 05-01-2007 GG
							.Fields("Moneda").value 			= 1 
							.Fields("CoefMoneda").value 		= 1 
							.Fields("MontoMonedaOrigen").value	= lnSigno * (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 
							.Fields("MontoActual").value 		= lnSigno * (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 
							.Fields("MontoNeto").value 			= lnSigno * loRsCab.Fields("MontoSImp").Value 
							.Fields("Impuestos").value 			= lnSigno * loRsCab.Fields("Impuestos").Value 
							.Fields("MontoBruto").value 		= lnSigno * (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 
							.Fields("Estado").value 			= "A" 
							.Fields("NumeroSAP").value 			= loRsCab.Fields("NumeroSAP").Value 
						Endwith
					Endif
					i_Articulos = i_Articulos + 1 
				EndIf
				loRsCab.MoveNext 

				*!* Modificado 21/09/2006 Log de errores de proceso
				This.ErrorDatosAnterior = This.ErrorDatosActual
				This.ErrorDatosActual = .F.					
			EndDo
		ENDIF
		
*****************************************************************************************
* 20060726 - Modificado por Diego Piña. El origen de las ON es 'N' y se definió que los 
* comprobantes de servicios se van a insertar en la cuenta corriente proveedor también.
*****************************************************************************************

		*!************
		*!* Servicios
		*!************
		
		* Ahora proceso 'Servicios' (Clientes), y lo tengo que procesar por separado, porque viene 
		* en el campo 'Codigo' Proveedores y Clientes indistintamente, y la Interfaz está ordenada 
		* por este campo y pueden coincidir 
		If This.IsOk 
			lnCCAnt = -1
			lnCodigoAnt = -1
			lnSubCodigoAnt = -1 
		Endif 
		
		If This.IsOk 
			loRSCab.Filter 	= '' 
			lcFiltroCtaCteInsertar_Articulos = 'Origen =' + "'S'" 
			loRSCab.Filter 	= lcFiltroCtaCteInsertar_Articulos 
		EndIf

		* Levanto el RecorSet FacComprobaTerInsertar para pegarle el IdFact en el IdMovInt de la Cta. Cte. 
		* para el caso de Artículos 
		* If This.IsOk 
		* 	If This.Res.IsTable("FacComprobaTerInsertar") 
		* 		loRsFacTerceros = This.Res.GetRs("FacComprobaTerInsertar") 
		* 	EndIf 
		* EndIf

*!*			If This.IsOk
*!*				lnIdNro_Servicios = loCtaCte.ObtenerIdInternoNA(loRsCab.RecordCount) 

*!*				If Not loCtaCte.IsOk
*!*					This.Err.SetFrom( loCtaCte.Err, loCtaCte.Err.Value)
*!*				EndIf
*!*			EndIf				

		*!* Modificado 21/09/2006 Log de errores de proceso		
		This.ErrorDatosActual = .F.
		This.ErrorDatosAnterior = .F.

		If This.IsOk and loRsCab.RecordCount > 0

			If This.IsOk
				lnIdNro_Servicios = loCtaCte.ObtenerIdInternoNA(loRsCab.RecordCount) 

				If Not loCtaCte.IsOk
					This.Err.SetFrom( loCtaCte.Err, loCtaCte.Err.Value)
				EndIf
			EndIf				

			loRsCab.MoveFirst 
			i_Servicios = 1 
			DO While Not loRsCab.EOF And This.IsOk
			
				If This.IsOk 
					*!* Modificado 21/09/2006 Log de errores de proceso				
					lnIdTipoComp = This.ObtenerIdTipoComp(loRsCab.Fields("IdTipoCompDet").Value, ; 
									loRsCab.Fields("NumeroSAP").Value, "P")   
				Endif 
			
				* If InList(lnIdTipoComp, 5, 7, 8) 
				If InList(lnIdTipoComp, TIPOCOMPFACTURAS, TIPOCOMPNOTAS_CREMP, TIPOCOMPNOTAS_DBEMP) 
					lcDC 	= This.ObtenerDebitoCredito(lnIdTipoComp) 
					lnSigno = IIf(lcDC == "D", 1, -1) 

					* Obtengo el Idb a partir del CC 
					If This.IsOk and (loRsCab.Fields("CC").Value <> lnCCAnt or This.ErrorDatosAnterior) 
						*!* Modificado 21/09/2006 Log de errores de proceso		
						This.ObtenerDatosCC(loRsCab.Fields("CC").Value, @lnIdb, @lnIdEmpresa, @lnIdRegion, ;
							loRsCab.Fields("NumeroSAP").Value, "P") 		 
						If This.IsOk and Not This.ErrorDatosActual
							lnCCAnt = loRsCab.Fields("CC").Value 
						EndIf 						
					EndIF

					* Obtengo el Idp a partir del NroProveedor 
					If This.IsOk and ((loRsCab.Fields("Codigo").Value <> lnCodigoAnt or This.ErrorDatosAnterior))						
						*!* Modificado 21/09/2006 Log de errores de proceso		
						lnIdP = This.ObtenerIdProveedor(loRsCab.Fields("Codigo").Value, ;
							loRsCab.Fields("NumeroSAP").Value, "P")  											
						If This.IsOk and Not This.ErrorDatosActual
							lnCodigoAnt = loRsCab.Fields("Codigo").Value 
						EndIf 						
					EndIf

					*!* Modificado 21/09/2006 Log de errores de proceso
					If This.IsOk and Not This.ErrorDatosActual
					 		lcFiltro = "Prefijo = " + Left(loRsCab.Fields("NroComp").Value, this.lnLongPrefijo) 
					 		lcFiltro = lcFiltro + " And NroFactura = " + Right(loRsCab.Fields("NroComp").Value, 9) 
					 		lcFiltro = lcFiltro + " And IdTipoCompDet = " + LTRIM(STR(LoRsCab.Fields("IdTipoCompDet").Value))

					 		loRsFacTerceros.Filter = lcFiltro 
					 		IF lorsfacterceros.RecordCount > 0
						 		lnIdMovInt = loRsFacTerceros.Fields("IdFact").Value 
						 	ELSE
						 		This.ErrorDatosActual = .T.
						 	ENDIF
					 		loRsFacTerceros.Filter = '' 
					EndIf 

					*!* Modificado 21/09/2006 Log de errores de proceso
					*-- 08-01-2007 Cambio en el formato de la fecha Gabriel Gonzalez
					If This.IsOk and Not This.ErrorDatosActual
						With loRsCtaCte
							.AddNew
							.Fields("IdNro").value				= lnIdNro_Servicios + i_Servicios 
							.Fields("IdEmpresa").value			= lnIdEmpresa 
							.Fields("IdRegion").value 			= lnIdRegion 
							.Fields("IdP").value 				= lnIdP 
							.Fields("Division").value 			= loRsCab.Fields("SubCodigo").Value 
*!*							.Fields("Division").value 			= lnDivision
							.Fields("CC").value 				= loRsCab.Fields("CC").Value 
							.Fields("IdTipoCompInt").value 		= lnIdTipoComp 
							.Fields("IdbCompInt").value 		= lnIdb 
							 .Fields("IdMovInt").value 			= lnIdMovInt 
*!*								.Fields("IdMovInt").value 			= Right(loRsCab.Fields("NroSecuenciaSGC").Value, 8) 
*!*								.Fields("IdTipoCompAsoc").value		= null 
*!*								.Fields("IdbCompAsoc").value		= null 
*!*								.Fields("IdMovAsoc").value			= null 
*							.Fields("FhGener").value 			= loRsCab.Fields("FhGeneracion").Value 
							.Fields("FhGener").value 			= Right(loRsCab.Fields("FhGeneracion").Value ,4) + '-' + Substr(loRsCab.Fields("FhGeneracion").Value ,4,2) + '-'+Left(loRsCab.Fields("FhGeneracion").Value ,2)
							*-
							.Fields("IdTipoCompExt").value 		= loRsCab.Fields("IdTipoCompDet").Value 
							.Fields("NroCompExt").value 		= loRsCab.Fields("NroComp").Value 
*							.Fields("FhVto").value 				= loRsCab.Fields("FhVto").Value 
*							.Fields("FhImpCont").value 			= loRsCab.Fields("FhImpContable").Value 
							.Fields("FhVto").value 				= Right(loRsCab.Fields("FhVto").Value ,4) + '-' + Substr(loRsCab.Fields("FhVto").Value ,4,2) + '-'+Left(loRsCab.Fields("FhVto").Value ,2)
							.Fields("FhImpCont").value 			= Right(loRsCab.Fields("FhImpContable").Value ,4) + '-' + Substr(loRsCab.Fields("FhImpContable").Value ,4,2) + '-'+Left(loRsCab.Fields("FhImpContable").Value ,2)
							*-							
							.Fields("Moneda").value 			= 1 
							.Fields("CoefMoneda").value 		= 1 
							.Fields("MontoMonedaOrigen").value	= lnSigno * (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 
							.Fields("MontoActual").value 		= lnSigno * (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 
							.Fields("MontoNeto").value 			= lnSigno * loRsCab.Fields("MontoSImp").Value 
							.Fields("Impuestos").value 			= lnSigno * loRsCab.Fields("Impuestos").Value 
							.Fields("MontoBruto").value 		= lnSigno * (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 
							.Fields("Estado").value 			= "A" 

							.Fields("NumeroSAP").value 			= loRsCab.Fields("NumeroSAP").Value 
						Endwith
					Endif
					i_Servicios = i_Servicios + 1 
				EndIf
				loRsCab.MoveNext 
				
				*!* Modificado 21/09/2006 Log de errores de proceso
				This.ErrorDatosAnterior = This.ErrorDatosActual
				This.ErrorDatosActual = .F.
			EndDo
		ENDIF

		*!***************
		*!* FIN Servicios
		*!***************


		*!******
		*!* ON
		*!******
		
		* Ahora proceso 'ON', y lo tengo que procesar por separado, porque viene en el campo 'Codigo' 
		* Proveedores y Clientes indistintamente, y la Interfaz está ordenada 
		* por este campo y pueden coincidir 
		If This.IsOk 
			lnCCAnt = -1
			lnCodigoAnt = -1
			lnSubCodigoAnt = -1 
		Endif 
		
		If This.IsOk 
			loRSCab.Filter 	= '' 
			lcFiltroCtaCteInsertar_Articulos = 'Origen =' + "'N'" 
			loRSCab.Filter 	= lcFiltroCtaCteInsertar_Articulos 
		EndIf

		* Levanto el RecorSet FacComprobaTerInsertar para pegarle el IdFact en el IdMovInt de la Cta. Cte. 
		* para el caso de Artículos 
		* If This.IsOk 
		* 	If This.Res.IsTable("FacComprobaTerInsertar") 
		* 		loRsFacTerceros = This.Res.GetRs("FacComprobaTerInsertar") 
		* 	EndIf 
		* EndIf

*!*			If This.IsOk
*!*				lnIdNro_ON = loCtaCte.ObtenerIdInternoNA(loRsCab.RecordCount) 

*!*				If Not loCtaCte.IsOk
*!*					This.Err.SetFrom( loCtaCte.Err, loCtaCte.Err.Value)
*!*				EndIf
*!*			EndIf				

		*!* Modificado 21/09/2006 Log de errores de proceso		
		This.ErrorDatosActual = .F.
		This.ErrorDatosAnterior = .F.

		If This.IsOk and loRsCab.RecordCount > 0

			If This.IsOk
				lnIdNro_ON = loCtaCte.ObtenerIdInternoNA(loRsCab.RecordCount) 

				If Not loCtaCte.IsOk
					This.Err.SetFrom( loCtaCte.Err, loCtaCte.Err.Value)
				EndIf
			EndIf				

			loRsCab.MoveFirst 
			i_ON = 1 
			DO While Not loRsCab.EOF And This.IsOk
			
				If This.IsOk 
					*!* Modificado 21/09/2006 Log de errores de proceso				
					lnIdTipoComp = This.ObtenerIdTipoComp(loRsCab.Fields("IdTipoCompDet").Value, ;
									loRsCab.Fields("NumeroSAP").Value, "P")   
				Endif 
			
				* If InList(lnIdTipoComp, 5, 7, 8)
				If InList(lnIdTipoComp, TIPOCOMPFACTURAS)
					lcDC 	= This.ObtenerDebitoCredito(lnIdTipoComp) 
					lnSigno = IIf(lcDC == "D", 1, -1) 

					* Obtengo el Idb a partir del CC 
					If This.IsOk and (loRsCab.Fields("CC").Value <> lnCCAnt or This.ErrorDatosAnterior) 
						*!* Modificado 21/09/2006 Log de errores de proceso		
						This.ObtenerDatosCC(loRsCab.Fields("CC").Value, @lnIdb, @lnIdEmpresa, @lnIdRegion, ;
							loRsCab.Fields("NumeroSAP").Value, "P") 		 				 
						If This.IsOk and Not This.ErrorDatosActual
							lnCCAnt = loRsCab.Fields("CC").Value 
						EndIf 
					EndIF

					* Obtengo el Idp a partir del NroProveedor 
					If This.IsOk and ((loRsCab.Fields("Codigo").Value <> lnCodigoAnt or This.ErrorDatosAnterior))
						*!* Modificado 21/09/2006 Log de errores de proceso		
						lnIdP = This.ObtenerIdProveedor(loRsCab.Fields("Codigo").Value, ;
							loRsCab.Fields("NumeroSAP").Value, "P")  																	
						If This.IsOk and Not This.ErrorDatosActual
							lnCodigoAnt = loRsCab.Fields("Codigo").Value 
						EndIf 
					EndIf
					
					* Obtengo el IdMov del comprobante
					
					*!* Modificado 21/09/2006 Log de errores de proceso
					If This.IsOk and Not This.ErrorDatosActual
				 		lcFiltro = "Prefijo = " + Left(loRsCab.Fields("NroComp").Value, this.lnLongPrefijo) 
				 		lcFiltro = lcFiltro + " And NroFactura = " + Right(loRsCab.Fields("NroComp").Value, 8) 
				 		lcFiltro = lcFiltro + " And IdTipoCompDet = " + LTRIM(STR(loRsCab.Fields("IdTipoCompDet").Value))

				 		loRsFacTerceros.Filter = lcFiltro 
				 		IF lorsfacterceros.RecordCount > 0
					 		lnIdMovInt = loRsFacTerceros.Fields("IdFact").Value 
					 	ELSE
					 		This.ErrorDatosActual = .T.
					 	ENDIF
				 		loRsFacTerceros.Filter = '' 
					EndIf 

					*!* Modificado 21/09/2006 Log de errores de proceso
					If This.IsOk and Not This.ErrorDatosActual
						With loRsCtaCte
							.AddNew
							.Fields("IdNro").value				= lnIdNro_ON + i_ON
							.Fields("IdEmpresa").value			= lnIdEmpresa 
							.Fields("IdRegion").value 			= lnIdRegion 
							.Fields("IdP").value 				= lnIdP 
							.Fields("Division").value 			= loRsCab.Fields("SubCodigo").Value 
*!*							.Fields("Division").value 			= lnDivision 
							.Fields("CC").value 				= loRsCab.Fields("CC").Value 
							.Fields("IdTipoCompInt").value 		= lnIdTipoComp 
							.Fields("IdbCompInt").value 		= lnIdb 
							.Fields("IdMovInt").value 			= lnIdMovInt 
*!*								.Fields("IdMovInt").value 		= Right(loRsCab.Fields("NroSecuenciaSGC").Value, 8) 
*!*								.Fields("IdTipoCompAsoc").value	= null 
*!*								.Fields("IdbCompAsoc").value	= null 
*!*								.Fields("IdMovAsoc").value		= null 
							.Fields("FhGener").value 			= loRsCab.Fields("FhGeneracion").Value 
							.Fields("IdTipoCompExt").value 		= loRsCab.Fields("IdTipoCompDet").Value 
							.Fields("NroCompExt").value 		= loRsCab.Fields("NroComp").Value 
*!*								.Fields("FhVto").value 				= loRsCab.Fields("FhVto").Value 
*!*								.Fields("FhImpCont").value 			= loRsCab.Fields("FhImpContable").Value 
							*-- 08-01-2007 Cambio en el formateo de fecha Gabriel Gonzalez
							.Fields("FhVto").value 				= Right(loRsCab.Fields("FhVto").Value ,4) + '-' + Substr(loRsCab.Fields("FhVto").Value ,4,2) + '-'+Left(loRsCab.Fields("FhVto").Value ,2)
							.Fields("FhImpCont").value 			= Right(loRsCab.Fields("FhImpContable").Value ,4) + '-' + Substr(loRsCab.Fields("FhImpContable").Value ,4,2) + '-'+Left(loRsCab.Fields("FhImpContable").Value ,2)
							*-							
							.Fields("Moneda").value 			= 1 
							.Fields("CoefMoneda").value 		= 1 
							.Fields("MontoMonedaOrigen").value	= lnSigno * (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 
							.Fields("MontoActual").value 		= lnSigno * (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 
							.Fields("MontoNeto").value 			= lnSigno * loRsCab.Fields("MontoSImp").Value 
							.Fields("Impuestos").value 			= lnSigno * loRsCab.Fields("Impuestos").Value 
							.Fields("MontoBruto").value 		= lnSigno * (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 
							.Fields("Estado").value 			= "A" 
							
							.Fields("NumeroSAP").value 			= loRsCab.Fields("NumeroSAP").Value 
						Endwith
					Endif
					i_ON = i_ON + 1 
				EndIf
				loRsCab.MoveNext 
				
				*!* Modificado 21/09/2006 Log de errores de proceso
				This.ErrorDatosAnterior = This.ErrorDatosActual
				This.ErrorDatosActual = .F.
			EndDo
		ENDIF
		
		*!***************
		*!* FIN ON
		*!***************
		
*****************************************************************************************
* FIN 20060726 - Modificación por Diego Piña
*****************************************************************************************		

		* Ahora proceso Facturas de Proveedor 
		If This.IsOk 
			lnCCAnt = -1 
			lnCodigoAnt = -1 
			* lnSubCodigoAnt = 0 
		Endif 
		
		If This.IsOk
			loRSCab.Filter 	= '' 

			lcFiltroCtaCteInsertarFacturas = 'Origen =' + "'P'" 
			lcFiltroCtaCteInsertarFacturas = lcFiltroCtaCteInsertarFacturas + ' And NroSecuenciaSGC =' + "''" 
			
			loRSCab.Filter 	= lcFiltroCtaCteInsertarFacturas 
		EndIf

		* Levanto el RecordSet FacProvInsertar para pegarle el IdMovP en el IdMovInt de la Cta. Cte. 
		* para el caso de Facturas de Proveedor 
		If This.IsOk 
			If This.Res.IsTable("FacProvInsertar") 
				loRsFacturas = This.Res.GetRs("FacProvInsertar") 
			EndIf 
		EndIf

*!*			If This.IsOk
*!*				lnIdNro_Facturas = loCtaCte.ObtenerIdInternoNA(loRsCab.RecordCount) 

*!*				If Not loCtaCte.IsOk
*!*					This.Err.SetFrom( loCtaCte.Err, loCtaCte.Err.Value)
*!*				EndIf
*!*			EndIf				

		*!* Modificado 21/09/2006 Log de errores de proceso		
		This.ErrorDatosActual = .F.
		This.ErrorDatosAnterior = .F.
		
		If This.IsOk and loRsCab.RecordCount > 0

			If This.IsOk
				lnIdNro_Facturas = loCtaCte.ObtenerIdInternoNA(loRsCab.RecordCount) 

				If Not loCtaCte.IsOk
					This.Err.SetFrom( loCtaCte.Err, loCtaCte.Err.Value)
				EndIf
			EndIf				

			loRsCab.MoveFirst 
			i_Facturas = 1 
			DO While Not loRsCab.EOF And This.IsOk
			
				If This.IsOk 
					*!* Modificado 21/09/2006 Log de errores de proceso									
					lnIdTipoComp = This.ObtenerIdTipoComp(loRsCab.Fields("IdTipoCompDet").Value, ;
									loRsCab.Fields("NumeroSAP").Value, "P")   	
				Endif 
			
				* If InList(lnIdTipoComp, 16) 
				If InList(lnIdTipoComp, TIPOCOMP_BOLETOPAGO) 

					lcDC 	= This.ObtenerDebitoCredito(lnIdTipoComp) 
					lnSigno = IIf(lcDC == "D", 1, -1) 

					* Obtengo el Idb a partir del CC 
					If This.IsOk and (loRsCab.Fields("CC").Value <> lnCCAnt or This.ErrorDatosAnterior) 
						*!* Modificado 21/09/2006 Log de errores de proceso								 
						This.ObtenerDatosCC(loRsCab.Fields("CC").Value, @lnIdb, @lnIdEmpresa, @lnIdRegion, ;
							loRsCab.Fields("NumeroSAP").Value, "P") 		 				 
						If This.IsOk and Not This.ErrorDatosActual
							lnCCAnt = loRsCab.Fields("CC").Value 
						EndIf 
					EndIf 
					
					*!* Modificado por Piña el 01/08/2006
					*!* Valida que el CC no venga en cero
					IF this.isok
						*!* Modificado 21/09/2006 Log de errores de proceso		
						IF loRsCab.Fields("CC").Value = 0 &&OR loRsCab.Fields("CC").Value = ""
							*!*This.err.setnew (123, 'El Centro de Costo no puede ser cero')
							This.ErrorDatosActual = .T.
							* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
							This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, ;
															"El Centro de Costo no puede ser cero", "D", "P", null, null, null, null, 11)
						EndIf					
					ENDIF

					* Obtengo el Idp a partir del NroProveedor 
					If This.IsOk and ((loRsCab.Fields("Codigo").Value <> lnCodigoAnt or This.ErrorDatosAnterior))
						*!* Modificado 21/09/2006 Log de errores de proceso													
						lnIdP = This.ObtenerIdProveedor(loRsCab.Fields("Codigo").Value, ;
							loRsCab.Fields("NumeroSAP").Value, "P")
						If This.IsOk and Not This.ErrorDatosActual
							lnCodigoAnt = loRsCab.Fields("Codigo").Value 
						EndIf 
					EndIf 
					
					*!* Modificado por Piña el 01/08/2006
					*!* Valida que el codigo no venga en cero
					IF this.isok
						*!* Modificado 21/09/2006 Log de errores de proceso													
						IF loRsCab.Fields("Codigo").Value = 0
							*!*This.err.setnew (123, 'El código del proveedor no puede ser cero')
							This.ErrorDatosActual = .T.
							* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
							This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, ;
															"El código del proveedor no puede ser cero", "D", "P", null, null, null, null, 10)
						ENDIF					
					ENDIF

	
					*!* Modificado 21/09/2006 Log de errores de proceso
					If This.IsOk and Not This.ErrorDatosActual
						lcFiltro = "NroComp = " + loRsCab.Fields("NroComp").Value 

						loRsFacturas.Filter = lcFiltro 
						IF lorsfacturas.RecordCount > 0
							lnIdMovInt = loRsFacturas.Fields("IdMovP").Value 
						ELSE
							This.ErrorDatosActual = .T.
						endif
						loRsFacturas.Filter = '' 
					EndIf 

					*!* Modificado 21/09/2006 Log de errores de proceso
					If This.IsOk and Not This.ErrorDatosActual
						With loRsCtaCte
							.AddNew
							.Fields("IdNro").value				= lnIdNro_Facturas + i_Facturas 
							.Fields("IdEmpresa").value			= lnIdEmpresa 
							.Fields("IdRegion").value 			= lnIdRegion 
							.Fields("IdP").value 				= lnIdP 
							.Fields("Division").value 			= loRsCab.Fields("SubCodigo").Value 
							.Fields("CC").value 				= loRsCab.Fields("CC").Value 
							.Fields("IdTipoCompInt").value 		= lnIdTipoComp 
							.Fields("IdbCompInt").value 		= lnIdb 
							.Fields("IdMovInt").value 			= lnIdMovInt 
*!*								.Fields("IdTipoCompAsoc").value		= null 
*!*								.Fields("IdbCompAsoc").value		= null 
*!*								.Fields("IdMovAsoc").value			= null 
							*-- 08/01/2006 Cambio en el formato de fecha Gabriel Gonzalez
*!*								.Fields("FhGener").value 			= loRsCab.Fields("FhGeneracion").Value 
							.Fields("FhGener").value 			= Right(loRsCab.Fields("FhGeneracion").Value ,4) + '-' + Substr(loRsCab.Fields("FhGeneracion").Value ,4,2) + '-'+Left(loRsCab.Fields("FhGeneracion").Value ,2)
							*-
							.Fields("IdTipoCompExt").value 		= loRsCab.Fields("IdTipoCompDet").Value 
							.Fields("NroCompExt").value 		= loRsCab.Fields("NroComp").Value 
*!*								.Fields("FhVto").value 				= loRsCab.Fields("FhVto").Value 
*!*								.Fields("FhImpCont").value 			= loRsCab.Fields("FhImpContable").Value 
							.Fields("FhVto").value 				= Right(loRsCab.Fields("FhVto").Value ,4) + '-' + Substr(loRsCab.Fields("FhVto").Value ,4,2) + '-'+Left(loRsCab.Fields("FhVto").Value ,2)
							.Fields("FhImpCont").value 			= Right(loRsCab.Fields("FhImpContable").Value ,4) + '-' + Substr(loRsCab.Fields("FhImpContable").Value ,4,2) + '-'+Left(loRsCab.Fields("FhImpContable").Value ,2)
							*-
							.Fields("Moneda").value 			= 1
							.Fields("CoefMoneda").value 		= 1
							.Fields("MontoMonedaOrigen").value	= lnSigno * (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 
							.Fields("MontoActual").value 		= lnSigno * (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 
							.Fields("MontoNeto").value 			= lnSigno * loRsCab.Fields("MontoSImp").Value 
							.Fields("Impuestos").value 			= lnSigno * loRsCab.Fields("Impuestos").Value 
							.Fields("MontoBruto").value 		= lnSigno * (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 
							.Fields("Estado").value 			= "A" 
							
							.Fields("NumeroSAP").value 			= loRsCab.Fields("NumeroSAP").Value 
						Endwith
					Endif
					i_Facturas = i_Facturas + 1 
				EndIf
				loRsCab.MoveNext 
				
				*!* Modificado 21/09/2006 Log de errores de proceso
				This.ErrorDatosAnterior = This.ErrorDatosActual
				This.ErrorDatosActual = .F.
			EndDo
		EndIf

		If This.IsOk 
			loRSCab.Filter 	= '' 
		EndIf 

		loRsCab 		= null 
		loCtaCte 		= null 
		loRsCtaCte 		= null 
		loRsNotas 		= null 
		lcXmlCtaCte 	= null 
		
		loRsFacTerceros = null 
		
		loRsFacturas 	= null 

		Return Iif(This.IsOk, This.Res.Save("CtaCte"), null) 
	EndFunc	

	*===================================================================
	Function SAPPrepararCtaCteProvModificar() 
	*===================================================================
		* Prepara el Xml para Modificar en la Cuenta Corriente de Proveedores 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		* Local lcXmlFacTerceros 
		Local lcXmlCtaCte 
		Local loRsCab 		as ADODB.RecordSet 
		* Local loRsFacTerceros as ADODB.RecordSet 
		Local loRsCtaCte as ADODB.RecordSet 
		* Local loFacTerceros	as Object 
		Local loCtaCte	as Object 
		* Local lnIdFact 
		Local lnIdTipoComp 
		Local lnCCAnt &&, lnCodigoAnt, lnSubCodigoAnt 
		* Local lnIdb, lnIdEmpresa, lnIdRegion, lnIdCliente, lnIdSucursal 
		Local lnIdb, lnIdEmpresa, lnIdRegion 
		* Local lnPrefijo 
		
		Local lcFiltroCtaCteModificar 

		lnCCAnt = -1 
		*  lnCodigoAnt = 0 
		*  lnSubCodigoAnt = 0 

		If This.IsOk 
			* Prov loRsCab 		= This.Res.GetRs("SAPCtaCteCli") 
			* loRsCab 		= This.Res.GetRs(lcTabla) 
			loRsCab 		= This.Res.GetRs("SAPCtaCteProv") 
			
			lcFiltroCtaCteModificar = 'Origen =' + "'P'" 
			lcFiltroCtaCteModificar = lcFiltroCtaCteModificar + ' And NroSecuenciaSGC <> ' + "''" 

			* loRSCab.Filter 	= 'Origen =' + "'A'" 
			loRSCab.Filter 	= lcFiltroCtaCteModificar 
		EndIf 

		If This.IsOk
			* loFacTerceros = This.CrearNuevaEnt('FacComprobaTer') 
			loCtaCte = This.CrearNuevaEnt('CtaCte') 
			If This.IsOk
				* lcXmlFacTerceros = loFacTerceros.CrearCursorSAPModificar() 
				lcXmlCtaCte = loCtaCte.CrearCursorSAPModificar() 
				* If Not loFacTerceros.IsOk 
				If Not loCtaCte.IsOk 
					* This.Err.SetFrom( loFacTerceros.Err ) 
					This.Err.SetFrom( loCtaCte.Err ) 
				EndIf
			EndIf
		EndIf 
		
		If This.IsOk
			* This.XmltoRes(lcXmlFacTerceros) 
			This.XmltoRes(lcXmlCtaCte) 

			* If This.Res.IsTable("FacComprobaTerModificar") 
			If This.Res.IsTable("CtaCteModificar") 
				* loRsFacTerceros = This.Res.GetRs("FacComprobaTerModificar") 
				loRsCtaCte = This.Res.GetRs("CtaCteModificar") 
			EndIf 
		EndIf

		*!* Modificado 21/09/2006 Log de errores de proceso		
		This.ErrorDatosActual = .F.
		This.ErrorDatosAnterior = .F.
		
		If This.IsOk and loRsCab.RecordCount > 0 
			loRsCab.MoveFirst 
			DO While Not loRsCab.EOF And This.IsOk
			
				If This.IsOk 
					* lnIdTipoComp = This.ObtenerIdTipoComp(loRsCab.Fields("IdTipoCompDet").Value) 
					lnIdTipoComp = Val(Left(loRsCab.Fields("NroSecuenciaSGC").Value, 2)) 
				Endif 
			
				* If InList(lnIdTipoComp, 16, 7, 8, 38, 39) 
				If InList(lnIdTipoComp, TIPOCOMP_BOLETOPAGO, TIPOCOMPNOTAS_CREMP, TIPOCOMPNOTAS_DBEMP, TIPOCOMPNOTAS_CRPROV, TIPOCOMPNOTAS_DBPROV) 
					* Obtengo el Idb a partir del CC 
					If This.IsOk and (loRsCab.Fields("CC").Value <> lnCCAnt or This.ErrorDatosAnterior) 
						*!* Modificado 21/09/2006 Log de errores de proceso								 
						This.ObtenerDatosCC(loRsCab.Fields("CC").Value, @lnIdb, @lnIdEmpresa, @lnIdRegion, ;
							loRsCab.Fields("NumeroSAP").Value, "P") 		 				 				 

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


					*!* Modificado 21/09/2006 Log de errores de proceso
					If This.IsOk and Not This.ErrorDatosActual
						* With loRsFacTerceros 
						With loRsCtaCte 
							.AddNew
							.Fields("IdTipoCompInt").Value 		= lnIdTipoComp 
							.Fields("IdbCompInt").Value 		= lnIdb 
							.Fields("IdMovInt").Value			= Right(loRsCab.Fields("NroSecuenciaSGC").Value, 8) 
							.Fields("NroCompExt").Value 		= loRsCab.Fields("NroComp").Value 
*!*								.Fields("FhGener").Value 			= loRsCab.Fields("FhGeneracion").Value 
*!*								.Fields("FhImpCont").Value 			= loRsCab.Fields("FhImpContable").Value 
*!*								.Fields("FhVto").Value 				= loRsCab.Fields("FhVto").Value 
*-- GG 11/10/06 Cambio de formato en la fecha					
							.Fields("FhGener").Value 			= Right(loRsCab.Fields("FhGeneracion").Value ,4) + '-' + Substr(loRsCab.Fields("FhGeneracion").Value ,4,2) + '-' + Left(loRsCab.Fields("FhGeneracion").Value ,2)
							.Fields("FhImpCont").Value 			= Right(loRsCab.Fields("FhImpContable").Value ,4) + '-' + Substr(loRsCab.Fields("FhImpContable").Value ,4,2) + '-' + Left(loRsCab.Fields("FhImpContable").Value ,2)
 						    .Fields("FhVto").Value 				= Right(loRsCab.Fields("FhVto").Value ,4) + '-' + Substr(loRsCab.Fields("FhVto").Value ,4,2) + '-' + Left(loRsCab.Fields("FhVto").Value ,2)

							.Fields("NumeroSAP").value 			= loRsCab.Fields("NumeroSAP").Value 
							
							* .Fields("IdTipoComp").value 		= lnIdTipoComp 
							* .Fields("Idb").value 				= lnIdb 
							* .Fields("IdFact").value 			= Right(loRsCab.Fields("NroSecuenciaSGC").Value, 8) 
							* .Fields("Prefijo").value 			= Left(loRsCab.Fields("NroComp").Value, 4) 
							* .Fields("NroFactura").value 		= Right(loRsCab.Fields("NroComp").Value, 8) 
							* .Fields("FhGeneracion").value 	= loRsCab.Fields("FhGeneracion").Value 
							* .Fields("FhImpContable").value 	= loRsCab.Fields("FhImpContable").Value 
							* .Fields("MontoPendiente").value 	= loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value 
							* .Fields("MontoOriginal").value 	= loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value 
						EndWith 
					EndIf 
				EndIf
				loRsCab.MoveNext 
				
				*!* Modificado 21/09/2006 Log de errores de proceso
				This.ErrorDatosAnterior = This.ErrorDatosActual
				This.ErrorDatosActual = .F.
			EndDo
		EndIf

		If This.IsOk 
			loRSCab.Filter 	= '' 
		EndIf 
		
		* If This.IsOk 
		* 	loRsFacTerceros.UpdateBatch 
		* EndIf 
		
		loRsCab 			= null 
		* loFacTerceros		= null 
		loCtaCte 			= null 
		* loRsFacTerceros 	= null 
		loRsCtaCte 			= null 
		* lcXmlFacTerceros	= null 
		lcXmlCtaCte 		= null 

		* Return Iif(This.IsOk, This.Res.Save("FacComprobaTerModificar"), null) 
		Return Iif(This.IsOk, This.Res.Save("CtaCteModificar"), null) 
	EndFunc	

	*===================================================================
	Function SAPPrepararNotaCreditoDebitoModificar() 
	*===================================================================
		* Prepara el Xml para Modificar en la Cabecera de Notas 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		Local lcXmlNotas 
		Local loRsCab 		as ADODB.RecordSet 
		Local loRsNotas as ADODB.RecordSet 
		Local loNotas	as Object 
		Local lnIdTipoComp 
		Local lnCCAnt 
		Local lnIdb, lnIdEmpresa, lnIdRegion 
		
		Local lcFiltroNotasModificar 

		lnCCAnt = -1 

		If This.IsOk 
			loRsCab 		= This.Res.GetRs("SAPCtaCteProv") 
			
			lcFiltroNotasModificar = 'Origen =' + "'P'" 
			lcFiltroNotasModificar = lcFiltroNotasModificar + ' And NroSecuenciaSGC <> ' + "''" 

			loRSCab.Filter 	= lcFiltroNotasModificar 
		EndIf 

		If This.IsOk
			loNotas = This.CrearNuevaEnt('Nota') 
			If This.IsOk
				lcXmlNotas = loNotas.CrearCursorSAPModificar() 
				If Not loNotas.IsOk 
					This.Err.SetFrom( loNotas.Err ) 
				EndIf
			EndIf
		EndIf 
		
		If This.IsOk
			This.XmltoRes(lcXmlNotas) 

			If This.Res.IsTable("NotaModificar") 
				loRsNotas = This.Res.GetRs("NotaModificar") 
			EndIf 
		EndIf

		*!* Modificado 21/09/2006 Log de errores de proceso		
		This.ErrorDatosActual = .F.
		This.ErrorDatosAnterior = .F.

		If This.IsOk and loRsCab.RecordCount > 0 
			loRsCab.MoveFirst 
			DO While Not loRsCab.EOF And This.IsOk
			
				If This.IsOk 
					lnIdTipoComp = Val(Left(loRsCab.Fields("NroSecuenciaSGC").Value, 2)) 
				Endif 
			
				* If InList(lnIdTipoComp, 7, 8, 38, 39) 
				* If Not InList(lnIdTipoComp, 16) 
				* If InList(lnIdTipoComp, TIPOCOMPNOTAS_CREMP, TIPOCOMPNOTAS_DBEMP, TIPOCOMPNOTAS_CRPROV, TIPOCOMPNOTAS_DBPROV) 
				If InList(lnIdTipoComp, TIPOCOMPNOTAS_CREMP, TIPOCOMPNOTAS_DBEMP, TIPOCOMPNOTAS_CRPROV, TIPOCOMPNOTAS_DBPROV) 
					If Not InList(lnIdTipoComp, TIPOCOMP_BOLETOPAGO) 
						*!* Modificado 21/09/2006 Log de errores de proceso								 
						This.ObtenerDatosCC(loRsCab.Fields("CC").Value, @lnIdb, @lnIdEmpresa, @lnIdRegion, ;
							loRsCab.Fields("NumeroSAP").Value, "P") 		 				 				 
						 
						If This.IsOk and Not This.ErrorDatosActual
							lnCCAnt = loRsCab.Fields("CC").Value 
						Endif 		
					EndIf

					*!* Modificado 21/09/2006 Log de errores de proceso
					If This.IsOk and Not This.ErrorDatosActual
						With loRsNotas 
							.AddNew
							.Fields("IdTipoComp").Value 		= lnIdTipoComp 
							.Fields("Idb").Value 				= lnIdb 
							.Fields("IdNota").Value 			= Right(loRsCab.Fields("NroSecuenciaSGC").Value, 8) 
							.Fields("Prefijo").Value 			= Left(loRsCab.Fields("NroComp").Value, this.lnLongPrefijo) 
							.Fields("NroNota").Value 			= Right(loRsCab.Fields("NroComp").Value, 8) 
*!*								.Fields("FhGeneracion").Value 		= loRsCab.Fields("FhGeneracion").Value 
*!*								.Fields("FhImpContable").Value 		= loRsCab.Fields("FhImpContable").Value 
*!*								.Fields("FhVigencia").Value 		= loRsCab.Fields("FhVto").Value 
							.Fields("FhGeneracion").Value 		= Right(loRsCab.Fields("FhGeneracion").Value ,4) + '-' + Substr(loRsCab.Fields("FhGeneracion").Value ,4,2) + '-' + Left(loRsCab.Fields("FhGeneracion").Value ,2)
							.Fields("FhImpContable").Value 		= Right(loRsCab.Fields("FhImpContable").Value ,4) + '-' + Substr(loRsCab.Fields("FhImpContable").Value ,4,2) + '-' + Left(loRsCab.Fields("FhImpContable").Value ,2)
							.Fields("FhVigencia").Value 		= Right(loRsCab.Fields("FhVto").Value ,4) + '-' + Substr(loRsCab.Fields("FhVto").Value ,4,2) + '-' + Left(loRsCab.Fields("FhVto").Value ,2)
							*!* Modificado 22/09/2006 Log de errores de proceso
							.Fields("NumeroSAP").value			= loRsCab.Fields("NumeroSAP").Value					
						EndWith 
					EndIf 
				EndIf
				loRsCab.MoveNext 
			
				*!* Modificado 21/09/2006 Log de errores de proceso
				This.ErrorDatosAnterior = This.ErrorDatosActual
				This.ErrorDatosActual = .F.
				
			EndDo
		EndIf

		If This.IsOk 
			loRSCab.Filter 	= '' 
		EndIf 

		loRsCab 			= null 
		loNotas 			= null 
		loRsNotas 			= null 
		lcXmlNotas 			= null 

		Return Iif(This.IsOk, This.Res.Save("NotaModificar"), null) 
	EndFunc	

	*===================================================================
	Function SAPPrepararFacturasModificar() 
	*===================================================================
		* Prepara el Xml para Modificar en la Cabecera de Facturas 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		Local lcXmlFacturas 
		Local loRsCab 		as ADODB.RecordSet 
		Local loRsFacturas as ADODB.RecordSet 
		Local loFacturas	as Object 
		Local lnIdTipoComp 
		Local lnCCAnt 
		Local lnIdb, lnIdEmpresa, lnIdRegion 
		Local LCXMLAUX
		
		Local lcFiltroFacturasModificar 

		lnCCAnt = -1

		If This.IsOk 
			loRsCab 		= This.Res.GetRs("SAPCtaCteProv") 
			
			lcFiltroFacturasModificar = 'Origen =' + "'P'" 
			lcFiltroFacturasModificar = lcFiltroFacturasModificar + ' And NroSecuenciaSGC <> ' + "''" 

			loRSCab.Filter 	= lcFiltroFacturasModificar 
		EndIf 

		If This.IsOk
			loFacturas = This.CrearNuevaEnt('FacProv') 
			If This.IsOk
				lcXmlFacturas = loFacturas.CrearCursorSAPModificar() 
				If Not loFacturas.IsOk 
					This.Err.SetFrom( loFacturas.Err ) 
				EndIf
			EndIf
		EndIf 
		
		If This.IsOk
			This.XmltoRes(lcXmlFacturas) 

			If This.Res.IsTable("FacProvModificar") 
				loRsFacturas = This.Res.GetRs("FacProvModificar") 
			EndIf 
		EndIf

		*!* Modificado 21/09/2006 Log de errores de proceso		
		This.ErrorDatosActual = .F.
		This.ErrorDatosAnterior = .F.

		If This.IsOk and loRsCab.RecordCount > 0 
			loRsCab.MoveFirst 
			DO While Not loRsCab.EOF And This.IsOk
			
				If This.IsOk 
					lnIdTipoComp = Val(Left(loRsCab.Fields("NroSecuenciaSGC").Value, 2)) 
				Endif 
			
				* If InList(lnIdTipoComp, 16) 
				If InList(lnIdTipoComp, TIPOCOMP_BOLETOPAGO) 
					If This.IsOk and (loRsCab.Fields("CC").Value <> lnCCAnt or This.ErrorDatosAnterior) 
						*!* Modificado 21/09/2006 Log de errores de proceso								 
						This.ObtenerDatosCC(loRsCab.Fields("CC").Value, @lnIdb, @lnIdEmpresa, @lnIdRegion, ;
							loRsCab.Fields("NumeroSAP").Value, "P") 		 				 				 
						 
						If This.IsOk and Not This.ErrorDatosActual
							lnCCAnt = loRsCab.Fields("CC").Value 
						Endif 			
					EndIf

					*!* Modificado 21/09/2006 Log de errores de proceso
					If This.IsOk and Not This.ErrorDatosActual
						With loRsFacturas 
							.AddNew
							.Fields("Idb").Value 				= lnIdb 
							.Fields("IdMovP").Value 			= Right(loRsCab.Fields("NroSecuenciaSGC").Value, 8) 
							.Fields("NroComp").Value 			= loRsCab.Fields("NroComp").Value 
*!*								.Fields("FhGeneracion").Value 		= loRsCab.Fields("FhGeneracion").Value 
*!*								.Fields("FhImpContable").Value 		= loRsCab.Fields("FhImpContable").Value 
*!*								.Fields("FhVtoBoleto").Value 		= loRsCab.Fields("FhVto").Value 
							.Fields("FhGeneracion").Value 		= Right(loRsCab.Fields("FhGeneracion").Value ,4) + '-' + Substr(loRsCab.Fields("FhGeneracion").Value ,4,2) + '-' + Left(loRsCab.Fields("FhGeneracion").Value ,2)
							.Fields("FhImpContable").Value 		= Right(loRsCab.Fields("FhImpContable").Value,4) + '-' + Substr(loRsCab.Fields("FhImpContable").Value,4,2) + '-' + Left(loRsCab.Fields("FhImpContable").Value,2)
							.Fields("FhVtoBoleto").Value 		= Right(loRsCab.Fields("FhVto").Value,4) + '-' + Substr(loRsCab.Fields("FhVto").Value,4,2) + '-' + Left(loRsCab.Fields("FhVto").Value,2)

							*!* Modificado 22/09/2006 Log de errores de proceso
							.Fields("NumeroSAP").value			= loRsCab.Fields("NumeroSAP").Value
							
						EndWith 
					EndIf 
				EndIf
				loRsCab.MoveNext 

				*!* Modificado 21/09/2006 Log de errores de proceso
				This.ErrorDatosAnterior = This.ErrorDatosActual
				This.ErrorDatosActual = .F.
			EndDo
		EndIf

		If This.IsOk 
			loRSCab.Filter 	= '' 
		EndIf 

		loRsCab 			= null 
		loFacturas 			= null 
		loRsFacturas 		= null 
		lcXmlFacturas 		= null 
		
		lcXmlAux 			= null 

		Return Iif(This.IsOk, This.Res.Save("FacProvModificar"), null) 
	EndFunc	

	*===================================================================
	* Function t_Insertar( lcXml) 
	* Function t_Insertar( lcXmlCtaCte, lcXmlInsertar, lcXmlModificar, lcXmlMoviStock) 
* 	Function t_Insertar( lcXmlCtaCte, lcXmlInsertar, lcXmlModificar) 
	Function t_Insertar( lcXmlNotaInsertar, lcXmlComprobaTerModificar, lcXmlCtaCteInsertar, lcXmlCtaCteModificar, lcXmlNotaModificar, lcXmlFacturasModificar, lcXmlFacturasTercerosInsertar, lcXmlFacturasInsertar, lcXmlMoviStock, lcNumeroSAP) 
		* Método t para insertar el Xml de SAP en la Cuenta Corriente de Proveedores 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
			LOCAL lcXmlError, lcTagError, loRs
*!*			Local lcRet

*!*			lcRet = Null

*!*			*-- prepara datos y subentidades
*!*			If This.XmlToRes( lcXml)
*!*				This.PrepararSubEnt()
*!*			EndIf 

		*-- revalida
		If This.IsOk 
			This.Revalidar( beTipoValInse)
		EndIf 

*!*			*-- realiza la accion
*!*			If This.IsOk
*!*				*-- Según grabe en Manliba, llama a dos métodos diferentes.
*!*				If This.UsaManliba
*!*					lcRet = This.InsertarReal()
*!*					If This.IsOk
*!*						This.PostInsertarReal()
*!*					EndIf
*!*				Else
*!*					lcRet = This.Insertar()
*!*				EndIf
*!*			EndIf 

		*!* Modificado 21/09/2006 Log de errores de proceso
		If This.IsOk
			This.CrearErrorLogProceso() 
			If Not This.IsOk
				This.Err.SetFrom( This.Err )
			Endif
		EndIf

		*- Inserto Notas 
		* If This.IsOk And Not Empty(lcXmlInsertar) 
		If This.IsOk And Not Empty(lcXmlNotaInsertar) 
			* With This.CrearNuevaEnt('FacComprobaTer') 
			With This.CrearNuevaEnt('Nota') 
				*!* Modificado 22/09/2006 Log de errores de proceso		
				* .SAPInsertar(lcXmlInsertar) 
				
				.SAPInsertar(lcXmlNotaInsertar, "P") 
				If Not .IsOk
					This.Err.SetFrom( .Err )
				Endif
			EndWith
		EndIf

		*- Modifico Facturas/Notas de Servicios 
		* If This.IsOk And Not Empty(lcXmlModificar) 
		If This.IsOk And Not Empty(lcXmlComprobaTerModificar) 
			With This.CrearNuevaEnt('FacComprobaTer') 
				*!* Modificado 22/09/2006 Log de errores de proceso		
				* .SAPModificar(lcXmlModificar) 
				.SAPModificar(lcXmlComprobaTerModificar, "P") 
				If Not .IsOk
					This.Err.SetFrom( .Err )
				Endif
			EndWith
		EndIf

		*- Inserto en la CtaCteProveedor 
		If This.IsOk And Not Empty(lcXmlCtaCteInsertar) 
			With This.CrearNuevaEnt('CtaCte') 
			*!* Modificado 22/09/2006 Log de errores de proceso		
				*.i_Insertar(lcXmlCtaCteInsertar) 
				
				.SAPInsertar(lcXmlCtaCteInsertar, "P")
				If Not .IsOk
					This.Err.SetFrom( .Err )
				Endif
			EndWith
		EndIf

		*- Modifico en la CtaCteProveedor 
		If This.IsOk And Not Empty(lcXmlCtaCteModificar) 
			With This.CrearNuevaEnt('CtaCte') 
				*!* Modificado 22/09/2006 Log de errores de proceso		
				.SAPModificar(lcXmlCtaCteModificar, "P") 
				If Not .IsOk
					This.Err.SetFrom( .Err )
				Endif
			EndWith
		EndIf

		*- Modifico Notas 
		If This.IsOk And Not Empty(lcXmlNotaModificar) 
			With This.CrearNuevaEnt('Nota') 
				*!* Modificado 22/09/2006 Log de errores de proceso		
				.SAPModificar(lcXmlNotaModificar, "P") 
				If Not .IsOk
					This.Err.SetFrom( .Err )
				Endif
			EndWith
		EndIf

		*- Modifico Facturas 
		If This.IsOk And Not Empty(lcXmlFacturasModificar) 
			With This.CrearNuevaEnt('FacProv') 
				*!* Modificado 22/09/2006 Log de errores de proceso		
				.SAPModificar(lcXmlFacturasModificar, "P") 
				If Not .IsOk
					This.Err.SetFrom( .Err )
				Endif
			EndWith
		ENDIF

		*- Inserto Facturas a Terceros 
		If This.IsOk And Not Empty(lcXmlFacturasTercerosInsertar) 
			With This.CrearNuevaEnt('FacComprobaTer') 
				*!* Modificado 22/09/2006 Log de errores de proceso		
				.SAPInsertar(lcXmlFacturasTercerosInsertar, "P") 
				If Not .IsOk
					This.Err.SetFrom( .Err )
				Endif
			EndWith
		EndIf

		*- Inserto Facturas 
		If This.IsOk And Not Empty(lcXmlFacturasInsertar) 
			With This.CrearNuevaEnt('FacProv') 
				*!* Modificado 22/09/2006 Log de errores de proceso		
				.SAPInsertar(lcXmlFacturasInsertar, "P") 
				If Not .IsOk
					This.Err.SetFrom( .Err )
				Endif
			EndWith
		EndIf

	 	*- Acá va el Insertar MoviStock 
		If This.IsOk And Not Empty(lcXmlMoviStock) 
 			This.InvocarOtraAPP( , "SGL", "MoviStock", "Insertar", lcXmlMoviStock, "MoviStock") 
 			If Not This.IsOk
 				* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
				This.CargarErrorLogProceso(lcNumeroSAP, ;
										"Función = SGL.BizMoviStock.Insertar \ " + This.err.Msg, ;
										 "T", "P", null, null, null, null, 3)
				This.Err.SetFrom( This.Err, This.Err.Value)
			EndIf
		EndIf

*!*	DIEGO PIÑA - 20060927 - SE ELIMINA DEL LOG DE ENTRADA AL INSERTAR EN EL REPOSITORIO
*!*			*- Elimina el/los registro/s por NumeroSAP de SAPdXmlControlEntrada_ErrorLog si es que está/n
*!*			If This.IsOk And Not Empty(lcXmlCtaCteInsertar)
*!*				*!* Modificado 22/09/2006 Log de errores de proceso		
*!*				This.SAPEliminarCtrlErrorLog(lcXmlCtaCteInsertar, 'CtaCte', "P")
*!*				If Not This.IsOk
*!*					This.Err.SetFrom( This.Res.Err, This.Res.Err.Value)
*!*				EndIf
*!*			EndIf

*!*			*- Elimina el/los registro/s por NumeroSAP de SAPdXmlControlEntrada_ErrorLog si es que está/n 
*!*			If This.IsOk And Not Empty(lcXmlCtaCteModificar)
*!*				*!* Modificado 22/09/2006 Log de errores de proceso		
*!*				This.SAPEliminarCtrlErrorLog(lcXmlCtaCteModificar, 'CtaCteModificar', "P")
*!*				If Not This.IsOk
*!*					This.Err.SetFrom( This.Res.Err, This.Res.Err.Value)
*!*				EndIf
*!*			ENDIF
		

		**************************
		*- ELIMINA DEL REPOSITORIO
		**************************
			*- Elimina registros del repositorio
			IF This.IsOk AND NOT EMPTY(lcXmlCtaCteInsertar)
				*!* Modificado 22/09/2006 Log de errores de proceso		
				This.SAPEliminaModificaRepositorio(lcXmlCtaCteInsertar, 'CtaCte', "EliminarxProvRep", "P")
				IF NOT This.IsOk
					This.Err.SetFrom(This.Res.Err, This.Res.Err.Value)
				ENDIF
			ENDIF
			
			*- Elimina registros del repositorio
			If This.IsOk And Not EMPTY(lcXmlCtaCteModificar)
				*!* Modificado 22/09/2006 Log de errores de proceso		
				This.SAPEliminaModificaRepositorio(lcXmlCtaCteModificar, 'CtaCteModificar', "EliminarxProvRep", "P")
				If Not This.IsOk
					This.Err.SetFrom( This.Res.Err, This.Res.Err.Value)
				EndIf
			ENDIF
		**************************
		*- FIN ELIMINA DEL REPOSITORIO
		**************************
			
		lcXmlError = ''
		
		If Not This.IsOk
			loRs = This.Global.GetResource()
			loRs.ReqFormats = "DS.ADO"
			loRs.Addcursor("ErrorLogProc")
			lcXmlError = loRs.Save()

			*!* Se envia el Xml con uno o mas errores mediante el This.err.Msg, porque el InvocarT con error retorna Null
			If Not Empty(lcXmlError) and Not IsNull(lcXmlError)
				This.Err.Msg = lcXmlError
			EndIf
		EndIf
			
		loRs = Null
		
		If Used ("ErrorLogProc")
			USE in ErrorLogProc
		EndIf
		
*!*			Return lcRet
		Return lcXmlError
	EndFunc

	*===================================================================
	Function i_XmlControlInsertar(lcXml, Interfaz, Tracking_ID) 
	*===================================================================
		* Inserta el Xml de Control de SAP de la Cuenta Corriente de Proveedores en SAPdXmlControlEntrada, 
		* y graba Log de Error en SAPdXmlControlEntrada_ErrorLog 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local lcXmlControlInsertar 
		Local lcXmlControlAux 
		Local LCRESULT

		Local lcIdControl, ldFecha 

*!*			* Local ldFechaSvr 

*!*			* ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}')) 

		*!* 09/10/2006 Se modifica el Timeout de la Transacción. 
		If This.IsOk
			This.TransactionTimeout = 600
		EndIf

		*-- limpio el Cursor (SAPXmlControlCab) 
		If Used("SAPXmlControlCab") 
			Use in SAPXmlControlCab 
		EndIf 

		*-- limpio el Cursor (SAPXmlControlDet) 
		If Used("SAPXmlControlDet") 
			Use in SAPXmlControlDet 
		EndIf 

		*-- levanto el Xml de BTS a Cursores (SAPXmlControlCab y SAPXmlControlDet) 
		If This.IsOk 
			This.LeerNodo_XmlControl(lcXml) 
		EndIf 

		*-- armo el Xml con los Cursores (SAPXmlControlCab y SAPXmlControlDet) 
		If This.IsOk 
			lcXmlControlAux = This.GenerarXmlControlAux() 
		EndIf 
	
		*-- prepara datos y subentidades
		If This.IsOk 
			If This.XmlToRes( lcXmlControlAux) 
				This.PrepararSubEnt()
			EndIf 
		EndIf 

		*-- valida
		If This.IsOk 
			This.Validar( beTipoValInse)
		EndIf 

		*-- Valido que exista la Tabla en el Xml 
		If This.IsOk
			If Not This.Res.IsTable("SAPXmlControlCab") 
				This.Err.setnew( 2, "No existe la tabla SAPXmlControlCab" ) 
			Endif
		EndIf 

		*-- Valido que exista la Tabla en el Xml 
		If This.IsOk
			If Not This.Res.IsTable("SAPXmlControlDet") 
				This.Err.setnew( 2, "No existe la tabla SAPXmlControlDet" ) 
			EndIf 
		EndIf 

*!*			*-- Para recuperar el IdInterno ...
*!*			If This.IsOk And !Empty(This.CampoIdInterno)
*!*				This.ObtieneyReemplazaIdInterno()
*!*			EndIf

		*-- prepara para guardar (insercion en temp.)
		If This.IsOk 
			This.PrepGuardar( beTipoValInse)
		EndIf 

		*-- Preparar Insertar XmlControl 
		If This.IsOK
			 lcXmlControlInsertar = This.SAPPrepararXmlControl(@lcIdControl, @ldFecha) 
		EndIf 

		*-- si corresponde genera mensaje para BizTalk del evento actual
		If This.IsOk and This.AutoGenerarMsgBts
			This.GenerarMsgBtsFromTables( lcXml, "Upsert", "I")
		EndIf 

		*-- Solo si esta grabando en tablas temporales ...
		If This.IsOk And This.UsaManliba
			*-- Prepara para grabar en tablas temporales ...
			This.PrepGuardarMAN(beTipoValInse)
			*-- Llamo al insertar de detalles en Manliba ...
			If This.IsOk
				This.InsertarTmp()
			EndIf
		EndIf

		*-- Levanta el Res modificado y vuelve a realizar el SAVE ...
		*-- se hace depues de la inserrccion en manliba para poder utilizar 
		*-- PrepGuardarMAN para hacer otras modificaciones !!!
		If This.IsOk And !Empty(This.CampoIdInterno)
			This.Res.Reqformats     = 'DS.ADO'
			This.Res.ReqFormatsUpda = 'UP.ADO'
			lcXml = This.Res.Save(This.NomEntidad,'*')
		EndIf

		*-- invoca al componente transaccional y retorna
		If This.IsOk
			* lcResult = This.InvocarT("t_Insertar", lcXml) 
			lcResult = This.InvocarT("t_XmlControlInsertar", lcXmlControlInsertar, lcIdControl, ldFecha) 
		EndIf

		*-- Elimina las tablas de Manliba .... para no dejar basura aunqie triga error
		If This.UsaManliba
			This.EliminarTmp()
		EndIf

		lcXmlControlInsertar 		= null 
		lcXmlControlAux 			= null 
		lcIdControl 				= null 
		ldFecha 					= null 

		Return Iif(This.IsOk, lcResult, Null) 
	EndFunc 

	*===================================================================
	Function t_XmlControlInsertar( lcXmlControlInsertar, lcIdControl, ldFecha) 
		* Método t para insertar el Xml de Control de SAP de la Cuenta Corriente de Proveedores en SAPdXmlControlEntrada, 
		* y grabar Log de Error en SAPdXmlControlEntrada_ErrorLog 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

*!*			Local lcRet

*!*			lcRet = Null

*!*			*-- prepara datos y subentidades
*!*			If This.XmlToRes( lcXml)
*!*				This.PrepararSubEnt()
*!*			EndIf 

		*-- revalida
		If This.IsOk 
			This.Revalidar( beTipoValInse)
		EndIf 

*!*			*-- realiza la accion
*!*			If This.IsOk
*!*				*-- Según grabe en Manliba, llama a dos métodos diferentes.
*!*				If This.UsaManliba
*!*					lcRet = This.InsertarReal()
*!*					If This.IsOk
*!*						This.PostInsertarReal()
*!*					EndIf
*!*				Else
*!*					lcRet = This.Insertar()
*!*				EndIf
*!*			EndIf 

		*- Inserto XmlControl 
		If This.IsOk And Not Empty(lcXmlControlInsertar) 
			This.SAPXmlControlInsertar(lcXmlControlInsertar) 
			If Not This.IsOk 
				This.Err.SetFrom( This.Err, This.Err.Value) 
			EndIf 
		EndIf 

		*- Grabo Log de Error 
		If This.IsOk 
			This.SAPXmlControlInsertarLogError(lcIdControl, ldFecha) 
			If Not This.IsOk 
				This.Err.SetFrom( This.Err, This.Err.Value) 
			EndIf 
		EndIf 

*!*			Return lcRet
		Return Iif(This.IsOk, '', Null) 
	EndFunc

	*===================================================================
	Function SAPXmlControlInsertarLogError(lcIdControl, ldFecha) 
	*===================================================================
		* Grabo el Log de Error en SAPdXmlControlEntrada_ErrorLog 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Return This.ProcEjecutar( "InsertarLogError", lcIdControl, ldFecha) 
	EndFunc	

	*///////////////////////////////////////////////////////////////////
	*
	*	Métodos para Insertar las Ordenes de Pago generadas en SAP 
	*
	*===================================================================
	*===================================================================
	Function i_OPInsertar(lcXml, Interfaz, Tracking_ID) 
	*===================================================================
		* Inserta el Xml de SAP en las tablas de Repositorio de OP
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		LOCAL lcResult
	
		lcResult = This.ProcEjecutar( "InsertarxXMLOpRep", lcXml)
		Return Iif(This.IsOk, " " , Null)
	EndFunc

	*===================================================================
	Function i_ProcesarOP(lcParam) 
	*===================================================================
		* Procesa los comprobantes del Repositorio de OP
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local LCOLDMARK,LCOLDSETDATE,LCXMLSTRUCT1,LCXML
		*-- 26/10/2006 Configuracion del formato de fecha para que tome DD/MM/AAAA 
		*   en lugar del formato convencional con '/' Gabriel González
		
		lcOldMark    = Set('MARK')
		lcOldSetDate = SET('DATE')
		Set Mark TO '/'
	    Set Date to french  && Formato dd/mm/aa

		Local lcXmlOPInsertar, lcXmlOPAnular 
		Local lcXmlCtaCteCancelar, lcXmlCtaCteRevertirCancelar
		LOCAL lcXmlReporteDiaPago

		Local lcXmlAux 
		Local lcTablas 
		Local loResAux 	as ADODB.RecordSet 
		LOCAL loRes 	as ADODB.RecordSet
		LOCAL lxXmlStruct2, lxXmlStruct1
		Local loRsError, lcXmlError, lcXmlErrorLogProc
		Local lcXmlErrorTec, lcTagErrorTec 
		
		
		Local lcXmlErrorLogProc
		
		LOCAL lcXmlStruct3, lcXmlStruct4
		
		* Local lcXmlMoviStock 

*!*			* Local loRsSAPCtaCteCli As ADODB.RecordSet 
*!*			Local lnCC 
*!*			Local lcOrigen 

		* Local ldFechaSvr 

		* ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}')) 

*!*			*-- limpio el Cursor (SAPCtaCteProvOPCab) 
*!*			If Used("SAPCtaCteProvOPCab") 
*!*				Use in SAPCtaCteProvOPCab 
*!*			EndIf 

*!*			*-- limpio el Cursor (SAPCtaCteProvOPDet) 
*!*			If Used("SAPCtaCteProvOPDet") 
*!*				Use in SAPCtaCteProvOPDet 
*!*			EndIf 

*!*			*-- levanto el Xml de BTS a Cursores (SAPCtaCteProvOPCab y SAPCtaCteProvOPDet) 
*!*			If This.IsOk 
*!*				This.LeerNodo_OPInsertar(lcXml) 
*!*			EndIf 

*!*			*!* Agregado 02/08/2006 por Diego Piña
*!*			*!* Motivo: Se necesita la empresa en el detalle para relacionarlo con la cabecera
*!*			IF This.IsOk
*!*				loResCC = CREATEOBJECT("CRES")
*!*				loResCC.ReqFormats = 'DS.ADO'
*!*				loResCC.DefaultTableType = 'C'
*!*				LoResCC.SetTableDef (0, , ,"CC", "Idb I, CC I, IdRegion I, IdEmpresa I")
*!*				This.InvocarOtraApp( lorescc, "MNL", "CC", "ListarBocasLegal") 
*!*				loResCC = NULL
*!*			ENDIF

*!*			IF This.IsOk
*!*				*-- Agrego el campo IdEmpresa en el detalle.
*!*				SELECT a.*, b.IdEmpresa ;
*!*				FROM SAPCtaCteProvOPDet a INNER JOIN CC b ON a.cc = b.cc ;
*!*				INTO CURSOR SAPCtaCteProvOPDet ReadWrite
*!*			ENDIF
*!*			
*!*			IF This.IsOk
*!*				*-- Agrego el campo IdEmpresa en la Cabecera.
*!*				SELECT a.*, b.IdEmpresa ;
*!*				FROM SAPCtaCteProvOPCab a INNER JOIN CC b ON a.cc = b.cc ;
*!*				INTO CURSOR SAPCtaCteProvOPCab ReadWrite
*!*				
*!*				IF USED("CC")
*!*					USE IN CC
*!*				ENDIF
*!*			ENDIF
*!*			*!* Fin Agregado 02/08/2006

*!*			*-- armo el Xml con los Cursores (SAPCtaCteProvOPCab y SAPCtaCteProvOPDet) 
*!*			If This.IsOk 
*!*				If Used("SAPCtaCteProvOPCab") and Used("SAPCtaCteProvOPDet") 
*!*					lcTablas = "SAPCtaCteProvOPCab,SAPCtaCteProvOPDet" 

*!*					loResAux = This.Global.GetResource() 
*!*					loResAux.SetReqFormats( "DS.ADO" ) 
*!*					loResAux.DefaultTableType = 'R' 
*!*					loResAux.AddCursor( "SAPCtaCteProvOPCab" ) 
*!*					loResAux.AddCursor( "SAPCtaCteProvOPDet" ) 
*!*					lcXmlAux = loResAux.Save(lcTablas) 
*!*					loResAux.Reset() 
*!*					loResAux = Null 

*!*					Use in SAPCtaCteProvOPCab 
*!*					Use in SAPCtaCteProvOPDet 
*!*				Else 
*!*					If Used("SAPCtaCteProvOPDet") 
*!*						This.Err.setnew( 2, "No se pudo crear la tabla SAPCtaCteProvOPCab" ) 
*!*					Else 
*!*						If Used("SAPCtaCteProvOPCab") 
*!*							This.Err.setnew( 2, "No se pudo crear la tabla SAPCtaCteProvOPDet" ) 
*!*						Else 
*!*							This.Err.setnew( 2, "No se pudieron crear las tablas SAPCtaCteProvOPCab y SAPCtaCteProvOPDet" ) 
*!*						EndIf 
*!*					EndIf 
*!*				EndIf 
*!*			EndIf 
		
************************************************************************
* AGREGADO POR EL DESARROLLO DEL REPOSITORIO - 2006/09/14
************************************************************************
		IF THIS.ISOK
			This.Res.ReqFormats = 'TS.ATT'
			This.proclistarex("ListarxOpRep")
			This.Res.ReqFormats = 'DS.ADO'
		ENDIF
       
		IF This.IsOk
			lcXmlStruct1 = "IdEmpresa I, CC I, Codigo I, SubCodigo I, FhGeneracion c(10), FhImpContable c(10), FhVto c(10), " ;
					+ "FhAnulacion c(10), IdTipoCompDet I, NroComp c(13), NroSecuenciaSGC c(14), MontoSIMP N(17,2), " ;
					+ "Impuestos N(17,2), Origen c(1), Estado c(1), NumeroSap c(18), Usuario c(50), " ;
					+ "Terminal c(15), Ts c(24)"
			lxXmlStruct2 = "IdEmpresa I, CC I, NroComp c(13), NroCompOP c(12), NroSecuenciaSGC c(14), IdTipoCompDet I, " ;
					+ "Usuario c(50), Terminal c(15), Ts c(24), NumeroSap c(18)"

			*!* 15/01/2007 Incorporar Medios de Pago y Retenciones
			lcXmlStruct3 = "IdEmpresa I, CC I, NroCompOP c(13), IdMedioPago I, Monto N(17,2), IdEntidadFin I, " ;
							+ "IdSucursal I, NroMedioPago c(20), ALaOrden c(100), Usuario c(50), " ;
							+ "Terminal c(15), Ts c(24)"
		 
			lcXmlStruct4 = "IdEmpresa I, CC I, NroCompOP c(13), NroLegal c(50), IdImpTipo I, " ; 
							+ "MontoRetenido N(17,2), Usuario c(50), " ;
							+ "Terminal c(15), Ts c(24)"
			*!*

			With This.Global.GetResource()
				.ReqFormats = "DS.ADO"
				.DefaultTableType = 'C'
				.settabledef("SAPdRepositorioOP", , ,"SAPCtaCteProvOPCab", lcXmlStruct1)
				.settabledef("SAPdRepositorioOPDET", , ,"SAPCtaCteProvOPDet", lxXmlStruct2)

				*!* 15/01/2007 Incorporar Medios de Pago y Retenciones
				
				.settabledef("SAPdRepositorioOPMedPag", , ,"SAPCtaCteProvOPMedPag", lcXmlStruct3)
				.settabledef("SAPdRepositorioOPReten", , ,"SAPCtaCteProvOPReten", lcXmlStruct4)
				
				*!*
				
				.Load(This.Res.save())

*				lcXmlAux = .save()
			ENDWITH
			
			IF This.IsOk
				This.res.reset
			ENDIF
			
			IF This.IsOk
				With This.Global.GetResource()
					.ReqFormats = "DS.ADO"
					.DefaultTableType = 'R'
					.AddCursor("SAPCtaCteProvOPCab")
					.AddCursor("SAPCtaCteProvOPDet")

					*!* 15/01/2007 Incorporar Medios de Pago y Retenciones
					
					.AddCursor("SAPCtaCteProvOPMedPag")
					.AddCursor("SAPCtaCteProvOPReten")
					
					*!*
					
					lcXmlAux = .save()
				ENDWITH
			ENDIF	
		ENDIF
************************************************************************
* FIN AGREGADO POR EL DESARROLLO DEL REPOSITORIO - 2006/09/14
************************************************************************

		*-- prepara datos y subentidades
		If This.IsOk 
			* If This.XmlToRes( lcXml)
			If This.XmlToRes( lcXmlAux) 
				This.PrepararSubEnt()
			EndIf 
		EndIf 

		*-- valida
		If This.IsOk 
			This.Validar( beTipoValInse)
		EndIf 

		*-- Valido que exista la Tabla en el Xml 
		If This.IsOk
			* If Not This.Res.IsTable("SAPCtaCteCli") 
			* If Not This.Res.IsTable("SAPCtaCteProv") 
			If Not This.Res.IsTable("SAPCtaCteProvOPCab")
				* This.Err.setnew( , "No existe la tabla SAPCtaCteCli en el Xml enviado por SAP" )
				This.Err.setnew( 2, "No existe la tabla SAPCtaCteProvOPCab")
			EndIf 
		EndIf

		*-- Valido que exista la Tabla en el Xml 
		If This.IsOk
			If Not This.Res.IsTable("SAPCtaCteProvOPDet") 
				This.Err.setnew( 2, "No existe la tabla SAPCtaCteProvOPDet" ) 
			EndIf 
		EndIf 


		*!* 15/01/2007 Incorporar Medios de Pago y Retenciones
		*-- Valido que exista la Tabla en el Xml 
		If This.IsOk
			If Not This.Res.IsTable("SAPCtaCteProvOPMedPag") 
				This.Err.setnew( 2, "No existe la tabla SAPCtaCteProvOPMedPag" ) 
			EndIf 
		EndIf 

		*-- Valido que exista la Tabla en el Xml 
		If This.IsOk
			If Not This.Res.IsTable("SAPCtaCteProvOPReten") 
				This.Err.setnew( 2, "No existe la tabla SAPCtaCteProvOPReten" ) 
			EndIf 
		EndIf 
		*!*

*!*			*-- Para recuperar el IdInterno ...
*!*			If This.IsOk And !Empty(This.CampoIdInterno)
*!*				This.ObtieneyReemplazaIdInterno()
*!*			EndIf

		*-- prepara para guardar (insercion en temp.)
		If This.IsOk 
			This.PrepGuardar( beTipoValInse)
		EndIf 

		If This.IsOk 
			This.GenerarCursorTipoCompDet() 
		EndIf 

		*!* Modificado 21/09/2006 Log de errores de proceso					
		If This.IsOk
			This.CrearErrorLogProceso()
		EndIf

		*-- Preparar Insertar OP 
		If This.IsOK
			lcXmlOPInsertar = This.SAPPrepararPagosInsertar() 
		EndIf 

		*-- Preparar CtaCteCancelar 
		If This.IsOK
			lcXmlCtaCteCancelar = This.SAPPrepararCtaCteProvCancelar() 
		EndIf 
		
		*-- Preparar Modificar OP 
		If This.IsOK
			lcXmlOPAnular = This.SAPPrepararPagosAnular() 
		EndIf 

		*-- Preparar CtaCteRevertirCancelar 
		*-- 2006/08/15 por Diego Piña: Se modificó porque el SP espera la OP y no los comprobantes.
		If This.IsOK
			lcXmlCtaCteRevertirCancelar = This.SAPPrepararCtaCteProvRevertirCancelar() 
		EndIf 

		*-- 2008/09/19 por Diego Piña: Se agrega para el reporte de día de Pago
		*-- Preparar Insertar Comps x SS
	
		If This.IsOK
			lcXmlReporteDiaPago = This.RPTDiaPago()
		EndIf 

		IF This.IsOk
			*-- 2008/09/22 por Diego Piña: Se agrega para el reporte de día de Pago (RDP)
			*-- Se envía el xml de RDP para validar la consistencia con las OP que ingresarán.
			This.ValidarConsistenciaOP(@lcXmlOPInsertar, @lcXmlCtaCteCancelar, @lcXmlOPAnular, @lcXmlCtaCteRevertirCancelar, @lcXmlReporteDiaPago)
		EndIf
		
		*-- si corresponde genera mensaje para BizTalk del evento actual
		If This.IsOk and This.AutoGenerarMsgBts
			This.GenerarMsgBtsFromTables( lcXml, "Upsert", "I")
		EndIf 

		*-- Solo si esta grabando en tablas temporales ...
		If This.IsOk And This.UsaManliba
			*-- Prepara para grabar en tablas temporales ...
			This.PrepGuardarMAN(beTipoValInse)
			*-- Llamo al insertar de detalles en Manliba ...
			If This.IsOk
				This.InsertarTmp()
			EndIf
		EndIf

		*-- Levanta el Res modificado y vuelve a realizar el SAVE ...
		*-- se hace depues de la inserrccion en manliba para poder utilizar 
		*-- PrepGuardarMAN para hacer otras modificaciones !!!
		If This.IsOk And !Empty(This.CampoIdInterno)
			This.Res.Reqformats     = 'DS.ADO'
			This.Res.ReqFormatsUpda = 'UP.ADO'
			lcXml = This.Res.Save(This.NomEntidad,'*')
		EndIf

		*-- invoca al componente transaccional y retorna
		If This.IsOk
			*lcResult = This.InvocarT("t_OPInsertar", lcXmlOPInsertar, lcXmlCtaCteCancelar, lcXmlOPAnular, lcXmlCtaCteRevertirCancelar) 
			*lcXmlError = This.InvocarT("t_OPInsertar", lcXmlOPInsertar, lcXmlCtaCteCancelar, lcXmlOPAnular, lcXmlCtaCteRevertirCancelar) 
		
			*-- Diego Piña (22/09/08): Se agrega el XML de Reporte Día Pago
			*!* Se realiza la transacción de a un comprobante
			lcXmlErrorLogProc = This.CicloTransaccionOP (lcXmlOPInsertar, lcXmlCtaCteCancelar, lcXmlOPAnular, lcXmlCtaCteRevertirCancelar, lcXmlReporteDiaPago)
		EndIf
				
		*-- Elimina las tablas de Manliba .... para no dejar basura aunqie triga error
		If This.UsaManliba
			This.EliminarTmp()
		EndIf
		
		*!* Modificado 25/09/2006 Log de errores de proceso	
		*!* Se Invoca siempre sin controlar error
		If Not Empty(lcXmlErrorLogProc)
			This.InsertarLogError(lcXmlErrorLogProc, "ErrorLogProc")
		EndIf

		*!* Eliminar del repositorio todos los comprobantes que tuvieron error de datos	
		IF This.IsOk
			SELECT NumeroSAP from ErrorLogProc ;
			WHERE TipoError = 'D' INTO CURSOR ErrTecnicos
			
			With This.Global.GetResource()
				.ReqFormats = "DS.ADO"
				.DefaultTableType = 'R'
				.AddCursor("ErrTecnicos")
				lcXmlErrorTec = .save()
				lcTagErrorTec = "ErrTecnicos"
			ENDWITH
		ENDIF			
		
		*- Elimina registros del repositorio
		IF This.IsOk AND Not EMPTY(lcXmlErrorTec)
			This.SAPEliminaModificaRepositorio(lcXmlErrorTec, lcTagErrorTec, "EliminarxOPRep", "O")
			IF NOT This.IsOk
				This.Err.SetFrom(This.Res.Err, This.Res.Err.Value)
			ENDIF
		EndIf
		
		**************************
		*- UPDATE PROCESANDO
		**************************
			IF This.IsOk AND NOT EMPTY(lcXmlAux)
				This.SAPEliminaModificaRepositorio(lcXmlAux, 'SAPCtaCteProvOPCab', "ModificarxOpRep", "O")
				IF NOT This.IsOk
					This.Err.SetFrom(This.Res.Err, This.Res.Err.Value)
				ENDIF
			ENDIF
		**************************
		*- FIN UPDATE PROCESANDO
		**************************

		If Used("TipoCompDet") 
			Use In TipoCompDet 
		EndIf 
		
		If Used("ErrorLogProc")
			USE in ErrorLogProc
		EndIf
		
		If Used("ErrTecnicos")
			USE in ErrTecnicos
		EndIf

		lcXmlOPInsertar 				= null 
		lcXmlCtaCteCancelar 			= null 
		lcXmlOPAnular 					= null 
		lcXmlCtaCteRevertirCancelar 	= null 
		
		lcXmlAux 						= null 
		lcTablas 						= null 
		
		loRsError						= null
		lcXmlError						= null
		lcXmlErrorLogProc				= null
		lcXmlErrorTec					= null
		
		lcXmlErrorLogProc 			= null

		Set MARK TO &lcOldMark.
		Set DATE TO &lcOldSetDate.

		
		Return Iif(This.IsOk, '', Null) 
	EndFunc

	*===================================================================
	Function CicloTransaccionOP (lcXmlOPInsertar, lcXmlCtaCteCancelar, lcXmlOPAnular, lcXmlCtaCteRevertirCancelar, lcXmlReporteDiaPago)
	*===================================================================
	* (22/09/2008) 	Modificado por Diego Piña: Se agrega XML del Reporte de Día de Pago.
	*				Donde se modificó se pone la referencia "RDP"
	*-----------------------------------------------------------------------------
		Local loRsTodos as adodb.Recordset, loRsOPInsertar as ADODB.Recordset
		Local loRsCtaCte as ADODB.Recordset, loRsCtaCteCancel as ADODB.Recordset, loRsOPAnular as ADODB.Recordset
		Local loRsCtaCteRevertirCancelar as ADODB.Recordset
		Local loRsRPTDiaPagoCAB as adodb.Recordset, loRsRPTDiaPagoDET as ADODB.Recordset && RDP

		Local lcFilter, lcXmlError, loRsError
		
		Local lcXmlOPInsertar_Aux, lcXmlCtaCteCancelar_Aux, lcXmlOPAnular_Aux, lcXmlCtaCteRevertirCancelar_Aux, lcXmlReporteDiaPago_Aux && RDP

		Local loResTodos, lcXmlTodos
		
		Local lcXmlRet
		
		Local loRsOPDet, loRsOPMedPag, loRsOPReten, lcFiltroDet  
		
		LOCAL lcNumeroSAP 

		*-----------------------------------------------------------------------------
		*-- CREO LOS RSETS DE TODOS LOS XML.
		*-----------------------------------------------------------------------------
			With This.Global.GetResource()
				.Reqformats = "DS.ADO"
				.Defaulttabletype = "R"
				.Load (lcXmlOPInsertar)
				.Load (lcXmlCtaCteCancelar)
				.Load (lcXmlOPAnular)
				.Load (lcXmlCtaCteRevertirCancelar)
				.Load (lcXmlReporteDiaPago) && RDP
				
				If This.IsOk
					loRsOPInsertar 				= .GetRs("OPInsertar")
					loRsCtaCte 					= .GetRs("CtaCte") 
					loRsCtaCteCancel 			= .GetRs("CtaCteCancel") 
					loRsOPAnular 				= .GetRs("OPAnular")
					loRsCtaCteRevertirCancelar 	= .GetRs("CtaCteRevertirCancelar")
					loRsRPTDiaPagoCAB 			= .GetRs("RPTDiaPagoCAB") && RDP
					loRsRPTDiaPagoDET 			= .GetRs("RPTDiaPagoDET") && RDP
				EndIf
			EndWith 
		*-----------------------------------------------------------------------------
		
		*-----------------------------------------------------------------------------
		*-- CREO UN RSET EN EL CLUA ESTÁN TODOS LOS NROSAP QUE SE VAN A TRANSACCIONAR.
		*-----------------------------------------------------------------------------
			If This.IsOk

				Create Cursor Todos (numerosap C(18))

				With This.Global.GetResource()
					.SetReqFormats("DS.ADO")
					.AddCursor ("Todos", "Todos")
					lcXmlTodos = .Save()
				EndWith 

				loResTodos = This.Global.GetResource()
				loResTodos.SetReqFormats("DS.ADO")
				loResTodos.Defaulttabletype = "R"
				loResTodos.Load(lcXmlTodos)
				
				loRsTodos = loResTodos.GetRs("Todos")
 
				If This.IsOK and loResTodos.IsTable("Todos")
					
					If loRsOPInsertar.RecordCount > 0
						loRsOPInsertar.MoveFirst 					
						DO While This.IsOk and Not loRsOPInsertar.EOF 
							loRsTodos.addnew
							loRsTodos.Fields("numerosap").Value = loRsOPInsertar.Fields("numerosap").Value 
							loRsOPInsertar.MoveNext 
						EndDo
					EndIf
					
					If This.IsOk 
						If loRsOPAnular.RecordCount > 0
							loRsOPAnular.MoveFirst 					
							DO While This.IsOk and Not loRsOPAnular.EOF 
								loRsTodos.addnew
								loRsTodos.Fields("numerosap").Value = loRsOPAnular.Fields("numerosap").Value 
								loRsOPAnular.MoveNext 
							EndDo
						EndIf
					EndIf									
				EndIf
					
				USE in Todos
			EndIf
		*-----------------------------------------------------------------------------
		
		If This.IsOk
			*!* Modificado 18/09/2006 Log de errores de proceso					
			loRsError = This.Global.GetResource()
			loRsError.defaulttabletype = "C"
			loRsError.AddCursor("ErrorLogProc")
		EndIf
	
		lcXmlOPInsertar_Aux 			= ''
		lcXmlCtaCteCancelar_Aux 		= ''
		lcXmlOPAnular_Aux 				= ''
		lcXmlCtaCteRevertirCancelar_Aux	= ''
		lcXmlReporteDiaPago_Aux 		= '' && RDP
	
		If This.IsOk and loRsTodos.RecordCount > 0
			loRsTodos.MoveFirst
			DO While Not loRsTodos.EOF
			
				lcNumeroSAP = loRsTodos.Fields("NumeroSAP").Value
								
				lcFilter = "NumeroSAP = '"  + lcNumeroSAP + "'"
				
				loRsOPInsertar.Filter = lcFilter
				loRsCtaCte.Filter = lcFilter
				loRsCtaCteCancel.Filter = lcFilter
				loRsOPAnular.Filter 				= lcFilter
				loRsCtaCteRevertirCancelar.Filter	= lcFilter
				loRsRPTDiaPagoCAB.Filter 			= lcFilter && RDP
				loRsRPTDiaPagoDET.Filter 			= lcFilter && RDP
							
				If This.IsOk
					
					If loRsCtaCteCancel.RecordCount > 0 and loRsCtaCteCancel.RecordCount > 0 and ;
						loRsOPInsertar.RecordCount > 0 
						*!* OPInsertar

						*!* Modificado el 19/01/2007 para incorporar detalles de Comprobantes, Medios de Pago y Retenciones
						If This.IsOk and loRsOPInsertar.RecordCount = 1
							If This.Res.IsTable("OPDetInsertar") 
								loRsOPDet = This.Res.GetRs("OPDetInsertar") 
							EndIf 
							If This.Res.IsTable("OPMedPagInsertar") 
								loRsOPMedPag = This.Res.GetRs("OPMedPagInsertar") 
							EndIf 
							If This.Res.IsTable("OPRetenInsertar") 
								loRsOPReten = This.Res.GetRs("OPRetenInsertar") 
							EndIf 

							lcFiltroDet = "Idb = " + Alltrim(Str(loRsOPInsertar.Fields("Idb").Value)) + ;
											" and IdPago = " + Alltrim(Str(loRsOPInsertar.Fields("IdPago").Value))
						
							loRsOPDet.Filter = "IdbOP = " + Alltrim(Str(loRsOPInsertar.Fields("Idb").Value)) + ;
											" and IdPago = " + Alltrim(Str(loRsOPInsertar.Fields("IdPago").Value))
							loRsOPMedPag.Filter = lcFiltroDet 
							loRsOPReten.Filter = lcFiltroDet 
						Else 
							* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
							This.CargarErrorLogProceso (lcNumeroSAP, ;
								"No puede haber más de una OP con el mismo Numero SAP", "D", "O", ;
								null, null, null, null, 12)
						EndIf
						
						With This.Global.GetResource()
							.Reqformats = "DS.ADO"
							.Defaulttabletype = "R"
							.Addrs(loRsOPInsertar, "OPInsertar")
							*!* Modificado el 19/01/2007 para incorporar detalles de Comprobantes, Medios de Pago y Retenciones
							.Addrs(loRsOPDet, "OPDetInsertar")
							.Addrs(loRsOPMedPag, "OPMedPagInsertar")
							.Addrs(loRsOPReten, "OPRetenInsertar")							
							lcXmlOPInsertar_Aux = .Save()
							*!* lcXmlOPInsertar_Aux = .Save("OPInsertar")
						EndWith
					EndIf

					If loRsCtaCteCancel.RecordCount > 0 and loRsCtaCteCancel.RecordCount > 0 and ;
						loRsOPInsertar.RecordCount > 0 
						*!* CtaCteCancelar
						With This.Global.GetResource()
							.Reqformats = "DS.ADO"
							.Defaulttabletype = "R"
							.Addrs(loRsCtaCte, "CtaCte")
							.Addrs(loRsCtaCteCancel, "CtaCteCancel")						
							lcXmlCtaCteCancelar_Aux = .Save("CtaCte,CtaCteCancel")
						EndWith
					EndIf

					If loRsOPAnular.RecordCount > 0 and loRsCtaCteRevertirCancelar.RecordCount > 0
						*!* OPAnular
						With This.Global.GetResource()
							.Reqformats = "DS.ADO"
							.Defaulttabletype = "R"
							.Addrs(loRsOPAnular, "OPAnular")
							lcXmlOPAnular_Aux = .Save("OPAnular")
						EndWith
					ENDIF
					
					If loRsOPAnular.RecordCount > 0 and loRsCtaCteRevertirCancelar.RecordCount > 0
						*!* CtaCteRevertirCancelar
						loRsCtaCteRevertirCancelar.UpdateBatch 
						With This.Global.GetResource()
							.Reqformats = "DS.ADO"
							.Addrs(loRsCtaCteRevertirCancelar, "CtaCteRevertirCancelar")
							lcXmlCtaCteRevertirCancelar_Aux = .Save("CtaCteRevertirCancelar")
						EndWith
					EndIf

					*-- RDP
					If loRsRPTDiaPagoCAB.RecordCount > 0 and loRsRPTDiaPagoDET.RecordCount > 0
						*!* RPTDiaPagoCAB y RPTDiaPagoDET
						loRsRPTDiaPagoCAB.UpdateBatch 
						loRsRPTDiaPagoDET.UpdateBatch 
						With This.Global.GetResource()
							.Reqformats = "TS.ATT"
							.Defaulttabletype = "R"
							.Addrs(loRsRPTDiaPagoCAB, "RPTDiaPagoCAB")
							.Addrs(loRsRPTDiaPagoDET, "RPTDiaPagoDET")
							lcXmlReporteDiaPago_Aux = .Save()
						EndWith
					ENDIF
					
				EndIf
				
				lcXmlError = ''
				
				*-- invoca al componente transaccional y retorna
				If This.IsOk			
					lcXmlError = This.InvocarT("t_OPInsertar", lcNumeroSAP, lcXmlOPInsertar_Aux, lcXmlCtaCteCancelar_Aux, ;
									lcXmlOPAnular_Aux, lcXmlCtaCteRevertirCancelar_Aux, lcXmlReporteDiaPago_Aux) && RDP
				EndIf
				
				*!* Se envia el Xml con uno o mas errores mediante el This.err.Msg, porque el InvocarT con error retorna Null
				*If Not Empty(lcXmlError) and Not IsNull(lcXmlError)
				If Not This.IsOk and Not Empty (This.err.Msg)
					loRsError.Load(This.err.Msg, .T.)
				EndIf
								
				loRsTodos.MoveNext
					
				lcFilter = ""

				loRsOPInsertar.Filter 				= lcFilter
				loRsCtaCte.Filter 					= lcFilter
				loRsCtaCteCancel.Filter 			= lcFilter
				loRsOPAnular.Filter 				= lcFilter
				loRsCtaCteRevertirCancelar.Filter	= lcFilter
				loRsRPTDiaPagoCAB.Filter 			= lcFilter
				loRsRPTDiaPagoDET.Filter 			= lcFilter

				*!* Modificado el 19/01/2007 para incorporar detalles de Comprobantes, Medios de Pago y Retenciones				
				If Vartype(loRsOPDet) = "O"
					loRsOPDet.Filter = lcFilter
				EndIf
				If Vartype(loRsOPMedPag) = "O"
					loRsOPMedPag.Filter = lcFilter
				EndIf
				If Vartype(loRsOPReten) = "O"
					loRsOPReten.Filter = lcFilter
				EndIf
				
				lcXmlOPInsertar_Aux 			= ''
				lcXmlCtaCteCancelar_Aux 		= ''
				lcXmlOPAnular_Aux 				= ''
				lcXmlCtaCteRevertirCancelar_Aux	= ''
				lcXmlReporteDiaPago_Aux 		= ''
				
				*!* Se resetea el error para que siga con el próximo
				This.err.Reset
			EndDo
		EndIF		
		
		lcXmlRet = ''
		
		If loRsError.IsTable("ErrorLogProc")
			loRsError.ReqFormats = "TS.ATT"
			lcXmlRet = loRsError.Save("ErrorLogProc")
		EndIf
	
		loRsTodos 						= null
		loRsOPInsertar 					= null
		loRsCtaCte 						= null
		loRsCtaCteCancel 				= null 
		loRsOPAnular 					= null
		loRsCtaCteRevertirCancelar 		= null
		lcFilter 						= null
		lcXmlError 						= null
		loRsError 						= null
		lcXmlOPInsertar_Aux 			= null
		lcXmlCtaCteCancelar_Aux 		= null
		lcXmlOPAnular_Aux 				= null
		lcXmlCtaCteRevertirCancelar_Aux	= null
		lcXmlReporteDiaPago_Aux			= null
		loResTodos 						= null
		lcXmlTodos 						= null
		loRsRPTDiaPagoCAB 				= null
		loRsRPTDiaPagoDET 				= null
				
		Return Iif(This.IsOk, lcXmlRet, null)
			
	EndFunc	
	*===================================================================

	*===================================================================
	Function LeerNodo_OPInsertar(lcXml) 
	*===================================================================
		* Busca el nodo indicado dentro del Xml, y lo convierte en cursor mediante la función XmlToCursor 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	
		*-- parsea el XML a un DOM (no genera tablas ni RS)
		If not This.Res.LoadAny( lcXml) 
			This.Err.SetFrom( This.Res.Err, This.Res.Err.Value)
		EndIf 

		*-- genera cursor/es por cada tabla contenida en el XML
		If This.IsOk
			If not This.Res.NodeToCursor("//cabecera", "SAPCtaCteProvOPCab",; 
				"Schemas\SAPCtaCteProv_OPInsertar_Cab.xsd") 
					This.Err.SetFrom( This.Res.Err, This.Res.Err.Value)
			EndIf 
		EndIf 

		*-- genera cursor/es por cada tabla contenida en el XML
		If This.IsOk
			If not This.Res.NodeToCursor("//detalle", "SAPCtaCteProvOPDet",; 
				"Schemas\SAPCtaCteProv_OPInsertar_Det.xsd") 
					This.Err.SetFrom( This.Res.Err, This.Res.Err.Value)
			EndIf 
		EndIf 

 		Return Iif(This.IsOk, '', null ) 
	EndFunc 

	*===================================================================
	Function SAPPrepararPagosInsertar() 
	*===================================================================
		* Preprara el Xml de la Cabecera de OP 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		Local lcXmlOP 
		Local loRsCab 		as ADODB.RecordSet 
		Local loRsOP as ADODB.RecordSet 
		Local lnIdPago 
		Local lnIdTipoComp 
		Local lnCCAnt, lnCodigoAnt 
		Local lnIdb, lnIdEmpresa, lnIdRegion, lnIdP 
		Local loRsDet as ADODB.RecordSet, loRsDetMedPag as ADODB.RecordSet, loRsDetReten as ADODB.RecordSet 
		Local loRsOPDet as ADODB.RecordSet, loRsOPMedPag as ADODB.RecordSet, loRsOPReten as ADODB.RecordSet
		Local lcFiltroDet, lnIdTipoCompOPDet, lnCCCompOPDetAnt, lnIdbOPDet, lnIdMovOPDet, lnIdEmpresaOPDet
		Local lnContadorMedioPago, lnIdTipoCompDetReten, lnIdRet, lberrorsecuenciaOP
		Local loResOP, lcXmlOPRetorno
		Local LNCCCOMPSAPOPDETANT
		LOCAL lnIdbOPSGCDet
		
		lnCCAnt = -1 
		lnCodigoAnt = -1 
		lnCCCompSAPOPDetAnt = -1
		lnCCCompOPDetAnt = -1

		If This.IsOk 
			loRsCab 		= This.Res.GetRs("SAPCtaCteProvOPCab") 
			loRSCab.Filter 	= 'Estado =' + "'A'" 
	
			*!* Modificado el 17/01/2007 para incorporar detalles de Comprobantes, Medios de Pago y Retenciones	
			loRsDet			= This.Res.GetRs("SAPCtaCteProvOPDet") 
			loRsDetMedPag	= This.Res.GetRs("SAPCtaCteProvOPMedPag") 
			loRsDetReten	= This.Res.GetRs("SAPCtaCteProvOPReten") 
		
		EndIf 
		
		If This.IsOk
			*!* Modificado el 16/01/2007 para incorporar detalles de Comprobantes, Medios de Pago y Retenciones
			lcXmlOP = This.InvocarOtraApp( , "PAG", "OP", "CrearCursorSAPInsertar" ) 
		EndIf 
		
		If This.IsOk
			This.XmltoRes(lcXmlOP) 

			If This.Res.IsTable("OPInsertar") 
				loRsOP = This.Res.GetRs("OPInsertar") 
			EndIf 
			
			*!* Modificado el 17/01/2007 para incorporar detalles de Comprobantes, Medios de Pago y Retenciones
			If This.Res.IsTable("OPDetInsertar") 
				loRsOPDet = This.Res.GetRs("OPDetInsertar") 
			EndIf 

			If This.Res.IsTable("OPMedPagInsertar") 
				loRsOPMedPag = This.Res.GetRs("OPMedPagInsertar") 
			EndIf 

			If This.Res.IsTable("OPRetenInsertar") 
				loRsOPReten = This.Res.GetRs("OPRetenInsertar") 
			EndIf 
			
		EndIf

		*!* Modificado 23/09/2006 Log de errores de proceso		
		This.ErrorDatosActual = .F.
		This.ErrorDatosAnterior = .F.

		If This.IsOk and loRsCab.RecordCount > 0 
			loRsCab.MoveFirst 
			DO While Not loRsCab.EOF And This.IsOk
			
				If This.IsOk 
					*!* Modificado 23/09/2006 Log de errores de proceso	
					lnIdTipoComp = This.ObtenerIdTipoComp(loRsCab.Fields("IdTipoCompDet").Value, ; 
									loRsCab.Fields("NumeroSAP").Value, "O") 
				Endif 
			
				* If InList(lnIdTipoComp, 40) 
				If InList(lnIdTipoComp, TIPOCOMP_OP) 

					* Obtengo el Idb a partir del CC 
					*!* Modificado 24/09/2006 Log de errores de proceso		
					If This.IsOk and (loRsCab.Fields("CC").Value <> lnCCAnt or This.ErrorDatosAnterior) 
						This.ObtenerDatosCC(loRsCab.Fields("CC").Value, @lnIdb, @lnIdEmpresa, @lnIdRegion, ;
												loRsCab.Fields("NumeroSAP").Value, "O")   
						If This.IsOk and Not This.ErrorDatosActual
							lnCCAnt = loRsCab.Fields("CC").Value 
						Endif 
					EndIf

					* Obtengo el Idp a partir del NroProveedor 
					*!* Modificado 24/09/2006 Log de errores de proceso		
					If This.IsOk and ((loRsCab.Fields("Codigo").Value <> lnCodigoAnt or This.ErrorDatosAnterior))						
						lnIdP = This.ObtenerIdProveedor(loRsCab.Fields("Codigo").Value, ;
									loRsCab.Fields("NumeroSAP").Value, "O") 
						If This.IsOk and Not This.ErrorDatosActual
							lnCodigoAnt = loRsCab.Fields("Codigo").Value 
						EndIf 
					EndIf

					*!* Modificado 24/09/2006 Log de errores de proceso		
					If This.IsOk and Not This.ErrorDatosActual
						lnIdPago = This.InvocarOtraApp( , "PAG", "Contador", "ObtenerIdPago", lnIdb) 
						If Not This.IsOk
							*!* Modificado 24/09/2006 Log de errores de proceso	
							* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
							This.ErrorDatosActual = .T.
							This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, ;
								"Función = SAPPrepararPagosInsertar.ObtenerIdPago / " + This.Err.Msg, "T", "O", null, null, null, null, 3)
							This.Err.SetFrom( This.Err, This.Err.Value)	
						Else 
							lnIdPago = Iif (Vartype(lnIdPago) = 'N',lnIdPago, Val(lnIdPago))
						EndIf
					EndIf 

					*!* Modificado el 17/01/2007 para incorporar detalles de Comprobantes, Medios de Pago y Retenciones
					If This.IsOk and Not This.ErrorDatosActual
						lcFiltroDet = "IdEmpresa = " + Alltrim(Str(loRsCab.Fields("IdEmpresa").Value)) ;
										+ " and NroCompOP = " + Alltrim(loRsCab.Fields("NroComp").Value)
						
						loRsDet.Filter = lcFiltroDet 
						loRsDetMedPag.Filter = lcFiltroDet 
						loRsDetReten.Filter = lcFiltroDet 
					EndIf
										
					** Detalle de Comprobantes
					If This.IsOk and loRsDet.RecordCount > 0 
						loRsDet.MoveFirst 
						DO While Not loRsDet.EOF And This.IsOk			
							If loRsDet.Fields("IdTipoCompDet").Value = 0 && Comprobante SGC 
									lnIdTipoCompOPDet = Val(Left(loRsDet.Fields("NroSecuenciaSGC").Value, 2)) 
					
									If This.IsOk and (Val(Substr(loRsDet.Fields("NroSecuenciaSGC").Value, 3, 4)) <> lnCCCompOPDetAnt or This.ErrorDatosAnterior) 
										* Modificado el 22/02/2007 se incorpora NumeroSAP del comprobante
										lnIdbOPSGCDet			= This.ObtenerIdb(Val(Substr(loRsDet.Fields("NroSecuenciaSGC").Value, 3, 4)),;									
																loRsCab.Fields("NumeroSAP").Value, "O", loRsDet.Fields("NumeroSAP").Value) 																
										If This.IsOk and Not This.ErrorDatosActual
											lnCCCompOPDetAnt = Val(Substr(loRsDet.Fields("NroSecuenciaSGC").Value, 3, 4)) 
										EndIf 
									EndIf 

									If This.IsOk 
										lnIdMovOPDet 		= Val(Right(loRsDet.Fields("NroSecuenciaSGC").Value, 8)) 
									EndIf 
							Else && Comprobante SAP 
								If This.IsOk 
									* Modificado el 22/02/2007 se incorpora NumeroSAP del comprobante
									lnIdTipoCompOPDet 	= This.ObtenerIdTipoComp(loRsDet.Fields("IdTipoCompDet").Value, ; 
															loRsCab.Fields("NumeroSAP").Value, "O", loRsDet.Fields("NumeroSAP").Value) 		
								EndIf 

								If This.IsOk and (Val(Left(loRsDet.Fields("NroComp").Value, 4)) <> lnCCCompSAPOPDetAnt or This.ErrorDatosAnterior) 
									lnIdEmpresaOPDet	= loRsDet.Fields("IdEmpresa").Value
									If This.IsOk and Not This.ErrorDatosActual
										lnCCCompSAPOPDetAnt = Val(Left(loRsDet.Fields("NroComp").Value, 4)) 
									EndIf 
								EndIf 
	
								If This.IsOk 
									*!* Modificado 25/09/2006 Log de errores de proceso									
									* Modificado el 22/02/2007 se incorpora NumeroSAP del comprobante
									This.ObtenerSecuenciaCompCtaCte(lnIdTipoCompOPDet, lnIdEmpresaOPDet, loRsDet.Fields("NroComp").Value, lnIdP, @lnIdbOPDet, @lnIdMovOPDet, ;
																		loRsCab.Fields("NumeroSAP").Value, "O", loRsDet.Fields("NumeroSAP").Value)
								EndIf 
							EndIf 				
					
							If This.IsOk and Not This.ErrorDatosActual
								With loRsOPDet
									.AddNew
									.Fields("IdbOP").Value = lnIdb 
									.Fields("IdPago").Value = lnIdPago 
									.Fields("IdTipoComp").Value = lnIdTipoCompOPDet
									.Fields("Idb").Value = IIF(loRsDet.Fields("IdTipoCompDet").Value > 0, lnIdbOPDet, lnIdbOPSGCDet)
									.Fields("IdMov").Value = lnIdMovOPDet 
									.Fields("Monto").Value = 0 && Se usa el de la Cuenta Corriente
								EndWith
							EndIf	
							
							loRsDet.MoveNext 
						EndDo
					Else
						If This.IsOk and loRsDet.RecordCount = 0 
								This.ErrorDatosActual = .T.
								* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
								This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, ;
															"La OP no tiene detalle de comprobantes", "D", "O", ;
															null, null, null, null, 13)
						EndIf
					EndIf
					
					** Detalle de Medios de Pago
					If This.IsOk and loRsDetMedPag.RecordCount > 0 
						loRsDetMedPag.MoveFirst 
						
						lnContadorMedioPago = 0
						
						DO While Not loRsDetMedPag.EOF And This.IsOk	
							
							lnContadorMedioPago = lnContadorMedioPago + 1
							
							If This.IsOk and Empty(loRsDetMedPag.Fields("IdMedioPago").Value)
								This.ErrorDatosActual = .T.
								* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
								This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, ;
															"El IdMedioPago no puede estar vacío", "D", "O", null, null, null, null, 14)
							EndIf
							If This.IsOk and Empty(loRsDetMedPag.Fields("IdEntidadFin").Value)
								This.ErrorDatosActual = .T.
								* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
								This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, ;
															"El IdEntidadFin no puede estar vacío", "D", "O", null, null, null, null, 15)									
							EndIf
*!*								If This.IsOk and Empty(loRsDetMedPag.Fields("NroMedioPago").Value)
*!*									This.ErrorDatosActual = .T.
*!*									This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, ;
*!*																"El NroMedioPago no puede estar vacío", "D", "O")									
*!*								EndIf
							If This.IsOk and Empty(loRsDetMedPag.Fields("Monto").Value)
								This.ErrorDatosActual = .T.
								* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
								This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, ;
															"El Monto no puede estar vacío", "D", "O", null, null, null, null, 16)									
							EndIf
							
							If This.IsOk and Not This.ErrorDatosActual
								With loRsOPMedPag
									.AddNew
									.Fields("Idb").Value = lnIdb 
									.Fields("IdPago").Value = lnIdPago 
									.Fields("IdMedioPagoEnOP").Value = lnContadorMedioPago
									.Fields("IdEmpresa").Value = lnIdEmpresa 
									.Fields("IdRegion").Value = lnIdRegion 
									.Fields("IdMedioPago").Value = loRsDetMedPag.Fields("IdMedioPago").Value
									.Fields("Porcentaje").Value = 0 && No se utiliza
									.Fields("Importe").Value = loRsDetMedPag.Fields("Monto").Value
									.Fields("ImporteNac").Value = loRsDetMedPag.Fields("Monto").Value
									.Fields("IdEntidadFin").Value = loRsDetMedPag.Fields("IdEntidadFin").Value
									.Fields("IdSucursal").Value = loRsDetMedPag.Fields("IdSucursal").Value
									.Fields("Estado").Value = 'A' && Asignado a Banco 
									.Fields("AcumulaRedondeo").Value = 'N'
									.Fields("NroMedioPago").Value = loRsDetMedPag.Fields("NroMedioPago").Value
									.Fields("FhGeneracion").Value = Right(loRsCab.Fields("FhGeneracion").Value,4) + '-' ;
											+ Substr(loRsCab.Fields("FhGeneracion").Value,4,2) + '-' ;
											+ Left(loRsCab.Fields("FhGeneracion").Value,2)
									.Fields("FhVencimiento").Value = Right(loRsCab.Fields("FhVto").Value,4) + '-' ;
											+ Substr(loRsCab.Fields("FhVto").Value,4,2) + '-' ;
											+ Left(loRsCab.Fields("FhVto").Value,2)
									.Fields("FhPago").Value = Right(loRsCab.Fields("FhImpContable").Value,4) + '-' ;
											+ Substr(loRsCab.Fields("FhImpContable").Value,4,2) + '-' ;
											+ Left(loRsCab.Fields("FhImpContable").Value,2)
									.Fields("AlaOrden").Value = loRsDetMedPag.Fields("AlaOrden").Value
									.Fields("InformaOE").Value = 'N'
								EndWith
							EndIf
								
							loRsDetMedPag.MoveNext 
						EndDo
					Else
						If This.IsOk and loRsDetMedPag.RecordCount = 0 
								This.ErrorDatosActual = .T.
								* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
								This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, ;
															"La OP no tiene detalle de medios de pago", "D", "O", null, null, null, null, 17)
						EndIf
					EndIf	

					** Detalle de Retenciones
					If This.IsOk and loRsDetReten.RecordCount > 0 
						loRsDetReten.MoveFirst 
						DO While Not loRsDetReten.EOF And This.IsOk	
							
							If This.IsOk and Empty(loRsDetReten.Fields("NroLegal").Value)
								This.ErrorDatosActual = .T.
								* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
								This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, ;
															"El NroLegal no puede estar vacío", "D", "O", ;
															null, null, null, null, 18)
							EndIf
							If This.IsOk and Empty(loRsDetReten.Fields("IdImpTipo").Value)
								This.ErrorDatosActual = .T.
								* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
								This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, ;
															"El IdImpTipo no puede estar vacío", "D", "O", ;
															null, null, null, null, 19)
							EndIf
							If This.IsOk and Empty(loRsDetReten.Fields("MontoRetenido").Value)
								This.ErrorDatosActual = .T.
								* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
								This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, ;
															"El MontoRetenido no puede estar vacío", "D", "O", ;
															null, null, null, null, 20)									
							EndIf
							If This.IsOk and Not Empty(loRsDetReten.Fields("IdImpTipo").Value)
								lnIdTipoCompDetReten = This.InvocarOtraApp( , "PAG", "InterfaceImpuesto", ;
														"ObtenerIdTipoCompDetxIdImpTipo", ;
														loRsDetReten.Fields("IdImpTipo").Value)
								
								If This.IsOk and Empty(lnIdTipoCompDetReten)
									This.ErrorDatosActual = .T.
									* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
									This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, ;
																"No existe el IdTipoCompDet para el IdImpTipo: " + ;
																Alltrim (Str(loRsDetReten.Fields("IdImpTipo").Value)), "D", "O", ;
																null, null, null, null, 21)
								EndIf
								
								If Not This.IsOk
									This.ErrorDatosActual = .T.
									* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
									This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, ;
										"Función = SAPPrepararPagosInsertar.ObtenerIdTipoCompDetxIdImpTipo/ " + This.Err.Msg, "T", "O", ;
										null, null, null, null, 3)
									This.Err.SetFrom( This.Err, This.Err.Value)	
								Endif	
							EndIf
							
							If This.IsOk and Not Empty(lnIdTipoCompDetReten)
								lnIdRet = This.InvocarOtraApp( , "PAG", "Contador", ;
											"ObtenerIdRet", lnIdb, lnIdTipoCompDetReten)
								If Not This.IsOk
									This.ErrorDatosActual = .T.
									* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
									This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, ;
										"Función = SAPPrepararPagosInsertar.ObtenerIdRet/ " + This.Err.Msg, "T", "O", ;
										null, null, null, null, 3)
									This.Err.SetFrom( This.Err, This.Err.Value)	
								Endif	
							EndIf
							
							If This.IsOk and Not This.ErrorDatosActual
								With loRsOPReten
									.AddNew								
									.Fields("Idb").Value = lnIdb
									.Fields("IdPago").Value = lnIdPago 
									.Fields("IdTipoCompDet").Value = lnIdTipoCompDetReten
									.Fields("IdRet").Value = lnIdRet
									.Fields("NroLegal").Value = loRsDetReten.Fields("NroLegal").Value
									.Fields("IdImpTipo").Value = loRsDetReten.Fields("IdImpTipo").Value
									.Fields("BaseImponible").Value = 0 && No se muestra
									.Fields("Alicuota").Value = 0 && No se muestra
									.Fields("Promocion").Value = 0 && No se utiliza
									.Fields("MontoRetenido").Value = loRsDetReten.Fields("MontoRetenido").Value
									.Fields("PorcConvenioMultilateral").Value = 0 && No se utiliza
									.Fields("CCAdmin").Value = 0 && No se utiliza
								EndWith
							EndIf			
						
							loRsDetReten.MoveNext 
						EndDo
					EndIf	


					*!* Modificado 24/09/2006 Log de errores de proceso		
					If This.IsOk and Not This.ErrorDatosActual
						With loRsOP 
							.AddNew
							.Fields("Idb").value 				= lnIdb 
							.Fields("IdPago").value 			= lnIdPago 
							.Fields("IdEmpresa").value 			= lnIdEmpresa 
							.Fields("IdRegion").value 			= lnIdRegion 
							.Fields("CC").value 				= loRsCab.Fields("CC").Value 
							.Fields("TipoCompDet").value 		= loRsCab.Fields("IdTipoCompDet").Value 
							.Fields("Estado").value 			= 'V' 
							.Fields("IdP").value 				= lnIdP 
							.Fields("IdDivision").value 		= loRsCab.Fields("SubCodigo").Value 
							*-- 08/11/2006 Gabriel Gonzalez Modificacion del formato de las fechas (AAAA-MM-DD)
							*                               por problemas de ambiguedad con SQL Server
							*.Fields("FhGeneracion").value 		= loRsCab.Fields("FhGeneracion").Value 
							*.Fields("FhVencimiento").value 	= loRsCab.Fields("FhVto").Value 
							.Fields("FhGeneracion").value 		= Right(loRsCab.Fields("FhGeneracion").Value,4) + '-' + Substr(loRsCab.Fields("FhGeneracion").Value,4,2) + '-'+Left(loRsCab.Fields("FhGeneracion").Value,2)
							.Fields("FhVencimiento").value 		= Right(loRsCab.Fields("FhVto").Value,4) + '-' + Substr(loRsCab.Fields("FhVto").Value,4,2) + '-'+Left(loRsCab.Fields("FhVto").Value,2)
							*-- Modificado 19/01/2007 se agrega FhPago
							.Fields("FhPago").value 		= Right(loRsCab.Fields("FhImpContable").Value,4) + '-' + Substr(loRsCab.Fields("FhImpContable").Value,4,2) + '-'+Left(loRsCab.Fields("FhImpContable").Value,2)							
							*-- Fin Mod 08/11/2006 					
							.Fields("SubTotal").value 			= loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value 
							.Fields("Total").value 				= loRsCab.Fields("MontoSImp").Value 
							.Fields("NroComp").value 			= loRsCab.Fields("NroComp").Value 
							.Fields("NumeroSAP").value			= loRsCab.Fields("NumeroSAP").Value
						EndWith 
					EndIf 
				EndIf
					
				lberrorsecuenciaOP = Iif(Empty(lnIdb) or Empty(lnIdPago),.T.,.F.)
		
				*!* Modificado el 17/01/2007 para incorporar detalles de Comprobantes, Medios de Pago y Retenciones
				If This.IsOk and This.ErrorDatosActual and Not lberrorsecuenciaOP

					*!* Si hay error elimino detalles inconsistentes
					
					loRsOPDet.Filter = "IdbOP = " + Alltrim(Str(lnIdb)) + " and IdPago = " + Alltrim(Str(lnIdPago))
					loRsOPMedPag.Filter =  "Idb = " + Alltrim(Str(lnIdb)) + " and IdPago = " + Alltrim(Str(lnIdPago))
					loRsOPReten.Filter =  "Idb = " + Alltrim(Str(lnIdb)) + " and IdPago = " + Alltrim(Str(lnIdPago))
										
					If loRsOPDet.RecordCount > 0 
						loRsOPDet.MoveFirst 
						DO While Not loRsOPDet.EOF And This.IsOk
							loRsOPDet.Delete 
							loRsOPDet.MoveNext 
						EndDo
					EndIf

					If loRsOPMedPag.RecordCount > 0 
						loRsOPMedPag.MoveFirst 
						DO While Not loRsDetMedPag.EOF And This.IsOk
							loRsOPMedPag.Delete 
							loRsOPMedPag.MoveNext 
						EndDo
					EndIf

					If loRsOPReten.RecordCount > 0 
						loRsOPReten.MoveFirst 
						DO While Not loRsOPReten.EOF And This.IsOk
							loRsOPReten.Delete 
							loRsOPReten.MoveNext 
						EndDo
					EndIf
				
					loRsOPDet.Filter = ''
					loRsOPMedPag.Filter = ''
					loRsOPReten.Filter = ''
					
				EndIf
								
				loRsCab.MoveNext 

				*!* Modificado 24/09/2006 Log de errores de proceso
				This.ErrorDatosAnterior = This.ErrorDatosActual
				This.ErrorDatosActual = .F.	
			EndDo
		EndIf
		
		If This.IsOk 
			loRSCab.Filter 	= '' 
			loRsDet.Filter = ''
			loRsDetMedPag.Filter = ''
			loRsDetReten.Filter = ''
		EndIf 

		*!* Modificado el 18/01/2007 para incorporar detalles de Comprobantes, Medios de Pago y Retenciones
		loResOP = This.global.getresource()
		loResOP.ReqFormats = "DS.ADO"
		loResOP.Defaulttabletype = "R"
		loResOP.AddRs(loRsOP, "OPInsertar")
		loResOP.AddRs(loRsOPDet, "OPDetInsertar")
		loResOP.AddRs(loRsOPMedPag, "OPMedPagInsertar")
		loResOP.AddRs(loRsOPReten, "OPRetenInsertar")
		lcXmlOPRetorno = loResOP.Save()
		
		
		loRsCab 		= null 
		loRsOP 			= null 
		lcXmlOP 		= null 
		loRsDet 		= null
		loRsDetMedPag 	= null
		loRsDetReten 	= null
		loRsOPDet 		= null
		loRsOPMedPag 	= null
		loRsOPReten 	= null
		loResOP			= null
		
		*!* Modificado el 18/01/2007 para incorporar detalles de Comprobantes, Medios de Pago y Retenciones
		Return Iif(This.IsOk, lcXmlOPRetorno, null) 
		
		*!* Return Iif(This.IsOk, This.Res.Save("OPInsertar"), null) 
	EndFunc	

	*===================================================================
	Function SAPPrepararCtaCteProvCancelar() 
	*===================================================================
		* Preprara el Xml de Cancelación de OP en la Cuenta Corriente de Proveedores 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local lcXmlCtaCte 
		Local loRsCab 		as ADODB.RecordSet 
		Local loRsDet 		as ADODB.RecordSet 
		Local loRsCtaCte 	as ADODB.RecordSet 
		Local loRsCtaCteCancel 	as ADODB.RecordSet 
		Local loRsOP 		as ADODB.RecordSet 
		Local loCtaCte		as Object 
		Local lcTablas 
		Local lnIdNro, lcDC, lnSigno 
		* Local lnIdTipoComp 
		Local i 
		Local lnCCAnt, lnCodigoAnt 
		Local lnIdb, lnIdEmpresa, lnIdRegion, lnIdP, lnIdbOPSGCDet
		Local lcFiltroCab, lcFiltroDet 
		Local lnIdTipoCompOPCab 
		* Local lnIdEmpresaOPCab, lnIdbCompIntOPCab 
		Local lnIdMovIntOPCab 
		Local lnIdTipoCompOPDet, lnIdEmpresaOPDet, lnIdbOPDet, lnIdMovOPDet 
		Local lnCCCompOPDetAnt, lnCCCompSAPOPDetAnt 
		
		i = 0 
		lnCCAnt = -1 
		lnCodigoAnt = -1 
		lnCCCompOPDetAnt = -1 
		lnCCCompSAPOPDetAnt = -1 
		
		If This.IsOk
			loRsCab 		= This.Res.GetRs("SAPCtaCteProvOPCab") 
			loRSCab.Filter 	= 'Estado =' + "'A'" 

			loRsDet 		= This.Res.GetRs("SAPCtaCteProvOPDet") 
		EndIf

		* Levanto el RecordSet OPInsertar para pegarle el IdPago en el IdMovInt de la Cta. Cte. 
		* para el caso de Cancelación de OP 
		If This.IsOk 
			If This.Res.IsTable("OPInsertar") 
				loRsOP = This.Res.GetRs("OPInsertar") 
			EndIf 
		EndIf
		
		If This.IsOk
			loCtacte = This.CrearNuevaEnt('CtaCte') 
			
			If This.IsOk
				*-- 07/11/2006 Gabriel Gonzalez Creacion de nueva Entidad (agregado de SAP)
				lcXmlCtaCte = loCtaCte.i_CrearCursoresCancelSAP() 
				
				If Not loCtaCte.IsOk
					This.Err.SetFrom( loCtaCte.Err )
				EndIf
			EndIf
		EndIf 
		
		If This.IsOk
			This.XmltoRes(lcxmlCtaCte)

			If This.Res.IsTable("CtaCte") 
				loRsCtaCte = This.Res.GetRs("CtaCte") 
			EndIf 
			
			If This.Res.IsTable("CtaCteCancel") 
				loRsCtaCteCancel = This.Res.GetRs("CtaCteCancel") 
			EndIf 
		EndIf

*!*			If This.IsOk
*!*				lnIdNro = loCtaCte.ObtenerIdInternoNA(loRsCab.RecordCount) 

*!*				If Not loCtaCte.IsOk
*!*					This.Err.SetFrom( loCtaCte.Err, loCtaCte.Err.Value)
*!*				EndIf
*!*			EndIf				

		*!* Modificado 25/09/2006 Log de errores de proceso		
		This.ErrorDatosActual = .F.
		This.ErrorDatosAnterior = .F.

		If This.IsOk and loRsCab.RecordCount > 0
		
			If This.IsOk
				lnIdNro = loCtaCte.ObtenerIdInternoNA(loRsCab.RecordCount) 

				If Not loCtaCte.IsOk
					This.Err.SetFrom( loCtaCte.Err, loCtaCte.Err.Value)
				EndIf
			EndIf				
		
			loRsCab.MoveFirst 
			i = 1 
			DO While Not loRsCab.EOF And This.IsOk
			
				If This.IsOk 
					*!* Modificado 23/09/2006 Log de errores de proceso		
					lnIdTipoCompOPCab 	= This.ObtenerIdTipoComp(loRsCab.Fields("IdTipoCompDet").Value, ;
											loRsCab.Fields("NumeroSAP").Value, "O") 
				EndIf 

				* If This.IsOk 				
				* 	lnIdEmpresaOPCab 	= This.ObtenerIdEmpresa(loRsCab.Fields("CC").Value) 
				* EndIf 

				* If This.IsOk 
				* 	This.ObtenerSecuenciaCompCtaCte(lnIdTipoCompOPCab, lnIdEmpresaOPCab, loRsCab.Fields("NroComp").Value, @lnIdbCompIntOPCab, @lnIdMovIntOPCab) 
				* EndIf 

				* If InList(lnIdTipoComp, 40) 
				If InList(lnIdTipoCompOPCab, TIPOCOMP_OP) 

					* Obtengo el Idb a partir del CC 
					*!* Modificado 23/09/2006 Log de errores de proceso		
					If This.IsOk and (loRsCab.Fields("CC").Value <> lnCCAnt or This.ErrorDatosAnterior) 
						*!* Modificado 23/09/2006 Log de errores de proceso		
						This.ObtenerDatosCC(loRsCab.Fields("CC").Value, @lnIdb, @lnIdEmpresa, @lnIdRegion, ;
												loRsCab.Fields("NumeroSAP").Value, "O")  					
						If This.IsOk and Not This.ErrorDatosActual						
							lnCCAnt = loRsCab.Fields("CC").Value 
						EndIf 
					EndIf

					* Obtengo el Idp a partir del NroProveedor 
					*!* Modificado 23/09/2006 Log de errores de proceso		
					If This.IsOk and ((loRsCab.Fields("Codigo").Value <> lnCodigoAnt or This.ErrorDatosAnterior)) 
						lnIdP = This.ObtenerIdProveedor(loRsCab.Fields("Codigo").Value, ;
									loRsCab.Fields("NumeroSAP").Value, "O") 
						If This.IsOk and Not This.ErrorDatosActual
							lnCodigoAnt = loRsCab.Fields("Codigo").Value 
						EndIf 
					ENDIF
					
					*!* Modificado por Piña el 01/08/2006
					*!* Valida que el codigo no venga en cero
					*!* Modificado 25/09/2006 Log de errores de proceso		
					IF this.isok
						IF loRsCab.Fields("Codigo").Value = 0
							*This.err.setnew (123, 'El código del proveedor no puede ser cero')
							This.ErrorDatosActual = .T.
							* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
							This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, ;
															"El código del proveedor no puede ser cero", "D", "O", ;
															null, null, null, null, 10)
						ENDIF
					ENDIF
 
					If This.IsOk 
						lcFiltroCab = "CC = " + Str(loRsCab.Fields("CC").Value, 4, 0) 
						lcFiltroCab = lcFiltroCab + " And NroComp = " + loRsCab.Fields("NroComp").Value 

						loRsOP.Filter = lcFiltroCab 
						IF loRsOP.RecordCount > 0
							lnIdMovIntOPCab = loRsOP.Fields("IdPago").Value 
						ENDIF
						loRsOP.Filter = '' 
					EndIf 

					If This.IsOk 
*						lcFiltroDet = "CC = " + Str(loRsCab.Fields("CC").Value, 4, 0) 
						lcFiltroDet = "IdEmpresa = " + LTRIM(STR(lnIdEmpresa))
						lcFiltroDet = lcFiltroDet + " And NroCompOP = " + loRsCab.Fields("NroComp").Value 
						loRsDet.Filter = lcFiltroDet 
					EndIf 

*!*						*!* Modificado 25/09/2006 Log de errores de proceso
*!*						*!* Se Graba al final si no hubo error
*!*						If This.IsOk and Not This.ErrorDatosActual
*!*							With loRsCtaCte
*!*								.AddNew
*!*								.Fields("IdNro").value				= lnIdNro + i 
*!*								.Fields("IdEmpresa").value			= lnIdEmpresa 
*!*								.Fields("IdRegion").value 			= lnIdRegion 
*!*								.Fields("IdP").value 				= lnIdP 
*!*								.Fields("Division").value 			= loRsCab.Fields("SubCodigo").Value 
*!*								.Fields("CC").value 				= loRsCab.Fields("CC").Value 
*!*								.Fields("IdTipoCompInt").value 		= lnIdTipoCompOPCab 
*!*								.Fields("IdbCompInt").value 		= lnIdb && lnIdbCompIntOPCab 
*!*								.Fields("IdMovInt").value 			= lnIdMovIntOPCab 
*!*	*!*								.Fields("IdTipoCompAsoc").value		= null 
*!*	*!*								.Fields("IdbCompAsoc").value		= null 
*!*	*!*								.Fields("IdMovAsoc").value			= null 
*!*								.Fields("FhGener").value 			= loRsCab.Fields("FhGeneracion").Value 
*!*								.Fields("IdTipoCompExt").value 		= loRsCab.Fields("IdTipoCompDet").Value 
*!*								.Fields("NroCompExt").value 		= loRsCab.Fields("NroComp").Value 
*!*								.Fields("FhVto").value 				= loRsCab.Fields("FhVto").Value 
*!*								.Fields("FhImpCont").value 			= loRsCab.Fields("FhImpContable").Value 
*!*								.Fields("Moneda").value 			= 1 
*!*								.Fields("CoefMoneda").value 		= 1 
*!*								.Fields("MontoMonedaOrigen").value	= (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 
*!*								.Fields("MontoActual").value 		= (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 
*!*								.Fields("MontoNeto").value 			= loRsCab.Fields("MontoSImp").Value 
*!*								.Fields("Impuestos").value 			= loRsCab.Fields("Impuestos").Value 
*!*								.Fields("MontoBruto").value 		= (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 
*!*								.Fields("Estado").value 			= "A" 
*!*								
*!*								.Fields("NumeroSAP").value 			= loRsCab.Fields("NumeroSAP").Value 
*!*							EndWith 
*!*						EndIf 

					If This.IsOk 
						If loRsDet.RecordCount > 0 
							loRsDet.MoveFirst 
							DO while Not loRsDet.EOF And This.IsOk 
							
								If loRsDet.Fields("IdTipoCompDet").Value = 0 && Comprobante SGC 
									lnIdTipoCompOPDet 	= Val(Left(loRsDet.Fields("NroSecuenciaSGC").Value, 2)) 				
									
									*!* Modificado 25/09/2006 Log de errores de proceso
									If This.IsOk and (Val(Substr(loRsDet.Fields("NroSecuenciaSGC").Value, 3, 4)) <> lnCCCompOPDetAnt or This.ErrorDatosAnterior) 
										* Modificado el 22/02/2007 se incorpora NumeroSAP del comprobante
										lnIdbOPSGCDet 			= This.ObtenerIdb(Val(Substr(loRsDet.Fields("NroSecuenciaSGC").Value, 3, 4)),;									
																loRsCab.Fields("NumeroSAP").Value, "O", loRsDet.Fields("NumeroSAP").Value) 																
										If This.IsOk and Not This.ErrorDatosActual
											lnCCCompOPDetAnt = Val(Substr(loRsDet.Fields("NroSecuenciaSGC").Value, 3, 4)) 
										EndIf 
									EndIf 

									If This.IsOk 
										lnIdMovOPDet 		= Val(Right(loRsDet.Fields("NroSecuenciaSGC").Value, 8)) 
									EndIf 
								Else && Comprobante SAP 
									If This.IsOk 
										*!* Modificado 25/09/2006 Log de errores de proceso
										* Modificado el 22/02/2007 se incorpora NumeroSAP del comprobante
										lnIdTipoCompOPDet 	= This.ObtenerIdTipoComp(loRsDet.Fields("IdTipoCompDet").Value, ; 
																loRsCab.Fields("NumeroSAP").Value, "O", loRsDet.Fields("NumeroSAP").Value) 		
									EndIf 

									*!* Modificado 25/09/2006 Log de errores de proceso									
									If This.IsOk and (Val(Left(loRsDet.Fields("NroComp").Value, 4)) <> lnCCCompSAPOPDetAnt or This.ErrorDatosAnterior) 
										lnIdEmpresaOPDet	= loRsDet.Fields("IdEmpresa").Value
*!*											lnIdEmpresaOPDet 	= This.ObtenerIdEmpresa(Val(Left(loRsDet.Fields("NroComp").Value, 4)),;
*!*																	loRsCab.Fields("NumeroSAP").Value, "O") 																										
										If This.IsOk and Not This.ErrorDatosActual
											lnCCCompSAPOPDetAnt = Val(Left(loRsDet.Fields("NroComp").Value, 4)) 
										EndIf 
									EndIf 
		
									If This.IsOk 
										*!* Modificado 25/09/2006 Log de errores de proceso		
										* Modificado el 22/02/2007 se incorpora NumeroSAP del comprobante							
										This.ObtenerSecuenciaCompCtaCte(lnIdTipoCompOPDet, lnIdEmpresaOPDet, loRsDet.Fields("NroComp").Value, lnIdP, @lnIdbOPDet, @lnIdMovOPDet, ;
																			loRsCab.Fields("NumeroSAP").Value, "O", loRsDet.Fields("NumeroSAP").Value)
									EndIf 
								EndIf 
							
								* lcDC 	= This.ObtenerDebitoCredito(lnIdTipoCompOPDet) 
								* lnSigno = IIf(lcDC == "D", 1, -1) 

								*!* Modificado 25/09/2006 Log de errores de proceso
								If This.IsOk and Not This.ErrorDatosActual
									loRsCtaCteCancel.AddNew
									loRsCtaCteCancel.Fields("IdNro").value 				= lnIdNro + i 
									*loRsCtaCteCancel.Fields("FhCancel").Value 			= loRsCab.Fields("FhGeneracion").Value 
									*-- 08/11/2006 Gabriel Gonzalez formateo la fecha como AAAA-MM-DD
									loRsCtaCteCancel.Fields("FhCancel").Value 			= Right(loRsCab.Fields("FhGeneracion").Value,4) + '-' + Substr(loRsCab.Fields("FhGeneracion").Value,4,2) + '-' + Left(loRsCab.Fields("FhGeneracion").Value,2)
									loRsCtaCteCancel.Fields("IdTipoCompCancel").Value 	= lnIdTipoCompOPDet 
									*-- 30/03/2007 Diego Piña Se usan dos variables xq si el orden de los comps es 
									*-- SGC-SAP-SGC y los comps SGC tienen el mismo CC, la variable idb quedaba seteada 
									*-- con el valor del cc del comp SAP.
									loRsCtaCteCancel.Fields("IdbCompCancel").Value 		= IIF(loRsDet.Fields("IdTipoCompDet").Value > 0, lnIdbOPDet, lnIdbOPSGCDet)
									loRsCtaCteCancel.Fields("IdMovCancel").Value 		= lnIdMovOPDet 
									loRsCtaCteCancel.Fields("MontoCancel").Value 		= 0 && Se quitó la Cancelación Parcial 
									loRsCtaCteCancel.Fields("Ts").Value 				= 0 && Se había quitado esta validación en el SP 	

									*!* Modificado 25/09/2006 Log de errores de proceso									
									*!* Se graba el NumeroSAP de la OP
									loRsCtaCteCancel.Fields("NumeroSAP").Value 		= loRsCab.Fields("NumeroSAP").Value
									* Modificado el 22/02/2007 se incorpora NumeroSAP del comprobante	
									loRsCtaCteCancel.Fields("NumeroSAPComp").Value 	= loRsDet.Fields("NumeroSAP").Value
																	
								EndIf 
								
								loRsDet.MoveNext 
							EndDo
						EndIf 
						loRsDet.Filter = '' 
					EndIf 
					
					*!* Modificado 25/09/2006 Log de errores de proceso
					*!* Se Graba aca si no hubo error
					If This.IsOk and Not This.ErrorDatosActual
						With loRsCtaCte
							.AddNew
							.Fields("IdNro").value				= lnIdNro + i 
							.Fields("IdEmpresa").value			= lnIdEmpresa 
							.Fields("IdRegion").value 			= lnIdRegion 
							.Fields("IdP").value 				= lnIdP 
							.Fields("Division").value 			= loRsCab.Fields("SubCodigo").Value 
							.Fields("CC").value 				= loRsCab.Fields("CC").Value 
							.Fields("IdTipoCompInt").value 		= lnIdTipoCompOPCab 
							.Fields("IdbCompInt").value 		= lnIdb && lnIdbCompIntOPCab 
							.Fields("IdMovInt").value 			= lnIdMovIntOPCab 
*!*								.Fields("IdTipoCompAsoc").value		= null 
*!*								.Fields("IdbCompAsoc").value		= null 
*!*								.Fields("IdMovAsoc").value			= null 
							.Fields("FhGener").value 			= loRsCab.Fields("FhGeneracion").Value 
							.Fields("IdTipoCompExt").value 		= loRsCab.Fields("IdTipoCompDet").Value 
							.Fields("NroCompExt").value 		= loRsCab.Fields("NroComp").Value 
							.Fields("FhVto").value 				= loRsCab.Fields("FhVto").Value 
							.Fields("FhImpCont").value 			= loRsCab.Fields("FhImpContable").Value 
							.Fields("Moneda").value 			= 1 
							.Fields("CoefMoneda").value 		= 1 
							.Fields("MontoMonedaOrigen").value	= (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 
							.Fields("MontoActual").value 		= (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 
							.Fields("MontoNeto").value 			= loRsCab.Fields("MontoSImp").Value 
							.Fields("Impuestos").value 			= loRsCab.Fields("Impuestos").Value 
							.Fields("MontoBruto").value 		= (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 
							.Fields("Estado").value 			= "A" 
							
							.Fields("NumeroSAP").value 			= loRsCab.Fields("NumeroSAP").Value 
						EndWith 
					EndIf 
					
					i = i + 1 
				EndIf
				loRsCab.MoveNext 
				
				*!* Modificado 25/09/2006 Log de errores de proceso
				This.ErrorDatosAnterior = This.ErrorDatosActual
				This.ErrorDatosActual = .F.	

			EndDo
		ENDIF

* 		curCtaCteCancel
* 			IdNro
* 			FhCancel
* 			idtipocompCancel
* 			idbcompCancel
* 			idmovCancel
* 			MontoCancel
* 			TS

		If This.IsOk 
			loRSCab.Filter 	= '' 
		EndIf 

		If This.IsOk 
			lcTablas 		= "CtaCte,CtaCteCancel" 
		Endif

		loRsCab 			= null 
		loRsDet 			= null 
		loRsCtaCte 			= null 
		loRsCtaCteCancel 	= null 
		loRsOP 				= null 
		loCtaCte 			= null 
		lcXmlCtaCte 		= null 
		
		Return Iif(This.IsOk, This.Res.Save(lcTablas), null) 
	EndFunc	

	*===================================================================
	Function SAPPrepararPagosAnular() 
	*===================================================================
		* Preprara el Xml de Anulación de OP 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		Local lcXmlOP 
		Local loRsCab 		as ADODB.RecordSet 
		Local loRsOP 		as ADODB.RecordSet 
		* Local lnIdPago 
		Local lnIdTipoComp 
		* Local lnCCAnt, lnCodigoAnt 
		Local lnCCAnt 
		* Local lnIdb, lnIdEmpresa, lnIdRegion, lnIdP 
		Local lnIdb, lnIdEmpresa, lnIdRegion 
		Local lnIdbCompIntOPCab, lnIdMovIntOPCab 

		lnCCAnt = -1
		* lnCodigoAnt = 0 

		If This.IsOk 
			loRsCab 		= This.Res.GetRs("SAPCtaCteProvOPCab") 
			loRSCab.Filter 	= 'Estado =' + "'I'" 
		EndIf 

		If This.IsOk
			lcXmlOP = This.InvocarOtraApp( , "PAG", "OP", "CrearCursorSAPAnular" ) 
		EndIf 
		
		If This.IsOk
			This.XmltoRes(lcXmlOP) 

			If This.Res.IsTable("OPAnular") 
				loRsOP = This.Res.GetRs("OPAnular") 
			EndIf 
		EndIf

		*!* Modificado 25/09/2006 Log de errores de proceso		
		This.ErrorDatosActual = .F.
		This.ErrorDatosAnterior = .F.

		If This.IsOk and loRsCab.RecordCount > 0 
			loRsCab.MoveFirst 
			DO While Not loRsCab.EOF And This.IsOk
			
				*!* Modificado 15/09/2006 Log de errores de proceso
				If This.IsOk 
					lnIdTipoComp = This.ObtenerIdTipoComp(loRsCab.Fields("IdTipoCompDet").Value, ; 
									loRsCab.Fields("NumeroSAP").Value, "O") 						
				Endif 
			
				* If InList(lnIdTipoComp, 40) 
				If InList(lnIdTipoComp, TIPOCOMP_OP) 

					* Obtengo el Idb a partir del CC 
					*!* Modificado 25/09/2006 Log de errores de proceso
					If This.IsOk and (loRsCab.Fields("CC").Value <> lnCCAnt or This.ErrorDatosAnterior) 
						This.ObtenerDatosCC(loRsCab.Fields("CC").Value, @lnIdb, @lnIdEmpresa, @lnIdRegion, ;
												loRsCab.Fields("NumeroSAP").Value, "O") 
						 
						*!* Modificado 25/09/2006 Log de errores de proceso
						If This.IsOk and Not This.ErrorDatosActual
							lnCCAnt = loRsCab.Fields("CC").Value 
						Endif 						
					EndIf

					*!* Modificado 25/09/2006 Log de errores de proceso
					If This.IsOk 
						* Modificado el 22/02/2007 se incorpora NumeroSAP del comprobante
						This.ObtenerSecuenciaCompCtaCte(TIPOCOMP_OP, lnIdEmpresa, loRsCab.Fields("NroComp").Value, 0, @lnIdbCompIntOPCab, @lnIdMovIntOPCab, ;
												loRsCab.Fields("NumeroSAP").Value, "O", loRsCab.Fields("NumeroSAP").Value) 													 
					EndIf 

					*!* Modificado 25/09/2006 Log de errores de proceso
					If This.IsOk and Not This.ErrorDatosActual
						With loRsOP 
							.AddNew
							.Fields("Idb").value 				= lnIdbCompIntOPCab 
							.Fields("IdPago").value 			= lnIdMovIntOPCab 
							.Fields("Estado").value 			= 'A' 
							.Fields("FhAnulacion").value 		= loRsCab.Fields("fhanulacion").Value 
							.Fields("NumeroSAP").value			= loRsCAb.Fields("NumeroSAP").Value
						EndWith 
					EndIf 
				EndIf
				loRsCab.MoveNext 
				
				*!* Modificado 25/09/2006 Log de errores de proceso
				This.ErrorDatosAnterior = This.ErrorDatosActual
				This.ErrorDatosActual = .F.
			EndDo
		EndIf

* 		CurOPAnular
* 			Idb
* 			IdPago
* 			Estado
* 			FhAnulacion
		
		If This.IsOk 
			loRSCab.Filter 	= '' 
		EndIf 

		loRsCab 	= null 
		loRsOP 		= null 
		lcXmlOP 	= null 
	
		Return Iif(This.IsOk, This.Res.Save("OPAnular"), null) 
	EndFunc	
	
	*===================================================================
	Function SAPPrepararCtaCteProvRevertirCancelar() 
	*===================================================================
		LOCAL loRsCab 		as ADODB.RecordSet
		Local loCtaCte		as Object 
		LOCAL lcXmlCtaCte, lnIdTipoComp 
		Local LORSCTACTE

		loRsCab	= This.Res.GetRs("SAPCtaCteProvOPCab") 
		loRSCab.Filter 	= 'Estado =' + "'I'" 
		
		If This.IsOk
			loCtacte = This.CrearNuevaEnt('CtaCte') 
			
			If This.IsOk
				lcXmlCtaCte = loCtaCte.CrearCursorSAPRevertirCancelar() 
				
				If Not loCtaCte.IsOk
					This.Err.SetFrom( loCtaCte.Err )
				EndIf
			EndIf
		EndIf 
		
		If This.IsOk
			This.XmltoRes(lcxmlCtaCte)

			If This.Res.IsTable("CtaCteRevertirCancelar") 
				loRsCtaCte = This.Res.GetRs("CtaCteRevertirCancelar") 
			EndIf 
		ENDIF
		
		*!* Modificado 25/09/2006 Log de errores de proceso		
		This.ErrorDatosActual = .F.
		This.ErrorDatosAnterior = .F.
		
		If This.IsOk and loRsCab.RecordCount > 0 
			loRsCab.MoveFirst 
			DO While Not loRsCab.EOF And This.IsOk			
				*!* Modificado 25/09/2006 Log de errores de proceso
				If This.IsOk 
					lnIdTipoComp = This.ObtenerIdTipoComp(loRsCab.Fields("IdTipoCompDet").Value, ;
									loRsCab.Fields("NumeroSAP").Value, "O") 						
				Endif 
			
				* If InList(lnIdTipoComp, 40) 
				If InList(lnIdTipoComp, TIPOCOMP_OP) 
					If This.IsOk 
						loRsCtaCte.AddNew
*!*							loRsCtaCte.Fields("IdTipoCompInt").value 		= loRsCab.Fields("").value 
*!*							loRsCtaCte.Fields("IdbCompInt").Value 			= loRsCab.Fields("").value 
*!*							loRsCtaCte.Fields("IdMovInt").Value 			= loRsCab.Fields("").value 
						* Agregado por Daniel Lacunza el 27/07/2006
						* ------------------------------------------
						loRsCtaCte.Fields("NumeroSAP").value 		= loRsCab.Fields("NumeroSAP").Value 
						* ------------------------------------------
					EndIf 
				ENDIF
				LoRsCab.MoveNext
				
				*!* Modificado 25/09/2006 Log de errores de proceso
				This.ErrorDatosAnterior = This.ErrorDatosActual
				This.ErrorDatosActual = .F.
			ENDDO
		ENDIF
		
		If This.IsOk 
			loRSCab.Filter 	= '' 
		EndIf 

		loRsCab 		= null 
		loRsCtaCte 		= null 
		loCtaCte 		= null 
		lcXmlCtaCte 	= null 

		Return Iif(This.IsOk, This.Res.Save("CtaCteRevertirCancelar"), null) 
			
	EndFunc

*!*		*===================================================================
*!*		Function SAPPrepararCtaCteProvRevertirCancelar() 
*!*		*===================================================================
*!*			* Preprara el Xml de Anulación de la Cancelación de Comprobantes de la OP en la Cuenta Corriente de Proveedores 
*!*			*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*			
*!*			Local lcXmlCtaCte 
*!*			Local loRsCab 		as ADODB.RecordSet 
*!*			Local loRsDet 		as ADODB.RecordSet 
*!*			Local loRsCtaCte 	as ADODB.RecordSet
*!*			LOCAL loRsCompOP	as ADODB.Recordset 
*!*			Local loCtaCte		as Object 
*!*			* Local lnIdPago 
*!*			Local lnIdTipoComp 
*!*			* Local lnCCAnt, lnCodigoAnt 
*!*			* Local lnIdb, lnIdEmpresa, lnIdRegion, lnIdP 
*!*			Local lcFiltroDet 
*!*			Local lnIdTipoCompOPDet, lnIdEmpresaOPDet, lnIdbOPDet, lnIdMovOPDet 
*!*			Local lnCCCompOPDetAnt, lnCCCompSAPOPDetAnt 
*!*			LOCAL lcXmlCab, lcXMLOP, lcTagXMLOP

*!*			* lnCCAnt = 0 
*!*			* lnCodigoAnt = 0 
*!*			lnCCCompOPDetAnt = 0 
*!*			lnCCCompSAPOPDetAnt = 0 
*!*			
*!*			If This.IsOk 
*!*				loRsCab 		= This.Res.GetRs("SAPCtaCteProvOPCab") 
*!*				loRSCab.Filter 	= 'Estado =' + "'I'" 
*!*	*-----------------------------------------------------------------------------------------------------------------------
*!*				*!* Modificado el 11/08/2006 por Diego Piña 
*!*				*!* Motivo: Las OP anuladas no van a venir con detalle. Traigo solo el detalle de las inactivas.
*!*				
*!*				IF This.IsOk
*!*					*-- Tomo solo el numerosap para enviar al SP
*!*					lcXmlCab = This.res.Save("SAPCtaCteProvOPCab")
*!*					WITH This.Global.GetResource()
*!*						lcEstructura = "cc int, codigo int, subcodigo int, fhgeneracion c(10), fhimpcontable c(10), ";
*!*										+ "fhvto c(10), fhanulacion c(10), idtipocompdet int, nrocomp c(12), ";
*!*										+ "nrosecuenciasgc c(14), montosimp Y, impuestos Y, origen c(1), estado c(1), ";
*!*										+ "numerosap c(18)"
*!*						.ReqFormats = "DS.ADO"
*!*						.DefaultTableType = "C"
*!*						.SetTableDef (0, , ,'OP', lcEstructura)
*!*						.Load(lcXmlCab)
*!*					ENDWITH
*!*				ENDIF
*!*				
*!*				IF This.IsOk
*!*					*-- Genero XML con solo numerosap
*!*					SELECT numerosap, nrocomp FROM OP INTO CURSOR OP readwrite
*!*					WITH This.Global.GetResource()
*!*						.DefaultTableType = 'C'
*!*						.ReqFormats = 'TS.ATT'
*!*						.AddCursor('OP')
*!*						lcXMLOP = .save()
*!*						lcTagXMLOP = 'OP'
*!*						USE IN OP
*!*					ENDWITH
*!*				ENDIF
*!*				
*!*				If This.IsOk
*!*					*-- Listo los comprobantes de la OP a anular
*!*					This.SAPLeerCompOP(lcXMLOP, lcTagXMLOP)
*!*				EndIf 
*!*			ENDIF

*!*			If This.IsOk
*!*				If This.Res.IsTable("CompOP")
*!*					loRsCompOP = This.Res.GetRs("CompOP")
*!*				EndIf
*!*			ENDIF
*!*			IF This.IsOk
*!*				loRsDet = This.Res.GetRs("SAPCtaCteProvOPDet") 
*!*			ENDIF
*!*			
*!*			*-- Paso el resultado al cursor RecordSet "DETALLE"
*!*			IF This.IsOk
*!*				IF loRsCompop.RecordCount > 0
*!*					loRsCompOP.MoveFirst
*!*					DO WHILE NOT loRsCompOP.EOF AND This.IsOk
*!*						loRsDEt.AddNew 
*!*						loRsDet.Fields("cc").Value 				= loRsCompOP.Fields("cc").Value
*!*						loRsDet.Fields("nrocompop").Value 		= loRsCompOP.Fields("NumeroCompOP").Value
*!*						loRsDet.Fields("nrosecuenciasgc").Value	= loRsCompOP.Fields("nrosecuenciasgc").Value
*!*						loRsDet.Fields("idtipocompdet").Value 	= loRsCompOP.Fields("idtipocompdet").Value
*!*						loRsDet.Fields("nrocomp").Value 		= loRsCompOP.Fields("nrocomp").Value
*!*						loRsDet.Fields("idempresa").Value 		= loRsCompOP.Fields("idempresa").Value
*!*						loRsCompOP.MoveNext
*!*					ENDDO
*!*					loRsDet.MoveFirst
*!*				ENDIF
*!*			ENDIF
*!*			

*!*	*-----------------------------------------------------------------------------------------------------------------------
*!*	*!*			IF This.IsOk
*!*	*!*				loRsDet 		= This.Res.GetRs("SAPCtaCteProvOPDet") 
*!*	*!*			ENDIF

*!*			If This.IsOk
*!*				loCtacte = This.CrearNuevaEnt('CtaCte') 
*!*				
*!*				If This.IsOk
*!*					lcXmlCtaCte = loCtaCte.CrearCursorSAPRevertirCancelar() 
*!*					
*!*					If Not loCtaCte.IsOk
*!*						This.Err.SetFrom( loCtaCte.Err )
*!*					EndIf
*!*				EndIf
*!*			EndIf 
*!*			
*!*			If This.IsOk
*!*				This.XmltoRes(lcxmlCtaCte)

*!*				If This.Res.IsTable("CtaCteRevertirCancelar") 
*!*					loRsCtaCte = This.Res.GetRs("CtaCteRevertirCancelar") 
*!*				EndIf 
*!*			EndIf

*!*			If This.IsOk and loRsCab.RecordCount > 0 
*!*				loRsCab.MoveFirst 
*!*				DO While Not loRsCab.EOF And This.IsOk
*!*				
*!*					If This.IsOk 
*!*						lnIdTipoComp = This.ObtenerIdTipoComp(loRsCab.Fields("IdTipoCompDet").Value) 
*!*					Endif 
*!*				
*!*					* If InList(lnIdTipoComp, 40) 
*!*					If InList(lnIdTipoComp, TIPOCOMP_OP) 

*!*						If This.IsOk 
*!*							*!* Comento la siguiente línea xq los pagos pueden ser por empresa y no solo por CC.
*!*							*!* lcFiltroDet = "CC = " + Str(loRsCab.Fields("CC").Value, 4, 0) 
*!*							lcFiltroDet = "IdEmpresa = " + LTRIM(STR(loRsCab.Fields("IdEmpresa").Value))
*!*							lcFiltroDet = lcFiltroDet + " And NroCompOP = '" + loRsCab.Fields("NroComp").Value + "'"
*!*							loRsDet.Filter = lcFiltroDet 
*!*						EndIf 

*!*						If This.IsOk 
*!*							If loRsDet.RecordCount > 0 
*!*								loRsDet.MoveFirst 
*!*								DO while Not loRsDet.EOF And This.IsOk 

*!*									If loRsDet.Fields("IdTipoCompDet").Value = 0 && Comprobante SGC 
*!*										lnIdTipoCompOPDet 	= Val(Left(loRsDet.Fields("NroSecuenciaSGC").Value, 2)) 

*!*										If This.IsOk and (Val(Substr(loRsDet.Fields("NroSecuenciaSGC").Value, 3, 4)) <> lnCCCompOPDetAnt) 
*!*											lnIdbOPDet 			= This.ObtenerIdb(Val(Substr(loRsDet.Fields("NroSecuenciaSGC").Value, 3, 4))) 
*!*											If This.IsOk 
*!*												lnCCCompOPDetAnt = Val(Substr(loRsDet.Fields("NroSecuenciaSGC").Value, 3, 4)) 
*!*											EndIf 
*!*										EndIf 

*!*										If This.IsOk 
*!*											lnIdMovOPDet 		= Val(Right(loRsDet.Fields("NroSecuenciaSGC").Value, 8)) 
*!*										EndIf 
*!*									Else && Comprobante SAP 
*!*										If This.IsOk 
*!*											lnIdTipoCompOPDet 	= This.ObtenerIdTipoComp(loRsDet.Fields("IdTipoCompDet").Value) 
*!*										EndIf 
*!*										
*!*										If This.IsOk and (Val(Left(loRsDet.Fields("NroComp").Value, 4)) <> lnCCCompSAPOPDetAnt) 
*!*											lnIdEmpresaOPDet 	= This.ObtenerIdEmpresa(Val(Left(loRsDet.Fields("NroComp").Value, 4))) 
*!*											If This.IsOk 
*!*												lnCCCompSAPOPDetAnt = Val(Left(loRsDet.Fields("NroComp").Value, 4)) 
*!*											EndIf 
*!*										EndIf 
*!*			
*!*										If This.IsOk 
*!*											This.ObtenerSecuenciaCompCtaCte(lnIdTipoCompOPDet, lnIdEmpresaOPDet, loRsDet.Fields("NroComp").Value, @lnIdbOPDet, @lnIdMovOPDet) 
*!*										EndIf 
*!*									EndIf 
*!*								
*!*									If This.IsOk 
*!*										loRsCtaCte.AddNew
*!*										loRsCtaCte.Fields("IdTipoCompInt").value 		= lnIdTipoCompOPDet 
*!*										loRsCtaCte.Fields("IdbCompInt").Value 			= lnIdbOPDet 
*!*										loRsCtaCte.Fields("IdMovInt").Value 			= lnIdMovOPDet 
*!*										* Agregado por Daniel Lacunza el 27/07/2006
*!*										* ------------------------------------------							
*!*										loRsCtaCte.Fields("NumeroSAP").value 			= loRsCab.Fields("NumeroSAP").Value 
*!*										* ------------------------------------------									
*!*										loRsDet.MoveNext 
*!*									EndIf 
*!*								EndDo
*!*							EndIf 
*!*							loRsDet.Filter = '' 
*!*						EndIf 
*!*					EndIf
*!*					loRsCab.MoveNext 
*!*				EndDo
*!*			EndIf

*!*	* 		CurCtaCteRevertirCancelar 
*!*	* 			IdTipoCompInt
*!*	* 			IdbCompInt
*!*	* 			IdMovInt

*!*			If This.IsOk 
*!*				loRSCab.Filter 	= '' 
*!*			EndIf 

*!*			loRsCab 		= null 
*!*			loRsDet 		= null 
*!*			loRsCtaCte 		= null 
*!*			loCtaCte 		= null 
*!*			lcXmlCtaCte 	= null 
*!*			loRsCompOP 		= Null

*!*			Return Iif(This.IsOk, This.Res.Save("CtaCteRevertirCancelar"), null) 
*!*		EndFunc	

	*===================================================================
	Function t_OPInsertar(lcNumeroSAP, lcXmlOPInsertar, lcXmlCtaCteCancelar, lcXmlOPAnular, lcXmlCtaCteRevertirCancelar, lcXmlReporteDiaPago) 
		* Método t para insertar las OP generadas en SAP 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		* (22/09/2008) 	Modificado por Diego Piña: Se agrega XML del Reporte de Día de Pago.
		*				Donde se modificó se pone la referencia "RDP"
		*-----------------------------------------------------------------------------
*!*			Local lcRet

*!*			lcRet = Null

*!*			*-- prepara datos y subentidades
*!*			If This.XmlToRes( lcXml)
*!*				This.PrepararSubEnt()
*!*			EndIf 

		Local loRs, lcXmlError, lcXmlErrorOPIns, lcXmlErrorOPAnu

		*-- revalida
		If This.IsOk 
			This.Revalidar( beTipoValInse)
		EndIf 

*!*			*-- realiza la accion
*!*			If This.IsOk
*!*				*-- Según grabe en Manliba, llama a dos métodos diferentes.
*!*				If This.UsaManliba
*!*					lcRet = This.InsertarReal()
*!*					If This.IsOk
*!*						This.PostInsertarReal()
*!*					EndIf
*!*				Else
*!*					lcRet = This.Insertar()
*!*				EndIf
*!*			EndIf


		*!* Modificado 25/09/2006 Log de errores de proceso
		If This.IsOk
			This.CrearErrorLogProceso() 
			If Not This.IsOk
				This.Err.SetFrom( This.Err )
			Endif
		EndIf

		lcXmlErrorOPIns = ''

		*- Inserto las OP generadas en SAP 
		If This.IsOk And Not Empty(lcXmlOPInsertar) 
			lcXmlErrorOPIns = This.InvocarOtraApp( , "PAG", "OP", "SAPInsertar", lcXmlOPInsertar) 
			
			*!* Se envia el Xml con uno o mas errores mediante el This.err.Msg, porque con error retorna Null
			If Not This.IsOk and Not Empty (This.Err.Msg)
				lcXmlErrorOPIns = This.Err.Msg
			EndIf
		EndIf

		*- CtaCteCancelar
		If This.IsOk And Not Empty(lcXmlCtaCteCancelar)
			With This.CrearNuevaEnt('CtaCte')
				*!* Modificado 25/09/2006 Log de errores de proceso
				*.i_Cancelar(lcXmlCtaCteCancelar)

				.SAPCancelar(lcXmlCtaCteCancelar, "O") 
				If Not .IsOk
					This.Err.SetFrom( .Err )
				Endif
			EndWith
		EndIf

		lcXmlErrorOPAnu = ''
		
		*- Anulo las OP generadas en SAP 
		If This.IsOk And Not Empty(lcXmlOPAnular) 
			lcXmlErrorOPAnu = This.InvocarOtraApp( , "PAG", "OP", "SAPAnular", lcXmlOPAnular) 

			*!* Se envia el Xml con uno o mas errores mediante el This.err.Msg, porque con error retorna Null
			If Not This.IsOk and Not Empty (This.Err.Msg)
				lcXmlErrorOPAnu = This.Err.Msg			 
			EndIf										 
		EndIf

		*- CtaCteRevertirCancelar 
		If This.IsOk And Not Empty(lcXmlCtaCteRevertirCancelar) 
			With This.CrearNuevaEnt('CtaCte') 
				.SAPRevertirCancelar(lcXmlCtaCteRevertirCancelar, "O") 
				If Not .IsOk
					This.Err.SetFrom( .Err )
				Endif
			EndWith
		ENDIF
		
		*- Reporte día Pago 
		If This.IsOk And Not Empty(lcXmlReporteDiaPago) 
			With This.CrearNuevaEnt('RPTDiaPago') 
				.InsertarCabDet(lcNumeroSAP, lcXmlReporteDiaPago, "O") 
				If Not .IsOk
					This.Err.SetFrom( .Err )
				Endif
			EndWith
		ENDIF

		*- Reporte día Pago - Anulación (CtaCteRevertirCancelar)
		If This.IsOk And Not Empty(lcXmlCtaCteRevertirCancelar) 
			
			WITH This.Global.GetResource()
				.ReqFormats = "TS.ATT"
				.load(lcXmlCtaCteRevertirCancelar)	
				lcXmlCtaCteRevertirCancelarTSATT = .Save()
			ENDWITH 
			
			With This.CrearNuevaEnt('RPTDiaPago') 
				.EliminarCabDet(lcNumeroSAP, lcXmlCtaCteRevertirCancelarTSATT, "O") 
				If Not .IsOk
					This.Err.SetFrom( .Err )
				Endif
			EndWith
		EndIf

*!*	DIEGO PIÑA - 20060927 - SE ELIMINA DEL LOG DE ENTRADA AL INSERTAR EN EL REPOSITORIO
*!*			* Agregado por Daniel Lacunza el 27/07/2006
*!*			* ------------------------------------------
*!*			*- Elimina el/los registro/s por NumeroSAP de SAPdXmlControlEntrada_ErrorLog si es que está/n 
*!*			If This.IsOk And Not Empty(lcXmlCtaCteCancelar) 
*!*				This.SAPEliminarCtrlErrorLog(lcXmlCtaCteCancelar, 'CtaCte', "O") 
*!*				If Not This.IsOk 
*!*					This.Err.SetFrom( This.Res.Err, This.Res.Err.Value) 
*!*				EndIf 
*!*			EndIf 			
*!*			* ------------------------------------------

*!*			* Agregado por Daniel Lacunza el 27/07/2006
*!*			* ------------------------------------------
*!*			*- Elimina el/los registro/s por NumeroSAP de SAPdXmlControlEntrada_ErrorLog si es que está/n 
*!*			If This.IsOk And Not Empty(lcXmlCtaCteRevertirCancelar) 
*!*				This.SAPEliminarCtrlErrorLog(lcXmlCtaCteRevertirCancelar, 'CtaCteRevertirCancelar', "O") 
*!*				If Not This.IsOk 
*!*					This.Err.SetFrom( This.Res.Err, This.Res.Err.Value) 
*!*				EndIf 
*!*			EndIf 			
*!*			* ------------------------------------------
		
		**************************
		*- ELIMINA DEL REPOSITORIO
		**************************
			*- Elimina registros del repositorio
			IF This.IsOk AND NOT EMPTY(lcXmlOPInsertar)
				This.SAPEliminaModificaRepositorio(lcXmlOPInsertar, 'OPInsertar', "EliminarxOpRep", "O")
				IF NOT This.IsOk
					This.Err.SetFrom(This.Res.Err, This.Res.Err.Value)
				ENDIF
			ENDIF
			
			*- Elimina registros del repositorio
			If This.IsOk And Not EMPTY(lcXmlOPAnular)
				This.SAPEliminaModificaRepositorio(lcXmlOPAnular, 'OPAnular', "EliminarxOpRep", "O")
				If Not This.IsOk
					This.Err.SetFrom( This.Res.Err, This.Res.Err.Value)
				EndIf
			ENDIF

		**************************
		*- FIN ELIMINA DEL REPOSITORIO
		**************************
				
			lcXmlError = ''

			If Not This.IsOk
				loRs = This.Global.GetResource()
				loRs.ReqFormats = "DS.ADO"
				loRs.defaulttabletype = "C"
				loRs.Addcursor("ErrorLogProc")
				If Not Empty (lcXmlErrorOPIns)
					loRs.Load(lcXmlErrorOPIns, .T.)
				EndIf
				If Not Empty (lcXmlErrorOPAnu)
					loRs.Load(lcXmlErrorOPAnu, .T.)
				EndIf				
				lcXmlError = loRs.Save()

				*!* Se envia el Xml con uno o mas errores mediante el This.err.Msg, porque el InvocarT con error retorna Null
				If Not Empty(lcXmlError) and Not IsNull(lcXmlError)
					This.Err.Msg = lcXmlError
				EndIf

			EndIf	
			
			loRs = null
			
			If Used ("ErrorLogProc")
				USE in ErrorLogProc
			EndIf

*!*			Return lcRet
		Return lcXmlError 
	EndFunc

	*===================================================================
	Function i_XmlControlOPInsertar(lcXml, Interfaz, Tracking_ID) 
	*===================================================================
		* Inserta el Xml de Control de SAP de la Generación de OP en SAPdXmlControlEntrada 
		* y graba Log de Error en SAPdXmlControlEntrada_ErrorLog 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local lcXmlControlOPInsertar 
		Local lcXmlControlAux 
		
		Local lcIdControl, ldFecha 
		Local LCRESULT

*!*			* Local ldFechaSvr 

*!*			* ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}')) 

		*-- limpio el Cursor (SAPXmlControlCab) 
		If Used("SAPXmlControlCab") 
			Use in SAPXmlControlCab 
		EndIf 

		*-- limpio el Cursor (SAPXmlControlDet) 
		If Used("SAPXmlControlDet") 
			Use in SAPXmlControlDet 
		EndIf 

		*-- levanto el Xml de BTS a Cursores (SAPXmlControlCab y SAPXmlControlDet) 
		If This.IsOk 
			This.LeerNodo_XmlControl(lcXml) 
		EndIf 

		*-- armo el Xml con los Cursores (SAPXmlControlCab y SAPXmlControlDet) 
		If This.IsOk 
			lcXmlControlAux = This.GenerarXmlControlAux() 
		EndIf 
	
		*-- prepara datos y subentidades
		If This.IsOk 
			If This.XmlToRes( lcXmlControlAux) 
				This.PrepararSubEnt()
			EndIf 
		EndIf 

		*-- valida
		If This.IsOk 
			This.Validar( beTipoValInse)
		EndIf 

		*-- Valido que exista la Tabla en el Xml 
		If This.IsOk
			If Not This.Res.IsTable("SAPXmlControlCab") 
				This.Err.setnew( 2, "No existe la tabla SAPXmlControlCab" ) 
			Endif
		EndIf 

		*-- Valido que exista la Tabla en el Xml 
		If This.IsOk
			If Not This.Res.IsTable("SAPXmlControlDet") 
				This.Err.setnew( 2, "No existe la tabla SAPXmlControlDet" ) 
			EndIf 
		EndIf 

*!*			*-- Para recuperar el IdInterno ...
*!*			If This.IsOk And !Empty(This.CampoIdInterno)
*!*				This.ObtieneyReemplazaIdInterno()
*!*			EndIf

		*-- prepara para guardar (insercion en temp.)
		If This.IsOk 
			This.PrepGuardar( beTipoValInse)
		EndIf 

		*-- Preparar Insertar XmlControl 
		If This.IsOK
			 lcXmlControlOPInsertar = This.SAPPrepararXmlControl(@lcIdControl, @ldFecha) 
		EndIf 

		*-- si corresponde genera mensaje para BizTalk del evento actual
		If This.IsOk and This.AutoGenerarMsgBts
			This.GenerarMsgBtsFromTables( lcXml, "Upsert", "I")
		EndIf 

		*-- Solo si esta grabando en tablas temporales ...
		If This.IsOk And This.UsaManliba
			*-- Prepara para grabar en tablas temporales ...
			This.PrepGuardarMAN(beTipoValInse)
			*-- Llamo al insertar de detalles en Manliba ...
			If This.IsOk
				This.InsertarTmp()
			EndIf
		EndIf

		*-- Levanta el Res modificado y vuelve a realizar el SAVE ...
		*-- se hace depues de la inserrccion en manliba para poder utilizar 
		*-- PrepGuardarMAN para hacer otras modificaciones !!!
		If This.IsOk And !Empty(This.CampoIdInterno)
			This.Res.Reqformats     = 'DS.ADO'
			This.Res.ReqFormatsUpda = 'UP.ADO'
			lcXml = This.Res.Save(This.NomEntidad,'*')
		EndIf

		*-- invoca al componente transaccional y retorna
		If This.IsOk
			* lcResult = This.InvocarT("t_Insertar", lcXml) 
			lcResult = This.InvocarT("t_XmlControlOPInsertar", lcXmlControlOPInsertar, lcIdControl, ldFecha) 
		EndIf

		*-- Elimina las tablas de Manliba .... para no dejar basura aunqie triga error
		If This.UsaManliba
			This.EliminarTmp()
		EndIf

		lcXmlControlOPInsertar 		= null 
		lcXmlControlAux				= null 
		lcIdControl 				= null 
		ldFecha 					= null 

		Return Iif(This.IsOk, lcResult, Null) 
	EndFunc 

	*===================================================================
	Function t_XmlControlOPInsertar( lcXmlControlOPInsertar, lcIdControl, ldFecha) 
		* Método t para insertar el Xml de Control de SAP de la Generación de OP en SAPdXmlControlEntrada 
		* y grabar Log de Error en SAPdXmlControlEntrada_ErrorLog 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

*!*			Local lcRet

*!*			lcRet = Null

*!*			*-- prepara datos y subentidades
*!*			If This.XmlToRes( lcXml)
*!*				This.PrepararSubEnt()
*!*			EndIf 

		*-- revalida
		If This.IsOk 
			This.Revalidar( beTipoValInse)
		EndIf 

*!*			*-- realiza la accion
*!*			If This.IsOk
*!*				*-- Según grabe en Manliba, llama a dos métodos diferentes.
*!*				If This.UsaManliba
*!*					lcRet = This.InsertarReal()
*!*					If This.IsOk
*!*						This.PostInsertarReal()
*!*					EndIf
*!*				Else
*!*					lcRet = This.Insertar()
*!*				EndIf
*!*			EndIf 

		*- Inserto XmlControl 
		If This.IsOk And Not Empty(lcXmlControlOPInsertar) 
			This.SAPXmlControlInsertar(lcXmlControlOPInsertar) 
			If Not This.IsOk 
				This.Err.SetFrom( This.Err, This.Err.Value) 
			EndIf 
		EndIf 

		*- Grabo Log de Error 
		If This.IsOk 
			This.SAPXmlControlOPInsertarLogError(lcIdControl, ldFecha) 
			If Not This.IsOk 
				This.Err.SetFrom( This.Err, This.Err.Value) 
			EndIf 
		EndIf 

*!*			Return lcRet
		Return Iif(This.IsOk, '', Null) 
	EndFunc

	*===================================================================
	Function SAPXmlControlOPInsertarLogError(lcIdControl, ldFecha) 
	*===================================================================
		* Grabo el Log de Error en SAPdXmlControlEntrada_ErrorLog 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Return This.ProcEjecutar( "OPInsertLogError", lcIdControl, ldFecha) 
	EndFunc	

	*///////////////////////////////////////////////////////////////////
	*
	*	Métodos para Confirmar las Ordenes de Pago generadas en SAP 
	*
	*===================================================================
	
	*===================================================================
	Function i_OPConfirmar(lcXml, Interfaz, Tracking_ID) 
	*===================================================================
		* Confirma las OP generadas en SAP 
		*-- 25/10/2006 Configuracion del formato de fecha para que tome AAAA-MM-DD 
		*   en lugar del formato convencional con '/' Gabriel González
		 Local LCOLDMARK,LCOLDSETDATE
		 
		lcOldMark    = Set('MARK')
		lcOldSetDate = SET('DATE')
		Set Mark TO '/'
	    Set Date to french  && Formato dd/mm/aa
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local lcXmlOPConfirmar 

		Local lcXmlAux 
		Local loResAux as ADODB.RecordSet 
		Local lcXmlErrorLogProc
		

		* Local ldFechaSvr 

		* ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}')) 

		*-- limpio el Cursor (SAPCtaCteProvOPConf) 
		If Used("SAPCtaCteProvOPConf") 
			Use in SAPCtaCteProvOPConf
		EndIf 

		*-- levanto el Xml de BTS a Cursor (SAPCtaCteProvOPConf) 
		If This.IsOk 
			This.LeerNodo_OPConfirmar(lcXml) 
		EndIf 

		*-- armo el Xml con el Cursor (SAPCtaCteProvOPConf) 
		If This.IsOk 
			If Used("SAPCtaCteProvOPConf") 
				loResAux = This.Global.GetResource() 
				loResAux.SetReqFormats( "DS.ADO" ) 
				loResAux.DefaultTableType = 'R' 
				loResAux.AddCursor( "SAPCtaCteProvOPConf" ) 
				lcXmlAux = loResAux.Save("SAPCtaCteProvOPConf") 
				loResAux.Reset() 
				loResAux = Null 

				Use in SAPCtaCteProvOPConf 
			Else 
				This.Err.setnew( 2, "No se pudo crear la tabla SAPCtaCteProvOPConf" ) 
			EndIf 
		EndIf 

		*-- prepara datos y subentidades
		If This.IsOk 
			* If This.XmlToRes( lcXml) 
			If This.XmlToRes( lcXmlAux) 
				This.PrepararSubEnt()
			EndIf 
		EndIf 

		*-- valida
		If This.IsOk 
			This.Validar( beTipoValInse)
		EndIf 

		*-- Valido que exista la Tabla en el Xml 
		If This.IsOk
			If Not This.Res.IsTable("SAPCtaCteProvOPConf") 
				This.Err.setnew( 2, "No existe la tabla SAPCtaCteProvOPConf" ) 
			EndIf 
		EndIf 

*!*			*-- Para recuperar el IdInterno ...
*!*			If This.IsOk And !Empty(This.CampoIdInterno)
*!*				This.ObtieneyReemplazaIdInterno()
*!*			EndIf

		*-- prepara para guardar (insercion en temp.)
		If This.IsOk 
			This.PrepGuardar( beTipoValInse)
		EndIf 
		
		* If This.IsOk 
		* 	This.GenerarCursorTipoCompDet() 
		* EndIf 
		*!* Modificado 28/09/2006 Log de errores de proceso					
	
		If This.IsOk
			This.CrearErrorLogProceso()
		EndIf
		
		*-- Preparar Confirmar OP 
		If This.IsOK
			lcXmlOPConfirmar = This.SAPPrepararOPConfirmar() 
		EndIf 

		*-- si corresponde genera mensaje para BizTalk del evento actual
		If This.IsOk and This.AutoGenerarMsgBts
			This.GenerarMsgBtsFromTables( lcXml, "Upsert", "I")
		EndIf 

		*-- Solo si esta grabando en tablas temporales ...
		If This.IsOk And This.UsaManliba
			*-- Prepara para grabar en tablas temporales ...
			This.PrepGuardarMAN(beTipoValInse)
			*-- Llamo al insertar de detalles en Manliba ...
			If This.IsOk
				This.InsertarTmp()
			EndIf
		EndIf

		*-- Levanta el Res modificado y vuelve a realizar el SAVE ...
		*-- se hace depues de la inserrccion en manliba para poder utilizar 
		*-- PrepGuardarMAN para hacer otras modificaciones !!!
		If This.IsOk And !Empty(This.CampoIdInterno)
			This.Res.Reqformats     = 'DS.ADO'
			This.Res.ReqFormatsUpda = 'UP.ADO'
			lcXml = This.Res.Save(This.NomEntidad,'*')
		EndIf

		*!* Se realiza la transacción de a un comprobante
		If This.IsOk
			lcXmlErrorLogProc = This.CicloTransaccionConfirmar (lcXmlOPConfirmar)
		EndIf

		*!* Modificado 28/09/2006 Log de errores de proceso	
		*!* Se Invoca siempre sin controlar error
		If Not Empty(lcXmlErrorLogProc)
			This.InsertarLogError(lcXmlErrorLogProc, "ErrorLogProc")
		EndIf

		If Used ("ErrorLogProc")
			Use in ErrorLogProc
		EndIf		

		*-- Elimina las tablas de Manliba .... para no dejar basura aunqie triga error
		If This.UsaManliba
			This.EliminarTmp()
		EndIf

		* If Used("TipoCompDet") 
		* 	Use In TipoCompDet 
		* EndIf 

		lcXmlOPConfirmar 		= null 
		
		lcXmlAux 				= null 

		lcXmlErrorLogProc 		= null

		Set MARK TO &lcOldMark.
		Set DATE TO &lcOldSetDate.


		Return Iif(This.IsOk, '', Null) 
	EndFunc

	*===================================================================
	Function CicloTransaccionConfirmar (lcXmlOPConfirmar) 
	*===================================================================
		Local loRsTodos as adodb.Recordset, loRsOPConfirmar as ADODB.Recordset 
		Local lcFilter, lcXmlError, loRsError
		Local lcXmlOPConfirmar_Aux
		Local lcXmlRet
		*!* Se envia a transaccion por comprobante
		
		With This.Global.GetResource()
			.Reqformats = "DS.ADO"
			.Defaulttabletype = "R"
			.Load (lcXmlOPConfirmar)
			
			If This.IsOk
				loRsOPConfirmar = .GetRs("OPConfirmar") 
			EndIf
		EndWith 
		
		With This.Global.GetResource()
			.Reqformats = "DS.ADO"
			.Defaulttabletype = "R"
			.Load(lcXmlOPConfirmar)
			loRsTodos = .GetRs("OPConfirmar")
		EndWith
		
		If This.IsOk
			*!* Modificado 28/09/2006 Log de errores de proceso					
			loRsError = This.Global.GetResource()
			loRsError.defaulttabletype = "C"
			loRsError.AddCursor("ErrorLogProc")
		EndIf
	
		lcXmlOPConfirmar_Aux = ''
						
		If This.IsOk and loRsTodos.RecordCount > 0
			loRsTodos.MoveFirst
			DO While Not loRsTodos.EOF				
				
				lcFilter = "NumeroSAP = '"  + loRsTodos.Fields("NumeroSAP").Value + "'"
			
				loRsOPConfirmar.Filter = lcFilter
			
				If This.IsOk
					If loRsOPConfirmar.RecordCount > 0
						*!* OPConfirmar
						With This.Global.GetResource()
							.Reqformats = "DS.ADO"
							.Defaulttabletype = "R"
							.Addrs(loRsOPConfirmar, "OPConfirmar")
							lcXmlOPConfirmar_Aux = .Save("OPConfirmar")
						EndWith
					EndIf
				EndIf
				
				lcXmlError = ''

				*-- invoca al componente transaccional y retorna
				If This.IsOk
					lcXmlError = This.InvocarT("t_OPConfirmar", lcXmlOPConfirmar_Aux) 
				EndIf
				
				*!* Se envia el Xml con uno o mas errores mediante el This.err.Msg, porque el InvocarT con error retorna Null
				*If Not Empty(lcXmlError) and Not IsNull(lcXmlError)
				If Not This.IsOk and Not Empty (This.err.Msg)
					loRsError.Load(This.err.Msg, .T.)
				EndIf
				
				loRsTodos.MoveNext
					
				lcFilter = ""
				loRsOPConfirmar.Filter = lcFilter
				
				lcXmlOPConfirmar_Aux = ''

				*!* Se resetea el error para que siga con el próximo
				This.err.Reset
			EndDo
		EndIF		
		
		lcXmlRet = ''
		
		If loRsError.IsTable("ErrorLogProc")
			loRsError.ReqFormats = "TS.ATT"
			lcXmlRet = loRsError.Save("ErrorLogProc")
		EndIf
						
		loRsTodos = null	
		loRsOPConfirmar = null	
		lcFilter = null	
		loRsError = null	
		lcXmlOPConfirmar_Aux = null	
		lcXmlError = null	
	
		Return Iif(This.IsOk, lcXmlRet, null)
			
	EndFunc	
	*===================================================================
	
	*===================================================================
	Function LeerNodo_OPConfirmar(lcXml) 
	*===================================================================
		* Busca el nodo indicado dentro del Xml, y lo convierte en cursor mediante la función XmlToCursor 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	
		*-- parsea el XML a un DOM (no genera tablas ni RS)
		If not This.Res.LoadAny( lcXml) 
			This.Err.SetFrom( This.Res.Err, This.Res.Err.Value)
		EndIf 

		*-- genera cursor/es por cada tabla contenida en el XML
		If This.IsOk
			If not This.Res.NodeToCursor("//cabecera", "SAPCtaCteProvOPConf",; 
				"Schemas\SAPCtaCteProv_OPConfirmar.xsd") 
					This.Err.SetFrom( This.Res.Err, This.Res.Err.Value)
			EndIf 
		EndIf 

 		Return Iif(This.IsOk, '', null ) 
	EndFunc 

	*===================================================================
	Function SAPPrepararOPConfirmar() 
	*===================================================================
		* Prepara el Xml para Confirmar las OP generadas en SAP 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		Local lcXmlOP 
		Local loRsCab 	as ADODB.RecordSet 
		Local loRsOP 	as ADODB.RecordSet 
		Local lnIdbCompInt, lnIdMovInt 

		If This.IsOk 
			* loRsCab 		= This.Res.GetRs("SAPCtaCteProv") 
			loRsCab 		= This.Res.GetRs("SAPCtaCteProvOPConf") 
		EndIf 
		
		If This.IsOk
			lcXmlOP = This.InvocarOtraApp( , "PAG", "OP", "CrearCursorSAPConfirmar" ) 
		EndIf 

		If This.IsOk
			This.XmltoRes(lcXmlOP) 

			If This.Res.IsTable("OPConfirmar") 
				loRsOP = This.Res.GetRs("OPConfirmar") 
			EndIf 
		EndIf

		*!* Modificado 28/09/2006 Log de errores de proceso		
		This.ErrorDatosActual = .F.
		This.ErrorDatosAnterior = .F.	

		If This.IsOk and loRsCab.RecordCount > 0 
			loRsCab.MoveFirst 
			DO While Not loRsCab.EOF And This.IsOk

				If This.IsOk
					* Modificado el 22/02/2007 se incorpora NumeroSAP del comprobante
					This.ObtenerSecuenciaCompCtaCte(TIPOCOMP_OP, loRsCab.Fields("IdEmpresa").Value, loRsCab.Fields("NroComp").Value, 0, @lnIdbCompInt, @lnIdMovInt, ;
														loRsCab.Fields("NumeroSAP").Value, "N", "")
				EndIf 

				*!* Modificado 28/09/2006 Log de errores de proceso
				If This.IsOk and !This.ErrorDatosActual
					With loRsOP 
						.AddNew
						.Fields("Idb").Value 				= lnIdbCompInt 
						.Fields("IdPago").Value 			= lnIdMovInt 
						.Fields("NroConstancia").Value 		= loRsCab.Fields("NroConstancia").Value 
						*!* 20060728 - Agregado por Diego Piña - Para hacer el control cruzado
						.Fields("NumeroSAP").value			= loRsCab.Fields("NumeroSAP").Value
						*!* Fin Diego Piña
						
*!*								.Fields("Idb").Value 				= lnIdb 
*!*								.Fields("IdMovP").Value 			= Right(loRsCab.Fields("NroSecuenciaSGC").Value, 8) 
*!*								.Fields("NroComp").Value 			= loRsCab.Fields("NroComp").Value 
*!*								.Fields("FhGeneracion").Value 		= loRsCab.Fields("FhGeneracion").Value 
*!*								.Fields("FhImpContable").Value 		= loRsCab.Fields("FhImpContable").Value 
*!*								.Fields("FhVtoBoleto").Value 		= loRsCab.Fields("FhVto").Value 
					EndWith 
				EndIf
				loRsCab.MoveNext 
				
				*!* Modificado 28/09/2006 Log de errores de proceso
				This.ErrorDatosAnterior = This.ErrorDatosActual
				This.ErrorDatosActual = .F.
			EndDo
		EndIf


		loRsCab 	= null 
		loRsOP 		= null 
		lcXmlOP 	= null 

		Return Iif(This.IsOk, This.Res.Save("OPConfirmar"), null) 
	EndFunc	

	*===================================================================
	Function t_OPConfirmar( lcXmlOPConfirmar) 
		* Método t para Confirmar las OP generadas en SAP 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcXmlError, loRs, lcXmlErrorOPConf
		
*!*			Local lcRet

*!*			lcRet = Null

*!*			*-- prepara datos y subentidades
*!*			If This.XmlToRes( lcXml)
*!*				This.PrepararSubEnt()
*!*			EndIf 

		*-- revalida
		If This.IsOk 
			This.Revalidar( beTipoValInse)
		EndIf 

*!*			*-- realiza la accion
*!*			If This.IsOk
*!*				*-- Según grabe en Manliba, llama a dos métodos diferentes.
*!*				If This.UsaManliba
*!*					lcRet = This.InsertarReal()
*!*					If This.IsOk
*!*						This.PostInsertarReal()
*!*					EndIf
*!*				Else
*!*					lcRet = This.Insertar()
*!*				EndIf
*!*			EndIf 

		*!* Modificado 28/09/2006 Log de errores de proceso
		If This.IsOk
			This.CrearErrorLogProceso() 
			If Not This.IsOk
				This.Err.SetFrom( This.Err )
			Endif
		EndIf

		lcXmlErrorOPConf = ''
		
		*- Confirmo las OP generadas en SAP 
		If This.IsOk And Not Empty(lcXmlOPConfirmar) 
			lcXmlErrorOPConf = This.InvocarOtraApp( , "PAG", "OP", "SAPConfirmar", lcXmlOPConfirmar) 
						
			*!* Se envia el Xml con uno o mas errores mediante el This.err.Msg, porque con error retorna Null
			If Not This.IsOk and Not Empty (This.Err.Msg)
				lcXmlErrorOPConf = This.Err.Msg
			EndIf
			
		EndIf

		* Agregado por Daniel Lacunza el 27/07/2006
		* ------------------------------------------
		*- Elimina el/los registro/s por NumeroSAP de SAPdXmlControlEntrada_ErrorLog si es que está/n 
		If This.IsOk And Not Empty(lcXmlOPConfirmar) 
			*!* Modificado 19/09/2006 Log de errores de proceso
			This.SAPEliminarCtrlErrorLog(lcXmlOPConfirmar, 'OPConfirmar', "N") 
			
			If Not This.IsOk 
				This.Err.SetFrom( This.Res.Err, This.Res.Err.Value) 
			EndIf 
		EndIf 		
		* ------------------------------------------

		lcXmlError = ''
				
		If Not This.IsOk
			loRs = This.Global.GetResource()
			loRs.ReqFormats = "DS.ADO"
			loRs.defaulttabletype = "C"
			loRs.Addcursor("ErrorLogProc")
			If Not Empty(lcXmlErrorOPConf) and Not IsNull(lcXmlErrorOPConf)
				loRs.Load(lcXmlErrorOPConf)
			EndIf
			lcXmlError = loRs.Save()
			
			*!* Se envia el Xml con uno o mas errores mediante el This.err.Msg, porque el InvocarT con error retorna Null
			If Not Empty(lcXmlError) and Not IsNull(lcXmlError)
				This.Err.Msg = lcXmlError
			EndIf
		EndIf
		
		loRs = Null		
		
		If Used ("ErrorLogProc")
			USE in ErrorLogProc
		EndIf
		
*!*			Return lcRet
		Return lcXmlError		
	EndFunc

	*===================================================================
	Function i_XmlControlOPConfirmar(lcXml, Interfaz, Tracking_ID) 
	*===================================================================
		* Inserta el Xml de Control de SAP de la Confirmación de OP en SAPdXmlControlEntrada 
		* y graba Log de Error en SAPdXmlControlEntrada_ErrorLog 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local LCRESULT
		Local lcXmlControlOPConfirmar 
		Local lcXmlControlAux 
		
		Local lcIdControl, ldFecha 

*!*			* Local ldFechaSvr 

*!*			* ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}')) 

		*-- limpio el Cursor (SAPXmlControlCab) 
		If Used("SAPXmlControlCab") 
			Use in SAPXmlControlCab 
		EndIf 

		*-- limpio el Cursor (SAPXmlControlDet) 
		If Used("SAPXmlControlDet") 
			Use in SAPXmlControlDet 
		EndIf 

		*-- levanto el Xml de BTS a Cursores (SAPXmlControlCab y SAPXmlControlDet) 
		If This.IsOk 
			This.LeerNodo_XmlControl(lcXml) 
		EndIf 

		*-- armo el Xml con los Cursores (SAPXmlControlCab y SAPXmlControlDet) 
		If This.IsOk 
			lcXmlControlAux = This.GenerarXmlControlAux() 
		EndIf 
	
		*-- prepara datos y subentidades
		If This.IsOk 
			If This.XmlToRes( lcXmlControlAux) 
				This.PrepararSubEnt()
			EndIf 
		EndIf 

		*-- valida
		If This.IsOk 
			This.Validar( beTipoValInse)
		EndIf 

		*-- Valido que exista la Tabla en el Xml 
		If This.IsOk
			If Not This.Res.IsTable("SAPXmlControlCab") 
				This.Err.setnew( 2, "No existe la tabla SAPXmlControlCab" ) 
			Endif
		EndIf 

		*-- Valido que exista la Tabla en el Xml 
		If This.IsOk
			If Not This.Res.IsTable("SAPXmlControlDet") 
				This.Err.setnew( 2, "No existe la tabla SAPXmlControlDet" ) 
			EndIf 
		EndIf 

*!*			*-- Para recuperar el IdInterno ...
*!*			If This.IsOk And !Empty(This.CampoIdInterno)
*!*				This.ObtieneyReemplazaIdInterno()
*!*			EndIf

		*-- prepara para guardar (insercion en temp.)
		If This.IsOk 
			This.PrepGuardar( beTipoValInse)
		EndIf 

		*-- Preparar Insertar XmlControl 
		If This.IsOK
			 lcXmlControlOPConfirmar = This.SAPPrepararXmlControl(@lcIdControl, @ldFecha) 
		EndIf 

		*-- si corresponde genera mensaje para BizTalk del evento actual
		If This.IsOk and This.AutoGenerarMsgBts
			This.GenerarMsgBtsFromTables( lcXml, "Upsert", "I")
		EndIf 

		*-- Solo si esta grabando en tablas temporales ...
		If This.IsOk And This.UsaManliba
			*-- Prepara para grabar en tablas temporales ...
			This.PrepGuardarMAN(beTipoValInse)
			*-- Llamo al insertar de detalles en Manliba ...
			If This.IsOk
				This.InsertarTmp()
			EndIf
		EndIf

		*-- Levanta el Res modificado y vuelve a realizar el SAVE ...
		*-- se hace depues de la inserrccion en manliba para poder utilizar 
		*-- PrepGuardarMAN para hacer otras modificaciones !!!
		If This.IsOk And !Empty(This.CampoIdInterno)
			This.Res.Reqformats     = 'DS.ADO'
			This.Res.ReqFormatsUpda = 'UP.ADO'
			lcXml = This.Res.Save(This.NomEntidad,'*')
		EndIf

		*-- invoca al componente transaccional y retorna
		If This.IsOk
			* lcResult = This.InvocarT("t_Insertar", lcXml) 
			lcResult = This.InvocarT("t_XmlControlOPConfirmar", lcXmlControlOPConfirmar, lcIdControl, ldFecha) 
		EndIf

		*-- Elimina las tablas de Manliba .... para no dejar basura aunqie triga error
		If This.UsaManliba
			This.EliminarTmp()
		EndIf

		lcXmlControlOPConfirmar 	= null 
		lcXmlControlAux 			= null 
		lcIdControl 				= null 
		ldFecha 					= null 

		Return Iif(This.IsOk, lcResult, Null) 
	EndFunc 

	*===================================================================
	Function t_XmlControlOPConfirmar( lcXmlControlOPConfirmar, lcIdControl, ldFecha) 
		* Método t para insertar el Xml de Control de SAP de la Confirmación de OP en SAPdXmlControlEntrada 
		* y grabar Log de Error en SAPdXmlControlEntrada_ErrorLog 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

*!*			Local lcRet

*!*			lcRet = Null

*!*			*-- prepara datos y subentidades
*!*			If This.XmlToRes( lcXml)
*!*				This.PrepararSubEnt()
*!*			EndIf 

		*-- revalida
		If This.IsOk 
			This.Revalidar( beTipoValInse)
		EndIf 

*!*			*-- realiza la accion
*!*			If This.IsOk
*!*				*-- Según grabe en Manliba, llama a dos métodos diferentes.
*!*				If This.UsaManliba
*!*					lcRet = This.InsertarReal()
*!*					If This.IsOk
*!*						This.PostInsertarReal()
*!*					EndIf
*!*				Else
*!*					lcRet = This.Insertar()
*!*				EndIf
*!*			EndIf 

		*- Inserto XmlControl 
		If This.IsOk And Not Empty(lcXmlControlOPConfirmar) 
			This.SAPXmlControlInsertar(lcXmlControlOPConfirmar) 
			If Not This.IsOk 
				This.Err.SetFrom( This.Err, This.Err.Value) 
			EndIf 
		EndIf 

		*- Grabo Log de Error 
		If This.IsOk 
			This.SAPXmlControlOPConfirmarLogError(lcIdControl, ldFecha) 
			If Not This.IsOk 
				This.Err.SetFrom( This.Err, This.Err.Value) 
			EndIf 
		EndIf 

*!*			Return lcRet
		Return Iif(This.IsOk, '', Null) 
	EndFunc

	*===================================================================
	Function SAPXmlControlOPConfirmarLogError(lcIdControl, ldFecha) 
	*===================================================================
		* Grabo el Log de Error en SAPdXmlControlEntrada_ErrorLog 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Return This.ProcEjecutar( "OPConfLogError", lcIdControl, ldFecha)

	EndFunc	
	
	
	*===================================================================
	FUNCTION SAPLeerCompOP(lcXMLOP, lcTagXMLOP)
	*-------------------------------------------------------------------
	* Creado por: Diego Piña el 14/08/2006
	* Motivo	: Traer los comprobantes asociados de una OP para anularla
	*===================================================================
		LOCAL AuxNomTabla
		
		AuxNomTabla = This.NomTabla
		This.NomTabla = "CompOP"
		
		This.ProcLeer("SAPLeerCompOP", lcXMLOP, lcTagXMLOP)
		
		This.NomTabla = AuxNomTabla
		
		Return Iif(This.IsOk, '', Null)
		
	ENDFUNC
	
	*===================================================================
	Function i_ReprocesoLote(lnIdLote)
	*===================================================================
		* Configura el lote para reproceso
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		LOCAL lcResult
		lcResult = This.ProcEjecutar( "ConfigReproceso", lnIdLote)
		Return Iif(This.IsOk, " " , Null)
		
	ENDFUNC
	
	*===================================================================
	Function ValidarConsistenciaOP(lcXmlOPInsertar, lcXmlCtaCteCancelar, lcXmlOPAnular, lcXmlCtaCteRevertirCancelar, lcXmlReporteDiaPago)
	*===================================================================
		* Diego Piña - 29/12/2006
		* Valida la consistencia de datos en los XMLs de OP
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		LOCAL loRsOPInsertar, loRsCtaCte, loRsCtaCteCancel, loRsOPAnular, loRsReverCanc, loRsRPTDiaPagoCAB, loRsRPTDiaPagoDET
		LOCAL lcFiltroError

		loRsOPInsertar 		= This.Res.GetRs("OPInsertar") 
		loRsCtaCte 			= This.Res.GetRs("CtaCte")
		loRsCtaCteCancel 	= This.Res.GetRs("CtaCteCancel")
		loRsOPAnular 		= This.Res.GetRs("OPAnular")
		loRsReverCanc 		= This.Res.GetRs("CtaCteRevertirCancelar")
		*-- Agregado por Diego Piña (22/09/2008): Inserta en Tablas de Reporte día Pago
		loRsRPTDiaPagoCAB	= This.Res.GetRs("RPTDiaPagoCAB")
		loRsRPTDiaPagoDET	= This.Res.GetRs("RPTDiaPagoDET")
		*-- Fin agregado Diego Piña (22/09/2008)
		
		SELECT DISTINCT NumeroSAP ;
		FROM ErrorLogProc INTO CURSOR OPsError ReadWrite
		
		SCAN
			
			lcFiltroError 				= "NumeroSAP = " + OPsError.NumeroSAP
			loRsOPInsertar.Filter 		= lcFiltroError
			loRsCtaCte.Filter 			= lcFiltroError
			loRsCtaCteCancel.Filter 	= lcFiltroError
			loRsOPAnular.Filter 		= lcFiltroError
			loRsReverCanc.Filter 		= lcFiltroError
			*-- Agregado por Diego Piña (22/09/2008): Inserta en Tablas de Reporte día Pago
			loRsRPTDiaPagoCAB.Filter	= lcFiltroError
			loRsRPTDiaPagoDET.Filter	= lcFiltroError
			*-- Fin agregado Diego Piña (22/09/2008)
			
			IF loRsOPInsertar.Recordcount > 0
				loRsOPInsertar.MoveFirst
				DO while Not loRsOPInsertar.EOF And This.IsOk 
					loRsOPInsertar.Delete
					loRsOPInsertar.MoveNext 
				ENDDO
			ENDIF
			
			IF loRsCtaCte.RecordCount > 0
				loRsCtaCte.MoveFirst
				DO while Not loRsCtaCte.EOF And This.IsOk 
					loRsCtaCte.Delete
					loRsCtaCte.MoveNext 
				ENDDO
			ENDIF
			
			IF loRsCtaCteCancel.RecordCount > 0
				loRsCtaCteCancel.MoveFirst
				DO while Not loRsCtaCteCancel.EOF And This.IsOk 
					loRsCtaCteCancel.Delete
					loRsCtaCteCancel.MoveNext 
				ENDDO
			ENDIF
						
			IF loRsOPAnular.RecordCount > 0
				loRsOPAnular.MoveFirst
				DO while Not loRsOPAnular.EOF And This.IsOk 
					loRsOPAnular.Delete
					loRsOPAnular.MoveNext 
				ENDDO
			ENDIF
			
			IF loRsReverCanc.RecordCount > 0
				loRsReverCanc.MoveFirst
				DO while Not loRsReverCanc.EOF And This.IsOk 
					loRsReverCanc.Delete
					loRsReverCanc.MoveNext 
				ENDDO
			ENDIF
			*-- Agregado por Diego Piña (22/09/2008): Inserta en Tablas de Reporte día Pago
			IF loRsRPTDiaPagoCAB.RecordCount > 0
				loRsRPTDiaPagoCAB.MoveFirst
				DO while Not loRsRPTDiaPagoCAB.EOF And This.IsOk 
					loRsRPTDiaPagoCAB.Delete
					loRsRPTDiaPagoCAB.MoveNext 
				ENDDO
			ENDIF
				
			IF loRsRPTDiaPagoDET.RecordCount > 0
				loRsRPTDiaPagoDET.MoveFirst
				DO while Not loRsRPTDiaPagoDET.EOF And This.IsOk 
					loRsRPTDiaPagoDET.Delete
					loRsRPTDiaPagoDET.MoveNext 
				ENDDO
			ENDIF
			*-- Fin agregado Diego Piña (22/09/2008)
			
			loRsOPInsertar.Filter 		= ""
			loRsCtaCte.Filter 			= ""
			loRsCtaCteCancel.Filter 	= ""
			loRsOPAnular.Filter 		= ""
			loRsReverCanc.Filter 		= ""
			loRsRPTDiaPagoCAB.Filter	= ""
			loRsRPTDiaPagoDET.Filter	= ""
			
		ENDSCAN

		loRsOPInsertar		= null
		loRsCtaCte			= null
		loRsCtaCteCancel	= null
		loRsOPAnular		= null
		loRsReverCanc		= null
		loRsRPTDiaPagoCAB	= null
		loRsRPTDiaPagoDET	= null

*!*			lcXmlOPInsertar				= ""
*!*			lcXmlCtaCteCancelar			= ""
*!*			lcXmlOPAnular				= ""
*!*			lcXmlCtaCteRevertirCancelar	= ""

		lcXmlOPInsertar				= This.Res.Save("OPInsertar") 
		lcXmlCtaCteCancelar			= This.Res.Save("CtaCte,CtaCteCancel")
		lcXmlOPAnular				= This.Res.Save("OPAnular")
		lcXmlCtaCteRevertirCancelar	= This.Res.Save("CtaCteRevertirCancelar")
		*-- Agregado por Diego Piña (22/09/2008): Inserta en Tablas de Reporte día Pago.
		*--	Lo siguiente es para que en el mismo XML esté la cabecera y el detalle.
		WITH This.Global.GetResource()
			.ReqFormats = "DS.ADO"
			.DefaultTableType = 'R'
*			.settabledef( 0, , ,"SAPCtaCteProv", lcXmlStruct)
			.Load(This.Res.save("RPTDiaPagoCAB"))
			.Load(This.Res.save("RPTDiaPagoDET"))
			lcXmlReporteDiaPago = .save()
		ENDWITH
		*-- Fin agregado Diego Piña (22/09/2008)

		RETURN Iif(This.IsOk, " " , Null)
		
	ENDFUNC
	
	*===================================================================
	FUNCTION i_InsertarCompsProvNoDevueltos() 
	*===================================================================
		*-07-07-08 Silvio Justiniano. 
		* Devuelve una lista XML de comp. proveedores enviados por sap y no devueltos
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		LOCAL lcXmlNoDevueltosIn, lcXmlNoDevueltosUp, lcXmlStruct1, lcXmlStruct2
		This.Res.ReqFormats = 'TS.ATT'
		IF This.ProcListar("ListarCompsProvNoDevueltos")	&&,tnDias)
			This.Res.ReqFormats = 'DS.ADO'

			IF This.IsOk
				lcXmlStruct1 = "NumeroSap C(18), Secuencia C(17), IdError i, Descrip C(50), ;
							    TipoError C(1), Origen C(1), FechaError T, ;
							    IdTipoComp I, Idb I, IdMov I"

				lcXmlStruct2 = "IdTipoComp I, Idb I, IdMov I, IdError I" 

				With This.Global.GetResource()
					.ReqFormats = "DS.ADO"
					.DefaultTableType = 'C'
					.SetTableDef("InsertarError", , ,"InsertarError", lcXmlStruct1)
					.SetTableDef("UpdateError", , ,"UpdateError", lcXmlStruct2)
					.Load(This.Res.save())
				ENDWITH
			ENDIF  	

			IF This.IsOk
				With This.Global.GetResource()
					.ReqFormats = "TS.ATT"
					.DefaultTableType = 'R'
					.AddCursor("InsertarError")
					.AddCursor("UpdateError")
					lcXmlNoDevueltosIn = .Save("InsertarError")
					lcXmlNoDevueltosUp = .Save("UpdateError")
				ENDWITH
			ENDIF	
		ENDIF
		
		IF This.isOk
			This.InvocarT("t_InsertarLogError",lcXmlNoDevueltosIn,"InsertarError",lcXmlNoDevueltosUp,"UpdateError")
		ENDIF

		Return Iif(This.isok, "", Null)

	ENDFUNC 


	*===================================================================
	FUNCTION i_InsertarFaltantesEnSgc()		
	*===================================================================
		*-10-07-08 Silvio Justiniano 
		* Devuelve un XML con los nroSap que no entraron en sgc desde SAP
		*04/06/2013 ERS 2774  Leonardo Ranieli, Baufest Declaración de Variables: LoRes
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		LOCAL lcXmlFaltantesEnSgc, lcParametro, lcPathControl, loParametro
		Local LoRes

		&& Traemos el path y el archivo ctrlProveed.txt
		loParametro  = This.CrearNuevaEnt("ParametrosImp")
		If This.IsOk
			lcPathControl= loParametro.ObtenerParam(16) 
			If Not loParametro.IsOk 
				This.Err.SetFrom(loParametro.Err) 
			EndIf
		ENDIF
		loParametro = null
		

		*--Creamos cursor para guardar lo que se levanta desde el txt
		CREATE CURSOR cargaControl (Sociedad C(4), FhGenerac C(8), FhImpCont C(8), ;
									FhVencim c(8), Importe C(14), SecSgc C(17), ;
									nroLegal C(10), Ejercicio C(4), NumeroSap C(18))
								
		IF FILE(lcPathControl)			
			APPEND FROM &lcPathControl DELIMITED WITH TAB
			REPLACE ALL NumeroSAP WITH ALLTRIM(Ejercicio) + ALLTRIM(Sociedad) + ALLTRIM(NroLegal)
		ELSE
			This.Err.setnew( 2, "Archivo de control de interfaz proveedor SAP-SGCFacturación no encontrado" ) 
			RETURN null
		ENDIF	

		SELECT NumeroSap FROM cargaControl WHERE !ISALPHA(LEFT(NumeroSap,1)) INTO CURSOR curNumeroSap 

		* Generamos un XML con los numeros SAP
		loRes = Createobject("cRes")
		loRes.ReqFormats = "TS.ATT"
		loRes.AddCursor("curNumeroSap")
		lcXml = loRes.Save()
		loRes.Reset()
		loRes = Null

		*--Cerramos los cursores 
		USE IN SELECT("cargaControl")
		USE IN SELECT("curNumeroSap")

		*--Ejecutamos el SP
		This.Res.ReqFormats = 'TS.ATT'
		If This.proclistar("ListarFaltantesEnSgc",lcXml,"curNumeroSap")
			lcXmlFaltantesEnSgc = This.res.Save()
		Endif

		*--Si todo salió ok, borramos el txt
		DELETE FILE &lcPathControl

		*--Insertamos en logs errores
		IF This.isOk
			This.InvocarT("t_InsertarLogError",lcXmlFaltantesEnSgc,"FaltanEnSgc")
		ENDIF

		Return Iif(This.isok, This.res.Save(), Null)
	ENDFUNC 

	*===================================================================
	FUNCTION t_InsertarLogError(tcXml1, tcTag1, tcXml2, tcTag2)
	*===================================================================
		This.InsertarLogError(tcXml1, tcTag1)

		IF This.IsOk AND TYPE("tcXml2") = "C" AND TYPE("tcTag2") = "C"
			This.UpdateLogError(tcXml2, tcTag2)
		ENDIF
		
		Return Iif(This.IsOk, '', Null)
	ENDFUNC 

	*===================================================================
	FUNCTION UpdateLogError(tcXml, tcTag)
	*===================================================================
	* Actualizo fechaerror en el Log de Error de Proceso
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.ProcEjecutar("UpdateLogProceso", tcXml, tcTag) 
		
		Return Iif(This.IsOk, '', Null) 
	ENDFUNC	
	
	*===================================================================
	FUNCTION RPTDiaPago()
	*===================================================================
	* Diego Piña (19/09/2008)
	* Armar los datos para las tablas del Reporte de Días de Pago
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	* Modificado por: María Silvia Ingalina - Accenture Team
	* Se modifica la vble lcFhPago por FhVto
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	 
		Local loRsOPCab 			as ADODB.RecordSet 
		Local loRsOPDet 			as ADODB.RecordSet
		Local loRsRPTCab			as ADODB.RecordSet 
		Local loRsRPTDet			as ADODB.RecordSet
		LOCAL loRsRPTDiaPagoOPCab	as ADODB.RecordSet
		LOCAL loRsRPTDiaPagoOPDet	as ADODB.RecordSet
		
		LOCAL lcEstructura
		LOCAL lnIdb, lnIdp, lcFhContable, lcFhVto, lnIdEmpresa, lnIdRegion
		LOCAL lcXMLPreparaDatos, lcXmlDet, lcXmlResutl, lcXmlAuxCAB, lcXmlAuxDET
		
		LOCAL loRPTDiaPago 			as Object
		
		This.ErrorDatosActual = .F.
		This.ErrorDatosAnterior = .F.
		
		*-- Crea el recordset de la cabecera del Reporte
		Create Cursor RPTDiaPagoCAB (Id I, Idp I, SS I, FhImpContable D, FhVto D, Idb I, Monto Y, NumeroSAP c(18))
		With This.Global.GetResource()
			.SetReqFormats("DS.ADO")
			.AddCursor ("RPTDiaPagoCAB", "RPTDiaPagoCAB")
			lcXmlAuxCAB = .save()
		EndWith 
		IF USED ("RPTDiaPagoCAB") AND This.IsOK
			USE IN RPTDiaPagoCAB
		ENDIF
		IF This.IsOK
			With This.Global.GetResource()
				.SetReqFormats("DS.ADO")
				.Defaulttabletype = "R"
				.Load(lcXmlAuxCAB)
				loRsRPTCab = .GetRs("RPTDiaPagoCAB")
			ENDWITH
		ENDIF

		*-- Crea el recordset del detalle del Reporte
		IF This.IsOk
			CREATE CURSOR RPTDiaPagoDET (Id I, IdTipoComp I, Idb I, IdMov I, Monto Y, NumeroSAP c(18))
			WITH This.Global.GetResource()
				.SetReqFormats("DS.ADO")
				.AddCursor("RPTDiaPagoDET", "RPTDiaPagoDET")
				lcXmlAuxDET = .save()
			ENDWITH
			IF USED ("RPTDiaPagoDET")
				USE IN RPTDiaPagoDET
			ENDIF
			IF This.IsOK
				With This.Global.GetResource()
					.SetReqFormats("DS.ADO")
					.Defaulttabletype = "R"
					.Load(lcXmlAuxDET)
					loRsRPTDet = .GetRs("RPTDiaPagoDET")
				ENDWITH
			ENDIF
		ENDIF
		
				
		*-- Creo el recordset de la cabecera de OPs y filtro dejando solo las activas
		IF This.IsOk
			If This.Res.IsTable("OPInsertar") 
				loRsOPCab = This.Res.GetRs("OPInsertar") 
				loRSOPCab.Filter = 'Estado =' + "'V'" 
			ENDIF
		EndIf 

		*-- Creo el recordset del detalle de comprobantes de OP
		IF This.IsOk
			If This.Res.IsTable("OPDetInsertar") 
				loRsOPDet = This.Res.GetRs("OPDetInsertar") 
			EndIf 
		ENDIF
		

		*-- CICLAR POR OP
		If This.IsOk and loRsOPCab.RecordCount > 0 
			loRsOPCab.MoveFirst 
			DO While Not loRsOPCab.EOF And This.IsOk
			 
				*-- Defino variables para la cabecera: lnIdp, lnIdb, lcFhVto
					IF This.IsOk
						lnIdp 		= loRsOPCab.Fields("idp").Value
						lnIdEmpresa	= loRsOPCab.Fields("idempresa").Value
						lnIdRegion	= loRsOPCab.Fields("idregion").Value
						lnIdb		= loRsOPCab.Fields("idb").Value
						lcFhVto	    = loRsOPCab.Fields("fhVencimiento").Value
					ENDIF
				*-- Fin Defino variables
				
				*-- Armo el XML del detalle para pasar al servicio
					IF This.IsOk
						loRsOPDet.Filter = "idbop = " + Alltrim(Str(loRsOPCab.Fields("idb").Value)) + ;
											" and idpago = " + Alltrim(Str(loRsOPCab.Fields("idpago").Value))
		
						lcXmlDet = This.Res.Save("OPDetInsertar")
					ENDIF
				*-- Fin Armo XML

				*-- Invoco Servicio RPTDiaPago
					IF This.IsOk
						loRPTDiaPago = This.CrearNuevaEnt('RPTDiaPago')
						If This.IsOk
							lcXMLPreparaDatos = loRPTDiaPago.PrepararDatosInsertar(lnIdEmpresa, lnIdRegion, lnIdp, lcFhVto, lcXmlDet, "OPDetInsertar")
							If Not loRPTDiaPago.IsOk
								This.ErrorDatosActual = .T.								
								This.CargarErrorLogProceso (loRsOPCab.Fields("NumeroSAP").Value, ;
										"Error al preparar los datos para el Reporte de día de Pago: " + loRPTDiaPago.Err.Msg, "D", "O", null, null, null, null, 45)
								*This.Err.SetFrom( loRPTDiaPago.Err )
							EndIf
						ENDIF
					EndIf
				*-- Fin Invocación

				*-- Prepara el XML resultante del servicio a dos RescordSETs
					IF This.IsOk AND Not This.ErrorDatosActual
						With This.Global.GetResource()
							.Reqformats = "DS.ADO"
							.Defaulttabletype = "R"
							.Load (lcXMLPreparaDatos)
							IF This.IsOk
								loRsRPTDiaPagoOPCab = .GetRs("RPTDiaPagoCab")
								loRsRPTDiaPagoOPDet = .GetRs("RPTDiaPagoDet")
							EndIf
						ENDWITH
					EndIf
				*-- Fin Prepara el XML
				 
				*-- Agrega registros de Cabecera a RecordSet general
					IF loRsRPTDiaPagoOPCab.RecordCount > 0 AND This.IsOk AND Not This.ErrorDatosActual
						loRsRPTDiaPagoOPCab.MoveFirst
						DO WHILE NOT loRsRPTDiaPagoOPCab.EOF And This.IsOk
							loRsRPTCab.AddNew
							loRsRPTCab.Fields("Id").Value 				= loRsRPTDiaPagoOPCab.Fields("Id").Value
							loRsRPTCab.Fields("Idp").Value 				= loRsRPTDiaPagoOPCab.Fields("Idp").Value
							loRsRPTCab.Fields("SS").Value 				= loRsRPTDiaPagoOPCab.Fields("SS").Value
							loRsRPTCab.Fields("FhImpContable").Value 	= loRsRPTDiaPagoOPCab.Fields("FhImpContable").Value
							loRsRPTCab.Fields("FhVto").Value 			= loRsRPTDiaPagoOPCab.Fields("FhVto").Value
							loRsRPTCab.Fields("Idb").Value 				= loRsRPTDiaPagoOPCab.Fields("Idb").Value
							loRsRPTCab.Fields("Monto").Value 			= loRsRPTDiaPagoOPCab.Fields("Monto").Value
							loRsRPTCab.Fields("NumeroSAP").Value 		= loRsOPCab.Fields("NumeroSAP").Value
							loRsRPTDiaPagoOPCab.MoveNext 
						ENDDO
						
						IF loRsRPTDiaPagoOPDet.RecordCount > 0
							loRsRPTDiaPagoOPDet.MoveFirst
							DO WHILE NOT loRsRPTDiaPagoOPDet.EOF AND This.IsOk
								loRsRPTDet.AddNew
								loRsRPTDet.Fields("Id").Value 			= loRsRPTDiaPagoOPDet.Fields("Id").Value
								loRsRPTDet.Fields("IdTipoComp").Value 	= loRsRPTDiaPagoOPDet.Fields("IdTipoComp").Value
								loRsRPTDet.Fields("Idb").Value 			= loRsRPTDiaPagoOPDet.Fields("Idb").Value
								loRsRPTDet.Fields("IdMov").Value 		= loRsRPTDiaPagoOPDet.Fields("IdMov").Value
								loRsRPTDet.Fields("Monto").Value 		= loRsRPTDiaPagoOPDet.Fields("Monto").Value
								loRsRPTDet.Fields("NumeroSAP").Value 	= loRsOPCab.Fields("NumeroSAP").Value
								loRsRPTDiaPagoOPDet.MoveNext
							ENDDO
						ENDIF
					ENDIF
				*-- Fin Agrega Registros
				
				*-- Elimino objetos creados
					loRsRPTDiaPagoOPCab = null
					loRsRPTDiaPagoOPDet = null
					loRPTDiaPago = null
					loRsOPDet.Filter = ""
				*-- Fin Elimino objetos creados
				
				This.ErrorDatosAnterior = This.ErrorDatosActual
				This.ErrorDatosActual = .F.	
				
				loRsOPCab.MoveNext
			ENDDO
		ENDIF		
		*-- FIN CICLO
		
		IF This.IsOK AND loRsRPTCab.RecordCount > 0
			loRsRPTCab.UpdateBatch
			loRsRPTDet.UpdateBatch 
		ENDIF
		
		*-- Grabo en un XML los recordset genéricos.
			IF This.Isok
				WITH This.Global.GetResource()
					.ReqFormats = "DS.ADO"
					.Defaulttabletype = "R"
					.AddRs(loRsRPTCab, "RPTDiaPagoCAB")
					.AddRs(loRsRPTDet, "RPTDiaPagoDET")
					lcXmlResutl = .save()
				ENDWITH
			ENDIF
		*-- Fin Grabo en un XML
		
		*-- Inserto el XML en el Res
			IF This.IsOK
				* Sirve para el método ValidarConsistenciaOP
				* Las tablas se llaman RPTDiaPagoCAB y RPTDiaPagoDET
				This.XmltoRes(lcXmlResutl) 
			ENDIF
		*-- Fin Inserto el XML en el Res
			
		*-- Elimino objetos creados
			loRsRPTCab	= null
			loRsRPTDet	= null
			loRsOPCab	= null
			loRsOPDet	= null
			lcXmlAuxCAB	= null
			lcXmlAuxDET	= null
		*-- Fin Elimino objetos creados
		
		Return Iif(This.IsOk, lcXmlResutl, Null) 
	ENDFUNC
	
	*===================================================================
	FUNCTION LeerRangoEnvioCompSap()
	*-------------------------------------------------------------------
	* Creado por: Silvio Justiniano el 14/10/2008
	* Motivo	: Lee el rango actual para envio de comp. a sap
	*===================================================================
		LOCAL lcCursorDefault

		lcCursorDefault= This.NomTabla
		This.NomTabla = "curRango"
		
		This.ProcLeer("LeerRangoEnvioCompSap")
		
		This.NomTabla = lcCursorDefault
		
		Return Iif(This.IsOk, This.Res.Save(), Null)
		
	ENDFUNC
	
	*===================================================================
	FUNCTION ModificarRangoEnvioCompSap(tdFechaD, tdFechaH)
	*===================================================================
	* Creado por: Silvio Justiniano el 14/10/2008
	* Modifica el rango actual para envio de comp. a sap
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.ProcEjecutar("ModificarRangoEnvioCompSap",tdFechaD,tdFechaH) 
		
		Return Iif(This.IsOk, '', Null) 
	ENDFUNC	
	

EndDefine 


************************************************************************************
Define Class SAPCtaCteProv As CWrapper Olepublic 
************************************************************************************

	*===============================================================================
	Function Insertar(lcxmlerr,lcterminal,lcReqFormats, lcXml, Interfaz, Tracking_ID) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_Insertar(lcXml, Interfaz, Tracking_ID); 
			))
	EndFunc 
	*===============================================================================¨
	*===============================================================================
	Function XmlControlInsertar(lcxmlerr,lcterminal,lcReqFormats, lcXml, Interfaz, Tracking_ID) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_XmlControlInsertar(lcXml, Interfaz, Tracking_ID); 
			))
	EndFunc 
	*===============================================================================
	*===============================================================================
	Function OPInsertar(lcxmlerr,lcterminal,lcReqFormats, lcXml, Interfaz, Tracking_ID) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_OPInsertar(lcXml, Interfaz, Tracking_ID); 
			))
	EndFunc 
	*===============================================================================
	*===============================================================================
	Function XmlControlOPInsertar(lcxmlerr,lcterminal,lcReqFormats, lcXml, Interfaz, Tracking_ID) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_XmlControlOPInsertar(lcXml, Interfaz, Tracking_ID); 
			))
	EndFunc 
	*===============================================================================
*!*		*===============================================================================
*!*		Function OPAnular(lcxmlerr,lcterminal,lcReqFormats, lcXml) 
*!*		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*			Return This.retornarresultado( @lcxmlerr, ;
*!*				Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
*!*				This.bizent.i_OPAnular(lcXml); 
*!*				))
*!*		EndFunc 
*!*		*===============================================================================
	*===============================================================================
	Function OPConfirmar(lcxmlerr,lcterminal,lcReqFormats, lcXml, Interfaz, Tracking_ID) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_OPConfirmar(lcXml, Interfaz, Tracking_ID); 
			))
	EndFunc 
	*===============================================================================
	*===============================================================================
	Function XmlControlOPConfirmar(lcxmlerr,lcterminal,lcReqFormats, lcXml, Interfaz, Tracking_ID) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_XmlControlOPConfirmar(lcXml, Interfaz, Tracking_ID); 
			))
	EndFunc 
	*===============================================================================
	*===============================================================================
	Function ProcesarProv(lcxmlerr,lcterminal,lcReqFormats, lcParam) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_ProcesarProv(lcParam); 
			))
	EndFunc 
	*===============================================================================
	*===============================================================================
	Function ProcesarOP(lcxmlerr,lcterminal,lcReqFormats, lcParam) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_ProcesarOP(lcParam); 
			))
	EndFunc 
	*===============================================================================
	*===============================================================================
	Function CargarErrorLogProceso(lcxmlerr, lcterminal, lcReqFormats, lcNumeroSAP, lcDescrip, lcTipoError, lcOrigen) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_CargarErrorLogProceso(lcNumeroSAP, lcDescrip, lcTipoError, lcOrigen); 
			))
	EndFunc 
	*===============================================================================
	*===============================================================================
	Function ReprocesoLote(lcxmlerr, lcterminal, lcReqFormats, lnIdLote) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_ReprocesoLote(lnIdLote); 
			))
	EndFunc 
	*===============================================================================
	*===============================================================================
	Function SAPEliminaModificaRepositorio(lcxmlerr, lcterminal, lcReqFormats, lcXml, lcNomTabla, lcSP, lcOrigen) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.SAPEliminaModificaRepositorio(lcXml, lcNomTabla, lcSP, lcOrigen); 
			))
	EndFunc 
	*===============================================================================
	*===============================================================================
	*=========================================================================================
	* Creado por Claudia para el control de partidas SAP - 10-05-2007
	*=========================================================================================
	 Function SAPTXTInsertar(lcxmlerr, lcterminal, lcReqFormats, lcTXT,lcFaltantes,lcOrigen) 
	*=========================================================================================
	Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.SAPTXTInsertar(lcTXT,lcFaltantes,lcOrigen); 
			))
	EndFunc 
	*===============================================================================
	*===============================================================================
	*(07/07/2008)Silvio Justiniano: Esto es una parte del proceso de automatización de los controles de proveedores
	*Corre la query de comps. enviados y no devueltos
	*===============================================================================
	Function InsertarCompsProvNoDevueltos(lcxmlerr,lcterminal,lcReqFormats)&&, lnDias) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_InsertarCompsProvNoDevueltos()))
	EndFunc 
	
	*===============================================================================
	*(10/07/2008)Silvio Justiniano: Comprueba la integridad SAP-SGC
	*===============================================================================
	Function InsertarFaltantesEnSgc(lcxmlerr,lcterminal,lcReqFormats)	
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_InsertarFaltantesEnSgc()))
	EndFunc 

	*===============================================================================
	*(14/10/2008)Silvio Justiniano: Lee el rango actual para envio de comp. a sap
	*===============================================================================
	Function LeerRangoEnvioCompSap(lcxmlerr,lcterminal,lcReqFormats)	
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.LeerRangoEnvioCompSap()))
	EndFunc 

	*=================================================================================
	*(14/10/2008)Silvio Justiniano: Mofifica el rango actual para envio de comp. a sap
	*=================================================================================
	Function ModificarRangoEnvioCompSap(lcxmlerr,lcterminal,lcReqFormats, ldFechaD,ldFechaH)	
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.ModificarRangoEnvioCompSap(ldFechaD,ldFechaH)))
	EndFunc 

EndDefine 

