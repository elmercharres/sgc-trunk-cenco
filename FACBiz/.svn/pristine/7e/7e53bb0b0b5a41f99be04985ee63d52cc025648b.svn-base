**************************************************************************************
* BizSAPCtaCteCli.prg 
* Clase para la recepción de información desde SAP a la Cuenta Corriente de Clientes 
**************************************************************************************
#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"
**************************************************************************************
Define class BizSAPCtaCteCli as BizSAPCtaCte 
**************************************************************************************

	NomEntidad = "SAPCtaCteCli" 
	DataServer = "FAC"
	PrefijoSp  = "SAPCtaCteCli_" 
	
	lnLongPrefijo = 4
	* Array de nombres de las subentidades 
	* Protected nomsubent[1] 
	* nomsubent[1] = "SAPCtaCteCli..." 
	
	*-Claudia Antoniow Torrico - 22/03/2007
	* Agrego esto para el repositorio de Clientes
	*===================================================================
	Function i_Insertar(lcXml, Interfaz, Tracking_ID) 
	*===================================================================
	* Inserta el Xml de SAP en la tabla de Repositorio de Clientes
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		LOCAL lcResult
		lcResult = This.ProcEjecutar( "InsertarxXMLCliRep", lcXml)
		Return Iif(This.IsOk, " " , Null)
		
	EndFunc

* Modificado para el repositorio de clientes -22-03-2007 - Claudia Antoniow
*!*		*===================================================================
*!*		Function i_Insertar(lcXml, Interfaz, Tracking_ID) 
*!*		*===================================================================
*!*			* Inserta el Xml de SAP en la Cuenta Corriente de Clientes 
*!*			*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*			*-- Preparar Insertar Facturas/Notas 

*!*			Local lcXmlCtaCte, lcXmlInsertar, lcXmlModificar 
*!*			Local lcXmlMoviStock 
*!*			
*!*			Local lcXmlAux 
*!*			Local loResAux as ADODB.RecordSet 
*!*			Local lcXmlErrorLogProc
*!*			
*!*			Local lcOldSetDate, lcOldMark

*!*			*-- 25/10/2006 Configuracion del formato de fecha para que tome AAAA-MM-DD 
*!*			*   en lugar del formato convencional con '/' Gabriel González

*!*			lcOldMark    = Set('MARK')
*!*			lcOldSetDate = SET('DATE')
*!*			Set Mark TO '/'
*!*	*	    Set Date to french  && Formato dd/mm/aa
*!*		    Set Date YMD		 && Formato YYYY/mm/DD

*!*	*!*			* Local loRsSAPCtaCteCli As ADODB.RecordSet 
*!*	*!*			Local lnCC 
*!*	*!*			Local lcOrigen 

*!*			* Local ldFechaSvr 

*!*			* ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}')) 

*!*			*-- limpio el Cursor (SAPCtaCteCli) 
*!*			If Used("SAPCtaCteCli") 
*!*				Use in SAPCtaCteCli 
*!*			EndIf 

*!*			*-- levanto el Xml de BTS a Cursor (SAPCtaCteCli) 
*!*			If This.IsOk 
*!*				This.LeerNodo_Insertar(lcXml) 
*!*			EndIf 

*!*			*-- armo el Xml con el Cursor (SAPCtaCteCli) 
*!*			If This.IsOk 
*!*				If Used("SAPCtaCteCli") 
*!*					loResAux = This.Global.GetResource() 
*!*					loResAux.SetReqFormats( "DS.ADO" ) 
*!*					loResAux.DefaultTableType = 'R' 
*!*					loResAux.AddCursor( "SAPCtaCteCli" ) 
*!*					lcXmlAux = loResAux.Save("SAPCtaCteCli") 
*!*					loResAux.Reset() 
*!*					loResAux = Null 
*!*					
*!*					Use in SAPCtaCteCli 
*!*				Else 
*!*					This.Err.setnew( 2, "No se pudo crear la tabla SAPCtaCteCli" ) 
*!*				EndIf 
*!*			EndIf 
*!*			
		
	*===================================================================
	Function i_ProcesarClie(lcParam) 
	*===================================================================
		* Procesa los comprobantes del Repositorio de clientes
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
* 		Local lcXmlInsertar, 
		Local lcXmlInsertar, lcXmlModificar, lcXmlCtaCte 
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
		Local lcOldMark, lcOldSetDate    
		
		Set Step On
************************************************************************
* AGREGADO POR EL DESARROLLO DEL REPOSITORIO - 22-03-2007 - Claudia A.
************************************************************************
		IF THIS.ISOK
			This.Res.ReqFormats = "TS.ATT"
			This.proclistarex("ListarxCliRep")
			This.Res.ReqFormats = "DS.ADO"
		ENDIF
		IF This.IsOk
			lcXmlStruct = "CC I, Codigo I, SubCodigo I, FhGeneracion c(10), FhImpContable c(10), FhVto c(10), " ;
					+ "FhAnulacion c(10), IdTipoCompDet I, NroComp c(12), NroSecuenciaSGC c(14), MontoSIMP N(17,2), " ;
					+ "Impuestos N(17,2), Origen c(1), Estado c(1), NumeroSap c(18), Procesando c(1), Usuario c(50), " ;
					+ "Terminal c(15), Ts c(24)"
			With This.Global.GetResource()
				.ReqFormats = "DS.ADO"
				.DefaultTableType = 'C'
				.settabledef( 0, , ,"SAPCtaCteCli", lcXmlStruct)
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
				.AddCursor("SAPCtaCteCli")
				lcXmlAux = .save()
			ENDWITH
		ENDIF	
	**************************************************************************
	* FIN AGREGADO POR EL DESARROLLO DEL REPOSITORIO - 22-03-2007 - Claudia A.
	**************************************************************************
		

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
			If Not This.Res.IsTable("SAPCtaCteCli") 
				This.Err.setnew( 2, "No existe la tabla SAPCtaCteCli" ) 
			Endif
		Endif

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
*!*			Endif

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
* **    Claudia A. -22-03-2007		
* 		Agrego esto que Gabriel lo seteó más arriba porque es para que las fechas ingresen en el formato del repositorio
*       
* **    		
*!*			*-- 26/10/2006 Configuracion del formato de fecha para que tome DD/MM/AAAA
*!*			*   en lugar del formato convencional con '/' Gabriel González
*!*			
		lcOldMark    = Set('MARK')
		lcOldSetDate = SET('DATE')
		Set Mark TO '/'
	    Set Date to french  && Formato dd/mm/aa

		*!* Modificado 18/09/2006 Log de errores de proceso					
		If This.IsOk
			This.CrearErrorLogProceso()
		EndIf

		If This.IsOK
			 lcXmlInsertar = This.SAPPrepararFacturasTercerosInsertar() &&Revisado
		EndIf 


		*-- Preparar Modificar Facturas/Notas 
		If This.IsOK 
			 lcXmlModificar = This.SAPPrepararFacturasTercerosModificar("SAPCtaCteCli", "C") &&Revisado
		EndIf 

		*-- Preparar CtaCteCli 
		If This.IsOK
			 lcXmlCtaCte = This.SAPPrepararCtaCteCli() &&Revisado
		EndIf 

	 	*- Acá va el Preparar MoviStock 
		If This.IsOK
			lcXmlMoviStock = This.SAPPrepararMoviStock(lcXmlModificar) &&Revisado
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
SET STEP ON
		*!* Se realiza la transacción de a un comprobante
		If This.IsOk
			lcXmlErrorLogProc = This.CicloTransaccion (lcXmlCtaCte, lcXmlInsertar, lcXmlModificar, lcXmlMoviStock)
		EndIf
			
		*!* Modificado 20/09/2006 Log de errores de proceso	
		*!* Se Invoca siempre sin controlar error
		If Not Empty(lcXmlErrorLogProc)
			This.InsertarLogError(lcXmlErrorLogProc, "ErrorLogProc")
		EndIf

		*!* Agregado Para Repositorio -26-03-2007- Claudia A.
		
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
			This.SAPEliminaModificaRepositorio(lcXmlErrorTec, lcTagErrorTec, "EliminarxClieRep", "C")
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
			This.SAPEliminaModificaRepositorio(lcXmlAux, 'SAPCtaCteCli', "ModificarxClieRep", "C")
			IF NOT This.IsOk
				This.Err.SetFrom(This.Res.Err, This.Res.Err.Value)
			ENDIF
		ENDIF
		**************************
		*- FIN UPDATE PROCESANDO
		**************************

*!*			If Used("TipoCompDet")
*!*				Use In TipoCompDet
*!*			EndIf
*!*			

		If Used ("ErrorLogProc")
			Use in ErrorLogProc
		EndIf		
		
		If Used ("ErrTecnicos")
			USE in ErrTecnicos
		EndIf
		
		
		lcXmlCtaCte 	= null 
		lcXmlInsertar 	= null 
		lcXmlModificar 	= null 
		lcXmlMoviStock 	= null 
		
		lcXmlAux 		= null 
		
		lcXmlErrorLogProc = null

		*-- Vuelvo los seteos a como estaban. Gabriel González		
		Set MARK TO &lcOldMark
		Set DATE TO &lcOldSetDate 
		
		Return Iif(This.IsOk, '', Null) 
	EndFunc

	*===================================================================
	Function CicloTransaccion (lcXmlCtaCte, lcXmlInsertar, lcXmlModificar, lcXmlMoviStock) 
	*===================================================================
	

		Local loRsTodos as adodb.Recordset, loRsCtaCte as ADODB.Recordset, loRsInsertar as ADODB.Recordset 
		Local loRsModificar as ADODB.Recordset, loRsMoviStock as ADODB.Recordset 
		Local lcFilter, lcXmlError, loRsError,lcEstructura
		Local lcXmlCtaCte_Aux, lcXmlInsertar_Aux, lcXmlModificar_Aux, lcXmlMoviStock_Aux, lcXmlMoviStock_ADO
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
			.Load (lcXmlCtaCte)
			.Load (lcXmlInsertar)
			.Load (lcXmlModificar)
			.Load(lcXmlMoviStock_ADO)
			
			If This.IsOk
				loRsCtaCte    = .GetRs("CtaCteCliente")
				loRsInsertar  = .GetRs("FacComprobaTerInsertar")
				loRsModificar = .GetRs("FacComprobaTerModificar")
				loRsMoviStock = .GetRs("MoviStock")
			EndIf
		EndWith 
		
		With This.Global.GetResource()
			.Reqformats = "DS.ADO"
			.Defaulttabletype = "R"
			.Load(lcXmlCtaCte)
			loRsTodos = .GetRs("CtaCteCliente")
		EndWith
		
		If This.IsOk
			*!* Modificado 18/09/2006 Log de errores de proceso					
			loRsError = This.Global.GetResource()
			loRsError.defaulttabletype = "C"
			loRsError.AddCursor("ErrorLogProc")
		EndIf
	
		lcXmlCtaCte_Aux = ''
		lcXmlInsertar_Aux = ''
		lcXmlModificar_Aux = ''
		lcXmlMoviStock_Aux = ''
				
		If This.IsOk and loRsTodos.RecordCount > 0
			loRsTodos.MoveFirst
			DO While Not loRsTodos.EOF
			
				*-- Se guarda el nro SAP para psarlo a la transacción y loguear si da 
				*-- error el movimiento de stock
				lcNumeroSAP = loRsTodos.Fields("NumeroSAP").Value
				
				lcFilter = "NumeroSAP = '"  + loRsTodos.Fields("NumeroSAP").Value + "'"
			
				loRsCtaCte.Filter = lcFilter
				loRsInsertar.Filter = lcFilter 
				loRsModificar.Filter = lcFilter
				
				lcFilter = "IdTipoCompDet = " +  Alltrim(Str(loRsTodos.Fields("idtipocompext").Value)) + ;
							" and Idbi = " + Alltrim(Str(loRsTodos.Fields("idbcompint").Value)) + ;
							" and IdMov = " + Alltrim(Str(loRsTodos.Fields("IdMovInt").Value)) 
				
				loRsMoviStock.Filter = lcFilter
			
				If This.IsOk
					If loRsCtaCte.RecordCount > 0 and (loRsInsertar.RecordCount > 0 or loRsModificar.RecordCount > 0)
						*!* CtaCte
						With This.Global.GetResource()
							.Reqformats = "DS.ADO"
							.Defaulttabletype = "R"
							.Addrs(loRsCtaCte, "CtaCteCliente")
							lcXmlCtaCte_Aux = .Save("CtaCteCliente")
						EndWith
					EndIf

					If loRsCtaCte.RecordCount > 0 and loRsInsertar.RecordCount > 0
						*!* Insertar
						With This.Global.GetResource()
							.Reqformats = "DS.ADO"
							.Defaulttabletype = "R"
							.Addrs(loRsInsertar, "FacComprobaTerInsertar")
							lcXmlInsertar_Aux = .Save("FacComprobaTerInsertar")
						EndWith
					EndIf

					If loRsCtaCte.RecordCount > 0 and loRsModificar.RecordCount > 0				
						*!* Modificar
						With This.Global.GetResource()
							.Reqformats = "DS.ADO"
							.Defaulttabletype = "R"
							.Addrs(loRsModificar, "FacComprobaTerModificar")
							lcXmlModificar_Aux = .Save("FacComprobaTerModificar")
						EndWith
					EndIf

					*!* Diego Piña: Se cambió en el IF el RS Insertar por el Modificar ya que los comprobantes que insertan
					*!* no mueven sttock y si los que modifican.
					If loRsCtaCte.RecordCount > 0 and loRsModificar.RecordCount > 0 and loRsMoviStock.RecordCount > 0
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
					lcXmlError = This.InvocarT("t_Insertar", lcXmlCtaCte_Aux, lcXmlInsertar_Aux, ;
									lcXmlModificar_Aux, lcXmlMoviStock_Aux, lcNumeroSAP) 
				EndIf
				
				
				*!* Se envia el Xml con uno o mas errores mediante el This.err.Msg, porque el InvocarT con error retorna Null
				*If Not Empty(lcXmlError) and Not IsNull(lcXmlError)
				If Not This.IsOk and Not Empty (This.err.Msg)
					loRsError.Load(This.err.Msg, .T.)
				EndIf
				
				loRsTodos.MoveNext
					
				lcFilter = ""
				loRsCtaCte.Filter = lcFilter
				loRsInsertar.Filter = lcFilter 
				loRsModificar.Filter = lcFilter
				loRsMoviStock.Filter = lcFilter
				
				lcXmlCtaCte_Aux = ''
				lcXmlInsertar_Aux = ''
				lcXmlModificar_Aux = ''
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
		loRsCtaCte = null	
		loRsInsertar = null	
		loRsModificar = null	
		loRsMoviStock = null	
		lcFilter = null	
		lcXmlError = null	
		loRsError = null	
		lcXmlCtaCte_Aux = null	
		lcXmlInsertar_Aux = null	
		lcXmlModificar_Aux = null	
		lcXmlMoviStock_Aux = null	
		lcXmlMoviStock_ADO = null	
		lcXmlError = null	
	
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
			If not This.Res.NodeToCursor("//cabecera", "SAPCtaCteCli",; 
				"Schemas\SAPCtaCteCli_Insertar.xsd") 
					This.Err.SetFrom( This.Res.Err, This.Res.Err.Value)
			EndIf 
		EndIf 

 		Return Iif(This.IsOk, '', null ) 
	EndFunc 

	*===================================================================
	Function SAPPrepararCtaCteCli() 
	*===================================================================
		* Prepara el Xml de la Cuenta Corriente de Clientes 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	
		Local lcXmlCtaCte 
		Local loRsCab 		as ADODB.RecordSet 
*!*			Local loRsCabTot	as ADODB.recordset 
		Local loRsCtaCte 	as ADODB.RecordSet 
		Local loRsFacTerceros as ADODB.RecordSet 
*!*			Local loRsDoc	 	as ADODB.recordset
*!*			Local loRsAsoc	 	as ADODB.recordset		
*!*			Local loRsReemp	 	as ADODB.Recordset 
		Local loCtaCte		as Object 
		Local lnIdNro, lcDC, lnSigno 
*!*			Local lnSigno, lctablas, lnIdNro, lcIRA, lcDC, lnIdbAnt , lcFiltro 
		Local lnIdTipoComp 
		Local i 
		Local lnCCAnt, lnCodigoAnt, lnSubCodigoAnt 
		Local lnIdb, lnIdEmpresa, lnIdRegion, lnIdCliente, lnIdSucursal 
		Local lcFiltro, lnIdMovInt 
		Local lcOldMark    
		Local lcOldSetDate 
		
		*-- 03/11/2006 Configuracion del formato de fecha para que tome AAAA-MM-DD 
		*   en lugar del formato convencional con '/' Gabriel González
		
		lcOldMark    = Set('MARK')
		lcOldSetDate = SET('DATE')
		Set Mark TO '/'
	    *Set Date to french  && Formato dd/mm/aa
   	    Set Date YMD		 && Formato YYYY/mm/DD

		
		i = 0 
		lnCCAnt = 0 
		lnCodigoAnt = 0 
		lnSubCodigoAnt = 0 
		
*!*			If This.IsOk 
*!*				This.GenerarCursorTipoCompDet() 
*!*			EndIf 
		
		If This.IsOk
		* loRsCab 	= This.Res.GetRs(This.NomTabla) 
			loRsCab 	= This.Res.GetRs("SAPCtaCteCli") 
*!*				loRsCabTot 	= This.Res.GetRs("FACNotaFijo")
*!*				loRsDoc 	= This.Res.GetRs("NotaDoc")
*!*				If This.Res.IsTable("NotaPFAsoc")
*!*					loRsAsoc	= This.Res.GetRs("NotaPFAsoc")
*!*				EndIf
		EndIf

		* Levanto el RecorSet FacComprobaTerInsertar para pegarle el IdFact en el IdMovInt de la Cta. Cte. 
		* para el caso de Servicios 
		If This.IsOk 
			If This.Res.IsTable("FacComprobaTerInsertar") 
				loRsFacTerceros = This.Res.GetRs("FacComprobaTerInsertar") 
			EndIf 
		EndIf
		
		If This.IsOk
			* loCtacte = This.CrearNuevaEnt('CtaCte') 
			loCtaCte = This.CrearNuevaEnt('CtaCteCliente') 
			
			If This.IsOk
				* lcXmlCtaCte = loCtaCte.i_CrearCursoresReemp() 
				lcXmlCtaCte = loCtaCte.CrearCursoresSAP() 
				
				If Not loCtaCte.IsOk
					This.Err.SetFrom( loCtaCte.Err )
				EndIf
			EndIf
		EndIf 
		
		If This.IsOk
			This.XmltoRes(lcxmlCtaCte)

			If This.Res.IsTable("CtaCteCliente") 
				loRsCtaCte = This.Res.GetRs("CtaCteCliente") 
			EndIf 
			
*!*				If This.Res.IsTable("CtaCteReemp")
*!*					loRsReemp 	= This.Res.GetRs("CtaCteReemp")
*!*				EndIf
		EndIf

*!*			If This.IsOk
*!*				lnIdNro = loCtaCte.ObtenerNroCtaCteCli(loRsCab.RecordCount) - loRsCab.RecordCount 
*!*			
*!*				If Not loCtaCte.IsOk
*!*					This.Err.SetFrom( loCtaCte.Err, loCtaCte.Err.Value)
*!*				EndIf
*!*			EndIf				

		If This.IsOk and loRsCab.RecordCount > 0

			If This.IsOk
				lnIdNro = loCtaCte.ObtenerNroCtaCteCli(loRsCab.RecordCount) - loRsCab.RecordCount 
			
				If Not loCtaCte.IsOk
					This.Err.SetFrom( loCtaCte.Err, loCtaCte.Err.Value)
				EndIf
			EndIf				


			*!* Modificado 18/09/2006 Log de errores de proceso		
			This.ErrorDatosActual = .F.
			This.ErrorDatosAnterior = .F.
			
			loRsCab.MoveFirst 
			* loRsCabTot.MoveFirst 
			i = 1 
			DO While Not loRsCab.EOF And This.IsOk
			
				If This.IsOk 
					If loRsCab.Fields("Origen").Value = 'S' 
						*!* Modificado 18/09/2006 Log de errores de proceso
						lnIdTipoComp = This.ObtenerIdTipoComp(loRsCab.Fields("IdTipoCompDet").Value, ;
											loRsCab.Fields("NumeroSAP").Value, "C") 
					Else 
						lnIdTipoComp = Val(Left(loRsCab.Fields("NroSecuenciaSGC").Value, 2)) 
					Endif 
				Endif 
			
				* If (InList(loRsCab.Fields("IdTipoComp").Value,7,8) And This.GeneraCtaCte) or loRsCab.Fields("IdTipoComp").Value = 37 
				* If Not (InList(loRsCab.Fields("IdTipoComp").Value,7,8) And Not This.GeneraAsiento) 

				* If InList(lnIdTipoComp, 5, 7, 8) 
				If InList(lnIdTipoComp, TIPOCOMPFACTURAS, TIPOCOMPNOTAS_CREMP, TIPOCOMPNOTAS_DBEMP) 
					* lcFiltro = "IdTipoComp = " + Rtrim(Str(loRsCab.Fields("IdTipoComp").Value))
					* lcFiltro = lcFiltro + " And Idb = " + Rtrim(Str(loRsCab.Fields("Idb").Value))
					* lcFiltro = lcFiltro + " And IdNota = " + Rtrim(Str(loRsCab.Fields("IdNota").Value))

					* lcIRA 	= This.CodigoIRA(loRsCab.Fields("TipoNota").Value)
					lcDC 	= This.ObtenerDebitoCredito(lnIdTipoComp) 
					lnSigno = IIf(lcDC == "D", 1, -1) 

					* Obtengo el Idb a partir del CC 
					* If This.isOk and (loRsCab.Fields("Idb").Value <> lnIdbAnt)
					*!* Modificado 18/09/2006 Log de errores de proceso
					If This.IsOk and (loRsCab.Fields("CC").Value <> lnCCAnt or This.ErrorDatosAnterior) 
						* This.CC = This.ObtenerCC(loRsCab.Fields("Idb").Value)
						*!* Modificado 18/09/2006 Log de errores de proceso
						This.ObtenerDatosCC(loRsCab.Fields("CC").Value, @lnIdb, @lnIdEmpresa, @lnIdRegion, ;
												loRsCab.Fields("NumeroSAP").Value, "C") 
						If This.IsOk and Not This.ErrorDatosActual
							* lnIdbAnt = loRsCab.Fields("Idb").Value
							lnCCAnt = loRsCab.Fields("CC").Value 
						EndIf 
					EndIf

					* Obtengo el IdCliente a partir del NroCliente 
					*!* Modificado 18/09/2006 Log de errores de proceso
					If This.IsOk and ((loRsCab.Fields("Codigo").Value <> lnCodigoAnt) or (loRsCab.Fields("SubCodigo").Value <> lnSubCodigoAnt ;
										or This.ErrorDatosAnterior)) 
						This.ObtenerDatosCliente(loRsCab.Fields("Codigo").Value, loRsCab.Fields("SubCodigo").Value, ;
													 @lnIdCliente, @lnIdSucursal, loRsCab.Fields("NumeroSAP").Value, "C") 

						*!* Modificado 18/09/2006 Log de errores de proceso
						If This.IsOk and Not This.ErrorDatosActual
							lnCodigoAnt = loRsCab.Fields("Codigo").Value 
							lnSubCodigoAnt = loRsCab.Fields("SubCodigo").Value 
						EndIf 
					EndIf

					If This.IsOk 
						If loRsCab.Fields("Origen").Value = 'S' 
							lcFiltro = "Prefijo = " + Left(loRsCab.Fields("NroComp").Value, this.LNLONGPREFIJO) 
							lcFiltro = lcFiltro + " And NroFactura = " + Right(loRsCab.Fields("NroComp").Value, 8) 
							lnIdMovInt = 0
							loRsFacTerceros.Filter = lcFiltro 
							IF loRsFacTerceros.RecordCount > 0
*!*									loRsFacTerceros.MoveFirst
*!*									Do While Not loRsFacTerceros.Eof
									lnIdMovInt = loRsFacTerceros.Fields("IdFact").Value 
*!*										loRsFacTerceros.MoveNext
*!*									ENDDO
							ENDIF
							loRsFacTerceros.Filter = ''  
						Else 
							lnIdMovInt = Right(loRsCab.Fields("NroSecuenciaSGC").Value, 8) 
						EndIf 
					EndIf 

					*!* Modificado 18/09/2006 Log de errores de proceso
					If This.IsOk and Not This.ErrorDatosActual
					
					*-- Formateo las fecha como AAAAMMDD
					*   06/11/06 Gabriel Gonzalez
						With loRsCtaCte
							.AddNew
							.Fields("IdNro").value			= lnIdNro + i 

							.Fields("IdEmpresa").value		= lnIdEmpresa 
							.Fields("IdRegion").value 		= lnIdRegion 
							.Fields("CC").value 			= loRsCab.Fields("CC").Value 

*!*								.Fields("IdP").value 			= Null
*!*								.Fields("Division").value 		= Null

							.Fields("IdP").value 			= 0
							.Fields("Division").value 		= 0

							.Fields("IdCliente").value      = lnIdCliente 

							.Fields("Estado").value 		= "A"
				
							.Fields("IdTipoCompInt").value 	= lnIdTipoComp 
							.Fields("IdbCompInt").value 	= lnIdb 
							
							.Fields("IdMovInt").value 		= lnIdMovInt 

							.Fields("IdTipoCompExt").value 	= loRsCab.Fields("IdTipoCompDet").Value 
							.Fields("NroCompExt").value 	= loRsCab.Fields("NroComp").Value 
							*-- Modificacion de Formato de la Fecha
							*.Fields("FhGener").value 		= loRsCab.Fields("FhGeneracion").Value 
							*.Fields("FhImpCont").value 	= loRsCab.Fields("FhImpContable").Value 
							*.Fields("FhVto").value 		= loRsCab.Fields("FhVto").Value 
							*
							.Fields("FhGener").value 		= Right(loRsCab.Fields("FhGeneracion").Value,4)  + '-' + Substr(loRsCab.Fields("FhGeneracion").Value,4,2) + '-' + Left(loRsCab.Fields("FhGeneracion").Value,2)  
							.Fields("FhImpCont").value 		= Right(loRsCab.Fields("FhImpContable").Value,4) + '-' + Substr(loRsCab.Fields("FhImpContable").Value,4,2)+ '-' + Left(loRsCab.Fields("FhImpContable").Value,2) 
							.Fields("FhVto").value 			= Right(loRsCab.Fields("FhVto").Value,4)         + '-' + Substr(loRsCab.Fields("FhVto").Value,4,2)        + '-' + Left(loRsCab.Fields("FhVto").Value,2)         
							*-- Fin 06/11/06
							.Fields("Moneda").value 		= 1
							.Fields("CoefMoneda").value 	= 1 

							.Fields("MontoMonedaOrigen").value = lnSigno * (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 
							.Fields("MontoActual").value 	   = lnSigno * (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 
							.Fields("MontoNeto").value 		   = lnSigno * loRsCab.Fields("MontoSImp").Value 
							.Fields("Impuestos").value 		   = lnSigno * loRsCab.Fields("Impuestos").Value 
							.Fields("MontoBruto").value 	   = lnSigno * (loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value) 

							.Fields("NumeroSAP").value 		   = loRsCab.Fields("NumeroSAP").Value 

							* *-- Diego Piña: (23/02/2006) - Si es NC cambiar el signo
							* *!*If loRsCab.Fields("IdTipoCompDet").Value  = 47	
							* IF loRsCab.Fields("IdTipoComp").Value = 7
							* 	.Fields("MontoMonedaOrigen").value = (-1) * loRsCabTot.Fields("TotalImp").Value 
							* 	.Fields("MontoActual").value 	   = (-1) * loRsCabTot.Fields("TotalImp").Value 
							* 	.Fields("MontoNeto").value 		   = (-1) * loRsCabTot.Fields("CFactSimpImp").Value 
							* 	.Fields("Impuestos").value 		   = (-1) * (loRsCabTot.Fields("TotalImp").Value - loRsCabTot.Fields("CFactSimpImp").Value)
							* 	.Fields("MontoBruto").value 	   = (-1) * loRsCabTot.Fields("TotalImp").Value 
							* ELSE
							* 	.Fields("MontoMonedaOrigen").value = loRsCabTot.Fields("TotalImp").Value 
							* 	.Fields("MontoActual").value 	   =  loRsCabTot.Fields("TotalImp").Value 
							* 	.Fields("MontoNeto").value 		   =  loRsCabTot.Fields("CFactSimpImp").Value 
							* 	.Fields("Impuestos").value 		   =  loRsCabTot.Fields("TotalImp").Value - loRsCabTot.Fields("CFactSimpImp").Value
							* 	.Fields("MontoBruto").value 	   =  loRsCabTot.Fields("TotalImp").Value 
							* Endif
						EndWith 
					EndIf 

*!*						If This.IsOk 
*!*							With loRsCtaCte
*!*								.AddNew
*!*								.Fields("IdNro").value				= lnIdNro + i 
*!*								.Fields("IdEmpresa").value			= loRsCab.Fields("IdEmpresa").Value 
*!*								.Fields("IdRegion").value 			= loRsCab.Fields("IdRegion").Value 
*!*								.Fields("IdP").value 				= loRsCab.Fields("IdP").Value 
*!*								.Fields("Division").value 			= loRsCab.Fields("Division").Value 
*!*								.Fields("CC").value 				= This.CC
*!*								.Fields("IdTipoCompInt").value 		= loRsCab.Fields("IdTipoComp").Value
*!*								.Fields("IdbCompInt").value 		= loRsCab.Fields("Idb").Value 
*!*								.Fields("IdMovInt").value 			= loRsCab.Fields("IdNota").Value 
*!*								.Fields("IdTipoCompAsoc").value		= null
*!*								.Fields("IdbCompAsoc").value		= null
*!*								.Fields("IdMovAsoc").value			= null
*!*								.Fields("FhGener").value 			= loRsCab.Fields("FhGeneracion").Value 
*!*								.Fields("IdTipoCompExt").value 		= loRsCab.Fields("IdTipoCompDet").Value 
*!*								.Fields("NroCompExt").value 		= Padl(loRsCab.Fields("Prefijo").Value,4,"0") + Padl(loRsCab.Fields("NroNota").Value,8,"0")
*!*								.Fields("FhVto").value 				= loRsCab.Fields("FhVigencia").Value
*!*								.Fields("FhImpCont").value 			= loRsCab.Fields("FhImpContable").Value
*!*								.Fields("Moneda").value 			= loRsCab.Fields("IdMonedaComp").Value
*!*								.Fields("CoefMoneda").value 		= loRsCab.Fields("ValorConv").Value
*!*								.Fields("MontoMonedaOrigen").value	= lnSigno * loRsCabTot.Fields("TotalImp").Value 
*!*								.Fields("MontoActual").value 		= lnSigno * loRsCabTot.Fields("TotalImpBase").Value 
*!*		* 						.Fields("MontoNeto").value 			= lnSigno * loRsCabTot.Fields("CFactSimpImpBase").Value
*!*								.Fields("MontoNeto").value 			= lnSigno * (loRsCabTot.Fields("CFactSimpImpBase").Value + loRsCabTot.Fields("ImpIntImpBase").Value) 
*!*		* 						.Fields("Impuestos").value 			= lnSigno * (loRsCabTot.Fields("TotalImpBase").Value - loRsCabTot.Fields("CFactSimpImpBase").Value)
*!*								.Fields("Impuestos").value 			= lnSigno * (loRsCabTot.Fields("TotalImpBase").Value - loRsCabTot.Fields("CFactSimpImpBase").Value - loRsCabTot.Fields("ImpIntImpBase").Value) 
*!*								.Fields("MontoBruto").value 		= lnSigno * loRsCabTot.Fields("TotalImpBase").Value 
*!*								If loRsCab.Fields("IdTipoComp").Value == TIPOCOMPNOTAS_PF
*!*									.Fields("Estado").value 		= "P"
*!*								Else
*!*									.Fields("Estado").value 		= "A"
*!*								EndIf
*!* 
*!*								If This.IsOk And ("A" $ lcIRA) 
*!*									loRsDoc.Filter 		= lcFiltro					
*!*									If (loRsDoc.RecordCount = 1) 
*!*										.Fields("IdTipoCompAsoc").value		= loRsDoc.Fields("idtipocompdoc").Value
*!*										.Fields("IdbCompAsoc").value		= loRsDoc.Fields("idbdoc").Value
*!*										.Fields("IdMovAsoc").value			= loRsDoc.Fields("idmovdoc").Value
*!*									EndIf
*!*									loRsDoc.Filter 		= ""
*!*								EndIf
*!*								
*!*							Endwith
*!*						Endif
*!*											
*!*						If This.IsOk and ("R" $ lcIRA)
*!*							If loRsCab.Fields("TipoNota").Value = TIPOCOMPDET_NOTAS_PF_NDM 
*!*								If loRsAsoc.RecordCount > 0
*!*									loRsAsoc.MoveFirst 
*!*									DO while Not loRsAsoc.EOF
*!*										loRsReemp.AddNew
*!*										loRsReemp.Fields("IdNro").value			= lnIdNro + i 
*!*										loRsReemp.Fields("IdTipoCompReem").Value= loRsAsoc.Fields("idtipocomp").Value
*!*										loRsReemp.Fields("IdbCompReem").Value 	= loRsAsoc.Fields("idb").Value
*!*										loRsReemp.Fields("IdMovReem").Value 	= loRsAsoc.Fields("idnota").Value
*!*										loRsReemp.Fields("FhReem").Value 		= loRsCab.Fields("FhImpContable").Value
*!*										loRsAsoc.MoveNext
*!*									EndDo
*!*								EndIf
*!*							Else
*!*								loRsDoc.Filter 		= lcFiltro
*!*								If loRsDoc.RecordCount > 0
*!*									loRsDoc.MoveFirst 
*!*									DO while Not loRsDoc.EOF
*!*										loRsReemp.AddNew
*!*										loRsReemp.Fields("IdNro").value			= lnIdNro + i 
*!*										loRsReemp.Fields("IdTipoCompReem").Value= loRsDoc.Fields("idtipocompdoc").Value
*!*										loRsReemp.Fields("IdbCompReem").Value 	= loRsDoc.Fields("idbdoc").Value
*!*										loRsReemp.Fields("IdMovReem").Value 	= loRsDoc.Fields("idmovdoc").Value
*!*										loRsReemp.Fields("FhReem").Value 		= loRsCab.Fields("FhImpContable").Value
*!*										loRsDoc.MoveNext
*!*									EndDo
*!*								EndIf
*!*								loRsDoc.Filter 		= ""
*!*							EndIf
*!*						EndIf
					i = i + 1 
				EndIf
				loRsCab.MoveNext 
				* loRsCabTot.MoveNext 
				
				*!* Modificado 18/09/2006 Log de errores de proceso
				This.ErrorDatosAnterior = This.ErrorDatosActual
				This.ErrorDatosActual = .F.	
				
			EndDo
		EndIf
		
		* If loRsReemp.RecordCount > 0
		* 	lcTablas = "CtaCte,CtaCteReemp"
		* Else
		* 	lcTablas = "CtaCte"
		* Endif

*!*			If Used("TipoCompDet") 
*!*				Use In  TipoCompDet 
*!*			EndIf 

		loRsCab 		= null 
		* loRsCabTot 		= null
		loCtaCte		= null 
		loRsCtaCte 		= null 
		loRsFacTerceros = null 
		* loRsDoc			= null
		* loRsAsoc			= null
		* loRsReemp			= null
		lcXmlCtaCte		= null 

	    *-- Gabriel Gonzalez. Vuelvo el seteo a su estado original
		Set Mark TO &lcOldMark.
	    Set Date to &lcOldSetDate.

	
		* Return Iif(This.IsOk, This.Res.Save(lcTablas), null) 
		Return Iif(This.IsOk, This.Res.Save("CtaCteCliente"), null) 
	EndFunc	

*!*		*===================================================================	
*!*		Function GenerarCursorTipoCompDet() 
*!*		*===================================================================
*!*			* Obtengo el Cursor TipoCompDet 
*!*			*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

*!*			Local lcXmlTipoCompDet 
*!*			
*!*			If Used("TipoCompDet") 
*!*				Use In  TipoCompDet 
*!*			EndIf 

*!*	 		Create Cursor TipoCompDet(IdTipoCompDet I, IdTipoComp I) 
*!*	 					
*!*			lcXmlTipoCompDet = This.InvocarOtraApp( , "MNL", "TipoCompDet", "Listar" ) 

*!*			If This.IsOk
*!*				With This.Global.GetResource()
*!*					.DefaultTableType = "C"
*!*					.Load(lcXmlTipoCompDet) 
*!*				Endwith
*!*			EndIf

*!*			If This.IsOk
*!*				If Used("TipoCompDet") 
*!*					Select * From TipoCompDet Where InList(IdTipoComp, 5, 7, 8) into cursor TipoCompDet &&Readwrite 
*!*					Index On IdTipoCompDet tag Ppal 
*!*				Else
*!*					This.Err.SetNew( , "No se pudieron obtener los IdTipoCompDet" ) 
*!*				EndIf
*!*			EndIf

*!*			lcXmlTipoCompDet = Null 
*!*			
*!*			Return Iif(This.IsOk, '', null) 
*!*		EndFunc
	
*!*		*===================================================================	
*!*		Function ObtenerIdTipoComp(lnIdTipoCompDet) 
*!*		*===================================================================
*!*			* Obtengo el IdTipoComp 
*!*			*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

*!*			Local lnIdTipoComp 
*!*			
*!*			If Used("TipoCompDet") 
*!*				Select TipoCompDet 
*!*				Seek lnIdTipoCompDet 
*!*				lnIdTipoComp = IdTipoComp 
*!*			Else
*!*				This.Err.SetNew( , "No se pudo obtener el IdTipoComp" ) 
*!*			EndIf

*!*			Return Iif(This.IsOk, lnIdTipoComp , null) 
*!*		EndFunc
	
*!*		*===================================================================
*!*		Function ObtenerDebitoCredito(lnIdTipoComp) 
*!*		*===================================================================
*!*			* Obtengo el Signo 
*!*			*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*			Local lcDC 

*!*			If InList(lnIdTipoComp, 5, 8) 
*!*				lcDC = "D"
*!*			Else && 7 
*!*				lcDC = "C"
*!*			Endif
*!*			
*!*			* Return lcDC
*!*			Return Iif(This.IsOk, lcDC, null) 
*!*		EndFunc

*!*		*===================================================================	
*!*		Function ObtenerDatosCC(lnCC, lnIdb, lnIdEmpresa, lnIdRegion) 
*!*		*===================================================================
*!*			* Obtengo el Idb a partir de un CC 
*!*			*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

*!*			Local loRes, lnIdb, lnIdEmpresa, lnIdRegion 
*!*			
*!*			loRes = This.Global.GetResource()
*!*			
*!*			If This.IsOk
*!*				This.InvocarOtraApp( loRes, "MNL", "CC", "LeerxCCTipo", lnCC) 
*!*			EndIf

*!*			If This.IsOk
*!*				With loRes.GetRs("CC")
*!*					If .RecordCount > 0
*!*						lnIdb 			= .Fields("Idb").Value 
*!*						lnIdEmpresa 	= .Fields("IdEmpresa").Value 
*!*						lnIdRegion 		= .Fields("IdRegion").Value 
*!*					Else
*!*						This.Err.SetNew( , "No se pudo obtener el Idb" ) 
*!*					Endif
*!*				EndWith
*!*			EndIf

*!*			loRes = Null
*!*			
*!*			Return Iif(This.IsOk, '', null) 
*!*		EndFunc

*!*		*===================================================================	
*!*		Function ObtenerDatosCliente(lnCodigo, lnSubCodigo, lnIdCliente, lnIdSucursal) 
*!*		*===================================================================
*!*			* Obtengo el IdCliente y el Idsucursal a partir de un Número de Cliente y un Número de Sucursal 
*!*			*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

*!*			Local loRes, lnIdCliente, lnIdSucursal 
*!*			
*!*			loRes = This.Global.GetResource()
*!*			
*!*			If This.IsOk
*!*				This.InvocarOtraApp( loRes, "MNC", "Cliente", "LeerxNroCliSuc", lnCodigo, lnSubCodigo) 
*!*			EndIf

*!*			If This.IsOk
*!*				With loRes.GetRs("Cliente") 
*!*					If .RecordCount > 0
*!*						lnIdCliente		= .Fields("IdCliente").Value 
*!*						lnIdSucursal 	= .Fields("IdSucursal").Value 
*!*					Else
*!*						This.Err.SetNew( , "No se pudo obtener el IdCliente" ) 
*!*					Endif
*!*				EndWith
*!*			EndIf

*!*			loRes = Null
*!*			
*!*			Return Iif(This.IsOk, '', null) 
*!*		EndFunc

	*===================================================================
	Function SAPPrepararFacturasTercerosInsertar() 
	*===================================================================
		* Preprara el Xml de la Cabecera de Facturas (Insertar) 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		*-- Preparar Insertar Facturas/Notas 
		* Local lcXmlCtaCte
		
		Local lcXmlFacTerceros 
		Local loRsCab 		as ADODB.RecordSet 
		* Local loRsCtaCte 	as ADODB.RecordSet 
		Local loRsFacTerceros as ADODB.RecordSet 
		* Local loCtaCte		as Object 
		Local loFacTerceros	as Object 
*!*			Local lnIdNro, lcDC, lnSigno 
		Local lnIdFact 
		Local lnIdTipoComp 
*!*			Local i 
		Local lnCCAnt, lnCodigoAnt, lnSubCodigoAnt 
		Local lnIdb, lnIdEmpresa, lnIdRegion, lnIdCliente, lnIdSucursal 
		Local lcOldMark, lcOldSetDate 
		* Local lnPrefijo 
		
		*-- 25/10/2006 Configuracion del formato de fecha para que tome AAAA-MM-DD 
		*   en lugar del formato convencional con '/' Gabriel González
		
		lcOldMark    = Set('MARK')
		lcOldSetDate = SET('DATE')
		Set Mark TO '/'
*	    Set Date to french  && Formato dd/mm/aa
	    Set Date YMD		 && Formato YYYY/mm/DD

*!*			
*!*			i = 0 
		lnCCAnt = -1 
		lnCodigoAnt = -1 
		lnSubCodigoAnt = -1

		If This.IsOk 
			loRsCab 		= This.Res.GetRs("SAPCtaCteCli") 
			loRSCab.Filter 	= 'Origen =' + "'S'" 	
		EndIf 
SET STEP ON
		If This.IsOk
			* loCtaCte = This.CrearNuevaEnt('CtaCteCliente') 
			loFacTerceros = This.CrearNuevaEnt('FacComprobaTer') 
			If This.IsOk
				* lcXmlCtaCte = loCtaCte.CrearCursores() 
				lcXmlFacTerceros = loFacTerceros.CrearCursorSAPInsertar() 
				* If Not loCtaCte.IsOk 
				If Not loFacTerceros.IsOk 
					* This.Err.SetFrom( loCtaCte.Err ) 
					This.Err.SetFrom( loFacTerceros.Err ) 
				EndIf
			EndIf
		EndIf 
		
		If This.IsOk
			* This.XmltoRes(lcxmlCtaCte) 
			This.XmltoRes(lcXmlFacTerceros) 

			* If This.Res.IsTable("CtaCteCliente") 
			If This.Res.IsTable("FacComprobaTerInsertar") 
				* loRsCtaCte = This.Res.GetRs("CtaCteCliente") 
				loRsFacTerceros = This.Res.GetRs("FacComprobaTerInsertar") 
			EndIf 
		EndIf

*!*			If This.IsOk
*!*				lnIdNro = loCtaCte.ObtenerNroCtaCteCli(loRsCab.RecordCount) - loRsCab.RecordCount 
*!*			
*!*				If Not loCtaCte.IsOk
*!*					This.Err.SetFrom( loCtaCte.Err, loCtaCte.Err.Value)
*!*				EndIf
*!*			EndIf

		If This.IsOk and loRsCab.RecordCount > 0 
			loRsCab.MoveFirst 
*!*				i = 1 
			
			*!* Modificado 18/09/2006 Log de errores de proceso		
			This.ErrorDatosActual = .F.
			This.ErrorDatosAnterior = .F.
			
			DO While Not loRsCab.EOF And This.IsOk
			
				*!* Modificado 15/09/2006 Log de errores de proceso
				If This.IsOk 
					lnIdTipoComp = This.ObtenerIdTipoComp(loRsCab.Fields("IdTipoCompDet").Value, ;
									loRsCab.Fields("NumeroSAP").Value, "C") 
				Endif 
			
				* If InList(lnIdTipoComp, 5, 7, 8) 
				If InList(lnIdTipoComp, TIPOCOMPFACTURAS, TIPOCOMPNOTAS_CREMP, TIPOCOMPNOTAS_DBEMP) 
*!*						lcDC 	= This.ObtenerDebitoCredito(lnIdTipoComp) 
*!*						lnSigno = IIf(lcDC == "D", 1, -1) 

					*!* Modificado 18/09/2006 Log de errores de proceso
					* Obtengo el Idb a partir del CC 
					If This.IsOk and (loRsCab.Fields("CC").Value <> lnCCAnt or This.ErrorDatosAnterior) 
						This.ObtenerDatosCC(loRsCab.Fields("CC").Value, @lnIdb, @lnIdEmpresa, @lnIdRegion, ;
												loRsCab.Fields("NumeroSAP").Value, "C") 
		
						*!* Modificado 18/09/2006 Log de errores de proceso
						If This.IsOk and !This.ErrorDatosActual
							lnCCAnt = loRsCab.Fields("CC").Value 
						Endif 

*!*							If This.IsOk 
*!*								lnPrefijo = This.ObtenerPrefijoInternoCC(lnIdb) 
*!*							EndIf 

*!*							* Obtengo los datos impositivos del CC 
*!*							If This.IsOk
*!*								If Used("DatosImp")
*!*									Use In DatosImp
*!*								Endif
*!*								
*!*								This.TraerDatosImpCC(lnIdb) 
*!*								If This.IsOk
*!*									If Used("DatosImp") And Reccount("DatosImp") > 0 then
*!*										Select * From DatosImp Where IdTipoComp = lnIdTipoComp And IdTipoCompDet = loRsCab.Fields("IdTipoCompDet").Value Into Cursor DatosImp Readwrite 
*!*										If Reccount("DatosImp") = 0 then
*!*											This.Err.setnew( , "No se pudieron obtener los datos impositivos del CC" ) 
*!*										Endif
*!*									Else
*!*										This.Err.setnew( , "No se pudieron obtener los datos impositivos del CC" ) 
*!*									Endif
*!*								Endif
*!*							Endif
					EndIf

					*!* Modificado 18/09/2006 Log de errores de proceso
					* Obtengo el IdCliente a partir del NroCliente 
					If This.IsOk and ((loRsCab.Fields("Codigo").Value <> lnCodigoAnt) or ; 
										(loRsCab.Fields("SubCodigo").Value <> lnSubCodigoAnt or This.ErrorDatosAnterior)) 
						This.ObtenerDatosCliente(loRsCab.Fields("Codigo").Value, loRsCab.Fields("SubCodigo").Value, ;
													@lnIdCliente, @lnIdSucursal, loRsCab.Fields("NumeroSAP").Value, "C") 

						*!* Modificado 18/09/2006 Log de errores de proceso
						If This.IsOk and !This.ErrorDatosActual
							lnCodigoAnt = loRsCab.Fields("Codigo").Value 
							lnSubCodigoAnt = loRsCab.Fields("SubCodigo").Value 
						EndIf 
					EndIf

					* 01/08/2006 Alejandro Valente
					* Valido que el cliente no este vacio
					If This.IsOk
						*!* Modificado 18/09/2006 Log de errores de proceso
						IF loRsCab.Fields("Codigo").Value = 0
							*!* This.Err.setnew( 123, 'El código de cliente no puede ser cero')
							This.ErrorDatosActual = .T.
							* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
							This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, "El código de cliente no puede ser cero", ;
														"D", "C", null, null, null, null, 9)
						ENDIF
					ENDIF				

					*!* Modificado 21/09/2006 Log de errores de proceso
					If This.IsOk and !This.ErrorDatosActual
						With This.CrearNuevaEnt('Contador') 
							If Not .IsOk
								This.Err.SetFrom( .Err, .Err.Value)	
								*!* Modificado 18/09/2006 Log de errores de proceso	
								This.ErrorDatosActual = .T.
								* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
								This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, .Err.Msg, "T", "C", null, null, null, null, 3)
							Else
								lnIdFact = .ObtenerIdFact(lnIdb, lnIdTipoComp) 
								If Not .IsOk
									*!* Modificado 18/09/2006 Log de errores de proceso	
									This.ErrorDatosActual = .T.
									* 25/08/2008 Diego Piña: Se agregan campos al logue de errores.
									This.CargarErrorLogProceso (loRsCab.Fields("NumeroSAP").Value, ;
																	"Función = SAPPrepararFacturasTercerosInsertar.ObtenerIdFact / " + .Err.Msg, "T", "C", ;
																	null, null, null, null, 3)
									This.Err.SetFrom( .Err, .Err.Value)
								Endif
							Endif
						Endwith
					Endif 
SET STEP ON

					*-- 06/11/2006 Gabriel Gonzalez doy vuelta los campos fecha, informandolos como yyyymmdd
					*B = Right(A,4) + Substr(A,4,2)+Left(A,2)
					*!* Modificado 15/09/2006 Log de errores de proceso
					If This.IsOk and !This.ErrorDatosActual
						* With loRsCtaCte 
						With loRsFacTerceros 
							.AddNew
							.Fields("IdTipoComp").value 		= lnIdTipoComp 
							.Fields("Idb").value 				= lnIdb 
							.Fields("IdFact").value 			= lnIdFact 
							.Fields("IdEmpresa").value 			= lnIdEmpresa 
							.Fields("IdRegion").value 			= lnIdRegion 
							.Fields("IdTipoCompDet").value 		= loRsCab.Fields("IdTipoCompDet").Value 
							.Fields("NroFactura").value 		= Right(lorscab.Fields("NroComp").Value, 8) &&Rollback "Prefijos"Right(lorscab.Fields("NroComp").Value, 9)
							*.Fields("FhGeneracion").value 		= loRsCab.Fields("FhGeneracion").Value 
							.Fields("FhGeneracion").value 		= Right(loRsCab.Fields("FhGeneracion").Value ,4) + '-' + Substr(loRsCab.Fields("FhGeneracion").Value,4,2) + '-' + Left(loRsCab.Fields("FhGeneracion").Value,2) 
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
							*--
							*.Fields("FhImpContable").value 		= loRsCab.Fields("FhImpContable").Value 
							*-- CAMBIADAS
							.Fields("FhImpContable").value 		= Right(loRsCab.Fields("FhImpContable").Value ,4) + '-' + Substr(loRsCab.Fields("FhImpContable").Value ,4,2) + '-' + Left(loRsCab.Fields("FhImpContable").Value ,2) 
									   							  
							* .Fields("IngBrutosEmp").value 	= null && Ver Actual 
							* .Fields("ImpInternosEmp").value 	= null && Ver Actual 
							*.Fields("FhVtoCaiEmp").value 		= 0 && queda sin uso 
							* .Fields("NroCaiEmp").value 		= null && queda sin uso 
							.Fields("Paginas").value 			= 1 
							.Fields("Estado").value 			= "E" 
							.Fields("Prefijo").value 			= Left(loRsCab.Fields("NroComp").Value, this.lnLongPrefijo) &&Cambio "Prefijos"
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
							* .Fields("Idp").value 				= null 
							.Fields("NroCopia").value 			= 1 
							.Fields("IdSucursal").value 		= lnIdSucursal 

							*!* Modificado 15/09/2006 Log de errores de proceso
							.Fields("NumeroSAP").value			= loRsCab.Fields("NumeroSAP").Value
							
*!*								.Fields("IdNro").value			= lnIdNro + i 
*!*								.Fields("IdEmpresa").value		= lnIdEmpresa 
*!*								.Fields("IdRegion").value 		= lnIdRegion 
*!*								.Fields("CC").value 			= loRsCab.Fields("CC").Value 
*!*								.Fields("IdP").value 			= Null
*!*								.Fields("Division").value 		= Null
*!*								.Fields("IdCliente").value      = lnIdCliente 
*!*								.Fields("Estado").value 		= "A"
*!*								.Fields("IdTipoCompInt").value 	= lnIdTipoComp 
*!*								.Fields("IdbCompInt").value 	= lnIdb 
*!*								.Fields("IdMovInt").value 		= Right(loRsCab.Fields("NroSecuenciaSGC").Value, 8) 
*!*								.Fields("IdTipoCompExt").value 	= loRsCab.Fields("IdTipoCompDet").Value 
*!*								.Fields("NroCompExt").value 	= lorscab.Fields("NroComp").Value 
*!*								.Fields("FhGener").value 		= loRsCab.Fields("FhGeneracion").Value 
*!*								.Fields("FhImpCont").value 		= loRsCab.Fields("FhImpContable").Value 
*!*								.Fields("FhVto").value 			= loRsCab.Fields("FhVto").Value 
*!*								.Fields("FhAnulacion").value 	= loRsCab.Fields("FhAnulacion").Value 
*!*								.Fields("Moneda").value 		= 1
*!*								.Fields("CoefMoneda").value 	= 1 
*!*								.Fields("MontoMonedaOrigen").value = lnSigno * (loRsCabTot.Fields("MontoSImp").Value + loRsCabTot.Fields("Impuestos").Value) 
*!*								.Fields("MontoActual").value 	   = lnSigno * (loRsCabTot.Fields("MontoSImp").Value + loRsCabTot.Fields("Impuestos").Value) 
*!*								.Fields("MontoNeto").value 		   = lnSigno * loRsCabTot.Fields("MontoSImp").Value 
*!*								.Fields("Impuestos").value 		   = lnSigno * loRsCabTot.Fields("Impuestos").Value 
*!*								.Fields("MontoBruto").value 	   = lnSigno * (loRsCabTot.Fields("MontoSImp").Value + loRsCabTot.Fields("Impuestos").Value) 
						EndWith 
					EndIf 
*!*						i = i + 1 
				EndIf
				loRsCab.MoveNext 

				*!* Modificado 15/09/2006 Log de errores de proceso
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
		loFacTerceros		= null 
		* loRsCtaCte 		= null 
		loRsFacTerceros 	= null 
		* lcXmlCtaCte		= null 
		lcXmlFacTerceros	= null 
*!*		
		* Return Iif(This.IsOk, This.Res.Save("CtaCteCliente"), null) 

		Set mark to &lcOldMark.
		Set date to &lcOldSetDate.

	
		Return Iif(This.IsOk, This.Res.Save("FacComprobaTerInsertar"), null) 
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

*!*		*===================================================================
*!*		Function SAPPrepararFacturasTercerosModificar() 
*!*		*===================================================================
*!*			* Preprara el Xml de la Cabecera de Facturas (Modificar) 
*!*			*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*			
*!*			Local lcXmlFacTerceros 
*!*			Local loRsCab 		as ADODB.RecordSet 
*!*			Local loRsFacTerceros as ADODB.RecordSet 
*!*			Local loFacTerceros	as Object 
*!*			* Local lnIdFact 
*!*			Local lnIdTipoComp 
*!*			Local lnCCAnt, lnCodigoAnt, lnSubCodigoAnt 
*!*			Local lnIdb, lnIdEmpresa, lnIdRegion, lnIdCliente, lnIdSucursal 
*!*			* Local lnPrefijo 

*!*			lnCCAnt = 0 
*!*			lnCodigoAnt = 0 
*!*			lnSubCodigoAnt = 0 

*!*			If This.IsOk 
*!*				loRsCab 		= This.Res.GetRs("SAPCtaCteCli") 
*!*				loRSCab.Filter 	= 'Origen =' + "'A'" 
*!*			EndIf 

*!*			If This.IsOk
*!*				loFacTerceros = This.CrearNuevaEnt('FacComprobaTer') 
*!*				If This.IsOk
*!*					lcXmlFacTerceros = loFacTerceros.CrearCursorSAPModificar() 
*!*					If Not loFacTerceros.IsOk 
*!*						This.Err.SetFrom( loFacTerceros.Err ) 
*!*					EndIf
*!*				EndIf
*!*			EndIf 
*!*			
*!*			If This.IsOk
*!*				This.XmltoRes(lcXmlFacTerceros) 

*!*				If This.Res.IsTable("FacComprobaTerModificar") 
*!*					loRsFacTerceros = This.Res.GetRs("FacComprobaTerModificar") 
*!*				EndIf 
*!*			EndIf

*!*			If This.IsOk and loRsCab.RecordCount > 0 
*!*				loRsCab.MoveFirst 
*!*				DO While Not loRsCab.EOF And This.IsOk
*!*				
*!*					If This.IsOk 
*!*						* lnIdTipoComp = This.ObtenerIdTipoComp(loRsCab.Fields("IdTipoCompDet").Value) 
*!*						lnIdTipoComp = Val(Left(loRsCab.Fields("NroSecuenciaSGC").Value, 2)) 
*!*					Endif 
*!*				
*!*					If InList(lnIdTipoComp, 5, 7, 8) 
*!*						* Obtengo el Idb a partir del CC 
*!*						If This.IsOk and (loRsCab.Fields("CC").Value <> lnCCAnt) 
*!*							This.ObtenerDatosCC(loRsCab.Fields("CC").Value, @lnIdb, @lnIdEmpresa, @lnIdRegion) 

*!*							* If This.IsOk 
*!*							* 	lnPrefijo = This.ObtenerPrefijoInternoCC(lnIdb) 
*!*							* EndIf 

*!*							If This.IsOk 
*!*								lnCCAnt = loRsCab.Fields("CC").Value 
*!*							Endif 
*!*						EndIf

*!*						* Obtengo el IdCliente a partir del NroCliente 
*!*						If This.IsOk and ((loRsCab.Fields("Codigo").Value <> lnCodigoAnt) or (loRsCab.Fields("SubCodigo").Value <> lnSubCodigoAnt)) 
*!*							This.ObtenerDatosCliente(loRsCab.Fields("Codigo").Value, loRsCab.Fields("SubCodigo").Value, @lnIdCliente, @lnIdSucursal) 
*!*							If This.IsOk 
*!*								lnCodigoAnt = loRsCab.Fields("Codigo").Value 
*!*								lnSubCodigoAnt = loRsCab.Fields("SubCodigo").Value 
*!*							EndIf 
*!*						EndIf

*!*						* If This.IsOk 
*!*						* 	With This.CrearNuevaEnt('Contador') 
*!*						* 		If Not .IsOk
*!*						* 			This.Err.SetFrom( .Err, .Err.Value)
*!*						* 		Else
*!*						* 			lnIdFact = .ObtenerIdFact(lnIdb, lnIdTipoComp) 
*!*						* 			If Not .IsOk
*!*						* 				This.Err.SetFrom( .Err, .Err.Value)
*!*						* 			Endif
*!*						* 		Endif
*!*						* 	Endwith
*!*						* Endif 

*!*						If This.IsOk 
*!*							With loRsFacTerceros 
*!*								.AddNew

*!*								.Fields("IdTipoComp").value 		= lnIdTipoComp 
*!*								.Fields("Idb").value 				= lnIdb 
*!*								.Fields("IdFact").value 			= Right(loRsCab.Fields("NroSecuenciaSGC").Value, 8) 
*!*								.Fields("Prefijo").value 			= Left(loRsCab.Fields("NroComp").Value, 4) 
*!*								.Fields("NroFactura").value 		= Right(loRsCab.Fields("NroComp").Value, 8) 
*!*								.Fields("FhGeneracion").value 		= loRsCab.Fields("FhGeneracion").Value 
*!*								.Fields("FhImpContable").value 		= loRsCab.Fields("FhImpContable").Value 
*!*								.Fields("MontoPendiente").value 	= loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value 
*!*								.Fields("MontoOriginal").value 		= loRsCab.Fields("MontoSImp").Value + loRsCab.Fields("Impuestos").Value 
*!*							EndWith 
*!*						EndIf 
*!*					EndIf
*!*					loRsCab.MoveNext 
*!*				EndDo
*!*			EndIf

*!*			If This.IsOk 
*!*				loRSCab.Filter 	= '' 
*!*			EndIf 
*!*			
*!*			loRsCab 			= null 
*!*			loFacTerceros		= null 
*!*			loRsFacTerceros 	= null 
*!*			lcXmlFacTerceros	= null 

*!*			Return Iif(This.IsOk, This.Res.Save("FacComprobaTerModificar"), null) 
*!*		EndFunc	

*!*		*===============================================================================================================
*!*		Function SAPPrepararMoviStock(lcXML) 
*!*		*---------------------------------------------------------------------------------------------------------------	
*!*		*-- (08/05/06) Hecho x Diego Piña: Especificación sacada de la reunión del día 7/11/2005 con el equipo de logística (Gerardo Colacce)
*!*		*===============================================================================================================
*!*			LOCAL lcEstructura
*!*			LOCAL lcXmlStock, lcXmlNMS
*!*			Local lcXmlFacturas, lcXmlArticulos, lcXMLIdb, lcXmlCC, lcXmlID, lxXmlArti, lcXMLArts 
*!*			Local loRSArts as ADODB.RecordSet 
*!*			
*!*			If Used("FactArticulos") 
*!*				Use In FactArticulos 
*!*			EndIf 

*!*			IF This.IsOk
*!*				WITH This.Global.GetResource()
*!*					.defaulttabletype = 'C'
*!*					.ReqFormats = 'DS.ADO'
*!*					.Load(lcXML) 
*!*				Endwith
*!*			Endif
*!*			
*!*			IF This.IsOk
*!*				SELECT idtipocomp, idb, idfact, nrofactura, prefijo, fhgeneracion ;
*!*				FROM FacComprobaTerModificar INTO CURSOR FactArticulos ReadWrite
*!*			Endif
*!*			
*!*			*!* Busco los artículos de las facturas
*!*			IF This.IsOk
*!*				WITH This.Global.GetResource()
*!*					.DefaultTableType = 'C'
*!*					.ReqFormats = 'TS.ATT'
*!*					.AddCursor('FactArticulos')
*!*					lcXmlFacturas = .Save()
*!*				ENDWITH
*!*			Endif
*!*			
*!*			IF This.IsOk
*!*				lcXmlArticulos = This.ListarArticulos(lcXmlFacturas, 'FactArticulos')
*!*			Endif
*!*			
*!*			If This.IsOk
*!*				WITH This.Global.GetResource()
*!*					lcEstructura = "idtipocomp I, idb I, idfact I, idtipocompdet I, fhgeneracion D, prefijo C(4), ";
*!*			      				 + "nrofactura C(8), id I, scanning C(20), uxb I, cantidad N(15,3), kilos N(18,3), ";
*!*			      				 + "costounitario Y, Emision C(1)"
*!*					.DefaultTableType = 'C'
*!*					.SetTableDef ("Articulos", , ,"Articulos", lcEstructura)
*!*					.ReqFormats = 'DS.ADO'
*!*					.load(lcxmlArticulos)
*!*				Endwith
*!*			Endif
*!*			
*!*			*!* Busco datos de los CC
*!*			IF This.IsOk
*!*				SELECT DISTINCT idb FROM Articulos INTO CURSOR idb
*!*				WITH This.Global.GetResource()
*!*					.DefaultTableType = 'C'
*!*					.ReqFormats = 'TS.ATT'
*!*					.AddCursor ('idb')
*!*					lcXMLIdb = .save()
*!*				Endwith
*!*				
*!*				IF This.IsOk
*!*					lcXmlCC = This.InvocarOtraAPP( "TS.ATT", "MNL", "CC", "ListarxXmlIdb", lcXMLIdb, 'idb') 
*!*				Endif
*!*				
*!*				IF This.IsOk
*!*					WITH This.Global.GetResource()
*!*						lcEstructura = "Idb I, CC I, PD c(1)"
*!*						.defaultTableType = 'C'
*!*						.SetTableDef(0, , ,"CC", lcEstructura)
*!*						.load(lcXmlCC)
*!*					Endwith
*!*				Endif
*!*			Endif
*!*			
*!*			*!* Busco datos de los Artículos
*!*			IF This.IsOk
*!*				SELECT DISTINCT id FROM Articulos INTO CURSOR Arts

*!*				WITH This.Global.GetResource()
*!*					.DefaultTableType = 'C'
*!*					.ReqFormats = 'TS.ATT'
*!*					.AddCursor("Arts") 
*!*					lcXmlID = .Save()
*!*				Endwith
*!*			
*!*				IF This.IsOk
*!*					lxXmlArti = This.InvocarOtraAPP( "TS.ATT", "MNA", "ArtiAtributos", "ListarXmlPesIngPiezasxId", lcXmlID, 'Arts') 
*!*				Endif
*!*				
*!*				IF This.IsOk
*!*					WITH This.Global.GetResource()
*!*						lcEstructura = "id I, Pesable C(1), IngresoPiezas c(1)"
*!*						.DefaultTableType = 'C'
*!*						.ReqFormats = 'DS.ADO'
*!*						.SetTableDef(0, , ,"CaractArti", lcEstructura)
*!*						.load(lxXmlArti)
*!*					Endwith
*!*				Endif
*!*			Endif
*!*			
*!*			*!* Armo el curosr final de donde voy a llenar los datos de la estructura para mover stock
*!*			IF This.IsOk
*!*				SELECT a.idtipocomp, a.idb, a.idfact, a.nrofactura, a.prefijo, a.fhgeneracion, c.emision, c.idtipocompdet, ;
*!*						b.PD, c.Scanning, c.id, c.Uxb, c.cantidad, c.costounitario, d.Pesable, d.IngresoPiezas ;
*!*				FROM FacComprobaTerModificar a ;
*!*				INNER JOIN CC b ON a.idb = b.idb ;
*!*				INNER JOIN Articulos c ON a.idtipocomp = c.idtipocomp AND a.idb = c.idb AND a.idfact = c.idfact ;
*!*				INNER JOIN CaractArti d ON d.id = c.id ;
*!*				INTO CURSOR FactArticulos ReadWrite
*!*				
*!*	*!*				this.res.reset()
*!*	*!*				this.Res.AddCursor("FactArticulos") 
*!*	*!*				If Not This.Res.IsTable("FactArticulos") 
*!*	*!*					This.Err.setnew( , "No existe la tabla SAPCtaCteCli en el Xml enviado por SAP" ) 
*!*	*!*				Endif

*!*				With This.Global.GetResource()
*!*					.DefaultTableType = 'C'
*!*					.ReqFormats = 'DS.ADO'
*!*					.AddCursor("FactArticulos")
*!*					lcXMLArts = .save()
*!*				Endwith

*!*				With This.Global.GetResource()
*!*					.DefaultTableType = 'R'
*!*					.ReqFormats = 'DS.ADO'
*!*					.Load(lcXMLArts)
*!*					loRsArts = .GetRs("FactArticulos")
*!*				EndWith
*!*			Endif

*!*			If This.IsOk
*!*				* Create Cursor movistock(fecha d,idtipocompdet i,idbi i,idstockd i,idstockh i,Idb i,nrocomprobante i,idmov i,scanning c(20),uxb i,prefijo c(4),Id i,cantidad i,unidades i,motivo c(1),costorep N(15,3)	)
*!*				lcXmlNMS = This.InvocarOtraAPP( "DS.ADO", "SGL", "MoviStock", "Nuevo")
*!*				If This.IsOk
*!*					With This.Global.GetResource()
*!*						.ReqFormats = "DS.ADO"
*!*						.DefaultTableType = "C"
*!*						.Load(lcXmlNMS)
*!*						Zap In MoviStock
*!*					Endwith
*!*				Endif
*!*			Endif

*!*			If This.IsOk And (loRSArts.RecordCount > 0)
*!*				loRSArts.MoveFirst
*!*				Do While Not loRSArts.Eof
*!*					IF loRsArts.Fields("Emision").Value = 'N'
*!*						* Según las últimas definiciones, aunque sea PD mueve stock 
*!*						* IF loRSArts.Fields("PD").Value = 'N'
*!*							Select MoviStock
*!*							Append Blank
*!*							Replace fecha 			With	loRSArts.Fields("FhGeneracion").Value
*!*							Replace idtipocompdet 	With	loRSArts.Fields("IdTipoCompDet").Value
*!*							Replace idbi 			With	loRSArts.Fields("Idb").Value
*!*							Replace idstockd 		With	8
*!*							Replace idstockh 		With	0
*!*							Replace Idb 			With	loRSArts.Fields("Idb").Value
*!*							Replace idmov 			With	loRSArts.Fields("IdFact").Value
*!*							Replace prefijo 		With	Int(Val(loRSArts.Fields("Prefijo").Value))
*!*							
*!*							*-- Se completa en el t_insertar
*!*							Replace nrocomprobante 	With	loRSArts.Fields("NroFactura").value
*!*							Replace Id 				With	loRSArts.Fields("Id").Value

*!*							*-- Siempre va a ser PD, por lo tanto se tiene que completar el scanning y el uxb con lo que viene.
*!*							*-- Si fuese local se tendría que completar el scanning en blanco y el uxb con 1
*!*							IF LoRSArts.Fields("PD").value = 'S'
*!*								Replace scanning 	With	loRSArts.Fields("Scanning").Value
*!*								Replace uxb 		With	loRSArts.Fields("Uxb").Value && Si es PD, sino 1
*!*							ELSE
*!*								Replace scanning 	With	""
*!*								Replace uxb 		With	1
*!*							ENDIF
*!*										
*!*	*!*						IF loRSArts.Fields("Pesable").value = 'S'
*!*								&& Si es Pesable o no, el dato viene en cantidad siempre.
*!*								Replace cantidad	With	loRSArts.Fields("Cantidad").Value
*!*	*!*						ELSE
*!*	*!*							Replace Cantidad 	With	loRSArts.Fields("Cantidad").Value
*!*	*!*						ENDIF

*!*				*!*			Replace unidades 		With	IIF(loRSArts.fields("Kilos").value = 0, loRSArts.Fields("Cantidad").Value, 0)
*!*							Replace motivo 			With	'G'
*!*							Replace costorep		With	loRSArts.Fields("costounitario").Value
*!*						* ENDIF
*!*					ENDIF
*!*					loRSArts.MoveNext
*!*				ENDDO
*!*				loRSArts.MoveFirst
*!*			ENDIF
*!*			If This.IsOk
*!*				WITH This.Global.GetResource() 
*!*					.ReqFormats = 'TS.ATT' 
*!*					.AddCursor('MoviStock')
*!*					lcXmlStock = .Save('MoviStock')
*!*				Endwith
*!*			Endif

*!*			If Used("FactArticulos") 
*!*				Use In FactArticulos 
*!*			EndIf 

*!*			If Used("Articulos") 
*!*				Use In Articulos 
*!*			EndIf 

*!*			If Used("Idb") 
*!*				Use In Idb 
*!*			EndIf 

*!*			If Used("CC") 
*!*				Use In CC 
*!*			EndIf 

*!*			If Used("Arts") 
*!*				Use In Arts 
*!*			EndIf 

*!*			If Used("CaractArti") 
*!*				Use In CaractArti 
*!*			EndIf 

*!*			If Used("MoviStock")
*!*				Use In MoviStock
*!*			Endif

*!*			If Used("FacComprobaTerModificar") 
*!*				Use In FacComprobaTerModificar 
*!*			EndIf 

*!*			loRsArt			= Null
*!*			lcXmlNMS 		= null 
*!*			lcXmlFacturas 	= null 
*!*			lcXmlArticulos 	= null 
*!*			lcXMLIdb 		= null 
*!*			lcXmlCC 		= null 
*!*			lcXmlID 		= null 
*!*			lxXmlArti 		= null 
*!*			lcEstructura 	= null 
*!*			lcXMLArts 		= null 

*!*			Return Iif(This.IsOk, lcXmlStock, Null)
*!*		Endfunc

*!*		*===============================================================================================================
*!*		Function ListarArticulos(lcXMLFacturas, lcTagXML)
*!*		*---------------------------------------------------------------------------------------------------------------	
*!*		*-- (08/05/06) Hecho x Diego Piña: Lista los artículos de las facturas de artículos que entran al SGC
*!*		*===============================================================================================================	
*!*			Local lcReqFormats 
*!*			* Local lcXml 
*!*			
*!*			This.Res.Reset 
*!*			
*!*			lcReqFormats = This.Res.ReqFormats 
*!*			
*!*			This.Res.ReqFormats = 'TS.ATT' 
*!*					
*!*			This.ProcListar("ListarArticulos", lcXMLFacturas, lcTagXML) 
*!*			
*!*			This.Res.ReqFormats = lcReqFormats 
*!*			
*!*			lcReqFormats = null 
*!*			
*!*			* Return Iif(This.IsOk, This.Res.Save('Articulos'), Null) 
*!*			Return Iif(This.IsOk, This.Res.Save(), Null) 
*!*		ENDFUNC

	* Me traigo Métodos de ejemplo 
	*===================================================================
*!*		Function i_Insertar( lcXml)
*!*			* Inserta la entidad cuyos datos (no updategram) se especifican
*!*			* (uno o más registros)
*!*			*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*			*-- prepara datos y subentidades
*!*			If This.XmlToRes( lcXml)
*!*				This.PrepararSubEnt()
*!*			EndIf 
*!*			*-- valida
*!*			If This.IsOk 
*!*				This.Validar( beTipoValInse)
*!*			EndIf 
*!*			*-- Para recuperar el IdInterno ...
*!*			If This.IsOk And !Empty(This.CampoIdInterno)
*!*				This.ObtieneyReemplazaIdInterno()
*!*			EndIf
*!*			*-- prepara para guardar (insercion en temp.)
*!*			If This.IsOk 
*!*				This.PrepGuardar( beTipoValInse)
*!*			EndIf 
*!*			*-- si corresponde genera mensaje para BizTalk del evento actual
*!*			If This.IsOk and This.AutoGenerarMsgBts
*!*				This.GenerarMsgBtsFromTables( lcXml, "Upsert", "I")
*!*			EndIf 
*!*			*-- Solo si esta grabando en tablas temporales ...
*!*			If This.IsOk And This.UsaManliba
*!*				*-- Prepara para grabar en tablas temporales ...
*!*				This.PrepGuardarMAN(beTipoValInse)
*!*				*-- Llamo al insertar de detalles en Manliba ...
*!*				If This.IsOk
*!*					This.InsertarTmp()
*!*				EndIf
*!*			EndIf
*!*			*-- Levanta el Res modificado y vuelve a realizar el SAVE ...
*!*			*-- se hace depues de la inserrccion en manliba para poder utilizar 
*!*			*-- PrepGuardarMAN para hacer otras modificaciones !!!
*!*			If This.IsOk And !Empty(This.CampoIdInterno)
*!*				This.Res.Reqformats     = 'DS.ADO'
*!*				This.Res.ReqFormatsUpda = 'UP.ADO'
*!*				lcXml = This.Res.Save(This.NomEntidad,'*')
*!*			EndIf
*!*			*-- invoca al componente transaccional y retorna
*!*			If This.IsOk
*!*				lcResult = This.InvocarT("t_Insertar", lcXml)
*!*			EndIf
*!*			*-- Elimina las tablas de Manliba .... para no dejar basura aunqie triga error
*!*			If This.UsaManliba
*!*				This.EliminarTmp()
*!*			EndIf

*!*			Return Iif(This.IsOk, lcResult, Null)
*!*		EndFunc

	*===================================================================
	* Function t_Insertar( lcXml) 
	Function t_Insertar( lcXmlCtaCteCli, lcXmlInsertar, lcXmlModificar, lcXmlMoviStock, lcNumeroSAP) 
		* Método t para insertar el Xml de SAP en la Cuenta Corriente de Clientes 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcXmlError, loRs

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


		*!* Modificado 19/09/2006 Log de errores de proceso
		If This.IsOk
			This.CrearErrorLogProceso() 
			If Not This.IsOk
				This.Err.SetFrom( This.Err )
			Endif
		EndIf

		*- Modifico Facturas/Notas 
		If This.IsOk And Not Empty(lcXmlModificar) 
			With This.CrearNuevaEnt('FacComprobaTer') 
				*!* Modificado 19/09/2006 Log de errores de proceso
				.SAPModificar(lcXmlModificar, "C") 
				If Not .IsOk
					This.Err.SetFrom( .Err )
				Endif
			EndWith
		EndIf

		*- Inserto Facturas/Notas 
		If This.IsOk And Not Empty(lcXmlInsertar) 
			With This.CrearNuevaEnt('FacComprobaTer') 
				*!* Modificado 19/09/2006 Log de errores de proceso
				.SAPInsertar(lcXmlInsertar, "C") 
				If Not .IsOk
					This.Err.SetFrom( .Err )
				Endif
			EndWith
		EndIf

		*- Inserto en la CtaCteCliente 
		If This.IsOk And Not Empty(lcXmlCtaCteCli) 
			With This.CrearNuevaEnt('CtaCteCliente') 
				*!* Modificado 19/09/2006 Log de errores de proceso
				*!* .i_Insertar(lcXmlCtaCte) 
				.SAPInsertar(lcXmlCtaCteCli, "C")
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
										 "T", "C", null, null, null, null, 3) 
				This.Err.SetFrom( This.Err, This.Err.Value)
			EndIf
		EndIf
SET STEP ON
		*- Elimina el/los registro/s por NumeroSAP de SAPdXmlControlEntrada_ErrorLog si es que está/n 
		If This.IsOk And Not Empty(lcXmlCtaCteCli) 
			*!* Modificado 19/09/2006 Log de errores de proceso
			This.SAPEliminarCtrlErrorLog(lcXmlCtaCteCli, 'CtaCteCliente', "C") 	
			
			If Not This.IsOk 
				This.Err.SetFrom( This.Res.Err, This.Res.Err.Value) 
			EndIf 
		EndIf 
		
		*******************************************
		*- ELIMINA DEL REPOSITORIO
		* Agregado Cuando se agregó el repositorio 
		* Claudia Antoniow - 30-04-2007 -
		*******************************************
			*- Elimina registros del repositorio
			IF This.IsOk AND NOT EMPTY(lcXmlInsertar)
				This.SAPEliminaModificaRepositorio(lcXmlInsertar, 'FacComprobaTerInsertar', "EliminarxClieRep", "C")
				IF NOT This.IsOk
					This.Err.SetFrom(This.Res.Err, This.Res.Err.Value)
				ENDIF
			ENDIF
			
			*- Elimina registros del repositorio
			If This.IsOk And Not EMPTY(lcXmlModificar)
				This.SAPEliminaModificaRepositorio(lcXmlModificar, 'FacComprobaTerModificar', "EliminarxClieRep", "C")
				If Not This.IsOk
					This.Err.SetFrom( This.Res.Err, This.Res.Err.Value)
				EndIf
			ENDIF
		*******************************
		*- FIN ELIMINA DEL REPOSITORIO
		*******************************
		
	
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

	* Me traigo Métodos de ejemplo 
	*===================================================================
*!*		Function t_Insertar( lcXml)
*!*			* Inserta la entidad cuyos datos (no updategram) se especifican
*!*			* (uno o más registros)
*!*			*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*			Local lcRet

*!*			lcRet = Null
*!*			*-- prepara datos y subentidades
*!*			If This.XmlToRes( lcXml)
*!*				This.PrepararSubEnt()
*!*			EndIf 
*!*			*-- revalida
*!*			If This.IsOk 
*!*				This.Revalidar( beTipoValInse)
*!*			EndIf 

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
*!*			Return lcRet
*!*		EndFunc

	*===================================================================
	Function i_XmlControlInsertar(lcXml, Interfaz, Tracking_ID) 
	*===================================================================
		* Inserta el Xml de Control de SAP de la Cuenta Corriente de Clientes en SAPdXmlControlEntrada, 
		* y graba Log de Error en SAPdXmlControlEntrada_ErrorLog 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Local lcXmlControlInsertar ,lcResult 
*!*			Local lcXmlCtaCte, lcXmlInsertar, lcXmlModificar 
*!*			Local lcXmlMoviStock 
		Local lcXmlControlAux 
		
		Local lcIdControl, ldFecha 
		
*!*			Local lcTablas 
*!*			Local loResAux as ADODB.RecordSet 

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
			* If This.XmlToRes( lcXml) 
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

*!*			If This.IsOk 
*!*				This.GenerarCursorTipoCompDet() 
*!*			EndIf 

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

*!*			If Used("TipoCompDet") 
*!*				Use In TipoCompDet 
*!*			EndIf 

		lcXmlControlInsertar 		= null 
*!*			lcXmlCtaCte 	= null 
*!*			lcXmlInsertar 	= null 
*!*			lcXmlModificar 	= null 
*!*			lcXmlMoviStock 	= null 
		
		lcXmlControlAux				= null 
		lcIdControl 				= null 
		ldFecha 					= null 

		Return Iif(This.IsOk, lcResult, Null) 
	EndFunc 

	*===================================================================
	Function t_XmlControlInsertar( lcXmlControlInsertar, lcIdControl, ldFecha) 
		* Método t para insertar el Xml de Control de SAP de la Cuenta Corriente de Clientes en SAPdXmlControlEntrada, 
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

	*===================================================================
	FUNCTION FaltanEnSgc()		
	*===================================================================
		*-10-07-08 Silvio Justiniano 
		* Devuelve un XML con los nroSap que logearon error en sgc desde SAP
		*04/06/2013 ERS 2774  Leonardo Ranieli, Baufest Declaración de Variables: LoRes
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		LOCAL lcXmlFaltantesEnSgc, lcParametro, lcPathControl, loParametro
		Local LoRes

		&& Traemos el path y el archivo ctrlCliente.txt
		loParametro  = This.CrearNuevaEnt("ParametrosImp")
		If This.IsOk
			lcPathControl= loParametro.ObtenerParam(22) 
			If Not loParametro.IsOk 
				This.Err.SetFrom(loParametro.Err) 
			EndIf
		ENDIF
		loParametro = null
		

		*--Creamos cursor para guardar lo que se levanta desde el txt
		CREATE CURSOR cargaControl (Sociedad C(4), FhImpCont C(8), Importe N(12,2), SecSgc C(17), nroLegal C(10), Ejercicio C(4), NumeroSap C(18))
								
		IF FILE(lcPathControl)			
			APPEND FROM &lcPathControl DELIMITED WITH TAB
			REPLACE ALL NumeroSAP WITH ALLTRIM(Ejercicio) + ALLTRIM(Sociedad) + ALLTRIM(NroLegal)
		ELSE
			This.Err.setnew( 2, "Archivo de control de interfaz cliente SAP-SGCFacturación no encontrado" ) 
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


		USE IN SELECT("cargaControl")
		USE IN SELECT("curNumeroSap")

		*--Ejecutamos el SP
		This.Res.ReqFormats = 'TS.ATT'
		If This.proclistar("ListarFaltantesEnSgc",lcXml,"curNumeroSap")
			lcXmlFaltantesEnSgc = This.res.Save()
		ENDIF
		
		IF This.isOk
			This.InvocarT("InsertarLogError",lcXmlFaltantesEnSgc,"FaltanEnSgc")
		ENDIF

		*--Si todo salió ok, borramos el txt
		*DELETE FILE &lcPathControl

		Return Iif(This.isok, This.res.Save(), Null)
	ENDFUNC 

	*===================================================================
	FUNCTION t_InsertarLogError(tcXml1, tcTag1)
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

	
EndDefine 

************************************************************************************
Define Class SAPCtaCteCli As CWrapper Olepublic 
************************************************************************************
	*===============================================================================
	Function Insertar(lcxmlerr,lcterminal,lcReqFormats, lcXml, Interfaz, Tracking_ID) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_Insertar(lcXml, Interfaz, Tracking_ID); 
			))
	EndFunc 
	*===============================================================================
*!*		*===============================================================================
*!*		Function NuevoCompleto(lcxmlerr,lcterminal,lcReqFormats)
*!*		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*			Return This.retornarresultado( @lcxmlerr, ;
*!*				Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
*!*				This.bizent.i_NuevoCompleto();
*!*				))
*!*		Endfunc
*!*		*===============================================================================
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
		Function ProcesarClie(lcxmlerr,lcterminal,lcReqFormats, lcParam) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_ProcesarClie(lcParam); 
			))
	EndFunc 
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
	*(12/11/2008)Silvio Justiniano: Control interfaz cliente
	*===============================================================================
	Function FaltanEnSgc(lcxmlerr,lcterminal,lcReqFormats)	
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.FaltanEnSgc()))
	EndFunc 


EndDefine 

