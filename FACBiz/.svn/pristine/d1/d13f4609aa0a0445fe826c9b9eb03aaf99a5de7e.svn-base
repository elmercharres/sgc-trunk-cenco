***********************************************************************************
* BizSAPCompEnvioCAB .prg
* Estructura de Interface con SAP de Terceros - cabecera
***********************************************************************************
#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"
**************************************************************************************
Define class BizSAPCompEnvioCAB as CBizEntPpal
**************************************************************************************

	NomEntidad = "SAPCompEnvioCAB"
	DataServer = "FAC"
	PrefijoSp  = "SAPCompEnvioCAB_"	
*	AutoGenerarMsgBts = .T.		&& Propiedad Vieja aara que encole en Biztalk el XML
	UsarBts2004 = .T.   		&& Para que encole en Biztalk el XML
	CorteControl = 7000			&& Si es 0 no hace CorteControl, sino especificar cantidad registros
	
	* Array de nombres de las subentidades POSIBLES
	Protected nomsubent[1]
	nomsubent[1] = "SAPCompEnvioDET"


	*===================================================================
	Function i_NuevoCompleto()
	*===================================================================
		This.NuevoCompleto()
	EndFunc
	*===================================================================
	Function NuevoCompleto()
	*===================================================================
		* Devuelve una entidad nueva (en blanco) con sus detalles (estruc.vacia)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		*- - - - - Lee la cabecera
		This.Nuevo()
		If This.IsOk
			With This.CrearSubEnt(This.NomSubEnt[1])
				If not .NuevoV()
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf
		Return Iif(This.IsOk, This.Res.Save(), Null)
	Endfunc

	*===================================================================
	Function Nuevo()
	*===================================================================	
		Local ldFechaSvr
		ldFechaSvr = DATE()

		If This.ProcLeer( , Null) THEN
			*-- inserta registro en blanco
			With This.Res.GetRs(This.NomTabla) 
				.AddNew	  && agrega registro en blanco
				.UpdateBatch  && para que no considere modificaciones hasta acá
			Endwith
		EndIf
		Return This.IsOk
	ENDFUNC
	*===================================================================
	Function InsertarXML(LcXML)
	*===================================================================	
		Local loSubEnt, lcRet, loRs, LoRsDET
		
		lcRet = ""
		IF This.XMLToRes(LcXML)
			IF This.IsOk
				loRs = This.Res.GetRs ("SAPCompEnvioCAB")
				LoRsDET = This.Res.Getrs ("SAPCompEnvioDET")
			ENDIF

			With This.Global.GetCmd( This.DataServer, This.PrefijoSp)
			   .ExecuteWithRs('InsertarXML', lors, 'SAPCompEnvioCAB')
				If !.IsOk
				    This.Err.SetFrom(.Err, .Err.Value)
			    EndIf 
			EndWith   
	
			If This.IsOk
				With This.CrearSubEnt(This.NomSubEnt[1])
					.Insertar()
					If !.IsOk
					    This.Err.SetFrom(.Err, .Err.Value)
				    EndIf 
				EndWith
			EndIf
		ENDIF 	

		RETURN IIF(this.IsOk, lcret, null)
	ENDFUNC
	*===================================================================
	Function i_Insertar(lcXMLSAP, lcTag)
	*===================================================================		
		This.InsertarN(lcXMLSAP, lcTag)
	ENDFUNC
	*===================================================================
	Function i_InsertarVarios(lcXMLSAP, lcTag)
	*===================================================================		
		LOCAL lcRet
		
		lcRet = This.InsertarVarios(lcXMLSAP, lcTag)
		
		RETURN IIF(this.IsOk, lcret, null)
	ENDFUNC
	*===================================================================
	Function t_InsertarXML(LcXML)
	*===================================================================		
		LOCAL lcret

		lcret = This.InsertarXML(LcXML)

		RETURN IIF(this.IsOk, lcret, null)
	ENDFUNC
	*===================================================================
	Function InsertarVarios(lcXMLSAP, lcTag)
	* En la tabla de detalles de lcXMLSAP deben venir dos campos de mas
	* llamados IdNumero e Idb para poder relacionar las cabeceras con
	* sus detalles correspondientes.
	*===================================================================		

		Local loSubEnt, lcRet, loRs, LoRsDET, LnIncrementa, LnContador

		lcRet = ""

		IF This.XMLToRes(lcXMLSAP)
			IF This.IsOk
				loRs = This.Res.GetRs ("SAPCompEnvioCAB")
				LoRsDET = This.Res.Getrs ("SAPCompEnvioDET")
				*Asigno la cantidad de cabeceras a insertar
				LnIncrementa = LoRs.recordcount  
			ENDIF

			IF This.IsOk
				*-- Actualizo el contador
				LnContador = VAL(this.i_ObtenerNro(LnIncrementa))
				IF LnIncrementa > 0  && Si hay datos en la cabecera
					Lors.movefirst
					LnContador = (LnContador - LnIncrementa)					
					Do While (Not loRs.Eof)
						LnContador = LnContador + 1
						loRs.fields("NroSolicitud").Value = LnContador
						LoRsDet.Filter = "idb = " + STR(loRs.Fields("idb").value) + " and idnumero = " + STR(loRs.Fields("IdNumero").Value)
						IF LoRsDet.RecordCount > 0
							loRsDet.MoveFirst
							Do While (Not loRsDet.Eof)
								loRsDet.Fields("NroSolicitud").Value = LnContador 
								loRsDet.MoveNext
							EndDO
						ELSE
							lcRet = this.err.setnew (4,"No se puede procesar una cabecera sin detalle (idb " +;
										STR(loRs.Fields("idb").value) +", Idnumero " + ;
										STR(loRs.Fields("IdNumero").Value)+")")
							exit
						ENDIF 	
						loRs.MoveNext
					EndDO
				ELSE
					lcRet = this.err.setnew (3, "No hay Cabeceras que procesar.")
				ENDIF 
			ENDIF 	
			IF this.isok
				lorsdet.Filter = ""
				loRs.updatebatch()
				lorsdet.updatebatch()
				loRs.MoveFirst
				loRsDet.MoveFirst
			Endif
			
		
			*-- invoca al componente transaccional y retorna
			If This.IsOk
				lcRet = This.InvocarT("t_InsertarXML",This.Res.Save())
			Endif
		ENDIF 
		
		Return Iif(This.IsOk, lcRet, NULL)	
						
	ENDFUNC
	*===================================================================
	Function InsertarN(lcXMLSAP, lcTag)
	*===================================================================		

		Local loSubEnt, lcRet, loRs, LoRsDET, LnIncrementa, LnContador
		IF This.XMLToRes(lcXMLSAP)
			IF This.IsOk
				loRs = This.Res.GetRs ("SAPCompEnvioCAB")
				LoRsDET = This.Res.Getrs ("SAPCompEnvioDET")
			ENDIF
			 
			IF This.IsOk
				*-- Actualizo el contador
				loRs.fields("NroSolicitud").Value = VAL(this.i_ObtenerNro(1))

				IF loRsDET.RecordCount > 0
					LoRsDET.MoveFirst
					Do While (Not loRsDET.Eof)
						loRsDET.fields("NroSolicitud").Value = loRs.Fields("NroSolicitud").Value
						loRsDET.MoveNext
					EndDO
				ENDIF 
			ENDIF 	

			This.PrepararSubEnt()
			lcRet = This.Insertar()
		ENDIF
		
		Return Iif(This.IsOk, lcRet, NULL)	
						
	ENDFUNC
	
	*===================================================================
	Function i_ObtenerNro(LnIncrementa)
	*===================================================================		
	*--Obtengo el contador NroSolicitud
	* Por Necesidad se sobreescrio el metodo de la clase base OVERRIDE
	Local lcNro
	With This.Global.GetCmd( This.DataServer, This.PrefijoSp)
		lcNro = This.ProcEjecutarRET( "ObtenerId", LnIncrementa)
		If Not .IsOk
			This.Err.SetFrom( .Err, .Err.Value)
		Endif
	Endwith

	Return Iif(This.IsOk,lcNro,'')
	ENDFUNC
	
	*===================================================================
	Function LeerPendientes(lnIdEmpresa, lnidRegion, lcOrigen, ldFechaDesde, ldFechaHasta, lcEstado)
	*===================================================================
		Return This.i_LeerPendientes(lnIdEmpresa, lnidRegion, lcOrigen, ldFechaDesde, ldFechaHasta, lcEstado)
	
	ENDFUNC
	
	*===================================================================
	Function i_LeerPendientes(lnIdEmpresa, lnidRegion, lcOrigen, ldFechaDesde, ldFechaHasta, lcEstado)
	*===================================================================
		LOCAL lcXMLCab,lcTagXMLAux
		Local LCXMLSTRUCT, LCXMLAUX, LCXMLDET

		This.Res.ReqFormats = 'TS.ATT'

		IF EMPTY(ldFechaDesde)
			ldFechaDesde = NULL
		ENDIF
		IF EMPTY(ldFechaHasta)
			ldFechaHasta = NULL
		ENDIF
		
		* TRAE LOS DATOS CABECERA
		This.ProcListarEx("GenerarXMLBiztalk", lnIdEmpresa, lnIdRegion, ldFechaDesde, ldFechaHasta, lcOrigen, lcEstado)
		IF This.Isok
			lcXMLCab = This.Res.Save()
		ENDIF
		
		IF This.IsOk
			lcXmlStruct = "NroSolicitud I, OrigenSolicitud C(1), TipoComp I, IdEmpresa I, " ;
						+ "IdRegion I, Idb I, Secuencia C(17), obs C(132), FhGeneracion D, " ;
						+ "NroComprobanteRef C(13), NroDocCliente C(20), NroCliente I, " ;
						+ "NroSucursal I, IdbContable I, IdTipoBocaCont C(1)"
			With This.Global.GetResource()
				.settabledef( 0, , ,"Cabecera", lcXmlStruct)
				.DefaultTableType = 'C'
				.ReqFormats = 'TS.ATT'
				.Load(lcXMLCab)
			ENDWITH
		EndIf
		
		IF This.isOk
			SELECT nrosolicitud FROM Cabecera INTO CURSOR Solicitudes
			With This.Global.GetResource()
				.DefaultTableType = 'C'
				.ReqFormats = 'TS.ATT'
				.AddCursor('Solicitudes')
				lcXMLAux = .save()
				lcTagXMLAux = "Solicitudes"
				USE IN Solicitudes
			ENDWITH
		ENDIF
		
		IF This.IsOk
			This.Res.Reset
			With This.CrearSubEnt(This.NomSubEnt[1])
				.i_ListarxXML(lcXMLAux, lcTagXMLAux, lcOrigen)
				IF !.IsOk
					This.Err.SetFrom( .Err, .Err.Value)
				ENDIF
			ENDWITH
		Endif

		IF This.IsOk
			lcXMLDet = this.res.save()
		Endif
		
		
		Return This.i_GenerarInterfaceSugTerc(lnIdEmpresa, lnidRegion, lcOrigen, lcXMLCab, lcXMLDet)
		
	ENDFUNC
	
	*===================================================================
	Function i_ListarSolicitud (lnIdEmpresa, lnidRegion, lcOrigen, lcXMLParam, lcTagParam)
	*===================================================================
		
		LOCAL lcXMLCab,lcTagXMLAux
		Local LCXMLSTRUCT,LCXMLAUX,LCXMLDET,lcFecha,lcHora,lcFhEnvio
		
		This.Res.ReqFormats = 'TS.ATT'
		
		* TRAE LOS DATOS CABECERA
		This.ProcListarEx("ListarSolicitud", lcXMLParam, lcTagParam)
		IF This.Isok
			lcXMLCab = This.Res.Save()
		ENDIF
		
		IF This.IsOk
			lcXmlStruct = "NroSolicitud I, OrigenSolicitud C(1), TipoComp I, IdEmpresa I, " ;
						+ "IdRegion I, Idb I, Secuencia C(17), obs C(132), FhGeneracion D, " ;
						+ "NroComprobanteRef C(13), NroDocCliente C(20), NroCliente I, " ;
						+ "NroSucursal I, IdbContable I, IdTipoBocaCont C(1), Estado c(1)"
			With This.Global.GetResource()
				.settabledef( 0, , ,"Cabecera", lcXmlStruct)
				.DefaultTableType = 'C'
				.ReqFormats = 'TS.ATT'
				.Load(lcXMLCab)
			ENDWITH
		EndIf

		*!*	Alejandro Valente 10/07/2007
		*!*	Para reprocesar telegramas verifico que el estado sea "T" o "J"
		IF This.IsOk
			IF lcOrigen = ESTADO_TELEGRAMA
				IF USED("Cabecera")
					SELECT Cabecera
					LOCATE FOR Estado <> "T" AND Estado <> "J"
					IF FOUND()
						This.Err.setnew( 123, "No se puede procesar la secuencia " + ALLTRIM(Cabecera.Secuencia) + " porque tiene estado '" + Cabecera.Estado + "'")
						RETURN NULL
					ELSE
						lcFecha = RIGHT('00' + lTRIM(str(DAY(DATE()))),2)
						lcFecha = lcFecha + "/" + RIGHT('00' + lTRIM(str(MONTH(DATE()))),2) 
						lcFecha = lcFecha + '/' + RIGHT('0000' + ltrim(str(YEAR(DATE()))),4)
						lcHora	= TIME()
						lcFhEnvio = lcFecha + ' ' + lcHora

						IF This.IsOk
							*-- Cambio el origen de las solicitudes a "T"
							IF NOT This.ProcEjecutar("CambiarOrigen", lcXMLCab , "SAPCompEnvioCAB", "T", lcFhEnvio)
								This.Err.setnew( 123, 'No se pudo actualizar el origen de las solicitudes.')
							ENDIF
						Endif

						IF This.IsOk
							*-- Cambio el estado de las solicitudes a "T"
							IF NOT This.ProcEjecutar("CambiarEstadoXml", lcXMLCab , "SAPCompEnvioCAB", "T", lcFhEnvio)
								This.Err.setnew( 123, 'No se pudo actualizar el estado de las solicitudes.')
							ENDIF
						Endif

						IF This.IsOk
							*!*	Traigo los datos de nuevo con los cambios actualizados
							This.res.Reset()
							This.Res.ReqFormats = 'TS.ATT'
							This.ProcListarEx("ListarSolicitud", lcXMLParam, lcTagParam)
							IF This.Isok
								lcXMLCab = This.Res.Save()
							ENDIF
						Endif

						IF This.IsOk
							With This.Global.GetResource()
								.settabledef( 0, , ,"Cabecera", lcXmlStruct)
								.DefaultTableType = 'C'
								.ReqFormats = 'TS.ATT'
								.Load(lcXMLCab)
							ENDWITH
						Endif
					ENDIF
				ENDIF
			ENDIF
		ENDIF

		IF This.isOk
			SELECT nrosolicitud FROM Cabecera INTO CURSOR Solicitudes
			With This.Global.GetResource()
				.DefaultTableType = 'C'
				.ReqFormats = 'TS.ATT'
				.AddCursor('Solicitudes')
				lcXMLAux = .save()
				lcTagXMLAux = "Solicitudes"
				USE IN Solicitudes
			ENDWITH
		ENDIF
		
		IF This.IsOk
			This.Res.Reset
			With This.CrearSubEnt(This.NomSubEnt[1])
				.i_ListarxXML(lcXMLAux, lcTagXMLAux, lcOrigen)
				IF !.IsOk
					This.Err.SetFrom( .Err, .Err.Value)
				ENDIF
			ENDWITH
		Endif

		IF This.IsOk
			lcXMLDet = this.res.save()
		Endif
		
		
		Return This.i_GenerarInterfaceSugTerc(lnIdEmpresa, lnidRegion, lcOrigen, lcXMLCab, lcXMLDet)
		
	ENDFUNC	
	*===================================================================
	Function GenerarInterfaceSugTerc(lnIdEmpresa, lnidRegion, lcOrigen, ldFechaDesde, ldFechaHasta, lcEstado)
	*===================================================================
	
		Return This.i_GenerarInterfaceSugTerc(lnIdEmpresa, lnidRegion, lcOrigen, ldFechaDesde, ldFechaHasta, lcEstado)
		
	ENDFUNC
	*===================================================================
*!*	Function i_GenerarInterfaceSugTerc(lnIdEmpresa, lnidRegion, lcOrigen, ldFechaDesde, ldFechaHasta, lcEstado)
	Function i_GenerarInterfaceSugTerc(lnIdEmpresa, lnidRegion, lcOrigen, lcXmlCabParam, lcXmlDetParam)
	*===================================================================
		LOCAL lcXml, LcXMLFinal
		LOCAL lcXMLDet, LcXMLPro, lcXmlStructPro, lcXMLIdb, lcXmlRegAdm
		LOCAL loRes, lcReqFormat, lcXmlStruct, lcXmlCLIEStruct, lcXMLClie , lcTAgXMLCli, lcXMLCC, lcTagXMLCC, lcXmlCliSap
		LOCAL liNroSoliINI, liNroSoliFIN, liContador, liPuntero, liCantSoli
		LOCAL lnPorcMargen
		Local LCXMLCLI, LCESTRUCTURA, LDFHIMPCONT, LCFECHA, LCHORA, LCFHENVIO, LCXMLCONTROL, LITOPE
		LOCAL LNCOSTOPRECIO, LNIMPUESTOINTERNO, LNMARGEN

*!*			This.Res.ReqFormats = 'TS.ATT'

*!*			IF EMPTY(ldFechaDesde)
*!*				ldFechaDesde = NULL
*!*			ENDIF
*!*			IF EMPTY(ldFechaHasta)
*!*				ldFechaHasta = NULL
*!*			ENDIF
*!*			*********************
*!*			*   TRAE LOS DATOS CABECERA
*!*			*********************

*!*				This.ProcListarEx("GenerarXMLBiztalk", lnIdEmpresa, lnIdRegion, ldFechaDesde, ldFechaHasta, lcOrigen, lcEstado)

*!*				IF This.Isok
*!*			lcXMLParam = This.Res.Save()
			lcXmlStruct = "NroSolicitud I, OrigenSolicitud C(1), TipoComp I, IdEmpresa I, " ;
						+ "IdRegion I, Idb I, Secuencia C(17), obs C(132), FhGeneracion D, " ;
						+ "NroComprobanteRef C(13), NroDocCliente C(20), NroCliente I, " ;
						+ "NroSucursal I, IdbContable I, IdTipoBocaCont C(1)"
			With This.Global.GetResource()
				.settabledef( 0, , ,"SAPCompEnvioCabecera", lcXmlStruct)
				.DefaultTableType = 'C'
				.ReqFormats = 'TS.ATT'
				.Load(lcXmlCabParam)
			ENDWITH
*!*				ENDIF 
		*********************
		*   FIN TRAE LOS DATOS CABECERA
		*********************
		
*!*			*********************
*!*			*   MNP
*!*			*********************
*!*				*-- Armo XML para mandar a MNP
*!*				IF this.IsOk
*!*					SELECT 	DISTINCT nrocliente, nrosucursal;
*!*					FROM SAPCompEnvioCabecera ;
*!*					INTO CURSOR SAPClienteMNP READWRITE
*!*				ENDIF 
*!*				IF This.Isok
*!*					With This.Global.GetResource()
*!*						.DefaultTableType = 'C'
*!*						.ReqFormats = 'TS.ATT'
*!*						.AddCursor('SAPClienteMNP')
*!*						lcXMLCli = .save()
*!*						lcTagXMLCli = "SAPClienteMNP"
*!*					ENDWITH
*!*				EndIf 

*!*				*Obtenemos los datos de MNP
*!*				IF This.Isok
*!*					lcXmlStructPro = "NroCliente I, NroSucursal C(14), Division C(3)"
*!*					loRes = This.Global.GetResource()
*!*					loRes.settabledef(0, , ,"MNPProvCli", lcXmlStructPro )
*!*					loRes.DefaultTableType = 'C'
*!*					loRes.ReqFormats = 'DS.ADO'

*!*					This.InvocarOtraApp( loRes, "MNP", "ProvCli", "ListarxXML", lcXMLCli, LcTagXmlCli)
*!*				ENDIF
*!*			*********************
*!*			*   FIN MNP
*!*			*********************

		SELECT SAPCompEnvioCabecera
		COUNT TO liCantSoli
		
		IF liCantSoli > 0
			*********************
			*   MNC
			*********************
				*-- Armo XML para mandar a MNP
				IF this.IsOk
					SELECT 	DISTINCT nrocliente, nrosucursal;
					FROM SAPCompEnvioCabecera ;
					INTO CURSOR SAPClienteMNP READWRITE
				ENDIF

				IF This.Isok
					With This.Global.GetResource()
						.DefaultTableType = 'C'
						.ReqFormats = 'TS.ATT'
						.AddCursor('SAPClienteMNP')
						lcXMLCli = .save()
						lcTagXMLCli = "SAPClienteMNP"
					ENDWITH
				ENDIF

				*-- Obtenemos los datos de MNP

				IF This.Isok
					lcXmlStructPro = "idCliente I, NroCliente I , idSucursal I, NroSucursal I, idp I, CodigoProv I, Division I, codigoSap c(10)"
					loRes = This.Global.GetResource()
					loRes.settabledef(0, , ,"MNPProvCli", lcXmlStructPro)
					loRes.DefaultTableType = 'C'
					loRes.ReqFormats = 'DS.ADO'
					lcXmlCliSap = This.InvocarOtraApp( loRes, "MNC", "cliente", "ListarClienSAPxXmlNroCli", lcXMLCli, lcTagXMLCli)
				ENDIF

			*********************
			*   FIN MNC
			*********************

			*********************
			*   MNL
			*********************

				IF This.IsOk
					* Armo los datos para mandar al servicio de MNL
					SELECT DISTINCT idb FROM SAPCompEnvioCabecera INTO CURSOR idb
					WITH This.Global.GetResource()
						.DefaultTableType = 'C'
						.ReqFormats = 'TS.ATT'
						.AddCursor('idb')
						lcXMLIdb = .save()
						lcTagXMLCC = 'idb'
						USE IN idb
					ENDWITH
					* Llamo al servicio de MNL
					lcXmlCC = This.InvocarOtraAPP( , "MNL", "CC", "ListarxXmlIdb", lcXMLIdb, lcTagXMLCC)
					lcXmlRegAdm = This.InvocarOtraAPP( , "MNL", "RegAdmin", "ListarxIdbXml", lcXMLIdb, lcTagXMLCC)
				ENDIF
				
				IF This.IsOk
					* Armo un cursor con los datos de MNL
					WITH This.Global.GetResource()
						lcEstructura = "Idb I, CC I"
						.ReqFormats = "DS.ADO"
						.DefaultTableType = "C"
						.SetTableDef (0, , ,'CC', lcEstructura)
						.Load(lcXmlCC)
					ENDWITH
				ENDIF

				IF This.IsOk
					lcEstructura = "IDB I, IdEmpresa I, idRegionCom I, RegionComDescrip C(30), idRegionAdm I, RegionAdmDescrip C(30)"

					LoRes = CREATEOBJECT("Cres")
					loRes.ReqFormats = "DS.ADO"
					LoRes.DefaultTableType = "C"
					LoRes.SetTableDef(0, , ,'idb', lcEstructura)
					LoRes.Load(lcXmlRegAdm)

				ENDIF

			*********************
			*   FIN MNL
			*********************

			***************************************
			* PREPARO LOS ESTRUCTURAS PARA CONTROL
			***************************************
				Create Cursor Control (idempresa Int, idregion Int, modulo char(3), fecha Date, cantreg Int, tsd Char(10), tst Char(8), impctrl Y)

				IF This.IsOk
					SELECT a.*, b.cantreg, b.tsd, b.tst, b.impctrl ;
					FROM SAPCompEnvioCabecera a left JOIN Control b ON a.idempresa = b.idempresa ;
					INTO CURSOR SAPCompEnvioCabecera ReadWrite
				ENDIF
			*******************************************
			* FIN PREPARO LOS ESTRUCTURAS PARA CONTROL
			*******************************************

			*********************
			*   SE ARMA ESTRUCTURA SAP
			*********************
				IF this.IsOk
					SELECT 	'FAC' as modulo, a.NroSolicitud as NroSolicitud, a.origensolicitud as OrigenSolicitud, a.tipocomp as TipoComp, ;
							a.idempresa as IdEmpresa, d.IdRegionAdm as IdRegion, C.CC, ;
							IIF(ISNULL(B.Division),0 ,B.Division) AS Division, a.secuencia as Secuencia, a.obs, ;
							a.fhgeneracion as FhGeneracion, a.nrocomprobanteref as NroComprobanteRef, ;
							a.NroDocCliente as NroDocCliente, B.CodigoSap As Cliente, a.IdbContable, a.IdTipoBocaCont, ;
							a.cantreg , a.tsd, a.tst, a.impctrl ;
					From SAPCompEnvioCabecera a ;
					Left Join MNPProvCli B On A.NroCliente = B.NroCliente and A.nroSucursal = B.NroSucursal ;
					INNER JOIN CC C ON A.Idb = C.Idb ;
					INNER JOIN idb D ON A.Idb = D.Idb ;
					Into Cursor Cabecera ReadWrite
				ENDIF

*!*					IF This.isOk
*!*						SELECT nrosolicitud FROM Cabecera INTO CURSOR Solicitudes
*!*						With This.Global.GetResource()
*!*							.DefaultTableType = 'C'
*!*							.ReqFormats = 'TS.ATT'
*!*							.AddCursor('Solicitudes')
*!*							lcXMLParam = .save()
*!*							lcTagXMLParam = "Solicitudes"
*!*							USE IN Solicitudes
*!*						ENDWITH
*!*					ENDIF
			*********************
			*   FIN ARMADO ESTRUCTURA SAP
			*********************

			*********************
			*   LLAMADO A SUBENTIDAD
			*********************
				If This.IsOk
					This.Res.Reset
*!*						With This.CrearSubEnt(This.NomSubEnt[1])
*!*							.i_ListarxXML(lcXMLParam, lcTagXMLParam, lcOrigen)
*!*							IF !.IsOk
*!*								This.Err.SetFrom( .Err, .Err.Value)
*!*							ENDIF
*!*						ENDWITH

					IF This.IsOk
*!*							lcXMLDet = this.res.save()

						WITH This.Global.GetResource()
							lcEstructura = "NroSolicitud I, idarticulo C(8), referencia C(3), IdSAP c(18), " ;
										 + "cantidad N(18,3), costounitario Y, ImpInt Y, IvaExento Y, Pesable C(1)"
							.ReqFormats = "DS.ADO"
							.DefaultTableType = "C"
							.SetTableDef ("SAPCompEnvioDET", , ,"Detalle", lcEstructura)
							.load(lcXMLDetParam)
						ENDWITH
					ENDIF
				ENDIF 
			*********************
			*   FIN SUBENTIDAD
			*********************
			
			*********************
			*   ARMADO DE XML FINAL CON CORTE DE CONTROL
			*********************

				IF This.CorteControl = 0 && Si no tiene corte de control
					SELECT Cabecera
					COUNT TO liCantRegistros
					
					SELECT Detalle
					SUM costounitario TO liImpCtrl

					*!*	Alejandro Valente 22/03/2007
					*!*	Para el envío a Jumbo agrego el Margen de Facturación
					*!*	El porcentaje para aplicar el margen se obtiene de la tabla de parámetros (8% actualmente)
					*!*	El margen es igual al 8% del Costo Unitario + Impuestos Internos
					*!*	El costo final del artículo es igual al costo unitario + el margen calculado
					If This.IsOk
						If lcOrigen = ESTADO_TELEGRAMA
							With This.CrearNuevaEnt("ParametrosImp")
								lnPorcMargen = Val(.ObtenerParam(8))
								If NOT .IsOk
									This.Err.Setfrom( .err, .err.value )
								Endif
							EndWith
							If This.IsOk
								SELECT Detalle
								SCAN
									lnCostoPrecio = Detalle.CostoUnitario
									lnImpuestoInterno = Detalle.ImpInt
									lnMargen = (lnCostoPrecio + lnImpuestoInterno) * lnPorcMargen / 100
									Replace costounitario WITH Round((lnCostoPrecio + lnMargen), REDONDEO_TOTAL)
								EndScan
							Endif
						Endif
					Endif

					** Alejandro Valente 18/08/2006 
					** Traigo la última fecha de imputación contable para pasar a BizTalk
					*****************************************
					* PARAMETROS: EMPRESA, REGION, FHIMPCONT
					*****************************************
						IF This.IsOk
							SELECT IdEmpresa, IdRegion, MAX(FhGeneracion) as FhImpCont FROM Cabecera;
							GROUP BY IdEmpresa, IdRegion INTO CURSOR curFhImpCont

							SELECT curFhImpCont
							ldFhImpCont = curFhImpCont.FhImpCont
							USE IN curFhImpCont
						ENDIF
					**********************************
					* FIN PARAMETROS
					**********************************
					
					******************************
					* LLENO DATOS PARA EL CONTROL
					******************************
						IF This.IsOk
							*-- Seteo el formato de la fecha para enviarlo según lo espera BizTalk.
							lcFecha = RIGHT('00' + lTRIM(str(DAY(DATE()))),2)
							lcFecha = lcFecha + "/" + RIGHT('00' + lTRIM(str(MONTH(DATE()))),2) 
							lcFecha = lcFecha + '/' + RIGHT('0000' + ltrim(str(YEAR(DATE()))),4)

							lcHora	= TIME()
							REPLACE ALL cantreg 	WITH liCantRegistros	IN Cabecera
							REPLACE ALL tsd 		WITH lcFecha 			IN Cabecera
							REPLACE ALL tst 		WITH lcHora 			IN Cabecera
							REPLACE ALL impctrl		WITH liImpCtrl			IN Cabecera
							
							SELECT Control
							APPEND BLANK
							REPLACE ALL idempresa	WITH lnIdEmpresa		IN Control
							REPLACE ALL idregion	WITH lnidRegion	 		IN Control
							REPLACE ALL modulo		WITH 'FAC'		 		IN Control
							*REPLACE ALL fecha		WITH DATETIME()	 		IN Control
							** Alejandro Valente 18/09/2006 Armo el archivo de control con la fecha de
							** imp. contable en vez de la Fecha y Hora
*							REPLACE ALL fecha		WITH ctot(lcfecha + " " + lchora) IN Control
							REPLACE ALL fecha		WITH ldFhImpCont 		IN Control
							REPLACE ALL cantreg		WITH liCantRegistros	IN Control
							REPLACE ALL tsd			WITH lcFecha 	 		IN Control
							REPLACE ALL tst			WITH lcHora 	 		IN Control
							REPLACE ALL impctrl		WITH liImpCtrl	 		IN Control	
							
							*-- Seteo nuevamente la fecha para guardarlo correctamente en aaaa/mm/dd
							lcFecha = RIGHT(lcFecha,4) + '-' + RIGHT(LEFT(lcFecha,5),2) + '-' + LEFT(lcfecha,2)
						ENDIF
					**********************************
					* FIN LLENO DATOS PARA EL CONTROL
					**********************************
					
					
					IF liCantRegistros > 0
						IF this.isok
							WITH This.Global.GetResource()
								.ReqFormats = "DS.ADO"
								.DefaultTableType = "C"
								.addcursor("Cabecera")
								.addcursor("Detalle")
								lcXML = .save()
							ENDWITH
						ENDIF
						
						*********************
						*   REMPLAZA NOMBRES XML
						*********************
*!*								IF This.IsOk
*!*									lcXml = This.CambiaNombresXML(lcXml)
*!*								ENDIF
						*********************
						*   FIN REMPLAZA NOMBRES XML
						*********************

						*********************
						*   ENVIO A BIZTALK
						*********************
							*-- Arma el XML para BizTalk y cambia el Estado de las solicitudes
							IF This.IsOk
								This.NomEntidadBts = "Solicitud Facturacion Articulos"
								*-- Genera el mensaje para BizTalk
								If This.IsOk And This.UsarBts2004
									This.GenerarMsgBtsFromTables( lcXml, "Upsert", "I")
								ENDIF
								lcFhEnvio = lcFecha + ' ' + lcHora
								If This.IsOk
									This.InvocarT("t_GenerarInterface", lcXmlCabParam, "SAPCompEnvioCAB", lcFhEnvio, lcOrigen)
								ENDIF
							ENDIF
						*********************
						*   FIN ENVIO A BIZTALK
						*********************
						
						
						*****************
						* XML DE CONTROL
						*****************
							IF This.IsOk
								WITH This.Global.GetResource()
									.DefaultTableType = 'C'
									.ReqFormats = 'DS.ADO'
									.AddCursor('Control')
									lcXmlControl = .save()
									USE IN Control
								ENDWITH
							ENDIF
							
							IF This.IsOk
								*-- Genera el XML de Control para BizTalk
								If This.IsOk And This.UsarBts2004
									This.NomEntidadBts = "Solicitud Facturacion Articulos"
									This.GenerarMsgBtsFromTables(lcXmlControl, "Control Upsert", "I")
								ENDIF
								If This.IsOk
									This.InvocarT("t_EnvioXMLControl")
								ENDIF
							ENDIF
						*********************
						* FIN XML DE CONTROL
						*********************
						
						
					EndIf
				ELSE && Si tiene corte de control
					SELECT Cabecera
					COUNT TO liCantCabecera

					IF liCantCabecera > 0
						*-- Back up de tablas
						SELECT * FROM Cabecera ORDER BY NroSolicitud INTO CURSOR CabeceraAux
						SELECT * FROM Detalle ORDER BY NroSolicitud INTO CURSOR DetalleAux
						
						*-- Total de registros por nrosolicitud
						SELECT nrosolicitud, count(*) + 1 as CantLineas ;
						FROM Detalle GROUP BY nrosolicitud INTO CURSOR RegTotal
						Count To liTope
						
						liPuntero = 1
						liContador = 0
						liNroSoliINI = 0
						liTope = liTope + 1
						
						DO WHILE liTope >= liPuntero && Recorro todos los IdAsientos	
							Select * From RegTotal Where Recno() = liPuntero INTO CURSOR RegTotalAux
							
							*-- Le asigno el NroSolicitud inicial si es la primera vez que se mete
							IF liNroSoliINI = 0
								liNroSoliINI = RegTotalAux.NroSolicitud
								liNroSoliFIN = RegTotalAux.NroSolicitud
							ENDIF
							
							IF ((liContador + RegTotalAux.CantLineas) < This.CorteControl) AND (liTope > liPuntero) && Todavía no superó el límite de registros
								liNroSoliFIN = RegTotalAux.NroSolicitud
								liContador = liContador + RegTotalAux.CantLineas
							ELSE && Llegó al límite de registros
								IF (liContador + RegTotalAux.CantLineas) = This.CorteControl
									liNroSoliFIN 	= RegTotalAux.NroSolicitud
									liContador 		= liContador + RegTotalAux.CantLineas
								ELSE
									IF liTope > liPuntero
										liPuntero = liPuntero - 1
									ENDIF
								ENDIF

								IF This.IsOk
									*-- ARMO LAS ESTRUCTURAS PARA MANDAR A BIZTALK
									SELECT * FROM CabeceraAux ;
									WHERE NroSolicitud >= liNroSoliINI and NroSolicitud <= liNroSoliFIN ;
									INTO CURSOR Cabecera ReadWrite
									COUNT TO liCantSoli
								ENDIF
								
								IF This.IsOk
									SELECT a.NroSolicitud, a.idarticulo, a.referencia, a.IdSAP, a.cantidad, ;
											a.costounitario, a.ImpInt, a.IvaExento, a.Pesable ;
									FROM DetalleAux a INNER JOIN Cabecera b ON a.NroSolicitud = b.NroSolicitud ;
									INTO CURSOR Detalle ReadWrite
									SUM costounitario TO liImpCtrl
								ENDIF

								*!*	Alejandro Valente 22/03/2007
								*!*	Para el envío a Jumbo agrego el Margen de Facturación
								*!*	El porcentaje para aplicar el margen se obtiene de la tabla de parámetros (8% actualmente)
								*!*	El margen es igual al 8% del Costo Unitario + Impuestos Internos
								*!*	El costo final del artículo es igual al costo unitario + el margen calculado
								If This.IsOk
									If lcOrigen = ESTADO_TELEGRAMA
										With This.CrearNuevaEnt("ParametrosImp")
											lnPorcMargen = Val(.ObtenerParam(8))
											If NOT .IsOk
												This.Err.Setfrom( .err, .err.value )
											Endif
										EndWith
										If This.IsOk
											SELECT Detalle
											SCAN
												lnCostoPrecio = Detalle.CostoUnitario
												lnImpuestoInterno = Detalle.ImpInt
												lnMargen = (lnCostoPrecio + lnImpuestoInterno) * lnPorcMargen / 100
												Replace costounitario WITH Round((lnCostoPrecio + lnMargen), REDONDEO_TOTAL)
											EndScan
										Endif
									Endif
								Endif

								** Alejandro Valente 18/08/2006 
								** Traigo la última fecha de imputación contable para pasar a BizTalk
								*****************************************
								* PARAMETROS: EMPRESA, REGION, FHIMPCONT
								*****************************************
								IF This.IsOk
									SELECT IdEmpresa, IdRegion, MAX(FhGeneracion) as FhImpCont FROM CabeceraAux ;
									GROUP BY IdEmpresa, IdRegion INTO CURSOR curFhImpCont
									SELECT curFhImpCont
									ldFhImpCont = curFhImpCont.FhImpCont
									USE IN curFhImpCont
								ENDIF
								**********************************
								* FIN PARAMETROS
								**********************************

								IF This.IsOk
									*-- Seteo el formato de la fecha para enviarlo según lo espera BizTalk.
									lcFecha = RIGHT('00' + lTRIM(str(DAY(DATE()))),2)
									lcFecha = lcFecha + '/' + RIGHT('00' + lTRIM(str(MONTH(DATE()))),2) 
									lcFecha = lcFecha + '/' + RIGHT('0000' + ltrim(str(YEAR(DATE()))),4)
									lcHora	= TIME()

									REPLACE ALL cantreg 	WITH liCantSoli IN Cabecera
									REPLACE ALL tsd 		WITH lcFecha 	IN Cabecera
									REPLACE ALL tst 		WITH lcHora 	IN Cabecera
									REPLACE ALL impctrl		WITH liImpCtrl	IN Cabecera
								
									SELECT Control
									APPEND BLANK
									REPLACE ALL idempresa	WITH lnIdEmpresa		IN Control
									REPLACE ALL idregion	WITH lnidRegion	 		IN Control
									REPLACE ALL modulo		WITH 'FAC'		 		IN Control
									*REPLACE ALL fecha		WITH DATETIME()	 		IN Control
									** Alejandro Valente 18/09/2006 Armo el archivo de control con la fecha de
									** imp. contable en vez de la Fecha y Hora
									*REPLACE ALL fecha		WITH ctot(lcfecha + " " + lchora) IN Control
									REPLACE ALL fecha		WITH ldFhImpCont 		IN Control
									REPLACE ALL cantreg		WITH liCantSoli			IN Control
									REPLACE ALL tsd			WITH lcFecha 	 		IN Control
									REPLACE ALL tst			WITH lcHora 	 		IN Control
									REPLACE ALL impctrl		WITH liImpCtrl	 		IN Control	
									
									*-- Seteo nuevamente la fecha para guardarlo correctamente en aaaa/mm/dd
									lcFecha = RIGHT(lcFecha,4) + '-' + RIGHT(LEFT(lcFecha,5),2) + '-' + LEFT(lcfecha,2)
								ENDIF

								IF liCantSoli > 0
									IF this.isok
										WITH This.Global.GetResource()
											.ReqFormats = "DS.ADO"
											.DefaultTableType = "C"
											.addcursor("Cabecera")
											.addcursor("Detalle")
											lcXML = .save()
										ENDWITH
									ENDIF
									
									*********************
									*   REMPLAZA NOMBRES XML
									*********************
*!*											IF This.IsOk
*!*												lcXml = This.CambiaNombresXML(lcXml)
*!*											ENDIF
									*********************
									*   FIN REMPLAZA NOMBRES XML
									*********************

									*********************
									*   ENVIO A BIZTALK
									*********************
										*-- Arma el XML para BizTalk y cambia el Estado de las solicitudes
										IF This.IsOk
											This.NomEntidadBts = "Solicitud Facturacion Articulos"
											*-- Genera el mensaje para BizTalk
											If This.IsOk And This.UsarBts2004
												This.GenerarMsgBtsFromTables( lcXml, "Upsert", "I")
											ENDIF
											lcFhEnvio = lcFecha + ' ' + lcHora
											If This.IsOk
												This.InvocarT("t_GenerarInterface", lcXmlCabParam, "SAPCompEnvioCAB", lcFhEnvio, lcOrigen)
											ENDIF
										ENDIF
									*********************
									*   FIN ENVIO A BIZTALK
									*********************
									
									*****************
									* XML DE CONTROL
									*****************
										IF This.IsOk
											WITH This.Global.GetResource()
												.DefaultTableType = 'C'
												.ReqFormats = 'DS.ADO'
												.AddCursor('Control')
												lcXmlControl = .save()
												ZAP IN Control
											ENDWITH
										ENDIF
										
										IF This.IsOk
											*-- Genera el XML de Control para BizTalk
											If This.IsOk And This.UsarBts2004
												This.NomEntidadBts = "Solicitud Facturacion Articulos"
												This.GenerarMsgBtsFromTables(lcXmlControl, "Control Upsert", "I")
											ENDIF

											If This.IsOk
												This.InvocarT("t_EnvioXMLControl")
											ENDIF
										ENDIF
									*********************
									* FIN XML DE CONTROL
									*********************
									
									
								ENDIF
								
								liNroSoliINI 	= 0
								liNroSoliFIN 	= 0
								liContador 		= 0
							
							ENDIF && ((liContador + RegTotalAux.CantLineas) < This.CorteControl) AND (liTope > liPuntero)
												
							liPuntero = liPuntero + 1
							
							USE IN RegTotalAux
						ENDDO
					ENDIF && EndIf de liCantCabecera > 0
		
				ENDIF && EndIf de This.CorteControl = 0
			*********************
			*   FIN ARMADO XML FINAL
			*********************
		ENDIF && EndIf de liCantSoli > 0


		IF USED("SAPCompEnvioCabecera")
			USE IN SAPCompEnvioCabecera
		ENDIF
		IF USED("SAPCompEnvioCab")
			USE IN SAPCompEnvioCab
		ENDIF
		IF USED("SAPCompEnvioDET")
			USE IN SAPCompEnvioDET
		ENDIF
		IF USED("Cabecera")
			USE IN Cabecera
		ENDIF
		IF USED("Detalle")
			USE IN Detalle
		ENDIF
		IF USED("SAPClienteMNP")
			USE IN SAPClienteMNP
		ENDIF
		IF USED("MNPProvCli")
			USE IN MNPProvCli
		ENDIF
		IF USED("CC")
			USE IN "CC"
		ENDIF
		IF USED("RegTotal")
			USE IN "RegTotal"
		ENDIF
		IF USED("CabeceraAux")
			USE IN "CabeceraAux"
		ENDIF
		IF USED("DetalleAux")
			USE IN "DetalleAux"
		ENDIF
		IF USED("Control")
			USE IN Control
		ENDIF

		Return Iif( This.IsOk, '', Null )
	ENDFUNC
	
	
	*===================================================================
	Function t_GenerarInterface( lcXMLParam, lcTagXMLParam, lcFhEnvio, lcOrigen )
	* Esta función sirve para mandar el xml a BizTalk y cambiar el estado
	* a enviado si el mensaje salió bien.
	* Alejandro Valente 19/03/2007 Si el origen es "T" (Telegrama), se actualiza 
	* el estado y el origen a "J" (Enviado a Jumbo)
	*===================================================================
		LOCAL lcEstado
		If lcOrigen = ESTADO_TELEGRAMA
			lcEstado = ESTADO_JUMBO
		Else
			lcEstado = ESTADO_ENVIADO
		Endif
		
		*-- Cambio el estado de las solicitudes
		IF NOT This.ProcEjecutar("CambiarEstadoXml", lcXMLParam, lcTagXMLParam, lcEstado, lcFhEnvio)
			This.Err.setnew( 123, 'No se pudo actualizar el estado de las solicitudes.')
		ENDIF

		If lcOrigen = ESTADO_TELEGRAMA
			*-- Cambio el origen de las solicitudes
			IF NOT This.ProcEjecutar("CambiarOrigen", lcXMLParam, lcTagXMLParam, lcEstado, lcFhEnvio)
				This.Err.setnew( 123, 'No se pudo actualizar el origen de las solicitudes.')
			ENDIF
		Endif

		Return Iif( This.IsOk, "", NULL )
	ENDFUNC
	
	*===================================================================
	Function t_EnvioXMLControl( )
	*===================================================================
	* Función para que se pueda mandar el XML de Control
	*-------------------------------------------------------------------
		Return ''
	ENDFUNC
	
	
	*===================================================================
	Function CambiaNombresXML( lcXml )
	* Cambia los nombres de los campos del XML para BizTalk
	*===================================================================
		lcxml = Strtran(lcXml,'nrosolicitud','NroSolicitud')
		lcxml = Strtran(lcXml,'origensolicitud','OrigenSolicitud')
		lcxml = Strtran(lcXml,'tipocomp','TipoComp')
		lcxml = Strtran(lcXml,'idempresa','idEmpresa')
		lcxml = Strtran(lcXml,'idregion','IdRegion')
		lcxml = Strtran(lcXml,'division','Division')
		lcxml = Strtran(lcXml,'secuencia','Secuencia')
		lcxml = Strtran(lcXml,'fhgeneracion','FhGeneracion')
		lcxml = Strtran(lcXml,'nrocomprobanteref','NroComprobanteRef')
		lcxml = Strtran(lcXml,'nrodoccliente','NroDocCliente')
		lcxml = Strtran(lcXml,'cc','CC')
		lcxml = Strtran(lcXml,'cliente','Cliente')
		lcxml = Strtran(lcXml,'idbcontable','IdbContable')
		lcxml = Strtran(lcXml,'idtipobocacont','IdTipoBocaCont')
		lcxml = Strtran(lcXml,'idsap','idSAP')
	
		Return Iif( This.IsOk, lcXml, NULL )
	ENDFUNC

	
	*===================================================================
	Function CambiaFormatoXMLTSaDS(lcXml)
	* Transforma el XML de la entidad y subentidad del 
	* formato TS.ATT a DS.ADO
	*===================================================================
		LOCAL lcXmlStruct
		
		If This.IsOk
			With This.Global.GetResource()
				lcXmlStruct = "nrosolicitud I, origensolicitud C(1), tipocomp I, idempresa I, " ;
						+ "idregion I, secuencia C(14), obs C(132), fhgeneracion D, " ;
						+ "nrocomprobanteref C(13), NroDocCliente C(20), NroCliente I, " ;
						+ "NroSucursal C(14), IdbContable I, IdTipoBocaCont C(1)"
				.DefaultTableType = "C"
				.ReqFormats = "TS.ATT"
				.settabledef( 0, , ,"SAPCompEnvioCAB", lcXmlStruct)
				.Load(lcXML,,"SAPCompEnvioCAB")
				If Not .IsOk
					This.Err.SetFrom( .Err, .Err.Value)
				Endif
			ENDWITH
		ENDIF
			
		IF This.IsOk
			WITH This.Global.GetResource()
				lcXmlStruct = "nrosolicitud I, idarticulo C(8), referencia C(3), IdSAP I, " ;
							+ "cantidad N(18,3), ImpInt Y, IvaExento Y, costounitario Y"
				.DefaultTableType = "C"
				.ReqFormats = "TS.ATT"
				.settabledef( 0, , ,"SAPCompEnvioDET", lcXmlStruct)
				.Load(lcXML, , "SAPCompEnvioDET")
				IF NOT .IsOk
					This.Err.SetFrom(.Err, .Err.Value)
				ENDIF
			ENDWITH
		ENDIF
			
		IF This.IsOk
			WITH This.Global.GetResource()
				.DefaultTableType = "C"
				.ReqFormats = "DS.ADO"
				.AddCursor("SAPCompEnvioCAB")
				.AddCursor("SAPCompEnvioDET")
				lcXml = .Save()
			ENDWITH
		ENDIF
	
	
		Return Iif( This.IsOk, lcXml, Null )
	ENDFUNC
	
	*===================================================================
	Function CambiarEstadoEnvio(tnIdTipoComp, tnIdb, tnIdFact, tcEstado)
	*===================================================================
		*-- Cambio el estado de las solicitudes
		IF NOT This.ProcEjecutar("CambiarEstadoXml", '', '', tcEstado,, tnIdTipoComp, tnIdb, tnIdFact)
			This.Err.setnew( 123, 'No se pudo actualizar el estado de las solicitudes.')
		ENDIF

		Return Iif( This.IsOk, "", NULL )

	ENDFUNC
	*===================================================================
	FUNCTION CompsClienteNoDevueltos()		
	*===================================================================
	*(09/09/2008)Silvio Justiniano: Lee y genera el archivo (secuencia.txt)
	*con los comprobantes enviados a SAP y no devueltos por éste.(Interfaz Cliente) 
	*04/06/2013 ERS 2774  Leonardo Ranieli, Baufest Declaración de Variables: lcFecha
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		LOCAL lcParametro, lcPathControl, loParametro, lcXmlStruct, lcAnio, lcEmp
		Local lcFecha

		&& Traemos el path y del archivo Secuencias.txt
		loParametro  = This.CrearNuevaEnt("ParametrosImp")
		If This.IsOk
			lcPathControl= ALLTRIM(loParametro.ObtenerParam(17))
			If Not loParametro.IsOk 
				This.Err.SetFrom(loParametro.Err) 
			EndIf
		ENDIF
		loParametro = null
		
*!*		CREATE CURSOR Archivo (registro C(56)) && Agregada por CM
		CREATE CURSOR Archivo (registro C(65)) && Agregada por Molina A. Mantis 01988

		
		*--Ejecutamos el SP
		This.Res.ReqFormats = 'TS.ATT'
		If This.proclistar("ListarCompsClienteNoDevueltos")
			IF This.IsOk
			*	Modificado por Claudio Massara 
			*	Fecha 21/05/2012
			*	Obsevaciones: Se agregaron 11 posiciones al archivo de estructura para que entre la Fecha y la Region
			*	de acuerdo a LOGE008	
*				lcXmlStruct = "Secuencia C(17)" && Linea Original
                
*!*				Mantis 01988 - Molina A. - Se Modifica la secuencia (50 Caracteres).
*!*				lcXmlStruct = "Secuencia C(17), Fecha datetime, region C(1)" 
				lcXmlStruct = "Secuencia C(50), Fecha datetime, region C(1), Emp C(1)" 

				With This.Global.GetResource()
					.SetTableDef("Secuencias", , ,"Secuencias", lcXmlStruct)
					.ReqFormats = "DS.ADO"
					.DefaultTableType = 'C'
					.Load(This.res.Save())
				ENDWITH
			ENDIF 	
		ENDIF

		*--Copiamos el archivo en el home especificado
		IF USED("Secuencias")
			SELECT Secuencias
			* Modificado por Claudio A. Massara en fecha 22/05/2012 mediante LOGE008_LOG_SGL
			* se solicitó agregar los campos fecha y region, separados con una tabulacion
			* y que queden ordenados secuencialmente
			SCAN 
				lcFecha = Alltrim(Str(Year(Fecha)))+Padl(Alltrim(Str(Month(Fecha))),2,'0')+Padl(Alltrim(Str(Day(Fecha))),2,'0')
*!*				Mantis 01988 - Molina A. - Se agrega "Año y Empresa"
                lcAnio = Alltrim(Str(Year(Fecha)))
                lcEmp =  Padl(Alltrim(Emp),2,'0')
*!*				Mantis 01988 - Molina A. - Se quitarán las tabulaciones existentes para separar los campos
*!*				idparte = Alltrim(Secuencia) + Chr(9) + lcFecha + Chr(9) + Alltrim(region)
				idparte = lcAnio + lcEmp + Secuencia + lcFecha + Alltrim(region)
				SELECT Archivo
					APPEND BLANK IN Archivo
					Replace registro WITH idparte 
				SELECT Secuencias
			ENDSCAN 
			Select Archivo	
			COPY TO (lcPathControl) TYPE SDF
		ENDIF	

		Return Iif(This.isok, This.res.Save(), Null)
	ENDFUNC 
*===============================================================================	
	FUNCTION i_ListarSolicitudSAP(lnIdTipoComp,lnIdb,lnIdMov)
	*!*Creado: M.Yoo. Trello 1608: Fact. Exportacion - Lista solicitudes de FACdSAPCompEnvioCAB
	
	IF This.ProcListar("ListarSolicitudSAP",lnIdTipoComp,lnIdb,lnIdMov)
		RETURN This.Res.Save()
	ENDIF
	
	RETURN IIF(This.IsOk,'',null)
	
	ENDFUNC
*===============================================================================	

	
ENDDEFINE

************************************************************************************
DEFINE CLASS SAPCompEnvioCAB As cwrapper OlePublic
************************************************************************************

	*===============================================================================
	Function GenerarInterfaceSugTerc(lcxmlerr,lcterminal,lcReqFormats,lnIdEmpresa, lnidRegion, lcOrigen, ldFechaDesde, ldFechaHasta, lcEstado)
	*-- No se usa mas. Los leer llaman a esta función.
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_GenerarInterfaceSugTerc(lnIdEmpresa, lnidRegion, ldFechaDesde, ldFechaHasta, lcOrigen, lcEstado);
			))
	Endfunc
	*===============================================================================
	*===============================================================================
	Function ListarSolicitud (lcxmlerr,lcterminal,lcReqFormats, lnIdEmpresa, lnidRegion, lcOrigen, lcXMLParam, lcTagParam)
	*-- Publica las solicitudes del XML
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_ListarSolicitud(lnIdEmpresa, lnidRegion, lcOrigen, lcXMLParam, lcTagParam);
			))
	Endfunc
	*===============================================================================
	*===============================================================================
	Function LeerPendientes(lcxmlerr,lcterminal,lcReqFormats,lnIdEmpresa, lnidRegion, lcOrigen, ldFechaDesde, ldFechaHasta, lcEstado)
	*-- Publica todo lo pendiente
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_LeerPendientes(lnIdEmpresa, lnidRegion, lcOrigen, ldFechaDesde, ldFechaHasta, lcEstado);
			))
	Endfunc
	*===============================================================================

*------------------------------------------------------------------------------------------------------------------	
	
	*===============================================================================
	Function NuevoCompleto(lcxmlerr,lcterminal,lcReqFormats)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_NuevoCompleto();
			))
	Endfunc
	*===============================================================================
	*===============================================================================
	Function ObtenerNro(lcxmlerr,lcterminal,lcReqFormats, LnIncrementa)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_ObtenerNro(LnIncrementa);
			))
	Endfunc
	*===============================================================================
	Function Insertar (lcXmlErr,lcTerminal,lcReqFormats,lcXMLSAP, lcTag)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_Insertar (lcXMLSAP, lcTag);
			))
	ENDFUNC
	*===============================================================================
	*===============================================================================
	Function InsertarVarios (lcXmlErr,lcTerminal,lcReqFormats,lcXMLSAP, lcTag)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_InsertarVarios(lcXMLSAP, lcTag);
			))
	ENDFUNC
	*===============================================================================
	*===============================================================================
	*(09/09/2008)Silvio Justiniano: Lee y genera el archivo (secuencia.txt)
	*con los comprobantes enviados a SAP y no devueltos por éste.(Interfaz Cliente) 							
	*===============================================================================
	Function CompsClienteNoDevueltos(lcxmlerr,lcterminal,lcReqFormats)	
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.CompsClienteNoDevueltos()))
	EndFunc 
	*===============================================================================
	*===============================================================================
	Function ListarSolicitudSAP(lcxmlerr,lcterminal,lcReqFormats,lnIdTipoComp,lnIdb,lnIdMov)	
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_ListarSolicitudSAP(lnIdTipoComp,lnIdb,lnIdMov)))
	EndFunc 
	
	*===============================================================================
	*===============================================================================

ENDDEFINE