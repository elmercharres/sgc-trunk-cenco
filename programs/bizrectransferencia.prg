* BizRecTransferencia.Prg
* Clases para manejo de una Imagen de Pedido

#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\SGL.H"



*=====================================================================================================================================================================================
define class BizRecTransferencia as cBizEntPpal
*=====================================================================================================================================================================================

	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = "RecTransferencia"		
	DataServer = "TRF"			&& apunta a SGL	
	PrefijoSp = "TRFRecepTraCab_"	
    
	UsaManliba = .T.
	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANRecepTraCab_"

	CampoIdInterno = "idMov"
		
	*--No cambiar el Orden
	Protected NomSubEnt[2]
	NomSubEnt[1] = 'RecTraDet'
	NomSubEnt[2] = 'RecTransferenciaVal'

	*-- Propiedades Auxiliares internas del Componente
	Protected EsSMOrigen, EsSMDestino, MotivoComp, TipoCompDet, RecepcionMasiva, Estado, CCDestino, EsPD, NroComp, PreFi, IdbOrigen, IdbDestino, EsAdministracion, IdtempAux, DestinoEsPD, EsunAjuste, NoUsaNumerador, EsInterface, IdEmpresaDestino, IdEmpresaOrigen, IdRegionOrigen,idPais,IdbTRF,IdMovTRF,FechaContable,IdempresaRT,IdRegionRT,RecepcionAuto,IdTipoCompAsoc
	Protected Hayrechazados, TrFxA,SinAjuste,CCSTOCK, AceptacionFinal
	
	TrFxAJ = 0
	
	ResMNA = .f.
	
	*=====================================================================================================================================================================================
	Function NuevoCompletoExt()
	*=====================================================================================================================================================================================
		This.Nuevo()
		If This.IsOk
			*-- Nuevo detalle
			With This.CrearSubEnt('RecTraDet')  && crea subentidad, le asocia Res, etc
				If Not .NuevoV()
					This.Err.SetFrom( .Err )
				Endif
			EndWith
		Endif
		If This.IsOk
			*-- Nuevo detalle
			With This.CrearSubEnt('RecTransferenciaVal')  
				If Not .NuevoCompleto()
					This.Err.SetFrom( .Err )
				Endif
			EndWith
		Endif

		*-- Retorna XML
		Return Iif(This.IsOk, This.Res.Save(), Null)
	EndFunc	
	
	*=====================================================================================================================================================================================
	Function i_NuevoCompleto(LnidCC, lnIdb, lnIdMov, llAjuste, lnIdbO, lnIdMovO)
	*=====================================================================================================================================================================================
		
		Local LORSRESTRANVAL,LCXML
		Local loRsResTranCab, loRsResTranDet, loRsTranCab
		Set Step On
		* Seteo del RES
		If (Vartype(llAjuste) <> 'L')
			This.Nuevo() 
			If This.IsOk
				*-- Nuevo detalle
				With This.CrearSubEnt('RecTraDet')  && crea subentidad, le asocia Res, etc
					If Not .NuevoV()
						This.Err.SetFrom( .Err )
					Endif
				EndWith
			Endif

			** leer Completo de la Transferencia
			If This.IsOk
				With This.CrearNuevaEnt('Transfer',This.Res )
					.LeerCompleto( lnIdb, lnIdMov, llAjuste, lnIdbO, lnIdMovO)
					If not .IsOk
						This.Err.SetFrom(.Err)
					EndIf
				EndWith
			EndIf
		Else
			This.Nuevo() 
			If This.IsOk
				*-- Nuevo detalle
				With This.CrearSubEnt('RecTraDet')  && crea subentidad, le asocia Res, etc
					If Not .NuevoV()
						This.Err.SetFrom( .Err )
					EndIf
					If Not .LeerNTRF(lnIdb, lnIdMov)
						This.Err.SetFrom( .Err )
					Endif
				EndWith
			EndIf

			** leer Completo de la Transferencia
			If This.IsOk
				With This.CrearNuevaEnt('Transfer',This.Res )
					.IdTemp = This.IdTemp
					.leer(lnIdb, lnIdMov)
					If not .IsOk
						This.Err.SetFrom(.Err)
					EndIf
				EndWith
			EndIf
		Endif 
		
		*-- This.IsOk Agregado x MOM.
		If this.isok
			** obtengo Rs Ado para pasar los datos entre RS
			
			loRsResTranCab = This.Res.GetRs(This.NOMENTIDAD)		&& Cabecera de Recepciones
			If (Vartype(llAjuste) == 'L')
				loRsResTranDet = This.Res.GetRs("AuxRecTraDet")		&& Detalle de Recepciones
			Endif 
			loRsTranCab	   = This.Res.GetRs("Transfer")				&& Leer de Cabecera de Transferencia
		EndIf 
		
		* Grabacion de Cabecera de Recepcion con datos de Transferencia
		If this.isok and loRsTranCab.recordCount > 0
			loRsTranCab.MoveFirst
			DO while Not loRsTranCab.Eof() 
				loRsResTranCab.Fields("Idb").Value 				= LnidCC
				loRsResTranCab.Fields("IdTipoCompDetAsoc").Value= loRsTranCab.Fields("IdTipoCompDet").Value
			*--correcion FRZ marcelo 07/08/2002				
				loRsResTranCab.Fields("FhGeneracion").Value		= Date()
			*--Fin COrrecion FRZ marcelo 07/08/2002								
				loRsResTranCab.Fields("IdbAsoc").Value			= loRsTranCab.Fields("Idb").Value
				loRsResTranCab.Fields("IdMovAsoc").Value		= loRsTranCab.Fields("IdMov").Value
				loRsResTranCab.Fields("Obs").Value				= ''
				loRsResTranCab.Fields("Fecha").Value			= Date()
				loRsResTranCab.Fields("manual").Value			= loRsTranCab.Fields("manual").Value
				loRsResTranCab.Fields("Interco").Value			= "N"
				loRsResTranCab.Fields("Facturado").Value		= Null
				If Isnull(loRsTranCab.Fields("IdMotivoComp").Value)
					loRsResTranCab.Fields("IdTipoCompDet").Value 	= 0
				Else
					loRsResTranCab.Fields("IdTipoCompDet").Value 	= loRsTranCab.Fields("IdMotivoComp").Value
				Endif 
				loRsTranCab.MoveNext
				loRsResTranCab.UpdateBatch()
			EndDo
		EndIf 


		*-- Valorizacion
		If This.IsOk
			With This.CrearNuevaEnt('RecTransferenciaVal',This.Res )
				If Not .NuevoCompleto()
					This.Err.SetFrom( .Err )
				EndIf
			EndWith
		EndIf
		
		If This.IsOk
			loRsResTranVal = This.Res.GetRs("RecTransferenciaVal")
			If loRsResTranVal.Recordcount() > 0
				loRsResTranVal.Delete
				loRsResTranVal.UpdateBatch()
			Endif 
			*-- retorna XML
			lcXml = This.Res.Save()
			This.Res.reset()
		EndIf 
		
		loRsResTranCab = Null 
		loRsResTranDet = Null

		Return Iif(This.IsOk, lcXml, Null)
	EndFunc
	*=====================================================================================================================================================================================
	*Creado Por Luciano Ciotola
	*Fecha 17/04
	*Se crea un nuevo servicio NuevoCompleto Para poder excluir articulos de la pocket sin afectar a los demas usuarios del servicio actual
	
	Function i_NuevoCompletoPocket(LnidCC, lnIdb, lnIdMov, llAjuste, lnIdbO, lnIdMovO)
	*=====================================================================================================================================================================================
		
		Local LORSRESTRANVAL,LCXML
		Local loRsResTranCab, loRsResTranDet, loRsTranCab
		
		Set Step On
		* Seteo del RES
		If (Vartype(llAjuste) <> 'L')
			This.Nuevo() &&No llaman articulos
			If This.IsOk
				*-- Nuevo detalle
				With This.CrearSubEnt('RecTraDet')  && crea subentidad, le asocia Res, etc
					If Not .NuevoPocket(lnIdb, lnIdMov) &&Nuevo Metodo para traer los articulos sin unidad logistica
						This.Err.SetFrom( .Err )
					Endif
				EndWith
			Endif

			** leer Completo de la Transferencia
			If This.IsOk
				With This.CrearNuevaEnt('Transfer',This.Res )
					.LeerCompletoPocket(lnIdb, lnIdMov, llAjuste, lnIdbO, lnIdMovO) &&Nuevo Metodo para traer los articulos sin unidad logistica
					If not .IsOk
						This.Err.SetFrom(.Err)
					EndIf
				EndWith
			EndIf
		Else
			This.Nuevo() &&No llaman articulos
			If This.IsOk
				*-- Nuevo detalle
				With This.CrearSubEnt('RecTraDet')  && crea subentidad, le asocia Res, etc
					If Not .NuevoPocket(lnIdb, lnIdMov)	&&Nuevo Metodo para traer los articulos sin unidad logistica
						This.Err.SetFrom( .Err )
					EndIf
					If Not .LeerNTRFPocket(lnIdb, lnIdMov) &&Nuevo Metodo para traer los articulos sin unidad logistica
						This.Err.SetFrom( .Err )
					Endif
				EndWith
			EndIf

			** leer Completo de la Transferencia
			If This.IsOk
				With This.CrearNuevaEnt('Transfer',This.Res )
					.IdTemp = This.IdTemp
					.leer(lnIdb, lnIdMov)
					If not .IsOk
						This.Err.SetFrom(.Err)
					EndIf
				EndWith
			EndIf
		Endif 
		
		*-- This.IsOk Agregado x MOM.
		If this.isok
			** obtengo Rs Ado para pasar los datos entre RS
			
			loRsResTranCab = This.Res.GetRs(This.NOMENTIDAD)		&& Cabecera de Recepciones
			If (Vartype(llAjuste) == 'L')
				loRsResTranDet = This.Res.GetRs("AuxRecTraDet")		&& Detalle de Recepciones
			Endif 
			loRsTranCab	   = This.Res.GetRs("Transfer")				&& Leer de Cabecera de Transferencia
		EndIf 
		
		* Grabacion de Cabecera de Recepcion con datos de Transferencia
		If this.isok and loRsTranCab.recordCount > 0
			loRsTranCab.MoveFirst
			DO while Not loRsTranCab.Eof() 
				loRsResTranCab.Fields("Idb").Value 				= LnidCC
				loRsResTranCab.Fields("IdTipoCompDetAsoc").Value= loRsTranCab.Fields("IdTipoCompDet").Value
			*--correcion FRZ marcelo 07/08/2002				
				loRsResTranCab.Fields("FhGeneracion").Value		= Date()
			*--Fin COrrecion FRZ marcelo 07/08/2002								
				loRsResTranCab.Fields("IdbAsoc").Value			= loRsTranCab.Fields("Idb").Value
				loRsResTranCab.Fields("IdMovAsoc").Value		= loRsTranCab.Fields("IdMov").Value
				loRsResTranCab.Fields("Obs").Value				= ''
				loRsResTranCab.Fields("Fecha").Value			= Date()
				loRsResTranCab.Fields("manual").Value			= loRsTranCab.Fields("manual").Value
				loRsResTranCab.Fields("Interco").Value			= "N"
				loRsResTranCab.Fields("Facturado").Value		= Null
				If Isnull(loRsTranCab.Fields("IdMotivoComp").Value)
					loRsResTranCab.Fields("IdTipoCompDet").Value 	= 0
				Else
					loRsResTranCab.Fields("IdTipoCompDet").Value 	= loRsTranCab.Fields("IdMotivoComp").Value
				Endif 
				loRsTranCab.MoveNext
				loRsResTranCab.UpdateBatch()
			EndDo
		EndIf 


		*-- Valorizacion
		If This.IsOk
			With This.CrearNuevaEnt('RecTransferenciaVal',This.Res )
				If Not .NuevoCompleto()
					This.Err.SetFrom( .Err )
				EndIf
			EndWith
		EndIf
		
		If This.IsOk
			loRsResTranVal = This.Res.GetRs("RecTransferenciaVal")
			If loRsResTranVal.Recordcount() > 0
				loRsResTranVal.Delete
				loRsResTranVal.UpdateBatch()
			Endif 
			*-- retorna XML
			lcXml = This.Res.Save()
			This.Res.reset()
		EndIf 
		
		loRsResTranCab = Null 
		loRsResTranDet = Null

		Return Iif(This.IsOk, lcXml, Null)
	EndFunc

	*=====================================================================================================================================================================================
	Function i_LeerCompleto(lnIdb, lnIdMov)
	*=====================================================================================================================================================================================
		This.Leer( lnIdb, lnIdMov)
		If This.IsOk 
			*-- Lee detalle3
			With This.CrearSubEnt('RecTraDet')  && crea subentidad, le asocia Res, etc
				If Not .LeerN(lnIdb, lnIdMov)
					This.Err.SetFrom( .Err )
				EndIf
			EndWith
		EndIf

		*-- retorna XML
		Return Iif(This.IsOk, This.Res.Save(), Null)
	EndFunc

	*=====================================================================================================================================================================================
	Function i_LeerxAjuste(lnIdb, lnIdMov, llAjuste, lnIdbO, lnIdMovO)
	*=====================================================================================================================================================================================
		This.Leer(lnIdbO, lnIdbO)
		If This.IsOk 
			** leer Completo de la Transferencia
			If This.IsOk
				With This.CrearNuevaEnt('Transfer',This.Res )
					.LeerCompleto( lnIdb, lnIdMov, llAjuste, lnIdbO, lnIdMovO)
					If not .IsOk
						This.Err.SetFrom(.Err)
					EndIf
				EndWith
			EndIf
		EndIf
		*-- retorna XML
		Return Iif(This.IsOk, This.Res.Save(), Null)
	EndFunc

	*=====================================================================================================================================================================================
	Function i_LeerCompletoxAsoc(lnIdb, lnIdMov)
	*=====================================================================================================================================================================================
		Local loRsTranferCab

		This.LeerxAsoc(lnIdb, lnIdMov)

		*-- Agregado x MOM.
		If This.IsOk
			loRsTranferCab = This.Res.GetRs(This.NOMENTIDAD)		&& Cabecera de Recepciones			
			
			If loRsTranferCab.RecordCount > 0
				loRsTranferCab.Movefirst
				lnIdb 		   = loRsTranferCab.Fields("idb").Value		
				lnIdMov 	   = loRsTranferCab.Fields("idMov").Value		
				If This.IsOk 
					*-- Lee detalle3
					With This.CrearSubEnt('RecTraDet')  && crea subentidad, le asocia Res, etc
						If Not .LeerNAju(lnIdb, lnIdMov)
							This.Err.SetFrom( .Err )
						EndIf
					EndWith
				Endif 
			Else
				*-- FRZ - Luk - 15-10-2002
				*-- Error ortográfico en el mensaje
				This.Err.SetNew(666 , "No existe la Recepción, o tiene mal el estado la Transferencia", '')
				*-- FIN FRZ - Luk - 15-10-2002
			EndIf 	
		EndIf
		
		*-- retorna XML
		Return Iif(This.IsOk, This.Res.Save(), Null)
	EndFunc

	*=====================================================================================================================================================================================
	Function LeerxAsoc(lnIdb, lnIdMov)
	*=====================================================================================================================================================================================
		With This.Global.GetDsc( This.ClaseDsc, This.DataServer, This.PrefijoSp)
			If Not .CargarRsAdo(This.Res, This.NomTabla, "LeerxAsoc", lnIdb, lnIdMov)
				This.Err.SetFrom( .Err, .Err.Value)
			EndIf
		EndWith
		Return This.IsOk
	EndFunc

	*=====================================================================================================================================================================================
	Function ObtenerIdInterno()
	*=====================================================================================================================================================================================
		Local loRsEntidad, lnIdb
		
		loRsEntidad = This.Res.GetRs(This.NOMENTIDAD)
		
		If (loRsEntidad.RecordCount > 0)
			loRsEntidad.MoveFirst
			*--Obtiene clave para obtener el id interno del comprobante
			lnIdb = loRsEntidad.Fields("Idb").Value
			*-- Nro de Contador
			With This.Global.GetCmd( This.DataServer, This.PREFIJOSP)
				This.IdInterno = This.ObtenerNro(lnIdb)
				If not .IsOk
					This.Err.SetFrom( .Err, .Err.Value)
				Endif
			EndWith
		Endif
		loRsEntidad = NUll
		Return This.IsOk
	EndFunc

	*=====================================================================================================================================================================================
	Function i_Insertar(lcXml,lcEsSMOrigen,tlEsPorHH,tnIdTransaccion, llVieneDeRecepTrans)
	*=====================================================================================================================================================================================
		Local LNIDB,LNIDBAUX,LNIDMOVAUX,LCARTINOVENTAXML,LCSTOCORIGEN,LCMETODO, LORSRESTRANCAB

		If Not THIS.RecepcionMasiva
			This.EsSMOrigen = lcEsSMOrigen
			If This.XmlToRes( lcXml)
				This.PrepararSubEnt()
			EndIf

			If This.NoUsaNumerador = .f.
				*-- Para recuperar el IdInterno ...
				If This.IsOk And !Empty(This.CampoIdInterno)
					This.ObtieneyReemplazaIdInterno()
				Endif
			Endif 
			
			*-- prepara para guardar (insercion en temp.)
			If This.IsOk 
				This.PrepGuardar( beTipoValInse)
			EndIf 

			*-- si corresponde genera mensaje para BizTalk del evento actual
			If This.IsOk and This.AutoGenerarMsgBts
				This.GenerarMsgBtsFromTables( lcXml, "Upsert", "I")
			EndIf 
			
			*-- Agregado x MOM.
			If This.IsOk 			
				loRsResTranCab  	= This.Res.GetRs(This.NOMENTIDAD)		&& Cabecera de Recepciones
				This.MotivoComp 	= loRsResTranCab.Fields("IdTipoCompDet").Value
				This.IdbDestino 	= loRsResTranCab.Fields("Idb").Value
				This.FechaContable 	= loRsResTranCab.Fields("Fecha").Value
				This.IdTipoCompAsoc = loRsResTranCab.Fields("IdTipoCompDetAsoc").Value
				loRsResTranCab.Fields("IdTipoCompDet").Value = 56

				Local loResCC
				loResCC = This.Global.GetResource()
				loResCC.ReqFormats = "DS.ADO"
				loResCC.DefaultTableType = 'R'  

				Local loRsCC
				lnIdb = loRsResTranCab.Fields("Idb").Value
				This.InvocarOtraApp( loResCC, "MNL", "CC", "LeerxIdb", lnIdb)
				If this.IsOk
					loRsCC 	  = loResCC.GetRs("CC")					
					loRsCC.MoveFirst
					*-- Empresa Destino (la que recepciona)
					This.IdEmpresaDestino = loRsCC.Fields("idempresa").Value
					This.CCSTOCK = loRsCC.Fields("CC").Value
					loRsCC = NUll
				Endif
			EndIf

			*-- Agregado x MOM.
			If This.IsOK
				loResCC.Reset 
				loResCC.ReqFormats = "DS.ADO"
				loResCC.DefaultTableType = 'R'
				
				lnIdb = loRsResTranCab.Fields("IdbAsoc").Value
				This.InvocarOtraApp( loResCC, "MNL", "CC", "LeerxIdb", lnIdb)
				If this.IsOk
					loRsCC 	  = loResCC.GetRs("CC")					
					loRsCC.MoveFirst
					*-- Empresa Destino (la que recepciona)
					This.IdEmpresaOrigen = loRsCC.Fields("IdEmpresa").Value	
					This.IdRegionOrigen  = loRsCC.Fields("IdRegion").Value	
					loRsCC = NUll
					loResCC = NUll
				Endif
			EndIf

			If this.IsOk
				*-- Si los id empresa son distintos es intercompany
				If 	This.IdEmpresaOrigen <> This.IdEmpresaDestino
					loRsResTranCab.Fields("Interco").Value = "S"
				Else
					loRsResTranCab.Fields("Interco").Value = "N"
				Endif 
			endif 
		
			If this.IsOk
				If loRsResTranCab.Fields("Interco").Value = "S"
					If This.AceptacionFinal
						Local loRsTransferCab
						loRsTransferCab  	= This.Res.GetRs("Transfer")
						
						Local loResTemporario, loRSAuxiliar
						loResTemporario = This.Global.GetResource()

						lnIdbAux   = loRsTransferCab.Fields("IdbAsoc").Value 	
						lnIdMovAux = loRsTransferCab.Fields("IdMovAsoc").Value  

						With This.Global.GetDsc( This.ClaseDsc, This.DataServer, This.PrefijoSp)
							If Not .CargarRsAdo(loResTemporario, This.NomTabla, "Leer", lnIdbAux, lnIdMovAux)
								This.Err.SetFrom( .Err, .Err.Value)
							EndIf
						EndWith

						If this.IsOk
							loRSAuxiliar = loResTemporario.GetRs(This.NOMENTIDAD)
							Select EstadosInterco
							Append Blank
							Replace IdbAsoc 	With loRSAuxiliar.Fields("Idb").Value 	,;
									idMovAsoc	With loRSAuxiliar.Fields("IdMov").Value  ,;
									TS			With loRSAuxiliar.Fields("TS").Value 

							Store NUll To loResTemporario, loRSAuxiliar, loRsTransferCab
							
							*-- Recepcion Final no debe quedar para facturar
							loRsResTranCab.Fields("Interco").Value = "S"
							loRsResTranCab.Fields("Facturado").Value = Null
						EndIf 
					Else
						If This.estado = "J"
							* Si tiene un Ajuste el Facturado es = "P"
							loRsResTranCab.Fields("Facturado").Value = "P"
						Else
							* Si no tiene Ajuste es Facturado es = "N"
							loRsResTranCab.Fields("Facturado").Value = "N"
						Endif 
					Endif 
				Else
					loRsResTranCab.Fields("Facturado").Value = Null
				Endif 	
			EndIf		

			*-- Solo si esta grabando en tablas temporales ...
			If This.IsOk And This.UsaManliba
				*-- Prepara para grabar en tablas temporales ...
				lcArtiNoVentaXML = This.PrepGuardarMAN(beTipoValInse)
				*-- Llamo al insertar de detalles en Manliba ...
				If This.IsOk
					This.InsertarTmp()	&& DEtalle
				EndIf
			Endif
		Endif 
Set Step On
		************************************************
		************* RECEPCION MASIVA *****************
		************************************************
		*-- Agregado x MOM.
		If This.IsOk
			If Not This.EsAdministracion
		 		*-- valida y Arma el Stock
		 		If THIS.RecepcionMasiva
			 		lcArtiNoVentaXML = This.PrepGuardarMAN(beTipoValInse)
					*-- Agregado x MOM.
					If This.IsOk
						With This.CrearSubEnt('RecTransferenciaVal')  && crea subentidad, le asocia Res, etc
							.idtemp = This.idtemp
							.InsertarVal()
							If Not .IsOk
								This.Err.SetFrom( .Err )
							Endif
						EndWith
				 	Endif 
				EndIf
		 	
				If This.IsOk
					LcStocOrigen =  This.Validar( beTipoValInse,lcArtiNoVentaXML, llVieneDeRecepTrans)
				EndIf

				If This.IsOk and Not Empty(LcStocOrigen) 
					*--	Selecciona SP a Ejecutar
					If 	This.EsPD = "S" And This.EsSMDestino = "S" 	&& 	*-- Si el destino es Local y el Origen es PD 
						LcMetodo = "InsertarXMLCoRT"
					Else											&& Todo lo demas
						LcMetodo = "InsertarXML"
					Endif 
				EndIf
				
	 			*-- Inserta el Stock en manliba
				If This.IsOk 
					Local loResStock
					loResStock = This.Global.GetResource()
					loResStock.ReqFormats = "DS.ADO"
					loResStock.DefaultTableType = 'R'  
					loResStock.Load(LcStocOrigen)

					*--- Insertar Stock de Origen 
					With This.CrearNuevaEnt('MovimientosDet',loResStock)
						.IdInterno = This.IDINTERNO
						.IdTemp = This.IdTemp
						.InsertarTmpSubEnt(.T.,"InsertarXMLCoRT")
						If Not .IsOk
							This.Err.Setfrom( .Err)
						EndIf				
					Endwith
				EndIf

				*-- Agregado x MOM.
				If This.ISOk			
					*--- Insertar Stock de Destino
					With This.CrearNuevaEnt('MovimientosDet',This.Res)
						.IdInterno = This.IDINTERNO
						.IdTemp = This.IdTemp
						.InsertarTmpSubEnt(.T.,lcMetodo)
						If Not .IsOk
							This.Err.Setfrom( .Err)
						EndIf				
					Endwith
				EndIf
			Endif 
		EndIf
		
		loRsResTranCab = NUll
		Return Iif(This.IsOk, '', Null)
	EndFunc

	*=====================================================================================================================================================================================
	Function i_Recepcionar(lcXmlRecepciones, lnIdCC, lcEsSMOrigen, lnEstado, lcEsSMDestino, lcEsPD, lnTrans, lnPrefijo, lcIdBD, lcAdmin, lcIdPais, lcAuto, llEsporHH,lnIdTransaccion, llVieneDeRecepTrans)
	*=====================================================================================================================================================================================
		Local lcResult	
		Set Step On			
		lcResult = This.Recepcionar(lcXmlRecepciones, lnidCC, lcEsSMOrigen, lnEstado, lcEsSMDestino, lcEsPD, lnTrans, lnPrefijo, lcIdBD, lcAdmin, lcIdPais, lcAuto,llEsporHH,lnIdTransaccion, llVieneDeRecepTrans)
		Return Iif(This.IsOk, lcResult, Null)
	Endfunc 	

	*=====================================================================================================================================================================================
	Function Recepcionar(lcXmlRecepciones, lnidCC, lcEsSMOrigen, lnEstado, lcEsSMDestino, lcEsPD, lnTrans, lnPrefijo, lcIdBD, lcAdmin, lcIdPais, lcAuto,llEsporHH,lnIdTransaccion, llVieneDeRecepTrans)
	*=====================================================================================================================================================================================

		Local lnIdCC, lcXmlRecepciones, lcXml, lcXMLAjuste, lcEstadosXML, LCRESULTOLD

		Local LORSVAL,LORSVALVAR,LNNROCOMP,LCTRFXML,LCTRFXMLFINAL,LORSAJUCAB,;
			  LORESCCAUXI,LNCC,LOAUXRESTMP,LOTRANSFER_ENT,LORESMOTIVO,LCIDTEMPORI,;
			  LLRECHAZADOS,LCINTERCO,LCFACTURADO,LNDESCEMPRESA,LCDESREG,LNEMPRESA,LNREGION,;
			  LORSMOTIVOCOMP,LCPREFIJOTRF,LNCOMIENZO,LNLARGO,LCNROTRF,LCTRANSFERENCIA,LCTRF,;
			  LORESESTADOS,LORESESTADOSINTERCO,LCXMLESTADOINTERCO,LCRESULTOLD
			  
		Local lcResult, lcIdTipoDestino
		
		Set Step On	  
		lcXMLAjuste = ''
		lcEstadosXML = ''
		Create Cursor EstadosInterco (IdBAsoc I, IdMovAsoc I, TS C(24))
		This.IdPais = lcIdPais
		This.EsSMDestino = lcEsSMDestino
		This.EsAdministracion = lcAdmin
		This.EsPD = lcEsPD
		This.RecepcionAuto = lcAuto

		If (Vartype(lnIdCC) == 'L')
			This.Estado 	 = lnEstado
			This.NroComp	 = lnTrans
			This.Prefi		 = lnPrefijo

			This.i_Insertar(lcXmlRecepciones, lcEsSMOrigen,llEsPorHH,lnIdTransaccion, llVieneDeRecepTrans)
			
			If This.IsOk
				If This.Estado = 'J'
					Local loRsDatos, loRsMov ,loRsTRF , loRsArtic, loRsRecepcion, loTRFRes
					Local lnIdbTRFOri, lnIdMovTRFOri, loRsTrfProv
					
					loRsDatos		= This.Res.GetRs('Datos')
					loRsMov  		= This.Res.GetRs('MovimientosDet')
					loRsTRF  		= This.Res.GetRs('TransferAjuste')
					loRsArtic 		= This.Res.GetRs('TransferArti')
					loRSVal 		= This.Res.GetRs('TransferVal')
					loRSVALVAR		= This.Res.GetRs('TransferValVar')
					loRsTrfProv		= This.Res.GetRs('TransferDetProv')
	
					Select MoviStock
					Index On Id Tag Id
					*-- Replazo el IdMov Asociado al Ajuste
					loRsTRF.Fields('IdMovAsoc').Value = This.IdInterno
					
					*-- Remplazo el Stock Hasta del Ajuste
					loRsMov.MoveFirst()
					DO While Not loRsMov.Eof()
						loRsMov.Fields('IdStockH').Value = 7
						loRsMov.Fields('IdBAsoc').Value = loRsTRF.Fields('IdBH').Value 
						Select MoviStock
						If Seek(loRsMov.Fields('Id').Value, 'MoviStock')
							loRsMov.Fields('IdStockD').Value = MoviStock.IdStockH
						Endif
						loRsMov.MoveNext()
					EndDo
					
					loRsRecepcion = This.Res.GetRs(This.NomTabla)
					loRsTRF.Fields('IdBAsoc').Value = loRsRecepcion.Fields('IdB').Value
					loRsTRF.Fields('IdTipoCompDetAsoc').Value = loRsRecepcion.Fields('IdTipoCompDet').Value

					*--Nro de Transferencia Original
					lnIdbTRFOri   = loRsRecepcion.Fields('IdbAsoc').Value
					lnIdMovTRFOri = loRsRecepcion.Fields('IdMovAsoc').Value
								
					lnPrefijo = loRsRecepcion.Fields('IdB').Value
					lnNroComp = loRsRecepcion.Fields('IdMov').Value
					loTRFRes = This.Global.GetResource()
					loTRFRes.ReqFormats = 'DS.ADO'
					loTRFRes.DefaultTableType = 'R'  
					loTRFRes.AddRs(loRsTRF, 'TransferAjuste')
					If This.EsInterface = .F.
						loTRFRes.AddRs(loRsArtic, 'TransferArti')
					Endif
					loTRFRes.AddRs(loRsDatos, 'Datos')
					loTRFRes.AddRs(loRsMov, 'MovimientosDet')
					loTRFRes.AddRs(loRSVal, 'TransferVal')
					loTRFRes.AddRs(loRSValVar, 'TransferValVar')
					loTRFRes.AddRs(loRsTrfProv, 'TransferDetProv')					
					lcTRFXml = loTRFRes.Save()

					* -- Invoca a TransferAjuste para crear una Transferencia por Ajuste
					If This.IsOk
						With This.CrearNuevaEnt('TransferAjuste')
							.IdTemp = This.IdTemp
			
							lcTRFXmlFinal= .InsertarAjuste(lcTRFXml, lnPrefijo, lnNroComp, This.ResMNA, This.IdEmpresaRt, This.IdRegionRt, lnIdbTRFOri, lnIdMovTRFOri)
							If Not .IsOk
								This.Err.SetFrom(.Err)
							Else
								Local loResTRF, loRsAjuCabTmp
								loResTRF = This.Global.GetResource()
								loResTRF.Load(lcTRFXmlFinal)
								loRsAjuCabTmp = loResTRF.GetRs('TransferAjuste')
								This.TrFxAJ = loRsAjuCabTmp.Fields('IdMov').Value
								loRsAjuCabTmp = Null
								loRsAjuCab = Null
							EndIf

						Endwith
					EndIf
				Endif 
			Endif
		Else
			*==================================================================================================================
			* 					R E C E P C I O N       M A S I V A 
			*==================================================================================================================
			*-- Correcion FRZ Andrea O 15/08 		loResAuxi.DefaultTableType = 'R'  
			*--Obtengo el CC para el parte de recepcion
			Local loRsCCAuxi
			loResCCAuxi = This.Global.GetResource()
			loResCCAuxi.SetReqFormats('TS.ATT')
			This.InvocarOtraApp(loResCCAuxi, 'MNL', 'CC', 'LeerxIdB', lcIdbD)
			If This.IsOk
				loRsCCAuxi = loResCCAuxi.GetRs(0)
				If loRsCCAuxi.RecordCount() > 0
					loRsCCAuxi.MoveFirst()
					lnCC = loRsCCAuxi.Fields('CC').Value
				Else
					This.Err.SetNew(2, 'CC inexistente.')
				EndIf
			EndIf 
			loRsCCAuxi = Null
			loResCCAuxi.Release()
			*-- Fin Correcion FRZ Andrea O 15/08
			*--------------
			This.estado = "C"
			This.RecepcionMasiva = .T.
			This.CCDestino 		 = LnidCC
			Create Cursor Recepcionados (NroTransferencia c(20),Recepcion c(13), IdMovTRF I,IdbAsoc I,idMovAsoc I, IdMovTrfAV I, IdbAV I)
			
			* Obtiene Nro IDTEMP
			With This.Global.GetCmd( "MAN", "MANBizEnt_")
				If Not .Execute( "ObtenerIdTemp")
					This.Err.SetFrom( .Err, .Err.Value)
				Else
					This.IdTemp = .AdoCmd.Parameters.Item( beCantParSpUniv+1).Value
				Endif
			Endwith

			If This.IsOk	
				Local loAuxRes, loResAjuste
				loAuxRes = This.Global.GetResource()
				loAuxRes.ReqFormats 	  = "DS.ADO"
				loAuxRes.DefaultTableType = 'R'  
				loAuxResTmp = This.Global.GetResource()
				loResAjuste = This.Global.GetResource()

				If not loAuxRes.Load( lcXmlRecepciones)
					This.Err.SetFrom( This.loAuxRes.Err)
					Return .F.
				EndIf 
				Local loRsRecepcion
				loRsRecepcion = loAuxRes.GetRs("Recepcionar")&& Campos Clave de las Transferencia a Recepcionar

				Local loRecTransferenciaVal_Ent, loRecTransferenciaVal_Ent
				loRecTransferenciaVal_Ent = This.CrearNuevaEnt('RecTransferenciaVal',This.Res )
				loTransfer_Ent 		  	  = This.CrearNuevaEnt('TRansfer',loAuxResTmp )

				*-------------------------------------------------------
				loResMotivo = This.Global.GetResource()
				lcIdtempOri = This.IdTemp
				This.IdTemp = Null
				This.ObtenerIdTemp()
				This.IdTempAux = This.IdTemp 
				This.IdTemp = lcIdtempOri

				llRechazados = .f.
				*--Realisa el Ajuste 
				With This.CrearNuevaEnt('Ajuste',loResAjuste)
					.IdTemp = This.IdTempAux
					.I_NuevoCompleto()
					If Not .IsOk
						This.Err.Setfrom( .Err)
					EndIf				
				Endwith

				*-- Agregado x MOM.
				If This.IsOk
					Local loRsAjusteCab, loRsAjusteDet, lnNumero
					loRsAjusteCab = loResAjuste.GetRs('Ajuste')		&& Cabecera del Ajuste
					loRsAjusteCab.Delete 
					loRsAjusteCab.UpdateBatch()
					loRsAjusteDet = loResAjuste.GetRs('AjusteArti')	&& Detalle  del Ajuste
					
					lnNumero = 1
					*-------------------------------------------------------
					*-- ciclo de Insertado
					loRsRecepcion.MoveFirst
					Create Cursor IdInternos (Idmov I,Idb I)
					
					DO while Not loRsRecepcion.Eof() 
						* Obtiene Nro Interno
						This.IdInterno  = This.ObtenerNro(lcIdbD)
						This.IdbDestino = 	lcIdbD
						
						* Guardo el idinterno y el idb para poder mandar la notificacion
						
						Insert Into IdInternos (Idmov ,Idb) Values(Val( This.IdInterno),This.IdbDestino)
		
						If loRsRecepcion.Fields("IdEmpresa").Value <> loRsRecepcion.Fields("EmpDestino").Value
							lcInterco = "S"
							lcFacturado = "N"
							
							If This.RecepcionAuto
								lcFacturado = NUll
								Select EstadosInterco
								Append Blank
								Replace IdbAsoc 	With loRsRecepcion.Fields("IdbAsoc").Value 	 ,;
										idMovAsoc	With loRsRecepcion.Fields("IdMovAsoc").Value ,;
										TS			With loRsRecepcion.Fields("RCTS").Value
							Endif 
						Else
							lcFacturado = Null					
							lcInterco = "N"
						Endif 

						This.IdbTRF   = loRsRecepcion.Fields("Idb").Value
						This.IdMovTRF = loRsRecepcion.Fields("IdMov").Value

						*-- FRZ - Luk - 16-09-2002
						*-- Para que grabe la fecha de imputación ingresada en pantalla
						This.EsSMOrigen   	= loRsRecepcion.Fields("IdTipoO").Value
						This.EsSMDestino  	= loRsRecepcion.Fields("IdTipoD").Value
						This.EsPD		  	= loRsRecepcion.Fields("EsPDDest").Value 
						This.NroComp	  	= loRsRecepcion.Fields("NroTransferencia").Value 
						This.PreFi		  	= loRsRecepcion.Fields("Prefijo").Value 					
						This.MotivoComp	  	= loRsRecepcion.Fields("IdMotivoComp").Value
						This.idbOrigen	  	= loRsRecepcion.Fields("Idb").Value
						This.tipocompdet  	= loRsRecepcion.Fields("Idtipocompdet").Value
						This.IdEmpresaOrigen= loRsRecepcion.Fields("IdEmpresa").Value
						This.IdRegionOrigen	= loRsRecepcion.Fields("IdRegion").Value
						This.FechaContable 	= loRsRecepcion.Fields("Fecha").Value
						*This.FechaContable 	= Date()
						
						*-- Insertar Temporal
						With This.Global.GetCmd( This.DataServerMAN, This.PrefijoSpMAN)
							If Not .Execute("InsertarTemp", this.IdTemp, loRsRecepcion.Fields("Idb").Value, loRsRecepcion.Fields("IdMov").Value, LnidCC, This.IdInterno, lcInterco, lcFacturado, This.FechaContable)
								If Empty(This.err.Value)
									This.Err.SetFrom( .Err, .Err.Value)
								EndIf
							EndIf
						Endwith
						*-- FIN FRZ - Luk - 16-09-2002				


						*----------------------------------------*
						*									     *
						* - Solo si ee una Recpcion Automatica - *
						*									     *
						*----------------------------------------*
						*-- Limpio el Res para no consumir memoria y no tenmer basura en el Res
						loAuxResTmp.Reset

						If This.RecepcionAuto And This.IsOk 
							
							lnDescempresa  	= loRsRecepcion.Fields("DescripEmpresa").Value
							lcDesReg = loRsRecepcion.Fields("DescripRegion").Value
							*-- Lee los Articulos Rechazados
							loRsRechazados = Null
							* Antiguo LLamado 
							loTransfer_Ent.LeerNDet(loRsRecepcion.Fields("Idb").Value, loRsRecepcion.Fields("IdMov").Value)
							If not loTransfer_Ent.IsOk
								This.Err.SetFrom(loTransfer_Ent.Err)
							EndIf						
							
							If This.IsOk
								Create Curso ArtiEstado (Idb I, Idmov I,ID I, IdInt I, Estado c(1), TS c(24))
								loRsRechazados = loAuxResTmp.GetRs("Rechazados")
								loRsRechazados.Filter = "estado = 'P'" 
								DO while Not loRsRechazados.Eof() 
									Insert Into ArtiEstado ;
										   (Idb, Idmov, ID, IdInt, TS, Estado ) ;
									Values (loRsRechazados.Fields("Idb").Value 	,;
											loRsRechazados.Fields("IdMov").Value,;
											loRsRechazados.Fields("Id").Value	,;
											loRsRechazados.Fields("IdInt").Value,;
											loRsRechazados.Fields("Ts").Value,'U' )
									loRsRechazados.MoveNext 
								Enddo 
								loRsRechazados.Filter = "estado='R'" 
	*							loRsRechazados.MoveFirst							
								
								If loRsRechazados.Recordcount() > 0
									This.Hayrechazados	= .T.

									*-- limpio el Res de Motivos
									loResMotivo.Reset
									*-- Invoco el a MNL para traer el motivo del decomiso
									If This.IsOk
										lnEmpresa = This.IdEmpresaOrigen 
										lnRegion  = This.IdRegionOrigen
										This.InvocarOtraApp( loResMotivo, "MNL", "MotivosComp", "LeerxTipoAsNeg", lnEmpresa,lnRegion,83)
									Endif 
							
									If This.IsOk
										*-- Obtengo el Rs del Motivo del Decomiso
										loRsMotivoComp = loResMotivo.GetRs('MotivosComp')
	*!*										
										If loRsMotivoComp.recordCount > 1
											This.Err.SetNew(222 , "La siguiente información se encuentra duplicada en el MNO:"+Chr(13)+;
											"Empresa: "+ Alltrim(lnDescempresa) + Chr(13)+;
											"Motivo: Error en Recepción de Transferencia"+ Chr(13)+;
											"Signo del Motivo: Negativo"+ Chr(13)+;
											"Comprobante: Ajuste"+ Chr(13)+;
											"Documento Asociado: Transferencia por Ajuste"+ Chr(13)+;
											"No se puede rechazar la mercadería transferida por ajuste"+ Chr(13)+;
											"hasta que no se corrija este error.", '')
										Endif 


										If loRsMotivoComp.recordCount = 0
											This.Err.SetNew(222 , "Falta la siguiente información en el MNO"+Chr(13)+;
											"o ha sido inactivada para la región " +Alltrim(lcDesReg) + Chr(13)+;
											"Empresa: " + Alltrim(lnDescempresa) + " Motivo: Error en Recepción de Transferencia" + Chr(13)+;
											"Signo del Motivo: Negativo " + Chr(13)+;
											"Comprobante: Ajuste"+ Chr(13)+;
											"Documento Asociado: Transferencia por Ajuste"+ Chr(13)+;
											"No se puede rechazar la mercadería transferida por ajuste"+ Chr(13)+;
											"hasta que no se cargue o active esta información.", '')
										Endif 
									Endif 

									If This.IsOk
	*									If loRsAjusteCab.RecordCount() > 0
											loRsAjusteCab.AddNew
	*									Else
	*										loRsAjusteCab.MoveFirst									
	*									Endif 

										loRsAjusteCab.Fields("Idb").Value 				= This.IdbOrigen
										loRsAjusteCab.Fields("IdMov").Value 			= lnNumero
										loRsAjusteCab.Fields("IdTipoCompDet").Value		= 24
										loRsAjusteCab.Fields("Fecha").Value				= Date()
										loRsAjusteCab.Fields("FhImputacion").Value 		= Date()
										loRsAjusteCab.Fields("IdbAsoc").Value			= loRsRechazados.Fields("Idb").Value
										loRsAjusteCab.Fields("IdTipoCompDetAsoc").Value	= 83
										loRsAjusteCab.Fields("IdMovAsoc").Value			= loRsRechazados.Fields("IdMov").Value
										loRsAjusteCab.Fields("Obs").Value				= ' '

										
										loRsRechazados.MoveFirst
										DO while Not loRsRechazados.Eof() 
											loRsAjusteDet.AddNew
											loRsAjusteDet.Fields("idb").Value			= This.IdbOrigen
											loRsAjusteDet.Fields("idMov").Value			= lnNumero
											loRsAjusteDet.Fields("id").Value			= loRsRechazados.Fields("Id").Value
											loRsAjusteDet.Fields("Scanning").Value	    = Alltrim(loRsRechazados.Fields("Scanning").Value)
											loRsAjusteDet.Fields("UxB").Value		    = loRsRechazados.Fields("UxB").Value
											loRsAjusteDet.Fields("IdStock").Value		= 7
											loRsAjusteDet.Fields("SS").Value			= loRsRechazados.Fields("SS").Value
											loRsAjusteDet.Fields("Cantidad").Value		= loRsRechazados.Fields("Cantidad").Value * -1
											loRsAjusteDet.Fields("Unidades").Value		= loRsRechazados.Fields("Unidades").Value * -1
											loRsAjusteDet.Fields("Signo").Value		= -1
											If loRsMotivoComp.recordCount = 1 
												loRsAjusteDet.Fields("IdMotivoComp").Value	= loRsMotivoComp.Fields("IdMotivo").Value
												loRsAjusteDet.Fields("IdCuenta").Value		= loRsMotivoComp.Fields("IdCuenta").Value
											Endif 
	*!*											loRsAjusteDet.Fields("IdMotivoComp").Value	= 1
	*!*											loRsAjusteDet.Fields("IdCuenta").Value		= 1

											loRsRechazados.MoveNext
										Enddo
										loRsMotivoComp = NUll							
										loRsRechazados = NUll
									Endif 
								Endif 
								loRsRechazados = NUll
							Endif 
						Endif 
												
						*-- Valorizacion 
						If This.IsOk			
							loRecTransferenciaVal_Ent.NuevoCompletoRTM()
							If not loRecTransferenciaVal_Ent.IsOk
								This.Err.SetFrom(loRecTransferenciaVal_Ent.Err)
							EndIf
						EndIf

						If This.ISOK
							*-- inserta una Recepcion
							this.i_insertar(lcXml,This.EsSMOrigen)
						Endif 

						If This.RecepcionAuto
							lcPrefijoTRF 	= Padl(Allt(Str(loRsRecepcion.Fields("Prefijo").Value)),5,"0")
							lnComienzo   	= At("-",loRsRecepcion.Fields("NroTransferencia").Value)
							lnLargo      	= Len(Alltrim(loRsRecepcion.Fields("NroTransferencia").Value))
							LcNroTrf     	= Substr(loRsRecepcion.Fields("NroTransferencia").Value,lnComienzo +1,lnLargo)
							LcTransferencia = lcPrefijoTRF+"-"+LcNroTrf 
						Else
							lcNroTRF =	Padl(Allt(Str(loRsRecepcion.Fields("Prefijo").Value)),5,"0")+"-"+Padl(Alltrim(Str(loRsRecepcion.Fields("NroTransferencia").Value,8)),8,"0")
						Endif 
						*-- Correcion FRZ Andrea O 15//08
						*-- se cambio la variable con la que obtenia el numero de parte de recepcion
						*--lcTRF	 = 	Str(lcIdbD,4) +"-"+Padl(Alltrim(This.IdInterno),8,"0")
						lcTRF	 = 	Str(lnCC,4) +"-"+Padl(Alltrim(This.IdInterno),8,"0")
						*-- Fin Correcion FRZ Andrea O 15/08
						Insert Into Recepcionados (NroTransferencia, Recepcion, IdMovTRF, IdMovTrfAV, IdbAV) Values(lcNroTRF, lcTRF,This.TrFxAJ, This.IdMovTRF, This.IdbTRF)
						lnNumero = lnNumero + 1 
						If This.IsOk 
							loRsRecepcion.MoveNext
						Else
							Exit 
						Endif 
					Enddo
				EndIf
				
			
				* Cierro Las Subentidades
				Store Null To loRecTransferenciaVal_Ent, loRecTransferenciaVal_Ent

				*--------------------------------------------------------------------------*
				*-- Verifico que tenga Registros el Rs de RecTransferenciaVal
				*-- Si tiene quiere decir que tiene articulos Recepcionados 
				*-- y puedo Finalizar los asientos, sino tiene registros 
				*-- La TRF Original tiene articulos Rechazados y no efectuo la valorizacion
				*-- Por lo siguiente no cierra los ascientos
				*--------------------------------------------------------------------------*
				*-- Ej TRF con un solo atyiculo y el articulo tiene el estado Rechazado 
				*--------------------------------------------------------------------------*
				If This.IsOk
					With This.CrearNuevaEnt('ValorizaRTR',This.Res )
						If This.UsarAsientosSAP('Fecha')
							.FinalizarAsientoSAP()
						Else 
							.FinalizarAsiento()
						EndIf 
						If not .IsOk
							This.Err.SetFrom(.Err)
						EndIf
					EndWith
	
					If This.IsOk And This.RecepcionAuto And This.Hayrechazados
						****************************************************
						*-- Inserto el Ajuste en Manliba Cabecera y Detalle
						****************************************************
						With This.CrearNuevaEnt('Ajuste')					
							.IdTemp = This.IdTempAux
							.PrepararAjusteTra( loResAjuste,This.Idpais)
							If Not .IsOk
								This.Err.Setfrom( .Err)
							EndIf				
						Endwith
					Endif
				Endif 
		
			EndIf 
		Endif  

		*-- Cuenta Corriente de artículos Comodato.
		If This.IsOk
			*-- Prepara para la Cuenta Corriente artículos Comodato
			This.PrepararCtaCteComodato(This.IdEmpresaRT, This.IdRegionRT)
		EndIf
				
		If This.IsOk
			If This.RecepcionAuto 
				loResEstados = This.Global.GetResource()
				loResEstados.ReqFormats = 'TS.ATT'
				loResEstados.DefaultTableType = 'C'  
				loResEstados.Addcursor('ArtiEstado')
				lcEstadosXML = loResEstados.Save()
				
				If This.HayRechazados			
					loResAjuste.ReqFormats = 'DS.ADO'
					loResAjuste.DefaultTableType = 'R'  
					lcXMLAjuste = loResAjuste.Save()
				Endif 
			Else
				lcEstadosXML= ''
				lcXMLAjuste = ''
			Endif

			loResEstadosInterco = This.Global.GetResource()
			loResEstadosInterco.ReqFormats = 'TS.ATT'
			loResEstadosInterco.DefaultTableType = 'C'  
			loResEstadosInterco.Addcursor('EstadosInterco')
			lcXmlEstadoInterco = loResEstadosInterco.Save()
			loResEstadosInterco = Null
		Endif 
			
		*-- invoca al componente transaccional y retorna
		If This.EsunAjuste
			This.Res.ReqFormats = 'TS.ATT'
			This.Res.DefaultTableType = 'C'  
			This.Res.Addcursor('EstadosInterco')
			This.Res.DefaultTableType = 'R'  
			This.Res.ReqFormats = 'DS.ADO'
			lcXml = This.Res.Save()
			If This.IsOk
				this.EnviarNotificacionArcus(This.IdbDestino,Val( This.IdInterno))
			Endif
			Return Iif(This.IsOk, lcXml, Null)
		Else
			If This.IsOk
				Local lcEsporHH
				If Not This.RecepcionMasiva
					lcXmlRecepciones = ''
					*-- Tengo que concatenar, porque no puedo pasar más de 16 params.
					lcEsporHH = Iif(llEsporHH,'S','N')
					lcEsPorHH = lcEsporHH + '*' +Alltrim(Transform(lnIdTransaccion))
				Else
					Local loResResult
					loResResult = This.Global.GetResource()
					loResResult.ReqFormats = 'TS.ATT'
					loResResult.DefaultTableType = 'C'  
					loResResult.AddCursor('Recepcionados')
					lcResultOld = loResResult.Save('Recepcionados')
					loResResult.Release
					*-- Tengo que concatenar, porque no puedo pasar más de 16 params.
					lcEsPorHH = 'N*'+lcResultOld
				EndIf

				If This.Estado # 'J'
					lcTRFXmlFinal = ''
				Endif 
				lcXml = This.Res.Save()
				lcResult = This.InvocarT('t_Insertar', This.RecepcionMasiva, lcXmlRecepciones, lcXml, This.Estado, This.CCDestino, lcTRFXmlFinal, This.IdInterno, This.DestinoEsPD, This.RecepcionAuto, This.HayRechazados, This.EsSMOrigen, lcXMLAjuste, lcEstadosXML, This.IdTempAux, lcXmlEstadoInterco,lcEsPorHH, This.FechaContable)
				Release lcEsPorHH
			EndIf

			*-- Elimina Detalles
			If This.UsaManliba
				This.EliminarTmp()
			Endif

			If This.RecepcionMasiva
						
				If This.IsOk
					select IdInternos
					Scan
						this.EnviarNotificacionArcus(IdInternos.Idb,IdInternos.Idmov)
					EndScan					
				Endif
				lcResult = lcResultOld
			Else
				Create Cursor Recepcionados (NroTransferencia C(20), Recepcion C(13), IdMovTRF I)
				If This.IsOK
					Insert Into Recepcionados (NroTransferencia ,Recepcion, IdMovTRF) ;
						Values (Iif(This.Estado = 'J', lcResult, ''), This.IdInterno, This.TrFxAJ)
				Endif 
				loResResult = This.Global.GetResource()
				loResResult.ReqFormats = 'TS.ATT'
				loResResult.DefaultTableType = 'C'  
				loResResult.Addcursor('Recepcionados')
				lcResult = loResResult.Save('Recepcionados')
				loResResult.Release				
				If This.IsOk
					this.EnviarNotificacionArcus(This.IdbDestino,Val( This.IdInterno))
				Endif
			Endif 
			Return Iif(This.IsOk, lcResult, Null)
		Endif 

	EndFunc
	
	*========================================================================================================================================
	Function EnviarNotificacionArcus(iIdbDestino,idInterno)
	*========================================================================================================================================	
		With This.CrearNuevaEnt('Recepcion')
			.CrearPublicacionRecArcus(iIdbDestino,idInterno,'T')
			If not .IsOk
				this.err.reset()
			EndIf
		EndWith
	EndFunc
	
	*=====================================================================================================================================================================================
	Function i_RecepcionarxPocket(lcXmlRecepciones, lnidCC, lcEsSMOrigen, lnEstado, lcEsSMDestino, lcEsPD, lnTrans, lnPrefijo, lcIdBD, lcAdmin, lcIdPais, lcAuto,llEsporHH,lnIdTransaccion, llVieneDeRecepTrans)
	*=====================================================================================================================================================================================

		Local lnIdCC, lcXmlRecepciones, lcXml, lcXMLAjuste, lcEstadosXML, LCRESULTOLD

		Local LORSVAL,LORSVALVAR,LNNROCOMP,LCTRFXML,LCTRFXMLFINAL,LORSAJUCAB,;
			  LORESCCAUXI,LNCC,LOAUXRESTMP,LOTRANSFER_ENT,LORESMOTIVO,LCIDTEMPORI,;
			  LLRECHAZADOS,LCINTERCO,LCFACTURADO,LNDESCEMPRESA,LCDESREG,LNEMPRESA,LNREGION,;
			  LORSMOTIVOCOMP,LCPREFIJOTRF,LNCOMIENZO,LNLARGO,LCNROTRF,LCTRANSFERENCIA,LCTRF,;
			  LORESESTADOS,LORESESTADOSINTERCO,LCXMLESTADOINTERCO,LCRESULTOLD
		
		Set Step On	  
		lcXMLAjuste = ''
		lcEstadosXML = ''
		Create Cursor EstadosInterco (IdBAsoc I, IdMovAsoc I, TS C(24))
		This.IdPais = lcIdPais
		This.EsSMDestino = lcEsSMDestino
		This.EsAdministracion = lcAdmin
		This.EsPD = lcEsPD
		This.RecepcionAuto = lcAuto

		If (Vartype(lnIdCC) == 'L')
			This.Estado 	 = lnEstado
			This.NroComp	 = lnTrans
			This.Prefi		 = lnPrefijo

			This.i_Insertar(lcXmlRecepciones, lcEsSMOrigen,llEsPorHH,lnIdTransaccion, llVieneDeRecepTrans)
			
			If This.IsOk
				If This.Estado = 'J'
					Local loRsDatos, loRsMov ,loRsTRF , loRsArtic, loRsRecepcion, loTRFRes
					Local lnIdbTRFOri, lnIdMovTRFOri, loRsTrfProv
					
					loRsDatos		= This.Res.GetRs('Datos')
					loRsMov  		= This.Res.GetRs('MovimientosDet')
					loRsTRF  		= This.Res.GetRs('TransferAjuste')
					loRsArtic 		= This.Res.GetRs('TransferArti')
					loRSVal 		= This.Res.GetRs('TransferVal')
					loRSVALVAR		= This.Res.GetRs('TransferValVar')
					loRsTrfProv		= This.Res.GetRs('TransferDetProv')
	
					Select MoviStock
					Index On Id Tag Id
					*-- Replazo el IdMov Asociado al Ajuste
					loRsTRF.Fields('IdMovAsoc').Value = This.IdInterno
					
					*-- Remplazo el Stock Hasta del Ajuste
					loRsMov.MoveFirst()
					DO While Not loRsMov.Eof()
						loRsMov.Fields('IdStockH').Value = 7
						loRsMov.Fields('IdBAsoc').Value = loRsTRF.Fields('IdBH').Value 
						Select MoviStock
						If Seek(loRsMov.Fields('Id').Value, 'MoviStock')
							loRsMov.Fields('IdStockD').Value = MoviStock.IdStockH
						Endif
						loRsMov.MoveNext()
					EndDo
					
					loRsRecepcion = This.Res.GetRs(This.NomTabla)
					loRsTRF.Fields('IdBAsoc').Value = loRsRecepcion.Fields('IdB').Value
					loRsTRF.Fields('IdTipoCompDetAsoc').Value = loRsRecepcion.Fields('IdTipoCompDet').Value

					*--Nro de Transferencia Original
					lnIdbTRFOri   = loRsRecepcion.Fields('IdbAsoc').Value
					lnIdMovTRFOri = loRsRecepcion.Fields('IdMovAsoc').Value
								
					lnPrefijo = loRsRecepcion.Fields('IdB').Value
					lnNroComp = loRsRecepcion.Fields('IdMov').Value
					loTRFRes = This.Global.GetResource()
					loTRFRes.ReqFormats = 'DS.ADO'
					loTRFRes.DefaultTableType = 'R'  
					loTRFRes.AddRs(loRsTRF, 'TransferAjuste')
					If This.EsInterface = .F.
						loTRFRes.AddRs(loRsArtic, 'TransferArti')
					Endif
					loTRFRes.AddRs(loRsDatos, 'Datos')
					loTRFRes.AddRs(loRsMov, 'MovimientosDet')
					loTRFRes.AddRs(loRSVal, 'TransferVal')
					loTRFRes.AddRs(loRSValVar, 'TransferValVar')
					loTRFRes.AddRs(loRsTrfProv, 'TransferDetProv')					
					lcTRFXml = loTRFRes.Save()

					* -- Invoca a TransferAjuste para crear una Transferencia por Ajuste
					If This.IsOk
						With This.CrearNuevaEnt('TransferAjustePocket')
							.IdTemp = This.IdTemp
			
							lcTRFXmlFinal= .InsertarAjuste(lcTRFXml, lnPrefijo, lnNroComp, This.ResMNA, This.IdEmpresaRt, This.IdRegionRt, lnIdbTRFOri, lnIdMovTRFOri)
							If Not .IsOk
								This.Err.SetFrom(.Err)
							Else
								Local loResTRF, loRsAjuCabTmp
								loResTRF = This.Global.GetResource()
								loResTRF.Load(lcTRFXmlFinal)
								loRsAjuCabTmp = loResTRF.GetRs('TransferAjuste')
								This.TrFxAJ = loRsAjuCabTmp.Fields('IdMov').Value
								loRsAjuCabTmp = Null
								loRsAjuCab = Null
							EndIf

						Endwith
					EndIf
				Endif 
			Endif
		Else
			*==================================================================================================================
			* 					R E C E P C I O N       M A S I V A 
			*==================================================================================================================
			*-- Correcion FRZ Andrea O 15/08 		loResAuxi.DefaultTableType = 'R'  
			*--Obtengo el CC para el parte de recepcion
			Local loRsCCAuxi
			loResCCAuxi = This.Global.GetResource()
			loResCCAuxi.SetReqFormats('TS.ATT')
			This.InvocarOtraApp(loResCCAuxi, 'MNL', 'CC', 'LeerxIdB', lcIdbD)
			If This.IsOk
				loRsCCAuxi = loResCCAuxi.GetRs(0)
				If loRsCCAuxi.RecordCount() > 0
					loRsCCAuxi.MoveFirst()
					lnCC = loRsCCAuxi.Fields('CC').Value
				Else
					This.Err.SetNew(2, 'CC inexistente.')
				EndIf
			EndIf 
			loRsCCAuxi = Null
			loResCCAuxi.Release()
			*-- Fin Correcion FRZ Andrea O 15/08
			*--------------
			This.estado = "C"
			This.RecepcionMasiva = .T.
			This.CCDestino 		 = LnidCC
			Create Cursor Recepcionados (NroTransferencia c(20),Recepcion c(13), IdMovTRF I,IdbAsoc I,idMovAsoc I, IdMovTrfAV I, IdbAV I)
			
			* Obtiene Nro IDTEMP
			With This.Global.GetCmd( "MAN", "MANBizEnt_")
				If Not .Execute( "ObtenerIdTemp")
					This.Err.SetFrom( .Err, .Err.Value)
				Else
					This.IdTemp = .AdoCmd.Parameters.Item( beCantParSpUniv+1).Value
				Endif
			Endwith

			If This.IsOk	
				Local loAuxRes, loResAjuste
				loAuxRes = This.Global.GetResource()
				loAuxRes.ReqFormats 	  = "DS.ADO"
				loAuxRes.DefaultTableType = 'R'  
				loAuxResTmp = This.Global.GetResource()
				loResAjuste = This.Global.GetResource()

				If not loAuxRes.Load( lcXmlRecepciones)
					This.Err.SetFrom( This.loAuxRes.Err)
					Return .F.
				EndIf 
				Local loRsRecepcion
				loRsRecepcion = loAuxRes.GetRs("Recepcionar")&& Campos Clave de las Transferencia a Recepcionar

				Local loRecTransferenciaVal_Ent, loRecTransferenciaVal_Ent
				loRecTransferenciaVal_Ent = This.CrearNuevaEnt('RecTransferenciaVal',This.Res )
				loTransfer_Ent 		  	  = This.CrearNuevaEnt('TRansfer',loAuxResTmp )

				*-------------------------------------------------------
				loResMotivo = This.Global.GetResource()
				lcIdtempOri = This.IdTemp
				This.IdTemp = Null
				This.ObtenerIdTemp()
				This.IdTempAux = This.IdTemp 
				This.IdTemp = lcIdtempOri

				llRechazados = .f.
				*--Realisa el Ajuste 
				With This.CrearNuevaEnt('Ajuste',loResAjuste)
					.IdTemp = This.IdTempAux
					.I_NuevoCompleto()
					If Not .IsOk
						This.Err.Setfrom( .Err)
					EndIf				
				Endwith

				*-- Agregado x MOM.
				If This.IsOk
					Local loRsAjusteCab, loRsAjusteDet, lnNumero
					loRsAjusteCab = loResAjuste.GetRs('Ajuste')		&& Cabecera del Ajuste
					loRsAjusteCab.Delete 
					loRsAjusteCab.UpdateBatch()
					loRsAjusteDet = loResAjuste.GetRs('AjusteArti')	&& Detalle  del Ajuste
					
					lnNumero = 1
					*-------------------------------------------------------
					*-- ciclo de Insertado
					loRsRecepcion.MoveFirst
					DO while Not loRsRecepcion.Eof() 
						* Obtiene Nro Interno
						This.IdInterno  = This.ObtenerNro(lcIdbD)
						This.IdbDestino = 	lcIdbD
		
						If loRsRecepcion.Fields("IdEmpresa").Value <> loRsRecepcion.Fields("EmpDestino").Value
							lcInterco = "S"
							lcFacturado = "N"
							
							If This.RecepcionAuto
								lcFacturado = NUll
								Select EstadosInterco
								Append Blank
								Replace IdbAsoc 	With loRsRecepcion.Fields("IdbAsoc").Value 	 ,;
										idMovAsoc	With loRsRecepcion.Fields("IdMovAsoc").Value ,;
										TS			With loRsRecepcion.Fields("RCTS").Value
							Endif 
						Else
							lcFacturado = Null					
							lcInterco = "N"
						Endif 

						This.IdbTRF   = loRsRecepcion.Fields("Idb").Value
						This.IdMovTRF = loRsRecepcion.Fields("IdMov").Value

						*-- FRZ - Luk - 16-09-2002
						*-- Para que grabe la fecha de imputación ingresada en pantalla
						This.EsSMOrigen   	= loRsRecepcion.Fields("IdTipoO").Value
						This.EsSMDestino  	= loRsRecepcion.Fields("IdTipoD").Value
						This.EsPD		  	= loRsRecepcion.Fields("EsPDDest").Value 
						This.NroComp	  	= loRsRecepcion.Fields("NroTransferencia").Value 
						This.PreFi		  	= loRsRecepcion.Fields("Prefijo").Value 					
						This.MotivoComp	  	= loRsRecepcion.Fields("IdMotivoComp").Value
						This.idbOrigen	  	= loRsRecepcion.Fields("Idb").Value
						This.tipocompdet  	= loRsRecepcion.Fields("Idtipocompdet").Value
						This.IdEmpresaOrigen= loRsRecepcion.Fields("IdEmpresa").Value
						This.IdRegionOrigen	= loRsRecepcion.Fields("IdRegion").Value
						This.FechaContable 	= loRsRecepcion.Fields("Fecha").Value
						*This.FechaContable 	= Date()
						
						*-- Insertar Temporal
						With This.Global.GetCmd( This.DataServerMAN, This.PrefijoSpMAN)
							If Not .Execute("InsertarTemp", this.IdTemp, loRsRecepcion.Fields("Idb").Value, loRsRecepcion.Fields("IdMov").Value, LnidCC, This.IdInterno, lcInterco, lcFacturado, This.FechaContable)
								If Empty(This.err.Value)
									This.Err.SetFrom( .Err, .Err.Value)
								EndIf
							EndIf
						Endwith
						*-- FIN FRZ - Luk - 16-09-2002				


						*----------------------------------------*
						*									     *
						* - Solo si ee una Recpcion Automatica - *
						*									     *
						*----------------------------------------*
						*-- Limpio el Res para no consumir memoria y no tenmer basura en el Res
						loAuxResTmp.Reset

						If This.RecepcionAuto And This.IsOk 
							
							lnDescempresa  	= loRsRecepcion.Fields("DescripEmpresa").Value
							lcDesReg = loRsRecepcion.Fields("DescripRegion").Value
							*-- Lee los Articulos Rechazados
							loRsRechazados = Null
							* Antiguo LLamado 
							loTransfer_Ent.LeerNDet(loRsRecepcion.Fields("Idb").Value, loRsRecepcion.Fields("IdMov").Value)
							If not loTransfer_Ent.IsOk
								This.Err.SetFrom(loTransfer_Ent.Err)
							EndIf						
							
							If This.IsOk
								Create Curso ArtiEstado (Idb I, Idmov I,ID I, IdInt I, Estado c(1), TS c(24))
								loRsRechazados = loAuxResTmp.GetRs("Rechazados")
								loRsRechazados.Filter = "estado = 'P'" 
								DO while Not loRsRechazados.Eof() 
									Insert Into ArtiEstado ;
										   (Idb, Idmov, ID, IdInt, TS, Estado ) ;
									Values (loRsRechazados.Fields("Idb").Value 	,;
											loRsRechazados.Fields("IdMov").Value,;
											loRsRechazados.Fields("Id").Value	,;
											loRsRechazados.Fields("IdInt").Value,;
											loRsRechazados.Fields("Ts").Value,'U' )
									loRsRechazados.MoveNext 
								Enddo 
								loRsRechazados.Filter = "estado='R'" 
	*							loRsRechazados.MoveFirst							
								
								If loRsRechazados.Recordcount() > 0
									This.Hayrechazados	= .T.

									*-- limpio el Res de Motivos
									loResMotivo.Reset
									*-- Invoco el a MNL para traer el motivo del decomiso
									If This.IsOk
										lnEmpresa = This.IdEmpresaOrigen 
										lnRegion  = This.IdRegionOrigen
										This.InvocarOtraApp( loResMotivo, "MNL", "MotivosComp", "LeerxTipoAsNeg", lnEmpresa,lnRegion,83)
									Endif 
							
									If This.IsOk
										*-- Obtengo el Rs del Motivo del Decomiso
										loRsMotivoComp = loResMotivo.GetRs('MotivosComp')
	*!*										
										If loRsMotivoComp.recordCount > 1
											This.Err.SetNew(222 , "La siguiente información se encuentra duplicada en el MNO:"+Chr(13)+;
											"Empresa: "+ Alltrim(lnDescempresa) + Chr(13)+;
											"Motivo: Error en Recepción de Transferencia"+ Chr(13)+;
											"Signo del Motivo: Negativo"+ Chr(13)+;
											"Comprobante: Ajuste"+ Chr(13)+;
											"Documento Asociado: Transferencia por Ajuste"+ Chr(13)+;
											"No se puede rechazar la mercadería transferida por ajuste"+ Chr(13)+;
											"hasta que no se corrija este error.", '')
										Endif 


										If loRsMotivoComp.recordCount = 0
											This.Err.SetNew(222 , "Falta la siguiente información en el MNO"+Chr(13)+;
											"o ha sido inactivada para la región " +Alltrim(lcDesReg) + Chr(13)+;
											"Empresa: " + Alltrim(lnDescempresa) + " Motivo: Error en Recepción de Transferencia" + Chr(13)+;
											"Signo del Motivo: Negativo " + Chr(13)+;
											"Comprobante: Ajuste"+ Chr(13)+;
											"Documento Asociado: Transferencia por Ajuste"+ Chr(13)+;
											"No se puede rechazar la mercadería transferida por ajuste"+ Chr(13)+;
											"hasta que no se cargue o active esta información.", '')
										Endif 
									Endif 

									If This.IsOk
	*									If loRsAjusteCab.RecordCount() > 0
											loRsAjusteCab.AddNew
	*									Else
	*										loRsAjusteCab.MoveFirst									
	*									Endif 

										loRsAjusteCab.Fields("Idb").Value 				= This.IdbOrigen
										loRsAjusteCab.Fields("IdMov").Value 			= lnNumero
										loRsAjusteCab.Fields("IdTipoCompDet").Value		= 24
										loRsAjusteCab.Fields("Fecha").Value				= Date()
										loRsAjusteCab.Fields("FhImputacion").Value 		= Date()
										loRsAjusteCab.Fields("IdbAsoc").Value			= loRsRechazados.Fields("Idb").Value
										loRsAjusteCab.Fields("IdTipoCompDetAsoc").Value	= 83
										loRsAjusteCab.Fields("IdMovAsoc").Value			= loRsRechazados.Fields("IdMov").Value
										loRsAjusteCab.Fields("Obs").Value				= ' '

										
										loRsRechazados.MoveFirst
										DO while Not loRsRechazados.Eof() 
											loRsAjusteDet.AddNew
											loRsAjusteDet.Fields("idb").Value			= This.IdbOrigen
											loRsAjusteDet.Fields("idMov").Value			= lnNumero
											loRsAjusteDet.Fields("id").Value			= loRsRechazados.Fields("Id").Value
											loRsAjusteDet.Fields("Scanning").Value	    = Alltrim(loRsRechazados.Fields("Scanning").Value)
											loRsAjusteDet.Fields("UxB").Value		    = loRsRechazados.Fields("UxB").Value
											loRsAjusteDet.Fields("IdStock").Value		= 7
											loRsAjusteDet.Fields("SS").Value			= loRsRechazados.Fields("SS").Value
											loRsAjusteDet.Fields("Cantidad").Value		= loRsRechazados.Fields("Cantidad").Value * -1
											loRsAjusteDet.Fields("Unidades").Value		= loRsRechazados.Fields("Unidades").Value * -1
											loRsAjusteDet.Fields("Signo").Value		= -1
											If loRsMotivoComp.recordCount = 1 
												loRsAjusteDet.Fields("IdMotivoComp").Value	= loRsMotivoComp.Fields("IdMotivo").Value
												loRsAjusteDet.Fields("IdCuenta").Value		= loRsMotivoComp.Fields("IdCuenta").Value
											Endif 
	*!*											loRsAjusteDet.Fields("IdMotivoComp").Value	= 1
	*!*											loRsAjusteDet.Fields("IdCuenta").Value		= 1

											loRsRechazados.MoveNext
										Enddo
										loRsMotivoComp = NUll							
										loRsRechazados = NUll
									Endif 
								Endif 
								loRsRechazados = NUll
							Endif 
						Endif 
												
						*-- Valorizacion 
						If This.IsOk			
							loRecTransferenciaVal_Ent.NuevoCompletoRTM()
							If not loRecTransferenciaVal_Ent.IsOk
								This.Err.SetFrom(loRecTransferenciaVal_Ent.Err)
							EndIf
						EndIf

						If This.ISOK
							*-- inserta una Recepcion
							this.i_insertar(lcXml,This.EsSMOrigen)
						Endif 

						If This.RecepcionAuto
							lcPrefijoTRF 	= Padl(Allt(Str(loRsRecepcion.Fields("Prefijo").Value)),5,"0")
							lnComienzo   	= At("-",loRsRecepcion.Fields("NroTransferencia").Value)
							lnLargo      	= Len(Alltrim(loRsRecepcion.Fields("NroTransferencia").Value))
							LcNroTrf     	= Substr(loRsRecepcion.Fields("NroTransferencia").Value,lnComienzo +1,lnLargo)
							LcTransferencia = lcPrefijoTRF+"-"+LcNroTrf 
						Else
							lcNroTRF =	Padl(Allt(Str(loRsRecepcion.Fields("Prefijo").Value)),5,"0")+"-"+Padl(Alltrim(Str(loRsRecepcion.Fields("NroTransferencia").Value,8)),8,"0")
						Endif 
						*-- Correcion FRZ Andrea O 15//08
						*-- se cambio la variable con la que obtenia el numero de parte de recepcion
						*--lcTRF	 = 	Str(lcIdbD,4) +"-"+Padl(Alltrim(This.IdInterno),8,"0")
						lcTRF	 = 	Str(lnCC,4) +"-"+Padl(Alltrim(This.IdInterno),8,"0")
						*-- Fin Correcion FRZ Andrea O 15/08
						Insert Into Recepcionados (NroTransferencia, Recepcion, IdMovTRF, IdMovTrfAV, IdbAV) Values(lcNroTRF, lcTRF,This.TrFxAJ, This.IdMovTRF, This.IdbTRF)
						lnNumero = lnNumero + 1 
						If This.IsOk 
							loRsRecepcion.MoveNext
						Else
							Exit 
						Endif 
					Enddo
				EndIf
				
			
				* Cierro Las Subentidades
				Store Null To loRecTransferenciaVal_Ent, loRecTransferenciaVal_Ent

				*--------------------------------------------------------------------------*
				*-- Verifico que tenga Registros el Rs de RecTransferenciaVal
				*-- Si tiene quiere decir que tiene articulos Recepcionados 
				*-- y puedo Finalizar los asientos, sino tiene registros 
				*-- La TRF Original tiene articulos Rechazados y no efectuo la valorizacion
				*-- Por lo siguiente no cierra los ascientos
				*--------------------------------------------------------------------------*
				*-- Ej TRF con un solo atyiculo y el articulo tiene el estado Rechazado 
				*--------------------------------------------------------------------------*
				If This.IsOk
					With This.CrearNuevaEnt('ValorizaRTR',This.Res )
						If This.UsarAsientosSAP('Fecha')
							.FinalizarAsientoSAP()
						Else 
							.FinalizarAsiento()
						EndIf 
						If not .IsOk
							This.Err.SetFrom(.Err)
						EndIf
					EndWith
	
					If This.IsOk And This.RecepcionAuto And This.Hayrechazados
						****************************************************
						*-- Inserto el Ajuste en Manliba Cabecera y Detalle
						****************************************************
						With This.CrearNuevaEnt('Ajuste')					
							.IdTemp = This.IdTempAux
							.PrepararAjusteTra( loResAjuste,This.Idpais)
							If Not .IsOk
								This.Err.Setfrom( .Err)
							EndIf				
						Endwith
					Endif
				Endif 
		
			EndIf 
		Endif  

		*-- Cuenta Corriente de artículos Comodato.
		If This.IsOk
			*-- Prepara para la Cuenta Corriente artículos Comodato
			This.PrepararCtaCteComodato(This.IdEmpresaRT, This.IdRegionRT)
		EndIf
				
		If This.IsOk
			If This.RecepcionAuto 
				loResEstados = This.Global.GetResource()
				loResEstados.ReqFormats = 'TS.ATT'
				loResEstados.DefaultTableType = 'C'  
				loResEstados.Addcursor('ArtiEstado')
				lcEstadosXML = loResEstados.Save()
				
				If This.HayRechazados			
					loResAjuste.ReqFormats = 'DS.ADO'
					loResAjuste.DefaultTableType = 'R'  
					lcXMLAjuste = loResAjuste.Save()
				Endif 
			Else
				lcEstadosXML= ''
				lcXMLAjuste = ''
			Endif

			loResEstadosInterco = This.Global.GetResource()
			loResEstadosInterco.ReqFormats = 'TS.ATT'
			loResEstadosInterco.DefaultTableType = 'C'  
			loResEstadosInterco.Addcursor('EstadosInterco')
			lcXmlEstadoInterco = loResEstadosInterco.Save()
			loResEstadosInterco = Null
		Endif 
			
		*-- invoca al componente transaccional y retorna
		If This.EsunAjuste
			This.Res.ReqFormats = 'TS.ATT'
			This.Res.DefaultTableType = 'C'  
			This.Res.Addcursor('EstadosInterco')
			This.Res.DefaultTableType = 'R'  
			This.Res.ReqFormats = 'DS.ADO'
			lcXml = This.Res.Save()
			Return Iif(This.IsOk, lcXml, Null)
		Else
			If This.IsOk
				Local lcEsporHH
				If Not This.RecepcionMasiva
					lcXmlRecepciones = ''
					*-- Tengo que concatenar, porque no puedo pasar más de 16 params.
					lcEsporHH = Iif(llEsporHH,'S','N')
					lcEsPorHH = lcEsporHH + '*' +Alltrim(Transform(lnIdTransaccion))
				Else
					Local loResResult
					loResResult = This.Global.GetResource()
					loResResult.ReqFormats = 'TS.ATT'
					loResResult.DefaultTableType = 'C'  
					loResResult.AddCursor('Recepcionados')
					lcResultOld = loResResult.Save('Recepcionados')
					loResResult.Release
					*-- Tengo que concatenar, porque no puedo pasar más de 16 params.
					lcEsPorHH = 'N*'+lcResultOld
				EndIf

				If This.Estado # 'J'
					lcTRFXmlFinal = ''
				Endif 
				lcXml = This.Res.Save()
				lcResult = This.InvocarT('t_Insertar', This.RecepcionMasiva, lcXmlRecepciones, lcXml, This.Estado, This.CCDestino, lcTRFXmlFinal, This.IdInterno, This.DestinoEsPD, This.RecepcionAuto, This.HayRechazados, This.EsSMOrigen, lcXMLAjuste, lcEstadosXML, This.IdTempAux, lcXmlEstadoInterco,lcEsPorHH, This.FechaContable)
				Release lcEsPorHH
			EndIf

			*-- Elimina Detalles
			If This.UsaManliba
				This.EliminarTmp()
			Endif

			If This.RecepcionMasiva
				lcResult = lcResultOld
			Else
				Create Cursor Recepcionados (NroTransferencia C(20), Recepcion C(13), IdMovTRF I)
				If This.IsOK
					Insert Into Recepcionados (NroTransferencia ,Recepcion, IdMovTRF) ;
						Values (Iif(This.Estado = 'J', lcResult, ''), This.IdInterno, This.TrFxAJ)
				Endif 
				loResResult = This.Global.GetResource()
				loResResult.ReqFormats = 'TS.ATT'
				loResResult.DefaultTableType = 'C'  
				loResResult.Addcursor('Recepcionados')
				lcResult = loResResult.Save('Recepcionados')
				loResResult.Release
			Endif 
			Return Iif(This.IsOk, lcResult, Null)
		Endif 

	EndFunc

	*=====================================================================================================================================================================================
	Function InsertarTmp()
	*=====================================================================================================================================================================================
		Local loSubEnt, LCRET

		With This.Global.GetDsc( This.ClaseDsc, This.DataServerMan, This.PrefijoSpMan, This.idTemp)
			lcRet = .Insertar(This.Res, This.NomTabla, "Insertar")
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			EndIf
		EndWith

		If This.IsOk
			If This.SubEntCount > 0
				For Each loSubEnt In This.SubEnt
					loSubEnt.InsertarTmpSubEnt()
					If Not loSubEnt.IsOk
						This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
						Exit
					EndIf
				Next
			EndIf
		EndIf
		Return This.IsOk
	EndFunc

	*================================================================================================================================================================================================================================================
	Function t_Insertar(llRecepcionMasiva,lcXmlRecepciones,lcXml,lcEstado,lnIdbDestino,lcTRFXmlFinal,LnidInterno,lcEsPD,llRecepcionAuto,llhayrechazados,lcEsLocal,lcXMLAjuste,lcEstadosXML,lcIdtempAux,lcXmlEstadoInterco,tcEsPorHH, ldFechaContable)
	*================================================================================================================================================================================================================================================
		* Inserta la entidad cuyos datos (no updategram) se especifican
		* (uno o más registros)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcRet,loResEstadosInterco
		Local LCESTADO2,LNIDB,LNIDMOV,LCTS,LNIDMOVASOC

		*-- Asigno el valor de recepciones masivas en la propiedad del objeto transaccional.
		this.RecepcionMasiva = llRecepcionMasiva
		This.FechaContable   = ldFechaContable
		
		Create Cursor EstadosInterco (IdbAsoc I,idMovAsoc I, TS C(24) )
		loResEstadosInterco = This.Global.GetResource()
		loResEstadosInterco.ReqFormats 	  = "TS.ATT"
		loResEstadosInterco.DefaultTableType = 'C'  
		loResEstadosInterco.load(lcXmlEstadoInterco)

		lcRet = Null
		This.IdtempAux = lcIdtempAux
		This.Idinterno = LnidInterno
		This.DestinoEsPD = lcEsPD
		This.RecepcionAuto = llRecepcionAuto
		This.hayrechazados = llhayrechazados

		Select EstadosInterco
		*-- Cambia el Facturado de Las Recepciones
		If Reccount() > 0
			Scan 
				If This.IsOk
					tnIdB   = EstadosInterco.idbAsoc 
					tnIdMov = EstadosInterco.IdMovAsoc
					tcTS    = EstadosInterco.TS
					This.Actualizar(tnIdB, tnIdMov, "N", tcTS)
				Endif 							
			EndScan
		Endif 

		If This.IsOk			
			*-- Valida que el local este activo o inactivo para SGL 
			lcEstado2 = This.InvocarOtraApp( , "MNL", "CC", "ValidarEstadoSGL", lnIdbDestino)
			If This.IsOk			
				If (lcEstado2 == 'N')
					This.Err.SetNew(15,'El Centro de Costo Destino se encuentra Inactivo para SGL')
				EndIf	
			EndIf
		EndIf

		*-- Si es Un Ajuste Insertar la Transferencia
		If This.IsOk			
			If lcEstado = "J"
				With This.CrearNuevaEnt('TransferAjuste')
					.IdTemp = This.IdTemp
					lcRet = .InsertarFinal(lcTRFXmlFinal,lcESPD)
					If not .IsOk
						This.Err.SetFrom(.Err)
					EndIf
				EndWith
			Endif 
		Endif 

		If This.RecepcionAuto 
			*-- Cambio de Estado de los artocilos de la Transferencia
			If This.IsOk			
				If This.IsOk
					With This.CrearNuevaEnt('Transfer' )
						*--- Cambi el Estado de Los Articulos
						.CambiarEstadoArt(lcEstadosXML,"ArtiEstado")
						If not .IsOk
							This.Err.SetFrom(.Err)
						EndIf
					Endwith
				Endif 
			Endif 

			If This.IsOk
				If This.Hayrechazados
					*-- prepara datos y subentidades
					If This.XmlToRes( lcXMLAjuste)
						This.PrepararSubEnt()
					EndIf 
				
					With This.CrearNuevaEnt('Ajuste')
						.IdTemp = This.IdTempAux
						.InsertarAjusteTra( This.Res,lcEsLocal)
						If Not .IsOk
							This.Err.Setfrom( .Err)
						EndIf				
					Endwith
					This.Res.Reset
					This.Res.ReqFormats 	  = "DS.ADO"
					This.Res.DefaultTableType = 'R'  
				Endif 
			Endif 
		Endif 

			
		This.Res.ReqFormats 	  = "DS.ADO"
		This.Res.DefaultTableType = 'R'  
		If not This.Res.Load( lcXml)
			This.Err.SetFrom( This.Res.Err)
			Return .F.
		EndIf 

		*-- Cambio de Estado de la Transferencia
		If This.IsOk
			If Not llRecepcionMasiva
				*-- Recupero la Fecha de Imputación de la Recepción para actualizar en la Transf.
				Local loRsRecepcion, ldFhRecep
				loRsRecepcion = This.Res.GetRs("Rectransferencia")
				ldFhRecep = loRsRecepcion.Fields('Fecha').Value
				loRsRecepcion = Null
				Local loRsTS
				loRsTS  = This.Res.GetRs("Transfer")		&& TS de la Transferencia
				lnIdb 	= loRsTS.Fields("idb").Value 
				lnIdMov = loRsTS.Fields("idmov").Value 
				lcTS	= loRsTS.Fields("TS").Value			

*-- Fer 30/01/2003 - Se saca la validación porque no corresponde
*!*					If This.IsOk			
*!*						*-- Valida que el local este activo o inactivo para SGL 
*!*						lcEstado2 = This.InvocarOtraApp( , "MNL", "CC", "ValidarEstadoSGL", lnIdb)
*!*						If This.isOK
*!*							If (lcEstado2 == 'N')
*!*								This.Err.SetNew(15,'El Centro de Costo Origen se encuentra Inactivo para SGL')
*!*							EndIf	
*!*						Endif 
*!*					Endif
				
				If This.IsOk			
					With This.CrearNuevaEnt('Transfer', )
						.CambiarEstadoRecep(lnIdb , lnIdMov, lcEstado, ldFhRecep, lcTs)
						If not .IsOk
							This.Err.SetFrom(.Err)
						EndIf
					Endwith
				Endif 
			Else		
				Local loAuxRes, lcXmlRecep, loResAV
				lcXmlRecep = Substr(tcEsPorHH,3)
				loResAv = This.Global.GetResource()
				loResAv.ReqFormats 	  = "TS.ATT"
				loResAv.DefaultTableType = 'C'
				loResAv.SetTableDef(0,,,'Recepcionados','Recepcion c(13), IdMovTrfAV I, IdbAV I')
				loResAV.Load(lcXmlRecep)
				Select Recepcionados
				Index On Str(IdbAV,5)+Str(IdMovTrfAV,10) Tag a
				loResAv.Release
				loAuxRes = This.Global.GetResource()
				loAuxRes.ReqFormats 	  = "DS.ADO"
				loAuxRes.DefaultTableType = 'R'  
				If not loAuxRes.Load( lcXmlRecepciones)
					This.Err.SetFrom( This.loAuxRes.Err)
					Return .F.
				EndIf 
				Local loRsRecepcion
				loRsRecepcion = loAuxRes.GetRs("Recepcionar")&& Campos Clave de las Transferencia a Recepcionar	
				Local loTRansfer_Ent
				loTRansfer_Ent = This.CrearNuevaEnt('Transfer', )
				loRsRecepcion.MoveFirst
				Local lnIdTransaccion, lnIdMovRecep, ldFhRecep
				ldFhRecep = loRsRecepcion.Fields('Fecha').Value				
				DO while Not loRsRecepcion.Eof() 
					lnIdb 	= loRsRecepcion.Fields("Idb").Value
					lnIdMov = loRsRecepcion.Fields("IdMov").Value
					lcTS	= loRsRecepcion.Fields("TS").Value
					lnIdTransaccion = loRsRecepcion.Fields("IdTransaccion").Value
					If Seek(Str(lnIdb,5)+Str(lnIdMov,10), 'Recepcionados','a')
						lnIdMovRecep = Val(Right(Recepcionados.Recepcion,8))
						This.CambiarEstadoTransacHH(lnIdTransaccion,'R',lnIdMov,lnIdMovRecep)
					EndIf
*!*	*-----------------------------------------------------------------------------------------
*!*					*-- Quitado por ahora
*!*						If This.IsOk			
*!*							*-- Valida que el local este activo o inactivo para SGL 
*!*							lcEstado2 = This.InvocarOtraApp( , "MNL", "CC", "ValidarEstadoSGL", lnIdb)
*!*							If not This.IsOk			
*!*								This.Err.SetFrom(.Err)
*!*							Else
*!*								If (lcEstado2 == 'N')
*!*									This.Err.SetNew(15,'El Centro de Costo Origen se encuentra Inactivo para SGL')
*!*								EndIf	
*!*							EndIf
*!*						EndIf
*!*	*-----------------------------------------------------------------------------------------
					If This.IsOk			
						If This.RecepcionAuto
							loTRansfer_Ent.CambiarEstadoRecep(lnIdb , lnIdMov, "U", ldFhRecep, lcTs) && Aceptada Automaticamente
						Else
							loTRansfer_Ent.CambiarEstadoRecep(lnIdb , lnIdMov, "C", ldFhRecep, lcTs) && Aceptada Cerrada
						Endif 
						If not loTRansfer_Ent.IsOk
							This.Err.SetFrom(loTRansfer_Ent.Err)
						EndIf
					Endif 
					loRsRecepcion.MoveNext
				Enddo
				loTRansfer_Ent = NUll
			Endif 
		Endif 		

		If This.IsOk
			*-- Insercion Cabecera y Detalle
			If 	lcEstado = "J"
				This.InsertarReal("InsertarReal")				&& Detalle
			Else
				lcRet = This.InsertarReal("InsertarReal")		&& Detalle
			Endif 
					
			If This.IsOk And lcEstado <> "J"
				*--- Insercion de Stock
				With This.CrearNuevaEnt('MovimientosDet',This.Res)
					.IdInterno = This.IDINTERNO
					.IdTemp = This.IdTemp
					.InsertarReal("InsertarReal",.F.,.T.)
					If Not .IsOk
						This.Err.Setfrom( .Err)
					EndIf				
				EndWith
			Endif 
		Endif 

		*-- Insercion de Transferencia
		If This.IsOk
			This.PostInsertarReal()
		EndIf
		
		*===================================================================================================
		*-- Agregado para actualizar campos sólo si se está haciendo utilizando 
		*-- la pantalla transfdevpdHHfilt.scx
		Local lnIdTransaccion,lcEsPorHH 
		lcEsPorHH = Substr(tcEsPorHH,1,At('*',tcEsPorHH)-1)
		lnIdTransaccion = Val(Substr(tcEsPorHH,At('*',tcEsPorHH)+1))

		If This.IsOk and lcEsPorHH = 'S'
			With This.Res.GetRs("Transfer")
				lnIdMovasoc = loRsTS.Fields("idmov").Value 
			EndWith
			This.CambiarEstadoTransacHH(lnIdTransaccion,'R',lnIdMovasoc,Val(lnidInterno))
		EndIf
		*===================================================================================================
	
		Return lcRet
	EndFunc
	*=====================================================================================================================================================================================
	Function CambiarEstadoTransacHH(tnIdTransaccion,tcEstado,tnIdMovDev,tnIdRec)
		With This.CrearNuevaEnt('TransacHH')
			*-- Le mando NULL, para que no actualice Prefijo, FhComprob ni FhRecep..
			.CambiarEstado(tnIdTransaccion,tcEstado,null, null, null)
			If not .IsOk
				This.Err.SetFrom(.Err, .Err.Value)
			EndIf

			If .IsOk
				.ActualizarMov(tnIdTransaccion,tnIdMovDev,tnIdRec)
				If not .IsOk
					This.Err.SetFrom(.Err, .Err.Value)
				EndIf
			EndIf		
		EndWith
		Return Iif(This.IsOk, '', Null)
	EndFunc
	*=====================================================================================================================================================================================
	Function InsertarReal(lcMetodo)
	*=====================================================================================================================================================================================
		Local loSubEnt, lcRet

		*-- Si el parametro esta vacio asume como default el metodo INSERTAR
		If(Vartype(lcMetodo) == 'L')
			This.ProcInsertar()
		Else
			*-- procesa para el objeto actual
			This.ProcEjecutar(lcMetodo, This.IdTemp)
		EndIf
		
		*-- Graba Items de las Recepciones
		If This.IsOk 
			With This.CrearSubEnt('RecTraDet')  && crea subentidad, le asocia Res, etc
				If Not .InsertarReal(This.IdTemp)
					This.Err.SetFrom( .Err )
				Endif
			EndWith
		Endif

		*-- Graba Valorizacion
		If This.IsOk 
			With This.CrearSubEnt('RecTransferenciaVal')  && crea subentidad, le asocia Res, etc
				If Not .InsertarReal(This.IdTemp)
					This.Err.SetFrom( .Err )
				Endif
			EndWith
		Endif
		
		Return Iif(This.IsOk, '', NULL)
	EndFunc

	*=====================================================================================================================================================================================
	Function InsertarTemp(lnIdb , lnIdMov)
	*=====================================================================================================================================================================================
		* Inserta la entidad cuyos datos (no updategram) se especifican
		* (uno o más registros)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		With This.Global.GetCmd( This.DataServerMAN, This.PrefijoSpMAN)
			If Not .Execute("InsertarTemp" , this.IdTemp , lnIdb , lnIdMov) 
				If Empty(This.err.Value)
					This.Err.SetFrom( .Err, .Err.Value)
				EndIf
			EndIf
		EndWith

		Return Iif(This.IsOk, '', NULL)
	EndFunc

	*=====================================================================================================================================================================================
	Function PostInsertarReal()
	*=====================================================================================================================================================================================
		Local lcXmlAsiento, loResAux, llActualizaCtaCte, lcReqFormats, lcXmlCtaCte

		*-- Graba los asientos generados según sea para SAP o no.
		If This.UsarAsientosSAP('Fecha')
			This.CompletarDatosAsientosXSAP()  
				lcXmlAsiento = This.Res.Save('ASCAsientoCab,ASCAsientoDet,ASCAsientoDetCom,ASCAsientoDetCli')
				loResAux 	 = This.Global.GetResource()
				With This.CrearNuevaent("ASCAsientoSAP", loResAux)
					.InsertarAsientos(lcXmlAsiento)
					If not .IsOk
						This.Err.SetFrom( .Err)
					EndIf
				EndWith			
		else
			lcXmlAsiento = This.Res.Save('ASCAsiento')
			loResAux 	 = This.Global.GetResource()
			With This.CrearNuevaent("ASCAsiento", loResAux)
				.InsertarAsientos(lcXmlAsiento)
				If not .IsOk
					This.Err.SetFrom( .Err)
				EndIf
			EndWith
		EndIf 

		*-- Actualiza la Cta Cte de artículos comodato
		If This.IsOk
			If This.Res.IsTable('CtaCteComodatoMovi')
				With This.Res.GetRS('CtaCteComodatoMovi')
					llActualizaCtaCte = (.RecordCount() > 0)
				EndWith	
				
				If llActualizaCtaCte
					lcReqFormats = This.Res.ReqFormats
					This.Res.ReqFormats = 'TS.ATT'
					
					lcXmlCtaCte = This.Res.Save('CtaCteComodatoMovi') && Formato 'TS.ATT'
					This.Res.ReqFormats = lcReqFormats
					
					With This.CrearNuevaent("CtaCteComodatoMovi")
						.InsertarxXml( lcXmlCtaCte, 'CtaCteComodatoMovi')
						If Not .IsOk
							This.Err.SetFrom( .Err)
						EndIf
					EndWith
				EndIf
			EndIf
		EndIf
		
	EndFunc

	*=====================================================================================================================================================================================
	Function Validar( lnTipoVal,lcArtiNoVentaXML, llVieneDeRecepTrans)
	*=====================================================================================================================================================================================
		Local LCSTK
		If this.IsOk
			lcStk = this.ArmarStock(lcArtiNoVentaXML, llVieneDeRecepTrans)
		Endif
		Return Iif(This.IsOk, lcStk, Null)
	EndFunc

	*=====================================================================================================================================================================================
	Function PrepararValorizacion(lnEmpresa,lnRegion)
	*=====================================================================================================================================================================================

		Local LORESVAL,LCXMLIDARTI
		
		If This.IsOk
			Select id From Artic Into Cursor IDArtic Readwrite Group By ID
			loResVal = This.Global.GetResource()
			loResVal.ReqFormats = "TS.ATT"
			loResVal.DefaultTableType = 'C'  
			loResVal.Addcursor("IdArtic")			
			lcXmlIdArti = loResVal.Save()
			loResVal = Null
		Endif

		****** RECEPCIONES MASIVAS ******
		If This.RecepcionMasiva
			If This.IsOk
				With This.CrearNuevaEnt('ValorizaRTR',This.Res )
					.IdEmpresaOri    = This.IdEmpresaOrigen
					.IdRegionOri     = This.IdRegionOrigen
					.IdbTRF	  	     = This.IdbTRF	   
					.IdMovTRF        = This.IdMovTRF
					.IdbRt		     = This.IdbDestino
					.IdMovRt	     = This.Idinterno
					.FechaContable   = This.FechaContable 	
					.IdTipoCompAsoc  = This.IdTipoCompAsoc					
					.UsarAsientosSAP = This.UsarAsientosSAP("Fecha")
					.ValorizarMasiva( This.idPais, lnEmpresa, lnRegion, '','', lcXmlIdArti, 'IdArtic',.T.)
					If .IsOk
						This.ResMNA = .ObtenerResMNA()
					Endif 
					If not .IsOk
						This.Err.SetFrom(.Err)
					EndIf
				EndWith
			EndIf
		Else
			If This.IsOk
				With This.CrearNuevaEnt('ValorizaRTR',This.Res )
					.IdEmpresaOri    = This.IdEmpresaOrigen
					.IdRegionOri     = This.IdRegionOrigen
					.IdbTRF	  	     = This.IdbTRF	   
					.IdMovTRF        = This.IdMovTRF  
					.IdbRt		     = This.IdbDestino
					.IdMovRt	     = This.Idinterno
					.FechaContable   = This.FechaContable 	
					.IdTipoCompAsoc  = This.IdTipoCompAsoc
					.UsarAsientosSAP = This.UsarAsientosSAP("Fecha")
					.Valorizar( This.idPais, lnEmpresa, lnRegion, '','', lcXmlIdArti, 'IdArtic',.T.)
					If .IsOk
						This.ResMNA = .ObtenerResMNA()
					Endif 
					If not .IsOk
						This.Err.SetFrom(.Err)
					EndIf
				EndWith
			Endif
		Endif 
		Return This.IsOk
	EndFunc

	*=====================================================================================================================================================================================
	Function ArmarStock(lcArtiNoVentaXML, llVieneDeRecepTrans)
	*=====================================================================================================================================================================================
		
		Local llHayInactivos,lcXmlArtiStock, LCMOVISTOCK
		
		Local LNIDB,LCSTOCKXML,LCARTICXML,LCIDARTICULO,LCSTOCK,LNPREFIJO,LNCOMPROBANTE,;
			  LCRESULADO,LCPD,LORSRESTRANVAL,LNCOSTOREP,LCSTOCKORIGENXML,LNLOCALORIGEN,LCMOVISTOCK,;
			  llEsCDIntelOrigen, llEsCDNoIntelOrigen, llEsCDIntelDestino, llEsCDNoIntelDestino 
			  
		If Not this.RecepcionMasiva
			Local loRsResTranCab 
			loRsResTranCab = This.Res.GetRs(This.NOMENTIDAD)&& RS de Cabecera de Recepciones
			loRsResTranCab.MoveFirst
			lnIdb = loRsResTranCab.Fields("Idb").Value
		Else
			Local loResCCSTK
			loResCCSTK = This.Global.GetResource()
			loResCCSTK.ReqFormats = "DS.ADO"
			loResCCSTK.DefaultTableType = 'R'  

			This.InvocarOtraApp( loResCCSTK, "MNL", "CC", "LeerxIdb", This.CCDestino)
			If this.IsOk
				loResCCSTK 	  = loResCCSTK.GetRs("CC")
				loResCCSTK.MoveFirst
				lnIdb = This.CCDestino
				This.CCSTOCK = loResCCSTK.Fields("CC").Value	
				loResCCSTK = NUll
			Endif
		Endif 

		Create Cursor Vigente (Id I, Scanning c(20), Uxb I)
		Index On Str(Id) + Scanning + Str(Uxb) Tag Articulo
		Local loRes
		loRes = This.Global.GetResource()
		loRes.ReqFormats 	   		= "TS.ATT"
		loRes.DefaultTableType 		= 'C'  		
		loRes.Load(lcArtiNoVentaXML)
		If Reccount() > 0
			llHayInactivos = .T.
		Else
			llHayInactivos = .F.
		Endif 

		If Not this.RecepcionMasiva
			Create Cursor MoviStock (IdbI I,IdbAsoc I,Fecha D,Id I,Scanning c(20),UxB I,IdStockD I,IdStockH I,Idb I, IdTipoCompDet I, IdMov I,Cantidad n(15,3), Unidades n(15,3),CostoRep Y,IdMotivoComp I NUll,Prefijo I,NroComprobante I,SS c(2),Motivo C(1),Sc c(20),UB I)
			
			* Obtengo el Archivo Prearmado con el Stock a Insertar
			LcStockXML =  this.LeeStock(This.IdTemp, lnIdb, This.IdInterno)
			loRes.ReqFormats = "TS.ATT"
			loRes.DefaultTableType = 'C'
			
			If not loRes.Load( LcStockXML)
				This.Err.SetFrom( loRes.Err)
				Return .F.
			EndIf 
		Endif 
		
		Select MoviStock
		If Reccount() > 0
			Select MoviStock
			Replace All Sc With Scanning ,;
						Ub With UxB
					
			Select id from MoviStock Into Cursor Artic
			Local loResAuxiliar
			loResAuxiliar = This.Global.GetResource()
			loResAuxiliar.ReqFormats = "TS.ATT"
			loResAuxiliar.DefaultTableType = 'C'  
			loResAuxiliar.AddCursor("Artic")
			lcArticXml = loResAuxiliar.Save("Artic")
			loResAuxiliar.Reset 
			loResAuxiliar.ReqFormats = "TS.ATT"
			loResAuxiliar.DefaultTableType = 'C'  
			lcIDArticulo = This.InvocarOtraApp( , "MNA", "atributobusqueda", "ListarDesXML", lcArticXml, "Artic")

			If This.IsOk
				Create Cursor MNAAtributoBusqueda (IdArticulo C(8),id I, Pesable C(1))
				Index on Id Tag Id
				If Not loResAuxiliar.Load(lcIDArticulo)	
					This.Err.SetFrom( This.loResAuxiliar.Err)
					Return .F.
				EndIf 
				loResAuxiliar.Addcursor("MNAAtributoBusqueda")
				lcXmlArtiStock = loResAuxiliar.Save("MNAAtributoBusqueda")
				loResAuxiliar.Reset 
				loResAuxiliar.ReqFormats = "TS.ATT"
				loResAuxiliar.DefaultTableType = 'C'
			Endif 			

			lcStock = This.InvocarOtraApp( , "MNL", "CCOper", "ListarST", lcXmlArtiStock, 'MNAAtributoBusqueda', lnIdb)
			If this.IsOk
				*-- Lleno elñ Cirsor Stock con el XML
				Create Cursor Stock (IdStock I, IdArticulo C(8)) 
				Index On IdArticulo tag IdArticulo
				If not loResAuxiliar.Load(lcStock)
					This.Err.SetFrom( This.loResAuxiliar.Err)
					Return .F.
				EndIf 

				* Obtengo Prefijo y Nro Comp para el Stock origen
				If Not this.RecepcionMasiva
					Local loRsResTranCab
					loRsResTranCab = This.Res.GetRs(This.NOMENTIDAD)
					lnPrefijo 	   =loRsResTranCab.Fields("Idb").Value 				
					lnComprobante  =loRsResTranCab.Fields("IdMov").Value			
				Else
					lnPrefijo 	   = This.IdbDestino
					lnComprobante  = Int(Val(This.IdInterno))
				Endif 
				
				If This.isOK
					Local loResStock
					loResStock = This.Global.GetResource()
					loResStock.ReqFormats = "DS.ADO"
					loResStock.DefaultTableType = 'R'  
					Select * from MoviStock Into Cursor StockDestino

					Select Id,Scanning,UxB from MoviStock Into Cursor ArtiScanning
					Index on id Tag id

					Local loResTMP
					loResTMP = This.Global.GetResource()
					loResTMP.ReqFormats = "DS.ADO"
					loResTMP.DefaultTableType = 'R'  
					Select MoviStock
					Go top
					
					This.InvocarOtraApp( loResTMP, "MNL", "CC", "LeerxIdb", MoviStock.IdbI)
					If this.IsOk
						Local loRsCC
						loRsCC 	  = loResTMP.GetRs("CC")					
						loRsCC.MoveFirst
						lcResulado = loRsCC.Fields("idTipo").Value	
						If lcResulado = "S"
							This.EsSMOrigen  = "S"
						Else
							This.EsSMOrigen  = "N"
						Endif
						lcPD = loRsCC.Fields("PD").Value	
						If lcPD = "S"
							this.EsPD =  "S"
						Else
							this.EsPD =  "N"
						Endif 
						*!* Jira LS-366 - SGL - Recepción de una transferencia de articulo SET en CD (Error de Idstock 3) - 22/11/2023 - Matías Caratti
						llEsCDIntelOrigen = (lcResulado == 'D')
						llEsCDNoIntelOrigen = (lcResulado == 'E')
					Endif 			
					loRsCC = NUll
					loResTMP.Release 

					*-- Rs de Valorizacion
					loRsResTranVal = This.Res.GetRs("RecTransferenciaVal")
					Local lnCprecio
					Select MoviStock
					Scan
						If Empty(Fecha)
							*-- FRZ - Luk - 17-09-2002
							Replace Fecha With This.FechaContable
							*Replace Fecha With Date()
							*-- FIN FRZ - Luk - 17-09-2002							
						Endif 

						loRsResTranVal.FilTer = "id=" + Alltrim(Str(MoviStock.id)) + " and scanning='" + Alltrim(MoviStock.Scanning) + "' and uxb=" + Alltrim(Str(MoviStock.UxB))
						lnCprecio = Iif(loRsResTranVal.RecordCount > 0, loRsResTranVal.Fields("Cprecio").Value, 0)
						lnCostoRep = Iif(Empty(lnCprecio),0, lnCprecio/ MoviStock.cantidad)
			*--correcion FRZ marcelo 12/08/2002				
						Replace idmotivocomp 	With NUll 			,;
								Prefijo 	 	With This.CCSTOCK	,;
								NroComprobante	With lnComprobante  ,;
								CostoRep		With lnCostoRep
			*--Fin COrrecion FRZ marcelo 12/08/2002								
						loRsResTranVal.FilTer = ''
						If 	This.EsSMOrigen = "S" 
							Replace Scanning 	With " "
							Replace UxB 		With 1
						Endif 
					EndScan
					loRsResTranVal.FilTer = ''
					loResStock.AddCursor("MoviStock")
					LcStockOrigenXMl = loResStock.Save("MoviStock")
					loResStock.Release
				Endif 
			Endif
				
			If this.IsOk
				Select MoviStock
				Delete All
				Append From Dbf("StockDestino")

				*--- Obtengo empresa Region para pasar los Articulos a MNA
				Local loResTMP
				loResTMP = This.Global.GetResource()
				loResTMP.ReqFormats = "DS.ADO"
				loResTMP.DefaultTableType = 'R'  

				This.InvocarOtraApp( loResTMP, "MNL", "CC", "LeerxIdb", MoviStock.IdbAsoc)
				If this.IsOk
					Local loRsCC
					loRsCC 	  = loResTMP.GetRs("CC")					&& Empresa Region del IDB
					loRsCC.MoveFirst
					lcResulado = loRsCC.Fields("idTipo").Value	
					If lcResulado = "S"
						This.EsSMDestino  = "S"
					Else
						This.EsSMDestino  = "N"
					Endif 
					If loRsCC.Fields("PD").Value = "S"
						This.DestinoEsPD = .T.
					Else
						This.DestinoEsPD = .f.
					EndIf
					*!* Jira LS-366 - SGL - Recepción de una transferencia de articulo SET en CD (Error de Idstock 3) - 22/11/2023 - Matías Caratti
					llEsCDIntelDestino = (lcResulado == 'D')
					llEsCDNoIntelDestino = (lcResulado == 'E')
				Endif 			
				loResTMP.Release 
				
				
				*!* Jira LS-366 - SGL - Recepción de una transferencia de articulo SET en CD (Error de Idstock 3) - 24/11/2023 - Matías Caratti
				If this.isOK
					Local loResSet, loResAuxArts 
					
					Select id from MoviStock into cursor ArtsAConsultar
					
					loResAuxArts = This.global.GetResource()
					loResAuxArts.DefaultTableType = 'C'
					loResAuxArts.SetReqFormats('TS.ATT')	
					loResAuxArts.AddCursor('ArtsAConsultar')
					lcXmlArtsAConsultar = loResAuxArts.Save('ArtsAConsultar')
					 
					loResSet = This.global.GetResource()
					loResSet.DefaultTableType = 'C'
					loResSet.SetReqFormats('TS.ATT')
					loResSet.SetTableDef('ArticulosSet',,,'ArticulosSetAux','Id I')
					loResSet.SetTableDef('ArticulosComponente',,,'ArticulosComponenteAux','Id I')
					Create Cursor ArticulosSetAux(Id I) 
					This.InvocarOtraApp(loResSet,"COT","SetComp", "ListarSetComponente", lcXmlArtsAConsultar ,'ArtsAConsultar')
					
					If Used('ArtsAConsultar')
						Use in ArtsAConsultar
					EndIf
				EndIf

				
				Select MoviStock
				Scan
					*-- Remplazo la Valorizacion
					loRsResTranVal.FilTer = "id=" + Alltrim(Str(MoviStock.id)) + " and scanning='" + MoviStock.Scanning + "' and uxb=" + Alltrim(Str(MoviStock.UxB))
					lnCprecio = Iif(loRsResTranVal.RecordCount > 0, loRsResTranVal.Fields("Cprecio").Value, 0)
					lnCostoRep = Iif(Empty(lnCprecio),0, lnCprecio/ MoviStock.cantidad)
					loRsResTranVal.FilTer = ""
					Replace MoviStock.Costorep With lnCostoRep
					
					If not Empty(this.MotivoComp)
						Replace MoviStock.IdMotivoComp With This.MotivoComp
					Else
						Replace MoviStock.IdMotivoComp With 0
					Endif 
					
					If llHayInactivos And This.EsSMDestino = "N" && Agregado para que sólo mande a Stock 3 si está inactivo y si es un PD (EA)
						*--- Si encuentra el Articulos en la Tabla de Inactivos
						If Seek(Str(MoviStock.id) + MoviStock.Sc + Str(MoviStock.UB),"Vigente")
							*!* Jira LS-366 - SGL - Recepción de una transferencia de articulo SET en CD (Error de Idstock 3) - 22/11/2023 - Matías Caratti
							Local llesSet
							Select ArticulosSetAux
							Locate for id = MoviStock.id
							If Found()
								llesSet = .T.
							Else
								llesSet = .F.
							EndIf
							Select MoviStock
							If (((llEsCDIntelOrigen Or llEsCDNoIntelOrigen) And (llEsCDIntelDestino Or llEsCDNoIntelDestino)) And llesSet)
								Replace MoviStock.IdStockH With  1
							Else
								Replace MoviStock.IdStockH With  3		  && Siempre Devolver esta Inactivo
							EndIf
						Else
							If This.TipoCompDet	<> 12	   				  && Transferencia Comun
								If Seek (MoviStock.Id,"MNAAtributoBusqueda")
									If Seek(MNAAtributoBusqueda.idArticulo,"Stock")
										Replace MoviStock.IdStockH With Stock.IdStock && Servicio de MNL 
									Else
										Replace MoviStock.IdStockH With 1 && No encontro Un Stock por Default
									EndIf 
								Endif 
							Else					   					
								Replace MoviStock.IdStockH With 3			&& Si es "Devolver/Decomisar" OK
							EndIf 
						EndIf 
					Else
						If This.TipoCompDet <> 12  
							If Seek (MoviStock.Id,"MNAAtributoBusqueda")
								If Seek(MNAAtributoBusqueda.idArticulo,"Stock")
									Replace MoviStock.IdStockH With Stock.IdStock && Servicio de MNL 
								Else
									Replace MoviStock.IdStockH With 1 && No encontro Un Stock por Default							
								EndIf 
							Endif 
						Else					
							Replace MoviStock.IdStockH With 3			&& Si es "Devolver/Decomisar" OK
						EndIf 
					EndIf 
					
					If llVieneDeRecepTrans AND This.EsSMDestino = 'S'
						Select MNAAtributoBusqueda 
						Locate for Id = MoviStock.Id
						If Found()
							If MNAAtributoBusqueda.Pesable= 'S'
								Select MoviStock
								Replace unidades with 0
							EndIf
						EndIf
					EndIf
					
					Select MoviStock
					Replace idmotivocomp 	With NUll
					
					If 	This.EsSMDestino = "S"
						Replace Scanning 	With " "
						Replace UxB 		With 1
					Endif 

					if Not This.RecepcionMasiva
						Local loRsTS
						loRsTS 		  = This.Res.GetRs("Transfer")		&& TS de la Transferencia
						loRsTS.MoveFirst
						lnLocalOrigen = loRsTS.Fields("Idb").Value
					Else
						lnLocalOrigen = This.idbOrigen
					Endif 
					*--correcion FRZ Marcelo 06/08/2002
					Replace idStockD		With 	0			 			,;
							IdbI			With 	This.CCDestino 			,;
							idb				With 	This.CCDestino 			,;
							idMov			With 	Int(Val(This.IdInterno)),;
							IdbAsoc 		With 	lnLocalOrigen  			,;
							NroComprobante  With  	Int(Val(This.IdInterno)),;
							Prefijo		    With  	This.CCSTOCK 				
					*--Fin COrrecion FRZ Marcelo 06/08/2002

					If Empty(MoviStock.Fecha)
						*-- FRZ - Luk - 17-09-2002
						Replace MoviStock.Fecha With This.FechaContable
						*Replace MoviStock.Fecha With Date()
						*-- FIN FRZ - Luk - 17-09-2002						
					Endif 
				Endscan

				loRes.Reset
				loRes.ReqFormats 	   = "DS.ADO"
				loRes.DefaultTableType = 'R' 			
				loRes.AddCursor("MoviStock")
				If this.RecepcionMasiva
					This.Res.Reset()	
					This.Res.ReqFormats 	  = "DS.ADO"
					This.Res.DefaultTableType = 'R' 
				Endif 
				LcMoviStock = loRes.Save('MoviStock')
				This.Res.Load(LcMoviStock)
			Endif 
			loResAuxiliar.Release
		Else
			LcStockOrigenXMl = ""
		Endif 
		Store Null To loRsResTranCab ,loRsCC, loRsTS
		
		Return Iif(This.IsOk, LcStockOrigenXMl, Null)
	EndFunc
 
 	*=====================================================================================================================================================================================
	Function LeeStock(lnIdTemp, lnIdb, lnIdMov)
	*=====================================================================================================================================================================================
		*-- crea objeto Cmd y lo invoca
		Local loResAuxTemp, LCXML
		loResAuxTemp = This.Global.GetResource()
		loResAuxTemp.ReqFormats = "TS.ATT"
		loResAuxTemp.DefaultTableType = 'C'
		
		With This.Global.GetDsc( This.ClaseDsc, This.DataServerMAN, This.PrefijoSpMAN)
			If Not .CargarStrXml(loResAuxTemp, "ListarTrf",lnIdTemp , lnIdb , lnIdMov)
				This.Err.SetFrom( .Err, .Err.Value)
			EndIf
		EndWith

		If This.IsOk
			lcXml = loResAuxTemp.Save()
		EndIf		
		loResAuxTemp.Reset
		Return Iif(This.IsOk, lcXml, Null)
	EndFunc 

 	*=====================================================================================================================================================================================
	Function PrepGuardarMAN(lnTipoVal)
	*=====================================================================================================================================================================================
	*-- Overread
	SET STEP ON	
		Local LNIDB,LCSTOCKXML,LCARTINOVENTAXML
		
		*-- Controlo que la propiedad este completa ...
		If Empty(This.CampoIdInterno)
			This.Err.SetNew( -1, "No se puede asignar el Id Interno de la entidad", "Falta asignar la Propiedad CampoIdInterno")
			Return .F.
		EndIf

		If Empty(This.DataServerMan)
			This.Err.SetNew( -1,  "No se puede obtener el Id Temporal", "Falta asignar la Propiedad DataServerMan")
			Return .F.
		EndIf		
		
		If Empty(This.PrefijoSpMan)
			This.Err.SetNew( -1, "No se puede obtener el Id Temporal", "Falta asignar la Propiedad PrefijoSpMan")
			Return .F.
		EndIf		
		*---------------------------------------------------------------*
		*---------------------------------------------------------------*
		Local lcResult, tcTag, tcXmlArti, tnIdEmpresa, tnIdRegion, lcDatosIdb,lnEmpresa,lnRegion,lnidtipocomp

		*-- Crea un Res Auxiliar para poner las Validaciones
		Local loRes
		loRes = This.Global.GetResource()
		loRes.ReqFormats = "DS.ADO"
		loRes.DefaultTableType = 'R'  
		Local loResCC
		loResCC = This.Global.GetResource()
		loResCC.ReqFormats = "DS.ADO"
		loResCC.DefaultTableType = 'R'  

		tcTag = "Artic"
		If Not this.RecepcionMasiva
			Create Cursor Artic (id i, Scanning c(20), Uxb I)

			** obtengo Rs Ado para pasar los datos entre RS
			Local loRsResTranCab, loRsResTranDet
			loRsResTranCab  = This.Res.GetRs(This.NOMENTIDAD)		&& Cabecera de Recepciones
			loRsResTranDet  = This.Res.GetRs("RecTraDet")		&& Detalle de Recepciones

			This.TipoCompDet= loRsResTranCab.Fields("IdTipoCompDetAsoc").Value
			loRsResTranCab.Fields("IdTipoCompDet").Value = 56
			This.CCDestino = loRsResTranCab.Fields("Idb").Value
			This.IdbTRF	   = loRsResTranCab.Fields("IdbAsoc").Value	

			This.IdMovTRF  = loRsResTranCab.Fields("IdMovAsoc").Value	
			If loRsResTranDet.recordCount > 0
				lnIdb = loRsResTranDet.Fields("Idb").Value
				loRsResTranDet.MoveFirst
				DO while Not loRsResTranDet.Eof() 
					Select Artic
					Insert into Artic (id,Scanning,Uxb) ;
						Values (loRsResTranDet.Fields("Id").Value,loRsResTranDet.Fields("Scanning").Value,loRsResTranDet.Fields("UxB").Value)
					loRsResTranDet.MoveNext
				EndDo
			EndIf 
		Else
		****** RECEPCION MASIVA ******
			* Armo el Stock Antes
			lnIdb = This.CCDestino
			Create Cursor MoviStock (IdbI I,IdbAsoc I,Fecha D,Id I,Scanning c(20),UxB I,IdStockD I,IdStockH I,Idb I, IdTipoCompDet I, IdMov I,Cantidad n(15,3), Unidades n(15,3),CostoRep Y,IdMotivoComp I NUll,Prefijo I,NroComprobante I,SS c(2),Motivo C(1),Sc c(20),UB I)

			* Obtengo el Archivo Prearmado con el Stock a Insertar
			LcStockXML =  this.LeeStock(This.IdtEMP, lnIdb, This.IdInterno)
			loRes.ReqFormats = "TS.ATT"
			loRes.DefaultTableType = 'C'
			If not loRes.Load( LcStockXML)
				This.Err.SetFrom( loRes.Err)
				Return .F.
			EndIf 
			Select MoviStock
			*-- FRZ - Luk -16-09-2002
			*-- Fecha de imputación en las masivas
			Replace All Fecha With This.FechaContable
			*Replace All Fecha With Date()
			*-- FIN FRZ - Luk -16-09-2002			
			Select id, Scanning, Uxb From MoviStock Into Cursor Artic
		Endif 
		
		*--- Obtengo empresa Region para pasar los Articulos a MNA
		This.InvocarOtraApp( loResCC, "MNL", "CC", "LeerxIdb", lnIdb)
		If this.IsOk
			Local loRsCC
			loRsCC 	  = loResCC.GetRs("CC")					&& Empresa Region del IDB
			loRsCC.MoveFirst

			This.IdEmpresaRT = loRsCC.Fields("idempresa").Value	
			This.IdRegionRT  = loRsCC.Fields("idregion").Value


			*---- Elimino Datos en el Objeto Res Auxiliar
			loResCC.reset

			*---- Cargo el Cursor en el Objeto Res Auxiliar	y lo salvo a XML
			loRes.Addcursor("Artic")
			loRes.ReqFormats = "TS.ATT"
			tcXmlArti = loRes.Save("Artic")
			loRes.Reset
		EndIf

		*--- Cheque que los articulso sea activos para la venta
		lcArtiNoVentaXML = This.InvocarOtraApp( , "MNA", "atributobusqueda", "ListarActivoNOVenta",This.IdEmpresaRT, This.IdRegionRT, tcXmlArti, tcTag)
SET STEP ON
		*-- Valorizacion
		If This.IsOk
			This.PrepararValorizacion(This.IdEmpresaRT,This.IdRegionRT)
		Endif
		loRsResTranCab = NUll
		loRsResTranDet = NUll
		Return Iif(This.IsOk, lcArtiNoVentaXML , Null)
	EndFunc

	*=====================================================================================================================================================================================
	Function EliminarTmp()
	*=====================================================================================================================================================================================
	* overread
		*-- Cabecera de la Recepcion	
		Local loSubEnt,LLFLAG
		With This.Global.GetCmd( This.DataServerMan, This.PrefijoSpMan)
			If Not .Execute("EliminarTmp" , This.IdTemp)
				llFlag = .T.
				If Empty(This.err.Value)
					This.Err.SetFrom( .Err, .Err.Value)
				Else
					This.Err.SetNew(-1, Alltrim(This.Err.Msg) + ' - ' + Alltrim(.Err.Msg))
				EndIf
			EndIf
		EndWith

		*-- Detalle de la Recepcion
		With This.CrearSubEnt('RecTraDet')  
			.IdTemp = This.IdTemp
			If Not .EliminarTmp()
				This.Err.SetFrom( .Err )
			EndIf
		EndWith

		*-- Valorizacion de la Recepcion
		With This.CrearSubEnt('RecTransferenciaVal')  
			.IdTemp = This.IdTemp
			If Not .EliminarTmp()
				This.Err.SetFrom( .Err )
			EndIf
		EndWith

		*-- Movimientos MANLIBA para  SIP
		With This.CrearNuevaEnt('MovimientosDet')
			.IdTemp = This.IdTemp
			.EliminarTmp()
			If not .IsOk
				This.Err.SetFrom(.Err)
			EndIf
		EndWith		
		Return This.IsOk
	EndFunc

	*=====================================================================================================================================================================================
	Function i_RecepAjuste(lcPais,lcEstaXml,lcTag,lcCompleto,lcXml,LcRTRAXML,lnEmpresa,lnRegion,lnDescempresa,lcDesReg,lcPais)
	*=====================================================================================================================================================================================
	
		*-- Utilizado en Recepcion de transferencias Ajuste
		Local LCRESULT,LORESTMP,LCRESULADO,LNIDEMPRESAO,LNIDEMPRESAD,LNIDCC,LNTRANS,LNPREFIJO,LNESTADO,LCADMIN,LCIDBD,LCRETXML,;	
			  LCIDTEMPORI,LLRECHAZADOS,LNIDTINTERNO,LNNROAJUSTE,LORSMOTIVOCOMP,LORSAJUSTEDET,LCXMLAJUSTE,LORSRT,LCTST,loResStock
			  
		This.EsunAjuste = .T.
		If lcCompleto = .f.
			With This.CrearNuevaEnt('Transfer')
				.CambiarEstadoArt(lcEstaXml,lcTag)
				If not .IsOk
					This.Err.SetFrom(.Err)
				EndIf
			Endwith
			lcResult = 'OK'
		Else
			* --- Cambio De Estado y Stock 
			This.ObtenerIdTemp()

			If This.IsOk
				*--- Stock Armado por el SP
				Create Cursor MoviStock (IdbI I,IdbAsoc I,Fecha D,Id I,Scanning c(20),UxB I,IdStockD I,IdStockH I,Idb I, IdTipoCompDet I, IdMov I,Cantidad n(15,3), Unidades n(15,3),CostoRep Y,IdMotivoComp I NUll,Prefijo I,NroComprobante I,SS c(2),Motivo C(1),Sc c(20),UB I) 
				*--- Datos del Front
	*!*				Create Cursor MStock (id I, Referencia I,UxB I, Scanning c(29), IdArticulo c(8),idint I,idbh I, Idb I, IdMov I, CantReal I, unidReal I, tipocompdet I, SS c(2),Prefijo I,Nrocomp I, ESTADO C(1)) 

				Create Cursor MStock (id I, Referencia I,UxB I, Scanning c(29), IdArticulo c(8),idint I,idbh I, Idb I, IdMov I, CantReal N(15,3), unidReal N(15,3), tipocompdet I, SS c(2),Prefijo I,Nrocomp I, ESTADO C(1)) 
				
				Local loTMPRes
				loTMPRes = This.Global.GetResource()
				loTMPRes.ReqFormats = "TS.ATT"
				loTMPRes.DefaultTableType = 'C'
				If not loTMPRes.Load( lcXML)
					This.Err.SetFrom( loTMPRes.Err)
				EndIf 
			EndIf
			
			If This.IsOk
				Local loRsCC
				loResTMP = This.Global.GetResource()
				This.IdbOrigen= MStock.idb

				*-- Obtengo si el origen es Local 
				This.InvocarOtraApp( loResTMP, "MNL", "CC", "LeerxIdb", This.IdbOrigen)
				If this.IsOk
					loRsCC = loResTMP.GetRs("CC")					
					loRsCC.MoveFirst
					lcResulado = loRsCC.Fields("idTipo").Value
					lnIdempresaO = loRsCC.Fields("idempresa").Value

					*-- Cambiado por MOM.
					If lcResulado = "S"
						This.EsSMOrigen  = "S"
					Else
						This.EsSMOrigen  = "N"
					Endif 
					This.EsPD = loRsCC.Fields("PD").Value
					loRsCC = NUll	
				Endif
			EndIf
						 		
			If This.IsOk
				loResTMP.Reset
				Select MStock
				This.IdbDestino= MStock.idbH
				
				*-- Obtengo si el origen es Local 
				This.InvocarOtraApp( loResTMP, "MNL", "CC", "LeerxIdb", This.IdbDestino)
				If this.IsOk
					Local loRsCC
					loRsCC = loResTMP.GetRs("CC")					
					loRsCC.MoveFirst
					lcResulado = loRsCC.Fields("idTipo").Value	
					lnIdempresaD = loRsCC.Fields("idempresa").Value						

					If lcResulado = "S"
						This.EsSMDestino  = "S"
					Else
						This.EsSMDestino  = "N"
					Endif 
		
					If loRsCC.Fields("PD").Value = "S"
						This.DestinoEsPD = "S"
					Else 
						This.DestinoEsPD = "N"
					Endif 
				Endif		
				loResTMP.Reset
			Endif 

			If This.IsOk
				Select MStock
				Count To lnRegAceptados For estado = 'A'

				*-- Generacion del Parte de Recepcion		
				If lnRegAceptados > 0
					LnidCC		  = .f.
					lnTrans		  =  0
					lnPrefijo	  =  0
					lnEstado	  = "C"
					lcAdmin		  = .f.
					lcIdbD		  = .f.
					This.AceptacionFinal = .T.
					LcRetXML= This.Recepcionar(LcRTRAXML,LnidCC,This.EsSMOrigen,lnEstado,This.EsSMDestino,This.EsPD,lnTrans,lnPrefijo,lcIdbD,lcAdmin,lcPais)
				Else
					This.IdInterno = "0  "
					LcRetXML = ""
				Endif 
			Endif 

		
			*-- Grabacion de Ajuste de Stock en caso de que tenga articulos rechazados
			If This.IsOk
				Select MStock
				Count To llHayRechazados For estado =  "R"

				This.Res.Reset
				This.Res.ReqFormats = "DS.ADO"
				This.Res.DefaultTableType = 'R'

				lcIdtempOri = This.IdTemp
				This.IdTemp = Null
				This.ObtenerIdTemp()
				This.IdTempAux = This.IdTemp 
				This.IdTemp = lcIdtempOri

				llRechazados = .f.
				*--Realisa el Ajuste 
				If llHayRechazados > 0
					llRechazados = .T.
					With This.CrearNuevaEnt('Ajuste',This.Res)
						.IdTemp = This.IdTempAux
						.I_NuevoCompleto()
						lnIdtinterno= .IdInterno 
						lnPrefijo 	= .Prefijo
						lnNroAjuste = .NroComprobante
						If Not .IsOk
							This.Err.Setfrom( .Err)
						EndIf				
					Endwith

					If This.IsOk
						*-- Invoco el a MNL para traer el motivo del decomiso
						This.InvocarOtraApp( This.Res, "MNL", "MotivosComp", "LeerxTipoAsNeg", lnEmpresa,lnRegion,83)
						If This.IsOk
							*-- Obtengo el Rs del Motivo del Decomiso
							loRsMotivoComp = This.Res.GetRs('MotivosComp')
							If loRsMotivoComp.recordCount > 1
								This.Err.SetNew(222 , "La siguiente información se encuentra duplicada en el MNO:"+Chr(13)+;
								"Empresa: "+ Alltrim(lnDescempresa) + Chr(13)+;
								"Motivo: Error en Recepción de Transferencia"+ Chr(13)+;
								"Signo del Motivo: Negativo"+ Chr(13)+;
								"Comprobante: Ajuste"+ Chr(13)+;
								"Documento Asociado: Transferencia por Ajuste"+ Chr(13)+;
								"No se puede rechazar la mercadería transferida por ajuste"+ Chr(13)+;
								"hasta que no se corrija este error.", '')
							Endif 
						
							If loRsMotivoComp.recordCount = 0
								This.Err.SetNew(222 , "Falta la siguiente información en el MNO"+Chr(13)+;
								"o ha sido inactivada para la región " +Alltrim(lcDesReg) + Chr(13)+;
								"Empresa: " + Alltrim(lnDescempresa) + " Motivo: Error en Recepción de Transferencia" + Chr(13)+;
								"Signo del Motivo: Negativo " + Chr(13)+;
								"Comprobante: Ajuste"+ Chr(13)+;
								"Documento Asociado: Transferencia por Ajuste"+ Chr(13)+;
								"No se puede rechazar la mercadería transferida por ajuste"+ Chr(13)+;
								"hasta que no se cargue o active esta información.", '')
							Endif 
						Endif 
					EndIf

					If This.IsOk
						Local loRsAjusteCab
						Select MStock
						Go top

						loRsAjusteCab = This.Res.GetRs('Ajuste')		&& Cabecera del Ajuste
						loRsAjusteDet = This.Res.GetRs('AjusteArti')	&& Detalle  del Ajuste
						loRsAjusteCab.MoveFirst
						loRsAjusteCab.Fields("Idb").Value 				= This.IdbOrigen
						loRsAjusteCab.Fields("IdTipoCompDet").Value		= 24
						loRsAjusteCab.Fields("Prefijo").Value			= lnPrefijo
						loRsAjusteCab.Fields("NroAjuste").Value			= lnNroAjuste
						loRsAjusteCab.Fields("Fecha").Value				= Date()
						loRsAjusteCab.Fields("FhImputacion").Value = Date()
						loRsAjusteCab.Fields("IdbAsoc").Value			= MStock.idb
						loRsAjusteCab.Fields("IdTipoCompDetAsoc").Value	= 83
						loRsAjusteCab.Fields("IdMovAsoc").Value			= MStock.idmov
						loRsAjusteCab.Fields("Obs").Value				= ' '
							
						Select MStock
						Scan For estado =  "R"
							loRsAjusteDet.AddNew
							loRsAjusteDet.Fields("idb").Value			= This.IdbOrigen
							loRsAjusteDet.Fields("id").Value			= MStock.id
							loRsAjusteDet.Fields("Scanning").Value	    = Alltrim(MStock.Scanning)
							loRsAjusteDet.Fields("UxB").Value		    = MStock.UxB
							loRsAjusteDet.Fields("IdStock").Value		= 7
							loRsAjusteDet.Fields("SS").Value			= MStock.SS
							loRsAjusteDet.Fields("Cantidad").Value		= MStock.CanTReal * -1
							loRsAjusteDet.Fields("Unidades").Value		= MStock.UnidReal * -1
							loRsAjusteDet.Fields("Signo").Value		= -1

							If loRsMotivoComp.recordCount = 1
								loRsAjusteDet.Fields("IdMotivoComp").Value	= loRsMotivoComp.Fields("IdMotivo").Value
								loRsAjusteDet.Fields("IdCuenta").Value		= loRsMotivoComp.Fields("IdCuenta").Value
							Endif 
						Endscan 
						loRsMotivoComp = NUll							
					Endif 
	
					
					If This.IsOk
						*-- Inserto El Ajuste en Manliba
						*-- Mandar el 
						*	If This.EsSMOrigen = "S" 
						*	Endif 
						With This.CrearNuevaEnt('Ajuste')
							.IdTemp = This.IdTempAux
							.PrepararInsertarExt( This.Res,lcPais)
							If Not .IsOk
								This.Err.Setfrom( .Err)
							EndIf				
						Endwith
					Endif
				Endif  
				
				If This.IsOk
					lcXmlAjuste = This.Res.Save()

					*- Si es Interco
					If lnIdempresaD <> lnIdempresaO
						*-- Solo se ejecuta si no hay artiuculos aceptadps y hay rechazados
						Local loTMPEstadoRes, loRsTRF,lnIdbAsocT, lnIdMovAsocT, loRTORIGINAL
						If llHayRechazados > 0 And lnRegAceptados = 0
							loTMPEstadoRes = This.Global.GetResource()
							loTMPEstadoRes.Load(LcRTRAXML)
							loRsTRF 	 = loTMPEstadoRes.GetRs("Transfer")					
							lnIdbAsocT   = loRsTRF.Fields("idbAsoc").Value					
							lnIdMovAsocT = loRsTRF.Fields("idMovAsoc").Value
							loRTORIGINAL = This.Global.GetResource()
						
							With This.Global.GetDsc( This.ClaseDsc, This.DataServer, This.PrefijoSp)
								If Not .CargarRsAdo(loRTORIGINAL, This.NomTabla, "Leer", lnIdbAsocT, lnIdMovAsocT)
									This.Err.SetFrom( .Err, .Err.Value)
								EndIf
							EndWith
							If This.IsOk
								loRsRT = loRTORIGINAL.GetRs(This.Nomtabla)
								lcTST  = loRsRT.Fields("TS").Value
							Endif 
							loRTORIGINAL =  NUll
							loTMPEstadoRes = NUll
						Else
							lnIdMovAsocT = 0
							lnIdbAsocT   = 0
							lcTST		 = ""
						Endif 
					Else
						lnIdMovAsocT = 0
						lnIdbAsocT   = 0
						lcTST		 = ""
					Endif 
				EndIf
				
				If This.IsOk
					*-- insertar con Transaccion				
	  				lcResult = This.InvocarT("t_RecepAjuste",lcEstaXml,lcTag,This.IdTemp,This.IdTempAux,lcXmlAjuste,llRechazados,LcRetXML,This.IdbDestino,This.IdInterno,This.DestinoEsPD,lnRegAceptados,LcRTRAXML,This.EsSMOrigen,lnIdbAsocT,lnIdMovAsocT,lcTST)
					Store NUll To loRsAjusteCab,loRsAjusteDet,loRsMotivoComp,loRsCC
					If llHayRechazados > 0
						With This.CrearNuevaEnt('Ajuste',This.Res)
							.IdTemp = This.IdTempAux
							.Prepararsubent()
							.EliminarTmp()
							If Not .IsOk
								This.Err.Setfrom( .Err)
							EndIf				
						Endwith
					Endif 
				EndIf
			Endif 
		Endif 

		Return Iif(This.IsOk,lcResult,Null)
	EndFunc
	*==============================================================================================================================================================================================
	Function t_RecepAjuste(lcEstaXml,lcTag,lnIdTemp,lnidTempAux,lcXmlAjuste,llRechazados,LcRetXML,lnIdbDestino,LnidInterno,lcEsPD,lnRegAceptados,LcRTRAXML,lcEsLocal,lnIdbAsocT,lnIdMovAsocT,lcTST)
	*==============================================================================================================================================================================================

		Local LCESTADO2,LNIDB,LNIDMOV,LCTS, lcRet
		
		This.IdtempAux = lnidTempAux
		This.IdTemp    = lnIdTemp
		This.Idinterno = LnidInterno
		This.DestinoEsPD = lcEsPD
*--------------------------------
* 777

		If Not Empty(LcRetXML)
			If not This.Res.Load( LcRetXML)
				This.Err.SetFrom( This.Res.Err)
				Return .F.
			EndIf 
		
			If This.IsOk
				Local loRsEstadosInterco
				loRsEstadosInterco = This.Res.GetRs("EstadosInterco")
				* 777 
				If loRsEstadosInterco.recordCount() > 0
				*-- Cambia el Facturado de Las Recepciones
					loRsEstadosInterco.MoveFirst
					DO while Not loRsEstadosInterco.Eof() 
						If This.IsOk
							tnIdB   = loRsEstadosInterco.Fields("idbAsoc").Value 	 
							tnIdMov = loRsEstadosInterco.Fields("IdMovAsoc").Value 	 
							tcTS    = loRsEstadosInterco.Fields("TS").Value 	 
							This.Actualizar(tnIdB, tnIdMov, "N", tcTS)
						Endif 				
						loRsEstadosInterco.MoveNext
					Enddo 
				Endif 
				loRsEstadosInterco = null 
				This.Res.Reset()
			EndIf 
		Endif

		If This.IsOk
			If lnIdbAsocT <> 0 And lnIdMovAsocT <> 0 And lcTST  = ""
				This.Actualizar(lnIdbAsocT, lnIdMovAsocT, "N", lcTST)
			Endif 
		EndIf 
*-------------------------------
		If this.isok
			If llRechazados
				*-- prepara datos y subentidades
				If This.XmlToRes( lcXmlAjuste)
					This.PrepararSubEnt()
				EndIf 

				With This.CrearNuevaEnt('Ajuste',This.Res)
					.IdTemp = This.IdTempAux
					.InsertarExt( This.Res,lcEsLocal)
					If Not .IsOk
						This.Err.Setfrom( .Err)
					EndIf				
				Endwith
				This.Res.Reset
				This.Res.ReqFormats 	  = "DS.ADO"
				This.Res.DefaultTableType = 'R'  
			Endif 
		EndIf 

		If this.isok
			*-- Cargo el Res con la Recepcion de Transferencia
			
			If not This.Res.Load( LcRTRAXML)
				This.Err.SetFrom( This.Res.Err)
				Return .F.
			EndIf 
		EndIf 

		*-- Valida que el local Destino este activo para SGL
		If This.IsOk			
			lcEstado2 = This.InvocarOtraApp( , "MNL", "CC", "ValidarEstadoSGL", lnIdbDestino)
			If This.IsOk			
				If (lcEstado2 == 'N')
					This.Err.SetNew(15,'El Centro de Costo Destino se encuentra Inactivo para SGL')
				EndIf	
			EndIf
		EndIf

		If This.IsOk
			Local loRsTS
			*-- Obtengo TS para Cambiar el Estado
			loRsTS  = This.Res.GetRs("Transfer")		&& TS de la Transferencia
			lnIdb 	= loRsTS.Fields("idb").Value 
			lnIdMov = loRsTS.Fields("idmov").Value 
			lcTS	= loRsTS.Fields("TS").Value			
			loRsTS = NUll
		Endif 
*-- Fer 30/01/2003 - Se saca la validación porque no corresponde			
*!*				*-- Valida que el local Origen este activo para SGL 
*!*				If This.IsOk			
*!*					lcEstado2 = This.InvocarOtraApp( , "MNL", "CC", "ValidarEstadoSGL", lnIdb)
*!*					If This.IsOk			
*!*						If (lcEstado2 == 'N')
*!*							This.Err.SetNew(15,'El Centro de Costo Origen se encuentra Inactivo para SGL')
*!*						EndIf	
*!*					EndIf
*!*				EndIf
		If This.IsOk
			*-- Solo se ejeccuta si Hay Aceptados
			If lnRegAceptados > 0	
				This.Res.Reset
				This.Res.ReqFormats 	  = "DS.ADO"
				This.Res.DefaultTableType = 'R'  
			
				If not This.Res.Load( LcRetXML)
					This.Err.SetFrom( This.Res.Err)
					Return .F.
				EndIf 
				*-- Insercion Cabecera y Detalle
				lcRet = This.InsertarReal("InsertarReal")	


				If This.IsOk
					*--- Insercion de Stock
					With This.CrearNuevaEnt('MovimientosDet',This.Res)
						.IdInterno = This.IDINTERNO
						.IdTemp = This.IdTemp
						.InsertarReal("InsertarReal",.F.,.T.)
						If Not .IsOk
							This.Err.Setfrom( .Err)
						EndIf				
					EndWith
				Endif 

				*-- Insercion de Transferencia
				If This.IsOk
					This.PostInsertarReal()
				Endif
			Endif 
		EndIf 
		
		*-- Cambio de Estado de la Transferencia
		If This.IsOk			
			With This.CrearNuevaEnt('Transfer' )
				*--- Cambi el Estado de la Cabecera
				.CambiarEstadoRecep(lnIdb , lnIdMov, "C", Date(),lcTs)
				If not .IsOk
					This.Err.SetFrom(.Err)
				Else
					*--- Cambi el Estado de Los Articulos
					.CambiarEstadoArt(lcEstaXml,lcTag)
					If not .IsOk
						This.Err.SetFrom(.Err)
					EndIf
				Endif 
			Endwith
		Endif 

		lcRet = This.Idinterno
		Return Iif(This.IsOk,lcRet,Null)
	Endfunc

	*=====================================================================================================================================================================================
	Function i_RPTListar(lnIdb,lnIdMov,ldFhGenDesde,ldFhGenHasta,ldFhContDesde,ldFhContHasta,lcEstado,lnIdbOrigen,lcConDetalle)
	*=====================================================================================================================================================================================
	* Para Reportes, retorna un xml
	* Mantis 33433 - se revierten los cambios realizados por las tarjetas 1047 y 1133 - el metodo vuelve a su estado anterior
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx( "RPTListar", lnIdb,lnIdMov,ldFhGenDesde,ldFhGenHasta,ldFhContDesde,ldFhContHasta,lcEstado,lnIdbOrigen,lcConDetalle)
			Return This.Res.Save()
		EndIf
		Return .Null.
	EndFunc

	*=====================================================================================================================================================================================
	Function i_RPTListarxXML(lxUpdagramCC,lcTagCC,lcConDetalle)
	*=====================================================================================================================================================================================
	* Para Reportes, retorna un xml
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - 
		If This.ProcListar( "RPTListarxXML", lxUpdagramCC,lcTagCC,lcConDetalle)
			Return This.Res.Save()
		EndIf
		Return .Null.
	EndFunc

	*=====================================================================================================================================================================================
	Function i_RPTListarxXMLVa(lxUpdagramCC,lcTagCC,lcConDetalle)
	*=====================================================================================================================================================================================
	* Para Reportes, retorna un xml
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - 
		If This.ProcListar( "RPTListarxXMLVa", lxUpdagramCC,lcTagCC,lcConDetalle)
			Return This.Res.Save()
		EndIf
		Return .Null.
	EndFunc

	*=====================================================================================================================================================================================
	Function i_ListarAFacturar()
	*=====================================================================================================================================================================================
	* Para Facturacion - Lista todas las RTR que están para facturar 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - 
		If This.ProcListar("ListarAFacturar")
			Return This.Res.Save()
		EndIf 
		Return .Null.
	EndFunc
	
	*=====================================================================================================================================================================================	
	Function i_Actualizar( tnIdB, tnIdMov, lcFacturado, lcTS)
	*=====================================================================================================================================================================================
		Return This.Actualizar( tnIdB, tnIdMov, lcFacturado, lcTS)
	EndFunc
	
	*=====================================================================================================================================================================================
	Function Actualizar( tnIdB, tnIdMov, lcFacturado, lcTS)
	*=====================================================================================================================================================================================
	* Para Facturacion - Actualiza el campo Facturado y Recepcion de TRF
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - 
		This.ProcEjecutar("Actualizar", tnIdB, tnIdMov, lcFacturado, lcTS)
		Return Iif(This.IsOk, '', Null)
	EndFunc
	

	*=====================================================================================================================================================================================
	* -- I n t e r f a s e   d e   R e c e p c i ó n
	*=====================================================================================================================================================================================
	Function i_RecibirRecepcion(lcData, lcInterfaz, lcTrkId)
	*=====================================================================================================================================================================================
		*-- Cargar XMl
		*-- Prueba suscriptor BizTalk (invocado via AIC)
		*-- Convierte XML a cursores
		Local loRsResTranCab, loRsResTranDet, loRsTranCab, loRsTranDet, loRsCC
		
		Local LNIDBORIGEN,LCPREFIJOTRA,LCTRANSCERENCIA,LCEXISTE,LNIDBTRF,LNIDBDESTINO,LCESTADOORIDEN,LNNUMERADOR,; 
			  LORSFECHA,LDFECHA,LORESAJUSTE,LCNUMCAIFH,LNNUMCAI,LCFHHASTACAI,LCPREFIJO,LNPREFIJO,LNNROCOMP,LCRTRAXML,;
			  LNESTADO,LNIDCC,LNTRANS,LCADMIN,LCIDBD,LCRESULT,LNCCORIGEN,LNCCDESTINO

		LOCAL lcIdTipoDestino
		Set Step On

		*-- parsea el XML a un DOM (no genera tablas ni RS)
		If Not This.Res.LoadAny(lcData)
			This.Err.SetFrom(This.Res.Err, This.Res.Err.Value)
		EndIf 
		 
		*-- genera cursor/es por cada tabla contenida en el XML
		If This.IsOk And Not This.Res.NodeToCursor("Data/*/cabecera", "Cabecera", ;
						"Schemas\Recepcion_Transferencias_Cab.xsd")
			This.Err.SetFrom(This.Res.Err, This.Res.Err.Value)
		EndIf 
		If This.IsOk and not This.Res.NodeToCursor("Data/*/detalle", "Detalle", ;
						"Schemas\Recepcion_Transferencias_Det.xsd")
			This.Err.SetFrom(This.Res.Err, This.Res.Err.Value)
		EndIf

		*-- FRZ: Adrian Victor Poplavsky, 7/8/02.. Se sacó la validación de obtener.
		If This.IsOk
			Select * from Detalle Into Cursor Auxdetalle ReadWrite

*-- FRZ: Adrian Victor Poplavsky, 28/8/02.. Se hace el PADR, pues para más de 12 digitos, truncaba el valor
			Select Padr(Alltrim(Transform(Val(scanning))),20,' ') as Scanning,Sum(cantidad) As Cantidad , Sum(unidades) As unidades from Auxdetalle Into Cursor Detalle Readwrite Group By Scanning
*-- FIN FRZ: Adrian Victor Poplavsky, 28/8/02.. Se hace el PADR, pues para más de 12 digitos, truncaba el valor
		
			Select Detalle
			Index on Scanning Tag Scanning 

			*-- Nuevo para Recepcion
			This.NuevoCompletoExt()
		EndIf
		*-- FIN FRZ: Adrian Victor Poplavsky, 7/8/02.. Se sacó la validación de obtener.
		
		If This.IsOk
			loRsResTranCab = This.Res.GetRs(This.NomEntidad)		
			loRsResTranCab.Delete
			loRsResTranCab.UpdateBatch()
			loRsResTranDet = This.Res.GetRs("RecTraDet")

			If Alltrim(Cabecera.audinombre)<>"SGP"
				lnIdbOrigen = This.InvocarOtraApp( , "MNL", "CC", "LeerXCC", Cabecera.CCOrigen)
				If This.IsOk			
					lnIdbOrigen = Val(Right(Alltrim(lnIdbOrigen),4))
				EndIf
			Else
		*-- FRZ: Adrian Victor Poplavsky, 7/8/02.. Se sacó la validación de obtener.
				lnIdbOrigen = Cabecera.CCDestino
		*-- FIN FRZ: Adrian Victor Poplavsky, 7/8/02.. Se sacó la validación de obtener.
			Endif 
		Endif 

		*-- FRZ: Adrian Victor Poplavsky, 7/8/02.. Se sacó la validación de obtener.
		If This.IsOk
		*-- La sig. linea fue comentada, porque no se tiene que validar vía Servicio el Comprobante,
		*-- se toma el del XML que viene (cabecera).
		*AVP*			lcPrefijoTra = This.InvocarOtraApp( , "MNO", "Comprobante", "ObtenerPrefijoIMP", cabecera.idpais,lnIdbOrigen,'N', 'N')
			lcPrefijoTra = Str(Cabecera.PrefijoTra)
		EndIf
		*-- FIN FRZ: Adrian Victor Poplavsky, 7/8/02.. Se sacó la validación de obtener.

		If This.IsOk
			lcTranscerencia = Padl(Alltrim(lcPrefijoTra),5,"0")+'-'+Padl(Alltrim(Str(Cabecera.Nrotra)),8,"0")
			
			*--------------------------------------------------------------------------------*
			*-- V a l i d a c i o n e s -----------------------------------------------------*
			*--------------------------------------------------------------------------------*		
			*--- Validaciones de CC
			Select Cabecera
			If Reccount() = 0
				This.Err.SetNew(15,'Se enviaron 0 Registros en la Cabecera del la Transferencia Nº '+lcTranscerencia)
			EndIf 

			Select Detalle
			If Reccount() = 0
				This.Err.SetNew(15,'Se enviaron 0 Registros en la Detalle, en la Transferencia Nº '+lcTranscerencia)
			EndIf
			
			If IsNull(Cabecera.nropr) 
				This.NoUsaNumerador = .F.
			Else
				This.NoUsaNumerador = .T.
				this.idinterno = Str(Cabecera.nropr)
				lcExiste = This.Existe( Cabecera.prefijopr,Cabecera.nropr)
				If This.IsOk
					If lcExiste = "S"
						This.Err.SetNew(15,'Ya Existe este numero de parte Nº'+ Alltrim(Str(Cabecera.prefijopr) )+ "-"+Padl(Alltrim(Str(Cabecera.nropr)),8,"0")+;
						" para el Local "+Alltrim(Str(Cabecera.prefijopr))+", Transferencia Nº"+lcTranscerencia)
					Endif 	
				Endif 
			Endif 
			
			Select Cabecera
			Go top
			*-- leo TRansferencia
			If This.IsOk
				With This.CrearNuevaEnt('Transfer', This.Res )
					.LeerCompPrefijoyNro( lcPrefijoTra, Cabecera.nrotra)
					If not .IsOk
						** PABLO: para que pase con el # de error que venia y no pase -1.
						** produce un error tecnico en la interfaz que realmente es funcional.
*-- FRZ: Adrian Victor Poplavsky, 10/9/02.. Detallo mejor el mensaje. Muestro n° de transferencia.
						If .err.value = 16
							.err.msg = .err.msg + '. '+ lcTranscerencia
						EndIf 
						This.Err.SetFrom(.Err,.err.value)
*-- FIN FRZ: Adrian Victor Poplavsky, 10/9/02.. Detallo mejor el mensaje. Muestro n° de transferencia.
					EndIf
				EndWith
			EndIf
		EndIf
	
		*-- Validacion de Transferencia
		If This.IsOk
			loRsTranCab = This.Res.GetRs("Transfer")		
			loRsTranDet = This.Res.GetRs("TransferArti")
			If loRsTranCab.Recordcount = 0 
				This.Err.SetNew(15 , "No Existe La Transferencia Nº "+lcTranscerencia, '')
			Endif 
			If loRsTranDet.Recordcount = 0
				This.Err.SetNew(15 , "La Transferencia Nº "+lcTranscerencia+" no tiene Articulos ingresados", '')
			Endif 
			
			* Quitado para pode recepcionar no tiene que estar comentado
			If loRsTranCab.Fields("Estado").Value <> "E"
				This.Err.SetNew(15 , "Transferencia Nº "+lcTranscerencia+" ya esta recepcionada", '')
			Endif 
			lnidbTRF = loRsTranCab.Fields("idb").Value 
		Endif 	

		*-- Valido si existen los CC de la Transferencia y la Recepcion 
		*-- Idb que Recepcion

		If This.IsOk
			If Alltrim(Cabecera.audinombre) = "SLL"  Or Alltrim(Cabecera.audinombre) = "SGFT" 
				lnIdbDestino = This.InvocarOtraApp( , "MNL", "CC", "LeerXCC", Cabecera.prefijoPR)
				If This.IsOk			
					lnIdbDestino = Val(Right(Alltrim(lnIdbDestino ),4))
				Endif 
			Else
				lnIdbDestino = loRsTranCab.Fields("idbH").value 
			EndIf	
			lnIdbOrigen  = loRsTranCab.Fields("idb").value 	
		Endif 
				
		*-- Validacion de el estado del CC para SGl
		If This.IsOk			
			*-- Valida que el local este activo o inactivo para SGL 
			lcEstadoOriden = This.InvocarOtraApp( , "MNL", "CC", "ValidarEstadoSGL", lnIdbDestino)
			If This.IsOk			
				If (lcEstadoOriden == 'N')
					This.Err.SetNew(15,'El Centro de Costo de la Recepción se encuentra Inactivo para SGL, para la Transferencia Nº '+lcTranscerencia)
				EndIf	
			EndIf
		EndIf

*-- Fer 30/01/2003 - Se saca la validación porque no corresponde
*!*			If This.IsOk			
*!*				*-- Valida que el local este activo o inactivo para SGL 
*!*				lcEstadoDestino = This.InvocarOtraApp( , "MNL", "CC", "ValidarEstadoSGL", lnIdbOrigen)
*!*				If This.IsOk			
*!*					If (lcEstadoDestino == 'N')
*!*						This.Err.SetNew(15,'El Centro de Costo de la Transferencia Nº '+lcTranscerencia+" se encuentra Inactivo para SGL")
*!*					EndIf	
*!*				EndIf
*!*			EndIf
		
		*----------------------------------------------------------------------------------*
		*-- Validaciones de Detalle -------------------------------------------------------*
		*----------------------------------------------------------------------------------*
		Local lcScanning
		*-- Valido que no existan scanning repetidos
		If This.IsOk
			Select Detalle
			Select Count(*) As Total,Scanning from Detalle Into Cursor CTRL Group By Scanning 
			Count To lnAgrupagos For Total > 1
			lcScanning = ""
			lnNumerador = 0
			If lnAgrupagos > 0
				Scan For Total > 1
					If Empty(lcScanning)
						lcScanning = Alltrim(CTRL.Scanning)
					Else
						lcScanning = lcScanning + ", "+Alltrim(CTRL.Scanning)
					EndIf
					lnNumerador = lnNumerador +1		
				EndScan
				If lnNumerador = 1
					This.Err.SetNew(15,'En el detalle recibido tiene repetido el scanning Nº; '+lcScanning+" para la Transferencia Nº "+lcTranscerencia)
				Else
					This.Err.SetNew(15,'En el detalle recibido tiene repetidos los scanning Nº; '+lcScanning+" para la Transferencia Nº "+lcTranscerencia)
				Endif 
			Endif 
		Endif 
		
		If This.IsOk
			If loRsTranCab.recordCount > 0
				If loRsTranCab.Fields("IdTipoCompDet").Value = 60 or loRsTranCab.Fields("IdTipoCompDet").Value = 62
					This.Err.SetNew(15,'No se pueden procesar transferencias de prenumerados, Transferencia Nº '+lcTranscerencia)
				Endif 
			Endif 
		Endif 

		*-- Validacion de Fecha Contable
		Local lcsetdateold , ldfechacab
		
		If This.IsOk			
			*-- Valida que el local este activo o inactivo para SGL 
			This.InvocarOtraApp( This.Res, "CIE", "FechaContable", "leer", lnIdbDestino,18)
			If This.IsOk
			** Pablo: estaba comparando date contra char.
				lcsetdateold = Set("Date")			
				Set Date to dmy		&& por las dudas porque no se como está. !! 
				ldfechacab  = Ctod(Substr(Cabecera.Fecha,7,2) + '-' + Substr(Cabecera.Fecha,5,2) + '-' + Substr(Cabecera.Fecha,1,4))
				Set Date to &lcsetdateold
				loRsFecha = This.Res.GetRs("FechaContable")
				If loRsFecha.RecordCount() <> 0
					ldFecha = TTOD(loRsFecha.Fields("Fecha").Value)
					If ldFecha > ldfechacab
						This.Err.SetNew(15,'La Fecha de la interface es menor al ultimo cierre contable de SGL, en la Transferencia Nº '+lcTranscerencia)
					EndIf
				EndIf
				
				*-- FRZ - Luk - 12-09-2002
				If This.IsOk
					Local ldFechaEmi
					ldFechaEmi = loRsTranCab.Fields('FhEmision').Value
					If ldFechaEmi > ldFechaCab
						This.Err.SetNew(15, 'La fecha de la interface es menor a la fecha de la transferencia (' + Alltrim(Dtoc(ldFechaEmi)) + ')')
					EndIf
				EndIf
				*-- FIN FRZ - Luk - 12-09-2002
				
			EndIf
		EndIf
				
		*-- Armado de la Cabecera
		If This.IsOk
			If loRsTranCab.recordCount > 0
				loRsTranCab.MoveFirst()
				DO while Not loRsTranCab.Eof() 
					loRsResTranCab.AddNew()
					loRsResTranCab.Fields("Idb").Value 					= lnIdbDestino
					loRsResTranCab.Fields("IdMov").Value 				= Iif(Isnull(Cabecera.nropr),0,Cabecera.nropr)
					loRsResTranCab.Fields("IdTipoCompDetAsoc").Value	= loRsTranCab.Fields("IdTipoCompDet").Value
					*-- FRZ - Luk - 01-10-2002
					*-- A la fecha de generación le tiene que poner siempre el Date()
					loRsResTranCab.Fields("FhGeneracion").Value			= Date()
					*loRsResTranCab.Fields("FhGeneracion").Value		= Left(Cabecera.Fecha,4) + "-" + Substr(Cabecera.Fecha,5,2) + "-" + Right(Cabecera.Fecha,2)
					*-- FIN FRZ - Luk - 01-10-2002
					loRsResTranCab.Fields("IdbAsoc").Value				= loRsTranCab.Fields("Idb").Value
					loRsResTranCab.Fields("IdMovAsoc").Value			= loRsTranCab.Fields("IdMov").Value
					loRsResTranCab.Fields("Obs").Value					= ''

					*-- FRZ - Luk - 04-10-2002
					*-- Antes, si era "SGP" le ponía el Date() a la fecha
					*-- En realidad, a cualquier sistema le tiene que poner la fecha del telegrama
					*If Alltrim(Cabecera.Audinombre) = "SGP"
					*	loRsResTranCab.Fields("Fecha").Value			= Date()
					*Else
						loRsResTranCab.Fields("Fecha").Value			= Left(Cabecera.Fecha,4) + "-" + Substr(Cabecera.Fecha,5,2) + "-" + Right(Cabecera.Fecha,2)
					*Endif
					*-- FIN FRZ - Luk - 04-10-2002
					
					loRsResTranCab.Fields("Manual").Value				= loRsTranCab.Fields("Manual").Value
					If Isnull(loRsTranCab.Fields("IdMotivoComp").Value)
						loRsResTranCab.Fields("IdTipoCompDet").Value 	= 0
					Else
						loRsResTranCab.Fields("IdTipoCompDet").Value 	= loRsTranCab.Fields("IdMotivoComp").Value
					Endif 
					loRsTranCab.MoveNext()
				EndDo
			EndIf 
		EndIf
		
		*-- Trello 2633 - Matías Caratti - 22/03/2023 - Para unidades logísticas no se valida si se supera
		*-- la cantidad de la trf. Se agrega validación de Pesable y Requiere Pieza.
		
		*-- Obtengo datos de los Artículos de la transferencia
		*-- y verifica que tengan los datos logísticos completos
		If This.IsOk
			loResAux = This.gloBAL.GetResource()
			loResAux.DefaultTableType = 'C'
			loResAux.SetReqFormats('TS.ATT')
			loResAux.SetTableDef('artiscanuxb',,,'artiscanuxb','Id I, Scanning C(20), Uxb I, IdArticulo C(8), Pesable C(1), IngresoPiezas C(1), idtipoArticulo C(1), consignacion C(1)')
			Create Cursor artiscanuxb (Id I, Scanning C(20), Uxb I, IdArticulo C(8), Pesable C(1), IngresoPiezas C(1), idtipoArticulo C(1), consignacion C(1)) 
					
			Select distinct scanning From Detalle Into Cursor ArtiScannings
			loResAux.AddCursor('ArtiScannings')
			If Not loResAux.IsOk
				This.Err.SetFrom(loResAux.Err, loResAux.Err.Value)
			EndIf

			If This.IsOk
				lcXmlScannings = loResAux.Save('ArtiScannings')
			EndIf
					
			If This.IsOk
				This.InvocarOtraApp(loResAux,'MNA','AtributoBusqueda','ListarIdUxbXPdSca',lnIdbDestino,lcXmlScannings,'ArtiScannings')
			EndIf

			If This.IsOk
				*-- Verifica que tengan los datos logísticos completos
				If Reccount('ArtiScannings') # Reccount('artiscanuxb')
					Select scanning from ArtiScannings ;
					Where Alltrim(Scanning) not In (Select Alltrim(scanning) From artiscanuxb) ;
					Into Cursor ScanMal
					lcScanMal = ''
					Scan
						lcScanMal = lcScanMal + Alltrim(Scanning)+', '
					EndScan
					This.Err.SetNew(2,'Datos logísticos incompletos. Los artículos son:' + lcScanMal)
			
		*!*	*!*						USE In ArtiScannings
				EndIf
			EndIf
		EndIf
		
		If Alltrim(Cabecera.audinombre) == 'SLL' and This.IsOk
			Select Alltrim(scanning) as Scanning from artiscanuxb where idtipoarticulo='E' into cursor ArtiUL
		EndIf 
		
		If This.IsOk
			*-- Trello 2633 - Matías Caratti - 30/03/2023 - Para SEGA, no se valida si se supera
			*-- la cantidad de la trf de UL.
			If Alltrim(Cabecera.audinombre) <> 'SLL'
				Select detalle 
				Count To lnCant_Detalle 
				If lnCant_Detalle  > loRsTranDet.recordCount
					This.Err.SetNew(15,"En el detalle recibido tiene mas articulos, que en el detalle de la transferencia Nº "+lcTranscerencia)
				Endif 
			Endif
		EndIf
			
		*-- Armado del Detalle
		If This.IsOk
			If loRsTranDet.RecordCount > 0
				loRsTranDet.MoveFirst()
				DO while Not loRsTranDet.Eof()
					*-- FRZ - Luk - 11-10-2002
					*-- Se eliminó el "If" porque debe agregar siempre en el detalle, aunque
					*-- algunos scannings de la transferencia no vengan en el telegrama
					*If Seek(loRsTranDet.Fields("Scanning").Value,"Detalle")
					
					*!* Jira LS-297 Interfaz CE - Recepcion de Transferencias - Error (marca pesable y marca IngresoPiezas) CARNES 
					*!* 06/11/2023 - Matías Caratti
					Select id, pesable, ingresopiezas from artiscanuxb where id = loRsTranDet.Fields("Id").Value into cursor ArtiAtributosAux

						loRsResTranDet.AddNew
						loRsResTranDet.Fields("Idb").Value 			= lnIdbDestino
						loRsResTranDet.Fields("IdMov").Value 		= Iif(Isnull(Cabecera.nropr),0,Cabecera.nropr)
						loRsResTranDet.Fields("Id").Value 			= loRsTranDet.Fields("Id").Value
						loRsResTranDet.Fields("Idint").Value 		= loRsTranDet.Fields("Idint").Value
						loRsResTranDet.Fields("Scanning").Value 	= loRsTranDet.Fields("Scanning").Value
						loRsResTranDet.Fields("UxB").Value 			= loRsTranDet.Fields("UxB").Value
						loRsResTranDet.Fields("SS").Value 			= loRsTranDet.Fields("SS").Value
						loRsResTranDet.Fields("Cantidad").Value 	= loRsTranDet.Fields("Cantidad").Value
						If Alltrim(Cabecera.audinombre) == 'SGP'
							If Used('ArtiAtributosAux') and ArtiAtributosAux.Pesable == 'S' and ArtiAtributosAux.IngresoPiezas == 'S'
								loRsResTranDet.Fields("Unidades").Value 	= loRsTranDet.Fields("Unidades").Value
							Else 
								loRsResTranDet.Fields("Unidades").Value 	= 0
							Endif
						Else
							loRsResTranDet.Fields("Unidades").Value 	= loRsTranDet.Fields("Unidades").Value
						Endif
						loRsResTranDet.Fields("NumeracionD").Value 	= Null
						loRsResTranDet.Fields("NumeracionH").Value 	= Null
						loRsResTranDet.Fields("Contado").Value 		= 'S'
						
					If Used('ArtiAtributosAux')
						Use in ArtiAtributosAux
					EndIf
					*EndIf
					*-- FIN FRZ - Luk - 11-10-2002
					loRsTranDet.MoveNext()
				Enddo 
			EndIf
		EndIf
		
		
		If This.isOK
			*-- Trello 2633 - Matías Caratti - 30/03/2023 - Para SEGA, no se valida si se supera
			*-- la cantidad de la trf de UL.
			If loRsResTranDet.recordCount = 0 And Cabecera.CCorigen <> 663 And Alltrim(Cabecera.audinombre) <> 'SLL'
				Select Detalle
				Scan 
					If Empty(lcScanning)
						lcScanning = Alltrim(Detalle.Scanning)
					Else
						lcScanning = lcScanning + ", "+Alltrim(Detalle.Scanning)
					EndIf
				EndScan
				This.Err.SetNew(15,'En el detalle recibido tiene articulos que no estan en la transferencia, los scanning Nº; '+lcScanning+" para la Transferencia Nº "+lcTranscerencia)
			EndIf
		EndIf	

		If This.isOK
			*-- Trello 2633 - Matías Caratti - 30/03/2023 - Para SEGA, no se valida si se supera
			*-- la cantidad de la trf de UL.
			lcScanning = ""
			Select Detalle
			Scan 
				If Alltrim(Cabecera.audinombre) == 'SLL'
					Select * from ArtiUL where Scanning == Alltrim(Detalle.Scanning) into cursor auxArtiUL
				Endif
				If Alltrim(Cabecera.audinombre) <> 'SLL' or (Used('auxArtiUL') and Reccount('auxArtiUL')=0)
					loRsTranDet.Filter = " Scanning='" + Detalle.Scanning + "'"
					If loRsTranDet.RecordCount() = 0
						lcScanning = lcScanning + Alltrim(Scanning) + " "
						This.Err.SetNew(15,'En el detalle recibido tiene articulos que no estan en la transferencia,los scanning son '+lcScanning +' para la Transferencia Nº '+lcTranscerencia)
					Endif 
					loRsTranDet.Filter = ''
				EndIf
				If Used('auxArtiUL')
					Use in auxArtiUL
				EndIf 
			Endscan  
		EndIf

		If Used('ArtiUL')
			Use in ArtiUL
		EndIf 

		*-- Datod Para la Recepcion
		If This.IsOk
			Local loResTMP
			loResTMP = This.Global.GetResource()
			loResTMP.ReqFormats = "DS.ADO"
			loResTMP.DefaultTableType = 'R'  
			This.InvocarOtraApp( loResTMP, "MNL", "CC", "LeerxIdb", lnIdbOrigen)
		Endif 

		Set Step On 

		If This.IsOk
			loRsCC 	  = loResTMP.GetRs("CC")					&& Empresa Region del IDB
			loRsCC.MoveFirst
			If loRsCC.Fields("idTipo").Value = "S"
				This.EsSMOrigen  = "S"
			Else
				This.EsSMOrigen  = "N"
			Endif
			If loRsCC.Fields("PD").Value	 = "S"
				This.EsPD =  "S"
			Else
				This.EsPD =  "N"
			Endif 
			LNCCORIGEN = loRsCC.Fields("CC").Value
			loRsCC = Null
			loResTMP.Reset
		EndIf
SET STEP ON
		*--- Obtengo empresa Region para pasar los Articulos a MNA
		If This.isOK
			loResTMP.ReqFormats = "DS.ADO"
			loResTMP.DefaultTableType = 'R'  
			This.InvocarOtraApp( loResTMP, "MNL", "CC", "LeerxIdb", lnIdbDestino)
		EndIf

		If This.IsOk
			loRsCC 	  = loResTMP.GetRs("CC")					&& Empresa Region del IDB
			loRsCC.MoveFirst()
			loRsCC.MoveFirst()
			If loRsCC.Fields("idTipo").Value = "S"
				This.EsSMDestino = "S"
			Else
				This.EsSMDestino = "N"
			Endif 
			If loRsCC.Fields("PD").Value = "S"
				lcDestinoesPD =  "S"
			Else
				lcDestinoesPD =  "N"
			EndIf 
			LNCCDESTINO = loRsCC.Fields("CC").Value
			lcIdTipoDestino = loRsCC.Fields("idTipo").Value
			loRsCC = Null
			loResTMP.Release 
		EndIf		

		*----------------------------------------*
		*- Genero Transferencia por Ajuste		-*
		*- Culaquier duda consultar con Gerardo	-*
		*----------------------------------------*
		
		*-- Trello 2457 - Matías Caratti - 24/11/2022 
			
*!*			If This.IsOk
*!*				*-- desde MNL llamar LeerxIdb para que me traiga el idTipo
*!*				loResAux 	 = This.Global.GetResource()
*!*				This.InvocarOtraApp(loResAux , "MNL", "CC", "LeerxIdb", lnIdbDestino)
*!*				If This.IsOk
*!*					If Used("CC")
*!*						USE In CC
*!*					EndIf
*!*					Create Cursor CC(idb I, CC I, Descrip C(50), idregion I, idempresa I, PD C(1), IdTipo C(1))
*!*					*-- Levanta el Cursor CC
*!*					lcXmlCC = loResAux.Save("CC")
*!*					If Not loResAux.IsOk
*!*						This.Err.SetFrom( loResAux.Err, loResAux.Err.Value)
*!*					EndIf
*!*					If This.IsOk
*!*						With This.Global.GetResource()
*!*							.DefaultTableType = 'C'
*!*							If Not .Load(lcXmlCC)
*!*								This.Err.SetFrom(.Err, .Err.Value)
*!*							EndIf
*!*						EndWith
*!*					EndIf
*!*					Select CC
*!*					Go Top
*!*				EndIf
*!*			EndIf

		 
		If This.IsOk
		
			Select Cabecera
			
			*-- Correcion FRZ Adrian Poplavsky 27/08/02
			*-- Antes decía Cabecera.CCDestino, lo que hacía que no se hiciera la Transf.x Ajuste.
			*-- Trello 2457 - Matias Caratti - 24/11/2022 - Se agregan los CC Sega
			If (Cabecera.CCDestino = 9663 or LNCCDESTINO = 663 or lcIdTipoDestino = 'D') And This.IsOk
				*-- Si el origen de la Recepcion es 663, hago la transf.x ajuste.
				*-- FIN Correcion FRZ Adrian Poplavsky 27/08/02
				loResAjuste = This.Global.GetResource()
				loResAjuste.ReqFormats = "DS.ADO"
				loResAjuste.DefaultTableType = 'R'  			
			
				*- Invoco al Nuevo Completo
				With This.CrearNuevaEnt('TransferAjuste',loResAjuste)
					.NuevoCompletoSC()
					If not .IsOk
						This.Err.SetFrom(.Err)
					EndIf
				EndWith
				Create Cursor MovimientosDet (IdbI I,IdbAsoc I,Fecha D,Id I,Scanning c(20),UxB I,IdStockD I,IdStockH I,Idb I, IdTipoCompDet I, IdMov I,Cantidad n(15,3), Unidades n(15,3),CostoRep Y,IdMotivoComp I NUll,Prefijo I,NroComprobante I NUll,SS I,Motivo C(1))
				Create Cursor Datos (Descrip3 C(3), Pais C(3), InterCompany L, PDOrigen C(1), IdTipoCompDet I, IdPass I, UsaContainer L, EsPocket L)

				Local loRsTrfProv, loRSVal, loRSVALVAR, loRsTRF
				
				If This.IsOk
					loRsTRF  		= loResAjuste.GetRs("TransferAjuste")
					* OJO
					*Agregue esto para valorizacion de la interface
					loRSVal 		= loResAjuste.GetRs("TransferVal")
					loRSVALVAR		= loResAjuste.GetRs("TransferValVar")
					loRsTrfProv		= loResAjuste.GetRs('TransferDetProv')
				EndIf



				*-- Rs de Datos
				Local lcIdPais
				lcIdPais = Cabecera.idPais
				Insert Into Datos (Descrip3, Pais, Intercompany, PdOrigen, idtipocompdet, idpass);
				Values ("",lcIdPais,.f.,lcDestinoesPD,83,0)
				
				
				Set Step On
				
				
				*-- MovimientosDet 
				Select MovimientosDet
				If loRsTranDet.recordCount > 0
					Local lcMsgRecExcedeTransf
					lcMsgRecExcedeTransf = ''
					loRsTranDet.MoveFirst
					DO while Not loRsTranDet.Eof() 
						Append Blank
						*-- Trello 2633 - Matías Caratti - 22/03/2023 - Para SEGA, para unidades logísticas no se valida si se supera
						*-- la cantidad de la trf. y Se agrega validación de marca Req. Pieza y Pesable
						If Alltrim(Cabecera.audinombre) == 'SLL'
							If Used('artiscanuxb')
								Select * from artiscanuxb a where Alltrim(a.scanning) = Alltrim(loRsTranDet.Fields("Scanning").Value) into cursor artiscanuxbaux
							EndIf
							Select MovimientosDet
							Replace idbi 				With  lnIdbDestino
							Replace fecha 				With  Ctod(Right(Cabecera.Fecha,2)+ "/" + Substr(Cabecera.Fecha,5,2) + "/" + Left(Cabecera.Fecha,4))
							Replace Id 					With  loRsTranDet.Fields("Id").Value
							Replace Scanning 			With  loRsTranDet.Fields("Scanning").Value
							Replace UxB 				With  loRsTranDet.Fields("UxB").Value
							Replace idstockD 			With  1
							Replace idstockH 			With  7
							Replace idb 				With  lnIdbDestino
							Replace idtipocompdet 		With  83
							If Seek(loRsTranDet.Fields("Scanning").Value,"Detalle")
								If artiscanuxbaux.pesable == 'S' 
									Replace Cantidad 		With  loRsTranDet.Fields("Cantidad").Value - Detalle.Unidades
									If artiscanuxbaux.ingresoPiezas == 'S'
										Replace Unidades	With  loRsTranDet.Fields("Unidades").Value - Detalle.Cantidad
									Else
										Replace Unidades 	With  0
									EndIf
								Else
									Replace Cantidad	With  loRsTranDet.Fields("Cantidad").Value - Detalle.Cantidad
									Replace Unidades	With  0
								endif
								
								
								If Used('artiscanuxbaux') and artiscanuxbaux.idtipoarticulo <> 'E'
								*-- Si se quiere recibir más de lo que marca la transferencia, preparo el mensaje de error.
									If artiscanuxbaux.pesable == 'S'
										If (loRsTranDet.Fields("Cantidad").Value - Detalle.Unidades) < 0
											lcMsgRecExcedeTransf = lcMsgRecExcedeTransf + "Scanning:"+loRsTranDet.Fields("Scanning").Value + Chr(13)
										EndIf
									else
										If (loRsTranDet.Fields("Cantidad").Value - Detalle.Cantidad) < 0
											lcMsgRecExcedeTransf = lcMsgRecExcedeTransf + "Scanning:"+loRsTranDet.Fields("Scanning").Value + Chr(13)
										EndIf
									endif
								Endif
								
								IF (loRsTranDet.Fields("Unidades").Value) > 0
									If artiscanuxbaux.ingresoPiezas == 'S'
										IF (loRsTranDet.Fields("Unidades").Value - Detalle.Cantidad) < 0
											lcMsgRecExcedeTransf = lcMsgRecExcedeTransf + "Scanning:"+loRsTranDet.Fields("Scanning").Value + Chr(13)
										ENDIF 
									else
										IF (loRsTranDet.Fields("Unidades").Value - Detalle.Unidades) < 0
											lcMsgRecExcedeTransf = lcMsgRecExcedeTransf + "Scanning:"+loRsTranDet.Fields("Scanning").Value + Chr(13)
										ENDIF 
									endif
								ENDIF
							Else
								If artiscanuxbaux.pesable == 'S' 
									Replace Cantidad 		With  loRsTranDet.Fields("Cantidad").Value							
									If artiscanuxbaux.ingresoPiezas == 'S'
										Replace Unidades 		With  loRsTranDet.Fields("Unidades").Value
									Else
										Replace Unidades		With  0
									EndIf
								Else
									Replace Cantidad		With  loRsTranDet.Fields("Cantidad").Value
									Replace Unidades		With  0
								endif
							EndIf
							Replace costorep 			With  0
							Replace SS 					With  loRsTranDet.Fields("SS").Value
							Replace motivo 				With  'G'
							If Used('artiscanuxbaux')
								Use in artiscanuxbaux
							endif
						Else
							*!* Jira LS-297 Interfaz CE - Recepcion de Transferencias - Error (marca pesable y marca IngresoPiezas) CARNES 
							*!* 06/11/2023 - Matías Caratti
							If Used('artiscanuxb')
								Select * from artiscanuxb a where Alltrim(a.scanning) = Alltrim(loRsTranDet.Fields("Scanning").Value) into cursor artiscanuxbaux
							EndIf
							Select MovimientosDet
							Replace idbi 				With  lnIdbDestino
							Replace fecha 				With  Ctod(Right(Cabecera.Fecha,2)+ "/" + Substr(Cabecera.Fecha,5,2) + "/" + Left(Cabecera.Fecha,4))
							Replace Id 					With  loRsTranDet.Fields("Id").Value
							Replace Scanning 			With  loRsTranDet.Fields("Scanning").Value
							Replace UxB 				With  loRsTranDet.Fields("UxB").Value
							Replace idstockD 			With  1
							Replace idstockH 			With  7
							Replace idb 				With  lnIdbDestino
							Replace idtipocompdet 		With  83
							If Seek(loRsTranDet.Fields("Scanning").Value,"Detalle")
								Replace Cantidad 		With  loRsTranDet.Fields("Cantidad").Value - Detalle.Cantidad
								*!* Se pone esta validación, para discriminar arts con Ingreso Piezas.
								IF loRsTranDet.Fields("Unidades").Value > 0 and Used('artiscanuxbaux') and artiscanuxbaux.pesable == 'S' and artiscanuxbaux.ingresopiezas == 'S'
									Replace Unidades 		With  loRsTranDet.Fields("Unidades").Value - Detalle.Unidades
								ELSE
									Replace Unidades With 0
								EndIf
								
								
								*-- Correcion FRZ Adrian Poplavsky 27/08/02
								*-- Si se quiere recibir más de lo que marca la transferencia, preparo el mensaje de error.
								If (loRsTranDet.Fields("Cantidad").Value - Detalle.Cantidad) < 0&& or loRsTranDet.Fields("Unidades").Value - Detalle.Unidades) < 0
									lcMsgRecExcedeTransf = lcMsgRecExcedeTransf + "Scanning:"+loRsTranDet.Fields("Scanning").Value + Chr(13)
								EndIf
								
								*-- FIN Correcion FRZ Adrian Poplavsky 27/08/02
								*!* Trello 1822: Para el ajuste de Planta de Carnes, se estaba validando hasta las unidades sin tener en consideracion los arts que requieren piezas.
								*!* 			Para ello se valida aquellos que tengan unidades positivas en la TRF.
								IF (loRsTranDet.Fields("Unidades").Value) > 0
									IF (loRsTranDet.Fields("Unidades").Value - Detalle.Unidades) < 0
										lcMsgRecExcedeTransf = lcMsgRecExcedeTransf + "Scanning:"+loRsTranDet.Fields("Scanning").Value + Chr(13)
									ENDIF 
								EndIf
								
								
							Else
								Replace Cantidad 		With  loRsTranDet.Fields("Cantidad").Value
								*!* Jira LS-297 Interfaz CE - Recepcion de Transferencias - Error (marca pesable y marca IngresoPiezas) CARNES 
								*!* 06/11/2023 - Matías Caratti
								If Used('artiscanuxbaux') and artiscanuxbaux.Pesable == 'S' and artiscanuxbaux.IngresoPiezas == 'S'
									Replace Unidades 		With  loRsTranDet.Fields("Unidades").Value
								Else
									Replace Unidades 		With  0
								EndIf
							Endif 
							Replace costorep 			With  0
							Replace SS 					With  loRsTranDet.Fields("SS").Value
							Replace motivo 				With  'G'
							
							If Used('artiscanuxbaux')
								Use in artiscanuxbaux
							EndIf
						EndIf 
						loRsTranDet.MoveNext()
					Enddo 
				EndIf

				*-- Correcion FRZ Adrian Poplavsky 27/08/02
				*-- Si no está vacío el Mensaje, es porque hay algunos artículos
				*-- que quieren recepcionar más de lo que tiene la transferencia... 
				*-- Seteo el error.
				If !Empty(lcMsgRecExcedeTransf)
					This.Err.SetNew(17,"Hay artículos cuyas cantidades a recepcionar exceden las cantidades de la transferencia Origen Nº "+lcTranscerencia+;
													"(idb "+Alltrim(Str(lnIdbDestino))+")"+Chr(13)+lcMsgRecExcedeTransf)
				EndIf
				*-- FIN Correcion FRZ Adrian Poplavsky 27/08/02
				
							
				If This.IsOk
					Select MovimientosDet
					&& Delete For unidades = 0 And Cantidad = 0 
					*-- Se ajustan solo los kilos y no las piezas.
					Delete For Cantidad = 0 
					Count To lcCantidad 
					If lcCantidad  = 0
						This.SinAjuste = .T.
					Endif 
					
					If This.SinAjuste = .f. 
						Select * from Movimientosdet Into Cursor TransferArti ReadWrite
						If This.IsOk
							lcNumCaiFh = This.InvocarOtraApp(, "MNL", "CCImp", "ValidarVigencia", lnIdbDestino, 83,'A',Date())
							If This.IsOk
								lnNumCai = Val(Substr(lcNumCaiFh, 1, At('*',lcNumCaiFh)-1))
								lcFhHastaCAI = Ctod(Substr(lcNumCaiFh, At('*',lcNumCaiFh)+1))
							Else
								This.Err.SetNew(15,"No tiene C.A.I. vigente para generar la Transferencia por Ajuste.(idb "+Alltrim(Str(lnIdbDestino))+") Para la Transferencia Origen Nº "+lcTranscerencia)
							Endif 
						EndIf

						*-- Leer el prefijo Legal
						If This.IsOk
							lcPrefijo = This.InvocarOtraApp( , "MNO", "Comprobante", "ObtenerPrefijoIMP", cabecera.idpais,lnIdbDestino,'N', 'N')
						EndIf
						*-- Armado del Cabecera de la TRF por Ajuste

						If This.IsOk
							If loRsTRF.recordCount = 0
								loRsTRF.AddNew
							EndIf
							loRsTRF.Fields("Idb").Value					= lnIdbDestino
							loRsTRF.Fields("IdTipoCompDet").Value		= 83
							loRsTRF.Fields("Prefijo").Value				= Int(Val(lcPrefijo))
							loRsTRF.Fields("IdbH").Value				= lnIdborigen
							loRsTRF.Fields("IdbHScc").Value				= Null
							loRsTRF.Fields("FhGeneracion").Value		= Date()

							*-- FRZ - Luk - 04-10-2002
							*-- Antes ponía en Date() en la Fecha de Emisión de la
							*-- transferencia por ajuste, pero debe poner la fecha de la recep.
							loRsTRF.Fields("FhEmision").Value			= Left(Cabecera.Fecha,4) + "-" + Substr(Cabecera.Fecha,5,2) + "-" + Right(Cabecera.Fecha,2)
							*loRsTRF.Fields("FhEmision").Value			= Date()
							*-- FIN FRZ - Luk - 04-10-2002

							loRsTRF.Fields("IdCuenta").Value			= Null
							loRsTRF.Fields("IdMotivoComp").Value		= Null
							loRsTRF.Fields("Estado").Value				= 'E'
							loRsTRF.Fields("Manual").Value				= 'S' 	 
							loRsTRF.Fields("IdbAsoc").Value				= lnIdbDestino 
							loRsTRF.Fields("IdMovAsoc").Value			= This.idinterno
							loRsTRF.Fields("IdTipoCompDetAsoc").Value	= 56
							loRsTRF.Fields("Cai").Value					= lnNumCai
							loRsTRF.Fields("FhHastaCai").Value			= lcFhHastaCAI
							loRsTRF.Fields("IdMovReemplazo").Value		= Null
						Endif 
										
						If This.IsOk
							*-- Armado del Detalle de la TRF por Ajuste
							lnPrefijo = ""
							LnNrocomp = ""
							This.Res.ReqFormats = "DS.ADO"
							This.Res.DefaultTableType = 'R'  			
							This.Res.AddRs(loRsTRF,'TransferAjuste')
							This.Res.AddRs(loRSVal,'TransferVal')
							This.Res.AddRs(loRSVALVAR,'TransferValVar')
							This.Res.AddRs(loRsTrfProv,'TransferDetProv')
					
							This.Res.DefaultTableType = 'C'  
							This.Res.AddCursor('TransferArti')
							This.Res.AddCursor('Movimientosdet')				
							This.Res.AddCursor('Datos')

							This.Res.ReqFormats = "DS.ADO"
							This.Res.DefaultTableType = 'R'  			
						Endif 
					Endif 
				Endif 			
			EndIf
		EndIf
								
		If This.IsOk
			This.Res.ReqFormats = "DS.ADO"
			This.Res.DefaultTableType = 'R'  

			Select Cabecera
*-- Correcion FRZ Adrian Poplavsky 27/08/02
*-- Antes decía Cabecera.CCDestino, lo que hacía que no se hiciera la Transf.x Ajuste.
*-- Trello 2457 - Matías Caratti - 24/11/2022 - Se agregan los CC Sega.
			
			If (Cabecera.CCDestino = 9663 or LNCCDESTINO = 663 or lcIdTipoDestino = 'D') And This.SinAjuste = .F.
				*-- Si el origen de la Recepcion es 663, hago la transf.x ajuste.
*-- FIN Correcion FRZ Adrian Poplavsky 27/08/02
				LcRTRAXML = This.Res.Save('RecTransferencia,RecTraDet,Transfer,RecTransferenciaVal,RecTransferenciaValVar,TransferAjuste,MovimientosDet,TransferVal,TransferValVar,TransferArti,Datos,TransferDetProv')
				* OJO comente esta linea para valorizacion
*				LcRTRAXML = This.Res.Save('RecTransferencia,RecTraDet,Transfer,RecTransferenciaVal,RecTransferenciaValVar,TransferAjuste,MovimientosDet,Datos')
				lnEstado  = "J"
				Select datos
				Use
				Store Null To loRsTRF,loRsArtic,loRsDatos,loRsMov,loRSVal,loRSVALVAR
			Else
				LcRTRAXML = This.Res.Save('RecTransferencia,RecTraDet,Transfer,RecTransferenciaVal,RecTransferenciaValVar')
				lnEstado  = "C"				
			EndIf 
			This.Res.Reset
			LnidCC	  = .F.
			lnTrans	  =  0
			lnPrefijo =  0
			lcAdmin	  = .F.
			lcIdbD	  = .F.
			lcidpais  = Cabecera.IdPais
			This.EsInterface = .T.
			lcResult= This.Recepcionar(LcRTRAXML,LnidCC,This.EsSMOrigen,lnEstado,This.EsSMDestino,This.EsPD,lnTrans,lnPrefijo,lcIdbD,lcAdmin,lcidpais )
		EndIf
		If Not This.IsOk
			If This.Err.Value > 17
				This.Err.SetNew(-1, This.Err.Msg)
			Endif 
		EndIf
		Return Iif(This.IsOk,lcResult,Null)
	EndFunc

	*=====================================================================================================================================================================================
	Function Existe( lnIdb,lnIdMov)
	*=====================================================================================================================================================================================													
	* Devuelve una entidad existente (UN registro)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loRs, lcIdb, LCRESULTADO
		
		With This.Global.GetCmd( This.DataServer, This.PrefijoSp)
			If not .Execute("Existe", lnIdb,lnIdMov)
				This.Err.SetFrom( .Err, .Err.Value)
			EndIf
			If This.IsOk 
				lcResultado = .AdoCmd.Parameters("@cValorRetorno").Value
			EndIf
		EndWith

		Return Iif(This.IsOk,lcResultado,Null)
	EndFunc
	
	Function UsarAsientosSAP(tcCampo)
	*-- Utilizado para determinar si se hacen asientos SAP o no.
	*-- lcCampo: Contendrá el valor que corresponde al campo de 
	*-- la tabla por el cuál comparar la fecha(FECHAASIENTOSSAP).
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - 
		Local llRetorno
		
		If This.RecepcionMasiva
			If IsNull(This.FechaContable)
				llRetorno = .F.
			Else
				llRetorno = (This.FechaContable > FECHAASIENTOSSAP)
			EndIf
		else		
			With this.Res.GetRS(this.NomEntidad)
				If IsNull(.Fields(tcCampo).Value)
					llRetorno = .F.
				Else
					llRetorno = (.Fields(tcCampo).Value > FECHAASIENTOSSAP)
				EndIf
			EndWith
		EndIf 
		
		*--Indico que se utilizará la Cola de Btk2004. Pedido para Asientos SAP.
		This.UsarBts2004 = llRetorno
		
		Return llRetorno
	EndFunc

	*===================================================================
	*-- Para Facturacion
	*===================================================================
	Function i_TraerValorizacionxFac(tcXMLMov, tcTAGMov,  tnIdEmpresa, tnIdRegion)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		* Para Facturacion
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		With This.CrearSubEnt('RecTransferenciaVal')  && crea subentidad, le asocia Res, etc
			If Not .TraerTotalxArt(tcXMLMov, tcTAGMov, tnIdEmpresa, tnIdRegion)
				This.Err.SetFrom( .Err, .Err.Value )
			EndIf
			If Not .TraerTotal(tcXMLMov, tcTAGMov,  tnIdEmpresa, tnIdRegion)
				This.Err.SetFrom( .Err, .Err.Value )
			EndIf
			If Not .TraerTotalValVar(tcXMLMov, tcTAGMov,  tnIdEmpresa, tnIdRegion)
				This.Err.SetFrom( .Err, .Err.Value )
			EndIf
		EndWith
		Return Iif(This.IsOk, This.Res.Save(), Null)
	EndFunc
	
	*=======================================================================
	Function i_RPTListarEnvVal(lxCC,lxTagCC,lxArt,lxTagArt,ldDesde,ldHasta)
	*=======================================================================
	* Para Reportes, retorna un xml
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx( "RPTListarEnvVal", lxCC,lxTagCC,lxArt,lxTagArt,ldDesde,ldHasta)
			Return This.Res.Save()
		EndIf
		Return .Null.
	EndFunc
	*=======================================================================
	Function PrepararCtaCteComodato(tnIdEmpresa, tnIdRegion)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		* Prepara la Cuenta Corriente de artículos comodato para el PostInsertar
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		
		*-- Verifica si en la recepción existen artículos en comodato y retorna
		*-- dentro de This.Res el xml necesario para insertar los movimientos en 
		*-- la cta. cte. comodato
		With This.CrearNuevaent("CtaCteComodatoMovi", This.Res)
			.PrepararArtiComodatoRTR(This.IdTemp, tnIdEmpresa, tnIdRegion)
			If not .IsOk
				This.Err.SetFrom( .Err)
			EndIf
		EndWith
				
		Return This.IsOk
	ENDFUNC
	
	*====================================================================================
	Function i_ActualizarXML(tcXMLMov, tcTAGMov, lcFacturado)
	* Para Facturacion - Actualiza el campo Facturado y Recepcion de TRF
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - 
			RETURN This.ActualizarXML(tcXMLMov, tcTAGMov, lcFacturado)
	
	EndFunc
	
	*====================================================================================
	Function ActualizarXML(tcXMLMov, tcTAGMov, lcFacturado)
	* Para Facturacion - Actualiza el campo Facturado y Recepcion de TRF
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - 
		This.ProcEjecutar("ActualizarXML", tcXMLMov, tcTAGMov, lcFacturado)
		Return Iif(This.IsOk, '', Null)
	EndFunc
	*====================================================================================
	Function i_ListarAFacturarxFhEmis(tdFhImpCont)
	* Para Facturacion - Lista todas las RTR que están para facturar 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - 
		If This.ProcListar("ListarAFacturarxFhEmis", tdFhImpCont)
			Return This.Res.Save()
		EndIf 
		Return .Null.
	EndFunc
	*===================================================================================
	Function i_ListarArtVenc(tcXMLMov, tcTAGMov)
	* Para Facturacion - Lista todas las RTR que están para facturar 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - 
		If This.ProcListar("ListarArtVenc", tcXMLMov, tcTAGMov)
			Return This.Res.Save()
		EndIf 
		Return .Null.
	EndFunc
	*===================================================================================
	Function CompletarDatosAsientosXSAP()
	* Completa datos de asientos requeridos por SAP.
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lnIdMov, lcTexto, lcLetra, lcCadena, lnPos, lcEsInter, lnIdMovOriginal, loResDet
		

		lcCadena  = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ' && Se predefinen todas las letras posibles a utilizar
		lnPos     = 1 && Acumula el valor de cada vuelta en la iteración del bucle
		lcEsInter = '' && Es utlizado como bandera para diferenciar si el movimiento es 
					   && INTERCO o INTERAREA. Si es así toma el valor 'S', sino es 'N'.

		*-- Si No es una recepción masiva obtiene el RS de la entidad 
		*-- junto con otros datos que se insertan en la cabecera del/los asientos.
		If !This.RecepcionMasiva	
			*-- Lee cabecera
			With This.Res.GetRS(This.NomEntidad)
				If .recordcount # 0
					.moveFirst()
					lnIdMov    = .fields("IdMov").value
					lcEsInter  = .fields("Interco").value 
				Else
					this.Err.SetNew(144, "No se encontraron registros de cabecera de Transferencias.")
				EndIf
			EndWith
			
			If This.IsOk
				With This.Res.GetRS("ASCAsientoCAB")
					If .recordcount # 0
						.moveFirst()
						DO while !.eof 
							&& Si el mov. es INTERCO o INTERAREA busca y asigna la siguiente letra acorde con la
							&& posición en la que están en 'lcCadena', luego la inserta al final del texto
							lcLetra = Iif(lcEsInter = 'S',Alltrim(Substr(lcCadena,lnPos,1)), '')
							lcTexto = .fields("Texto").value
							.fields("IdMov").value = lnIdMov 

							If Val(Substr(lcTexto,1,3)) = 0
								.fields("Texto").value = Alltrim(lcTexto)							
							Else
								.fields("Texto").value = Alltrim(lcTexto) + '-' + Padl(Alltrim(Str(lnIdMov)),8,'0') + 'SGC3' + lcLetra	
							EndIf 
							.moveNext()
							lnPos = lnPos + 1
						EndDo 
						.UpdateBatch()
					Else
						this.Err.SetNew(144, "No se encontraron registros de cabecera de Asientos.")
					EndIf
				EndWith
			EndIf

			If This.IsOk

				With This.Res.GetRS("ASCAsientoDET")
					If .recordcount # 0
						.moveFirst()
						DO While !.eof
							lcTexto = .fields("Asignacion").value
							If Val(Substr(lcTexto,1,3)) = 0
								.fields("Asignacion").value = Alltrim(lcTexto)
							else
								.fields("Asignacion").value = Alltrim(lcTexto) + '-' +Padl(Alltrim(Str(lnIdMov)),8,'0')					
							EndIf 
							.moveNext()
						EndDo
						.UpdateBatch()
						.moveFirst()
					Else
						this.Err.SetNew(145, "No se encontraron registros de detalle de Asientos.")
					EndIf
				EndWith
			EndIf			

		Else	
			****************** Transferencias y Recepciones Masivas  ***************************
			&& Se recupera el detalle y se busca si alguno de los asientos es INTERCOMPANY, 
			&& si es así entonces se habilita el flag con 'S' para insertarle la letra al final.
			If This.IsOk
				With This.Res.GetRS("ASCAsientoDET")
					If .recordcount # 0
						.moveFirst()
						DO While !.eof
							If .fields("Asiento").value = "INTERCOMPANY"
								lcEsInter = 'S'
							EndIf 
							.MoveNext()
						EndDo 		
					EndIf 
				EndWith 
			EndIf 					
			If This.IsOk
				With This.Res.GetRS("ASCAsientoCAB")
					If .recordcount # 0
						.moveFirst()
						loResDet = This.Res.GetRS("ASCAsientoDET")
							If loResDet.recordcount # 0
								loResDet.moveFirst()
							Else
								this.Err.SetNew(144, "No se encontraron registros de cabecera de Asientos.")							
							EndIf 
						lnIdMovOriginal = .fields("IdMov").value
						DO while !.eof 
							&& Si el mov. es INTERCO o INTERAREA busca y asigna la siguiente letra acorde con la
							&& posición en la que están en 'lcCadena', luego la inserta al final del texto
							lcLetra = Iif(lcEsInter = 'S',Alltrim(Substr(lcCadena,lnPos,1)), '')
							lcTexto = .fields("Texto").value
							lnIdMov = .fields("IdMov").value
							If Val(Substr(lcTexto,1,3)) = 0
								.fields("Texto").value = Alltrim(lcTexto)							
							Else
								.fields("Texto").value = Alltrim(lcTexto) + '-' + Padl(Alltrim(Str(lnIdMov)),8,'0') + 'SGC3' + lcLetra	
							EndIf 

							*-- Se trabaja sobre el Detalle del Asiento filtrando por el nro. de asiento
							*-- de esta forma se insertan los datos requeridos en el detalle pero dentro
							*-- del mismo ciclo en el que se está recorriendo la cabecera.
							loResDet.Filter = 'NroAsiento = ' + Alltrim(Str(.fields("NroAsiento").value))
								DO While !loResDet.eof
									lcTexto = loResDet.fields("Asignacion").value
										If Val(Substr(lcTexto,1,3)) = 0
											loResDet.fields("Asignacion").value = Alltrim(lcTexto)
										else
											loResDet.fields("Asignacion").value = Alltrim(lcTexto) + '-' +Padl(Alltrim(Str(lnIdMov)),8,'0')					
										EndIf 
									loResDet.moveNext()
								EndDo
							loResDet.UpdateBatch()								
							loResDet.Filter = ''
							
							lnPos = lnPos + 1	
							.moveNext()		
							If !.eof															
								If lnPos > 2 and lnIdMovOriginal # .fields("IdMov").value
									lnPos = 1
								EndIf 		
							EndIf 
						EndDo 
						.UpdateBatch()
					Else
						this.Err.SetNew(144, "No se encontraron registros de cabecera de Asientos.")
					EndIf
				EndWith
			EndIf
		EndIf 
		
		loResDet = Null
		
		Return This.IsOk				
	EndFunc
	*===================================================================================
	Function i_EnviarDatosReclamo(lnIdb, lnIdMov)
	* Trello 2523 - MCaratti - 03/02/2023 - Envia el Idb e IdMov de la Transf x Ajuste
	* a la API de Reclamos, y devuelve un número de reclamo.
		Local lcUrl, lcRutaFinal, lcRutaFinalParametro
		
		this.DataServer = 'GEN'
		this.PrefijoSP = 'GenParam_'
		lcUrl = this.ProcEjecutarRet('ObtenerUrl',31)

		* Obtencion API Key desde INI
		With Createobject("wwApi")
			lcApiKey = .GetProfileString( This.Global.PathIni, "APIKEYS", "ApiKeyReclamos")
		EndWith

		* Preparamos Headers: Se crea un array de string de dimensión n,2
		* en este caso enviaremos dos headers así que es de dimensión 2,2

		Dimension loHeaders[2,2] AS String

		* Establecemos los headers siendo la posición n,1 la clave y n,2 el valor
		loHeaders[1,1] = 'sgc-origen'
		loHeaders[1,2] = 'sgc_sgl'
		loHeaders[2,1] = 'sgc-api-key'
		loHeaders[2,2] = lcApiKey
		
		lcResp = ''
		IF !ISNULL(lcUrl)
			lcRutafinal=lcUrl+'Reclamos/generar_reclamo_fox?'			
			IF !ISNULL(lcRutafinal)
				lcRutaFinalParametro=lcRutafinal+'idb='+Alltrim(Str(lnIdb))+'&idMov='+Alltrim(Str(lnIdMov))
			EndIf	
			* Se envia la request a la API de Reclamos
			IF !ISNULL(lcRutaFinalParametro)
				lcResp = This.HTTPRequest(lcRutaFinalParametro, 'POST', @loHeaders, .F.)				
			EndIf
		ENDIF
		
		* Si el response no devolvió códigos de error, entonces This.IsOk será true
		*!* Jira LS-253 - SGL- TXA- Modificar Carteles Generación de Reclamos. - 02/10/2023 - Matías Caratti
		If This.isOk
			RETURN lcResp
		ELSE
			This.err.reset()
			Return '-2'
		ENDIF
	EndFunc
	*===================================================================================	
	Function i_PAUCerrarTrfXAjuste(lcParam)
		*!* Jira LS-205 Proceso Automático - SGL/Reclamos - Cierre de Transferencia por Ajuste - Fecha 15-09-2023 - Matías Caratti
		*!* Se agrega lcParam para que no de error (no hace nada)
		
		*!* IdbO = Idb Origen de la TRF Original
		*!* IdbD = Idb Destino de la TRF Original
		*!* IdMovTxA = IdMov de la TRF por Ajuste
		*!* IdMovTRFO = IdMov de la TRF Original
		loResTRF = this.Global.GetResource()
		loResTRF.SetReqFormats('TS.ATT')
		loResTRF.DefaultTableType = 'C'
		loResTRF.SetTableDef(0,,,'TRFxAjusteACerrar','IdbO I, IdbD I, IdMovTxA I, IdMovTRFO I, IdEmpresaD I, IdRegionD I, EmpresaDescD C(30), RegionDescD C(30)')
		
		this.res.reset()
		this.res.SetReqFormats('TS.ATT')
		this.res.DefaultTableType = 'C'

		*!* Obtengo las TRF x Ajuste que hay que cerrar.
		If This.ProcListarEx("ObtenerTRFaCerrar")
			lcXml = This.Res.Save()
		Else
			lcXml = null
			This.Err.SetNew(-1,'Ocurrió un error al intentar obtener las transferencias por ajuste a cerrar.')
		EndIf
		
		If This.isok
		
			loResTRF.load(lcXml)
			this.res.reset()
			loResTRF.reset()
													 
			If Reccount('TRFxAjusteACerrar') > 0
				Select TRFxAjusteACerrar 
				Scan
					
					*!* Creo los cursores necesarios para el proceso de cerrar la TRF x Ajuste
					Create Cursor RecTransferencia(Idb I, IdMov I, IdTipoCompDet I, Fecha DateTime, FhGeneracion DateTime, IdbAsoc I, IdMovAsoc I, IdTipoCompDetAsoc I,;
													Manual C(1) NULL, Obs C(254) NULL, Ts C(24) NULL, Interco C(1) NULL, Facturado C(1) NULL)
													
					Create Cursor RecTraDet(Idb I, IdMov I, Id I, Scanning C(20), UxB I, Cantidad N(16,3), Unidades N(16,3) NULL, NumeracionD I null,;
											NumeracionH I null, Contado C(1), TS C(24) NULL, SS I, idint I,IdArticulo C(8) NULL, Vence C(1), fhVencimiento DateTime NULL)
					
					Create Cursor Transfer(Idb I, IdMov I, IdTipoCompDet I, Prefijo I NULL, NroTransferencia I NULL, idbh I, IdbHScc I NULL, FhGeneracion DateTime, FhEmision DateTime NULL,;
											Idcuenta I NULL, Estado c(1), Manual C(1) NULL, idbasoc I NULL, IdTipoCompDetAsoc I NULL, IdMovAsoc I NULL, CAI N(19,0) NULL, FhHastaCai DateTime NULL,;
											IdMovReemplazo I NULL, IdMotivoComp I NULL, Ts C(24) NULL, interco c(1) NULL, Facturado C(1) NULL, obs C(254) NULL)
					
					Create Cursor TransferArti(Idb I, IdMov I, Id I, IdInt I, Scanning C(20), UxB I, SS I, Cantidad N(15,3), Unidades N(16,3),; 
												CantReal N(16,3), UnidReal N(16,3), CantidadAjustada N(16,3), UnidadesAjustada N(16,3), ;
												NumeracionD I, NumeracionH I, Estado C(1), Ts C(24))
					
					Create Cursor RecTransferenciaVal(Idb I,IdMov I, Id I, IdInt I, Total Y, CBruto Y, CPrecio Y, Rec Y, RecFin Y, OtrosGastos Y, IvaExento Y, ImpInt Y,;
													 ivafacturado Y NULL, cpreciosimp Y NULL, Scanning C(20) NULL, UxB I NULL, TS C(24) NULL)
					
					Create Cursor RecTransferenciaValVar(Idb I,IdMov I, Id I, IdInt I, IdConcepto I, ImporteBase Y, porcdto N(7,2) NULL,;
															Scanning C(20) NULL, UxB I NULL)
					
					loResAux = This.Global.GetResource()
					loResAux.ReqFormats = 'TS.ATT'
					loResAux.DefaultTableType = 'C'
					loResAux.Reset()
					
					*!* Traigo los datos para llenar los cursores
					This.InvocarOtraApp(loResAux,"SGL","RecTransferencia","NuevoCompleto",TRFxAjusteACerrar.IdbO, TRFxAjusteACerrar.IdbD, TRFxAjusteACerrar.IdMovTxA, 'S', TRFxAjusteACerrar.IdbO, TRFxAjusteACerrar.IdMovTRFO)
					If !This.IsOk
						Exit
					EndIf
					
					If Reccount('TransferArti') > 0
						
						Select RecTransferencia
						=CursorSetProp("Buffering",5)
						
						Select RecTraDet
						=CursorSetProp("Buffering",5)
						
						Select RecTransferenciaVal
						=CursorSetProp("Buffering",5)
						
						Select RecTransferenciaValVar
						=CursorSetProp("Buffering",5)
						
						Select TransferArti
						=CursorSetProp("Buffering",1)
						Scan
							If 	CantidadAjustada  < 0	
								Replace CantidadAjustada  With CantidadAjustada *-1
							Endif
							If 	UnidadesAjustada < 0	
								Replace UnidadesAjustada With UnidadesAjustada  *-1 
							EndIf
							
							Insert Into RecTradet ;
								(idb,idmov) ;
									values (TRFxAjusteACerrar.idbD,0)
						EndScan
						
						Select Idb,IdMov,Id,IdInt,Estado,Ts from TransferArti Where estado <> "P" Into Cursor ActEstados
						
						loResRecep = This.Global.GetResource()
						
						loResRecep.Reset 
						loResRecep.ReqFormats = 'TS.ATT'
						loResRecep.DefaultTableType = 'C'
						loResRecep.Addcursor("ActEstados")
						*-- Estado a Cambiar
						lcEstaXml= loResRecep.Save()
						
						*--PD virtual
						lcPDVirtual = This.InvocarOtraApp(, "MNL", "CC",'TraerPDVirtual', rectransferencia.idb)
						If !This.IsOk
							This.Err.SetNew(-1,'Error al intentar recuperar los datos del PD virtual.')
							Exit
						EndIf
						If(Val(lcPDVirtual) <> 0)
							replace rectransferencia.idb with Int(Val(lcPDVirtual))
						EndIf
						*-*-*-*-
						
						Select RECTRADET
						Delete All
						Select TransferArti
						Scan For Estado = "A"
							Scatter memvar memo
							m.cantidad= TransferArti.CantReal
							m.Unidades= TransferArti.UnidReal
							m.contado = "S"
							m.idb 	  = rectransferencia.idb
							m.numeracionD  = NUll
							m.numeracionH  = NUll
							m.fhvencimiento = Date(1900,1,1)
							Insert into RECTRADET from memvar
						EndScan
						
						Select 	A.id ,000 as Referencia ,A.UxB, A.Scanning, '00000000' as idArticulo ,A.idint , B.Idbh, A.Idb, A.IdMov, A.UnidReal, A.CantReal, A.SS, B.Prefijo, B.NroTransferencia as NroComp, B.idtipocompdet, A.estado   ;
						from TransferArti A inner join Transfer B on A.idb = B.idb and A.idmov = B.idmov;
						Into Cursor MStock ReadWrite
						
						loResRecep.Reset 
						loResRecep.ReqFormats = 'TS.ATT'
						loResRecep.DefaultTableType = 'C'
						loResRecep.Addcursor("MStock")
						lcXml= loResRecep.Save()
				
						Select Transfer
						=CursorSetProp("Buffering",5)

						lcDetalles = "RecTraDet,Transfer,RecTransferenciaVal,RecTransferenciaValVar"
						lcAlias = "RecTransferencia"
						
						loResAux.ReqFormats = "DS.ADO"
						loResAux.ReqFormatsUpda = "UP.ADO"
						loResAux.DefaultTableType = 'R'
						
						lnDescempresa = TRFxAjusteACerrar.EmpresaDescD
						lcDesReg = TRFxAjusteACerrar.RegionDescD
						LcRTRAXML = loResAux.Save(lcAlias, lcDetalles)
						lcCompleto = .T. && Desde el SP vienen las TRF que no tienen artículos Pendientes.
						lcIdPais = 'ARG' 
						
					
						*!* Llamo al servicio que hace la Recepcion, Ajuste, Movimientos en SIP, Asientos.
						This.invocarOtraApp('TS.ATT',"SGL","RecTransferencia","RecepAjuste", lcIdPais, lcEstaXml, 'ActEstados', lcCompleto, lcXML, LcRTRAXML, TRFxAjusteACerrar.idEmpresaD, TRFxAjusteACerrar.idregionD, lnDescempresa, lcDesReg, lcIdPais)
						If !This.IsOk
							Exit
						EndIf
					EndIf
					
					Select TRFxAjusteACerrar 
				EndScan
			Else
				Return '' &&Cuando no existan TXA a cerrar, no devuelve nada ya que si no el proceso va a figurar con error.
			EndIf
		Endif
		
		Return Iif(This.IsOk, '', null)
	EndFunc
EndDefine

*===================================================================================
Define Class RecTransferencia as CWrapper olepublic
*===================================================================================
	*=====================================================================================================================================================================================
	Function NuevoCompleto(lcXmlErr,lcTerminal,lcReqFormats,LnidCC, lnIdb, lnIdMov,llAjuste,lnIdbO, lnIdMovO)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_NuevoCompleto(LnidCC, lnIdb, lnIdMov,llAjuste,lnIdbO, lnIdMovO);
			))
	EndFunc
	*=====================================================================================================================================================================================
	*=====================================================================================================================================================================================
	Function NuevoCompletoPocket(lcXmlErr,lcTerminal,lcReqFormats,LnidCC, lnIdb, lnIdMov,llAjuste,lnIdbO, lnIdMovO)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_NuevoCompletoPocket(LnidCC, lnIdb, lnIdMov,llAjuste,lnIdbO, lnIdMovO);
			))
	EndFunc
	*=====================================================================================================================================================================================
	Function Nuevo(lcXmlErr,lcTerminal,lcReqFormats)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Nuevo();
			))
	EndFunc
	*=====================================================================================================================================================================================
	Function LeerCompleto(lcXmlErr, lcTerminal, lcReqFormats,lnIdb, lnIdMov)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_LeerCompleto(lnIdb, lnIdMov);
			))
	EndFunc
	*=====================================================================================================================================================================================
	Function LeerCompletoxAsoc(lcXmlErr, lcTerminal, lcReqFormats, lnIdb, lnIdMov)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_LeerCompletoxAsoc(lnIdb, lnIdMov);
			))
	EndFunc
	*=====================================================================================================================================================================================
	Function Recepcionar(lcXmlErr,lcTerminal,lcReqFormats,lcXmlRecepciones,LnidCC,lcEsSMO,lnEst,lcEsSMD,lcEsPD,lnTrans,lnPref,lcIdbD,lcAdmin,lcidpais,lcAuto,llEsporHH,lnIdTransaccion, llVieneDeRecepTrans)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Recepcionar(lcXmlRecepciones,LnidCC,lcEsSMO,lnEst,lcEsSMD,lcEsPD,lnTrans,lnPref,lcIdbD,lcAdmin,lcidpais,lcAuto,llEsporHH,lnIdTransaccion, llVieneDeRecepTrans);
			))
	EndFunc
	*=====================================================================================================================================================================================
	Function RecepAjuste(lcXmlErr,lcTerminal,lcReqFormats,lcPais,lcEstaXml,lcTag,lcCompleto,lcXMl,LcRTRAXML,lnEmpresa,lnRegion,lnDescempresa,lcDesReg,lcPais)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RecepAjuste(lcPais,lcEstaXml,lcTag,lcCompleto,lcXMl,LcRTRAXML,lnEmpresa,lnRegion,lnDescempresa,lcDesReg,lcPais);
			))
	EndFunc
	*=====================================================================================================================================================================================
	Function LeerxAjuste(lcXmlErr, lcTerminal, lcReqFormats,lnIdb, lnIdMov, llAjuste, lnIdbO, lnIdMovO)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_LeerxAjuste(lnIdb, lnIdMov, llAjuste, lnIdbO, lnIdMovO);
			))
	EndFunc
	*=====================================================================================================================================================================================
	Function RecibirRecepcion(lcXmlErr, lcTerminal, lcReqFormats,lcData, lcInterfaz, lcTrkId)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -		
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RecibirRecepcion(lcData, lcInterfaz, lcTrkId);
			))
	EndFunc
	*=====================================================================================================================================================================================
	Function ListarAFacturar(lcXmlErr,lcTerminal,lcReqFormats)
	* Para Facturacion - Lista todas las RTR que están para facturar 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -		
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarAFacturar();
			))
	EndFunc
	*====================================================================================
	Function Actualizar(lcXmlErr,lcTerminal,lcReqFormats,tnIdB, tnIdMov, lcFacturado, lcTS)
	* Para Facturacion - Actualiza el campo Facturado
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - 
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Actualizar( tnIdB, tnIdMov, lcFacturado, lcTS);
			))
	EndFunc
	*=====================================================================================================================================================================================
	Function RPTListarxXml(lcXmlErr,lcTerminal,lcReqFormats,lxUpdagramCC,lcTagCC,lcConDetalle)
	* Para Reportes
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -	
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarxXML(lxUpdagramCC,lcTagCC,lcConDetalle);
			))
	EndFunc	
	*=====================================================================================================================================================================================
	Function RPTListar(lcXmlErr,lcTerminal,lcReqFormats,lnIdb,lnIdMov,ldFhGenDesde,ldFhGenHasta,ldFhContDesde,ldFhContHasta,lcEstado,lnIdbOrigen,lcConDetalle)
	* Para Reportes
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -	
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListar(lnIdb,lnIdMov,ldFhGenDesde,ldFhGenHasta,ldFhContDesde,ldFhContHasta,lcEstado,lnIdbOrigen,lcConDetalle);
			))
	EndFunc	
	*===================================================================
	*-- Para Facturacion
	*===================================================================
	Function TraerValorizacionxFac(tcXmlErr, tcTerminal, tcReqFormats, tcXMLMov, tcTAGMov,  tnIdEmpresa, tnIdRegion)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado(@tcXmlErr, ;
			Iif(not This.IniciarInvocacion(tcTerminal, tcReqFormats), Null, ;
				This.BizEnt.i_TraerValorizacionxFac(tcXMLMov, tcTAGMov, tnIdEmpresa, tnIdRegion);
			))
	EndFunc
	*===================================================================
	Function RPTListarEnvVal(lcXmlErr,lcTerminal,lcReqFormats,lxCC,lxTagCC,lxArt,lxTagArt,ldDesde,ldHasta)
	* Para Reportes
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -	
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarEnvVal(lxCC,lxTagCC,lxArt,lxTagArt,ldDesde,ldHasta);
			))
	EndFunc	
	*=====================================================================================================================================================================================	
	Function RPTListarxXmlVa(lcXmlErr,lcTerminal,lcReqFormats,lxUpdagramCC,lcTagCC,lcConDetalle)
	* Para Reportes
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -	
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarxXMLVa(lxUpdagramCC,lcTagCC,lcConDetalle);
			))
	EndFunc	
	*====================================================================================
	Function ActualizarXML(lcXmlErr,lcTerminal,lcReqFormats, tcXMLMov, tcTAGMov, lcFacturado)
	* Para Facturacion - Actualiza el campo Facturado
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - 
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ActualizarXML( tcXMLMov, tcTAGMov, lcFacturado);
			))
	EndFunc
	*===================================================================
	Function ListarAFacturarxFhEmis(lcXmlErr, lcTerminal, lcReqFormats, tdFhImpCont)
	* Para Facturacion - Lista todas las RTR que están para facturar
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -	
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarAFacturarxFhEmis(tdFhImpCont);
			))
	EndFunc
	*===================================================================
	Function ListarArtVenc(lcXmlErr, lcTerminal, lcReqFormats, tcXMLMov, tcTAGMov)
	* Para Recepcion - Lista si los articulos vencen o no
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -	
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarArtVenc(tcXMLMov, tcTAGMov);
			))
	EndFunc
	*=====================================================================================================================================================================================
	Function RecepcionarxPocket(lcXmlErr,lcTerminal,lcReqFormats,lcXmlRecepciones,LnidCC,lcEsSMO,lnEst,lcEsSMD,lcEsPD,lnTrans,lnPref,lcIdbD,lcAdmin,lcidpais,lcAuto,llEsporHH,lnIdTransaccion, llVieneDeRecepTrans)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RecepcionarxPocket(lcXmlRecepciones,LnidCC,lcEsSMO,lnEst,lcEsSMD,lcEsPD,lnTrans,lnPref,lcIdbD,lcAdmin,lcidpais,lcAuto,llEsporHH,lnIdTransaccion, llVieneDeRecepTrans);
			))
	EndFunc
	*=====================================================================================================================================================================================
	Function EnviarDatosReclamo(lcXmlErr,lcTerminal,lcReqFormats,lnIdb,lnIdMov)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	* Trello 2523 - Matías Caratti - 03/02/2023
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_EnviarDatosReclamo(lnIdb,lnIdMov);
			))
	EndFunc
		*=====================================================================================================================================================================================
	Function PAUCerrarTrfXAjuste(lcXmlErr,lcTerminal,lcReqFormats,lcParam)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	* Jira LS-205 Proceso Automático - SGL/Reclamos - Cierre de Transferencia por Ajuste - Matías Caratti - 18/09/2023
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_PAUCerrarTrfXAjuste(lcParam);
			))
	EndFunc
EndDefine
