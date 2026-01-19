#Include "GeneralSha\Libs\Comun.H"
#Include "GeneralBiz\Libs\BizEnt.H"
#Include "GeneralSha\Libs\Ado.H"
#Include "GeneralBiz\Libs\Valoriza.H" 

**************************************************************************************
Define class cBizValorizaMovimiento as cBizEnt
*//*BASE: Clase valorización de transacción genérica.
	**********************************************************************************

	Protected idPais		 && identificador de pais.
	idPais    = ""
	Protected IdEmpresa      && identificador de Empresa.
	IdEmpresa = 0
	Protected IdRegion       && identificador de Region.
	IdEmpresa = 0
	Protected idOrden		 && identificador de idOrden.
	idOrden   = 0
	Protected IdTipo		 && identificador del Tipo de Centro de Costo.
	IdTipo    = ''

	Protected idTipoEnvasexProv		 && identificador del Tipo de Envase del Proveedor
	idTipoEnvasexProv    = 0
	

	Protected XmlScanUxb     && Guarda un Xml de Artículos x Id Scaning Uxb.
	Protected TagXmlScanUxb  && Guarda El Tag del Xml de Artículos x Id Scaning Uxb.

	Protected XmlId          && Guarda un Xml de Artículos x Id.		 
	Protected TagXmlId       && Guarda El Tag del Xml de Artículos x Id.
		
	Protected lnAcumulaCFSI
	lnAcumulaCFSI = 0.00 	 && fuerzo la precisión.

	Protected ResVar as cRes && resinterno para varios datos comunes.
	Protected ResOC as cRes	 && res para OC
	Protected ResON as cRes	 && res para ON
	Protected ResMNA as cRes && res para MNA

	Protected ResWRK as cRes && res final de trabajo
		
	Protected oValoriza		 && Referencia a la clase valorización especifica.
	
	Protected NroError
	NroError = 15

	Protected FhImputacionCble && Indica la Fecha de Imputación Contable del Movimiento
	FhImputacionCble = ''

	Protected UsaInterAreaAuto	&& Indica si el asiento requiere las líneas de Interarea que las
								&&	hará automáticamente la clase de asientos
	UsaInterAreaAuto = .F.
	UsarAsientosSAP = .F.
	*///////////////////////////////////////////////////////////////////
	*
	*	Hook's para subclases
	*
	*===================================================================
	
	Function TraerInfoxValorizar()
	EndFunc

	*===================================================================
	Function Calcular()
	EndFunc

	*===================================================================
	Function CalcularConceptosxArti()
	EndFunc

	*===================================================================
	Function CalcularConceptosxTotal()
		Return This.IsOk
	EndFunc

	*===================================================================
	Function ActualizarSubEntxArt()
	EndFunc

	*===================================================================


	*///////////////////////////////////////////////////////////////////
	*
	*	Funciones Default
	*
	*===================================================================
	Function CopiarRSVacios(lcRsConceptosFijos, lcRsConceptosVariables)
		&& toma los rs de las subent de valoriza y copia la struct para almacenar los calculos x arti.
		** se agrega un campo extra en conceptos fijos (MNA/OC/ON)
		Local loCampo
		Local loRsFijo as ADODB.Recordset
		Local loRsVar  as ADODB.Recordset
		Local loRsVCF  as ADODB.Recordset 		&& valoriza conceptos fijos 
		Local loRsVCV  as ADODB.Recordset		&& valoriza conceptos variables

		loRsFijo = CreateObject('ADODB.Recordset')
		loRsVar  = CreateObject('ADODB.Recordset')
		
		loRsVCF  = This.Res.GetRs(lcRsConceptosFijos)
		loRsVCV  = This.Res.GetRs(lcRsConceptosVariables)
		
		Local loCampo, llcFact, llIvaFacturado, llCNeto, llCFactsimp, llDtoCaja, llImporte, llImpCompra
		*/* agrego todos los campos.

		For Each loCampo in loRsVCF.Fields
			DO case
				Case Lower(locampo.Name) == 'cfact'
					llcFact = .T.
				Case Lower(locampo.Name) == 'cneto'
					llCNeto = .T.
				Case Lower(locampo.Name) == 'cfactsimp'
					llCFactsimp = .T.									
				Case Lower(locampo.Name) == 'ivafacturado'
					llIvaFacturado = .T.
				Case Lower(locampo.Name) == 'dtocaja'
					llDtoCaja = .T.
				Case Lower(locampo.Name) == 'impintimpcompra'
					llImpCompra = .T.
			EndCase
			If Lower(locampo.Name) == 'scanning'
				*-- loRsFijo.Fields.Append( loCampo.Name, 200, loCampo.definedsize, Bitand(loCampo.Attributes,262127)) && 200 = advarchar
				loRsFijo.Fields.Append( loCampo.Name, 200, loCampo.definedsize, 100) && 200 = advarchar
			Else
				loRsFijo.Fields.Append( loCampo.Name, loCampo.Type, loCampo.definedsize, loCampo.Attributes)
			EndIf
		Next
		
		loRsFijo.Fields.Append('cPrecioSI', 6)  && adCurrency
		loRsFijo.Fields.Append('cNetoSI', 6)  && adCurrency
		
		*-- Si el recordset no tiene campos que necesito, se los agrego
		If Not(llcFact)
			loRsFijo.Fields.Append('cfact', 6)		   && adCurrency
		EndIf
		
		If Not(llIvaFacturado)
			loRsFijo.Fields.Append('IvaFacturado', 6)  && adCurrency
		EndIf
		
		If Not(llCNeto)
			loRsFijo.Fields.Append('CNeto', 6)	       && adCurrency
		EndIf
		
		If Not(llCFactsimp)
			loRsFijo.Fields.Append('CFactsimp', 6)	   && adCurrency
		EndIf
		
		If Not(llDtoCaja)
			loRsFijo.Fields.Append('DtoCaja', 6)	   && adCurrency
		EndIf		
		
		If Not(llImpCompra)
			loRsFijo.Fields.Append('ImpIntImpCompra', 6) && adCurrency
		EndIf		

		*/* agrego el campo especial.
		loRsFijo.Fields.Append('MNAOCON', 129 ,1)  && adChar * 1
		*-- loRsFijo.Fields.Append('Scanning', 200  , 20)  && adChar * 20
		*-- loRsFijo.Fields.Append('uxb', 3)  && adChar * 20
	
		*/* agrego todos los campos.
		For Each loCampo in loRsVCV.Fields
			If Lower(locampo.Name) == 'scanning' && tremendo parche porque sube del front como longitud fija
				loRsVar.Fields.Append( loCampo.Name, 200, loCampo.definedsize, 100) && 200 = advarchar
			Else
				loRsVar.Fields.Append( loCampo.Name, loCampo.Type, loCampo.definedsize, loCampo.Attributes)
				*-- Si es solo moneda base, se agrega el campo importe
				If Lower(locampo.Name) == 'importe'
					llImporte = .T.
				EndIf
			EndIf
		Next
		
		*/* agrego campos que necesito
		loRsVar.Fields.Append('idcuenta', 3 ) 				&& adinteger
		loRsVar.Fields.Append('idmaterializa', 16 ) 		&& adTinyint
		loRsVar.Fields.Append('aplicaCtoPrecio', 129 ,1) 	&& adChar * 1
		loRsVar.Fields.Append('Tipo', 129 ,1) 				&& adChar * 1
		loRsVar.Fields.Append('Monto', 6) 					&& adCurrency
		loRsVar.Fields.Append('Porcentaje',4 ) 				&& adSingle
		*-- Si es solo moneda base, se agrega el campo importe
		If Not(llImporte)
			loRsVar.Fields.Append('Importe', 6)	        && adCurrency
		EndIf
		
		loRsFijo.Open
		loRsVar.Open
		This.ResVar.AddRs( loRsFijo, 'rsConceptosFijos')
		This.ResVar.AddRs( loRsVar, 'rsConceptosVariables')
	EndFunc
	
	*===================================================================
	Function GuardarValorConv(lcNomTabla)
	** Guardo el valor de conversion de la moneda de compra en la cabecera del movimiento
	** La valoriza correspondiente me pasa quien es el nombre de tabla de su cabecera.
		With This.Res.GetRs(lcNomTabla)
			.Fields('valorconv').Value = This.MonValor
			.UpdateBatch
		EndWith
	EndFunc
	
	*===================================================================
	
	*///////////////////////////////////////////////////////////////////
	*
	*	Funciones internas
	*
	*===================================================================
 
	Function Valorizar(lnIdPais, lnIdEmpresa, lnIdRegion, lcXmlScanUxb, lcTagXmlScanUxb, lcXmlIdArti, lcTagXmlIdArti, llNoCalcula)
	*/* Valorización de transacciónes. 

		This.idPais        = lnIdPais
		This.IdEmpresa 	   = lnIdEmpresa
		This.IdRegion      = lnIdRegion
		
		This.XmlScanUxb    = lcXmlScanUxb
		This.TagXmlScanUxb = lcTagXmlScanUxb
		 
		This.XmlId         = lcXmlIdArti
		This.TagXmlId      = lcTagXmlIdArti
		
		This.ResVar        = This.Global.GetResource()

		If Not(llNoCalcula)
			This.Validar()			
			If This.IsOk
				This.CopiarRSVacios()
			EndIf
		EndIf
			
		If This.IsOk
			This.CrearEntidadValoriza()
		EndIf

		If This.IsOk
			This.TraerInfoxValorizar()
		EndIf

		If This.IsOk
			This.Calcular()
		EndIf
		
		*-- AVP 24/04/2006: Cambio para Asientos x SAP.
		If This.IsOk
			IF This.UsarAsientosSAP
				This.GenerarAsientoSAP()
			ELSE
				This.GenerarAsiento()
			ENDIF
		EndIf

		If Used("AcumuladoresxSS")
			USE in AcumuladoresxSS
		EndIf
		
		If Vartype(This.oValoriza) = 'O'
			This.oValoriza.SetResInfo(Null)
		EndIf
		
		This.oValoriza = Null
		This.ResVar    = Null
		This.ResOC     = Null
		This.ResON     = Null
		This.ResMNA    = Null
		This.ResWRK    = Null		
				
		Return This.IsOk
	EndFunc

	***************************************************************************
	*------------------------------ASIENTOS-----------------------------------*
	***************************************************************************

	*===================================================================
	Function GenerarAsiento()
		Local loResAux, lcXml, lcXmlAux
		loResAux = This.GLOBAL.GetResource()
		loResAux.ReqFormats = 'DS.ADO'
		loResAux.DefaultTableType = 'C'
		This.Res.ReqFormats = 'DS.ADO'
		With This.Crearnuevaent("ASCAsiento", loResAux)
			*-- Genero los cursores Vacios
			.AsientoVacio()
			If .IsOk
				*-- Inserto en la cabecera y el detalle los datos correspondientes al asiento
				This.CompletarAsientos()
			EndIf

			*-- Verifica que halla detalle de asientos contables
			If .IsOk and This.IsOk
				If Reccount('AscAsientosDet') = 0
					This.Err.SetNew(This.NroError, 'No se generaron asientos contables. No se puede realizar la operación.')
				EndIf
			EndIf
			
			If .IsOk and This.IsOk
				*-- Agrego los cursores resultantes a una estructura auxiliar
				loResAux.AddCursor('AscAsientos')
				loResAux.AddCursor('AscAsientosDet')
				*-- Asigno el Xml a una Variable para poder seguir el prepararinsertar del Asiento
				lcXmlAux = loResAux.Save()
				*-- Obtenego el Xml a Insertar de Asientos
				lcXml = .PrepararInsertar(lcXmlAux, Iif(This.UsaInterAreaAuto, .T., .F.))
			EndIf
			If .IsOk and This.IsOk
				*-- Agrego el Xml a insertar de asientos al Res para que se lo inserte en el PostInsertarReal
				This.Res.Load(lcXml)
			EndIf
			If Not( .IsOk)
				This.Err.SetFrom( .Err, .Err.Value)
			EndIf
			If Used("AscAsientos")
				USE In AscAsientos
			EndIf

			If Used("AscAsientosDet")
				USE In AscAsientosDet
			EndIf

			If Used("AsientosDif")
				USE in AsientosDif
			EndIf			
			loResAux = Null			
		EndWith
	EndFunc
	
	*===================================================================
	Function AsientoCabecera( lnIdEmpresa, lnIdtipocompdet, lnIdTipoComp, lnIdb, ldFechaImputacion, lcModulo, lnIdMov)
		*-- Inserta la cabecera del Asiento
		Dimension lnNroAsiento(1)
		
		*-- Para mantener compatibilidad hacia atrás
		*-- Usado para generar asientos de múltiples comprobantes a la vez
		If Vartype(lnIdMov) == 'L'
			lnIdMov = 0
		EndIf
		
		*-- Genero un numero de Asiento nuevo, si viene en Falso, es el primero
		*-- si no, voy incrementando

		*-- frz NICO, 23/09/2003
		*-- En caso que sea de Multiples Comprobantes, se tiene que generar los asientos
		*-- en 1 por cada uno (si no es multiple, esta modificacion NO afecta)
		Select Max(NroAsiento);
			From AscAsientos ;
			Where IdbComp = lnIdb And IdMov = lnIdMov And IdTipoCompDet = lnIdTipoCompDet ;
			Into Array lnNroAsiento
		*-- frz NICO, 23/09/2003
			
		lnNroAsiento = Iif(Vartype(lnNroAsiento)== 'L', 1, lnNroAsiento + 1)

		Insert into AscAsientos ;
				(NroAsiento, ;
				idEmpresa, ;
				idTipoCompDet, ;
				idTipoComp, ;
				idbComp, ;
				IdMov, ;				
				Fecha, ;
				Modulo) ;
			Values ;
				(lnNroAsiento, ;
				lnIdEmpresa, ;
				lnIdtipocompdet, ;
				lnIdTipoComp, ;
				lnIdb, ;
				lnIdMov, ;
				ldFechaImputacion, ;
				lcModulo)
				
		Return lnNroAsiento
	EndFunc
	
	*===================================================================
	Function AsientoDetalle( lnNroAsiento, lnIdb, lcAsiento, lnIdCuenta, lnSubCuenta1, lnSubCuenta2, lcDH, lnImporte, lnIdTipoComp, lnIdbComp, lnIdMov, lnIdSubCuenta, lnSubCuenta3, lnSubCuenta4)
	*-- FRZ - 20/08/2002 - Fernando Tomalino

		*-- Para mantener compatibilidad hacia atrás
		*-- Usado para generar asientos de múltiples comprobantes a la vez
		If Vartype(lnIdMov) == 'L'
			lnIdMov = 0
		EndIf
		If Vartype(lnIdTipoComp) == 'L'
			lnIdTipoComp = 0
		EndIf		
		If Vartype(lnIdbComp) == 'L'
			lnIdbComp = 0
		EndIf

		If Vartype(lnIdSubCuenta) == 'L'
			lnIdSubCuenta = 0
		EndIf
		If Vartype(lnSubCuenta3) == 'L'
			lnSubCuenta3 = 0
		EndIf		
		If Vartype(lnSubCuenta4) == 'L'
			lnSubCuenta4 = 0
		EndIf

		*-- Inserta un detalle del Asiento contable
		Insert into AscAsientosDet ;
			(IdTipoComp, ;
			IdbComp, ;
			IdMov, ;	
			NroAsiento, ;
			Idb, ;
			Asiento , ;	
			IdCuenta, ;
			SubCuenta1, ;
			SubCuenta2, ;
			SubCuenta3, ;
			SubCuenta4, ;
			IdSubcuenta, ;
			DH , ;
			Importe) ;
		   Values ;
		   	(lnIdTipoComp, ;
		   	lnIdbComp, ;
		   	lnIdMov, ;
		   	lnNroAsiento, ;
		   	lnIdb, ;
		   	lcAsiento, ;
		   	lnIdCuenta, ;
		   	lnSubCuenta1, ;
		   	lnSubCuenta2, ;
			lnSubCuenta3, ;
			lnSubCuenta4, ;
			lnIdSubcuenta, ;
		   	lcDH, ;
		   	lnImporte)   	
	*-- Fin FRZ - 20/08/2002 - Fernando Tomalino
	ENDFUNC
	
	
	
	***************************************************************************
	*------------------------------ASIENTOS SAP-----------------------------------*
	***************************************************************************
	*===================================================================
	Function GenerarAsientoSAP()
		Local loResAux
		Local lcXml, lcXmlAux
		loResAux = This.GLOBAL.GetResource()
		loResAux.ReqFormats = 'DS.ADO'
		loResAux.DefaultTableType = 'C'
		This.Res.ReqFormats = 'DS.ADO'


		With This.Crearnuevaent("ASCAsientoSAP")
			*-- Genero los cursores Vacios
			.AsientoVacio()
			If .IsOk
				*-- Inserto en la cabecera y el detalle los datos correspondientes al asiento
				This.CompletarAsientosSAP()
			EndIf

			*-- Verifica que halla detalle de asientos contables
			If .IsOk and This.IsOk
				If Reccount('AscAsientoDet') = 0
					This.Err.SetNew(This.NroError, 'No se generaron asientos contables. No se puede realizar la operación.')
				EndIf
			EndIf
			
			If .IsOk and This.IsOk

				*-- Obtenego el Xml a Insertar de Asientos
				lcXml = .PrepararInsertar(.T., Iif(This.UsaInterAreaAuto, .T., .F.))
			EndIf
			If .IsOk and This.IsOk
				*-- Agrego el Xml a insertar de asientos al Res para que se lo inserte en el PostInsertarReal
				This.Res.Load(lcXml)
				If !This.Res.Err.Value == 0
					this.Err.SetFrom(This.Res.Err, This.Res.Err.Value)
				EndIf
			EndIf
			If Not( .IsOk)
				This.Err.SetFrom( .Err, .Err.Value)
			EndIf
			If Used("AscAsientoCab")
				USE In AscAsientoCab
			EndIf

			If Used("AscAsientoDet")
				USE In AscAsientoDet
			EndIf

			If Used("AscAsientoDetCom")
				USE In AscAsientoDetCom
			EndIf

			If Used("AscAsientoDetCli")
				USE In AscAsientoDetCli
			EndIf

			If Used("AsientosDif")
				USE in AsientosDif
			EndIf			
			loResAux = Null			
		EndWith
	EndFunc
	
	*===================================================================
	Function AsientoCabeceraSAP( tdfhDoc, tnIdEmpresa, tnIdRegion, tcModulo, tnIdBComp ;
			, tnIdTipoComp, tnIdTipoCompDet, tnIdMov, tdFhImpCont, tcRef, tcTexto ;
			, tnCai, tnMoneda, tyTipoCambio, tdFhConversion, tnIdAsiento) 

		*-- Inserta la cabecera del Asiento SAP
		Dimension lnNroAsiento(1)

		*-- Para mantener compatibilidad hacia atrás
		*-- Usado para generar asientos de múltiples comprobantes a la vez
		If Vartype(tnIdMov) == 'L'
			tnIdMov = 0
		EndIf
		
		*-- Genero un numero de Asiento nuevo, si viene en Falso, es el primero
		*-- si no, voy incrementando

		*-- frz NICO, 23/09/2003
		*-- En caso que sea de Multiples Comprobantes, se tiene que generar los asientos
		*-- en 1 por cada uno (si no es multiple, esta modificacion NO afecta)
		Select Max(NroAsiento);
			From AscAsientoCab ;
			Into Array lnNroAsiento
*			Where IdbComp = tnIdBComp And IdMov = tnIdMov And IdTipoCompDet = tnIdTipoCompDet ;

		*-- frz NICO, 23/09/2003
			
		lnNroAsiento = Iif(Vartype(lnNroAsiento)== 'L', 1, lnNroAsiento + 1)

		Insert into AscAsientoCab ;
				(NroAsiento, ;
				fhDoc, ;
				IdEmpresa, ;
				Idregion, ;
				Modulo, ;
				IdBComp, ;				
				IdTipoComp, ;
				IdTipoCompDet, ;
				IdMov, ;
				FhImpCont, ;
				Referencia, ;
				texto, ;
				Cai, ;
				Moneda, ;
				TipoCambio, ;
				FhConversion, ;
				IdAsiento) ;
			Values ;
				(lnNroAsiento, ;
				 tdfhDoc, ;
				 tnIdEmpresa, ;
				 tnIdRegion, ;
				 tcModulo, ;
				 tnIdBComp, ;
				 tnIdTipoComp, ;
				 tnIdTipoCompDet, ;
				 tnIdMov, ;
				 tdFhImpCont, ;
				 tcRef, ;
				 tcTexto, ;
				 tnCai, ;
				 tnMoneda, ;
				 tyTipoCambio, ;
				 tdFhConversion, ;
				 tnIdAsiento)
				
		Return lnNroAsiento
	EndFunc
	*===================================================================
	Function AsientoDetalleSAP( lnNroAsiento, tnNroLinea, tnClaveCont, tnIdB ;
			, tcAsiento, tnIdCuenta, tnIdCuentaSAP, tcSector, tcSeccion ;
			, tnIdSubCuenta, tcDH, tnSigno, tnIdRegionADM, tyImporte, tcTexto ;
			, tcCeCo, tcCeBe, tcAsignacion, tcIdentImp, tcBaseImponible ;
			, tcCuentaSAP, tcCME, tcTipoCtaSAP, tnIdAsiento, tnIdDatoMSAP)

		*-- Para mantener compatibilidad hacia atrás
		*-- Usado para generar asientos de múltiples comprobantes a la vez
		If Vartype(tnIdSubCuenta) == 'L'
			tnIdSubCuenta = 0
		EndIf
		If Vartype(tnIdDatoMSAP) == 'L'
			tnIdDatoMSAP = 0
		EndIf		

		*-- Inserta un detalle del Asiento contable
		Insert into AscAsientoDet ;
			(NroAsiento, ;
			NroLinea, ;
			ClaveCont, ;	
			IdB, ;
			Asiento, ;
			IdCuenta, ;	
			IdCuentaSAP, ;
			Sector, ;
			Seccion, ;
			IdSubCuenta, ;
			DH, ;
			Signo, ;
			IdRegionADM , ;
			Importe, ;
			Texto, ;
			CeCo, ;
			CeBe, ;
			Asignacion, ;
			IdentImp, ;
			BaseImponible, ;
			CuentaSAP, ;
			CME, ;
			TipoCtaSAP, ;
			IdAsiento, ;
			IdDatoMSAP) ;
		   Values ;
		   	( lnNroAsiento, tnNroLinea, tnClaveCont, tnIdB ;
			, tcAsiento, tnIdCuenta, tnIdCuentaSAP, tcSector, tcSeccion ;
			, tnIdSubCuenta, tcDH, tnSigno, tnIdRegionADM, tyImporte, tcTexto ;
			, tcCeCo, tcCeBe, tcAsignacion, tcIdentImp, tcBaseImponible ;
			, tcCuentaSAP, tcCME, tcTipoCtaSAP, tnIdAsiento, tnIdDatoMSAP)   	
	EndFunc
	*===================================================================

	*===================================================================
	Function CalcularImpuestosxProv( lnId, llEsPorArti, lnCFacSImp, lcNomTabla, lnImpInt)
	*/* recorro los imp del proveedor y llama según lo que diga la funcion 
		*-- FRZ - 19-9 -Fernando - Se agrega un parámetro por Percep Cerveza
		
		*-- 15/05/07 - Se agrega el manejo de cálculo para las percepciones de algunos
		*-- Proveedores. Esto se parametriza desde MNP (lcCalculaIIBB) y lo que se hizo fué hacer que
		*-- calcule esta percepción sobre el total del Costo Fact. s/imp + Imp. Internos.
		
		Private plEsPorArti, pnCFacSImp
		Local lnidimptipo, loRsVar, lcCalculaIIBB
		Local lnMonto, lcFuncion, lcExec, loRsConceptosvar

		If VarType(lnImpInt) == 'L'
			lnImpInt = 0
		EndIf

		With This.ResVar.GetRs('provdivimp')
			If (.RecordCount > 0)
				.Movefirst()
			EndIf
			DO While !.Eof
			
				*-- Asigno los valores y valido los datos.
				lnidimptipo   = .Fields("idImpTipo").Value
				lcCalculaIIBB = .Fields("CalculaIIBB").Value && Agregado para el cálculo de las percepciones de Prov. de Bebidas.
				*-- Se Valida que no venga True,False,Null o Numérico.
				If VarType(lcCalculaIIBB) == 'L' OR VarType(lcCalculaIIBB) == 'X' OR VarType(lcCalculaIIBB) == 'N' 
					lcCalculaIIBB = 'N'
				ENDIF 				
				
				If lnidimptipo = 20 && (IIBBCerveza ...)
					*/* PERCEPCION IIBB BS AS CERVEEEEEZA
					If !llEsPorArti
*!*							Select Acumuladores
*!*							Locate for Lower(Clave) == 'cfactsimpcerveza'
*!*							pnCFacSImp = Acumuladores.Valor
						If !This.MonBase	&& lo paso a moneda base para comparar los montomin
							pnCFacSImp = pnCFacSImp + lnImpInt / This.MonValor
						EndIf
					Else
						pnCFacSImp = lnCFacSImp + lnImpInt
					EndIf
					*-- Fin FRZ - 19-9 - Fernando
										
					lnMonto = This.oValoriza.CalcularPercepIIBBCerveza( llEsPorArti, pnCFacSImp, lnId)
				Else
					If !llEsPorArti
						Select Acumuladores
						Locate for Lower(Clave) == 'cfactsimp'
						pnCFacSImp = Acumuladores.Valor
						If !This.MonBase	&& lo paso a moneda base para comparar los montomin
							pnCFacSImp = pnCFacSImp / This.MonValor
						EndIf
					ELSE
						IF lcCalculaIIBB = 'S' && Se agrega la validación para cálculo de las percepciones (IIBB)
							pnCFacSImp = lnCFacSImp + lnImpInt
						else
							pnCFacSImp = lnCFacSImp
						endif
					EndIf
					
					plEsPorArti = llEsPorArti
					lcFuncion   = .Fields("funcion").Value
					lcExec      = 'This.oValoriza.Calcular' + lcFuncion + '(plEsPorArti, pnCFacSImp)'
					lnMonto     = &lcExec
				EndIf
				
				*-- Si es por Artículo
				If llEsPorArti
					If (lnMonto > 0)
						*-- Actualiza
						loRsConceptosvar = This.ResVar.GetRs("RsConceptosVariables")
						*-- id
						*-- importe --> lnImporte
						*-- idConcepto (le mando un 0 por ahora)
						loRsConceptosvar.AddNew
						loRsConceptosvar.Fields("id").Value	        = lnId
						loRsConceptosvar.Fields("importe").Value	= lnMonto
						loRsConceptosvar.Fields("idConcepto").Value	= lnidimptipo
					EndIf
				Else
					If (lnMonto = 0)
						*-- Elimina
						loRsVar = This.Res.GetRs(lcNomTabla)
 						If (loRsVar.RecordCount > 0)
							loRsVar.MoveFirst()
						EndIf
						DO While Not loRsVar.Eof
							If loRsVar.Fields("idConcepto").Value = lnidimptipo
								loRsVar.Delete()
							EndIf
							loRsVar.MoveNext()
						EndDo
					EndIf
				EndIf
				.Movenext()
			EndDo
		EndWith
	EndFunc

	*===================================================================
	Function TraerDatosOC(lnIdOc)
		*/* Trae los datos de la OC ( articulos y descuentos )
		This.ResOC = This.GLOBAL.GetResource()
		This.InvocarOtraApp( This.ResOC, 'COM', 'OCCABE', 'TraerCostosDesc', lnIdOc, This.XmlScanUxb, This.TagXmlScanUxb)
	EndFunc 	

	*===================================================================
	Function TraerDatosON(lnIdOc)
		*/* Trae los datos de las ON asociadas a la OC ( articulos y descuentos )
		This.ResON = This.GLOBAL.GetResource()
		This.InvocarOtraApp( This.ResON, 'COM', 'OCCABE', 'TraerCostosDescONAsoc', lnIdOc, This.XmlScanUxb, This.TagXmlScanUxb)
	EndFunc

	*===================================================================
	Function TraerDatosMNA()
		*/* Trae los datos de la COTizacion ( articulos y descuentos )
		This.ResMNA = This.GLOBAL.GetResource()
		This.InvocarOtraApp( This.ResMNA, 'COT', 'COTCosto', 'TraerCostosDesc', This.XmlScanUxb, This.TagXmlScanUxb, This.IdEmpresa, This.IdRegion, This.FhImputacionCble)
	EndFunc

	*===================================================================
**      ****************** NO SE USA MAS, USAR CAMPO CONSIGNACIÓN DE ARTICOM*******************
**		Function AdministraEnvase( lnIdp, lnDivision)
**			Local lnIdTipoEnvase
**			lnIdTipoEnvase = This.InvocarOtraApp( , 'MNP', 'ProvDivCom', 'AdministraEnvase', lnIdp, lnDivision, This.IdEmpresa, This.IdRegion)
**			Return Iif(This.IsOk, Val(lnIdTipoEnvase), 0)
**		EndFunc
	
	*===================================================================
	Protected Function ListarIdOrdenPais()
		*/* Recupero el idorden del país (para impuestos)
		Local lcXml
		lcXml = This.InvocarOtraApp( ,'MNL', 'POSGEO', 'ListarNivelxPais', This.IdPais,1) && 1 porque quiero nivel país
		With This.GLOBAL.GetResource()
			.DefaulttableType = 'C'
			.SetTabledef(0,,, 'POSGEO', 'idOrden I')
			.Load(lcXml)
			If .IsOk
				If .IsTable(0)
					If Used('POSGEO') And Reccount('POSGEO') = 1
						This.IdOrden = POSGEO.IDORDEN
					Else
						This.Err.SetNew(This.NroError , 'Error al recuperar POSGEO del País')
					EndIf
				EndIf
			Else
				This.Err.Setfrom(.Err, .Err.Value)
			EndIf

			If Used('POSGEO')
				USE in POSGEO
			EndIf
		EndWith
		Return This.IsOk
	EndFunc
	
	*===================================================================
	Protected Function TraerArtiImpuestos(lnIdProveedor, lcTipoImpuesto)
	*/* Recupero los datos impositivos de los articulos.
	*/* lcTipoImpuesto: P - Percepción; R - Retención; N - Ninguno/Generico
		This.InvocarOtraApp( This.ResVar, 'MNA', 'ArtiImpuestos', 'TraerImpXXML', This.idOrden, This.XmlId, This.TagXmlId, lnIdProveedor, This.IdEmpresa, lcTipoImpuesto)
		Return This.IsOk
	EndFunc  
	 	 
	*===================================================================
	Protected Function TraerAtribArti()
	*/* Traigo otros atributos de los articulos. (IMPORTADO etc..)
		This.InvocarOtraApp( This.ResVar, 'MNA', 'ArtiCom', 'TraerAtribArti', This.IdEmpresa, This.IdRegion, This.XmlId, This.TagXmlId)
	EndFunc

	*===================================================================
	Protected Function TraerProvImpuestos( lnIdp, ldFechaImputacion, lcTipoImpuesto)
	*/* Traigo datos impositivos del proveedor.
	*/* lcTipoImpuesto: P - Percepción; R - Retención; N - Ninguno/Generico
		This.InvocarOtraApp( This.ResVar, 'MNP', 'ProvDivImp', 'TraerImpuestos', This.IdOrden, lnIdp, This.IdEmpresa, lcTipoImpuesto, ldFechaImputacion)
	EndFunc

	*===================================================================
	Protected Function TraerProvImpuestosxXML( ldFechaImputacion, lcTipoImpuesto)
	*/* Traigo datos impositivos del proveedor.
	*/* lcTipoImpuesto: P - Percepción; R - Retención; N - Ninguno/Generico

		This.InvocarOtraApp( This.ResVar, 'MNP', 'ProvDivImp', 'TraerImpuestosxXML', This.IdOrden, This.IdEmpresa, lcTipoImpuesto, ldFechaImputacion, This.XmlIdp, This.TagXmlIdp)
	EndFunc

	*===================================================================
	Protected Function TraerImpEmpresa(lnIdEmpresa)
	*/* Traigo datos impositivos de la empresa.
		This.InvocarOtraApp( This.ResVar, 'MNO', 'Empresa', 'LeerImpuestosNAC', lnIdEmpresa) 
	EndFunc 	 

	*===================================================================
	Protected Function TraerArtiTasas(lnIdOrdenCC)
	*/* Traigo las tasas de abasto de los articulos. (se usa tambien en Transferencias)
		This.InvocarOtraApp( This.ResVar, 'MNA', 'ArtiImpuestos', 'TraerTasaxMun', lnIdOrdenCC, This.XmlId, This.TagXmlId)  
	EndFunc
	
	*===================================================================
	Function LeerIdOrdenMunxIdb(tnIdb)
		Local lcRetorno
		*-- Le mando el Idb del que quiero el IdOrden y 3 que es nivel municipiio
		lcRetorno = This.InvocarOtraApp( , 'MNL', 'PosGeo', 'LeerxIdbPosGeo', tnIdb, 3)
		Return Iif(This.IsOk, Val(lcRetorno), 0)
	EndFunc

	*===================================================================
	Protected Function CrearEntidadValoriza()
	*/* Crea la entidad correspondiente según el país en que este
		If Empty(This.idPais) 
			This.Err.SetNew(This.NroError, "País no asignado")
		EndIf
		If This.IsOk
			&& le paso el res para compartir. 
			This.oValoriza = This.Crearnuevaent( 'Valoriza' + This.idpais, This.Res)
			&& le paso referencia al res adicional de datos comunes.
			This.oValoriza.SetResInfo(This.ResVar)
		EndIf
		Return This.IsOk
	EndFunc

	*===================================================================
	Protected Function LeerMoneda(lnidmoneda, ldFecha)
	*/* Traigo si la moneda es BASE y el valor de conversion.
		*--This.InvocarOtraApp( This.ResVar, 'MNA', 'CotMoneda', 'Leer', lnidmoneda)
		This.InvocarOtraApp( This.ResVar, 'BOF', 'Valoracion', 'LeerxFecha', lnidmoneda, ldFecha)
		Return This.IsOk
	EndFunc
	
	*===================================================================
	Protected Function LeerAdminxEmpReg( tlEsHolding)

		*-- Busca Administración Regional
		If Not tlEsHolding
			This.InvocarOtraApp( This.ResVar, 'MNL', 'TipoCC', 'LeerAdminxEmpReg', This.IdEmpresa, This.IdRegion)
			If This.IsOk
				With This.ResVar.GetRs('TipoCC')
					If (.RecordCount <= 0)
						This.Err.Setnew(This.NroError, 'No existe administración para la Empresa - Region.')
					EndIf
				EndWith
			EndIf
		Else
		*-- Busca Administración Holding		
			*------------------------------------------------------------------------*
			* HUGO ARBIA  El dia D poner la linea de abajo operativa y asteriscar la *
			 This.InvocarOtraApp( This.ResVar, 'MNL', 'CC', 'LeerAdminReg', 2, 0) 

			*---------------------------------------------------*
			* HUGO ARBIA  El dia D asteriscar la linea de abajo *
*			This.InvocarOtraApp( This.ResVar, 'MNL', 'CC', 'LeerAdminReg', 1, 0)
			If This.IsOk
				With This.ResVar.GetRs('CC')
					If (.RecordCount <= 0)
						This.Err.Setnew(This.NroError, 'No existe administración Holding para la Disco - Bs. As.')
					EndIf
				EndWith
			EndIf
		EndIf

		Return This.IsOk
	EndFunc
	
	*===================================================================		
	Protected Function TraerMonedas( tcXmlMoneda, tcTagXmlMoneda, tcFecha)
	*/* Traigo datos impositivos del proveedor.
		This.InvocarOtraApp( This.ResVar, 'BOF', 'Valoracion', 'TraerMonedas', tcXmlMoneda, tcTagXmlMoneda, tcFecha)
		Return This.IsOk
	EndFunc
	
	*===================================================================
	Protected Function Validar()
		Local lcCotizados
		lcCotizados = This.InvocarOtraApp( , 'COT', 'COTCosto', 'ExistexXmlArti', This.IdEmpresa, This.IdRegion, This.XmlId, This.TagXmlId)
		If This.IsOk
			If (Alltrim(Upper(lcCotizados)) == 'N')
				*-- FRZ - Adrian P - 9/8/02 - Ahora en vez de devolver -2, devuelve 13.
				This.Err.SetNew(13, "Hay artículos que no están cotizados en MNA. No se puede valorizar la operación.")
				*-- FIN FRZ - Adrian P - 9/8/02 - Ahora en vez de devolver -2, devuelve 13.
			EndIf
		EndIf
	EndFunc

	*===================================================================
	*-- FRZ - 20/08/2002 - Fernando Tomalino
	Protected Function LeerCuenta(tnIdEmpresa, tnIdRegion, tnIdTipoCompDet, tnIdMotivo)
		*-- Recupera el IdSubcuenta del motivo para los asientos
		This.InvocarOtraApp( This.ResVar, 'MNL', 'MotivosComp', 'LeerCuenta', tnIdEmpresa, tnIdRegion, tnIdTipoCompDet, tnIdMotivo)
		Return This.IsOk
	EndFunc	
	*-- Fin FRZ - 20/08/2002 - Fernando Tomalino	
	*===================================================================
	Protected Function LeerCuentaxXml(tnIdEmpresa, tnIdRegion, tnIdTipoCompDet, tcXmlMotivo, tcTagXmlMotivo)
		*-- Recupera el IdSubcuenta y el Idb Contable de varios motivos para los asientos
		This.InvocarOtraApp( This.ResVar, 'MNL', 'MotivosComp', 'LeerCuentaxXml', tnIdEmpresa, tnIdRegion, tnIdTipoCompDet, tcXmlMotivo, tcTagXmlMotivo)
		Return This.IsOk
	EndFunc	
	
	
	*==========================================================================================
	Protected Function RegistrarLogXPruebasDesarrollo(tcMensaje)
		*-- Registra en un archivo de LOG la actividad de ASIENTOSSAP.
		*-- Crea un log donde por default graba la fecha y hora.
		*-- Debe recibir como parámetro el mensaje a que quiere grabar.
		*-- NOTA: Es una versión de prueba para realizar un seguimiento de métodos
		*		  se debe modificar la ruta donde se guarda el archivo resultante.
		If Empty(tcMensaje)
			tcMensaje = "---------------------  Sin Mensaje  -------------------------"
		EndIf 
		
		If tcMensaje == "FIN"
			tcMensaje= "--------------------  Fin del Metodo --------------------------------"
		EndIf 

		STRTOFILE(TTOC(DATETIME()) + " - " + Alltrim(tcMensaje) + CHR(13) + CHR(10), ;
					  "\\d208wstec212\SGLLogAsientosSAP\Resultados "+ Substr(this.global.usuario,7) +".txt", 1)

		Return This.IsOk
	EndFunc	
EndDefine
