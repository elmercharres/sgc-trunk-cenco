 ***********************************************************************************
* BizSAPCompEnvioProvCAB.prg
* Estructura de Interface con SAP de Proveedores - cabecera
***********************************************************************************
#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"
**************************************************************************************
Define class BizSAPCompEnvioProvCAB as CBizEntPpal
**************************************************************************************

	NomEntidad = "SAPCompEnvioProvCAB"
	DataServer = "FAC"
	PrefijoSp  = "SAPCompEnvioProvCAB_"	
*	AutoGenerarMsgBts = .F.		&& Propiedad Vieja para que encole en BizTalk el XML
	UsarBts2004 = .T.   		&& Para que encole en Biztalk el XML
	CorteControl = 3000			&& Si es 0 no hace CorteControl, sino especificar cantidad registros

	
	* Array de nombres de las subentidades POSIBLES
	Protected nomsubent[1]
	nomsubent[1] = "SAPCompEnvioProvDET"
	
	*===================================================================
	Function GenerarControlBlanco(lnIdEmpresa, lnidRegion, ldfhproceso)
	*===================================================================
	
		Return This.i_GenerarControlBlanco(lnIdEmpresa, lnidRegion, ldfhproceso)
		
	ENDFUNC
	
	*===================================================================
	Function i_GenerarControlBlanco(lnIdEmpresa, lnidRegion, ldfhproceso)
	*===================================================================
		LOCAL lcXMLLotes, lcXmlCAB, lcTagCAB 
		Local LCNOMTABLA,LDTSENVIADO,LCXML,LORESAUX,LCREEMTST,LCXMLCONTROL
		
		lcNomTabla = This.NomTabla
		This.NomTabla = 'LotesEnviados'
		This.ProcLeer("LeerControl", lnIdEmpresa, lnidRegion, ldfhproceso)
		This.NomTabla = lcNomTabla

		IF this.IsOk
			lcXMLLotes = This.Res.Save('LotesEnviados')
		Endif
		
		IF This.IsOk
			With This.Global.GetResource()
				.DefaultTableType = 'C'
				.ReqFormats = 'DS.ADO'
				.load(lcXMLLotes)
			ENDWITH
		ENDIF

		IF RECCOUNT('LotesEnviados') = 0
			*****************************
			*!* TABLA DE CABECERA
			*****************************
				CREATE CURSOR SAPCompEnvioProvCAB (Modulo char(3), IdAsiento int, IdEmpresa int, IdRegion int, FhDoc char(24), ;
					Idb int, IdTipoComp int, IdTipoCompDet int, IdMov int, FhImpCont char(24), Referencia char(16), Texto char(50), ;
					Cai N(18), Moneda int, TipoCambio Y, FhConversion char(24), cantreg int, tst char(18), tsd char(10), impctrl Y)

				*-- Año
				ldTSEnviado = LTRIM(STR(Year(DATETIME()))) + '-' 
				*-- Mes
				ldTSEnviado = ldTSEnviado + RIGHT('00' + LTRIM(STR(month(DATETIME()))),2) + '-'
				*-- Día
				ldTSEnviado = ldTSEnviado + RIGHT('00' + LTRIM(STR(day(DATETIME()))),2) + ' '
				*--Hora
				ldTSEnviado = ldTSEnviado + TIME() + '_00000'
				

				SELECT SAPCompEnvioProvCAB
				APPEND BLANK 
				REPLACE ALL Modulo WITH 'FAC', IdAsiento WITH 0, IdEmpresa WITH lnIdEmpresa, IdRegion WITH lnidRegion;
					FhDoc WITH '0000-00-00 00:00:00.000', Idb WITH 0, IdTipoComp WITH 61, IdTipoCompDet WITH 254, ;
					IdMov WITH 0, FhImpCont WITH ldTSEnviado, Referencia WITH '', Texto WITH '', Cai WITH 0, ;
					Moneda WITH 0, TipoCambio WITH 0, FhConversion WITH '0000-00-00 00:00:00.000', cantreg WITH 0, ;
					tst WITH ldTSEnviado, tsd WITH LEFT(ldTSEnviado, 10), impctrl WITH 0 ;
					IN SAPCompEnvioProvCAB
			*****************************
			*!* FIN TABLA DE CABECERA
			*****************************

			****************************
			*!* TABLA DE DETALLE
			****************************
				CREATE CURSOR SAPCompEnvioProvDET (Modulo char(3), IdAsiento int, NroLinea int, ClaveCont int, CuentaSAP char(10), ;
					Idb int, Importe Y, DH char(1), Signo int, IdRegionAdm int, CeCo char(6), CeBe char(6), Sector char(1), ;
					Seccion char(1), Texto char(50), Asignacion char(18), IdentImp char(100), BaseImponible char(1), ;
					CME char(1), DatIVA Y, CondPag char(10), BloqueoPag char(1), ViaPago char(1), FhValor char(24), ;
					IdentRet char(100), FhBaseVto char(24), CalcImp char(1), NomCli char(35), LocCli char(35), ;
					PaisCli char(3), TipoDoc int, NroDoc char(16), TipoImp int)

				SELECT SAPCompEnvioProvDET
				APPEND BLANK 
				REPLACE ALL Modulo WITH 'FAC', IdAsiento WITH 0, NroLinea WITH 0, ClaveCont WITH 0, CuentaSAP WITH '', ;
					Idb WITH 0, Importe WITH 0, DH WITH '', Signo WITH 0, IdRegionAdm WITH 0, CeCo WITH '', CeBe WITH '', ;
					Sector WITH '', Seccion WITH '', Texto WITH '', Asignacion WITH '', IdentImp WITH '', ;
					BaseImponible WITH '', CME WITH '', DatIVA WITH 0, CondPag WITH '', BloqueoPag WITH '', ;
					ViaPago WITH '', FhValor WITH '0000-00-00 00:00:00.000', IdentRet WITH '', ;
					FhBaseVto WITH '0000-00-00 00:00:00.000', CalcImp WITH '', NomCli WITH '', LocCli WITH '', ;
					PaisCli WITH '', TipoDoc WITH 0, NroDoc WITH '', TipoImp WITH 0 ;
					IN SAPCompEnvioProvDET
			****************************
			*!* FIN TABLA DE DETALLE
			****************************

			****************************
			*!* TABLA DE CONTROL
			****************************
				CREATE CURSOR Control (idempresa Int, idregion Int, modulo char(3), fecha char(10), cantreg Int, tsd Char(10), ;
					tst Char(18), impctrl Y)
				
				SELECT Control
				APPEND BLANK 
				REPLACE ALL idempresa WITH lnIdEmpresa, idregion WITH lnIdRegion, modulo WITH 'FAC', ;
					fecha WITH ldTSEnviado, cantreg WITH 0, tst WITH ldTSEnviado, ;
					tsd WITH LEFT(ldTSEnviado, 10), impctrl WITH 0 ;
					IN Control
			****************************
			*!* FIN TABLA DE CONTROL
			****************************
			
			*************************
			* MANDAR DATOS A BIZTALK
			*************************
				IF This.IsOk
					This.REs.Reset
					This.Res.AddCursor('SAPCompEnvioProvCAB')
					This.Res.AddCursor('SAPCompEnvioProvDET')
					lcXml = This.Res.save()
					USE IN SAPCompEnvioProvDET
				ENDIF
			
				IF This.IsOk
					loResAux = This.Global.GetResource() 
					loResAux.SetReqFormats( "TS.ATT" ) 
					loResAux.DefaultTableType = 'C' 
					loResAux.AddCursor( "SAPCompEnvioProvCAB" ) 
					lcXmlCAB = loResAux.Save("SAPCompEnvioProvCAB") 
					lcTagCAB = "SAPCompEnvioProvCAB"
					loResAux.Reset() 
					loResAux = Null 
					USE IN SAPCompEnvioProvCAB
				ENDIF
									
				*-- Genera el mensaje para BizTalk
				If This.IsOk And This.UsarBts2004
					* BusinessObject definido por Martín Francisco así el mapeo que usa para 
					* cierres le sirve para facturación: FAC-Cierre Modulo Upsert SGC
					This.NomEntidadBts = "Cierre Modulo"
					This.GenerarMsgBtsFromTables( lcXml, "Upsert", "I")
				ENDIF
				
*!*					*-- Back Up de XML de Datos
*!*					IF This.IsOk AND !EMPTY(This.MsgBts)
*!*						lcNomArch = "FAC_Prov_DatosBlanco" + LTRIM(STR(lnIdEmpresa)) + "_" + LTRIM(STR(lnIdRegion)) + "_" + LTRIM(STR(lcFecha)) + "_" + LTRIM(STR(lcHora)) + ".xml"
*!*						StrToFile(This.MsgBts, "\\disco\disco\Sectores\IS&T-Servicios\SCG30\Sist GtnComer\Etapa II - Desarrollo\Wp_Tecnología\ADMINISTRACION (Proyecto SAP)\97 XMLs Interfaces Salida\" + lcNomArch)
*!*					Endif

				If This.IsOk
					*This.InvocarT("t_GenerarInterfaceProv",lcXml, lnIdEmpresa, lnIdRegion, ldTSEnviado)
					lcReemTST = This.InvocarT("t_GenerarInterfaceProv",lnIdEmpresa, lnIdRegion, ldTSEnviado, lcXmlCAB, lcTagCAB, ldTSEnviado)
				ENDIF
			*****************************
			* FIN MANDAR DATOS A BIZTALK
			*****************************
			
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
						This.NomEntidadBts = "Cierre Modulo"
						This.GenerarMsgBtsFromTables(lcXmlControl, "Control Upsert", "I")
					ENDIF
					
*!*						*-- Back Up de XML de Datos
*!*						IF This.IsOk AND !EMPTY(This.MsgBts)
*!*							lcNomArch = "FAC_Prov_ControlBlanco_" + LTRIM(STR(lnIdEmpresa)) + "_" + LTRIM(STR(lnIdRegion)) + "_" + LTRIM(STR(lcFecha)) + "_" + LTRIM(STR(lcHora)) + ".xml"
*!*							StrToFile(This.MsgBts, "\\disco\disco\Sectores\IS&T-Servicios\SCG30\Sist GtnComer\Etapa II - Desarrollo\Wp_Tecnología\ADMINISTRACION (Proyecto SAP)\97 XMLs Interfaces Salida\" + lcNomArch)
*!*						Endif
		
					If This.IsOk
						This.InvocarT("t_EnvioXMLControl", lcReemTST)
					ENDIF
				ENDIF
			*********************
			* FIN XML DE CONTROL
			*********************

		ENDIF
		
		Return Iif( This.IsOk, '', Null )
		
	ENDFUNC	
	
	
	
	*===================================================================
	FUNCTION Leer_CompsNuevos(lnIdEmpresa, lnidRegion)
	*===================================================================
		
		RETURN This.i_Leer_CompsNuevos(lnIdEmpresa, lnidRegion)

	ENDFUNC	
	*===================================================================
	FUNCTION i_Leer_CompsNuevos(lnIdEmpresa, lnidRegion)
	*===================================================================
		LOCAL lcXML

		This.ProcLeer( ,lnIdEmpresa, lnidRegion)
		IF this.IsOk
			lcXML = This.Res.Save('SAPCompEnvioProvCAB')
		ENDIF

		RETURN This.GenerarInterfaceProv (lnIdEmpresa, lnidRegion, lcXML)

	ENDFUNC	
	
	*===================================================================
	FUNCTION i_Leer_ReprocesarLote(lnIdEmpresa, lnidRegion, lnIdLote)
	*===================================================================
		LOCAL lcXML
		
		This.ProcLeer( "LeerCompsLote", lnIdLote)

		IF this.IsOk
			lcXML = This.Res.Save('SAPCompEnvioProvCAB')
		ENDIF

		RETURN This.GenerarInterfaceProv (lnIdEmpresa, lnidRegion, lcXML)
	ENDFUNC
	
	*===================================================================
*	FUNCTION i_Leer_ReprocesarComp(lnIdEmpresa, lnidRegion, lnIdTipoComp, lnIdb, lnIdMov)
	FUNCTION i_Leer_ReprocesarComp(lnIdEmpresa, lnidRegion, lcXml, lcTag)
	*===================================================================
		LOCAL lcXML

		*This.ProcLeer( "LeerComp", lnIdTipoComp, lnIdb, lnIdMov)
		This.ProcLeer( "LeerComp", lcXml, lcTag)

		IF this.IsOk
			lcXML = This.Res.Save('SAPCompEnvioProvCAB')
		ENDIF

		RETURN This.GenerarInterfaceProv (lnIdEmpresa, lnidRegion, lcXML)
	ENDFUNC
	
	
	
	*===================================================================
	FUNCTION i_Leer_Lotes(lnIdEmpresa, lnidRegion, lnNroLote, lcNombreLote, lnIdTipoComp, lnIdb, lnIdMov)
	*===================================================================
		LOCAL lcXML

		This.ProcLeerEx( "LeerLotes", lnIdEmpresa, lnidRegion, lnNroLote, lcNombreLote, lnIdTipoComp, lnIdb, lnIdMov)

		IF this.IsOk
			lcXML = This.Res.Save('SAPCompEnvioProvCAB')
		ENDIF

		Return Iif(This.IsOk, This.Res.Save(), Null)
	ENDFUNC
	
	*===================================================================
	FUNCTION i_Leer_LotesComps(lnIdEmpresa, lnIdRegion, lnIdLote)
	*===================================================================
		LOCAL lcXML

		This.ProcLeer( "LeerLotesComps", lnIdEmpresa, lnIdRegion, lnIdLote)

		IF this.IsOk
			lcXML = This.Res.Save('SAPCompEnvioProvCAB')
		ENDIF

		Return Iif(This.IsOk, This.Res.Save(), Null)
	ENDFUNC


	*===================================================================
	*Alejandra Ruiz-Lee los comprobantes que van a ser restaurados.
	FUNCTION i_LeerCompRes(lcXml, lcTag)
	*===================================================================
		LOCAL lcXML
		This.ProcLeer( "LeerCompRes", lcXml, lcTag)
		Return Iif(This.IsOk, This.Res.Save(), Null)
	ENDFUNC
	
	*===================================================================
	Function GenerarInterfaceProv(lnIdEmpresa, lnidRegion, lcXml)
	*===================================================================

		Return This.i_GenerarInterfaceProv(lnIdEmpresa, lnidRegion, lcXml)

	ENDFUNC

	*===================================================================
	Function LeerIdLoteSiguiente()
	*===================================================================
		Local lcXMLUltIdLote, lnIdLote
		Local LCNOMTABLA
		
		lcNomTabla = This.NomTabla
		This.NomTabla = 'UltIdLote'	
		This.ProcLeer( "LeerIdLote",)
		This.NomTabla = lcNomTabla

		If This.IsOk
			lcXMLUltIdLote = This.Res.Save('UltIdLote')
		Endif

		If This.IsOk
			With This.Global.GetResource()
				.DefaultTableType = 'C'
				.ReqFormats = 'DS.ADO'
				.Load(lcXMLUltIdLote)
			Endwith
		Endif

		IF RECCOUNT('UltIdLote') > 0
			lnIdLote = UltIdLote.IdLote + 1
		ENDIF
		
		RETURN IIF(This.IsOk, lnIdLote, 0)
			
	ENDFUNC
	
	*===================================================================
	Function t_GenerarInterfaceProv( lnIdEmpresa, lnIdRegion, ldTSEnviado, lcXmlCAB, lcTagCAB, lcReemTST)
	*===================================================================
		LOCAL lnIdLote
		

		*-- Inserta en la tabla de Control de Envio
		lnIdLote = This.ProcEjecutarRet("InsertarControl", lnIdEmpresa, lnidRegion, ldTSEnviado)
		IF NOT This.IsOk		
*			This.Err.setnew( 123, 'No se pudo Insertar en tabla de Control')
			This.Err.SetFrom( This.Err, This.Err.Value)
		ENDIF
		 
		lcReemTST = LEFT(lcReemTST, 12) + '_' + RIGHT('00000' + lnIdLote,5)
		This.ReplaceFieldBTS("SAPCompEnvioProvCAB", "tst", lcReemTST)
		
		IF This.IsOk
			IF NOT This.ProcEjecutar("InsertarLote", lnIdEmpresa, lnIdRegion, lnIdLote, lcXmlCAB, lcTagCAB)
				This.Err.SetFrom( This.Err, This.Err.Value)
			ENDIF
		ENDIF

		Return Iif( This.IsOk, lcReemTST, NULL )
	ENDFUNC
	
	*===================================================================
	Function t_EnvioXMLControl(lcReemTST)
	*===================================================================
	* Función para que se pueda mandar el XML de Control
	*-------------------------------------------------------------------

		This.ReplaceFieldBTS("Control", "tst", lcReemTST)
		
		Return IIF(This.IsOk, '', NULL)
	ENDFUNC
	
	*===================================================================
	Function t_EnvioXMLControlProvLotes( )
	*===================================================================
	* Función para que se pueda mandar el XML de Control de lotes
	*-------------------------------------------------------------------
		Return ''
	ENDFUNC
	
	*===================================================================
	Function CambiaNombresXML( lcXml )
	* Cambia los nombres de los campos del XML para BizTalk
	*===================================================================
		lcxml = Strtran(lcXml,'modulo','Modulo')
		lcxml = Strtran(lcXml,'idasiento','IdAsiento')
		lcxml = Strtran(lcXml,'idempresa','IdEmpresa')
		lcxml = Strtran(lcXml,'idregion','IdRegion')
		lcxml = Strtran(lcXml,'fhdoc','FhDoc')
		lcxml = Strtran(lcXml,'idb','Idb')
		lcxml = Strtran(lcXml,'idtipocomp','IdTipoComp')
		lcxml = Strtran(lcXml,'idtipocompdet','IdTipoCompDet')
		lcxml = Strtran(lcXml,'idmov','IdMov')
		lcxml = Strtran(lcXml,'fhimpcont','FhImpCont')
		lcxml = Strtran(lcXml,'referencia','Referencia')
		lcxml = Strtran(lcXml,'texto','Texto')
		lcxml = Strtran(lcXml,'cai','Cai')
		lcxml = Strtran(lcXml,'moneda','Moneda')
		lcxml = Strtran(lcXml,'tipocombio','TipoCambio')
		lcxml = Strtran(lcXml,'fhconversion','FhConversion')
		lcxml = Strtran(lcXml,'ts','TS')
		lcxml = Strtran(lcXml,'nroxml','NroXML')
		lcxml = Strtran(lcXml,'tsd','Tsd')
		lcxml = Strtran(lcXml,'TSt','tst')
	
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
							+ "cantidad N(18,3), costounitario Y"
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
	Function GenerarControlProvLotes(lnIdEmpresa, lnidRegion, ldfhproceso)
	*===================================================================
	
		Return This.i_GenerarControlProvLotes(lnIdEmpresa, lnidRegion, ldfhproceso)
		
	ENDFUNC

	*===================================================================
	Function i_GenerarControlProvLotes(lnIdEmpresa, lnidRegion, ldfhproceso)
	*===================================================================
	Local lcXMLLotes, nCantLotes, ldTSEnviado
	Local LCNOMTABLA, LCXMLCONTROL

	lcNomTabla = This.NomTabla
	This.NomTabla = 'LotesEnviados'
	This.ProcLeer("LeerControl", lnIdEmpresa, lnidRegion, ldfhproceso)
	This.NomTabla = lcNomTabla

	If This.IsOk
		lcXMLLotes = This.Res.Save('LotesEnviados')
	Endif

	If This.IsOk
		With This.Global.GetResource()
			.DefaultTableType = 'C'
			.ReqFormats = 'DS.ADO'
			.Load(lcXMLLotes)
		Endwith
	Endif

	Select LotesEnviados
	Calculate Cnt() To nCantLotes
	If nCantLotes > 0
		*-- Año
		ldTSEnviado = LTRIM(STR(Year(DATETIME()))) + '-' 
		*-- Mes
		ldTSEnviado = ldTSEnviado + RIGHT('00' + LTRIM(STR(month(DATETIME()))),2) + '-'
		*-- Día
		ldTSEnviado = ldTSEnviado + RIGHT('00' + LTRIM(STR(day(DATETIME()))),2) + ' '
		*--Hora
		ldTSEnviado = ldTSEnviado + TIME()

		****************************
		*!* TABLA DE CONTROL
		****************************
		Create Cursor Control (IdEmpresa Int, IdRegion Int, Modulo Char(3), fecha Char(10), cantreg Int, tsd Char(10), ;
			tst Char(8), impctrl Y)

		Select Control
		Append Blank
		Replace ALL IdEmpresa With lnIdEmpresa, IdRegion With lnidRegion, Modulo With 'FAC', ;
			fecha With ldTSEnviado, cantreg With nCantLotes, tst With Right(ldTSEnviado,8), ;
			tsd With Left(ldTSEnviado, 10), impctrl With 0 ;
			IN Control
		****************************
		*!* FIN TABLA DE CONTROL
		****************************

		*****************
		* XML DE CONTROL
		*****************
		If This.IsOk
			With This.Global.GetResource()
				.DefaultTableType = 'C'
				.ReqFormats = 'DS.ADO'
				.AddCursor('Control')
				lcXmlControl = .Save()
				Use In Control
			Endwith
		Endif

		If This.IsOk
			*-- Genera el XML de Control de lotes para BizTalk
			If This.IsOk And This.UsarBts2004
				This.NomEntidadBts = "Cierre Modulo"
				This.GenerarMsgBtsFromTables(lcXmlControl, "Control Upsert", "I")
			Endif

			*!*						*-- Back Up de XML de Datos
			*!*						IF This.IsOk AND !EMPTY(This.MsgBts)
			*!*							lcNomArch = "FAC_Prov_ControlLotes_" + LTRIM(STR(lnIdEmpresa)) + "_" + LTRIM(STR(lnIdRegion)) + "_" + LTRIM(STR(lcFecha)) + "_" + LTRIM(STR(lcHora)) + ".xml"
			*!*							StrToFile(This.MsgBts, "\\disco\disco\Sectores\IS&T-Servicios\SCG30\Sist GtnComer\Etapa II - Desarrollo\Wp_Tecnología\ADMINISTRACION (Proyecto SAP)\97 XMLs Interfaces Salida\" + lcNomArch)
			*!*						Endif

			If This.IsOk
				This.InvocarT("t_EnvioXMLControlProvLotes")
			Endif
		Endif
		*********************
		* FIN XML DE CONTROL
		*********************
	Endif

	Return Iif( This.IsOk, '', Null )

Endfunc

	*==========================================================================================
	Function ComprobanteEnviado(lnIdEmpresa, lnidRegion, lnIdb, lnIdMov, lnIdTipoCompDet)
	*==========================================================================================
	
		Return This.i_ComprobanteEnviado(lnIdEmpresa, lnidRegion, lnIdb, lnIdMov, lnIdTipoCompDet)
		
	ENDFUNC

	*============================================================================================
	Function i_ComprobanteEnviado(lnIdEmpresa, lnidRegion, lnIdb, lnIdMov, lnIdTipoCompDet)
	*============================================================================================
	** Alejandro Valente 27/10/2006 Traigo datos si el comprobante se envió a SAP
		Return This.ProcEjecutarRet("ComprobanteEnviado", lnIdEmpresa, lnidRegion, lnIdb, lnIdMov, lnIdTipoCompDet)
	ENDFUNC
	
	
							
	
	*===============================================================================
	Function CompsProvEnviados(lcxmlerr,lcterminal,lcReqFormats)	
	*(09/09/2008)Silvio Justiniano: Lee y genera el archivo (Fac.txt)
	*con los comprobantes enviados a SAP en un período determinad.(Interfaz Proveedor) 
	*04/06/2013 ERS 2774  Leonardo Ranieli, Baufest Declaración de Variables: lcFecha
	*===============================================================================
		LOCAL lcParametro, lcPathControl, loParametro, lcXmlStruct
		Local lcFecha
		SET STEP ON 
		&& Traemos el path y del archivo Fac.txt
		loParametro  = This.CrearNuevaEnt("ParametrosImp")
		If This.IsOk
			lcPathControl= ALLTRIM(loParametro.ObtenerParam(18))
			If Not loParametro.IsOk 
				This.Err.SetFrom(loParametro.Err) 
			EndIf
		ENDIF
		loParametro = null
		*Mantis 0020834: Facturacion - Modificacion Formato archivo control de Facturacion Incio
		*CREATE CURSOR Archivo (registro C(56))
		CREATE CURSOR Archivo (registro C(67))
		*Mantis 0020834: Facturacion - Modificacion Formato archivo control de Facturacion Fin
		*--Ejecutamos el SP
		This.Res.ReqFormats = 'TS.ATT'
		If This.proclistar("ListarCompsProvEnviados")
			IF This.IsOk
				lcXmlStruct = "CompsEnviados C(25)" && ORIGINAL		
				lcXmlStruct = "CompsEnviados C(25), fecha datetime, region C(1)" && NUEVO mediante LOGE005			
				With This.Global.GetResource()
					.SetTableDef("CompsEnviados", , ,"CompsEnviados", lcXmlStruct)
					.ReqFormats = "DS.ADO"
					.DefaultTableType = 'C'
					.Load(This.res.Save())
				ENDWITH
			ENDIF 	
		ENDIF

		*--Copiamos el archivo en el home especificado
		IF USED("CompsEnviados")
			SELECT CompsEnviados
			* Modificado por Claudio A. Massara en fecha 14/05/2012 mediante LOGE005_LOG_SGL
			* se solicitó agregar los campos fecha y region, separados con una tabulacion
			* y que queden ordenados secuencialmente
			SCAN 
				lcFecha = Alltrim(Str(Year(fecha)))+Padl(Alltrim(Str(Month(fecha))),2,'0')+Padl(Alltrim(Str(Day(fecha))),2,'0')
				*SET STEP ON 
				*idparte = Alltrim(CompsEnviados) + Chr(9) + lcFecha + Chr(9) + Alltrim(region)
				*Mantis 0020834: Facturacion - Modificacion Formato archivo control de Facturacion Incio
				idparte = Alltrim(CompsEnviados) + SPACE(34) +'N'+lcFecha + Alltrim(region)
				SELECT Archivo
					APPEND BLANK IN Archivo
					Replace registro WITH idparte 
				SELECT CompsEnviados
			ENDSCAN 
			*Select Archivo	
			*----------		
			*-- Guarda el path en donde se dejaran los archivos
			lcNombreArchivo = "["+lcPathControl+"] type sdf"

			*- Subo el archivo a la carpeta
			this.Grabartxt('Archivo', lcNombreArchivo)
			If Not This.IsOk
				This.Err.Reset()
			ENDIF
			*Mantis 0020834: Facturacion - Modificacion Formato archivo control de Facturacion Fin
		ENDIF	

		Return Iif(This.isok, This.res.Save(), Null)
	ENDFUNC 
	*===================================================================
	**Mantis 0020834: Facturacion - Modificacion Formato archivo control de Facturacion Incio
		Function Grabartxt(lcAlias, lcNomArch)
			* Graba archivo el txt
			*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
			SELECT (lcAlias)
			This.Err.Do("Copy To " + lcNomArch)
		ENDFUNC
	**Mantis 0020834: Facturacion - Modificacion Formato archivo control de Facturacion Fin
	*===================================================================
	*===================================================================
	Function i_PrepararDatos(lcXml)
	*===================================================================
		LOCAL lcXMLDET
		LOCAL lcXMLAsientos, lcTagXMLAsientos
		
			With This.Global.GetResource()
				.DefaultTableType = 'C'
				.ReqFormats = 'DS.ADO'
				.load(lcXml)
			ENDWITH
			
		
		IF USED("SAPCompEnvioProvCAB")	
			SELECT IdAsiento FROM SAPCompEnvioProvCAB INTO CURSOR Asientos
			Count To liCantidad
				
			If liCantidad > 0
				WITH This.Global.GetResource()
					.DefaultTableType = 'C'
					.ReqFormats = 'TS.ATT'
					.AddCursor('Asientos')
					lcXMLAsientos= .save()
					lcTagXMLAsientos = 'Asientos'
					USE IN Asientos
				ENDWITH
				
			 	IF This.IsOk
					*-- Obtengo los detalles
					This.Res.Reset()
						With This.CrearSubEnt(This.NomSubEnt[1])
							.LeerxXML(lcXMLAsientos, lcTagXMLAsientos)
							IF !.IsOk
									This.Err.SetFrom( .Err, .Err.Value)
								ENDIF
							ENDWITH
				EndIf								
							
				lcXMLDET = this.res.save('SAPCompEnvioProvDET')
				With This.Global.GetResource()
					.defaulttabletype = 'C'
					.ReqFormats = 'DS.ADO'
					.Load(lcXMLDET)
				ENDWITH

				Create Cursor Control (idempresa Int, idregion Int, modulo char(3), fecha Date, cantreg Int, tsd Char(10), tst Char(18), impctrl Y)
		
			ENDIF
		ENDIF 
		
	Return Iif(This.isok, lcXMLDET, Null)			
							
	ENDFUNC
	
	*===================================================================
	Function i_PrepararComprobante(lnIdEmpresa, lnIdRegion)
	*===================================================================
	LOCAL lcXml
	Local LCFECHA, LCHORA, LCFECHAIMP
	LOCAL ldFhImpCont, ldTSEnviado
		*PREPARO LOS ESTRUCTURAS PARA CONTROL
		
	IF USED("Control")
		
		SELECT SAPCompEnvioProvDET
		SUM Importe+DatIVA FOR DH = 'D' TO liImpCtrl
		

		* PARAMETROS: EMPRESA, REGION, TS
		IF This.IsOk
			SELECT IdEmpresa, IdRegion, MAX(Ts) as Ts FROM SAPCompEnvioProvCAB ;
			GROUP BY IdEmpresa, IdRegion INTO CURSOR Ts

			SELECT Ts
			ldTSEnviado = Ts.Ts
			lnIdEmpresa = Ts.IdEmpresa
			lnIdRegion  = Ts.IdRegion
			USE IN Ts
		ENDIF
		
		*Extructura para enviar a BizTalk
		SELECT a.Modulo,a.IdAsiento,a.IdEmpresa,a.IdRegion,a.FhDoc,a.Idb,a.IdTipoComp,a.IdTipoCompDet,;
		a.IdMov,a.FhImpCont, a.Referencia, a.Texto,a.Cai, a.Moneda, a.TipoCambio, a.FhConversion,;
		b.cantreg, b.tst, b.tsd, b.impctrl;
		FROM SAPCompEnvioProvCAB a left JOIN Control  b ON a.idempresa = b.idempresa ;
		INTO CURSOR SAPCompEnvioProvCAB ReadWrite
		COUNT TO liCantReg
		
		IF This.IsOk
			SELECT SAPCompEnvioProvCAB
			GO TOP
			ldFhImpCont = SAPCompEnvioProvCAB.FhImpCont
		ENDIF
		
		* LLENO DATOS PARA EL CONTROL
		IF This.IsOk
			lcFecha	= LEFT(ldTSEnviado, 10)
			lcHora	= RIGHT(ldTSEnviado, 13) + '_00000' &&+ RIGHT('00000' + ALLTRIM(STR(lnIdLote)),5)
			lcFechaImp = SUBSTR(ldFhImpCont, 9,2) + "/" + SUBSTR(ldFhImpCont, 6,2) + "/" + LEFT(ldFhImpCont, 4)
			REPLACE ALL cantreg 	WITH liCantReg	IN SAPCompEnvioProvCAB 
			REPLACE ALL tsd 		WITH lcFecha 	IN SAPCompEnvioProvCAB
			REPLACE ALL tst 		WITH lcHora 	IN SAPCompEnvioProvCAB
			REPLACE ALL impctrl		WITH liImpCtrl	IN SAPCompEnvioProvCAB

			SELECT Control 
			APPEND BLANK 
			REPLACE ALL idempresa	WITH lnIdEmpresa IN Control 
			REPLACE ALL idregion	WITH lnIdRegion	 IN Control 
			REPLACE ALL modulo		WITH 'FAC'		 IN Control 
			REPLACE ALL fecha		WITH CTOT(lcFechaImp)	IN Control 
			REPLACE ALL cantreg		WITH liCantReg	 IN Control
			REPLACE ALL tsd			WITH lcFecha 	 IN Control 
			REPLACE ALL tst			WITH lcHora 	 IN Control 
			REPLACE ALL impctrl		WITH liImpCtrl	 IN Control 	
		ENDIF
		
		* MANDAR DATOS A BIZTALK
		IF This.IsOk
			This.REs.Reset
			This.Res.AddCursor('SAPCompEnvioProvCAB')
			This.Res.AddCursor('SAPCompEnvioProvDET')
			lcXml = This.Res.save()
		ENDIF

	ELSE 
		lcXml=null
										
	ENDIF
	
	Return Iif(This.isok, lcXml, Null) 

ENDFUNC

	*===================================================================
	*Genero XML de Control para Biztalk
	Function i_PrepararControl(lcReemTST)
	*04/06/2013 ERS 2774  Leonardo Ranieli, Baufest Declaración de Variables: lcXmlControl
	*===================================================================
		Local lcXmlControl
		WITH This.Global.GetResource()
			.DefaultTableType = 'C'
			.ReqFormats = 'DS.ADO'
			.AddCursor('Control')
			lcXmlControl = .save()
*!*			Diego Piña (2009-08-28): Modificado a ZAP IN porque sino en el segundo ciclo del método "GenerarInterfaceProv"
*!*				cuando ingresa al servicio i_PrepararDatos, al no existir el cursor "Control" dejaba el xml de datos en nulo.
*!*				Ahora solamente se borra el contenido del cursor dejandolo vivo para volver a utilizar.
*!*			USE IN Control
			ZAP IN Control
		ENDWITH
			
		If This.IsOk And This.UsarBts2004
			This.NomEntidadBts = "Cierre Modulo"
			This.GenerarMsgBtsFromTables(lcXmlControl, "Control Upsert", "I")
		ENDIF

		If This.IsOk
			This.InvocarT("t_EnvioXMLControl", lcReemTST)
		ENDIF
	
	ENDFUNC
	*===================================================================
	*Genero XML de Control para Biztalk
	Function i_InsertControl( lnIdEmpresa, lnIdRegion, ldTSEnviado, lcXmlCAB, lcTagCAB, lcReemTST)
	*===================================================================
		LOCAL lcReemTST
		lcReemTST=This.t_GenerarInterfaceProv(lnIdEmpresa, lnIdRegion, ldTSEnviado, lcXmlCAB, lcTagCAB, lcReemTST)
		Return Iif(This.isok, lcReemTST, Null)
	ENDFUNC	
		
		
	*===================================================================
	*Generar XML Recibe original empresa region xml
	Function i_GenerarInterfaceProv( lnIdEmpresa, lnIdRegion, lcXmlCAB)
	*04/06/2013 ERS 2774  Leonardo Ranieli, Baufest Declaración de Variables: lnTsEnviado, lcTag
	*===================================================================
		LOCAL lcXMLCabecera, lcXml,lcXmlDET
		LOCAL lcReemTST
		LOCAL lcNomArch
		LOCAL lcXmlCAB, lcTagCAB, lcXmlDET, lcTagDET
		Local LCXML, LCXMLCONTROL,LIPUNTERO,LICONTADOR,LIIDASIENTOINI,LITOPE,LIIDASIENTOFIN
		LOCAL LORESAUX
		Local lnTsEnviado, lcTag
		

		IF This.IsOk
			With This.Global.GetResource()
				.DefaultTableType = 'C'
				.ReqFormats = 'DS.ADO'
				.load(lcXmlCAB)
			ENDWITH
		ENDIF

		lcXmlDET=This.i_PrepararDatos(lcXmlCAB)
		
	
		IF USED('Control')
	*-- CORTE DE CONTROL POR CANTIDAD
			IF This.CorteControl = 0  AND This.IsOk
		
				*Preparo el Xml que se envia a Biztalk
				lcXml=this.i_PrepararComprobante(lnIdEmpresa, lnidRegion)
							
				*-- Genera el mensaje para BizTalk
				If This.IsOk And This.UsarBts2004
					This.NomEntidadBts = "Cierre Modulo"
					This.GenerarMsgBtsFromTables( lcXml, "Upsert", "I")
				ENDIF
				
				If This.IsOk
					lcReemTST = This.InvocarT("t_GenerarInterfaceProv",lnIdEmpresa, lnIdRegion, ldTSEnviado, lcXmlCAB, lcTagCAB, lcHora)
				Endif	

				*Envio xml Control
				This.i_PrepararControl(lcReemTST)

			ELSE
		
				**Backup de los cursores 
				SELECT a.*, b.cantreg, b.tsd, b.tst, b.impctrl ;
				FROM SAPCompEnvioProvCAB a LEFT JOIN Control b ON a.idempresa= b.idempresa;
				INTO CURSOR SAPCompEnvioProvCABAux
			
				SELECT * FROM SAPCompEnvioProvDET INTO CURSOR SAPCompEnvioProvDETAux
				USE IN SAPCompEnvioProvCAB
				USE IN SAPCompEnvioProvDET
				
				IF this.IsOk

					SELECT IdAsiento, (count(nrolinea) + 1) as CantLineas ;
					FROM SAPCompEnvioProvDETAux GROUP BY IdAsiento ;
					INTO CURSOR RegTotal

					Count To liTope
					liPuntero = 1
					liContador = 0
					liIdAsientoINI = 0
					liTope = liTope + 1

					DO WHILE liTope >= liPuntero && Recorro todos los IdAsientos	
						Select * From RegTotal Where Recno() = liPuntero INTO CURSOR RegTotalAux
					*-- Le asigno el IdAsiento inicial si es la primera vez que se mete
						IF liIdAsientoINI = 0
							liIdAsientoINI = RegTotalAux.IdAsiento
							liIdAsientoFIN = RegTotalAux.IdAsiento
						ENDIF

						IF ((liContador + RegTotalAux.CantLineas) < This.CorteControl) AND (liTope > liPuntero) && Todavía no superó el límite de registros
							liIdAsientoFIN = RegTotalAux.IdAsiento
							liContador = liContador + RegTotalAux.CantLineas
						ELSE && Llegó al límite de registros
							IF (liContador + RegTotalAux.CantLineas) = This.CorteControl
								liIdAsientoFIN 	= RegTotalAux.IdAsiento
								liContador 		= liContador + RegTotalAux.CantLineas
							ELSE
								IF liTope > liPuntero
									liPuntero = liPuntero - 1
								ENDIF
							ENDIF
					
							 
							*--Cargo los cursores Cab y Det
							SELECT Modulo,IdAsiento,IdEmpresa,IdRegion,FhDoc,Idb,IdTipoComp,IdTipoCompDet,;
							IdMov,FhImpCont, Referencia, Texto, Cai, Moneda, TipoCambio, FhConversion,Ts;
							From SAPCompEnvioProvCABAux ;
							WHERE IdAsiento >= liIdAsientoINI AND IdAsiento <= liIdAsientoFIN ;
							INTO CURSOR SAPCompEnvioProvCAB ReadWrite
			
							SELECT a.Modulo, a.IdAsiento, a.NroLinea, a.ClaveCont, a.CuentaSAP, a.Idb,;
							a.Importe, a.DH,a.Signo, a.IdRegionAdm, a.CeCo, a.CeBe, a.Sector, a.Seccion,;
							a.Texto, a.Asignacion,a.IdentImp, a.BaseImponible, a.CME, a.DatIVA, a.CondPag,; 
							a.BloqueoPag, a.ViaPago, a.FhValor, a.IdentRet, a.FhBaseVto, a.CalcImp,; 
							a.NomCli, a.LocCli, a.PaisCli, a.TipoDoc, a.NroDoc, a.TipoImp;				
							From SAPCompEnvioProvDETAux a; 
							INNER JOIN SAPCompEnvioProvCAB b ON a.IdAsiento = b.IdAsiento ;
							INTO CURSOR SAPCompEnvioProvDET ReadWrite		
							
							*Preparo el Xml que se envia a Biztalk
							lcXml=this.i_PrepararComprobante(lnIdEmpresa, lnidRegion)
						
		
							*-- Genera el mensaje para BizTalk
							If This.IsOk And This.UsarBts2004
								This.NomEntidadBts = "Cierre Modulo"
								This.GenerarMsgBtsFromTables( lcXml, "Upsert", "I")
							ENDIF
							
							
							If !ISNULL(lcXml)
								SELECT SAPCompEnvioProvCAB
								*!* Tomo los parametro 
								lnTsEnviado= tsd  + ' ' + SUBSTR(tst,1,13)
								lcTag='SAPCompEnvioProvCAB'
								
								loResAux = This.Global.GetResource() 
								loResAux.SetReqFormats( "TS.ATT" ) 
								loResAux.DefaultTableType = 'C' 
								loResAux.AddCursor( "SAPCompEnvioProvCAB" ) 
								lcXmlCAB = loResAux.Save("SAPCompEnvioProvCAB") 
								lcTagCAB = "SAPCompEnvioProvCAB"
								loResAux.Reset() 
								loResAux = Null 
							*	USE IN SAPCompEnvioProvCAB
					 
								If This.IsOk
									lcReemTST=This.InvocarT("t_GenerarInterfaceProv",IdEmpresa,IdRegion,lnTsEnviado,lcXmlCab,lcTag,tst)	
								ENDIF 
													
								*Envio xml Control
								IF This.IsOk						
									This.i_PrepararControl(lcReemTST)
								ENDIF
							ENDIF					
							
							liIdAsientoINI = 0
							liIdAsientoFIN = 0
							liContador = 0
							
						ENDIF
						liPuntero = liPuntero + 1
						USE IN RegTotalAux
					ENDDO	
				ENDIF 
			ENDIF 
		 ENDIF 	

		Return Iif( This.IsOk, '', Null )
		EndfUNC	
	
	ENDDEFINE
	
************************************************************************************
DEFINE CLASS SAPCompEnvioProvCAB As cwrapper OlePublic
************************************************************************************

	*===============================================================================
	Function ComprobanteEnviado(lcxmlerr,lcterminal,lcReqFormats,lnIdEmpresa, lnidRegion, lnIdb, lnIdMov, lnIdTipoCompDet)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_ComprobanteEnviado(lnIdEmpresa, lnidRegion, lnIdb, lnIdMov, lnIdTipoCompDet);
			))
	Endfunc
	*===============================================================================
	*===============================================================================
	Function GenerarInterfaceProv(lcxmlerr,lcterminal,lcReqFormats,lnIdEmpresa, lnidRegion)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_GenerarInterfaceProv(lnIdEmpresa, lnidRegion);
			))
	Endfunc
	*===============================================================================
	*===============================================================================
	Function Leer_CompsNuevos(lcxmlerr,lcterminal,lcReqFormats,lnIdEmpresa, lnidRegion)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_Leer_CompsNuevos(lnIdEmpresa, lnidRegion);
			))
	Endfunc
	*===============================================================================	
	*===============================================================================
	Function Leer_ReprocesarLote(lcxmlerr, lcterminal, lcReqFormats, lnIdEmpresa, lnidRegion, lnIdLote)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_Leer_ReprocesarLote(lnIdEmpresa, lnidRegion, lnIdLote);
			))
	Endfunc
	*===============================================================================	
	*===============================================================================
	*Function Leer_ReprocesarComp(lcxmlerr, lcterminal, lcReqFormats, lnIdEmpresa, lnidRegion, lnIdTipoComp, lnIdb, lnIdMov)
	Function Leer_ReprocesarComp(lcxmlerr, lcterminal, lcReqFormats, lnIdEmpresa, lnidRegion, lcXml, lcTag)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*			Return This.retornarresultado( @lcxmlerr, ;
*!*				Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
*!*				This.bizent.i_Leer_ReprocesarComp(lnIdEmpresa, lnidRegion, lnIdTipoComp, lnIdb, lnIdMov);
*!*			))
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_Leer_ReprocesarComp(lnIdEmpresa, lnidRegion, lcXml, lcTag);
			))
	ENDFUNC
	*===============================================================================
	*===============================================================================
	Function Leer_Lotes(lcxmlerr, lcterminal, lcReqFormats, lnIdEmpresa, lnidRegion, lnNroLote, lcNombreLote, lnIdTipoComp, lnIdb, lnIdMov)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_Leer_Lotes(lnIdEmpresa, lnidRegion, lnNroLote, lcNombreLote, lnIdTipoComp, lnIdb, lnIdMov);
			))
	ENDFUNC	
	*===============================================================================
	*===============================================================================
	Function Leer_LotesComps(lcxmlerr, lcterminal, lcReqFormats, lnIdEmpresa, lnIdRegion, lnIdLote)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_Leer_LotesComps(lnIdEmpresa, lnIdRegion, lnIdLote);
			))
	ENDFUNC	
	*===============================================================================
	*===============================================================================
	*(09/09/2008)Silvio Justiniano: Lee y genera el archivo (Fac.txt)
	*con los comprobantes enviados a SAP en un período determinad.(Interfaz Proveedor) 							
	*===============================================================================
	Function CompsProvEnviados(lcxmlerr,lcterminal,lcReqFormats)	
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.CompsProvEnviados()))
	EndFunc 
	*===============================================================================
	Function LeerCompRestaurado(lcxmlerr, lcterminal, lcReqFormats, lcXml, lcTag)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_LeerCompRestaurado(lcXml, lcTag);
			))
	ENDFUNC	

ENDDEFINE
