* Res.Prg
* Definicion de clases especializadas Res...
* (subclases de CRes preparadas con estructura fija de tablas)
*============================================================
Define Class ResEJEMPLO as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , , , "IdCliente I, Nombre C(30)")
	EndProc 
EndDefine 
*============================================================
*============================================================
Define Class ResTipoArtiPruebaLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , , , "IdTipoArti I, Descripcion C(50)")
	EndProc 
EndDefine 
*============================================================
*============================================================
Define Class ResTipoDoclista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , , , "Numero I, Nombre C(50)")
	EndProc 
EndDefine 
*============================================================
*============================================================
Define Class ResPruebaLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , , , "numero I, nombre C(40)")
	EndProc 
EndDefine 
*============================================================
*============================================================
Define Class ResCabeceraLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef(0, , ,"Cabecera" , "idFactura I, nombre C(40)")
	EndProc 
EndDefine 
*============================================================
Define Class ResFacDetalleLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef("CAbecera"  , , , ,"IdSector I, Descripcion C(50)")
		This.SetTableDef("FacDetalle", , , ,"idRenglon I,idFactura I,Detalle C(40),Precio n(10,2),nombre c(40)")
	EndProc 
EndDefine 
*============================================================
Define Class ResAccesoLista as CRes
	DefaultMethod = "ListarEmpRegxPaisUsrOp"
	Procedure SetupTables()
		This.SetTableDef( 'EmpReg', , , "EmpresaRegion","IdRegion I, IdEmpresa I, Region C(30), Empresa C(30),Estado C(1)")		
	Endproc
EndDefine
*============================================================
Define Class ResAcceso_Lista as CRes
	DefaultMethod = "ListarEmpRegxPaisUsrOp"
	Procedure SetupTables()
		This.SetTableDef( 'EmpReg', , , "EmpresaRegion","IdRegion I, IdEmpresa I, Region C(30), Empresa C(30),Estado C(1)")		
	Endproc
EndDefine
*============================================================
Define Class ResFacproflista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , , "Facprof","Idb I, IdMovFP I, fhgeneracion d, idempresa t,idregion t, idoc i, idp i, division I,responsable c(50),obs c(254), estado c(1), usuario c(50),terminal c(15), ts c(24)")		
	Endproc
EndDefine
*============================================================
Define Class ResFacprofdetalleLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , , "Facprofdetalle","Idb I, IdMovFP I, Id I, SS t,  cantidad n(15,3), descrip c(254), usuario c(50), terminal c(15), ts c(24) ")		
	Endproc
EndDefine
*============================================================
Define Class ResCtaCteProvLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef("CtaCte", , , , "IDP i, Division i, IDEmpresa i, IDRegion i, IdTipoCompInt i,;
			IDbCompInt i, IDMovint i, IdTipoCompProv i")
		This.SetTableDef("CtaCteLista", , , ,"IdNro I,NumeroCompInt c(16),NumeroCompAsoc c(16),IdNroRaiz I,";
			+ "Cc I,DescripCC c(40),Descrip c(40), DescripComp c(40) ,IdNroCompAsoc I,idbCompInt I, Estado C(1),";
			+ "IdTipoCompInt I,IdMovInt I,FhGener D, FhVto D, FhImpCont D, idTipoCompExt I, NroCompExt C(12),";
			+ "IdNroAsoc I, MontoNeto Y, Impuestos Y, MontoBruto Y, Total Y,";
			+ "Moneda c(1), DescripMoneda c(30), CoefMoneda Y, Idp I, Division I, CodigoProv I, Region c(40),";
			+ "RazonSocial c(50), Denominacion c(50), EstadoComb c(30),FhReem d, FhAnulacion d, FhCancel d, MontoPendiente Y, MontoActual Y, NuevoMontoOrig Y, NumeroSap C(18) ")

		This.SetTableDef("CtaCteDocCancel", , , ,"IdTipoCompExt I, NroCompExt c(15), FhCancel D")
	EndProc 
EndDefine 
*============================================================
Define Class ResTipoCompCtaCteLista As CRes
   DefaultMethod = "Listar"
   Procedure SetupTables()
      This.SetTableDef("TipoCompCtaCte",,,,"idtipocomp I, descrip C(50)")
   EndProc
EndDefine
*============================================================
*============================================================
Define Class ResTipoCompLista As CRes
   DefaultMethod = "Listar"
   Procedure SetupTables()
      This.SetTableDef("TipoComp",,,,"idtipocomp I, descrip C(50)")
   EndProc
EndDefine
*============================================================
*============================================================
Define Class ResFACPFLista As CRes
   DefaultMethod = "Listar"
   Procedure SetupTables()
      This.SetTableDef("FacProforma",,,,"Idb I, IdMovFP I, TS C(24), "	;
      	+ "FhGeneracion D,NroOC I,CC C(50),RazonSocial C(50), "			;
      	+ "Denominacion C(50), Estado C(1), IdEmpresa I, IdRegion I, "	;
      	+ "NroCC I, NomEstado C(30), CodigoProv I, Division I, "		;
      	+ "Usuario C(50), BoletoIdB I, BoletoIdMovP I" )
	This.SetTableDef("FacProfPrAsoc", , , , "Idb I, Cc I, IdMovFP I")
   EndProc
EndDefine
*============================================================
Define Class ResProvLista as CRes
	DefaultMethod = "ListarXDivision"
*	DefaultMethod = "Listar"
	Procedure SetupTables()
*		This.SetTableDef( 0, , ,'ProvCons',"Idp I, RazonSocial C(30), CodigoProv I, MNP C(1), IdEmpresa I, IdRegion I, EstadoDC C(1), EstadoImp C(1)")
		This.SetTableDef( 0, , ,'',"Idp I, CodigoProv I, RazonSocial C(30),Division i,Denominacion C(50), EstadoDC C(1), EstadoImp C(1), MNP C(1), IdEmpresa I, IdRegion I")
	EndProc
EndDefine
*============================================================
Define Class ResArticulosLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 'MNAAtributoBusqueda', , , ,"Id I, IdArticulo C(8), "	;
			+ "Referencia C(3), Descripcion C(50), Packaging C(11), "			;
			+ "TipoVariedad1 C(50), Variedad1 C(50), TipoVariedad2 C(50), "		;
			+ "Variedad2 C(50), IdArticuloProv C(15), DescripProv C(50), Pesable C(1)")
	Endproc
EndDefine
*============================================================
Define Class ResOPDProvLista as CRes
	DefaultMethod = "ListarxEmpRegFiltroXml"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,'ProvCons' ,"CodigoProv I, RazonSocial C(30), Idp I")
	Endproc
EndDefine
*============================================================
Define Class ResTipoOCLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0,,,,"IdTipoOC I, Descrip c(90),IdTipoCompDet I")
	EndProc 
EndDefine

*============================================================
Define Class ResCCLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"TempLista" ,"CC I, Descrip c(30),Estado C(1),idareafunc I, Activo C(1), IdTipo C(1),IDB I")
		This.SetTableDef( 'CCDesc', , ,'CC' , "idb I, CC I, Descrip C(30), Estado C(1), IdTipo C(1), IdEmpresa I, IdRegion I, IdCadena I, IdFc I, EstadoSGL C(1), PD C(1)")
		** Martin
		** Lo renombre por la definicion posterior, la misma muestra los mismos datos mas los datos impositivos que necesito para comprobantes a terceros
*!*			This.SetTableDef( 'CC', , ,'CC' , "idb I, CC I, Descrip C(30),IdEmpresa I, IdRegion I")
		This.SetTableDef( 'CC', , ,'CC' , "idb I, CC I, Descrip C(30),IdEmpresa I, IdRegion I,FhInicioActividades d," ;
				+"Calle c(40),Nro c(10),Piso c(5),Oficina c(5),Dpto c(3),CPostal c(15),IdOrden i,";
				+"IIBB i,IIII i,IdTipoComp i,IdTipoCompDet i,TipoCAI c(1),CAI N(18),FhDesde d, FhHasta d,";
				+"CalleBoca c(40), NroBoca c(10),PisoBoca c(5),OficinaBoca c(5), CPostalBoca c(15), IdOrdenBoca i,PD c(1),IdTipo C(1)")							
		This.SetTableDef( 'CCxEmpReg', , ,'CCxEmpReg' , "idb I, CC I, Descrip C(30), Estado C(1), IdTipo C(1), IdEmpresa I, IdRegion I, IdCadena I, IdFc I, EstadoSGL C(1), PD C(1)")
		This.SetTableDef( 'CCxSubcc', , ,'CCDest' , "idb I, CC I, Descrip C(30), IdTipo C(1), PD C(1)")
	EndProc 
EndDefine 
*=============================================================
Define Class ResCCListaOP as CRes
	*!*	Alejandro Valente 01/03/2006
	*!*	Agrego el Res para las consultas de OP
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 'CC', , ,"AuxCC" ,"Idb I, IdEmpresa I, CC I, Estado C(1)")
	EndProc 
EndDefine 
*============================================================
Define Class ResCCAsocLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0,,,"CCAsoc","idb I, CC I, descrip c(30)")
	EndProc 
EndDefine 
*=============================================================
*============================================================
Define Class ResCCSenasaLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 'CCSENASA', , ,'CCSENASA' , "Idb i, CC i, descrip c(30), Estado c(1), NroSenasa i, CUITEmpresa c(20), IdEmpresa i, Empresa c(30)")
	EndProc 
EndDefine 
*=============================================================

Define Class ResDivisionLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,'',"Idp I, CodigoProv I, RazonSocial C(30),Division i,Denominacion C(50), EstadoDC C(1), EstadoImp C(1), MNP C(1), IdEmpresa I, IdRegion I")
*		This.SetTableDef( 0,,,,"Division I, Denominacion C(50), RazonSocial c(30)")
	EndProc 
EndDefine
*=============================================================
Define Class ResImpuestosLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 'Impuestos', , ,,"IdImpTipo I, Impuesto C(50), Seleccion I Default 0, ArtProvCli C(1)")
	EndProc 
EndDefine
*=============================================================
Define Class ResDescuentosLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 'Descuentos', , ,,"IdDescOC C(5), Tipo C(1), IdMaterializa I, Descrip C(50), " + ;
					"IdConcepto I, AplicaCFactNeto C(1), AfectaCtoPrecio C(1)")
	EndProc 
EndDefine
*=============================================================
Define Class ResFacturaProvLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , , , "Idb	I, IdMovP I")
	EndProc 
EndDefine 
*=============================================================
Define Class ResEmpresaLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"Empresas", "IdEmpresa I, Descrip C(30), Estado C(1)")
		This.SetTableDef( "Empresa", , ,"Empresa", "IdEmpresa I, Provincia C(30), IdOrden I")
	EndProc 
EndDefine 
*=============================================================
Define Class ResRegionLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"Regiones", "IdRegion I, Descrip C(50),IdEmpresa I")
	EndProc 
EndDefine 
*=============================================================
Define Class ResRegionListaTodas as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"RegionesTodas", "IdRegion I, Descrip C(50),IdEmpresa I")
	EndProc 
EndDefine 
*============================================================
Define Class ResTipoCCLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"TiposCC", "Descrip C(30), IdTipo C(1)")
	EndProc 
EndDefine 
*============================================================
Define Class ResCCListadoLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"CC" ,"CC I, Descrip c(30),Estado C(1), IdTipo C(1),IDB I, IdEmpresa I, IdRegion I")
	EndProc 
EndDefine 
*============================================================
Define Class ResCCEmpRegLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"CCxEmpReg" ," IDB I,CC I, Descrip C(30)")
	EndProc 
EndDefine 
*============================================================

*!*	Define Class Resocompralista as CRes
*!*		DefaultMethod = "Listar"
*!*		Procedure SetupTables()
*!*			This.SetTableDef( 0, , , "ocompra","Idb I, IdMovFP I, fhgeneracion d, idempresa t,idregion t, idoc i, idp i, division i,responsable v(50),obs v(254), estado c(1), usuario v(50),terminal c(15), ts d")		
*!*		Endproc
*!*	EndDefine
*!*	*============================================================
*!*	Define Class ResocompradetalleLista as CRes
*!*		DefaultMethod = "Listar"
*!*		Procedure SetupTables()
*!*			This.SetTableDef( 0, , , "ocompradetalle","Idb I, IdMovFP I, Id I, SS t,  cantidad n(15,3), descrip v(254), usuario v(50), terminal c(15), ts d ")		
*!*		Endproc
*!*	EndDefine

*============================================================
Define Class ResCaiLista as CRes
	DefaultMethod = "ListarCai"
	Procedure SetupTables()
		This.SetTableDef( "ProvDivImpCAI", , , , "NumeroCAI N(18), TipoCai C(1), FhVto T, FhInicio T")
	EndProc
EndDefine
*============================================================
Define Class ResFacDatosProFormaLista As CRes
   DefaultMethod = "Listar"
   Procedure SetupTables()
      This.SetTableDef(0,,,,"IdEmpresa I,IdRegion I,Division I, Estado C(1),razonsocial c(40) ")
   EndProc
EndDefine
*============================================================
Define Class ResListarCaiLista as CRes
	DefaultMethod = "ListarCai"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"Prueba", "Idp I, NumeroCAI N(18), idTipoCompDet I, TipoCai C(1), FhVto T, FhInicio T")
	Endproc
Enddefine
*============================================================
*!*	Define Class ResTraerxDocProvLista as CRes
*!*		DefaultMethod = "TraerxDocProv"
*!*		Procedure SetupTables()
*!*			This.SetTableDef( 0, , ,"DocProv", "CC I,FhGeneracion T")
*!*		Endproc
*!*	Enddefine
*=============================================================
Define Class ResConceptoFijoLista as cRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( "ConceptoFijoArt", , , , "EsVisible C(1), Formula C(1), Unitario C(1), FijoVar C(1), Tipo C(1), " + ;
										"Orden I, IdConcepto I, Descrip C(50), NomCampo C(100), Porcentaje C(100)")
		This.SetTableDef( "ConceptoFijo", , , , "FijoVar C(1), Tipo C(1), Orden I, IdConcepto I, " + ; 
										"Descrip C(50), NomCampo C(30), SoloLectura L")
	Endproc
Enddefine
*============================================================
Define Class ResfacprovLista as cRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef("FacFacturas", , , , "Seleccion I, Idb I, IdMovP I, FhGeneracion d, "	+ ;
				"Division I, IdTipoCompDet I, NroComp N(12,0), Estado C(1), FhVtoBoleto d, "	+ ;
				"Idp I, FhComprobante d, TS C(24), CC I, DescripCC C(40), NroOc I, "			+ ;
				"RazonSocial C(40), Denominacion C(40), DescripCD C(40), NomEstado C(30), "		+ ;
				"CodigoProv I, Usuario C(50), DescEstado C(50), FhImpContable d")
		This.SetTableDef("FacturasProc", , , , "Seleccion I, Idb I, IdMovP I, IdbAj I, IdMovAj I, FhGeneracion d, Idp I, " + ;
				"Division I, IdTipoCompDet I, NroComp N(12,0), Estado C(1), FhVtoBoleto d, " + ;
				"FhComprobante d, TS C(24), CC I, DescripCC C(40), NroOc I, " + ;
				"RazonSocial C(40), Denominacion C(40), DescripCD C(40), NomEstado C(30), CodigoProv I, Usuario C(50)")				
		This.SetTableDef("FacProvPrAsoc", , , , "Idb I, Cc I, IdMovP I")
		This.SetTableDef("PercepcionesProv", , ,"PercepcionesProv" , "FhTransaccion D,"+;
			"CUIT n(11), TipoComp n(3),	LetraComp c(1), NroComp n(12), CFactSImp n(15,2), Alicuota n(15,2),	"+;
			"MontoPercibido n(15,2), FhImpContable D, Region C(5)")
	Endproc
Enddefine
*============================================================
Define Class ResFacProvRefLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef("FacturasRef", , , , "Seleccion I, Idb I, IdMovP I, FhGeneracion d, "	+ ;
				"Division I, IdTipoCompDet I, NroComp N(12,0), Estado C(1), FhVtoBoleto d, "	+ ;
				"Idp I, FhComprobante d, TS C(24), CC I, DescripCC C(40), NroOc I, "			+ ;
				"RazonSocial C(40), Denominacion C(40), DescripCD C(40), NomEstado C(30), "		+ ;
				"CodigoProv I, Usuario C(50), DescEstado C(50), FhImpContable d")
	Endproc
Enddefine
*============================================================
Define Class ResListarDescScaXMLLista as CRes
	*-- Servicio Utilizado tambien para Reportes, en una pantalla compartida 
	*-- de seleccion (_SeleccionarArt)
	DefaultMethod = "ListarDescScaXML"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"ArticulosDescrip" , "IdArticulo c(8), Referencia c(3), Scanning c(20),"+;
								"Uxb I, Descripcion c(30), TipoArticulo c(20), Packaging c(8), Variedad1 c(30),"+;
								"Variedad2 c(30), Cantidad n(15,3), TipoVariedad1 c(50),TipoVariedad2 c(50),"+;
								"Marca c(20),Id I")
	Endproc
Enddefine
*============================================================
Define Class ResOcCabeLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"OcCabeId" , "IdOC I, Nro I")
	Endproc
Enddefine
*============================================================
Define Class ResFacConceptosLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"FacConceptos", "IdConcepto I, Descrip c(30), Importe n(10,2)")
	Endproc
Enddefine

*============================================================
Define Class ResTipoCompDetLista as CRes
*	DefaultMethod = "ListarFacSgl"
	DefaultMethod = "ListarDocCtaCte"
	Procedure SetupTables()
		This.SetTableDef( "TipoCompDet", , , , "IdTipoCompDet I, IdTipoComp I, Descrip C(50), Categoria C(1), Letra c(1)")
		This.SetTableDef( "TipoCompDetFacSgl", , , , "TCDSGL I, TCSGL I, DCSGL C(3), SSGL I," +;
										"TCDFAC I, TCFAC I, DCFAC C(3) , SFAC I, Descrip C(50)")
		This.SetTableDef( "Motivos", , ,"Motivos", "IdTipoCompDetAsoc i, TipoComp c(50), Motivo c(50), SignoMotivo I, IdCuenta i, IdMotivo i")
	EndProc 
EndDefine 
*============================================================
Define Class ResFacPfConceptosLista As CRes
   DefaultMethod = "Listar"
   Procedure SetupTables()
      This.SetTableDef(0,,,"ConcepArti","Idb I, IdMovFP I, Id I, Idint I, IdConcepto I,";
      			+ "ImporteBase N(10,2),Importe N(10,2), Descrip c(50), Usuario c(50), Terminal c(15),";
      			+ "Ts c(24)")
   EndProc
EndDefine
*============================================================
Define Class ResSugAjusteLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"FacSugAjuste" ,"Numero c(16),Estado c(1),DescripEstado c(15),NroBoleto c(16),";
				+ "Idb I, IdMovSugAj I, IdMovAj I, Id I, FhGeneracion D,Scanning c(20),UxB I,CantidadSug I,";
				+ "Idp I, Division I, NroAjuste I, IdPartRecep I, CC I, DescripCC c(30), IdArticulo c(16),";
				+ "DescripArt c(50), Referencia I, RazonSocial c(50), Denominacion c(50), DescripProv c(50),";
				+ "DescripDiv c(50), IdMotivo i, IdmovFactProv I")
		This.SetTableDef( 1, , ,"SugAjusteDet","FhGeneracion D,Responsable c(50),IdEmpresa I,IdRegion I,CC I,IdP I, Division I,";
				+ "Idb I, IdMovSugAj I, IdMovAjuste I,Id I,NroBoleto c(16),";
				+ "IdArticulo c(16), scanning c(20),uxb I,CantidadSug N(15,3),IdPr I, CantAjustada N(15,3),Responsables c(50)")
	EndProc
EndDefine
*============================================================
Define Class ResTipoCompDLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"TipoCompD","idTipocompDet I, Idb I, IdMovAj I")
	EndProc
Enddefine	
*================================================================
Define Class ResTiposCompDetLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"TipoCompDet" , "IdTipoCompDet I, IdtipoComp I, Descrip C(50)")	
	EndProc
Enddefine	
*================================================================
Define Class ResBoletoPagoLista as cRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"FacProv", "Idb i,IdMovP i,IdTipoCompDet i,FhGeneracion d,IdEmpresa i,IdRegion i,idoc i,Idp i,Division i,NroComp N(12,0),";
		+ "FhComprobante d,Cai i,FhVtoCai d,FhImpContable d,idbFP i,idmovFP i,Paginas i,FhVtoBoleto d,";
		+ "Estado c(1),Ts c(24),razonsocial c(50),descripemp c(30),denodiv c(50),";
		+ "bocadescri c(30),descripreg c(30),NroOC I, CC I,CodProv I,DescripTcd c(30)")
	
		This.SetTableDef( 1, , ,"FacProvArti","idb i,IdMovP i,Id i,idint I,scanning c(20),uxb i,cantidad n(15,3),ss i,ts c(24),";
		+ "idarticulo i,referencia i,descripcion c(40), packaging c(30),TipoVariedad1 c(30),Variedad1 c(30),TipoVariedad2 c(30),Variedad2 c(30),CantAjuste n(15,3)" )
*		This.SetTableDef( 2, , ,"FacProvArtiImp","idb i,IdMovP i,id i,idint i,idConcepto i,Importe n(15,3),ts c(24)")
		This.SetTableDef( 2, , ,"FACprovTot","idb i,IdMovP i,IdConcepto i,ImporteBase N(15,3),Importe n(15,3),ts c(24),Descrip c(30)")
		This.SetTableDef( 3, , ,"FACprovTotProv","idb i,IdMovP i,IdConcepto i,ImporteBase N(15,3),Importe n(15,3),ts c(24),Descrip c(30)")
*		This.SetTableDef( 5, , ,"FacFacPFPR","idbPr i,IdMovPr i,Idb i,IdMovP i,IdMovFP i,ts c(24)")
	
	EndProc
Enddefine
*================================================================
Define Class ResNdNcLista as cRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef(0,,,,"Idb I, IdNota I, IdTipoCompDet I, CompDet C(100), "		;
		+	"NroNota I, Descrip C(30), FhGeneracion D, FhImpContable D, FhVigencia D, "	;
		+	"Idp I, cTipoNota C(1), CodigoProv I, RazonSocial C(50), Division I, "		;
		+	"Denominacion C(50), IdMotivo C(18), Seleccion N(1),DescripMotivo c(30), "	;
		+	"IdTipoComp I, CC I, Estado C(1), TS C(24), Prefijo I, idTipoCompR I, "		;
		+	"idBR I, idNotaR I, FhAnulacion D, Responsable C(20)")
	EndProc
Enddefine
*================================================================
Define Class ResFacAjusteLista as cRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"FacAjuste","Idb i,IdMovAj i,IdbFactProv i,idmovFactProv i,FhGeneracion d,FhImpContable d,IdEmpresa i,IdRegion i,idp i,Division i,Responsable c(50)")
		This.SetTableDef( 1, , ,"FacAjusTotales","idb i,IdMovAj i,idConcepto i,ImporteAjustado n(15,3),ImporteDebitado n(15,3)")
	EndProc
EndDefine
*============================================================
Define Class ResListarxDivisionLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"DivxProv" ,"Idp I, CodigoProv I, RazonSocial C(50), Division I, Denominacion C(50)")
	Endproc
Enddefine
*============================================================
Define Class ResListarxEmpresaLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
*		This.SetTableDef( 0, , ,"AuxDivxProv_Nac" ,"Division I, Denominacion C(50), FormaPago C(1), BloqueoPagar C(1)")
		This.SetTableDef( 0, , ,"AuxDivxProv_Nac" ,"Division I, Denominacion C(50), FormaPago C(1), BloqueoPagar C(1), IdFormaPago I")
	Endproc
Enddefine
*============================================================
Define Class ResListarEstadoLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"AuxDivxProv_Reg" ,"Division I, Denominacion C(50), EstadoPagos C(1), IdAreaFunc I, BloqueoPagar C(1), Estado C(1)")
	Endproc
Enddefine
*============================================================
Define Class ResListarxEmpRegLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( "Prov", , , "AuxDivxProv_Reg", "Division I, Denominacion C(50), Estado C(1), BloqueoPagar C(1)")
	EndProc 
EndDefine 
*============================================================
Define Class ResMotivoComLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"MotivoCom" ,"IdMotivoCom I, Descrip C(100), Sel i Default 0")
	Endproc
Enddefine
*============================================================
Define Class ResGFGLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"GFG" , "Idb I, IdMov I, FhGeneracion D, IdEmpresa I,";
			+ 	"IdRegion I, FhDeclaracion D, Estado c(1), cc I, DescripCC c(50), scanning c(20),";
			+	"Responsable c(250), NroGuiaBanco N(12), ExistenciaCant I, ExistenciaKilos n(10,2),";
			+	"DescripBoca c(50), DescripEmp c(50), DescripReg c(50), PorcKg n(18,2), PorcPrecio n(18,2)")
		This.SetTableDef( 1, , ,"GFGDet","Idb I, IdMov I, IdbPr I, IdMovPr I")
		This.SetTableDef( "CantGFG", , ,"CantGFG","nrogrupo i, descripgrupo c(50), cuitfrig c(11), matricula c(5), cc I, descripcc c(50),";
			+	"Idb I, IdMov I, ExistenciaCant N(10,2), ExistenciaKilos N(10,2), fhDeclaracion D, porcprecio N(18,2), nroguiabanco N(12)")
	EndProc
Enddefine	
*============================================================
Define Class ResGFGMensualLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"GFGMensual" , "Idb I, IdMov I, IdRegion I, IdEmpresa I, FhGeneracion D,";
			+	"Responsable c(50), Scanning c(20), TipoPresent c(1), FhdesdePresent D, FhHastaPresent D,";
			+	"TotCantCab I, TotCantKilos N(10,2), ExistMRCantCab I, ExistMRKilos N(10,2), Ts c(24)")
		This.SetTableDef( "GFGOrig", , ,"GFGOrig","idb i,IdMov i, FhDesdePresent d, FhHastaPresent d,TipoPresent c(1),";
			+	"ts c(24)")
	EndProc
Enddefine	
*============================================================
Define Class ResRecepcionPorcinaLista as CRes
	DefaultMethod = "ListarProdPorc"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"RecepcionPorcina" , "Idb I, CC I, Descrip c(30), Matricula c(5), nrosenasa I," ;
			+	"cuitfrig c(11), IdP I, CodigoProv I, RazonSocial c(30), CUIT c(13), id I,"; 
			+	"Cabezas N(8,2), KilosVivos N(8,2), Monto N(8,2)")
	EndProc
Enddefine	
*============================================================
Define Class ResNdNcProvLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
* 		This.SetTableDef( 0, , ,"NdPfPend", " Prefijo I,NroNota I, idtipocomp I, idb I, idNota I ,Importe N(15,2), Sel I,ts c(24)")
 		This.SetTableDef( 0, , ,"NdPfPend", "IdNro I, IdBCompInt I, IdMovInt I,"	;
 			+ "IdTipoCompInt I, MontoNeto Y, Estado C(1), Sel I, TS c(24), TSPF C(24)" )
	EndProc
EndDefine
*============================================================
Define Class ResAjusteLista as cRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"dFacAjuste", "Idb i,IdMovAj i,IdbFactProv i,IdMovFactProv i,FhGeneracion d,FhImpContable d,IdEmpresa i,IdRegion i,idp i,Division i,Responsable c(50)")
	EndProc
EndDefine
*============================================================
Define Class ResMotivoNDNCLista as cRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , , , "Motivo c(100), SignoMotivo I, IdCuenta I, IdMotivo I, "	;
			+ "Descrip C(50), CuentaObjeto I, IdSubCuenta I, Idb I, SubCuenta C(50), Rentabilidad C(1)")
	EndProc
EndDefine
*============================================================
Define Class ResRecepFaenaLista as cRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"Faena", "Idb i,IdMov i ,Id i,NroTropa i, Nrotropita i, CantTotal n(10,3), CantCabezasTot i,";
			+	"Fecha D, IdOc i, CantCabezas i, Idbpr I, Idmovpr i, TS C(24), NroGuia I")
*		This.SetTableDef( "Faena", , , "curPartes", "Idbpr I, Idmovpr i")
	EndProc
EndDefine
*============================================================
Define Class ResOcFaenaLista as cRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"OcFaena", "idoc i, nro i, id i, Categoria c(50), idprocedencia i, Procedencia c(50)")
	EndProc
EndDefine
*============================================================
Define Class ResCompTerLista as cRes
  	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"dCompTerceros", "IdTipoComp I, idb i, "	;
			+ "idFact i, idTipoCompDet i, NroFactura i, FhGeneracion d, "	;
			+ "IdCliente i, DescripCC c(30), DescripTcd c(30), "			;
			+ "Nombre c(30), Prefijo I, Total Y, CC i , NroCopia c(20),"	;
			+ "IdSucursal I,	NumeroSucursal I, DescripSucursal C(40)")
		This.SetTableDef("dCompInterco", , ,"dCompInterco", "IdTipoComp I, idb i, "	;
			+ "idFact i, idTipoCompDet i, NroFactura i, FhGeneracion d, "	;
			+ "IdCliente i, DescripCC c(30), DescripTcd c(30), "			;
			+ "Nombre c(30), Prefijo I, Total Y, CC i, IdTipoCompDoc I, IdbDoc I, IdMovDoc I, CcAsoc I" )
	EndProc
EndDefine
*============================================================
Define Class ResTipodeDocumentoLista As CRes
   DefaultMethod = "Listar"
   Procedure SetupTables()
      This.SetTableDef( 0, , , , "Descrip C(30),IdTipoDoc I,IdTipoPersona I, PermiteAlta I, Longitudmin I, Longitudmax I, Algoritmo C(30),Esdefault I, CodLegal I, IMask C(30)")
   Endproc
EndDefine
*============================================================
Define Class ResClienteLista As CRes
   DefaultMethod = "Listar"
   Procedure SetupTables()
*!*	      This.SetTableDef( 'Clientes', , , , "NroCliente I,Descrip C(30),NroDocumento C(20),Apellido C(30),Nombre C(30),Calle C(100),Nro C(10),Piso C(5),Oficina C(15),Estado I,Sexo C(1),FhNacimiento D,IdCliente I,UsuarioAlta C(50)")
     *		This.SetTableDef( 'ClienteServ', , , , "IdCliente I, Nombre C(30), Apellido C(30), IdTipoDoc I, DescripDNI C(30), NroDocumento N(20,2), Descrip C(30) ")
     *		This.SetTableDef( 'ClienteFact', , , , "Codigo I, Razon C(40), Direccion C(130), Localidad C(50), CodigoPostal C(10), Provincia C(50), Telefono C(41),TipoDoc I,NroDocumento C(20), TipoIva I, ConvenioIIBB I, NroIIBB C(30), HabilitadoFacturar I")
     *		This.SetTableDef( 'ClientesModif', , , , "NroCliente I,IdCliente I,IdTipoDoc I,NroDocumento C(20),Apellido C(40),Nombre C(40),Sexo C(1),Nrotarjeta C(20)")
*!*	      This.SetTableDef( 'DatosBasicos', , , ,"IdCliente I, Nombre C(30), Apellido C(30), NroCliente I")
*!*	      This.SetTableDef( 'DatosCliente', , , ,"IdCliente I, NroCliente I, Nombre C(60), IdTipoPersona I, DocDescrip C(30), NroDocumento N(20), DomDescrip C(30), Domicilio C(100), Telefono C(41), idCampo I, IdValor I, FhNacimiento D, Nacionalidad C(20),localidad C(30), pcia C (30),sexo C(10)")

      This.SetTableDef( 'Clientes', , , , "IdCliente I, NroCliente I, Nombre C(40), Apellido C(40), DocDescrip C(30), " +;
      	"NroDocumento N(20), TipoDomicilio C(30), Calle C(40), Nro  C(10), Piso C(10), Oficina C(10), IdTipoPersona I, " +;
      	"TipoPersona C(30), TelCompleto C(41),  FhNacimiento D,  Nacionalidad C(20), Localidad C(30), Provincia C(30), " +;
      	"CodPostal C(20), Sexo C(10), IdValor I, Descrip C(30), Estado I,IdTipoDoc i,idTipoDomicilio i")
*      	IdTipoDoc idTipoDomicilio idPais idPosicionGeo idOrden IdNormalizador Municipio Pais interno CondIVA 

   Endproc
Enddefine
*===========================================================
Define Class ResListaClienteDatos As CRes
   DefaultMethod = "ListarDatosFacServ"
   Procedure SetupTables()
*!*	   IdCliente, NroCliente, Nombre, Sexo, IdTipoPersona, TipoPersona, IdTipoDoc, DocDescrip, NroDocumento, TipoDomicilio, 
*!*	   IdTipoDomicilio, Calle, Nro, Piso, Oficina, CodPostal, IdOrden, Pais, Provincia, Municipio, Localidad, TelCompleto,
*!*	   CondIVA, IdValor
      This.SetTableDef( 'Cliente', , ,"Clientes" , "IdCliente I, NroCliente I, Nombre C(81), Sexo C(1), IdTipoPersona I, " +;
      	"TipoPersona C(30), IdTipoDoc I, DocDescrip C(30), NroDocumento C(20), TipoDomicilio C(30), idTipoDomicilio I, " +;
      	"Calle C(100), Nro  C(10), Piso C(5), Oficina C(15), CodPostal C(10), IdOrden I, Pais c(50), Provincia C(50), " +;
      	"Municipio c(50), Localidad C(50), TelCompleto C(97), CondIVA c(50), IdValor I, FhNacimiento D, Nacionalidad c(20)") 
*      	" FhNacimiento D,  Nacionalidad C(20), IdValor I, Descrip C(30), Estado I"

   Endproc
Enddefine
*===========================================================
Define Class ResRelCatIVALista As CRes
	DefaultMethod = "Listar"
   Procedure SetupTables()
      This.SetTableDef( 0, , ,"RelCatIVA", "Letra c(1)")
   Endproc
EndDefine
*============================================================
Define Class ResEmpresaPrenumLista as CRes
	DefaultMethod = "ListarPrenum"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,'Prenum',"IdEmpresa I, IdTipoCompDet I, Descrip C(50)")
	Endproc
EndDefine

*=========================================================================
*- Alejandro Valente 20060126 - Se cambia por la extructura de Pagos para usar la pantalla opabm.scx
*=========================================================================
* CTACTE: LISTA DE FORMA DE PAGO DEL PROVEEDOR-DIVISION (NACIONALES)
*!*	Define Class ResProvPagoNacLista as CRes
*!*		DefaultMethod = "Listar"
*!*		Procedure SetupTables()
*!*			This.SetTableDef( 0, , ,"AuxFormaPago" ,"IdFormaPago I, DiasFinancieros I ")
*!*		Endproc
*!*	EndDefine
* PAGOS: LISTA DE FORMA DE PAGO DEL PROVEEDOR-DIVISION (NACIONALES)
Define Class ResProvPagoNacLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"AuxFormaPago" ,"IdFormaPago I, DiasFinancieros I, ChequeOrden C(50), CtaCte C(20), Banco C(60), Sucursal C(30), BloqueoPagar C(1)")
	Endproc
EndDefine

*=========================================================================
*- Alejandro Valente 20060126 - Se cambia por la extructura de Pagos para usar la pantalla opabm.scx
*=========================================================================
*============================================================
* CTACTE: LISTA DE FORMA DE PAGO DEL PROVEEDOR-DIVISION (REGIONALES)
*!*	Define Class ResProvDivPagoRegLista as CRes
*!*		DefaultMethod = "Listar"
*!*		Procedure SetupTables()
*!*			This.SetTableDef( 0, , ,"AuxFormaPago" ,"IdFormaPago I, DiasFinancieros I")
*!*		Endproc
*!*	EndDefine
* PAGOS: LISTA DE FORMA DE PAGO DEL PROVEEDOR-DIVISION (REGIONALES)
Define Class ResProvDivPagoRegLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"AuxFormaPago" ,"IdFormaPago I, DiasFinancieros I, ChequeOrden C(50), CtaCte C(20), Banco C(60), Sucursal C(30), BloqueoPagar C(1)")
	Endproc
EndDefine


*============================================================
* CTACTE: Lista Documentos Asociados
Define Class ResCtaCteAsocLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"CtaCteAsociados" ,"IdTipoCompInt I, "	;
			+ "Descrip C(50),IdbCompInt I, IdMovInt I,CC I, Estado C(1)")
	Endproc
EndDefine
*============================================================
* CTACTE: Lista Documentos Cancelados
Define Class ResCtaCteCancelLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"CtaCteCancelados" ,"IdTipoCompInt I, Descrip C(50),IdbCompInt I, IdMovInt I, RegDescrip C(50), CC I, Estado C(1), NumeroSap C(18)")
	Endproc
EndDefine
*============================================================
* CTACTE: Lista Documentos Reemplazados
Define Class ResCtaCteReemLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"CtaCteReemplazados" ,"IdTipoCompInt I, Descrip C(50),IdbCompInt I, IdMovInt I, CC I")
	Endproc
EndDefine
*============================================================
*ResAdminCCLeer
* Res del LEER del servicio que trae las Admin. del CC
Define Class ResAdminCCLeer as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"AdminCC" ,"CC I, IdB I")
	Endproc
EndDefine
*============================================================
Define Class ResCCxEmpRegLista as CRes
	DefaultMethod = "ListarxCCEmpReg"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"CCxEmpReg" ,"Idb I, IdEmpresa I, IdRegion I")
	Endproc
EndDefine
*============================================================
Define Class ResEstructuraLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"Estructura" , "Descrip C(30), Sector C(1), Seccion C(1), GranFlia C(1), Flia C(1), SubFlia C(2),IdFamilia C(6), IdEmpresa I,idRegion I")
	EndProc 
EndDefine
*============================================================
Define Class ResImpuestosxPais as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"ImpItem" , "IdImpTipo I, IdImp I,  IdOrden I, Descrip C(50), IdPais C(3), Alicuota N(15,2), Convenio C(1), ConvenioPorc N(6,2), MontoMin N(15,2), MontoMax N(15,2), Estado C(1)")
	EndProc 
Enddefine


*============================================================
*============= EXCLUSIVO REPORTES (INICIO)===================
*============================================================
*=Reportes _SeleccionarProv.scx & _SeleccionarArt==============================
Define Class ResRPTProveedorLista as CRes
	DefaultMethod = "ListarxEmpReg"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,'DescProv' ,"Idp I, CodigoProv I, RazonSocial c(50), Division I,"+;
								"Denominacion c(50), Estado c(20), EstadoCompra c(1)")
	Endproc
EndDefine
*=Reportes _SeleccionarProv.scx==============================
Define Class ResListarxFiltroCompletoLista as CRes
	DefaultMethod = "ListarxFiltroCompleto"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"ProveedorxFiltro", "Idp I,Division I,CodigoProv I,IdGrupoEconom I,Proveedor c(100),"+;
								"Div c(100),Empresa c(50),Region c(50),GrupoEconomico c(50),Estado c(20),"+;
								"EstadoCompra c(2),BloqueoPagar c(2),IdEmpresa I, IdRegion I,IdCategIva I,DescIva c(30)")
	EndProc 
EndDefine 
*============================================================
Define Class ResProveedorLista as CRes
	DefaultMethod = "RPTListar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,'Proveedores' ,"IdEmpresa I, IdRegion I, IdGrupoEconom I, MNP c(1), TipoCT I,"+;
								"NumeroIdent c(20), RazonSocial c(50), EstadoCompra c(1), BloqueoPagar c(1), Idp I,"+;
								"Division I, Descrip c(30), Descrip1 c(1), IdPais c(3), CodigoProv I,"+;
								"Denominacion c(30),Estado c(1)")
	Endproc
EndDefine
*===_SeleccionarProv==========================================
Define Class ResGrupoEcoLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"GrupoEco", "IdGrupoEconom I, Descrip C(30)")
	Endproc
Enddefine
*===_SeleccionarProv==========================================
Define Class ResEmpresaPaisAplicacionLista as CRes
	DefaultMethod = "ListarxPaisAplicacion"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"Empresas", "IdEmpresa I, Descrip C(30), Estado C(1)")
	EndProc 
EndDefine 
*==Reportes - _SeleccionarArt================================
Define Class ResArticulosBusqueda3Lista as CRes
	DefaultMethod = "LeerDesc"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"DescripArt" , "Id I, Descripcion C(50)")
	EndProc 
EndDefine 
*==Reportes - _SeleccionarArt================================
**LEO**	Define Class ResListarDescScaXMLLista as CRes
**LEO**		DefaultMethod = "ListarDescScaXML"
**LEO**		Procedure SetupTables()
**LEO**			This.SetTableDef( 0, , ,"ArticulosDescrip" , "IdArticulo c(8), Referencia c(3), Scanning c(20), "+;
**LEO**									"Uxb I, Descripcion c(30), TipoArticulo c(20), Packaging c(8),"+;
**LEO**									"TipoVariedad1 c(50), Variedad1 c(30), TipoVariedad2 c(50),"+;
**LEO**									"Variedad2 c(30),Marca c(20),Id I,Cantidad n(15,3)")
**LEO**	EndDefine
*==Reportes - _SeleccionarArt================================
Define Class ResListarDescXMLLista as CRes
	DefaultMethod = "ListarDesXML"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"ArticulosDescrip" , "IdArticulo c(8), Referencia c(3), Descripcion c(30),"+;
								"TipoArticulo c(20), Packaging c(8), TipoVariedad1 c(50), Variedad1 c(30),"+;
								"TipoVariedad2 c(50), Variedad2 c(30),Marca c(20),Id I")
EndDefine
*==Reportes - _SeleccionarArt================================
Define Class ResScanningUxB2Lista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,'ScanningUxBs' ,"Descrip C(30), UxB I")
	Endproc
Enddefine
*==Reportes - _SeleccionarArt================================
Define Class ResRPTxFiltrosLista as CRes
	DefaultMethod = "RPTxFiltros"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"Articulos_Selec" , "Id I, Scanning c(20), Uxb I")
EndDefine
*==Reportes - _SeleccionarArt================================
Define Class ResRPTCategoriaLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"ListaCategorias", "IdCategoria I, Descrip C(30), Estado C(1)")
	EndProc 
EndDefine 
*==Reportes - _SeleccionarArt================================
Define Class ResRPTCategoriaArtLista as CRes 
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"CategoriaArts" , "Descrip C(50), Descrip3 C(3), IdCategoria I, Chk I")
	EndProc 
EndDefine 
*==Reportes - _SeleccionarArt================================
Define Class ResRPTTipoArticuloLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"TiposArticulo" ,"IdTipoArticulo C(1), Descrip C(60), TipoCotizacion C(1)")
	Endproc
EndDefine
*==Reportes - _SeleccionarArt================================
Define Class ResArticulosAccLista as CRes
	DefaultMethod = "ListarArticulosXPaisUsrOp"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"Articulos", "desde I, hasta I")
	Endproc
EndDefine
*==Reportes - _SeleccionarArt================================
Define Class ResMarcaLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , , "Marcas", "Descrip C(30),IdMarca I")
	EndProc
EndDefine
*==Reportes - _SeleccionarCC================================
Define Class ResZonaPrecioLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, ,"ZonaPrecio" ,"ZonaPrecio" , "IdRegion I, IdEmpresa I, IdTipoVta I, IdZona I, Descrip C(30), Sel I")
	EndProc 
EndDefine
*==Reportes - _SeleccionarCC================================
Define Class ResCCCLista as CRes
	DefaultMethod = "ListarCompleto"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"CC", "Idb I, Descrip C(30), Estado C(1), IdTipo C(1), IdPais I, IdEmpresa I, IdRegion I , Empresa C(30), Region C(30), IdCadena I, Idfc I, DescripCadena C(30), IdZona I, IdTipoVta I, IdFormato I, CC I,IdZonaComercial I, IdGerenteComerc I")
	EndProc 
EndDefine
*==Reportes - _SeleccionarCC================================
Define Class ResRPTTipoVtaLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"RptTipoVta" , "Descrip c(30), IdTipoVta I, TipoVtaNT C(1)")
	EndProc 
EndDefine
*==Reportes - _SeleccionarCC================================
Define Class ResRPTFormatoLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef(0, , ,"Formato", "IdFormato I, Descrip C(50),Ts C(24)")
	EndProc 
EndDefine 
*==Reportes - _SeleccionarCC================================
Define Class ResSegmentoLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"Segmento" , "IdSegmento I,Descrip C(30)")
	EndProc 
EndDefine
*==Reportes - _SeleccionarCC================================
Define Class ResZonaComercLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"ZonasComerciales" ," IdZonaComerc I, Descrip C(30)")
	EndProc 
EndDefine 
*==Reportes - Boletos================================
Define Class ResRPTListarBoletoLista as CRes
	DefaultMethod = "RPTListarBoleto"
	Procedure SetupTables()
	
		*-- 28/08/2006 Cambio el INT por Numeric ya que se perdian datos (Gabriel González)
	
		This.SetTableDef( 0, , ,"Cabecera" , "NroSecuencia c(20),Proveedor c(70),NroFactura n(20),FhVencimiento d,CC c(70),FechaRecep D, IdOC I,"+;
											 "FhAjuste d,Scanning c(20),FhDesde d,FhHasta d,ImpTProv I,FhImpContable d,"+;
											 "ImpTEmp I,IdEmpresa I, IdRegion I, IdMovP I, IdMovAj I,"+;
											 "Estado c(50), idp I,idTipoCompDet I, idb I, NroComp N(20), Usuario c(50), DtoCaja n(6,2),"+;
											 "Division c(70), TipoComp c(30),IdMoneda I, DescripMoneda c(50), FhGen D, UsuAj c(50), Ts c(24),TsFactura c(24),FhComp D")
		This.SetTableDef( 1, , ,"Fijos" , 	 "idEmpresa I, IdRegion I, IdMovP I, idb I, IdMovAj I,ImpFacP Y, ImpFacSIP Y, IVAP Y,"+;
											 "ImpIntP Y, ImpFacE Y, ImpFacSIPE Y, IVAE Y, ImpIntE Y,"+;
											 "DescImpFacP c(50), DescImpFac c(50), DescIVAP c(50),  DescImpIntP c(50), DescImpFacE c(50),"+;
											 "DescImpFacSIPE c(50), DescIVAE c(50), DescImpIntE c(50), AjFacP Y, AjFacSIP Y, AjIVAP Y,"+;
											 "AjImpIntP Y, AjFacE Y, AjFacSIE Y, AjIVAE Y, AjImpIntE Y")
		This.SetTableDef( 2, , ,"Imp_Var_Prov" ,"IdEmpresa I,IdRegion I,IdMovP I,Idb I,IdConcepto I,DescImpuesto c(100),AliVarProv Y")
		This.SetTableDef( 3, , ,"Aj_Var_Prov" ,"IdEmpresa I,IdRegion I,IdMovP I,Idb I,IdConcepto I,DescImpuesto c(100),AjVarProv Y")
		This.SetTableDef( 4, , ,"Imp_Var_Emp" ,"IdEmpresa I,IdRegion I,IdMovP I,Idb I,IdConcepto I,DescImpuesto c(100),AliVarEmp Y")
		This.SetTableDef( 5, , ,"Aj_Var_Emp" ,"IdEmpresa I,IdRegion I,IdMovP I,Idb I,IdConcepto I,DescImpuesto c(100),AjVarEmp Y")
		This.SetTableDef( 6, , ,"Iva" ,"RetencionIVA c(2), IdEmpresa I, IdImpTipo I, Promocion c(8)") 
		This.SetTableDef( 7, , ,"Ganancias" ,"RetencionGAN c(2), IdEmpresa I, IdImpTipo I, Promocion c(8)")
		This.SetTableDef( 8, , ,"Ingresos_Brutos" ,"RetencionIIBB c(2), IdEmpresa I, IdImpTipo I, Promocion c(8)")
		This.SetTableDef( 9, , ,"Debito" ,"Orden I,Idb I, IdMovP I,Nota c(20), ImporteBase n(15,2), Descuento c(70), NroSecuencia c(20),Estado c(50), IdTipoComp I")
		This.SetTableDef( 10, , ,"Motivos" ,"Idb I, Idmovp I, Motivo c(100)")
		This.SetTableDef( 11, , ,"Caja" ,"Idb I, IdMovP I, DescCaja n(15,2), Motivo c(70), NroSecuencia c(20), Estado c(50), Nota c(20)")
		This.SetTableDef( 12, , ,"Ajuste" ,"Idb I, IdMovP I, DescCaja n(15,2), Motivo c(70), NroSecuencia c(20), Estado c(50), Nota c(20)")
	EndProc
EndDefine
*==Reportes - Boletos Pendientes============================
* Modificado 05082002 M.Nievas NroFactura I x NroFactura N(20,0)  
Define Class ResRPTListarBoletoPendLista as CRes
	DefaultMethod = "RPTListarBoletoPend"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"Cabecera" , "NroSecuencia c(20),Proveedor c(70),NroFactura N(20,0),FhVencimiento d,CC c(70),FechaRecep D, IdOC I,"+;
											 "FhAjuste d,Scanning c(20),FhDesde d,FhHasta d,ImpTProv I,"+;
											 "ImpTEmp I,IdEmpresa I, IdRegion I, IdMovP I, IdMovAj I,"+;
											 "Estado c(50), idp I,idTipoCompDet I, idb I, NroComp N(12,0), Usuario c(50), DtoCaja c(10),"+;
											 "Division c(70), TipoComp c(30),IdMoneda I, DescripMoneda c(50), FhGeneracion D")
		This.SetTableDef( 1, , ,"Importes" , "Idb I, IdMovP I, ImpProv Y, ImpEmp Y, AjProv Y, AjEmp Y, TotProv n(6,2), TotEmp n(6,2), Dif n(16,2)")
	EndProc 
EndDefine
*============================================================
Define Class ResRPTListarxXmlIdOcLista as CRes
	DefaultMethod = "ListarxXmlIdOc"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,'DescOC',"IdOc I,TipoOC c(50),NroOC I")
	EndProc
EndDefine
*==Reportes - Boletos================================
Define Class ResRPTListarAjusteBoletoLista as CRes
	DefaultMethod = "RPTListarAjusteBoleto"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"Cabecera" , "NroSecuencia c(20),Proveedor c(70),NroFactura N(12,0),FechaRecep d,IdOC I,"+;
											 "IdEmpresa I,IdRegion I,IdMovP I,Idb I,Usuario c(50), Idp I, CC c(70),"+;
											 "Estado c(50),Division c(70),TipoComp c(30),IdMoneda I, FhGeneracion d , FhImpContable d ,FhComprobante d, DescripMoneda c(50)")
		This.SetTableDef( 1, , ,"Fijos" , 	 "IdEmpresa I,IdRegion I,IdMovP I,Idb I,IdMovAj I,DescImpFac c(50),"+;
											 "DescIVAP  c(50),DescImpIntP c(50),AjFacP Y,AjFacSIP Y,AjIVAP Y,AjImpIntP Y,"+;
											 "AjFacE Y,AjFacSIE Y,AjIVAE Y,AjImpIntE Y,AjFacPMB Y,AjFacSIPMB Y,AjIVAPMB Y,"+;
											 "AjImpItnPMB Y,AjFacEMB Y,AjFacSIEMB Y,AjIVAEMB Y,AjImpIntEMB Y , ImpFacSIPE Y , ImpFacSIP Y , IvaE Y , IvaP Y , ImpIntE Y , ImpIntP Y")
		This.SetTableDef( 2, , ,"Variables_Prov" ,"IdEmpresa I,IdRegion I,IdMovP I,Idb I, IdConcepto I, ImpVarProv c(100),AliVarProv Y,"+;
												 "AjVarProv Y,AjVarProvMB Y , VarProv Y")
		This.SetTableDef( 3, , ,"Variables_Emp" ,"IdEmpresa I,IdRegion I,IdMovP I,Idb I,IdConcepto I,ImpVarEmp c(50),AliVarEmp Y,"+;
												 "AjVarEmp Y,AjVarEmpMB Y , VarEmp Y")
		This.SetTableDef( 4, , ,"Motivos" ,"Idb I,Idmovp I,Motivo c(50),IdMotivoCom	I")
	EndProc
EndDefine
*==Reportes - Boletos Nd-NC===========================
Define Class ResRPTListarBoletoNCNDLista as CRes
	DefaultMethod = "RPTListarBoletoNCND"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"Cabecera" , "NroSecuencia c(20), Proveedor c(70), NroFactura c(20), FhVencimiento D, CC c(70),"+;
								"FechaRecep D, Scanning c(20), idEmpresa I, IdRegion I, IdNota I, idp I, idTipoComp I, idb I,"+;
								"Usuario c(50), Estado c(30), Division c(70),TipoComp c(30), Cuenta c(50), Motivo c(50),"+;
								"IdMoneda I, DescripMoneda c(20), NroNota c(20), FhComprobante D, TipoAsoc c(30), NroAsoc c(20),"+;
								"Obs c(254), FhImpCble d")
		This.SetTableDef( 1, , ,"Fijos" , "Idb I, IdTipoComp I, IdNota I,DescTotal c(20),Total Y,DescSImp c(30),cFactSImp Y,"+;
								"DescIva c(10),IVA Y,DescImpInt c(20), ImpInt Y")
		This.SetTableDef( 2, , ,"Variables" ,"Idb I, IdTipoComp I, IdNota I, ImporteBase Y, IdConcepto I, DescTipo c(70)")
		This.SetTableDef( 3, , ,"Motivos" ,"IdNota I, Idb I, IdTipoComp I, Motivo c(50)")
		This.SetTableDef( 4, , ,"SectSecc" ,"IdNota I, Idb I, IdTipoComp I, SS I, ImporteBase Y, Importe Y")
	EndProc
EndDefine
*==Reportes - Recepciones Valorizadas================================
Define Class ResRPTListarFacRecLista as CRes
	DefaultMethod = "RPTListarFac"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"Cabecera1" , "Id I, Ida c(8), Ref c(3), Des c(70), Idb I, IdMov I, Scanning c(20), UxB I")
		This.SetTableDef( 1, , ,"Cabecera2" , "Id I, TV1 c(30), V1 c(30), Idb I, IdMov I, Scanning c(20), UxB I")
		This.SetTableDef( 2, , ,"Cabecera3" , "Id I, TV2 c(30), V2 c(30), Idb I, IdMov I, Scanning c(20), UxB I")
		This.SetTableDef( 3, , ,"Cabecera4" , "Id I, Pak c(30), Idb I, IdMov I, Scanning c(20), UxB I, Pesable c(1), IngresoPiezas c(1)")
		This.SetTableDef( 4, , ,"Rec_Articulos" , "Idb I,IdMov I,IdbAsoc I,IdInt I, Id I,"+; 
								"IvaFacturado Y,ImpInt Y,cFact Y, Scanning c(20), UxB I, cBruto Y, SubTot Y, Idp I, IdDivision I,"+;
								"Parte c(20), cPrecio Y, CC c(70), Proveedor c(70), Division c(70),"+;
								"Unidades n(15,3), Cantidad n(15,3), IdOc I, TipoComp c(20), NroComp n(20), Fecha D, Sector I, Seccion I, DesSt c(30), DesSc c(30)")
		This.SetTableDef( 5, , ,"Rec_Precio" , "aCoPre Y, Idb I, IdMov I, IdInt I, IdbAsoc I, Scanning c(20), UxB I, Id I, Sector I, Seccion I, Idp I, IdDivision I")
		This.SetTableDef( 6, , ,"Rec_Factu" , "Idb I, IdMov I, IdInt I, IdbAsoc I, Scanning c(20), UxB I, Id I, aCFacturado Y, Sector I, Seccion I, Idp I, IdDivision I")
		This.SetTableDef( 7, , ,"Rec_Neto" , "Idb I, IdMov I, IdInt I, IdbAsoc I, Scanning c(20), UxB I, Id I, aCNeto Y, Sector I, Seccion I, Idp I, IdDivision I")
	EndProc
EndDefine					
*==Reportes - Recepciones Valorizadas================================
Define Class ResRPTListarFacTraLista as CRes
	DefaultMethod = "RPTListarFac"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"Cabecera1" , "Id I, Ida c(8), Ref c(3), Des c(70), Idb I, IdMov I, Scanning c(20), UxB I")
		This.SetTableDef( 1, , ,"Cabecera2" , "Id I, TV1 c(30), V1 c(30), Idb I, IdMov I, Scanning c(20), UxB I")
		This.SetTableDef( 2, , ,"Cabecera3" , "Id I, TV2 c(30), V2 c(30), Idb I, IdMov I, Scanning c(20), UxB I")
		This.SetTableDef( 3, , ,"Cabecera4" , "Id I, Pak c(30), Idb I, IdMov I, Scanning c(20), UxB I, Pesable c(1), IngresoPiezas c(1)")
		This.SetTableDef( 4, , ,"SectSec" , "Id I, Seccion I, DesSc c(50), Sector I, DesSt c(50)")
		This.SetTableDef( 5, , ,"Tra_Usuario" , "Id I, Idb I, IdMov I, IdInt I, Scanning c(20), UxB I, Fecha D, ApeyNom c(50)")
		This.SetTableDef( 6, , ,"Tra_Numeros" , "Id I, Idb I, IdMov I, IdInt I, Scanning c(20), UxB I, Fecha D, IdMovAsoc I,"+;
								"Parte c(20), Numero c(20),	Estado c(30), CompDet c(70)")
		This.SetTableDef( 7, , ,"Tra_Articulos" , "Id I, Idb I, IdMov I, IdInt I, Scanning c(20), UxB I, Fecha D,"+;
								"Cantidad n(15,2), CC c(70), Total Y, Envia c(70), Unidades n(15,2)")
		This.SetTableDef( 8, , ,"Tra_Cprecio" , "Id I, Idb I, IdMov I, IdInt I, Scanning c(20), UxB I, CostoRep Y")
	EndProc
EndDefine



*=Reportes - _SeleccionarCli================================
Define Class ResRPTCondIvaCliLista as CRes
	DefaultMethod = "ListarCondIva"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"CONDICIONES_IVA","IdValor I, CondIva c(50)")
	EndProc 
EndDefine 
*=Reportes - _SeleccionarCli================================
Define Class ResListarxSeleccionLista as CRes
	DefaultMethod = "ListarxSeleccion"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"ClientesSelec","NroCliente I, TipoDoc c(30), NroDocumento c(20), Apellido c(40),"+;
								"Nombre c(40), Estado c(20),RazonSocial c(50),Servicio c(50),CondicIva c(50),EstadoServ c(20)")
	EndProc 
EndDefine 
*=Reportes - _SeleccionarCli================================
Define Class ResRPTTipoDocLista As CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
	This.SetTableDef( 0, , , , "Descrip C(30),IdTipoDoc I,IdTipoPersona I, PermiteAlta I, Longitudmin I, Longitudmax I, Algoritmo C(30),Esdefault I, CodLegal I, IMask C(30)")
	EndProc 
EndDefine
*=Reportes - _SeleccionarCli================================
Define Class ResRPTServicioLista As CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
	This.settabledef ('Servicio', , , ," Descrip c(40),idServicio I,Entidad c(30), Formservicio c(30), Permitebaja C(1)")
	This.settabledef ('ServicioxAcc', , , ," Descrip c(40),idServicio I,Entidad c(30), Formservicio c(30)")
	This.settabledef ('EmpresaxServicio', , , ," idservicio i,DescServ c(40),idEmpresa I")
	This.settabledef ('CantClientes', , , ," Descrip c(40), Cantidad I")	
	EndProc 
EndDefine 
*============================================================	

*============================================================			 
*============= EXCLUSIVO REPORTES (FIN)======================
*============================================================

*============================================================
Define Class ResStockFisicoLista as CRes
	DefaultMethod = "ListarxCompleto"
	Procedure SetupTables()
		This.SetTableDef( 0, , , 'StockFisico', "IdStock I, Descrip C(30), Apto C(1)")
	EndProc 
EndDefine 
*============================================================
Define Class ResStockPrenumLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 'StockPrenum', , , 'StockPrenum',"Idb I, Idbi I, Id I, NroDesde I, NroHasta I")
	EndProc 
EndDefine 
*============================================================
Define Class ResSubFliaLista as CRes
	DefaultMethod = "ListarxJerarquia"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"SubFlia" , "IdFamilia C(6), Descrip C(30)")
	EndProc 
EndDefine
*============================================================
Define Class ResTipoScanningLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables(),
		This.SetTableDef( 0, , ,"TipoScannings", "Descrip C(30), IdTipoScan C(1)")
	EndProc 
EndDefine 
*============================================================
Define Class ResFeriadosxIdBLista As CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef(0, , ,"Feriados", "IdFeriado I, IdPais C(3), Fecha D, TipoFeriado C(2), Descrip C(50), Traslada C, FHTraslada D, TS C(24)")
	EndProc 
EndDefine 
*============================================================
Define Class ResAtributoBusquedaLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		lcStruc = "IdArticulo C(8),Referencia C(3),DescripcionArticulo C(50),Descripcion C(254),TipoArticulo C(30),"
		lcStruc = lcStruc + "Capacidad C(30),TipoVariedad1 C(35),Variedad1 C(50),TipoVariedad2 C(35),Variedad2 C(50),"
		lcStruc = lcStruc + "Marca c(30),Id I,IdEmpresa I,IdRegion I,IdTipoArticulo C(1),MNA C(1), Medida c(20), Envase c(20), Estado C(1),Sel I, ScanningBulto c(20), CotizaAutom C(1)"
		This.SetTableDef( 0, , ,"ArtiAtributos" , lcStruc )
	EndProc 
EndDefine 
*============================================================
Define Class ResProcesosLista as CRes && Usada por Monitor de Procesos automaticos
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef(0, , , 'Proceso' , "idProceso i, Nombre c(50), Parametro c(50), Hora I, Minuto I, Dias I, " ;
		+ "Estado, Horario C(10),DescDias c(20), Aplicacion c(50), idAplicacion c(3), NombreClase C(30), " ;
		+ "NombreMetodo c(30), DescripCorta c(40)" )
	EndProc	
EndDefine
*============================================================
Define Class ResDevDecomLista as CRes && Usada por devdecomConsAbm
	DefaultMethod = "ListarXMotFH"
	Procedure SetupTables()
		This.SetTableDef(0, , , 'DevDecomCons' , "FhGeneracion c(10), FhEmision c(10), Idb I, IdMov I, NroDevolucion I, IdTipoCompDet I, CompDet C(20), Idp I, RazonSocial C(50), Division I, Denominacion c(30), IdMotivo I, Motivo C(50), EstadoDesc C(15),Estado C(1), Manual C(1), Ts C(24)")
	EndProc	
EndDefine
*============================================================
Define Class ResMotivosLista as CRes
	DefaultMethod = "ListarxTipo"
	Procedure SetupTables()
		This.SetTableDef( 0, , , 'Motivos', "IdMotivo I, idCuenta I, Descrip C(50), Descrip3 C(3), Estado C(1), SignoMotivo I")
	EndProc
EndDefine
*============================================================
Define Class ResRPTTransDevDecLista as CRes
	DefaultMethod = "RPTListarRemito"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"RemitoCab","Idb I, IdMov I, NroRemito c(15), " + ;
			"Scanning C(30), NroScanning C(30), FhGeneracion D, FhEmision D, Idp I, Division I," + ;
			"CCOrigen C(50), TipoCompDet C(50), CAI N(18), FhHastaCAI D, IdbH I, IdEmpresa I, IdRegion I")
			
		This.SetTableDef( 1, , ,"RemitoDet", ;
			"Idb I, IdMov I, Id I, IdArticulo C(8)," + ;
			"Referencia C(3), Descripcion C(50), TipoVariedad1 C(30), Variedad1 C(30), " + ;
			"TipoVariedad2 C(30), Variedad2 C(30), Packaging C(15), Scanning C(20), " + ;
			"Pesable C(1), UxB I, Unidades N(15,3), Cantidad N(15,3)") 
	Endproc
EndDefine
*============================================================
Define Class ResLeerRptAdLista as CRes
	DefaultMethod = "LeerRptAd"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"Empresa", "IdEmpresa I, Empresa C(50), Direccion c(100), Localidad c(100),"+;
								"IdOrden I,Telefono c(30),Fax c(30),Region c(50), Cuit c(20), iibb c(20), FhInicioAct D, Iva c(30)")
	EndProc 
EndDefine 
*============================================================
Define Class ResLeerRptAdProvLista as CRes
	DefaultMethod = "LeerRptAd"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"Prov", "Idp I, RazonSocial c(50),CodigoProv I, IdGrupoEconom I,"+;
								"Division I, Denominacion c(50), NumeroIdent c(13), Localidad c(100),"+;
								"Direccion c(130), CategIva c(30)")
	EndProc 
EndDefine 
*============================================================
Define Class ResCCDatosRptLista as CRes
	DefaultMethod = "LeerRptAd"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"CC","Idb I, idTipo c(1), Descrip c(30), CC I, IdPais c(3), IdOrden I, Direccion c(150), Telefono c(30), Fax c(30), Email c(50), Localidad c(100)")
	EndProc 
EndDefine 
*============================================================
Define Class ResCotCostoLista as CRes
	DefaultMethod = "TraerxCanalVenta"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"COTPcioVta","Id i, IdTipoVenta i, IdZona i, Diferencial n(15,3), PrecioVenta n(15,3), CostoPrecio n(15,3)")
	EndProc 
EndDefine

*============================================================
Define Class ResProvDivImpLista as CRes
	DefaultMethod = "Leer"
	Procedure SetupTables()
		This.SetTableDef( 0,,,"ProvDivImp","Idp i, IdCategIva i, Descrip c(40), RazonSocial c(40), CUIT c(20) ")
	EndProc 
EndDefine
*============================================================
Define Class ResEstadosCompLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"EstadosComp" , "IdTipoComp I, Estado C(1), DescEstado C(50)")
	EndProc 
EndDefine 
*============================================================
*============================================================
* Utilizado para traer todas las modedas vigentes de BOF
*------------------------------------------------------------
Define Class ResCOTTCValoracionLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( "Valoracion",,,"COTTCValoracion","IdMoneda I, FhConvert D, ValorConv N(10,2)")
	EndProc 
EndDefine
*============================================================
* Lista todas las monedas vigentes en MNA.
*------------------------------------------------------------
Define Class ResCOTMonedaLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"COTMonedas", "IdMoneda I, Descrip C(30), MonedaBase C(1)")
	EndProc 
EndDefine 
*============================================================
*============================================================
Define Class ResRelacionesLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"MediasReses" , "IdArticuloMediaRes I")
	EndProc 
EndDefine 
*============================================================
*============================================================
Define Class ResAdmCCLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"AuxCC" ,"Idb I, IdEmpresa I, CC I, Estado C(1)")
	Endproc
EndDefine
*============================================================
* Lista todas los Sectores ó Secciones desde ACCesos
*------------------------------------------------------------
Define Class ResEstructuraSSLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"EstructuraSS" , "Descrip C(30), Sector C(1), Seccion C(1), GranFlia C(1), Flia C(1), SubFlia C(2),IdFamilia C(6), IdEmpresa I, idRegion I")
	EndProc 
EndDefine
*============================================================
* Traer el Tipo de CC de acuerdo al IDB
*------------------------------------------------------------
Define Class ResListaCCTipo as CRes
	DefaultMethod = ""
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"CCTipo" , "idb I, idtipo C(1), Descrip C(30), CC i")
	EndProc 
EndDefine 
*============================================================
* Traer si el CC tiene Stock Fisico Deposito Gondola
*------------------------------------------------------------
Define Class ResStockFisicoXCCLista as CRes
	DefaultMethod = ""
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"StockFisicoXCC" , "idStock i, Descrip C(30)")
	EndProc 
EndDefine
*============================================================
* Traer el stock fisico de un grupo de producto
*------------------------------------------------------------
Define Class ResStockXArtiLista as CRes
	DefaultMethod = ""
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"ArticulosStock" , "id I, idb I, Scanning C(20), "	;
			+ "UxB I, idStock I, CantStock N(15,3), idArticulo C(8)" )
	EndProc 
EndDefine 
*============================================================
Define Class ResMovimientosxDiaLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"MovxDia" , "Id I,Idb I,Unidades I, Cantidad N(15,2)")
	EndProc 
EndDefine 
*============================================================
*============================================================
Define Class ResMoviStockLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"MoviStock" , "Id I, CostoRep N(15,2), Cantidad N(15,2)")
	EndProc 
EndDefine 
*============================================================
*============================================================
Define Class ResFacComprobaTerLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"IvaVenCompT" , "fhgeneracion D, Idb I, IdTipoCompDet I, NroComp N(12,0), Cuit c(20), RazonSocial c(50),"+;
			"cFactSimp N(15,2), comision N(15,2), ImpInt N(15,2), Iva N(10,5), Iva_105 N(10,5),"+;
			"Perc_iva N(15,2), Perc_Ing_Bru N(15,2), Perc_Ing_Bru_BA N(15,2), Total N(15,2)")
		This.SetTableDef( "ArtsTer", , ,"ArtsTer","idcliente I, idtipodoc I, nrodocumento c(50), nombre c(50), kilos Y, importe Y")
	EndProc 
EndDefine 
*============================================================
*============================================================
Define Class ResNdNcEmpLista as CRes
	DefaultMethod = "LibroIvaVentas"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"IvaVenCompT" , "fhgeneracion D, Idb I, IdTipoCompDet I, NroComp N(13,0), Cuit c(20),RazonSocial c(50),"+;
			"cFactSimp N(15,2), comision N(15,2), ImpInt N(15,2), Iva N(10,5), Iva_105 N(10,5),"+;
			"Perc_iva N(15,2), Perc_Ing_Bru N(15,2), Perc_Ing_Bru_BA N(15,2), Total N(15,2)")
		This.SetTableDef("PercepcionesEmp", , ,"PercepcionesEmp" , "FhTransaccion D,"+;
			"CUIT n(11), TipoComp n(3),	LetraComp c(1), Prefijo I, NroComp n(13), CFactSImp n(15,2), Alicuota n(15,2),	"+;
			"MontoPercibido n(15,2), FhImpContable D, Region C(5)")
	EndProc 
EndDefine 
*============================================================
Define Class ResEmpresaCompLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"EmpresaLista","IdEmpresa I, Empresa c(30), IdFmaImpresion I, Descrip C(30), IdPais I, IdTipoCompDet I")
	Endproc
EndDefine
*============================================================
Define Class ResRPTNotasLista as CRes
	* Nota de Credito/Debito de DAIH a Proveedores
	DefaultMethod = "RPTListar"
	Procedure SetupTables()

		This.SetTableDef( 0, , ,"NotaCreDeb", ;
			"IdTipoComp I, Idb I, IdNota I, NroComprobante c(30), "+;
			"Scanning c(30), IdEmpresa I, IdRegion I, IdTipoCompDet I, "+;
			"TipoComp c(30), TipoCompDet c(30), NroNota I, FhGeneracion D, "+;
			"TipoCompR C(50), CC C(50), NroCai N(18), FhVtoCai D, "+;
			"Motivo C(50), IdCuenta I, Cuenta C(30), DNRP C(20), "+;
			"NroCompAsoc C(30), TCDetAsoc C(30), FhVigencia D, Descrip C(254),"+;
			"MotContable C(60), CuentaObjeto C(20), DescCuenta C(50), "+;
			"IdbAsoc I, FhIniAct D, NroAsoc c(20) , NroCopia I ,Copia C(10)")

		This.SetTableDef( 1, , ,"NotaCreDebProv",;
			"IdTipoComp I, Idb I, IdNota I, RazonSocial c(50), Cuit c(20), "+;
			"Calle c(100), Nro c(10), Piso c(5), Oficina c(3), IdPais c(3), "+;
			"IdOrden I, CPostal c(10), IdCategIva I, TelProveedor c(20), "+;
			"DescIVA C(50), Idp I, Division I")
			
		This.SetTableDef( 2, , ,"NotaCreDebFijos","IdTipoComp I, Idb I, IdNota I, Total Y, CFactSImp Y, Iva Y, ImpInt Y")
		This.SetTableDef( 3, , ,"NotaCreDebVar","IdTipoComp I, Idb I, IdNota I,	IdConcepto I, DescTipo c(50), ImporteBase Y, Importe Y")
		This.SetTableDef( 4, , ,"NotaCreDebSS","IdTipoComp I, Idb I, IdNota I,	NroSector I, NroSeccion I, CCImp I, CCImpDes c(30), Sector C(30), Seccion C(30), ImporteBase Y, Importe Y")
		This.SetTableDef( 5, , ,"NotasMotivos","IdTipoComp I, Idb I, IdNota I, IdMotivoCom I, MotivoCom C(100)")
		This.SetTableDef( 6, , ,"NotasReferencia","IdTipoComp I, Idb I, IdNota I, Ref c(30)")				
		This.SetTableDef( 7, , ,"CodigoBarras","IdTipoComp I, Idb I, IdNota I, CharCodigo C(40)")				
	Endproc
EndDefine
*============================================================
*============================================================
Define Class ResUltimoCierreLista as CRes
	DefaultMethod = "BuscarxModReg"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"UltimoCierre","Fecha D, TS C(24)")
	Endproc
EndDefine
*============================================================
*============================================================
Define Class ResDevProvLista as CRes && Usada por devdecomConsAbm
	DefaultMethod = "ListarXEmpRegEmitidos"
	Procedure SetupTables()
		This.SetTableDef(0, , , 'DevProv' , "FhGeneracion D, FhEmision D, "	;
			+ "Idb I, CC I, IdMov I, NroDevolucion I, IdTipoCompDet I, "	;
			+ "CompDet C(20), Idp I, CodigoProv I, RazonSocial C(50), "		;
			+ "Division I, Denominacion c(30), IdMotivo I, Motivo C(50), "	;
			+ "Estado C(1), Manual C(1), Prefijo I, Ts C(24)" )
	EndProc	
EndDefine
*============================================================
Define Class ResNotasPendientesLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef(0, , , "NotasPendientes", "FhVigencia D, IdTipoComp I, idb I, cc I, idnota I, " ;
			+ "ImporteSS Y, Importe Y, IdMoneda I, DescMoneda C(50), idMotivo I, DescMotivo C(50), "	;
			+ "Descrip c(250), IdCuenta I, Estado c(1), Generado C(1), TS C(24), IdSubCuenta I,"	;
			+ "Idp I, Division I, RazonSocial C(50), Denominacion C(50), CodigoProv I, " ; 
			+ "Sector C(1), Seccion C(1), SS I, CuentaObjeto c(10), chk I , FormaPago C(10)" )
	EndProc	
EndDefine

*============================================================
Define Class ResCuotasPendientesLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef(0, , , "CuotasPendientes", "FhCuota D, IdCuota I, Importe Y, "	;
			+ "Nro I, IdTipoOn I, IdMoneda I, DescMoneda C(50), "		;
			+ "idMotivo I, DescMotivo C(50), DescTipoON C(50), "		;
			+ "IdCuenta I, IdON I, Estado C(1), TS C(24), IdSubCuenta I,"	;
			+ "Procesado I, ConfPrevEmi C(1), IdbAdmin I, IdMaterializa I," ;
			+ "Idp I, Division I, RazonSocial C(50), Denominacion C(50), CodigoProv I, " ; 
			+ "Sector C(1), Seccion C(1), SS I, CuentaObjeto c(10), idPeriodo I, chk I, ImporteCostoPrecio Y, Generado C(1), FormaPago C(20)" )
		This.SetTableDef(1, , , "CuotasPendientesDet", "IdON I, IdCuota I, IdImp I, Importe Y" )
	EndProc	
EndDefine
*============================================================
*============================================================
* OP: Documentos Pendientes de la Cta Cte del Proveedor
Define Class ResCtaCteLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( "CtaCte", , , "CtaCteOriginal", "idTipoCompInt I, IdbCompInt I, "	;
						+ "IdMovInt I, MontoNeto Y, MontoBruto Y, MontoActual Y, FhVto D, "	;
						+ "FhGener D, Seleccion I, Descrip3_Tipo C(3), IdTipoCompExt I, NroCompExt C(15), "	;
						+ "CC I, Impuestos Y, IdNroRaiz I, IdNro I, TS C(24), idEmpresa I,"	;
						+ "IdRegion I, IdP I, Division I, Descrip_Tipo C(50), Nivel I, Orden I, FhImpCont D" ) 
		This.SetTableDef( "Deuda", , ,"DeudaControl" , "idEmpresa I, EDescrip C(30), IdRegion I, RDescrip C(30), ";
						+	"Idp I, Division I, Denominacion C(50), SaldoHasta Y, SaldoTotal Y" )
	Endproc
EndDefine

*============================================================
Define Class ResFacCliPendAprob as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( "FacCliPendAprob", , , "FacCliPendAprob", "idTipoCompInt I, IdbCompInt I, IdMovInt I, CC I, "	;
						+ "DescripCC C(50), IdTipoCompDet I, DescripTipoComp C(50), DescripMotivo C(50), "	;
						+ "FhCancel D, MontoActual Y, MontoNeto Y, MontoBruto Y, " ;
						+ "Impuestos Y, IdMoneda I, CoefMoneda I, NroCompExt C(15),  "	;
						+ "Prefijo I, FhGener D, FhVto D, FhImpCont D, " ;
						+ "FhAnulacion D, Estado C(1), DescMoneda C(50), " ;
						+ "Nombre C(50), TS C(24), CuentaObjeto C(10), SubCuenta C(50), " ;
						+ "IdNro I, Descrip C(50), IdMotivo I," ;
						+ "MontoPendiente Y, " ;
						+ "IdSucursal I, NumeroSucursal I, DescripSucursal C(40), " ;
						+ "chk I, FormaPago C(10), Generado C(1), " ;
						+ "DenominacionCliente C(50), NroCliente I, IdCliente I" )
	Endproc
EndDefine


* RPT ============================================================
Define Class ResMotivoRPT as CRes
	DefaultMethod = "ListarxTipoA"
	Procedure SetupTables()
		This.SetTableDef(0, , ,"Motivos", "Motivo C(50), SignoMotivo I, IdCuenta I, IdMotivo I, CuentaObjeto I, Descrip C(50)")
	EndProc 
EndDefine 

* RPT ============================================================
Define Class ResDNRP as CRes
	DefaultMethod = "LeerCompleto"
	Procedure SetupTables()
		This.SetTableDef(0, , ,"EmpresaIdentImp", "IdEmpresa I, IdTipoCT I, NumeroIdent C(20), Usuario C(30), Terminal C(10), Ts C(30)")
		This.SetTableDef(1, , ,"EmpresaImp", "IdEmpresa I, IdTipoCT I, NumeroIdent C(20), Usuario C(30), Terminal C(10), Ts C(30)")
	EndProc 
EndDefine 
*============================================================
Define Class ResRecTransferenciaLista as CRes 
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef(0, , ,"RecepcionesAFacturar", "Idb I, CC I, IdMov I, IdTipoCompDet I, Descrip C(50), Descrip3 C(3), Fecha D, FhGeneracion D, " ;
								+ "IdbAsoc I, CCOrigen I, IdMovAsoc I, IdTipoCompDetAsoc I, DescripOrigen C(50), Descrip3Origen C(3), Manual C(1), Obs C(254), Ts C(24)")
	Endproc
EndDefine
*============================================================
*!*					
*!*	Define Class ResRPTListarCtrlDocEmpLista as CRes 
*!*		DefaultMethod = "RPTListarCtrlDocEmp"
*!*		Procedure SetupTables()
*!*			This.SetTableDef(0, , ,"COMPROBANTE", "IdDoc I, IdTipoComp I, Idb I, IdTipoCompDet I, CC c(70),"+;
*!*								   "NroSecuencia c(20), TipoDoc c(50), FechaGen D, NLegal c(20), Estado C(20), Idp I, IdDivision I, IdCliente I")					  
*!*			This.SetTableDef(1, , ,"Clientes", "IdCliente I, Cliente c(70)")			
*!*			This.SetTableDef(2, , ,"Prov", "Idp I, IdDivision I, Proveedor c(70), Division c(70)")							   
*!*			This.SetTableDef(3, , ,"IMPUESTOS", "IdDoc I, IdTipoComp I, Idb I, IdTipoCompDet I, IVA Y, IVAEX Y,"+;
*!*									"ImpInt Y, cFactSImp Y, Otros Y, Comision Y, PercepcionIVA Y, Total Y, SS I")				
*!*			This.SetTableDef(4, , ,"VARIOS", "IdDoc I, IdTipoComp I, Idb I, IdTipoCompDet I, Estado c(30), Motivo c(70),"+;
*!*								   "FhVencimiento D, Moneda c(20), FhImpContable D, DescManual c(254), DescripDet c(100)")
*!*			This.SetTableDef(5, , ,"CTACTE", "IdDoc I, IdTipoComp I, Idb I, IdTipoCompDet I, FhBaja D,  Asiento c(20),"+;
*!*								   "Cuenta c(30), Sub c(5), SectSecc I,DescST c(30), DescSC c(30)")
*!*			This.SetTableDef(6, , ,"DATOSEXP", "IdDoc I, idTipoComp I, Idb I, IdTipoCompDet I, Importe Y,"+;
*!*								   "IdOc I, OP c(20), ONAsoc c(20)")
*!*		Endproc
*!*	ENDDEFINE
*============================================================
*!* Se creo porque el reporte se divisio en dos
*============================================================
Define Class ResRPTListarCtrlDocEmpProvLista as CRes 
	DefaultMethod = "RPTListarCtrlDocEmpProv"
	Procedure SetupTables()
		This.SetTableDef(0, , ,"COMPROBANTE", "IdDoc I, IdTipoComp I, Idb I, IdTipoCompDet I, CC c(70),"+;
							   "NroSecuencia c(20), TipoDoc c(50), FechaGen D, NLegal c(20), Estado C(20), Idp I, IdDivision I")					  
		This.SetTableDef(1, , ,"Prov", "Idp I, IdDivision I, Proveedor c(70), Division c(70)")							   
		This.SetTableDef(2, , ,"IMPUESTOS", "IdDoc I, IdTipoComp I, Idb I, IdTipoCompDet I, IVA Y, IVAEX Y,"+;
								"ImpInt Y, cFactSImp Y, Otros Y, Comision Y, PercepcionIVA Y, Total Y, SS I")				
		This.SetTableDef(3, , ,"VARIOS", "IdDoc I, IdTipoComp I, Idb I, IdTipoCompDet I, Estado c(30), Motivo c(70),"+;
							   "FhVencimiento D, Moneda c(20), FhImpContable D, DescManual c(254), DescripDet c(100)")
		This.SetTableDef(4, , ,"CTACTE", "IdDoc I, IdTipoComp I, Idb I, IdTipoCompDet I, Asiento c(20),"+;
							   "Cuenta c(30), Sub c(5), SectSecc I,DescST c(30), DescSC c(30)")
		This.SetTableDef(5, , ,"DATOSEXP", "IdDoc I, idTipoComp I, Idb I, IdTipoCompDet I, Importe Y,"+;
							   "IdOc I, OP c(20), ONAsoc c(20)")
	Endproc
ENDDEFINE
*============================================================
*!* Se creo porque el reporte se divisio en dos
*============================================================
*Modificado por Daniel Lacunza el 29/08/2006
*Se agregó en CtaCte el campo Cuenta, en Comprobante los campos NroON y NroCuota, en Varios Motivo
Define Class ResRPTListarCtrlDocEmpCLiLista as CRes 
	DefaultMethod = "RPTListarCtrlDocEmpCli"
	Procedure SetupTables()
		This.SetTableDef("COMPROBANTE", , ,"COMPROBANTE", "IdDoc I, IdTipoComp I, Idb I, IdTipoCompDet I, CC c(70),"+;
							   				"NroSecuencia c(20), TipoDoc c(50), FechaGen D, NLegal c(20), Estado C(20), IdCliente I, NroON I, NroCuota I")					  
	    This.SetTableDef("Clientes", , ,"Clientes", "IdCliente I, Cliente c(70)")			
		This.SetTableDef("IMPUESTOS", , ,"IMPUESTOS", "IdDoc I, IdTipoComp I, Idb I, IdTipoCompDet I, IVA Y, IVAEX Y,"+;
								"ImpInt Y, cFactSImp Y, Otros Y, Comision Y, PercepcionIVA Y, Total Y, SS I")				
		This.SetTableDef("VARIOS", , ,"VARIOS", "IdDoc I, IdTipoComp I, Idb I, IdTipoCompDet I, Estado c(30), Motivo c(70),"+;
							   "Moneda c(20)")
		This.SetTableDef("CTACTE", , ,"CTACTE", "IdDoc I, IdTipoComp I, Idb I, IdTipoCompDet I, Asiento c(20),"+;
							   "Cuenta c(30),Sub c(5), SectSecc I,DescST c(30), DescSC c(30)")
	Endproc
ENDDEFINE
*============================================================

Define Class ResRPTListarCtrlPendAprobLista as CRes 
	DefaultMethod = "RPTListarCtrlPendAprob"
	Procedure SetupTables()
		This.SetTableDef(0, , ,"COMPROBANTE", "IdDoc I, IdTipoComp I, Idb I, IdTipoCompDet I, CC c(70),"+;
							   "NroSecuencia c(20), TipoDoc c(50), FechaGen D, NLegal c(20), Estado C(20), Idp I, IdDivision I, IdCliente I")					  
		This.SetTableDef(1, , ,"Prov", "Idp I, IdDivision I, Proveedor c(70), Division c(70), saldo Y")							   
		This.SetTableDef(2, , ,"IMPUESTOS", "IdDoc I, IdTipoComp I, Idb I, IdTipoCompDet I, IVA Y, IVAEX Y,"+;
								"ImpInt Y, cFactSImp Y, Otros Y, Comision Y, PercepcionIVA Y, Total Y, SS I")				
		This.SetTableDef(3, , ,"VARIOS", "IdDoc I, IdTipoComp I, Idb I, IdTipoCompDet I, Estado c(30), Motivo c(70),"+;
							   "FhVencimiento D, Moneda c(20), FhImpContable D, DescManual c(254), DescripDet c(100)")
		This.SetTableDef(4, , ,"CTACTE", "IdDoc I, IdTipoComp I, Idb I, IdTipoCompDet I, FhBaja D,  Asiento c(20),"+;
							   "Cuenta c(30), Sub c(5), SectSecc I,DescST c(30), DescSC c(30)")
		This.SetTableDef(5, , ,"DATOSEXP", "IdDoc I, idTipoComp I, Idb I, IdTipoCompDet I, Importe Y,"+;
							   "IdOc I, OP c(20), ONAsoc c(20)")
	Endproc
EndDefine

*============================================================
Define Class ResRPTListarAprobIndivLista as CRes 
	DefaultMethod = "RPTListarCtrlAutoIndiv"
	Procedure SetupTables()
		This.SetTableDef(0, , , "COMPROBANTE", "NroSecuencia C(16), TipoDoc c(100), FechaGen D, FhImpContable D, "+;
								"NLegal C(13), Idp I, IdDivision I,	cFactSImp Y, IVA Y, Total Y, Descrip c(250), "+;
								"Motivo c(100), Cuenta c(100), Sub c(4), SectSecc c(2), DescST c(100), DescSC c(100), "+;
								"Nro I, idcuota I, Saldo1H Y, Saldo2H Y, Saldo3H Y, Saldo1T Y, Saldo2T Y, Saldo3T Y, "+;
								"Autoriza c(100), TsAutoriza D")
		This.SetTableDef(1, , ,"Prov", "Idp I, IdDivision I, Proveedor c(70), Division c(70)")
	Endproc
EndDefine
*============================================================

Define Class ResRPTListarCuotaPendAprobLista as CRes 
	DefaultMethod = "RPTListarPend"
	Procedure SetupTables()
		This.SetTableDef(0, , , "CuotasPendientes", "FhCuota D, IdCuota I, Importe Y, Nro I, IdTipoON I, DescMoneda c(30),"+;
								"IdMaterializa I, DescMotivo c(50), DescTipoON c(50), Estado c(1), ConfPrevEmi c(1), Idp I,"+;
								"Division I, Sector c(1), seccion C(1), CuentaObjeto c(4), SubCta c(4), idperiodo I, Generado c(1)")
		This.SetTableDef(1, , ,"Prov", "Idp I, IdDivision I, Proveedor c(70), Division c(70), saldo Y")							   
	Endproc
EndDefine

*============================================================
Define Class ResRPTListarDocProvLista as CRes 
	DefaultMethod = "RPTListarDocProv"
	Procedure SetupTables()
		This.SetTableDef(0, , ,"FacturaNota", "Idb I, IdMovP I, IdTipoComp I, Fecha D, Estado c(30),TipoComp c(30),"+;
							   "DocAsoc c(15), FSMB Y, IVAMB Y, IIMB Y, FSMC Y, IVAMC Y, IIMC Y, VARMC Y, VARMB Y,"+;
							   "Idp I, Division c(70), Proveedor c(70), Legal c(20), Total Y, BrutoNG Y,"+;
							   "IdMonedaComp I,DescripMoneda c(30), Secuencia c(20), IdOc I, PerIva Y , descrip C(50) , CuentaObj I ,DescripCuenta C(50)" )
	Endproc
EndDefine
*============================================================
Define Class ResParametrosImpLista as CRes
	DefaultMethod = "Leer"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"ParametrosImp","IdParam I, Descrip c(50), Valor c(50), Terminal c(15), Usuario c(50), Ts c(24)")
	Endproc
EndDefine
*============================================================
*==_ResultaProv - Reportes===================================
Define Class ResListarxSectSeccLista as CRes
	DefaultMethod = "ListarxSectSecc"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"ProvArt" , "Idp I,Division I,IdEmpresa I,IdRegion I")
	EndProc 
EndDefine 
*==_ResultaProv - Reportes===================================
Define Class ResCategIvaLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,'CategIva' ,"IdCategIva I, Descrip C(30), Descrip3 C(3), Ts C(24)")
	Endproc
Enddefine
*==Reportes===================================
Define Class ResRPTNDNCEmpLista as CRes
	DefaultMethod = "RPTListarNDNCEmpNoAsOP"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"Notas" ,"IdNota I,Idb I,IdTipoComp I,IdMotivo I,Legal c(20),CompDet c(30),Motivo c(50),"+;
								"ApeyNom c(50),Monto Y,Division c(100),Proveedor c(100),Estado c(20), NroSecuencia c(20),"+;
								"Idp I, Div I, FhGeneracion D, FhVigencia D, Moneda C(30)")
	Endproc
Enddefine

*==Reportes===================================
Define Class ResRPTListarGFGLista as CRes
	DefaultMethod = "RPTListarGFG"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"Cabecera" ,"Idb I,IdMov I, IdMovPR I, IdbPR I, Provincia c(50),Localidad c(50),Calle c(50),NroTropa n(15),Frigorifico c(70),"+;
								"Cuit c(20),NroSenasa c(20), SitImp c(50), NroGuiaBanco n(12), NroInt c(20), Nro n(5), Fecha D")
		This.SetTableDef( 1, , ,"Detalle" ,"Idb I,IdMov I, IdMovPR I, IdbPR I, CantCabezas n(6),CantKilos n(12,3),NroTropa n(15),NroGuia I,"+;
								"Categoria c(50),Procedencia c(50),KProdFaena n(15,2), ImpTot n(15,2), FechaR D, NroInt c(20)")
	EndProc
Enddefine
*============================================================
*============================================================
Define Class ResPosGeoLista as CRes
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"PosGeos" ,"IdOrden I, IdPais C(3), IdPosGeo I, IdPrecedencia I, Descrip C(30)")
	EndProc 
EndDefine 
*============================================================
*============================================================
Define Class ResImpItemLista as CRes
	Procedure SetupTables()
		This.SetTableDef( "ImpItem", , ,"ImpItem" ,"IdImpTipo I, Descrip C(30)")
	EndProc 
EndDefine 
*============================================================
*============================================================
Define Class ResRecepcionLista as CRes
	Procedure SetupTables()
		This.SetTableDef( "prodcarnes", , ,"prodcarnes" ,"idp I, subproducto c(1),cantidad n(15,2), CfactSimp Y")
	EndProc 
EndDefine 
*============================================================
*============================================================
Define Class ResParametrosPathLista as CRes
	DefaultMethod = "Leer"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"ParametrosPath" ,"IdOrden I, Path c(254)")
	EndProc 
EndDefine 
*============================================================
Define Class ResFacturaAsocLista as CRes
	DefaultMethod = "Leer"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"FacturaAsociada" ,"idB I, IdMovP I")
	EndProc 
EndDefine 
*============================================================
Define Class ResRPTListarxDeudaLista as CRes
	DefaultMethod = "ListarxDeuda_Comp"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"CtaCteLista" ,"Tipo c(1),DescripComp c(50),CompInt c(20),Estado c(1),CompRaiz c(20),"+;
								"IdRegion I,CodigoProv I,RazonSocial c(50),Denominacion c(50),FhGener d,FhVto d,"+;
								"FhImpCont d,Descrip c(50),NroCompExt c(20),MontoNeto Y,Impuestos Y,MontoBruto Y,Moneda Y,"+;
								"DescripTipoComp c(50),CoefMoneda Y,Far Y,MontoActual Y,BocaDes c(50),Empresa c(50),"+;
								"Region c(50)")
	EndProc
EndDefine
*============================================================
Define Class ResTraeIdOCLista as CRes
	DefaultMethod = "TraerIdoc"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"OCTrae" , "Nro I, IdOc I, IdTipoOc I")
	EndProc 
EndDefine
*==Seleccion de Articulos - Reportes=========================
Define Class ResRPTPdLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"PD_Seleccion" ,"idb I,CC I,Descrip c(50),Estado c(1),idtipo c(1),idempresa I,idregion I")
	Endproc
EndDefine
*============================================================
Define Class ResRPTFactuLista as CRes
	* Facturas
	DefaultMethod = "RPTFactuLista"
	Procedure SetupTables()
		
		lcParam1 = "IdTipoComp I, Idb I, IdFact I, NroComprobante c(30), "+;
			"Scanning c(30), IdEmpresa I, IdRegion I, IdTipoCompDet I, "+;
			"TipoComp c(30), TipoCompDet c(50), NroFactura I, FhGeneracion D, "+;
			"TipoCompR C(50), CC C(50), NroCaiEmp N(18), FhVtoCaiEmp D, "+;
			"Motivo C(50), IdCuenta I, Cuenta C(30), DNRP C(20), "		

		lcParam2 = "IdCliente I, IdSucursal I, Nombre C(40), Domicilio C(254), "+;
			"Telefono C(20), CUIT C(30), FhImpContable D, IngBrutosEmp C(18), "+;
			"ImpInternosEmp C(18), MontoPendiente Y, MontoOriginal Y, "+;	
			"Observaciones C(254), "

		lcParam3 = "NroCompAsoc C(30), TCDetAsoc C(30), FhVigencia D, Descrip C(254),"+;
			"MotContable C(30), CuentaObjeto C(20), DescCuenta C(50), "+;
			"IdbAsoc I, Origen C(1), NroCompDes C(15), CCDes C(50), "+;
			"NroRemito C(15), CCOrigen C(50), FhIniAct D, Estado C(1), NroCopia I, CopiaDescrip c(50)"

		This.SetTableDef( 0, , ,"FacturaCab", lcParam1 + lcParam2 + lcParam3)

		This.SetTableDef( 1, , ,"FacturaRef", ;
			"IdTipoComp I, Idb I, IdFact I, NroCompDes C(15), CCDes C(50), NroRemito C(15), CCOrigen C(50)")
				
		This.SetTableDef( 2, , ,"FacturaFijos", ;
			"IdTipoComp I, Idb I, IdFact I, Total Y, CBruto Y, "+;	
			"CPrecio Y, CFact Y, CFactSImp Y, CNeto Y, Rec Y, RecFin Y, "+;	
			"OtrosGastos Y, DtoCaja Y, Iva Y, IvaExento Y, ImpInt Y")
					
		This.SetTableDef( 3, , ,"FacturaVar", ;
			"IdTipoComp I, Idb I, IdFact I,	IdConcepto I, "+;
			"DescTipo c(50), ImporteBase Y, Importe Y")

		This.SetTableDef( 4, , ,"FacturaArt", ;
			"IdTipoComp I, Idb I, IdFact I,	Cantidad N(15,3), CostoUnitario Y, Total Y, "+;	
			"Id I, Scanning C(20), UxB I, Idarticulo C(8), "+;	
			"Referencia c(8), Descripcion C(50), Packaging C(15), "+;
			"TipoVariedad1 C(50), Variedad1 C(50)")

		This.SetTableDef( 5, , ,"CodigoBarras","IdTipoComp I, Idb I, IdFact I, CharCodigo C(40)")				
	Endproc
EndDefine
*============================================================
Define Class ResRPTFactuTercLista as CRes
	* Facturas
	*--DefaultMethod = "RPTFactuListaterc"
	Procedure SetupTables()
		
		lcParam1 = "IdTipoComp I, Idb I, IdFact I, NroComprobante c(30), "+;
			"Scanning c(30), IdEmpresa I, IdRegion I, IdTipoCompDet I, "+;
			"TipoComp c(30), TipoCompDet c(50), NroFactura I, FhGeneracion D, "+;
			"TipoCompR C(50), CC C(50), NroCaiEmp N(18), FhVtoCaiEmp D, "+;
			"Motivo C(50), IdCuenta I, Cuenta C(30), DNRP C(20), "		

		lcParam2 = "IdCliente I, IdSucursal I, Nombre C(40), Domicilio C(254), "+;
			"Telefono C(20), CUIT C(30), FhImpContable D, IngBrutosEmp C(18), "+;
			"ImpInternosEmp C(18), MontoPendiente Y, MontoOriginal Y, "+;	
			"Observaciones C(254), "

		lcParam3 = "NroCompAsoc C(30), TCDetAsoc C(30), FhVigencia D, Descrip C(254),"+;
			"MotContable C(30), CuentaObjeto C(20), DescCuenta C(50), "+;
			"IdbAsoc I, Origen C(1), NroCompDes C(15), CCDes C(50), "+;
			"NroRemito C(15), CCOrigen C(50), FhIniAct D, Estado C(1) , NroCopia I, CopiaDescrip c(50)"

	
		This.SetTableDef( 0, , ,"FacturaCab", lcParam1 + lcParam2 + lcParam3 )

				
		This.SetTableDef( 1, , ,"FacturaFijos", ;
			"IdTipoComp I, Idb I, IdFact I, Total Y, CBruto Y, "+;	
			"CPrecio Y, CFact Y, CFactSImp Y, CNeto Y, Rec Y, RecFin Y, "+;	
			"OtrosGastos Y, DtoCaja Y, Iva Y, IvaExento Y, ImpInt Y")
					
		This.SetTableDef( 2, , ,"FacturaVar", ;
			"IdTipoComp I, Idb I, IdFact I,	IdConcepto I, "+;
			"DescTipo c(50), ImporteBase Y, Importe Y")

		This.SetTableDef( 3, , ,"CodigoBarras","IdTipoComp I, Idb I, IdFact I, CharCodigo C(40)")

		This.SetTableDef( 4, , ,"FacturaMot","IdTipoComp I ,Idb I , IdFact I , IdMotivo I , Descrip C(50)")

		This.SetTableDef( 5, , ,"FacturaRef", ;
			"IdTipoComp I, Idb I, IdFact I, NroCompDes C(15), CCDes C(50), NroRemito C(15), CCOrigen C(50)")
		
		This.SetTableDef( 6, , ,"FacturaArt", ;
			"IdTipoComp I, Idb I, IdFact I,	Cantidad N(15,3), CostoUnitario Y, Total Y, "+;	
			"Id I, Scanning C(20), UxB I, Idarticulo C(8), "+;	
			"Referencia c(8), Descripcion C(50), Packaging C(15), "+;
			"TipoVariedad1 C(50), Variedad1 C(50)")
			
		This.SetTableDef( "Referencias", , ,"Referencias","IdTipoComp I ,Idb I , IdFact I , Ref c(30)")

		
	Endproc
ENDDEFINE
*============================================================
Define Class ResRPTFactuListaCarnes as CRes
	* Facturas
	*DefaultMethod = "RPTFactuListaCarnes"
	Procedure SetupTables()		
		lcParam1 = "IdTipoComp I, Idb I, IdFact I, NroComprobante c(30), "+;
			"Scanning c(30), IdEmpresa I, IdRegion I, IdTipoCompDet I, "+;
			"TipoComp c(30), TipoCompDet c(50), NroFactura I, FhGeneracion D, "+;
			"TipoCompR C(50), CC C(50), NroCaiEmp N(18), FhVtoCaiEmp D, "+;
			"Motivo C(50), IdCuenta I, Cuenta C(30), DNRP C(20), "		

		lcParam2 = "IdCliente I, IdSucursal I, Nombre C(40), Domicilio C(254), "+;
			"Telefono C(20), CUIT C(30), FhImpContable D, IngBrutosEmp C(18), "+;
			"ImpInternosEmp C(18), MontoPendiente Y, MontoOriginal Y, "+;	
			"Observaciones C(254), "

		lcParam3 = "NroCompAsoc C(30), TCDetAsoc C(30), FhVigencia D, Descrip C(254),"+;
			"MotContable C(30), CuentaObjeto C(20), DescCuenta C(50), "+;
			"IdbAsoc I, Origen C(1), NroCompDes C(15), CCDes C(50), "+;
			"NroRemito C(15), CCOrigen C(50), FhIniAct D, Estado C(1), NroCopia I, CopiaDescrip C(50)"

		This.SetTableDef( 0, , ,"FacturaCab", lcParam1 + lcParam2 + lcParam3)

		This.SetTableDef( 1, , ,"FacturaRef", ;
			"IdTipoComp I, Idb I, IdFact I, NroCompDes C(15), CCDes C(50), NroRemito C(15), CCOrigen C(50)")
				
		This.SetTableDef( 2, , ,"FacturaFijos", ;
			"IdTipoComp I, Idb I, IdFact I, Total Y, CBruto Y, "+;	
			"CPrecio Y, CFact Y, CFactSImp Y, CNeto Y, Rec Y, RecFin Y, "+;	
			"OtrosGastos Y, DtoCaja Y, Iva Y, IvaExento Y, ImpInt Y")
					
		This.SetTableDef( 3, , ,"FacturaVar", ;
			"IdTipoComp I, Idb I, IdFact I,	IdConcepto I, "+;
			"DescTipo c(50), ImporteBase Y, Importe Y")

		This.SetTableDef( 4, , ,"FacturaArt", ;
			"IdTipoComp I, Idb I, IdFact I,	Cantidad N(15,3), CostoUnitario Y, Total Y, "+;	
			"Id I, Scanning C(20), UxB I, Idarticulo C(8), "+;	
			"Referencia c(8), Descripcion C(50), Packaging C(15), "+;
			"TipoVariedad1 C(50), Variedad1 C(50)")
			
		This.SetTableDef( 5, , ,"FacturaMot","IdTipoComp I ,Idb I , IdFact I , IdMotivo I , Descrip C(50)")
		
		This.SetTableDef( 6, , ,"CodigoBarras","IdTipoComp I, Idb I, IdFact I, CharCodigo C(40)")
	Endproc
EndDefine
*============================================================
Define Class ResRPTPreDocLista as CRes
	DefaultMethod = "RPTListarPreimp"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"Documentos" ,"IdTipoComp I, Idb I, IdFact I, IdNota I, IdTipoCompDet I, Doc c(1), FhGeneracion D")
	Endproc
EndDefine
*============================================================
Define Class ResRPTListarNdpProvLista as CRes
	DefaultMethod = "RPTListarNdpProv"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"Notas" ,"Idb I, IdNota I, IdTipoComp I,CCEmite c(60),CCImput c(60),Proveedor c(60),DescDiv c(60),"+;
								"Legal c(20), NroSecuencia c(20), Motivo c(50), TipoComp c(50), ApeyNom c(50),IVA Y,"+;
								"Total Y,cFactSImp Y, ImpInt Y, Otros Y, FhGeneracion d, Idp I, Division I, Estado c(20),"+;
								"FechaLeg D, Cuenta c(50), Obs c(254), Denominacion c(50), RazonSocial c(50), FhImpContable D")
		This.settabledef (1, , ,"SECTSECC","Idb I, IdNota I, IdTipoComp I, SectSecc c(2), DesSect c(30), DesSecc c(30), Sector c(1), Seccion c(1)")
		This.settabledef (2, , ,"Cuenta","Idb I, IdNota I, IdTipoComp I, SS c(2), CtaCon c(30), Importe Y")
	Endproc
EndDefine
*============================================================
Define Class ResRPTCondIvaLista As CRes
	DefaultMethod = "ListarCondIva"
	Procedure SetupTables()
	This.settabledef (0, , ,"COND_IVA","IdCliente I,CondIva c(50)")
	EndProc 
EndDefine 
*===========================================================
Define Class ResRPTProvDivLista As CRes
	DefaultMethod = "ListarDesc"
	Procedure SetupTables()
	This.settabledef (0, , ,"ProvDiv","Idp I, Division I, RazonSocial c(50), Denominacion c(50), CodigoProv I")
	EndProc 
EndDefine 
*===========================================================
Define Class ResPedidoOCAListarDatosArt As CRes
	DefaultMethod = "ListarDatosArt"
	Procedure SetupTables()
	This.settabledef (0, , ,"DocDetalle","Id I, Scanning C(20), UxB I, CantPedida I, CantEntrega N(15,3), Entrega C(1), IgnoraAptitud C(1), Ts C(24)")
	EndProc 
EndDefine 
*===========================================================
Define Class ResOCCabeListarDatosArt As CRes
	DefaultMethod = "ListarDatosArt"
	Procedure SetupTables()
	This.settabledef (0, , ,"DatosArt","IdOc I, Id I, Scanning C(20), UxB I, IdbAsoc I, IgnorarAptitud C(1), Cantidad N(15,3), CantEntregada N(15,3), EntregaArt C(1), NroDesde I, NroHasta I, Ts C(24)")
	EndProc 
EndDefine 
*===========================================================
Define Class ResToleranciaListar As CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
	This.settabledef (0, , ,"Tolerancia","Id I, ToleraMin N(6,2), ToleraMax N(6,2)")
	EndProc 
EndDefine 
*===========================================================
Define Class ResRPTRecepxProvLista As CRes
	DefaultMethod = "RPTListarxProv"
	Procedure SetupTables()
		This.settabledef (0, , ,"RecepProvCab","Descrip c(20), Orden I, Idp I, Division I, sector c(1), seccion c(1),CBruto Y, CPrecio Y, Cfact Y, CFactSImp Y, CNeto Y, Rec Y, "+;
								"RecFin Y, OtrosGastos Y, DtoCaja Y, IVAFacturado Y, IVAExento Y, ImpInt Y")
		This.settabledef (1, , ,"RecepProveedores","Idp I, Division I, CodigoProv I, RazonSocial c(50), Denominacion c(50)")
		This.settabledef (2, , ,"RecepSect","Sector c(1), De c(30)")
		This.settabledef (3, , ,"RecepSecc","Sector c(1), Seccion c(1), De c(30)")
	EndProc 
EndDefine 
*===========================================================
Define Class ResRPTComprobantesLista As CRes
	DefaultMethod = "RPTListarInterAC"
	Procedure SetupTables()
	This.settabledef (0, , ,"INTERCA","FhGen d, FhEm D, Secuencia c(20), Legal c(20), Estado c(20), ERD c(60), ERH c(60), CD c(100),"+;
							"CH c(100), IVA Y, CPrecio Y, Total Y, RegEmpHasta c(70) ")
	EndProc 
EndDefine 
*===========================================================
Define Class ResRPTCobroPagoLista As CRes
	DefaultMethod = "RPTListarTasa"
	Procedure SetupTables()
		This.settabledef (0, , ,"Cabecera1","Id I, Ida c(8), Ref c(3), Des c(50)")
		This.settabledef (1, , ,"Cabecera2","Id I, TV1 c(50), V1 c(50)")
		This.settabledef (2, , ,"Cabecera3","Id I, TV2 c(50), V2 c(50)")
		This.settabledef (3, , ,"Cabecera4","Id I, Pak c(11)")
		This.settabledef (4, , ,"DatosTasa","Id I, Idb I, Local c(60), CC I, ToTasa Y, Cantidad n(15,3), CodigoProv I, RazonSocial c(50), Division I, Denominacion c(50), Idp I, Sector c(1), Seccion c(1), DesST c(30), DesSC c(30), Parte c(20), Nrotransferencia C(20)")
	EndProc 
EndDefine 
*===========================================================
Define Class ResMuniCCLista As CRes
	DefaultMethod = "ListarxIdbXML"
	Procedure SetupTables()
		This.settabledef (0, , ,"IdOrdenxIdb","Idb I, IdOrden I, IdPosGeo I, Descrip c(50)")
		This.settabledef (1, , ,"Provincias","IdOrden I, IdPosGeo I, Descrip c(50), Precede I")
	EndProc 
EndDefine 
*===========================================================
Define Class ResTasaxMunXMLLista As CRes
	DefaultMethod = "TasaxMunXML"
	Procedure SetupTables()
		This.settabledef (0, , ,"TASA","Id I, IdOrden I, IdTipoMT I, UniMedida c(30), Tasa n(6,4), Equivalencia n(6,2)")
	EndProc 
EndDefine 
*===========================================================
*===========================================================
Define Class ResFechaContableLista As CRes
	DefaultMethod = "Leer"
	Procedure SetupTables()
		This.settabledef (0, , ,"FhContable","Idb i, IdTipoComp i, Fecha d, Ts c(24)")
	EndProc 
EndDefine 
*===========================================================
*===========================================================
Define Class ResFacProvConceptos As CRes
	DefaultMethod = "ListarxXmlIdOrden"
	Procedure SetupTables()
		This.settabledef (0, , ,"ImpItem","IdImpTipo i, Descrip c(50), Estado c(1), IdPais c(3), IdConcepto i")
	EndProc 
EndDefine 
*===========================================================
Define Class ResCtaCteOffLista As CRes
	DefaultMethod = "ListarProceso"
	Procedure SetupTables()
		This.settabledef (0, , ,"Procesos","IdProc i, IdEmpresa i, IdRegion i, Periodo C(6), FhProceso d, Origen c(1), CantReg i")
	EndProc 
EndDefine 
*===========================================================


*==Reportes - Recepciones Valorizadas================================
* 05/09/2002 M.Nievas
Define Class ResRPTListarFacRecLista2 as CRes
	DefaultMethod = "RPTListarFac"
	Procedure SetupTables()
	
		This.SetTableDef( 0, , ,"REC_Cabecera" , ;
				"Idb I, IdMov I, Fecha D, IdOc I, TipoComp C(20), NroComp C(30), " + ;
				"Idp I, Division I, Parte C(20), Estado C(20)")
				
		This.SetTableDef( 1, , ,"REC_ARTICULOS" , ;
				"Idb I,IdMov I,IdbAsoc I, Id I, IdInt I, Scanning c(20), UxB I, "+; 
				"cBruto Y, SubTot Y, IvaFacturado Y, "+; 
				"ImpInt Y, cPrecio Y, Cantidad n(15,3), Unidades n(15,3), "+; 
				"aCPre Y, aCFac Y, aCNet Y")
				
		This.SetTableDef( 2, , ,"REC_Prov", "Idp I, Division I, Prov c(50), Div c(50)")
		This.SetTableDef( 3, , ,"REC_DET0" , "Id I, Sector C(1), Seccion C(1), Ar c(8), Re c(3), De c(50)")
		This.SetTableDef( 4, , ,"REC_DET1" , "Id I, T1 c(30), V1 c(30)")
		This.SetTableDef( 5, , ,"REC_DET2" , "Id I, T2 c(30), V2 c(30)")
		This.SetTableDef( 6, , ,"REC_DET3" , "Id I, Pa c(30), Pe c(1), IP c(1)")
		This.SetTableDef( 7, , ,"REC_Sect" , "Sector C(1), De C(30)")
		This.SetTableDef( 8, , ,"REC_Secc" , "Sector C(1), Seccion C(1), De C(30)")

	EndProc
EndDefine		

*==Reportes - Recepciones Valorizadas================================
*==06/09/02 - Ariel Slutsky
Define Class ResRPTListarFacTraLista2 as CRes
  DefaultMethod = "RPTListarFac"
  Procedure SetupTables()
	  This.SetTableDef( 0, , ,"TRA_CABECERA","Idb I,IdMov I,IdbAsoc I,Fecha d,IdMovAsoc I, Id I,Parte c(20),"+;
							  "Numero n(20), Estado c(20),CompDet c(50),Usuario c(50),IdInt I,Scanning c(20),UxB I,"+;
							  "Total Y,Unidades n(15,3),Cantidades n(15,3),aCPre Y, Sector c(1), Seccion c(1)")
	  This.SetTableDef( 1, , ,"TRA_CC", "Idb I, CC c(70)")
	  This.SetTableDef( 2, , ,"TRA_CCASOC", "IdbAsoc I, Envia c(70)")
	  This.SetTableDef( 3, , ,"TRA_ARTICULOS", "Idb I, IdMov I, Id I, IdInt I, Scanning c(20), UxB I, Total Y, Cantidad n(15,2), Unidades n(15,2), aCPre Y")
	  This.SetTableDef( 4, , ,"TRA_DET0", "Id I, Sector c(1), Seccion c(1), Ar c(8), Re c(3), De c(70)")
	  This.SetTableDef( 5, , ,"TRA_DET1", "Id I, T1 c(30), V1 c(30)")
	  This.SetTableDef( 6, , ,"TRA_DET2", "Id I, T2 c(30), V2 c(30)")
	  This.SetTableDef( 7, , ,"TRA_DET3", "Id I, Pa c(30), Pe c(2), IP c(2)")
	  This.SetTableDef( 8, , ,"TRA_SECT", "Id I, Sector c(1), De c(70)")
	  This.SetTableDef( 9, , ,"TRA_SECC", "Id I, Sector c(1), Seccion c(1), De c(70)")
  EndProc
EndDefine


*==Reportes - Libro Iva================================
Define Class ResRPTLibroIvaCompLista as CRes
  DefaultMethod = "RPTLibroIvaComp"
  Procedure SetupTables()
	  This.SetTableDef( 0, , ,"LibroIvaCompras", "FhGen d, Pref c(5), Nro c(8), TipoCliProv c(1), CliProv I,"+;
	  						  "MontoG n(15,2), Comis n(15,2), Iva n(15,2), ImpInt n(15,2),PerIva n(15,2), PerIngBru n(15,2),"+;
	  						  "PerIngBruBA n(15,2), Total n(15,2), DescripComp c(50)")
	  This.SetTableDef( 1, , ,"TotalesIvaCompras", "TipoComp c(70), MontoGravado n(15,2), Comision n(15,2), IVA n(15,2), IvaExento n(15,2), ImpInt n(15,2),"+;
	  						  "Perc_IVA n(15,2), Perc_Ing_Bru n(15,2), Perc_Ing_Bru_BA n(15,2), MontoTotal n(15,2)") 
	  This.SetTableDef( 2, , ,"InterfazIvaCompras", "FhGen d, DescripComp c(3), Comprobante c(12), TipoCliProv c(1), CliProv I,"+;
	  						  "Alic n(5,2), MontoG n(15,2), Exento n(15,2), Iva n(15,2), ImpInt n(15,2),PerIva n(15,2),PerIngBru n(15,2),"+;
	  						  "PerIngBruBA n(15,2), Total n(15,2), NroCai n(18), FhVtoCai d, Paginas I, ValorConv I") 
 EndProc
EndDefine
*==Reportes - Libro Iva================================
Define Class ResRPTListarCPELista as CRes
  DefaultMethod = "ListarCPE"
  Procedure SetupTables()
	  This.SetTableDef( 0, , ,"Adicional", "Id I, Tipo c(1), Descrip c(50), Cuit c(20), Resp I")
  EndProc
EndDefine
*================================================================================
Define Class ResRPTCtaCteLista as CRes
  DefaultMethod = "RPTListarCtaCte"
  Procedure SetupTables()
	  This.SetTableDef( 0, , ,"SaldoInicial", "IdEmpresa I,  IdRegion I, Idp I, Division I, FechaDesde D, MontoNeto Y, Impuestos Y, MontoBruto Y, DescripMoneda c(30), Far Y, MontoActual Y")
  	  This.SetTableDef( 1, , ,"PagosPeriodo", "IdEmpresa I,  IdRegion I, Idp I, Division I, Secuencia c(50), Fecha D, FhVto D, FhImpCont D, IdTipoCompInt I, idTipoCompExt I, NroCompExt c(15), MontoNeto Y, Impuestos Y, MontoBruto Y, Descrip c(30), Far Y, MontoActual Y, cc I")
	  This.SetTableDef( 2, , ,"SaldoFinal", "IdEmpresa I,  IdRegion I, Idp I, Division I, Secuencia c(50), Fecha D, FhVto D, FhImpCont D, IdTipoCompInt I, idTipoCompExt I, NroCompExt c(15), MontoNeto Y, Impuestos Y, MontoBruto Y, Descrip c(30), Far Y, MontoActual Y, cc I")
	  This.SetTableDef( 3, , ,"Proveedor", "Idp I, CodigoProv I, RazonSocial c(50), Division I, Denominacion c(50)")
	  This.SetTableDef( 4, , ,"ComprobantesInt", "IdTipoComp I, Descrip c(50)")
	  This.SetTableDef( 5, , ,"ComprobantesExt", "IdTipoCompDet I, Descrip c(50)")
   	  This.SetTableDef( 6, , ,"BajasPeriodo", "IdEmpresa I,  IdRegion I, Idp I, Division I, Secuencia c(50), Fecha D, FhVto D, FhImpCont D, IdTipoCompInt I, idTipoCompExt I, NroCompExt c(15), MontoNeto Y, Impuestos Y, MontoBruto Y, Descrip c(30), Far Y, MontoActual Y, cc I")
  EndProc
EndDefine
*==Reportes - SeleccionarCC===================================
Define Class ResRPTCCxAccLista as CRes
	DefaultMethod = "ListarCCxUsrApOP"
	Procedure SetupTables()
		This.SetTableDef(0, , ,'LCC',"IdUsuario I,IdPerfil I,IdPais c(3),IdEmpresa I,IdRegion I,IdCadena I,IdbDesde I,IdbHasta I")
	EndProc
EndDefine
*============================================================
*==Reportes - Recepciones del Prov===================================
Define Class ResRPTListarFacManLista as CRes
	DefaultMethod = "RPTListarFacMan"
	Procedure SetupTables()
		This.SetTableDef(0, , ,'ManlibaRango',"IdTemp I,Tabla c(1),Minimo I,Maximo I")
	EndProc
EndDefine
*==Reportes - Recepciones del Prov===================================
Define Class ResRPTListarCABManLista as CRes
	DefaultMethod = "RPTListarCAB"
	Procedure SetupTables()
		This.SetTableDef(0, , ,'Tra_Cabecera_Man',"Idb I,IdMov I,IdbAsoc I,Fecha d,IdMovAsoc I, Id I,Parte c(20),"+;
								"Numero n(20), Estado c(20),CompDet c(50),Usuario c(50),IdInt I,Scanning c(20),UxB I,"+;
								"Total Y,Unidades n(15,3),Cantidades n(15,3),aCPre Y, Sector c(1), Seccion c(1)")
	EndProc
EndDefine
*==Reportes - Recepciones del Prov===================================
Define Class ResRPTListarRESManLista as CRes
	DefaultMethod = "RPTListarRES"
	Procedure SetupTables()
		This.SetTableDef(0, , ,'Tra_CC_Man',"Idb I,CC c(50)")
		This.SetTableDef(1, , ,'Tra_CCAsoc_Man',"IdbAsoc I,Envia c(50)")
		This.SetTableDef(2, , ,'Tra_Sect_Man',"Sector c(1),De c(50)")
		This.SetTableDef(3, , ,'Tra_Secc_Man',"Sector c(1),Seccion c(1),De c(50)")
	EndProc
EndDefine
*==Reportes - Recepciones del Prov===================================
Define Class ResRPTListarDETManLista as CRes
	DefaultMethod = "RPTListarDET"
	Procedure SetupTables()
		This.SetTableDef(0, , ,'Tra_Det0_Man',"Id I,Ar c(8),Re c(3),De c(50)")
		This.SetTableDef(1, , ,'Tra_Det1_Man',"Id I, T1 c(50),V1 c(50)")
		This.SetTableDef(2, , ,'Tra_Det2_Man',"Id I, T2 c(50),V2 c(50)")
		This.SetTableDef(3, , ,'Tra_Det3_Man',"Id I, Pa c(11), Pe c(1), IP c(1)")
	EndProc
EndDefine
*========================================================================
Define Class ResRPTRangosNumLista as CRes
	DefaultMethod = "RPTListarNcomp"
	Procedure SetupTables()
		This.SetTableDef(0, , ,'Comprobantes',"idTipoComp I, idTipocompdet I, prefijo C(5), NroDesde I, NroHasta I, nrocaiEmp c(20)")
		This.SetTableDef(1, , ,'TipoCompDet',"idTipoCompDet I, Descrip C(100)")
	EndProc
EndDefine
*========================================================================
define class ResArtXIdOCListar as cres 
	defaultmethod = "ListarArtxIdOC" 
	procedure setuptables() 
	this.settabledef (0, , ,"articulosoc","id i, scanning c(20), uxb i") 
	endproc 
enddefine 
*========================================================================
define class ResCCxAccesosListar as cres 
	defaultmethod = "ListarCCxUsrApPais" 
	procedure setuptables() 
	this.settabledef (0, , ,"LCC","idb i, cc i")
	endproc 
enddefine 
*========================================================================
Define class ResNdNcAnular as cres 
	defaultmethod = "InsertarDebitoAnulacion" 
	procedure setuptables() 
		this.settabledef ("Anulacion", , ,"Anulacion","idTipoCompDet I, idb I, IdNota I")
	EndProc  
EndDefine   
*========================================================================Clear all
Define Class ResCtaCteProvListaNew as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef("CtaCte", , , , "IDP i, Division i, IDEmpresa i, IDRegion i, IdTipoCompInt i,;
			IDbCompInt i, IDMovint i, IdTipoCompProv i")
		This.SetTableDef("CtaCteLista", , , ,"IdNro I,NumeroCompInt c(16),NumeroCompAsoc c(16),IdNroRaiz I,";
			+ "Cc I,DescripCC c(40),Descrip c(40), DescripComp c(40) ,IdNroCompAsoc I,idbCompInt I, Estado C(1),";
			+ "IdTipoCompInt I,IdMovInt I,FhGener D, FhVto D, FhImpCont D, idTipoCompExt I, NroCompExt C(15),";
			+ "IdNroAsoc I, MontoNeto Y, Impuestos Y, MontoBruto Y, Total Y,";
			+ "Moneda c(1), DescripMoneda c(30), CoefMoneda Y, Idp I, Division I, CodigoProv I, Region c(40),";
			+ "RazonSocial c(50), Denominacion c(50), EstadoComb c(30),FhReem d, FhAnulacion d, FhCancel d, MontoPendiente Y, MontoActual Y, NuevoMontoOrig Y, NumeroSap C(18)")

		This.SetTableDef("CtaCteDocCancel", , , ,"IdTipoCompExt I, NroCompExt c(15), FhCancel D")
	EndProc 
EndDefine 
*========================================================================
Define class ResNdNcEmpGrabarAnular as cres 
	defaultmethod = "GrabarAnulacion" 
	procedure setuptables() 
		this.settabledef ("GrabarAnulacion", , ,"GrabarAnulacion","idTipoCompDet I, idb I, IdNota I, idTipoCompDetDoc I, idbDoc I, IdNotaDoc I")
	EndProc  
EndDefine   
*========================================================================
Define Class ResValorizaTerceroLista as CRes
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"ConceptosFijos" ,"CFactSImp Y , Iva Y, IvaExento Y ,ImpInt Y")
		This.SetTableDef( 1, , ,"ConceptosVar" ,"IdConcepto I, Importe Y")
	EndProc 
EndDefine 
*========================================================================
Define Class ResCtaCteCliLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef("CtaCteCli", , , ,"IdNro I,	NumeroCompInt c(16),	NumeroCompAsoc c(16),	IdNroRaiz I,";
			+ "Cc I,	DescripCC c(40),	Descrip c(40),	DescripComp c(40),	IdNroCompAsoc I,	idbCompInt I,";
			+ "Estado C(1),	IdTipoCompInt I,	IdMovInt I,	FhGener D,	FhVto D,	FhImpCont D,	idTipoCompExt I,";
			+ "NroCompExt C(15),	IdNroAsoc I,	MontoNeto Y,	Impuestos Y,	MontoBruto Y,	Total Y,";
			+ "Moneda c(1),	DescripMoneda c(30),	CoefMoneda Y,	Region c(40),	Nombre c(100),	EstadoComb c(30),";
			+ "FhReem d,	FhAnulacion d,	FhCancel d,	MontoPendiente Y,	MontoActual Y,	NuevoMontoOrig Y,";
			+ "CuentaObjeto C(10),	SubCuenta C(4),";
			+ "IdSucursal I,	NumeroSucursal I, DescripSucursal C(40)")

		This.SetTableDef("CtaCteDocCancel", , , ,"IdTipoCompExt I, NroCompExt c(15), FhCancel D")
	EndProc 
EndDefine 
*============================================================
*- Diego Piña - Uso para Listar impuestos de artículos
Define Class ResIVAArti as CRes
*--	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef("Impuestos", , , "ImpArti" , "id I, IVAVenta I, IVACompra I, ";
						+ "ImpuestoInterno I, Importado I, Exento I")
	Endproc
Enddefine

*========================================================================
*- JJVB 20051007 - Documentos asociados ademas de la CC                  
*========================================================================
Define Class ResCtaCteCliListaDocAsoc as CRes
	Procedure SetupTables()

		This.SetTableDef("CtaCteCliDocAsoc", , , ,"IdNro I,	NumeroCompInt c(16),	NumeroCompAsoc c(16),	IdNroRaiz I,";
			+ "Cc I,	DescripCC c(40),	Descrip c(40),	DescripComp c(40),	IdNroCompAsoc I,	idbCompInt I,";
			+ "Estado C(1),	IdTipoCompInt I,	IdMovInt I,	FhGener D,	FhVto D,	FhImpCont D,	idTipoCompExt I,";
			+ "NroCompExt C(15),	IdNroAsoc I,	MontoNeto Y,	Impuestos Y,	MontoBruto Y,	Total Y,";
			+ "Moneda c(1),	DescripMoneda c(30),	CoefMoneda Y,	Region c(40),	Nombre c(100),	EstadoComb c(30),";
			+ "FhReem d,	FhAnulacion d,	FhCancel d,	MontoPendiente Y,	MontoActual Y,	NuevoMontoOrig Y,";
			+ "CuentaObjeto C(10),	SubCuenta C(4),";
			+ "IdSucursal I,	NumeroSucursal I, DescripSucursal C(40),";
			+ "TipoCompInt_Asoc C(16),	Descrip_Asoc c(40),	IDbCompInt_Asoc I,	IDMovInt_Asoc I, 	IDEmpresa_Asoc I,";
			+ "IdRegion_Asoc I,	CC_Asoc I,	regdescrip_Asoc c(40),	FHGener_Asoc D,	FHVto_Asoc D, Estado_Asoc C(40),";
			+ "IDNro_Asoc I,	IDnroCancel_Asoc I")
	EndProc 
EndDefine 

*========================================================================
*- JJVB 20051019 - Usados en Clase cCntClienteSucursal                   
*========================================================================
define class ResListarSucursales as cRes 
	procedure setuptables() 
	this.settabledef (0, , ,"ListaSucursal","IdSucursal i, CodigoSucursal i , Descrip C(40)") 
	endproc 
enddefine 

define class ResListarSucursalesEmpReg as cRes 
	procedure setuptables() 
	this.settabledef (0, , ,"ListaSucursal","IdSucursal i, CodigoSucursal i , Descrip C(40), idEmpresa I, idRegion I") 
	endproc 
enddefine 

*========================================================================
*- Diego Piña 20051222 - Para listar el motivo de un origen de factura
*========================================================================
DEFINE CLASS ResListarMotivosTerc as cRes
	PROCEDURE SetupTables()
		this.SetTableDef(0, , , ,"Origen C(1), idempresa I, idmotivo I")
	ENDPROC
ENDDEFINE

*============================================================================
*- Diego Piña 20051222 - Para valorizar los artículos cargados en la factura
*- Diego Piña 20060117 - Se agregó el campo precioventa
*============================================================================
DEFINE CLASS ResValorizaArts as cRes
	PROCEDURE SetupTables()
		this.SetTableDef(0, , ,"ArtiValorizaFijos" ,"idint I, id I, scanning C(20), uxb I, ss I, cantidad Y, ";
		+ "totalimpbase Y, cbrutoimpbase Y, cprecioimpbase Y, cfactimpbase Y, cfactsimpimpbase Y, cnetoimpbase Y, ";
		+ "recimpbase Y, recfinimpbase Y, otrosgastosimpbase Y, dtocajaimpbase Y, ivaimpbase Y, precioventaimpbase Y, ivaexentoimpbase Y, ";
		+ "impintimpbase Y, totalimp Y, cbrutoimp Y, cprecioimp Y, cfactimp Y, cfactsimpimp Y, cnetoimp Y, ";
		+ "recimp Y, recfinimp Y, otrosgastosimp Y, dtocajaimp Y, ivaimp Y, precioventaimp Y, ivaexentoimp Y, impintimp Y, cPrecioSI Y, ";
		+ "cNetoSI Y, cfact Y, IvaFacturado Y, CNeto Y, CFactsimp Y, DtoCaja Y, MNAOCON C(1)")
		
		this.SetTableDef(1, , ,"ArtiValorizaVar" ,"id I, scanning C(20), uxb I, idconcepto I, importe Y, importebase Y, ";
		+ "idcuenta I, idmaterializa I, aplicaCtoPrecio C(1), Tipo C(1), Monto Y, Porcentaje Y")
	ENDPROC
ENDDEFINE

*============================================================================
*- Diego Piña 20060429 - Para traer los Idbs que pueden facturar
*============================================================================
DEFINE CLASS ResIdbsTerceros as cRes
	PROCEDURE SetupTables()	
		This.SetTableDef(0, , , "IdbsTerceros", "Idb I, Origen C(1), Estado C(1), Terminal c(15), Usuario c(50), ts c(24)")
	ENDPROC

ENDDEFINE

*============================================================================
*- Diego Piña 20060502 - Para traer los Días Financieros
*============================================================================
DEFINE CLASS ResDiasFinancieros as cRes
	PROCEDURE SetupTables()
		This.SetTableDef(0, , , "DiasFinan", "idp I, division I, idempresa I, idregion I, FormaPago c(30), " ;
								+ "PeriEntragaOP I, DiasFinancieros I, TS C(24)")
	ENDPROC
ENDDEFINE

*============================================================================
*- Diego Piña 20060920 - Para traer la valorización en terceros
*============================================================================
DEFINE CLASS ResCostosTerceros as cRes
	PROCEDURE SetupTables()
		This.SetTableDef(0, , , "Costos", "Id I, CostoPrecio N(18,4), PrecioBase N(18,4), ImpuestoInterno N(18,4), IvaCompra N(18,4)")
		This.SetTableDef(1, , , "SinCostos", "Id I, Error c(50)")
	ENDPROC
ENDDEFINE

*============================================================
* Creado por Claudia Antoniow
* Fecha 19/05/2006
* Para Comprobantes por ON
*============================================================
Define Class ResRPTListarCtrlDocEmpCLiListaON as CRes 
	DefaultMethod = "RPTListarCtrlDocEmpCliON"
	Procedure SetupTables()
		This.SetTableDef("COMPROBANTE", , ,"COMPROBANTE", "IdDoc I, IdTipoComp I, Idb I, IdTipoCompDet I, CC c(70),"+;
							   				"NroSecuencia c(20), TipoDoc c(50), FechaGen D, NLegal c(20), Estado C(20), IdCliente I")					  
	    This.SetTableDef("Clientes", , ,"Clientes", "IdCliente I, Cliente c(70)")			
		This.SetTableDef("IMPUESTOS", , ,"IMPUESTOS", "IdDoc I, IdTipoComp I, Idb I, IdTipoCompDet I, IVA Y, IVAEX Y,"+;
								"ImpInt Y, cFactSImp Y, Otros Y, Comision Y, PercepcionIVA Y, Total Y, SS I")				
		This.SetTableDef("VARIOS", , ,"VARIOS", "IdDoc I, IdTipoComp I, Idb I, IdTipoCompDet I, Estado c(30), "+;
							   "Moneda c(20)")
		This.SetTableDef("CTACTE", , ,"CTACTE", "IdDoc I, IdTipoComp I, Idb I, IdTipoCompDet I, Asiento c(20),"+;
							   "Sub c(5), SectSecc I,DescST c(30), DescSC c(30)")
	Endproc
ENDDEFINE

*=========================================================================
*- Claudia Antoniow -20070620
*=========================================================================

DEFINE CLASS ResPartidas as cres 

   defaultmethod = "ListarxEstado" 
   procedure setuptables()
   		this.settabledef ("CurtxtPartidaSAP", , ,"CurtxtPartidaSAP","numerosap C(18), Nrocomp C(12), Nrosecuenciasgc C(14),";
						  + "Montosimp N(10,2), Impuestos N(10,2), fecha datetime") 
		this.settabledef ("SapLogErr", , ,"SapLogErr", "numerosap c(18), descrip c(254), tipoError C(254), Origen C(1), ts datetime")
		this.settabledef ("SapCtaCte", , ,"SapCtaCte", "numerosap c(18), NroCompExt c(12)")
		this.settabledef ("SapRepositorio", , ,"SapRepositorio", "numerosap c(18),nrocomp c(12), codigo I, subcodigo I,nrosecuenciaSGC C(14), origen C(1),ts datetime")
		this.settabledef ("FacEnvio", , ,"FacEnvio", "numerosap c(18),idcontrol I, tscontrol datetime")
		this.settabledef ("SapMovim", , ,"SapMovim", "numerosap c(18),idb I,idtipocompdet I,idmov I,id I, idstockD I,";
						+  "idstockH I, cantidad N(15,3), unidades N(15,3)")
				
	
  endproc 
ENDDEFINE

*====================================================================================
*- Alejandro Valente 20061020 - Para traer las percepciones por defecto del proveedor
*====================================================================================
DEFINE CLASS ResImpuestoProvLista as cRes
	DefaultMethod = "Leer"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"ImpuestoProv","IdP I, IdImpTipo I, Terminal c(15), Usuario c(50), Ts c(24)")
	Endproc
ENDDEFINE

*=========================================================================
*- Alejandro Valente 20061027 - Para ver si el comprobante se envió a SAP
*=========================================================================
DEFINE CLASS ResSAPCompEnvioProvCab as cRes
	DefaultMethod = "LeerComprobanteEnviado"
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"ComprobanteEnviado","Modulo c(3), IdAsiento I, IdEmpresa I, Idregion c(30)," +;
			 "FhDoc c(24), Idb I, IdTipoComp I, IdTipoCompDet I, IdMov I, FhImpCont c(24), Ts c(24)")
	Endproc
ENDDEFINE

*=========================================================================
*- Diego Piña 20061128 - Para traer los lotes enviados a SAP
*=========================================================================
DEFINE CLASS ResLotes as cRes
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"Lotes","IdLote I, IdEmpresa I, IdRegion I, FhProceso T, NombreLote C(42)")
	Endproc
ENDDEFINE

*=========================================================================
*- Diego Piña 20061221 - Para traer los comprobantes de los lotes
*=========================================================================
DEFINE CLASS ResLotesComps as cRes
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"CompsLotes","Seleccion I, IdLote I, IdAsiento I, NroSecuencia C(14)")
	Endproc
ENDDEFINE


*=========================================================================
*- Diego Piña 20061229 - Para traer los datos de los CCs
*=========================================================================
DEFINE CLASS ResCC as cRes
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"CC","Idb I, idTipo C(1), Descrip c(30), CC I, IdEmpresa I, IdRegion I, PD C(1)")
	Endproc
ENDDEFINE

*=========================================================================
*- Alejandro Valente 20060126 - 
*=========================================================================
* PAGOS: Traer las fechas de pago utilizando un XML como parametro
Define Class ResFhPagoOPALista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( "FhPagoOPA", , , , "idB I, idPago I, FhPago D")
	Endproc
Enddefine

*=========================================================================
*- Alejandro Valente 20060126 - 
*=========================================================================
* OP: LISTA LAS RETENCIONES DE UNA OP.
Define Class ResRetencionesLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( "Retenciones", , ,"Retenciones", "IdImpTipo I, " ;
			+ "DescripcionRet C(50), IdTipoCompDocAPagar I, IdbDocAPagar I, " ;
			+ "IdMovDocAPagar I, BaseImponible Y, Alicuota N(7,2), Promocion N(7,2), " ;
			+ "FhHastaPromocion D, PorcConvenioMultilateral N(7,2), MontoRetenido Y" )
	Endproc
EndDefine

*=========================================================================
*- Alejandro Valente 20060126 - 
*=========================================================================
* OP: SET DE PAGOS DEL PROVEEDOR
Define Class ResPagSetPagoLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( "PAGSetPago", , , , "IdSetPago i,IdRegion i,idEmpresa i,Descrip c(50)")
		This.SetTableDef( "MedioPago_SetPago", , , , "Descrip, Porcentaje, DescripEntFin, DescripSuc, AcumRedondeoExced, IdSetPago, IdMedioPago, IdEntidadFin, IdSucursal")
		This.SetTableDef( "SetPago", , , , "IdMedioPago I, Descrip C(50), "		;
			+ "identidadfin I, descrientifin C(50), idsucursal I, "			;
			+ "descrisuc C(50), porcentaje N(6,2), TomaCotizacionMoneda C(1), "	;
			+ "Cotizacion N(15,2), idMoneda I, Redondea C(1), AgregaDiasFinan C(1), "		;
			+ "EmiteCheque C(1), UsaInstFinanciera C(1), UnidadRedondeo N(15,2), idSetpago I, "	;
			+ "AcumRedondeoExced C(1), CuentaContableMedioPago C(30), CuentaContableControlMedioPago C(30), " ;
			+ "IdCuentaContableBanco I, IdSubcuentaBanco I, IdSubcuentaControlBanco I, IdbAdminBanco I, CambiarInstFinEnIngContancia C(1)" )
	EndProc 
EndDefine 

*=========================================================================
*- Alejandro Valente 20060126 - 
*=========================================================================
* PAGOS: LISTA LOS DATOS DE LA CABECERA DE UNA OP.
Define Class ResOPCabeceraLista as CRes
	DefaultMethod = "Listar"
	Procedure SetupTables()
		This.SetTableDef( "CtaCte", , , "CabeceraOP", "IdEmpresa I, idRegion I, IdP I, Division I")
	Endproc
EndDefine

*=========================================================================
*- Alejandro Valente 20060126 - PAGOS
*=========================================================================
Define Class ResGrupoPagoProvLista as CRes
	DefaultMethod = "ListarxERPD"
	Procedure SetupTables()
		This.SetTableDef( "GrupoPago_ProvDiv", , , , "Division I, Denominacion C(50),Descrip C(50), IdGrupo i,Idp i, IdEmpresa I, IdRegion I, BloqueoPagar C(1), BloqueoCorrida C(1)")
	EndProc 
ENDDEFINE

*=========================================================================
*- Alejandro Valente 20060126 - PAGOS
*=========================================================================
* Lista los Grupos de Pago por Empresa; Region; Proveedor
define class ResPAGGrupoPagoListaXEmpRegProv as cres 
	defaultmethod = "ListarXEmpRegProv" 
	procedure setuptables() 
	this.settabledef (0, , ,"GrupoPago","IdGrupo i, IdEmpresa i, IdRegion i, Idp i, Descrip c(50), ";
		+ "DiasFinancieros i, ChequeOrden c(50), BloqueoPagar c(1), CtaCte c(20), Sucursal c(30), Banco c(60), IdSetPago i, CantDiv i ")
	endproc 
enddefine 

*=========================================================================
*- Silvio Justiniano 20080604 - Trae los comprobantes anulados.
*=========================================================================
*-Trae comprobantes anulados
define class ResRPTListarBoletosAnulados as cres 
	defaultmethod = "RPTListarBpAnulados"
	Procedure SetupTables()
		This.SetTableDef("Anulados", , ,"BolAnulados" ,"Idb Int, IdTipoComp Int, IdMov Int, usuario C(50), Ts T, cc Int, CodigoProv I, Cuit C(20), NroComp C(13)")
	endproc
enddefine

*=========================================================================
*- Silvio Justiniano 20080707 - Comps. enviados no devueltos
*=========================================================================
*-Trae comprobantes anulados
define class ResListarCompsProvNoDevueltos as cRes 
	defaultmethod = "ListarCompsProvNoDevueltos"
	Procedure SetupTables()
		This.SetTableDef(0, , ,"CompsNoDevueltos" ,"NumeroSap C(18), Secuencia C(17), IdError i, Descrip C(50), FechaError T")
	endproc
ENDDEFINE


*=========================================================================
*- Silvio Justiniano 20080710 - Comprueba la integridad entre sap y sgc
*=========================================================================
DEFINE CLASS ResFaltanEnSgc as cRes
	defaultmethod = "InsertarFaltantesEnSgc"
	Procedure SetupTables()
		This.SetTableDef(0, , ,"FaltanEnSgc" ,"NumeroSap C(18), Secuencia C(17), IdError i, Descrip C(50), FechaError T")
	endproc
ENDDEFINE 

*=========================================================================
*- Silvio Justiniano 20081112 - Errores Interfaz cliente
*=========================================================================
DEFINE CLASS resControlCliente as cRes
	defaultmethod = "ControlErresInterfaz"
	Procedure SetupTables()
		This.SetTableDef(0, , ,"ErroresInterfazCli" ,"NumeroSap C(18), Secuencia C(17), IdError i, Descrip C(50), FechaError T")
	endproc
ENDDEFINE 

*============================================================================================
*- Silvio Justiniano 20080730 - Levanta los tipo de errores definidos en la tabla SAPsErrores
*============================================================================================
DEFINE CLASS ResErrores as cRes
	DefaultMethod = "ListarErrores"
	Procedure SetupTables()
		This.SetTableDef(0, , ,"Errores" ,"IdError I, Descripcion C(200)")
	endproc
ENDDEFINE 


*=====================================================================================
*- Silvio Justiniano 20080730 - Lista los errores logeados de acuerdo a un Id de error
*=====================================================================================
DEFINE CLASS resListarLogErrxFhId as cRes
	DefaultMethod = "ListarLogErrxFhIdError"
	Procedure SetupTables()
		This.SetTableDef(0, , ,"LogErrores" ,"NumeroSap C(18), Secuencia C(17), descrip C(200), FechaError T, Estado C(50), Marcado L, IdError I, IdEstado I, Glosa M, IdTipoComp I, Idb I, IdMov I, Origen C(1)")
	endproc
ENDDEFINE 


*===================================================================================
*- Silvio Justiniano 20080730 - Lista los errores logeados de acuerdo a un NumeroSap
*===================================================================================
DEFINE CLASS resListarLogErrxFhNroSap as cRes
	DefaultMethod = "ListarLogErrxFhNroSAP"
	Procedure SetupTables()
		This.SetTableDef(0, , ,"LogErrores" ,"NumeroSap C(18), Secuencia C(17), descrip C(200), FechaError T, Estado C(50), Marcado L, IdError I, IdEstado I, Glosa M, IdTipoComp I, Idb I, IdMov I, Origen C(1)")
	endproc
ENDDEFINE 


*====================================================================================
*- Silvio Justiniano 20080730 - Lista los errores logeados de acuerdo a una secuencia
*====================================================================================
DEFINE CLASS resListarLogErrxFhSecuencia as cRes
	DefaultMethod = "ListarLogErrxFhSecuencia"
	Procedure SetupTables()
		This.SetTableDef(0, , ,"LogErrores" ,"NumeroSap C(18), Secuencia C(17), descrip C(200), FechaError T, Estado C(50), Marcado L, IdError I, IdEstado I, Glosa M, IdTipoComp I, Idb I, IdMov I, Origen C(1)")
	endproc
ENDDEFINE 

*=========================================================================
*- Silvio Justiniano 20080808 - Lista los estdos posibles para los errores
*=========================================================================
DEFINE CLASS resListarEstados AS cRes
	DefaultMethod = "ListarEstados"
	Procedure SetupTables()
		This.SetTableDef(0, , ,"Estados" ,"IdEstado I, descripcion C(50)")
	endproc
ENDDEFINE 

*===================================================================================
*- Silvio Justiniano 20080808 - Lista las relaciones enter los errores y sus estados
*===================================================================================
DEFINE CLASS resListarEstadosErr AS cRes
	DefaultMethod = "ListarEstadosErr"
	Procedure SetupTables()
		This.SetTableDef(0, , ,"EstadosErrores" ,"IdEstado I, IdError I")
	endproc
ENDDEFINE 

*===================================================================================
*- Silvio Justiniano 20080808 - Lista las relaciones enter los errores y sus estados
*===================================================================================
DEFINE CLASS resListarFacNoCobradas AS cRes
	DefaultMethod = "ListarFacNoCobradas"
	Procedure SetupTables()
		This.SetTableDef(0, , ,"FacNoCobradas" ,"Secuencia C(17), Region C(50), NroCliente I, Nombre C(100), FechaImpCont D, ;
					     TipoComp C(15), NroLegal C(15), MontoNeto Y, Impuestos Y, MontoBruto Y, PendCobro Y, NumeroSap C(18), ;
					     OrigenComp C(15),Observaciones C(200)")
	endproc
ENDDEFINE 

*==========================================================================================
*- Silvio Justiniano 20080826 - Lista IVA Exento para liquidaciones impositivas y Contables
*==========================================================================================
DEFINE CLASS ResRPTListarIvaExento AS cRes
	DefaultMethod = "RPTListarIvaExento"
	Procedure SetupTables()
		This.SetTableDef("ListaIvaExento", , ,"IvaExento" ,"Empresa C(50), Region C(50), FhImpContable D, Secuencia C(17), CFactSImp Y, ;
					     IvaCompras Y, Iva Y, IvaExento Y, ImpInt Y, SecuenciaPR C(17), Descrip C(15)")
	endproc
ENDDEFINE 
*=Reportes pantalla SeleProv.scx ==============================
DEFINE class reslistarxrangolista as cres
    defaultmethod = ""
    PROCEDURE setuptables()
        This.settabledef( 0, , ,"ProveedorxRango", "Idp I, CodigoProv I, RazonSocial C(50), CUIT C(20), TipoCt I")
    ENDPROC 
ENDDEFINE
*-- Reporte Dias de Pago 
DEFINE class ResRPTDiasPago as cres
    defaultmethod = ""
    PROCEDURE setuptables()
        This.settabledef( "RptDiaPagoDatosOut", , ,"RptDiaPagoDatos", "IdEmpresa I, DesEmp C(100), IdRegion I, DesReg C(30)," ; 
								 						+ "CodigoProv I, RazonSocial C(50), Cuit C(13), Sector C(1), DesSector C(30)," ;
														+ "Seccion C(1), DesSeccion C(30), CC I, DesCC C(50)," ;
														+ "FhImpContable D, fhVto D, Monto Y, PlazoReal I, Participacion Y, PromedioDias N(10,3)," ;
														+ "TipoLinea C(1) ")	
    ENDPROC 
ENDDEFINE

*=========================================================================
*- Diego Piña 20081114 - Para traer las diferencias de Depuración
*=========================================================================
DEFINE CLASS ResDiferenciaDep as cRes
	Procedure SetupTables()
		This.SetTableDef( 0, , ,"Diferencia","tabla C(30), cant I, cantResg I, cantConsolida I")
	Endproc
ENDDEFINE

