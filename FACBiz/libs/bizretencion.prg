#include 'GeneralSha\Libs\Comun.H'
#include 'GeneralBiz\Libs\BizEnt.H'
#include "Libs\Facturacion.H"
#include "GeneralSha\Libs\ADO.H"

**************************************************************************************
Define Class BizRetencion As CBizEnt
**************************************************************************************
* Propiedades de uso interno
* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = 'Retencion'
	DataServer = 'FAC'
	PrefijoSp  = 'FACRetencion_'

	*!* Datos principales 
	IdP = 0
	IdEmpresa = 0
	IdTipoComp = 0
	Idb = 0
	IdMov = 0
	IdTipoCompDet = 0

********************************************************************
* Recibe un Xml con los datos principales del comprobante (cabecera)
* Si es una factura recibe un xml con el detalle de articulos
*===================================================================
*===================================================================
	Function CargarRetenciones(lcxml, lcnomtabla, lcxmlart, lcnomtablaart)
*===================================================================
* Obtiene las retenciones que deben aplicarse
* Output: cursor "_RetxDoc"
* 		  cursor "_RetxDocArti"
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcXML, lcXMLIdOrden, lcXMLIdArtxIdOrden
		Local lors as adodb.recordset, loResAux as adodb.recordset

*-------------------------
* Paso el xml a resource
*-------------------------
		This.XmlToRes (lcxml)
		If !This.IsOk
			Return .F.
		Endif

		lors = this.res.getrs(lcnomtabla)

		*-- Hay situaciones en que la cabecera no tiene registros, hay que salir sin error.
		If lors.RecordCount = 0
			Return ''
		EndIf
		
		this.Idp = lors.Fields("Idp").Value
		this.IdEmpresa = lors.Fields("IdEmpresa").Value
		this.Idb = lors.Fields("Idb").Value 
				
		If lcnomtabla <> "FACProv"
			this.IdTipoComp = lors.Fields("IdTipoComp").Value 
			this.IdTipoCompDet = lors.Fields("IdTipoCompDet").Value 
			this.IdMov = lors.Fields("IdNota").Value
		Else
			this.IdTipoComp = TIPOCOMP_BOLETOPAGO
			this.IdTipoCompDet = lors.Fields("IdTipoCompDet").Value 
			this.IdMov = lors.Fields("IdMovP").Value
		EndIf
		
		If Empty (this.Idp) or Empty(this.IdEmpresa) or Empty(this.Idb) or ;
			Empty(this.IdTipoComp) or Empty(this.IdMov) or Empty(this.IdTipoCompDet)
			This.Err.SetNew( 99,"Faltan especificar datos principales ")
			Return .F.
		EndIf

*---------------------------------------------------------------
*-- Obtiene los IdOrden de los documentos y todos
*-- sus IdOrden hasta llegar al país
*-- Output: cursor _IdOrdenxDoc con <IdTipoComp, Idb, IdMov, IdOrden>
*---------------------------------------------------------------
		This.CargarCursorIdOrdenes()
		If !This.IsOk
			Return .F.
		Endif

		lcXMLIdOrden = This.XMLIdOrden()
		If !This.IsOk
			Return .F.
		Endif
*---------------------------------------------------------------

*---------------------------------------------------------------
*-- Obtiene los artículos de las Facturas 
*-- Output: cursor _IdArtxFac con <Idb, IdMov, IdArt>
*---------------------------------------------------------------
		If this.IdTipoComp = TIPOCOMP_BOLETOPAGO and Not Empty(lcxmlart)
			This.CargarCursorArticulos(lcxmlart, lcnomtablaart)
			If !This.IsOk
				Return .F.
			Endif

			lcXMLIdArtxIdOrden = This.XMLIdArtxIdOrden()
			If !This.IsOk
				Return .F.
			EndIf
		EndIf		
*---------------------------------------------------------------

*---------------------------------------------------------------
*-- Carga las retenciones de proveedor para cada IdOrden de la OP
*-- Carga las retenciones de artículos para cada (IdArt, IdOrden) de la OP
*-- Output: cursor "_RetProvxIdOrden" con <IdOrden, Datos de la retención>
*--			cursor "_RetArtxIdOrden" con <IdArt, IdOrden, Datos de la retención>
*---------------------------------------------------------------
		This.CargarRetencionesProv(lcXMLIdOrden)
		If !This.IsOk
			Return .F.
		Endif

		If this.IdTipoComp = TIPOCOMP_BOLETOPAGO
			This.CargarRetencionesArt(lcXMLIdArtxIdOrden)
			If !This.IsOk
				Return .F.
			EndIf
		EndIf
		
*---------------------------------------------------------------

*---------------------------------------------------------------
*-- Se Obtienen jurisdicciones impositivas (IdOrden de provincias) 
*--	del Proveedor desde MNP
*-- Output: cursor "_JurisdicxProv" <IdOrden de jurisdicciones>
*---------------------------------------------------------------
		This.CargarJurisdiccionesProv()
		If !This.IsOk
			Return .F.
		Endif

*---------------------------------------------------------------------
*-- Cruza los IdOrden de las retenciones de IIBB con los Comprobantes
*-- Output: Cursor "_RetxDoc" con <IdTipoComp, Idb, IdMov, Datos de la Retencion>
*---------------------------------------------------------------------
		This.ObtenerRetencionesxDoc()
		If !This.IsOk
			Return .F.
		Endif
*---------------------------------------------------------------

*---------------------------------------------------------------
*-- Cruza los IdOrden de las retenciones de IVA con los Boletos
*-- y sus artículos. Obtiene las retenciones para cada
*-- Doc-Arti.
*-- Output: Cursor "_RetxDocArti" con <IdTipoComp, Idb, IdMov, IdArt, Datos de la Retencion>
*---------------------------------------------------------------
		If this.IdTipoComp = TIPOCOMP_BOLETOPAGO
			This.ObtenerRetencionesxDocArti()
			If !This.IsOk
				Return .F.
			Endif
		EndIf
*---------------------------------------------------------------

*---------------------------------------------------------------
*-- Se arma un xml con todas las retenciones del comprobante.
*---------------------------------------------------------------
		This.CrearCursorRetenciones ()
		If !This.IsOk
			Return .F.
		Endif
		
		loResAux = This.CursorToResource("_Retenciones", "Retenciones", .T.)
		If !This.IsOk
			Return .F.
		Endif

		lcXML = This.ResourceToXML(loResAux)
		If !This.IsOk
			Return .F.
		Endif

*---------------------------------------------------------------
*-- Cierra los cursores auxiliares
*---------------------------------------------------------------
		If Used ("_RetxDoc")
			Use in _RetxDoc
		EndIf

		If Used ("_RetxDocArti")
			Use in _RetxDocArti
		EndIf
	
		If Used("_IdOrdenxDoc")
			Use In _IdOrdenxDoc
		Endif

		If Used("_IdArtxFac")
			Use In _IdArtxFac
		Endif

		If Used("_RetProvxIdOrden")
			Use In _RetProvxIdOrden
		Endif
		If Used("_RetArtxIdOrden")
			Use In _RetArtxIdOrden
		Endif
		If Used("_JurisdicxProv")
			Use In _JurisdicxProv
		Endif

		lors = Null
		loResAux = Null	
	
		Return lcXML 
	EndFunc 
*===================================================================

*===================================================================
	Protected Proc CargarCursorIdOrdenes()
*===================================================================
*-- Obtiene los IdOrden de los documentos, y todos
*-- sus IdOrden hasta llegar al país
*-- Output: cursor _IdOrdenxDoc 
*---------------------------------------------------------------
		Local lcXMLIdb, lcXMLIdOrdenxDoc, myres
		Local lcParamStruct

*-- Obtiene un XML con el Idb 
		lcXMLIdb = This.XMLIdb()
		If !This.IsOk
			Return .F.
		Endif

*-- Obtiene de MNL todos los IdOrden para cada Idb
		lcXMLIdOrdenxDoc = This.InvocarOtraApp( , "MNL", "PosGeo", "ListarxIdbXML", lcXMLIdb, "Idb" )
		If !This.IsOk
			Return .F.
		Endif

		lcParamStruct = "IdB I, IdOrden I"

*-- Armo un cursor con el XML
		myres = This.Global.GetResource()
		myres.SetTableDef( 0, , ,"_IdOrdenxDoc", lcParamStruct)
		myres.DefaultTableType = 'C'
		myres.ReqFormats = 'TS.ATT'
		myres.Load(lcXMLIdOrdenxDoc)
		If !myres.IsOk
			This.Err.SetFrom( myres.Err, myres.Err.Value)
			Return .F.
		Endif

	Endproc
*===================================================================

*===================================================================
	Protected Func XMLIdb()
*===================================================================
*-- Obtiene un XML con los Idb de los comprobantes  
*---------------------------------------------------------------
		Local loResAux
		Local lcXMLIdb

		Create Cursor _Idb (Idb I)
		
		Insert Into _Idb Values (this.Idb)

		loResAux = This.CursorToResource("_Idb", "Idb", .F.)
		If !This.IsOk
			Return .F.
		Endif

		lcXMLIdb = This.ResourceToXML(loResAux)
		If !This.IsOk
			Return .F.
		Endif

		If Used("_Idb")
			Use In _Idb
		Endif

		Return lcXMLIdb
	Endfunc
*===================================================================

*===================================================================
	Protected Func XMLIdOrden()
*===================================================================
*-- Obtiene una lista de todos los IdOrden, a partir del
*-- cursor _IdOrdenxDoc. Se eliminan los duplicados.
*-- Output: XML con <IdOrden>
*---------------------------------------------------------------
		Local lcXMLIdOrden, loResAux

		Select Distinct IdOrden From _IdOrdenxDoc Into Cursor _IdOrden

*-- Subo el cursor _IdOrden a un Res y obtengo el XML en formato TS.ATT
		loResAux = This.CursorToResource("_IdOrden", "IdOrden", .F.)
		If !This.IsOk
			Return .F.
		Endif

		lcXMLIdOrden = This.ResourceToXML(loResAux)
		If !This.IsOk
			Return .F.
		Endif

*-- Cierra el cursor auxiliar
		If Used("_IdOrden")
			Use In _IdOrden
		Endif

		Return lcXMLIdOrden
	Endfunc
*===================================================================

*===================================================================
	Protected Proc CargarCursorArticulos(lcxmlart, lcnomtablaart)
*===================================================================
*-- Obtiene los IdArt de los artículos de las facturas de la OP
*--	Input:	resource con los datos de la OP
*-- Output: cursor _IdArtxFac con <Idb, IdMov, IdArt>
*---------------------------------------------------------------
		Local lcXMLFac, loresart as ADODB.Recordset 
		Local lcParamStruct, liIdart, lyCFSI, lyIVAFacturado


		This.XmltoRes(lcxmlart)
		If !This.IsOk
			Return .F.
		Endif

		loresart = this.res.getrs(lcnomtablaart)
	
		Create Cursor _IdArtxFac (Idb I, IdMov I, IdArt I, CFSI Y, IVAFacturado Y)
	
		If loresart.RecordCount > 0
			loresart.MoveFirst 
			Do While !loresart.EOF
				liIdart			= loresart.fields("id").Value
				lyCFSI 			= loresart.fields("cfactsimpimpbase").Value
				lyIVAFacturado 	= loresart.fields("ivaimpbase").Value
				Insert Into _IdArtxFac Values (this.Idb, this.IdMov, liIdart, lyCFSI, lyIVAFacturado)
				loresart.MoveNext 
			EndDo
		EndIf
		
		loresart = null

	Endproc
*===================================================================

*===================================================================
	Protected Func XMLIdArtxIdOrden()
*===================================================================
*-- Obtiene una lista de todos los IdArt de la OP, por IdOrden
*-- Input: 	cursor _IdArtxFac con <Idb, IdMov, IdArt>
*--			cursor _IdOrdenxDoc con <IdTipoComp, Idb, IdMov, IdOrden>
*-- Output: XML con <IdArt, IdOrden>
*---------------------------------------------------------------
		Local lcXMLIdArt
		Local loResAux 
		

		Select Distinct _IdArtxFac.IdArt, _IdOrdenxDoc.IdOrden ;
			From _IdArtxFac, _IdOrdenxDoc ;
			Where _IdOrdenxDoc.idb = _IdArtxFac.idb ;
			Into Cursor _IdArtxIdOrden

*-- Subir el cursor _IdArtxIdOrden a un Res y obtener el XML en formato TS.ATT
		loResAux = This.CursorToResource("_IdArtxIdOrden", "IdArtxIdOrden", .F.)
		If !This.IsOk
			Return .F.
		Endif

		lcXMLIdArt = This.ResourceToXML(loResAux)
		If !This.IsOk
			Return .F.
		Endif

*-- Cierra el cursor auxiliar
		If Used("_IdArtxIdOrden")
			Use In _IdArtxIdOrden
		Endif

		Return lcXMLIdArt
	Endfunc
*===================================================================

*===================================================================
	Protected Proc CargarRetencionesProv(lcXMLIdOrden)
*===================================================================
*-- Carga los impuestos de proveedor para cada IdOrden 
*-- Output: Cursor "_RetProvxIdOrden" con <IdOrden, Datos de la retención>
*---------------------------------------------------------------
		Local lcXMLRetProvxIdOrden, lcParamStruct

*-- Trae las retenciones de MNP, por IdOrden - Proveedor
		lcXMLRetProvxIdOrden = This.InvocarOtraApp( , "MNP", "ProvDivImp", "ListarRetenciones", this.Idp, this.IdEmpresa, lcXMLIdOrden, "IdOrden")
		If !This.IsOk
			Return .F.
		Endif

*-- Pasa el resultado al cursor _RetProvxIdOrden
		lcParamStruct = "IdOrden I, IdImpTipo I, DescTipo C(50), IdImp I, DescImp C(50), " ;
			+ "Alicuota N(16,2), MontoMin N(16,2), MontoMax N(16,2), EstadoImpDet C(1), " ;
			+ "CuentaContable C(30), Funcion C(30), EstadoImp C(1), PercepReten C(1), " ;
			+ "ArtProvCli C(1), Comparacion C(1), TipoComparacion C(2), CategoriaImpuesto C(1), " ;
			+ "ImpuestoRelacionado I, Convenio C(1), ConvenioPorc N(7,2), " ;
			+ "FhPromocionDesde D, FhPromocionHasta D, Porcentaje N(7,2)"

*-- Armo un cursor con el XML
		myres = This.Global.GetResource()
		myres.SetTableDef( 0, , ,"_RetProvxIdOrden", lcParamStruct)
		myres.DefaultTableType = 'C'
		myres.ReqFormats = 'TS.ATT'
		myres.Load(lcXMLRetProvxIdOrden)
		If !myres.IsOk
			This.Err.SetFrom( myres.Err, myres.Err.Value)
			Return .F.
		Endif
	Endproc
*===================================================================

*===================================================================
	Protected Proc CargarRetencionesArt(lcXMLIdArtxIdOrden)
*===================================================================
*-- Carga las retenciones de los artículos de la OP
*-- Input: 	XML con <IdArt, IdOrden>
*--			resource con los datos de la OP
*-- Output: Cursor "_RetArtxIdOrden" con <IdArt, IdOrden, Datos de la retención>
*---------------------------------------------------------------
		Local lcXMLRetArtxIdOrden, lcParamStruct

*-- Trae las retenciones de MNA, por IdOrden - Proveedor - Artículo
		lcXMLRetArtxIdOrden = This.InvocarOtraApp( , "MNA", "ArtiImpuestos", "ListarRetenciones", this.Idp, this.IdEmpresa, lcXMLIdArtxIdOrden, "IdArtxIdOrden")
		If !This.IsOk
			Return .F.
		Endif

*-- Pasa el resultado al cursor _RetArtxIdOrden
		lcParamStruct = "IdArt I, IdOrden I, IdImpTipo I, DescTipo C(50), IdImp I, " ;
			+ "DescImp C(50), Alicuota N(16,2), MontoMin N(16,2), MontoMax N(16,2), " ; && idorden
		+ "EstadoImpDet C(1), CuentaContable C(30), Funcion C(30), EstadoImp C(1), " ;
			+ "PercepReten C(1), ArtProvCli C(1), Comparacion C(1), TipoComparacion C(2), " ;
			+ "CategoriaImpuesto C(1), ImpuestoRelacionado I, Convenio C(1), ConvenioPorc N(7,2), " ;
			+ "FhPromocionDesde D, FhPromocionHasta D, Porcentaje N(7,2)"

*-- Armo un cursor con el XML
		myres = This.Global.GetResource()
		myres.SetTableDef( 0, , ,"_RetArtxIdOrden", lcParamStruct)
		myres.DefaultTableType = 'C'
		myres.ReqFormats = 'TS.ATT'
		myres.Load(lcXMLRetArtxIdOrden)
		If !myres.IsOk
			This.Err.SetFrom( myres.Err, myres.Err.Value)
			Return .F.
		Endif
	Endproc
*===================================================================

*===================================================================
	Protected Proc CargarJurisdiccionesProv()
*===================================================================
*-- Se Obtienen jurisdicciones impositivas (IdOrden de provincias) 
*--	del Proveedor desde MNP
*-- Output: cursor "_JurisdicxProv" <IdOrden de jurisdicciones>
*---------------------------------------------------------------
		Local lcXMLJurisdicxProv, lcParamStruct

*-- Trae las retenciones de MNP, por IdOrden - Proveedor
		lcXMLJurisdicxProv = This.InvocarOtraApp( , "MNP", "ProvDivImp", "ListarJurisdiccionProv", this.Idp)
		If !This.IsOk
			Return .F.
		Endif

*-- Pasa el resultado al cursor _RetProvxIdOrden
		lcParamStruct = "Idp I, IdOrden I"
		
*-- Armo un cursor con el XML
		myres = This.Global.GetResource()
		myres.SetTableDef( 0, , ,"_JurisdicxProv", lcParamStruct)
		myres.DefaultTableType = 'C'
		myres.ReqFormats = 'TS.ATT'
		myres.Load(lcXMLJurisdicxProv)
		If !myres.IsOk
			This.Err.SetFrom( myres.Err, myres.Err.Value)
			Return .F.
		Endif
	Endproc
*===================================================================

*===================================================================
	Protected Proc ObtenerRetencionesxDoc()
*===================================================================
*-- Cruza los IdOrden de las retenciones de IIBB con los Boletos
*-- y las de Ganancias con la OP. Obtiene las retenciones para cada
*-- Doc.
*-- Input: 	cursor _RetProvxIdOrden con <IdOrden, Datos de la retención>
*--			cursor _IdOrdenxDoc con <IdTipoComp, Idb, IdMov, IdOrden>
*-- Output: cursor "_RetxDoc" con <Doc, Retencion>
*---------------------------------------------------------------

*---------------------------------------------------------------
*-- Pone en _RetxDoc las retenciones de ganancias de la OP
*-- Pone en un cursor auxiliar las retenciones de IIBB de las facturas
*-- Alejandro Valente 06/11/2006 Pone en un cursor auxiliar las retenciones de IIBB de Tucumán
*-- Pone en un cursor auxiliar las retenciones de IVA de las facturas
*-- Pasa las retenciones de IIBB al cursor _RetxDoc
*---------------------------------------------------------------
		This.ObtenerRetencionesGanancias()
		This.ObtenerRetencionesIIBB()
		This.ObtenerRetencionesIIBBTucuman()
		This.ObtenerRetencionesIIBBTucumanSinSede()
		This.ObtenerRetencionesIIBBSantaFe()
		This.PasarRegistros("_RetxDocIIBB", "_RetxDoc")
		This.ObtenerRetencionesIVAxDoc()
		This.PasarRegistros("_RetxDocIVA", "_RetxDoc")
		This.PasarRegistros("_RetxDocGAN", "_RetxDoc")
*---------------------------------------------------------------

*---------------------------------------------------------------
*-- Cierra los cursores auxiliares
*---------------------------------------------------------------
		If Used("_RetxDocIIBB")
			Use In _RetxDocIIBB
		Endif
		If Used("_RetxDocIVA")
			Use In _RetxDocIVA
		Endif
		If Used("_RetxDocGAN")
			Use In _RetxDocGAN
		Endif
*---------------------------------------------------------------
	Endproc
*===================================================================

*===================================================================
	Protected Proc ObtenerRetencionesGanancias()
*===================================================================
*-- Pone en un cursor las retenciones de IIBB de los comprobantes
*-- Output: cursor _RetxDoc
*---------------------------------------------------------------

			Select _RetProvxIdOrden.* ;
			From _RetProvxIdOrden, _IdOrdenxDoc ;
			Where _RetProvxIdOrden.IdOrden = _IdOrdenxDoc.IdOrden ;
			And _RetProvxIdOrden.CategoriaImpuesto = 'G' ;
			And _RetProvxIdOrden.IdImpTipo <> RET_GCIAS_FACM ;
			And _RetProvxIdOrden.IdImpTipo <> RET_GCIAS_GYL ;
			Into Cursor _RetxDoc Readwrite
			
	Endproc
*===================================================================

*===================================================================
	Protected Proc ObtenerRetencionesIIBB()
*===================================================================
*-- Pone en un cursor las retenciones de IIBB de los comprobantes
*-- Output: cursor _RetxDocIIBB
*---------------------------------------------------------------
		Local lnIdbOP, lnIdPagoOP, lnIdRegionOP, lcRetieneIIBBCba, lnCantRetIIBBCba

		*!* Modificado el 02/08/2007 por incorporación de IIBB Santa Fe	
			Select _RetProvxIdOrden.* ;
			From _RetProvxIdOrden, _IdOrdenxDoc ;
			Where _RetProvxIdOrden.IdOrden = _IdOrdenxDoc.IdOrden ;
			And _RetProvxIdOrden.CategoriaImpuesto = 'B' ;
			And _RetProvxIdOrden.IdImpTipo <> RET_IIBB_CBA ;
			And _RetProvxIdOrden.IdImpTipo <> RET_IIBB_STAFE ;		
			Into Cursor _RetxDocIIBB ReadWrite
			
		*!* Corresponde retener en los siguientes casos: 
		*!* 		El proveedor tenga jurisdicción en Córdoba
		*!* 		El proveedor no tenga jurisdicción pero existe alguna recepcion en Córdoba
		lcRetieneIIBBCba = 'N'

		*!* Jurisdiccion		
		Select _JurisdicxProv 
		Go top
		Locate For IdOrden = IDORDEN_CBA
		If Found()
			lcRetieneIIBBCba = 'S'
		Endif
		
		*!* Existe recepcion en Córdoba
		Select _IdOrdenxDoc
		Go top
		Locate For IdOrden = IDORDEN_CBA
		If Found()
			lcRetieneIIBBCba = 'S'
		Endif
			
		If 	lcRetieneIIBBCba = 'S'
		
				Select _RetProvxIdOrden.* ;
				From _RetProvxIdOrden, _IdOrdenxDoc ;
				Where _RetProvxIdOrden.IdOrden = _IdOrdenxDoc.IdOrden ;
				And _RetProvxIdOrden.CategoriaImpuesto = 'B' ;
				And _RetProvxIdOrden.IdImpTipo = RET_IIBB_CBA ;
				Into Cursor _RetxDocIIBB_CBA 

			Select _RetxDocIIBB_CBA
			Count To lnCantRetIIBBCba
			
			If lnCantRetIIBBCba > 0
				This.PasarRegistros("_RetxDocIIBB_CBA","_RetxDocIIBB")
			EndIf
		Endif

		If Used("_RetxDocIIBB_CBA")
			Use In _RetxDocIIBB_CBA
		Endif

	Endproc
*===================================================================

*===================================================================
	Protected Proc ObtenerRetencionesIVAxDoc()
*===================================================================
*-- Pone en un cursor las retenciones de IVA de los comprobantes den>
*-- Output: cursor _RetxDocIVA
*---------------------------------------------------------------
	
		*!* Obtener la marca de Retencion IVA RG 1575                             
		Select _RetProvxIdOrden.* ;
		From _RetProvxIdOrden, _IdOrdenxDoc ;			
		Where _RetProvxIdOrden.IdOrden = _IdOrdenxDoc.IdOrden ;
		And _RetProvxIdOrden.CategoriaImpuesto = 'I' ;
		And (this.IdTipoCompDet = COMP_FACM ;
		or this.IdTipoCompDet = COMP_FACACBU or this.IdTipoCompDet = COMP_NCP_FACM ;
		or this.IdTipoCompDet = COMP_NCP_FACACBU or this.IdTipoCompDet = COMP_NDP_FACM ;
		or this.IdTipoCompDet = COMP_NDP_FACACBU) ;
		And Not Empty(_RetProvxIdOrden.Funcion) ; 
		And _RetProvxIdOrden.IdImpTipo <> RET_IVAGYL ;
		Into Cursor _RetxDocIVA

		*!* Obtener la marca de Retención de Ganancias RG 1575
		Select _RetProvxIdOrden.* ;
		From _RetProvxIdOrden, _IdOrdenxDoc ;			
		Where _RetProvxIdOrden.IdOrden = _IdOrdenxDoc.IdOrden ;
		And _RetProvxIdOrden.CategoriaImpuesto = 'G' ;
		And (this.IdTipoCompDet = COMP_FACM ;
		or this.IdTipoCompDet = COMP_FACACBU or this.IdTipoCompDet = COMP_NCP_FACM ;
		or this.IdTipoCompDet = COMP_NCP_FACACBU or this.IdTipoCompDet = COMP_NDP_FACM ;
		or this.IdTipoCompDet = COMP_NDP_FACACBU) ;
		And Not Empty(_RetProvxIdOrden.Funcion) ; 
		And _RetProvxIdOrden.IdImpTipo = RET_GCIAS_FACM ;
		Into Cursor _RetxDocGan		

	Endproc
*===================================================================

*===================================================================
	Protected Proc ObtenerRetencionesxDocArti()
*===================================================================
*-- Cruza los IdOrden de las retenciones de IVA con los Boletos
*-- y sus artículos. Obtiene las retenciones para cada
*-- Doc-Arti.
*-- Input: 	cursor _RetArtxIdOrden con <IdArt, IdOrden, Datos de la retención>
*--			cursor _IdOrdenxDoc con <IdTipoComp, Idb, IdMov, IdOrden>
*--			cursor _IdArtxFac con <Idb, IdMov, IdArt>
*-- Output: cursor "_RetxDocArti" con <Doc, Arti, Retencion>
*---------------------------------------------------------------

		This.ObtenerRetencionesIVA()
		This.ObtenerRetencionesIVAGyL()
		This.PasarRegistros("_RetxDocIVAGyL", "_RetxDocArti")
		This.ObtenerRetencionesGananciasGyL()
		This.PasarRegistros("_RetxDocGCIASGyL", "_RetxDocArti")

*---------------------------------------------------------------
*-- Cierra los cursores auxiliares
*---------------------------------------------------------------
		If Used("_RetxDocIVAGyL")
			Use In _RetxDocIVAGyL
		EndIf
		
		If Used ("_RetxDocGCIASGyL")
			Use in _RetxDocGCIASGyL 
		EndIf
*---------------------------------------------------------------
	Endproc
*===================================================================

*===================================================================
	Protected Proc ObtenerRetencionesIVA()
*===================================================================
*-- Pone en un cursor las retenciones de IVA de las facturas 
*-- Output: cursor _RetxDocIVA
*---------------------------------------------------------------

			Select _RetArtxIdOrden.* ;
			From _RetArtxIdOrden, _IdOrdenxDoc, _IdArtxFac, _RetProvxIdOrden ;
			Where _RetArtxIdOrden.IdOrden = _IdOrdenxDoc.IdOrden ;
			And This.IdTipoComp = TIPOCOMP_BOLETOPAGO ;
			And (this.IdTipoCompDet <> COMP_FACM ;
					and this.IdTipoCompDet <> COMP_FACACBU) ;
			And _IdOrdenxDoc.idb = _IdArtxFac.idb ;
			And This.idmov = _IdArtxFac.idmov ;
			And _RetArtxIdOrden.IdArt =	_IdArtxFac.IdArt ;
			And _RetArtxIdOrden.CategoriaImpuesto = 'I' ;
			AND _RetArtxIdOrden.IdOrden = _RetProvxIdOrden.IdOrden ;
			AND _RetArtxIdOrden.ImpuestoRelacionado = _RetProvxIdOrden.IdImpTipo ;
			Into Cursor _RetxDocArti Readwrite 
	Endproc
*===================================================================

*===================================================================
	Protected Proc ObtenerRetencionesIVAGyL()
*===================================================================
*-- Pone en un cursor las retenciones de IVA Granos y Legumbres de las facturas de la OP
*-- Input: 	Idb, IdPago de la OP
*-- Input: 	cursor _RetArtxIdOrden con <IdArt, IdOrden, Datos de la retención>
*--			cursor _IdOrdenxDoc con <IdTipoComp, Idb, IdMov, IdOrden>
*--			cursor _IdArtxFac con <Idb, IdMov, IdArt>
*-- Output: cursor _RetxDocIVA
*---------------------------------------------------------------
		Select _RetProvxIdOrden.* ;
			From _RetArtxIdOrden, _IdOrdenxDoc, _IdArtxFac, _RetProvxIdOrden ;
			Where _RetArtxIdOrden.IdOrden = _IdOrdenxDoc.IdOrden ;
			And This.IdTipoComp = TIPOCOMP_BOLETOPAGO ;
			And (this.IdTipoCompDet <> COMP_FACM ;
			and this.IdTipoCompDet <> COMP_FACACBU) ;
			And _IdOrdenxDoc.idb = _IdArtxFac.idb ;
			And This.idmov = _IdArtxFac.idmov ;
			And _RetArtxIdOrden.IdArt =	_IdArtxFac.IdArt ;
			And _RetArtxIdOrden.CategoriaImpuesto = 'I' ;
			AND _RetArtxIdOrden.IdOrden = _RetProvxIdOrden.IdOrden ;
			AND _RetArtxIdOrden.IdImpTipo = _RetProvxIdOrden.ImpuestoRelacionado ;
			Into Cursor _RetxDocIVAGyL 
	Endproc
*===================================================================

*===================================================================
	Protected Proc ObtenerRetencionesGananciasGyL()
*===================================================================
*----------------------------------------------------------------------------------------------------
*-- Creado el 15/08/2006 Por entrada en vigencia de la Retención de Ganancias Granos y Legumbres.
*----------------------------------------------------------------------------------------------------
*-- Pone en un cursor las retenciones de Ganancias Granos y Legumbres de las facturas de la OP
*-- Input: 	Idb, IdPago de la OP
*-- Input: 	cursor _RetArtxIdOrden con <IdArt, IdOrden, Datos de la retención>
*--			cursor _IdOrdenxDoc con <IdTipoComp, Idb, IdMov, IdOrden>
*--			cursor _IdArtxFac con <Idb, IdMov, IdArt>
*-- Output: cursor _RetxDocIVA
*---------------------------------------------------------------
		Select _RetProvxIdOrden.* ;
			From _RetArtxIdOrden, _IdOrdenxDoc, _IdArtxFac, _RetProvxIdOrden ;
			Where _RetArtxIdOrden.IdOrden = _IdOrdenxDoc.IdOrden ;
			And This.IdTipoComp = TIPOCOMP_BOLETOPAGO ;
			And (this.IdTipoCompDet <> COMP_FACM ;
			and this.IdTipoCompDet <> COMP_FACACBU) ;
			And _IdOrdenxDoc.idb = _IdArtxFac.idb ;
			And This.idmov = _IdArtxFac.idmov ;
			And _RetArtxIdOrden.IdArt =	_IdArtxFac.IdArt ;
			And _RetArtxIdOrden.CategoriaImpuesto = 'G' ;
			AND _RetArtxIdOrden.IdOrden = _RetProvxIdOrden.IdOrden ;
			AND _RetArtxIdOrden.IdImpTipo = _RetProvxIdOrden.ImpuestoRelacionado ;
			Into Cursor _RetxDocGCIASGyL

	Endproc
*===================================================================

*===================================================================
	Protected Func CrearCursorRetenciones ()
		
		Create Cursor _Retenciones (IdTipoComp I, Idb I, IdMov I, IdImpTipo I, IdImp I)
		
		If Used ("_RetxDoc")
			Select distinct IdImpTipo, IdImp From _RetxDoc Into Cursor _RetxDocAux
			
			Select _RetxDocAux
			Scan 
				Insert Into _Retenciones Values (This.IdTipoComp, This.Idb, This.IdMov, _RetxDocAux.IdImpTipo, _RetxDocAux.IdImp)
			EndScan
			 
			If Used ("_RetxDocAux")
				USE in _RetxDocAux
			EndIf
				
		EndIf

		If Used ("_RetxDocArti")
			Select distinct IdImpTipo, IdImp From _RetxDocArti Into Cursor _RetxDocArtiAux
			
			Select _RetxDocArtiAux
			Scan 
				Insert Into _Retenciones Values (This.IdTipoComp, This.Idb, This.IdMov, _RetxDocArtiAux.IdImpTipo, _RetxDocArtiAux.IdImp)
			EndScan
			 
			If Used ("_RetxDocArtiAux")
				USE in _RetxDocArtiAux
			EndIf
		EndIf

	EndFunc
*===================================================================
	                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 

********************************************************************
* Recibe un Xml con el comprobante asociado
*===================================================================
*===================================================================
	Function CargarRetencionesxCompAsoc(lcxml, lcnomtabla)
*===================================================================
	Local lcXMLRet
	Local lors as adodb.recordset
	Local lnIdTipoCompDoc, lnIdbDoc, lnIdMovDoc    
	
*-------------------------
* Paso el xml a resource
*-------------------------
		This.XmlToRes (lcxml)
		If !This.IsOk
			Return .F.
		Endif

		lors = this.res.getrs(lcnomtabla)

		If lcnomtabla = "NotaDoc"
			this.IdTipoComp = lors.Fields("IdTipoComp").Value 
			this.Idb = lors.Fields("Idb").Value 
			this.IdMov = lors.Fields("IdNota").Value
	
			lnIdTipoCompDoc = lors.Fields("IdTipoCompDoc").Value
			lnIdbDoc = lors.Fields("IdbDoc").Value
			lnIdMovDoc = lors.Fields("IdMovDoc").Value
		Else
				This.Err.SetNew( 99,"El comprobante no es una Nota ")
				Return .F.
		EndIf
		
		If Empty(this.IdTipoComp) or Empty(this.Idb) or Empty(this.IdMov) or ;
			Empty(lnIdTipoCompDoc) or Empty(lnIdbDoc) or Empty(lnIdMovDoc)
				This.Err.SetNew( 99,"Faltan especificar datos principales ")
				Return .F.
		EndIf

*--------------------------------------------
* Traigo retenciones del comprobante asociado 
*--------------------------------------------
		If this.IdTipoComp = TIPOCOMP_BOLETOPAGO
			With This.CrearNuevaEnt("FACProvTotProvReten")
				lcXMLRet = .ListarReten(lnIdbDoc, lnIdMovDoc)
				If Not .IsOk
					This.Err.SetFrom( .Err, .Err.Value)
					Return .F.
				Endif
			Endwith
		EndIf

	EndFunc
*===================================================================



***********************************************************************************
* Funciones útiles para el manejo del objeto Resource
***********************************************************************************
*===================================================================
	Protected Func XMLToResource(lcXml, llConSchema)
* Carga la tabla un Resource con un XML
*
* Input:
* lcXML: XML con los datos
* llConSchema: si el XML viene con Schema o no
*
* Output:
* Resource
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loRes

* Carga el cursor en un Resource y obtiene el XML
		loRes = This.Global.GetResource()
		If Not llConSchema
			loRes.SetReqFormats("TS.ATT")
		Else
			loRes.SetReqFormats("DS.ADO")
		Endif
		loRes.Load (lcXml)

		If loRes.Err.Value <> 0
			This.Err.SetFrom(loRes.Err)
			Return .F.
		Else
			Return loRes
		Endif
	Endfunc
*===================================================================


*===================================================================
	Protected Func ResourceToXML(loRes)
* Obtienen el XML de un Resource
*
* Input:
* loRes: Resource con los datos
*
* Output:
* XML
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return loRes.Save()
	Endfunc
*===================================================================


*===================================================================
	Protected Proc ResourceToCursor(loSourceRes)
* Crea un cursor a partir de los datos contenidos en un Resource
*
* Input:
* loSourceRes: Resource con los datos para el cursor
*
* Output:
* Cursor con los datos
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loAuxRes

		loAuxRes= This.Global.GetResource()
		loAuxRes.DefaultTableType = 'C'
		loAuxRes.SetReqFormats('DS.ADO')
		loAuxRes.Load(loSourceRes.Save())

		If loAuxRes.Err.Value <> 0
			This.Err.SetFrom(loAuxRes.Err)
		Endif
	Endproc
*===================================================================


*===================================================================
	Protected Func CursorToResource(lcNombreCursor, lcNombreTabla, llConSchema)
* Carga la tabla lcNombreTabla en un Resource a partir del cursor
* lcNombreCursor
*
* Input:
* lcNombreCursor: Cursor de donde tomar los datos
* lcNombreTabla: Tabla de datos a crear en el Resource
*
* Output:
* Resource
*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loRes

* Carga el cursor en un Resource y obtiene el XML
		loRes = This.Global.GetResource()
		If Not llConSchema
			loRes.SetReqFormats("TS.ATT")
		Else
			loRes.SetReqFormats("DS.ADO")
		Endif
		loRes.AddCursor (lcNombreCursor, lcNombreTabla)

		If loRes.Err.Value <> 0
			This.Err.SetFrom(loRes.Err)
			Return .F.
		Else
			Return loRes
		Endif
	EndFunc



*===================================================================
	Protected Proc PasarRegistros(tcCursorOrigen, tcCursorDestino)
*===================================================================
*-- Copia los registros del cursor origen al destino
*---------------------------------------------------------------
		Select (tcCursorOrigen)
		Scan
			Scatter Memvar
			Select (tcCursorDestino)
			Append Blank
			Gather Memvar
		Endscan
	Endproc
*===================================================================

*===================================================================
	Protected Proc ObtenerRetencionesIIBBTucuman()
*===================================================================
*-- 07/11/2006 Alejandro Valente
*-- Agrega al cursor las retenciones de IIBB Tucumán 
*-- Output: cursor _RetxDocIIBB
*---------------------------------------------------------------
** Costantes
**	RET_IIBB_TUC = 31
**	IDORDEN_TUC = 196758
**	RET_IIBB_TUC_SINSEDE = 4
**	RET_IIBB_TUC_SININSCRIP = 3

		Local lnIdbOP, lnIdPagoOP, lnIdRegionOP, lcRetieneIIBBTuc, lnCantRetIIBBTuc

			*!* Modificado el 02/08/2007 por incorporación de IIBB Santa Fe	
			*!* Modificado el 05/01/2007 para evitar que se retenga IIBB Córdoba cuando no corresponde 
			Select _RetxDocIIBB
			Locate for _RetxDocIIBB.IdImpTipo = RET_IIBB_CBA
			If Found() && Si existe lo dejo como estaba antes de la corrección
				Select _RetProvxIdOrden.* ;
				From _RetProvxIdOrden, _IdOrdenxDoc ;
				Where _RetProvxIdOrden.IdOrden = _IdOrdenxDoc.IdOrden ;
				And _RetProvxIdOrden.CategoriaImpuesto = 'B' ;
				And _RetProvxIdOrden.IdImpTipo <> RET_IIBB_TUC ;
				And _RetProvxIdOrden.IdImpTipo <> RET_IIBB_STAFE ;				
				Into Cursor _RetxDocIIBB ReadWrite
			Else && Sino se saca la retención de IIBB Córdoba
				Select _RetProvxIdOrden.* ;
				From _RetProvxIdOrden, _IdOrdenxDoc ;
				Where _RetProvxIdOrden.IdOrden = _IdOrdenxDoc.IdOrden ;
				And _RetProvxIdOrden.CategoriaImpuesto = 'B' ;
				And _RetProvxIdOrden.IdImpTipo <> RET_IIBB_TUC ;
				And _RetProvxIdOrden.IdImpTipo <> RET_IIBB_CBA ;
				And _RetProvxIdOrden.IdImpTipo <> RET_IIBB_STAFE ;				
				Into Cursor _RetxDocIIBB ReadWrite	
			EndIf					
			*!* Fin 05/01/2007
			
			
		*!* Corresponde retener en los siguientes casos: 
		*!*		1. Retencion IIBB Contr. Locales 2,5% 												IdImp = 1
		*!*		2. Retencion IIBB Conv. Multilateral CON Sede 1,25% 								IdImp = 2
		*!*		3. Retencion IIBB Contr. Sin Inscrip 2,5%			(solo si hay recepción Tucumán)	IdImp = 3
		*!*		4. Retencion IIBB Conv. Multilateral SIN Sede 1,25% (solo si hay recepción Tucumán) IdImp = 4
		lcRetieneIIBBTuc = 'S'

		*!* Busco si la retención a aplicar es IIBB Conv. Multilateral SIN Sede 1,25% o Retencion IIBB Contr. Sin Inscrip 2,5%...
		Select _RetProvxIdOrden
*		Locate For IdImpTipo = RET_IIBB_TUC And IdImp = RET_IIBB_TUC_SINSEDE
		*!*	11/12/2006 Para "IIBB Contr. Sin Inscrip 2,5%" tambien verifico que exista recepción
		Locate For IdImpTipo = RET_IIBB_TUC And INLIST(IdImp, RET_IIBB_TUC_SINSEDE, RET_IIBB_TUC_SININSCRIP)
		If Found()
			Select _IdOrdenxDoc
			Go top
			Locate For IdOrden = IDORDEN_TUC		&& Si existe recepción Tucumán, aplico la retención
			If Found()
				lcRetieneIIBBTuc = 'S'	
			ELSE									&& Si no existe recepción Tucumán no aplico la retención
				Select _RetProvxIdOrden
*				Delete For IdImpTipo = RET_IIBB_TUC And IdImp = RET_IIBB_TUC_SINSEDE
				Delete For IdImpTipo = RET_IIBB_TUC And INLIST(IdImp, RET_IIBB_TUC_SINSEDE, RET_IIBB_TUC_SININSCRIP)
				lcRetieneIIBBTuc = 'N'
			Endif
		EndIf

		If 	lcRetieneIIBBTuc = 'S'
		
				Select _RetProvxIdOrden.* ;
				From _RetProvxIdOrden, _IdOrdenxDoc ;
				Where _RetProvxIdOrden.IdOrden = _IdOrdenxDoc.IdOrden ;
				And _RetProvxIdOrden.CategoriaImpuesto = 'B' ;
				And _RetProvxIdOrden.IdImpTipo = RET_IIBB_TUC ;
				Into Cursor _RetxDocIIBB_TUC

			Select _RetxDocIIBB_TUC
			Count To lnCantRetIIBBTUC
			
			If lnCantRetIIBBTUC > 0
				This.PasarRegistros("_RetxDocIIBB_TUC","_RetxDocIIBB")
			EndIf
		Endif

		If Used("_RetxDocIIBB_TUC")
			Use In _RetxDocIIBB_TUC
		Endif

	Endproc
*===================================================================

*===================================================================
	Protected Proc ObtenerRetencionesIIBBTucumanSinSede()
*===================================================================
*-- 07/11/2006 Alejandro Valente
*-- Agrega al cursor las retenciones de IIBB Tucuman (Sin Sede)
*-- Output: cursor _RetxDocIIBB
*---------------------------------------------------------------
** Constantes
*!*	RET_IIBB_TUC_RESTO = 41
*!*	IDORDEN_TUC = 196758
*!*	RET_IIBB_TUC_RESTO_IDIMP = 1

		Local lcRetieneIIBBTuc, lnCantRetIIBBTuc, lnCount

			*!* Modificado el 02/08/2007 por incorporación de IIBB Santa Fe	
			*!* Modificado el 05/01/2007 para evitar que se retenga IIBB Córdoba cuando no corresponde 
			Select _RetxDocIIBB
			Locate for _RetxDocIIBB.IdImpTipo = RET_IIBB_CBA
			If Found() && Si existe lo dejo como estaba antes de la corrección
				Select _RetProvxIdOrden.* ;
				From _RetProvxIdOrden, _IdOrdenxDoc ;
				Where _RetProvxIdOrden.IdOrden = _IdOrdenxDoc.IdOrden ;
				And _RetProvxIdOrden.CategoriaImpuesto = 'B' ;
				And _RetProvxIdOrden.IdImpTipo <> RET_IIBB_TUC_RESTO ;
				And _RetProvxIdOrden.IdImpTipo <> RET_IIBB_STAFE ;				
				Into Cursor _RetxDocIIBB ReadWrite
			Else && Sino se saca la retención de IIBB Córdoba
				Select _RetProvxIdOrden.* ;
				From _RetProvxIdOrden, _IdOrdenxDoc ;
				Where _RetProvxIdOrden.IdOrden = _IdOrdenxDoc.IdOrden ;
				And _RetProvxIdOrden.CategoriaImpuesto = 'B' ;
				And _RetProvxIdOrden.IdImpTipo <> RET_IIBB_TUC_RESTO ;
				And _RetProvxIdOrden.IdImpTipo <> RET_IIBB_CBA ;
				And _RetProvxIdOrden.IdImpTipo <> RET_IIBB_STAFE ;				
				Into Cursor _RetxDocIIBB ReadWrite
			EndIf					
			*!* Fin 05/01/2007
			
		*!* Corresponde retener en los siguientes casos: 
		*!* 	Ret. IIBB Conv. Multilateral (resto pcias) 1,25% Si existe recepción en otra provincia que no sea Tucumán
		lcRetieneIIBBTuc = 'N'

		Select _RetProvxIdOrden
		*!* Busco si corresponde aplicar la Retencion "IIBB Tucuman (Sin Sede)"...
		Locate For IdImpTipo = RET_IIBB_TUC_RESTO And IdImp = RET_IIBB_TUC_RESTO_IDIMP
		If Found()
			Select _IdOrdenxDoc
			Count To lnCount
			If lnCount > 0
				Go top
				Locate For IdOrden = IDORDEN_TUC	&& Aplico solo si hay recepción en otra provincia que no sea Tucumán
				If Not Found()
					lcRetieneIIBBTuc = 'S'
				Endif
			EndIf
		EndIf

		If 	lcRetieneIIBBTuc = 'S'
		
				Select _RetProvxIdOrden.* ;
				From _RetProvxIdOrden, _IdOrdenxDoc ;
				Where _RetProvxIdOrden.IdOrden = _IdOrdenxDoc.IdOrden ;
				And _RetProvxIdOrden.CategoriaImpuesto = 'B' ;
				And _RetProvxIdOrden.IdImpTipo = RET_IIBB_TUC_RESTO ;
				Into Cursor _RetxDocIIBB_TUC

			Select _RetxDocIIBB_TUC
			Count To lnCantRetIIBBTUC
			
			If lnCantRetIIBBTUC > 0
				This.PasarRegistros("_RetxDocIIBB_TUC","_RetxDocIIBB")
			EndIf
		Else
			Select _RetProvxIdOrden
			Delete For IdImpTipo = RET_IIBB_TUC_RESTO And IdImp = RET_IIBB_TUC_RESTO_IDIMP
		Endif

		If Used("_RetxDocIIBB_TUC")
			Use In _RetxDocIIBB_TUC
		Endif

	Endproc
*===================================================================

*===================================================================
	Protected Proc ObtenerRetencionesIIBBSantaFe()
*===================================================================
		Local lnCantRetIIBBStaFe

		Select _RetProvxIdOrden.* ;
		From _RetProvxIdOrden, _IdOrdenxDoc ;
		Where _RetProvxIdOrden.IdOrden = _IdOrdenxDoc.IdOrden ;
		And _RetProvxIdOrden.CategoriaImpuesto = 'B' ;
		And _RetProvxIdOrden.IdImpTipo = RET_IIBB_STAFE ;		
		Into Cursor _RetxDocIIBBStaFe ReadWrite
		
		Select _RetxDocIIBBStaFe
		Count To lnCantRetIIBBStaFe
		
		If lnCantRetIIBBStaFe > 0
			This.PasarRegistros("_RetxDocIIBBStaFe","_RetxDocIIBB")
		EndIf

		If Used("_RetxDocIIBBStaFe")
			Use In _RetxDocIIBBStaFe
		Endif

	Endproc
*===================================================================


Enddefine


