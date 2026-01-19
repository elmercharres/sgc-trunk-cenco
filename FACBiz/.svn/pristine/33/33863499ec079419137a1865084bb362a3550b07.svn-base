#Include "GeneralSha\Libs\Comun.H"
#Include "GeneralBiz\Libs\BizEnt.H"
#Include "GeneralSha\Libs\Ado.H"
#Include "GeneralBiz\Libs\Valoriza.H"
#include "Libs\Facturacion.H"

**************************************************************************************
Define Class BizValorizaFacturaTercero As BizFACCabValorizacion 
	*//* Nueva Clase valorizacion de Facturas a Terceros.
	**********************************************************************************

	Protected VMP  && marca valoriza menor precio
	VMP = .F.

	Protected idMoneda
	idMoneda = 0
	Protected MonBase
	MonBase = 0
	Protected MonValor
	MonValor = 1
	Protected FechaServer
	FechaServer = Ctod("")
	
	*--Sebas
	Protected CondIvaCli
	CondIvaCli = 0

	Protected IdEmpresa
	IdEmpresa = 0
	
	Protected IdRegion
	IdRegion = 0

	Protected idb
	idb = 0

	
	*--Función Inicial de la Varización
	*===================================================================
	Function i_Valorizar(lnIdcli,lnCondIvaCli,lnIdServicio,lnCFacSImp,lnIdEmpresa,lnIdRegion,lnIdb)
	*===================================================================

		*--Traer Cursor Impuesto

		This.CondIvaCli  = lnCondIvaCli
		This.IdEmpresa   = lnIdEmpresa
		This.IdRegion    = lnIdRegion
		This.Idb         = lnIdb 
				
		*--Creo los cursores para valorizar
		This.CrearCursorValoriza()
	
		*--LLamo a los metodos para valorizar
		If This.IsOk
			This.CalcularConceptosFijos(lnCFacSImp, lnIdServicio, lnIdEmpresa)	
		EndIf

		If This.IsOk
			This.CalcularConceptosVar(lnIdcli, lnIdEmpresa, lnIdb)
		Endif
		
		If This.IsOk
			This.Res.Reset()
			This.Res.ReqFormats = 'TS.ATT'
			This.Res.DefaultTableType = 'C'
			This.Res.AddCursor("ConceptosFijos")
			This.Res.AddCursor("ConceptosVar")		
		Endif
		
		Return Iif(This.IsOk,This.Res.Save(),Null)
	EndFunc
	*===================================================================

	*===================================================================
	Function CrearCursorValoriza()
	*===================================================================

		Create Cursor ConceptosFijos (CFactSImp Y , Iva Y, IvaExento Y ,ImpInt Y)
		Create Cursor ConceptosVar(IdConcepto I, Importe Y)	
	EndFunc
	*===================================================================
	
	*===================================================================
	Function CalcularConceptosFijos(lnCFacSImp, lnIdServicio, lnIdEmpresa)	
	*===================================================================
		Local lnIva, lnAlicuota

		*!* Obtener las Percepciones del Servicio (Motivo Contable)
		This.CargarPercepcionesServicio (lnIdServicio, lnIdEmpresa)
		If !This.IsOk 
			This.Err.SetNew(1, "Error al obtener las Percepciones del Servicio")
		EndIf
		
		*!* IVA 
		If This.IsOK
			lnIva = This.CalcularIVA (lnCFacSImp)
		EndIf
				
		*!* No tiene Iva Exento ni Impuestos Internos
		Select ConceptosFijos 
		Insert Into ConceptosFijos (CFactSImp ,Iva ,IvaExento ,ImpInt ) Values (lnCFacSImp,lnIVa ,0,0)

	EndFunc
	*===================================================================

	*===================================================================
	Protected Function CalcularConceptosVar(lnIdCliente, lnIdEmpresa, lnIdb)
	*===================================================================

		*!* Obtener las Percepciones del Cliente
		This.CargarPercepcionesCliente (lnIdCliente, lnIdEmpresa)
*!*			If !This.IsOk 
*!*				This.Err.SetNew(1, "Error al obtener las Percepciones del Cliente")
*!*			EndIf
	
*!* Claudia Antoniow - se anula porque esta validacion lo hace SAP - 05/04/2007
*!*			*!* Verificar la correcta carga impositiva del cliente en base a la jurisdiccion de la factura
*!*			If This.IsOk
*!*				This.ValidarPercepIIBBCliente (lnIdb)
*!*			EndIf

		*!* Obtener Percepciones a calcular comparando Datos Impositivos del Cliente y el Servicio Facturado
		If This.IsOk
			This.PercepcionesACalcular ()
		EndIf

		*!* Cursor con la categoria de IVA del Cliente
		If This.IsOk
			This.CrearCursosCategIVA
		EndIf

		*!* Calcular Percepciones de IVA (debe hacerse antes de las Percepciónes de IIBB)
		If This.IsOk
			This.CalcularPercepIva ()
		EndIf

*!* Claudia Antoniow - se anula porque esta validacion lo hace SAP - 05/04/2007
*!*			*!* Calcular Percepciones de IIBB
*!*			If This.IsOk
*!*				This.CalcularPercepIIBB ()
*!*			EndIf

		*!* Cierra los cursores 
		If Used ("_Percepciones")
			USE in _Percepciones
		EndIf
		If Used("PercepxClientes")
			USE in PercepxClientes
		EndIf
		If Used ("CategoriaIVA")
			USE in CategoriaIVA 
		EndIf
		If Used("PercepxServicio")
			USE in PercepxServicio
		EndIf

	EndFunc 

	*===================================================================
	Protected Proc CargarPercepcionesCliente(lnIdCliente, lnIdEmpresa)
	*===================================================================
		Local lcXMLPercepxCliente, lcParamStruct, myres

		*-- Trae las retenciones de MNP, por IdOrden - Proveedor
		lcXMLPercepxCliente = This.InvocarOtraApp( , "MNC", "Cliente", "ListarImpuestos", lnIdCliente, lnIdEmpresa)
		If !This.IsOk
			Return Null
		Endif

		*-- Pasa el resultado al cursor _RetProvxIdOrden
		lcParamStruct = "IdImpTipo I, DescTipo C(50), IdImp I, DescImp C(50), " ;
			+ "Alicuota N(16,2), MontoMin N(16,2), MontoMax N(16,2), EstadoImpDet C(1), " ;
			+ "CuentaContable C(30), Funcion C(30), EstadoImp C(1), PercepReten C(1), " ;
			+ "ArtProvCli C(1), Comparacion C(1), TipoComparacion C(2), CategoriaImpuesto C(1), " ;
			+ "ImpuestoRelacionado I, Convenio C(1), ConvenioPorc N(7,2), " ;
			+ "FhPromocionDesde D, FhPromocionHasta D, Porcentaje N(7,2)"

		*-- Armo un cursor con el XML
		myres = This.Global.GetResource()
		myres.SetTableDef( 0, , ,"PercepxClientes", lcParamStruct)
		myres.DefaultTableType = 'C'
		myres.ReqFormats = 'TS.ATT'
		myres.Load(lcXMLPercepxCliente)
		If !myres.IsOk
			This.Err.SetFrom( myres.Err, myres.Err.Value)
			Return Null
		Endif
	Endproc
	*===================================================================

	*===================================================================
	Protected Proc PercepcionesACalcular (lnIdCliente, lnIdEmpresa)
	*===================================================================
		*!* Seleccionar solo Percepciones que esten en el cliente y el servicio facturado

		Select a.* ;
		From PercepxClientes a ;
		Inner Join PercepxServicio b On a.ImpuestoRelacionado = b.IdImpTipo ;
		Where a.PercepReten = 'P' and b.PercepReten = 'P' Into Cursor _Percepciones

	EndProc 
	*===================================================================

	*===================================================================
	Protected Proc CrearCursosCategIVA ()
	*===================================================================
		Create Cursor CategoriaIVA (IdCategIVA I)
		
		Insert Into CategoriaIVA (IdCategIVA) Values (This.CondIvaCli)
	
	EndProc 
	*===================================================================

	*=======================================================================
	Protected Proc CalcularPercepcion (lcClase, lcDescRet)
	*=======================================================================
	* Calcula la Percepción indicada en el registro actual de _Percepciones
	* Agrega el resultado al cursor _Percepciones
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - 
		Local loObjPercepcion

		*-- Controla que esté especificada la clase que calcula la percepción
		If Isnull(lcClase) Or Empty(lcClase)
			This.Err.SetNew( ,"Falta especificar la clase para calcular " + lcDescRet)
		Endif

		*-- Crea la clase que calcula la percepción
		If This.IsOk
			loObjPercepcion = This.CrearNuevaEnt( Alltrim(lcClase)) 
			If Not Vartype(loObjPercepcion) == 'O'
				This.Err.SetNew( ,"No pudo crearse la clase para el cálculo de la percepción. Clase: " + lcClase)
			Endif
		Endif

		*-- Invoca el cálculo de la percepción
		*-- Usa _Percepciones y deja el resultado en ConceptosVar
		If This.IsOk
			loObjPercepcion.Calcular(This.Res)
			If Not loObjPercepcion.IsOk
				This.Err.SetFrom(loObjPercepcion.Err, loObjPercepcion.Err.Value)
			Endif
		Endif
	Endproc
	*===================================================================

	*=======================================================================
	Protected Proc CalcularPercepIva ()
	*=======================================================================
		Select _Percepciones 
		Scan For This.IsOk and CategoriaImpuesto = 'I'
			This.CalcularPercepcion (_Percepciones.Funcion, _Percepciones.DescTipo)
		Endscan
	EndProc 
	*=======================================================================
	
	*=======================================================================
	Protected Proc CalcularPercepIIBB ()
	*=======================================================================
		Select _Percepciones 
		Scan For This.IsOk and CategoriaImpuesto = 'B'
			This.CalcularPercepcion (_Percepciones.Funcion, _Percepciones.DescTipo)
		Endscan
	EndProc 
	*=======================================================================
	
	*===================================================================
	Protected Proc CargarPercepcionesServicio(lnIdServicio, lnIdEmpresa)
	*===================================================================
		Local lcXMLPercepxServicio, lcParamStruct, myres

		*-- Trae las retenciones de MNP, por IdOrden - Proveedor
		lcXMLPercepxServicio = This.InvocarOtraApp( , "MNL", "MotivosComp", "ListarImpuestos", lnIdServicio, lnIdEmpresa)
		If !This.IsOk
			Return Null
		Endif

		*-- Pasa el resultado al cursor _RetProvxIdOrden
		lcParamStruct = "IdImpTipo I, DescTipo C(50), IdImp I, DescImp C(50), " ;
			+ "Alicuota N(16,2), MontoMin N(16,2), MontoMax N(16,2), EstadoImpDet C(1), " ;
			+ "CuentaContable C(30), Funcion C(30), EstadoImp C(1), PercepReten C(1), " ;
			+ "ArtProvCli C(1), Comparacion C(1), TipoComparacion C(2), CategoriaImpuesto C(1), " ;
			+ "ImpuestoRelacionado I, Convenio C(1), ConvenioPorc N(7,2), " ;
			+ "FhPromocionDesde D, FhPromocionHasta D, Porcentaje N(7,2)"

		*-- Armo un cursor con el XML
		myres = This.Global.GetResource()
		myres.SetTableDef( 0, , ,"PercepxServicio", lcParamStruct)
		myres.DefaultTableType = 'C'
		myres.ReqFormats = 'TS.ATT'
		myres.Load(lcXMLPercepxServicio)
		If !myres.IsOk
			This.Err.SetFrom( myres.Err, myres.Err.Value)
			Return Null
		Endif
	Endproc
	*===================================================================
	
	*===================================================================
	Protected Func CalcularIVA (lnCFacSImp)
	*===================================================================
		Local lnIVA, lnAlicuota 
	
		lnIVA = 0
		
		If Used ("PercepxServicio")
			Select PercepxServicio
			Locate for IdImpTipo = IVA_SERVICIO 
			If Found()
				lnAlicuota = PercepxServicio.Alicuota
				lnIVA = lnCFacSImp * lnAlicuota / 100
			EndIf
		EndIf
		
		Return Round(lnIVA,2)
	EndFunc
	*===================================================================

	*===================================================================
	Protected Func ValidarPercepIIBBCliente (lnIdb)
	*===================================================================
	Local lcXml, lcIdOrden, lnIdOrden, myres, lcPercep
	Local LCPARAMSTRUCT
	
		*!* Obtener el IdOrden para el Idb seleccionado
		lcIdOrden = This.InvocarOtraApp( , "MNL", "CC", "LeerxIdbPosGeo", lnIdb)

		If This.IsOk
			lnIdOrden = Int(Val(Substr(lcIdOrden,2)))
		EndIf
	
		*!* Listar Impuestos para el IdOrden
		With This.CrearNuevaEnt("ConcepProv")
			lcXml = .ListarxIdOrden(lnIdOrden) 
			If Not .IsOk
				This.Err.SetFrom(.Err,.Err.Value)
				Return Null
			Endif
		EndWith
	
		*-- Pasa el resultado al cursor ImpItemValidar
		lcParamStruct = "IdImpTipo I, Descrip C(50), Estado C(1), IdPais C(3), IdConcepto I"

		*-- Armo un cursor con el XML
		myres = This.Global.GetResource()
		myres.SetTableDef( 0, , ,"ImpItemValidar", lcParamStruct)
		myres.DefaultTableType = 'C'
		myres.ReqFormats = 'TS.ATT'
		myres.Load(lcXml)
		If !myres.IsOk
			This.Err.SetFrom( myres.Err, myres.Err.Value)
			Return Null
		EndIf
		
		If This.IsOk and Used('ImpItemValidar')
			Select ImpItemValidar 
			Scan for IdConcepto <> 0
				Select PercepxClientes
				Locate For ImpItemValidar.IdImpTipo = PercepxClientes.IdImpTipo 
				If Not Found()
					lcPercep = Alltrim(ImpItemValidar.Descrip)
					This.Err.SetNew(1, "El Cliente no tiene asignada la " + lcPercep)
					Return Null
				EndIf
			EndScan
		EndIf
	
		If Used ('ImpItemValidar')
			USE in ImpItemValidar
		EndIf

		myres = null

	EndFunc
	*===================================================================
	
	
	
	
	*=============================================
	*--Metodos para la Valorizacion de Cuotas ON
	*===================================================================
	Function i_ValorizarON(lnIdcli,lnCondIvaCli,lnIdServicio,lnCFacSImp,lnIdEmpresa,lnIdRegion,lnIdb, lnImpIva)
	*===================================================================

		*--Traer Cursor Impuesto

		This.CondIvaCli  = lnCondIvaCli
		This.IdEmpresa   = lnIdEmpresa
		This.IdRegion    = lnIdRegion
		This.Idb         = lnIdb 
				
		*--Creo los cursores para valorizar
		This.CrearCursorValoriza()
	
		*--LLamo a los metodos para valorizar
		If This.IsOk
			This.CalcularConceptosFijosOn(lnCFacSImp, lnIdServicio, lnIdEmpresa, lnImpIva)	
		EndIf

		If This.IsOk
			This.CalcularConceptosVarOn(lnIdcli, lnIdEmpresa, lnIdb)
		Endif
		
		If This.IsOk
			This.Res.Reset()
			This.Res.ReqFormats = 'TS.ATT'
			This.Res.DefaultTableType = 'C'
			This.Res.AddCursor("ConceptosFijos")
			This.Res.AddCursor("ConceptosVar")		
		Endif
		
		Return Iif(This.IsOk,This.Res.Save(),Null)
	EndFunc

	*===================================================================
	Function CalcularConceptosFijosON(lnCFacSImp, lnIdServicio, lnIdEmpresa,lnImpIva)	
	*===================================================================
		
		*!* Obtener las Percepciones del Servicio (Motivo Contable)
		This.CargarPercepcionesServicioON (lnIdServicio, lnIdEmpresa)
		
		If !This.IsOk 
			This.Err.SetNew(1, "Error al obtener las Percepciones del Servicio")
		EndIf
		
					
		*!* No tiene Iva Exento ni Impuestos Internos
		Select ConceptosFijos 
		Insert Into ConceptosFijos (CFactSImp ,Iva ,IvaExento ,ImpInt ) Values (lnCFacSImp,lnImpIva,0,0)

	EndFunc
	
	
	*===================================================================
	Protected Proc CargarPercepcionesServicioON(lnIdServicio, lnIdEmpresa)
	*===================================================================
	
		Local lcXMLPercepxServicio, lcParamStruct, myres

		*--LLamo a los Impuestos de los Motivos de las ON que estan en Compras

		*-- Trae las retenciones de MNP, por IdOrden - Proveedor - No va la empresa
		
		*--lcXMLPercepxServicio = This.InvocarOtraApp( , "OnCabe", "OnCabeMot", "ListarImpuestos", lnIdServicio)
		lcXMLPercepxServicio = This.InvocarOtraApp( , "COM", "MotivoON", "ListarImpuestos", lnIdServicio,lnIdEmpresa)
	
		
		If !This.IsOk
			Return Null
		Endif

		*-- Pasa el resultado al cursor _RetProvxIdOrden
		lcParamStruct = "IdImpTipo I, DescTipo C(50), IdImp I, DescImp C(50), " ;
			+ "Alicuota N(16,2), MontoMin N(16,2), MontoMax N(16,2), EstadoImpDet C(1), " ;
			+ "CuentaContable C(30), Funcion C(30), EstadoImp C(1), PercepReten C(1), " ;
			+ "ArtProvCli C(1), Comparacion C(1), TipoComparacion C(2), CategoriaImpuesto C(1), " ;
			+ "ImpuestoRelacionado I, Convenio C(1), ConvenioPorc N(7,2), " ;
			+ "FhPromocionDesde D, FhPromocionHasta D, Porcentaje N(7,2)"

		*-- Armo un cursor con el XML
		myres = This.Global.GetResource()
		myres.SetTableDef( 0, , ,"PercepxServicio", lcParamStruct)
		myres.DefaultTableType = 'C'
		myres.ReqFormats = 'TS.ATT'
		myres.Load(lcXMLPercepxServicio)
		If !myres.IsOk
			This.Err.SetFrom( myres.Err, myres.Err.Value)
			Return Null
		Endif
	Endproc
	*===================================================================
	Protected Function CalcularConceptosVarON(lnIdCliente, lnIdEmpresa, lnIdb)
	*===================================================================

		*!* Obtener las Percepciones del Cliente
		This.CargarPercepcionesCliente (lnIdCliente, lnIdEmpresa)
		If !This.IsOk 
			This.Err.SetNew(1, "Error al obtener las Percepciones del Cliente")
		EndIf
*!* Claudia Antoniow - Se Modifica porque este Calculo lo realiza SAP - 05/04/2007	
*!*			*!* Verificar la correcta carga impositiva del cliente en base a la jurisdiccion de la factura
*!*			If This.IsOk
*!*				This.ValidarPercepIIBBCliente (lnIdb)
*!*			EndIf

		*!* Obtener Percepciones a calcular comparando Datos Impositivos del Cliente y el Servicio Facturado
		If This.IsOk
			This.PercepcionesACalcular ()
		EndIf

		*!* Cursor con la categoria de IVA del Cliente
		If This.IsOk
			This.CrearCursosCategIVA
		EndIf

		*!* Calcular Percepciones de IVA (debe hacerse antes de las Percepciónes de IIBB)
		If This.IsOk
			This.CalcularPercepIva ()
		EndIf

*!* Claudia Antoniow - Se Modifica porque este Calculo lo realiza SAP - 05/04/2007	 
*!*			*!* Calcular Percepciones de IIBB
*!*			If This.IsOk
*!*				This.CalcularPercepIIBB ()
*!*			EndIf

		*!* Cierra los cursores 
		If Used ("_Percepciones")
			USE in _Percepciones
		EndIf
		If Used("PercepxClientes")
			USE in PercepxClientes
		EndIf
		If Used ("CategoriaIVA")
			USE in CategoriaIVA 
		EndIf
		If Used("PercepxServicio")
			USE in PercepxServicio
		EndIf

	EndFunc 

	*===================================================================
	
	*--Función Inicial de la Varización de la Factura de Artículos (carnes inclusive)
	*===================================================================
	Function i_ValorizarArti(lnIdcli,lnCondIvaCli,lnIdServicio,lnCFacSImp,lnIdEmpresa,lnIdRegion,lnIdb)
	* Diego Piña - 20060110
	*===================================================================
		*--Traer Cursor Impuesto

		This.CondIvaCli  = lnCondIvaCli
		This.IdEmpresa   = lnIdEmpresa
		This.IdRegion    = lnIdRegion
		This.Idb         = lnIdb 
				
		*--Creo los cursores para valorizar
		This.CrearCursorValoriza() && Es de Servicios, pero me sirve para artículos. Si hay que cambiar algo crear uno nuevo
	
		*--LLamo a los metodos para valorizar
		If This.IsOk
			This.CalcularConceptosFijosArti(lnCFacSImp, lnIdServicio, lnIdEmpresa)	
		EndIf

		If This.IsOk
			This.CalcularConceptosVar(lnIdcli, lnIdEmpresa, lnIdb) && Es de Servicios, pero me sirve para artículos. Si hay que cambiar algo crear uno nuevo
		Endif
		
		If This.IsOk
			This.Res.Reset()
			This.Res.ReqFormats = 'TS.ATT'
			This.Res.DefaultTableType = 'C'
			This.Res.AddCursor("ConceptosFijos")
			This.Res.AddCursor("ConceptosVar")		
		Endif
		
		Return Iif(This.IsOk,This.Res.Save(),Null)
	EndFunc
	*===================================================================
	*===================================================================
	Function CalcularConceptosFijosArti(lnCFacSImp, lnIdServicio, lnIdEmpresa)
	* Diego Piña - 20060110
	*===================================================================
		Local lnIva, lnAlicuota

		*!* Obtener las Percepciones del Servicio (Motivo Contable)
		This.CargarPercepcionesServicio (lnIdServicio, lnIdEmpresa) && Es de Servicios, pero me sirve para artículos. Si hay que cambiar algo crear uno nuevo
		If !This.IsOk 
			This.Err.SetNew(1, "Error al obtener las Percepciones del Servicio")
		EndIf
		
		*!* IVA 
		lniva = 0
				
		*!* El IvaExento y los impuestos internos se calculan en los artículos
		Select ConceptosFijos 
		Insert Into ConceptosFijos (CFactSImp ,Iva ,IvaExento ,ImpInt ) Values (lnCFacSImp,lnIVa ,0,0)

	EndFunc
	*===================================================================
	
	
	
	
	
	
	
	
	
	
	
*=====================================================================================================


	*===================================================================
	*///////////////////////////////////////////////////////////////////
	*
	*	Funciones subclass
	*
	*===================================================================
	Function CopiarRsVacios(lcRsConceptosFijos, lcRsConceptosVariables)
		*===================================================================
		*-- Se lo asignamos aca porque esta es la clase que conoce la
		*-- estructura de la entidad llamadora.
		DoDefault( "ComproTerTotalFijo", "ComproTerTotalVar")
	Endfunc
	*===================================================================



	*------------------------------------------------------------------------------
	* Se llama antes de VALORIZAR(), recibe todos los parametros de valorizar mas
	* los XML's de Proveedores y Monedas.
	* Subir los XML's al res y llamar a valorizar.
	*------------------------------------------------------------------------------
	* Pablo / 23-08-2002
	*------------------------------------------------------------------------------
	Function PreValorizar(lnIdPais, lnIdEmpresa, lnIdRegion, lcXmlScanUxb, lcTagXmlScanUxb, lcXmlIdArti, lcTagXmlIdArti, llNoCalcula, lcXmlProvIdP, lcXmlMoneda)
		If Not Empty( lcXmlProvIdP ) And Not Empty( lcXmlMoneda )
			This.XmlToRes( lcXmlProvIdP )
			This.XmlToRes( lcXmlMoneda )
		Else
			This.Res.SetNew(1250, "Formato erroneo en XML Proveedor/Moneda" )
		Endif

		Return This.Valorizar(lnIdPais, lnIdEmpresa, lnIdRegion, lcXmlScanUxb, lcTagXmlScanUxb, lcXmlIdArti, lcTagXmlIdArti, llNoCalcula)
	Endfunc
	*------------------------------------------------------------------------------


	*------------------------------------------------------------------------------
	* Recupera la información necesaria para valorizar.
	*------------------------------------------------------------------------------
	Function TraerInfoxValorizar()
		Local lnIdProveedor, loRs, lnIdOc, ldFechaImputacion, lnIdTipoCompDet
		Local lnIdEmpresa, lnIdb
		Local loRs As ADODB.RecordSet	,;
			loRsCC As ADODB.RecordSet

		Local lnIdCliente, lnIdorden
		
 
		
		If Empty( This.FechaServer )
			This.FechaServer = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))
		Endif

		* 1: Traigo el IdOrden del Pais!
		*--This.TraerIdOrdenPais()
		This.ListarIdOrdenPais()

		* Em el caso de la Fac. Terceros no hay OC's por eso se inicializa la variable en cero
		lnIdOc = 0
		If This.IsOk
			lnIdProveedor = 0
			loRs = This.Res.GetRs(0)
			If loRs.RecordCount > 0
				loRs.MoveFirst()
				lnIdCliente       = loRs.Fields("IdCliente").Value
				*-- No existe el campo IdOc en LoRS
				* lnIdOc 			  = LoRS.Fields("IdOc").Value
				ldFechaImputacion = loRs.Fields("FhGeneracion").Value
				lnIdTipoCompDet   = loRs.Fields("idtipocompdet").Value
				lnIdEmpresa       = loRs.Fields("IdEmpresa").Value
				lnIdb       	  = loRs.Fields("Idb").Value
			Endif
		Endif

		If This.IsOk
			This.TraerImpEmpresa(lnIdEmpresa)
		Endif

		* 2: Recuperar los datos impositivos de los articulos.
		If This.IsOk
			*** (BizValorizaMovimientos)
			*** Martin
			This.TraerArtiImpuestosCliente(lnIdCliente)
			*** Martin
		Endif

		* 3: Traer otros atributos de los articulos. (IMPORTADO etc..)
		If This.IsOk
			*** (BizValorizaMovimientos)
			This.TraerAtribArti()
		Endif

		* 4: Traer datos impositivos del proveedor.
		If This.IsOk
			*** (BizValorizaMovimientos)
			*** Pablo / Momentaneamente el tipo de percepcion es "N"
			This.TraerProvImpuestos( lnIdCliente, ldFechaImputacion, "N" )
		Endif

		* 5: Traer los datos de la OC ( articulos y descuentos )
		* En el caso de la Fac. Terceros no hay OC's pero se llama igual para
		* que se llene la proiedad This.ResOC
		If This.IsOk
			* Metodo de "BizValorizaMovimiento"
			This.TraerDatosOC(lnIdOc)
		Endif

		* 6: Asignar los valores de la moneda.
		If This.IsOk
			With This.Res.GetRs("Monedas")
				This.idMoneda = .Fields('idmoneda').Value
			Endwith
			This.LeerMoneda(This.idMoneda,This.FechaServer)
			If This.IsOk
				With This.ResVar.GetRs("Valoracion")
					If .RecordCount = 0
						This.err.SetNew(,"No se encontró ninguna Moneda")
					Else
						This.MonBase = (.Fields("Monedabase").Value = 'S')
						** uso valorconv
						If Not This.MonBase
							This.MonValor = .Fields("ValorConv").Value
						Endif
					Endif
				Endwith
			Endif
		Endif

		* 7: Traer la marca Valoriza Menor Precio (VMP)
		If This.IsOk
			*** (Compras no venta)
			*/* Traigo la marca valoriza menor precio.
			*** 6  --> OCA
			*** 38 --> PEDIDO OCA
			*** Si el comprobante es una oca o un Pedido Oca
			If  Inlist(lnIdTipoCompDet,6,38)
				*-- Traigo la marca valoriza menor precio
				This.TraerVMP()
			Endif
		Endif

		* 8: Si valoriza a menor precio traer los datos de las ON asociadas
		* a la OC ( articulos y descuentos )
		* En el caso de la Fac. Terceros no hay OC's pero se llama igual para
		* que se llene la proiedad This.ResON
		If This.VMP And This.IsOk
			* Metodo de "BizValorizaMovimiento"
			This.TraerDatosON(lnIdOc)
			If This.IsOk
				* Metodo de "BizValorizaMovimiento"
				* Trae los datos de la COTizacion ( articulos y descuentos )
				This.TraerDatosMNA()
			Endif
		Endif

		*------------------------------------------------------------------------------
		* PABLO - En el servicio del Front no se esta llenando idTipo por lo tanto
		* nunca entra al IF ... *VERIFICAR*
		*------------------------------------------------------------------------------
		* 9: Traer los datos
		loRsCC = This.Res.GetRs("CC")
		If This.IsOk
			If loRsCC.Fields("idTipo").Value == "S" And This.IdPais = "ARG"
				lnIdOrden = This.LeerxIdb(loRsCC.Fields("Idb").Value)
				If This.IsOk
					*** (BizValorizaMovimientos)
					*** Tasas de Abasto
					This.TraerArtiTasas(lnIdOrden)
				Endif
			Endif
		Endif
		loRsCC = Null
		*------------------------------------------------------------------------------

		*!*	If this.IsOk And (cc.IdTipo = 'S' And This.IdPais = 'ARG')
		*!*		Local lnIdOrden
		*!*		If This.IsOk
		*!*			lnIdOrden = This.LeerxIdb(CC.Idb)
		*!*		EndIf
		*!*		If This.IsOk
		*!*			*** (BizValorizaMovimientos)
		*!*			*** Tasas de Abasto
		*!*			This.TraerArtiTasas(lnIdOrden)
		*!*		EndIf
		*!*	EndIf
	Endfunc


	*===================================================================
	*= Functiones para valorizacion de facturas a terceros
	*= Desarrollado por: Martin Farias
	*===================================================================
	Protected Function TraerArtiImpuestosCliente(lnIdCliente,lcTipoImpuesto)
		*===================================================================
		*/* Recuperar los datos impositivos de los articulos.
		*/* lcTipoImpuesto: P - Percepción; R - Retención; N - Ninguno/Generico
		This.InvocarOtraAPP( This.ResVar, 'MNA', 'ArtiImpuestos', 'TraerImpXXML', This.idOrden, This.XmlId, This.TagXmlId, lnIdCliente, This.IdEmpresa, lcTipoImpuesto)
		Return This.IsOk
	Endfunc

	*===================================================================
	Protected Function TraerProvImpuestos( lnIdCliente, ldFechaImputacion, lcTipoImpuesto)
		*===================================================================
		*/* Traer datos impositivos del proveedor.
		*/* lcTipoImpuesto: P - Percepción; R - Retención; N - Ninguno/Generico
		This.InvocarOtraAPP( This.ResVar, 'MNP', 'ProvDivImp', 'TraerImpuestos', This.idOrden, lnIdCliente, This.IdEmpresa, lcTipoImpuesto, ldFechaImputacion)
		Return This.IsOk
	Endfunc


	*===================================================================
	Function Calcular()
		*===================================================================
		Local lnCostoFacSImpAcum, lnCostoFacSImpCerveza

		Create Cursor Acumuladores(Clave C(20), Valor N(19,2))

		Insert Into Acumuladores Values ('cFact', 0.00)
		Insert Into Acumuladores Values ('cFactSimp', 0.00)
		Insert Into Acumuladores Values ('cFactSimpCerveza', 0.00)
		Insert Into Acumuladores Values ('impuestos', 0.00)
		Insert Into Acumuladores Values ('totalRec', 0.00)

		Create Cursor AcumuladoresxSs(SS C(2), CPrecio N(19,2))

		This.CalcularConceptosxArti()
		*-- Por ahora lo comento
		* This.CalcularConceptosxTotal()
		* Pablo / Comentado por que no hay que hacerlo, *VERIFICAR*
		* This.GuardarValorConv('RecepProv')

		Return This.IsOk
	Endfunc

	*===================================================================
	Function CalcularConceptosxArti()
		*===================================================================
		*/* Calculo todos los conceptos fijos y variables.

		Local lndtosPorc , lndtosMonto , lcaux
		Local llTengoON , llTengoMNA
		Local lnCPMenor , lnCPON , lnCPMNA
		Local lnElMenor 	&& 		** NOTAS : 1 = OC , 2 = ON , 3 = MNA
		Local lnCFSI
		Local loResMenor As ADODB.RecordSet	,;
			loRsArtiOC As ADODB.RecordSet	,;
			loRsDescOC As ADODB.RecordSet	,;
			loRsArtiON As ADODB.RecordSet	,;
			loRsDescON As ADODB.RecordSet	,;
			loRsArtiMNA As ADODB.RecordSet	,;
			loRsDescMNA As ADODB.RecordSet	,;
			loRSFijo As ADODB.RecordSet		,;
			loRSVar  As ADODB.RecordSet
			
		LOCAL lnId,lcSca,lnUxb,loResWrk,lncFacsImp,llEsPorArti,loyRsFijo
		
		
		loRSFijo	= This.ResVar.GetRs('rsConceptosFijos')
		loRSVar		= This.ResVar.GetRs('rsConceptosVariables')
		loRsArtiOC	= This.ResOC.GetRs(0)
		loRsDescOC	= This.ResOC.GetRs(1)

		If This.IsOk And This.VMP
			loRsArtiON	= This.ResON.GetRs(0)
			loRsDescON	= This.ResON.GetRs(1)
			llTengoON	= (loRsArtiON.RecordCount > 0)
			loRsArtiMNA	= This.ResMNA.GetRs(0)
			loRsDescMNA	= This.ResMNA.GetRs(1)
			llTengoMNA	= (loRsArtiMNA.RecordCount > 0)
		Endif

		Do While This.IsOk And Not loRsArtiOC.Eof
			*!*	If !This.MonBase
			*!*		This.oValoriza.ConvertirAMonedaBase(This.Resoc , This.MonValor)
			*!*	EndIf
			Local lnaImpInt, lnaIvaCompra, llExento, llimportado

			lnid  = loRsArtiOC.Fields('id').Value
			*--lcsca = Alltrim(loRsARTIOC.Fields('scanning').Value)
			*-- NO PONER ALLTRIM!!!!!!!!!!
			*-- PONERLO EN EL FILTER QUE CORRESPONDA
			*-- PORQUE A MNA SE LO PASAMOS EN EL XML YA TREMIADO
			*-- Y SI LO TRIMIAMOS AHORA NO LO VA A ENCONTRAR EN ON
			lcsca = loRsArtiOC.Fields('scanning').Value
			lnuxb = loRsArtiOC.Fields('uxb').Value

			This.oValoriza.ObtenerImpuestos( @lnaImpInt, @lnaIvaCompra, @llExento, lnid)
			llimportado = This.oValoriza.ObtenerImportado(lnid)
			loRSFijo.AddNew
			loRSFijo.Fields('id').Value       = lnid
			loRSFijo.Fields('scanning').Value = lcsca
			loRSFijo.Fields('uxb').Value      = lnuxb
			loRSFijo.Fields('MNAOCON').Value  = 1 && oc

			* Calcular Importes generales
			This.oValoriza.CalcularCostoBruto(This.ResOC)
			This.oValoriza.AcumulaDtos(This.ResOC, APLICACF, @lndtosPorc , @lndtosMonto)
			This.oValoriza.CalcularCostoFact(This.ResOC , lndtosPorc, lndtosMonto, llExento, llimportado , lnaIvaCompra , lnaImpInt )
			This.oValoriza.CalcularIVAFac(This.ResOC, llimportado , lnaIvaCompra , lnaImpInt)
			This.oValoriza.CalcularIVAExento(This.ResOC, llExento, llimportado , lnaIvaCompra , lnaImpInt)
			This.oValoriza.AcumulaDtos(This.ResOC, APLICACN, @lndtosPorc , @lndtosMonto)
			This.oValoriza.CalcularCostoNeto(This.ResOC , lndtosPorc, lndtosMonto, llExento, llimportado , lnaIvaCompra , lnaImpInt)
			This.oValoriza.CalcularImpInt(This.ResOC, llExento, llimportado, lnaIvaCompra , lnaImpInt)
			This.oValoriza.AcumulaDtos(This.ResOC, APLICACP, @lndtosPorc , @lndtosMonto)
			This.oValoriza.CalcularCostoPrecio(This.ResOC , lndtosPorc, lndtosMonto, llExento, llimportado , lnaIvaCompra , lnaImpInt)

			lnCPMenor = loRsArtiOC.Fields('cPrecio').Value
			lnElMenor = 1
			* como es el primero que veo supongo que va a ser el menor.

			If This.VMP
				If llTengoON
					lcaux =  'id=' + Transform(lnid)
					*-- NO PONER ALLTRIM
					lcaux =  lcaux + ' and scanning="' + lcsca + '"'
					lcaux =  lcaux + ' and uxb='+ Transform(lnuxb)
					loRsArtiON.Filter = lcaux

					If !loRsArtiON.Eof	&&** si tengo el arti en ON

						*!*	If !This.MonBase
						*!*		This.ovaloriza.ConvertirAMonedaBase(This.ResOn , This.MonValor)
						*!*	EndIf

						loRSFijo.AddNew
						loRSFijo.Fields('id').Value       = lnid && loRsARTIOC.Fields('id').Value
						loRSFijo.Fields('scanning').Value = lcsca && loRsARTIOC.Fields('scanning').Value
						loRSFijo.Fields('uxb').Value      = lnuxb && loRsARTIOC.Fields('uxb').Value
						loRSFijo.Fields('MNAOCON').Value  = 2 && ON

						This.oValoriza.CalcularCostoBruto(This.ResON)
						This.oValoriza.AcumulaDtos(This.ResON, APLICACF, @lndtosPorc , @lndtosMonto)
						This.oValoriza.CalcularCostoFac(This.ResON , lndtosPorc, lndtosMonto)
						This.oValoriza.CalcularIVAFac (This.ResON, llimportado , lnaIvaCompra , lnaImpInt)

						If Not (llimportado) And (llExento)
							This.oValoriza.AcumulaDtos(This.ResON, APLICACN, @lndtosPorc , @lndtosMonto)
							This.oValoriza.CalcularCostoNeto(This.ResON , lndtosPorc, lndtosMonto, llExento, llimportado , lnaIvaCompra , lnaImpInt)
							This.oValoriza.CalcularIVAExento(This.ResON, llExento, llimportado , lnaIvaCompra , lnaImpInt)
						Else
							This.oValoriza.CalcularIVAExento(This.ResON, llExento, llimportado , lnaIvaCompra , lnaImpInt)
							This.oValoriza.AcumulaDtos(This.ResON, APLICACN, @lndtosPorc , @lndtosMonto)
							This.oValoriza.CalcularCostoNeto(This.ResON , lndtosPorc, lndtosMonto, llExento, llimportado , lnaIvaCompra , lnaImpInt)
						Endif
						This.oValoriza.CalcularImpInt(This.ResON, llExento, llimportado, lnaIvaCompra , lnaImpInt)
						This.oValoriza.AcumulaDtos(This.ResON, APLICACP, @lndtosPorc , @lndtosMonto)
						This.oValoriza.CalcularCostoPrecio(This.ResON , lndtosPorc, lndtosMonto)

						lnCPON = loRSFijo.Fields('cPrecio').Value
						If (lnCPON < lnCPMenor)
							lnElMenor = 2
							lnCPMenor = lnCPON
							*&& bueno... el de ON es menor...
						Endif
					Endif

					loRsArtiON.Filter = ''
				Endif	&& llTengoON

				If llTengoMNA
					lcaux =  'id=' + Transform(lnid)
					lcaux =  lcaux + ' and scanning="' + Alltrim(lcsca) + '"'
					lcaux =  lcaux + ' and uxb='+ Transform(lnuxb)
					loRsArtiMNA.Filter = lcaux

					If !loRsArtiMNA.Eof		&&** si tengo el arti en MNA
						loRSFijo.AddNew
						loRSFijo.Fields('id').Value       = lnid &&loRsARTIOC.Fields('id').Value
						loRSFijo.Fields('scanning').Value = lcsca &&loRsARTIOC.Fields('scanning').Value
						loRSFijo.Fields('uxb').Value      = lnuxb &&loRsARTIOC.Fields('uxb').Value
						loRSFijo.Fields('MNAOCON').Value  = 3 && MNA

						This.oValoriza.CalcularCostoBruto(This.ResMNA)
						*!*	This.oValoriza.AcumulaDtos(APLICACP,This.oValoriza.ResMNA, @lndtosporc , @lndtosmonto)
						*!*	This.oValoriza.CalcularCostoPrecio(This.oValoriza.ResMNA , lndtosporc, lndtosmonto)
						lnCPMNA = loRsArtiMNA.Fields('cPrecio').Value
						If !This.MonBase
							*/* la cot de mna siempre esta en monbase... para pasar a moncompra divido por el valor
							lnCPMNA = lnCPMNA / This.MonValor
						Endif
						If (lnCPMNA < lnCPMenor)
							lnElMenor = 3
							lnCPMenor = lnCPMNA
							** el menor es el de MNA
						Endif
						*&& ya se quien es el menor !!
					Endif
				Endif	&& llTengoMNA

				If  (lnElMenor = 3) && si el menor CP es MNA...
					If !This.MonBase
						*/*/*/*/*/*/*/*/*/*/*/*/*/ Convertir MNA a MonCompra !!!
						This.ConvertirAMonedaCompra( This.ResMNA, This.MonValor)
					Endif

					* copio lo que ya tengo...
					loRSFijo.Fields('cFact').Value   = loRsArtiMNA.Fields('cFact').Value
					loRSFijo.Fields('cNeto').Value   = loRsArtiMNA.Fields('cNeto').Value
					loRSFijo.Fields('cPrecio').Value = lnCPMNA
					* calculo lo que me falta.
					This.oValoriza.CalcularIVAFac (This.ResMNA, llimportado , lnaIvaCompra , lnaImpInt)
					This.oValoriza.CalcularIVAExento(This.ResMNA, llExento, llimportado , lnaIvaCompra , lnaImpInt)
					This.oValoriza.CalcularImpInt(This.ResMNA, llExento, llimportado, lnaIvaCompra , lnaImpInt)
				Endif

				* borro los que no son el menor
				With loRSFijo
					.Filter = 'MNAOCON <>' + Transform(lnElMenor)
					Do While !.Eof
						.Delete()
						.MoveNext()
					Enddo
					.Filter = ''
					.MoveFirst()
				Endwith

				Do Case	 && tomo el res que voy a usar por el resto del articulo.
					Case lnElMenor = 1
						loResWRK = This.ResOC
					Case lnElMenor = 2
						loResWRK = This.ResON
					Case lnElMenor = 3
						loResWRK = This.ResMNA
				Endcase
			Else
				* no hay VMP, paso lo de la OC
				loResWRK = This.ResOC
			Endif	&& This.VMP

			This.oValoriza.AcumulaDtos(loResWRK, APLICACF , @lndtosPorc , @lndtosMonto)
			This.oValoriza.CalcularCostoFactSImp(loResWRK , lndtosPorc , lndtosMonto)
			This.oValoriza.CalcularRecargo(loResWRK)
			This.oValoriza.CalcularRecargoFin(loResWRK)
			This.oValoriza.CalcularOtrosGastos(loResWRK)
			This.oValoriza.CalcularDtoCaja(loResWRK)

			This.oValoriza.CalcularDescuentos(loResWRK)
			This.CalcularImpuestosxPais( loResWRK, lnid)

			lnCFacSImp  = loRSFijo.Fields('cFactSimp').Value
			llEsPorArti = .T.

			This.CalcularImpuestosxProv( lnid, llEsPorArti, lnCFacSImp)
			This.CalcularTotalxArti()
			This.ConvertiryActualizarSubEnt()

			loRsArtiOC.MoveNext()
			loRSFijo.Filter = 0
			loRSVar.Filter  = 0
			loRSFijo.CancelUpdate()
			If (loRSVar.RecordCount > 0)
				loRSVar.CancelUpdate()
			Endif
		Enddo

		loResMenor	= Null
		loRsArtiOC	= Null
		loRsDescOC	= Null
		loRsArtiON	= Null
		loRsDescON	= Null
		loRsArtiMNA	= Null
		loRsDescMNA	= Null
		loyRSFijo	= Null
		loRSVar		= Null
	Endfunc

	*===================================================================
	Function CalcularTotalxArti()
		*===================================================================
		Local lnImportesAcum
		lnImportesAcum = 0
		With This.ResVar.GetRs('RsConceptosVariables')
			*--- Solo tomo los impuestos
			* Diego Piña - 22/07/2008 - Se agregan impuestos superiores a 1999
			.Filter = "IdConcepto < 100 Or IdConcepto >= 2000"
			*-- .MoveFirst()
			Do While Not .Eof
				lnImportesAcum = lnImportesAcum + .Fields("Importe").Value
				.MoveNext()
			Enddo
			.Filter = ''
		Endwith

		With This.ResVar.GetRs('RsConceptosFijos')
			If !.Eof
				.Fields('Total').Value = .Fields('cFactSimp').Value + lnImportesAcum	;
					+ .Fields('ivafacturado').Value + .Fields('impint').Value
			Endif
		Endwith
	Endfunc

	*===================================================================
	Function CalcularConceptosxTotal()
		*===================================================================
		*-- Le mando un 0 en Id ya que no calcula por artícluo sino por Total
		*-- lo mismo el .F. en llEsPorArti
		This.CalcularImpuestosxProv( 0, .F., 0)
	Endfunc

	*===================================================================
	Function CalcularImpuestosxPais(loResWork,lnid)
		*===================================================================
		*/* impuestos especiales. (tasas de abasto)
		Local lnImporte
*--		Local LORSCONCEPTOSVAR
		
		Do Case
			Case This.IdPais = 'ARG'
				*/* Tasa de Abasto
				If This.ResVar.IsTable('ArtiImpTasaAbasto')   && nunca traje tasas porque no aplican.
					With This.ResVar.GetRs('ArtiImpTasaAbasto')
						.Filter = 'Id='+ Transform(lnid)
						If !.Eof
							lnImporte = This.oValoriza.CalcularTasaAbasto()
							loRsConceptosvar = This.ResVar.GetRs("RsConceptosVariables")
							*-- idConcepto (le mando un 99 por Tasa de Abasto)
							loRsConceptosvar.AddNew
							loRsConceptosvar.Field ("id").Value	        = lnid
							loRsConceptosvar.Fields("importe").Value	= lnImporte
							loRsConceptosvar.Fields("idConcepto").Value	= 99
						Endif
						.Filter = ''
					Endwith
				Endif

			Case This.IdPais = 'CHI'
				*/* Agregar aquí
			Case This.IdPais = 'PER'
				*/* Agregar aquí
		
		Endcase
	
*--		loRsConceptosvar = Null
		
	Endfunc
	*===================================================================




	***************************************************************************************
	***********************PASAR A CBIZVALORIZAMOVIMIENTOS*********************************
	***************************************************************************************
	Function CalcularImpuestosxProv( lnid, llEsPorArti, lnCFacSImp)
		*===================================================================
		*/* recorro los imp del proveedor y llama según lo que diga la funcion

		Private plEsPorArti, pnCFacSImp
		Local lnidimptipo, loRSVar
		LOCAL lnMonto, lcFuncion, lcExec
		
		*-- loRsconceptosVar
				

		With This.ResVar.GetRs('provdivimp')
			.MoveFirst()
			Do While !.Eof
				lnidimptipo = .Fields("idImpTipo").Value
				If lnidimptipo = 20 && (IIBBCerveza ...)
					*/* PERCEPCION IIBB BS AS CERVEEEEEZA
					If !llEsPorArti
						Select Acumuladores
						Locate For Lower(Clave) == 'cfactsimpcerveza'
						pnCFacSImp = Acumuladores.Valor
						If !This.MonBase	&& lo paso a moneda base para comparar los montomin
							pnCFacSImp = pnCFacSImp / This.MonValor
						Endif
					Else
						pnCFacSImp = lnCFacSImp
					Endif
					lnMonto = This.oValoriza.CalcularPercepIIBBCerveza( llEsPorArti, pnCFacSImp, lnid)
				Else
					If !llEsPorArti
						Select Acumuladores
						Locate For Lower(Clave) == 'cfactsimp'
						pnCFacSImp = Acumuladores.Valor
						If !This.MonBase	&& lo paso a moneda base para comparar los montomin
							pnCFacSImp = pnCFacSImp / This.MonValor
						Endif
					Else
						pnCFacSImp = lnCFacSImp
					Endif

					plEsPorArti = llEsPorArti
					lcFuncion   = .Fields("funcion").Value
					lcExec      = 'This.oValoriza.Calcular' + lcFuncion + '(plEsPorArti, pnCFacSImp)'
					lnMonto     = &lcExec
				Endif

				*-- Si es por Artículo
				If llEsPorArti
					If (lnMonto > 0)
						*-- Actualiza
						loRsConceptosvar = This.ResVar.GetRs("RsConceptosVariables")
						*-- id
						*-- importe --> lnImporte
						*-- idConcepto (le mando un 0 por ahora)
						loRsConceptosvar.AddNew
						loRsConceptosvar.Fields("id").Value	        = lnid
						loRsConceptosvar.Fields("importe").Value	= lnMonto
						loRsConceptosvar.Fields("idConcepto").Value	= lnidimptipo
					Endif
				Else
					If (lnMonto = 0)
						*-- Elimina
						loRSVar = This.Res.GetRs("RecepProvValVar")
						If (loRSVar.RecordCount > 0)
							loRSVar.MoveFirst()
						Endif
						Do While Not loRSVar.Eof
							If loRSVar.Fields("idConcepto").Value = lnidimptipo
								loRSVar.Delete()
							Endif
							loRSVar.MoveNext()
						Enddo
					Endif
				Endif
				.MoveNext()
			Enddo
		Endwith
	
		*-- loRsconceptosVar = Null
	
	Endfunc

	*===================================================================
	Function ConvertiryActualizarSubEnt()
		*===================================================================
		*/* esto va en valorizaPRP

		Local lnCosto
		Local lnid
		Local lcsca
		Local lnuxb

		Local loRSFijo
		Local loRSVar
		Local loRSMoviDet
		Local loRSVALF			&& Valorizacion conceptos fijos
		Local loRSVALFMC		&& Valorizacion conceptos fijos moneda de compra
		Local loRSVALV			&& Valorizacion conceptos variables
		Local lcCampoImporte
		Local lnTotal
		Local lnCant, lnCfacttot, lnCprecio, lnImp
		
		
		loRSFijo = This.ResVar.GetRs('rsConceptosFijos')
		loRSVar  = This.ResVar.GetRs('rsConceptosVariables')

		With loRSFijo
			lnid    = .Fields('id').Value
			lcsca   = .Fields('scanning').Value
			lnuxb   = .Fields('uxb').Value
		Endwith

		loRSVALF    = This.Res.GetRs("RecepProvVal")
		loRSVALFMC  = This.Res.GetRs("RecepProvValMonExt")
		loRSVALV    = This.Res.GetRs("RecepProvValVar")
		loRSMoviDet = This.Res.GetRs('RecepProvArti')

		loRSMoviDet.Filter = 'id=' + Transform(lnid) + ' and scanning=' + lcsca + ' and uxb=' + Transform(lnuxb)

		*/* tengo que poner un do porque puede haber varios para el mismo arti.
		Do While !loRSMoviDet.Eof

			*/* primero los fijos.
			lnCant = loRSMoviDet.Fields('cantidad').Value
			loRSVALF.AddNew()

			With loRSFijo

				*/* primero los campos comunes. (que van siempre)
				loRSVALF.Fields('idb').Value        = loRSMoviDet.Fields('idb').Value
				loRSVALF.Fields('idmov').Value      = loRSMoviDet.Fields('idmov').Value
				loRSVALF.Fields('idbasoc').Value    = loRSMoviDet.Fields('idbasoc').Value
				loRSVALF.Fields('id').Value         = loRSMoviDet.Fields('id').Value
				loRSVALF.Fields('idint').Value      = loRSMoviDet.Fields('idint').Value
				loRSVALF.Fields('scanning').Value   = Alltrim(loRSMoviDet.Fields('scanning').Value)
				loRSVALF.Fields('uxb').Value        = loRSMoviDet.Fields('uxb').Value

				If (This.MonBase)
					*/* solamente una entidad detalle (monedabase)
					loRSVALF.Fields('Total').Value        = lnCant * .Fields('Total').Value
					loRSVALF.Fields('cbruto').Value       = lnCant * .Fields('cbruto').Value
					loRSVALF.Fields('cprecio').Value      = lnCant * .Fields('cprecio').Value
					loRSVALF.Fields('cfact').Value        = lnCant * .Fields('cfact').Value
					loRSVALF.Fields('cfactsimp').Value 	  = lnCant * .Fields('cfactsimp').Value
					loRSVALF.Fields('cneto').Value 		  = lnCant * .Fields('cneto').Value
					loRSVALF.Fields('rec').Value 		  = lnCant * .Fields('rec').Value
					loRSVALF.Fields('recfin').Value       = lnCant * .Fields('recfin').Value
					loRSVALF.Fields('otrosgastos').Value  = lnCant * .Fields('otrosgastos').Value
					loRSVALF.Fields('dtocaja').Value      = lnCant * .Fields('dtocaja').Value
					loRSVALF.Fields('ivafacturado').Value = lnCant * .Fields('ivafacturado').Value
					loRSVALF.Fields('ivaexento').Value    = lnCant * .Fields('ivaexento').Value
					loRSVALF.Fields('impint').Value       = lnCant * .Fields('impint').Value
				Else
					*/* guardo las dos valorizaciones
					*/* Base.
					loRSVALF.Fields('Total').Value 	  	  = lnCant * .Fields('Total').Value	/ This.MonValor
					loRSVALF.Fields('cbruto').Value 	  = lnCant * .Fields('cbruto').Value	/ This.MonValor
					loRSVALF.Fields('cprecio').Value 	  = lnCant * .Fields('cprecio').Value	/ This.MonValor
					loRSVALF.Fields('cfact').Value 		  = lnCant * .Fields('cfact').Value	/ This.MonValor
					loRSVALF.Fields('cfactsimp').Value 	  = lnCant * .Fields('cfactsimp').Value	/ This.MonValor
					loRSVALF.Fields('cneto').Value 		  = lnCant * .Fields('cneto').Value	/ This.MonValor
					loRSVALF.Fields('rec').Value 		  = lnCant * .Fields('rec').Value	/ This.MonValor
					loRSVALF.Fields('recfin').Value 	  = lnCant * .Fields('recfin').Value	/ This.MonValor
					loRSVALF.Fields('otrosgastos').Value  = lnCant * .Fields('otrosgastos').Value	/ This.MonValor
					loRSVALF.Fields('dtocaja').Value      = lnCant * .Fields('dtocaja').Value	/ This.MonValor
					loRSVALF.Fields('ivafacturado').Value = lnCant * .Fields('ivafacturado').Value	/ This.MonValor
					loRSVALF.Fields('ivaexento').Value 	  = lnCant * .Fields('ivaexento').Value	/ This.MonValor
					loRSVALF.Fields('impint').Value 	  = lnCant * .Fields('impint').Value	/ This.MonValor

					*/* Compra.
					loRSVALFMC.AddNew()
					*/* los campos comunes
					loRSVALFMC.Fields('idb').Value 		  = loRSMoviDet.Fields('idb').Value
					loRSVALFMC.Fields('idmov').Value 	  = loRSMoviDet.Fields('idmov').Value
					loRSVALFMC.Fields('idbasoc').Value 	  = loRSMoviDet.Fields('idbasoc').Value
					loRSVALFMC.Fields('id').Value 		  = loRSMoviDet.Fields('id').Value
					loRSVALFMC.Fields('idint').Value 	  = loRSMoviDet.Fields('idint').Value
					loRSVALFMC.Fields('scanning').Value   = Alltrim(loRSMoviDet.Fields('scanning').Value)
					loRSVALFMC.Fields('uxb').Value   	  = loRSMoviDet.Fields('uxb').Value

					*/* y los totales.
					loRSVALFMC.Fields('Total').Value 	    = lnCant * .Fields('Total').Value
					loRSVALFMC.Fields('cbruto').Value 	  	= lnCant * .Fields('cbruto').Value
					loRSVALFMC.Fields('cprecio').Value 	  	= lnCant * .Fields('cprecio').Value
					loRSVALFMC.Fields('cfact').Value 	  	= lnCant * .Fields('cfact').Value
					loRSVALFMC.Fields('cfactsimp').Value  	= lnCant * .Fields('cfactsimp').Value
					loRSVALFMC.Fields('cneto').Value      	= lnCant * .Fields('cneto').Value
					loRSVALFMC.Fields('rec').Value    	  	= lnCant * .Fields('rec').Value
					loRSVALFMC.Fields('recfin').Value 	  	= lnCant * .Fields('recfin').Value
					loRSVALFMC.Fields('otrosgastos').Value	= lnCant * .Fields('otrosgastos').Value
					loRSVALFMC.Fields('dtocaja').Value 	  	= lnCant * .Fields('dtocaja').Value
					loRSVALFMC.Fields('ivafacturado').Value = lnCant * .Fields('ivafacturado').Value
					loRSVALFMC.Fields('ivaexento').Value 	= lnCant * .Fields('ivaexento').Value
					loRSVALFMC.Fields('impint').Value 	    = lnCant * .Fields('impint').Value
				Endif
				*-- Acumulo el costo facturado sin impuestos en el cursor
				lnCosto = lnCant * .Fields('cfactsimp').Value
				Update Acumuladores Set Valor = Valor + lnCosto Where Lower(Clave) == 'cfactsimp'

				*-- Acumulo costo facturado total siempre en moneda base
				lnCfactTot = loRSVALF.Fields('cfact').Value
				Update Acumuladores Set Valor = Valor + lnCfactTot Where Lower(Clave) == 'cfact'

				*****************************ASIENTOS********************************
				Local lcSectorseccion, lnPrecio

				*-- Obtengo el sector sección
				lcSectorseccion = Alltrim(Str(loRSMoviDet.Fields('ss').Value))
				*-- Obtengo el costo en moneda base, para el asiento.
				lnCPrecio		= loRSVALF.Fields('cprecio').Value
				Select AcumuladoresxSs
				Locate For SS = lcSectorseccion
				*-- Si ya existe el sector sección en el cursor lo acumulo
				If Found()
					Replace CPrecio With CPrecio + lnCPrecio
				Else
					*-- Si no existe el sector sección lo inserto
					Insert Into AcumuladoresxSs( SS, CPrecio) Values( lcSectorseccion, lnCPrecio)
				Endif
				***************************** FIN ASIENTOS ***************************

				*-- Acumulo los impuestos fijos.
				lnImp = lnCant * (.Fields('ivafacturado').Value + .Fields('impint').Value)
				Update Acumuladores Set Valor = Valor + lnImp Where Lower(Clave) == 'impuestos'
				*-- Acumulo el total en Moneda de Compra
				lnTotal = .Fields('total').Value * lnCant
				Update Acumuladores Set Valor = Valor + lnTotal Where Lower(Clave) == 'totalRec'
			Endwith

			*/* variables !
			With loRSVar
				If (.RecordCount <> 0)
					.MoveFirst()
				Endif
				Do While !.Eof
					loRSVALV.AddNew()
					loRSVALV.Fields('idb').Value 	    = loRSMoviDet.Fields('idb').Value
					loRSVALV.Fields('idmov').Value 	    = loRSMoviDet.Fields('idmov').Value
					loRSVALV.Fields('idbasoc').Value    = loRSMoviDet.Fields('idbasoc').Value
					loRSVALV.Fields('id').Value 	    = loRSMoviDet.Fields('id').Value
					loRSVALV.Fields('idint').Value      = loRSMoviDet.Fields('idint').Value
					loRSVALV.Fields('scanning').Value   = Alltrim(loRSMoviDet.Fields('scanning').Value)
					loRSVALV.Fields('uxb').Value   		= loRSMoviDet.Fields('uxb').Value

					loRSVALV.Fields('idconcepto').Value = .Fields('idconcepto').Value

					*/|\* Acumular CFSI total (si pasa por iibbcerveza)

					lnImp = lnCant * .Fields('importe').Value

					If This.MonBase
						loRSVALV.Fields('importebase').Value = lnImp
					Else
						loRSVALV.Fields('importe').Value     = lnImp
						loRSVALV.Fields('importebase').Value = lnImp / This.MonValor
					Endif

					*-- Acumulo el costo facturado sin impuestos de los artículos que aplican a cerveza en el el cursor
					If (.Fields('idconcepto').Value = 4)
						Update Acumuladores Set Valor = Valor + lnCosto Where Lower(Clave) == 'cfactsimpcerveza'
					Endif

					*-- Acumulo los impuestos variables.
					*-- Diego Piña - 22/07/2008 - Se agregan impuestos mayores a 1999
					If (.Fields('idconcepto').Value < 100 OR .Fields('idconcepto').Value >= 2000)
						Update Acumuladores Set Valor = Valor + lnImp Where Lower(Clave) == 'impuestos'
					Endif
					.MoveNext()
				Enddo

			Endwith
			loRSMoviDet.MoveNext()
		Enddo
		loRSMoviDet.Filter = ''
	Endfunc

	*//* ESTA en la valorizamovimiento. (por ahora)
	*!*		Function CopiarRSVacios()
	*!*			&& toma los rs de las subent de valoriza y copia la struct para almacenar los calculos x arti.
	*!*			** se agrega un campo extra en conceptos fijos (MNA/OC/ON)
	*!*			Local locampo
	*!*			Local loRSFijo as ADODB.Recordset
	*!*			Local loRSVar  as ADODB.Recordset
	*!*			Local loRSVCF  as ADODB.Recordset 		&& valoriza conceptos fijos
	*!*			Local loRSVCV  as ADODB.Recordset		&& valoriza conceptos variables
	*!*			loRSFijo = CreateObject('ADODB.Recordset')
	*!*			loRSVar  = CreateObject('ADODB.Recordset')

	*!*
	*!*			Local loCampo
	*!*
	*!*			*/* agrego todos los campos.
	*!*			For each loCampo in loRSVCF.Fields
	*!*				loRSFijo.Fields.Append(locampo.name,locampo.type,locampo.definedsize,locampo.attrib)
	*!*			Next
	*!*			*/* agrego el campo especial.
	*!*			loRSFijo.Fields.Append('MNAOCON', 127 ,1)
	*!*
	*!*			*/* agrego todos los campos.
	*!*			For each loCampo in loRSVCV.Fields
	*!*				loRSVar.Fields.Append(locampo.name,locampo.type,locampo.definedsize,locampo.attrib)
	*!*			Next
	*!*
	*!*			loRSFijo.Open
	*!*			loRSVar.Open
	*!*			This.ResVar.addrs(loRSFijo , 'rsConceptosFijos')
	*!*			This.ResVar.addrs(loRSVar , 'rsConceptosVariables')
	*!*		EndFunc

	*===================================================================


	*///////////////////////////////////////////////////////////////////
	*
	*	Funciones default
	*
	*===================================================================

	*///////////////////////////////////////////////////////////////////
	*
	*	Funciones internas
	*
	*===================================================================

	*===================================================================
	Protected Function TraerVMP()
		*===================================================================
		*/* Trae la marca de Valoriza Menor Precio
		Local loRsTmp As ADODB.RecordSet
		Local lcXml

		lcXml = This.InvocarOtraAPP( "DS.ADO",'MNO','Empresa','LeerVMP', This.IdEmpresa) && This.IdPais)
		With This.Global.GetResource()
			.Load(lcXml)
			If .IsOk
				loRsTmp = .GetRs(0)
				If !loRsTmp.Bof And !loRsTmp.Eof
					This.VMP = Iif(loRsTmp.Fields("ValorizaRecepcion").Value = 'S', .T., .F.)
				Else
					This.err.SetNew( 280, 'Error al recuperar marca Valoriza.')
				Endif
			Else
				This.err.SetFrom(.err)
			Endif
		Endwith
		Return This.IsOk
	Endfunc

Enddefine

**************************************************************************************
Define Class ValorizaFacturaTercero As cwrapper OlePublic
**************************************************************************************

	*===================================================================
	Function Valorizar(lcXmlErr,lcTerminal,lcReqFormats, Idcli,CondIvaCli,IdServicio,CFacSImp,IdEmpresa,IdRegion,idb)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_Valorizar(Idcli,CondIvaCli,IdServicio,CFacSImp,IdEmpresa,IdRegion,idb);
			))
	ENDFUNC
	
	*===================================================================
	Function ValorizarArti(lcXmlErr,lcTerminal,lcReqFormats, Idcli,CondIvaCli,IdServicio,CFacSImp,IdEmpresa,IdRegion,idb)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_ValorizarArti(Idcli,CondIvaCli,IdServicio,CFacSImp,IdEmpresa,IdRegion,idb);
			))
	Endfunc

EndDefine
