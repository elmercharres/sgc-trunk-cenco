#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"
             
**************************************************************************************
define class BizFACCabValorizacion as CBizEntPpal
**************************************************************************************
	Protected IdTipoComp
	IdTipoComp = 0
	Idb = 0
	
	*===================================================================
	Function InsertarTmp()
	*===================================================================
	* override
		Local loSubEnt
		*-- Itera invocando al mismo método en las Subentidades
		If This.IsOk
			If This.SubEntCount > 0
				For Each loSubEnt In This.SubEnt
					loSubEnt.InsertarTmpSubEnt(This.IdTipoComp, This.Idb, This.IdInterno)
					If Not loSubEnt.IsOk
						This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
						Exit
					EndIf
				Next
			EndIf
		EndIf
		loSubEnt = Null
		
		Return This.IsOk
	Endfunc

	*===================================================================		
	Function TraerMonedas(lnMoneda, lnValorConv, lcEsMonedaBase)
	*===================================================================		
		Local lnMonedaBase
	
		With This.Res.GetRs(This.NomTabla)
			If .RecordCount > 0
				.MoveFirst
				lnMoneda 	= .Fields("IdMonedaComp").Value
				lnValorConv	= .Fields("ValorConv").Value
			EndIf
		EndWith
		
		* Obtengo moneda base
		lcEsMonedaBase	= "N"
		lnMonedaBase 	= This.ObtenerMonedaBase()
		If This.IsOk
			If lnMonedaBase = lnMoneda
				lcEsMonedaBase = "S"
			EndIf
		Endif

		Return This.IsOk
	EndFunc
	
	*===================================================================
	Function ObtenerMonedaBase()
	*===================================================================
		Local lnIdMoneda, loRes
		
		loRes = This.Global.GetResource()
		lnIdMoneda = 0
		This.InvocarOtraApp( loRes, "COT", "COTMoneda", "LeerMonedaBase")
		If this.IsOk
			With loRes.getrs("COTMoneda")
				If .RecordCount = 1
					lnIdMoneda = .Fields("IdMoneda").value
				Else
					This.Err.SetNew( 101,"Error al Obtener la Moneda Base")
				EndIf
			EndWith
		EndIf
		loRes = Null
		Return lnIdMoneda
	EndFunc

	
	*===================================================================
	Function CrearCursorNotasDebitoXML()
	*===================================================================
		If Used("NotasDebitoXML")
			USE IN NotasDebitoXML
		EndIf
		*!*	Crear el cursor en donde se van a guardar los numeros de las ND generadas.
		Create Cursor NotasDebitoXML ( idTipoCompDet I, idB I, IdMov I, Estado C(1) )
		
		Return This.IsOk
	EndFunc

	*===================================================================
	Function InsertarEnNotasDebitoXML( tnIdTipoCompDet, tnIdB, tnIdMov, tcEstado )
	*===================================================================
	*!*	Insertar un registro en el cursor con las ND generadas.
		If Empty(tcEstado)
			tcEstado = ""
		EndIf
		If Used( "NotasDebitoXML" )
			Insert into NotasDebitoXML(	;
				idTipoCompDet			,;
				idB						,;
				IdMov					,;
				Estado )				;
				values (				;
				tnIdTipoCompDet			,;
				tnIdB					,;
				tnIdMov					,;
				tcEstado )
		EndIf
		Return This.IsOk
	EndFunc

	*===================================================================
	Function InsertarEnNotas(lcXml, tnIdTipoComp, tnIdB, tnIdMov, tcEstado) 
	*===================================================================
		Local lcXmlStruct
		Local myres
		Local lcXmlRet , loResNotas

		If This.IsOk
			lcXmlStruct = "idtipocomp I, idb I, idnota I, prefijo I, nronota I, idtipocompdet I, estado C(1)" 
			myres = This.Global.GetResource()
			myres.SetTableDef( 0, , ,"Notas", lcXmlStruct)
			myres.DefaultTableType = 'C'
			myres.reqformats = 'TS.ATT'
			myres.Load(lcXml)
		Endif

		If not Used( "Notas" ) 
			Create Cursor Notas(idtipocomp I, idb I, idnota I, prefijo I, nronota I, idtipocompdet I, estado C(1)) 
		EndIf
			
		If This.IsOk and Used( "Notas" ) 
			Insert Into Notas(idtipocomp, idb, idnota, estado); 
			Values (tnIdTipoComp, tnIdB, tnIdMov, tcEstado) 
			loResNotas        				= This.Global.GetResource()
			loResNotas.ReqFormats 			= 'TS.ATT'
			loResNotas.DefaultTableType 	= 'C'
			loResNotas.AddCursor('Notas') 
			lcXmlRet = loResNotas.Save() 
		EndIf

		If Used( "Notas" )
			USE in Notas 
		EndIf

		myres 		= Null 
		loResNotas 	= Null 

		Return Iif(This.IsOk,lcXmlRet,Null)
	EndFunc

	*===================================================================
	Function InsertarEnNotasVacio(tnIdTipoComp, tnIdB, tnIdMov, tcEstado) 
	*===================================================================
		Local lcXmlRet , loResNotas

 		Create Cursor Notas(idtipocomp I, idb I, idnota I, prefijo I, nronota I, idtipocompdet I, estado C(1)) 

		Insert Into Notas(idtipocomp, idb, idnota, estado); 
		Values (tnIdTipoComp, tnIdB, tnIdMov, tcEstado) 

		If This.IsOk
			loResNotas        				= This.Global.GetResource()
			loResNotas.ReqFormats 			= 'TS.ATT'
			loResNotas.DefaultTableType 	= 'C'
			loResNotas.AddCursor('Notas') 
			lcXmlRet = loResNotas.Save() 
		EndIf

		If Used( "Notas" )
			USE in Notas 
		EndIf

		loResNotas 	= Null 

		Return Iif(This.IsOk,lcXmlRet,Null)
	EndFunc

	*===================================================================
	Function GenerarXMLNotasDebito()
	*===================================================================
		Local lcXml
		lcXml = ""
		With This.Global.GetResource()
			.AddCursor( "NotasDebitoXML" )
			lcXml = .Save()
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			EndIf
		EndWith
		If Used( "NotasDebitoXML" )
			Use in "NotasDebitoXML"
		EndIf

*!*		Retornar el XML con todas las Notas de Debito generadas
		Return Iif(This.IsOk, lcXml, '')
	EndFunc

	*===================================================================
	Function GenerarCursorRangosBP(lnIdEmpresa)
	*===================================================================	
		This.InvocarOtraApp( This.Res, "MNO", "Empresa", "LeerRangosBP", lnIdEmpresa)
		Return This.IsOk
	Endfunc
		
	*===================================================================
	Function GenerarCursorImpuestos(lcPais)
	*===================================================================	
		Local lcXmlImp
		
		If Used("Impuestos")
			USE IN Impuestos
		EndIf

		*Si no existe el cursor, crearlo
 		Create Cursor Impuestos(IdImpTipo I, Impuesto C(50), MontoMin N(15,3), Comparacion C(1), CuentaContable C(30), ;
 					TipoComparacion C(2), ArtProvCli C(1), DestinoImputacion C(1))
		** El Default en DestinoImputacion es porque no está el campo en la tabla mnidimpuestos
		lcXmlImp = This.InvocarOtraApp( , "MNI", "Impuestos", "ListarPercepxPais", lcPais)
		If This.IsOk
			With This.Global.GetResource()
				.DefaultTableType = "C"
				.Load(lcXmlImp)
			Endwith
		EndIf
		If Used("Impuestos")
			Select * From Impuestos Where InList(ArtProvCli,"P","N") into cursor Impuestos readwrite
			Index On IdImpTipo tag Ppal
*!* ERB 23/07/03 se agregó el campo en la table de MNI y en el SP
*!*				** Agregado para Comision FAENA porque no está el campo en mnidimpuestos
*!*				Replace all Impuestos.DestinoImputacion with 'A'
*!*				Seek CONCEPTO_COMISION_FAENA
*!*				If Found()
*!*					Replace Impuestos.DestinoImputacion with 'C'
*!*				EndIf
*!*				** Agregado para Estambillado Yerba Mate no está el campo en mnidimpuestos
*!*				Seek CONCEPTO_YERBAMATE
*!*				If Found()
*!*					Replace Impuestos.DestinoImputacion with 'C'
*!*				EndIf
		EndIf

		lcXmlImp = Null
		
		Return This.IsOk
	EndFunc

	*===================================================================
	Function GenerarCursorImpuestosClientes(lcPais)
	*===================================================================	
		Local lcXmlImp
		
		If Used("Impuestos")
			USE IN Impuestos
		EndIf

		*Si no existe el cursor, crearlo
 		Create Cursor Impuestos(IdImpTipo I, Impuesto C(50), MontoMin N(15,3), Comparacion C(1), CuentaContable C(30), ;
 					TipoComparacion C(2), ArtProvCli C(1), DestinoImputacion C(1))
		** El Default en DestinoImputacion es porque no está el campo en la tabla mnidimpuestos
		lcXmlImp = This.InvocarOtraApp( , "MNI", "Impuestos", "ListarPercepxPais", lcPais)
		If This.IsOk
			With This.Global.GetResource()
				.DefaultTableType = "C"
				.Load(lcXmlImp)
			Endwith
		EndIf
		If Used("Impuestos")
			Select * From Impuestos Where InList(ArtProvCli,"C","N") into cursor Impuestos readwrite
			Index On IdImpTipo tag Ppal
		EndIf

		lcXmlImp = Null
		
		Return This.IsOk
	EndFunc
	
	*=================================================================
	Function Es_Impuesto(lnIdConcepto)
	*=================================================================
		Local llesimpuesto
		If Used("Impuestos")
			Select Impuestos
			Seek lnIdConcepto
			llesimpuesto = Found()
		Else
			llesimpuesto = .F.
		EndIf
		Return llesimpuesto
	EndFunc

	*=================================================================
	Function Es_Percepcion(lnIdConcepto)
	*=================================================================
		Local llesimpuesto	
		If Used("ImpItem")
			Select ImpItem
			Seek lnIdConcepto
			llesimpuesto = Found()
		Else
			llesimpuesto = .F.
		EndIf
		Return llesimpuesto
	EndFunc

	*===================================================================	
	Function GenerarCursorDescuentosOC()
	*===================================================================
		Local lcXmlDescOC
		
		If Used("Descuentos")
			USE In Descuentos
		EndIf
		
		Create Cursor Descuentos(IdDescOC C(5), IdConcepto I, IdMotivo I, IdCuenta I, IdSubCuenta I, Devolver C(2))

		If This.IsOk
			lcXmlDescOC = This.InvocarOtraApp( , "COM", "Descuento", "ListarxAplicaCostoNeto")
		EndIf
		If This.IsOk
			With This.Global.GetResource()
				.DefaultTableType = "C"
				.Load(lcXmlDescOC)
			EndWith
		Endif

		Select Descuentos
		Index On IdConcepto tag Ppal

		lcXmlDescOC = Null
		
		Return This.IsOk
	EndFunc
	
	*===================================================================	
	Function ObtenerCC(lnIdb)
	*===================================================================
		Local loRes, lnCC
		
		loRes = This.Global.GetResource()
		
		If This.IsOk
			This.InvocarOtraApp( loRes, "MNL", "CC", "LeerxIdb", lnIdb)
		EndIf

		If This.IsOk
			With loRes.GetRs("CC")
				If .RecordCount > 0
					lnCC = .Fields("CC").Value
				Else
					This.Err.SetNew( 102, "No se puede obtener el CC" )
				Endif
			EndWith
		EndIf

		loRes = Null
		
		Return Iif(This.IsOk, lnCC, null)
	EndFunc

	*===================================================================	
	Function ObtenerAdminReg(lnIdEmpresa, lnIdRegion)
	*===================================================================
		Local loRes, lnIdbAdm

		loRes = This.Global.GetResource()

		If This.IsOk
			This.InvocarOtraApp( loRes, "MNL", "CC", "LeerAdminReg", lnIdEmpresa, lnIdRegion)
		EndIf
		
		If This.IsOk
			With loRes.GetRs("CC")
				If .RecordCount > 0
					lnIdbAdm = .Fields("Idb").Value
				Else
					This.Err.SetNew( 103, "No se puede obtener el CC de Administración" )
				Endif
			EndWith
		EndIf

		loRes = Null
		
		Return Iif(This.IsOk, lnIdbAdm, null)
	EndFunc

	*===================================================================	
	Function ObtenerFhImpContable(lnIdbAdm)
	*===================================================================
		Local loRes, ldFhImpContable
		loRes = This.Global.GetResource()

		If This.IsOk
			This.InvocarOtraApp( loRes, "CIE", "FechaContable", "Leer", lnIdbAdm, TIPOCOMP_BOLETOPAGO)
		EndIf
		
		If This.IsOk
			With loRes.GetRs("FechaContable")
				If .RecordCount > 0
					ldFhImpContable = .Fields("Fecha").Value
				Else
					This.Err.SetNew( 104, "El Centro de Costos de Administración no tiene la fecha de cierre cargada." )
				Endif
			EndWith
		EndIf
		
		If This.IsOK
			* Andy corrección incidente 15/10/03 *
			* ldFhImpContable = Ttod(ldFhImpContable) + Iif( Dow(ldFhImpContable, 1) = 7, 2, 1)			
			ldFhImpContable = Ttod(ldFhImpContable) + 1
		EndIf
		
		loRes = Null
		
		Return Iif(This.IsOk, ldFhImpContable, null)
	EndFunc


	*===================================================================
	Function GenerarCursorConceptoFijo(lnIdb, llTodos)
	*===================================================================	
	LOCAL lnOrden
	
		If Used("ConceptoFijo")
			USE IN ConceptoFijo
		EndIf
	
		Create Cursor ConceptoFijo(FijoVar C(1), Tipo C(1), Orden I, IdConcepto I, Descrip C(50), NomCampo C(30))

		Insert into ConceptoFijo Values('F', 'C',  10, 10, 	'Costo Fact. sin Impuestos', 	'CFactsimpImp'	)
		Insert into ConceptoFijo Values('F', 'I',  20, 20, 	'I.V.A.',					 	'IvaImp'		)	
		Insert into ConceptoFijo Values('F', 'I',  30, 30, 	'Imp. Internos',				'ImpIntImp'		)
		Insert into ConceptoFijo Values('F', 'T', 999, 50, 	'Total', 						'TotalImp'		)	

		If This.IsOk
			This.GenerarCursorPercepciones(lnIdb)
		EndIf
		
		If This.IsOk
			Select ImpItem
			Go Top
*			If llTodos
			lnOrden = 40
			Scan for IdConcepto = 0
				Insert into ConceptoFijo Values('V', 'I', lnOrden, ImpItem.IdImpTipo, ImpItem.Descrip, Space(0))					
				lnOrden = lnOrden + 10
			EndScan
*			Else
*				If Not Eof()
*					Insert into ConceptoFijo Values('V', 'I', 40, ImpItem.IdImpTipo, ImpItem.Descrip, Space(0))
*				EndIf
*			EndIf
		EndIf
		
		If Used("ImpItem")
			USE IN ImpItem
		EndIf

		Return This.IsOk
	EndFunc
	
	*===================================================================
	Function GenerarCursorPercepciones(lnIdb)
	*===================================================================	
		Local lcresult, lnIdOrden, lcXml
		LOCAL loConcepProv as Object

		If Used("ImpItem")
			USE IN ImpItem
		EndIf

		Create Cursor ImpItem(IdImpTipo I, Descrip C(50), Estado C(1), IdPais C(3), IdConcepto I)
		
		* Obtiene el IdOrden de la Provincia a la que pertenece el Idb

		lcresult = This.InvocarOtraApp( , "MNL", "CC", "LeerxIdbPosGeo", lnIdb)
		
		If This.IsOk
			lnIdOrden  = Int(Val(Substr(lcresult,2)))
			loConcepProv = This.CrearNuevaEnt("ConcepProv")
		EndIf
	
		
		*--Seba 29/11/2004
		*--Detectado por Event-log
		IF This.IsOk
	
			lcXml = loConcepProv.ListarxIdOrden(lnIdOrden) 
			If Not loConcepProv.isok
				This.Err.SetFrom(loConcepProv.Err,loConcepProv.Err.Value)
			Endif

		Endif	

*			lcXml = This.InvocarOtraApp( ,"MNI" , "ImpItem", "ListarxIdOrden", lnIdOrden)

	
		If This.IsOk
			With This.Global.GetResource()
				.DefaultTableType = "C"
				.Load(lcXml)
			EndWith
			Index On IdImpTipo tag Ppal
		EndIf
		
		lcXml = Null
		
		Return This.IsOk
	EndFunc
	


	*===================================================================
	Function GenerarCursorConceptoFijoArt(lnIdb, lnIdP)
	*===================================================================	
		If Used("ConceptoFijoArt")
			USE IN ConceptoFijoArt
		EndIf
				
		Create Cursor ConceptoFijoArt(EsVisible C(1), Formula C(1), Unitario C(1), FijoVar C(1), Tipo C(1), Orden I, IdConcepto I, Descrip C(50), NomCampo C(100), Porcentaje C(100))

		Insert into ConceptoFijoArt Values('S', 'S', 'S', 'F', 'C',  10, 110,	'C. Bruto Unitario',		'Iif(Cantidad = 0, Ntom(0), CBrutoImp/Cantidad)', 'NtoM(0)')
		Insert into ConceptoFijoArt Values('S', 'N', 'N', 'F', 'C',  20,  60,	'C. Bruto',					'CBrutoImp', 'NtoM(0)')
		Insert into ConceptoFijoArt Values('S', 'S', 'S', 'F', 'C',  30,  70,	'C. Precio Uni s/Imp',		'Iif(Cantidad = 0, Ntom(0), (CPrecioImp - ImpIntImp - IvaExentoImp)/Cantidad)', 'NtoM(0)')
		Insert into ConceptoFijoArt Values('S', 'S', 'N', 'F', 'C',  40,  40,	'C. Precio s/Imp',			'CPrecioImp - ImpIntImp - IvaExentoImp', 'NtoM(0)')
		Insert into ConceptoFijoArt Values('S', 'S', 'S', 'F', 'C',  43,  70,	'C. Facturado Uni s/Imp',	'Iif(Cantidad = 0, Ntom(0), CFactSimpImp/Cantidad)', 'NtoM(0)')
		Insert into ConceptoFijoArt Values('S', 'N', 'N', 'F', 'C',  46 , 10,	'C. Facturado s/Imp', 		'CFactSimpImp', 'NtoM(0)')
		Insert into ConceptoFijoArt Values('S', 'S', 'S', 'F', 'C',  50,  70,	'C. Precio Uni',			'Iif(Cantidad = 0, Ntom(0), CPrecioImp/Cantidad)', 'NtoM(0)')
		Insert into ConceptoFijoArt Values('S', 'N', 'N', 'F', 'C',  60,  40,	'C. Precio',				'CPrecioImp', 'NtoM(0)')
		Insert into ConceptoFijoArt Values('S', 'N', 'N', 'F', 'I',  70,  20,	'I.V.A.',					'IvaImp', 'iif(CFactSimpImp = 0, Ntom(0), Round((IvaImp * 100)/CFactSimpImp,1))')	
		Insert into ConceptoFijoArt Values('S', 'N', 'N', 'F', 'I',  80,  30,	'Imp. Internos',			'ImpIntImp', 'iif(CFactSimpImp = 0, Ntom(0), (ImpIntImp * 100)/CFactSimpImp)')
		Insert into ConceptoFijoArt Values('S', 'N', 'N', 'F', 'I',  90,  80,	'Recargo Financiero',		'RecFinImp', 'iif(CBrutoImp = 0, Ntom(0), (RecFinImp * 100)/CBrutoImp)')
		Insert into ConceptoFijoArt Values('S', 'N', 'N', 'F', 'D', 100,  90,	'Descuento de Caja', 		'DtoCajaImp', 'NtoM(0)')	
		Insert into ConceptoFijoArt Values('S', 'N', 'N', 'F', 'I', 110, 100,	'Otros Gastos', 			'OtrosGastosImp', 'NtoM(0)')	
		Insert into ConceptoFijoArt Values('N', 'N', 'N', 'F', 'T',   0,  50,	Space(0), 					'TotalImp', 'NtoM(0)')			

		Return This.IsOk
	EndFunc
	
	*===================================================================
	Function i_TraerConceptoFijo(lnIdb, llTodos)
	*===================================================================
		Local lcXml
		If This.GenerarCursorConceptoFijo(lnIdb, llTodos)
			With This.Global.GetResource()
				.AddCursor("ConceptoFijo")
				.ReqFormats = "TS.ATT"		
				lcXml = .Save("ConceptoFijo")
			EndWith
		EndIf
		
		If Used("ConceptoFijo")
			USE IN ConceptoFijo
		EndIf
	
		Return Iif(This.IsOk,lcXml,null)
	EndFunc

	*===================================================================
	Function i_TraerConceptoFijoArt(lnIdb, lnIdP)
	*===================================================================
		Local lcXml

		If This.GenerarCursorConceptoFijoArt(lnIdb, lnIdP)
			With This.Global.GetResource()
				.AddCursor("ConceptoFijoArt")		
				.ReqFormats = "TS.ATT"						
				lcXml = .Save("ConceptoFijoArt")
			EndWith
		Endif

		If Used("ConceptoFijoArt")
			USE IN ConceptoFijoArt
		EndIf

		Return Iif(This.IsOk,lcXml,null)
	EndFunc


	*===================================================================
	Function Tolerancia(lnImporte, lnDif)
	*===================================================================
		Local loRsRangosBP as adodb.Recordset
		Local lnTolerancia
				
		* Traer recordset de Tolerancias.
		loRsRangosBP = This.Res.GetRs("RangosBP")
		* Posicionarse en registro que corresponda
		* MontoDesde, Tolerancia

		lnTolerancia = 0
		If loRsRangosBP.RecordCount >0
			loRsRangosbp.Sort = "MontoDesde ASC"
			loRsRangosBP.MoveFirst
			DO while Not loRsRangosBP.EOF and loRsRangosBP.Fields("MontoDesde").Value <= lnImporte
				* Guardo la tolerancia del último Monto desde menor al importe.
				lnTolerancia = loRsRangosBp.Fields("Tolerancia").Value
				loRsRangosBP.MoveNext
			EndDo
		endif		

		loRsRangosBP = null
		* Validar Tolerancia
		Return (lnDif < lnTolerancia)
	EndFunc


	*===================================================================
	Function NoAplicaPercep(lnIdConcepto , lnFactSimpImp, lnImpConcepto)
	*===================================================================
		Local lnMinimo, lnImporte, llAplica 
		Local lcTipoComparacion, lcComparacion 
 				
		If Isnull(Impuestos.MontoMin) 
			lnMinimo = 0 
		Else
			lnMinimo = Impuestos.MontoMin 
		EndIf

		If Isnull(Impuestos.Comparacion) Or Empty(Impuestos.Comparacion) 
			lcComparacion = "B" 
		Else
			lcComparacion = Alltrim(Impuestos.Comparacion) 
		EndIf

		If Isnull(Impuestos.TipoComparacion) Or Empty(Impuestos.TipoComparacion) 
			lcTipoComparacion = ">" 
		Else
			lcTipoComparacion = Alltrim(Impuestos.TipoComparacion) 
		EndIf

		DO Case 
			Case lcComparacion == 'B' && Se trata del minimo de la base no imponible 
				lnImporte = lnFactSimpImp
			Case lcComparacion == 'I' && Se trata del minimo de la percepcion 
				lnImporte = lnImpConcepto
			Otherwise
				lnImporte = 0
		EndCase

		DO Case 
			Case lcTipoComparacion == ">="
				 llAplica = (lnImporte >= lnMinimo )
			Case lcTipoComparacion == ">"
				 llAplica = (lnImporte >  lnMinimo )
			Otherwise
				 llAplica = .T. 
		EndCase
		
		Return (Not llAplica)
	EndFunc
	

	*===================================================================		
	Function i_TraerValorizacionTotal(lnIdb, lnIdMov, lcFijo, lcVar, lcFijoArt, lcVarArt)
	*===================================================================		
		Return TraerValorizacionTotal(lnIdb, lnIdMov, @lcFijo, @lcVar, @lcFijoArt, @lcVarArt)
	EndFunc

	*===================================================================		
	Function TraerValorizacionTotal(lnIdb, lnIdMov, lcFijo, lcVar, lcFijoArt, lcVarArt)
	*===================================================================		
		With This.CrearSubent(This.NomSubEnt[2])
			.TraerValorizacion(This.IdTipoComp, lnIdb, lnIdMov, @lcFijo, @lcVar, @lcFijoArt, @lcVarArt)
			If Not .IsOk
				This.Err.SetFrom( .Err )
			EndIf
		EndWith
		Return This.IsOk
	EndFunc


	*===================================================================
	Function ActualizarReal(lnIdb, lnIdMov)	
	*===================================================================	
		This.PrepararSubEnt()
		If This.IsOK
			With This.SubEnt[2]
				If Not .EliminarReal(This.IdTipoComp, lnIdb, lnIdMov)
					This.Err.SetFrom( .Err, .Err.Value)
				EndIf
				.InsertarReal("InsertarReal")
				If Not .IsOk
					This.Err.SetFrom( .Err, .Err.Value)
				EndIf
			EndWith
		Endif

		Return Iif(This.IsOk, '', Null)
	Endfunc

	*===================================================================
	Function LimpiarActualizar(lnIdTemp)
	*===================================================================	
		This.IdTemp = lnIdTemp
		This.PrepararSubEnt()
		If This.IsOK
			With This.SubEnt[2]
				.EliminarTmpSubEnt()
				If Not .IsOk
					This.Err.SetFrom( .Err, .Err.Value)
				EndIf
			EndWith
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc

	*===================================================================
	Function AscDet( lnNroAsc, lnIdb, lcAsc, lcDH, lnImporte, lnIdcuenta, lnIdSubcuenta, lnSubCuenta1, lnSubCuenta2, lnSubCuenta3, lnSubCuenta4 )
	*===================================================================
		If lnImporte > 0
			Select AscAsientosDet
			Append Blank
			Replace IdTipoComp	with AscAsientos.IdTipoComp,;
					IdbComp		with AscAsientos.IdbComp,;
					IdMov		with AscAsientos.IdMov,;
					NroAsiento with lnNroAsc, Idb with lnIdb, Asiento with lcAsc, ;	
					DH with lcDH, Importe with lnImporte, ; 
					IdCuenta 	with Iif(Empty(lnIdCuenta),		0, lnIdCuenta),;
					IdSubCuenta with Iif(Empty(lnIdSubCuenta),	0, lnIdSubCuenta),;
					SubCuenta1 	with Iif(Empty(lnSubCuenta1), 	0, lnSubCuenta1),;
					SubCuenta2 	with Iif(Empty(lnSubCuenta2), 	0, lnSubCuenta2),;
					SubCuenta3 	with Iif(Empty(lnSubCuenta3), 	0, lnSubCuenta3),;
					SubCuenta4 	with Iif(Empty(lnSubCuenta4), 	0, lnSubCuenta4)
		EndIf
		Return This.IsOk
	EndFunc

	*===================================================================
	Function AscDetSAP( lnNroAsc, lnNroLinea, lnClaveCont, lnIdb, lcAsc, lnIdcuenta, lnIdCuentaSAP, lcSector, lcSeccion, lnIdSubCuenta, lcDH, lnImporte, lcTexto, lcCeCo, lcCeBe, lcAsignacion, lcIdentImp, lcBaseImponible, lcCuentaSAP, lcCME, lcTipoCtaSAP,lnDatIVa)
	*===================================================================
		*If lnImporte > 0
		If lnImporte + lnDatIVA > 0
			Select AscAsientoDet
			Append Blank
			Replace ;
					NroAsiento 		with lnNroAsc, ;
					NroLinea 		with lnNroLinea, ; 					
					ClaveCont 		with lnClaveCont, ;					
					Idb 			with lnIdb, ; 					
					Asiento 		with lcAsc, ;						
					IdCuenta 		with lnIdCuenta, ;					
					IdCuentaSAP 	with lnIdCuentaSAP, ;	
					Sector 			with lcSector, ;					
					Seccion 		with lcSeccion, ;					
					IdSubCuenta 	with lnIdSubCuenta, ;
					DH 				with lcDH, ;
					Importe 		with lnImporte, ; 					
					Texto			with lcTexto, ;				
					CeCo			with lcCeCo, ;					
					CeBe			with lcCeBe, ;					
					Asignacion		with lcAsignacion, ; 	
					IdentImp		with lcIdentImp, ;
					BaseImponible	with lcBaseImponible, ;
					CuentaSAP		with lcCuentaSAP, ;	  	
					TipoCtaSAP		with lcTipoCtaSAP, ;
					CME				WITH lcCME,	;		
					DatIVA			with lnDatIVa 
		EndIf
		Return This.IsOk
	EndFunc

	*===================================================================
	Function AscCab( lnNroAsc, lnIdb, lnIdTipoCompDet, lnIdEmpresa, ldFhImpContable )
	*===================================================================
		Select AscAsientos
		Append BLANK 
		Replace ;
			NroAsiento 		with lnNroAsc, ; 
			IdEmpresa 		with lnIdEmpresa, ;
			IdTipoCompDet 	with lnIdTipoCompDet, ;
			IdTipoComp 		with This.IdTipoComp, ;
			IdbComp 		with lnIdb , ;
			IdMov			with This.IdInterno, ;				
			Fecha 			with ldFhImpContable, ; 
			Modulo 			with 'FAC'

		Return This.IsOk			
	EndFunc

	*===================================================================
	Function AscCabSAP( lnNroAsc, ldFhDoc, lnIdb, lnIdTipoCompDet, ldFhImpContable, lcReferencia, lcTexto, lnCAI, lnMoneda, lnTipoCambio, ldFhConversion)
	*===================================================================
		Select AscAsientoCab
		Append BLANK 
		Replace ;
			NroAsiento 		with lnNroAsc, ; 
			FhDoc			with ldFhDoc, ; 			
			Modulo 			with 'FAC',;
			IdbComp 		with lnIdb , ;
			IdTipoComp 		with This.IdTipoComp, ;			
			IdTipoCompDet 	with lnIdTipoCompDet, ;
			IdMov			with This.IdInterno, ;				
			FhImpCont		with ldFhImpContable, ; 						
			Referencia		with lcReferencia, ;				
			Texto			with lcTexto, ;				
			CAI				with lnCAI, ;				
			Moneda			with lnMoneda, ;				
			TipoCambio		with lnTipoCambio, ;				
			FhConversion	with ldFhConversion
			
		Return This.IsOk			
	EndFunc

	*===================================================================
	Function AscCabDetComSAP( lnNroAsc, lnNroLinea, lcCondPag, lcBloqueoPag, lcViaPago, ldFhValor, lcIdentRet, ldFhBaseVto, lcCalcImp)
	*===================================================================
		Select AscAsientoDetCom
		Append BLANK 
		Replace ;
			NroAsiento 		with lnNroAsc, ; 
			NroLinea		with lnNroLinea, ;		
			CondPag			with lcCondPag, ;			
			BloqueoPag		with lcBloqueoPag, ;			
			ViaPago			with lcViaPago, ;			
			FhValor			with ldFhValor, ;					
			IdentRet		WITH lcIdentRet, ;
			FhBaseVto		with ldFhBaseVto, ;
			CalcImp			with lcCalcImp

		Return This.IsOk			
	ENDFUNC

	*===================================================================
	Function AscCabDetCliSAP( lnNroAsc, lcNomCli, lcLocCli, lcPaisCli, lcTipoDoc, lcNroDoc, lcTipoImp)
	*===================================================================
		Select AscAsientoDetCli
		Append BLANK 
		Replace ;
			NroAsiento 		with lnNroAsc, ; 
			NomCli			with lcNomCli, ;
			LocCli			with lcLocCli, ;			
			PaisCli			with lcPaisCli, ;			
			TipoDoc			with lcTipoDoc, ;			
			NroDoc			with lcNroDoc, ;			
			TipoImp			with lcTipoImp			
			
		Return This.IsOk			
	ENDFUNC
		
	*===================================================================
	Function TraerDatosCAI( tnIdB, tnIdTipoComp, tnIdTipoCompDet, tdFgGeneracion, tnCai, tdFhHasta, tcEmision )
	*===================================================================
		Local lnCategIVA, loRes
		Local loRsCAI as ADODB.RecordSet

		* Crear un res local para manipular el recordset del CAI
		loRes = This.Global.GetResource()

		* Obtener el NroCAI y la Fecha de Vto del CAI.
		This.InvocarOtraAPP( loRes, "MNL", "CCImp", "LeerCAIVigente", tnIdB, tnIdTipoComp, tnIdTipoCompDet, tdFgGeneracion )

		If This.IsOk
			loRsCAI = loRes.GetRs( "CCImpCAI" )
			loRsCAI.Filter = "TipoCai = 'A'"
			Do Case
				Case loRsCAI.RecordCount = 0
					This.Err.SetNew( 105, "No hay una fecha de CAI vigente." )
				Case loRsCAI.RecordCount > 1
					This.Err.SetNew( 106, "No puede haber mas de una fecha de CAI vigentes." )
				Case loRsCAI.RecordCount = 1
					tnCai		= loRsCAI.Fields( "Cai" ).Value
					tdFhHasta	= loRsCAI.Fields( "FhHasta" ).Value
					tcEmision	= loRsCAI.Fields( "TipoCai" ).Value
					DO case
						Case Empty( tnCai )
							This.Err.SetNew( 107, "El número CAI no puede estar en blanco." )
						Case Empty( tdFhHasta )
							This.Err.SetNew( 108, "La fecha CAI no puede estar en blanco." )
					EndCase
			EndCase
			loRsCAI.Filter = ""			
		EndIf
		
		* Liberar el objeto RecordSet de la memoria.
		loRsCAI = Null
		loRes = Null
		
		Return This.IsOk
	Endfunc

	*===================================================================	
	Function ObtenerPrefijoLegal(lnIdEmpresa, lnIdTipoCompDet, lnIdbAdm)
	*===================================================================	
	
		Local lnPreNumerado , lnPrefijo 
		
		lnPreNumerado = This.PreNumerado(lnIdempresa, lnIdTipoCompDet )
		
		If this.IsOk
			If lnPreNumerado = FMAIMPRESION_NUMERADOS then
				*-- Graba con 0 la num. legal y el prefijo
				lnPrefijo = 0
			Else
				*-- Busco el prefijo legal en MNL y lo guardo como prefijo
				lnPrefijo = This.ObtenerPrefijoInterno( lnIdbAdm )
			EndIf			
		EndIf
		
		Return Iif(This.IsOk, lnPrefijo, Null)

	EndFunc
	*===================================================================
	Function PreNumerado(lnidempresa, lnIdTipoCompDet)
	*===================================================================
		Local lnIdFmaImpresion, loRes
		Local lcPais
		
		lcPais = "ARG"

		loRes = This.Global.GetResource()
		This.InvocarOtraAPP( loRes, "MNO", "Empresa", "LeerImpresion", lcPais, lnidempresa, lnIdTipoCompDet)
		If This.IsOk
			With loRes.GetRs("Impresion")
				If .RecordCount > 0
					lnIdFmaImpresion = .Fields("IdFmaImpresion").Value
				Else
					This.Err.SetNew( 109, "No se pudo leer la forma de impresión" )
				Endif
			Endwith
		Endif
		loRes = Null

		Return Iif(This.IsOk, lnIdFmaImpresion, Null)
	Endfunc

	*===================================================================	
	Function ObtenerPrefijoInterno(lnIdb)
	*===================================================================
		Local lnPrefijoInterno, loRes 
		
		loRes = This.Global.GetResource()
		
		If This.IsOk
			This.InvocarOtraApp( loRes, "MNL", "CC", "LeerPrefijo", lnIdb)
		EndIf
		
		If This.IsOk
			With loRes.GetRs("CC")
				If .RecordCount > 0
					lnPrefijoInterno = .Fields("PrefInterno").Value
				Else
					This.Err.SetNew( 110 , "No se pudo leer el prefijo interno" )
				Endif
			EndWith
		EndIf
		
		loRes = Null
		
		Return Iif(This.IsOk, lnPrefijoInterno, null)
	EndFunc
	
	*===================================================================	
	Function ObtenerIva()
	*===================================================================
		Local lnValor
		
		lnValor = 0
		With This.CrearNuevaEnt("ParametrosImp")
			lnValor = VAL(.ObtenerIva()) 
			If NOT .IsOk
				This.Err.Setfrom( .err, .err.value )
			EndIf
		EndWith
		
		Return Iif(This.IsOk, lnValor , Null)
	EndFunc

	*===================================================================	
	Function ObtenerIvaCompras(lnIdImp, lnPorcIVA)
	*===================================================================
		Local lcValor
		
		With This.CrearNuevaEnt("ParametrosImp")
			lcValor = .ObtenerIvaCompras() 
			If .IsOk
				lnIdImp = VAL(SUBSTR(lcValor,1,2))
				lnPorcIVA = VAL(SUBSTR(lcValor,3,4))/100
			else
				This.Err.Setfrom( .err, .err.value )
			EndIf
		EndWith
		
		Return Iif(This.IsOk, '', Null)
	EndFunc

	*===================================================================
	Function ObtenerNumeroLegal(lnidb, lnIdTipoCompDetN, llPrenum, lnCantidad) 
	*===================================================================
		Local lnidnro
		With This.crearnuevaent('ContadorLegal')
			If Not .IsOk
				This.Err.setfrom( .Err, .Err.Value)
			Else
				If llPrenum
					*-- Obtiene Nro de FACdContadoresLegal
					lnidnro = .ObtenerNroPrenum(lnidb, lnIdTipoCompDetN, lnCantidad) 
				else
					lnidnro = .ObtenerNro(lnidb, lnIdTipoCompDetN, lnCantidad) 
				EndIf
				If Not .IsOk
					This.Err.SetFrom( .Err, .Err.Value)
				EndIf
			Endif
		Endwith

		Return Iif(This.IsOk, Int(lnidnro), 0)
	ENDFUNC
	
	*===================================================================
	Function ObtenerNumeroLegalLetra(lnidb, lcLetra, llPrenum, lnCantidad) 
	*--------------------------------------------------------------------
	*-- Diego Piña: Se hizo esta función porque se necesita para la impresión de docs pre numerados buscar el nro legal
	*-- a través de la letra y no por tipocompdet. Este cambio es porque las "facturas A" serán la letra D y las "FactB" 
	*-- la letra E y lo que estaba hecho al día de hoy une si es tipocompdet 47, 146 o 149 busca el contador de letra A
	*===================================================================
		Local lnidnro
		With This.crearnuevaent('ContadorLegal')
			If Not .IsOk
				This.Err.setfrom( .Err, .Err.Value)
			Else
				If llPrenum
					lnidnro = .ObtenerNroPrenumLetra(lnidb, lcLetra, lnCantidad) 
*!*					else
*!*						lnidnro = .ObtenerNro(lnidb, lnIdTipoCompDetN, lnCantidad) 
				EndIf
				If Not .IsOk
					This.Err.SetFrom( .Err, .Err.Value)
				EndIf
			Endif
		Endwith

		Return Iif(This.IsOk, Int(lnidnro), 0)
	ENDFUNC

	*===================================================================	
	Function TraerValorConvActualMoneda(lnIdMoneda) 
	*===================================================================
		Local lnValorConv
		Local lcXmlStruct
		Local lcXmlMoneda
		Local myres
		Local ldFechaSvr 

		ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))

		lcXmlMoneda = This.InvocarOtraApp( , "BOF", "Valoracion", "ListarVigenteXFecha", ldFechaSvr ) 

		If This.IsOk
			lcXmlStruct = "IdMoneda I, ValorConv Y"
			myres = this.global.getresource()
			myres.SetTableDef( 0, , ,"Valoracion", lcXmlStruct)
			myres.defaulttabletype = 'C'
			myres.reqformats = 'TS.ATT'
			myres.Load(lcXmlMoneda)
			Index On IdMoneda tag Ppal
		EndIf

		If Used("Valoracion") and Reccount("Valoracion")> 0 then
			Select Valoracion
			Locate for IdMoneda = lnIdMoneda 
			If Found()
				lnValorConv = ValorConv 
			Else
				This.Err.SetNew( 232, "No está cargado el valor de conversión para la moneda" )
			EndIf
		Else
			This.Err.SetNew( 233, "No se pudieron leer las cotizaciones de las monedas en BOF" )
		Endif
		
		If Used("Valoracion")
			USE in Valoracion
		EndIf

		lcXmlMoneda 	= null
		myres			= null
			
		Return Iif(This.IsOk, lnValorConv, null)
	EndFunc

	*===================================================================
	Function CopiarDatosTotal(loRes, lcFijo, lcVar)
	*===================================================================
		With This.CrearSubEnt("NotaTotal")
			.CopiarDatos(loRes, lcFijo, lcVar, 1, .F.)
			If Not .isok
				This.err.SetFrom(.err, .err.Value)
			Endif
		EndWith
		Return This.IsOk
	Endfunc

EndDefine
