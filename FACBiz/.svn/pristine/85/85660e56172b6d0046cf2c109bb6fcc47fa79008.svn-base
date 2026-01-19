* BizNdNcEmp.Prg
* Clase Hija para manejo de una SubEntidad
* Consulta Nota de Débito / Nota de Crédito Emp,Prov,Pro-Forma

#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
Define Class BizNdNcEmp As biznota
**************************************************************************************

	Protected ResMNA as cRes && res para MNA -- Jhon Valer - Mantis:32511 - 03/01/2020
	Protected ResCuenta as cRes && res para  -- Jhon Valer - 
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	nomentidad	= "FACNdNcEmp"
	*	IdTipoComp 	= 38
	prefijosp	= "FACNdNcEmp_"

	Protected IdPais
	IdPais = ""

	GeneraAsiento 		= .T.
	GeneraCtaCte 		= .T.
	lnLongPrefijo = 5

	* Modificado por Daniel Lacunza 18/04/2006
	* El número legal se va a generar desde SAP
	* ===========================================
	*NumeracionLegal 	= .T.
	NumeracionLegal 	= .F.
	* ===========================================
	
	Protected IdTipoCompDet
	IdTipoCompDet = 0
	Protected Prefijo
	Prefijo = 0
	Protected NroCai
	NroCai = 0
	Protected FhVtoCai
	FhVtoCai = {}
	Protected Emision
	Emision = ""
	Protected Idp
	Idp = 0
	Protected Division
	Division = 0
	Protected HayProforma
	HayProforma = .F.

	*===================================================================
	Function insertarnulo(lnidb,lnultnro,lntipocomp,lntipocompdet,lncantidad,lnidempresa,lnidregion)
	*===================================================================
		Local loRs As adodb.recordset
		Local loRsCC As adodb.recordset
		Local lnIdFac , lnPrefijo, a
		Local lok
		
		
		lok = This.Nuevo()  && Devuelve la entidad en blanco (estruc.vacia)
		This.IdTipoComp = lntipocomp

		If lok
			This.InvocarOtraAPP( This.Res , "MNL", "CC", "LeerPrefijo", lnidb)
			If This.IsOk
				loRsCC		= This.Res.GetRs('CC')
				If loRsCC.RecordCount > 0
					lnPrefijo	= loRsCC.Fields("PrefInterno").Value
				Else 
					This.Err.SetNew( 210, 'No se pudo leer el prefijo')
				EndIf
			Else
				This.Err.SetNew( 210, 'No se pudo leer el prefijo')
			Endif

			loRs = This.Res.GetRs(This.nomentidad)
			loRs.Fields("IdtipoComp").Value = lntipocomp
			loRs.Fields("Idb").Value = lnidb
			loRs.Fields("IdEmpresa").Value  = lnidempresa
			loRs.Fields("IdRegion").Value = lnidregion
			loRs.Fields("IdTipoCompDet").Value = lntipocompdet
			loRs.Fields("FhImpContable").Value = loRs.Fields("FhGeneracion").Value
			loRs.Fields("Idp").Value = 0
			loRs.Fields("Division").Value = 0
			loRs.Fields("IdMotivo").Value = 0
			loRs.Fields("IdCuenta").Value = 0
			loRs.Fields("Emision").Value = 'M'
			loRs.Fields("Estado").Value = 'A'		&&Anulado
			loRs.Fields("Prefijo").Value = lnPrefijo

			For a = 1 To lncantidad		&& Cantidad de numeros a avanzar
				This.ObtenerIdInterno()
				If This.IsOk
					loRs.Fields("IdNota").Value = This.IdInterno
					loRs.Fields("NroNota").Value = lnultnro + a
					This.procinsertar()
				Endif
				If Not This.IsOk
					Exit
				Endif
			Endfor
		EndIf
		
		loRs = Null
		loRsCC = Null
		
		Return This.IsOk
		
	Endfunc

	*===================================================================
	Function insertarreimp()
	*===================================================================
		If Not Used("Reimp")
			Create Cursor reimp(IdTipoComp i, idb i, idnota i, idtipocompr i, idbr i, idnotar i, ts c(24))
		Endif

		With This.Res.GetRs(This.NomTabla)
			If .RecordCount() > 0
				.MoveFirst
				Do While Not .Eof
					Select reimp
					Append Blank
					Replace idb 		With .Fields("idb").Value
					Replace IdTipoComp 	With .Fields("idtipocomp").Value
					Replace idnota	 	With .Fields("idnota").Value
					Replace idtipocompr	With Iif(Isnull(.Fields("idtipocompr").Value),0,.Fields("idtipocompr").Value)
					Replace idbr		With Iif(Isnull(.Fields("idbr").Value),0,.Fields("idbr").Value)
					Replace idnotar		With Iif(Isnull(.Fields("idnotar").Value),0,.Fields("idnotar").Value)
					Replace ts		 	With .Fields("TS").Value
					.MoveNext
				Enddo
				.MoveFirst
			Endif
		EndWith
		Return This.IsOk
	Endfunc


	*===================================================================
	Function generarxmlreimp(lcnombrecursor)
	*===================================================================
		Local lcxmlreimp

		With This.Global.GetResource()
			.addcursor("Reimp", lcnombrecursor)
			.reqformats = "TS.ATT"
			lcxmlreimp	= .Save(lcnombrecursor)
		Endwith
		Return Iif(This.IsOk, lcxmlreimp, Null)
	Endfunc


	*===================================================================
	Function i_LeerxPreNum(lcLetra,lnPrefijo,lnNroLegal)
	*===================================================================
		* Devuelve una entidad existente (UN registro) sin subentidades
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcLeer( "LeerxPreNum", lcLetra,lnPrefijo,lnNroLegal)
			Return This.Res.Save()
		EndIf 
		Return Null
	Endfunc


	*===================================================================
	Function i_reimpresioncomp(lnidtipocomp,lnidb,lnidnota,lcPais) 
	*===================================================================
		
		Local loRs As adodb.recordset
		Local loResRet As adodb.recordset
		Local lnidempresa, lnidregion
		Local lnIdbAdm, lnPrefijo, lnIdTipoCompDet, ldFhImpContable
		Local lcXmlCtaCte, lcXml 
		Local ldTs
		Local ldFechaSvr
		Local lnIdp, lnCategIVAProv
		Local lnIdTipoCompDetN
		Local lnNroCAI, ldFhVtoCAI, lcEmision
		Local lcEstado 
		Local lnIdTipoCompDetRet, lnIdbRet, lnIdMovRet, lcXmlRet 
		Local lnAsientoOrigen, lnAsientoDestino 
		Local lcResponsable, llMigracion 
		Local lcXmlLeerComp 
		Local loRes, lnIdNotaAux, lcResult 


		This.IdTipoComp = lnidtipocomp

		*-- tomo la fecha del server
		If This.IsOk 
			ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))
		EndIf

		*-- hago un leer completo
		If This.IsOk 
			lcXmlLeerComp = This.i_LeerCompleto(lnidb, lnidnota, lnidtipocomp) 
			If This.isok
				With This.Global.GetResource()
					.Defaulttabletype = "C"
					.Load(lcXmlLeerComp)
				EndWith
			EndIf
		EndIf

		If This.IsOk
			This.res.reset
		EndIf
		
		*-- hago un nuevo completo vacío 
		If This.IsOk
			This.NuevoCompletoVacio()
		EndIf

		*-- prepara datos y subentidades
		If This.IsOk
			This.PrepararSubEnt()
		Endif

		*-- Estado de documento generado por avance de numeración
		*-- NO SACAR esta validación de ACA, porque sino pincha el CargarCabecera()
		If Evaluate(This.NomTabla + '.Estado')  = 'A'
			This.Err.SetNew( 229, 'Este documento no se puede imprimir (estado A)') 
		EndIf 


		*-- cargo la cabecera 
		If This.IsOk
			This.CargarCabecera() 
		EndIf

		*-- obtengo y reemplazo idinterno 
		If This.isok And !Empty(This.CampoIdInterno)
			This.ObtenerIdInterno()
		Endif

		*-- copio datos de cursores a recordsets 
		If This.IsOk 
			This.CopiarCursorARecordSet('FACNotaFijo') 
			If This.IsOk 
				This.CopiarCursorARecordSet('FACNotaVar') 
				If This.IsOk 
					This.CopiarCursorARecordSet('NotaTotalIVA') 
					If This.IsOk 
						This.CopiarCursorARecordSet('NotaTotalSS') 
						If This.IsOk 
							This.CopiarCursorARecordSet('NotaMotivo') 
*!*							If This.IsOk
*!*								This.CopiarCursorARecordSet('NotaDoc') 
*!*							EndIf 
						EndIf 
					EndIf 
				EndIf 
			EndIf 
		EndIf 

		If This.IsOk
			*-- obtengo datos ....
			If Reccount(This.NomTabla) = 0
				This.Err.SetNew( 211, "No hay registros de cabecera para reimprimir")
			Else
				lnidempresa	 	= Evaluate(This.NomTabla + '.IdEmpresa') 
				lnidregion		= Evaluate(This.NomTabla + '.IdRegion') 
				lnIdp			= Evaluate(This.NomTabla + '.Idp') 
				lnIdTipoCompDet	= Evaluate(This.NomTabla + '.IdTipoCompDet') 
				lcEstado 		= Evaluate(This.NomTabla + '.Estado') 
				lcResponsable 	= Alltrim(Evaluate(This.NomTabla + '.Responsable')) 
				ldTs			= Evaluate(This.NomTabla + '.ts') 
			Endif
		Endif

		*-- verifico que no se haya reimpreso antes 
		If This.IsOk 
			If lcEstado = 'X' then 
				This.Err.SetNew( 226, 'Este documento ya ha sido reimpreso') 
			Else 
				If lcEstado <> 'E' then 
					This.Err.SetNew( 227, 'Este documento no ha sido impreso') 
				EndIf			
			EndIf
		EndIf

		*-- me fijo si es de migración 
		If This.IsOk 
			If lcResponsable = USUARIO_MIGRACION then
				llMigracion = .T.
			Else 
				llMigracion = .F.
			EndIf
		EndIf

		*-- obtengo la administración de la región 
		If This.IsOk
			lnIdbAdm = This.ObtenerAdminReg(lnidempresa, lnidregion)
		EndIf
		
		If This.IsOk
			ldFhImpContable = This.ObtenerFhImpContable(lnIdbAdm)
		EndIf

		*-- genero el cursor de impuestos
		If This.IsOk
			This.GenerarCursorImpuestos( lcPais )
		Endif

		*!* Generar Documento a reimprimir *************************
		If This.IsOk
			loRs = This.Res.GetRs(This.NomTabla)
		EndIf

		If This.IsOk
		* Obtener el NroCAI y la Fecha de Vto del CAI.
			This.TraerDatosCAI( lnIdbAdm, This.IdTipoComp, lnIdTipoCompDet, ldFechaSvr, @lnNroCAI, @ldFhVtoCAI, @lcEmision )
		Endif

		If This.IsOk
			loRs.Fields("IdNota").Value			= This.IdInterno
			* loRs.Fields("IdTipoCompR").Value	= lnidtipocomp 
			* loRs.Fields("IdbR").Value			= lnidb 
			* loRs.Fields("IdNotaR").Value		= lnidnota 
			loRs.Fields("NroNota").Value		= 0
			loRs.Fields("NroCai").Value			= lnNroCai
			loRs.Fields("FhVtoCai").Value		= ldFhVtoCai
			loRs.Fields("Emision").Value		= lcEmision

			loRs.Fields("FhGeneracion").Value	= ldFechaSvr
			loRs.Fields("FhImpContable").Value	= ldFhImpContable
			loRs.Fields("Estado").Value			= "E"
			If llMigracion then 
				loRs.Fields("Responsable").Value	= USUARIO_MIGRACION 
			Else
				loRs.Fields("Responsable").Value	= This.Global.usuario
			EndIf
			loRs.Fields("IdTipoCompR").Value	= null
			loRs.Fields("IdbR").Value			= null
			loRs.Fields("IdNotaR").Value		= null
		Endif

		* Cargar el DocAsociado 
		If This.IsOk And Reccount("NotaDoc") = 1
			This.AgregarDocAsoc(NotaDoc.IdTipoCompDoc, NotaDoc.IdbDoc, NotaDoc.IdMovDoc, null) 
		Endif
		*!* Fin Generar Documento a reimprimir *********************

		*!* Generar el ContraDocumento *****************************
		If This.IsOk
			This.CargarCabecera()
		Endif

		*-- obtengo el IdTipoComp del ContraDocumento
		If This.IsOk
			This.IdTipoComp = Iif(This.IdTipoComp == TIPOCOMPNOTAS_DBEMP, TIPOCOMPNOTAS_CREMP, TIPOCOMPNOTAS_DBEMP)
		EndIf
	
		*-- Busco Categoría IVA del Proveedor
		If This.IsOk
			lnCategIVAProv = This.ObtenerCategIVAProv(lnIdp)
		Endif

		*-- obtengo el nuevo tipocompdet
		If This.IsOk
			lnIdTipoCompDetN = This.ObtenerIdTipoCompDet(lnCategIVAProv, This.IdTipoComp)
		Endif

		If This.IsOk
			lnIdNotaAux = This.IdInterno 
		Endif

		*-- Para recuperar el IdInterno
		If This.IsOk And !Empty(This.CampoIdInterno)
			This.ObtenerIdInterno()
		Endif

		*-- copio datos de cursores a recordsets 
		If This.IsOk 
			This.CopiarCursorARecordSet('FACNotaFijo') 
			If This.IsOk 
				This.CopiarCursorARecordSet('FACNotaVar') 
				If This.IsOk 
					This.CopiarCursorARecordSet('NotaTotalIVA') 
					If This.IsOk 
						This.CopiarCursorARecordSet('NotaTotalSS') 
						If This.IsOk 
							This.CopiarCursorARecordSet('NotaMotivo') 
*!*							If This.IsOk
*!*								This.CopiarCursorARecordSet('NotaDoc') 
*!*							EndIf 
						EndIf 
					EndIf 
				EndIf 
			EndIf 
		EndIf 

		If This.IsOk
		* Obtener el NroCAI y la Fecha de Vto del CAI.
			This.TraerDatosCAI( lnIdbAdm, This.IdTipoComp, lnIdTipoCompDetN, ldFechaSvr, @lnNroCAI, @ldFhVtoCAI, @lcEmision )
		Endif

		If This.IsOk
			loRs.Fields("IdTipoComp").Value		= This.IdTipoComp
			loRs.Fields("IdTipoCompDet").Value 	= lnIdTipoCompDetN
			loRs.Fields("IdNota").Value			= This.IdInterno
			loRs.Fields("NroNota").Value		= 0
			loRs.Fields("NroCai").Value			= lnNroCai
			loRs.Fields("FhVtoCai").Value		= ldFhVtoCai
			loRs.Fields("Emision").Value		= lcEmision
			* loRs.Fields("IdTipoCompR").Value	= lnidtipocomp
			* loRs.Fields("IdbR").Value			= lnidb
			* loRs.Fields("IdNotaR").Value		= lnidnota
			loRs.Fields("IdTipoCompR").Value	= null
			loRs.Fields("IdbR").Value			= null
			loRs.Fields("IdNotaR").Value		= null			
			loRs.Fields("FhGeneracion").Value	= ldFechaSvr
			loRs.Fields("FhImpContable").Value	= ldFhImpContable
			loRs.Fields("Estado").Value			= "E"
			If llMigracion then 
				loRs.Fields("Responsable").Value	= USUARIO_MIGRACION 
			Else
				loRs.Fields("Responsable").Value	= This.Global.usuario
			EndIf
		Endif

		* Cargar el DocAsociado 
		If This.IsOk
			This.AgregarDocAsoc(lnidtipocomp,lnidb,lnidnota,null) 
		Endif
		*!* Fin Generar el ContraDocumento *************************

		*-- preparo la ctacte
		If This.IsOk And This.GeneraCtaCte
			lcXmlCtaCte = This.PrepararCtaCte() 
		Endif

		If This.IsOk And This.UsaManliba
			*-- Prepara para grabar en tablas temporales ...
			This.PrepGuardarMAN(beTipoValInse)
		Endif

		** Cargar Datos de Retenciones de la Nota 
		If This.IsOk And This.UsaManliba 
			With This.SubEnt[7] && Retenciones
				.CargarRetencionesNota()
				If Not .IsOk
					This.Err.SetFrom(.Err, .Err.Value )
				EndIf
			EndWith
		EndIf
		
		*-- Solo si esta grabando en tablas temporales ...
		If This.IsOk And This.UsaManliba
			This.InsertarTmp()
		Endif

		*-- armo el xml
		If This.IsOk
			lcXml = This.Res.Save(This.NomTabla)
		Endif

		*-- invoco a t_reimpresioncomp en forma transaccional
		If This.IsOk
			lcResult = This.InvocarT("t_reimpresioncomp", lcXml, lcXmlCtaCte, llMigracion, lnIdTipoCompDet, lnidtipocomp, lnidb, lnidnota, ldTs) 
		Endif

		*-- Elimina las tablas de Manliba .... para no dejar basura aunqie triga error
		If This.UsaManliba
			This.EliminarTmp()
		Endif

		*-- recupero las claves de los documentos creados y armo el xml que retorno 
		If This.IsOk
			If Not Used("ReImpresion")
				Create Cursor ReImpresion (IdTipoCompDet I, Idb I, IdMov I)
			EndIf
			If This.IsOK
				With This.Res.GetRs(This.NomTabla)
					If .RecordCount > 0
						.MoveFirst
						Do While Not .Eof
							lnIdTipoCompDetRet	= .Fields("IdTipoCompDet").Value
							lnIdbRet			= .Fields("Idb").Value
							lnIdMovRet			= .Fields("IdNota").Value
							Insert into ReImpresion values (lnIdTipoCompDetRet, lnIdbRet, lnIdMovRet)
						.Movenext
						EndDo
					EndIf
				EndWith
				loResRet = this.Global.GetResource()
				loResRet.AddCursor ("ReImpresion", "ReImpresion")
				lcXmlRet = loResRet.Save()
			EndIf
		Endif

		If Used("ReImpresion")
			Use In ReImpresion
		Endif
		If Used("Impuestos")
			Use In Impuestos
		Endif
		If Used("NotaDoc")
			Use In NotaDoc
		Endif
		If Used("NotaMotivo")
			Use In NotaMotivo
		Endif
		If Used("NotaTotalSS")
			Use In NotaTotalSS
		Endif
		If Used("NotaTotalIVA")
			Use In NotaTotalIVA
		Endif
		If Used("FACNotaVar")
			Use In FACNotaVar
		Endif
		If Used("FACNotaFijo")
			Use In FACNotaFijo
		Endif
		If Used("FACNdNcEmp")
			Use In FACNdNcEmp
		Endif

		loRs 			= Null
		lcXml 			= Null
		lcXmlCtaCte 	= Null
		loRes			= Null
		loResRet 		= Null 

		Return Iif(This.IsOk, lcXmlRet, Null)
	Endfunc

	*===================================================================
	Function t_reimpresioncomp(lcXml, lcXmlCtaCte, llMigracion, lnidTipoCompDet, lnidtipocomp, lnidb, lnidnota, ldTs) 
	*===================================================================
		Local lnIdTipoCompN, lnIdNotaN, lnFhImpContableN, lnIdTipoCompDetN, lnIdbN 
		Local loEntAsiento

		*-- invoco a t_insertar para grabar el nuevo documento, el contra documento,
		*-- el nuevo asiento, el asiento inverso,
		*-- el nuevo movimiento de ctacte y el movimiento inverso de ctacte
		If This.IsOk
			This.t_Insertar(lcXml, lcXmlCtaCte, "A", .F., .F., .T.) 
		EndIf
		
		*** Este recordset tiene 2 registros. El Comp Nuevo Original y el Contramovimiento
		*** Primero el Original y segundo el Contramovimiento
		If This.IsOk and !llMigracion 
			loEntAsiento = This.CrearNuevaEnt("ASCAsiento")
			If Not loEntAsiento.IsOk
				This.Err.SetFrom( loEntAsiento.Err, loEntAsiento.Err.value )
			EndIf
		EndIf
			
		If This.IsOK
			With This.Res.GetRs(This.NomTabla)
				If .Recordcount > 0
					.Movefirst
					lnIdTipoCompN 		= .Fields("IdTipoComp").Value
					lnIdNotaN			= .Fields("IdNota").Value
					lnIdbN				= .Fields("Idb").Value
					lnFhImpContableN	= .Fields("FhImpContable").Value
					lnIdTipoCompDetN	= .Fields("IdTipoCompDet").Value
				EndIf
	
				If This.IsOk and !llMigracion 
					loEntAsiento.Copiar("FAC", lnidTipoCompDet, lnIdb, lnidnota, 1, ; 
								lnIdTipoCompDetN, lnIdNotaN,  1, ;
								lnIdTipoCompN, lnFhImpContableN )			
					If Not loEntAsiento.IsOk
						This.Err.SetFrom( loEntAsiento.Err, loEntAsiento.Err.value )
					EndIf
				EndIf

				*-- Actualizo el estado del documento original ("R")
				If This.IsOk
					This.actuacomporig(lnIdTipoCompN, lnIdbN, lnIdNotaN, lnidtipocomp, lnidb, lnidnota, ldTs) 
					If Not This.IsOk
						This.Err.setfrom( This.Err, This.Err.Value)
					Endif
				Endif

				.MoveNext
				
				If This.IsOk And Not .Eof()
					lnIdTipoCompN 		= .Fields("IdTipoComp").Value
					lnIdNotaN			= .Fields("IdNota").Value
					lnFhImpContableN	= .Fields("FhImpContable").Value
					lnIdTipoCompDetN	= .Fields("IdTipoCompDet").Value
	
					If This.IsOk and !llMigracion 
						loEntAsiento.CopiarInvertido("FAC", lnidTipoCompDet, lnIdb, lnidnota, 1, ; 
									lnIdTipoCompDetN, lnIdNotaN,  1, ;
									lnIdTipoCompN, lnFhImpContableN )			
						If Not loEntAsiento.IsOk
							This.Err.SetFrom( loEntAsiento.Err, loEntAsiento.Err.value )
						EndIf
					EndIf
				EndIf
			EndWith
		EndIf
		
		loEntAsiento = Null
		
		Return Iif(This.IsOk,'',Null)
	Endfunc

	*===================================================================
 	Function CopiarCursorARecordSet(lcNomCursor) 
	*===================================================================
		Local loRs As adodb.recordset 
		Local lnFCount, lcNomCampo 

		If Used(lcNomCursor) 
			Select &lcNomCursor 
		
			lnFCount = Fcount(lcNomCursor) 
			loRs 	 = This.Res.GetRs(lcNomCursor) 

			If This.IsOk 
				Set Exact on 
				Scan 
					This.AgregarRegistro(loRs)
					For j = 1 to lnFCount 
						lcNomCampo = Field(j,lcNomCursor) 
						If !InList(lcNomCampo, Upper('Ts'), Upper('IdTipoComp'), Upper('Idb'), Upper('IdNota'))
							loRs.Fields(lcNomCampo).Value = Evaluate(lcNomCursor + "." + lcNomCampo) 
						EndIf
					Next
				EndScan 
				Set Exact off
			EndIf
			
			loRs 		= Null 
		Else 
			This.Err.SetNew( , 'No se encuentra el cursor ' + lcNomCursor) 
		EndIf

		Return This.IsOk 
	Endfunc

	*===================================================================
	Function CargarCabecera() 
	*===================================================================
		Local loRs As adodb.recordset

		If This.IsOk
			loRs = This.Res.GetRs(This.NomTabla)
			If This.IsOk
				If Reccount(This.NomTabla) = 0 
					This.Err.SetNew( 212, "No hay registros de cabecera") 
				Else 
					loRs.AddNew 
					loRs.Fields("IdTipoComp").Value 	= Evaluate(This.NomTabla + '.IdTipoComp') 
					loRs.Fields("Idb").Value 			= Evaluate(This.NomTabla + '.Idb') 
					loRs.Fields("IdNota").Value 		= Evaluate(This.NomTabla + '.IdNota') 
					loRs.Fields("TipoNota").Value 		= Evaluate(This.NomTabla + '.TipoNota') 
					loRs.Fields("IdTipoCompR").Value 	= Evaluate(This.NomTabla + '.IdTipoCompR') 
					loRs.Fields("IdbR").Value 			= Evaluate(This.NomTabla + '.IdbR') 
					loRs.Fields("IdNotaR").Value 		= Evaluate(This.NomTabla + '.IdNotaR') 
					loRs.Fields("IdEmpresa").Value 		= Evaluate(This.NomTabla + '.IdEmpresa') 
					loRs.Fields("IdRegion").Value 		= Evaluate(This.NomTabla + '.IdRegion') 
					loRs.Fields("IdTipoCompDet").Value 	= Evaluate(This.NomTabla + '.IdTipoCompDet') 
					loRs.Fields("NroNota").Value 		= Evaluate(This.NomTabla + '.NroNota') 
					loRs.Fields("FhGeneracion").Value 	= Evaluate(This.NomTabla + '.FhGeneracion') 
					loRs.Fields("Responsable").Value 	= Evaluate(This.NomTabla + '.Responsable') 
					loRs.Fields("FhVigencia").Value 	= Evaluate(This.NomTabla + '.FhVigencia') 
					loRs.Fields("FhImpContable").Value 	= Evaluate(This.NomTabla + '.FhImpContable') 
					loRs.Fields("Idp").Value 			= Evaluate(This.NomTabla + '.Idp') 
					loRs.Fields("Division").Value 		= Evaluate(This.NomTabla + '.Division') 
					loRs.Fields("IdMotivo").Value 		= Evaluate(This.NomTabla + '.IdMotivo') 
					loRs.Fields("IdCuenta").Value 		= Evaluate(This.NomTabla + '.IdCuenta') 
					loRs.Fields("Estado").Value 		= Evaluate(This.NomTabla + '.Estado') 
					loRs.Fields("Prefijo").Value 		= Evaluate(This.NomTabla + '.Prefijo') 
					loRs.Fields("IdMonedaComp").Value 	= Evaluate(This.NomTabla + '.IdMonedaComp') 
					loRs.Fields("ValorConv").Value 		= Evaluate(This.NomTabla + '.ValorConv') 
					loRs.Fields("IdSubCuenta").Value 	= Evaluate(This.NomTabla + '.IdSubCuenta') 
					loRs.Fields("Descrip").Value 		= Iif(Empty(Evaluate(This.NomTabla + '.Descrip')),Null,Evaluate(This.NomTabla + '.Descrip')) 
					* loRs.Fields("FhComprobante").Value 	= Evaluate(This.NomTabla + '.FhComprobante') 
					loRs.Fields("FhComprobante").Value 	= Null 
					loRs.Fields("NroCai").Value 		= Evaluate(This.NomTabla + '.NroCai') 
					loRs.Fields("FhVtoCai").Value 		= Evaluate(This.NomTabla + '.FhVtoCai') 
					loRs.Fields("Emision").Value 		= Evaluate(This.NomTabla + '.Emision') 
					loRs.Fields("DtoAsociado").Value 	= Iif(Empty(Evaluate(This.NomTabla + '.DtoAsociado')),Null,Evaluate(This.NomTabla + '.DtoAsociado')) 
					loRs.Fields("TipoMotivo").Value 	= Evaluate(This.NomTabla + '.TipoMotivo') 
					loRs.Fields("RazonSocial").Value 	= Evaluate(This.NomTabla + '.RazonSocial') 
					loRs.Fields("Cuit").Value 			= Evaluate(This.NomTabla + '.Cuit') 
					loRs.Fields("Calle").Value 			= Evaluate(This.NomTabla + '.Calle') 
					loRs.Fields("Nro").Value 			= Evaluate(This.NomTabla + '.Nro') 
					loRs.Fields("Piso").Value 			= Evaluate(This.NomTabla + '.Piso') 
					loRs.Fields("Oficina").Value 		= Evaluate(This.NomTabla + '.Oficina') 
					loRs.Fields("TelProveedor").Value 	= Evaluate(This.NomTabla + '.TelProveedor') 
					loRs.Fields("IdPais").Value 		= Evaluate(This.NomTabla + '.IdPais') 
					loRs.Fields("IdOrden").Value 		= Evaluate(This.NomTabla + '.IdOrden') 
					loRs.Fields("CPostal").Value 		= Evaluate(This.NomTabla + '.CPostal') 
					loRs.Fields("idCategIVA").Value 	= Evaluate(This.NomTabla + '.idCategIVA') 
					loRs.Fields("IdbImpContable").Value = Evaluate(This.NomTabla + '.IdbImpContable') 
					* loRs.Fields("Ts").Value 			= Evaluate(This.NomTabla + '.Ts') 
				EndIf 
			Endif
		Endif

		loRs = Null

		Return This.IsOk 
	Endfunc
	
	*===================================================================
	Function GuardarDatosDocumentos()
	*===================================================================
		Local loRs As adodb.recordset

		Local lnidtipocomp, lnidb, lnidnota, lnidtipocompR, lnidbR, lnIdNotaR
		Local lnidempresa, lnidregion, lnIdTipoCompDet, lnNroNota, ldFhGeneracion, lcResponsable
		Local ldFhVigencia, ldFhImpContable, lnIdp, lnDivision, lnIdMotivo, lnIdCuenta
		Local lcEstado, lcPrefijo, lnidMonedaComp, lnValorConv
		Local lnIdSubCuenta, lcDescrip, ldFhComprobante, lnNroCai, ldFhVtoCai
		Local lcEmision, lcDtoAsociado, lcTipoMotivo
		Local RazonSocial, Cuit, Calle, Nro, Piso, Oficina, TelProveedor
		Local IdPais, IdOrden, CPostal, IdCategIVA, lnIdbImpContable

		*-- guardo los datos ....
		If This.IsOk
			loRs = This.Res.GetRs(This.NomTabla)
			If This.IsOk
				If loRs.RecordCount = 0
					This.Err.SetNew( 212, "No hay registros de cabecera")
				Else
					lnidtipocomp	=	loRs.Fields("IdTipoComp").Value
					lnidb			=	loRs.Fields("Idb").Value
					lnidnota		=	loRs.Fields("IdNota").Value
					lnidtipocompR	=	loRs.Fields("IdTipoCompR").Value
					lnidbR			=	loRs.Fields("IdbR").Value
					lnIdNotaR		=	loRs.Fields("IdNotaR").Value
					lnidempresa		=	loRs.Fields("IdEmpresa").Value
					lnidregion		=	loRs.Fields("IdRegion").Value
					lnIdTipoCompDet	=	loRs.Fields("IdTipoCompDet").Value
					lnNroNota		=	loRs.Fields("NroNota").Value
					ldFhGeneracion	=	loRs.Fields("FhGeneracion").Value
					lcResponsable	=	loRs.Fields("Responsable").Value
					ldFhVigencia	=	loRs.Fields("FhVigencia").Value
					ldFhImpContable	=	loRs.Fields("FhImpContable").Value
					lnIdp			=	loRs.Fields("Idp").Value
					lnDivision		=	loRs.Fields("Division").Value
					lnIdMotivo		=	loRs.Fields("IdMotivo").Value
					lnIdCuenta		=	loRs.Fields("IdCuenta").Value
					lcEstado		=	loRs.Fields("Estado").Value
					lcPrefijo		=	loRs.Fields("Prefijo").Value
					lnidMonedaComp	=	loRs.Fields("IdMonedaComp").Value
					lnValorConv		=	loRs.Fields("ValorConv").Value
					lnIdSubCuenta	=	loRs.Fields("IdSubCuenta").Value
					lcDescrip		= 	loRs.Fields("Descrip").Value
					ldFhComprobante	=	loRs.Fields("FhComprobante").Value
					lnNroCai		=	loRs.Fields("NroCai").Value
					ldFhVtoCai		=	loRs.Fields("FhVtoCai").Value
					lcEmision		=	loRs.Fields("Emision").Value
					lcDtoAsociado	=	loRs.Fields("DtoAsociado").Value
					lcTipoMotivo	=	loRs.Fields("TipoMotivo").Value
					RazonSocial		=	loRs.Fields("RazonSocial").Value
					Cuit			=	loRs.Fields("Cuit").Value
					Calle			=	loRs.Fields("Calle").Value
					Nro				=	loRs.Fields("Nro").Value
					Piso			=	loRs.Fields("Piso").Value
					Oficina			=	loRs.Fields("Oficina").Value
					TelProveedor	=	loRs.Fields("TelProveedor").Value
					IdPais			=	loRs.Fields("IdPais").Value
					IdOrden			=	loRs.Fields("IdOrden").Value
					CPostal			=	loRs.Fields("CPostal").Value
					IdCategIVA		=	loRs.Fields("idCategIVA").Value
					lnIdbImpContable=  	loRs.Fields("IdbImpContable").Value

					loRs.AddNew
					loRs.Fields("IdTipoComp").Value		=	lnidtipocomp
					loRs.Fields("Idb").Value 			=	lnidb
					loRs.Fields("IdNota").Value			=	lnidnota
					loRs.Fields("IdTipoCompR").Value	=	lnidtipocompR
					loRs.Fields("IdbR").Value			=	lnidbR
					loRs.Fields("IdNotaR").Value		=	lnIdNotaR
					loRs.Fields("IdEmpresa").Value 		=	lnidempresa
					loRs.Fields("IdRegion").Value		=	lnidregion
					loRs.Fields("IdTipoCompDet").Value	=	lnIdTipoCompDet
					loRs.Fields("NroNota").Value		=	lnNroNota
					loRs.Fields("FhGeneracion").Value 	=	ldFhGeneracion
					loRs.Fields("Responsable").Value	=	lcResponsable
					loRs.Fields("FhVigencia").Value 	=	ldFhVigencia
					loRs.Fields("FhImpContable").Value	=	ldFhImpContable
					loRs.Fields("Idp").Value 			=	lnIdp
					loRs.Fields("Division").Value		=	lnDivision
					loRs.Fields("IdMotivo").Value 		=	lnIdMotivo
					loRs.Fields("IdCuenta").Value		=	lnIdCuenta
					loRs.Fields("Estado").Value 		=	lcEstado
					loRs.Fields("Prefijo").Value		=	lcPrefijo
					loRs.Fields("IdMonedaComp").Value 	=	lnidMonedaComp
					loRs.Fields("ValorConv").Value		=	lnValorConv
					loRs.Fields("IdSubCuenta").Value	=	lnIdSubCuenta
					loRs.Fields("Descrip").Value		=	lcDescrip
					loRs.Fields("FhComprobante").Value	=	ldFhComprobante
					loRs.Fields("NroCai").Value			=	lnNroCai
					loRs.Fields("FhVtoCai").Value		=	ldFhVtoCai
					loRs.Fields("Emision").Value		=	lcEmision
					loRs.Fields("DtoAsociado").Value	=	lcDtoAsociado
					loRs.Fields("TipoMotivo").Value		=	lcTipoMotivo
					loRs.Fields("RazonSocial").Value 	=	RazonSocial
					loRs.Fields("Cuit").Value			=	Cuit
					loRs.Fields("Calle").Value 			=	Calle
					loRs.Fields("Nro").Value			=	Nro
					loRs.Fields("Piso").Value 			=	Piso
					loRs.Fields("Oficina").Value		=	Oficina
					loRs.Fields("TelProveedor").Value 	=	TelProveedor
					loRs.Fields("IdPais").Value 		=	IdPais
					loRs.Fields("IdOrden").Value		=	IdOrden
					loRs.Fields("CPostal").Value 		=	CPostal
					loRs.Fields("idCategIVA").Value		=	IdCategIVA
					loRs.Fields("IdbImpContable").Value	= 	lnIdbImpContable
				Endif
			Endif
		Endif

		loRs = Null

		Return Iif(This.IsOk,'',Null)
	Endfunc

	*===================================================================
	Function ObtenerTipoCompDetPF(lnidtipocomp,lnidb,lnidnota)
	*===================================================================
		Local loRes, lnIdTipoCompDet
		loRes = This.Global.GetResource()
		This.PrefijoSP = "FACNdNc_"
		If This.LeerxCamposR(loRes, lnIdTipoComp,lnIdb, lnIdNota, TIPOCOMPNOTAS_PF)
			With loRes.GetRs(This.NomTabla)
				If .RecordCount > 0
					lnIdTipoCompDet = .Fields("IdTipoCompDet").Value
				Else
					This.Err.SetNew( , 'No se pudo leer la Nota Proforma origen')
				EndIf
			EndWith
		EndIf
		This.PrefijoSP = "FACNdNcEmp_"		
		loRes = Null
		Return Iif(This.IsOk,lnIdTipoCompDet,null)
	EndFunc
	
	*===================================================================
	Function i_impresioncomp(lnidtipocomp,lnidb,lnidnota,lcPais) 
	*===================================================================
		Local loRs As adodb.recordset 
		Local lnIdEmpresa, lnIdRegion, lnIdbAdm, lnPrefijo, lnIdTipoCompDet, lnPreNum 
		Local lcIRA, lcTipoMotivo 
		Local lcXml, lcXmlAsiento, lcXmlCtaCte 
		Local lnNroCAI, ldFhVtoCAI, lcEmision, ldFechaSvr
		Local lcResponsable, llMigracion, lcResult

		This.IdTipoComp = lnidtipocomp
		This.IdInterno 	= lnidnota

		ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))

		*-- hago un leer completo
		If This.IsOk
			This.LeerCompleto(lnidb, lnidnota, lnidtipocomp)
		EndIf

		*-- prepara datos y subentidades
		If This.IsOk
			This.PrepararSubEnt()
		Endif

		If This.IsOk
			*-- obtengo datos ....
			loRs = This.Res.GetRs(This.NomTabla)
			If loRs.RecordCount = 0
				This.Err.SetNew( 213, "No hay registros de cabecera para imprimir")
			Else
				*-- El Sp solo trae documentos con estado 'G'				
				lnIdEmpresa	 	= loRs.Fields("IdEmpresa").Value 
				lnIdRegion		= loRs.Fields("IdRegion").Value 
				lnPrefijo		= loRs.Fields("Prefijo").Value 
				lnIdTipoCompDet	= loRs.Fields("IdTipoCompDet").Value 
				lcTipoMotivo	= loRs.Fields("TipoMotivo").Value 
				lcResponsable 	= Alltrim(loRs.Fields("Responsable").Value)
				loRs.Fields("Estado").Value = "E"
			Endif
		Endif

		*-- me fijo si es de migración 
		If This.IsOk 
			If lcResponsable = USUARIO_MIGRACION then
				llMigracion = .T.
			Else 
				llMigracion = .F.
			EndIf
		EndIf

		*-- verifico que sea prenumerado (PreNumerado=2) para seguir, sino salgo de la rutina 				
		If This.IsOk 
			lnPreNum = This.PreNumerado(lnIdEmpresa, lnIdTipoCompDet) 
			If This.IsOk
				If lnPrenum <> 2 then 
					This.Err.SetNew( 214, 'No se espera la forma de impresión de este comprobante en esta rutina') 
				EndIf
			EndIf
		EndIf

		*-- obtengo signo para la ctacte y el asiento
		If This.IsOk
			If Not llMigracion then 
				lcIRA				= This.CodigoIRA(loRs.Fields("TipoNota").Value )
			Else
				lcIRA 				= "I"
			EndIf
		Endif

		*-- obtengo la administración de la región
		If This.IsOk
			lnIdbAdm = This.ObtenerAdminReg(lnidempresa, lnidregion)
		Endif

		*-- obtengo le prefijo y lo asigno a loRs 
		If This.IsOk
			lnPrefijo = This.ObtenerPrefijoInterno(lnIdbAdm) 
			If This.IsOk 
				loRs.Fields("Prefijo").Value = lnPrefijo 
			EndIf
		Endif

		If This.IsOk 
		* Obtener el NroCAI y la Fecha de Vto del CAI.
			This.TraerDatosCAI( lnIdbAdm, This.IdTipoComp, lnIdTipoCompDet, ldFechaSvr, @lnNroCAI, @ldFhVtoCAI, @lcEmision )
			If This.IsOk
				loRs.Fields("NroCai").Value			= lnNroCai
				loRs.Fields("FhVtoCai").Value		= ldFhVtoCai
				loRs.Fields("Emision").Value		= lcEmision
			Else
				loRs.Fields("NroCai").Value			= Null
				loRs.Fields("FhVtoCai").Value		= Null
				loRs.Fields("Emision").Value		= Null
			EndIf
		EndIf

		If This.IsOk
			This.GenerarCursorImpuestos( lcPais )
		Endif

		*-- preparo el asiento
		If This.IsOk And This.GeneraAsiento and !llMigracion then 
			lcXmlAsiento = This.GenerarXmlAsiento(lnIdbAdm) 
		Endif

		*-- preparo la ctacte
		If This.IsOk And This.GeneraCtaCte
			lcXmlCtaCte = This.PrepararCtaCte() 
		Endif

		*-- armo el xml
		If This.IsOk
			lcXml = This.Res.Save(This.NomTabla + ",NotaDoc")
		Endif

		*-- invoco a t_reimpresioncomp en forma transaccional
		If This.IsOk
			lcResult = This.InvocarT("t_impresioncomp", lcXml, lcXmlCtaCte, lcIRA, lcXmlAsiento) 
		Endif

		*-- asigno lcResult 
		If This.IsOk
			lcResult = Alltrim(Str( This.IdInterno ))
		Endif

		If Used("Impuestos")
			Use In Impuestos
		Endif

		loRs 			= Null
		lcXml 			= Null
		lcXmlCtaCte 	= Null
		lcXmlAsiento 	= Null

		Return Iif(This.IsOk, lcResult, Null)
	Endfunc

	*===================================================================
	Function t_impresioncomp(lcXml, lcXmlCtaCte, lcIRA, lcXmlAsiento) 
	*===================================================================
		Local lnIdbBP, lnIdMovBP
		Local loRsDoc as Adodb.Recordset
		
		*-- preparo subentidades 
		If This.XmlToRes(lcXml)
			This.PrepararSubEnt()
		EndIf 

		*-- grabo la ctacte 
		*-- Esta rutina no grabá en tablas pero actualiza el 
		*--	Nro. de Nota y el Prefijo en la Ent. Principal
		*-- Por eso se ejecuta antes de modificar la Nota
		If This.IsOk And Not Empty(lcXmlCtaCte) 
			lcXmlCtaCte = This.NumerarLegal(lcXmlCtaCte, .t.)
		EndIf

		*-- Actualizo el documento 
		If This.IsOk
			This.ProcModificar("ImpresionModificar") 			
		Endif

		If This.IsOk And Not Empty(lcXmlCtaCte) 
			With This.CrearNuevaEnt('CtaCte')
				If "R" $ lcIRA
					.I_Reemplazar(lcXmlCtaCte)
				Else
					.I_Insertar(lcXmlCtaCte)
				EndIf
				If Not .IsOk
					This.Err.SetFrom( .Err )
				Endif
			EndWith
		EndIf

		*-- grabo el asiento 
		If This.IsOk And Not Empty(lcXmlAsiento)
			This.InsertarAsiento(lcXmlAsiento)
		EndIf

		If This.IsOk
			loRsDoc = This.Res.GetRs("NotaDoc")
			If This.IsOk And loRsDoc.RecordCount = 1
				If loRsDoc.Fields("IdTipoCompDoc").Value  == TIPOCOMP_BOLETOPAGO
					With This.crearnuevaent('CtaCte')
						If Not .ActualizarOK(TIPOCOMP_BOLETOPAGO, loRsDoc.Fields("IdbDoc").Value, loRsDoc.Fields("IdMovDoc").Value)
							This.Err.SetFrom( .err, .err.value )
						EndIf
					EndWith
				EndIf
			EndIf
		EndIf

		loRsDoc = Null

		Return Iif(This.IsOk,'',Null)
	Endfunc

	*===================================================================
	Function ImpresionModificar(lnidtipocomp, lnidb, lnidnota, lnNumLegal, lnPrefijo, ldFhImpContable, ldTs) 
	*===================================================================
		If Not This.procejecutar( "ImpresionModificar", lnidtipocomp, lnidb, lnidnota, lnNumLegal, lnPrefijo, ldFhImpContable, "E", ldTs) 
			This.Err.SetNew( 225, 'No se pudo actualizar el comprobante')
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc


	*===================================================================
	Function actuacomporig(lnidtipocomp, lnidb, lnidnota, lidtipocomporig, lnidborig, lnidnotaorig, lcts)
	*===================================================================
		If Not This.procejecutar( "ActuaCompOrig", lnidtipocomp, lnidb, lnidnota, lidtipocomporig, lnidborig, lnidnotaorig, lcts)
			This.Err.SetNew( 215, 'No se pudo actualizar el comprobante original')
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc

	*===================================================================
	Function i_Emitir(lnIdTipoComp, lnIdb, lnIdNota, lcTs)
	*===================================================================
		* Marca el las NC y ND como emitidas
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.ModificarEstado(lnIdTipoComp, lnIdb, lnIdNota, 'I', lcTs)
		Return Iif(This.IsOk,'',Null)
	Endfunc
	*===================================================================

	*===================================================================
	Function i_EmitirXML( lcXML, lcTagXML )
	*===================================================================
		* Marca el las NC y ND como emitidas
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.ModificarEstadoXML( lcXML, lcTagXML, 'I' )
		Return Iif(This.IsOk,'',Null)
	Endfunc
	*===================================================================
	*===================================================================
	Function i_LogAutorizacionOn (lnIdOn, lnIdCuota,lcEstado,lcXML)
	*===================================================================
		If Not This.procejecutar( "LogAutorizaON",lnIdOn,lnIdCuota,lcEstado,lcXML)
			This.Err.SetNew( 217, 'No se pudo loggear la operacion')
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc

	*===================================================================
	*===================================================================
	Function LogAutorizaDb (lnIdTipoComp, lnIdb, lnIdNota,lcEstado,lcXML)
	*===================================================================
		If Not This.procejecutar( "LogAutorizaDb",lnIdTipoComp,lnIdb,lnIdNota,lcEstado,lcXML)
			This.Err.SetNew( 217, 'No se pudo loggear la operacion')
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc

	*===================================================================
	*===================================================================
	Function LogAutorizaDbxOn (lnIdTipoComp, lnIdb, lnIdNota, lnIdOn, lnIdCuota)
	*===================================================================
		If Not This.procejecutar( "LogAutorizaDBxON", lnIdTipoComp, lnIdb, lnIdNota, lnIdOn, lnIdCuota)
			This.Err.SetNew( 217, 'No se pudo loggear la operacion')
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc

	*===================================================================
	*===================================================================
	Function modificarestado(lnidtipocomp,lnidb,lnidnota,lcmarca,lcts)
	*===================================================================
		If Not This.procejecutar( "ModificarEstado", lnidtipocomp,lnidb,lnidnota,lcmarca,lcts)
			This.Err.SetNew( 216, 'No se pudo cambiar el estado del comprobante de la empresa')
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc

	*===================================================================
	Function ModificarEstadoXML( lcXML, lcTagXML, lcMarca )
	*===================================================================
		If Not This.ProcEjecutar( "ModificarEstadoXML", lcXML, lcTagXML, lcMarca )
			This.Err.SetNew( 216, 'No se pudo cambiar el estado de los comprobantes')
		Endif
		Return Iif(This.IsOk, '', Null)
	Endfunc

	*========================================================================
	Function asignarnumlegal(lnidtipocomp,lnidb,lnidnota,lnnrocomplegal,lcts)
	*========================================================================
		Local lnPrefijo
		Local loRsCC As adodb.recordset

		This.InvocarOtraAPP( This.Res , "MNL", "CC", "LeerPrefijo", lnidb)
		If This.IsOk
			loRsCC		= This.Res.GetRs('CC')
			lnPrefijo	= loRsCC.Fields("PrefInterno").Value
		Else
			This.Err.SetNew( 217, 'No se pudo leer el prefijo')
		Endif

		If Not This.procejecutar( "AsignarNumLegal", lnidtipocomp,lnidb,lnidnota,lnnrocomplegal,lnPrefijo,lcts)
			This.Err.setfrom( This.Err, This.Err.Value)
		Endif

		loRsCC = Null

		Return Iif(This.IsOk, '', Null)
	Endfunc


	*===================================================================
	Function PrepGuardar(lntipoval)
	*===================================================================
		* PrepGuardar() se llama desde el i_Insertar() de una Entidad Comp.
		*-------------------------------------------------------------------
		* Insertar los registros en la DB, llamando previamente al servicio
		* que trae los datos del proveedor de MNP.
		*-------------------------------------------------------------------
		If This.IsOk
			This.CargarDatosLegales()
		Endif
		Return This.IsOk
	EndFunc

	*===================================================================
	Function i_Materializar(lnidb, lnidtipocomp, lnidnota, lcTs, lcPais)
	*==================================================================
		Local loRs as adodb.recordset
		Local lnidempresa, lnidregion, lnIdp, lnDivision, lnCategIVAProv, lnIdTipoCompDetN
		Local lnIdMotivo, lnMaterializacion, lcXmlAsiento
		Local lcClaveSistemas, lcXml, lcXmlCtaCte, lcDtoAsociado
		Local lcRazonSocial, lcCuit, lcCalle, lcIdPais, lcOficina, lcCPostal, lcTelProveedor, lcNro, lcPiso
		Local lnIdOrden, lnidCategIVA, lnIdbAdm
		Local ldFechaSvr, lnAsientoOrigen, lnAsientoDestino
		Local lnPrefijo, loEntNdPF, lnidb, lnNroCAI, ldFhVtoCAI, lcEmision
		Local lcIRA, lnIdTipoCompDet, lcResult
		 
		*-- Hago un Leer Completo NcNdPF
		If This.IsOk
			loEntNdPF = This.crearnuevaent('NdNcPF', This.Res)
			If Not loEntNdPF.IsOk
				This.Err.setfrom( loEntNdPF.Err )
			Endif
			If This.IsOk
				loEntNdPF.LeerCompleto(lnidb, lnidnota, lnidtipocomp)
				If Not loEntNdPF.IsOk
					This.Err.setfrom( loEntNdPF.Err )
				Endif
			Endif
		Endif

		*-- Obtengo algunos datos que necesito para los servicios
		If This.IsOk
			With This.Res.GetRs('NdNcPF')
				If .RecordCount > 0
					lnidb			= .Fields("IdB").Value
					lnidempresa		= .Fields("Idempresa").Value
					lnidregion		= .Fields("Idregion").Value
					lnIdMotivo 		= .Fields("IdMotivo").Value 
					lnIdTipoCompDet = .Fields("IdTipoCompDet").Value
					lnIdp 			= .Fields("Idp").Value
					lnDivision		= .Fields("Division").Value
					lcDtoAsociado	= .Fields("DtoAsociado").Value
				Endif
			Endwith
		Endif

		*-- Busco Materialización
		If This.IsOk
			lnAsientoOrigen 	= This.CodAsientoOrigen(lnIdTipoCompDet)
			lnAsientoDestino	= This.CodAsientoDestino(lnIdTipoCompDet)
			lcIRA				= This.CodigoIRA(lnIdTipoCompDet)
			
			Do Case
				Case lnIdTipoCompDet = TIPOCOMPDET_NOTAS_PF_NDM
					*-- Busco Materialización en MNO
					lnMaterializacion 	= This.BuscarIdMaterializacionMNO(lnidempresa, lnIdTipoCompDet)
				Case lnIdTipoCompDet = TIPOCOMPDET_NOTAS_PF_NDOC
					*!* Busco Materialización en COM
					lnMaterializacion 	= This.BuscarIdMaterializacionCOM(lcDtoAsociado)
					If This.IsOk 
						If lnMaterializacion = 1 Or lnMaterializacion = 4 then
							This.Err.SetNew( 218, 'No se espera este resultado del módulo de compras')
						Else
							lnMaterializacion = lnMaterializacion - 1
						EndIf
					EndIf
				Case lnIdTipoCompDet = TIPOCOMPDET_NOTAS_PF_NDBP
					*!* Busco Materialización en MNO
					lnMaterializacion 	= This.BuscarIdMaterializacionMNO(lnidempresa, lnIdTipoCompDet)
				Case lnIdTipoCompDet = TIPOCOMPDET_NOTAS_PF_NDV
					** Las Notas por Dev.Dec se materializan en ND Daih porque no está 
					** resuelto como hacer con las NC por Desc Oc en caso de esperar NC del Proveedor
					lnMaterializacion 	= ND_DAIH
				Case lnIdTipoCompDet = TIPOCOMPDET_NOTAS_PF_NDON
					*!* Busco Materialización en MNO
					lnMaterializacion 	= Int(Val(lcDtoAsociado))
					If lnMaterializacion = 1 Or lnMaterializacion = 4 then
						This.Err.SetNew( 228, 'No se espera este tipo de materialización')
					Else
						lnMaterializacion 	= Int(Val(lcDtoAsociado)) - 1
					EndIf
				Case lnIdTipoCompDet = TIPOCOMPDET_NOTAS_PF_NDD
					*!* Busco Materialización en MNO
					lnMaterializacion 	= This.BuscarIdMaterializacionMNO(lnidempresa, lnIdTipoCompDet)
				Case lnIdTipoCompDet = TIPOCOMPDET_NOTAS_PF_NDC
					*!* Busco Materialización en MNO
					lnMaterializacion 	= This.BuscarIdMaterializacionMNO(lnidempresa, lnIdTipoCompDet)
			Endcase
		Endif

		*-- obtengo la administración de la región 
		If This.IsOk
			lnIdbAdm = This.ObtenerAdminReg(lnidempresa, lnidregion)
		Endif

		*-- genero el cursor de impuestos 
		If This.IsOk
			This.GenerarCursorImpuestos( lcPais )
		Endif

		*-- Si espera NC del proveedor
		If This.IsOk And lnMaterializacion = NC_PROVEEDOR then

			loEntNdPF.IdInterno = lnidnota

			If This.IsOk
				* lcXmlAsiento = loEntNdPF.GenerarXmlAsiento("D", lnAsientoOrigen, 1, lnIdbAdm) 
				lcXmlAsiento = loEntNdPF.GenerarXmlAsiento(lnIdbAdm) 
				If Not loEntNdPF.IsOk
					This.Err.setfrom( loEntNdPF.Err )
				Endif
			Endif

			*-- Ingreso en la Cuenta Corriente
			If This.IsOk
				* lcXmlCtaCte = loEntNdPF.PrepararCtaCte("D", lcIRA) 
				lcXmlCtaCte = loEntNdPF.PrepararCtaCte() 
				If Not loEntNdPF.IsOk
					This.Err.setfrom( loEntNdPF.Err )
				Endif
			Endif

			*-- Levanta el Res modificado y vuelve a realizar el SAVE ...
			*-- se hace depues de la inserrccion en manliba para poder utilizar
			*-- PrepGuardarMAN para hacer otras modificaciones !!!
			If This.IsOk And !Empty(This.CampoIdInterno)
				This.Res.reqformats     = 'DS.ADO'
				This.Res.ReqFormatsUpda = 'UP.ADO'
				* Modificado al Estandar Por Juan Pablo Rodriguez
				* lcXml = This.Res.Save(This.NomEntidad, "*")
				lcXml = This.Res.Save("NotaDoc")
				* Fin Modificado
			Endif

		Endif

		*-- Si NO espera NC del proveedor
		If This.IsOk And lnMaterializacion = ND_DAIH then

			This.IdTipoComp = TIPOCOMPNOTAS_DBEMP

			ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))

			This.PrepararSubEnt()

			*-- Hago un Nuevo FACNdNcEmp
			This.Nuevo()

			*-- Busco Categoría IVA del Proveedor
			If This.IsOk
				lnCategIVAProv = This.ObtenerCategIVAProv(lnIdp)
			Endif

			If This.IsOk
				lnIdTipoCompDetN = This.ObtenerIdTipoCompDet(lnCategIVAProv, This.IdTipoComp)
			Endif

			*-- Busco datos del proveedor para grabar en FACNdNcEmp
			If This.IsOk
				This.InvocarOtraAPP( This.Res, "MNP", "ProvDivCom", "LeerDatosFact", lnIdp, lnDivision, lnidempresa, lnidregion )
				If This.IsOk
					With This.Res.GetRs("ProvDivCom")
						If .RecordCount > 0
							lcRazonSocial	= .Fields("RazonSocial").Value
							lcCuit			= .Fields("Cuit").Value
							lcCalle			= .Fields("Calle").Value
							lcNro			= .Fields("Numero").Value
							lcPiso			= .Fields("Piso").Value
							lcOficina		= .Fields("Oficina").Value
							lcIdPais		= .Fields("IdPais").Value
							lnIdOrden		= .Fields("IdOrden").Value
							lcCPostal		= .Fields("CPostal").Value
							lnidCategIVA	= .Fields("idCategIVA").Value
							lcTelProveedor	= .Fields("TelProveedor").Value
						Else
							This.Err.SetNew( 219, "No se pudieron obtener los datos del proveedor" )
						Endif
					Endwith
				Endif
			Endif

			* Cargo Datos
			If This.IsOk
				With This.Res.GetRs('NdNcPF')
					loRs = This.Res.GetRs(This.NomTabla)
					*!* Campos que se modifican
					loRs.Fields("IdTipoComp").Value 	= This.IdTipoComp
					loRs.Fields("IdTipoCompDet").Value 	= lnIdTipoCompDetN
					loRs.Fields("FhGeneracion").Value 	= ldFechaSvr
					loRs.Fields("Responsable").Value 	= This.Global.usuario
					loRs.Fields("Estado").Value		 	= ESTADO_NDNC_GENERADA
					*!* Fin campos que se modifican
					*!* Campos que se copian
					loRs.Fields("Idb").Value			= .Fields("Idb").Value
*!*					loRs.Fields("IdTipoCompR").Value	= .Fields("IdTipoCompR").Value
*!*					loRs.Fields("IdbR").Value			= .Fields("IdbR").Value
*!*					loRs.Fields("IdNotaR").Value		= .Fields("IdNotaR").Value
					loRs.Fields("IdTipoCompR").Value	= Null
					loRs.Fields("IdbR").Value			= Null
					loRs.Fields("IdNotaR").Value		= Null
					loRs.Fields("IdEmpresa").Value		= .Fields("IdEmpresa").Value
					loRs.Fields("IdRegion").Value		= .Fields("IdRegion").Value
					loRs.Fields("Idp").Value			= .Fields("Idp").Value
					loRs.Fields("Division").Value		= .Fields("Division").Value
					loRs.Fields("IdMotivo").Value		= .Fields("IdMotivo").Value
					loRs.Fields("IdCuenta").Value		= .Fields("IdCuenta").Value
					loRs.Fields("IdSubCuenta").Value	= .Fields("IdSubCuenta").Value					
					loRs.Fields("Descrip").Value		= .Fields("Descrip").Value
					loRs.Fields("FhComprobante").Value	= .Fields("FhComprobante").Value
					loRs.Fields("TipoMotivo").Value		= .Fields("TipoMotivo").Value
					loRs.Fields("FhVigencia").Value 	= .Fields("FhVigencia").Value
					loRs.Fields("IdbImpContable").Value = .Fields("IdbImpContable").Value
					* Pablo
					loRs.Fields("idMonedaComp").Value	= .Fields("idMonedaComp").Value
					loRs.Fields("ValorConv").Value		= .Fields("ValorConv").Value
					loRs.Fields("DtoAsociado").Value	= .Fields("DtoAsociado").Value
					*!* Fin campos que se copian
					*!* Campos que se buscan de MNP
					loRs.Fields("RazonSocial").Value	= lcRazonSocial
					loRs.Fields("Cuit").Value			= lcCuit
					loRs.Fields("Calle").Value			= lcCalle
					loRs.Fields("Nro").Value			= lcNro
					loRs.Fields("Piso").Value			= lcPiso
					loRs.Fields("Oficina").Value		= lcOficina
					loRs.Fields("IdPais").Value			= lcIdPais
					loRs.Fields("IdOrden").Value		= lnIdOrden
					loRs.Fields("CPostal").Value		= lcCPostal
					loRs.Fields("idCategIVA").Value		= lnidCategIVA
					loRs.Fields("TelProveedor").Value	= lcTelProveedor
					*!* Fin Campos que se buscan de MNP
				Endwith
			Endif

			*-- Reemplazo el IdNota en FACNdNcEmp
			If This.IsOk And !Empty(This.CampoIdInterno)
				This.ObtieneyReemplazaIdInterno()
			Endif

			If This.IsOk
				lnPrefijo = This.ObtenerPrefijoLegal(lnidempresa, lnIdTipoCompDetN, lnIdbAdm)
			Endif
			If This.IsOk
				loRs.Fields("Prefijo").Value	= lnPrefijo
				loRs.Fields("NroNota").Value	= 0
			Endif
			If This.IsOk And Empty(lnPrefijo)
				This.GeneraCtaCte 		= .F.
				This.GeneraAsiento 		= .F.
				This.NumeracionLegal 	= .F. 
			Endif

			If This.IsOk 
				If This.NumeracionLegal
			* Obtener el NroCAI y la Fecha de Vto del CAI.
					This.TraerDatosCAI( lnIdbAdm, This.IdTipoComp, lnIdTipoCompDetN, ldFechaSvr, @lnNroCAI, @ldFhVtoCAI, @lcEmision )
					If This.IsOk
						loRs.Fields("NroCai").Value			= lnNroCai
						loRs.Fields("FhVtoCai").Value		= ldFhVtoCai
						loRs.Fields("Emision").Value		= lcEmision
					EndIf
				Else
					loRs.Fields("NroCai").Value			= Null
					loRs.Fields("FhVtoCai").Value		= Null
					loRs.Fields("Emision").Value		= Null
				EndIf
			EndIf
			
			** Cargar Datos de Retenciones de la Nota 
			If This.IsOk and This.UsaManliba
				With This.SubEnt[7] && Retenciones
					.CargarRetencionesNota()
					If Not .IsOk
						This.Err.SetFrom(.Err, .Err.Value )
					EndIf
				EndWith
			EndIf

			If This.IsOk And This.GeneraAsiento
				* This.GenerarXmlAsiento("D", lnAsientoOrigen, lnAsientoDestino, lnIdbAdm, .T.)
				*!* Ojo que está quedando en .T. el lldejarabierto 
				*!* No va más el parámetro y se comenta el CerrarAsientos() 
				This.GenerarXmlAsiento(lnIdbAdm) 
			Endif

			*-- Ingreso en la Cuenta Corriente
			If This.IsOk And This.GeneraCtaCte
				* lcXmlCtaCte = This.PrepararCtaCte("D", lcIRA) 
				lcXmlCtaCte = This.PrepararCtaCte() 
			Endif

			*-- si corresponde genera mensaje para BizTalk del evento actual
			If This.IsOk And This.AutoGenerarMsgBts
				This.GenerarMsgBtsFromTables( lcXml, "Upsert", "I")
			Endif
			*-- Solo si esta grabando en tablas temporales ...

			If This.IsOk And This.UsaManliba
				*-- Prepara para grabar en tablas temporales ...
				This.PrepGuardarMAN(beTipoValInse)
				*-- Llamo al insertar de detalles en Manliba ...
				If This.IsOk
					This.InsertarTmp()
				Endif
			Endif

			* Aca pregunto si es un ND Proforma por Devolucion Decomiso
			If This.IsOk And lnIdTipoCompDet == TIPOCOMPDET_NOTAS_PF_NDV
				This.PrepararNCDescOC(lnIdbAdm, @lcXmlCtaCte)
			Endif

*!*				If This.IsOk And This.GeneraAsiento 
*!*					lcXmlAsiento = This.CerrarAsientos()
*!*				Endif

			*-- Levanta el Res modificado y vuelve a realizar el SAVE ...
			*-- se hace depues de la inserrccion en manliba para poder utilizar
			*-- PrepGuardarMAN para hacer otras modificaciones !!!
			If This.IsOk And !Empty(This.CampoIdInterno)
				This.Res.reqformats     = 'DS.ADO'
				This.Res.ReqFormatsUpda = 'UP.ADO'
				* Modificado al Estandar Por Juan Pablo Rodriguez
				* lcXml = This.Res.Save(This.NomEntidad, "*")
				lcXml = This.Res.Save(This.nomentidad + ",NotaDoc" )
				* Fin Modificado
			Endif
		Endif

		*-- Llamo a "t_Materializar" para grabar la Nota, la Cta. Cte.
		*-- y actualizar el Estado de la Nota original
		If This.IsOk
			lcResult = This.InvocarT("t_Materializar", lnMaterializacion, lcXml, lcXmlCtaCte, lcXmlAsiento, lcIRA, lnidtipocomp, lnidb, lnidnota, lcts, This.NumeracionLegal)
		Endif

		If This.IsOk
			If lnMaterializacion = ND_DAIH
				*-- Elimina las tablas de Manliba .... para no dejar basura aunque traiga error
				If This.UsaManliba
					This.EliminarTmp()
				Endif
			Endif
		Endif

		If Used("Impuestos")
			Use In Impuestos
		Endif

		lcXml		= Null
		lcXmlCtaCte = Null
		lcXmlAsiento= Null
		loRs 		= Null
		loEntNdPF   = Null

		Return Iif(This.IsOk, '', Null)
	Endfunc

	*===================================================================
	Function t_Materializar(lnMaterializacion, lcXml, lcXmlCtaCte, lcXmlAsiento, lcIRA, lnidtipocompPF, lnidbPF, lnidnotaPF, lctsPF, llNumAuto)
	*===================================================================
		Local loEntPF, lnidtipocompR, lnidbR, lnIdNotaR
		Local lnIdbBP, lnIdMovBP

		loEntPF = This.crearnuevaent("NdNcPF")
		If Not loEntPF.IsOk
			This.Err.setfrom( loEntPF.Err, loEntPF.Err.Value)
		Endif

		If This.IsOk And lnMaterializacion = NC_PROVEEDOR

			This.XmlToRes(lcXml)
		
			If This.IsOk
				*-- Actualizo el Estado de la Nota original
				If Not loEntPF.modificarestado(lnidtipocompPF, lnidbPF, lnidnotaPF, ESTADO_NDNC_GENERADA, lctsPF)
					This.Err.setfrom( loEntPF.Err, loEntPF.Err.Value)
				Endif
			Endif
			If This.IsOk And Not Empty(lcXmlCtaCte)
				With This.crearnuevaent('CtaCte')
					If "R" $ lcIRA
						.I_Reemplazar(lcXmlCtaCte)
					Else
						.I_Insertar(lcXmlCtaCte)
					EndIf				
					If Not .IsOk
						This.Err.setfrom( .Err )
					Endif
				Endwith
			Endif
			If This.IsOk And Not Empty(lcXmlAsiento)
				This.InsertarAsiento(lcXmlAsiento)
			Endif
		Endif

		If This.IsOk And lnMaterializacion = ND_DAIH
			*-- Grabo la Nota y la Cta. Cte.

			If This.XmlToRes( lcXml)
				This.PrepararSubEnt()
			EndIf 
		
			If This.IsOk

				*-- Actualizo el Estado de la Nota original
				With This.Res.GetRs(This.NomTabla)
					If .RecordCount > 0
						lnidtipocompR	=	.Fields("IdTipoComp").Value
						lnidbR			=	.Fields("Idb").Value
						lnIdNotaR		=	.Fields("IdNota").Value
					Endif
				Endwith

				If Not loEntPF.modificarestadoDos(lnidtipocompPF, lnidbPF, lnidnotaPF, ESTADO_NDNC_GENERADA, lnidtipocompR, lnidbR, lnIdNotaR, lctsPF)
					This.Err.setfrom( loEntPF.Err, loEntPF.Err.Value)
				Endif

				If This.IsOk
					This.t_Insertar(lcXml, lcXmlCtaCte, lcIRA, lcXmlAsiento) 
				EndIf
			Endif

		Endif

		If This.IsOk and llNumAuto
			lnIdbBP 	= Null
			lnIdMovBP 	= Null
			With This.Res.GetRs("NotaDoc")
				If .RecordCount = 1
					If .Fields("IdTipoCompDoc").Value  == TIPOCOMP_BOLETOPAGO
						lnIdbBP 	= .Fields("IdbDoc").Value  
						lnIdMovBP 	= .Fields("IdMovDoc").Value  
					EndIf
				EndIf
			EndWith

			** Verifica que si la Nota PF está asociada a un BP, actualiza el estado del BP
			** en la Cta.Cte. si es la última  PF
			If This.IsOK and Not isnull(lnIdbBP) and Not isnull(lnIdMovBP) 
				With This.crearnuevaent('CtaCte')
					If Not .ActualizarOK(TIPOCOMP_BOLETOPAGO, lnIdbBP, lnIdMovBP)
						This.Err.SetFrom( .err, .err.value )
					EndIf
				EndWith
				* Modificar estado BP a "P"
			EndIf
		EndIf


		loEntPF = Null

		Return Iif(This.IsOk,'',Null)
	Endfunc

	*===================================================================		
	Function NuevoCompletoVacio()
	*===================================================================		
		* Devuelve una entidad nueva (en blanco) con sus detalles (estruc.vacia)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		*-- Lee cabecera 
		This.ProcLeer( , Null, Null, Null)

		*-- Lee detalle 
		If This.IsOk
			With This.CrearSubEnt( This.NomSubEnt[1] )  && crea subentidad, le asocia Res, etc
				If not .NuevoV()  && estructura vacía de detalles
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf

		*-- Lee detalle 
		If This.IsOk
			With This.CrearSubEnt( This.NomSubEnt[2] )  && crea subentidad, le asocia Res, etc
				If not .NuevoV()  && estructura vacía de detalles
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf

		*-- Lee detalle 
		If This.IsOk
			With This.CrearSubEnt( This.NomSubEnt[3] )  && crea subentidad, le asocia Res, etc
				If not .NuevoV()  && estructura vacía de detalles
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf

		*-- Lee detalle 
		If This.IsOk
			With This.CrearSubEnt( This.NomSubEnt[4] )  && crea subentidad, le asocia Res, etc
				If not .NuevoV()  && estructura vacía de detalles
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf
		
		*-- Lee detalle 
		If This.IsOk
			With This.CrearSubEnt( This.NomSubEnt[5] )  && crea subentidad, le asocia Res, etc
				If not .NuevoV()  && estructura vacía de detalles
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf

		*--* 20051109 / JJVB : SE AGREGA SubEnt (6)                                                             
		*-- Lee detalle 
		If This.IsOk
			With This.CrearSubEnt( This.NomSubEnt[6] )  && crea subentidad, le asocia Res, etc
				If not .NuevoV()  && estructura vacía de detalles
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf

		*-- Lee detalle 
		If This.IsOk
			With This.CrearSubEnt( This.NomSubEnt[7] )  && crea subentidad, le asocia Res, etc
				If not .NuevoV()  && estructura vacía de detalles
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf


		*-- retorna XML 
		Return This.IsOk
	EndFunc


	*===================================================================
	Function CodigoLiteralMotivoMNO(lnTipoNota) 
	*===================================================================
		Local lcLiteral
		Do Case
			Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDBP
				lcLiteral	= "NDAJUSTEBP"
			Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDD
				lcLiteral	= "NDDESCARGA"
			Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDC
				lcLiteral	= "NDDESCCAJA"
			Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDV
				lcLiteral	= "NDDEVDECOM"
			OtherWise
				lcLiteral 	= ""				
		EndCase
		Return lcLiteral
	EndFunc

	*===================================================================
	Procedure AgregarCabecera(loRes, lcCabecera, lnTipoNota, lnIdbAdm) 
	*===================================================================
		Local loRs as Adodb.Recordset, loRsCabecera as Adodb.Recordset
		Local lcLiteralMotivo, lnIdMotivo, lnIdCuenta, lnIdSubCuenta, lnIdbImpContable 
		Local lnCategIVAProv, lnIdTipoCompDet, lnPrefijo, lcTipoMotivo
		Local lnIdMaterializacion, lnNroCai, ldFhVtoCai, lcEmision

		If This.IsOK
			loRs 			= This.Res.GetRs(This.Nomtabla)
			If !InList(lnTipoNota,TIPOCOMPDET_NOTAS_PF_NDON, TIPOCOMPDET_NOTAS_PF_NDV) 
				loRsCabecera 	= loRes.GetRs(lcCabecera)
			EndIf
		EndIf

		If This.IsOK
			DO case
				Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDOC 
					lnIdMaterializacion = This.BuscarIdMaterializacionCOM(Descuentos.IdDescOC)
					lcTipoMotivo = "D"
				Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDON 
					If CuotasPendientes.IdMaterializa = 1 Or CuotasPendientes.IdMaterializa = 4 then 
						This.Err.SetNew( 228, 'No se espera este tipo de materialización')
					Else
						lnIdMaterializacion = CuotasPendientes.IdMaterializa - 1 
					EndIf
					lcTipoMotivo = "N"
				Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDV 
					lnIdMaterializacion = ND_DAIH 
					lcTipoMotivo = "M" 
				Otherwise
					lnIdMaterializacion = This.BuscarIdMaterializacionMNO(loRsCabecera.Fields("IdEmpresa").Value, lnTipoNota)	
					lcTipoMotivo = "M"
			EndCase
			If lnIdMaterializacion = ND_DAIH
				This.IdTipoComp = TIPOCOMPNOTAS_DBEMP
			Else
				This.IdTipoComp = TIPOCOMPNOTAS_PF
				This.HayProforma = .T.
			EndIf
		EndIf
		
		If This.IsOk
			loRs.AddNew 
			If !InList(lnTipoNota,TIPOCOMPDET_NOTAS_PF_NDON, TIPOCOMPDET_NOTAS_PF_NDV) 
				loRs.Fields("IdEmpresa").Value 		= loRsCabecera.Fields("IdEmpresa").Value
				loRs.Fields("IdRegion").Value 		= loRsCabecera.Fields("IdRegion").Value
				loRs.Fields("Idb").Value 			= loRsCabecera.Fields("Idb").Value
				loRs.Fields("Idp").Value 			= loRsCabecera.Fields("Idp").Value
				loRs.Fields("Division").Value 		= loRsCabecera.Fields("Division").Value
				loRs.Fields("IdMonedaComp").Value 	= loRsCabecera.Fields("IdMonedaComp").Value
				loRs.Fields("ValorConv").Value 		= loRsCabecera.Fields("ValorConv").Value
				loRs.Fields("FhVigencia").Value		= loRsCabecera.Fields("FhVtoBoleto").Value
				loRs.Fields("FhGeneracion").Value 	= loRsCabecera.Fields("FhGeneracion").Value
				loRs.Fields("Responsable").Value 	= loRsCabecera.Fields("Responsable").Value 

				If loRes.IsTable("Ajuste")
					With loRes.GetRs("Ajuste")
						loRs.Fields("FhGeneracion").Value 	= .Fields("FhGeneracion").Value
						loRs.Fields("Responsable").Value 	= .Fields("Responsable").Value
					EndWith
				EndIf		
			Else 
				DO case 
					Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDON 
						loRs.Fields("IdEmpresa").Value 		= CuotasPendientes.IdEmpresa
						loRs.Fields("IdRegion").Value 		= CuotasPendientes.IdRegion
						loRs.Fields("Idb").Value 			= lnIdbAdm 
						loRs.Fields("Idp").Value 			= CuotasPendientes.Idp
						loRs.Fields("Division").Value 		= CuotasPendientes.Division
						loRs.Fields("IdMonedaComp").Value 	= CuotasPendientes.IdMoneda
						loRs.Fields("ValorConv").Value 		= CuotasPendientes.ValorConv
						loRs.Fields("FhVigencia").Value		= CuotasPendientes.FhVigencia
						loRs.Fields("FhGeneracion").Value 	= CuotasPendientes.FhVigencia
						loRs.Fields("Responsable").Value 	= This.Global.Usuario
					Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDV 
						loRs.Fields("IdEmpresa").Value 		= DevProv.IdEmpresa 
						loRs.Fields("IdRegion").Value 		= DevProv.IdRegion 
						loRs.Fields("Idb").Value 			= DevProv.Idb 
						loRs.Fields("Idp").Value 			= DevProv.Idp 
						loRs.Fields("Division").Value 		= DevProv.Division 
						loRs.Fields("IdMonedaComp").Value 	= DevProv.IdMoneda 
						loRs.Fields("ValorConv").Value 		= DevProv.ValorConv 
						loRs.Fields("FhVigencia").Value		= DevProv.FhVigencia 
						loRs.Fields("FhGeneracion").Value 	= DevProv.FhGeneracion 
						loRs.Fields("Responsable").Value 	= This.Global.Usuario
				EndCase
			EndIf

			loRs.Fields("IdTipoComp").Value		= This.IdTipoComp
			loRs.Fields("TipoNota").Value		= lnTipoNota
			loRs.Fields("Estado").Value 		= "G"
			loRs.Fields("TipoMotivo").Value 	= lcTipoMotivo
			
			*--Ver Seba 18/08/2004
			
			
			If lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDON 
				loRs.Fields("Descrip").Value		= Alltrim(CuotasPendientes.DescripAcuerdo)
			Else
				loRs.Fields("Descrip").Value		= Null
			Endif
			
			*--
			
			loRs.Fields("FhComprobante").Value	= Null
			loRs.Fields("FhImpContable").Value 	= Null
			loRs.Fields("IdTipoCompR").Value 	= Null
			loRs.Fields("IdbR").Value 			= Null
			loRs.Fields("IdNotaR").Value 		= Null
			loRs.Fields("DtoAsociado").Value 	= Null

			If This.isok And !Empty(This.CampoIdInterno)
				If This.ObtenerIdInterno()
					loRs.Fields("IdNota").Value 	= This.IdInterno
				EndIf
			Endif

			If This.IsOk
				This.CargarDatosLegales(lnIdbAdm)
			EndIf
		EndIf

		If This.isok
			DO case
				Case lcTipoMotivo = "M"
					lcLiteralMotivo = This.CodigoLiteralMotivoMNO(lnTipoNota)
					If !Empty(lcLiteralMotivo)
						This.ObtenerMotivoCom(loRs.Fields("IdEmpresa").Value, loRs.Fields("IdRegion").Value,;
							lcLiteralMotivo, lnTipoNota, @lnIdMotivo, @lnIdCuenta, @lnIdSubCuenta, @lnIdbImpContable)
						If This.isok
							If lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDV
								loRs.Fields("IdMotivo").Value 		= DevProv.IdMotivo 
							Else 
								loRs.Fields("IdMotivo").Value 		= Iif(IsNull(lnIdMotivo), 0, lnIdMotivo) 
							EndIf
							loRs.Fields("IdCuenta").Value 		= Iif(IsNull(lnIdCuenta), 0, lnIdCuenta) 
							loRs.Fields("IdSubCuenta").Value 	= Iif(IsNull(lnIdSubCuenta), 0, lnIdSubCuenta) 
							loRs.Fields("IdbImpContable").Value = lnIdbImpContable
						EndIf
					EndIf
				Case lcTipoMotivo = "D"
					loRs.Fields("IdMotivo").Value 		= Iif(IsNull(Descuentos.IdMotivo), 0, Descuentos.IdMotivo) 
					loRs.Fields("IdCuenta").Value 		= Iif(IsNull(Descuentos.IdCuenta), 0, Descuentos.IdCuenta) 
					loRs.Fields("IdSubCuenta").Value 	= Iif(IsNull(Descuentos.IdSubCuenta), 0, Descuentos.IdSubCuenta)
					loRs.Fields("DtoAsociado").Value	= Descuentos.IdDescOC								
				
				Case lcTipoMotivo = "N"
					loRs.Fields("IdMotivo").Value 		= Iif(IsNull(CuotasPendientes.IdMotivo), 0, CuotasPendientes.IdMotivo) 
					loRs.Fields("IdCuenta").Value 		= Iif(IsNull(CuotasPendientes.IdCuenta), 0, CuotasPendientes.IdCuenta) 
					loRs.Fields("IdSubCuenta").Value 	= Iif(IsNull(CuotasPendientes.IdSubCuenta), 0, CuotasPendientes.IdSubCuenta) 
					loRs.Fields("IdbImpContable").Value = CuotasPendientes.IdbAdmin 
			EndCase
		Endif

		loRs = Null
	EndProc

	*===================================================================
	Function CargarDatosProveedor()
	*===================================================================
		Local loRs as ADODB.Recordset
		Local lcXmlProv
	
		loRs = This.Res.GetRs(This.Nomtabla)

		*-- Busco datos del proveedor para grabar en FACNdNcEmp
		If This.IsOk And Not(This.Idp = loRs.Fields("Idp").Value and This.Division = loRs.Fields("Division").Value) 
			This.Idp = loRs.Fields("Idp").Value 
			This.Division = loRs.Fields("Division").Value 
			lcXmlProv = This.InvocarOtraAPP( "DS.ADO", "MNP", "ProvDivCom", "LeerDatosFact", loRs.Fields("Idp").Value, loRs.Fields("Division").Value, loRs.Fields("IdEmpresa").Value, loRs.Fields("IdRegion").Value ) 
			
			If Used("ProvDivCom")
				USE in ProvDivCom
			EndIf
			
			With This.Global.GetResource()
				.Defaulttabletype = "C"
				.Load(lcXmlProv)
			EndWith
			
			If This.IsOk And Reccount("ProvDivCom") = 0
				This.Err.SetNew( 219, "No se pudieron obtener los datos del proveedor" )
			Endif
		Endif	

		If This.IsOk
			If Reccount("ProvDivCom") = 1
				loRs.Fields("RazonSocial").Value	= ProvDivCom.RazonSocial
				loRs.Fields("Cuit").Value			= ProvDivCom.Cuit
				loRs.Fields("Calle").Value			= ProvDivCom.Calle
				loRs.Fields("Nro").Value 			= ProvDivCom.Numero
				loRs.Fields("Piso").Value			= ProvDivCom.Piso
				loRs.Fields("Oficina").Value		= ProvDivCom.Oficina
				loRs.Fields("IdPais").Value 		= ProvDivCom.IdPais
				loRs.Fields("IdOrden").Value 		= ProvDivCom.IdOrden
				loRs.Fields("CPostal").Value 		= ProvDivCom.CPostal
				loRs.Fields("IdCategIVA").Value 	= ProvDivCom.IdCategIVA
				loRs.Fields("TelProveedor").Value 	= ProvDivCom.TelProveedor
			EndIf
		EndIf
		
		lcXmlProv 	= Null
		loRs		= Null
		
	EndFunc

	*===================================================================
	Function CargarDatosLegales(lnIdbAdm)
	*===================================================================
		Local loRs as ADODB.Recordset, loRsNotaDoc as ADODB.Recordset
		Local lnCategIVAProv, lnIdTipoCompDet
		Local lnNroCAI, ldFhVtoCAI, lcEmision, ldFhImpContable 

		loRs = This.Res.GetRs(This.Nomtabla)
 	
		If This.IsOk and Empty(lnIdbAdm)
			lnIdbAdm = This.ObtenerAdminReg(loRs.Fields("IdEmpresa").Value, loRs.Fields("IdRegion").Value)
		EndIf

		If This.IsOk
			If This.IdTipoComp = TIPOCOMPNOTAS_PF
				loRs.Fields("IdTipoCompDet").Value	= loRs.Fields("TipoNota").Value
				loRs.Fields("Prefijo").Value		= This.CC
				loRs.Fields("NroNota").Value		= This.IdInterno
				This.NroCai 	= Null
				This.FhVtoCai	= Null
				This.Emision	= Null
			Else && TIPOCOMPNOTAS_DBEMP, TIPOCOMPNOTAS_CREMP
				If This.IsOk and Not(This.Idp = loRs.Fields("Idp").Value and This.Division = loRs.Fields("Division").Value ;
									And This.IdTipoComp = loRs.Fields("IdTipoComp").Value ) 
					lnCategIVAProv = This.ObtenerCategIVAProv(loRs.Fields("Idp").Value)
					If This.IsOk
						lnIdTipoCompDet 	= This.ObtenerIdTipoCompDet(lnCategIVAProv, This.IdTipoComp)
						This.IdTipoCompDet = lnIdTipoCompDet && Agregado por Daniel Lacunza el 19/04/2006
					EndIf
					If This.IsOk and This.NumeracionLegal and (This.IdTipoCompDet <> lnIdTipoCompDet)
						&& Comentado y agregado arriba por Daniel Lacunza el 19/04/2006
						&& REVISAR cuando se pone NumeracionLegal en False, porque grabaría IdTipoCompDet con 0. 
						* ==================================================
						*This.IdTipoCompDet = lnIdTipoCompDet
						* ==================================================						This.Prefijo = This.ObtenerPrefijoLegal(loRs.Fields("IdEmpresa").Value, this.IdTipoCompDet, lnIdbAdm)
						If This.IsOk And Empty(This.Prefijo)
							This.GeneraCtaCte 		= .F.
							This.GeneraAsiento 		= .F.
							This.NumeracionLegal 	= .F. 
							This.NroCai 	= Null
							This.FhVtoCai	= Null
							This.Emision	= Null
						ENDIF

						IF this.IsOk AND INLIST(loRs.Fields("Estado").Value, ESTADO_NDNC_PEND_COMPRAS, ESTADO_NDNC_PEND_FACTURACION, ESTADO_NDNC_PEND_IMPUESTOS)
							This.GeneraCtaCte 			= .F.
							This.GeneraAsiento 			= .F.
							This.NumeracionLegal 		= .F. 
							This.FhVtoCai				= Null
							This.Emision				= Null
							This.NroCai 				= Null
						endif

*
* Falta ver el lugar donde actualizar el estado para tener uno distinto

						If This.IsOk And This.NumeracionLegal
							* Obtener el NroCAI y la Fecha de Vto del CAI.
							* CDB
							If This.IsOk
								ldFhImpContable = This.ObtenerFhImpContable(lnIdbAdm)
							EndIf
							* CDB
							This.TraerDatosCAI( lnIdbAdm, This.IdTipoComp, This.IdTipoCompDet, ldFhImpContable , @lnNroCAI, @ldFhVtoCAI, @lcEmision )
							If This.IsOk
								This.NroCai 	= lnNroCAI
								This.FhVtoCai	= ldFhVtoCAI
								This.Emision	= lcEmision
							EndIf
						EndIf
					EndIf
				EndIf
				If This.IsOk
					This.CargarDatosProveedor()
				EndIf
				If This.IsOK
					loRs.Fields("IdTipoCompDet").Value	= this.IdTipoCompDet
					loRs.Fields("Prefijo").Value		= This.Prefijo
					loRs.Fields("NroNota").Value		= 0
				EndIf
			EndIf
			** If modificado por Daniel Lacunza el 19/04/2006
			** Se agregó esta validación para que solamente se grabe
			** el Nro de CAI y la fecha vto CAI si está habilitado 
			** el grabado de la numeración legal
			*If This.IsOk
			If This.IsOk and This.NumeracionLegal
				loRs.Fields("NroCai").Value 		= This.NroCai
				loRs.Fields("FhVtoCai").Value		= This.FhVtoCai
				loRs.Fields("Emision").Value		= This.Emision
			EndIf
		EndIf
		
		loRs = Null

	EndFunc

	*===================================================================
	Function i_AprobarNotas(lcXml,lnIdEmpresa,lnIdRegion)
	*===================================================================
	Local Myres as Object
	Local lnSaldo, lnIdpAnt, lnDivisionAnt, lnArrastre, lcXmlRet , loEntCtaCte 

		myres = This.Global.GetResource()
		myres.DefaultTableType = "C"
		myres.SetTableDef(0,,,"Notas", "IdTipoComp I, CC I, idb I, IdNota I, Idp I, Division I, Importe Y, TS C(24), Generado C(1)" )
		myres.Load(lcXml) 
		myres = null

		Select Notas
		Index on STR(idp,6) + STR(division,2) TAG Ppal
		lnIdPAnt = 0
		lnDivisionAnt = 0
		lnArrastre = 0

		scan
			if lnIdPAnt <> Notas.idp or lnDivisionAnt <> Notas.division
				lnIdPAnt =  Notas.idp
				lnDivisionAnt = Notas.division
				lnArrastre = 0
			endif

			loEntCtaCte = This.CrearNuevaEnt("CtaCte")
			If Not This.isok
				This.err.SetFrom(loEntCtaCte.err, loEntCtaCte.err.Value)
			Endif

			IF this.isok
				lnSaldo = VAL(loEntCtaCte.i_ListarDeuda_ON(lnIdEmpresa, lnIdRegion, Notas.Idp,Notas.Division,"N") )
			endif	
*			lnSaldo = VAL(this.InvocarOtraApp(,"FAC","CtaCte","ListarDeuda_ON",lnIdEmpresa,lnIdRegion,Notas.Idp,Notas.Division,"N"))
			IF this.isok
				if - lnSaldo > Notas.Importe + lnArrastre 
					This.CambiarEstado(Notas.IdTipoComp, Notas.idb, Notas.IdNota, "W" ,Notas.Ts)
					IF This.isok
						replace Notas.Generado With "A"
						lnArrastre = lnArrastre + Notas.Importe
					ENDIF
				ELSE
					This.CambiarEstado(Notas.IdTipoComp, Notas.idb, Notas.IdNota, "I" ,Notas.Ts)
					IF This.isok
						replace Notas.Generado With "I"
					ENDIF
				Endif
			endif
		Endscan

		lcXmlRet = null
		loEntCtaCte = null 
		
		IF this.isok
			Myres = This.Global.GetResource()
			Myres.DefaultTableType = "C" 
			Myres.ReqFormats = "TS.ATT" 
			Myres.AddCursor("Notas") 
			lcXmlRet = myres.Save()
		endif

		 Myres = null
		
		Return lcXmlRet
	EndFunc
	*===================================================================
	Function CambiarEstado(lnIdTipoComp,lnIdb,lnIdNota,lcEstado,lcTs)
	*===================================================================
		If Not This.procejecutar("CambiarEstado",lnIdTipoComp,lnIdb,lnIdNota,lcEstado,lcTs)
			This.Err.setfrom( This.Err, This.Err.Value)
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc
		
	*===================================================================
	Function i_CambiarEstadoXML(lcXml,lcTag,lcEstado)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If Not This.procejecutar("CambiarEstadoX",lcXml,lcTag,lcEstado)
			This.err.setnew( , 'No se pudo actualizar el estado')
		Endif
		Return Iif(This.isok, '', Null)
	EndFunc

	*===================================================================	
	Function i_CambiarEstadoconLog(lnidTipoComp,lnidb,lnIdNota,lcEstado,lcTs,lcXML)
	*===================================================================
		LOCAL lcResult
		lcResult = This.InvocarT("t_CambiarEstadoconLog",lnidTipoComp,lnidb,lnIdNota,lcEstado,lcTs,lcXML)
		Return lcResult
	endfunc

	*===================================================================
	Function t_CambiarEstadoconLog(lnidTipoComp,lnidb,lnIdNota,lcEstado,lcTs,lcXML)
	*===================================================================
		This.CambiarEstado(lnidTipoComp,lnidb,lnIdNota,lcEstado,lcTs)		
		if This.isok
	 		This.LogAutorizaDb(lnIdTipoComp, lnIdb, lnIdNota,lcEstado,lcXML)
		Endif			

		Return Iif(This.IsOk,'',Null)
	endfunc

	*===================================================================
	Function ValidarSaldoCC(lnIdEmpresa,lnIdRegion,lnIdp,lnDivision,lnImporte)
	*==================================================================
		Local lnSaldo , loCtaCte
	
		loCtaCte = This.CrearNuevaEnt("CtaCte")
		lnSaldo = loCtaCte.i_ListarDeuda_ON(lnIdEmpresa,lnIdRegion,lnIdp,lnDivision,"N")
		
		loCtaCte = null
	
		IF this.isok
			if - VAL(lnSaldo) > lnImporte 
				RETURN .t.
			ELSE
				RETURN .f.
			Endif
		endif
	EndFunc

	*===================================================================
	Function PrepararND(loRes, lcNotasAGenerar, lcXmlNotas, lcXmlCtaCte, lcXmlAsiento, lcPais, lnPrecioBulto, lnPorcBulto)
	*==================================================================
	** lcNotasAGenerar 	A-Ajuste, C-Dto.Caja, D-Descarga, O-Dto en OC 
		Local lnNroNota, lnporcIVA, lnidimp, lcCabecera 
		Local lnIdEmpresa, lnIdRegion, lnIdb, lnIdMov, lnIdp, lnDivision
		Local lnIdbAdm
		Local lnNroCai, ldFhVtoCai, lcEmision, lnPrefijo
		Local loRsCab as ADODB.Recordset 

		lnNroNota = 0 
		
		lcXmlNotas = ""
		lcXmlCtaCte = ""
		lcXmlAsiento = ""
		
		*-- obtengo el IVA 
		If This.IsOk
			This.ObtenerIvaCompras(@lnIdImp, @lnPorcIVA) 
		Endif

		If This.isok
			This.NuevoCompletoVacio() 
		EndIf

		If This.IsOk
			loRsCab = This.Res.GetRs(This.NomTabla)
		EndIf

		If This.isok
			This.PrepararSubEnt() 
		Endif

		*-- DeterminarCAB 
		If loRes.IsTable("FacProvS")
			lcCabecera = "FacProvS"
		Else
			lcCabecera = "FacProvC"
		Endif

		With loRes.GetRs(lcCabecera)
			If .RecordCount = 1
				lnIdb			= .Fields("Idb").Value
				lnIdMov			= .Fields("IdMovP").Value
				lnIdEmpresa 	= .Fields("IdEmpresa").Value
				lnIdRegion		= .Fields("IdRegion").Value
			EndIf
		EndWith
		
		If This.IsOk and Empty(This.CC)
			This.CC = This.ObtenerCC(lnIdb)
		EndIf
		
		*-- obtengo la administración de la región 
		If This.IsOk
			lnIdbAdm = This.ObtenerAdminReg(lnidempresa, lnidregion)
		EndIf

		** Generar la ND por Ajuste Al BP 
		If This.IsOk And "A" $ lcNotasAGenerar
			This.PrepararNDAjuste(loRes, lnIdImp, lnporcIVA, lnIdbadm, lcCabecera, lnIdb, lnIdMov) 
		EndIf

		** Generar la ND por Descarga Al BP 
		If This.IsOk And "D" $ lcNotasAGenerar
			This.PrepararNDDescarga(loRes, lnIdImp, lnporcIVA, lnIdbadm, lcCabecera, lnIdb, lnIdMov, lnPrecioBulto, lnPorcBulto )
		EndIf

		** Generar la ND por Dto en OC Al BP 
		If This.IsOk And "O" $ lcNotasAGenerar
			This.PrepararNDDescOC(loRes, lnIdImp, lnporcIVA, lnIdbadm, lcCabecera, lnIdb, lnIdMov) 
		EndIf	

		** Generar la ND por Dto.Caja Al BP 
		If This.IsOk And "C" $ lcNotasAGenerar
			This.PrepararNDDtoCaja(loRes, lnIdImp, lnporcIVA, lnIdbadm, lcCabecera, lnIdb, lnIdMov) 
		EndIf

		** Cargar Datos de Retenciones de la Nota 
		If This.IsOk And This.UsaManliba 
			With This.SubEnt[7] && Retenciones
				.CargarRetencionesNota()
				If Not .IsOk
					This.Err.SetFrom(.Err, .Err.Value )
				EndIf
			EndWith
		EndIf

		If This.IsOk And This.HayNotas()
			If This.IsOk And (This.GeneraAsiento or This.HayProforma)
				lcXmlAsiento = This.GenerarXmlAsiento(lnIdbAdm)
			EndIf
			If This.IsOk And (This.GeneraCtaCte or This.HayProforma)
				lcXmlCtaCte  = This.PrepararCtaCte() 
			EndIf
			If This.IsOk
				lcXmlNotas = This.Res.Save(This.Nomtabla)
			Endif

			*-- Solo si esta grabando en tablas temporales ...
			If This.isok And This.UsaManliba
				*-- Prepara para grabar en tablas temporales ...
				This.PrepGuardarMAN(beTipoValInse)
				*-- Llamo al insertar de detalles en Manliba ...
				If This.isok
					This.InsertarTmp()
				Endif
			Endif
		EndIf

		If Used("ProvDivCom")
			USE in ProvDivCom
		EndIf

		Return This.IsOk
	EndFunc

	*=================================================================
	Function HayNotas()
	*=================================================================
		Local loRs as ADODB.Recordset
		Local lbHayNotas
		LOCAL LNCANT

		lnCant = 0
		loRs = This.Res.GetRs(This.NomTabla)
		If loRs.RecordCount > 0
			lbHayNotas = .T.
		Else
			lbHayNotas = .F.
		EndIf
		
		loRs = Null
		
		Return lbHayNotas
		
	EndFunc
	
	*=================================================================
	Function ActualizarND(lnIdTemp, lcXml, lcXmlCtaCte, lcXmlAsiento)
	*=================================================================
		This.IdTemp = lnIdTemp
		This.ClaseDsc = "DscEntMult"
		
		** Invoca al T_Insertar con lcIRA = "A" porque son ND asociadas a un BP
		This.T_Insertar(lcXml, lcXmlCtaCte, "A", lcXmlAsiento, .F., .F.) 
		
		If This.IsOk
			lcXml = This.PrepararNotas() 
		EndIf
		
		* Return This.IsOk
		Return Iif(This.IsOk,lcXml,Null)
	EndFunc		

	*=================================================================
	Function PrepararNotas()
	*=================================================================
		Local loRs As adodb.recordset
		Local lnIdTipoComp, lnIdb, lnIdNota, lnPrefijo, lnNroNota, lnIdTipoCompDet 
		Local lcXml , loResNotas
		       

 		Create Cursor Notas(idtipocomp I, idb I, idnota I, prefijo I, nronota I, idtipocompdet I) 

		With This.Res.GetRs(This.NomTabla)
			If .RecordCount() > 0
				.MoveFirst
				Do While Not .Eof
					lnIdTipoComp	= .Fields("IdTipoComp").Value
					lnIdb			= .Fields("Idb").Value
					lnIdNota		= .Fields("IdNota").Value
					lnPrefijo		= .Fields("Prefijo").Value
					lnNroNota 		= .Fields("NroNota").Value
					lnIdTipoCompDet	= .Fields("TipoNota").Value
					Insert Into Notas(idtipocomp, idb, idnota, prefijo, nronota, idtipocompdet); 
					Values (lnIdTipoComp, lnIdb, lnIdNota, lnPrefijo, lnNroNota, lnIdTipoCompDet) 
					.MoveNext
				Enddo
				.MoveFirst
			Endif
		EndWith

		loResNotas        				= This.Global.GetResource()
		loResNotas.ReqFormats 			= 'TS.ATT'
		loResNotas.DefaultTableType 	= 'C'
		loResNotas.AddCursor('Notas') 

		If This.IsOk
			lcXml = loResNotas.Save() 
		EndIf
				
		If Used("Notas")
			USE IN Notas
		EndIf

		loRs 		= Null 
		loResNotas 	= Null 

		Return Iif(This.IsOk,lcXml,Null)
	EndFunc		

	*===================================================================
	Function PrepararNDAjuste(loRes, lnIdImp, lnporcIVA, lnIdbAdm, lcCabecera, lnidbfact, lnidmovfact)
	*==================================================================
		Local loRs As adodb.recordset, loRsMotivos As adodb.recordset 
		Local lnTipoNota, loRsIVA as adodb.recordset		

		lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDBP
		
		If This.isok
			loRs 		= This.Res.GetRs(This.Nomtabla)
			loRsMotivos = This.Res.GetRs("NotaMotivo")
			loRsIVA	 	= This.Res.GetRs("NotaTotalIVA")
		Endif

		If This.isok
			This.AgregarCabecera(loRes, lcCabecera, lnTipoNota, lnIdbAdm)
		Endif

		*!* Recorrer AjusteMotivos (IdMotivoCom) e insertar en NotaMotivo todos los (IdMotivoCom) 
		If This.IsOk
			With loRes.GetRs("AjusteMotivos")
				If .RecordCount > 0
					.MoveFirst
					Do While Not .Eof
						This.AgregarRegistro(loRsMotivos)
						loRsMotivos.Fields("IdMotivoCom").Value = .Fields("IdMotivoCom").Value 
						.MoveNext
					Enddo
				Endif
			EndWith
		EndIf

		If This.IsOk
			This.AgregarDocAsoc(TIPOCOMP_BOLETOPAGO, lnidbFact, lnIdMovFact, null)
			If Not This.isok
				This.err.SetFrom(This.err, This.err.Value)
			Endif
		Endif

		If This.isok
			* Cargar Totales Débito
			With This.SubEnt[1]
				.CopiarDatos(loRes, "AjusteTotProvVal", "AjusteTotProvValVar", -1, .T., This.IdTipoComp, This.Idb, This.IdInterno)
				If Not .isok
					This.err.SetFrom(.err, .err.Value)
				Endif
			EndWith
			* Fin Carga de Totales Débito
		EndIf

		If This.IsOk
			* Agrega totales por IVA
			With loRes.GetRs("AjusteTotProvIva")
				If .Recordcount > 0
					.Movefirst
					DO While not .EOF
						This.AgregarRegistro(loRsIVA) 
						loRsIVA.Fields("IDIMP").Value	 			= .Fields("IDIMP").Value 
						loRsIVA.Fields("IMPORTE").Value	 			= .Fields("IMPORTE").Value * (-1)
						loRsIVA.Fields("IMPORTEBASE").Value	 		= .Fields("IMPORTEBASE").Value * (-1)
						loRsIVA.Fields("IVA").Value	 				= .Fields("IVA").Value * (-1)
						loRsIVA.Fields("IVABASE").Value	 			= .Fields("IVABASE").Value * (-1)
						.MoveNext		
					EndDo
				EndIf
			EndWith 
		EndIf

		loRs 		= Null 
		loRsMotivos = Null 
		loRsIVA	 	= Null

		
		Return This.IsOk
	Endfunc

	*===================================================================
	Function PrepararNDDescOC(loRes, lnidImp, lnporcIVA, lnIdbAdm, lcCabecera, lnidbfact, lnidmovfact) 
	*==================================================================
		Local loRs As adodb.recordset, loRsSS As adodb.recordset, loRsIVA As adodb.recordset 
		Local loRsFijo As adodb.recordset, loRsArt As adodb.recordset 
		Local loRsTot As adodb.recordset
		Local lnIdConcepto, lnIdSubCuenta, lnSSant
*!*			Local lcCabecera, lnidb, lnIdMov, lnPrefijo, ldFechaSvr, lcResponsable, lnporcIVA 
		Local lnSumaSs, lnSumaSSB, lnSumaConcepto, lnSumaConceptoB, lnIva, lnIvaB 
		Local lnTipoNota 

		lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDOC 
		
		If This.isok
			loRs		= This.Res.GetRs(This.Nomtabla)
			loRsIVA	 	= This.Res.GetRs("NotaTotalIVA")
			loRsSS	 	= This.Res.GetRs("NotaTotalSS")
			loRsFijo 	= This.Res.GetRs("FACNotaFijo")
			loRsTot 	= loRes.GetRs("TraerTotalValVar")
			loRsArt 	= loRes.GetRs("TraerxArtValVar")
			loRsArt.Sort = "SS ASC"
		Endif

		If This.IsOk
			* Modificado por Diego Piña - 22/07/2008 - Los mayores a 1999 son impuestos.
			loRsTot.Filter = "IdConcepto > " + Alltrim(Str( CONCEPTO_MAXIMO_IMPUESTOS )) + " and IdConcepto < " + Alltrim(Str( CONCEPTO_MINIMO_IMPUESTOS ))
			If loRsTot.RecordCount > 0
				loRsTot.MoveFirst 
				DO While Not loRsTot.EOF
					lnIdConcepto = loRsTot.Fields("IdConcepto").Value 
					Select Descuentos
					Seek lnIdConcepto
					If Found()
						lnIdConcepto = Descuentos.IdConcepto
						lnIdSubCuenta = Descuentos.IdSubCuenta

						If This.isok
							This.AgregarCabecera(loRes, lcCabecera, lnTipoNota, lnIdbAdm) 
						Endif
						
						lnSumaConcepto  = 0
						lnSumaConceptoB = 0	
						If Not Isnull(lnIdSubCuenta) And Not Empty(lnIdSubCuenta)
							lnSumaConcepto 	= loRsTot.Fields("Importe").Value
							lnSumaConceptoB = loRsTot.Fields("ImporteBase").Value
						Else
							loRsArt.Filter = "IdConcepto = " + Alltrim(Str(lnIdConcepto))
							If loRsArt.RecordCount > 0
								loRsArt.MoveFirst
								Do While (Not loRsArt.Eof)
									lnSSant = loRsArt.Fields("SS").Value
									lnSumaSs  = 0
									lnSumaSSB = 0
									Do While (Not loRsArt.Eof) And (loRsArt.Fields("SS").Value = lnSSant)
										lnSumaSs  = lnSumaSs  + loRsArt.Fields("Importe").Value
										lnSumaSSB = lnSumaSSB + loRsArt.Fields("ImporteBase").Value
										loRsArt.MoveNext
									Enddo
									If Not Empty(lnSumaSSB)
										This.AgregarRegistro(loRsSS) 
										loRsSS.Fields("IdbImpContable").Value 	= loRsSS.Fields("Idb").Value
										loRsSS.Fields("SS").Value 				= lnSSant
										loRsSS.Fields("Importe").Value 			= Round(lnSumaSs, REDONDEO_TOTAL )
										loRsSS.Fields("ImporteBase").Value 		= Round(lnSumaSSB, REDONDEO_TOTAL )
										* NOTA Esteban Martínez 11/04/2003 
										* Se setean el IVAExento y el IVAExentoBase en 0, porque el agregado de estas columnas en la tabla 
										* FACdTotalValorImpVarNSS hacía que funcionaran mal los reportes que suman 
										* Importe + IVAExento e ImporteBase + IVAExentoBase, ya que sumaba el Importe + Null. 
										* Con este cambio suman el Importe + 0, y funcionan Ok 
										loRsSS.Fields("IVAExento").Value 		= 0 
										loRsSS.Fields("IVAExentoBase").Value 	= 0 
										* FIN NOTA Esteban Martínez 11/04/2003 
										* 20/06/2003 
										* Se setean el ImpInt y el ImpIntBase en 0, 
										* porque sino da error en la generación del Asiento 
										loRsSS.Fields("ImpInt").Value 		= 0 
										loRsSS.Fields("ImpIntBase").Value 	= 0 
										* FIN 20/06/2003 
									Endif
									lnSumaConcepto  = lnSumaConcepto  + lnSumaSs
									lnSumaConceptoB = lnSumaConceptoB + lnSumaSSB
								Enddo
							Endif
							loRsArt.Filter = ""					
						EndIf

						If This.isok
							This.AgregarMotivoCom("C")
						Endif

						If This.isok
							This.AgregarDocAsoc(TIPOCOMP_BOLETOPAGO, lnidbfact, lnidmovfact, null) 
						Endif

						If This.isok
							lnSumaConcepto	= Round(lnSumaConcepto, REDONDEO_TOTAL )
							lnSumaConceptoB	= Round(lnSumaConceptoB, REDONDEO_TOTAL )
							lnIva			= Round(lnSumaConcepto  * lnporcIVA / 100, REDONDEO_TOTAL )
							lnIvaB			= Round(lnSumaConceptoB * lnporcIVA / 100, REDONDEO_TOTAL )
							This.AgregarRegistro(loRsFijo) 
							loRsFijo.Fields("CFACTSIMPIMP").Value 		= lnSumaConcepto
							loRsFijo.Fields("CFACTSIMPIMPBASE").Value 	= lnSumaConceptoB
							loRsFijo.Fields("IVAIMP").Value 			= lnIva
							loRsFijo.Fields("IVAIMPBASE").Value 		= lnIvaB
							loRsFijo.Fields("TOTALIMP").Value 			= lnSumaConcepto  + lnIva
							loRsFijo.Fields("TOTALIMPBASE").Value 		= lnSumaConceptoB + lnIvaB
							* NOTA Esteban Martínez 22/04/2003 
							* Se setean el IMPINTIMP y el IMPINTIMPBASE en 0, porque 
							* se modificó el Asiento y la Cuenta Corriente de Notas, entonces cuando sumaba 
							* CFACTSIMPIMPBASE + IMPINTIMPBASE de loRsNotaFijo y loRsCabTot respectivamente,  
							* hacía CFACTSIMPIMPBASE + Null. 
							* Con este cambio suman el CFACTSIMPIMPBASE + 0, y funciona Ok 
							loRsFijo.Fields("IMPINTIMP").Value 			= 0 
							loRsFijo.Fields("IMPINTIMPBASE").Value 		= 0 
							* FIN NOTA Esteban Martínez 22/04/2003 
							* NOTA Agrega el importe del IVA y la alicuota aplicada en la nueva subentidad E.B.
							This.AgregarRegistro(loRsIVA) 
							loRsIVA.Fields("IDIMP").Value	 			= lnidImp
							loRsIVA.Fields("IMPORTE").Value	 			= lnSumaConcepto
							loRsIVA.Fields("IMPORTEBASE").Value	 		= lnSumaConceptoB
							loRsIVA.Fields("IVA").Value	 				= lnIva
							loRsIVA.Fields("IVABASE").Value		 		= lnIvaB
							* FIN NOTA E.B. 29/08/03
						Endif
					EndIf
					loRsTot.MoveNext 
				EndDo
			EndIf
			loRsTot.Filter = ""
		EndIf

		loRs 		= Null
		loRsSS		= Null
		loRsIVA		= Null
		loRsFijo	= Null
		loRsArt		= Null
		loRsTot 	= Null

		Return This.IsOk
	Endfunc

	*===================================================================
	Function PrepararNDDtoCaja(loRes, lnIdImp, lnporcIVA, lnIdbAdm, lcCabecera, lnidbfact, lnidmovfact) 
	*==================================================================
		Local loRs As adodb.recordset, loRsSS As adodb.recordset, loRsFijo As adodb.recordset
		Local loRsArt As adodb.recordset, loRsIVA As adodb.recordset

		Local lnidb, lnIdMov, lnPrefijo 
		Local lnSumaSs, lnSumaSSB, lnSumaTotal, lnSumaTotalB, lnSSant
		
		Local lnIva, lnIvaB
		Local lnTipoNota

		lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDC
		
		If This.isok
			loRs 		= This.Res.GetRs(This.Nomtabla)
			loRsSS	 	= This.Res.GetRs("NotaTotalSS")
			loRsIVA	 	= This.Res.GetRs("NotaTotalIVA")
			loRsFijo 	= This.Res.GetRs("FACNotaFijo")
		Endif

		If This.isok
			This.AgregarCabecera(loRes, lcCabecera, lnTipoNota, lnIdbAdm)
		Endif

		If This.isok
			This.AgregarMotivoCom("J")
		Endif

		If This.isok
			This.AgregarDocAsoc(TIPOCOMP_BOLETOPAGO, lnidbFact, lnIdMovFact, null)
			If Not This.isok
				This.err.SetFrom(This.err, This.err.Value)
			Endif
		Endif

		If This.isok
			If Not Isnull(loRs.Fields("IdSubCuenta").Value ) And Not Empty(loRs.Fields("IdSubCuenta").Value)
				With loRes.GetRs("TraerTotalVal")
					lnSumaTotal		= .Fields("DTOCAJAIMP").Value
					lnSumaTotalB	= .Fields("DTOCAJAIMPBASE").Value
				Endwith
			Else
				If loRes.IsTable("TraerxArtVal")
					loRsArt = loRes.GetRs("TraerxArtVal")
					loRsArt.Sort = "SS ASC"
				Endif

				lnSumaTotal  = 0
				lnSumaTotalB = 0
				If loRsArt.RecordCount > 0
					loRsArt.MoveFirst
					Do While (Not loRsArt.Eof)
						lnSSant = loRsArt.Fields("SS").Value
						lnSumaSs  = 0
						lnSumaSSB = 0
						Do While (Not loRsArt.Eof) And (loRsArt.Fields("SS").Value = lnSSant)
							lnSumaSs  = lnSumaSs  + loRsArt.Fields("DTOCAJAIMP").Value
							lnSumaSSB = lnSumaSSB + loRsArt.Fields("DTOCAJAIMPBASE").Value
							loRsArt.MoveNext
						EndDo
						If Not Empty(lnSumaSSB)
							This.AgregarRegistro(loRsSS)
							loRsSS.Fields("IdbImpContable").Value 	= loRsSS.Fields("Idb").Value
							loRsSS.Fields("SS").Value 				= lnSSant
							loRsSS.Fields("Importe").Value 			= Round(lnSumaSs, REDONDEO_TOTAL )
							loRsSS.Fields("ImporteBase").Value 		= Round(lnSumaSSB, REDONDEO_TOTAL )
							* NOTA Esteban Martínez 11/04/2003 
							* Se setean el IVAExento y el IVAExentoBase en 0, porque el agregado de estas columnas en la tabla 
							* FACdTotalValorImpVarNSS hacía que funcionaran mal los reportes que suman 
							* Importe + IVAExento e ImporteBase + IVAExentoBase, ya que sumaba el Importe + Null. 
							* Con este cambio suman el Importe + 0, y funcionan Ok 
							loRsSS.Fields("IVAExento").Value 		= 0 
							loRsSS.Fields("IVAExentoBase").Value 	= 0 
							* FIN NOTA Esteban Martínez 11/04/2003 
							* 20/06/2003 
							* Se setean el ImpInt y el ImpIntBase en 0, 
							* porque sino da error en la generación del Asiento 
							loRsSS.Fields("ImpInt").Value 		= 0 
							loRsSS.Fields("ImpIntBase").Value 	= 0 
							* FIN 20/06/2003 
						Endif
						lnSumaTotal  = lnSumaTotal  + lnSumaSs
						lnSumaTotalB = lnSumaTotalB + lnSumaSSB
					Enddo
				Endif
			Endif
			If This.isok
				lnSumaTotal		= Round(lnSumaTotal,  REDONDEO_TOTAL )
				lnSumaTotalB	= Round(lnSumaTotalB, REDONDEO_TOTAL )
				lnIva			= Round(lnSumaTotal  * lnporcIVA / 100, REDONDEO_TOTAL )
				lnIvaB			= Round(lnSumaTotalB * lnporcIVA / 100, REDONDEO_TOTAL )
				This.AgregarRegistro(loRsFijo)
				loRsFijo.Fields("CFACTSIMPIMP").Value 		= lnSumaTotal
				loRsFijo.Fields("CFACTSIMPIMPBASE").Value 	= lnSumaTotalB
				loRsFijo.Fields("IVAIMP").Value 			= lnIva
				loRsFijo.Fields("IVAIMPBASE").Value 		= lnIvaB
				loRsFijo.Fields("TOTALIMP").Value 			= lnSumaTotal  + lnIva
				loRsFijo.Fields("TOTALIMPBASE").Value 		= lnSumaTotalB + lnIvaB
				* NOTA Esteban Martínez 22/04/2003 
				* Se setean el IMPINTIMP y el IMPINTIMPBASE en 0, porque 
				* se modificó el Asiento y la Cuenta Corriente de Notas, entonces cuando sumaba 
				* CFACTSIMPIMPBASE + IMPINTIMPBASE de loRsNotaFijo y loRsCabTot respectivamente,  
				* hacía CFACTSIMPIMPBASE + Null. 
				* Con este cambio suman el CFACTSIMPIMPBASE + 0, y funciona Ok 
				loRsFijo.Fields("IMPINTIMP").Value 			= 0 
				loRsFijo.Fields("IMPINTIMPBASE").Value 		= 0 
				* FIN NOTA Esteban Martínez 22/04/2003 
				* NOTA Agrega el importe del IVA y la alicuota aplicada en la nueva subentidad E.B.
				This.AgregarRegistro(loRsIVA) 
				loRsIVA.Fields("IDIMP").Value	 			= lnidImp
				loRsIVA.Fields("IMPORTE").Value	 			= lnSumaTotal
				loRsIVA.Fields("IMPORTEBASE").Value	 		= lnSumaTotalB
				loRsIVA.Fields("IVA").Value	 				= lnIva
				loRsIVA.Fields("IVABASE").Value		 		= lnIvaB
				* FIN NOTA E.B. 29/08/03
			Endif
		Endif

*!*			If This.IsOk
*!*				lnAsientoOrigen 	= This.CodAsientoOrigen(lnTipoNota)
*!*				lnAsientoDestino	= This.CodAsientoDestino(lnTipoNota)
*!*				lcIRA				= This.CodigoIRA(lnTipoNota)
*!*			EndIf

		loRs 		= Null
		loRsSS		= Null
		loRsIVA		= Null
		loRsFijo	= Null
		loRsArt		= Null
		
		Return This.IsOk
	Endfunc

	*===================================================================
	Function PrepararNDDescarga(loRes, lnIdImp, lnporcIVA, lnIdbAdm, lcCabecera, lnidbfact, lnidmovfact, lnPrecioBulto, lnPorcBulto)
	*==================================================================
		Local loRs As adodb.recordset, loRsSS As adodb.recordset, loRsFijo As adodb.recordset, loRsIVA As adodb.recordset
		Local lnSumaSs, lnSumaTotal, lnSSant
		Local loRsArt As adodb.recordset
		Local lnIva, lnIvaB
		Local lnCantBultos, lnCFactSimp
		LOCAL lnTipoNota , lnSumaTotalB 
		
	
		lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDD

		If This.isok
			If This.isok
				loRs 		= This.Res.GetRs(This.Nomtabla)
				loRsSS	 	= This.Res.GetRs("NotaTotalSS")
				loRsIVA	 	= This.Res.GetRs("NotaTotalIVA")
				loRsFijo 	= This.Res.GetRs("FACNotaFijo")
			Endif
		Endif

		If This.isok 
			This.AgregarCabecera(loRes, lcCabecera, lnTipoNota, lnIdbAdm)
		Endif

		If This.isok And loRes.IsTable("TraerxArtVal")
			loRsArt = loRes.GetRs("TraerxArtVal")
			loRsArt.Sort = "SS ASC"
		Endif

		If This.isok
			lnSumaTotal  = 0
			lnSumaTotalB = 0
			If loRsArt.RecordCount > 0
				loRsArt.MoveFirst
				Do While (Not loRsArt.Eof)
					lnSSant = loRsArt.Fields("SS").Value
					lnCantBultos = 0
					lnCFactSimp = 0
					lnSumaSs  = 0
					Do While (Not loRsArt.Eof) And (loRsArt.Fields("SS").Value = lnSSant)
						lnCantBultos = lnCantBultos + loRsArt.Fields("CANTIDAD").Value / loRsArt.Fields("UXB").Value
						lnCFactSimp  = lnCFactSimp + loRsArt.Fields("CFACTSIMPIMPBASE").Value 
						loRsArt.MoveNext
					EndDo
					If lnPrecioBulto <> 0
						lnSumaSs = lnCantBultos * lnPrecioBulto
					Else
						lnSumaSs = lnCFactSimp * lnPorcBulto / 100
					EndIf
					lnSumaSs = Round(lnSumaSs, REDONDEO_TOTAL )
					lnSumaTotal  = lnSumaTotal  + lnSumaSs
*					If Empty(loRs.Fields("IdSubCuenta").Value)  And Not Empty(lnCantBultos)
					If Empty(loRs.Fields("IdSubCuenta").Value) And Not Empty(lnSumaSs) And Not Empty(lnCantBultos)
						This.AgregarRegistro(loRsSS)
						loRsSS.Fields("IdbImpContable").Value 	= loRsSS.Fields("Idb").Value
						loRsSS.Fields("SS").Value 				= lnSSant
*						loRsSS.Fields("Importe").Value 			= Round(lnSumaSs, REDONDEO_TOTAL )
*						loRsSS.Fields("ImporteBase").Value 		= Round(lnSumaSs, REDONDEO_TOTAL )
						loRsSS.Fields("Importe").Value 			= lnSumaSs
						loRsSS.Fields("ImporteBase").Value 		= lnSumaSs
						* NOTA Esteban Martínez 11/04/2003 
						* Se setean el IVAExento y el IVAExentoBase en 0, porque el agregado de estas columnas en la tabla 
						* FACdTotalValorImpVarNSS hacía que funcionaran mal los reportes que suman 
						* Importe + IVAExento e ImporteBase + IVAExentoBase, ya que sumaba el Importe + Null. 
						* Con este cambio suman el Importe + 0, y funcionan Ok 
						loRsSS.Fields("IVAExento").Value 		= 0 
						loRsSS.Fields("IVAExentoBase").Value 	= 0 
						* FIN NOTA Esteban Martínez 11/04/2003 
						* 20/06/2003 
						* Se setean el ImpInt y el ImpIntBase en 0, 
						* porque sino da error en la generación del Asiento 
						loRsSS.Fields("ImpInt").Value 		= 0 
						loRsSS.Fields("ImpIntBase").Value 	= 0 
						* FIN 20/06/2003 
					Endif
				Enddo

				If This.isok and not Empty(lnSumaTotal)
					lnSumaTotal		= Round(lnSumaTotal, REDONDEO_TOTAL )
					lnIva			= Round(lnSumaTotal  * lnporcIVA / 100, REDONDEO_TOTAL )
					This.AgregarRegistro(loRsFijo)
					loRsFijo.Fields("CFACTSIMPIMP").Value 		= lnSumaTotal
					loRsFijo.Fields("CFACTSIMPIMPBASE").Value 	= lnSumaTotal
					loRsFijo.Fields("IVAIMP").Value 			= lnIva
					loRsFijo.Fields("IVAIMPBASE").Value 		= lnIva
					loRsFijo.Fields("TOTALIMP").Value 			= lnSumaTotal + lnIva
					loRsFijo.Fields("TOTALIMPBASE").Value 		= lnSumaTotal + lnIva
					* NOTA Esteban Martínez 22/04/2003 
					* Se setean el IMPINTIMP y el IMPINTIMPBASE en 0, porque 
					* se modificó el Asiento y la Cuenta Corriente de Notas, entonces cuando sumaba 
					* CFACTSIMPIMPBASE + IMPINTIMPBASE de loRsNotaFijo y loRsCabTot respectivamente,  
					* hacía CFACTSIMPIMPBASE + Null. 
					* Con este cambio suman el CFACTSIMPIMPBASE + 0, y funciona Ok 
					loRsFijo.Fields("IMPINTIMP").Value 			= 0 
					loRsFijo.Fields("IMPINTIMPBASE").Value 		= 0 
					* FIN NOTA Esteban Martínez 22/04/2003 
					* NOTA Agrega el importe del IVA y la alicuota aplicada en la nueva subentidad E.B.
					This.AgregarRegistro(loRsIVA) 
					loRsIVA.Fields("IDIMP").Value	 			= lnidImp
					loRsIVA.Fields("IMPORTE").Value	 			= lnSumaTotal
					loRsIVA.Fields("IMPORTEBASE").Value	 		= lnSumaTotal
					loRsIVA.Fields("IVA").Value	 				= lnIva
					loRsIVA.Fields("IVABASE").Value		 		= lnIva
					* FIN NOTA E.B. 29/08/03
				Endif
			Endif
		EndIf

		If This.isok and Empty(lnSumaTotal)
			loRs.Delete 
		Endif


		If This.isok and not Empty(lnSumaTotal)
			This.AgregarMotivoCom("D")
		Endif

		If This.isok and not Empty(lnSumaTotal)
			This.AgregarDocAsoc(TIPOCOMP_BOLETOPAGO, lnidbfact, lnIdMovfact, null)
			If Not This.isok
				This.err.SetFrom(This.err, This.err.Value)
			Endif
		Endif

		loRs 		= Null
		loRsSS		= Null
		loRsIVA		= Null
		loRsFijo	= Null
		loRsArt		= Null

		Return This.IsOk
	Endfunc



	*===================================================================
	Function i_insertarDebitoON(lnIdEmpresa,lnIdRegion,lcXmlCuota) 
	*==================================================================
		Local loRsFijo As adodb.recordset, loRsMotivo as ADODB.Recordset
		Local loRsSS As adodb.recordset, loRs As adodb.recordset, loRsIVA As adodb.recordset
		LOCAL loRsRef As adodb.recordset 
		Local loRes
		Local lnIdbAdm 
		Local lnporcIVA, lnIva, lnIvaB 
		Local lnSumaTotal, lnSumaTotalB 
		Local lcXml, lcXmlCtaCte, lcXmlAsiento, lcXmlCuotas
		Local lnTipoNota, ldFechaSvr, lnIdMonedaAnt 
		Local lnIdMotivoCom
		LOCAL lnIdImp
		LOCAL lnIdImpAnt, lnSumaImporte, lnSumaImporteB, lcXmlRefRet, lcXmlRef
		LOCAL lChoraini, lcResult, lChorafin
		
		
				
		lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDON

		this.GenerarCursorAlicuota(1)

		* Paso el Xml a cursor 
		myres = This.Global.GetResource()
		myres.DefaultTableType = "C"
		myres.SetTableDef(0, , , "CuotasPendientes", ;
			"IdEmpresa I, IdRegion I, FhVigencia D, FhDesde D, FhCuota D, IdCuota I, Importe Y, "	;
			+ "Nro I, IdTipoOn I, IdMoneda I, DescMoneda C(50), ValorConv Y, "		;
			+ "idMotivo I, DescMotivo C(50), DescTipoON C(50), "		;
			+ "IdCuenta I, IdON I, Estado C(1), TS C(24), IdSubCuenta I,"	;
			+ "Procesado I, ConfPrevEmi C(1), IdbAdmin I, IdMaterializa I," ;
			+ "Idp I, Division I, RazonSocial C(50), Denominacion C(50), CodigoProv I, " ; 
			+ "Sector C(1), Seccion C(1), SS I, CuentaObjeto c(10), idPeriodo I , DescripAcuerdo C(254)" )
		myres.SetTableDef(1, , , "CuotasPendientesDet", "IdON I, IdCuota I, IdImp I, Importe Y" )
		myres.Load(lcXmlCuota) 
		myres = null

		If This.IsOk And Used("CuotasPendientes")
			Select CuotasPendientes
			Select idon, idcuota, ts from CuotasPendientes into cursor CuotaXML
			With This.Global.GetResource()
				.DefaultTableType = "C"
				.ReqFormats = "TS.ATT"
				.AddCursor("CuotaXML")
				lcXmlCuotas = .Save()
			EndWith
			If Used("CuotaXML")
				USE In CuotaXML
			EndIf		
		EndIf			

		If This.IsOk And Used("CuotasPendientesDet")
				Select CuotasPendientesDet
				Index On idimp Tag Ppal 
		endif

		*-- hago un nuevo completo 
		If This.IsOK
			This.NuevoCompletoVacio() 
		EndIf

		*-- preparo subentidades 
		If This.isok
			This.PrepararSubEnt()
		Endif

		If This.isok
			*-- obtengo la administración de la región 
			lnIdbAdm = This.ObtenerAdminReg(lnIdEmpresa, lnIdRegion)
		EndIf

		If This.IsOK
			If lnIdRegion = 0
				loRes = This.Global.GetResource()
				This.InvocarOtraAPP( loRes, "MNL", "CC", "LeerxIdb", lnIdbAdm)
				If This.IsOk
					With loRes.GetRs("CC")
						If .RecordCount > 0
							lnIdRegion = .Fields("IdRegion").value
						EndIf
					EndWith
				EndIf
			EndIf
		EndIf
	
		*-- hago un getrs de notatotalss 
		If This.isok
			loRs 		= This.Res.GetRs(This.Nomtabla)
			loRsFijo 	= This.Res.GetRs("FACNotaFijo")
			loRsIVA		= This.Res.GetRs("NotaTotalIVA")
			loRsSS 		= This.Res.GetRs("NotaTotalSS")
			loRsMotivo 	= This.Res.GetRs("NotaMotivo")
			loRsRef 	= This.Res.GetRs("NotaRef")
		Endif

		*-- cargo el Motivo Comercial
		If This.isok
			lnIdMotivoCom = This.TraerMotivoCom("N") 
		Endif


		If This.isok
			This.AgregarCabecera( , , lnTipoNota, lnIdbAdm) 
		EndIf

		*-- cargo el DocAsociado
		If This.isok
			This.AgregarDocAsoc(TIPOCOMP_ON, lnIdbAdm, CuotasPendientes.IdON, CuotasPendientes.IdCuota) 
			If Not This.isok
				This.err.SetFrom(This.err, This.err.Value)
			Endif
		Endif

		If This.IsOk
			This.AgregarRegistro(loRsMotivo) 
			loRsMotivo.Fields("IdMotivoCom").Value = lnIdMotivoCom 
		EndIf

		If This.IsOk
			lnSumaTotal		= CuotasPendientes.Importe 
			lnSumaTotalB	= CuotasPendientes.Importe * CuotasPendientes.ValorConv 
			If Empty(CuotasPendientes.IdSubCuenta) or IsNull(CuotasPendientes.IdSubCuenta)
				This.AgregarRegistro(loRsSS)
				loRsSS.Fields("IdbImpContable").Value 	= CuotasPendientes.IdbAdmin
				loRsSS.Fields("SS").Value 				= Int(Val(CuotasPendientes.Sector + CuotasPendientes.Seccion)) 
				loRsSS.Fields("Importe").Value 			= Round(lnSumaTotal,  REDONDEO_TOTAL ) 
				loRsSS.Fields("ImporteBase").Value 		= Round(lnSumaTotalB, REDONDEO_TOTAL ) 
				loRsSS.Fields("IVAExento").Value 		= 0 
				loRsSS.Fields("IVAExentoBase").Value 	= 0 
				loRsSS.Fields("ImpIntBase").Value 		= 0 
				loRsSS.Fields("ImpInt").Value 			= 0 
			Endif

			IF This.isok
				Select CuotasPendientesDet
				Go top
				lnIVA = 0
				lnIVAB = 0
				IF RECCOUNT("CuotasPendientesDet") = 0
					This.ObtenerIvaCompras(@lnIdImp, @lnPorcIVA) 
					INSERT INTO CuotasPendientesDet (IdON, IdCuota, IdImp, Importe) ;
					VALUES (CuotasPendientes.IdOn, CuotasPendientes.IdCuota, lnIdImp, ;
							CuotasPendientes.Importe)
				endif
				Do While Not Eof()
					lnidImpant = CuotasPendientesDet.idimp
					Select alicuotas
					Set Filter to  alicuotas.idimp = lnidImpant
					GO top
					lnPorcIVA = alicuotas.alicuota 
					Select CuotasPendientesDet

					lnSumaImporte = 0
					lnSumaImporteB = 0
					Do While (Not Eof()) And (CuotasPendientesDet.idImp = lnidimpant) 
						lnSumaImporte  = lnSumaImporte + CuotasPendientesDet.Importe 
						lnSumaImporteB = lnSumaImporteB + CuotasPendientesDet.Importe * CuotasPendientes.ValorConv  
						Skip 1 in CuotasPendientesDet
					Enddo
					If Not Empty(lnSumaImporteB)
						This.AgregarRegistro(loRsIVA) 
						loRsIVA.Fields("IdImp").Value 			= lnidImpant
						loRsIVA.Fields("Importe").Value 		= Round(lnSumaImporte, REDONDEO_TOTAL )
						loRsIVA.Fields("ImporteBase").Value 	= Round(lnSumaImporteB, REDONDEO_TOTAL )
						loRsIVA.Fields("IVA").Value 			= Round(lnSumaImporte * lnporcIVA / 100, REDONDEO_TOTAL )
						loRsIVA.Fields("IVABase").Value 		= Round(lnSumaImporteB * lnporcIVA / 100, REDONDEO_TOTAL )
						lnIva		= lnIVA + Round(lnSumaImporte * lnporcIVA / 100, REDONDEO_TOTAL)
						lnIvaB		= lnIVAB + Round(lnSumaImporteB * lnporcIVA / 100, REDONDEO_TOTAL)
					Endif
				EndDo
			endif

			If This.isok
				lnSumaTotal		= Round(lnSumaTotal,  REDONDEO_TOTAL )
				lnSumaTotalB	= Round(lnSumaTotalB, REDONDEO_TOTAL )
				This.AgregarRegistro(loRsFijo)
				loRsFijo.Fields("CFACTSIMPIMP").Value 		= lnSumaTotal
				loRsFijo.Fields("CFACTSIMPIMPBASE").Value 	= lnSumaTotalB
				loRsFijo.Fields("IVAIMP").Value 			= lnIva
				loRsFijo.Fields("IVAIMPBASE").Value 		= lnIvaB
				loRsFijo.Fields("TOTALIMP").Value 			= lnSumaTotal  + lnIva
				loRsFijo.Fields("TOTALIMPBASE").Value 		= lnSumaTotalB + lnIvaB 
				loRsFijo.Fields("IMPINTIMP").Value 			= 0 
				loRsFijo.Fields("IMPINTIMPBASE").Value 		= 0 
			EndIf
		EndIf
* EB se incluyó la referencia para cumplir con necesidad de impuestos
				* Referencia
		If This.IsOk  

			myresRef = This.Global.GetResource()
			myresRef.DefaultTableType = "C"
			myresRef.ReqFormats = 'TS.ATT'
			* Llamo al servicio que me trae los BP en un Xml 
			If This.IsOk 
				With This.CrearNuevaEnt("FacProv", myresRef) 
					lcXmlRefRet = .I_ListarxProvDivFhImp(CuotasPendientes.idEmpresa, CuotasPendientes.idRegion,;
									0,CuotasPendientes.Idp,CuotasPendientes.Division,CuotasPendientes.FhDesde,;
									CuotasPendientes.FhCuota) 
					If Not .IsOk 
						This.Err.SetFrom( .Err ) 
					EndIf 
				EndWith 
			EndIf 
			If This.IsOk and Not Empty(lcXmlRefRet) 
				myresRef.SetTableDef(0, , , "ONProvRef", ; 
					"Idb I, IdMovP I") 
				myresRef.Load(lcXmlRefRet) 
				myresRef = null 
			EndIf
			* Recorro el cursor asignando las Referencias
			If This.IsOk 
				Select ONProvRef 
				Scan 
					This.AgregarRegistro(loRsRef) 
					loRsRef.Fields("IdTipoCompRef").Value 	= TIPOCOMP_BOLETOPAGO 
					loRsRef.Fields("IdbRef").Value 			= ONProvRef.Idb 
					loRsRef.Fields("IdMovRef").Value 		= ONProvRef.IdMovP 
				EndScan 
			EndIf 
			If Used("ONProvRef")
				USE In ONProvRef 
			EndIf
			lcXmlRef 	= .F. 
			lcXmlRefRet = .F. 
		EndIf
		* Fin Referencia

		** Cargar Datos de Retenciones de la Nota 
		If This.IsOk And This.UsaManliba 
			With This.SubEnt[7] && Retenciones
				.CargarRetencionesNota()
				If Not .IsOk
					This.Err.SetFrom(.Err, .Err.Value )
				EndIf
			EndWith
		EndIf
		
		*-- preparo el asiento
		If This.IsOk And This.GeneraAsiento 
			lcXmlAsiento = This.GenerarXmlAsiento(lnIdbAdm) 
		Endif

		*-- preparo la ctacte
		If This.IsOk And This.GeneraCtaCte
			lcXmlCtaCte = This.PrepararCtaCte() 
		Endif

		*-- Solo si esta grabando en tablas temporales ...
		If This.isok And This.UsaManliba
			*-- Prepara para grabar en tablas temporales ...
			This.PrepGuardarMAN(beTipoValInse)
			*-- Llamo al insertar de detalles en Manliba ...
			If This.isok
				This.InsertarTmp()
			Endif
		Endif

		*-- Levanta el Res modificado y vuelve a realizar el SAVE ...
		*-- se hace depues de la inserrccion en manliba para poder utilizar
		*-- PrepGuardarMAN para hacer otras modificaciones !!!
		If This.isok And !Empty(This.CampoIdInterno)
			This.Res.Reqformats     = 'DS.ADO'
			This.Res.ReqFormatsUpda = 'UP.ADO'
			* Modificado al Estandar Por Juan Pablo Rodriguez
			* lcXml = This.Res.Save(This.NomEntidad, "*")
			lcxml = This.Res.Save(This.NomEntidad)
			* Fin Modificado
		Endif

		lchoraini = Time()

		*-- invoco a t_GenerarNDProForma en forma transaccional 
		If This.isok
			lcResult = This.InvocarT("t_GenerarNDON", lcxml, lcXmlCtaCte, lcXmlAsiento, CuotasPendientes.idON, CuotasPendientes.IdCuota, "S", CuotasPendientes.TS, This.IdTipoComp, This.Idb, This.IdInterno) 
		Endif

		lchorafin = Time()

		*-- Elimina las tablas de Manliba .... para no dejar basura aunque traiga error
		If This.UsaManliba
			This.EliminarTmp()
		EndIf
		
		If Used("CuotasPendientes") 
			USE in CuotasPendientes
		EndIf

		If Used("CuotasPendientes") 
			USE in CuotasPendientesDet
		EndIf

		If Used("ProvDivCom")
			USE in ProvDivCom
		EndIf

		loRs 			= Null
		loRsFijo 		= Null
		loRsSS			= Null
		loRsMotivo 		= Null 
		loRsRef 		= Null
		lcxml			= Null
		loRes 			= Null
		lcXmlAsiento 	= Null 
		lcXmlCtaCte 	= Null 
		lcXmlCuotas		= Null

		Return Iif( This.isok, lchoraini + " - " + lchorafin, Null)
	Endfunc

	*===================================================================
	Function t_GenerarNDON(lcxml, lcXmlCtaCte, lcXmlAsiento, lnIdOn, lnIdCuota, lcEstado, lcTs, lnIdTipoComp, lnIdb, lnIdInterno)
	*==================================================================
		Local lcRet, lcIRA
		lcRet = Null
		lcIRA = This.CodigoIRA(TIPOCOMPDET_NOTAS_PF_NDON)
 		This.InvocarOtraApp( , "COM", "ONCabe", "CambiarEstado", lnIdOn, lnIdCuota, lcEstado, lcTs) 
		If this.IsOk
			lcRet = This.T_Insertar(lcXml, lcXmlCtacte, lcIRA, lcXmlAsiento, .F., .F.) 
		EndIf
		IF this.isok
			This.LogAutorizaDbxOn (lnIdTipoComp, lnIdb, lnIdInterno,lnIdOn, lnIdCuota)
		Endif
		Return lcRet
	Endfunc
	*===================================================================
	Function i_InsertarNotaAprobada(lnidtipocomp,lnidb,lnidnota,lcTs,lcPais) 
	*===================================================================
		Local loRs As adodb.recordset 
		Local lnIdEmpresa, lnIdRegion, lnIdbAdm, lnPrefijo, lnIdTipoCompDet, lnPreNum 
		Local lcIRA, lcTipoMotivo 
		Local lcXml, lcXmlAsiento, lcXmlCtaCte 
		Local lnNroCAI, ldFhVtoCAI, lcEmision, ldFechaSvr
		Local lcResponsable, llMigracion, lnPrenumerado, lcResult , ldFhImp
		This.IdTipoComp = lnidtipocomp
		This.IdInterno 	= lnidnota

		ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))

		*-- hago un leer completo
		If This.IsOk
			This.LeerCompleto(lnidb, lnidnota, lnidtipocomp)
		EndIf

		*-- prepara datos y subentidades
		If This.IsOk
			This.PrepararSubEnt()
		Endif

		If This.IsOk
			*-- obtengo datos ....
			loRs = This.Res.GetRs(This.NomTabla)
			If loRs.RecordCount = 0
				This.Err.SetNew( 213, "No hay registros de cabecera a generar")
			Else
				If loRs.Fields("TS").value <> lcTS
					This.Err.SetNew( 213, "Registro previamente actualizado")
				Else
					lnIdEmpresa	 	= loRs.Fields("IdEmpresa").Value 
					lnIdRegion		= loRs.Fields("IdRegion").Value 
					lnPrefijo		= loRs.Fields("Prefijo").Value 
					lnIdTipoCompDet	= loRs.Fields("IdTipoCompDet").Value 
					lcTipoMotivo	= loRs.Fields("TipoMotivo").Value 
					lcResponsable 	= Alltrim(loRs.Fields("Responsable").Value)
					loRs.Fields("Estado").Value = "G"
				Endif
			Endif
		Endif

		lnPreNumerado = This.PreNumerado(lnIdEmpresa, lnIdTipoCompDet )
		If this.IsOk
		*-- Si es prenumerado (Ekono), solo se cambia el estado para que el proceso de 
		*-- impresión complete el resto
			If lnPreNumerado = FMAIMPRESION_NUMERADOS then
				This.CambiarEstado(lnIdTipoComp,lnIdb,lnIdNota,"G",lcTs)
				lcResult = Alltrim(Str( This.IdInterno ))
				Return Iif(This.IsOk, lcResult, Null)
			endif
		endif

		*-- obtengo signo para la ctacte y el asiento
		If This.IsOk
			lcIRA				= This.CodigoIRA(loRs.Fields("TipoNota").Value )
		Endif

		*-- obtengo la administración de la región
		If This.IsOk
			lnIdbAdm = This.ObtenerAdminReg(lnidempresa, lnidregion)
		Endif

		*-- obtengo le prefijo y lo asigno a loRs 
		If This.IsOk
			lnPrefijo = This.ObtenerPrefijoInterno(lnIdbAdm) 
			If This.IsOk 
				loRs.Fields("Prefijo").Value = lnPrefijo 
			EndIf
		Endif

		*--Seba Traigo la fecha de Imputación contable para que calcule bien el cai
		If This.IsOk
			ldFhImp = This.ObtenerFhImpContable(lnIdbAdm)
		EndIf
		
				
		If This.IsOk 
			* Obtener el NroCAI y la Fecha de Vto del CAI.
		
			This.TraerDatosCAI( lnIdbAdm, This.IdTipoComp, lnIdTipoCompDet, ldFhImp, @lnNroCAI, @ldFhVtoCAI, @lcEmision )
		*--	This.TraerDatosCAI( lnIdbAdm, This.IdTipoComp, lnIdTipoCompDet, ldFechaSvr, @lnNroCAI, @ldFhVtoCAI, @lcEmision )
		
			If This.IsOk
				loRs.Fields("NroCai").Value			= lnNroCai
				loRs.Fields("FhVtoCai").Value		= ldFhVtoCai
				loRs.Fields("Emision").Value		= lcEmision
			Else
				loRs.Fields("NroCai").Value			= Null
				loRs.Fields("FhVtoCai").Value		= Null
				loRs.Fields("Emision").Value		= Null
			EndIf
		EndIf

		If This.IsOk
			This.GenerarCursorImpuestos( lcPais )
		Endif


				
		*-- preparo el asiento
		If This.IsOk And This.GeneraAsiento and !llMigracion then 
			lcXmlAsiento = This.GenerarXmlAsiento(lnIdbAdm) 
		Endif

		*-- preparo la ctacte
		If This.IsOk And This.GeneraCtaCte
			lcXmlCtaCte = This.PrepararCtaCte() 
		Endif

		*-- armo el xml
		If This.IsOk
			lcXml = This.Res.Save(This.NomTabla + ",NotaDoc")
		Endif

		*-- invoco a t_reimpresioncomp en forma transaccional
		If This.IsOk
			lcResult = This.InvocarT("t_InsertarNotaAprobada", lcXml, lcXmlCtaCte, lcIRA, lcXmlAsiento) 
		Endif

		*-- asigno lcResult 
		If This.IsOk
			lcResult = Alltrim(Str( This.IdInterno ))
		Endif

		If Used("Impuestos")
			Use In Impuestos
		Endif

		loRs 			= Null
		lcXml 			= Null
		lcXmlCtaCte 	= Null
		lcXmlAsiento 	= Null

		Return Iif(This.IsOk, lcResult, Null)
	Endfunc

	*===================================================================
	Function t_InsertarNotaAprobada(lcXml, lcXmlCtaCte, lcIRA, lcXmlAsiento) 
	*===================================================================
		Local lnIdbBP, lnIdMovBP
		Local loRsDoc as Adodb.Recordset
		
		*-- preparo subentidades 
		If This.XmlToRes(lcXml)
			This.PrepararSubEnt()
		EndIf 

		*-- grabo la ctacte 
		*-- Esta rutina no grabá en tablas pero actualiza el 
		*--	Nro. de Nota y el Prefijo en la Ent. Principal
		*-- Por eso se ejecuta antes de modificar la Nota

		If This.IsOk And Not Empty(lcXmlCtaCte) 
			lcXmlCtaCte = This.NumerarLegal(lcXmlCtaCte, .f.)
		EndIf

		*-- Actualizo el documento 
		If This.IsOk
			This.ProcModificar("ImpresionModificar") 			
		Endif

		If This.IsOk And Not Empty(lcXmlCtaCte) 
			With This.CrearNuevaEnt('CtaCte')
				If "R" $ lcIRA
					.I_Reemplazar(lcXmlCtaCte)
				Else
					.I_Insertar(lcXmlCtaCte)
				EndIf
				If Not .IsOk
					This.Err.SetFrom( .Err )
				Endif
			EndWith
		EndIf

		*-- grabo el asiento 
		If This.IsOk And Not Empty(lcXmlAsiento)
			This.InsertarAsiento(lcXmlAsiento)
		EndIf


* 
*		If This.IsOk
*			loRsDoc = This.Res.GetRs("NotaDoc")
*			If This.IsOk And loRsDoc.RecordCount = 1
*				If loRsDoc.Fields("IdTipoCompDoc").Value  == TIPOCOMP_BOLETOPAGO
*					With This.crearnuevaent('CtaCte')
*						If Not .ActualizarOK(TIPOCOMP_BOLETOPAGO, loRsDoc.Fields("IdbDoc").Value, loRsDoc.Fields("IdMovDoc").Value)
*							This.Err.SetFrom( .err, .err.value )
*						EndIf
*					EndWith
*				EndIf
*			EndIf
*		EndIf
*
*		loRsDoc = Null

		Return Iif(This.IsOk,'',Null)
	Endfunc

	*===========================================================================================================
	Function I_InsertarDebitoAnulacion(lnidtipocomp,lnidb,lnidnota,lcPais,lcObserv,lcNvoEstado) 
	*===========================================================================================================
		Local loRs As adodb.recordset
		Local loResRet As adodb.recordset
		Local lnidempresa, lnidregion
		Local lnIdbAdm, lnPrefijo, lnIdTipoCompDet, ldFhImpContable
		Local lcXmlCtaCte, lcXml 
		Local ldTs
		Local ldFechaSvr
		Local lnIdp, lnCategIVAProv
		Local lnIdTipoCompDetN
		Local lnNroCAI, ldFhVtoCAI, lcEmision
		Local lcEstado 
		Local lnIdTipoCompDetRet, lnIdbRet, lnIdMovRet, lcXmlRet 
		Local lnAsientoOrigen, lnAsientoDestino 
		Local lcResponsable, llMigracion 
		Local lcXmlLeerComp 
		Local lnTipoNota 
		LOCAL lcNroCompOrig, lcDescTipoCompDetOrig, lnIdNotaAux, lcResult, loRes
		
	
	
			
		This.IdTipoComp = lnidtipocomp
		*-- tomo la fecha del server
		If This.IsOk 
			ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))
		EndIf

		*--valido aca que esta Nota ya no haya sido revertida
		*/

		*/If This.IsOk
		*/	This.ValidarAnulucion(lnidb, lnidnota, lnidtipocomp)
		*/Endif

		*/
		
		*-- hago un leer completo
		If This.IsOk 
			lcXmlLeerComp = This.i_LeerCompleto(lnidb, lnidnota, lnidtipocomp) 
			If This.isok
				With This.Global.GetResource()
					.Defaulttabletype = "C"
					.Load(lcXmlLeerComp)
				EndWith
			EndIf
		EndIf

		If This.IsOk
			This.res.reset
		EndIf
		
		*-- hago un nuevo completo vacío 
		If This.IsOk
			This.NuevoCompletoVacio()
		EndIf

		*-- prepara datos y subentidades
		If This.IsOk
			This.PrepararSubEnt()
		Endif

		If This.IsOk
			*-- obtengo datos ....
			lnidempresa	 	= Evaluate(This.NomTabla + '.IdEmpresa') 
			lnidregion		= Evaluate(This.NomTabla + '.IdRegion') 
			lnIdp			= Evaluate(This.NomTabla + '.Idp') 
			lnIdTipoCompDet	= Evaluate(This.NomTabla + '.IdTipoCompDet') 
			lcEstado 		= Evaluate(This.NomTabla + '.Estado') 
			lcResponsable 	= Alltrim(Evaluate(This.NomTabla + '.Responsable')) 
			ldTs			= Evaluate(This.NomTabla + '.ts') 
			lcNroCompOrig	= PADL(Evaluate(This.NomTabla + '.prefijo'),this.lnLongPrefijo,"0")+ "-"+ ;
							  PADL(Evaluate(This.NomTabla + '.nronota'),8,"0")
*!* EB Hardcode asqueroso :(                       Corregir para 3.1.12  			 
			do case
				case lnidtipocompdet = 146
					lcDescTipoCompDetOrig = "Nota de Crédito 'A'"
				case lnidtipocompdet = 147
					lcDescTipoCompDetOrig = "Nota de Crédito 'B'"
				case lnidtipocompdet = 149
					lcDescTipoCompDetOrig = "Nota de Débito 'A'"
				case lnidtipocompdet = 150
					lcDescTipoCompDetOrig = "Nota de Débito 'B'"
			endcase			
			
		Endif

		*-- verifico que no se haya anulado antes 

		If This.IsOk 
			If lcEstado = 'X' then 
				This.Err.SetNew( 226, 'Este documento ya ha sido anulado previamente') 
			EndIf
		EndIf

		*-- obtengo la administración de la región 
		If This.IsOk
			lnIdbAdm = This.ObtenerAdminReg(lnidempresa, lnidregion)
		EndIf
		
		If This.IsOk
			ldFhImpContable = This.ObtenerFhImpContable(lnIdbAdm)
		EndIf

		*-- genero el cursor de impuestos
		If This.IsOk
			This.GenerarCursorImpuestos( lcPais )
		Endif

		*!* Generar el ContraDocumento *****************************
		If This.IsOk
			loRs = This.Res.GetRs(This.NomTabla)
		EndIf

		If This.IsOk
			This.CargarCabecera()
		Endif

		*-- obtengo el IdTipoComp del ContraDocumento
		If This.IsOk
			This.IdTipoComp = Iif(This.IdTipoComp == TIPOCOMPNOTAS_DBEMP, TIPOCOMPNOTAS_CREMP, TIPOCOMPNOTAS_DBEMP)
		EndIf
	
		*-- Busco Categoría IVA del Proveedor
		If This.IsOk
			lnCategIVAProv = This.ObtenerCategIVAProv(lnIdp)
		Endif

		*-- obtengo el nuevo tipocompdet
		If This.IsOk
			lnIdTipoCompDetN = This.ObtenerIdTipoCompDet(lnCategIVAProv, This.IdTipoComp)
		Endif

		If This.IsOk
			lnIdNotaAux = This.IdInterno 
		Endif

		*-- Para recuperar el IdInterno
		If This.IsOk And !Empty(This.CampoIdInterno)
			This.ObtenerIdInterno()
		Endif

		*-- copio datos de cursores a recordsets 
		If This.IsOk 
			This.CopiarCursorARecordSet('FACNotaFijo') 
			If This.IsOk 
				This.CopiarCursorARecordSet('FACNotaVar') 
				If This.IsOk 
					This.CopiarCursorARecordSet('NotaTotalIVA') 
					If This.IsOk 
						This.CopiarCursorARecordSet('NotaTotalSS') 
						If This.IsOk 
							This.CopiarCursorARecordSet('NotaMotivo') 
							If This.IsOk
								This.CopiarCursorARecordSet('NotaRef') 
*								If This.IsOk
*									This.CopiarCursorARecordSet('NotaDoc') 
*								EndIf 
							EndIf 
						EndIf 
					EndIf 
				EndIf 
			EndIf 
		EndIf 

		If This.IsOk
			loRs.Fields("IdTipoComp").Value		= This.IdTipoComp
			loRs.Fields("IdTipoCompDet").Value 	= lnIdTipoCompDetN
			loRs.Fields("IdNota").Value			= This.IdInterno
			loRs.Fields("IdTipoCompR").Value	= null
			loRs.Fields("IdbR").Value			= null
			loRs.Fields("IdNotaR").Value		= null			
			loRs.Fields("FhGeneracion").Value	= ldFechaSvr
			loRs.Fields("FhImpContable").Value	= ldFhImpContable
			loRs.Fields("Estado").Value			= lcNvoEstado
			loRs.Fields("Responsable").Value	= This.Global.usuario
			IF loRs.Fields("FhVigencia").Value	<= ldFhImpContable
				loRs.Fields("FhVigencia").Value	= ldFhImpContable
			endif
			loRs.Fields("Descrip").Value	= lcObserv
		Endif

		* Cargar el DocAsociado 
		If This.IsOk
			This.AgregarDocAsoc(lnidtipocomp,lnidb,lnidnota, null) 
		Endif

		*-- Cambio el tipo de nota, para asegurar que la asocie a la que anula
		loRs.Fields("TipoNota").Value = TIPOCOMPDET_NOTAS_PF_NDOC
		*-- preparo la ctacte

		If This.IsOk
			lnPrefijo = This.ObtenerPrefijoLegal(lnidempresa, lnIdTipoCompDetN, lnIdbAdm)
		Endif
		If This.IsOk
			loRs.Fields("Prefijo").Value	= lnPrefijo
			loRs.Fields("NroNota").Value	= 0

			This.GeneraCtaCte 		= .F.
			This.GeneraAsiento 		= .F.
			This.NumeracionLegal 	= .F. 

		*-- verifico que no se haya reimpreso antes 
			If Empty(lnPrefijo) AND lcEstado <> 'E' then 
				This.Err.SetNew( 227, 'Este documento no ha sido impreso') 
			EndIf			
		EndIf

		If This.IsOk 
			If This.NumeracionLegal
		* Obtener el NroCAI y la Fecha de Vto del CAI.
				This.TraerDatosCAI( lnIdbAdm, This.IdTipoComp, lnIdTipoCompDetN, ldFechaSvr, @lnNroCAI, @ldFhVtoCAI, @lcEmision )
				If This.IsOk
					loRs.Fields("NroCai").Value			= lnNroCai
					loRs.Fields("FhVtoCai").Value		= ldFhVtoCai
					loRs.Fields("Emision").Value		= lcEmision
				EndIf
			Else
				loRs.Fields("NroCai").Value			= Null
				loRs.Fields("FhVtoCai").Value		= Null
				loRs.Fields("Emision").Value		= Null
			EndIf
		EndIf

		If This.IsOk And This.GeneraCtaCte
			lcXmlCtaCte = This.PrepararCtaCte() 
		Endif

		If This.IsOk And This.UsaManliba
			*-- Prepara para grabar en tablas temporales ...
			This.PrepGuardarMAN(beTipoValInse)
		Endif
		
		** Cargar Datos de Retenciones de la Nota 
		If This.IsOk And This.UsaManliba 
			With This.SubEnt[7] && Retenciones
				.CargarRetencionesNota()
				If Not .IsOk
					This.Err.SetFrom(.Err, .Err.Value )
				EndIf
			EndWith
		EndIf
		
		*-- Solo si esta grabando en tablas temporales ...
		If This.IsOk And This.UsaManliba
			This.InsertarTmp()
		Endif

		*-- armo el xml
		If This.IsOk
			lcXml = This.Res.Save(This.NomTabla)
		Endif

		*-- invoco a t_reimpresioncomp en forma transaccional
		If This.IsOk
			lcResult = This.InvocarT("t_insertarDebitoAnulacion", lcXml, lcXmlCtaCte, lnIdTipoCompDet, lnidtipocomp, lnidb, lnidnota, ldTs, This.GeneraAsiento) 
		Endif

		*-- Elimina las tablas de Manliba .... para no dejar basura aunqie triga error
		If This.UsaManliba
			This.EliminarTmp()
		Endif

		*-- recupero las claves de los documentos creados y armo el xml que retorno 
		If This.IsOk
			If Not Used("Anulacion")
				Create Cursor Anulacion (IdTipoComp I, IdTipoCompDet I, Idb I, IdMov I, Prefijo I, NroNota I)
			EndIf
			If This.IsOK
				With This.Res.GetRs(This.NomTabla)
					If .RecordCount > 0
						.MoveFirst
						Insert into Anulacion values  (	.Fields("IdTipoComp").Value, .Fields("IdTipoCompDet").Value,;
														.Fields("Idb").Value, .Fields("IdNota").Value,;
														.Fields("Prefijo").Value, VAL(lcResult))
					EndIf
				EndWith
				loResRet = this.Global.GetResource()
				loResRet.AddCursor ("Anulacion", "Anulacion")
				lcXmlRet = loResRet.Save()
			EndIf
		Endif

		If Used("Anulacion")
			Use In Anulacion
		Endif
		If Used("Impuestos")
			Use In Impuestos
		Endif
		If Used("NotaDoc")
			Use In NotaDoc
		Endif
		If Used("NotaMotivo")
			Use In NotaMotivo
		Endif
		If Used("NotaTotalSS")
			Use In NotaTotalSS
		Endif
		If Used("NotaTotalIVA")
			Use In NotaTotalIVA
		Endif
		If Used("FACNotaVar")
			Use In FACNotaVar
		Endif
		If Used("FACNotaFijo")
			Use In FACNotaFijo
		Endif
		If Used("FACNdNcEmp")
			Use In FACNdNcEmp
		Endif

		loRs 			= Null
		lcXml 			= Null
		lcXmlCtaCte 	= Null
		loRes			= Null
		loResRet 		= Null 

		Return Iif(This.IsOk, lcXmlRet, Null)
	Endfunc

	*===================================================================
	Function T_InsertarDebitoAnulacion(lcXml, lcXmlCtaCte, lnIdTipoCompDet, lnidtipocomp, lnidb, lnidnota, ldTs, lnGeneraAsiento) 
	*==================================================================
		Local lnIdTipoCompN, lnIdNotaN, lnFhImpContableN, lnIdTipoCompDetN, lnIdbN 
		Local loEntAsiento, lcNroNota


	
		*-- invoco a t_insertar para grabar el nuevo documento, el contra documento,
		*-- el nuevo asiento, el asiento inverso,
		*-- el nuevo movimiento de ctacte y el movimiento inverso de ctacte
		If This.IsOk
			lcNroNota = This.t_Insertar(lcXml, lcXmlCtaCte, "A", .F., .F., .F.) 
		EndIf
		
			
		
		If This.IsOk AND lnGeneraAsiento 
			loEntAsiento = This.CrearNuevaEnt("ASCAsiento")
			If Not loEntAsiento.IsOk
				This.Err.SetFrom( loEntAsiento.Err, loEntAsiento.Err.value )
			EndIf
			
			If This.IsOK
				With This.Res.GetRs(This.NomTabla)
					If .Recordcount > 0
						.Movefirst
						lnIdTipoCompN 		= .Fields("IdTipoComp").Value
						lnIdNotaN			= .Fields("IdNota").Value
						lnIdbN				= .Fields("Idb").Value
						lnFhImpContableN	= .Fields("FhImpContable").Value
						lnIdTipoCompDetN	= .Fields("IdTipoCompDet").Value
					EndIf
		
					If This.IsOk  
						loEntAsiento.CopiarInvertido("FAC", lnidTipoCompDet, lnIdb, lnidnota, 1, ; 
									lnIdTipoCompDetN, lnIdNotaN,  1, ;
									lnIdTipoCompN, lnFhImpContableN )			
						If Not loEntAsiento.IsOk
							This.Err.SetFrom( loEntAsiento.Err, loEntAsiento.Err.value )
						EndIf
					EndIf

				EndWith
			EndIf
			
			
			
	
			loEntAsiento = Null

		Endif
	
		*--Actualizo la fecha de Anulación
		If This.IsOk
			This.ProcEjecutar("ActFAnulacion", lnidb, lnidnota, lnidtipocomp)
		Endif
	
		Return Iif(This.IsOk,lcNroNota,Null)
	Endfunc


	*===========================================================================================================
	Function I_InsertarDebitoDevDecom(lnIdEmpresa, lnIdRegion, lnIdb, lnidMov, lnIdp, lnDivision, cTs, lcPais, lcXmlDev) 
	*===========================================================================================================
		Local loRs As adodb.recordset, loRsSS As adodb.recordset, loRsIVA As adodb.recordset 
		Local loRsMotivo as adodb.recordset, loRsRef as adodb.recordset 
		Local loRsTotFijo as Adodb.Recordset, loRsTotVar as Adodb.Recordset
		Local loRsRefRet as adodb.recordset 
		Local lnPrefijo, lcEsMonedaBase, lnMoneda, lnValorConv
		Local lnCfactSimpTotal, lnDif, lnDifIVA, lnSumaSSB, lnSumaTotalB, lnSSant,lnSumaIVAB, lnIVAant 
		Local ldFechaSvr, lnIdMotivoCom, lnSumaImporteB 
		Local lcXmlDevSGL, lcXmlDevDecom 
		Local lnTipoNota, lnIdbAdm, lnIdbAnt 
		Local lnCFactSimpImpBase, lnIVAImp 
		Local lcXmlCtaCte, lcXmlAsiento 
*Comentado 25/04/2006 A. Valente: 
*		Local lcXml, llInsertarNotas 
		Local lcXml
		Local lcFiltro, lcXmlRef, lcXmlRefRet 
		Local lnContRegDev,	lnTotal, lnTotalBase  
		Local lnSumaTotalIvaB, lnIdImpAnt, lcResult, loRsArt 
		* Diego Piña (12/09/08): Agregado para el prorrateo por SS del total.
		LOCAL lnSumaSSTotal, lnSumaSSIVAB, lnSumaSSImpIntB, lnIVAImp, lnImpImp, lnTotalNota, lnParaDifSS, lnDifSS

		This.IdPais = lcPais 

		lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDV 

		* Paso el Xml a cursor 
		myres = This.Global.GetResource()
		myres.DefaultTableType = "C"
		myres.SetTableDef(0, , , "DevProv", ; 
			"idEmpresa i, idRegion i, FhVigencia D, FhGeneracion D, FhEmision D, " ; 
			+ "Idb I, CC I, IdMov I, NroDevolucion I, IdTipoCompDet I, " ; 
			+ "CompDet C(20), Idp I, CodigoProv I, RazonSocial C(50), "	; 
			+ "Division I, Denominacion c(30), IdMotivo I, Motivo C(50), " ; 
			+ "IdMoneda I, ValorConv Y, Estado C(1), Manual C(1), Prefijo I, Ts C(24)") 
		
		*--Seba Event - log

		MyRes.Load(lcXmlDev) 
		If Not MyRes.IsOk
			This.err.SetFrom(MyRes.err,MyRes.err.Value)	
		Endif
		
		
		myres = null 
		*!* Acá ya tengo el cursor que tenía en el INT (sin la Empresa - Región) 
		
		If This.IsOk 
			ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}')) 
		EndIf

		*!* Rutinas que saco del Scan 
		If this.isok
			This.NuevoCompletoVacio()
		EndIf
		* preparo subentidades.... 
		If This.isok
			This.PrepararSubEnt()
		Endif

		* Obtengo moneda base 
		If This.isok
			lnMoneda = This.ObtenerMonedaBase()
			lnValorConv = 1.00
			lcEsMonedaBase = "S"
		Endif

		If This.isok
			loRs 		= This.Res.GetRs(This.Nomtabla)
			loRsSS 		= This.Res.GetRs("NotaTotalSS")
			loRsIVA		= This.Res.GetRs("NotaTotalIVA")
			loRsTotFijo	= This.Res.GetRs("FACNotaFijo")
			loRsTotVar	= This.Res.GetRs("FACNotaVar")
			loRsMotivo 	= This.Res.GetRs("NotaMotivo")
			loRsRef 	= This.Res.GetRs("NotaRef")
		Endif

		*-- cargo el Motivo Comercial
		If This.isok
			lnIdMotivoCom = This.TraerMotivoCom("V") 
		Endif

		*-- obtengo la administración de la región 
		If This.IsOk
			lnIdbAdm = This.ObtenerAdminReg(lnIdEmpresa, lnIdRegion)
		EndIf

		If This.IsOk
			This.GenerarCursorImpuestos( lcPais )
		Endif

		If This.IsOk
			This.GenerarCursorDescuentosOC()
		Endif

		If This.isok
			This.GenerarCursorPercepciones(lnIdb) 
		EndIf
		* Invocar al servicio de SGL que trae los artículos y la valorización (artículos y totales)
		If This.isok
			lcXmlDevDecom = This.InvocarOtraApp( "DS.ADO", "SGL", "DevDecom", "TraerValorizacionxFac", lnIdb, lnIdMov, lcEsMonedaBase, lnIdEmpresa, lnIdRegion)
			If This.isok
				With This.Global.GetResource()
					.Defaulttabletype = "C"
					.Load(lcXmlDevDecom)
				EndWith
			EndIf
		Endif

		If This.IsOk and Used("Descuentos") and Used("DevDecomTotalVar")
		
			Select 	lnidb, lnidmov, a.idconcepto, a.importe, a.importebase, ;
				b.iddescoc, b.idmotivo, b.idcuenta, b.idsubcuenta ;
			from devdecomtotalvar a ;
				inner join descuentos b on a.idconcepto = b.idconcepto ;
			where b.devolver = "S" ;
			into cursor NCDescOC

		EndIf

		* Proceso 
		If this.isok 
				lnTotal = 0
				lnTotalBase = 0
				
			Select DevDecomTotalFijo
			If Not (Empty(DevDecomTotalFijo.CFactSimpImpBase) or IsNull(DevDecomTotalFijo.CFactSimpImpBase) or DevDecomTotalFijo.CFactSimpImpBase = 0) then 
				*-- Genero el Cursor de Percepciones
				If This.IsOk
					Select DevProv 
					Replace FhVigencia with ldFechaSvr, FhGeneracion with ldFechaSvr, ;
							IdMoneda with lnMoneda, ValorConv with lnValorConv 
				EndIf


				If This.isok
					This.AgregarCabecera( , , lnTipoNota, lnIdbAdm) 
				EndIf

				If This.isok
				* Cargar el DocAsociado
					This.AgregarDocAsoc(TIPOCOMP_DEVDECOM, lnIdb, lnIdMov, null) 
					If Not This.isok
						This.err.SetFrom(This.err, This.err.Value)
					Endif
				* Fin Carga de Motivo
				Endif

				If This.IsOk
					This.AgregarRegistro(loRsMotivo) 
					loRsMotivo.Fields("IdMotivoCom").Value = lnIdMotivoCom 
				EndIf

				If This.IsOk
					Select DevDecomTotalFijo
					This.AgregarRegistro(loRsTotFijo)
					loRsTotFijo.Fields("CFactSimpImpBase").Value= DevDecomTotalFijo.CFactSimpImpBase
					loRsTotFijo.Fields("IvaImpBase").Value 		= DevDecomTotalFijo.IvaImpBase
					loRsTotFijo.Fields("ImpIntImpBase").Value 	= DevDecomTotalFijo.ImpIntImpBase
					loRsTotFijo.Fields("CFactSimpImp").Value 	= DevDecomTotalFijo.CFactSimpImp
					loRsTotFijo.Fields("IvaImp").Value 			= DevDecomTotalFijo.IvaImp
					loRsTotFijo.Fields("ImpIntImp").Value 		= DevDecomTotalFijo.ImpIntImp
					lnTotal		= DevDecomTotalFijo.CFactSimpImp + DevDecomTotalFijo.IvaImp + DevDecomTotalFijo.ImpIntImp
					lnTotalBase	= DevDecomTotalFijo.CFactSimpImpBase + DevDecomTotalFijo.IvaImpBase + DevDecomTotalFijo.ImpIntImpBase

					Select DevDecomTotalVar							
					Scan
						If This.Es_Impuesto(DevDecomTotalVar.IdConcepto)
							Select ImpItem
							Seek DevDecomTotalVar.IdConcepto
							If Found()							
								This.AgregarRegistro(loRsTotVar)
								loRsTotVar.Fields("IdConcepto").Value 	= DevDecomTotalVar.IdConcepto
								loRsTotVar.Fields("Importe").Value 		= DevDecomTotalVar.Importe
								loRsTotVar.Fields("ImporteBase").Value 	= DevDecomTotalVar.ImporteBase
								lnTotal = lnTotal + DevDecomTotalVar.Importe
								lnTotalBase = lnTotalBase + DevDecomTotalVar.ImporteBase
							EndIf
						EndIf

					EndScan 

					loRsTotFijo.Fields("TotalImpBase").Value 	= lnTotal
					loRsTotFijo.Fields("TotalImp").Value 		= lnTotalBase
								
					If Not (Empty(DevDecomTotalFijo.IvaExentoImpBase) and Empty(DevDecomTotalFijo.IvaExentoImp))
						This.AgregarRegistro(loRsTotVar)
						loRsTotVar.Fields("IdConcepto").Value 	= 0
						loRsTotVar.Fields("Importe").Value 		= DevDecomTotalFijo.IvaExentoImp
						loRsTotVar.Fields("ImporteBase").Value 	= DevDecomTotalFijo.IvaExentoImpBase
					EndIf
					lnCfactSimpTotal = DevDecomTotalFijo.CFactSimpImpBase 
					lnIVAImp		 = DevDecomTotalFijo.IVAImp 
					lnImpImp		 = DevDecomTotalFijo.ImpIntImp
					lnTotalNota		 = lnCfactSimpTotal + lnIVAImp + lnImpImp
				EndIf

				If This.IsOk 
				*Se crean los cursores debugin para corregir el error productivo que se dio 
				*Por overflow del dato currency al intentar multiplicar 2 numeros de 8 digitos
				*Creado por: Luciano Ciotola
				*Fecha: 13/06/2019
					If Used('Debugin1')
						Use in Debugin1
					EndIf
					If Used('Debugin2')
						Use in Debugin2
					EndIf  
				 
					Create Cursor Debugin1 (Suma N(20,4),total N(20,4),totalnota N(20,4))
					Create Cursor Debugin2 (Division N(20,4))
					
					Select DevDecomArtiFijo 
					Index On Str(SS) Tag Ppal 
					Go top
					lnSumaTotalB = 0
					lnParaDifSS = 0
					
					DO WHILE NOT EOF() 
						
						lnSSant = DevDecomArtiFijo.SS 
						lnSumaSSB = 0
						lnSumaSSIVAB = 0
						lnSumaSSImpIntB = 0
						Do While (Not Eof()) And (DevDecomArtiFijo.SS = lnSSant) 
							* Diego Piña (12/09/08): Apertura del total de la nota por SS para Reporte Día Pago
							lnSumaSSB = lnSumaSSB + DevDecomArtiFijo.CFACTSIMPIMPBASE 
							lnSumaSSIVAB = lnSumaSSIVAB + DevDecomArtiFijo.Ivaimpbase
							lnSumaSSImpIntB = lnSumaSSImpIntB + DevDecomArtiFijo.Impintimpbase
							If (Not Eof()) And (DevDecomArtiFijo.SS = lnSSant) 
								Skip 1 in DevDecomArtiFijo 
							EndIf
						Enddo
						If Not Empty(lnSumaSSB)
							This.AgregarRegistro(loRsSS) 
							loRsSS.Fields("IdbImpContable").Value 	= loRsSS.Fields("Idb").Value
							loRsSS.Fields("SS").Value 				= lnSSant 
							loRsSS.Fields("Importe").Value 			= Round(lnSumaSSB, REDONDEO_TOTAL )
							loRsSS.Fields("ImporteBase").Value 		= Round(lnSumaSSB, REDONDEO_TOTAL )
							* NOTA Esteban Martínez 09/04/2003
							* Se setean el IVAExento y el IVAExentoBase en 0, porque el agregado de estas columnas en la tabla 
							* FACdTotalValorImpVarNSS hacía que funcionaran mal los reportes que suman
							* Importe + IVAExento e ImporteBase + IVAExentoBase, ya que sumaba el Importe + Null.
							* Con este cambio suman el Importe + 0, y funcionan Ok
							loRsSS.Fields("IVAExento").Value 		= 0 
							loRsSS.Fields("IVAExentoBase").Value 	= 0 
							* Diego Piña - 05/09/08 - Apertura del total de la nota por SS para Reporte Día Pago
							IF lnTotalNota <> 0
								*Set Step On
								 
								lnSumaSSTotal						= lnSumaSSB + lnSumaSSIVAB + lnSumaSSImpIntB
								
								*	Creado por: Luciano Ciotola
								*	Fecha: 13/06/2019
								*	Se modifica el calculo para poder salvar un error productivo que se dio al 
								*	Obtener un overflow al multiplicar 2 currencys de 8 digitos
								*	Se utilizaron 2 cursores con variables numericas para evitar esto
								*	Y se continua con el proceso normal.
								*	Se deja comentado el codigo anterior.
								
								Insert into Debugin1 (suma,total,totalnota) values (lnSumaSSTotal,lnTotal,lnTotalNota)
								Select Debugin1
								Insert into Debugin2 (Division) values (Debugin1.suma * debugin1.total / debugin1.totalnota)
								*Set Step On
								Select Debugin2
								*loRsSS.Fields("Total").Value		= ROUND((lnSumaSSTotal * lnTotal / lnTotalNota),2)
								loRsSS.Fields("Total").Value = Round(Debugin2.division,2)
								Select DevDecomArtiFijo 
							ELSE
								loRsSS.Fields("Total").Value		= 0
							ENDIF

							* FIN NOTA Esteban Martínez 09/04/2003
						ENDIF
						lnParaDifSS = lnParaDifSS + loRsSS.Fields("Total").Value
						lnSumaTotalB = lnSumaTotalB + lnSumaSSB
					EndDo 
								
					* Imputo la diferencia de redondeo al último registro de sector sección
					lnDif = lnCfactSimpTotal - lnSumaTotalB
					lnDifSS = lnTotal - lnParaDifSS 
					If lnDif <> 0
						loRsSS.MoveLast
						loRsSS.Fields("Importe").Value = loRsSS.Fields("Importe").Value + lnDif
						loRsSS.Fields("ImporteBase").Value = loRsSS.Fields("ImporteBase").Value + lnDif						
					ENDIF
					IF lnDifSS <> 0
						loRsSS.MoveLast 
						loRsSS.Fields("Total").Value = loRsSS.Fields("Total").Value + lnDifSS 
					ENDIF	
				EndIf

				* NOTA Agrega el importe del IVA y la alicuota aplicada en la nueva subentidad E.B.
				If This.IsOk 
					Select DevDecomArtiFijo 
					Index On idimp Tag Ppal 
					Go top
					lnSumaTotalB = 0
					lnSumaTotalIVAB = 0
					DO WHILE NOT EOF() 
						lnidImpant = DevDecomArtiFijo.idimp 
						lnSumaIVAB = 0
						lnSumaImporteB = 0
						Do While (Not Eof()) And (DevDecomArtiFijo.idImp = lnidimpant) 
							lnSumaIVAB = lnSumaIVAB + DevDecomArtiFijo.IVAImpBase 
							lnSumaImporteB = lnSumaImporteB + DevDecomArtiFijo.CFACTSIMPIMPBASE 
							If (Not Eof()) And (DevDecomArtiFijo.idimp = lnidimpant) 
								Skip 1 in DevDecomArtiFijo 
							EndIf
						Enddo

						If Not Empty(lnSumaImporteB)
							This.AgregarRegistro(loRsIVA) 
							loRsIVA.Fields("IdImp").Value 			= lnidImpant
							loRsIVA.Fields("Importe").Value 		= Round(lnSumaImporteB, REDONDEO_TOTAL )
							loRsIVA.Fields("ImporteBase").Value 	= Round(lnSumaImporteB, REDONDEO_TOTAL )
							loRsIVA.Fields("IVA").Value 			= Round(lnSumaIVAB, REDONDEO_TOTAL )
							loRsIVA.Fields("IVABase").Value 		= Round(lnSumaIVAB, REDONDEO_TOTAL )
						Endif
						lnSumaTotalB = lnSumaTotalB + lnSumaImporteB
						lnSumaTotalIVAB = lnSumaTotalIVAB + lnSumaIVAB
					Enddo 
								
					* Imputo la diferencia de redondeo al último registro de sector sección
					lnDifIVA = lnIVAImp - lnSumaTotalIVAB
					lnDif = lnCfactSimpTotal - lnSumaTotalB
					If lnDif <> 0 Or lnDifIVA <> 0 
						loRsIVA.MoveLast
						loRsIVA.Fields("IVA").Value			= loRsIVA.Fields("IVA").Value + lnDifIVA
						loRsIVA.Fields("IVABase").Value		= loRsIVA.Fields("IVABase").Value + lnDifIVA
						loRsIVA.Fields("Importe").Value 	= loRsIVA.Fields("Importe").Value + lnDif
						loRsIVA.Fields("ImporteBase").Value = loRsIVA.Fields("ImporteBase").Value + lnDif
					EndIf
					
				EndIf
				* FIN NOTA E.B. 29/08/2003

				* Referencias 
				If This.IsOk 
				* Creo el Cursor 
					Create cursor DevDecomArtiRef (idempresa I, idregion I, idb I, idp I, division I, id I, scanning C(20), uxb I) 
				* Cargo el Cursor 
					Select DevDecomArtiFijo 
					Insert into DevDecomArtiRef (idempresa, idregion, idb, idp, division, id, scanning, uxb) ; 
					values (lnIdEmpresa, lnIdRegion, lnIdb, lnIdp, lnDivision, DevDecomArtiFijo.Id, DevDecomArtiFijo.Scanning, DevDecomArtiFijo.Uxb) 
				* Armo el Xml
					With This.Global.GetResource() 
						.DefaultTableType = "C" 
						.ReqFormats = "TS.ATT" 
						.AddCursor("DevDecomArtiRef") 
						lcXmlRef = .Save()
					EndWith	
				* Borro el Cursor 
					If Used("DevDecomArtiRef")
						USE In DevDecomArtiRef
					EndIf
				* Paso el Xml a Cursor 
					If This.IsOk and Not Empty(lcXmlRef) 
						myresRef = This.Global.GetResource()
						myresRef.DefaultTableType = "C"
						myresRef.ReqFormats = 'TS.ATT'
				* Llamo al servicio que me trae los BP en un Xml 
						If This.IsOk 
							With This.CrearNuevaEnt('FacProv', myresRef) 
								lcXmlRefRet = .BuscarUBPxArt(lcXmlRef,'DevDecomArtiRef') 
								If Not .IsOk 
									This.Err.SetFrom( .Err ) 
								EndIf 
							EndWith 
						EndIf 
						If This.IsOk and Not Empty(lcXmlRefRet) 
							myresRef.SetTableDef(0, , , "DevProvRef", "Idb I, IdMovP I") 
							myresRef.Load(lcXmlRefRet) 
							myresRef = null 
						EndIf
					EndIf 
				* Recorro el cursor asignando las Referencias (últimos BP del Proveedor en los que se compraron los artículos) 
					If This.IsOk 
						Select DevProvRef 
						Scan 
							This.AgregarRegistro(loRsRef) 
							loRsRef.Fields("IdTipoCompRef").Value 	= TIPOCOMP_BOLETOPAGO 
							loRsRef.Fields("IdbRef").Value 			= DevProvRef.Idb 
							loRsRef.Fields("IdMovRef").Value 		= DevProvRef.IdMovP 
						EndScan 
					EndIf 
					If Used("DevProvRef")
						USE In DevProvRef 
					EndIf
					lcXmlRef 		= .F. 
					lcXmlRefRet 	= .F. 
				EndIf
				* Fin Referencias 
			EndIf
		EndIf
				
* Comentado 25/04/2006 A.V.
*llInsertarNotas se usaba para saber si el cursor con las notas a insertar tenia datos y  
*se pasaba como parametro a t_insertar, esto traia problemas por la cantidad de parámetros
*Ahora se valida directamente si el cursor con las notas tiene datos.
*!*			If This.IsOk And loRs.RecordCount > 0 
*!*				llInsertarNotas = .T. 
*!*			EndIf 
		If This.IsOk And loRs.RecordCount <= 0 
			This.Err.SetNew( , 'No se pudieron obtener datos de la Nota para grabar.')
		EndIf

		** Cargar Datos de Retenciones de la Nota 
		If This.IsOk And This.UsaManliba 
			With This.SubEnt[7] && Retenciones
				.CargarRetencionesNota()
				If Not .IsOk
					This.Err.SetFrom(.Err, .Err.Value )
				EndIf
			EndWith
		EndIf
		
		***** JHON VALER CAMBIO - Mantis:32511 - 03/01/2020****************************
		
		loResAux = This.Global.GetResource()
		*loResAux.ReqFormats = 'DS.ADO'
		*loResAux.DefaultTableType = 'C'
		If This.IsOk
			Select distinct ID, Scanning, UxB from DevDecomArtiFijo into cursor 'CurIdScaUXB'
			loResAux.AddCursor('CurIdScaUXB')
			loResAux.ReqFormats = 'TS.ATT'
			lcXmlScanUxb   = loResAux.Save('CurIdScaUXB')
			lcTagXmlScanUxb= 'CurIdScaUXB'
			USE in CurIdScaUXB
		ENDIF
		
		SELECT DevProv
		LOCAL lnProvDiv , lnEmpReg, loRsDescuentos, xmldescuentos,FhImputacionCble
		lnEmpReg = ALLTRIM(STR(DevProv.IdEmpresa)) + ALLTRIM(STR(DevProv.IdRegion))
		lnProvDiv = ALLTRIM(STR(DevProv.idp)) + '-' + ALLTRIM(STR(DevProv.Division)) 
		This.ResMNA = This.GLOBAL.GetResource()
		This.ResMNA.ReqFormats = 'TS.ATT'
		
		FhImputacionCble = Iif(devdecom.manual == 'N' , Date(), devdecom.fhemision)
		
		This.InvocarOtraApp( This.ResMNA, 'COT', 'COTCosto', 'TraerCostosDescDevol', lcXmlScanUxb   ,lcTagXmlScanUxb , lnEmpReg , FhImputacionCble, lnProvDiv)
		*loRsDescuentos = this.resMNA.getRs("COTCostoDesc")
		xmldescuentos = this.resMNA.save("COTCostoDesc") 
		
		If This.IsOk
			With This.Global.GetResource()
				.DefaultTableType = "C"
				.SetTableDef(0, , , "Descuentos_Asiento", "idempresa I,idregion I, id I, scanning C(14),;
		 						uxb I, iddescOC C(5), monto N(5,2), porcentaje N(5,2),Tipo C(1),;
		 						idmaterializa I, afectactoprecio C(1), idconcepto I,;
		 						devolver C(1), idcuenta I") 
				.Load(xmldescuentos)
			Endwith
		EndIf
		
		
		** Jhon Valer - 29/05/2020 - apertura del asiento dependiendo si tiene o no idCuentta*********
		* CuentasSAP
		
		
		Local loResCuenta ,lcTag,lcXmlCta ,lcXmlCta2, loRes2, myresRef2 ,lcXmlRefRet2
		
		loRes2 = This.Global.GetResource()
		
		
		Select Distinct idConcepto ;
			From  DevDecomTotalVar ;
			Into Cursor LasIdConcepto Readwrite

		If Reccount('LasIdConcepto') > 0
			loResCuenta = Createobject('CRes')
			loResCuenta.Reset
			loResCuenta.AddCursor('LasIdConcepto')
			loResCuenta.ReqFormats = 'TS.ATT'
			lcXmlCta = loResCuenta.Save('LasIdConcepto')
			loResCuenta = Null
			lcTag = 'LasIdConcepto'		
	
			If This.IsOk and Not Empty(lcXmlCta) 
					myresRef2 = This.Global.GetResource()
					myresRef2.DefaultTableType = "C"
					myresRef2.ReqFormats = 'TS.ATT'
			
			Set Step On
					If This.IsOk 
						With This.CrearNuevaEnt('Nota', myresRef2) 
							lcXmlRefRet2 = .i_ListarCuentasSAP(lcXmlCta, lcTag)
							If Not .IsOk 
								This.Err.SetFrom( .Err ) 
							EndIf 
						EndWith 
					EndIf 
					If This.IsOk and Not Empty(lcXmlRefRet2) 
						myresRef2.SetTableDef( 0, , ,"DatosCta", "IdConcepto I, CuentaSAP c(7)") 
						myresRef2.Load(lcXmlRefRet2) 
						myresRef2 = null 
					EndIf
				EndIf 
			
		EndIf
		
		Select Ss, idconcepto, Sum(importe) as importe;
		into cursor descxSS;
		from Devdecomartivar;
		group by Ss, idconcepto				
		
		IF RECCOUNT("Descuentos_Asiento")> 0
			SELECT  distinct D.CuentaSAP ,A.ss ,A.importe as descuento ;  
			from descxSS as A inner JOIN Descuentos_Asiento as B ;
			ON A.idconcepto = B.idconcepto;
			inner join DatosCta D ON A.idconcepto = D.idconcepto;
			WHERE  (B.idConcepto >= 100 or B.idConcepto < 2000); &&B.idcuenta > 0
					AND B.idmaterializa = 1;
					AND B.afectactoprecio == 'N';
					AND B.devolver == 'S';
			INTO CURSOR Descuentos_aux
			******************************************************************************
			** Jhon Valer - Mantis:33273 - 21/02/2020 - 
			** se agrega modificacion para que se agrupe por cuentas 19/02/2020
			Select CuentaSAP ,ss, Sum(descuento) as descuento;
			from Descuentos_aux;
			group by CuentaSAP,ss;
			INTO CURSOR Descuentos_final;
			
			If Used("Descuentos_aux")
				USE in Descuentos_aux
			EndIf
			*******************************************************************************
		EndIf
		***	*******************************************************************************	

		******* FIN CAMBIO - Mantis:32511 - 03/01/2020 *********************************
		*-- preparo el asiento
*		If This.IsOk And (This.GeneraAsiento and llInsertarNotas) 
		If This.IsOk And (This.GeneraAsiento)
			lcXmlAsiento = This.GenerarXmlAsiento(lnIdbAdm) 
		Endif

		*-- preparo la ctacte
*		If This.IsOk And (This.GeneraCtaCte and llInsertarNotas) 
		If This.IsOk And (This.GeneraCtaCte) 
			lcXmlCtaCte = This.PrepararCtaCte() 
		EndIf
		** Se agrega para matar el cursor de descuentos
			If Used("Descuentos_final")
				USE in Descuentos_final
			EndIf

		*-- si corresponde genera mensaje para BizTalk del evento actual
		If This.isok And This.AutoGenerarMsgBts
			This.GenerarMsgBtsFromTables( lcxmldev, "Upsert", "I")
		Endif

		*-- Solo si esta grabando en tablas temporales ...
*		If This.isok And (This.UsaManliba and llInsertarNotas) 
		If This.isok And (This.UsaManliba) 
			*-- Prepara para grabar en tablas temporales ...
			This.PrepGuardarMAN(beTipoValInse)
			*-- Llamo al insertar de detalles en Manliba ...
			If This.isok
				This.InsertarTmp()
			Endif
		Endif

		*-- Levanta el Res modificado y vuelve a realizar el SAVE ...
		*-- se hace depues de la inserrccion en manliba para poder utilizar
		*-- PrepGuardarMAN para hacer otras modificaciones !!!
*		If This.isok And (!Empty(This.CampoIdInterno) and llInsertarNotas) 
		If This.isok And !Empty(This.CampoIdInterno)
			This.Res.Reqformats     = 'DS.ADO'
			This.Res.ReqFormatsUpda = 'UP.ADO'
			* Modificado al Estandar Por Juan Pablo Rodriguez
			* lcXml = This.Res.Save(This.NomEntidad, "*")
			lcxml = This.Res.Save(This.NomEntidad)
			* Fin Modificado
		Endif

		If This.isok
* A.V. no se pasa el ultimo parametro (llInsertarNotas)
*			lcResult = This.InvocarT("t_InsertarDebitoDevDecom", lcxml, lcXmlCtaCte, lcXmlAsiento, lnIdb, lnidMov, cTs, llInsertarNotas) 
			lcResult = This.InvocarT("t_InsertarDebitoDevDecom", lcxml, lcXmlCtaCte, lcXmlAsiento, lnIdb, lnidMov, cTs) 
		EndIf

		*-- Elimina las tablas de Manliba .... para no dejar basura aunqie triga error
		If This.UsaManliba
			This.EliminarTmp()
		Endif

		If Used("ProvDivCom")
			USE in ProvDivCom
		EndIf

		If Used("Impuestos")
			Use in Impuestos
		Endif

		If Used("ImpItem")
			USE in ImpItem
		EndIf

		If Used("NCDescOC")
			USE in NCDescOC
		Endif
		
		If Used("DevDecomTotalVar")
			Use In DevDecomTotalVar
		Endif
		
		IF Used("DevDecomTotalFijo")
			Use In DevDecomTotalFijo
		Endif
		
		If Used("DevDecomArtiFijo")
			Use In DevDecomArtiFijo
		Endif
		
		


		loRs			= Null
		loRsSS			= Null
		loRsIVA			= Null
		loRsMotivo 		= Null 
		loRsRef 		= Null 
		loRsTotFijo 	= Null 
		loRsTotVar 		= Null 
		loRsArt 		= Null 
		lcxml			= Null
		lcXmlDev 		= Null 
		lcXmlDevSGL 	= Null 
		lcXmlDevDecom 	= Null 
		lcXmlRef 		= Null 
		lcXmlRefRet 	= Null 

 		Return Iif(This.isok, lcResult, Null) 
	EndFunc

	*===================================================================
* A.V. No se usa el ultimo parametro
*	Function T_InsertarDebitoDevDecom(lcxml, lcXmlCtaCte, lcXmlAsiento, lnIdb, lnidMov, cTs, llInsertarNotas) 
	Function T_InsertarDebitoDevDecom(lcxml, lcXmlCtaCte, lcXmlAsiento, lnIdb, lnidMov, cTs) 
	*==================================================================
		Local lcRet, lcIRA
		lcRet = '' 

		This.InvocarOtraApp( , "SGL", "DevDecom", "CambiarEstado", lnIdb, lnidMov, cTs) 
*		If This.IsOk and llInsertarNotas 
		If This.IsOk 
			lcIRA = This.CodigoIRA(TIPOCOMPDET_NOTAS_PF_NDV)
			lcRet = This.T_Insertar(lcXml, lcXmlCtacte, lcIRA, lcXmlAsiento, .F., .F.)
		EndIf
				
		*!* Modificado por LB el 29/04/2011. Envío de las Devoluciones/Decomisos en forma electrónica al Provedor.	
		IF This.IsOk
			This.InvocarOtraApp( , "SGL", "DevDecom", "EnviarDatosFacturaElectronica", lnIdb, lnidMov) 
		ENDIF
		
		Return lcRet

	Endfunc

	*===================================================================	
	Function ValidarCCConEmpresaRegion(lnIdEmpresa, lnIdRegion, lnIdb) 
	*===================================================================
		Local loRes 
		Local lnIdEmpresaXIdb, lnIdRegionXIdb 

		loRes = This.Global.GetResource()

		If This.IsOk
			This.InvocarOtraApp( loRes, "MNL", "CC", "LeerXIdb", lnIdb) 
		EndIf
		
		If This.IsOk
			With loRes.GetRs("CC")
				If .RecordCount > 0
					lnIdEmpresaXIdb = .Fields("IdEmpresa").Value 
					lnIdRegionXIdb  = .Fields("IdRegion").Value 
					If (lnIdEmpresa <> lnIdEmpresaXIdb) or (lnIdRegion <> lnIdRegionXIdb) 
						This.Err.SetNew( 112, "El CC de la Devolución/Decomiso no pertenece a la Empresa - Región seleccionada" ) 
					EndIf
				Else
					This.Err.SetNew( 111, "No se puede obtener la Empresa - Región del CC" ) 
				Endif
			EndWith
		EndIf

		loRes = Null
		
 		Return Iif(This.IsOk, '', Null) 
	EndFunc

	*===================================================================
	Function NumerarLegal(lcXmlCtaCte, llPrenum)
	*===================================================================
		Local lcRet, lnIdMov, lnIdTipoCompDet, lnidb, lnidempresa, lnPrefijo, lnidtipocomp 
		Local lnNumLegal 
		Local loRsCtaCte As adodb.recordset, loRs as Adodb.Recordset
		Local loRes as Object
		Local lnCant, lnCont, lntipocompdet
		
		loRes = This.Global.GetResource()
		If Not loRes.Load(lcXmlCtaCte)
			This.Err.setfrom( loRes.Err, loRes.Err.Value)
		Endif

		If This.IsOK
			lorsctacte 	= loRes.GetRs("CtaCte")
			loRs		= This.Res.GetRs(This.NomTabla)
		EndIf

		For j = 1 to 4 
			do case
				case j = 1 
					lntipocompdet = TIPOCOMPDETNOTASDEB_A
				case j = 2 
					lntipocompdet = TIPOCOMPDETNOTASDEB_B
				case j = 3 
					lntipocompdet = TIPOCOMPDETNOTAS_A
				case j = 4
					lntipocompdet = TIPOCOMPDETNOTAS_B
			endcase			
			loRs.filter = "IdTipoCompDet = " + alltrim(Str(lntipocompdet)) + " And Prefijo <> 0 "
			loRsCtaCte.Filter = "IdTipoCompExt = " + alltrim(Str(lntipocompdet))
			If loRs.RecordCount <> loRsCtaCte.RecordCount 
				This.Err.SetNew( , "No coincide la cantidad de Notas con la Cta. Cte.")
				Exit
			EndIf
			lnCant = loRs.Recordcount
			If lnCant > 0 
				loRs.MoveFirst
				loRsCtaCte.MoveFirst 
				lnCont = 1 
*					If Not Empty(loRs.Fields("Prefijo").Value) 
*					If This.IsOk
				lnNumLegal = This.ObtenerNumeroLegal(loRs.Fields("Prefijo").Value, loRs.Fields("IdTipoCompDet").Value, llPrenum, lnCant) 
				Do While Not loRs.Eof
					loRs.Fields("NroNota").Value			= lnNumLegal - lnCant + lnCont 
					loRsCtacte.Fields("NroCompExt").Value	= Padl(loRs.Fields("Prefijo").Value,this.lnLongPrefijo,"0") + Padl(loRs.Fields("NroNota").Value,8,"0")									
					lnCont = lnCont + 1 
					loRs.MoveNext
					loRsCtaCte.MoveNext
				Enddo
*					EndIf
*					EndIf
			EndIf
			loRs.filter = "" 
			loRsCtaCte.Filter = ""
		Next

		If This.IsOK and (loRs.Recordcount > 0 and loRsCtaCte.RecordCount > 0) 
			loRs.MoveFirst
			loRsCtaCte.MoveFirst
		EndIf

		If This.IsOk
			lcXmlCtaCte = loRes.Save()
		Endif

		loRsCtaCte 	= Null
		loRs		= Null
		loRes 		= Null

		Return Iif(This.IsOk,lcXmlCtaCte,Null)
	Endfunc

	*===================================================================
	Function EliminarManliba(lnIdTemp)
	*===================================================================
		This.IdTemp = lnIdTemp
		If This.isok
			This.PrepararSubEnt()
		Endif
		If This.isok
			This.EliminarTmp()
		Endif

		Return This.isok
	Endfunc

	*===================================================================
	Function GenerarCursorMotivoCom(lnidempresa, lnidregion, lcClaveSistemas, lnIdTipoCompDet)
	*===================================================================
		Local lcXmlMotivo

		If Used("Motivos")
			Use In Motivos
		Endif

		Create Cursor Motivos(Motivo c(100), SignoMotivo i, IdCuenta i, IdSubCuenta i, IdMotivo i, CuentaObjeto c(10), Descrip c(100))
		* Motivo = A.Descrip, A.SignoMotivo, B.IdCuenta, B.IdSubCuenta, A.IdMotivo, C.CuentaObjeto, C.Descrip
		lcXmlMotivo = This.InvocarOtraAPP( , "MNL", "MotivoCom", "ListarxTipoSis", lnidempresa, lnidregion, lcClaveSistemas, lnIdTipoCompDet )
		If This.IsOk
			With This.Global.GetResource()
				.DefaultTableType = "C"
				.Load(lcXmlMotivo)
			Endwith
		Endif
		Index On IdMotivo Tag Ppal

		lcXmlMotivo = Null
		
		Return This.IsOk
	Endfunc

	*===================================================================
	Function GenerarCursorAlicuota(lnidImpTipo)
	*===================================================================
		Local lcXmlAlicuotas

		lcXmlAlicuotas = This.InvocarOtraAPP(, "MNI", "Impuestos", "ListarAlicuotas", lnidImpTipo)
		If This.IsOk
			With This.Global.GetResource()
				.DefaultTableType = "C"
				.SetTableDef(0, , , "Alicuotas", "IdImp I, Alicuota n(15,2)") 
				.Load(lcXmlAlicuotas)
			Endwith
		Endif
		Index On IdImp Tag Ppal
		lcXmlAlicuotas = Null

		Return This.IsOk
	Endfunc

	*===================================================================
	Function ObtenerCategIVAProv(lnIdp)
	*===================================================================
		Local lnCategIVA, loRes

		loRes = This.Global.GetResource()
		This.InvocarOtraAPP( loRes, "MNP", "ProvDivImp", "Leer", lnIdp)
		If This.IsOk
			With loRes.GetRs("ProvDivImp")
				If .RecordCount > 0
					lnCategIVA = .Fields("IdCategIVA").Value
				Else
					This.Err.SetNew( 222, "No se pudo obtener la categoría del IVA del proveedor" )
				Endif
			Endwith
		Endif
		loRes = Null

		Return Iif(This.IsOk, lnCategIVA, Null)
	Endfunc


	*===================================================================
	Function ObtenerIdTipoCompDet(lnCategIVA, lnidtipocomp)
	*===================================================================
		Local lcTipoCompDet, lnIdTipoCompDetN

		*-- Obtengo IdTipoCompDet
		If This.IsOk
			lcTipoCompDet = This.ObtenerLetraTipoCompDet(lnCategIVA)
			If This.IsOk
				This.GenerarCursorTipoCompDet()
				If This.IsOk
					Select TipoCompDet
					Locate For Letra = lcTipoCompDet And IdTipoComp = lnidtipocomp
					If Found()
						lnIdTipoCompDetN = IdTipoCompDet
					Else
						This.Err.SetNew( 223, "No se pudo obtener el Tipo de Comprobante" )
					Endif
				Endif
				If Used("TipoCompDet")
					Use In TipoCompDet
				Endif
			Endif
		Endif
		Return Iif(This.IsOk, lnIdTipoCompDetN, Null)
	Endfunc

	*===================================================================
	Function ObtenerLetraTipoCompDet(lnCategIVAProv)
	*===================================================================
		Local lcTipoCompDet
		Local lcXmlStruct
		Local lcXmlLIVA
		Local myres

		lcXmlLIVA = This.InvocarOtraAPP( , "MNL", "RelCatIVA", "DarLetra", CATEGORIA_IVA_EMPRESA, lnCategIVAProv )

		If This.IsOk
			lcXmlStruct = "Letra C(1)"
			myres = This.Global.GetResource()
			myres.SetTableDef( 0, , ,"RelCatIVA", lcXmlStruct)
			myres.DefaultTableType = 'C'
			myres.reqformats = 'TS.ATT'
			myres.Load(lcXmlLIVA)
		Endif

		If Used("RelCatIVA") And Reccount("RelCatIVA")> 0 then
			lcTipoCompDet = RelCatIVA.Letra
		Else
			This.Err.SetNew( 224, "No se pudo leer la forma de impresión" )
		Endif

		If Used("RelCatIVA")
			Use In RelCatIVA
		Endif

		lcXmlLIVA 	= Null
		myres		= Null

		Return Iif(This.IsOk, lcTipoCompDet, Null)
	Endfunc

	*===================================================================
	Function GenerarCursorTipoCompDet()
	*===================================================================
		Local lcXmlTipoCompDet
		*-- Si no existe el cursor, lo creo
		If Not Used("TipoCompDet")
			Create Cursor TipoCompDet(IdTipoCompDet i, IdTipoComp i, Letra c(1))
			lcXmlTipoCompDet = This.InvocarOtraAPP( , "MNL", "TipoCompDet", "ListarDocCtaCte" )
			If This.IsOk
				With This.Global.GetResource()
					.DefaultTableType = "C"
					.Load(lcXmlTipoCompDet)
				Endwith
			Endif
			Index On IdTipoCompDet Tag Ppal
		Endif
		lcXmlTipoCompDet = Null
		Return This.IsOk
	Endfunc

	*===================================================================
	Function i_Percepciones(lIdEmpresa, lIdOrden, lPeriodo, lcXml, lcxmltag)
	*===================================================================
		Local ldFechadesde, ldFechahasta, lcSetDate, lcCentury
		lcCentury =	Set("century")
		lcSetDate = Set("DATE")
		Set Date to DMY
		Set Century ON
		ldFechadesde = Ctod("01/" + Left(lPeriodo,2) + "/" + Right(lPeriodo,4))
		ldFechahasta = (Gomonth(ldFechadesde,1) - 1)
		
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.proclistarex( "Percepciones", lIdEmpresa, lIdOrden, ldFechadesde, ldFechahasta, lcXml, lcxmltag)
		Set Date to &lcSetDate
		Set Century &lcCentury

		Return Iif(This.isok, This.res.Save(), Null)
	Endfunc
	*===================================================================
	Function i_ListarPendApr(tnIdEmpresa,tnIdRegion,tniIdP,tnDivision,tnSector,tnSeccion,tcOrigen)
	*===================================================================
		* Devuelve una lista XML de registros con las cuotas pendientes
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		IF This.ProcListarEx("ListarPendApr",tnIdEmpresa,tnIdRegion,tniIdP,tnDivision,tnSector,tnSeccion,tcOrigen)
			Return This.Res.Save()
		EndIf 
	EndFunc

	*===================================================================
	Function i_ListarxAprobado(tnIdEmpresa,tnIdRegion)
	*===================================================================
		* Devuelve una lista XML de registros con las cuotas aprobadas pendientes de generación pendientes
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		IF This.ProcListarEx("ListarxAprobado",tnIdEmpresa,tnIdRegion)
			Return This.Res.Save()
		EndIf 
	ENDFUNC
	*===================================================================
	Function i_GrabarAnulacion(lnidtipocomp,lnidb,lnidnota,lnidtipocompDoc,lnidbDoc,lnidnotaDoc)
	*===================================================================
		IF This.ProcEjecutar("GrabarAnulacion",lnidtipocomp,lnidb,lnidnota,lnidtipocompDoc,lnidbDoc,lnidnotaDoc)
	   		Return This.Res.Save()
		EndIf 
	EndFunc
		*===================================================================
	Function i_ListarCuentasSAP(tcxml, tctag)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -	
	** Jhon Valer
		This.res.ReqFormats = 'TS.ATT'
		If This.ProcListarEx("ListarCuentasSAP", tcxml, tctag)
			Return lcXml = this.Res.save()
		EndIf
		Return Null
	EndFunc
	*===================================================================

EndDefine


**************************************************************************************
Define Class NdNcEmp As cwrapper OlePublic
**************************************************************************************
	*===================================================================
	Function leer(lcxmlerr,lcterminal,lcreqformats,lnid)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			This.bizent.i_leer(lnid);
			))
	Endfunc
	*===================================================================
	Function Nuevo(lcxmlerr,lcterminal,lcreqformats)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			This.bizent.i_nuevo();
			))
	Endfunc
	*===================================================================
	Function insertar(lcxmlerr,lcterminal,lcreqformats,lcXml,lcPais)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			This.bizent.i_insertar(lcXml,lcPais);
			))
	Endfunc
	*===================================================================
	Function modificar(lcxmlerr,lcterminal,lcreqformats,lcXml)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			This.bizent.i_modificar(lcXml);
			))
	Endfunc
	*===================================================================
	Function nuevocompleto(lcxmlerr,lcterminal,lcreqformats)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			This.bizent.i_nuevocompleto();
			))
	Endfunc
	*===================================================================
	Function LeerCompleto(lcxmlerr,lcterminal,lcreqformats,lnidb, lnIdMov, lnidtipocomp)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			This.bizent.i_leercompleto(lnidb, lnIdMov, lnidtipocomp);
			))
	Endfunc
	*===================================================================
	Function ListarPendApr(lcXmlErr,lcterminal,lcreqformats,tnIdEmpresa,tnIdRegion,tniIdP,tnDivision,tnSector,tnSeccion,tcOrigen)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr								,;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null		,;
			This.BizEnt.i_ListarPendApr(tnIdEmpresa,tnIdRegion,tniIdP,tnDivision,tnSector,tnSeccion,tcOrigen)	;
			))
	EndFunc

*!*		*===================================================================
*!*		Function reimpresioncomp_old(lcxmlerr,lcterminal,lcreqformats,lnidtipocomp,lnidb,lnidnota,lnnrocompcontramov,lcnrocompreimp)
*!*			*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*			Return This.retornarresultado( @lcxmlerr, ;
*!*				iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
*!*				this.bizent.i_reimpresioncomp(lnidtipocomp,lnidb,lnidnota,lnnrocompcontramov,lcnrocompreimp);
*!*				))
*!*		Endfunc
*!*		*===================================================================
*!*		Function reimpresioncomp2(lcxmlerr,lcterminal,lcreqformats,lnidtipocomp,lnidb,lnidnota,lcPais)
*!*			*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*			Return This.retornarresultado( @lcxmlerr, ;
*!*				iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
*!*				this.bizent.i_reimpresioncomp2(lnidtipocomp,lnidb,lnidnota,lcPais);
*!*				))
*!*		Endfunc
	*===================================================================
	Function reimpresioncomp(lcxmlerr,lcterminal,lcreqformats,lnidtipocomp,lnidb,lnidnota,lcPais)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.i_reimpresioncomp(lnidtipocomp,lnidb,lnidnota,lcPais);
			))
	Endfunc
	*===================================================================
	Function impresioncomp(lcxmlerr,lcterminal,lcreqformats,lnidtipocomp,lnidb,lnidnota,lcPais)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.i_impresioncomp(lnidtipocomp,lnidb,lnidnota,lcPais);
			))
	Endfunc
	*===================================================================
	Function asignarnumlegal(lcxmlerr,lcterminal,lcreqformats,lnidtipocomp,lnidb,lnidnota,lnnrocomplegal,lcts)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.asignarnumlegal(lnidtipocomp,lnidb,lnidnota,lnnrocomplegal,lcts);
			))
	Endfunc
	*===================================================================
	Function Materializar(lcxmlerr,lcterminal,lcreqformats, lnidb, lnidtipocomp, lnidnota, lcTs, lcPais)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			This.bizent.i_Materializar(lnidb, lnidtipocomp, lnidnota, lcTs, lcPais);
			))
	Endfunc
	*===================================================================
	Function GenerarNDONXml(lcXmlErr,lcTerminal,lcReqFormats,lnIdEmpresa,lnIdRegion,lcXmlNDON) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.i_GenerarNDONXml(lnIdEmpresa,lnIdRegion,lcXmlNDON); 
			))
	Endfunc
	*===================================================================
	Function InsertarDebitoDevDecom(lcXmlErr,lcTerminal,lcReqFormats,lnIdEmpresa, lnIdRegion, lnIdb, lnidMov, lnIdp, lnDivision, cTs, lcPais, lcXmlDev) 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
			This.BizEnt.I_InsertarDebitoDevDecomXml(lnIdEmpresa, lnIdRegion, lnIdb, lnidMov, lnIdp, lnDivision, cTs, lcPais); 
			))
	Endfunc
	*===================================================================
	Function InsertarDebitoAnulacion(lcxmlerr,lcterminal,lcreqformats,lnidtipocomp,lnidb,lnidnota,lcPais,lcObserv,lcNvoEstado)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.i_InsertarDebitoAnulacion(lnidtipocomp,lnidb,lnidnota,lcPais,lcObserv,lcNvoEstado);
			))
	Endfunc
	*===================================================================
	Function Percepciones(lcXmlErr,lcTerminal,lcReqFormats, lIdEmpresa, lIdOrden, lPeriodo, lcXml, lcxmltag)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Percepciones(lIdEmpresa, lIdOrden, lPeriodo, lcXml, lcxmltag);
			))
	EndFunc
	*===================================================================
	Function Emitir(lcXmlErr,lcTerminal,lcReqFormats, lnIdTipoComp,lnIdb,lnIdNota,lcTs )
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Emitir(lnIdTipoComp,lnIdb,lnIdNota,lcTs);
			))
	EndFunc
	*===================================================================
	Function EmitirXML( lcXmlErr, lcTerminal, lcReqFormats, lcXML, lcTagXML )
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_EmitirXML(lcXML, lcTagXML);
			))
	EndFunc
	*===================================================================
	Function LeerxPreNum(lcxmlerr,lcterminal,lcreqformats,lcLetra,lnPrefijo,lnNroLegal)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			This.bizent.i_LeerxPreNum(lcLetra,lnPrefijo,lnNroLegal);
			))
	Endfunc
	*===================================================================
	Function AprobarNotas(lcXmlErr,lcterminal,lcreqformats,lcXml,lnIdEmpresa,lnIdRegion)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr								,;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null		,;
			This.BizEnt.i_AprobarNotas(lcXml,lnIdEmpresa,lnIdRegion)     	;
			))
	*===================================================================
	Function CambiarEstadoconLog(lcXmlErr,lcterminal,lcreqformats,lnidTipoComp,lnidb,lnIdNota,lcEstado,lcTS,lcXML)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr								,;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null		,;
			This.BizEnt.i_CambiarEstadoconLog(lnidTipoComp,lnidb,lnIdNota,lcEstado,lcTS, lcXML) 	;
			))

	*===================================================================
	Function CambiarEstadoXML(lcXmlErr,lcTerminal,lcReqFormats,lcXml,lcTag,lcEstado)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_CambiarEstadoXml(lcXml,lcTag,lcEstado);
			))
	EndFunc

	*===================================================================
	Function LogAutorizacionOn(lcXmlErr,lcterminal,lcreqformats,lnIdOn, lnIdCuota,lcEstado,lcXML)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr								,;
			iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null		,;
			This.BizEnt.i_LogAutorizacionOn(lnIdOn, lnIdCuota,lcEstado,lcXML) 	;
			))
	*===================================================================
	 Function GrabarAnulacion(lcxmlerr,lcterminal,lcreqformats,lnidtipocomp,lnidb,lnidnota,lnidtipocompDoc,lnidbDoc,lnidnotaDoc)
	 *- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		  Return This.RetornarResultado( @lcXmlErr        ,;
		   iif(Not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null  ,;
		   this.bizent.i_GrabarAnulacion(lnidtipocomp,lnidb,lnidnota,lnidtipocompDoc,lnidbDoc,lnidnotaDoc);
		   ))
  	 EndFunc
  	 
  
Enddefine