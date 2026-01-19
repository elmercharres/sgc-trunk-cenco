#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
Define Class BizNdNcPF As BizNota
**************************************************************************************

	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad 		= "NdNcPF"
	IdTipoComp 		= TIPOCOMPNOTAS_PF

	GeneraAsiento 	= .F.
	GeneraCtaCte  	= .F.
	NumeracionLegal = .F.


	*===================================================================
	Function i_CambiarEstado(lcxml, lcxmltag, lcEstado)
		If Not This.procejecutar( "CambiarEstado" ,'TS.ATT', lcxml, lcxmltag, lcEstado)
			This.err.setnew( 230,'No se pudo cambiar el estado de los documentos pro-forma')
		Endif
		Return Iif(This.isok, '', Null)
	Endfunc
	*===================================================================


	*===================================================================
	Function i_GenerarNDON(lnIdEmpresa,lnIdRegion,lnIdON,lnIdTipoON,lnIdCuota,lnIdMotivo,lnIdCuenta,lnIdSubCuenta,lnIdMoneda,lnIdp,lnDivision,lnImporte,lnIdbImpContable,lnIdMaterializa,lnSS,lcTs) 
	*==================================================================
		Local loRsSS As adodb.recordset, loRs As adodb.recordset 
		Local loRsFijo As adodb.recordset
		Local lnValorConv, loRes
		Local lnIdbAdm, lnPrefijo, lcXml
		Local lnSumaTotal, lnSumaTotalB, lnSumaSs, lnSumaSSB 
		Local lnporcIVA, lnIva, lnIvaB 
		Local lcResult

*!*			** Temporal hasta resolver el SS
*!*			If Empty(lnIdsubcuenta) or IsNull(lnIdSubcuenta)
*!*				This.err.setnew( 231, "Subcuenta no Informada")
*!*			endif

		If This.IsOk and lnImporte <> 0
			If This.IsOK
				*-- hago un nuevo completo 
				This.NuevoCompleto()
			EndIf

			*-- hago un getrs de notatotalss 
			If This.isok
				loRsSS = This.Res.GetRs("NotaTotalSS")
			Endif

			If This.IsOk
				loRsFijo = This.Res.GetRs("FACNotaFijo")
				loRsFijo.AddNew
			EndIf
			

			*-- preparo subentidades 
			If This.isok
				This.PrepararSubEnt()
			Endif

			*-- seteo el IdTIpoComp 
			This.IdTipoComp = TIPOCOMPNOTAS_PF 		

			*-- obtengo el valor de conversión actual de la moneda 
			If This.isok
				lnValorConv = This.TraerValorConvActualMoneda(lnIdMoneda)
			Endif

			*-- asignación del prefijo 
			If This.isok
				*-- obtengo la administración de la región 
				If This.IsOk
					lnIdbAdm = This.ObtenerAdminReg(lnIdEmpresa, lnIdRegion)
				EndIf
				*-- obtengo el prefijo  
				If This.isok
					lnPrefijo = This.ObtenerCC(lnIdbAdm)
				EndIf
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
			

			*-- cargo la cabecera 
			If This.isok
				loRs = This.Res.GetRs(This.Nomtabla)
				loRs.Fields("IdTipoComp").Value		= This.IdTipoComp 
				loRs.Fields("IdEmpresa").Value 		= lnIdEmpresa 
				loRs.Fields("IdRegion").Value 		= lnIdRegion 
				loRs.Fields("Idb").Value 			= lnIdbAdm
				loRs.Fields("Prefijo").Value  		= lnPrefijo
				loRs.Fields("IdTipoCompDet").Value 	= TIPOCOMPDET_NOTAS_PF_NDON 
				loRs.Fields("FhVigencia").Value 	= loRs.Fields("FhGeneracion").Value 	
				loRs.Fields("FhImpContable").Value 	= Null
				loRs.Fields("Idp").Value 			= lnIdp 
				loRs.Fields("Division").Value 		= lnDivision 
				loRs.Fields("TipoMotivo").Value		= "N"
				loRs.Fields("IdMotivo").Value 		= lnIdMotivo 
				loRs.Fields("IdCuenta").Value 		= lnIdCuenta 
				loRs.Fields("IdSubCuenta").Value 	= lnIdSubCuenta 
				loRs.Fields("IdbImpContable").Value = lnIdbImpContable
				loRs.Fields("IdMonedaComp").Value 	= lnIdMoneda 
				loRs.Fields("ValorConv").Value 		= lnValorConv 
				loRs.Fields("Estado").Value			= "P" 

				** Por Necesidad y Urgencia. Es nesario
				loRs.Fields("DtoAsociado").Value 	= Alltrim(Str(lnIdMaterializa))
			Endif

			*-- cargo el DocAsociado
			If This.isok
				This.AgregarDocAsoc(TIPOCOMP_ON, lnIdbAdm, lnIdON) 
				If Not This.isok
					This.err.SetFrom(This.err, This.err.Value)
				Endif
			Endif

			*-- cargo el Motivo Comercial
			If This.isok
				This.AgregarMotivoCom("N") 
			Endif

			*-- obtengo el IVA 
			If This.isok
				lnporcIVA = This.ObtenerIva()
			Endif


			*-- valorizar 
			If This.isok
				lnSumaTotal		= lnImporte 
				lnSumaTotalB	= lnImporte * lnValorConv 

				If Empty(lnIdSubCuenta) or IsNull(lnIdSubCuenta)
					loRsSS.AddNew
					loRsSS.Fields("SS").Value 			= lnSS 
					loRsSS.Fields("Importe").Value 		= Round(lnSumaTotal,  REDONDEO_TOTAL )
					loRsSS.Fields("ImporteBase").Value 	= Round(lnSumaTotalB, REDONDEO_TOTAL )
				Endif

				If This.isok
					lnSumaTotal		= Round(lnSumaTotal,  REDONDEO_TOTAL )
					lnSumaTotalB	= Round(lnSumaTotalB, REDONDEO_TOTAL )
					lnIva			= Round(lnSumaTotal  * lnporcIVA / 100, REDONDEO_TOTAL )
					lnIvaB			= Round(lnSumaTotalB * lnporcIVA / 100, REDONDEO_TOTAL )
					loRsFijo.Fields("CFACTSIMPIMP").Value 		= lnSumaTotal
					loRsFijo.Fields("CFACTSIMPIMPBASE").Value 	= lnSumaTotalB
					loRsFijo.Fields("IVAIMP").Value 			= lnIva
					loRsFijo.Fields("IVAIMPBASE").Value 		= lnIvaB
					loRsFijo.Fields("TOTALIMP").Value 			= lnSumaTotal  + lnIva
					loRsFijo.Fields("TOTALIMPBASE").Value 		= lnSumaTotalB + lnIvaB
				Endif
			Endif


			If This.isok And !Empty(This.CampoIdInterno)
				This.ObtieneyReemplazaIdInterno()
			Endif

			*-- si corresponde genera mensaje para BizTalk del evento actual
			If This.isok And This.AutoGenerarMsgBts
				This.GenerarMsgBtsFromTables( lcxml, "Upsert", "I")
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

		EndIf
		

		*-- invoco a t_GenerarNDProForma en forma transaccional 
		If This.isok
			lcResult = This.InvocarT("t_GenerarNDON", lcxml, lnIdON, lnIdCuota, lcTs) 
		Endif

		*-- Elimina las tablas de Manliba .... para no dejar basura aunqie triga error
		If This.UsaManliba
			This.EliminarTmp()
		Endif

		loRs 	= Null
		loRsFijo= Null
		loRsSS	= Null
		lcxml	= Null
		loRes 	= Null

		Return Iif( This.isok, lcResult, Null)
	Endfunc

	*===================================================================
	Function t_GenerarNDON(lcxml, lnIdON, lnIdCuota, lcTs)
	*==================================================================
		Local lcRet
		
		This.InvocarOtraApp( , "COM", "ONCabe", "CambiarEstado", lnIdON, lnIdCuota, "S", lcTs) 
		If Not Empty(lcxml)
			lcRet = Iif(This.isok, This.T_Insertar(lcxml), Null)
		Else
			lcRet = ''
		EndIf
		
		Return lcRet
		
	Endfunc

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
	Function PrepararNCDescOC(lnIdbAdm, lcXmlCtaCte)
	*==================================================================
		Local lnIdConcepto, lnIdSubCuenta, lnSSant
		Local lnidtipocomp, lnidb, lnIdMov, lnPrefijo, lnidempresa, lnidregion
		Local loRsArt As adodb.recordset, loRsFijo As adodb.recordset, loRsSS As adodb.recordset
		Local loRsTot As adodb.recordset, loRes
		Local lnIdp, lnCategIVAProv, lnIdTipoCompDetN
		Local lnNroCAI, ldFhVtoCAI, ldFechaSvr, lcEmision
		LOCAL lnidborig , lnIdMovOrig , lnIdTipoCompOrig , lnValorConv
		Local lnSumaSs, lnSumaSsB, lnSumaConcepto, lnSumaConceptoB, lnporcIVA, lnIva, lnIvaB
		LOCAL lcEsMonedaBase 
			


		This.IdTipoComp = TIPOCOMPNOTAS_CREMP

		If This.IsOk
			lnporcIVA = This.ObtenerIva()
		Endif

		If This.IsOk
			* Agrego un Registro en el rs fijo de totales
			loRsSS	 = This.Res.GetRs("NotaTotalSS")
			loRsFijo = This.Res.GetRs("FACNotaFijo")
		Endif

		With This.Res.GetRs(This.NomTabla)
			lnidb		= .Fields("Idb").Value
			lnIdMov		= .Fields("IdNota").Value
			lnidtipocomp= .Fields("IdTipoComp").Value
			lnidempresa	= .Fields("IdEmpresa").Value
			lnidregion	= .Fields("IdRegion").Value
			lnIdp		= .Fields("Idp").Value
			ldFechaSvr	= .Fields("FhGeneracion").Value
		Endwith

		*-- Busco Categoría IVA del Proveedor
		If This.IsOk
			lnCategIVAProv = This.ObtenerCategIVAProv(lnIdp)
		Endif

		*-- obtengo el nuevo tipocompdet
		If This.IsOk
			lnIdTipoCompDetN = This.ObtenerIdTipoCompDet(lnCategIVAProv, This.IdTipoComp)
		Endif

		If This.IsOk
		* Obtener el NroCAI y la Fecha de Vto del CAI.
			This.TraerDatosCAI( lnIdbAdm, This.IdTipoComp, lnIdTipoCompDetN, ldFechaSvr, @lnNroCAI, @ldFhVtoCAI, @lcEmision )
		Endif

		If This.IsOk
			With This.Res.GetRs("NotaDoc")
				lnidborig			= .Fields("IdbDoc").Value
				lnIdMovOrig			= .Fields("IdMovDoc").Value
				lnIdTipoCompOrig 	= .Fields("IdTipoCompDoc").Value
			EndWith
		EndIf
		
		If This.IsOK
			lnPrefijo = This.ObtenerCC(lnidb)
		EndIf
		
		* Cargar el Motivo Comercial
		* Si ya existe el Motivo
		If This.IsOk
			This.AgregarMotivoCom("C")
		Endif
		* Fin Carga Motivo Comercial

		* Cargar el DocAsociado
		If This.IsOk
			This.AgregarDocAsoc(lnidtipocomp, lnidb, lnIdMov)
		Endif
		* Fin Carga de Motivo

		If This.IsOk
			lnValorConv = 1.00
			lcEsMonedaBase = "S"
		Endif

		If This.IsOk
			This.GenerarCursorDescuentosOC()
		Endif

		If This.IsOk
			loRes = This.Global.GetResource()
		Endif

		* Invocar al servicio de SGL que trae los artículos y la valorización (artículos y totales)
		If This.IsOk
			This.InvocarOtraAPP( loRes, "SGL", "DevDecom", "TraerValorizacionxFac", lnidborig, lnIdMovOrig, lcEsMonedaBase, lnidempresa, lnidregion)
		Endif
		* Fin Invocar a SGL

		If This.IsOk
			If loRes.IsTable("DevDecomArtiVar")
				loRsArt = loRes.GetRs("DevDecomArtiVar")
				loRsArt.Sort = "SS ASC"
			Endif

			loRsTot = loRes.GetRs("DevDecomTotalVar")
		Endif

		If This.IsOk
			Select Descuentos
			Scan for Devolver = "S"
				lnIdConcepto = Descuentos.IdConcepto
				lnIdSubCuenta = Descuentos.IdSubCuenta

				lnSumaConcepto  = 0
				lnSumaConceptoB = 0
				If Not Isnull(lnIdSubCuenta) And Not Empty(lnIdSubCuenta)
					loRsTot.Filter = "IdConcepto = " + Alltrim(Str(lnIdConcepto))
					If loRsTot.RecordCount > 0
						loRsTot.MoveFirst
						lnSumaConcepto 	= loRsTot.Fields("Importe").Value
						lnSumaConceptoB = loRsTot.Fields("ImporteBase").Value
					Endif
					loRsTot.Filter = ""
				Else
					loRsArt.Filter = "IdConcepto = " + Alltrim(Str(lnIdConcepto))
					If loRsArt.RecordCount > 0

						* Elimina los registros del Rs de SS después de haberlos insertado en Manliba
						* para poder usar nuevamente el RS para otro IdConcepto
						If loRsSS.RecordCount > 0
							loRsSS.MoveFirst
							Do While Not loRsSS.Eof
								loRsSS.Delete
								loRsSS.MoveNext
							Enddo
						Endif
						* Fin elimina registros del RS

						loRsArt.MoveFirst
						Do While (Not loRsArt.Eof)
							lnSSant = loRsArt.Fields("SS").Value
							lnSumaSs  = 0
							lnSumaSsB = 0
							Do While (Not loRsArt.Eof) And (loRsArt.Fields("SS").Value = lnSSant)
								lnSumaSs  = lnSumaSs  + loRsArt.Fields("Importe").Value
								lnSumaSsB = lnSumaSsB + loRsArt.Fields("ImporteBase").Value
								loRsArt.MoveNext
							Enddo
							If Not Empty(lnSumaSsB)
								loRsSS.AddNew
								loRsSS.Fields("SS").Value 			= lnSSant
								loRsSS.Fields("Importe").Value 		= Round(lnSumaSs, REDONDEO_TOTAL )
								loRsSS.Fields("ImporteBase").Value 	= Round(lnSumaSsB, REDONDEO_TOTAL )
							Endif
							lnSumaConcepto  = lnSumaConcepto  + lnSumaSs
							lnSumaConceptoB = lnSumaConceptoB + lnSumaSsB
						Enddo
					Endif
					loRsArt.Filter = ""
				Endif

				If Not Empty(lnSumaConceptoB) Or Not Empty(lnSumaConcepto)

					This.AgregarCabeceraDescOc(lnIdTipoCompDetN, lnNroCAI, ldFhVtoCAI, lcEmision)

					If This.IsOk
						lnSumaConcepto	= Round(lnSumaConcepto, REDONDEO_TOTAL )
						lnSumaConceptoB	= Round(lnSumaConceptoB, REDONDEO_TOTAL )
						lnIva			= Round(lnSumaConcepto  * lnporcIVA / 100, REDONDEO_TOTAL )
						lnIvaB			= Round(lnSumaConceptoB * lnporcIVA / 100, REDONDEO_TOTAL )
						loRsFijo.Fields("CFACTSIMPIMP").Value 		= lnSumaConcepto
						loRsFijo.Fields("CFACTSIMPIMPBASE").Value 	= lnSumaConceptoB
						loRsFijo.Fields("IVAIMP").Value 			= lnIva
						loRsFijo.Fields("IVAIMPBASE").Value 		= lnIvaB
						loRsFijo.Fields("IMPINTIMP").Value 			= 0
						loRsFijo.Fields("IMPINTIMPBASE").Value 		= 0
						loRsFijo.Fields("TOTALIMP").Value 			= lnSumaConcepto  + lnIva
						loRsFijo.Fields("TOTALIMPBASE").Value 		= lnSumaConceptoB + lnIvaB
					Endif

					If This.IsOk And This.GeneraAsiento
						This.GenerarXmlAsiento("C", 3, 2, lnIdbAdm, .T.)
					Endif

					*-- Ingreso en la Cuenta Corriente
					If This.IsOk And This.GeneraCtaCte
						* lcXmlCtaCte = This.PrepararCtaCte("C","N") 
						lcXmlCtaCte = This.PrepararCtaCte("C","A") 
					Endif

					*-- si corresponde genera mensaje para BizTalk del evento actual
					If This.IsOk And This.AutoGenerarMsgBts
						This.GenerarMsgBtsFromTables( lcXml, "Upsert", "I")
					Endif
					*-- Solo si esta grabando en tablas temporales ...

					If This.IsOk And This.UsaManliba
						If This.IsOk
							This.InsertarTmp()
						Endif
					Endif
				Endif
			Endscan
		Endif

		loRSSs		= Null
		loRsFijo	= Null
		loRsArt		= Null

		Return This.IsOk
	Endfunc


	*===================================================================
	Function AgregarCabeceraDescOc(lnIdTipoCompDet, lnNroCAI, ldFhVtoCAI, lcEmision)
	*===================================================================
		Local loRs As adodb.recordset

		If This.IsOk
			This.GuardarDatosDocumentos()
			loRs = This.Res.GetRs(This.NomTabla)
			loRs.Fields("IdTipoComp").Value 	= This.IdTipoComp
			loRs.Fields("IdTipoCompDet").Value 	= lnIdTipoCompDet
			loRs.Fields("IdMotivo").Value 		= Descuentos.IdMotivo
			loRs.Fields("IdCuenta").Value 		= Descuentos.IdCuenta
			loRs.Fields("IdSubCuenta").Value 	= Descuentos.IdSubCuenta
			loRs.Fields("DtoAsociado").Value	= Descuentos.IdDescOC
			loRs.Fields("NroCai").Value			= lnNroCai
			loRs.Fields("FhVtoCai").Value		= ldFhVtoCai
			loRs.Fields("Emision").Value		= lcEmision
		Endif

		If This.IsOk And !Empty(This.CampoIdInterno)
			This.ObtenerIdInterno()
			If This.IsOk
				loRs.Fields("IdNota").Value = This.IdInterno
			Endif
		Endif

		Return Iif(This.IsOk,'',Null)
	Endfunc


Enddefine

