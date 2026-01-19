#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
define class BizNota as BizFACCabValorizacion
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = 'Nota'
	DataServer = "FAC"
	PrefijoSp  = "FACNdNc_"
	CampoIdInterno = 'IdNota'

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANNota_"
	UsaManliba = .T.

	IdTipoComp = 0

	ForzarSubEnt = "NotaTotal,NotaMotivo,NotaDoc,NotaRef,NotaRenta,NotaRegiones,NotaReten"	
	*ForzarSubEnt = "NotaTotal,NotaMotivo,NotaDoc,NotaRef,NotaRenta,NotaRegiones"	

	Protected GeneraAsiento
	Protected GeneraCtaCte
	
	* Modificado por Daniel Lacunza el 18/04/2006
	* El número legal se va a generar desde SAP.
	* ===========================================
	*NumeracionLegal = .T.
	NumeracionLegal = .F.
	* ===========================================
	Protected CC
	CC = 0
	
	* Array de nombres de las subentidades POSIBLES
	Protected NomSubEnt[7]
	*Protected NomSubEnt[6]
	NomSubEnt[1] = "NotaTotal"
	NomSubEnt[2] = "NotaMotivo"
	NomSubEnt[3] = "NotaDoc"
	NomSubEnt[4] = "NotaRef"
	NomSubEnt[5] = "NotaRenta"
	NomSubEnt[6] = "NotaRegiones"
	NomSubEnt[7] = "NotaReten"
	
	*===================================================================
	Function Nuevo()
	*===================================================================
	* Verificada por JPR 02-05-2002
		Local ldFechaSvr
		
		ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))

		If This.ProcLeer( , Null, Null) Then
			*-- inserta registro en blanco
			With This.Res.GetRs(This.NomTabla) 
				.AddNew	  && agrega registro en blanco
				.Fields("Estado").Value 		= ESTADO_NDNC_GENERADA
				.Fields("FhGeneracion").Value 	= ldFechaSvr
				.Fields("Responsable").value	= This.Global.Usuario
				.Fields("TipoMotivo").Value 	= "M"
				.UpdateBatch  && para que no considere modificaciones hasta acá
			Endwith
		EndIf
		
		Return This.IsOk
	EndFunc

	*===================================================================
	Function ObtenerIdInterno()
	*===================================================================
		Local lors As adodb.recordset

		lors = This.res.getrs(This.NomEntidad)
		With This.CrearNuevaEnt('Contador')
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			Else
				*-- Obtiene Nro de FACdContNdNc
				This.Idb		= lors.Fields("Idb").Value
				This.IdInterno 	= .ObtenerIdMovNota(This.Idb, This.IdTipoComp)
				If Not .IsOk
					This.Err.SetFrom( .Err, .Err.Value)
				EndIf
				*!*	Modifica el campo NroNota = IdNota obtenido si el comprob. 
				*!*	no es del proveedor (NroNota = 0)
*!*					If loRs.Fields("NroNota").Value = 0
*!*						loRs.Fields("NroNota").Value = This.IdInterno
*!*					EndIf
			Endif
		EndWith
		lors = Null

		Return This.isOk
	EndFunc

	*===================================================================
	Procedure AgregarRegistro( loRs, lnIdTipocomp, lnIdb, lnIdNota )
	*===================================================================
		With loRs
			.AddNew
			.Fields("IdTipoComp").Value = This.IdTipocomp
			.Fields("Idb").Value 		= This.Idb
			.Fields("IdNota").Value		= This.IdInterno
		EndWith
	EndProc

	*===================================================================
	Function i_Insertar(lcXml, lcPais)
	*===================================================================
* Agregado al Estandar Por Juan Pablo Rodriguez
		Local lcResult, lnIdbAdm
		Local lcXmlCtaCte, lcXmlAsiento
		Local lnIdEmpresa, lnIdRegion
		Local lcIRA, lcEstado
		Local lnPrefijo, lcRet 
* Fin Agregado

	

		*-- prepara datos y subentidades
		If This.XmlToRes( lcXml)
			This.PrepararSubEnt()
		EndIf 

		*-- valida
		If This.IsOk 
			This.Validar( beTipoValInse)
		EndIf 
		
		*-- Para recuperar el IdInterno ...
		If This.IsOk And !Empty(This.CampoIdInterno)
			* This.ObtieneyReemplazaIdInterno()
			This.ObtenerIdInterno()
		EndIf

		*-- prepara para guardar (insercion en temp.)
		If This.IsOk 
			This.PrepGuardar( beTipoValInse)
		EndIf 
		
		** acá Cambiar el obtyreemp por obtener solo
		** Rutina similar a asignarid, asignarclave(this.idtipocomp, this.idb, this.idinterno)
		** for 1 to subent
		**		losubent.asignarclave()
		** endfor 
		If This.IsOk 
			This.AsignarClave(this.idtipocomp, this.idb, this.idinterno) 
		EndIf 

* Agregado al Estandar Por Juan Pablo Rodriguez
		With This.Res.Getrs(This.NomTabla)
			If .Recordcount > 0
				lnIdEmpresa	 	= .Fields("IdEmpresa").Value
				lnIdRegion		= .Fields("IdRegion").Value
				lnPrefijo		= .Fields("Prefijo").Value
				lcEstado		= .Fields("Estado").Value
			EndIf
		EndWith

		If This.IsOk
			lcIRA = This.ObtenerOpcionIRA()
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
		
		If This.IsOk And This.GeneraAsiento		
			If This.IsOk 
				This.GenerarCursorImpuestos( lcPais )
			EndIf

			If This.IsOk and Empty(lnIdbAdm)
				lnIdbAdm = This.ObtenerAdminReg(lnIdEmpresa, lnIdRegion)
			EndIf

			lcXmlAsiento = This.GenerarXmlAsiento(lnIdbAdm) 
			If Used("Impuestos")
				USE In Impuestos
			EndIf
		EndIf

		If This.IsOk And This.GeneraCtaCte
			lcXmlCtaCte = This.PrepararCtaCte() 
		EndIf

* Fin Agregado		
		*-- si corresponde genera mensaje para BizTalk del evento actual
		If This.IsOk and This.AutoGenerarMsgBts
			This.GenerarMsgBtsFromTables( lcXml, "Upsert", "I")
		EndIf 
		*-- Solo si esta grabando en tablas temporales ...
		If This.IsOk And This.UsaManliba
			*-- Prepara para grabar en tablas temporales ...
			This.PrepGuardarMAN(beTipoValInse)
			*-- Llamo al insertar de detalles en Manliba ...
			If This.IsOk
				This.InsertarTmp()
			EndIf
		EndIf
		*-- Levanta el Res modificado y vuelve a realizar el SAVE ...
		*-- se hace depues de la inserrccion en manliba para poder utilizar 
		*-- PrepGuardarMAN para hacer otras modificaciones !!!
		If This.IsOk And !Empty(This.CampoIdInterno)
			This.Res.Reqformats     = 'DS.ADO'
			This.Res.ReqFormatsUpda = 'UP.ADO'
			lcXml = This.Res.Save(This.NomEntidad + ",NotaDoc" + Iif("R" $ lcIRA,",NotaPFAsoc",""))
		EndIf
		*-- invoca al componente transaccional y retorna

* Modificado al Estandar Por Juan Pablo Rodriguez		

		If This.IsOk
			lcResult = This.InvocarT("t_Insertar", lcXml, lcXmlCtaCte, lcIRA, lcXmlAsiento, .T., .F.) 
		EndIf
* Fin Modificado		
		*-- Elimina las tablas de Manliba .... para no dejar basura aunqie triga error
		If This.UsaManliba
			This.EliminarTmp()
		EndIf

		If This.IsOk
* Requiere Aprobación Individual
			IF INLIST(lcEstado, ESTADO_NDNC_PEND_COMPRAS, ESTADO_NDNC_PEND_FACTURACION, ESTADO_NDNC_PEND_IMPUESTOS)
				lcRet = Padl(This.IdTipoComp, 2, "0") + Padl(This.Idb, 4, "0") + Padl(This.IdInterno, 8, "0") + "Pendiente Aprobación Individual"
			else	
				lcRet = Padl(This.IdTipoComp, 2, "0") + Padl(This.Idb, 4, "0") + Padl(This.IdInterno, 8, "0") + Padl(lnPrefijo, 5, "0") + Padl(Int(Val(lcResult)), 8, "0") 
			endif
		EndIf

		Return Iif(This.IsOk, lcRet, Null) 
	EndFunc

	*===================================================================
	Function t_Insertar(lcXml, lcXmlCtacte, lcIRA, lcXmlAsiento, llmanual, llPrenum)
	*===================================================================
		* Override
		Local lcRet
		Local lnIdTipoCompDoc, lnIdbDoc, lnIdMovDoc, lcTSDoc
		Local loRs as Adodb.Recordset 
		Local lnNroNota 
		SET STEP ON
		lcRet = Null
		
		If This.SubEntCount = 0
			*-- prepara datos y subentidades
			If This.XmlToRes( lcXml)
				This.PrepararSubEnt()
			EndIf 
		EndIf

		*-- revalida
		If This.IsOk 
			This.Revalidar( beTipoValInse)
		EndIf 

		If This.IsOK
			loRs = This.Res.GetRs(This.NomTabla)
		EndIf

		If (This.IsOK) And  (llManual) 
			If This.IsOk And "R" $ lcIRA
				With This.Res.GetRs("NotaPFAsoc")
					If .Recordcount > 0
						DO While Not .Eof And This.IsOk
							This.modificarestadoDos(.Fields("IdTipoComp").Value, ;
													.Fields("Idb").Value, ;
													.Fields("IdNota").Value, ;
													ESTADO_NDNC_GENERADA, ;
													loRs.Fields("IdTipoComp").value, ;
													loRs.Fields("Idb").value, ;
													loRs.Fields("IdNota").value, ;
													.Fields("TsPF").Value)
							.MoveNext
						EndDo
					EndIf
				EndWith
			Endif
			If This.IsOk And "A" $ lcIRA 
				With This.Res.GetRs("NotaDoc")
					If .RecordCount = 1
						lnIdTipoCompDoc	= .Fields("IdTipoCompDoc").Value
						lnIdbDoc 		= .Fields("IdbDoc").Value  
						lnIdMovDoc 		= .Fields("IdMovDoc").Value  
						lcTsDoc			= .Fields("Ts").Value  
					EndIf
				EndWith			
				If Not Empty(lcTsDoc)
					With This.CrearNuevaEnt("CtaCte")
						** Si es prenumerada y asociada a una factura
						If (Empty(loRs.Fields("Prefijo").Value)) And (lnIdTipoCompDoc == TIPOCOMP_BOLETOPAGO)
							If Not .ActualizarIncompleto(lnIdTipoCompDoc, lnIdbDoc, lnIdMovDoc, lcTSDoc)
								This.Err.SetFrom( .err, .err.value )
							EndIf					
						Else					
							If Not .ActualizarTS(lnIdTipoCompDoc, lnIdbDoc, lnIdMovDoc, lcTSDoc)
								This.Err.SetFrom( .err, .err.value )
							EndIf
						EndIf
					EndWith
				EndIf
			EndIf
		EndIf

		** Si es una Nota de Empresa (Numeracionlegal = .T.) 
		** segundo parametro de numerarlegal = .f. porque no es prenumerado.
		If (This.IsOk) And (This.NumeracionLegal) And (Not Empty(lcXmlCtaCte))
			lcXmlCtaCte = This.NumerarLegal(lcXmlCtaCte, llPrenum )
		EndIf

		*-- realiza la accion
		If This.IsOk
			*-- Según grabe en Manliba, llama a dos métodos diferentes.
			If This.UsaManliba
				This.ClaseDsc = "DscEntMult"
				lcRet = This.InsertarReal()
				If This.IsOk
					This.PostInsertarReal()
				EndIf
			Else
				lcRet = This.Insertar()
			EndIf
		EndIf 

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

		If This.IsOk And Not Empty(lcXmlAsiento)
			* Modificado momentáneamente por Daniel Lacunza el 26/05/2006
			* Esta modificación se hizo para el testeo en paralelo, en la generación de asientos.
			* ======================================
			This.InsertarAsiento(lcXmlAsiento)
			*This.InsertarAsiento(lcXmlAsiento,{^2006-05-17})
			*This.InsertarAsiento(lcXmlAsiento,DATE())
			* ======================================
		EndIf

		If This.IsOk 
			lnNroNota 		= loRs.Fields("NroNota").Value 
		EndIf
		
		loRs = Null
		
		Return Iif(This.IsOk, Alltrim(Str(lnNroNota)), null) 
	EndFunc

	*===================================================================
	Function Validar( lnTipoVal)
	*===================================================================
		Local lnMoneda, lnValorConv, lcEsMonedaBase, iCount
		Local lnidtipoCompDet,lnIdp , lnNroNota,lcRet , lnPrefijo
		
	
		If This.IsOk
			
			With This.Res.GetRs(This.NomTabla)
						
				*--
				If .Fields("IdTipoComp").Value = TIPOCOMPNOTAS_PF
					If This.BuscarIdMaterializacionMNO(.Fields("IdEmpresa").Value, TIPOCOMPDET_NOTAS_PF_NDM) = ND_DAIH
						.Fields("IdTipoComp").Value = TIPOCOMPNOTAS_DBEMP
					EndIf
				EndIf
		
				This.IdTipoComp = .Fields("IdTipoComp").Value
			
				.Fields("IdTipoCompR").Value 	= Null
				.Fields("IdbR").Value 			= Null
				.Fields("IdNotaR").Value 		= Null
				.Fields("DtoAsociado").Value	= Null
				.Fields("TipoNota").Value 		= TIPOCOMPDET_NOTAS_PF_NDM 
			
			
				*--Seba 19/07/2004
				lnidtipoCompDet  = .fields("IdTipoCompDet").value
				lnIdp 			 = .Fields("Idp").value 
				lnNroNota        = .fields("NroNota").value
				lnPrefijo        = .fields("Prefijo").value
				 
				 If This.IsOk
				 	
				 	If lnNroNota <> 0 and (This.IdTipoComp  = 38 Or This.idTipoComp = 39)
				 		
				 		*--lcRet = This.ProcEjecutarRet("ValidarNota",lnidtipoCompDet,lnIdp,lnNroNota)         			 
					
						*--Seba
						
						With This.Global.GetCmd("FAC","FACNdNc_")
										 
							lcRet = .ExecuteRet("ValidarNota",lnidtipoCompDet,lnIdp,lnNroNota,lnPrefijo)
						
							If Not .IsOk
								This.Err.SetFrom( .Err, .Err.Value)
							EndIf
						
						EndWith
						*--Seba
								
																		
						If This.IsOk
							If lcRet == 'S'
								This.Err.SetNew(300,"Comprobante del proveedor ya ingresado.")
							Endif
						EndIf
				 	Endif	
				Endif
				*--
			
			EndWith
		EndIf
		If This.IsOk
			If This.IsOk
				This.TraerMonedas(@lnMoneda, @lnValorConv, @lcEsMonedaBase)
			Endif
		EndIf
		If This.IsOk
			With This.Subent[1]
				If This.IsOk
					If Not .CotizaraBase(lnValorConv)
						This.Err.setFrom( .Err, .Err.Value )
					EndIf
				EndIf
				If This.IsOk
					If Not .CalcularTotal()
						This.Err.setFrom( .Err, .Err.Value )
					EndIf
				Endif
			EndWith
		EndIf
		If This.IsOk
			With This.Res.GetRs("NotaTotalSS")
				If .RecordCount > 0
					.MoveFirst
					DO While Not .Eof
						If Empty(.Fields("IdbImpContable").Value)
							.Fields("IdbImpContable").Value = .Fields("Idb").Value
						EndIf
						.MoveNext
					EndDo
					.MoveFirst
				EndIf
			EndWith
		EndIf

*!*		Ejecutar la validacion de cada una de las sub-entidades.
		For iCount = 1 To This.SubEntCount
			If This.IsOk
				With This.SubEnt[ iCount ]
					.Validar( lnTipoVal )
					If Not .IsOk
						This.Err.SetFrom( .Err, .Err.Value )
					EndIf
				EndWith
			EndIf
		Next iCount

		Return This.IsOk
	EndFunc

	**********************************************************************************
	Function AsignarClave(lnIdTipoComp, lnIdb, lnIdInterno) 
	**********************************************************************************
		Local loRsDet, loSubEnt

		If This.IsOk and This.Res.IsTable(This.NomTabla)
			loRsDet = This.Res.GetRs(This.NomTabla)
			If loRsDet.RecordCount > 0
				loRsDet.MoveFirst
				Do while not loRsDet.EOF
					loRsDet.Fields("IdTipoComp").Value  = lnIdTipoComp 
					loRsDet.Fields("Idb").Value 		= lnIdb 
					loRsDet.Fields("IdNota").Value 		= lnIdInterno 
					loRsDet.MoveNext
				EndDo
				loRsDet.MoveFirst
			EndIf 
		EndIf
			
		loRsDet = Null
		
		*----------------------------------------------------------------------------------
		*-- Asigna Id recursivamente                                                       
		*----------------------------------------------------------------------------------
		*-- completa clave hdr a los detalles que se agregen
		If This.IsOk And This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				loSubEnt.AsignarClave(lnIdTipoComp, lnIdb, lnIdInterno) 
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				EndIf
			Next
		Endif

		loSubEnt = Null
		*----------------------------------------------------------------------------------
	EndFunc

	*===================================================================
	Function i_NuevoCompleto()
	*===================================================================
		This.NuevoCompleto()		
		Return Iif(This.IsOk, This.Res.Save(), Null)		
	EndFunc
	

	*===================================================================
	Function NuevoCompleto()
	*===================================================================
		* Devuelve una entidad nueva (en blanco) con sus detalles (estruc.vacia)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		*-- Lee cabecera
		This.Nuevo()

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
	Function LeerxCamposR(loRes, lnIdTipoComp,lnIdb, lnIdMov, lnIdTipoCompOrig)
	*===================================================================
		With This.Global.GetDsc( This.ClaseDsc, This.DataServer, This.PrefijoSp)
			If Not .CargarRsAdo(loRes, This.NomTabla, "LeerxCamposR",lnIdTipoComp,lnIdb, lnIdMov, lnIdTipoCompOrig)
				This.Err.SetFrom( .Err, .Err.Value)
			EndIf
		EndWith
		Return This.IsOk
	EndFunc
	
	*===================================================================		
	Function i_LeerCompleto(lnIdb, lnIdNota, lnIdTipoComp)
	*===================================================================			
		This.LeerCompleto(lnIdb, lnIdNota, lnIdTipoComp)
		Return Iif(This.IsOk, This.Res.Save(), Null)
	EndFunc
	*===================================================================		
	Function LeerCompleto(lnIdb, lnIdNota, lnIdTipoComp)
	*===================================================================	
		* Devuelve una entidad existente con sus detalles                   
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		*-- Lee cabecera
		This.Leer(lnIdTipoComp, lnIdb, lnIdNota)

		*-- Lee detalle
		If This.IsOk
			With This.CrearSubEnt( This.NomSubEnt[1] )  && crea subentidad, le asocia Res, etc
				If not .LeerN(lnIdTipoComp, lnIdb, lnIdNota)
					This.Err.SetFrom( .Err)
				EndIf
			EndWith
		EndIf

		*-- Lee detalle
		If This.IsOk
			With This.CrearSubEnt( This.NomSubEnt[2] )  && crea subentidad, le asocia Res, etc
				If not .LeerN(lnIdTipoComp, lnIdb, lnIdNota)
					This.Err.SetFrom( .Err)
				EndIf
			EndWith
		EndIf

		*-- Lee detalle
		If This.IsOk
			With This.CrearSubEnt( This.NomSubEnt[3] )  && crea subentidad, le asocia Res, etc
				If not .LeerN(lnIdTipoComp, lnIdb, lnIdNota)
					This.Err.SetFrom( .Err)
				EndIf
			EndWith
		EndIf

		*-- Lee detalle
		If This.IsOk
			With This.CrearSubEnt( This.NomSubEnt[4] )  && crea subentidad, le asocia Res, etc
				If not .LeerN(lnIdTipoComp, lnIdb, lnIdNota)
					This.Err.SetFrom( .Err)
				EndIf
			EndWith
		EndIf
		
		*-- Lee detalle
		If This.IsOk
			With This.CrearSubEnt( This.NomSubEnt[5] )  && crea subentidad, le asocia Res, etc
				If not .LeerN(lnIdTipoComp, lnIdb, lnIdNota)
					This.Err.SetFrom( .Err)
				EndIf
			EndWith
		EndIf
		
		*-- Lee detalle
		If This.IsOk
			With This.CrearSubEnt( This.NomSubEnt[6] )  && crea subentidad, le asocia Res, etc
				If not .LeerN(lnIdTipoComp, lnIdb, lnIdNota)
					This.Err.SetFrom( .Err)
				EndIf
			EndWith
		EndIf

		*-- Lee detalle
		If This.IsOk
			With This.CrearSubEnt( This.NomSubEnt[7] )  && crea subentidad, le asocia Res, etc
				If not .LeerN(lnIdTipoComp, lnIdb, lnIdNota)
					This.Err.SetFrom( .Err)
				EndIf
			EndWith
		EndIf

		*-- retorna XML
		Return This.IsOk
	EndFunc


	*=================================================================
	Function GenerarXmlAsiento(lnIdbAdm)
	*Function GenerarXmlAsiento(lnIdbAdm,ldFecha)
	*=================================================================
		Local loRs 			as ADODB.Recordset
		Local loRsNotaFijo 	as ADODB.recordset
		Local loRsNotaVar 	as ADODB.Recordset		
		Local loRsNotaSS 	as ADODB.Recordset
		LOCAL loRsNotaIVA	as ADODB.Recordset
		Local loAsiento		as Object
		
		Local ldFhImpContable
		Local lcCuentaContable, lnFAR, lnProveedores, lnIVACredFiscal, lnIVAExento, lnIVAExentoSS 
		Local lnIdConcepto, lnImporte, lnSS
		Local lnOrigen, lnDestino, lcDC
		Local lcXml, loRes , lcFiltro , lnImpuestos

		* Agregado por Daniel Lacunza el 01/04/2006
		* --------------------					
		Local lnNroLinea	&& Variable que indica el nro línea de un determinado asiento contable.
		Local lcTexto 		&& Variable utilizada para informar el campo Texto a SAP.
		* --------------------		
		
		* Agregado por Daniel Lacunza el 03/04/2006
		* --------------------					
		Local loRsNotaDoc	as ADODB.Recordset	&& Recordset para tomar el comprobante asociado a un documento comercial.		
		* --------------------					

		* Agregado por Daniel Lacunza el 26/04/2006
		* --------------------					
		Local loRsNotaReten	as ADODB.Recordset	&& Recordset para tomar las retenciones asociadas a un documento.		
		* --------------------					

		* Agregado por Daniel Lacunza el 10/04/2006
		* --------------------					
		Local lcPrefijo			&& Para concatenar con lcCUIT
		Local lcDespuesPrefijo	&& Para concatenar con lcCUIT		
		Local lcCUIT 			&& Variable utilizada para informar el nro de CUIT como Cuenta Contable a SAP.
								&& No se informa el último digito del mismo.
		* --------------------		
	
		* Agregado por Daniel Lacunza el 11/04/2006
		* --------------------					
		Local lcIndImp		&& Variable que setea las constantes de indicador de impuestos.
		* --------------------					

		* Agregado por Daniel Lacunza el 26/04/2006
		* --------------------						
		Local lnNroAsiento	&& Variable que indica el nro asiento
		Local lnIdbOrigen
		* --------------------				
		
		* Agregado por Daniel Lacunza el 28/04/2006
		* --------------------						
		Local lnCondPag
		Local lcBloqueoPag
		Local lcViaPago
		LOCAL lcIdentRet
		Local lcTextoCab
		* --------------------							

		* Agregado por Daniel Lacunza el 29/04/2006
		* --------------------						
		Local lcReferencia	&& Variable utilizada para grabar en la cabecera del asiento.
		* --------------------				
		
		* Agregado por Daniel Lacunza el 02/05/2006
		* --------------------						
		Local lcCeCo		&& Variables utilizadas como parámetros en el método InsertarAsientoNotasIVA
		Local lcCeBe				
		* --------------------				
		
		* Agregado por Daniel Lacunza el 06/05/2006
		* --------------------	
		*Asiento Cab		
		LOCAL ldFhDoc 
		LOCAL lnCAI 
		LOCAL ldFhConversion 
		
		*Asiento Det
		LOCAL lnClaveCont 
		LOCAL lnIdcuenta 
		LOCAL lnIdCuentaSAP 
		LOCAL lcSector 
		LOCAL lcSeccion 
		LOCAL lnIdSubCuenta 
		LOCAL lcTexto 
		LOCAL lcAsignacion 
		LOCAL lcIdentImp 
		LOCAL lcBaseImponible 
		LOCAL lcCuentaSAP 
		LOCAL lcCME 
		LOCAL lnDatIva 
				
		*Asiento DetCom
		LOCAL ldFhValor 
		LOCAL ldFhVenc 
		LOCAL lcCalcImp 
		* --------------------			
				
		* 12/06/2003 
		lnIVAExentoSS = 0 
		
		* Agregado por Daniel Lacunza el 15/05/2006
		* --------------------						
		Local lcTextoMotivoCom	&& Variable utilizada para asignar el motivo comercial.
		* --------------------			

		* Agregado por Daniel Lacunza el 18/05/2006
		* --------------------								
		Local lcOC
		* --------------------		

		* Agregado por Daniel Lacunza el 19/05/2006
		* --------------------										
		Local loCondPag
		LOCAL lcCondPag
		LOCAL lcEsFaena
		LOCAL lnIdOC
		* --------------------		
		
		* Agregado por Daniel Lacunza el 20/05/2006
		* --------------------										
		Local ldFhUltRecepcion					
		Local lcCAI
		Local lcFhVtoCAI 
		* --------------------						
		
		* Agregado por Daniel Lacunza el 23/05/2006
		* Variables genéricas por las tablas NotaDoc y NotaRef
		* --------------------										
		Local lnIdMov			
		Local lnIdTipoComp
		Local lnidb
		* --------------------							
		
		LOCAL loRsNotaRef	as ADODB.Recordset						
		LOCAL lcCuitAux

		* Agregado por Daniel Lacunza el 26/05/2006		
		* --------------------												
		LOCAL lcIdDoc
		Local lcCondicionPago	&& Se pidió que el campo Condición de Pago se convierta a caracter, porque en 
								&& en algunos casos se informa como '/'.
		* --------------------	
		
		* Agregado por Daniel Lacunza el 29/05/2006		
		* --------------------												
		Local lnIVaProrrateado	&& Se utiliza cuando hay más de 1 SS con 1 solo Iva.
		* --------------------													

		* Agregado por Daniel Lacunza el 29/06/2006		
		* --------------------												
		Local lnTipoNotaCabecera
		* --------------------						
		
		* Agregado por Daniel Lacunza el 03/07/2006		
		* Esta variable contador sirve para definir la cuenta proveedor en primer lugar. 
		* --------------------												
		Local lnNroLineaProv		
		* --------------------																		
		
		* Agregado por Daniel Lacunza el 03/07/2006	
		* --------------------												
		LOCAL lbTieneFactAsoc 
		* --------------------												

		* Agregado por Diego Piña el 14/05/2008
		* Requerimiento SAP: Enviar el SS en el campo Texto de la cuenta Proveedor.
		* --------------------												
		LOCAL lcSSTexto
		LOCAL lnTipoNota, lnIdMovDoc, lnIdMovRef 
		* --------------------
		
		LOCAL lcDivDenomi		
		*jhon	
		LOCAL totalDescuentos,sectorDesc, seccionDesc 	
		Set Step On
		
		If This.IsOk
			loRs 			= This.Res.GetRs(This.NomTabla)
			loRsNotaFijo	= This.Res.GetRs("FACNotaFijo")
			loRsNotaVar		= This.Res.GetRs("FACNotaVar")
			loRsNotaSS 		= This.Res.GetRs("NotaTotalSS")	
			* Agregado por Daniel Lacunza el 01/04/2006
			* --------------------			
			loRsNotaIVA 	= This.Res.GetRs("NotaTotalIVA")	
			* --------------------
			
			* Agregado por Daniel Lacunza el 03/04/2006
			* --------------------						
			loRsNotaDoc		=  This.Res.GetRs("NotaDoc")	
			* --------------------	
			
			* Agregado por Daniel Lacunza el 26/04/2006
			* --------------------						
			loRsNotaReten	=  This.Res.GetRs("NotaReten")	
			* --------------------										
			
			* Agregado por Daniel Lacunza el 23/05/2006
			* --------------------				
			loRsNotaRef	= This.Res.GetRs("NotaRef")						
			* --------------------				
		EndIf
		
		If This.IsOk
			ldFhImpContable = This.ObtenerFhImpContable(lnIdbAdm)
		EndIf

		* If agregado por Daniel Lacunza el 30/03/2006
		* Esta validación se puso temporalmente porque la implementación a SAP va a ser
		* el 01/07/2006, por lo que va a haber asientos que seguirán pasando información
		* a JDEdwards.
		*IF DATE() < {^2006-07-01}
		IF DATE() < {^2006-05-18}
		 			
			If This.IsOk
				loAsiento = This.CrearNuevaEnt("ASCAsiento")
			EndIf
			If This.IsOk
				loAsiento.AsientoVacio()
			EndIf

			If This.IsOk and loRs.RecordCount > 0
				loRs.MoveFirst 
				DO While Not loRs.EOF				
					
					* If (InList(loRs.Fields("IdTipoComp").Value,7,8) And This.GeneraAsiento) or loRs.Fields("IdTipoComp").Value = 37 
					If Not (InList(loRs.Fields("IdTipoComp").Value,7,8) And Not This.GeneraAsiento) 
						lcFiltro = "IdTipoComp = " + Rtrim(Str(loRs.Fields("IdTipoComp").Value))
						lcFiltro = lcFiltro + " And Idb = " + Rtrim(Str(loRs.Fields("Idb").Value))
						lcFiltro = lcFiltro + " And IdNota = " + Rtrim(Str(loRs.Fields("IdNota").Value))

						loRsNotaFijo.Filter = lcFiltro
						loRsNotaVar.Filter 	= lcFiltro
						loRsNotaSS.Filter 	= lcFiltro

						This.IdTipoComp = loRs.Fields("IdTipoComp").Value
						This.IdInterno	= loRs.Fields("IdNota").Value

						loRs.Fields("FhImpContable").Value	= ldFhImpContable
						If IsNull(loRs.Fields("IdbImpContable").Value) or Empty(loRs.Fields("IdbImpContable").Value)
							loRs.Fields("IdbImpContable").Value = loRs.Fields("Idb").Value
						EndIf

						lcDC 		= This.DebitoCredito(loRs.Fields("IdTipoComp").Value)
						lnOrigen 	= This.CodAsientoOrigen(loRs.Fields("TipoNota").Value)
						lnDestino	= This.CodAsientoDestino(loRs.Fields("TipoNota").Value)
						
						If (lnOrigen = 5) or (lnDestino = 3)
							loRsNotaVar.Filter = lcFiltro + " And IdConcepto = 0"
							If loRsNotaVar.RecordCount > 0
								lnIVAExento = loRsNotaVar.Fields("ImporteBase").Value
							Else
								lnIVAExento = 0
							endif 
							loRsNotaVar.Filter = lcFiltro
						EndIf
						
						*-- Asiento Contable --*
						If This.IsOk
														
							This.AscCab(1, loRs.Fields("Idb").Value, loRs.Fields("IdTipoCompDet").Value,;
										 loRs.Fields("IdEmpresa").Value, loRs.Fields("FhImpContable").Value)
						EndIf

						*** Resolver el Origen
						If This.IsOk
							DO Case
								Case lnOrigen = 1 && FAR
									lnFAR	= loRsNotaFijo.Fields("CFACTSIMPIMPBASE").Value + ;
											  loRsNotaFijo.Fields("IMPINTIMPBASE").Value 
									If This.IsOk
										This.AscDet(1, lnIdbAdm, "FAR", Iif(lcDC == "D", "H", "D"), lnFAR)
									EndIf
								Case lnOrigen = 5 && FAR
								
									lnFAR	= loRsNotaFijo.Fields("CFACTSIMPIMPBASE").Value + ;
											  loRsNotaFijo.Fields("IMPINTIMPBASE").Value + ;
											  lnIVAExento
									If This.IsOk
										This.AscDet(1, lnIdbAdm, "FAR", Iif(lcDC == "D", "H", "D"), lnFAR)
									EndIf
								Case InList(lnOrigen, 2, 3, 4, 6)
									If lnOrigen = 2 or lnOrigen = 6
										lcCuentaContable = "MOTIVO"
									Else 
										If lnOrigen = 3
											lcCuentaContable = "BONIFICACIONES"
										Else && lnOrigen = 4
											lcCuentaContable = "MOTIVO ON"
										EndIf
									EndIf
	* 17/06/2003 
									If loRsNotaSS.RecordCount > 0 
										loRsNotaSS.MoveFirst 
										DO While Not loRsNotaSS.EOF 
											lnIVAExentoSS = lnIVAExentoSS + loRsNotaSS.Fields("IVAExentoBase").Value 
											loRsNotaSS.MoveNext 
										EndDo
									endif 
	* FIN 17/06/2003 
									If Not Empty(loRs.Fields("IdSubCuenta").Value) And Not IsNull(loRs.Fields("IdSubCuenta").Value)
	* 									lnImporte = loRsNotaFijo.Fields("CFACTSIMPIMPBASE").Value
	* 12/06/2003 						lnImporte = loRsNotaFijo.Fields("CFACTSIMPIMPBASE").Value + ; 
	* 												loRsNotaFijo.Fields("IMPINTIMPBASE").Value 
	*!*	17/06/2003 							If loRsNotaSS.RecordCount > 0 
	*!*											loRsNotaSS.MoveFirst 
	*!*											DO While Not loRsNotaSS.EOF 
	*!*												lnIVAExentoSS = lnIVAExentoSS + loRsNotaSS.Fields("IVAExentoBase").Value 
	*!*												loRsNotaSS.MoveNext 
	*!*											EndDo
	*!*	FIN 17/06/2003 						endif 
										lnImporte = loRsNotaFijo.Fields("CFACTSIMPIMPBASE").Value + ; 
													loRsNotaFijo.Fields("IMPINTIMPBASE").Value + ; 
													lnIVAExentoSS 
	* FIN 12/06/2003 												
										If This.IsOk
	*!* EB 23/07/03 						This.AscDet(1, loRs.Fields("IdbImpContable").Value, lcCuentaContable, Iif(lcDC == "D", "H", "D"), lnImporte, loRs.Fields("IdCuenta").Value, loRs.Fields("IdSubCuenta").Value)
	*!* EB Agregado para que Dto de Caja Impute a Admin Regional y no al CC
											If lnOrigen = 2 
												This.AscDet(1, loRs.Fields("IdbImpContable").Value, lcCuentaContable, Iif(lcDC == "D", "H", "D"), lnImporte, loRs.Fields("IdCuenta").Value, loRs.Fields("IdSubCuenta").Value)
											Else
												This.AscDet(1, lnIdbAdm, lcCuentaContable, Iif(lcDC == "D", "H", "D"), lnImporte, loRs.Fields("IdCuenta").Value, loRs.Fields("IdSubCuenta").Value)
											EndIf

	*!* EB Fin del agregado
										EndIf
									Else
										If loRsNotaSS.RecordCount > 0
											loRsNotaSS.MoveFirst 
											DO While Not loRsNotaSS.Eof
	* 											lnImporte = loRsNotaSS.Fields("ImporteBase").Value 
	 											lnImporte = loRsNotaSS.Fields("ImporteBase").Value + ; 
	 														loRsNotaSS.Fields("ImpIntBase").Value + ; 
	 														loRsNotaSS.Fields("IVAExentoBase").Value 
												lnSS	  = loRsNotaSS.Fields("SS").Value
												If This.IsOk
													This.AscDet(1, loRsNotaSS.Fields("IdbImpContable").Value, lcCuentaContable, ;
																Iif(lcDC == "D", "H", "D"), lnImporte, loRs.Fields("IdCuenta").Value, , ;
																INT(lnSS / 10) , MOD(lnSS,10)) 
												Else
													Exit 
												EndIf
												loRsNotaSS.MoveNext 											
											EndDo
										EndIf
									EndIf && not empty(loRs.Fields("IdSubCuenta").Value)
							EndCase
						EndIf
							
						*** Resolver el Destino
						If This.IsOk
							DO case 
								Case lnDestino = 1 && FAR

									lnFAR	= loRsNotaFijo.Fields("CFACTSIMPIMPBASE").Value + ;
											  loRsNotaFijo.Fields("IMPINTIMPBASE").Value 
									If This.IsOk
										This.AscDet(1, lnIdbAdm, "FAR", Iif(lcDC == "D", "D", "H"), lnFAR)
									EndIf

								Case InList(lnDestino, 2, 3) && Proveedor

									If This.IsOk
										lnProveedores 	= loRsNotaFijo.Fields("TOTALIMPBASE").Value
				 						If lnDestino = 2
	* 12/06/2003  							lnIVACredFiscal = loRsNotaFijo.Fields("IVAIMPBASE").Value 
	 		 	 							lnIVACredFiscal = loRsNotaFijo.Fields("IVAIMPBASE").Value - lnIVAExentoSS 
				 						Else
											lnIVACredFiscal = loRsNotaFijo.Fields("IVAIMPBASE").Value - lnIVAExento 
					 					EndIf
									EndIf
									*-- Detalle de los Asientos Contables --*
									If This.IsOk
										This.AscDet(1, lnIdbAdm, "PROVEEDORES", Iif(lcDC == "D", "D", "H"), lnProveedores)
										This.AscDet(1, lnIdbAdm, "IVA CF", 		Iif(lcDC == "D", "H", "D"), lnIVACredFiscal)
									EndIf
									
									If This.IsOK and loRsNotaVar.RecordCount > 0 then
										loRsNotaVar.MoveFirst 
										DO while Not loRsNotaVar.EOF			
											lnIdConcepto = loRsNotaVar.Fields("IdConcepto").Value 
											If This.Es_Impuesto(lnIdConcepto)
												lcCuentaContable = Alltrim(Impuestos.CuentaContable)
												If IsNull(lcCuentaContable) or Empty(lcCuentaContable) then 
													This.Err.SetNew( 147, "No se encuentra cargada la cuenta contable en la tabla de impuestos para alguno de los impuestos seleccionados" ) 
													Exit
												Else
													lnImpuestos =  loRsNotaVar.Fields("ImporteBase").Value 
													If Impuestos.DestinoImputacion = 'A'
														This.AscDet(1, lnIdbAdm, lcCuentaContable, Iif(lcDC == "D", "H", "D"), lnImpuestos)
													Else && Impuestos.DestinoImputacion = 'C' Comisión Faena
														This.AscDet(1, loRs.Fields("Idb").Value, lcCuentaContable, Iif(lcDC == "D", "H", "D"), lnImpuestos)
													EndIf
												EndIf
											EndIf
											loRsNotaVar.MoveNext 
										EndDo
									EndIf
							EndCase
						EndIf
						loRsNotaFijo.Filter = ""
						loRsNotaVar.Filter 	= ""
						loRsNotaSS.Filter 	= ""
					EndIf
					loRs.MoveNext 
				EndDo
			EndIf
						
			If This.IsOk
				* If Not lldejarabierto
					loRes = this.Global.GetResource()
					loRes.AddCursor ("ASCAsientos", "ASCAsientos")
					loRes.AddCursor ("ASCAsientosDet", "ASCAsientosDet")
					lcXML = loRes.Save()	
					Use in AscAsientos
					Use in AscAsientosDet
					lcXML = loAsiento.PrepararInsertar(lcXML,.T.)
					If loAsiento.Err.Value <> 0
						this.Err.SetNew( , loAsiento.Err.Msg)
					EndIf
				* EndIf
			EndIf
				*-- Fin Asiento Contable --*

			
		Else	&& If agregado por Daniel Lacunza el 30/03/2006
		*	//////////////////////////////////////////////////////////////////		
			*AscCabSAP( lnNroAsc, ldFhDoc, lnIdb, lnIdTipoCompDet, ldFhImpContable, lcReferencia, lcTextoCab, lcCAI, lcMoneda, lnTipoCambio, ldFhConversion)
			*AscDetSAP( lnNroAsc, lnNroLinea, lnClaveCont, lnIdb, lcAsc, lnIdcuenta, lnIdCuentaSAP,lcSector, lcSeccion, lnIdSubCuenta, lcDH, lnImporte, lcTexto, lcCeCo, lcCeBe, lcAsignacion, lcIdentImp, lcBaseImponible,lcCuentaSAP,lcCME,lcTipoCtaSAP,lnDatIva)
			*AscCabDetComSAP( lnNroAsc, lnNroLinea, lnCondPag, lcBloqueoPag, lcViaPago, ldFhValor, IdentRet,ldFhVenc,lcCalcImp)
			*AscCabDetCliSAP( lnNroAsc, lcNomCli, lcLocCli, lcPaisCli, lcTipoDoc, lcNroDoc, lcTipoImp) 

			*Modificación genérica del día 18/07/2006
			*//////////////////////////////////////////////////////////////////
			* En el detalle de los asientos se debe informar el idb de la cabecera y
			* no el idbAdmin, ya que SAP no toma en cuenta el idb sino el campo RegionAdmin.
			*//////////////////////////////////////////////////////////////////	
			If This.IsOk
				loAsiento = This.CrearNuevaEnt("ASCAsientoSAP")
			EndIf
			
			If This.IsOk
				loAsiento.AsientoVacio()
			EndIf

			If This.IsOk and loRs.RecordCount > 0
				loRs.MoveFirst 
				
				lnNroAsiento = 1
				
				DO While Not loRs.EOF
									
					* Agregado por Daniel Lacunza el 03/07/2006		
					* Defino la cuenta proveedor en primer lugar. 
					* --------------------												
					lnNroLineaProv = 1		
					*lnNroLinea = 1
					lnNroLinea = lnNroLineaProv + 1
					* --------------------	
										
					* Agregado por Daniel Lacunza el 06/05/2006
					* Se agregó esta inicialización para hacer más legible
					* la invocación de los métodos AscCabSAP, AscDetSAP y AscCabDetComSAP
					* (especialmente para ver qué parámetros lleva cada uno de los métodos)
					* ///////////////////////////////////////////////////////////
					* de AscCabSAP
					*ldFhDoc = ldFhImpContable
					
					* Modificación para BizTalk durante el 30/06/2006
					* Caracteres: Se deberá informar '/' en vez de blanco en los casos donde no se informa.
					* Numéricos: Se deberá informar 0 en los casos donde no se informa.
					* Fechas: Se deberá informar {1900/01/01} en los casos donde no se informa.
		
					ldFhDoc = DATE()
					lcReferencia = '/'
					lcTextoCab = '/'
					lnCAI = 0
					ldFhConversion = {^1900-01-01}
					*{01/01/1900}
					* de AscDetSAP
					lnClaveCont = 0
					lcCuentaContable = ''
					lnIdcuenta = 0
					lnIdCuentaSAP = 0
					lcSector = '/'
					lcSeccion = '/'						
					lnIdSubCuenta = 0	
					lcTexto = '/'				
					lcCeCo = '/'
					lcCeBe = '/'	
					lcAsignacion = '/' 
					lcIdentImp = '/'
					lcBaseImponible = '/'
					lcCuentaSAP = ''
					lcCME = '/'
					lnDatIva = 0
										
					* de AscCabDetComSAP	
					lcCondPag = '/'	
					lcBloqueoPag = '/'	
					lcViaPago = '/'				
					ldFhValor = {^1900-01-01}
					lcIdentRet = ''
					ldFhVenc = {^1900-01-01}						
					lcCalcImp = '/'
					lcSSTexto = ''
					* ///////////////////////////////////////////////////////////
							
					lnIdMov = 0			
					lnIdTipoComp = 0
					lnidb = 0
					
					
					If Not (InList(loRs.Fields("IdTipoComp").Value,TIPOCOMPNOTAS_DBPROV) And Not This.GeneraAsiento) 
						lcFiltro = "IdTipoComp = " + Rtrim(Str(loRs.Fields("IdTipoComp").Value))
						lcFiltro = lcFiltro + " And Idb = " + Rtrim(Str(loRs.Fields("Idb").Value))
						lcFiltro = lcFiltro + " And IdNota = " + Rtrim(Str(loRs.Fields("IdNota").Value))
						
						loRsNotaFijo.Filter = lcFiltro
						loRsNotaVar.Filter 	= lcFiltro
						loRsNotaSS.Filter 	= lcFiltro
						
						loRsNotaIVA.Filter 	= lcFiltro
						loRsNotaDoc.Filter 	= lcFiltro
						loRsNotaReten.Filter 	= lcFiltro
						
						loRsNotaRef.Filter = lcFiltro

						This.IdTipoComp = loRs.Fields("IdTipoComp").Value
						This.IdInterno	= loRs.Fields("IdNota").Value
					
						* If agregado por Daniel Lacunza el 20/04/2006
						If loRsNotaSS.RecordCount = 1
							lnSS = loRsNotaSS.Fields("SS").Value	
							lcSector = ALLTRIM(STR(INT(lnSS / 10)))
							lcSeccion = ALLTRIM(STR(MOD(lnSS,10)))
						EndIf
						
						loRs.Fields("FhImpContable").Value	= ldFhImpContable
						If IsNull(loRs.Fields("IdbImpContable").Value) or Empty(loRs.Fields("IdbImpContable").Value)
							loRs.Fields("IdbImpContable").Value = loRs.Fields("Idb").Value
						EndIf

						lcDC 		= This.DebitoCredito(loRs.Fields("IdTipoComp").Value)
						lnOrigen 	= This.CodAsientoOrigen(loRs.Fields("TipoNota").Value)
						lnDestino	= This.CodAsientoDestino(loRs.Fields("TipoNota").Value)
														
						*-- Asiento Contable --*
						If This.IsOk										 

							* Agregado por Daniel Lacunza el 19/05/2006
							* Previamente traigo los datos necesarios del boleto de pago original
							* =========================================
							loCondPag = this.global.getresource()
							IF loRsNotaDoc.RecordCount > 0
								IF loRsNotaDoc.Fields("IdTipoCompDoc").Value = TIPOCOMP_BOLETOPAGO
									WITH This.CrearNuevaEnt("FACProv", loCondPag)		
										If .IsOk
											.Leer(loRs.Fields("Idb").Value,loRsNotaDoc.Fields("IdMovDoc").Value)
											IF .IsOk
												*If Agregado por Daniel Lacunza el 15/08/2006
												*Se agregó esta validación por un caso muy particular en donde
												*se generó una factura correcta y una ND x Descarga (desde la pantalla Factura
												*del proveedor sin Factura Pro-Forma). Como siempre en las interfases de Ajuste 
												*se graba 1° la factura y después la nota asociada, para este caso se invirtió el orden de grabación,
												*por lo que la nota no tenía datos para tomar de la factura.
												IF NOT ISNULL(loCondPag)
													WITH loCondPag.GetRs("FACProv") 					
														IF .RecordCount > 0
															lcCondPag = RIGHT('0000' + ALLTRIM(STR(.Fields("PeriEntregaOP").Value + .Fields("DiasFinancieros").Value)),4)													
															lcEsFaena = .Fields("EsFaena").Value
															ldFhUltRecepcion = .Fields("FhUltRecepcion").Value																												
															lnIdOC = .Fields("IdOC").Value
															lbTieneFactAsoc = .T.
															*lcCAI = STR(.Fields("CAI").Value)												
															*lcFhVtoCAI = STR(YEAR(.Fields("FhVtoCAI").Value)) + STR(MONTH(.Fields("FhVtoCAI").Value)) + STR(DAY(.Fields("FhVtoCAI").Value))
														ELSE
															lcCondPag = '/'
															lcEsFaena = ''
															ldFhUltRecepcion = {//}
															lnIdOC = 0		
															lbTieneFactAsoc = .F.										
														EndIF														
													ENDWITH
												EndIf	
											Endif
										ELSE
											this.Err.SetFrom( .err, .err.value )
										ENDIF		
									EndWith		
								ELSE
									lcCondPag = '/'
								
								ENDIF && IF loRsNotaDoc.Fields("IdTipoCompDoc").Value = TIPOCOMP_BOLETOPAGO
							
								lnIdMov = loRsNotaDoc.Fields("IdMovDoc").Value			
								lnIdTipoComp = loRsNotaDoc.Fields("IdTipoCompDoc").Value
								lnidb = loRsNotaDoc.Fields("IdbDoc").Value															
							ELSE
								IF loRsNotaRef.RecordCount > 0							
									IF loRsNotaRef.Fields("IdTipoCompRef").Value = TIPOCOMP_BOLETOPAGO
										lcCondPag = '/'
										lcEsFaena = ''
										lnIdOC = 0
									ELSE
										lcCondPag = '/'
									ENDIF
									
									lnIdMov = loRsNotaRef.Fields("IdMovRef").Value			
									lnIdTipoComp = loRsNotaRef.Fields("IdTipoCompRef").Value
									lnidb = loRsNotaRef.Fields("IdbRef").Value																								
									
								Else
									lcCondPag = '/'
									lcEsFaena = ''
									ldFhUltRecepcion = {//}
									lnIdOC = 0

								ENDIF && IF loRsNotaRef.RecordCount > 0	
							ENDIF && If loRsNotaDoc.RecordCount > 0

							lcCondicionPago = lcCondPag
							loCondPag = Null
							* =========================================
							* Agregado por Diego Piña el 16/05/2008
							* Requerimiento SAP: Enviar el SS en el campo Texto de la cuenta Proveedor. Para las Notas Asociadas a un BP va el SS grabado en el BP.
							*------------------------------------------
								* Preparo Parámetros
								IF loRsNotaRef.RecordCount > 0	
									lnIdMovRef = loRsNotaDoc.Fields("IdMovRef").Value
								ELSE
									lnIdMovRef = 0
								ENDIF
								IF loRsNotaDoc.RecordCount > 0
									lnIdMovDoc = loRsNotaDoc.Fields("IdMovDoc").Value
								ELSE
									lnIdMovDoc = 0
								ENDIF
								lnTipoNota = loRs.Fields("TipoNota").Value

								* Función que aplica la lógica para definir el SS.
								lcSSTexto = This.ObtenerSSTexto(lnOrigen , lnTipoNota , loRs.Fields("Idb").Value, lnIdMovDoc, lnIdMovRef)
								
							* Fin Agregado Piña (16/05/2008)			
										

							IF ISNULL(loRs.Fields("NroCAI").Value) OR loRs.Fields("NroCAI").Value = 0
								lcCAI = ''
							else	
								lcCAI = Padl(Alltrim(Str(loRs.Fields("NroCAI").Value,14,0)),14,'0')
							EndIf
							
							IF ISNULL(loRs.Fields("FhVtoCAI").Value)	
								lcFhVtoCAI = ''
							ELSE
								*//Modificado por Daniel Lacunza el 29/06/2006
								*Se pidió que el formato de la FhVto del CAI sea ddmmyyyy.
								*----------------------------------------------
								*lcFhVtoCAI = ALLTRIM(STR(YEAR(loRs.Fields("FhVtoCAI").Value))) + ALLTRIM(STR(MONTH(loRs.Fields("FhVtoCAI").Value))) + ALLTRIM(STR(DAY(loRs.Fields("FhVtoCAI").Value)))													
								lcFhVtoCAI = RIGHT('00'+ALLTRIM(STR(DAY(loRs.Fields("FhVtoCAI").Value))),2)+RIGHT('00'+ALLTRIM(STR(MONTH(loRs.Fields("FhVtoCAI").Value))),2)+RIGHT('0000'+ALLTRIM(STR(YEAR(loRs.Fields("FhVtoCAI").Value))),4) 
								*----------------------------------------------
							EndIf	


							* Agregado por Daniel Lacunza el 20/05/2006
							* =========================================
							IF lnOrigen = 5 AND lnDestino = 3	&& ND x Devolución Decomiso.
								ldFhVenc = DATE()		
							ELSE
								IF lnOrigen = 2 AND lnDestino = 2 AND loRs.Fields("IdTipoComp").Value = TIPOCOMPNOTAS_DBPROV && ND Proveedor
									ldFhVenc = loRs.Fields("FhVigencia").Value
								else
									IF NOT EMPTY(ldFhUltRecepcion)
										ldFhVenc = Iif((ldFhImpContable - Ttod(ldFhUltRecepcion)) > 5, ;
													ldFhImpContable, Ttod(ldFhUltRecepcion))
									ELSE
										ldFhVenc = loRs.Fields("FhVigencia").Value	&& Revisar el 17/08/2006. Ver qué pasa si la Fecha de vencimiento viene en NULL
									EndIF				
								endIf				
							EndIf
							
							* Agregado por Alejandro Valente el 07/12/2006
							* =========================================
							If IsNull(ldFhVenc)
								ldFhVenc = {^1900-01-01}
							Endif

							* =========================================


							* Agregado por Daniel Lacunza el 29/04/2006
							* =========================================
							* Cambio por Damián Agasi 09/06/2021 - Se modifica cantidad cifras prefijos de 4 a 5
							IF (lnOrigen = 2) and (lnDestino = 2) AND InList(loRs.Fields("IdTipoComp").Value,TIPOCOMPNOTAS_DBPROV)	 && Se aplica para la ND del proveedor
								lcReferencia = RIGHT('0000'+ALLTRIM(Str(loRs.Fields("Prefijo").Value)),5) + ALLTRIM(this.TraerLetraNroLegal(loRs.Fields("IdTipoCompDet").Value)) +RIGHT('00000000'+Alltrim(Str(loRs.Fields("NroNota").Value)),8) 
							ENDIF
							* =========================================

							* Agregado por Daniel Lacunza el 26/05/2006
							* Se definió agregar en el campo TextoCab el IdDoc a generar en el 
							* asiento (NDxAjuste, NDxDescarga, NDxDevolución, etc).
							* =========================================						
							lcIdDoc = this.TraerIdDoc(loRs.Fields("TipoNota").Value)
							* =========================================						
							* Agregado por Daniel Lacunza el 28/04/2006
							* =========================================							
							IF (lnOrigen = 5) and (lnDestino = 3) && El caso de una ND x Devolución Decomiso	
							SET STEP ON												
								lcTextoCab = lcIdDoc+'-'+'SGC'+RIGHT('00'+ ALLTRIM(Str(loRs.Fields("IdTipoComp").Value)),2) + RIGHT('0000'+ ALLTRIM(Str(this.ObtenerCC(loRs.Fields("idb").Value))),4) + RIGHT('00000000'+ ALLTRIM(Str(loRs.Fields("IdNota").Value)),8)																																			
							ELSE								
								IF InList(loRs.Fields("TipoNota").Value,TIPOCOMPDET_NOTAS_PF_NDD,TIPOCOMPDET_NOTAS_PF_NDBP)								
									*Comentado por Daniel Lacunza el 31/08/2006
									*Se pidió no informar el NroOC en la cabecera del asiento.
									*lcOC = this.TraerNroOrdenCompra(lcEsFaena,lnIdOC)
									IF Not Empty(lcOC)
										*//Modificado por Daniel Lacunza el 05/07/2006
										* Se pide que entre la secuencia y la OC no esté separado por '-'
										*//Modificado por Daniel Lacunza el 31/08/2006
										*Se pidió no informar el NroOC en la cabecera del asiento.
										* --------------------------------------------
										*lcTextoCab = lcIdDoc+'-'+'SGC'+RIGHT('00'+ ALLTRIM(Str(loRs.Fields("IdTipoComp").Value)),2) + RIGHT('0000'+ ALLTRIM(Str(this.ObtenerCC(loRs.Fields("idb").Value))),4) + RIGHT('00000000'+ ALLTRIM(Str(loRs.Fields("IdNota").Value)),8)+'-'+lcOC						
										*lcTextoCab = lcIdDoc+'-'+'SGC'+RIGHT('00'+ ALLTRIM(Str(loRs.Fields("IdTipoComp").Value)),2) + RIGHT('0000'+ ALLTRIM(Str(this.ObtenerCC(loRs.Fields("idb").Value))),4) + RIGHT('00000000'+ ALLTRIM(Str(loRs.Fields("IdNota").Value)),8)+lcOC						
										lcTextoCab = lcIdDoc+'-'+'SGC'+RIGHT('00'+ ALLTRIM(Str(loRs.Fields("IdTipoComp").Value)),2) + RIGHT('0000'+ ALLTRIM(Str(this.ObtenerCC(loRs.Fields("idb").Value))),4) + RIGHT('00000000'+ ALLTRIM(Str(loRs.Fields("IdNota").Value)),8)
										* --------------------------------------------
									ELSE
										
										lcTextoCab = lcIdDoc+'-'+'SGC'+RIGHT('00'+ ALLTRIM(Str(loRs.Fields("IdTipoComp").Value)),2) + RIGHT('0000'+ ALLTRIM(Str(this.ObtenerCC(loRs.Fields("idb").Value))),4) + RIGHT('00000000'+ ALLTRIM(Str(loRs.Fields("IdNota").Value)),8)
									Endif	
								ELSE
									lcTextoCab = lcIdDoc+'-'+'SGC'+RIGHT('00'+ ALLTRIM(Str(loRs.Fields("IdTipoComp").Value)),2) + RIGHT('0000'+ ALLTRIM(Str(this.ObtenerCC(loRs.Fields("idb").Value))),4) + RIGHT('00000000'+ ALLTRIM(Str(loRs.Fields("IdNota").Value)),8)
								EndIf	
							endif	
							* =========================================

							* Agregado por Daniel Lacunza el 29/06/2006
							* En el caso de ND Proveedor grabo el IdTipoCompDet de la Nota (ND A, ND B,) como si fuese una factura.
							* Para los demás casos grabo el TipoNota (ND x Ajuste, ND x Devolucion)	
							* =========================================
							IF (lnOrigen = 2) and (lnDestino = 2) AND InList(loRs.Fields("IdTipoComp").Value,TIPOCOMPNOTAS_DBPROV)	 && Se aplica para la ND del proveedor
								lnTipoNotaCabecera = loRs.Fields("IdTipoCompDet").Value
								* Agregado por Claudia A. el 24/04/2006 
								* Por que daba error una validacion con la FH del CAI 
								ldFhDoc = loRs.Fields("fhComprobante").Value
							ELSE
								lnTipoNotaCabecera = loRs.Fields("TipoNota").Value
							ENDIF
							* =========================================
							
								SET STEP ON	
							This.AscCabSAP(lnNroAsiento, ldFhDoc, loRs.Fields("Idb").Value, lnTipoNotaCabecera ,;
										    ldFhImpContable,lcReferencia,lcTextoCab,lnCAI,loRs.Fields("IdMonedaComp").Value,loRs.Fields("ValorConv").Value,ldFhConversion)						
						ENDIF && If This.IsOk

						* Agregado por Daniel Lacunza el 22/05/2006
						* Por ahora el sistema no admite varios IVA's con varios SS.
						* Si para varios IVA's para 1 SS, o 1 IVA para varios SS.
						* =========================================
						*
						* Modificado el 15/11/2006 Para el caso de Notas por Devolución\Decomiso no se valida 
						* ya que solo se contabiliza con apertura por tipo de IVA.
						*
						IF loRsNotaIVA.RecordCount > 1 AND loRsNotaSS.RecordCount > 1 AND ;
							loRs.Fields("TipoNota").Value <> TIPOCOMPDET_NOTAS_PF_NDV
							This.Err.SetNew(-1,'No se puede asignar varios sectores/secciones para varios IVAs')		
						EndIf
						* =========================================
						
						*** Resolver el Origen
						If This.IsOk
							DO Case
								Case lnOrigen = 1 
																			  								
									lcAsignacion = this.TraerParteRecepcion(loRs.Fields("Idb").Value,lnIdMov,lnIdTipoComp)
									lcTexto = '/'
									lcSector = '/'
									lcSeccion = '/'										
								
									If This.IsOk					
										* If agregado por Daniel Lacunza el 26/04/2006
										* Revisar si este If es necesario o no
										* ============================================
										IF loRsNotaIVA.RecordCount > 0
											loRsNotaIVA.MoveFirst
											FOR i = 1 TO loRsNotaIVA.RecordCount 											
												* Se usará la cuenta CUENTA CONTROL en vez de FAR.
												lnDatIva = loRsNotaIVA.Fields("IVA").Value

												*!* Modificado el 10/07/2006. En el caso que en la Nota se ajuste solamente a uno o varios IVA sin ajustar 
												*!* al mismo tiempo el Costo Facturado Sin Impuestos, el registro del IVA se arma utilizando las cuentas
												*!* contables de cada IVA en particular.
												
												*!* Modificado el 18/07/2006. Se debe informar el idb y no el IdbAdm
												If (loRsNotaIVA.Fields("Importe").Value = 0 and lnDatIva <> 0)
													If lnDatIva < 0
														This.InsertarAsientoNotasIVASoloAjustaIVA(loRsNotaIVA.Fields("IdImp").Value,ABS(loRsNotaIVA.Fields("Importe").Value), ;
																						 lnNroAsiento,lnNroLinea,lcCuentaContable,loRs.Fields("Idb").Value,lcSector, lcSeccion,Iif(lcDC == "D", "H", "D"),lcTexto, ;
																						 ABS(lnDatIva),lcCeCo,lcCeBe,lnClaveCont,lnIdCuenta,lnIdCuentaSAP,lnIdSubCuenta, ;
																						 lcAsignacion,lcBaseImponible,lcCuentaSAP,lcCME)													
													Else
															This.InsertarAsientoNotasIVASoloAjustaIVA(loRsNotaIVA.Fields("IdImp").Value,loRsNotaIVA.Fields("Importe").Value, ;
																						 lnNroAsiento,lnNroLinea,lcCuentaContable,loRs.Fields("Idb").Value,lcSector, lcSeccion,lcDC,lcTexto, ;
																						 lnDatIva,lcCeCo,lcCeBe,lnClaveCont,lnIdCuenta,lnIdCuentaSAP,lnIdSubCuenta, ;
																						 lcAsignacion,lcBaseImponible,lcCuentaSAP,lcCME)									
													
													EndIf
												Else
													If (loRsNotaIVA.Fields("Importe").Value < 0 and lnDatIva < 0) OR ;
													   (loRsNotaIVA.Fields("Importe").Value = 0 and lnDatIva < 0) OR ;
													   (loRsNotaIVA.Fields("Importe").Value < 0 and lnDatIva = 0)
															This.InsertarAsientoNotasIVA(loRsNotaIVA.Fields("IdImp").Value,ABS(loRsNotaIVA.Fields("Importe").Value), ;
																						 lnNroAsiento,lnNroLinea,lcCuentaContable,loRs.Fields("Idb").Value,lcSector, lcSeccion,Iif(lcDC == "D", "H", "D"),lcTexto, ;
																						 ABS(lnDatIva),lcCeCo,lcCeBe,lnClaveCont,lnIdCuenta,CUENTASAP_CTA_CONTROL,lnIdSubCuenta, ;
																						 lcAsignacion,lcBaseImponible,lcCuentaSAP,lcCME)													
													ELSE
															This.InsertarAsientoNotasIVA(loRsNotaIVA.Fields("IdImp").Value,loRsNotaIVA.Fields("Importe").Value, ;
																						 lnNroAsiento,lnNroLinea,lcCuentaContable,loRs.Fields("Idb").Value,lcSector, lcSeccion,lcDC,lcTexto, ;
																						 lnDatIva,lcCeCo,lcCeBe,lnClaveCont,lnIdCuenta,CUENTASAP_CTA_CONTROL,lnIdSubCuenta, ;
																						 lcAsignacion,lcBaseImponible,lcCuentaSAP,lcCME)																									
													EndIf												
												EndIf		
																																					
													IF ABS(loRsNotaIVA.Fields("Importe").Value) <> 0 OR ABS(loRsNotaIVA.Fields("IVA").Value) <> 0																						
														lnNroLinea = lnNroLinea + 1		
													Endif	
																											
													loRsNotaIVA.MoveNext			
											Endfor																									
										ELSE																										
											lnDatIva = loRsNotaFijo.Fields("IVAIMP").Value
											This.AscDetSAP(lnNroAsiento, lnNroLinea, 0, ;
													loRs.Fields("Idb").Value,lcCuentaContable,lnIdcuenta,CUENTASAP_CTA_CONTROL,lcSector,lcSeccion,lnIdSubCuenta, Iif(lcDC == "D", "H", "D"), ;
													ABS(loRsNotaFijo.Fields("CFACTSIMPIMP").Value), lcTexto, lcCeCo, lcCeBe, lcAsignacion, lcIdentImp, lcBaseImponible, lcCuentaSAP,lcCME,'O',ABS(lnDatIva))			
									
											IF ABS(loRsNotaFijo.Fields("CFACTSIMPIMP").Value) <> 0 OR ABS(lnDatIva) <> 0																											
												lnNroLinea = lnNroLinea + 1											
											endif											
										ENDIF	
										* ============================================									

									* Agregado por Daniel Lacunza el 22/04/2006
									* Cuenta correspondiente a Impuestos Internos.
									* Modificado por Daniel Lacunza el 05/05/2006
									* Para impuestos internos se pasa el IdSubCuenta y no 'IMPUESTOS INTERNOS',
									* así de esta forma se obtiene la CuentaSAP.
									* Modificado por Daniel Lacunza el 16/05/2006
									* Ahora se informa como lcCuentaContable FAR
									* ------------------------------------------
									
									*!* Modificado el 18/07/2006. Se debe informar el idb y no el IdbAdm
									lcCeCo = '/'
									lcCeBe = '/'
									*lcAsignacion = '/'
									lcTexto = 'Impuestos Internos'					 									
									lnDatIva = 0									

									*!* Modificado el 12/07/2006. Se envia el Identificador Impositivo del Impuesto Interno.
									This.InsertarAsientoImpuestosInternos(ABS(loRsNotaFijo.Fields("IMPINTIMP").Value), ;
																 lnNroAsiento,lnNroLinea,lcCuentaContable,loRs.Fields("Idb").Value,lcSector, lcSeccion,lcDC,lcTexto, ;
																 ABS(lnDatIva),lcCeCo,lcCeBe, lnClaveCont,lnIdCuenta,CUENTASAP_CTA_CONTROL,lnIdSubCuenta, ;
																 lcAsignacion,lcBaseImponible,lcCuentaSAP,lcCME,IDIMPTIPO_IMP_INT_NAC,2)													
																		
									IF ABS(loRsNotaFijo.Fields("IMPINTIMP").Value) <> 0	OR ABS(lnDatIva) <> 0																										
										lnNroLinea = lnNroLinea + 1											
									endif	
									* ------------------------------------------
									
									EndIf
								Case lnOrigen = 5 								
										SET STEP ON																								
										lcTexto = '/'
										lcAsignacion = this.TraerDevolucion(loRs.Fields("Idb").Value, lnIdMov)
										lcCeCo = '/'
										lcSector = '/'
										lcSeccion = '/'	
										
										*!* Modificado el 18/07/2006. Se debe informar el idb y no el IdbAdm
										
										IF loRsNotaIVA.RecordCount > 0
											SET STEP ON
											loRsNotaIVA.MoveFirst
											* IVA Variable
											* For agregado por Daniel Lacunza el 05/04/2006
											FOR i = 1 TO loRsNotaIVA.RecordCount 											
												lnDatIva = loRsNotaIVA.Fields("IVA").Value
												This.InsertarAsientoNotasIVA(loRsNotaIVA.Fields("IdImp").Value,ABS(loRsNotaIVA.Fields("Importe").Value), ;
																			lnNroAsiento,lnNroLinea,'FAR',loRs.Fields("Idb").Value,lcSector, lcSeccion,lcDC,lcTexto, ;
																			ABS(lnDatIva),lcCeCo,lcCeBe,lnClaveCont,lnIdcuenta,lnIdCuentaSAP,lnIdSubCuenta, ;
																			lcAsignacion,lcBaseImponible,lcCuentaSAP,lcCME)
												
																												
												IF ABS(loRsNotaIVA.Fields("Importe").Value) <> 0 OR ABS(lnDatIva) <> 0			
													lnNroLinea = lnNroLinea + 1	
												endif
																										
												loRsNotaIVA.MoveNext			
											Endfor																									
										ELSE
											*lcAsignacion = iría el parte de recepcion																					
											lnDatIva = loRsNotaFijo.Fields("IVAIMP").Value
											This.AscDetSAP(lnNroAsiento, lnNroLinea, lnClaveCont, ;
													loRs.Fields("Idb").Value, 'FAR',lnIdcuenta, lnIdCuentaSAP, lcSector, lcSeccion,lnIdSubCuenta, Iif(lcDC == "D", "H", "D"), ;
													ABS(loRsNotaFijo.Fields("CFACTSIMPIMP").Value), lcTexto, lcCeCo, lcCeBe, lcAsignacion, lcIdentImp, lcBaseImponible, lcCuentaSAP,lcCME,'O',ABS(lnDatIva))			
									
											IF ABS(loRsNotaFijo.Fields("CFACTSIMPIMP").Value) <> 0 OR ABS(LnDatIva) <> 0																											
												lnNroLinea = lnNroLinea + 1											
											endif																					
										endif	
										
										*jhon Valer - Mantis:32511 - 03/01/2020
										
										SET STEP ON
										 totalDescuentos = 0 
										If Used('descuentos_final')	
										************* Jhon Valer - 33471 - 27/05/2020 - se agrega CECO********************************************************
							
											SELECT descuentos_final
											IF RECCOUNT("descuentos_final")> 0
												SCAN	
												sectordesc = ALLTRIM(STR(INT(descuentos_final.ss/ 10)))
												secciondesc = ALLTRIM(STR(MOD(descuentos_final.ss,10)))			
												This.InsertarAsientoDescuentos('',ABS(descuentos_final.descuento), ;
																					lnNroAsiento,lnNroLinea,'FAR',loRs.Fields("Idb").Value,sectordesc , secciondesc,lcDC,lcTexto, ;
																					0,'X',lcCeBe,lnClaveCont,0,0,0, ;
																					lcAsignacion,lcBaseImponible,'000'+ descuentos_final.CuentaSAP,lcCME)
*!*													This.InsertarAsientoDescuentos('',ABS(descuentos_final.descuento), ;
*!*																						lnNroAsiento,lnNroLinea,'FAR',loRs.Fields("Idb").Value,desSector, desSeccion,lcDC,lcTexto, ;
*!*																						0,lcCeCo,lcCeBe,lnClaveCont,descuentos_final.idcuenta,lnIdCuentaSAP,lnIdSubCuenta, ;
*!*																						lcAsignacion,lcBaseImponible,lcCuentaSAP,lcCME)
												 totalDescuentos 	 =  totalDescuentos 	+ 	descuentos_final.descuento								
												lnNroLinea = lnNroLinea + 1	
												
												EndScan
											EndIf
										EndIf
										****************************************************************************************************************																						
										* Agregado por Daniel Lacunza el 16/05/2006
										* ------------------------------------------
										lcCeCo = '/'
										lcCeBe = '/'
										lcTexto = 'Impuestos Internos'					 										
										lnDatIva = 0				
										
										*!* Modificado el 12/07/2006. Se envia el Identificador Impositivo del Impuesto Interno.					
										This.InsertarAsientoImpuestosInternos(ABS(loRsNotaFijo.Fields("IMPINTIMP").Value), ;
														 lnNroAsiento,lnNroLinea,'FAR',loRs.Fields("Idb").Value,lcSector, lcSeccion,lcDC,lcTexto, ;
														 ABS(lnDatIva),lcCeCo,lcCeBe, lnClaveCont,lnIdCuenta,lnIdCuentaSAP,lnIdSubCuenta, ;
														 lcAsignacion,lcBaseImponible,lcCuentaSAP,lcCME,IDIMPTIPO_IMP_INT_NAC,2)													
																												
										IF ABS(loRsNotaFijo.Fields("IMPINTIMP").Value) <> 0 OR ABS(lnDatIva) <> 0																											
											lnNroLinea = lnNroLinea + 1											
										endif	
										* ------------------------------------------																					
																											
								Case InList(lnOrigen, 2, 3, 4, 6)	
										
										If lnOrigen = 6
											This.Err.SetNew(-1,'No se puede generar asientos para una ND x Descuento de Caja')
										endif
																			
										If lnOrigen = 2 AND not InList(loRs.Fields("IdTipoComp").Value,TIPOCOMPNOTAS_CRPROV,TIPOCOMPNOTAS_DBPROV)
											* If Agregado por Daniel Lacunza el 18/08/2006
											* Según última definición de interfases para la ND x Descarga no es necesario informar 
											* el parte de recepción.
											IF lbTieneFactAsoc 
												lcAsignacion = this.TraerParteRecepcion(loRs.Fields("Idb").Value,lnIdMov,lnIdTipoComp)
											ELSE
												lcAsignacion = '/'
											EndIF		
										Else	
											lcAsignacion = '/'
										endif	
										
										lcTextoMotivoCom = this.TraerDescripMotivoComerciales(lnOrigen)		
																								
										If lnOrigen = 2 	
											IF loRs.Fields("TipoNota").Value = TIPOCOMPDET_NOTAS_PF_NDD && ND x Descarga																						
												*lcCuentaContable = "GANANCIA POR DESCARGA" 
												lnIdCuentaSAP = CUENTASAP_GCIA_DESCARGA
												
												lcCeCo = 'X'
												lcCeBe = '/'												
												lcSector = '0'
												lcSeccion = '0'																						
											ELSE												
													IF loRs.Fields("IdTipoComp").Value = TIPOCOMPNOTAS_CRPROV && NC Proveedor														
														This.Err.SetNew(-1,'No se puede generar asientos para una NC Proveedor')
														*lcCuentaContable = "GASTOS VARIOS" 
														*lnIdCuentaSAP = CUENTASAP_GTOS_VARIOS
														
													ELSE	&& ND Proveedor: Unico caso donde informo Sector/Sección
														lcCeCo = 'X'
														lcCeBe = '/'
														* Agregado por Daniel Lacunza el 04/07/2006
														* ------------------------------------------
														lcSector = '0'
														lcSeccion = '0'																						
														* ------------------------------------------
														*Modificado por Daniel Lacunza el 26/06/2006
														*En este caso la cuenta está asociada al motivo.
														*----------------------------------------------
														lcCuentaContable = ''
														lnIdCuenta = loRs.Fields("IdCuenta").Value		
														lnIdSubCuenta = loRs.Fields("IdSubCuenta").Value																		
														*lnIdCuentaSAP = CUENTASAP_AJUSTE_BP
														*lcCuentaContable = "FAR" && Revisar!!
														*----------------------------------------------
														
													ENDIF
											ENDIF												
										Else 
											If lnOrigen = 3
												This.Err.SetNew(-1,'No se puede generar asientos para una ND x Descuento de OC')
											
*!*													lcCuentaContable = "BONIFICACIONES"
*!*													
*!*													lnIdCuentaSAP = 0	
*!*													lcCeCo = 'X'
*!*													lcCeBe = 'X'												
											ELSE 
												IF lnOrigen = 4
													This.Err.SetNew(-1,'No se puede generar asientos para una ND x Descuento de ON')
	*!*													lnIdCuentaSAP = 0
	*!*													lcCuentaContable = "MOTIVO ON" 
												EndIf
											ENDIF
										EndIf	
															
									If Not Empty(loRs.Fields("IdSubCuenta").Value) And Not IsNull(loRs.Fields("IdSubCuenta").Value)

										lnImporte = loRsNotaFijo.Fields("CFACTSIMPIMP").Value				
												
										If This.IsOk
	*!* EB Agregado para que Dto de Caja Impute a Admin Regional y no al CC		
	
												*!* A tener en cuenta a partir del 18/07/2006. 
												* Para este caso en particular ver si se debe mantener el IdbAdm,
												* ya que hay Motivos Comerciales que varían en base a la cuenta
												* y podría perderse la referencia del CC imputado.	
											
												If lnOrigen = 2 
													lnIdbOrigen = loRs.Fields("IdbImpContable").Value
												ELSE
													lnIdbOrigen = lnIdbAdm
												ENDIF												
*!*													If lnOrigen = 2 AND loRs.Fields("IdTipoComp").Value = TIPOCOMPNOTAS_DBPROV
*!*														lnIdbOrigen = lnIdbAdm	
*!*													ELSE
*!*														lnIdbOrigen = loRs.Fields("Idb").Value
*!*													endif	

												*Agregado por Daniel Lacunza el 26/06/2006
												*Solo se informa la subcuenta.
												*----------------------------------------------										
												lnIdCuenta = 0
												*----------------------------------------------											
												
												* If agregado por Daniel Lacunza el 26/04/2006
												* Revisar si este if es necesario o no.
												IF loRsNotaIVA.RecordCount > 0
													loRsNotaIVA.MoveFirst
													FOR i = 1 TO loRsNotaIVA.RecordCount 											
														lnDatIva = loRsNotaIVA.Fields("IVA").Value
														This.InsertarAsientoNotasIVA(loRsNotaIVA.Fields("IdImp").Value,ABS(loRsNotaIVA.Fields("Importe").Value), ;
																					lnNroAsiento,lnNroLinea,lcCuentaContable,lnIdbOrigen,lcSector, lcSeccion, ;
																					lcDC,lcTexto,ABS(lnDatIva),lcCeco,lcCeBe,lnClaveCont,lnIdcuenta,lnIdCuentaSAP,lnIdSubCuenta, ;
																					lcAsignacion,lcBaseImponible,lcCuentaSAP,lcCME)
																																											
														IF ABS(loRsNotaIVA.Fields("Importe").Value) <> 0 OR ABS(lnDatIva) <> 0																																																								
															lnNroLinea = lnNroLinea + 1	
														endif	
																	
														loRsNotaIVA.MoveNext			
													Endfor						
												ELSE
													lnDatIva = loRsNotaFijo.Fields("IVAIMP").Value
																									
													This.AscDetSAP(lnNroAsiento, lnNroLinea, lnClaveCont, ;
																	lnIdbOrigen, lcCuentaContable,lnIdcuenta,lnIdCuentaSAP,lcSector, lcSeccion,lnIdSubCuenta, Iif(lcDC == "D", "H", "D"), ;
																	ABS(lnImporte), lcTexto, lcCeCo, lcCeBe, lcAsignacion, lcIdentImp, lcBaseImponible,lcCuentaSAP,lcCME,'O',ABS(lnDatIva))
												
													IF ABS(lnImporte) <> 0 OR ABS(LnDatIVa) <> 0 Then				
														lnNroLinea = lnNroLinea + 1				
													endif														
												endif		
																				
												* Agregado por Daniel Lacunza el 08/05/2006
												* Para impuestos internos se pasa el IdSubCuenta y no 'IMPUESTOS INTERNOS',
												* así de esta forma se obtiene la CuentaSAP.
												* ------------------------------------------
												IF lnOrigen = 2 AND loRs.Fields("IdTipoComp").Value = TIPOCOMPNOTAS_DBPROV 
													lcCeCo = 'X'
												ELSE
													lcCeCo = '/'
												Endif	
												
												lcCeBe = '/'
												lcTexto = 'Impuestos Internos'					 
												lnDatIva = 0
												
												*!* Modificado el 12/07/2006. Se envia el Identificador Impositivo del Impuesto Interno.									
												This.InsertarAsientoImpuestosInternos(ABS(loRsNotaFijo.Fields("IMPINTIMP").Value), ;
																 lnNroAsiento,lnNroLinea,lcCuentaContable,lnIdbOrigen,lcSector, lcSeccion,lcDC,lcTexto, ;
																 ABS(lnDatIva),lcCeCo,lcCeBe, lnClaveCont,lnIdCuenta,lnIdCuentaSAP,lnIdSubCuenta, ;
																 lcAsignacion,lcBaseImponible,lcCuentaSAP,lcCME,IDIMPTIPO_IMP_INT_NAC,2)													
																														
												IF ABS(loRsNotaFijo.Fields("IMPINTIMP").Value) <> 0 OR ABS(lnDatIva) <> 0																											
													lnNroLinea = lnNroLinea + 1											
												endif	
												* ------------------------------------------																														
										ENDIF && If This.IsOk
									ELSE 	&& Ver esta condición después, cuando Nora haya modificado en Maestros.
										If loRsNotaSS.RecordCount > 0
										
											*!* A tener en cuenta a partir del 18/07/2006. 										
											* Agregado por Daniel Lacunza el 29/05/2006
																					
											* ===================================
											If lnOrigen = 2 
												lnIdbOrigen = loRs.Fields("IdbImpContable").Value
											ELSE
												lnIdbOrigen = lnIdbAdm
											endif	
											* ===================================

											*Agregado por Daniel Lacunza el 26/06/2006
											*Solo se informa la cuenta contable y el IdCuenta.
											*----------------------------------------------																														
											lnIdSubCuenta = 0
											*----------------------------------------------																														
											
											loRsNotaSS.MoveFirst 
											DO While Not loRsNotaSS.Eof
																	 
	 											*lnImporte = loRsNotaSS.Fields("Importe").Value 
	 											
												If This.IsOk
												
													IF lnOrigen = 2 AND loRs.Fields("IdTipoComp").Value = TIPOCOMPNOTAS_DBPROV 
														lcCeCo = 'X'
													ELSE
														lcCeCo = '/'
													Endif	
													
													lcCeBe = '/'
													
													* If Agregado por Daniel Lacunza el 29/05/2006
													* En caso de que 1 SS tenga más de 1 Iva y no haya una subcuenta asociada.
													* =======================================																																							
													IF loRsNotaIVA.RecordCount > 0
														loRsNotaIVA.MoveFirst
														FOR i = 1 TO loRsNotaIVA.RecordCount 	
														
															lcTexto = '/'
															
															IF loRsNotaSS.RecordCount > 1
																lnImporte = loRsNotaSS.Fields("Importe").Value
																lnIVaProrrateado =  (lnImporte * loRsNotaIVA.Fields("IVA").Value) / loRsNotaFijo.Fields("CFACTSIMPIMP").Value															
																lnIVaProrrateado = Round(lnIVaProrrateado,REDONDEO_TOTAL)																
															ELSE
																lnImporte = loRsNotaIVA.Fields("Importe").Value
																lnIVaProrrateado = loRsNotaIVA.Fields("IVA").Value
															endIf
															
															*//Agregado por Daniel Lacunza el 05/07/2006
															* ------------------------------------------
															lcIdentImp = Padl(Alltrim(Str(TIPOIMP_IVA_COMPRAS)),4,'0') + Padl(Alltrim(Str(loRsNotaIVA.Fields("IdImp").Value)),4,'0')
															* ------------------------------------------
																																																																				
															This.AscDetSAP(lnNroAsiento, lnNroLinea, lnClaveCont, ;
																			lnIdbOrigen , lcCuentaContable,lnIdCuenta,lnIdCuentaSAP, ;
																			ALLTRIM(STR(INT(loRsNotaSS.Fields("SS").Value / 10))), ALLTRIM(STR(MOD(loRsNotaSS.Fields("SS").Value,10))), ;
																			lnIdSubCuenta, Iif(lcDC == "D", "H", "D"), ;
																			ABS(lnImporte), lcTexto, lcCeCo, lcCeBe, lcAsignacion, lcIdentImp, lcBaseImponible,lcCuentaSAP,lcCME,'O',ABS(lnIVaProrrateado))														
																				
															IF ABS(lnImporte) <> 0 OR ABS(lnIVaProrrateado) <> 0 Then				
																lnNroLinea = lnNroLinea + 1				
															endif	
															
															loRsNotaIVA.MoveNext
															
														ENDFOR
			
														* Agregado por Daniel Lacunza el 08/05/2006
														* Para impuestos internos se pasa el IdSubCuenta y no 'IMPUESTOS INTERNOS',
														* así de esta forma se obtiene la CuentaSAP.
														* ------------------------------------------													
														lcTexto = 'Impuestos Internos'					 
														lnDatIva = 0	
														
														*!* Modificado el 12/07/2006. Se envia el Identificador Impositivo del Impuesto Interno.		
														This.InsertarAsientoImpuestosInternos(ABS(loRsNotaSS.Fields("ImpInt").Value), ;
																		 lnNroAsiento,lnNroLinea,lcCuentaContable,lnIdbOrigen, ;
																		 ALLTRIM(STR(INT(loRsNotaSS.Fields("SS").Value / 10))), ALLTRIM(STR(MOD(loRsNotaSS.Fields("SS").Value,10))), ;
																		 lcDC,lcTexto, ;
																		 ABS(lnDatIva),lcCeCo,lcCeBe, lnClaveCont,lnIdCuenta,CUENTASAP_IMP_INT_NAC,lnIdSubCuenta, ;
																		 lcAsignacion,lcBaseImponible,lcCuentaSAP,lcCME,IDIMPTIPO_IMP_INT_NAC,2)													
																																
														IF ABS(loRsNotaSS.Fields("ImpInt").Value) <> 0 OR ABS(lnDatIva)<>0																											
															lnNroLinea = lnNroLinea + 1											
														endif	
														* ------------------------------------------
			
														*//Agregado por Daniel Lacunza el 05/07/2006
														* ------------------------------------------
														lcIdentImp = '/'							
														* ------------------------------------------				
														
													ELSE
														lcTexto = '/'
														
														lnIVaProrrateado =  (lnImporte * loRsNotaFijo.Fields("IVAIMP").Value) / loRsNotaFijo.Fields("CFACTSIMPIMP").Value
														lnIVaProrrateado = Round(lnIVaProrrateado,REDONDEO_TOTAL)														
														
														This.AscDetSAP(lnNroAsiento, lnNroLinea, lnClaveCont, ;
															lnIdbOrigen, lcCuentaContable,lnIdcuenta,lnIdCuentaSAP, ;
															ALLTRIM(STR(INT(loRsNotaSS.Fields("SS").Value / 10))), ALLTRIM(STR(MOD(loRsNotaSS.Fields("SS").Value,10))), ;
															lnIdSubCuenta, Iif(lcDC == "D", "H", "D"), ;
															ABS(lnImporte), lcTexto, lcCeCo, lcCeBe, lcAsignacion, lcIdentImp, lcBaseImponible,lcCuentaSAP,'O',ABS(lnIVaProrrateado))
															
														IF ABS(lnImporte) <> 0 OR ABS(lnIVaProrrateado) <> 0 Then				
															lnNroLinea = lnNroLinea + 1				
														ENDIF
														
														lcTexto = 'Impuestos Internos'					 
														lnDatIva = 0	
														
														*!* Modificado el 12/07/2006. Se envia el Identificador Impositivo del Impuesto Interno.			
														This.InsertarAsientoImpuestosInternos(ABS(loRsNotaSS.Fields("ImpInt").Value), ;
																		 lnNroAsiento,lnNroLinea,lcCuentaContable,lnIdbOrigen, ;
																		 ALLTRIM(STR(INT(loRsNotaSS.Fields("SS").Value / 10))), ALLTRIM(STR(MOD(loRsNotaSS.Fields("SS").Value,10))), ;
																		 lcDC,lcTexto, ;
																		 ABS(lnDatIva),lcCeCo,lcCeBe, lnClaveCont,lnIdCuenta,CUENTASAP_IMP_INT_NAC,lnIdSubCuenta, ;
																		 lcAsignacion,lcBaseImponible,lcCuentaSAP,lcCME,IDIMPTIPO_IMP_INT_NAC,2)													
																																
														IF ABS(loRsNotaSS.Fields("ImpInt").Value) <> 0 OR ABS(lnDatIva)<>0																											
															lnNroLinea = lnNroLinea + 1											
														endif	
														
													EndIF															
													* =======================================																										
												Else
													Exit 
												EndIf
												loRsNotaSS.MoveNext 											
											EndDo
										EndIf
									EndIf && If Not Empty(loRs.Fields("IdSubCuenta").Value) And Not IsNull(loRs.Fields("IdSubCuenta").Value)
							EndCase
							
						EndIf	&& Fin Origen (If This.IsOk)
							
							
						*** Resolver el Destino
						If This.IsOk
							* Reinicio otra vez los valores, por que se va a generar las cuentas de proveedores
							* y de percepciones.
							* =====================================							
							lcCeCo = '/'
							lcCeBe = '/'
							lcTexto = '/'																	
							lnDatIva = 0	
							lcSector = '/'
							lcSeccion = '/'													
							* =====================================
							
							DO case 
								Case lnDestino = 1 && FAR																									
									
									* If agregado por Daniel Lacunza el 26/04/2006
									* Revisar si este If es necesario o no
									* ============================================
									IF loRsNotaIVA.RecordCount > 0
										loRsNotaIVA.MoveFirst
										FOR i = 1 TO loRsNotaIVA.RecordCount 											
											* Se usará la cuenta CUENTA CONTROL en vez de FAR.	
											lnDatIva = loRsNotaIVA.Fields("IVA").Value
											
											*!* Modificado el 18/07/2006. Se debe informar el idb y no el IdbAdm
											This.InsertarAsientoNotasIVA(loRsNotaIVA.Fields("IdImp").Value,ABS(loRsNotaIVA.Fields("Importe").Value), ;
																		 lnNroAsiento,lnNroLinea,lcCuentaContable,loRs.Fields("Idb").Value,lcSector, lcSeccion,lcDC,lcTexto, ;
																		 ABS(lnDatIva),lcCeCo,lcCeBe, lnClaveCont,lnIdCuenta,CUENTASAP_CTA_CONTROL,lnIdSubCuenta, ;
																		 lcAsignacion,lcBaseImponible,lcCuentaSAP,lcCME)													
																							
											IF ABS(loRsNotaIVA.Fields("Importe").Value) <> 0 OR ABS(loRsNotaIVA.Fields("IVA").Value)<> 0																						
												lnNroLinea = lnNroLinea + 1		
											Endif	
																									
											loRsNotaIVA.MoveNext			
										Endfor																									
									ELSE																										
										lnDatIva = loRsNotaFijo.Fields("IVAIMP").Value
										This.AscDetSAP(lnNroAsiento, lnNroLinea, lnClaveCont, ;
												loRs.Fields("Idb").Value, 'FAR',lnIdcuenta,lnIdCuentaSAP,lcSector,lcSeccion,lnIdSubCuenta, Iif(lcDC == "D", "H", "D"), ;
												ABS(loRsNotaFijo.Fields("CFACTSIMPIMP").Value), lcTexto, lcCeCo, lcCeBe, lcAsignacion, lcIdentImp, lcBaseImponible, lcCuentaSAP,lcCME,'O',ABS(lnDatIva))			
								
										IF ABS(loRsNotaFijo.Fields("CFACTSIMPIMP").Value) <> 0 OR ABS(lnDatIva) <> 0 																											
											lnNroLinea = lnNroLinea + 1											
										endif											
									ENDIF	
									* ============================================									

									* Agregado por Daniel Lacunza el 22/04/2006
									* Cuenta correspondiente a Impuestos Internos.
									* Modificado por Daniel Lacunza el 05/05/2006
									* Para impuestos internos se pasa el IdSubCuenta y no 'IMPUESTOS INTERNOS',
									* así de esta forma se obtiene la CuentaSAP.
									* ------------------------------------------
									lcCeCo = 'X'
									lcCeBe = '/'
									lcTexto = 'Impuestos Internos'					 
									lnDatIva = 0									

									*!* Modificado el 12/07/2006. Se envia el Identificador Impositivo del Impuesto Interno.
									This.InsertarAsientoImpuestosInternos(ABS(loRsNotaFijo.Fields("IMPINTIMP").Value), ;
																 lnNroAsiento,lnNroLinea,lcCuentaContable,loRs.Fields("Idb").Value,lcSector, lcSeccion,lcDC,lcTexto, ;
																 ABS(lnDatIva),lcCeCo,lcCeBe, lnClaveCont,lnIdCuenta,CUENTASAP_IMP_INT_NAC,lnIdSubCuenta, ;
																 lcAsignacion,lcBaseImponible,lcCuentaSAP,lcCME,IDIMPTIPO_IMP_INT_NAC,2)													

									IF ABS(loRsNotaFijo.Fields("IMPINTIMP").Value) <> 0 OR ABS(lnDatIva) <> 0																											
										lnNroLinea = lnNroLinea + 1											
									endif	
									* ------------------------------------------


								Case InList(lnDestino, 2, 3) && Proveedor

									If This.IsOk

										lcDivDenomi = This.TraerDivDescrip (loRs.Fields("Idp").Value, loRs.Fields("Division").Value)

										* Agregado por Daniel Lacunza el 21/04/2006
										* ------------------------------------------										
										If lnDestino = 3 && Devolucion
											*lcTexto = 'Devolucion de mercaderias'
 											SET STEP ON
											* Modificado por Diego Piña el 22/05/2008
											* Motivo: Requerimiento SAP: "Devolucion de mercaderias   -" + SS (en caracteres 30 y 31) + 
											*							División Proveedor + Descripción Div. del proveedor
											lcTexto = "Devolucion de mercaderias"
											lcTexto = LEFT(lcTexto + SPACE(28 - LEN(lcTexto)) + "-" + ALLTRIM(STR(lcSSTexto)) + '-' + lcDivDenomi,50)  && Sector/Seccion + '-' + División Proveedor + Descripción Div. del proveedor
										ELSE && Destino = 2
											IF loRs.Fields("IdTipoComp").Value <> TIPOCOMPNOTAS_DBPROV && ND x Ajuste, ND x Descarga
												* Del caracter 1 al 19: "FAC " + Secuencia del BP + "-"
												* Del caracter 20 al 28: Motivos contables (falta definición de que hacer si hay mas de 9 caracteres)
												* Del caracter 30 al 32: SS + "-"
												* Del caracter 33 al 50: División del proveedor (2digitos) + " " + Descripción de la división
												lcTextoMotivoCom = this.TraerDescripMotivoComerciales(lnOrigen)	

												lcTexto = LEFT('FAC '+ RIGHT('00' + ALLTRIM(STR(lnIdTipoComp)),2) + RIGHT('0000'+ALLTRIM(Str(this.ObtenerCC(lnidb))),4) + RIGHT('00000000'+ALLTRIM(Str(lnIdMov)),8) + ;
															'-' + lcTextoMotivoCom + SPACE(9 - LEN(lcTextoMotivoCom)) +'-' + RIGHT("00" + ALLTRIM(STR(lcSSTexto)),2) + '-' + lcDivDenomi, 50)
											else	&& Nota de Débito del proveedor
												If lnIdTipoComp = TIPOCOMP_BOLETOPAGO	  																										  
													lcTexto = lcCAI + lcFhVtoCAI + ALLTRIM(STR(lnIdTipoComp))+ RIGHT('00' + ALLTRIM(STR(lnIdTipoComp)),2) + RIGHT('0000'+ALLTRIM(Str(this.ObtenerCC(lnidb))),4) + RIGHT('00000000'+ALLTRIM(Str(lnIdMov)),8)
												else	&& Agregado por Daniel Lacunza el 04/07/2006
													lcTexto = lcCAI + lcFhVtoCAI
												EndIf
											Endif
										ENDIF
										* ------------------------------------------										

										lnProveedores 	= loRsNotaFijo.Fields("TOTALIMP").Value

									ENDIF
									
									*-- Detalle de los Asientos Contables --*									
									If This.IsOk
										
										If not InList(loRs.Fields("IdTipoComp").Value,TIPOCOMPNOTAS_CRPROV,TIPOCOMPNOTAS_DBPROV)
											lcPrefijo = LEFT(ALLTRIM(loRs.Fields("Cuit").Value),2)	&& Obtengo el prefijo XX- del CUIT (sin -)
											lcDespuesPrefijo = LEFT(ALLTRIM(loRs.Fields("Cuit").Value),LEN(ALLTRIM(loRs.Fields("Cuit").Value))-2)	&& Obtengo el valor -XXXXXXXX- del CUIT (sin -)
											lcDespuesPrefijo = RIGHT(lcDespuesPrefijo,LEN(lcDespuesPrefijo)-3)
										Else	
											lcCuitAux = This.TraerCuit(loRs.Fields("idp").Value)											
											lcPrefijo = LEFT(ALLTRIM(lcCuitAux),2)	&& Obtengo el prefijo XX- del CUIT (sin -)
											lcDespuesPrefijo = LEFT(ALLTRIM(lcCuitAux),LEN(ALLTRIM(lcCuitAux))-2)	&& Obtengo el valor -XXXXXXXX- del CUIT (sin -)
											lcDespuesPrefijo = RIGHT(lcDespuesPrefijo,LEN(lcDespuesPrefijo)-3)										
										Endif
										
										lcCUIT = lcPrefijo + lcDespuesPrefijo

										*//Modificado por Daniel Lacunza el 28/06/2006
										*//Se cambió el formato de 2 a 4 dígitos
										lcAsignacion = RIGHT('0000'+ALLTRIM(STR(loRs.Fields("Division").Value)),4)	
										lcIdentImp = '/'
										lcCuentaSAP = lcCUIT																					
										lcCeCo = '/'
										 
										*!* Modificado el 18/07/2006. Se debe informar el idb y no el IdbAdm										
										**This.AscDetSAP(lnNroAsiento, lnNroLineaProv, lnClaveCont, ;
										**				loRs.Fields("Idb").Value, 'PROVEEDORES', lnIdcuenta,lnIdCuentaSAP, lcSector, lcSeccion, lnIdSubCuenta, Iif(lcDC == "D", "D", "H"), ;
										**				ABS(lnProveedores), lcTexto, lcCeCo, lcCeBe, lcAsignacion,lcIdentImp,lcBaseImponible, lcCuentaSAP,lcCME,'P',ABS(lnDatIva))				
										
										**    Valer - Baufest - se suma el monto total de los descuentos - Mantis:32511 - 03/01/2020
										This.AscDetSAP(lnNroAsiento, lnNroLineaProv, lnClaveCont, ;
													loRs.Fields("Idb").Value, 'PROVEEDORES', lnIdcuenta,lnIdCuentaSAP, lcSector, lcSeccion, lnIdSubCuenta, Iif(lcDC == "D", "D", "H"), ;
													ABS(lnProveedores)+ ABS(totalDescuentos), lcTexto, lcCeCo, lcCeBe, lcAsignacion,lcIdentImp,lcBaseImponible, lcCuentaSAP,lcCME,'P',ABS(lnDatIva))				
																																						
										* Agregado por Daniel Lacunza el 04/05/2006
										* Las retenciones son válidas para todo tipo de notas.
										* ==========================================
										IF loRsNotaReten.RecordCount > 0
											loRsNotaReten.MoveFirst
											FOR i = 1 TO loRsNotaReten.RecordCount 
												lcIdentRet = lcIdentRet + RIGHT('0000'+ALLTRIM(STR(loRsNotaReten.Fields("IdImpTipo").Value)),4) + RIGHT('0000'+ALLTRIM(STR(loRsNotaReten.Fields("IdImp").Value)),4) + '_'
												loRsNotaReten.MoveNext
											EndFor	
											
											* Para sacar el _ que está al final.
											lcIdentRet = LEFT(lcIdentRet,LEN(lcIdentRet)-1)	
											
											* BloqueoPag = 'G' (en caso de todas las Notas excepto ND x Devolución y Factura con ajuste, para la cuenta Proveedores).
											* CondPag = '001' en caso de las ND x Devolución.
											* CondPag = '/' en caso de las ND Proveedor
											IF loRs.Fields("IdTipoComp").Value = TIPOCOMPNOTAS_DBPROV
												lcCondicionPago = '/'
											EndIf	
											this.InsertarAsientoRetenciones(lnOrigen,lnDestino,lnNroAsiento, lnNroLineaProv, lcViaPago,ldFhValor, lcIdentRet,ldFhVenc,lcCalcImp,loRs.Fields("Idb").Value,lnIdMov,lnIdTipoComp,lcCondicionPago,loRs.Fields("TipoNota").Value)																															
										Else	
											* Modificado el 04/12/2006 Se graba el resto de datos aunque no tenga retenciones.
											
											lcIdentRet = '/'
											this.InsertarAsientoRetenciones(lnOrigen,lnDestino,lnNroAsiento, lnNroLineaProv, lcViaPago,ldFhValor, lcIdentRet,ldFhVenc,lcCalcImp,loRs.Fields("Idb").Value,lnIdMov,lnIdTipoComp,lcCondicionPago,loRs.Fields("TipoNota").Value)																															
										endif	
																				
										*IF ABS(lnProveedores) <> 0 OR ABS(lnDatIva) <> 0 				
										*	lnNroLinea = lnNroLinea + 1				
										*EndIF											
										* ==========================================										
																						
									ENDIF && fin ok

									* Reinicio nuevamente estos valores porque se trabajó con la cuenta proveedores y
									* podría quedar alguna variable seteada para la cuenta de proveedor.
									* =====================================											
									lcTexto = '/'
									lcCuentaSAP = ''
									lnIdCuentaSAP = 0
									lcBaseImponible = 'X'
									lcAsignacion = '/'
									lcCeCo = '/'
									* =====================================											
									
									If This.IsOK and loRsNotaVar.RecordCount > 0 then
										loRsNotaVar.MoveFirst 
										DO while Not loRsNotaVar.EOF			
											lnIdConcepto = loRsNotaVar.Fields("IdConcepto").Value 
											If This.Es_Impuesto(lnIdConcepto)
											
												*Modificado por Daniel Lacunza el 03/07/2006
												*//-----------------------------------------
												*lcIdentImp = Padl(Alltrim(Str(TIPOIMP_IVA_COMPRAS)),4,'0') + Padl(Alltrim(Str(loRsNotaVar.Fields("IdConcepto").Value)),4,'0')												
												lcIdentImp = Padl(Alltrim(Str(loRsNotaVar.Fields("IdConcepto").Value)),4,'0')+'0000'
												*//-----------------------------------------
												
												*Modificado por Daniel Lacunza el 04/07/2006
												*//-----------------------------------------
												lnIdCuenta = 0
												lnIdSubCuenta = 0
												*//-----------------------------------------
												
												*!* Modificado el 18/07/2006. Se debe informar el idb y no el IdbAdm
												lcCuentaContable = Alltrim(Impuestos.CuentaContable)
												If IsNull(lcCuentaContable) or Empty(lcCuentaContable) then 
													This.Err.SetNew( 147, 'No se encuentra cargada la cuenta contable en la tabla de impuestos para alguno de los impuestos seleccionados' ) 
													Exit
												ELSE
												
													*Agregado por Daniel Lacunza el 25/10/2006
													*Caso particular para el concepto "Tasa de Abasto", ya que el mismo
													*debe tener asignado el sector/sección 00 (genérico) 
													*//---------------------------------------													
*!*														If Upper(Alltrim(lcCuentaContable)) = 'COMISION FAENA'
*!*															lcSector = '2'
*!*															lcSeccion = '2'
*!*															lcCeco = 'X'
*!*															lcBaseImponible = '/'													
*!*														ELSE 
*!*															If Upper(Alltrim(lcCuentaContable)) = 'IMPUESTOS Y TASAS' OR Upper(Alltrim(lcCuentaContable)) = 'TASA DE ABASTO'
*!*																lcSector = '0'
*!*																lcSeccion = '0'
*!*																lcCeco = 'X'
*!*																lcBaseImponible= '/'
*!*																*Agregado por Daniel Lacunza el 27/10/2006
*!*																*Se pidió particularmente para este caso informar el IVA Exento(AA).
*!*																*-----------------------------------------
*!*																lcIdentImp = Padl(Alltrim(Str(TIPOIMP_IVA_COMPRAS)),4,'0') + Padl(Alltrim(Str(TIPOIMP_IVA_COMPRAS_EX)),4,'0')
*!*																*-----------------------------------------
*!*															Else
*!*																lcSector = '/'
*!*																lcSeccion = '/'
*!*																lcCeco = '/'										
*!*																lcBaseImponible = 'X'
*!*															EndIf													
*!*														Endif	


													DO Case												
														Case Inlist(Upper(Alltrim(lcCuentaContable)),'IMPUESTOS Y TASAS','TASA DE ABASTO')
															lcSector = '0'
															lcSeccion = '0'
															lcCeco = 'X'
															lcBaseImponible= '/'
															*Agregado por Daniel Lacunza el 27/10/2006
															*Se pidió particularmente para este caso informar el IVA Exento(AA).
															*-----------------------------------------
															lcIdentImp = Padl(Alltrim(Str(TIPOIMP_IVA_COMPRAS)),4,'0') + Padl(Alltrim(Str(TIPOIMP_IVA_COMPRAS_EX)),4,'0')
															*-----------------------------------------
														Case Upper(Alltrim(lcCuentaContable)) = 'YERBA MATE. ESTAMPILLADO'
															lcSector = '1'
															lcSeccion = '1'
															lcCeco = 'X'
															lcIdentImp = Padl(Alltrim(Str(TIPOIMP_IVA_COMPRAS)),4,'0') + Padl(Alltrim(Str(TIPOIMP_IVA_COMPRAS_EX)),4,'0')
															lcBaseImponible = '/'																																														
														Otherwise
															lcSector = '/'
															lcSeccion = '/'
															lcCeco = '/'										
															lcBaseImponible = 'X'
													EndCase


													*//---------------------------------------
													
													lnImpuestos =  loRsNotaVar.Fields("Importe").Value 
													If Impuestos.DestinoImputacion = 'A'
														This.AscDetSAP(lnNroAsiento, lnNroLinea, lnClaveCont, ;
																		loRs.Fields("Idb").Value, lcCuentaContable ,lnIdcuenta, lnIdCuentaSAP,lcSector, lcSeccion, lnIdSubCuenta, Iif(lcDC == "D", "H", "D"), ;
																		ABS(lnImpuestos), lcTexto, lcCeCo, lcCeBe, lcAsignacion, lcIdentImp, lcBaseImponible,lcCuentaSAP,lcCME,'O',ABS(lnDatIva))
																		
													Else && Impuestos.DestinoImputacion = 'C' Comisión Faena
														If Upper(Alltrim(lcCuentaContable)) = 'COMISION FAENA'
															lcSector = '2'
															lcSeccion = '2'
															lcCeco = 'X'
															lcIdentImp = Padl(Alltrim(Str(TIPOIMP_IVA_COMPRAS)),4,'0') + Padl(Alltrim(Str(TIPOIMP_IVA_COMPRAS_EX)),4,'0')
															lcBaseImponible = '/'	
															This.AscDetSAP(lnNroAsiento, lnNroLinea, lnClaveCont, ;
																		loRs.Fields("Idb").Value, '',0, CUENTASAP_COMISION_FAENA, lcSector, lcSeccion, lnIdSubCuenta, Iif(lcDC == "D", "H", "D"), ;
																		ABS(lnImpuestos), lcTexto, lcCeCo, lcCeBe, lcAsignacion, lcIdentImp, lcBaseImponible,lcCuentaSAP,lcCME,'O',ABS(lnDatIva))
															
														ELSE
															This.AscDetSAP(lnNroAsiento, lnNroLinea, lnClaveCont, ;
																		loRs.Fields("Idb").Value, lcCuentaContable ,lnIdcuenta, lnIdCuentaSAP,lcSector, lcSeccion, lnIdSubCuenta, Iif(lcDC == "D", "H", "D"), ;
																		ABS(lnImpuestos), lcTexto, lcCeCo, lcCeBe, lcAsignacion, lcIdentImp, lcBaseImponible,lcCuentaSAP,lcCME,'O',ABS(lnDatIva))														
														ENDIF																																	
													ENDIF
													
													IF ABS(lnImpuestos) <> 0 OR ABS(lnDatIva) <> 0
														lnNroLinea = lnNroLinea + 1	
													ENDIF
														
												ENDIF && If IsNull(lcCuentaContable) or Empty(lcCuentaContable) then
											ENDIF && If This.Es_Impuesto(lnIdConcepto)
											loRsNotaVar.MoveNext 
										EndDo
									ENDIF && If This.IsOK and loRsNotaVar.RecordCount > 0 then
							EndCase
						EndIf && If This.IsOk (Fin Destino)
						
						loRsNotaFijo.Filter = ""
						loRsNotaVar.Filter 	= ""
						loRsNotaSS.Filter 	= ""
						
						loRsNotaIVA.Filter 	= ""
						loRsNotaDoc.Filter 	= ""
						loRsNotaReten.Filter = ""
						loRsNotaRef.Filter = ""
					EndIf	&& If Not (InList(loRs.Fields("IdTipoComp").Value,TIPOCOMPNOTAS_DBPROV) And Not This.GeneraAsiento)	(Asiento Contable)
					
					loRs.MoveNext 
					lnNroAsiento = lnNroAsiento + 1	
				EndDo
			ENDIF && If This.IsOk and loRs.RecordCount > 0
									
			If This.IsOk
					*loRes = this.Global.GetResource()
					*loRes.AddCursor ("ASCAsientoCab", "ASCAsientoCab")
					*loRes.AddCursor ("ASCAsientoDet", "ASCAsientoDet")
					*loRes.AddCursor ("ASCAsientoDetCom", "ASCAsientoDetCom")
					*lcXML = loRes.Save()	
					*Use in AscAsientoCab
					*Use in AscAsientoDet
					*lcXML = loAsiento.PrepararInsertar(lcXML,.T.)
					SET STEP ON
					lcXML = loAsiento.PrepararInsertar()
					If loAsiento.Err.Value <> 0
						this.Err.SetNew( , loAsiento.Err.Msg)
					EndIf
			EndIf
				*-- Fin Asiento Contable --*
		*	//////////////////////////////////////////////////////////////////		
		EndIf
		* Fin If agregado por Daniel Lacunza el 30/03/2006

		loRsNotaRef 		= null
		
		loRsNotaReten 		= null
		
		* Agregado por Daniel Lacunza el 01/04/2006
		* --------------------			
		loRsNotaDoc 		= null
		* --------------------

		* Agregado por Daniel Lacunza el 01/04/2006
		* --------------------			
		loRsNotaIVA 		= null
		* --------------------
		
		loRs 				= null
		loRsNotaFijo		= null
		loRsNotaVar			= null
		loRsNotaSS 			= null
		loRes				= null
		loAsiento			= null

		Return Iif(This.IsOk, lcXML, null)
	EndFunc


	* Agregado por Daniel Lacunza el 25/04/2006
	* //////////////////////////////////////////////////////////////////
	*===================================================================	
	Procedure InsertarAsientoNotasIVA(tnIdImp,tnImporte,tnNroAsiento,tnNroLinea,tcCuentaContable,tnIdbAdm,tcSector,tcSeccion,tcDC,tcTexto,tnIVA,tcCeCo,tcCeBe,tnClaveCont,tnIdcuenta,tnIdCuentaSAP,tnIdSubCuenta,tcAsignacion,tcBaseImponible,tcCuentaSAP,tcCME)
	LOCAL lcIndImp
		
		If this.isok									
			lcIndImp = Padl(Alltrim(Str(TIPOIMP_IVA_COMPRAS)),4,'0') + Padl(Alltrim(Str(tnIdImp)),4,'0')
						 	
			This.AscDetSAP(tnNroAsiento, tnNroLinea, tnClaveCont, ;
					tnIdbAdm,tcCuentaContable,tnIdcuenta,tnIdCuentaSAP, tcSector, tcSeccion,tnIdSubCuenta, Iif(tcDC == "D", "H", "D"), ;
					tnImporte, tcTexto, tcCeCo, tcCeBe, tcAsignacion, lcIndImp, tcBaseImponible, tcCuentaSAP,tcCME,'O',tnIVA)		
		Endif			
		
	EndProc
	*===================================================================	
	*===================================================================	
	* //////////////////////////////////////////////////////////////////
	Procedure InsertarAsientoDescuentos(tnIdImp,tnImporte,tnNroAsiento,tnNroLinea,tcCuentaContable,tnIdbAdm,tcSector,tcSeccion,tcDC,tcTexto,tnIVA,tcCeCo,tcCeBe,tnClaveCont,tnIdcuenta,tnIdCuentaSAP,tnIdSubCuenta,tcAsignacion,tcBaseImponible,tcCuentaSAP,tcCME)
	LOCAL lcIndImp
		
		If this.isok									
			lcIndImp = '/'
						 	
			This.AscDetSAP(tnNroAsiento, tnNroLinea, tnClaveCont, ;
					tnIdbAdm,tcCuentaContable,tnIdcuenta,tnIdCuentaSAP, tcSector, tcSeccion,tnIdSubCuenta, Iif(tcDC == "D", "H", "D"), ;
					tnImporte, tcTexto, tcCeCo, tcCeBe, tcAsignacion, lcIndImp, tcBaseImponible, tcCuentaSAP,tcCME,'O',tnIVA)		
		Endif			
		
	EndProc
	* Agregado por Jhon Valer - Baufest - Se agrega para agregar los descuentos en asientos - Mantis:32511 - 03/01/2020
	* //////////////////////////////////////////////////////////////////	
	*========================================================================
	* //////////////////////////////////////////////////////////////////

	* Agregado por Daniel Lacunza el 28/04/2006
	* //////////////////////////////////////////////////////////////////	
	*========================================================================
	Function TraerDescripMotivoCom(tnIdEmpresa,tnIdMotivo)
	*========================================================================
		Local lcTextoCabecera
		Local loRsMotivoCom As adodb.recordset

		If This.IsOk
			This.InvocarOtraApp(This.Res , "MNL", "MOTIVOSCOMP", "LeerCompleto", tnIdEmpresa, tnIdMotivo)
			loRsMotivoCom	= This.Res.GetRs('MOTIVOSCOMP')
			lcTextoCabecera	= loRsMotivoCom.Fields("Descrip").Value
		Else
			This.Err.SetNew( 217, 'No se pudo leer el motivo comp.')
		Endif

		loRsMotivoCom = Null
		
		Return Iif(This.IsOk, lcTextoCabecera, Null)

	Endfunc	
	
	* //////////////////////////////////////////////////////////////////

	* Agregado por Daniel Lacunza el 13/05/2006
	* //////////////////////////////////////////////////////////////////	
	* Modificado por Diego Piña el 29/05/2008
	* Motivo: Deben enviarse solos los motivos con estado M
	*------------------------------------------
	*========================================================================
	Function TraerDescripMotivoComerciales(lnOrigen)
	*========================================================================
		Local lcTexto
		Local lrsMotivo 		as ADODB.RecordSet
		Local lcMotivoDesc
		LOCAL loMotivo
		LOCAL loRsTodosMotivoCom
		LOCAL lcStructMotivos
		LOCAL lcXmlMotivos
		lcTexto = ''

		IF this.isok						
			lrsMotivo = This.res.GetRs("NotaMotivo")						
			
			If This.IsOk and lrsMotivo.RecordCount > 0
				lrsMotivo.MoveFirst
				DO While Not lrsMotivo.EOF				
*!*						loMotivo = This.CrearNuevaEnt("MotivosCom")		
*!*						lcMotivoDesc = loMotivo.i_LeerxIdMotivoCom(lrsMotivo.Fields("IdMotivoCom").Value)									
					
*!*						If Not loMotivo.IsOk
*!*							This.Err.SetFrom( loMotivo.err, loMotivo.err.value )
*!*						ENDIF
*!*					lcTexto = lcTexto + ALLTRIM(lcMotivoDesc) + '-'
					
					DO CASE
						CASE lnOrigen = 1  && Dif. en BP
							IF !USED("Motivos")
								loMotivo = This.Global.GetResource()
								loMotivo.ReqFormats = "TS.ATT"
								With This.CrearNuevaEnt("MotivosCom", loMotivo)	
									If Not .IsOk
										This.Err.SetFrom( .Err, .Err.Value)
									ELSE
										.listar()
										IF NOT .IsOk
											This.Err.SetFrom( .Err, .Err.Value)
										ELSE
											lcXmlMotivos = loMotivo.save()
										ENDIF
									ENDIF
								ENDWITH
								
								IF This.IsOk
									lcStructMotivos = "idMotivoCom I, Descrip C(100)"
									With This.Global.GetResource()
										.SetTableDef( 0, , ,"Motivos", lcStructMotivos)
										.defaulttabletype = 'C'
										.ReqFormats = 'TS.ATT'
										.Load(lcXmlMotivos)
										IF not .IsOk
											This.Err.SetFrom(.Err, .Err.Value )
										EndIf
									ENDWITH
								ENDIF
							ENDIF
							
							IF This.IsOk
								IF USED("Motivos")
									SELECT "Motivos"
									LOCATE FOR IdMotivoCom = lrsMotivo.Fields("IdMotivoCom").Value
									IF FOUND()
										*!* El SP solo trae los 'M'
										lcTexto = lcTexto + ALLTRIM(STR(lrsMotivo.Fields("IdMotivoCom").Value)) + ','
									Endif
								EndIf
							EndIf							
						*CASE lnOrigen = 2 AND lrsMotivo.Fields("IdTipoComp").Value = 39  && ND PROV MANUAL
						*	lcTexto = lcTexto + ALLTRIM(STR(lrsMotivo.Fields("IdMotivoCom").Value)) + ','
						CASE lnOrigen = 2 AND lrsMotivo.Fields("IdTipoComp").Value = 8  && Descarga
							lcTexto = "10,"
						*CASE lnOrigen = 5  && Devolucion
						*	lcTexto = lcTexto + ALLTRIM(STR(lrsMotivo.Fields("IdMotivoCom").Value)) + ','
						OTHERWISE
							lcTexto = "," && lcTexto + ALLTRIM(STR(lrsMotivo.Fields("IdMotivoCom").Value)) + ','
					ENDCASE
				
					lrsMotivo.MoveNext 
					*loMotivo = Null
				EndDo		
				
				*Saco la última ','				
				lcTexto = Left(lcTexto,LEN(lcTexto)-1)
			Else
				This.Err.SetNew( 217, 'No se pudo leer el motivo comercial')		
			EndIf	
		EndIf
		
		IF USED("Motivos")
			USE IN Motivos
		ENDIF
			
		lrsMotivo = Null
		loMotivo = null
				
		Return Iif(This.IsOk, lcTexto, '')
		
	Endfunc	
	* //////////////////////////////////////////////////////////////////


	* Agregado por Daniel Lacunza el 29/04/2006
	* //////////////////////////////////////////////////////////////////	
	*========================================================================
	Function TraerDevolucion(tnIdb, tnIdMov)
	*========================================================================
		Local lcTexto
		Local loDevol
		
		lcTexto = ''
		loDevol = This.Global.GetResource()
		
		This.InvocarOtraApp(loDevol , "SGL", "DEVDECOM", "Leer", tnIdb,tnIdMov)		
		IF this.IsOk
			WITH loDevol.GetRs("DEVDECOM")
				IF .RecordCount > 0
				* Damián Agasi - 09/06/2021 - Cambio cantidad de cifras para prefijos de 4 a 5. 
					lcTexto	= ALLTRIM(str(TIPOCOMP_DEVDECOM))+'-'+RIGHT('0000' + ALLTRIM(STR(.Fields("Prefijo").Value)),5) ;
							 +'-'+ RIGHT('00000000' + ALLTRIM(STR(.Fields("NroDevolucion").Value)),8)
				ELSE
					This.Err.SetNew( ,"Error al Obtener Devolucion")
				Endif
			Endwith
		Endif

		loDevol = Null
		
		Return Iif(This.IsOk, lcTexto, Null)

	Endfunc	
	* //////////////////////////////////////////////////////////////////
	
	* Agregado por Diego Piña el 16/05/2008
	* Motivo: Determina el SS que hay que enviar en el Texto del detalle
	* 		  para cada tipo de nota.
	* //////////////////////////////////////////////////////////////////	
	*========================================================================
	Function ObtenerSSTexto(lnOrigen, lnTipoNota, lnIdb, lnIdMovDoc, lnIdMovRef)
	*========================================================================
		Local lcSSTexto
		Local loRsNotaSSTexto as ADODB.Recordset

		lcSSTexto = ''

		DO CASE
			Case lnOrigen = 1 OR (lnOrigen = 2 AND lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDD) && Debito x Ajuste (Dif BP) o x Descarga - SS del BP - IdTipoCompDet 8
				IF lnIdMovDoc = 0
					lcSSTexto = This.TraerSSBP(lnIdb, lnIdMovRef)
				ELSE
					lcSSTexto = This.TraerSSBP(lnIdb, lnIdMovDoc)
				ENDIF
			CASE (lnOrigen = 2 AND lnTipoNota <> TIPOCOMPDET_NOTAS_PF_NDD) && Debito Manual - SS de la ND o '00' - IdTipoCompDet 39
				loRsNotaSSTexto = This.Res.GetRs("NotaTotalSS")
				IF loRsNotaSSTexto.RecordCount > 0
					loRsNotaSSTexto.Sort = "SS"
					loRsNotaSSTexto.MoveFirst
					lcSSTexto = loRsNotaSSTexto.Fields("SS").Value
				ELSE
					lcSSTexto = 0 && Definición dada por Fernanda Pantanetti el 16/05/2008
				ENDIF
				loRsNotaSSTexto = Null
			CASE lnOrigen = 5 && Débito x Devolucion - SS del primer art de la devolucion - IdTipoCompDet 8
				lcSSTexto = This.TraerSSDevolucion(lnIdb, lnIdMovDoc)
		ENDCASE 
		
		Return Iif(This.IsOk, lcSSTexto, Null)

	Endfunc	
	* //////////////////////////////////////////////////////////////////
	
	
	* Agregado por Diego Piña el 16/05/2008
	* Motivo: Requerimiento de SAP enviar el primer SS en el campo texto de la cuenta Proveedor.
	* //////////////////////////////////////////////////////////////////	
	*========================================================================
	Function TraerSSDevolucion(tnIdb,tnIdMov)
	*========================================================================
		Local lcTexto
		Local loDevolArti

		lcTexto = ''
		loDevolArti = This.Global.GetResource()
		
		This.InvocarOtraApp(loDevolArti, "SGL", "DEVDECOM", "LeerCompleto", tnIdb, tnIdMov)
		IF this.IsOk
			WITH loDevolArti.GetRs("DEVDECOMARTI")
				IF .RecordCount > 0
					* Obtengo el primer SS ordenado.
					.sort = "SS"
					.MoveFirst
					lcTexto = .Fields("SS").Value
				ELSE
					This.Err.SetNew( ,"Error al Obtener Devolucion")
				Endif
			Endwith
		Endif

		loDevolArti = Null
				
		Return Iif(This.IsOk, lcTexto, Null)

	Endfunc	

	* Agregado por Diego Piña el 26/05/2008
	* Motivo: Recuperael la División y la Denominacion de la Div. de los proveedores
	* //////////////////////////////////////////////////////////////////	
	*========================================================================
	FUNCTION TraerDivDescrip (lnIdp, lnDivision)
	*=======================================================================
	
		LOCAL loResProv as ADODB.Recordset
		LOCAL lcXmlProvDivision
		LOCAL lcParamStructIdp
		LOCAL lcResult
		
				
		IF This.IsOk AND lnIdp <> 0 AND lnDivision <> 0                                                                                                                                  
			Create Cursor ProvDivision (Idp I, Division I)
			Insert Into ProvDivision Values (lnIdp, lnDivision)
			
			With This.global.getresource()
				.reqformats = "TS.ATT"
				.AddCursor("ProvDivision")
				lcXmlProvDivision = .save()
			EndWith

            USE in ProvDivision

            lcXmlProvDivision = This.InvocarOtraAPP( , "MNP", "ProvDiv", "ListarDesc", lcXmlProvDivision, "ProvDivision")
            
			If This.IsOk
				lcParamStructIdp = "Idp I, Division I, RazonSocial C(50), Denominacion C(50), CodigoProv I"
				loResProv = This.Global.GetResource()
				
				With loResProv
					.SetTableDef( 0, , ,"ProvDiv", lcParamStructIdp)
					.defaulttabletype = 'C'
					.ReqFormats = 'TS.ATT'
					.Load(lcXmlProvDivision)
					
					If Not loResProv.IsOk
						This.Err.SetFrom(.Err, .Err.Value )
					Else
						lcResult = RIGHT("00" + ALLTRIM(STR(ProvDiv.Division)),2) + " " + ALLTRIM(ProvDiv.Denominacion)
					EndIf
				EndWith
			EndIf
       ENDIF
       
       Return Iif(This.IsOk, lcResult, Null)
       
	ENDFunc

	* Agregado por Daniel Lacunza el 08/05/2006
	* //////////////////////////////////////////////////////////////////
	*===================================================================	
	Procedure InsertarAsientoImpuestosInternos(tnImporte,tnNroAsiento,tnNroLinea,tcCuentaContable,tnIdbAdm,tcSector,tcSeccion,tcDC,tcTexto,tnIVA,tcCeCo,tcCeBe,tnClaveCont,tnIdcuenta,tnIdCuentaSAP,tnIdSubCuenta,tcAsignacion,tcBaseImponible,tcCuentaSAP,tcCME,tnTipoIva,tnIdImp)
	LOCAL lcIndImp
		
		IF this.isok									
			lcIndImp = Padl(Alltrim(Str(tnTipoIva)),4,'0') + Padl(Alltrim(Str(tnIdImp)),4,'0')
						 	
			This.AscDetSAP(tnNroAsiento, tnNroLinea, tnClaveCont, ;
					tnIdbAdm,tcCuentaContable,tnIdcuenta,tnIdCuentaSAP, tcSector, tcSeccion,tnIdSubCuenta, Iif(tcDC == "D", "H", "D"), ;
					tnImporte, tcTexto, tcCeCo, tcCeBe, tcAsignacion, lcIndImp, tcBaseImponible, tcCuentaSAP,tcCME,'O',tnIVA)		
		EndIf					
	ENDPROC	
	*===================================================================	
	* //////////////////////////////////////////////////////////////////


	* Agregado por Daniel Lacunza el 08/05/2006
	* //////////////////////////////////////////////////////////////////
	*===================================================================
	Procedure InsertarAsientoRetenciones(tnOrigen,tnDestino,tnNroAsiento, tnNroLinea, tcViaPago,tdFhValor, tcIdentRet,tdFhVenc,tcCalcImp,tnIdb,tnIdMovP,tIdTipoCompDoc,tcCondPag,tnTipoNota)
	LOCAL lcBloqueoPag
	LOCAL lcCondPag

		* BloqueoPag = 'G' (en caso de todas las Notas excepto ND x Devolución y Factura con ajuste, para la cuenta Proveedores).
		* CondPag = 1 en caso de las ND x Devolución.
		If This.IsOk
			IF tnOrigen <> 5 and tnDestino <>  3
				*!*	Alejandro Valente 19/12/2006 BloqueoPag = 'G' para todas las Notas
				*IF InList(tnTipoNota,TIPOCOMPDET_NOTAS_PF_NDD,TIPOCOMPDET_NOTAS_PF_NDBP) && ND x Descarga y ND x Ajuste
				IF InList(tnTipoNota,TIPOCOMPDET_NOTAS_PF_NDBP, TIPOCOMPDET_NOTAS_PF_NDD, TIPOCOMPDET_NOTAS_PF_NDM)
					lcBloqueoPag = 'G'
				ELSE	&& ND Proveedor
					lcBloqueoPag = '/'
				Endif
				lcCondPag = tcCondPag
			Else	&& ND Devolucion
				lcBloqueoPag = '/'
				lcCondPag = '0001'
			endif

			This.AscCabDetComSAP(tnNroAsiento, tnNroLinea, lcCondPag, lcBloqueoPag,tcViaPago,tdFhValor, tcIdentRet,tdFhVenc,tcCalcImp)
		ELSE
			This.Err.SetNew( 217, 'No se pudo insertar la retención.')
		endif

		lcCondPag = Null

	endproc
	*===================================================================	
	* //////////////////////////////////////////////////////////////////


	* Agregado por Daniel Lacunza el 18/05/2006
	* //////////////////////////////////////////////////////////////////	
	*========================================================================
	Function TraerNroOrdenCompra(tcEsFaena,tnIdOC)
	*========================================================================
	LOCAL lcTexto
	Local LORESOC
	
		lcTexto = ''
		
		If tcEsFaena = '' And tnIdOC = 0
			Return lcTexto
		EndIf
		
		If This.IsOk
			loResOC = This.Global.GetResource()
			&& Número de la Orden de Compra	
			If tcEsFaena = "N"
				This.InvocarOtraAPP( loResOC, "COM", "OCCabe", "LeerFac", tnIdOC) 	
				If This.IsOk
					With loResOC.GetRs("OCCabe")
						If .RecordCount = 1
							lcTexto = lcTexto + Alltrim(Str(.Fields("Nro").Value))
						Else
							This.Err.SetNew( ,"Error al Obtener el Nro de OC")
						Endif
					Endwith
				EndIf
			Else
			 	This.InvocarOtraAPP( loResOC, "COM", "OCFaena", "Leer", tnIdOC)
				If This.IsOk
					With loResOC.GetRs("OCFaena")
						If .RecordCount = 1
							lcTexto = lcTexto + Alltrim(Str(.Fields("Nro").Value))
						Else
							This.Err.SetNew( ,"Error al Obtener el Nro de OC")
						Endif						
					EndWith
				EndIf
			EndIf
			loResOC = Null
			&&
		EndIf
		
		Return lcTexto

	Endfunc	
	* //////////////////////////////////////////////////////////////////


	* Agregado por Daniel Lacunza el 19/05/2006
	* //////////////////////////////////////////////////////////////////	
	*========================================================================
	Function TraerParteRecepcion(tnIdb,tnIdMovP,tIdTipoCompDoc)
	*========================================================================
		Local lcTexto
		LOCAL loProvPr
		
		lcTexto = ''
		loProvPr = this.global.getresource()

		IF tIdTipoCompDoc = TIPOCOMP_BOLETOPAGO
			
			WITH This.CrearNuevaEnt("FACProvPr", loProvPr)		
				If .IsOk
					.LeerN(tnIdb,tnIdMovP)
					IF .IsOk
						WITH loProvPr.GetRs("FACProvPr") 					
							*lcTexto = RIGHT('0000' + Alltrim(Str(.Fields("IdbPr").Value)),4) + 	RIGHT('00000000' + Alltrim(Str(.Fields("IdMovPr").Value)),8)
							lcTexto = ALLTRIM(str(TIPOCOMP_PR)) +'-'+ RIGHT('0000' + Alltrim(Str(this.ObtenerCC(.Fields("IdbPr").Value))),4) +'-'+ RIGHT('00000000' + Alltrim(Str(.Fields("IdMovPr").Value)),8)
						endWith
					Endif
				ELSE
					this.Err.SetFrom( .err, .err.value )
				ENDIF		
			EndWith								
		Endif
					
		loProvPr = null		
																							
		Return Iif(This.IsOk, lcTexto, '')
		
	Endfunc	
	* //////////////////////////////////////////////////////////////////

	* Agregado por Daniel Lacunza el 22/05/2006
	* //////////////////////////////////////////////////////////////////	
	*========================================================================
	Function TraerLetraNroLegal(tIdTipoCompDet)
	*========================================================================	
	LOCAL lcLetra
	Local LCXMLTIPOCOMPDET, LCPARAMSTRUCTTIPOCOMPDET
	
	lcLetra = ''
	
		* Completo con datos para SAP. Hay que incluir la letra del comprobante
		lcXmlTipoCompDet = This.InvocarOtraAPP( , "MNL", "TipoCompDet", "ListarDocCtaCte")
		If This.IsOk
			lcParamStructTipoCompDet = "IdTipoCompDet I, Descrip C(100), Categoria C(1), ;
								IdTipoComp I, Letra C(1), Descrip3 C(3)"
			With This.Global.GetResource()
				.SetTableDef( 0, , ,"TipoCompDet", lcParamStructTipoCompDet)
				.defaulttabletype = 'C'
				.ReqFormats = 'TS.ATT'
				.Load(lcXmlTipoCompDet)

				If Not .IsOk
					This.Err.SetFrom(.Err, .Err.Value )
				Else			
					If Used ('TipoCompDet') 
						Select 'TipoCompDet'
						Locate for IdTipoCompDet = tIdTipoCompDet
						If Found()
							lcLetra = Alltrim(TipoCompDet.Letra)
						EndIf
					EndIf
				EndIf
			ENDWITH
			
			Return lcLetra
		ENDIF
	Endfunc	
	* //////////////////////////////////////////////////////////////////


	* Agregado por Daniel Lacunza el 24/05/2006
	* Este método se invoca especialmente para la ND x Proveedor.
	* //////////////////////////////////////////////////////////////////	
	*========================================================================
	Function TraerCuit(tIdp)
	*========================================================================	
	LOCAL lcCuit
	Local LCXMLIDP,LCPARAMSTRUCTIDP,LORESPROV
	
		lcCuit = ''
		
		Create cursor Idp (Idp I)
		Insert Into Idp Values(tIdp)
		With This.global.getresource()
			.reqformats = "TS.ATT"
			.AddCursor("Idp")
			lcXmlIdp = .save()
		ENDWITH
		
		USE in Idp
		
		lcXmlIdp = This.InvocarOtraAPP( , "MNP", "Prov", "ListarCuitRsocProv", lcXmlIdp, "Idp")
		
		If This.IsOk
			lcParamStructIdp = "Idp I, CUIT c(13), Razon C(50)"
			loResProv = This.Global.GetResource()
			With loResProv
				.SetTableDef( 0, , ,"ProvCuitRSoc", lcParamStructIdp)
				.defaulttabletype = 'C'
				.ReqFormats = 'TS.ATT'
				.Load(lcXmlIdp)
				If Not loResProv.IsOk
					This.Err.SetFrom(.Err, .Err.Value )
				Else
					lcCuit = ProvCuitRSoc.Cuit
				EndIf
			EndWith
		EndIf
							
		*lcCuit = Substr(Strtran(lcCuit,'-',''),1,10)
		loResProv = null
		
		RETURN lcCuit
	Endfunc		
	* //////////////////////////////////////////////////////////////////


	* Agregado por Daniel Lacunza el 27/05/2006
	* Este método se invoca especialmente para la ND x Proveedor.
	* //////////////////////////////////////////////////////////////////	
	*========================================================================
	Function TraerIdDoc(tnTipoNota)
	*========================================================================	
	LOCAL lcIdDoc
	LOCAL lnIdDoc
	
	lcIdDoc = ''
	lnIdDoc = 0
	
		DO Case
			Case tnTipoNota = TIPOCOMPDET_NOTAS_PF_NDV && ND x Devolución
				lnIdDoc = IDOC_SAP_ND_DEVOLUCION
			Case tnTipoNota = TIPOCOMPDET_NOTAS_PF_NDBP && ND x Ajuste
				lnIdDoc = IDOC_SAP_ND_AJUSTE
			Case tnTipoNota = TIPOCOMPDET_NOTAS_PF_NDD && ND x Descarga
				lnIdDoc = IDOC_SAP_ND_DESCARGA 
			Case tnTipoNota = TIPOCOMPDET_NOTAS_PF_NDM && ND Proveedor			
				lnIdDoc = IDOC_SAP_ND_PROVEEDOR
		EndCase
		
		lcIdDoc = RIGHT('000' + ALLTRIM(STR(lnIdDoc)),3)
		
		RETURN lcIdDoc
	Endfunc		
	* //////////////////////////////////////////////////////////////////
	* Agregado el 10/07/2006. Para las Notas x Ajuste que ajustan solo IVA
	*===================================================================	
	Procedure InsertarAsientoNotasIVASoloAjustaIVA(tnIdImp,tnImporte,tnNroAsiento,tnNroLinea,tcCuentaContable,tnIdbAdm,tcSector,tcSeccion,tcDC,tcTexto,tnIVA,tcCeCo,tcCeBe,tnClaveCont,tnIdcuenta,tnIdCuentaSAP,tnIdSubCuenta,tcAsignacion,tcBaseImponible,tcCuentaSAP,tcCME)
	LOCAL lcIndImp
		
		If this.isok									
			lcIndImp = Padl(Alltrim(Str(TIPOIMP_IVA_COMPRAS)),4,'0') + Padl(Alltrim(Str(tnIdImp)),4,'0')
			
			*!* Se utilizan constantes para las cuentas de IVA
			DO Case
				Case tnIdImp = 2
					tnIdCuentaSAP = CUENTASAP_IVA_21
				Case tnIdImp = 3
					tnIdCuentaSAP = CUENTASAP_IVA_105
				Otherwise 
					This.Err.SetNew( 99, 'No existe la cuenta para el Iva a ajustar.')
			EndCase		

			If This.IsOK	
				tnImporte = tnIVA
				tnIVA = 0
				tcBaseImponible = 'X'
				tcAsignacion = '/'

				This.AscDetSAP(tnNroAsiento, tnNroLinea, tnClaveCont, ;
					tnIdbAdm,tcCuentaContable,tnIdcuenta,tnIdCuentaSAP, tcSector, tcSeccion,tnIdSubCuenta, Iif(tcDC == "D", "H", "D"), ;
					tnImporte, tcTexto, tcCeCo, tcCeBe, tcAsignacion, lcIndImp, tcBaseImponible, tcCuentaSAP,tcCME,'O',tnIVA)		
			EndIf
		Endif			
		
	EndProc
	*===================================================================	
	
	*===================================================================	
	Function CerrarAsientos()
	*===================================================================	
		Local lcXml
		
		If This.IsOk
			With This.Global.GetResource()
				.AddCursor ("ASCAsientos", "ASCAsientos")
				.AddCursor ("ASCAsientosDet", "ASCAsientosDet")
				lcXml = .Save()	
			EndWith
		EndIf
		
		If This.IsOk
			Use in AscAsientos
			Use in AscAsientosDet
		EndIf
		
		If This.IsOk
			With This.CrearNuevaEnt("ASCAsiento")
				lcXml = .PrepararInsertar(lcXml,.T.)
				If .Err.Value <> 0
					this.Err.SetNew( , .Err.Msg)
				EndIf
			EndWith
		EndIf
		
		Return lcXml
	EndFunc

	*===================================================================
	Function DebitoCredito(lnIdTipoComp)
	*===================================================================
		Local lcDC

		If InList(lnIdTipoComp, 8, 37, 38) 
			lcDC = "D"
		Else && 7, 39
			lcDC = "C"
		EndIf
		Return lcDC
	EndFunc


	*===================================================================
	Function CodigoIRA(lnTipoNota) 
	*===================================================================
		Local lcIRA
		Do Case
			Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDM
				lcIRA = This.ObtenerOpcionIRA() 
			Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDOC
				lcIRA = "A"
			Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDBP
				lcIRA = "A"
			Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDV
				lcIRA = "IR" 
			Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDON
				lcIRA = "I" 
			Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDD
				lcIRA = "A"
			Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDC
				lcIRA = "A"
		EndCase
		Return lcIRA
	EndFunc

	*===================================================================
	Function CodAsientoOrigen(lnTipoNota) 
	*===================================================================
		Local lnAsientoOrigen
		Do Case
			Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDM
				lnAsientoOrigen	 	= 2
			Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDOC
				lnAsientoOrigen		= 3
			Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDBP
				lnAsientoOrigen		= 1
			Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDV
				lnAsientoOrigen		= 5
			Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDON
				lnAsientoOrigen	 	= 4
			Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDD
				lnAsientoOrigen	 	= 2
			Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDC
*!* EB 23/07/03	
*!*				lnAsientoOrigen	 	= 2
*!* Cambio de tipo de asiento para ND Dto de Caja
				lnAsientoOrigen	 	= 6
		EndCase
		Return lnAsientoOrigen
	EndFunc
		
	*===================================================================
	Function CodAsientoDestino(lnTipoNota) 
	*===================================================================
		Local lnAsientoDestino
		Do Case
			Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDM
				lnAsientoDestino	= 2
			Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDOC
				lnAsientoDestino	= 2
			Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDBP
				lnAsientoDestino	= 2
			Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDV
				lnAsientoDestino	= 3
			Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDON
				lnAsientoDestino	= 2
			Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDD
				lnAsientoDestino	= 2
			Case lnTipoNota = TIPOCOMPDET_NOTAS_PF_NDC
				lnAsientoDestino	= 2
		EndCase
		Return lnAsientoDestino
	EndFunc

	*===================================================================	
	Function InsertarAsiento(lcXml)
	*Function InsertarAsiento(lcXml,ldFecha)
	*===================================================================	
		* If agregado por Daniel Lacunza el 30/03/2006
		*IF DATE() < {^2006-07-01}
		IF DATE() < {^2006-05-18}
		*IF ldFecha < {^2006-05-18}
			With This.CrearNuevaEnt("ASCAsiento") 
				.InsertarAsientos(lcXML)
				If Not .IsOk
					This.Err.SetFrom( .err, .err.value)
				Endif					
			EndWith	
		else
			With This.CrearNuevaEnt("ASCAsientoSAP")
				.InsertarAsientos(lcXML)
				If Not .IsOk
					This.Err.SetFrom( .err, .err.value)
				Endif			
			EndWith	
		EndIf	
		
	EndFunc

	*===================================================================
	Function PrepararCtaCte() 
	*===================================================================
		Local lcXmlCtaCte 
		Local loRsCab 		as ADODB.recordset 
		Local loRsCabTot	as ADODB.recordset 
		Local loRsCtaCte 	as ADODB.recordset 
		Local loRsDoc	 	as ADODB.recordset
		Local loRsAsoc	 	as ADODB.recordset		
		Local loRsReemp	 	as ADODB.Recordset 
		Local loCtaCte		as Object
		Local lnSigno, lctablas, lnIdNro, lcIRA, lcDC, lnIdbAnt , lcFiltro 
		

		lnIdbAnt = 0

		If This.IsOk
			loRsCab 	= This.Res.GetRs(This.NomTabla)
			loRsCabTot 	= This.Res.GetRs("FACNotaFijo")
			loRsDoc 	= This.Res.GetRs("NotaDoc")
			If This.Res.IsTable("NotaPFAsoc")
				loRsAsoc	= This.Res.GetRs("NotaPFAsoc")
			EndIf
		Endif

		If This.IsOk
			loCtacte = This.CrearNuevaEnt('CtaCte')
			If This.IsOk
				lcXmlCtaCte = loCtaCte.i_CrearCursoresReemp()
				If Not loCtaCte.IsOk
					This.Err.SetFrom( loCtaCte.Err )
				EndIf
			EndIf
		EndIf
		If This.IsOk
			This.XmltoRes(lcxmlCtaCte)

			If This.Res.IsTable("CtaCte")
				loRsCtaCte = This.Res.GetRs("CtaCte")	
			EndIf
			If This.Res.IsTable("CtaCteReemp")
				loRsReemp 	= This.Res.GetRs("CtaCteReemp")
			EndIf
		EndIf

		If This.IsOk
			lnIdNro = loCtaCte.ObtenerIdInternoNA(loRsCab.RecordCount) 
		
			*--Seba 30/11	
			If Not loCtaCte.IsOk
				This.Err.SetFrom( loCtaCte.Err, loCtaCte.Err.Value)
			EndIf
		
		EndIf				

		If This.isOk and loRsCab.RecordCount > 0
			loRsCab.MoveFirst 
			loRsCabTot.MoveFirst 
			i = 1 
			DO While Not loRsCab.EOF And This.IsOk
				* If (InList(loRsCab.Fields("IdTipoComp").Value,7,8) And This.GeneraCtaCte) or loRsCab.Fields("IdTipoComp").Value = 37 
				If Not (InList(loRsCab.Fields("IdTipoComp").Value,7,8) And Not This.GeneraAsiento) 
					lcFiltro = "IdTipoComp = " + Rtrim(Str(loRsCab.Fields("IdTipoComp").Value))
					lcFiltro = lcFiltro + " And Idb = " + Rtrim(Str(loRsCab.Fields("Idb").Value))
					lcFiltro = lcFiltro + " And IdNota = " + Rtrim(Str(loRsCab.Fields("IdNota").Value))

					If This.isOk and (loRsCab.Fields("Idb").Value <> lnIdbAnt)
						This.CC = This.ObtenerCC(loRsCab.Fields("Idb").Value)
						lnIdbAnt = loRsCab.Fields("Idb").Value
					EndIf

					lcIRA 	= This.CodigoIRA(loRsCab.Fields("TipoNota").Value)
					lcDC 	= This.DebitoCredito(loRsCab.Fields("IdTipoComp").Value)
					lnSigno = Iif(lcDC == "D", 1, -1)				

					If This.IsOk 
						With loRsCtaCte
							.AddNew
							.Fields("IdNro").value				= lnIdNro + i 
							.Fields("IdEmpresa").value			= loRsCab.Fields("IdEmpresa").Value 
							.Fields("IdRegion").value 			= loRsCab.Fields("IdRegion").Value 
							.Fields("IdP").value 				= loRsCab.Fields("IdP").Value 
							.Fields("Division").value 			= loRsCab.Fields("Division").Value 
							.Fields("CC").value 				= This.CC
							.Fields("IdTipoCompInt").value 		= loRsCab.Fields("IdTipoComp").Value
							.Fields("IdbCompInt").value 		= loRsCab.Fields("Idb").Value 
							.Fields("IdMovInt").value 			= loRsCab.Fields("IdNota").Value 
							.Fields("IdTipoCompAsoc").value		= null
							.Fields("IdbCompAsoc").value		= null
							.Fields("IdMovAsoc").value			= null
							.Fields("FhGener").value 			= loRsCab.Fields("FhGeneracion").Value 
							.Fields("IdTipoCompExt").value 		= loRsCab.Fields("IdTipoCompDet").Value 
							*Cambio: Modificación cantidad cífras para prefijos de 4 a 5. Damián Agasi - 09/06/2021
							.Fields("NroCompExt").value 		= Padl(loRsCab.Fields("Prefijo").Value,5,"0") + Padl(loRsCab.Fields("NroNota").Value,8,"0")
							.Fields("FhVto").value 				= loRsCab.Fields("FhVigencia").Value
							.Fields("FhImpCont").value 			= loRsCab.Fields("FhImpContable").Value
							.Fields("Moneda").value 			= loRsCab.Fields("IdMonedaComp").Value
							.Fields("CoefMoneda").value 		= loRsCab.Fields("ValorConv").Value
							.Fields("MontoMonedaOrigen").value	= lnSigno * loRsCabTot.Fields("TotalImp").Value 
							.Fields("MontoActual").value 		= lnSigno * loRsCabTot.Fields("TotalImpBase").Value 
	* 						.Fields("MontoNeto").value 			= lnSigno * loRsCabTot.Fields("CFactSimpImpBase").Value
							.Fields("MontoNeto").value 			= lnSigno * (loRsCabTot.Fields("CFactSimpImpBase").Value + loRsCabTot.Fields("ImpIntImpBase").Value) 
	* 						.Fields("Impuestos").value 			= lnSigno * (loRsCabTot.Fields("TotalImpBase").Value - loRsCabTot.Fields("CFactSimpImpBase").Value)
							.Fields("Impuestos").value 			= lnSigno * (loRsCabTot.Fields("TotalImpBase").Value - loRsCabTot.Fields("CFactSimpImpBase").Value - loRsCabTot.Fields("ImpIntImpBase").Value) 
							.Fields("MontoBruto").value 		= lnSigno * loRsCabTot.Fields("TotalImpBase").Value 
							If loRsCab.Fields("IdTipoComp").Value == TIPOCOMPNOTAS_PF
								.Fields("Estado").value 		= "P"
							Else
								.Fields("Estado").value 		= "A"
							EndIf

							If This.IsOk And ("A" $ lcIRA) 
								loRsDoc.Filter 		= lcFiltro					
								If (loRsDoc.RecordCount = 1) 
									.Fields("IdTipoCompAsoc").value		= loRsDoc.Fields("idtipocompdoc").Value
									.Fields("IdbCompAsoc").value		= loRsDoc.Fields("idbdoc").Value
									.Fields("IdMovAsoc").value			= loRsDoc.Fields("idmovdoc").Value
								EndIf
								loRsDoc.Filter 		= ""
							EndIf
							
						Endwith
					Endif
										
					If This.IsOk and ("R" $ lcIRA)
						If loRsCab.Fields("TipoNota").Value = TIPOCOMPDET_NOTAS_PF_NDM 
							If loRsAsoc.RecordCount > 0
								loRsAsoc.MoveFirst 
								DO while Not loRsAsoc.EOF
									loRsReemp.AddNew
									loRsReemp.Fields("IdNro").value			= lnIdNro + i 
									loRsReemp.Fields("IdTipoCompReem").Value= loRsAsoc.Fields("idtipocomp").Value
									loRsReemp.Fields("IdbCompReem").Value 	= loRsAsoc.Fields("idb").Value
									loRsReemp.Fields("IdMovReem").Value 	= loRsAsoc.Fields("idnota").Value
									loRsReemp.Fields("FhReem").Value 		= loRsCab.Fields("FhImpContable").Value
									loRsAsoc.MoveNext
								EndDo
							EndIf
						Else
							loRsDoc.Filter 		= lcFiltro
							If loRsDoc.RecordCount > 0
								loRsDoc.MoveFirst 
								DO while Not loRsDoc.EOF
									loRsReemp.AddNew
									loRsReemp.Fields("IdNro").value			= lnIdNro + i 
									loRsReemp.Fields("IdTipoCompReem").Value= loRsDoc.Fields("idtipocompdoc").Value
									loRsReemp.Fields("IdbCompReem").Value 	= loRsDoc.Fields("idbdoc").Value
									loRsReemp.Fields("IdMovReem").Value 	= loRsDoc.Fields("idmovdoc").Value
									loRsReemp.Fields("FhReem").Value 		= loRsCab.Fields("FhImpContable").Value
									loRsDoc.MoveNext
								EndDo
							EndIf
							loRsDoc.Filter 		= ""
						EndIf
					EndIf
					i = i + 1 
				EndIf
				loRsCab.MoveNext 
				loRsCabTot.MoveNext 
			EndDo
		EndIf
		
		If loRsReemp.RecordCount > 0
			lcTablas = "CtaCte,CtaCteReemp"
		Else
			lcTablas = "CtaCte"
		Endif

		loRsCab 	= null
		loRsCabTot 	= null
		loRsCtaCte 	= null
		loRsDoc		= null
		loRsAsoc	= null
		loRsReemp	= null
		lcXmlCtaCte	= null
		loCtaCte	= null
		
		
		Return Iif(This.IsOk, This.Res.Save(lcTablas), null) 
	
	EndFunc	
	*===================================================================

	*===================================================================
	Function TieneProformaAsociada()
	*===================================================================
		Local loRsDoc	 	as ADODB.recordset
		Local lnCantAsoc, lcResultado
		
		loRsDoc = This.Res.GetRs("NotaDoc")
		If This.IsOk
			lnCantAsoc = loRsDoc.RecordCount 
			DO case
				Case lnCantAsoc = 0
					lcResultado = "N"
				Case lnCantAsoc = 1
					If loRsDoc.Fields("IdTipoCompDoc").Value  == TIPOCOMPNOTAS_PF
						lcResultado = "S"
					Else
						lcResultado = "N"
					EndIf
				Case lnCantAsoc > 1
					lcResultado = "S"
			EndCase
		EndIf
		loRsDoc = Null
		Return Iif(This.IsOk, lcResultado, Null)
	EndFunc

	*===================================================================
	Function ObtenerOpcionIRA()
	*===================================================================
		Local loRsCab as ADODB.recordset, loRsDoc as ADODB.recordset
		Local lnCantAsoc, lcResultado
		Local lcFiltro 

		lcFiltro = ""
		loRsCab  = This.Res.GetRs(This.NomTabla)

		If This.IsOk and loRsCab.RecordCount > 0 
			lcFiltro = "IdTipoComp = " + Rtrim(Str(loRsCab.Fields("IdTipoComp").Value))
			lcFiltro = lcFiltro + " And Idb = " + Rtrim(Str(loRsCab.Fields("Idb").Value))
			lcFiltro = lcFiltro + " And IdNota = " + Rtrim(Str(loRsCab.Fields("IdNota").Value))
		EndIf

		If This.IsOk
			loRsDoc = This.Res.GetRs("NotaDoc")
			loRsDoc.Filter = lcFiltro 
			lnCantAsoc = loRsDoc.RecordCount 
			DO case
				Case lnCantAsoc = 0
					lcResultado = "I"
				Case lnCantAsoc = 1
						loRsDoc.MoveFirst 
						If loRsDoc.Fields("IdTipoCompDoc").Value = TIPOCOMP_DEVDECOM then 
							lcResultado = "I" 
						Else
							lcResultado = "A" 
						EndIf 
			EndCase

			loRsDoc.Filter = ""
			
			If This.Res.IsTable("NotaPFAsoc")
				With This.Res.GetRS("NotaPFAsoc")
					If .Recordcount > 0
						lcResultado = lcResultado + "R"
					EndIf
				EndWith
			EndIf
			
		EndIf
		
		lcFiltro 	= "" 
		loRsCab 	= Null
		loRsDoc 	= Null 

		Return Iif(This.IsOk, lcResultado, Null)
	EndFunc

	*===================================================================	
	Function AgregarMotivoCom(lcTipoMotivo)
	*===================================================================
		Local loRs as ADODB.Recordset 
		Local lnIdMotivoCom 
	
		With This.CrearNuevaEnt("MotivosCom")
			lnIdMotivoCom = Int(Val(.TraerxTipo(lcTipoMotivo)))
			If Not .IsOk
				This.Err.SetFrom( .err, .err.value )
			EndIf
		EndWith
		
		If This.IsOk
			loRs = This.Res.GetRs("NotaMotivo")
			This.AgregarRegistro( loRS )
			loRs.Fields("IdMotivoCom").Value = lnIdMotivoCom
		EndIf
		
		loRs = Null
		
		Return This.IsOk
	EndFunc

	* Agregado por Diego Piña el 15/05/2008
	* Motivo: Bucar el primer SS del BP asociado a la nota ordenados de manera ascendente.
	* --------------------	
	*===================================================================	
	Function TraerSSBP(lnIdb, lnIdMov) 
	*===================================================================
		LOCAL lcSS 
		LOCAL loSSBP

		lcSS  = 0
		loSSBP = this.global.getresource()
		
		WITH This.CrearNuevaEnt("FACProvArti", loSSBP)
			If .IsOk
				.LeerN(16, lnIdb, lnIdMov)
				IF .IsOk
					IF NOT ISNULL(loSSBP)
						WITH loSSBP.GetRs("FACProvArti")				
							IF .RecordCount > 0
								.Sort = "SS ASC"
								.MoveFirst()
								lcSS = .fields("SS").value
							ENDIF
						ENDWITH
					ENDIF
				ELSE
					this.Err.SetFrom( .err, .err.value )
				ENDIF		
			ENDIF
		EndWith	
		
		loSSBP = null
		
		Return Iif(This.isok, lcSS, Null)
	EndFunc

	* 15/05/2006 - Agregado por Daniel Lacunza 
	* Acá se trae la descripción del motivo contable seleccionado.
	Function TraerMotivoCom(lcTipoMotivo) 
	*===================================================================
		Local lnIdMotivoCom 
	
		With This.CrearNuevaEnt("MotivosCom")
			
			lnIdMotivoCom = Int(Val(.TraerxTipo(lcTipoMotivo)))
			If Not .IsOk
				This.Err.SetFrom( .err, .err.value )
			EndIf
		EndWith

		Return Iif(This.isok, lnIdMotivoCom, Null)
	EndFunc


	*===================================================================	
	Function AgregarDocAsoc(lnIdTipoComp, lnIdb, lnIdMov, lnIdCuota)
	*===================================================================
		Local loRs as ADODB.Recordset 

		If This.IsOk
			loRs = This.Res.GetRs("NotaDoc")
			This.AgregarRegistro(loRs)
			loRs.Fields("IdTipoCompDoc").Value = lnIdTipoComp
			loRs.Fields("IdbDoc").Value = lnIdb
			loRs.Fields("IdMovDoc").Value = lnIdMov
			loRs.Fields("IdCuotaDoc").Value = lnIdCuota
		EndIf
		
		loRs = Null
		
		Return This.IsOk
	EndFunc

	*===================================================================
	Function ObtenerMotivoCom(lnIdEmpresa, lnIdRegion, lcClaveSistemas, lnIdTipoCompDet, lnIdMotivo, lnIdCuenta, lnIdSubCuenta, lnIdbImpContable)
	*===================================================================
		Local lcXmlMotivos

		Create Cursor Motivos(IdCuenta I, IdSubCuenta I, IdMotivo I, Idb I)

		If This.isok
			lcXmlMotivos = This.InvocarOtraApp( , "MNO", "MotivoCom", "ListarxTipoSis", lnIdEmpresa, lnIdRegion, lcClaveSistemas, lnIdTipoCompDet)
		Endif

		If This.isok
			With This.Global.GetResource()
				.DefaultTableType = "C"
				.Load(lcXmlMotivos)
			Endwith
		Endif

		If This.isok
			Select Motivos
			If Reccount() > 0
				lnIdMotivo 		= Motivos.IdMotivo
				lnIdCuenta 		= Motivos.IdCuenta
				lnIdSubCuenta 	= Motivos.IdSubCuenta
				lnIdbImpContable= Motivos.Idb
			Else
				This.err.setnew( 234 , "No se puede obtener el Motivo Contable para la Empresa " +  Alltrim(Str(lnIdEmpresa)) + ;
								" Región " + Alltrim(Str(lnIdRegion)) + ;
								" Clave Sistemas " + lcClaveSistemas)
			Endif
		Endif

		If Used("Motivos")
			Use In Motivos
		Endif

		lcXmlMotivos = Null

		Return Iif(This.isok, '', Null)
	Endfunc


*!*		*===================================================================
*!*		Function BuscarIdMaterializacion(lnIdTipoCompDet, lnIdempresa, lcDtoAsociado) 
*!*		*===================================================================
*!*			Do Case
*!*				Case lnIdTipoCompDet = TIPOCOMPDET_NOTAS_PF_NDM
*!*					lnMaterializacion 	= This.BuscarIdMaterializacionMNO(lnidempresa, lnIdTipoCompDet)
*!*				Case lnIdTipoCompDet = TIPOCOMPDET_NOTAS_PF_NDOC
*!*					lnMaterializacion 	= This.BuscarIdMaterializacionCOM(lcDtoAsociado)
*!*				Case lnIdTipoCompDet = TIPOCOMPDET_NOTAS_PF_NDBP
*!*					lnMaterializacion 	= This.BuscarIdMaterializacionMNO(lnidempresa, lnIdTipoCompDet)
*!*				Case lnIdTipoCompDet = TIPOCOMPDET_NOTAS_PF_NDV
*!*					lnMaterializacion 	= ND_DAIH
*!*				Case lnIdTipoCompDet = TIPOCOMPDET_NOTAS_PF_NDON
*!*					lnMaterializacion 	= Int(Val(lcDtoAsociado))
*!*					If lnMaterializacion = 1 Or lnMaterializacion = 4 then
*!*						This.Err.SetNew( 218, 'No se espera este resultado del módulo de compras')
*!*					Else
*!*						lnMaterializacion 	= Int(Val(lcDtoAsociado)) - 1
*!*					EndIf
*!*				Case lnIdTipoCompDet = TIPOCOMPDET_NOTAS_PF_NDD
*!*					*!* Busco Materialización en MNO
*!*					lnMaterializacion 	= This.BuscarIdMaterializacionMNO(lnidempresa, lnIdTipoCompDet)
*!*				Case lnIdTipoCompDet = TIPOCOMPDET_NOTAS_PF_NDC
*!*					*!* Busco Materialización en MNO
*!*					lnMaterializacion 	= This.BuscarIdMaterializacionMNO(lnidempresa, lnIdTipoCompDet)
*!*			EndCase
*!*			Return lnMaterializacion
*!*		EndFunc


	*===================================================================
	Function BuscarIdMaterializacionMNO(lnidempresa, lnTipoNota)
	*===================================================================
		Local lcIdMaterializacion, lnIdMaterializacion

		lcIdMaterializacion = This.InvocarOtraAPP( , "MNO", "Empresa", "TraerMatTipoNota", lnidempresa, lnTipoNota)
		If This.IsOk
			lnIdMaterializacion = Int(Val(lcIdMaterializacion))
		Else
			This.Err.SetNew( 220, "No se pudo obtener el tipo de materialización" )
		Endif

		Return Iif(This.IsOk, lnIdMaterializacion, Null)
	Endfunc

	*===================================================================
	Function BuscarIdMaterializacionCOM(lcDtoAsociado)
	*===================================================================
		Local lnIdMaterializacion, loRes

		loRes = This.Global.GetResource()
		This.InvocarOtraAPP( loRes, "COM", "Descuento", "Leer", lcDtoAsociado )
		If This.IsOk
			With loRes.GetRs("Descuento")
				If .RecordCount > 0
					lnIdMaterializacion = .Fields("IdMaterializa").Value
					If lnIdMaterializacion = 1 Or lnIdMaterializacion = 4 then
						This.Err.SetNew( 218, 'No se espera este resultado del módulo de compras')
					Else
						lnIdMaterializacion = lnIdMaterializacion - 1
					EndIf
				Else
					This.Err.SetNew( 221, "No se pudo obtener el tipo de materialización" )
				Endif
			Endwith
		Endif
		loRes = Null

		Return Iif(This.IsOk, lnIdMaterializacion, Null)
	Endfunc



	*===================================================================
	Function ModificarEstadoDos(tnIdTipoComp,tnIdB,tnIdNota,tcEstado,tnIdTipoCompR,tnIdBR,IdNotaR,tcTS)
	*===================================================================
		Return This.procejecutar( "ModificarEstadoDOS",tnIdTipoComp,tnIdB,tnIdNota,tcEstado,tnIdTipoCompR,tnIdBR,IdNotaR,tcTS)
	Endfunc

	*===================================================================
	Function ModificarEstado(lnidtipocomp,lnidb,lnidnota,lcEstado,lcts)
	*===================================================================
		Return This.procejecutar( "ModificarEstado", lnidtipocomp,lnidb,lnidnota,lcEstado,lcts)
	Endfunc

	
	*===================================================================
	Function i_ModificarFhVto(lnTipoComp, lnIdb, lnIdMovComp, ldFhVto)
		* Actualiza la fecha de vencimiento
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.ProcEjecutar("ModificarFhVto",lnTipoComp, lnIdb, lnIdMovComp, ldFhVto)
		Return Iif( This.IsOk, '', Null )	
	Endfunc


	*===================================================================	
	Function i_ListarXComp(lcTipoCompDet,lnNro1,lnNro2,lnEmpresa,lnRegion)
		* Devuelve una lista XML de registros de la entidad
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXComp",lcTipoCompDet,lnNro1,lnNro2,lnEmpresa,lnRegion)
			Return This.Res.Save()
		EndIf 
		Return Iif(This.IsOk, '', Null)
	EndFunc

	*===================================================================
	Function i_ListarXCC(lnCC,lfDesdeCC,lfHastaCC,lnEmpresa,lnRegion,lnIdTipoComp, lnidtipocomp2)
		* Devuelve una lista XML de registros de la entidad
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXCC",lnCC,lfDesdeCC,lfHastaCC,lnEmpresa,lnRegion,lnIdTipoComp, lnidtipocomp2)
			Return This.Res.Save()
		EndIf 
		Return Iif(This.IsOk, '', Null)
	EndFunc
	*===================================================================
	Function i_ListarXFechaGen(lfDesdeGen,lfHastaGen,lnEmpresa,lnRegion,lnIdTipoComp,lnIdTipoComp2)
		* Devuelve una lista XML de registros de la entidad
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXFechaGen",lfDesdeGen,lfHastaGen,lnEmpresa,lnRegion,lnIdTipoComp,lnIdTipoComp2)
			Return This.Res.Save()
		EndIf 
		Return Iif(This.IsOk, '', Null)
	EndFunc
	*===================================================================
	Function i_ListarXProvDivFhGen(lnProveedor,lnDivision,lfDesdeProv,lfHastaProv,lnEmpresa,lnRegion,lnIdTipoComp, lnidtipocomp2)
		* Devuelve una lista XML de registros de la entidad
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXProvDivFhGen",lnProveedor,lnDivision,lfDesdeProv,lfHastaProv,lnEmpresa,lnRegion,lnIdTipoComp, lnidtipocomp2)
			Return This.Res.Save()
		EndIf 
		Return Iif(This.IsOk, '', Null)
	EndFunc
	*===================================================================
	Function i_ListarXScanning(lnScanning1, lnScanning2, lnScanning3 , lnEmpresa, lnRegion)
		* Devuelve una lista XML de registros de la entidad
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarXScanning",lnScanning1, lnScanning2, lnScanning3 , lnEmpresa, lnRegion)
			Return This.Res.Save()
		EndIf 
		Return Iif(This.IsOk, '', Null)
	EndFunc
	*===================================================================
	Function i_ListarxEmpProv(lnEmpresa, lnRegion, lnIdb, lnProveedor, lnDivision, lnIdTipoCompDet)
		* Devuelve una lista XML de registros de la entidad
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarxEmpProv",lnEmpresa, lnRegion, lnIdb, lnProveedor, lnDivision, lnIdTipoCompDet)
			Return This.Res.Save()
		EndIf 
		Return Iif(This.IsOk, '', Null)
	EndFunc
	*===================================================================
	Function i_RPTListar_eBuy(lnIdTipoComp, lnIdb, lnIdNota)
	* Para Reportes, retorna un xml
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListar("RPTListar_eBuy", lnIdTipoComp, lnIdb, lnIdNota)
			Return This.Res.Save()
		EndIf
		Return .Null.
	EndFunc
	
	
	
	*===================================================================
	Function i_RPTListar(lnIdEmpresa,lnIdRegion,lnIdb,lnIdTipoComp,;
							lnNroNotaDesde,lnNroNotaHasta,lnNroPrefDesde,;
							ldFhGeneracionDesde,ldFhGeneracionHasta,;
							lxNotas,lxTagNotas,lcEstado, lnIdNota,;
							lnidTCompDetPF, lcRespondableNota,lcTipoImp)
	* Para Reportes, retorna un xml
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcXmlNotas, lcNotasStruct, loResNotas

		If This.ProcListarEx("RPTListar", lnIdEmpresa,lnIdRegion,lnIdb,lnIdTipoComp,;
						lnNroNotaDesde,lnNroNotaHasta,lnNroPrefDesde,;
						ldFhGeneracionDesde,ldFhGeneracionHasta,;
						lxNotas,lxTagNotas,lcEstado, lnIdNota,lnidTCompDetPF,;
						lcRespondableNota,lcTipoImp)

			lcXmlNotas = This.Res.Save()
			
			lcNotasStruct = "IdTipoComp I, Idb I, IdNota I, NroComprobante c(30), "+;
				"Scanning c(30), IdEmpresa I, IdRegion I, IdTipoCompDet I, "+;
				"TipoComp c(30), TipoCompDet c(30), NroNota I, FhGeneracion D, "+;
				"TipoCompR C(50), CC C(50), NroCai N(18), FhVtoCai D, "+;
				"Motivo C(50), IdCuenta I, Cuenta C(30), DNRP C(20), "+;
				"NroCompAsoc C(30), TCDetAsoc C(30), FhVigencia D, Descrip C(254),"+;
				"MotContable C(60), CuentaObjeto C(20), DescCuenta C(50), "+;
				"IdbAsoc I, FhIniAct D, NroAsoc c(20)"

			If Used ("Notas")
				Use in "Notas"
			EndIf
										
			loResNotas = This.Global.GetResource()
			With loResNotas
				.SetTableDef( 0, , ,"Notas", lcNotasStruct)
				.defaulttabletype = 'C'
				.ReqFormats = 'TS.ATT'
				.Load(lcXmlNotas, .F., 'NotaCreDeb')
				If Not loResNotas.IsOk
					This.Err.SetFrom(.Err, .Err.Value )
					Return .Null.
				Endif
			Endwith

			loResNotas = null

			If Used ("CodigoBarras")
				Use in "CodigoBarras"
			EndIf
			
			If This.ArmarCodigoBarras (lnIdEmpresa,lnIdRegion,"Notas")
					This.Res.AddCursor ("CodigoBarras", "CodigoBarras")
					Return This.Res.Save()
			EndIf
		EndIf
		Return .Null.
	EndFunc
	*===================================================================	
	Function i_Anular( tnIdB, tnIdNota, tnIdTipoComp, tcTS )
		* Anula la nota seleccionada
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.ProcEjecutar( "Anular", tnIdB, tnIdNota, tnIdTipoComp, tcTS )
		Return Iif(This.IsOk, '', Null)
	EndFunc
	*===================================================================	
	Function i_ListarxNroAsoc(tnIdEmpresa, tnIdRegion, tnIdTipoDoc1, tnIdTipoDoc2, tnIdTipoComp, tnIdTipoCompExt, tnNroCompExt, tdDesdeGen, tdHastaGen)
		* Devuelve una lista XML de registros de la entidad
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarxNroAsoc", tnIdEmpresa, tnIdRegion, tnIdTipoDoc1, tnIdTipoDoc2, tnIdTipoComp, tnIdTipoCompExt, tnNroCompExt, tdDesdeGen, tdHastaGen)
			Return This.Res.Save()
		EndIf 
		Return Iif(This.IsOk, '', Null)
	EndFunc
	*===================================================================	
	Function i_RPTListarPreimp(lnIdEmpresa,lnIdRegion,lcLetra)
	* Para Reportes, retorna un xml
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("RPTListarPreimp",lnIdEmpresa,lnIdRegion,lcLetra)
			Return This.Res.Save()
		EndIf
		Return .Null.
	EndFunc
	
	*===================================================================
	Function ArmarCodigoBarras (lnIdEmpresa,lnIdRegion,lcCursor)
	*!*------------------------------------------------------------------------------------
	*!* Arma el Codigo de Barras necesario para los comprobantes legales AFIP - RG N° 1702 
	
	*04/06/2013 ERS 2774  Leonardo Ranieli, Baufest Declaración de Variables: lcCodigoi2of5
	*!*------------------------------------------------------------------------------------
	Local lcCuitEmpresa, lnIdTipoComp, lnIdTipoCompDet, lnIdb, lnIdNota, lnPrefijo, lnNroCai, ldFechaVtoCai, ;
				lnDigitoVerif, lcCodigoBarras, loResEmpresa, lnTipoCompAfip, lcCodigoI2of5, lcCodigoi2of5
	
		Create Cursor CodigoBarras (IdTipoComp I, Idb I, IdNota I, CharCodigo C(40))
		
		loResEmpresa = This.Global.GetResource()
		This.InvocarOtraAPP( loResEmpresa, "MNL", "Empresa", "LeerRptAd", lnIdEmpresa, lnIdRegion )
	
		
		*!* Datos de la Empresa
		If This.IsOk	
			With loResEmpresa.getrs("Empresa")
				If .RecordCount > 0 
					lcCuitEmpresa = Alltrim(.Fields("Cuit").Value)
				Else
					This.Err.SetNew( 1,"No se encuentra el Cuit de la Empresa")
				EndIf			
			EndWith
		Else
			This.Err.SetNew( ,"Error al Obtener Cuit de la Empresa")
		EndIf

		If This.IsOk
			Select &lcCursor
			Go top
			Scan 
				lnIdTipoComp = &lcCursor..IdTipoComp
				lnIdTipoCompDet = &lcCursor..IdTipoCompDet

				If Not Empty(lnIdTipoComp) and Not Empty(lnIdTipoCompDet)
					*!* TipoComp Según la AFIP RG 1702
					With This.CrearNuevaEnt("AFIPrg1702")
						lnTipoCompAfip = .LeerTipoComp(lnIdTipoComp, lnIdTipoCompDet)
						If Not .IsOk
							This.Err.SetFrom( .Err, .Err.Value)
						Endif
					EndWith

					*!*Modificación: Cambio cantidad cífras lnPrefijo de 4 a 5. Damián Agasi - 09/06/2021					
					If This.IsOk
						lnIdb = &lcCursor..Idb 
						lnIdNota = &lcCursor..IdNota
						lnPrefijo = Val(Left(&lcCursor..NroComprobante,5))
						lnNroCai = &lcCursor..NroCai
						ldFechaVtoCai = &lcCursor..FhVtoCai
						lcCodigoBarras = Strtran(lcCuitEmpresa,'-','') + Padl(Alltrim(lnTipoCompAfip),2,'0') + ;
								Padl(Alltrim(Str(lnPrefijo)),5,'0') + ;
								Padl(Alltrim(Str(lnNroCai,14)),14,'0') + ;
								Padl(Alltrim(Str(Year(ldFechaVtoCai))),4,'0') + ;
								Padl(Alltrim(Str(Month(ldFechaVtoCai))),2,'0') + ;
								Padl(Alltrim(Str(Day(ldFechaVtoCai))),2,'0')

						With This.CrearNuevaEnt("AFIPrg1702")						
							lnDigitoVerif 	= .CalcularDigitoVerificador(lcCodigoBarras)
						
							lcCodigoBarras 	= lcCodigoBarras + Alltrim(Str(lnDigitoVerif))

							lcCodigoI2of5	= .ConvertirInterleaved2of5(lcCodigoBarras)
													
						EndWith						
								
						Append Blank in CodigoBarras
						Replace IdTipoComp 	With lnIdTipoComp, ;
								Idb			With lnIdb, ;
								IdNota		With lnIdNota, ;
								CharCodigo	With lcCodigoI2of5 In CodigoBarras
					EndIf
				EndIf	
			EndScan
			
			loResEmpresa = null

		EndIf
		
		If This.IsOk 
			Return .T.
		Else 
			Return .F.
		EndIf
	EndFunc
	**===================================================================
	Function i_ActualizarCopias(lcXml,lcTag)	
		If This.ProcEjecutar("ActualizarCopias",lcXml,lcTag)
			Return ""
		EndIf
		Return .Null.
	EndFunc
	*===================================================================
	
	*===================================================================
	Function CrearCursorSAPInsertar() 
		Return this.i_CrearCursorSAPInsertar() 
	EndFunc
	*===================================================================

	*===========================================================
	Function i_CrearCursorSAPInsertar() 
		*===========================================================
		* Crea el cursor para Insertar 
		Local loRes, lcXml 

		*!* Modificado 20/09/2006 Log de errores de proceso
		*!* Se agrego el campo NumeroSAP
		
		*-- Modificado 05-01-2007 Cambiar los campos fecha (T) por character C(19) por inversion de fechas - Gabriel Gonzalez -
		Create Cursor CurNotasInsertar( ; 
			IdTipoComp 		I,; 
			Idb 			I,; 
			IdNota 			I,; 
			TipoNota 		I,; 
			IdEmpresa 		I,; 
			IdRegion 		I,; 
			IdTipoCompDet 	I,; 
			Prefijo 		I,; 
			NroNota 		I,; 
			FhGeneracion 	C(19),; 
			Responsable 	C(50),; 
			FhVigencia 		C(19),; 
			FhImpContable 	C(19),; 
			Idp 			I,; 
			Division 		I,; 
			FhComprobante 	C(19),; 
			FhVtoCai 		T Null,; 
			Estado 			C(1),; 
			IdMonedaComp 	I Null,; 
			ValorConv 		Y Null,; 
			IdTipoCompR 	I Null,; 
			IdbR 			I Null,; 
			IdNotaR 		I Null,; 
			IdbImpContable 	I Null,; 
			IdMotivo 		I Null,; 
			IdCuenta		I Null,; 
			IdSubCuenta 	I Null,; 
			Descrip 		C(254) Null,; 
			NroCai 			N(18,0) Null,; 
			Emision 		C(1) Null,; 
			DtoAsociado 	C(5) Null,; 
			TipoMotivo 		C(1) Null,;
			NumeroSAP 		C(18);  
			)
		
*!*			Create Cursor CurNotasInsertar( ; 
*!*				IdTipoComp I,; 
*!*				Idb I,; 
*!*				IdNota I,; 
*!*				TipoNota I,; 
*!*				IdEmpresa I,; 
*!*				IdRegion I,; 
*!*				IdTipoCompDet I,; 
*!*				Prefijo I,; 
*!*				NroNota I,; 
*!*				FhGeneracion T,; 
*!*				Responsable C(50),; 
*!*				FhVigencia T,; 
*!*				FhImpContable T,; 
*!*				Idp I,; 
*!*				Division I,; 
*!*				FhComprobante T,; 
*!*				FhVtoCai T Null,; 
*!*				Estado C(1),; 
*!*				IdMonedaComp I Null,; 
*!*				ValorConv Y Null,; 
*!*				IdTipoCompR I Null,; 
*!*				IdbR I Null,; 
*!*				IdNotaR I Null,; 
*!*				IdbImpContable I Null,; 
*!*				IdMotivo I Null,; 
*!*				IdCuenta I Null,; 
*!*				IdSubCuenta I Null,; 
*!*				Descrip C(254) Null,; 
*!*				NroCai N(18,0) Null,; 
*!*				Emision C(1) Null,; 
*!*				DtoAsociado C(5) Null,; 
*!*				TipoMotivo C(1) Null,;
*!*				NumeroSAP C(18);  
*!*				)

		loRes = This.Global.GetResource()
		loRes.SetReqFormats("DS.ADO")
 		loRes.AddCursor ("CurNotasInsertar", "NotaInsertar") 

		lcXml = loRes.Save()

		Use In CurNotasInsertar 

		loRes = Null 
		
		Return lcXml 
	EndFunc 

	*===================================================================
	Function SAPInsertar(lcXml, lcOrigen) 
	*===================================================================
		*- Inserto Notas de la Interfaz de SAP 

		Local loRs As adodb.recordset

		Local lcRet

		lcRet = Null

		This.NomTabla = 'NotaInsertar' 

		*-- prepara datos y subentidades
*!*			If This.XmlToRes( lcXml)
		If This.IsOk 
			This.XmlToRes( lcXml) 
		EndIf 
*!*				This.PrepararSubEnt()
*!*			EndIf 

		*-- revalida
		If This.IsOk 
			This.Revalidar( beTipoValInse)
		EndIf 

		If This.IsOk 
			loRs = This.Res.GetRs(This.NomTabla) 
		EndIf 

		*-- realiza la accion
*!*			If This.IsOk
		If This.IsOk And loRs.RecordCount > 0
			loRs.MoveFirst
			Do While Not loRs.Eof
				*!* Modificado 21/09/2006 Log de errores de proceso
				lcRet = This.ProcInsertar() 
				If Not This.IsOk
					DO Case
						Case This.err.value = 2 && Numeración Legal nula
							*This.err.Reset
							This.Err.SetFrom( This.Err, This.Err.Value )
							With This.CrearNuevaEnt('SAPCtaCte') 
								.CargarErrorLogProceso(loRs.Fields("NumeroSAP").Value, ;
														"Numeración Legal nula", "D", lcOrigen,null,null,null,null,41) 
								If Not .IsOk
									This.Err.SetFrom( .Err )
									Exit
								Endif
							EndWith			
						Case This.err.value = 3 && No se pudo obtener la Numeración Legal
							*This.err.Reset
							This.Err.SetFrom( This.Err, This.Err.Value )							
							With This.CrearNuevaEnt('SAPCtaCte') 
								.CargarErrorLogProceso(loRs.Fields("NumeroSAP").Value, ;
														"No se pudo obtener la Numeración Legal", "D", lcOrigen,null,null,null,null,42) 
								If Not .IsOk
									This.Err.SetFrom( .Err )
									Exit
								Endif
							EndWith
						Otherwise 
							This.Err.SetFrom( This.Err, This.Err.Value )						
							With This.CrearNuevaEnt('SAPCtaCte') 
								.CargarErrorLogProceso(loRs.Fields("NumeroSAP").Value, ;
														"Función = BizNota.SAPInsertar \ " + This.err.Msg, ;
														 "T", lcOrigen,null,null,null,null,3) 
								If Not .IsOk
									This.Err.SetFrom( .Err )
									Exit
								Endif
							EndWith
							Exit
					EndCase 
				EndIf
				loRs.MoveNext
			Enddo

*!*				*-- itera invocando al mismo método en las Subentidades 
*!*				If This.IsOk and This.SubEntCount > 0
*!*					For Each loSubEnt In This.SubEnt
*!*						loSubEnt.Insertar()
*!*						If Not loSubEnt.IsOk
*!*							This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
*!*							Exit
*!*						EndIf
*!*					Next
*!*				EndIf
		EndIf 
		
		loRs = null 

*!*			Return lcRet
		Return Iif(This.IsOk, lcRet, Null) 
	EndFunc 

	*===================================================================
	Function CrearCursorSAPModificar() 
		Return this.i_CrearCursorSAPModificar() 
	EndFunc
	*===================================================================

	*===================================================================
	Function i_CrearCursorSAPModificar() 
	*===================================================================
		* Crea el cursor para Modificar 
		Local loRes, lcXml 

		*!* Modificado 20/09/2006 Log de errores de proceso
		*!* Se agrego el campo NumeroSAP
*!*			Create Cursor CurNotasModificar( ; 
*!*				IdTipoComp I,; 
*!*				Idb I,; 
*!*				IdNota I,; 
*!*				Prefijo I,; 
*!*				NroNota I,; 
*!*				FhGeneracion T,; 
*!*				FhImpContable T,; 
*!*				FhVigencia T,; 
*!*				NumeroSAP C(18);  
*!*				)

*-- 10/11/06 Gabriel
		Create Cursor CurNotasModificar( ; 
					IdTipoComp 	I,; 
					Idb 		I,; 
					IdNota 		I,; 
					Prefijo 	I,; 
					NroNota 	I,; 
					FhGeneracion C(10),; 
					FhImpContable C(10),; 
					FhVigencia 	  C(10),; 
					NumeroSAP C(18);  
					)

		loRes = This.Global.GetResource()
		loRes.SetReqFormats("DS.ADO")
 		loRes.AddCursor ("CurNotasModificar", "NotaModificar") 

		lcXml = loRes.Save()

		Use In CurNotasModificar 

		loRes = Null 
		
		Return lcXml 
	EndFunc 

	*===================================================================
	Function SAPModificar(lcXml, lcOrigen) 
	*===================================================================
		*- Modifico Notas de la Interfaz de SAP 

		Local loRs As adodb.recordset

		Local lcRet

		lcRet = Null

		This.NomTabla = 'NotaModificar' 

		*-- prepara datos y subentidades
*!*			If This.XmlToRes( lcXml)
		If This.IsOk 
			This.XmlToRes( lcXml) 
		EndIf 
*!*				This.PrepararSubEnt()
*!*			EndIf 

		*-- revalida
		If This.IsOk 
			This.Revalidar( beTipoValInse)
		EndIf 

		If This.IsOk 
			loRs = This.Res.GetRs(This.NomTabla) 
		EndIf 

		*-- realiza la accion
*!*			If This.IsOk
		If This.IsOk And loRs.RecordCount > 0
			loRs.MoveFirst
			Do While Not loRs.Eof
				* lcRet = This.ProcModificar() 
				lcRet =	This.ProcEjecutarRet("SAPModificar", loRs.Fields("IdTipoComp").Value,; 
																loRs.Fields("Idb").Value,; 
																loRs.Fields("IdNota").Value,; 
																loRs.Fields("Prefijo").Value,; 
																loRs.Fields("NroNota").Value,; 
																loRs.Fields("FhGeneracion").Value,; 
																loRs.Fields("FhImpContable").Value,; 
																loRs.Fields("FhVigencia").Value; 
																) 
				* loRsCab.Fields("MontoPendiente").Value && Nro. de parámetro 9. No es posible enviarlo, 
				* por lo que le pego el MontoOriginal, que es el mismo valor 
				If Not This.IsOk
					*!* Modificado 22/09/2006 Log de errores de proceso
					If This.err.value = 2 && Registro Inexistente
						*This.err.Reset
						This.Err.SetFrom( This.Err, This.Err.value)
						With This.CrearNuevaEnt('SAPCtaCte') 
							.CargarErrorLogProceso(loRs.Fields("NumeroSAP").Value, ;
													"Registro Inexistente para Modificar en FACdNotaCreditoDebito", ;
													 "D", lcOrigen,null,loRs.Fields("IdTipoComp").Value,;
													 loRs.Fields("Idb").Value,loRs.Fields("IdNota").Value,43) 
							If Not .IsOk
								This.Err.SetFrom( .Err )
								Exit
							Endif
						EndWith
					Else 
						This.Err.SetFrom( This.Err, This.Err.value)
						With This.CrearNuevaEnt('SAPCtaCte') 
							.CargarErrorLogProceso(loRs.Fields("NumeroSAP").Value, ;
													"Función = BizNota.SAPModificar \ " + This.err.Msg, ;
													 "T", lcOrigen,null,null,null,null,3) 
							If Not .IsOk
								This.Err.SetFrom( .Err )
								Exit
							Endif
						EndWith
						Exit
					EndIf				
				Endif
				loRs.MoveNext
			Enddo

*!*				*-- itera invocando al mismo método en las Subentidades 
*!*				If This.IsOk and This.SubEntCount > 0
*!*					For Each loSubEnt In This.SubEnt
*!*						loSubEnt.Insertar()
*!*						If Not loSubEnt.IsOk
*!*							This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
*!*							Exit
*!*						EndIf
*!*					Next
*!*				EndIf
		EndIf 
		
		loRs = null 

*!*			Return lcRet
		Return Iif(This.IsOk, lcRet, Null) 
	EndFunc 

	**===================================================================
	Function i_AnularNota(tnIdb, tnIdNota, tnIdTipoComp, tdFhImpContable, tcTs, tnTipoNota)

		If This.IsOK
			This.i_Anular(tnIdb, tnIdNota, tnIdTipoComp, tcTs)
		Endif

		If This.IsOK
*!*			Modificacion: 24/06/2009-Alejandra Ruiz(Accenture)-El asiento se debe marcar como anulado se realiza en la BizFacProv.
*!*				*!*	Elimino el Asiento de la Nota 
*!*				If This.IsOK
*!*					WITH This.CrearNuevaEnt("ASCAsientosap")
*!*						.BorrarxIdbFechaIdMov('FAC', tnIdb, tdFhImpContable, tnTipoNota, tnIdNota)
*!*						If Not .IsOk
*!*							This.Err.SetFrom( .err, .err.value )
*!*						EndIf
*!*					EndWith
*!*				Endif

					
			*!*	Elimino de la Cta Cte
			If This.IsOK
				WITH This.CrearNuevaEnt("CtaCte")
					.EliminarCtaActual(tnIdTipoComp, tnIdb, tnIdNota)
					If Not .IsOk
						This.Err.SetFrom( .err, .err.value )
					EndIf
				EndWith
			Endif
			Return ""
		EndIf
		Return .Null.
	EndFunc
	*===================================================================
	Function InsertarCompTotalxSS()
	* Diego Piña - 10/09/08 - Proceso automático de prorrateo de Total por SS
	*-------------------------------------------------------------------
	
		This.PrepararSubEnt()

		IF This.IsOk
			With This.SubEnt[1] && Total
				.InsertarCompTotalxSS()
				If Not .IsOk
					This.Err.SetFrom(.Err, .Err.Value )
				EndIf
			ENDWITH
		ENDIF
		
		Return This.IsOk 
	EndFunc
	*===================================================================
	**29/10/08: SCJ:  Lista Notas relacionadas al BP buscandolo por la secuencia.
	Function i_ListarxSecuencia(tnIdTipoComp,tnIdb,tnIdMov)
		* Devuelve una lista XML de registros de la entidad
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarxSecuencia",tnIdTipoComp,tnIdb,tnIdMov)
			Return This.Res.Save()
		EndIf 
		Return Iif(This.IsOk, '', Null)
	EndFunc
	
	*===================================================================
	Function i_ObtenerCeco(idb)
	**Creado: Jhon Valer 27/005/2020
	**Jhon Valer - 33471 - 27/05/2020 - se agrega CECO
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	 	Set Step On 
		Local lcRetorno

		lcRetorno = This.ProcEjecutarRet('ObtenerCeco',idb)
		
		Return Iif(This.IsOk, lcRetorno, Null)
	EndFunc
	*===================================================================
	Function i_ListarCuentasSAP(tcxml, tctag)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -	
	Set Step On
	
	** Jhon Valer - 29/05/2020 - apertura del asiento dependiendo si tiene o no idCuentta
			This.res.Reset
			This.res.ReqFormats = 'TS.ATT'
		If This.ProcListarEx("ListarCuentasSAP", tcxml, tctag)
			Return this.Res.save()
		EndIf
		Return Null
	EndFunc
	*===================================================================
	
	
	
EndDefine

**************************************************************************************
define class Nota as CWrapper olepublic
**************************************************************************************
	*===================================================================
	Function Leer(lcXmlErr,lcTerminal,lcReqFormats, lnIdTipoComp,lnIdb, lnIdMov)  
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Leer(lnIdTipoComp,lnIdb, lnIdMov);
			))
	EndFunc
	*===================================================================
	Function ModificarFhVto(lcXmlErr, lcTerminal, lcReqFormats, lnTipoComp, lnIdb, lnIdMovComp, ldFhVto)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ModificarFhVto(lnTipoComp, lnIdb, lnIdMovComp, ldFhVto);
			))
	EndFunc

	*===================================================================
	Function ListarXComp(lcXmlErr,lcTerminal,lcReqFormats,lcTipoCompDet,lnNro1,lnNro2,lnEmpresa,lnRegion)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarXComp(lcTipoCompDet,lnNro1,lnNro2,lnEmpresa,lnRegion);
			))
	EndFunc
	*===================================================================
	Function ListarXCC(lcXmlErr,lcTerminal,lcReqFormats,lnCC,lfDesdeCC,lfHastaCC,lnEmpresa,lnRegion,lnIdTipoComp, lnidtipocomp2)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarXCC(lnCC,lfDesdeCC,lfHastaCC,lnEmpresa,lnRegion,lnIdTipoComp, lnidtipocomp2);
			))
	EndFunc
	*===================================================================
	Function ListarXFechaGen(lcXmlErr,lcTerminal,lcReqFormats,lfDesdeGen,lfHastaGen,lnEmpresa,lnRegion,lnIdTipoComp,lnIdTipoComp2)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarXFechaGen(lfDesdeGen,lfHastaGen,lnEmpresa,lnRegion,lnIdTipoComp,lnIdTipoComp2);
			))
	EndFunc
	*===================================================================
	Function ListarXProvDivFhGen(lcXmlErr,lcTerminal,lcReqFormats,lnProveedor,lnDivision,lfDesdeProv,lfHastaProv,lnEmpresa,lnRegion,lnIdTipoComp, lnidtipocomp2)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarXProvDivFhGen(lnProveedor,lnDivision,lfDesdeProv,lfHastaProv,lnEmpresa,lnRegion,lnIdTipoComp, lnidtipocomp2);
			))
	EndFunc
	*===================================================================
	Function ListarXScanning(lcXmlErr,lcTerminal,lcReqFormats,lnScanning1, lnScanning2, lnScanning3 , lnEmpresa, lnRegion)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarXScanning(lnScanning1, lnScanning2, lnScanning3 , lnEmpresa, lnRegion);
			))
	EndFunc
	*===================================================================
	Function ListarxEmpProv(lcXmlErr,lcTerminal,lcReqFormats,lnEmpresa, lnRegion, lnIdb, lnProveedor, lnDivision, lnIdTipoCompDet)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarxEmpProv(lnEmpresa, lnRegion, lnIdb, lnProveedor, lnDivision, lnIdTipoCompDet);
			))
	EndFunc
	*===================================================================
	Function RPTListar(lcXmlErr,lcTerminal,lcReqFormats,;
							lnIdEmpresa,lnIdRegion,lnIdb,lnIdTipoComp,;
							lnNroNotaDesde,lnNroNotaHasta,lnNroPrefDesde,;
							ldFhGeneracionDesde,ldFhGeneracionHasta,;
							lxNotas,lxTagNotas,lcEstado, lnIdNota,lnidTCompDetPF,;
							lcRespondableNota,lcTipoImp)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	*--Para Reportes
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListar(lnIdEmpresa,lnIdRegion,lnIdb,lnIdTipoComp,;
									lnNroNotaDesde,lnNroNotaHasta,lnNroPrefDesde,;
									ldFhGeneracionDesde,ldFhGeneracionHasta,;
									lxNotas,lxTagNotas,lcEstado,lnIdNota,lnidTCompDetPF,;
									lcRespondableNota,lcTipoImp);
			))
	EndFunc	
	*===================================================================
	Function RPTListar_eBuy(lcXmlErr,lcTerminal,lcReqFormats,;
							lnIdTipoComp, lnIdb, lnIdNota)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	*--Para Reportes
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListar_eBuy(lnIdTipoComp, lnIdb, lnIdNota);
			))
	EndFunc	
	*===================================================================
	Function Anular( lcXmlErr, lcTerminal, lcReqFormats, tnIdB, tnIdNota, tnIdTipoComp, tcTS )
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Anular(tnIdB, tnIdNota, tnIdTipoComp, tcTS);
			))
	EndFunc
	*===================================================================
	Function ListarxNroAsoc(lcXmlErr,lcTerminal,lcReqFormats, tnIdEmpresa, tnIdRegion, tnIdTipoDoc1, tnIdTipoDoc2, tnIdTipoComp, tnIdTipoCompExt, tnNroCompExt, tdDesdeGen, tdHastaGen )
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr							,;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null	,;
				This.BizEnt.i_ListarxNroAsoc( tnIdEmpresa, tnIdRegion		,;
				tnIdTipoDoc1, tnIdTipoDoc2, tnIdTipoComp, tnIdTipoCompExt	,;
				tnNroCompExt, tdDesdeGen, tdHastaGen )						;
			))
	EndFunc
	*===================================================================
	Function RPTListarPreimp(lcXmlErr,lcTerminal,lcReqFormats,lnIdEmpresa,lnIdRegion,lcLetra)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	*--Para Reportes
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarPreimp(lnIdEmpresa,lnIdRegion,lcLetra);
			))
	EndFunc	
	*===================================================================
	Function ActualizarCopias(lcXmlErr,lcTerminal,lcReqFormats,lcXml,lcTag)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	*--Para Reportes
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ActualizarCopias(lcXml,lcTag);
			))
	EndFunc	
	*===================================================================
	Function AnularNota(lcXmlErr,lcTerminal,lcReqFormats,lnIdb, lnIdNota, lnIdTipoComp, ldFhImpContable, lcTs, lnTipoNota)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_AnularNota(lnIdb, lnIdNota, lnIdTipoComp, ldFhImpContable, lcTs, lnTipoNota);
			))
	EndFunc
	*===================================================================
	Function InsertarCompTotalxSS(lcXmlErr,lcTerminal,lcReqFormats)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.InsertarCompTotalxSS();
			))
	EndFunc
	*===================================================================
	Function ListarxSecuencia(lcXmlErr,lcTerminal,lcReqFormats, tnIdTipoComp,tnIdb,tnIdMov)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr							,;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null	,;
				This.BizEnt.i_ListarxSecuencia(tnIdTipoComp,tnIdb,tnIdMov)))
	EndFunc	
	
	*===================================================================
*!*		* 25/06/2009 Ruiz Alejandra - Cambia el estado del asiento 
*!*		Function CambiarEstado(lcXmlErr,lcTerminal,lcReqFormats,tnIdb, tdFhImpContable, tnTipoNota, tnIdNota)
*!*		*===================================================================
*!*			Return This.RetornarResultado( @lcXmlErr, ;
*!*				Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
*!*					This.BizEnt.i_CambiarEstado(tnIdb, tdFhImpContable, tnTipoNota, tnIdNota);
*!*				))
*!*		ENDFUNC
	
	
EndDefine
