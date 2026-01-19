#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"


             
**************************************************************************************
define class bizsugajuste as CBizEntPpal
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = 'SugAjuste'
	DataServer = 'FAC'
	PrefijoSp  = 'FACSugAjuste_'
    
   	CampoIdInterno = 'IdMovSugAj'
             
	* Array de nombres de las subentidades POSIBLES
	Protected NomSubEnt[1]
	NomSubEnt[1] = 'SugAjustePR'
             

	*===================================================================
	Function i_ListarxTipoCompD(lnIdEmpresa, lnIdRegion, lnIdb, lnIdMovAj)
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistar( "ListarxTipoCompD", lnIdEmpresa, lnIdRegion, lnIdb, lnIdMovAj)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	Endfunc


	*===================================================================
	Function i_ListarxCod(lnIdEmpresa, lnIdRegion, lcNroCC, lnNumero, lnCC)
	*===================================================================
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistarex( "ListarxCod", lnIdEmpresa, lnIdRegion, lcNroCC, lnNumero, lnCC)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	Endfunc

	*===================================================================
	Function i_ListarxCCFhGen(lnIdEmpresa, lnIdRegion, lcCC, ldFechadesde, ldFechahasta)
	*===================================================================	
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistarex( "ListarxCCFhGen", lnIdEmpresa, lnIdRegion, lcCC, ldFechadesde, ldFechahasta)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	Endfunc

	*===================================================================
	Function i_ListarxBoleto(lnIdEmpresa, lnIdRegion, lcNroCC, lnNumero, lnCC)
	*===================================================================	
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistarex( "ListarxBoleto", lnIdEmpresa, lnIdRegion, lcNroCC, lnNumero, lnCC)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	Endfunc

	*===================================================================
	Function i_ListarxProDivFGen(lnIdEmpresa,lnIdRegion,lnIdP,lnDivision,ldFechaDesde,ldFechaHasta, lnCC)
	*===================================================================	
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.proclistarex( "ListarxProDivFGen",lnIdEmpresa,lnIdRegion,lnIdP,lnDivision,ldFechaDesde,ldFechaHasta, lnCC)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	Endfunc

	*===================================================================	
	Function i_ListarxEstado(lnIdEmpresa, lnIdRegion,lcEstado,ldFechaDesde,ldFechaHasta, lnCC)
	*===================================================================	
		* Devuelve una lista XML de registros por Documento Raiz
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	
		If This.proclistarex( "ListarxEstado", lnIdEmpresa, lnIdRegion, lcEstado,ldFechaDesde,ldFechaHasta, lnCC)
			Return This.res.Save()
		Endif
		Return Iif(This.isok, '', Null)
	Endfunc

	*===================================================================
	Function ObtenerIdInterno()
	*===================================================================
		Local lors As adodb.recordset
		lors = This.res.getrs(This.nomentidad)

		With This.CrearNuevaEnt('Contador')
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			Else
				*-- Obtiene Nro de FACdContPF
				This.IdInterno = .ObtenerIdMovSugAj(lors.Fields("Idb").Value)
				If Not .IsOk
					This.Err.SetFrom( .Err, .Err.Value)
				EndIf
			Endif	
		EndWith			
	
		
		Return This.isOk
	EndFunc

	*===================================================================
	Function i_LeerCompleto( lnIdb,lnIdMovSugAj)
	*===================================================================
		Local lcEstado, lnIdbP, lnIdMovP, lnId, lcScanning, lnCantidad, lcPD , lnUxB 
		Local loRs as ADODB.Recordset 
		
		*-- Lee cabecera
		This.Leer(lnIdb, lnIdMovSugAj)

		If This.IsOk
			loRs = This.Res.GetRs(This.NomTabla)
			lcEstado = loRs.Fields("Estado").Value

			If lcEstado = "P" && Pendiente
				lnIdbP 		= loRs.Fields("IdbFactProv").Value
				lnIdMovP 	= loRs.Fields("IdMovFactProv").Value
				lnIdbP 		= loRs.Fields("IdbFactProv").Value
				lnIdMovP 	= loRs.Fields("IdMovFactProv").Value
				lnId		= loRs.Fields("Id").Value
				lcScanning 	= loRs.Fields("Scanning").Value
				lnUxB 		= loRs.Fields("UxB").Value
				lnCantidad	= loRs.Fields("CantidadSug").Value
				lcPD		= loRs.Fields("PD").Value

				With This.CrearSubEnt('SugAjustePR')
					If Not .LeerxBoleto(lnIdb, lnIdMovSugAj, lnIdbP, lnIdMovP, lnId, lcScanning, lnUxB, lnCantidad, lcPD)
						This.Err.SetFrom( .Err)
					EndIf
				EndWith

			Else && Aceptada o Rechazada

				With This.CrearSubEnt('SugAjustePR')
					If not .LeerN(lnIdb, lnIdMovSugAj)
						This.Err.SetFrom( .Err )
					EndIf
				EndWith

			EndIf

		EndIf
		*-- retorna XML
		Return Iif(This.IsOk, This.Res.Save(), Null)
	Endfunc


	*===================================================================
	Function i_NuevoCompleto()
	*===================================================================
		* Devuelve una entidad nueva (en blanco) con sus detalles (estruc.vacia)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		*-- Lee cabecera
		This.Nuevo()
             
		If This.IsOk
			With This.CrearSubEnt('SugAjustePR')
				If not .NuevoV()
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf
             
		*-- retorna XML
		Return Iif(This.IsOk, This.Res.Save(), Null)
	Endfunc

	*===================================================================
	Function i_Aceptar(lcXml, lcPais)
	*===================================================================
		Local loRs as adodb.recordset, loRsMotivos as ADODB.Recordset 
		Local lnId, lcScanning, lnUxB, lnIdMotivo, lnIdCuenta, lnSigno, lcIdArticulo, lnIdStock
		Local lcXmlPartes, lcXmlSGL , lcTagPartes 
		
		
		lcTagPartes = "PartesSugAj"

		This.XmlToRes(lcXml)
		
		If This.IsOk
			loRs = This.Res.GetRs(This.NomTabla)
			lnId 		= loRs.Fields("ID").Value 
			lcScanning 	= loRs.Fields("Scanning").Value 
			lnUxB		= loRs.Fields("UxB").Value
			lnIdMotivo	= loRs.Fields("IdMotivo").Value
			lcIdArticulo= loRs.Fields("IdArticulo").Value
			lnIdStock	= 1
		
			loRsMotivos = This.Res.GetRs("Motivos")
			loRsMotivos.Filter = "IdMotivo ='" + Trim(Str(lnIdMotivo)) + "'"
			If loRsMotivos.RecordCount > 0
				lnIdCuenta 	= loRsMotivos.Fields("IdCuenta").Value 
				lnSigno		= loRsMotivos.Fields("SignoMotivo").Value 
			Else
				This.Err.SetNew( 260,"No hay Motivos de Sugerencia disponibles",)
			EndIf
		EndIf
		
		If This.IsOk
			With This.CrearSubEnt('SugAjustePR')
				lcXmlPartes = .GenerarXMLPartes(lcTagPartes, lnId, lcScanning, lnUxB, ;
							lnIdMotivo, lnIdCuenta, lnSigno, lcIdArticulo, lnIdStock)
				If not .IsOk
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf

		If This.IsOk
 			lcXmlSGL = This.InvocarOtraApp( , "SGL", "Ajuste", "PrepararIncorporar", lcXmlPartes, lcTagPartes, lcPais)
		EndIf
		
		If This.IsOK
			This.InvocarT("t_Aceptar", lcXml, lcXmlSGL)
		EndIf

		If This.IsOK
			This.InvocarOtraApp( , "SGL", "Ajuste", "EliminarTemporales", lcXmlSGL)		
		Endif

		lcXmlSGL 	= Null
		lcXmlPartes = Null
		loRs		= Null
		loRsMotivos = Null
		
		Return Iif(This.IsOk,'',Null)
		
	EndFunc
	

	*===================================================================
	Function t_Aceptar(lcXml, lcXmlSGL)
	*===================================================================
		Local loSubEnt
	
		If This.XmlToRes(lcXml)
			This.PrepararSubEnt()
		EndIf 

		*!*	Modifica el Estado y el motivo de ajuste
		If This.IsOk
			This.ProcModificar()

			If This.IsOk and This.SubEntCount > 0
				For Each loSubEnt In This.SubEnt
					loSubEnt.Insertar()
					If Not loSubEnt.IsOk
						This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
						Exit
					EndIf
				Next
			EndIf
		EndIf
		
		If This.IsOk
 			This.InvocarOtraApp( , "SGL", "Ajuste", "IncorporarReal", lcXmlSGL)
		EndIf

		loSubEnt = Null
				
		Return Iif(This.IsOk, '', Null)

	EndFunc

	
	*===================================================================
	Function i_Rechazar(lcXml)
	*===================================================================
		* Rechaza la sugerencia de ajuste generada
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		*!*	Cambia el estado de la sugerencia

		Local loRs as adodb.recordset

		This.XmlToRes(lcXml)

		loRs = This.Res.GetRs(This.NomTabla)

*!*	Modifica el Estado y el motivo de ajuste
		This.ProcModificar()

		loRs = Null

		Return Iif(This.IsOk, '', Null)

	EndFunc

EndDefine


**************************************************************************************
define class SugAjuste as CWrapper olepublic
**************************************************************************************
	*===================================================================
	Function Listar(lcXmlErr,lcTerminal,lcReqFormats)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Listar();
			))
	EndFunc
	*===================================================================

	Function Leer(lcXmlErr,lcTerminal,lcReqFormats,lnId)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Leer(lnId);
			))
	EndFunc
	*===================================================================
	Function LeerCompleto(lcXmlErr,lcTerminal,lcReqFormats,lnIdb,lnIdMovSugAj)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_LeerCompleto(lnIdb,lnIdMovSugAj);
			))
	EndFunc
	*===================================================================	
	Function Nuevo(lcXmlErr,lcTerminal,lcReqFormats)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Nuevo();
			))
	EndFunc
	*===================================================================
	Function NuevoCompleto(lcXmlErr,lcTerminal,lcReqFormats)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_NuevoCompleto();
			))
	EndFunc
	*===================================================================
	Function Eliminar(lcXmlErr,lcTerminal,lcReqFormats,lnId)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Eliminar(lnId);
			))
	EndFunc
	*===================================================================
	Function Modificar(lcXmlErr,lcTerminal,lcReqFormats,lcXml)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Modificar(lcXml);
			))
	EndFunc
	*===================================================================
	Function ListarxCod(lcxmlerr,lcterminal,lcreqformats,lnIdEmpresa, lnIdRegion, lcNroCC, lnNumero, lnCC)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.i_ListarxCod(lnIdEmpresa, lnIdRegion, lcNroCC, lnNumero, lnCC);
			))
	Endfunc
	*===================================================================
	Function ListarxCCFhGen(lcxmlerr,lcterminal,lcreqformats,lnIdEmpresa,lnIdRegion,lcCC,ldFechadesde,ldFechahasta)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.i_ListarxCCFhGen(lnIdEmpresa,lnIdRegion,lcCC,ldFechadesde,ldFechahasta);
			))
	Endfunc
	*===================================================================
	Function ListarxBoleto(lcxmlerr,lcterminal,lcreqformats,lnIdEmpresa, lnIdRegion, lcNroCC, lnNumero, lnCC)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.i_ListarxBoleto(lnIdEmpresa, lnIdRegion, lcNroCC, lnNumero, lnCC);
			))
	Endfunc
	*===================================================================
	Function ListarxProDivFGen(lcxmlerr,lcterminal,lcreqformats, lnIdEmpresa,lnIdRegion,lnIdP,lnDivision,ldFechaDesde,ldFechaHasta, lnCC)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.i_ListarxProDivFGen(lnIdEmpresa,lnIdRegion,lnIdP,lnDivision,ldFechaDesde,ldFechaHasta, lnCC);
			))
	Endfunc
	*===================================================================
	Function ListarxEstado(lcxmlerr,lcterminal,lcreqformats,lnIdEmpresa, lnIdRegion, lcEstado,ldFechaDesde,ldFechaHasta, lnCC)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.i_ListarxEstado(lnIdEmpresa, lnIdRegion, lcEstado,ldFechaDesde,ldFechaHasta, lnCC);
			))
	Endfunc
	*===================================================================
	Function Aceptar(lcXmlErr,lcTerminal,lcReqFormats,lcXml, lcPais)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
				this.bizent.i_Aceptar(lcXml,lcPais);
			))
	Endfunc
	*===================================================================
	Function Rechazar(lcXmlErr, lcTerminal, lcReqFormats, lcXml)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
				this.bizent.i_Rechazar(lcXml);
			))
	Endfunc
	*===================================================================
	Function ListarxTipoCompD(lcxmlerr,lcterminal,lcreqformats, lnIdEmpresa, lnIdRegion,lnIdb, lnIdMovAj)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.i_ListarxTipoCompD(lnIdEmpresa, lnIdRegion,lnIdb, lnIdMovAj);
			))
	Endfunc
	*===================================================================
ENDDEFINE
