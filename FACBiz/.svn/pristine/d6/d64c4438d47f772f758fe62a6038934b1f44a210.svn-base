***********************************************************************************
* BizFacTercSap.prg
* Estructura de Interface con SAP de Terceros - cabecera
***********************************************************************************
#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"
**************************************************************************************
Define class BizFacTercSap as CBizEntPpal
**************************************************************************************

	NomEntidad = "FacTercSap"
	DataServer = "FAC"
	PrefijoSp  = "FacTercSap_"	
	
	* Array de nombres de las subentidades POSIBLES
	Protected nomsubent[1]
	nomsubent[1] = "FacTercSapDet"

	*===================================================================
	Function NuevoCompleto()
	*===================================================================
		RETURN This.i_NuevoCompleto()
	ENDFUNC

	*===================================================================
	Function i_NuevoCompleto()
	*===================================================================
		* Devuelve una entidad nueva (en blanco) con sus detalles (estruc.vacia)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		*-- Lee cabecera
		This.Nuevo()
		If This.IsOk
			With This.CrearSubEnt(This.NomSubEnt[1])
				If not .NuevoV()
					This.Err.SetFrom( .Err)
				EndIf 
			EndWith
		EndIf
		
		*-- retorna XML
		Return Iif(This.IsOk, This.Res.Save(), Null)
	Endfunc

	*===================================================================
	Function Nuevo()
	*===================================================================	
		Local ldFechaSvr
		
		ldFechaSvr = Ttod(Evaluate('{^'+This.InvocarOtraAPP( , 'ACC','SvrDate','GetSvrDate')+'}'))

		If This.ProcLeer( , Null) THEN
			*-- inserta registro en blanco
			With This.Res.GetRs(This.NomTabla) 
				.AddNew	  && agrega registro en blanco
				.UpdateBatch  && para que no considere modificaciones hasta acá
			Endwith
		EndIf
		Return This.IsOk
	ENDFUNC
	
	*===================================================================
	Function InsertarN(lcXMLSAP)
	*===================================================================		

		Local loSubEnt, lcRet
		
		IF This.XMLToRes(lcXMLSAP)
			This.PrepararSubEnt()
			*-- procesa para el objeto actual
			lcRet = This.Insertar()
		ENDIF
		
		Return Iif(This.IsOk, lcRet, NULL)	
						
	ENDFUNC
	
	*===================================================================
	Function i_GenerarInterfaceSugTerc(lnIdEmpresa, lnidRegion, ldFechaDesde, ldFechaHasta, lcOrigen)
	*===================================================================
	
	LOCAL lcXml
	LOCAL lcXMLParam, lcTagXMLParam, lcXMLDet
	LOCAL loRes
	LOCAL lcReqFormat
	LOCAL lcXmlStruct
	
	This.Res.ReqFormats = 'TS.ATT'
	SET STEP ON 
	This.ProcListarEx("GenerarIntSugTerc", lnIdEmpresa, lnIdRegion, ldFechaDesde, ldFechaHasta, lcOrigen)

	If This.IsOk
		lcXMLParam = This.Res.Save()
		lcXmlStruct = "origen c(1), idtipocomp I, idempresa I, idregionadm I, secuencia c(14), obs c(254), compref c(14), nrodocumento c(20), idcliente I, idsucursal I, idbimputa I, idtipo C(1)"
		With This.Global.GetResource()
			.settabledef( 0, , ,"FacTercSAP",lcXmlStruct)
			.DefaultTableType = 'C'
			.ReqFormats = 'TS.ATT'
			.Load(lcXMLParam)
		ENDWITH
		
		SELECT Idtipocomp, secuencia FROM FacTercSAP INTO CURSOR FacTercSAP READWRITE
		
		With This.Global.GetResource()
			.DefaultTableType = 'C'
			.ReqFormats = 'TS.ATT'
			.AddCursor('FacTercSAP')
			lcXMLParam = .save()
			lcTagXMLParam = "FacTercSAP"
		ENDWITH
	ENDIF
	
	If This.IsOk
	
		With This.CrearSubEnt(This.NomSubEnt[1])
			lcXML = .i_ListarxXML(lcXMLParam, lcTagXMLParam)
			IF !.IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			Endif
		ENDWITH

	*-- Genera el mensaje para BizTalk
		If This.IsOk And This.AutoGenerarMsgBts
			This.GenerarMsgBtsFromTables( lcXml, "SugerenciasTerceros Upsert", "I")
		Endif

		If This.IsOk
			This.InvocarT("t_GenerarInterface",lcXml)
		Endif
	Endif

	Return Iif( This.IsOk, '', Null )
	ENDFUNC
	
	*===================================================================
	Function t_GenerarInterface( lcXml )
	* Esta función no hace nada porque esta puesta nada mas que para mandar
	* el XML a BizTalk al hacer el InvocarT
	*===================================================================
		Return Iif( This.IsOk, '', Null )
	ENDFUNC
	*===================================================================

Enddefine

ENDDEFINE

************************************************************************************
DEFINE CLASS FacTercSap As cwrapper OlePublic
************************************************************************************

	*===============================================================================
	Function GenerarInterfaceSugTerc(lcxmlerr,lcterminal,lcReqFormats, lnIdEmpresa, lnidRegion, ldFechaDesde, ldFechaHasta, lcOrigen)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			Iif(Not This.iniciarinvocacion(lcterminal,lcReqFormats), Null, ;
			This.bizent.i_GenerarInterfaceSugTerc(lnIdEmpresa, lnidRegion, ldFechaDesde, ldFechaHasta, lcOrigen);
			))
	Endfunc
	*===============================================================================

ENDDEFINE