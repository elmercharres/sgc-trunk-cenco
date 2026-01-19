* BizFacProvRPT.Prg
* Clases para manejo de una entidad:
* Reporte de Boletos

#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"

**************************************************************************************
Define Class BizFacProvRpt as CBizEntSimple
**************************************************************************************

	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = "FacProvRpt"
	DataServer = "FAC" 
	PrefijoSp  = "FacProv_"
	
	*===================================================================
	Function i_RPTListarBoleto(lnEmpresa,lnRegion,lnTipoImp,lnRango,lnPor_BoletooDoc,lcEstado,;
																 lcUsuario,lnCC,ldDesde,ldHasta,lnProv,lnDivision,lnTipo,;
																 lnDocumento,lnNroCC,lnIdMov)
		*-- Servicio q invoca datos para Reporte de Boletos en moneda base
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("RPTListarBoleto",lnEmpresa,lnRegion,lnTipoImp,lnRango,lnPor_BoletooDoc,lcEstado,;
																 lcUsuario,lnCC,ldDesde,ldHasta,lnProv,lnDivision,lnTipo,;
																 lnDocumento,lnNroCC,lnIdMov)
			Return This.Res.Save()
		EndIf
		Return null
	EndFunc
	*===================================================================	
	Function i_RPTListarBoletoCompra(lnEmpresa,lnRegion,lnTipoImp,lnRango,lnPor_BoletooDoc,lcEstado,;
																 lcUsuario,lnCC,ldDesde,ldHasta,lnProv,lnDivision,lnTipo,;
																 lnDocumento,lnNroCC,lnIdMov)
		*-- Servicio q invoca datos para Reporte de Boletos en moneda compra
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("RPTListarBoletoCompra",lnEmpresa,lnRegion,lnTipoImp,lnRango,lnPor_BoletooDoc,lcEstado,;
																 lcUsuario,lnCC,ldDesde,ldHasta,lnProv,lnDivision,lnTipo,;
																 lnDocumento,lnNroCC,lnIdMov)
			Return This.Res.Save()
		EndIf
		Return null
	EndFunc
	*===================================================================	
	Function i_RPTListarBoletoPend(lxCC,lxTagCC,lxProv,lxTagProv,lnEmpresa,lnRegion,lcUsuario,ldDesde,ldHasta,lcAjuste,lcAcepta,lcConfir)
		*-- Servicio q invoca datos para Reporte de Boletos Pendientes
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("RPTListarBoletoPend",lxCC,lxTagCC,lxProv,lxTagProv,lnEmpresa,lnRegion,lcUsuario,ldDesde,ldHasta,lcAjuste,lcAcepta,lcConfir)
			Return This.Res.Save()
		EndIf
		Return null
	EndFunc
	*===================================================================
	Function i_RPTListarBoletoAjuste(lxProv,lxTagProv,lxCC,lxTagCC,lnEmpresa,lnRegion,lcUsuario,lnMotivo,ldDesde,ldHasta,lcEstado)
		*-- Servicio q invoca datos para Reporte de Ajustes en Boletos
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("RPTListarBoletoAjuste",lxProv,lxTagProv,lxCC,lxTagCC,lnEmpresa,lnRegion,lcUsuario,lnMotivo,ldDesde,ldHasta,lcEstado)
			Return This.Res.Save()
		EndIf
		Return null
	EndFunc
	*===================================================================
	Function i_RPTListarCtrlDocEmpProv(lxProv,lxTagProv,lnEmpresa,lnRegion,lcTipoDoc,lcEstado,ldDesde,ldHasta,lnCC,lcTipo,lcFecha, lcUsuario, lcSSDH, lnMotivo)
		*-- Servicio q invoca datos para Reporte de Control de Documentos legales del Prov
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("RPTListarCtrlDocEmpProv",lxProv,lxTagProv,lnEmpresa,lnRegion,lcTipoDoc,lcEstado,ldDesde,ldHasta,lnCC,lcTipo,lcFecha, lcUsuario, lcSSDH, lnMotivo)
			Return This.Res.Save()
		EndIf
		Return null
	ENDFUNC
		*===================================================================
	
	Function i_RPTListarCtrlDocEmpCli(lxCli,lxTagCli,lnEmpresa,lnRegion,lcTipoDoc,lcEstado,ldDesde,ldHasta,lnCC,lcTipo,lcFecha, lcUsuario, lcSSDH, lnMotivo)
		*-- Servicio q invoca datos para Reporte de Control de Documentos legales del Prov
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("RPTListarCtrlDocEmpCli",lxCli,lxTagCli,lnEmpresa,lnRegion,lcTipoDoc,lcEstado,ldDesde,ldHasta,lnCC,lcTipo,lcFecha, lcUsuario, lcSSDH, lnMotivo)
			Return This.Res.Save()
		EndIf
		Return null
	ENDFUNC
	*===================================================================
	*Agregado por Claudia Antoniow - 
	*fecha :16-05-2006 
	*motivo:para listar por ON
	*=================================================================== 
	
	Function i_RPTListarCtrlDocEmpCliON(lxCli,lxTagCli,lnEmpresa,lnRegion,lcTipoDoc,lcEstado,ldDesde,ldHasta,lnCC,lcTipo,lcFecha, lcUsuario, lcSSDH, lnMotivo)
		*-- Servicio q invoca datos para Reporte de Control de Documentos legales del Prov
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("RPTListarCtrlDocEmpCliON",lxCli,lxTagCli,lnEmpresa,lnRegion,lcTipoDoc,lcEstado,ldDesde,ldHasta,lnCC,lcTipo,lcFecha, lcUsuario, lcSSDH, lnMotivo)
			Return This.Res.Save()
		EndIf
		Return null
	ENDFUNC
	
	*===================================================================
	
	*===================================================================
	Function i_RPTListarCtrlNotaPend(lxProv,lxTagProv,lnEmpresa,lnRegion,lcTipoDoc,lcEstado,lnCC,LdFechaDesde, LdFechaHasta)
		*-- Servicio q invoca datos para Reporte de Control de Documentos legales del Prov
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("RPTListarCtrlNotaPend",lxProv,lxTagProv,lnEmpresa,lnRegion,lcTipoDoc,lcEstado,lnCC,LdFechaDesde, LdFechaHasta)
			Return This.Res.Save()
		EndIf
		Return null
	EndFunc
	*===================================================================
	Function i_RPTListarCtrlAutoIndiv(lxProv,lxTagProv,lnEmpresa,lnRegion,ldDesde,ldHasta)
		*-- Servicio q invoca datos para Reporte de Control de Notas Autorizadas indivisualmente
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("RPTListarCtrlAutoIndiv",lxProv,lxTagProv,lnEmpresa,lnRegion,ldDesde,ldHasta)
			Return This.Res.Save()
		EndIf
		Return null
	EndFunc
	*===================================================================
	Function i_RPTListarDocProv(lxProv,lxTagProv,lxCC,lxTagCC,lnEmpresa,lnRegion,lnIdTipoDoc,ldDesde,ldHasta,lnMoneda,lnOC)
		*-- Servicio q invoca datos para Reporte de ND/NC del Prov
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("RPTListarDocProv",lxProv,lxTagProv,lxCC,lxTagCC,lnEmpresa,lnRegion,lnIdTipoDoc,ldDesde,ldHasta,lnMoneda,lnOC)
			Return This.Res.Save()
		EndIf
		Return null
	EndFunc
	*===================================================================
	Function i_RPTListarNDNCEmpNoAsOP(lxProv,lxTagProv,lxCC,lxTagCC,lnEmpresa,lnRegion,lnTipoDoc,lnMotivo,ldDesde,ldHasta)
		*-- Servicio q invoca datos para Reporte de ND/NC Empresa no Asoc. a OP
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("RPTListarNDNCEmpNoAsOP",lxProv,lxTagProv,lxCC,lxTagCC,lnEmpresa,lnRegion,lnTipoDoc,lnMotivo,ldDesde,ldHasta)
			Return This.Res.Save()
		EndIf
		Return null
	EndFunc
	*===================================================================
	Function i_RPTListarGFG(lnEmpresa,lnRegion,lnTipo,lnCC,ldDesde,ldHasta,ldDecla)
		*-- Servicio q invoca datos para Reporte de GFG
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("RPTListarGFG",lnEmpresa,lnRegion,lnTipo,lnCC,ldDesde,ldHasta,ldDecla)
			Return This.Res.Save()
		EndIf
		Return null
	EndFunc
	*===================================================================
	Function i_RPTListarBoletoNCND(lnEmpresa,lnRegion,lnTipoImp,lnRango,lnPor_BoletooDoc,lcEstado,;
																 lcUsuario,lnCC,ldDesde,ldHasta,lxFijos,lxTagFijos,;
																 lnNroCC,lnIdMov,lnNota)
		*-- Servicio q invoca datos para Reporte de Boletos por NDNC en moneda base
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("RPTListarBoletoNCND",lnEmpresa,lnRegion,lnTipoImp,lnRango,lnPor_BoletooDoc,lcEstado,;
																 lcUsuario,lnCC,ldDesde,ldHasta,lxFijos,lxTagFijos,;
																 lnNroCC,lnIdMov,lnNota)
			Return This.Res.Save()
		EndIf
		Return null
	EndFunc
	*===================================================================	
	Function i_RPTListarBoletoNCNDCompra(lnEmpresa,lnRegion,lnTipoImp,lnRango,lnPor_BoletooDoc,lcEstado,;
																 lcUsuario,lnCC,ldDesde,ldHasta,lxFijos,lxTagFijos,;
																 lnNroCC,lnIdMov,lnNota)
		*-- Servicio q invoca datos para Reporte de Boletos por NDNC en moneda compra
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("RPTListarBolNCNDCompra",lnEmpresa,lnRegion,lnTipoImp,lnRango,lnPor_BoletooDoc,lcEstado,;
																 lcUsuario,lnCC,ldDesde,ldHasta,lxFijos,lxTagFijos,;
																 lnNroCC,lnIdMov,lnNota)
			Return This.Res.Save()
		EndIf
		Return null
	EndFunc
	*===================================================================
	Function i_RPTListarNDPEmp(lxProv,lxTagProv,lxCCImputa,lxTagCCImputa,lnEmpresa,lnRegion,lnTipoDoc,ldDesde,ldHasta,lcEstado,lcUsuario,lnOrigen)
		*-- Servicio q invoca datos para Reporte de Boletos por NDNC en moneda compra
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("RPTListarNDPEmp",lxProv,lxTagProv,lxCCImputa,lxTagCCImputa,lnEmpresa,lnRegion,lnTipoDoc,ldDesde,ldHasta,lcEstado,lcUsuario,lnOrigen)
			Return This.Res.Save()
		EndIf
		Return null
	EndFunc
	*===================================================================

EndDefine

**************************************************************************************
Define Class FacProvRpt as CWrapper olepublic
**************************************************************************************
	*===================================================================
	Function RPTListarBoleto(lcXmlErr,lcTerminal,lcReqFormats,lnEmpresa,lnRegion,lnTipoImp,lnRango,lnPor_BoletooDoc,lcEstado,;
																 lcUsuario,lnCC,ldDesde,ldHasta,lnProv,lnDivision,lnTipo,;
																 lnDocumento,lnNroCC,lnIdMov)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarBoleto(lnEmpresa,lnRegion,lnTipoImp,lnRango,lnPor_BoletooDoc,lcEstado,;
																 lcUsuario,lnCC,ldDesde,ldHasta,lnProv,lnDivision,lnTipo,;
																 lnDocumento,lnNroCC,lnIdMov);
			))
	EndFunc
	*===================================================================
	Function RPTListarBoletoCompra(lcXmlErr,lcTerminal,lcReqFormats,lnEmpresa,lnRegion,lnTipoImp,lnRango,lnPor_BoletooDoc,lcEstado,;
																 lcUsuario,lnCC,ldDesde,ldHasta,lnProv,lnDivision,lnTipo,;
																 lnDocumento,lnNroCC,lnIdMov)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarBoletoCompra(lnEmpresa,lnRegion,lnTipoImp,lnRango,lnPor_BoletooDoc,lcEstado,;
																 lcUsuario,lnCC,ldDesde,ldHasta,lnProv,lnDivision,lnTipo,;
																 lnDocumento,lnNroCC,lnIdMov);
			))
	EndFunc
	*===================================================================
	Function RPTListarBoletoPend(lcXmlErr,lcTerminal,lcReqFormats,lxCC,lxTagCC,lxProv,lxTagProv,lnEmpresa,lnRegion,lcUsuario,ldDesde,ldHasta,lcAjuste,lcAcepta,lcConfir)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarBoletoPend(lxCC,lxTagCC,lxProv,lxTagProv,lnEmpresa,lnRegion,lcUsuario,ldDesde,ldHasta,lcAjuste,lcAcepta,lcConfir);
			))
	EndFunc
	*===================================================================
	Function RPTListarBoletoAjuste(lcXmlErr,lcTerminal,lcReqFormats,lxProv,lxTagProv,lxCC,lxTagCC,lnEmpresa,lnRegion,lcUsuario,lnMotivo,ldDesde,ldHasta,lcEstado)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarBoletoAjuste(lxProv,lxTagProv,lxCC,lxTagCC,lnEmpresa,lnRegion,lcUsuario,lnMotivo,ldDesde,ldHasta,lcEstado);
			))
	EndFunc
	*===================================================================
	Function RPTListarCtrlDocEmpProv(lcXmlErr,lcTerminal,lcReqFormats,lxProv,lxTagProv,lnEmpresa,lnRegion,lcTipoDoc,lcEstado,ldDesde,ldHasta,lnCC,lcTipo,lcFecha, lcUsuario, lcSSDH, lnMotivo)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarCtrlDocEmpProv(lxProv,lxTagProv,lnEmpresa,lnRegion,lcTipoDoc,lcEstado,ldDesde,ldHasta,lnCC,lcTipo,lcFecha, lcUsuario, lcSSDH, lnMotivo);
			))
	ENDFUNC
	*===================================================================
	Function RPTListarCtrlDocEmpCli(lcXmlErr,lcTerminal,lcReqFormats,lxCli,lxTagCli,lnEmpresa,lnRegion,lcTipoDoc,lcEstado,ldDesde,ldHasta,lnCC,lcTipo,lcFecha, lcUsuario, lcSSDH, lnMotivo)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarCtrlDocEmpCli(lxCli,lxTagCli,lnEmpresa,lnRegion,lcTipoDoc,lcEstado,ldDesde,ldHasta,lnCC,lcTipo,lcFecha, lcUsuario, lcSSDH, lnMotivo);
			))
	ENDFUNC
	*===================================================================
	*Agregado por Claudia Antoniow - 
	*fecha :16-05-2006 
	*motivo:para listar por ON
	*===================================================================
	
	Function RPTListarCtrlDocEmpCliON(lcXmlErr,lcTerminal,lcReqFormats,lxCli,lxTagCli,lnEmpresa,lnRegion,lcTipoDoc,lcEstado,ldDesde,ldHasta,lnCC,lcTipo,lcFecha, lcUsuario, lcSSDH, lnMotivo)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarCtrlDocEmpCliON(lxCli,lxTagCli,lnEmpresa,lnRegion,lcTipoDoc,lcEstado,ldDesde,ldHasta,lnCC,lcTipo,lcFecha, lcUsuario, lcSSDH, lnMotivo);
			))
	ENDFUNC
	
	*===================================================================
	*===================================================================
	Function RPTListarCtrlNotaPend(lcXmlErr,lcTerminal,lcReqFormats,lxProv,lxTagProv,lnEmpresa,lnRegion,lcTipoDoc,lcEstado,lnCC, LdFechaDesde, LdFechaHasta)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarCtrlNotaPend(lxProv,lxTagProv,lnEmpresa,lnRegion,lcTipoDoc,lcEstado,lnCC, LdFechaDesde, LdFechaHasta);
			))
	EndFunc
	*===================================================================
	Function RPTListarCtrlAutoIndiv(lcXmlErr,lcTerminal,lcReqFormats,lxProv,lxTagProv,lnEmpresa,lnRegion,ldDesde,ldHasta)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarCtrlAutoIndiv(lxProv,lxTagProv,lnEmpresa,lnRegion,ldDesde,ldHasta);
			))
	EndFunc
	*===================================================================
	Function RPTListarDocProv(lcXmlErr,lcTerminal,lcReqFormats,lxProv,lxTagProv,lxCC,lxTagCC,lnEmpresa,lnRegion,lnIdTipoDoc,ldDesde,ldHasta,lnMoneda,lnOC)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarDocProv(lxProv,lxTagProv,lxCC,lxTagCC,lnEmpresa,lnRegion,lnIdTipoDoc,ldDesde,ldHasta,lnMoneda,lnOC);
			))
	EndFunc
	*===================================================================
	Function RPTListarNDNCEmpNoAsOP(lcXmlErr,lcTerminal,lcReqFormats,lxProv,lxTagProv,lxCC,lxTagCC,lnEmpresa,lnRegion,lnTipoDoc,lnMotivo,ldDesde,ldHasta)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarNDNCEmpNoAsOP(lxProv,lxTagProv,lxCC,lxTagCC,lnEmpresa,lnRegion,lnTipoDoc,lnMotivo,ldDesde,ldHasta);
			))
	EndFunc
	*===================================================================
	Function RPTListarGFG(lcXmlErr,lcTerminal,lcReqFormats,lnEmpresa,lnRegion,lnTipo,lnCC,ldDesde,ldHasta,ldDecla)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarGFG(lnEmpresa,lnRegion,lnTipo,lnCC,ldDesde,ldHasta,ldDecla);
			))
	EndFunc
	*===================================================================
	Function RPTListarBoletoNCND(lcXmlErr,lcTerminal,lcReqFormats,lnEmpresa,lnRegion,lnTipoImp,;
								lnRango,lnPor_BoletooDoc,lcEstado,lcUsuario,lnCC,ldDesde,ldHasta,;
								lxFijos,lxTagFijos,lnNroCC,lnIdMov,lnNota)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarBoletoNCND(lnEmpresa,lnRegion,lnTipoImp,;
								lnRango,lnPor_BoletooDoc,lcEstado,lcUsuario,lnCC,ldDesde,ldHasta,;
								lxFijos,lxTagFijos,lnNroCC,lnIdMov,lnNota);
			))
	EndFunc
	*===================================================================
	Function RPTListarBoletoNCNDCompra(lcXmlErr,lcTerminal,lcReqFormats,lnEmpresa,lnRegion,lnTipoImp,;
								lnRango,lnPor_BoletooDoc,lcEstado,lcUsuario,lnCC,ldDesde,ldHasta,;
								lxFijos,lxTagFijos,lnNroCC,lnIdMov,lnNota)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarBoletoNCNDCompra(lnEmpresa,lnRegion,lnTipoImp,;
								lnRango,lnPor_BoletooDoc,lcEstado,lcUsuario,lnCC,ldDesde,ldHasta,;
								lxFijos,lxTagFijos,lnNroCC,lnIdMov,lnNota);
			))
	EndFunc
	*===================================================================

	Function RPTListarNDPEmp(lcXmlErr,lcTerminal,lcReqFormats,lxProv,lxTagProv,lxCCImputa,lxTagCCImputa,lnEmpresa,lnRegion,lnTipoDoc,ldDesde,ldHasta,lcEstado,lcUsuario,lnOrigen)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarNDPEmp(lxProv,lxTagProv,lxCCImputa,lxTagCCImputa,lnEmpresa,lnRegion,lnTipoDoc,ldDesde,ldHasta,lcEstado,lcUsuario,lnOrigen);
			))
	EndFunc
	*===================================================================	
EndDefine
