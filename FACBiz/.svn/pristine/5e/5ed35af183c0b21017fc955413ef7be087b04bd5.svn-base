* BizCierre.Prg
* Clases para manejo de una entidad:
#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
define class BizCierre as CBizEntSimple
**************************************************************************************

	NomEntidad = "Cierre"
	DataServer = "FAC"
	PrefijoSp = "FACCierre_"
	
	*===================================================================
	Function i_BuscarAjustesPend(tnIdEmpresa, tnIdRegion,  tdFecha, tdFechaHasta)
	*===================================================================
		LOCAL lcRet
		
		lcRet=This.ProcEjecutarRet("BuscarAjustesPend",tnIdEmpresa, tnIdRegion, tdFecha, tdFechaHasta) 
		If this.Err.Value <> 0
			Return 'N'
		EndIf
		Return lcRet
	EndFunc

	*===================================================================
	Function i_BuscarNDDevDecomPend(tnIdEmpresa, tnIdRegion, tcPais)
	*===================================================================
*!* EB 21/07/03 Validación de que no queden Devoluciones por procesar usando el nuevo servicio
	Local loProcAutom as Object 
	Local lcRet
	
		If This.IsOk
			loProcAutom = This.CrearNuevaEnt("FACProcAutom")
		EndIf
		If This.IsOk
			lcRet = loProcAutom.ProcesarDebitoDevDecom(	Str(tnIdEmpresa,2,0) + Str(tnIdRegion,2,0) + tcPais + 'C') 
		EndIf

		If this.Err.Value <> 0
			Return 'N'
		EndIf

		Return lcRet
	EndFunc

	*===================================================================
	Function i_ListarDiferNoSip(tnIdRegion, tnIdEmpresa, tnIdb, tdFechaDesde, tdFechaHasta)
	*===================================================================
		This.ProcListarex("ListarDiferNoSip",tnIdRegion, tnIdEmpresa, tnIdb, tdFechaDesde, tdFechaHasta) 
		Return Iif(this.isok, this.res.save(), null)
	EndFunc
	
	*===================================================================
	Function i_ListarFacTerceros(tnIdRegion, tnIdEmpresa, tnIdb, tdFechaDesde, tdFechaHasta)
	*===================================================================
		This.ProcListarex("ListarFacTerceros",tnIdRegion, tnIdEmpresa, tnIdb, tdFechaDesde, tdFechaHasta) 
		Return Iif(this.isok, this.res.save(), null)
	EndFunc

	*===================================================================
	Function i_ListarDescuentosON(tnIdRegion, tnIdEmpresa, tnIdb, tdFechaDesde, tdFechaHasta)
	*===================================================================
		This.ProcListarex("ListarDescuentosON",tnIdRegion, tnIdEmpresa, tnIdb, tdFechaDesde, tdFechaHasta) 
		Return Iif(this.isok, this.res.save(), null)
	EndFunc

	*===================================================================
	Function i_RPTListarNotas(lnIdEmpresa, lnIdRegion, ldFechaD, ldFechaH, lnIdtipoComp)
	*===================================================================
		This.ProcListarex("RPTListarNotas",lnIdEmpresa, lnIdRegion, ldFechaD, ldFechaH, lnIdtipoComp) 
		Return Iif(this.isok, this.res.save(), null)
	EndFunc

	*===================================================================
	Function i_RPTListarInterco(lnIdEmpresa, lnIdRegion, ldFechaD, ldFechaH, lnIdtipoComp)
	*===================================================================
		This.ProcListarex("RPTListarInterco", lnIdEmpresa, lnIdRegion, ldFechaD, ldFechaH, lnIdtipoComp) 
		Return Iif(this.isok, this.res.save(), null)
	EndFunc

	*===================================================================	
	Function i_RPTListarBoleto(lnIdEmpresa, lnIdRegion, ldFechaD, ldFechaH)
	*===================================================================
		This.ProcListarex("RPTListarBoleto",lnIdEmpresa, lnIdRegion, ldFechaD, ldFechaH) 
		Return Iif(this.isok, this.res.save(), null)
	EndFunc

	*===================================================================	
EndDefine


**************************************************************************************
define class Cierre as CWrapper olepublic
**************************************************************************************
	Function BuscarAjustesPend(lcXmlErr,lcTerminal,lcReqFormats,tnIdEmpresa,tnIdRegion,tdFecha,tdFechaHasta)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_BuscarAjustesPend(tnIdEmpresa, tnIdRegion,  tdFecha, tdFechaHasta);
			))
	EndFunc

	*===================================================================
	Function BuscarNDDevDecomPend(lcXmlErr,lcTerminal,lcReqFormats,tnIdEmpresa, tnIdRegion, tcPais)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_BuscarNDDevDecomPend(tnIdEmpresa, tnIdRegion);
			))
	EndFunc

	*===================================================================
	Function ListarDiferNoSip(lcXmlErr,lcTerminal,lcReqFormats,tnIdRegion, tnIdEmpresa, tnIdb, tdFechaDesde, tdFechaHasta)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarDiferNoSip(tnIdRegion, tnIdEmpresa, tnIdb, tdFechaDesde, tdFechaHasta);
			))
	EndFunc
	*===================================================================
	Function ListarFacTerceros(lcXmlErr,lcTerminal,lcReqFormats,tnIdRegion, tnIdEmpresa, tnIdb, tdFechaDesde, tdFechaHasta)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarFacTerceros(tnIdRegion, tnIdEmpresa, tnIdb, tdFechaDesde, tdFechaHasta);
			))
	EndFunc
	*===================================================================
	Function ListarDescuentosON(lcXmlErr,lcTerminal,lcReqFormats,tnIdRegion, tnIdEmpresa, tnIdb, tdFechaDesde, tdFechaHasta)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_ListarDescuentosON(tnIdRegion, tnIdEmpresa, tnIdb, tdFechaDesde, tdFechaHasta);
			))
	EndFunc
	*===================================================================
	Function RPTListarNotas  ( lcXmlErr, lcTerminal, lcReqFormats, lnIdEmpresa, lnIdRegion, ldFechaD, ldFechaH, lnIdtipoComp)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarNotas(lnIdEmpresa, lnIdRegion, ldFechaD, ldFechaH, lnIdtipoComp);
			))
	EndFunc
	*===================================================================
	Function RPTListarInterco( lcXmlErr, lcTerminal, lcReqFormats, lnIdEmpresa, lnIdRegion, ldFechaD, ldFechaH, lnIdtipoComp)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarInterco(lnIdEmpresa, lnIdRegion, ldFechaD, ldFechaH, lnIdtipoComp);
			))
	EndFunc
	*===================================================================
	Function RPTListarBoleto(lcXmlErr,lcTerminal,lcReqFormats,lnIdEmpresa, lnIdRegion, ldFechaD, ldFechaH)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarBoleto(lnIdEmpresa, lnIdRegion, ldFechaD, ldFechaH);
			))
	EndFunc
	*===================================================================
EndDefine 


