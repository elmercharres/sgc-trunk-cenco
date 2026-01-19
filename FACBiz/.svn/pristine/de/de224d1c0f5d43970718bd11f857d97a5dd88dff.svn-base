* BizCtrlDepuracion.Prg
* Clases para manejo de una entidad:
#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
define class BizCtrlDepuracion as CBizEntSimple
**************************************************************************************

	NomEntidad = "CtrlDepuracion"
	DataServer = "FAC"
	PrefijoSp = "FACCtrlDepuracion_"
	
	*===================================================================
	Function i_RESGListarControlTerceros(tdFechaDesde, tdFechaHasta)
	*===================================================================

		This.Res.ReqFormats     = 'TS.ATT'
		This.ProcListarex("RESGListarControlTerceros",tdFechaDesde, tdFechaHasta) 
		Return Iif(this.isok, this.res.save(), null)
			
	ENDFUNC
	
	*===================================================================
	Function i_RESGListarControlGFG(tdFechaDesde, tdFechaHasta)
	*===================================================================

		This.Res.ReqFormats     = 'TS.ATT'
		This.ProcListarex("RESGListarControlGFG", tdFechaDesde, tdFechaHasta) 
		Return Iif(this.isok, this.res.save(), null)
			
	ENDFUNC
	
	*===================================================================
	Function i_RESGListarControlNotas(tdFechaDesde, tdFechaHasta)
	*===================================================================

		This.Res.ReqFormats     = 'TS.ATT'
		This.ProcListarex("RESGListarControlNotas", tdFechaDesde, tdFechaHasta) 
		Return Iif(this.isok, this.res.save(), null)
			
	ENDFUNC
	
	*===================================================================
	Function i_RESGListarControlBP(tdFechaDesde, tdFechaHasta)
	*===================================================================

		This.Res.ReqFormats     = 'TS.ATT'
		This.ProcListarex("RESGListarControlBP", tdFechaDesde, tdFechaHasta) 
		Return Iif(this.isok, this.res.save(), null)
			
	ENDFUNC
	
	*===================================================================
	Function i_RESGListarControlAjustes(tdFechaDesde, tdFechaHasta)
	*===================================================================

		This.Res.ReqFormats     = 'TS.ATT'
		This.ProcListarex("RESGListarControlAjustes", tdFechaDesde, tdFechaHasta) 
		Return Iif(this.isok, this.res.save(), null)
			
	ENDFUNC
	
	*===================================================================
	Function i_DEPListarControlTerceros(tdFechaDesde, tdFechaHasta)
	*===================================================================

		This.Res.ReqFormats     = 'TS.ATT'
		This.ProcListarex("DEPListarControlTerceros", tdFechaDesde, tdFechaHasta) 
		Return Iif(this.isok, this.res.save(), null)
			
	ENDFUNC
	
	*===================================================================
	Function i_DEPListarControlGFG(tdFechaDesde, tdFechaHasta)
	*===================================================================

		This.Res.ReqFormats     = 'TS.ATT'
		This.ProcListarex("DEPListarControlGFG", tdFechaDesde, tdFechaHasta) 
		Return Iif(this.isok, this.res.save(), null)
			
	ENDFUNC
	
	*===================================================================
	Function i_DEPListarControlNotas(tdFechaDesde, tdFechaHasta)
	*===================================================================

		This.Res.ReqFormats     = 'TS.ATT'
		This.ProcListarex("DEPListarControlNotas", tdFechaDesde, tdFechaHasta) 
		Return Iif(this.isok, this.res.save(), null)
			
	ENDFUNC
	
	*===================================================================
	Function i_DEPListarControlBP(tdFechaDesde, tdFechaHasta)
	*===================================================================

		This.Res.ReqFormats     = 'TS.ATT'
		This.ProcListarex("DEPListarControlBP", tdFechaDesde, tdFechaHasta) 
		Return Iif(this.isok, this.res.save(), null)
			
	ENDFUNC
	
	*===================================================================
	Function i_DEPListarControlAjustes(tdFechaDesde, tdFechaHasta)
	*===================================================================

		This.Res.ReqFormats     = 'TS.ATT'
		This.ProcListarex("DEPListarControlAjustes", tdFechaDesde, tdFechaHasta) 
		Return Iif(this.isok, this.res.save(), null)
			
	ENDFUNC	
ENDDefine

**************************************************************************************
define class CtrlDepuracion as CWrapper olepublic
**************************************************************************************
	Function RESGListarControlTerceros(lcXmlErr,lcTerminal,lcReqFormats, tdFechaDesde, tdFechaHasta)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RESGListarControlTerceros(tdFechaDesde, tdFechaHasta);
			))
	ENDFUNC
	
	Function RESGListarControlGFG(lcXmlErr,lcTerminal,lcReqFormats, tdFechaDesde, tdFechaHasta)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RESGListarControlGFG(tdFechaDesde, tdFechaHasta);
			))
	ENDFUNC
	
	Function RESGListarControlNotas(lcXmlErr,lcTerminal,lcReqFormats, tdFechaDesde, tdFechaHasta)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RESGListarControlNotas(tdFechaDesde, tdFechaHasta);
			))
	ENDFUNC
	
	Function RESGListarControlBP(lcXmlErr,lcTerminal,lcReqFormats, tdFechaDesde, tdFechaHasta)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RESGListarControlBP(tdFechaDesde, tdFechaHasta);
			))
	ENDFUNC
	
	Function RESGListarControlAjustes(lcXmlErr,lcTerminal,lcReqFormats, tdFechaDesde, tdFechaHasta)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RESGListarControlAjustes(tdFechaDesde, tdFechaHasta);
			))
	ENDFUNC
	
	*---------------------------------------------------------------------------------------------------
	
	Function DEPListarControlTerceros(lcXmlErr,lcTerminal,lcReqFormats, tdFechaDesde, tdFechaHasta)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_DEPListarControlTerceros(tdFechaDesde, tdFechaHasta);
			))
	ENDFUNC
	
	Function DEPListarControlGFG(lcXmlErr,lcTerminal,lcReqFormats, tdFechaDesde, tdFechaHasta)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_DEPListarControlGFG(tdFechaDesde, tdFechaHasta);
			))
	ENDFUNC
	
	Function DEPListarControlNotas(lcXmlErr,lcTerminal,lcReqFormats, tdFechaDesde, tdFechaHasta)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_DEPListarControlNotas(tdFechaDesde, tdFechaHasta);
			))
	ENDFUNC
	
	Function DEPListarControlBP(lcXmlErr,lcTerminal,lcReqFormats, tdFechaDesde, tdFechaHasta)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_DEPListarControlBP(tdFechaDesde, tdFechaHasta);
			))
	ENDFUNC
	
	Function DEPListarControlAjustes(lcXmlErr,lcTerminal,lcReqFormats, tdFechaDesde, tdFechaHasta)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_DEPListarControlAjustes(tdFechaDesde, tdFechaHasta);
			))
	ENDFUNC

ENDDEFINE
