* BizNumerador.Prg
* Clases para manejo de una entidad:
* Numeradores internos para tablas de Facturación
#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
define class BizContadorLegal as CBizEntSimple
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = "ContadorLegal"
	DataServer = "FAC"
	PrefijoSp = "FACContadorLegal_"		&& Agregar el sufijo Int_ o Ext_, según corresponda
	
	*===================================================================
	Function i_ObtenerNro(lnIdB, lnIdTipoCompDet, lnCantidad) 
	*===================================================================
		Return Alltrim(Str(This.ObtenerNro(lnIdB, lnIdTipoCompDet, lnCantidad))) 
	EndFunc 

	*===================================================================
	Function ObtenerNro(lnIdB, lnIdTipoCompDet, lnCantidad) 
	*===================================================================	
	* Se le manda 1 porque siempre debe avanzar de a 1 por vez, pero hay otro servicio 
	* que utiliza el mismo SP para avanzar n... veces
		Local lcNro

		If Empty(lnCantidad) or isnull(lnCantidad) then 
			lnCantidad = 1
		EndIf

		lcNro = This.ProcEjecutarRet( "ObtenerNro", lnIdB, lnIdTipoCompDet, lnCantidad) 
		Return Iif(This.IsOk, Int(Val(lcNro)), 0)
	EndFunc

	*===================================================================
	Function i_ObtenerNroPrenum(lnIdB, lnIdTipoCompDet, lnCantidad) 
	*===================================================================
		Return Alltrim(Str(This.ObtenerNroPrenum(lnIdB, lnIdTipoCompDet, lnCantidad))) 
	EndFunc 
	
	*===================================================================
	Function i_ObtenerNroPrenumLetra(lnIdB, lcLetra, lnCantidad) 
	*===================================================================
		Return Alltrim(Str(This.ObtenerNroPrenumLetra(lnIdB, lcLetra, lnCantidad))) 
	EndFunc 
	*===================================================================
	Function ObtenerNroPrenum(lnIdB, lnIdTipoCompDet, lnCantidad) 
	*===================================================================	
	* Se le manda 1 porque siempre debe avanzar de a 1 por vez, pero hay otro servicio 
	* que utiliza el mismo SP para avanzar n... veces
		Local lcNro

		If Empty(lnCantidad) or isnull(lnCantidad) then 
			lnCantidad = 1
		EndIf

		lcNro = This.ProcEjecutarRet( "ObtNroPrenum", lnIdB, lnIdTipoCompDet, lnCantidad) 
		Return Iif(This.IsOk, Int(Val(lcNro)), 0)
	EndFunc
	*===================================================================
	Function ObtenerNroPrenumLetra(lnIdB, lcLetra, lnCantidad) 
	*===================================================================	
	* Se le manda 1 porque siempre debe avanzar de a 1 por vez, pero hay otro servicio 
	* que utiliza el mismo SP para avanzar n... veces
		Local lcNro

		If Empty(lnCantidad) or isnull(lnCantidad) then 
			lnCantidad = 1
		EndIf

		lcNro = This.ProcEjecutarRet( "ObtNroPrenumxLetra", lnIdB, lcLetra, lnCantidad) 
		Return Iif(This.IsOk, Int(Val(lcNro)), 0)
	EndFunc
	*===================================================================
	Function AvanzarNro(lnIdB, lnIdTipoCompDet, lnCantidad, Ts)
	*===================================================================	
		Local lcNro
		lcNro = This.ProcEjecutarRet( "AvanzarNro", lnIdb, lnIdTipoCompDet, lnCantidad, Ts)
		Return Iif(This.IsOk, Int(Val(lcNro)), 0)
	EndFunc

	*===================================================================
	Function i_ActualizarNro(lnIdB, lnIdTipoCompDet, lnUltimoNroLegalEmitido, ts)
	*===================================================================
		Local lcNro
		lcNro = This.ProcEjecutarRet( "ActualizarNro", lnIdB, lnIdTipoCompDet, lnUltimoNroLegalEmitido, ts)
		Return Iif(This.IsOk, Int(Val(lcNro)), 0)
	EndFunc

	*===================================================================
	Function i_ConsultarNro(lnPrefijo, lnIdTipoCompDet)
	*===================================================================
		If This.ProcLeer( "ConsultarNro", lnPrefijo, lnIdTipoCompDet) 
			Return This.Res.Save()
		EndIf
		Return Null
	EndFunc

	*===================================================================
	Function i_Incrementar(lnIdbAdm, lnPrefijo, lcLetra, lnCantidad, Ts, lnIdEmpresa, lnIdRegion)
	*===================================================================
		Local lcRet

		lcRet = This.invocart("t_incrementar", lnIdbAdm, lnPrefijo, lcLetra, lnCantidad, Ts, lnIdEmpresa, lnIdRegion) 
		Return Iif(This.IsOk, lcRet, Null)

	EndFunc

	*===================================================================
	Function t_Incrementar(lnIdbAdm, lnPrefijo, lcLetra, lnCantidad, Ts, lnIdEmpresa, lnIdRegion)
	*===================================================================
		* Modifica la entidad cuyos datos (no updategram) se especifican
		* (un solo registro)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lobizNdNc
		Local lcRet, lnResultado, lnUltNro
		Local lnTipoCompDet, lnIdTipoComp

		lcRet = Null

		If This.AutoGenerarMsgBts  && validacion
			This.Err.SetNew( 270, "No puede generarse mensaje para BizTalk en una entidad simple")
		EndIf 

		*-- valida
		If This.IsOk 
			This.Validar( beTipoValModi)
		EndIf 

		*-- Incrementa el nro legal del comprobante n.. cantidad
		If This.IsOk
			lnResultado = This.AvanzarNro(lnPrefijo, lcLetra, lnCantidad, Ts) 
			If Not This.IsOk
				This.Err.SetFrom( This.Err, This.Err.Value)
			EndIf
		EndIf

		If This.IsOk
			lnIdTipoComp = TIPOCOMPNOTAS_CREMP 
			DO case
				Case lcLetra = "A"
					lnTipoCompDet = TIPOCOMPDETNOTAS_A
				Case lcLetra = "B"
					lnTipoCompDet = TIPOCOMPDETNOTAS_B
				Case lcLetra = "C"
					lnTipoCompDet = TIPOCOMPDETNOTAS_C
			EndCase
		EndIf
		
		*-- Inserta n.. registros con estado anulado 
		If this.isok
			lobizNdNc = This.CrearNuevaEnt("NdNcEmp")
			If Not loBizNdNc.IsOk
				This.Err.SetFrom( lobizNdNc.Err, lobizNdNc.Err.Value)
			Else
				lnUltNro = lnResultado - lnCantidad
				loBizNdNc.InsertarNulo(lnIdbAdm, lnUltNro, lnIdTipoComp, lnTipoCompDet, lnCantidad, lnIdEmpresa, lnIdRegion)
				If Not lobizNdNc.IsOk
					This.Err.SetFrom( lobizNdNc.Err, lobizNdNc.Err.Value)
				EndIf
			Endif					
		EndIf
		
		lobizNdNc = null

		Return Iif(This.IsOk, Alltrim(Str(lnResultado)), null)
	Endfunc

EndDefine 

**************************************************************************************
Define Class ContadorLegal As cwrapper OlePublic
**************************************************************************************

	*===================================================================
	Function ObtenerNro(lcxmlerr,lcterminal,lcreqformats,lnIdB, lnIdTipoCompDet, lnCantidad) 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.i_ObtenerNro(lnIdB, lnIdTipoCompDet, lnCantidad); 
			))
	EndFunc
	*===================================================================
	*===================================================================
	Function ObtenerNroPrenum(lcxmlerr,lcterminal,lcreqformats,lnIdB, lnIdTipoCompDet, lnCantidad) 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.i_ObtenerNroPrenum(lnIdB, lnIdTipoCompDet, lnCantidad); 
			))
	ENDFUNC
	*===================================================================
	*===================================================================
	Function ObtenerNroPrenumLetra(lcxmlerr,lcterminal,lcreqformats,lnIdB, LcLetra, lnCantidad) 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.i_ObtenerNroPrenumLetra(lnIdB, lcLetra, lnCantidad); 
			))
	ENDFUNC
	*===================================================================
	*===================================================================
	Function ActualizarNro(lcxmlerr,lcterminal,lcreqformats,lnIdB, lnIdTipoCompDet, lnUltimoNroLegalEmitido, ts)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.i_ActualizarNro(lnIdB, lnIdTipoCompDet, lnUltimoNroLegalEmitido, ts);
			))
	EndFunc
	*===================================================================
	*===================================================================
	Function ConsultarNro(lcxmlerr,lcterminal,lcreqformats,lnPrefijo, lnIdTipoCompDet)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.i_ConsultarNro(lnPrefijo, lnIdTipoCompDet);
			))
	EndFunc
	*===================================================================
	Function RPTConsultarNro(lcxmlerr,lcterminal,lcreqformats,lnIdB, lnIdTipoCompDet)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.i_RPTConsultarNro(lnIdB, lnIdTipoCompDet);
			))
	EndFunc
	*===================================================================
	Function Incrementar(lcXmlErr,lcTerminal,lcReqFormats,lnIdbAdm, lnPrefijo, lcLetra, lnCantidad, Ts, lnIdEmpresa, lnIdRegion)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Incrementar(lnIdbAdm, lnPrefijo, lcLetra, lnCantidad, Ts, lnIdEmpresa, lnIdRegion);
			))
	EndFunc
	*===================================================================
EndDefine
