#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"


             
**************************************************************************************
define class BizAFIPrg1702 as CBizEntSimple
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = 'AFIPrg1702'
	DataServer = 'FAC'
	PrefijoSp  = 'FACAFIPrg1702_'
             
    *===================================================================
	Function LeerTipoComp(IdTipoComp, IdTipoCompDet)
	*===================================================================	
		Local lcRes
		lcRes = This.ProcEjecutarRet( "LeerTipoComp", IdTipoComp, IdTipoCompDet)
		Return Iif(This.IsOk, lcRes, Null)
	EndFunc         
	
	*===================================================
	Function CalcularDigitoVerificador (lcCodigoBarras)
	* Para Codigo de Barras de AFIP - RG N° 1702 
	*---------------------------------------------------
		Local Datos(1,39), lnCount, lnimpares, lnpares, lnDigitoVerif

		lnCount = 0
		For lnCount =  1 to 39
			Datos (1,lnCount) = Val(Substr(lcCodigoBarras,lnCount,1))
		EndFor
	
		lnCount = 0
		lnImpares = 0 
		For lnCount = 1 to 39 && Paso 1: Sumar los números de posiciones impares
			If (lnCount/2) - Round(lnCount/2,0) <> 0
				lnImpares = lnImpares + Datos(1,lnCount)
			EndIf
		EndFor 
		
		lnImpares = lnImpares * 3 && Paso 2: multiplicar por 3
		
		lnCount = 0
		lnpares = 0 
		For lnCount = 1 to 39 && Paso 3: Sumar los números de posiciones pares
			If (lnCount/2) - Round(lnCount/2,0) = 0
				lnpares = lnpares + Datos(1,lnCount)
			EndIf
		EndFor
		
		lnDigitoVerif = lnImpares + lnPares && Paso 4: Sumo totales anteriores
		
		lnDigitoVerif = 10 - Val(Right(Str(lnDigitoVerif),1)) && Buscar el menor número 
																&& que sumado al resultado obtenido en el  
																&& paso 3 dé un número múltiplo de 10 
		Return Iif(lnDigitoVerif = 10,0,lnDigitoVerif)
		
	EndFunc

	*====================================================================	
	Function ConvertirInterleaved2of5 (lcCodigoBarras)
	* Código Entrelazado 2 de 5 (Tipos de Fuente de IdAutomation)
	*-------------------------------------------------------------------
		Local lcCodigoI2of5, lcDatoValido, lnLargo, lcInicio, lcFin, lcValorActual, lnCount

		lcCodigoBarras = Alltrim(lcCodigoBarras)
		
		*!* Deben ser un numero par de digitos 
		lnLargo = Len(lcCodigoBarras)
		
		If Mod(lnLargo, 2) <> 0
			lcCodigoBarras = '0' + lcCodigoBarras 
		EndIf
		
		*!* Agrega caracteres de inicio y fin
*!*			lcInicio 	= Chr(203)
*!*			lcFin		= Chr(204)

*!*------------------------------------
*!* Para fuente Interleaved 2 de 5
		lcInicio 	= Chr(40)
		lcFin		= Chr(41)
*!*------------------------------------
		
		lncount = 0
		lcDatoValido = ''
		
		For lnCount = 1 to lnLargo Step 2 
	
			*!* Valor de cada par de números
			lcValorActual = Val(Substr(lcCodigoBarras, lnCount, 2))
			*!* Valor ASCII de cada par de números 
*!*				If lcValorActual < 94 
*!*					lcDatoValido = lcDatoValido + Chr(lcValorActual + 33)
*!*				Else 
*!*					lcDatoValido = lcDatoValido + Chr(lcValorActual + 103)
*!*				EndIf

*!*------------------------------------
*!* Para fuente Interleaved 2 de 5
			If lcValorActual < 50 
				lcDatoValido = lcDatoValido + Chr(lcValorActual + 48)
			Else 
				lcDatoValido = lcDatoValido + Chr(lcValorActual + 142)
			EndIf
*!*------------------------------------

		EndFor

		lcCodigoI2of5 = lcInicio + lcDatoValido + lcFin
		
		Return Alltrim(lcCodigoI2of5)
	EndFunc
             
EndDefine
             
**************************************************************************************
define class AFIPrg1702 as CWrapper olepublic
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
	Function Leer(lcXmlErr,lcTerminal,lcReqFormats,lnId,lnIdEmpresa,lnIdRegion)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Leer(lnId,lnIdEmpresa,lnIdRegion);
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
	Function Insertar(lcXmlErr,lcTerminal,lcReqFormats,lcXml)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Insertar(lcXml);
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
EndDefine
