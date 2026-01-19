* BizNumerador.Prg
* Clases para manejo de una entidad:
* Numeradores internos para tablas de Facturación
#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
define class BizContador as CBizEntSimple
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = "Contador"
	DataServer = "FAC"
	PrefijoSp = "FACContador_"		&& Agregar el sufijo Int_ o Ext_, según corresponda
	
	*===================================================================
	Function i_ObtenerNroxIdb(lnIdB, lnIdTipoComp)
	*===================================================================
		Return Alltrim(Str(This.ObtenerNroxIdb(lnIdB, lnIdTipoComp)))
	EndFunc 
		
	*===================================================================
	Function ObtenerNroxIdb(lnIdB, lnIdTipoComp)
	*===================================================================	
		Local lcNro
		lcNro = This.ProcEjecutarRet( "ObtenerNroxIdb", lnIdB, lnIdTipoComp)
		Return Iif(This.IsOk, Int(Val(lcNro)), 0)
	EndFunc

	*===================================================================
	Function ObtenerNroCtaCte(lnCantidad)
	*===================================================================	
		Local lcNro

		If Empty(lnCantidad) or isnull(lnCantidad) then 
			lnCantidad = 1
		EndIf
		lcNro = This.ProcEjecutarRet( "ObtenerNroCtaCte", lnCantidad ) 
		Return Iif(This.IsOk, Int(Val(lcNro)), 0)
	EndFunc
	
	*--Seba para CtaCteCli
	*--03/08
	*--
	*===================================================================
	Function ObtenerNroCtaCteCli(lnCantidad)
	*===================================================================	
		Local lcNro

		If Empty(lnCantidad) or isnull(lnCantidad) then 
			lnCantidad = 1
		EndIf
		lcNro = This.ProcEjecutarRet( "ObtenerNroCtaCteCli", lnCantidad ) 
		Return Iif(This.IsOk, Int(Val(lcNro)), 0)
	EndFunc
	
	
	*===================================================================
	Function ObtenerNroCtaCteNA(lnCantidad)
	*===================================================================	
		Local lcNro

		If Empty(lnCantidad) or isnull(lnCantidad) then 
			lnCantidad = 1
		EndIf
		lcNro = This.ProcEjecutarRet( "ObtenerNroCtaCteNA", lnCantidad ) 
		Return Iif(This.IsOk, Int(Val(lcNro)), 0)
	EndFunc

	*===================================================================
	Function ObtenerIdMovFP(lnIdB)
	*===================================================================
		Return This.ObtenerNroxIdb(lnIdb, 34)
	EndFunc
	

	*===================================================================
	Function ObtenerIdMovP(lnIdB)
	*===================================================================
		Return This.ObtenerNroxIdb(lnIdb, 16)
	EndFunc
	
	*===================================================================
	Function ObtenerIdFact(lnIdB, lnIdTipoComp)
	*===================================================================
		Return This.ObtenerNroxIdb(lnIdb, lnIdTipoComp)
	EndFunc
	
	
	*===================================================================
	Function ObtenerIdMovNota(lnIdB, lnIdTipoComp)
	*===================================================================
		Return This.ObtenerNroxIdb(lnIdb, lnIdTipoComp)
	EndFunc
	
	*===================================================================
	Function ObtenerIdMovAj(lnIdB)
	*===================================================================
		Return This.ObtenerNroxIdb(lnIdb, 35)
	EndFunc
	
	*===================================================================
	Function ObtenerIdMovSugAj(lnIdB)
	*===================================================================
		Return This.ObtenerNroxIdb(lnIdb, 36)
	EndFunc

	*===================================================================
	Function ObtenerIdMovGFG(lnIdB)
	*===================================================================
		Return This.ObtenerNroxIdb(lnIdb, 45)
	EndFunc

	*===================================================================
	Function ObtenerIdMovGFGMensual(lnIdB)
	*===================================================================
		Return This.ObtenerNroxIdb(lnIdb, 145)
	EndFunc

	*===================================================================
	Function ObtenerIdMovPr(lnIdB)
	*===================================================================
		Return This.ObtenerNroxIdb(lnIdb, 15)
	EndFunc

EndDefine 

**************************************************************************************
Define Class contador As cwrapper OlePublic
**************************************************************************************

	*===================================================================
	Function ObtenerNroxIdb(lcxmlerr,lcterminal,lcreqformats,lnIdB, lnIdTipoComp)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.retornarresultado( @lcxmlerr, ;
			iif(Not This.iniciarinvocacion(lcterminal,lcreqformats), Null, ;
			this.bizent.i_ObtenerNroxIdb(lnIdB, lnIdTipoComp);
			))
	EndFunc
	*===================================================================

Enddefine

