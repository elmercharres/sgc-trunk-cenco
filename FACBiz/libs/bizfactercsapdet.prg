***********************************************************************************
* BizFacTercSapDet.prg
* Estructura de Interface con SAP de Terceros - Detalle
***********************************************************************************
#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"
**************************************************************************************
Define class BizFacTercSapDet as CBizDetalleEnt
**************************************************************************************

	NomEntidad = "FacTercSapDet"
	DataServer = "FAC"
	PrefijoSp  = "FacTercSapDet_"

	*===================================================================		
	Function NuevoV()
	*===================================================================		
*-		Return This.LeerN(Null, Null, Null)
		This.ProcLeer("Leer" , Null)
		Return This.IsOk
	ENDFUNC
	
	*===================================================================
	Function Insertar()
	*===================================================================
		
		LOCAL lcXMLSAPDet, lcTagSapDet
		LOCAL loRes
		
		lcXMLSAPDet = This.Res.Save("FacTercSapDet")
		lcTagSapDet = "FacTercSapDet"	
		
		loRes = CREATEOBJECT("Cres")
		lores.reqformats = 'TS.ATT'
		lores.load(lcXMLSAPDet)
		lcXMLSAPDet = lores.save()

		If This.IsOk
			IF NOT This.ProcEjecutar("InsertarxXML", lcXMLSAPDet, lcTagSapDet)
				This.Err.setnew( 122, 'No se pudo insertar el detalle en estructura SAP.')
			ENDIF
		ENDIF
		
		Return Iif(This.IsOk, '', Null)						
	ENDFUNC
	
	*===================================================================
	Function i_ListarxXML(lcXML, lcTagXML)
	*===================================================================
		LOCAL lcReqFormats
		LOCAL lcRetXML
		
		SET STEP ON 
		lcReqFormats = this.res.reqformats
		this.res.reqformats = 'TS.ATT'
		
		This.ProcListar("ListarxXML", lcXML, lcTagXML)
		IF This.IsOk
			lcRetXML = This.Res.Save()
			this.res.reqformats = lcReqFormats
		ENDIF
		
		IF This.Isok
			RETURN lcRetXML
		ENDIF
		
		Return .Null.

	ENDFUNC

*!*		*===================================================================		
*!*		Function LeerN(lnIdTipoComp, lnIdb, lnIdMov)
*!*		*===================================================================		
*!*			This.ProcLeer( , lnIdTipoComp, lnIdb, lnIdMov)
*!*			Return This.IsOk
*!*		ENDFUNC

ENDDEFINE