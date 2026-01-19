***********************************************************************************
* BizFacTercSapDet.prg
* Estructura de Interface con SAP de Terceros - Detalle
***********************************************************************************
#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"
**************************************************************************************
Define class BizSAPCompEnvioDET as CBizDetalleEnt
**************************************************************************************

	NomEntidad = "SAPCompEnvioDET"
	DataServer = "FAC"
	PrefijoSp  = "SAPCompEnvioDET_"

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
		lcXMLSAPDet = This.Res.Save("SAPCompEnvioDET")
		lcTagSapDet = "SAPCompEnvioDET"	
		
		loRes = this.global.GetResource()
		lores.SetReqFormats('TS.ATT')
		lores.load(lcXMLSAPDet)
		WITH lores.GetRS(0)
			.UpdateBatch()
		ENDWITH
		
		lcXMLSAPDet = lores.save()
		If This.IsOk
			IF NOT This.ProcEjecutar("InsertarxXML", lcXMLSAPDet, lcTagSapDet)
				This.Err.setnew( 122, 'No se pudo insertar el detalle en estructura SAP.' + this.err.msg)
			ENDIF
		ENDIF
		
		Return Iif(This.IsOk, '', Null)						
	ENDFUNC
	
	*===================================================================
	Function i_ListarxXML(lcXML, lcTagXML, lcTipo)
	*===================================================================
		LOCAL lcReqFormats
		LOCAL lcRetXML

		lcReqFormats = this.res.reqformats
		this.res.reqformats = 'TS.ATT'
		
		This.ProcListar("ListarxXML", lcXML, lcTagXML, lcTipo)
		
		IF This.IsOk
			lcRetXML = This.Res.Save()
			this.res.reqformats = lcReqFormats
		ENDIF
		
		IF This.Isok
			RETURN lcRetXML
		ENDIF
		
		Return .Null.

	ENDFUNC
ENDDEFINE