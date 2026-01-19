#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
define class BizFACProvTotProvReten as BizFACTotValorizacion
**************************************************************************************
	NomEntidad = "FACProvTotProvReten"
	DataServer = "FAC"
	PrefijoSp  = "FACProvTotProvRet_"

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANRetencion_"	

	NomTablaFijo = ""
	NomTablaVariable = ""

	Protected MANModificado
	MANModificado = "P"

	*===================================================================		
	Function LeerN(lnIdTipoComp, lnIdb, lnIdMov)
	*===================================================================		
		If Not This.ProcLeer( "LeerN", lnIdTipoComp, lnIdb, lnIdMov)
			This.Err.SetFrom( This.Err)
		EndIf 

		Return This.IsOk
	EndFunc

	*===================================================================
	Function CalcularTotal()
	*===================================================================
		Return This.IsOk
	EndFunc
	*===================================================================
	Function CotizaraBase(pnCotizacion)
	*===================================================================
		Return This.IsOk				
	EndFunc

*===================================================================
* Carga las Retenciones de la Factura 
	Function CargarRetencionesFac (lnIdTipoComp, lnIdb, lnIdMov)
*===================================================================
		Local loRsReten as Adodb.Recordset
		Local lcXml, lcXmlReten, lcXmlArt

		lcXml = ''
		lcXmlArt = ''
				
		*-- Cabecera
		If This.Res.IsTable("FACProvS")
			lcXml = This.Res.Save("FACProvS")
		EndIf
		
		If This.Res.IsTable("TraerxArtVal")
			lcXmlArt = This.Res.Save("TraerxArtVal")
		EndIf
				
		If This.IsOk and Not Empty(lcXml) and Not Empty(lcXmlArt)		
			*-- Obtiene un detalle de las retenciones que se aplican al comprobante
			With This.CrearNuevaEnt("Retencion")
				lcXmlReten = .CargarRetenciones(lcXml, "FACProvS", lcXmlArt, "TraerxArtVal" )
				If Not .IsOk
					This.Err.SetFrom(.Err, .Err.Value )
				EndIf
			EndWith

			If This.IsOk
				This.XmltoRes (lcXmlReten)
				loRsReten = This.Res.GetRs(This.NomTabla)
				With This.res.GetRs("Retenciones")
					If .Recordcount > 0
						.Movefirst
						DO While not .EOF
							loRsReten.AddNew
							loRsReten.Fields("Idb").Value					= .Fields("Idb").Value
							loRsReten.Fields("IdMovP").Value				= .Fields("IdMov").Value
							loRsReten.Fields("IdImpTipo").Value	 			= .Fields("IdImpTipo").Value 
							loRsReten.Fields("IdImp").Value	 				= .Fields("IdImp").Value 
							.MoveNext		
						EndDo
					EndIf
				EndWith 
			EndIf
		EndIf
			
		loRsReten = Null

		Return This.IsOk
	EndFunc
	

*===================================================================
* Lista las retenciones de una Factura 
	Function ListarReten(lnIdb, lnIdMov)
*===================================================================
		If This.ProcListar("ListarReten", lnIdb, lnIdMov)
			Return This.Res.Save()
		Endif

		Return This.IsOk

	EndFunc

EndDefine


