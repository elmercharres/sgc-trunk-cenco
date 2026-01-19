#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"

**************************************************************************************
define class BizNotaReten as CBizDetalleEnt
**************************************************************************************
	DataServer = "FAC"
	PrefijoSp  = "FACNotaReten_"
	NomEntidad = "NotaReten"

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANRetencion_"	
	
	Protected MANModificado 
	MANModificado = "N"

	*===================================================================
	Function InsertarTmpSubEnt(lnIdTipoComp, lnIdb, lnIdMov)
	*===================================================================
	* Override
		Local loSubEnt
		Local loRs as Adodb.Recordset
			
		If This.IsOk
			loRs = This.Res.GetRs(This.NomTabla)
			If loRs.RecordCount > 0
				loRs.UpdateBatch
				With This.Global.GetCmd( This.DataServerMan, This.PrefijoSPMan)
			    	If Not .ExecuteWithRs( "InsertarXML", loRs, This.IdTemp, lnIdTipoComp, lnIdb, lnIdMov, This.MANModificado)
			    		This.Err.SetFrom( .Err, .Err.Value)
			   		EndIf
				EndWith
			EndIf
		EndIf

		If This.IsOk And This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				loSubEnt.InsertarTmpSubEnt(lnIdTipoComp, lnIdb, lnIdMov)
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				EndIf
			Next
		Endif

		loRs = Null
		loSubEnt = Null
		
		Return This.IsOk
	EndFunc
	
			
	**********************************************************************************
	Function AsignarClave(lnIdTipoComp, lnIdb, lnIdInterno) 
	**********************************************************************************
		Local loRsDet, loSubEnt

		If This.IsOk and This.Res.IsTable(This.NomTabla)
			loRsDet = This.Res.GetRs(This.NomTabla)
			If loRsDet.RecordCount > 0
				loRsDet.MoveFirst
				Do while not loRsDet.EOF
					loRsDet.Fields("IdTipoComp").Value  = lnIdTipoComp 
					loRsDet.Fields("Idb").Value 		= lnIdb 
					loRsDet.Fields("IdNota").Value 		= lnIdInterno 
					loRsDet.MoveNext
				EndDo
			EndIf 
		EndIf
			
		loRsDet = Null
		
		*----------------------------------------------------------------------------------
		*-- Asigna Id recursivamente
		*----------------------------------------------------------------------------------		
		*-- completa clave hdr a los detalles que se agregen
		If This.IsOk And This.SubEntCount > 0
			For Each loSubEnt In This.SubEnt
				loSubEnt.AsignarClave(lnIdTipoComp, lnIdb, lnIdInterno) 
				If Not loSubEnt.IsOk
					This.Err.SetFrom( loSubEnt.Err, loSubEnt.Err.Value)
					Exit
				EndIf
			Next
		Endif

		loSubEnt = Null
		*----------------------------------------------------------------------------------
	EndFunc

	*===================================================================
	Function CargarRetencionesNota()
	*===================================================================
		Local loRsReten as Adodb.Recordset
		Local lcXml, lcxmltag, lcXmlReten, loRsAsoc as Adodb.Recordset
		Local lnIdbDoc, lnIdMovDoc, lbSinAsoc, lcTag, lcXmlRetFac, lcRetFacStruct
		Local loResFact, lnIdTipoComp, lnIdb, lnIdNota
		Local LCXMLASOC

		lcXml = ''
		lcXmlAsoc = ''
		lcXmlReten = ''
		lbSinAsoc = .F.
	
		*-- Cabecera
		If This.Res.IsTable("FACNdNcProv") && Notas Proveedor
			lcXml = This.Res.Save("FACNdNcProv")
			lcxmltag = "FACNdNcProv"
		Else
			If This.Res.IsTable("FACNdNcEmp") && Notas Empresa
				lcXml = This.Res.Save("FACNdNcEmp")
				lcxmltag = "FACNdNcEmp"
			EndIf
		EndIf

		*-- En caso que la Nota este asociada a una factura se toman las retenciones de esta última
		*-- Por definición la Nota por descarga no aplica retención si la factura es correcta
		If This.Res.IsTable("NotaDoc") and Not Empty(lcXml)
			loRsAsoc = this.res.getrs("NotaDoc")
			If loRsAsoc.RecordCount > 0  
				loRsAsoc.MoveFirst 
				If loRsAsoc.Fields("IdTipoCompDoc").Value = TIPOCOMP_BOLETOPAGO
						lnIdTipoComp = loRsAsoc.Fields("IdTipoComp").Value && IdTipoComp de la Nota
						lnIdb		 = loRsAsoc.Fields("Idb").Value && Idb de la Nota
						lnIdNota	 = loRsAsoc.Fields("IdNota").Value && IdMov de la Nota

						lnIdbDoc = loRsAsoc.Fields("IdbDoc").Value && Idb del Boleto de Pago
						lnIdMovDoc = loRsAsoc.Fields("IdMovDoc").Value && IdMov del Boleto de Pago
						
						loResFact = This.global.getresource()
						loResFact.Reqformats = "TS.ATT"
						With This.CrearNuevaEnt("FACProvTotProvReten", loResFact)
							lcXmlRetFac = .ListarReten(lnIdbDoc, lnIdMovDoc)
							If Not .IsOk
								This.Err.SetFrom(.Err, .Err.Value )
							EndIf
						EndWith
						loResFact = Null
						
						lcRetFacStruct = "Idb I, IdMov I, IdImpTipo I, IdImp I"
						With This.Global.GetResource()
							.SetTableDef( 0, , ,"Retenciones", lcRetFacStruct)
							.defaulttabletype = 'C'
							.ReqFormats = 'TS.ATT'
							.Load(lcXmlRetFac)
	
							If Not This.IsOk
								This.Err.SetFrom(.Err, .Err.Value )
							Else
								.ReqFormats = 'DS.ADO'
								lcXmlReten = .Save()
								If Used ("Retenciones")
									USE in Retenciones
								EndIf
							EndIf
						EndWith 
				Else
					lbSinAsoc = .T.
				EndIf
			Else
				lbSinAsoc = .T.
			EndIf
		EndIf
			
		If This.IsOk and lbSinAsoc and Not Empty(lcXml)
			*-- Obtiene un detalle de las retenciones que se aplican al comprobante
			With This.CrearNuevaEnt("Retencion")
				lcXmlReten = .CargarRetenciones(lcXml, lcxmltag)
				If Not .IsOk
					This.Err.SetFrom(.Err, .Err.Value )
				EndIf
			EndWith
		EndIf

		If This.IsOk and Not Empty(lcXmlReten) 
			This.XmltoRes (lcXmlReten)
			loRsReten = This.Res.GetRs(This.NomTabla)
			With This.res.GetRs("Retenciones")
				If .Recordcount > 0
					.Movefirst
					DO While not .EOF
						loRsReten.AddNew
						loRsReten.Fields("IdTipocomp").Value			= Iif ( lbSinAsoc, .Fields("IdTipoComp").Value, lnIdTipoComp)
						loRsReten.Fields("Idb").Value					= Iif ( lbSinAsoc, .Fields("Idb").Value, lnIdb)
						loRsReten.Fields("IdNota").Value				= Iif ( lbSinAsoc, .Fields("IdMov").Value, lnIdNota)
						loRsReten.Fields("IdImpTipo").Value	 			= .Fields("IdImpTipo").Value 
						loRsReten.Fields("IdImp").Value	 				= .Fields("IdImp").Value 
						.MoveNext		
					EndDo
				EndIf
			EndWith 
			loRsReten.UpdateBatch
		EndIf

		loRsReten = Null
		loRsAsoc = Null
		
		Return This.IsOk
	EndFunc
	
EndDefine
             
             