* Clase Padre para manejo de una SubEntidad

#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "GeneralBiz\Libs\Facturacion.H"

**************************************************************************************
Define Class BizNotaDoc As CBizDetalleEnt
	**************************************************************************************
	NomEntidad = "NotaDoc"
	DataServer = "FAC"
	PrefijoSp  = "FACNotaDoc_"

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANDocAsoc_"

	Protected MANModificado
	MANModificado = "N"


	*===================================================================
	Function InsertarTmpSubEnt(lnIdTipoComp, lnIdb, lnIdMov)
	*===================================================================
	* Override
		Local loRs As Adodb.Recordset

		If This.IsOK
			loRs = This.Res.GetRs(This.NomTabla)
			If loRs.RecordCount > 0
				loRs.UpdateBatch
				With This.Global.GetCmd( This.DataServerMAN, This.PrefijoSpMAN)
					If Not .ExecuteWithRs( "InsertarXML", loRs, This.IdTemp, lnIdTipoComp, lnIdb, lnIdMov, This.MANModificado)
						This.Err.SetFrom( .Err, .Err.Value)
					Endif
				Endwith
			Endif
		Endif
		loRs = Null
		
		Return Iif(This.IsOK, '', Null)
	Endfunc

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


*!*		*===================================================================
*!*		Function Validar( lnTipoVal )
*!*		*===================================================================
*!*		* Validar que el ningún Comprobante este pago en la Cta. Cte.
*!*		*-------------------------------------------------------------------
*!*			Local loRsSubEnt As Adodb.Recordset
*!*			Local loRsCtaCte As Adodb.Recordset
*!*			Local lnIdTipoCompDoc, lnIdBDoc, lnIdMovDoc	,;
*!*				llComprobantePago, loResAux, llValidar, lcXml

*!*	*!*		De modo predeterminado no hay ningun documento que asociar
*!*			llValidar = .F.

*!*			If This.IsOK
*!*				With This.Res.GetRs( This.NomTabla )
*!*	*!*				Solo se valida contra la Cta.Cte si se trate de una 
*!*					If	( .RecordCount = 1 ) And	;
*!*						( .Fields( "IdTipoComp" ).Value <> TIPOCOMPDET_NOTAS_PF_NDM )
*!*						llValidar = .T.
*!*						.MoveFirst
*!*						lnIdTipoCompDoc	= .Fields( "IdTipoCompDoc" ).Value
*!*						lnIdBDoc		= .Fields( "IdBDoc" ).Value
*!*						lnIdMovDoc		= .Fields( "IdMovDoc" ).Value
*!*					Endif
*!*				Endwith
*!*			Endif

*!*			If This.IsOK And llValidar
*!*	*!*			Instanciar y configurar el resource auxiliar.
*!*				loResAux = This.Global.GetResource()
*!*				loResAux.DefaultTableType = "R"
*!*				loResAux.ReqFormats = "DS.ADO"

*!*	*!*			Instanciar la Entidad de CtaCte y llamar al servicio
*!*				With This.CrearNuevaEnt( "CtaCte", loResAux )
*!*					If Not .IsOK
*!*						This.Err.SetFrom( .Err, .Err.Value )
*!*					Endif
*!*					lcXml = .i_LeerXComp( lnIdTipoCompDoc, lnIdBDoc, lnIdMovDoc )
*!*					If Not .IsOK
*!*						This.Err.SetFrom( .Err, .Err.Value )
*!*					Endif
*!*				Endwith
*!*			Endif

*!*			If This.IsOK And llValidar
*!*				loRsSubEnt = loResAux.GetRs( "CtaCte" )
*!*				Do Case
*!*					Case loRsSubEnt.RecordCount = 0
*!*						This.Err.SetNew( ,"No se puede obtener la información de "	;
*!*							+ "la Cta. Cte del Comprobante a asociar." )
*!*					Case loRsSubEnt.RecordCount = 1
*!*						*!*					Si tiene la fecha de Cancelacion, esta pagado
*!*						llComprobantePago = Not Isnull( loRsSubEnt.Fields( "FhCancel" ).Value )
*!*					Otherwise
*!*						This.Err.SetNew( ,"Error de integridad de datos." )
*!*				Endcase
*!*			Endif

*!*			If This.IsOK And llValidar And llComprobantePago
*!*				*!*			Si el comprobante fué pagado, mostrar el error.
*!*				This.Err.SetNew( ,"El Comprobante ha sido pagado." )
*!*			Endif

*!*	*!*		Liberar los objetos de la memoria.
*!*			loRsSubEnt	= Null
*!*			loRsCtaCte	= Null
*!*			loResAux	= Null

*!*			Return ( llComprobantePago )
*!*		Endfunc


Enddefine
