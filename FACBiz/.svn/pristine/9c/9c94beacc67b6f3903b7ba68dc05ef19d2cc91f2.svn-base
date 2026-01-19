#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"

**************************************************************************************
define class BizSUGAjustePR as CBizDetalleEnt
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE

	NomEntidad = "SugAjustePR"
	DataServer = "FAC"
	PrefijoSp = "FACSugAjustePR_"
	
	*=====================================================================
	Function LeerxBoleto(lnIdbSugAj, lnIdMovSugAj, lnIdbP, lnIdMovP, lnId, lcScanning, lnUxB, lnCantidad, lcPD)
	*=====================================================================
		*!*	Lee los PR que podrían relacionarse con la sugerencia de ajuste
		* Llama a BizFacProvPRLeerN - LeerN( lnIdb,lnIdMovP)
		***************************************************************************************************************
		* Modificacion por : Jhon valer - Baufest
		* Fecha            : 23/09/2019
		* Mantis           : 32511
		* Descripcion      : Se cambia el campo NroComp del cursor Recep. numeric(12) >> numeric(13)
		***************************************************************************************************************
		Local lcXmlPartes, lcXmlSGL, lbPrimero, lnCantAjustar
		Local loRs as adodb.recordset
		Local loRsCab as adodb.recordset
		
		Local lnContRecep 

		Create CURSOR Recep(Idb I, IdMov I, FhGeneracion D,;
					IdTipoCompDet I, CompDet C(50), NroComp N(13), CantTotal N(10,3)) && 23/09/2019 jv

		With This.CrearNuevaent("FACProv")
			lcXmlPartes = .ObtenerXMLPartes("Partes", lnIdbP, lnIdMovP)
		EndWith

		If This.IsOK
			*!*	Llama al servicio de Sgl que devuelve los PR en los cuales existe el Articulo/Scanning/uxb
		*!* 02/04/2003 
		*!* Se modificó el servicio SGL.Recepción.ListarPRxArti para que en 
		*!* el caso de que el lcXmlSGL esté vacío, no aplique ningún filtro. 
		*!* En ese caso el Artículo fue agregado en el Ajuste por Cantidad 
		*!* directamente desde la OC, sin que esté en el BP ni en ninguno 
		*!* de los Parte asociados al BP. 
			lcXmlSGL = This.InvocarOtraApp( , "SGL", "Recepcion", "ListarPRxArti", lnId, lcScanning, lnUxB, lcXmlPartes, "Partes")
		EndIf
		
		* Levanta el XMl de SGL al Cursor Recep
		If This.IsOk
			With This.Global.GetResource()
				.defaulttabletype = "C"
				.Load(lcXmlSGL)
			EndWith
		EndIf

		If This.IsOk
			This.NuevoV()
		EndIf

*------------------------------------------------------------------------------
*		Pablo / 15-07-2002
*		Si no es un PD poner el UxB en 1 para que el MOD() siempre de correcto
*------------------------------------------------------------------------------
		If lcPD == "N"
			lnUxB = 1
		EndIf

		If This.IsOk
			lnCantAjustar = lnCantidad
			loRs = This.res.GetRs(This.NomTabla)

			lbPrimero = .T.
			Select Recep
			Scan
				loRs.AddNew 
				loRs.Fields("Idb").Value			= lnIdbSugAj
				loRs.Fields("IdMovSugAj").Value		= lnIdMovSugAj
				loRs.Fields("IdbPR").Value 			= Recep.Idb
				loRs.Fields("IdMovPR").Value 		= Recep.IdMov
				loRs.Fields("FhGeneracion").Value 	= Recep.FhGeneracion
				loRs.Fields("IdTipoCompDet").Value 	= Recep.IdTipoCompDet
				loRs.Fields("CompDet").Value 		= Recep.CompDet
				loRs.Fields("NroComp").Value 		= Recep.NroComp
				loRs.Fields("CantRecibida").Value 	= Recep.CantTotal
*------------------------------------------------------------------------------
*				Pablo / 15-07-2002
*				Ir aplicando las cantidades de las sugerencias de ajuste
*				teniendo en cuenta el UxB
*-INICIO-----------------------------------------------------------------------
				If lnCantAjustar <> 0
					If lnCantAjustar < 0
*!*						Si la cantidad a ajustar dejaria el total en negativo
*!*						ajustar como maximo el total del PR para dejarlo en cero
						If Abs( lnCantAjustar ) > loRs.Fields("CantRecibida").Value
							lnCantAjustar = ( loRs.Fields("CantRecibida").Value * -1 )
						EndIf

*!*						Ajustar la cantidad contra el UxB
						If Not Empty( Mod( Abs( lnCantAjustar ), lnUxB ) )
							lnCantAjustar = ( lnCantAjustar + Mod( Abs( lnCantAjustar ), lnUxB ) )
						EndIf

*!*						Si es el unico o el ultimo, colocar TODO el resto aun cuando 
*!*						no de el multipo del UxB.
						If Reccount( "Recep" ) = 1 or ( Recno( "Recep" ) = Reccount( "Recep" ) )
							lnCantAjustar = lnCantidad
						EndIf
					EndIf

*!*					Sugerir la cantidad del ajuste.
					loRs.Fields("CantAjustada").Value = lnCantAjustar

*!*					Volver a calcular la cantidad restante
					lnCantAjustar = ( lnCantidad - lnCantAjustar )
					lnCantidad = lnCantAjustar
				EndIf
*-FINAL------------------------------------------------------------------------

*!*					If lbPrimero 
*!*						loRs.Fields("CantAjustada").Value 	= lnCantidad
*!*						lbPrimero = .F.
*!*					Else
*!*						loRs.Fields("CantAjustada").Value 	= 0
*!*					Endif
			EndScan
			loRs.UpdateBatch 

*			If lnCantAjustar > 0
*				This.Err.SetFrom( , "La cantidad a ajustar es errornea." )
*			EndIf
		EndIf

		lcXmlPartes	= Null
		lcXmlSGL	= Null
		loRs		= Null
		USE IN Recep

		Return This.IsOk
	EndFunc	
	
	*=====================================================================
	Function GenerarXMLPartes(lcTag, lnId, lcScanning, lnUxB, ;
				lnIdMotivo, lnIdCuenta, lnSigno, lcIdArticulo, lnIdStock)
	*=====================================================================
		Local loRs as ADODB.Recordset 
		LOCAL lcXml
		
		Create Cursor SugAjPartes(Id I, Scanning C(20), UxB I, IdMotivo I, ;
					IdbAsoc I, IdMovAsoc I, Cantidad N(15,3), IdCuenta I, Signo I, ;
					IdArticulo C(8), IdStock I, IdTipoCompDetAsoc I)
		
		loRs = This.Res.Getrs(This.NomTabla)	
		If loRs.RecordCount > 0 
			DO While Not loRs.EOF
				Select SugAjPartes
				Append Blank 
				Replace Id 					with lnId
				Replace Scanning 			with lcScanning
				Replace	UxB 				with lnUxB
				Replace IdMotivo 			with lnIdMotivo
				Replace	IdCuenta 			with lnIdCuenta
				Replace	Signo 				with lnSigno
				Replace idbAsoc				with loRs.Fields("IdbPr").Value 
				Replace idMovAsoc 			with loRs.Fields("IdMovPr").Value 
				Replace cantidad 			with loRs.Fields("CantAjustada").Value 
				Replace IdArticulo			with lcIdArticulo
				Replace IdStock 			with lnIdStock
				Replace IdTipoCompDetAsoc	with loRs.Fields("IdTipoCompDet").Value
				loRs.MoveNext 
			EndDo
		EndIf
		
		With This.Global.GetResource()
			.AddCursor("SugAjPartes", lcTag)
			.ReqFormats = "TS.ATT"			
			lcXml = .Save()
		EndWith
		
		loRs = Null
		USE IN SugAjPartes

		Return lcXml
	EndFunc
	
EndDefine