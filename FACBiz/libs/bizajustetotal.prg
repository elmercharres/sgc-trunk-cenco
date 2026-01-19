#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#include "Libs\Facturacion.H"
             
**************************************************************************************
define class BizAjusteTotal as  BizFACTotValorizacion
**************************************************************************************
	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = 'AjusteTotal'
	DataServer = 'FAC'
	PrefijoSp  = 'FACAjusteTotal_'

	NomTablaFijo = "AjusteTotalVal"
	NomTablaVariable = "AjusteTotalValVar"

	DataServerMAN = "MAN"
	PrefijoSpMAN = "MANFACValTotal_"
	MANModificado = "E"

	ForzarSubEnt = "AjusteArti"	
	
	* Array de nombres de las subentidades POSIBLES
	Protected NomSubEnt[1]
	NomSubEnt[1] = "AjusteArti"


	*===================================================================	
	Function CargarAjusteAutomatico()
	*===================================================================
		Local loRsFijo As Adodb.Recordset, loRsVar As Adodb.Recordset
		Local lnTotalAjuste
		Local loCampo As ADODB.Field
		Local lnDif 
		
		loRsFijo 	= This.Res.GetRs(This.NomTablaFijo)
		loRsFijo.AddNew 

		loRsVar		= This.Res.GetRs(This.NomTablaVariable)

		lnTotalAjuste = 0
	
		Select CurAjuste
		Scan 
			lnDif = CurAjuste.ProImporte - CurAjuste.EmpImporte
			If FijoVar = "F"
				loRsFijo.Fields(Alltrim(CurAjuste.NomCampo)).Value = lnDif
			Else
				loRsVar.AddNew
				loRsVar.Fields("IdConcepto").Value  	= CurAjuste.IdConcepto
				loRsVar.Fields("Importe").Value  		= lnDif
				loRsVar.Fields("ImporteBase").Value		= 0
			EndIf
			lnTotalAjuste = lnTotalAjuste + lnDif
		EndScan
		
		* Guardo el total acumulado en el campo total
		loRsFijo.Fields("TOTALIMP").Value = lnTotalAjuste
		
		For Each loCampo in loRsFijo.Fields
			If Lower(right(Alltrim(locampo.Name),3)) == 'imp' and IsNull(loRsFijo.Fields(locampo.Name).value)
				loRsFijo.Fields(locampo.Name).value = 0
			EndIf
		Next			

		loCampo	 = Null
		loRsFijo = Null
		loRsVar  = Null
	
		Return ''
	EndFunc
		
EndDefine
             