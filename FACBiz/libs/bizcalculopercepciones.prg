******************************************************************************************
* Clases que implementan el cálculo de las percepciones
******************************************************************************************
#include 'GeneralSha\Libs\Comun.H'
#include 'GeneralBiz\Libs\BizEnt.H'
#include "Libs\Facturacion.H"

******************************************************************************************
* Clase base de las retenciones
* Implementa todos los métodos usados por todas
* Provee el método abstracto Calcular, donde cada subclase debe realizar su cálculo
* ATENCION: debería derivar de CBiz y no CBizEnt, porque no es conceptualmente una
*	entidad. Está así porque necesita el InvocarOtraApp que debería estar en CBiz
*	y está en CBizEnt.
******************************************************************************************
Define Class bizPercepcion As CBizEnt

	Protected NombreCursorPercepcion, NombreCursorConceptosFijos, NombreCursorCategIva 
	NombreCursorPercepcion = "_Percepciones"
	NombreCursorConceptosFijos = "ConceptosFijos"
	NombreCursorCategIva = "CategoriaIVA"

*===================================================================
	Procedure Calcular(toRes)
*===================================================================
* Método abstracto
* Calcula el monto retenido de la retención descripta en el registro
* actual del _RetxDoc
* Inserta el resultado en el cursor _Percepciones
* - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Local lnMontoPercepcion

	This.Res = toRes
	This.CalcularPercepcion(@lnMontoPercepcion)
	If This.IsOk And (lnMontoPercepcion > 0)
		This.InsertarResultado(lnMontoPercepcion)
	EndIf
Endproc
*===================================================================

*===================================================================
	Protected Procedure CalcularPercepcion(lnMontoPercepcion)
*===================================================================
* Método abstracto
* Calcula el monto retenido de la retención descripta en el registro
* actual del _RetxDoc o _RetxDocArti
* Devuelve el resultado en los parámetros, que deben pasarse por referencia
* - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Endproc
*===================================================================

*===================================================================
	Protected Proc InsertarResultado(tnMontoPercepcion)
*===================================================================
* Inserta para cada concepto el monto obtenido en el calculo
			Append Blank In ConceptosVar 
			Replace IdConcepto	With Evaluate(This.NombreCursorPercepcion + '.IdImpTipo'), ;
					Importe 	With tnMontoPercepcion ;
			In ConceptosVar

		Endfunc
*===================================================================

*===================================================================
	Protected Function PercepcionAplicableSegunMontoPercibido(tnMontoPercepcion)
*===================================================================
* Si la percepción tiene un mínimo de base imponible para el cual debe
* aplicarse, compara y se fija si debe aplicarse
* - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.PercepcionAplicable(tnMontoPercepcion, "I")
	Endfunc
*===================================================================

*===================================================================
	Protected Function PercepcionAplicable(tnMonto, tcTipo)
*===================================================================
* Si la percepción tiene un mínimo del tipo tcTipo para el cual debe
* aplicarse, compara y se fija si debe aplicarse
* - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcComparacion

		lcComparacion = Evaluate(This.NombreCursorPercepcion + '.Comparacion')
		If Not Isnull(lcComparacion)
			If lcComparacion == tcTipo
				lcComparacion = "tnMonto " + Alltrim(Evaluate(This.NombreCursorPercepcion + '.TipoComparacion')) + Space(1) + This.NombreCursorPercepcion + ".MontoMin"
				Return Evaluate(lcComparacion)
			Endif
		Endif
		Return .T.
	Endproc
*===================================================================

*===================================================================
	Protected Function PercepcionAplicableSegunBaseImponible(tnBaseImponible)
*===================================================================
* Si la retención tiene un mínimo de base imponible para el cual debe
* aplicarse, compara y se fija si debe aplicarse
* - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.PercepcionAplicable(tnBaseImponible, "B")
	Endfunc
*===================================================================

*===================================================================
	Protected Function AplicarPromocion(tnMonto)
*===================================================================
* Aplica el porcentaje de promoción que se trajo de MNP
* Se trae solo si corresponde la promoción a la fecha
* MontoRetenido = BI * %Alicuota * (1 - %Promocion)
* - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lnPorcentaje

		lnPorcentaje =  Evaluate(This.NombreCursorPercepcion + '.Porcentaje')
		If Not Isnull(lnPorcentaje )
			If lnPorcentaje  > 0
				tnMonto= This.RedondearMonto(tnMonto * (1 - lnPorcentaje  / 100))
			Endif
		Endif
		Return tnMonto
	Endfunc
*===================================================================

*===================================================================
	Protected Function RedondearMonto(tnMonto)
*===================================================================
* Redondea un monto a 2 decimales
* - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return Round(tnMonto,2)
	Endfunc
*===================================================================

*===================================================================
	Protected Function AplicarConvenioMultilateral(tnMonto)
*===================================================================
* Aplica el porcentaje de convenio multilateral
* - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lnPorcentaje, lcAplicarConvenio, lnResult

		lnResult = tnMonto
		lcAplicarConvenio =  Evaluate(This.NombreCursorPercepcion + '.Convenio')
		If lcAplicarConvenio == "S"
			lnPorcentaje=  Evaluate(This.NombreCursorPercepcion + '.ConvenioPorc')
			lnResult = lnResult *  lnPorcentaje  / 100
		Endif
		Return lnResult
	Endfunc
*===================================================================

*===================================================================
	Protected Function Alicuota()
*===================================================================
* Alícuota a aplicar
* - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return Evaluate(This.NombreCursorPercepcion + '.Alicuota')
	Endfunc
*===================================================================

*===================================================================
	Protected Function MontoPercibido(lnBaseImponible, lnAlicuota)
*===================================================================
* Devuelve el monto a retener
* - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RedondearMonto(lnBaseImponible * lnAlicuota / 100)
	Endfunc
*===================================================================

*===================================================================
	Protected Function CFactSImp()
*===================================================================
* Monto Sin Impuestos de la Factura
* - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return Evaluate(This.NombreCursorConceptosFijos + '.CFactSImp')
	Endfunc
*===================================================================

*===================================================================
	Protected Function IVA()
*===================================================================
* Monto Sin Impuestos de la Factura
* - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return Evaluate(This.NombreCursorConceptosFijos + '.IVA')
	Endfunc
*===================================================================

*===================================================================
	Protected Function IVAExento()
*===================================================================
* Monto Sin Impuestos de la Factura
* - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return Evaluate(This.NombreCursorConceptosFijos + '.IVAExento')
	Endfunc
*===================================================================

Enddefine

******************************************************************************************
* Clase abstracta de las Percepciones por Comprobante
******************************************************************************************
Define Class bizPercepcionxDoc As bizPercepcion

*===================================================================
	Protected Procedure CalcularPercepcion(tnMontoPercepcion)
*===================================================================
		Local lnBaseImponibleConConvenioAplicado

		tnMontoPercepcion = 0	&& Para que si no se retiene, salga con 0

		tnBaseImponible = This.BaseImponible()
		If Not This.IsOk
			Return
		Endif

		If This.PercepcionAplicableSegunBaseImponible(tnBaseImponible)
			If This.IsOk

				lnBaseImponibleConConvenioAplicado = This.AplicarConvenioMultilateral(tnBaseImponible)
				If Not This.IsOk
					Return
				Endif

				tnAlicuota = This.Alicuota()
				If Not This.IsOk
					Return
				Endif

				tnMontoPercepcion = This.MontoPercibido(lnBaseImponibleConConvenioAplicado, tnAlicuota)
				If Not This.IsOk
					Return
				Endif

				If This.PercepcionAplicableSegunMontoPercibido(tnMontoPercepcion)
					If This.IsOk
						tnMontoPercepcion = This.AplicarPromocion(tnMontoPercepcion)
					Endif
				Else
					tnMontoPercepcion = 0
				Endif
			Endif
		Endif

	Endproc
*===================================================================

Enddefine

*******************************************************************************************
* Percepción de IVA por Comprobante
*******************************************************************************************
Define Class BizPercepIVA as bizPercepcionxDoc

*===================================================================
	Protected Function BaseImponible ()
*===================================================================
		Local lnBaseImponible 
		
		lnBaseImponible = This.CFactSImp()
		
		Return lnBaseImponible

	EndFunc

EndDefine

*******************************************************************************************
* Percepción de IVA CNI (Cliente no Identificado) por Comprobante
*******************************************************************************************
Define Class BizPercepIVACNI as bizPercepcionxDoc

*===================================================================
	Protected Function BaseImponible ()
*===================================================================
		Local lnBaseImponible
		
		lnBaseImponible = This.CFactSImp() + This.IVA()
		
		Return lnBaseImponible

	EndFunc

EndDefine

*******************************************************************************************
* Percepción de IIBB por Comprobante
*******************************************************************************************
Define Class BizPercepIIBB as bizPercepcionxDoc

*===================================================================
	Protected Function MontoPercepcionIVA()
*===================================================================
* Monto Percepcion IVA
* - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcAlias, lnMontoPercepcion 
		
		lcAlias = "ConceptosVar"

		Select &lcAlias
		Locate for IdConcepto = PERCEP_IVA_CLI
		If Found ()
			lnMontoPercepcion = Evaluate('ConceptosVar' + '.Importe')
		Else 
			lnMontoPercepcion = 0		
		EndIf

		Return lnMontoPercepcion
	Endfunc
*===================================================================

*===================================================================
	Protected Function BaseImponible ()
*===================================================================
		Local lnCatIvaCliente, lnBaseImponible
		
		lnCatIvaCliente = Evaluate(This.NombreCursorCategIva + '.IdCategIva')
		
		lnBaseImponible = 0

		DO Case  
			Case lnCatIvaCliente = IVA_EXENTO
				lnBaseImponible = This.BaseImponibleExentos ()

			Case lnCatIvaCliente = IVA_NO_RESPONSABLE
				lnBaseImponible = This.BaseImponibleNoResp ()

			Case lnCatIvaCliente = RESPONSABLE_INSCRIPTO
				lnBaseImponible = This.BaseImponibleRespIns ()

			Case lnCatIvaCliente = AGENTE_RETENCION
				lnBaseImponible = This.BaseImponibleAgenteRet ()

			Case lnCatIvaCliente = RESPONSABLE_MONOTRIBUTO
				lnBaseImponible = This.BaseImponibleMonot ()

			Case lnCatIvaCliente = SUJETO_NO_CATEGORIZADO
				lnBaseImponible = This.BaseImponibleCliNoCateg ()

			Otherwise 
				This.Err.SetNew(1, "Error en la categoria de IVA del Cliente" + Transform(tnIdMov))
		EndCase 
		
		Return lnBaseImponible

	EndFunc



*===================================================================
	Protected Function BaseImponibleExentos ()
*===================================================================
		Local lnBaseImponible
			
		lnBaseImponible = This.CFactSImp() + This.IVA() + This.IVAExento() + This.MontoPercepcionIVA()
		
		Return lnBaseImponible

	EndFunc	
	
*===================================================================
	Protected Function BaseImponibleNoResp ()
*===================================================================
		Local lnBaseImponible
			
		lnBaseImponible = This.CFactSImp() + This.IVA() + This.IVAExento() + This.MontoPercepcionIVA()
		
		Return lnBaseImponible

	EndFunc	

*===================================================================
	Protected Function BaseImponibleRespIns ()
*===================================================================
		Local lnBaseImponible
			
		lnBaseImponible = This.CFactSImp() 
		
		Return lnBaseImponible

	EndFunc	

*===================================================================
	Protected Function BaseImponibleAgenteRet ()
*===================================================================
		Local lnBaseImponible
			
		lnBaseImponible = This.CFactSImp() 
		
		Return lnBaseImponible

	EndFunc	

*===================================================================
	Protected Function BaseImponibleCliNoCateg ()
*===================================================================
		Local lnBaseImponible
			
		lnBaseImponible = This.CFactSImp() + This.IVA() + This.IVAExento()
		
		Return lnBaseImponible

	EndFunc	

*===================================================================
	Protected Function BaseImponibleMonot ()
*===================================================================
		Local lnBaseImponible
			
		lnBaseImponible = This.CFactSImp() + This.IVA() + This.IVAExento() + This.MontoPercepcionIVA()
		
		Return lnBaseImponible

	EndFunc	

EndDefine

*******************************************************************************************
* Percepción de IIBB Mendoza
*******************************************************************************************
Define Class BizPercepIIBBMza as BizPercepIIBB

*===================================================================
	Protected Function BaseImponibleExentos ()
*===================================================================
		Local lnBaseImponible
			
		lnBaseImponible = This.CFactSImp() + This.IVA() + This.IVAExento() 
		
		Return lnBaseImponible

	EndFunc	
	
*===================================================================
	Protected Function BaseImponibleNoResp ()
*===================================================================
		Local lnBaseImponible
			
		lnBaseImponible = This.CFactSImp() + This.IVA() + This.IVAExento() 
		
		Return lnBaseImponible

	EndFunc	

*===================================================================
	Protected Function BaseImponibleMonot ()
*===================================================================
		Local lnBaseImponible
			
		lnBaseImponible = This.CFactSImp() + This.IVA() + This.IVAExento() 
		
		Return lnBaseImponible

	EndFunc	
EndDefine

