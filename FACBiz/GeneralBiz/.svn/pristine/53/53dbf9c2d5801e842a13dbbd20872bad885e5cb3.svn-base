***********************************************************************************
* bizASCCuenta.Prg
* Codificación de las cuentas contables al plan de cuentas especificado en JDE
***********************************************************************************

#include "GeneralSha\Libs\ADO.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"

**************************************************************************************
Define class bizASCCuenta as CBizEntSimple
**************************************************************************************

	NomEntidad = "ASCCuenta"			
	DataServer = "ASC"			
	PrefijoSp = "ASCCuenta_"	

	*===================================================================
	* Insertar
	* - - - - -
	* Inserta una cuenta contable
	*
	* Input:
	* Asiento (Ej: COMPRAS, MOTIVO, etc.)
	* Cuenta objeto: parte del medio de la cuenta de JDE
	*
	* Output:
	* IdCuenta
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Function Insertar (lcCuentaObj, lcAsiento)
		
		Local lnIdCuenta
		* Verifica que la cuenta exista en JDE		
		If This.ExisteCuentaObjEnJDE(lcCuentaObj)

			* Intenta leer la cuenta si ya existe entre nuestas cuentas
			lnIdCuenta = This.LeerIdCuenta(lcCuentaObj, lcAsiento)
			* Si no existe, la inserta
			If lnIdCuenta = 0 And This.IsOk
				lnIdCuenta = This.DoInsertar(lcCuentaObj, lcAsiento)
			Endif
			Return lnIdCuenta
			
		Else
			If This.Err.Value = 0
				This.Err.SetNew(,"La cuenta no existe en el plan de cuentas de JDE")	
			Endif
			Return 0
		Endif
	EndFunc
	*===================================================================
 
 	*===================================================================
	* LeerIdCuenta
	* - - - - - - -
	* Obtiene el IdCuenta de una cuenta objeto, si no existe devuelve 0
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Protected Function LeerIdCuenta(lcCuentaObj, lcAsiento)
		Local lnIdCuenta
		If This.TraerDatos("_LeerIdCuenta", "LeerxCObjeto", lcCuentaObj, lcAsiento)
			lnIdCuenta = _LeerIdCuenta.IdCuentaCont
			Use In _LeerIdCuenta
		Else
			If This.Err.Value = 2	&& No se encontró la cuenta, no existe
				This.Err.Reset
			Endif
			lnIdCuenta = 0
		EndIf
		Return lnIdCuenta
	EndFunc
 	*===================================================================



	*===================================================================
	* DoInsertar
	* - - - - - - -
	* Inserta en la tabla de nuestras cuentas
	*
	* Output:
	* IdCuenta insertada
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Protected Function DoInsertar(lcCuentaObj, lcAsiento)
		Local lcIdCuenta 

		lcIdCuenta = "0"
		This.LeerTipoCuenta(lcAsiento)
		If This.IsOk
			lcIdCuenta = This.Ejecutar("Insertar", lcAsiento, ASCTipoCuenta.Mask, lcCuentaObj, ASCTipoCuenta.SubCta)
		Endif
		Return Val(lcIdCuenta)
	EndFunc
 	*===================================================================


	*===================================================================
	* LeerTipoCuenta
	* - - - - - - - -
	* Lee los datos de un tipo de cuenta
	*
	* Output:
	* Máscara de la Unidad de Negocios
	* Subcuenta
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Protected Proc LeerTipoCuenta(lcAsiento)
		Local loBizTipoCuenta, lcXMLTipoCuenta, loRes
		
		* Lee los datos del tipo de cuenta
		loBizTipoCuenta = CreateObject("bizASCTipoCuenta", This.Global)
		lcXMLTipoCuenta = loBizTipoCuenta.i_Leer(lcAsiento)
		If loBizTipoCuenta.Err.Value <> 0
			This.Err.SetFrom(loBizTipoCuenta.Err,loBizTipoCuenta.Err.value)
		EndIf
		
		* Pone los datos en un cursor
		If This.IsOk		
			loRes = This.XMLToResource(lcXMLTipoCuenta, .T.)
			This.ResourceToCursor(loRes)
		Endif
	EndProc
 	*===================================================================


 	*===================================================================
	* ExisteCuentaObjEnJDE
	* - - - - - - - - - - -
	* Se fija si existe una cuenta objeto en el plan de cuentas de JDE
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Protected Function ExisteCuentaObjEnJDE(lcCuentaObj)
		Local loCuentaJDE, lcExiste
		
		loCuentaJDE = CreateObject("bizASCCuentaJDE", This.Global)
		lcExiste = loCuentaJDE.ExistexCuentaObj(lcCuentaObj)
		If loCuentaJDE.Err.Value <> 0
			This.Err.SetFrom(loCuentaJDE.Err,loCuentaJDE.Err.value)
		Endif
		Return (lcExiste == "S")		
	EndFunc
 	*===================================================================

 
 	*===================================================================
	* TraerCuentas
	* - - - - - - -
	* Obtiene las cuentas objeto, máscaras y tipos de subcuenta del plan de cuentas.
	* Nota: las cuentas fijas y variables hay que buscarlas con SPs separados
	* por lo que tengo que separar el XML de Input y luego juntar los resultados.
	*
	* Input:
	* XMLCuentas con <Asiento, IdCuenta>
	* Las cuentas fijas se buscan por asiento
	* Las cuentas variables se buscan por IdCuenta
	*
	* Output (Cursor ASCCuentas):
	* IdCuenta
	* Máscara
	* Cuenta Objeto
	* Tipo de subcuenta 1 (Ej: Empresa, Region, Sector, Sección, etc)
	* Tipo de subcuenta 2
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Proc TraerCuentas (lcXmlCuentas, lcNombreTabla) 
		
		Local loRes, lcXMLCuentasFijas, lcXMLCuentasVar
		Local llCuentasFijas, llCuentasVar
	
		*------------------------------------------------------------
		* Crea un cursor a partir de las cuentas
		*------------------------------------------------------------
		loRes = This.XMLToResource(lcXMLCuentas, .T.)
		If Not This.IsOk	&& Por si viene mal el XML
			Return
		Endif
		This.ResourceToCursor(loRes)
		loRes.Reset()
		*------------------------------------------------------------
		
		*------------------------------------------------------------
		* Divido el cursor en 2
		*------------------------------------------------------------
		Select Asiento ; 					&& Cuentas Fijas
			From &lcNombreTabla ;
			Into cursor _ASCCuentasFijas ;
			Where IdCuenta = 0
		
		Select Asiento, IdCuenta ;	&& Cuentas variables
			From &lcNombreTabla ;							
			Into cursor _ASCCuentasVar ;
			Where IdCuenta <> 0
			
		llCuentasFijas = Not Eof("_ASCCuentasFijas")
		llCuentasVar = Not Eof("_ASCCuentasVar")
		*------------------------------------------------------------
		
		*------------------------------------------------------------
		* Obtiene XMLs de cuentas fijas y variables
		*------------------------------------------------------------
		If llCuentasFijas
			loRes = This.CursorToResource("_ASCCuentasFijas")
			lcXMLCuentasFijas = This.ResourceToXML(loRes)
			loRes.Reset()
		EndIf
		
		If llCuentasVar
			loRes = This.CursorToResource("_ASCCuentasVar")
			lcXMLCuentasVar = This.ResourceToXML(loRes)
			loRes.Reset()
		Endif
		*------------------------------------------------------------
				
		*------------------------------------------------------------
		* Cierro los cursores auxiliares
		*------------------------------------------------------------
		Use In &lcNombreTabla
		Use In _ASCCuentasFijas
		Use In _ASCCuentasVar
		*------------------------------------------------------------
		
		*------------------------------------------------------------
		* Trae los datos de las cuentas fijas y variables
		*------------------------------------------------------------
		If llCuentasFijas
			If Not This.TraerDatos( "_ASCCuentasFijas", "TraerxAsiento", lcXMLCuentasFijas, "_ASCCuentasFijas")
				If This.IsOk
					This.Err.SetNew(, "No se encuentra la información de las cuentas contables")
				Endif
			Endif
		EndIf
		If llCuentasVar And This.IsOk
			If Not This.TraerDatos( "_ASCCuentasVar", "TraerxIdCuenta", lcXMLCuentasVar, "_ASCCuentasVar")
				If This.IsOk
					This.Err.SetNew(, "No se encuentra la información de las cuentas contables")
				Endif
			Endif
		Endif
		*------------------------------------------------------------
		
		*------------------------------------------------------------
		* Pongo los datos en el cursor definitivo
		*------------------------------------------------------------
		If This.IsOk
			If llCuentasFijas
				Select * ;
					From _ASCCuentasFijas ;
					Into cursor ASCInfoCuentas readwrite
				
				If llCuentasVar
					Append From Dbf("_ASCCuentasVar")
				Endif
			Else
				Select * ;
					From _ASCCuentasVar ;
					Into cursor ASCInfoCuentas
			Endif
		EndIf
		*------------------------------------------------------------
		
		*------------------------------------------------------------
		* Cierro los cursores auxiliares
		*------------------------------------------------------------
		If Used("_ASCCuentasFijas")
			Use In _ASCCuentasFijas
		Endif
		If Used("_ASCCuentasVar")
			Use In _ASCCuentasVar
		Endif
		*------------------------------------------------------------

	EndProc
	*===================================================================

	*===================================================================
	Proc TraerCodigosJDE()
	* TraerCodigosJDE
	* - - - - - - - -
	* Levanta la info de los códigos JDE para las empresas, regiones, etc
	* 
	* Output (cursor):
	* TipoDato (E = empresa, R = región)
	* Id del dato en el SGC
	* IdCON, código de JDE
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.TraerDatos("ASCCodigosJDE", "TraerCodigoJDE")
	EndProc
	*===================================================================


	*===================================================================	
	Function ObtenerCodigoJDEdeCursor(lcTipoDato, lnId)
	* ObtenerCodigoJDEdeCursor
	* - - - - - - - - - - - - -
	* Obtiene el código JDE a partir del Id interno de un dato
	* 
	* Input:
	* Tipo de dato (E = empresa, R = región)
	* 
	* Output:
	* Código JDE
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Select ASCCodigosJDE
		Locate For IdTipoDato == lcTipoDato And IdSGC = lnId
		If Not Found()
			This.Err.SetNew(, "No se encuentra el código JDE para el tipo de dato " + lcTipoDato + ", valor = " + Transform(lnId))
			Return Null
		Else
			Return ASCCodigosJDE.IdCON
		Endif
	EndFunc
	*===================================================================	

	*===================================================================
	* ArmarUnidadDeNegocios
	* - - - - - - - - - - - 
	* Arma la unidad de negocios de la cuenta, respetando la máscara
	* 
	* Input:
	* Máscara de la unidad de negocios (BBEERRCCFFFF normalmente)
	* Cod. Empresa: de Asientos contables
	* Cod. Región: de asientos contables
	* Función Contable
	* Nro Contable del CC
	* 
	* Output:
	* Unidad de Negocios
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Protected Function ArmarUnidadDeNegocios (lcUniNegMask, lnCodEmp, lnCodReg, lnFCont, lnNroContCC)
		Local lcUniNeg

		* Arma la Unidad de Negocios
		lcUniNeg = lcUniNegMask
		lcUniNeg = Strtran(lcUniNeg, "B", " ")									&& Blancos
		lcUniNeg = Strtran(lcUniNeg, "EE", This.StrPadZero(lnCodEmp, 2))		&& Empresa
		lcUniNeg = Strtran(lcUniNeg, "RR", This.StrPadZero(lnCodReg, 2))		&& Región
		lcUniNeg = Strtran(lcUniNeg, "FF", This.StrPadZero(lnFCont, 2))			&& Función contable
		lcUniNeg = Strtran(lcUniNeg, "CCCC", This.StrPadZero(lnNroContCC, 4))	&& CC
		
		Return lcUniNeg
	Endfunc
	*===================================================================

	*===================================================================
	* ObtenerPrimeraParteDeMascaraSubcuenta
	* - - - - - - - - - - - - - - - - - - -
	* Obtiene la primera parte de la máscara de la subcuenta
	* En el lcSubcue, deja el resto de la máscara
	* La primera parte es el primer caracter y todos los que 
	* le siguen que son iguales
	* Si la máscara es vacía, devuelve ""
	*
	* Input:
	* Máscara de la subcuenta
	*	
	* Output:
	* Primera parte de la máscara
	* Resto de la mácara	
	*===================================================================
	Protected Function ObtenerPrimeraParteDeMascaraSubcuenta(lcSubcue)
		Local lcParteMask
		
		If lcSubcue == Space(0)
			Return Space(0)
		Endif	
		
		lcParteMask = Left(lcSubcue, 1)
		lcSubcue = Substr(lcSubCue,2)
		Do while ((Len(lcSubcue) > 0) And (Left(lcParteMask,1) == Left(lcSubcue,1)))
			lcParteMask = lcParteMask + Left(lcSubcue, 1)
			lcSubcue = Substr(lcSubCue,2)
		Enddo		
		
		Return lcParteMask
	EndFunc
	*===================================================================

	*===================================================================
	* ObtenerValorSubcuenta
	* - - - - - - - - - - -
	* Dada una parte de la máscara de la subcuenta y un valor, formatea
	* el valor
	* 
	* Input:
	* Máscara
	* Valor
	* 
	* Output:
	* Valor formateado
	* llValorUsado: si usó el valor recibido (por ahí pone un Nº fijo)
	* 
	* NOTA - Formato de la máscara:
	* -----------------------------
	* X,Y,Z,W: 			placeholders a reemplazarse por un valor
	* XX, ZZZ, etc: 	se padea con 0 a izquierda si el valor tiene menos dígitos que la máscara
	* 33, 1, 0, etc: 	los dígitos van hardcoded, quedan en la subcuenta final
	* EE, ee, E, e:		empresa, se padea con 0's a la izq si ocupa 1y las máscara es de 1
	* RR, rr, R, r:		región, idem 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Protected Function ObtenerValorSubcuenta(lcMask, lnValue, llValorUsado)
		Local lcValue
		
		Do case
			Case Inlist(Left(lcMask,1), "0","1","2","3","4","5","6","7","8","9")
				lcValue = lcMask
				llValorUsado = .F.
			Case Inlist(Left(lcMask,1), "X","Y","Z","W")
				lcValue = Alltrim(Str(lnValue))			
				llValorUsado = .T.
			Otherwise
				lcValue = Alltrim(Str(This.ObtenerCodigoJDEdeCursor(Upper(Left(lcMask,1)), lnValue)))
				llValorUsado = .T.
		Endcase	

		If Len(lcMask) > 1		
			lcValue = This.StrPadZero(lcValue, Len(lcMask))			
		Endif

		Return lcValue
	EndFunc
	*===================================================================

	*===================================================================
	* ArmarSubcuenta
	* - - - - - - - 
	* Arma la subcuenta, respetando la máscara
	* 
	* Input:
	* Máscara de la subcuenta
	* Valor parte 1
	* Valor parte 2
	* Valor parte 3
	* Valor parte 4
	* 
	* Output:
	* Subcuenta
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Protected Function ArmarSubcuenta (lcMask, lnSubCue1, lnSubCue2, lnSubCue3, lnSubCue4)
		Local lcSubcuenta, lcParteMask, lcMaskAux, lcNumSubcue, llValorUsado

		lcSubcuenta = Space(0)
		lcMaskAux = lcMask
		lcNumSubcue = 1
		
		* Obtiene la parte que sigue de la máscara de la subcuenta
		lcParteMask = This.ObtenerPrimeraParteDeMascaraSubcuenta(@lcMaskAux)
		Do while (Len(lcParteMask) > 0)
			llValorUsado = .F.
			
			* Obtiene el valor, formateado según la máscara
			lcSubcuenta = lcSubcuenta + This.ObtenerValorSubcuenta(lcParteMask, Evaluate("lnSubCue"+Transform(lcNumSubcue)), @llValorUsado)
			
			* Si se usó el valor pasado en este parámetro, pasa al próximo			
			If llValorUsado
				lcNumSubcue = lcNumSubcue + 1
			EndIf
						
			* Obtiene la parte que sigue de la máscara de la subcuenta
			lcParteMask = This.ObtenerPrimeraParteDeMascaraSubcuenta(@lcMaskAux)
		EndDo
		
		* Si dio un error detectable, aviso
		* Ojo que si la máscara de la subcuenta está mal definida, puede
		* no detectarse el error
		If This.IsOk
			If Len(lcSubcuenta) > 4
				This.Err.SetNew(, "Estructura de subcuentas mal definida: " + lcMask)
				Return Space(0)
			Endif
		EndIf
				
		Return lcSubcuenta
	Endfunc
	*===================================================================

	*===================================================================
	* NumericMask
	* - - - - - - 
	* Indica si la máscara se compone de caracteres
	*===================================================================
	Protected Function NumericString (lcMask)
		Local lnLen, lnIndex
		
		lnLen = Len(lcMask)
		For lnIndex = 1 to lnLen
			If Not IsDigit(Substr(lcMask,lnIndex,1))
				Return .F.
			Endif
		Next
		Return .T.
		
	EndFunc
	*===================================================================

	*===================================================================
	* ArmarCodCuenta
	* - - - - - - - - 
	* Arma un código de cuenta contable, con las partes ("ya cocinadas") 
	* que recibe como parámetro.
	* 
	* Input:
	* Máscara de la unidad de negocios (BBEERRCCFFFF normalmente)
	* Cod. Empresa: de Asientos contables
	* Cod. Región: de asientos contables
	* Función Contable
	* Nro Contable del CC
	* Cuenta: es la parte central del código de cuenta del plan de cuentas
	* SubCuenta1
	* SubCuenta2
	* SubCuenta3
	* SubCuenta4
	* lcSubcuentaYaArmada: si la subcuenta no hace falta armarla (porque mandaron el ID 
	* 						y ya se buscó la subcuenta)
	* 
	* Output:
	* Código de cuenta contable	
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Function ArmarCodCuenta (lcUniNegMask, lnCodEmp, lnCodReg, lnFCont,;
				 lnNroContCC, lcCuenta, lcSubCuentaMask, ;
				 lnSubCuenta1, lnSubCuenta2, lnSubCuenta3, lnSubCuenta4, ;
				 lcSubcuentaYaArmada)
		Local lcUniNeg, lcSubcuenta
		
		*------------------------------------------------------------
		*-- Armar la unidad de negocios, según la máscara
		*------------------------------------------------------------
		lcUniNeg = This.ArmarUnidadDeNegocios(lcUniNegMask, lnCodEmp, lnCodReg, lnFCont, lnNroContCC)
		*------------------------------------------------------------

		*------------------------------------------------------------
		*-- Armar la subcuenta
		*------------------------------------------------------------
		If lcSubcuentaYaArmada == Space(0)
			lcSubcuenta = This.ArmarSubcuenta(lcSubCuentaMask, lnSubCuenta1, lnSubCuenta2, lnSubCuenta3, lnSubCuenta4)
		Else
			If This.NumericString(lcSubCuentaMask)
				lcSubcuenta = lcSubCuentaMask
			Else
				lcSubcuenta = lcSubcuentaYaArmada 
			Endif
		Endif
		*------------------------------------------------------------

		Return 	lcUniNeg + ;
				This.StrPadZero(lcCuenta,4) + ;
				lcSubcuenta
	EndFunc
	*===================================================================

	*===================================================================
	* StrPadZero
	* - - - - - -
	* Dado un número o string, lo convierte en string y le pega 0's a izquierda
	*
	* Input:
	* Número
	* Longitud total del resultado
	* 
	* Output:
	* String
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Protected Function StrPadZero(lnNumber, lnLen)
		Return Right( Replicate("0", lnLen) + Transform(lnNumber), lnLen)
	EndFunc
	*===================================================================
 
 	*===================================================================
	Protected Function TraerDatos( lcNombreTabla, lcSp, lvClave1, lvClave2, lvClave3, lvClave4)
	* Ejecuta un SP y devuelve el cursor con los datos
	* 
	* Input:
	* lcNombreTabla: nombre de la tabla de datos obtenida
	* lcSp: nombre del SP a ejecutar
	* lvClaveXX: parámetros enviados al SP
	* 
	* Output:
	* Cursor con los datos
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loRes
		Local loRs As ADODB.Recordset
		Local loRsEarly As ADODB.Recordset	&& GL - Memory Leak
		
		* Ejecuto el SP, cargando los datos en el Resource
		loRes = This.Global.GetResource()
		loRes.SetReqFormats('DS.ADO')
		With This.Global.GetCmd( This.DataServer, This.PrefijoSp)
			loRs = .GetRsAdo(lcSp,lvClave1,lvClave2,lvClave3,lvClave4)
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			Else
				* Obtiene un cursor con los resultados
				If loRs.State = adStateOpen
					If Not loRs.Eof()
						*GL* Modificado por Gabriel Lavini
						*GL* Memory Leak
						*GL* loRs.ActiveConnection = Null
						loRsEarly = GetInterface(loRs,"{00000556-0000-0010-8000-00AA006D2EA4}")
						loRsEarly.ActiveConnection = Null
						loRsEarly = Null
						*GL* Hasta aca
						loRes.AddRs(loRs, lcNombreTabla)
						This.ResourceToCursor(loRes)
						loRs.Close()
						loRs = Null
						Return .T.
					EndIf
				EndIf
			EndIf
		EndWith
		
		Return .F.
		
	EndFunc 
 	*===================================================================


 	*===================================================================
	Protected Function Ejecutar( lcSp, lvP1, lvP2, lvP3, lvP4, lvP5, lvP6)
	* Ejecuta un SP
	* 
	* Input:
	* lcSp: nombre del SP a ejecutar
	* lvClaveXX: parámetros enviados al SP
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcResult
		Local loRs
		
		lcResult = Space(0)
		
		With This.Global.GetCmd( This.DataServer, This.PrefijoSp)
			loRs = .Execute(lcSp, lvP1, lvP2, lvP3, lvP4, lvP5, lvP6)
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			Else
				If .AdoCmd.Parameters(.AdoCmd.Parameters.Count - 1).Name == "@cValorRetorno"
					lcResult = .AdoCmd.Parameters("@cValorRetorno").Value
				Endif
			Endif
		Endwith
		
		Return lcResult
		
	EndFunc 
 	*===================================================================

	***********************************************************************************
	* Funciones útiles para el manejo del objeto Resource
	***********************************************************************************

 	*===================================================================
	Protected Proc ResourceToCursor(loSourceRes)
	* Crea un cursor a partir de los datos contenidos en un Resource
	* 
	* Input:
	* loSourceRes: Resource con los datos para el cursor
	* 
	* Output:
	* Cursor con los datos
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loAuxRes
		
		loAuxRes= This.Global.GetResource()
		loAuxRes.DefaultTableType = 'C'
		loAuxRes.SetReqFormats('DS.ADO')
		loAuxRes.Load(loSourceRes.Save())

		If loAuxRes.Err.Value <> 0
			This.Err.SetFrom(loAuxRes.Err,loAuxRes.Err.value)
		Endif

	EndProc 
 	*===================================================================


	*===================================================================
	Protected Function CursorToResource(lcNombreCursor, lcNombreTabla, llConSchema)
	* Carga la tabla lcNombreTabla en un Resource a partir del cursor
	* lcNombreCursor
	* 
	* Input:
	* lcNombreCursor: Cursor de donde tomar los datos
	* lcNombreTabla: Tabla de datos a crear en el Resource
	* 
	* Output:
	* Resource
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loRes
		
		* Carga el cursor en un Resource y obtiene el XML
		loRes = This.Global.GetResource()
		If Not llConSchema
			loRes.SetReqFormats("TS.ATT")			
		Else
			loRes.SetReqFormats("DS.ADO")
		Endif
		loRes.AddCursor (lcNombreCursor, lcNombreTabla)
	
		If loRes.Err.Value <> 0
			This.Err.SetFrom(loRes.Err,loRes.Err.value)
			Return Null
		Else
			Return loRes
		Endif

	EndFunc 
 	*===================================================================


	*===================================================================
	Protected Function XMLToResource(lcXML, llConSchema)
	* Carga la tabla un Resource con un XML
	* 
	* Input:
	* lcXML: XML con los datos
	* llConSchema: si el XML viene con Schema o no
	* 
	* Output:
	* Resource
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loRes
		
		* Carga el cursor en un Resource y obtiene el XML
		loRes = This.Global.GetResource()
		If Not llConSchema
			loRes.SetReqFormats("TS.ATT")
		Else
			loRes.SetReqFormats("DS.ADO")
		Endif
		loRes.Load (lcXML)
	
		If loRes.Err.Value <> 0
			This.Err.SetFrom(loRes.Err,loRes.Err.value)
			Return Null
		Else
			Return loRes
		Endif

	EndFunc 
 	*===================================================================

	*===================================================================
	Protected Function ResourceToXML(loRes)
	* Obtienen el XML de un Resource
	* 
	* Input:
	* loRes: Resource con los datos
	* 
	* Output:
	* XML
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return loRes.Save()
	EndFunc 
 	*===================================================================

Enddefine
