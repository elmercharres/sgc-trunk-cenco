***********************************************************************************
* bizASCAsiento.Prg
* Asiento contable - cabecera
***********************************************************************************

#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#define INTERAREA "INTERAREA"
**************************************************************************************
Define class bizASCAsiento as CBizEntSimple
**************************************************************************************

	NomEntidad = "ASCAsiento"		
	DataServer = "ASC"			
	PrefijoSp = "ASCAsiento_"	
 	ClaseDsc = "DscEntMult"		&& Para que el Insertar inserte todo el cursor interno del asiento junto
 
	
	*===================================================================
	* AsientoVacio
	* - - - - - - -
	* Obtiene un cursor vacío del asiento, para que la valorización
	* lo complete con los datos.
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Proc AsientoVacio()
	
		* Cabecera del asiento
		Create cursor ASCAsientos ( ;
			NroAsiento I, ;			&& Para saber luego qué detalles son de qué asiento
			IdEmpresa I, ;
			Modulo C(3), ;
			IdTipoCompDet I, ;
			IdTipoComp I, ;
			IdbComp I, ;
			IdMov	I, ;			&& Puede especificarse en el cursor (y ponerse varios) o mandarse en el InsertarAsientos
			Fecha T ;
		)

		* Detalle del asiento
		Create cursor ASCAsientosDet ( ;
			IdTipoComp I, ;			&& Clave del Asiento, para unir cabecera y detalle
			IdbComp I, ;			&& Si el IdMov no se especifica y se manda en el Insertar
			IdMov	I, ;			&& es porque todo el asiento es del mismo comprobante y lo
			NroAsiento I, ;			&& que se hace es joinear solo por NroAsiento, los otros campos no me vienen
			Idb I, ;
			Asiento C(30), ;		&& Cuenta / Tipo de cuenta
			IdCuenta I, ;			
			SubCuenta1 I, ;			&& Subcuenta, si mandan los valores
			SubCuenta2 I, ;			&&
			SubCuenta3 I, ;			&&
			SubCuenta4 I, ;			&&
			IdSubcuenta I, ;		&& Subcuenta, si mandan un ID
			DH C(1), ;				&& Debe / Haber (D o H)
			Importe Y ;
		)
	EndProc	
	*===================================================================

	*===================================================================
	* RegionAsiento
	* - - - - - - -
	* Devuelve la región del Idb de la cabecera del asiento
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Protected Function RegionAsiento()
		Local lnIDRegion, lnNroCont, lnFCont		
		This.ObtenerDatosCCdeCursor(ASCAsientos.IdbComp, @lnIDRegion, @lnNroCont, @lnFCont)
		Return lnIDRegion
	EndFunc
	*===================================================================


	*===================================================================
	* IdbAdministracion
	* - - - - - - - - -
	* Devuelve el Idb de administración de la región 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Protected Function IdbAdministracion(lnIdRegion)
		Select ASCCC
		Locate For IdRegion = lnIdRegion And IdEmpresa = ASCAsientos.IdEmpresa And Admin = 'S'    
		If Not Found()
			This.Err.SetNew(, "No se encuentra la administración de la región " + Transform(lnIdRegion))
		Else
			Return ASCCC.Idb
		Endif
	EndFunc
	*===================================================================

	*===================================================================
	* CrearCursorInterarea
	* - - - - - - - - - - - 
	* Crea un cursor con los valores de interarea para cada región que
	* deberán insertarse en el asiento donde se está posicionado.
	* Output: cursor _ASCInterarea
	* -- Modificación Ariel W - 28/5/2003 :
	*--  antes de llamar a este procedimiento esta haciendo un
	* -- set filter to ASCAsientosDet
	* -- el problema es que el select no toma en cuenta el set filter
	* -- y cuando hace el select sum() totalizaba todos los importes que hubieran 
	* -- sido cargados de distintos asientos en el cursor ASCAsientosDet
	* -- Solucion => Se agregaron las condiciones del filter en el where del select	
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Protected Function CrearCursorInterarea(tnIDRegionCabecera, tnNroAsiento)
			If AscAsientos.IdMov = 0
				Select ASCCC.IdRegion, Sum(Iif(ASCAsientosDet.DH == 'D',1,-1) * ASCAsientosDet.Importe) As Importe ;
				From ASCAsientosDet, ASCCC ;
				Where ASCAsientosDet.Idb = ASCCC.Idb ;
					And ASCCC.IdRegion <> tnIDRegionCabecera;
					And ASCCC.Admin = 'N' ;
					And ASCAsientosDet.NroAsiento = tnNroAsiento ;
					Group By ASCCC.IdRegion ;
				Into cursor _ASCInterarea
	
			Else
				Select ASCCC.IdRegion, Sum(Iif(ASCAsientosDet.DH == 'D',1,-1) * ASCAsientosDet.Importe) As Importe ;
				From ASCAsientosDet, ASCCC ;
				Where ASCAsientosDet.Idb = ASCCC.Idb ;
					And ASCCC.IdRegion <> tnIDRegionCabecera;
					And ASCCC.Admin = 'N' ;
					And ASCAsientosDet.NroAsiento = tnNroAsiento ;
					And IdTipoComp = AscAsientos.IdTipoComp  ;
					And	IdbComp = AscAsientos.IdbComp  ;
					And	IdMov = AscAsientos.IdMov  ;
					Group By ASCCC.IdRegion ;
				Into cursor _ASCInterarea
			Endif
		
	EndProc
	*===================================================================

	*===================================================================
	* InsertarCuentasInterarea
	* - - - - - - - - - - - - - 
	* Inserta en el asiento en el que está posicionado ASCAsiento
	* las cuentas interárea.
	* Ya se tienen los datos de los CCs administración de las regiones y
	* de Holding.
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Protected Function InsertarCuentasInterarea()
		Local lnRegionCabecera, lnIdbAdminRegion, lnIdbAdminCabecera

		lnRegionCabecera = This.RegionAsiento()
		If Not This.IsOk
			Return
		Endif
		
		This.CrearCursorInterarea(lnRegionCabecera, ASCAsientos.NroAsiento )
						
		Select _ASCInterarea
		Scan for _ASCInterarea.Importe <> 0
		
			*-- Veo las administraciones
			lnIdbAdminRegion = This.IdbAdministracion(_ASCInterarea.IdRegion)
			If Not This.IsOk
				Use In _ASCInterarea
				Return
			Endif
			lnIdbAdminCabecera = This.IdbAdministracion(lnRegionCabecera)
			If Not This.IsOk
				Use In _ASCInterarea
				Return
			Endif

			*-- Región detalle -> región cabecera
			Append Blank in ASCAsientosDet		
			Replace ;
				IdTipoComp with ASCAsientos.IdTipoComp, ;
				IdbComp with ASCAsientos.IdbComp, ;
				IdMov with ASCAsientos.IdMov, ;
				NroAsiento with ASCAsientos.NroAsiento, ;
				Idb with lnIdbAdminRegion, ;
				Asiento with INTERAREA, ;
				SubCuenta1 with _ASCInterarea.IdRegion, ;			
				SubCuenta2 with lnRegionCabecera, ;		
				DH with Iif(_ASCInterarea.Importe > 0, "H", "D"), ;
				Importe with Abs(_ASCInterarea.Importe) ;
			In ASCAsientosDet
			
			*-- Región cabecera -> región detalle
			Append Blank in ASCAsientosDet		
			Replace ;
				IdTipoComp with ASCAsientos.IdTipoComp, ;
				IdbComp with ASCAsientos.IdbComp, ;
				IdMov with ASCAsientos.IdMov, ;
				NroAsiento with ASCAsientos.NroAsiento, ;
				Idb with lnIdbAdminCabecera , ;
				Asiento with INTERAREA, ;
				SubCuenta1 with lnRegionCabecera, ;			
				SubCuenta2 with _ASCInterarea.IdRegion, ;		
				DH with Iif(_ASCInterarea.Importe < 0, "H", "D"), ;
				Importe with Abs(_ASCInterarea.Importe) ;
			In ASCAsientosDet
		EndScan
		
		Use In _ASCInterarea

	EndFunc
	*===================================================================
	

	*===================================================================
	* PrepararInsertarAsientos
	* - - - - - - - - - - - - - 
	* Arma los códigos de cuenta, valida, etc y devuelve un XML con los
	* asientos listos para ser grabados. Ese XML se le pasará al InsertarAsiento
	* para que grabe dentro de la transacción.
	* Nota: los cursores que recibe no son exactamente los que va a insertar
	* 
	* Input:
	* lcXMLAsientos: XML de los cursores que crea AsientoVacio, con los datos
	* 				 del asiento
	* llInterareaAutomatico [False]: inserta automáticamente las cuentas interarea
	*
	* Output:
	* XML con los asientos listos para grabar
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Function PrepararInsertar(lcXMLAsientos, llInterareaAutomatico)
		Local loBizCuenta, loRes, lcXMLAsientosInt

		*--------------------------------------------------------------
		* Obtiene cursores a partir del XML de los asientos que recibe
		*--------------------------------------------------------------
		loRes = This.XMLToResource(lcXMLAsientos, .T.)
		If This.IsOk
			This.ResourceToCursor(loRes)
		EndIf
		loRes.Reset
		*--------------------------------------------------------------

		*--------------------------------------------------------------
		* Crea un objeto BizCuenta, para usarlo al armar las cuentas
		*--------------------------------------------------------------
		If This.IsOk
			loBizCuenta = This.CrearBizCuenta()
		EndIf
		*--------------------------------------------------------------

		*--------------------------------------------------------------
		* Se traen los datos de las empresas, CCs, etc. de todos los asientos a grabar
		*--------------------------------------------------------------
		If This.IsOk
			This.TraerInfoParaArmarCuentas(loBizCuenta, llInterareaAutomatico)
		EndIf
		*--------------------------------------------------------------


		*--------------------------------------------------------------
		* Crea los cursores internos, que son los usados para grabar
		*--------------------------------------------------------------
		This.CrearCursoresInternos()	
		*--------------------------------------------------------------


		*--------------------------------------------------------------
		* Para cada Asiento (pueden venir varios juntos)
		*--------------------------------------------------------------
		Select AscAsientos
		Scan For This.IsOk

			*--------------------------------------------------------------
			* Filtra los detalles del asiento que se va a procesar
			* Hay 2 opciones acá:
			* - Que sean todos asientos del mismo comprobante: mandan el
			*		IdMov, después en el InsertarAsientos y NO mandan IdTipoComp,
			*		etc. en el detalle. Join por NroAsiento.
			* - Que sean asientos de varios comprobantes: mandan IdMov al Preparar.
			*		Join por IdTipoComp, Idb, IdMov, NroAsiento.
			*--------------------------------------------------------------
			If AscAsientos.IdMov = 0
				Set Filter To NroAsiento = AscAsientos.NroAsiento In AscAsientosDet
			Else
				Set Filter To ;
					IdTipoComp = AscAsientos.IdTipoComp And ;
					IdbComp = AscAsientos.IdbComp And ;
					IdMov = AscAsientos.IdMov And ;
					NroAsiento = AscAsientos.NroAsiento ;
				In AscAsientosDet
			Endif
			*--------------------------------------------------------------

			*--------------------------------------------------------------
			* Valida los datos del asiento 
			*--------------------------------------------------------------
			If This.IsOk
				This.Validar()
			Endif
			*--------------------------------------------------------------

			*--------------------------------------------------------------
			* Inserta automáticamente las cuentas interárea
			* Solo si se pide
			*--------------------------------------------------------------
			If This.IsOk And llInterareaAutomatico
				This.InsertarCuentasInterarea()
			Endif
			*--------------------------------------------------------------

			*--------------------------------------------------------------
			* Pasa el asiento del cursor de usuario al cursor interno			
			*--------------------------------------------------------------
			If This.IsOk
				This.PasarCursorUsuarioACursorInterno(loBizCuenta)
			EndIf			
			*--------------------------------------------------------------

		EndScan				
		*--------------------------------------------------------------


		*--------------------------------------------------------------
		* Obtiene el XML del cursor interno, que se va a devolver
		*--------------------------------------------------------------
		If This.IsOk
			loRes = This.CursorToResource("ASCAsientosInt", "ASCAsiento", .T.)
		Endif
		If This.IsOk
			lcXMLAsientosInt = This.ResourceToXML(loRes)
		Endif
		*--------------------------------------------------------------
			

		*--------------------------------------------------------------
		* Libera los cursores usados en el Insertar
		*--------------------------------------------------------------
		This.CerrarCursoresInsertar()
		*--------------------------------------------------------------
	
		Return lcXMLAsientosInt

	EndFunc
	*===================================================================	


 	*===================================================================	
	Proc InsertarAsientos(lcXMLAsientosPreparados, lnIdMov)
	* Recibe: 
	* XML: de los cursores del asiento con los datos e inserta el asiento
	* en la base de datos. EL XML debe ser el devuelto por el método 
	* PrepararInsertar.
	* lnIdMov [opcional]: se pasa como parámetro aparte porque no se tenía al 
	* invocar al PrepararInsertar. Como tienen un solo IdMov, se banca varios  
	* asientos, pero del mismo comprobante por vez.
	* Si no se recibe el IdMov como parámetro, debió mandarse en el cursor del 
	* asiento al PrepararInsertar. Esto es para SGL por ejemplo, que quiere grabar 
	* varios comprobantes juntos.
	* OJO: no usa transacciones, la debe manejar el componente que lo invoca
	* Nota: El ClaseDsc usado es el Multi, para que acá pueda insertar varios
	* registros con una sola llamada al Insertar
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loRes, loRs
		
		*--------------------------------------------------------
		* Pongo el IdMov
		* Nota: no usar cursores en actualizar el Recordset porque
		*  		se pierden los espacios de adelante de las cuentas
		*--------------------------------------------------------
		If (Vartype(lnIdMov) == 'N') 
			loRes = This.XMLToResource(lcXMLAsientosPreparados, .T.)
			loRs = loRes.GetRs("ASCAsiento")
			Do While Not loRs.Eof()
				loRs.Fields("IdMov").Value = lnIdMov
				loRs.MoveNext
			EndDo
			loRs.UpdateBatch			
			lcXMLAsientosPreparados = This.ResourceToXML(loRes)
		Endif
		*--------------------------------------------------------

		This.XMLAResourceInterno(lcXMLAsientosPreparados)

		If This.IsOk
			This.Insertar()
		EndIf
	
	EndProc
 	*===================================================================	


 	*===================================================================	
	Function Validar(lnTipoVal)
	* Validar
	* - - - - 
	* - Que el asiento salde
	* - Que en el campo DH venga D o H
	* - Que no vengan importes en 0 
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lnDebe, lnHaber, lnCountZero, lnCountOtraLetra
	
		Select ASCAsientosDet 
		Sum Importe All For DH == 'D' To lnDebe   
		Sum Importe All For DH == 'H' To lnHaber
		Count All For Importe = 0 To lnCountZero
		Count All For (DH <> 'D' And DH <> 'H') To lnCountOtraLetra
		
				
		If lnCountOtraLetra > 0
			This.Err.SetNew(99, "El contenido del campo DH debe ser siempre 'D' o 'H'")
			Return .F.
		Endif
		If lnCountZero > 0
			This.Err.SetNew(99, "No pueden realizarse asientos con importe 0")
			Return .F.
		Endif
		If lnDebe <> lnHaber
			This.Err.SetNew(99, "El asiento no salda")
			Return .F.
		Endif

		Return .T.
	EndFunc
 	*===================================================================	


 	*===================================================================	
	Protected Proc CerrarCursoresInsertar()
	* CerrarCursoresInsertar
	* - - - - - - - - - - - - 
	* Cierra los cursores que se abrieron en el TraerInfoParaArmarCuentas
	* para usarse en el Insertar
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If Used("ASCCC")
			Use in ASCCC
		Endif
		If Used("ASCCodigosJDE")
			Use in ASCCodigosJDE
		Endif
		If Used("ASCInfoCuentas")
			Use in ASCInfoCuentas
		Endif
		If Used("ASCAsientosInt")
			Use in ASCAsientosInt
		Endif
	EndProc
 	*===================================================================	

 	*===================================================================	
	Protected Proc CrearCursoresInternos()
	* CrearCursoresInternos
	* - - - - - - - - - - - 
	* Crea los cursores Internos que serán mandados al Insertar para grabar
	* deben ser similares a hacer un NuevoCompleto
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Create cursor ASCAsientosInt ( ;
			IdTipoCompDet I, ;
			IdbComp I, ;
			IdMov I, ;
			NroAsiento I, ;
			NroLinea I, ;
			Fecha T, ;
			IdTipoComp I, ;
			IdEmpresa I, ;
			IdRegion I, ;
			Idb I, ;
			NroCuenta C(30), ;
			DH C(1), ;
			Importe Y, ;
			Modulo C(3) ;	
		)
	EndProc
 	*===================================================================	

 	*===================================================================	
	Protected Proc PosicionarseEnInfoCuenta(lcAsiento, lnIdCuenta)
	* PosicionarseEnInfoCuenta
	* - - - - - - - - - - - - -
	* Se posiciona en el cursor de información de las cuentas en la cuenta
	* que se indica por parámetro
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Select ASCInfoCuentas
		If lnIdCuenta <> 0
			Locate For IdCuentaCont = lnIdCuenta
		Else
			Locate For Asiento = lcAsiento
		EndIf
		If Not Found()	
			This.Err.SetNew(, "La cuenta Asiento = " + Alltrim(lcAsiento) + ", IdCuenta = " + Transform(lnIdCuenta) + " no existe")
		Endif		
	EndProc
 	*===================================================================	


 	*===================================================================	
	Protected Proc PosicionarseEnInfoSubcuenta(lnIdSubcuenta)
	* PosicionarseEnInfoSubcuenta
	* - - - - - - - - - - - - -
	* Se posiciona en el cursor de información de la subcuenta 
	* que se indica por parámetro
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Select ASCSubcuentas
		Locate For IdSubcuenta = lnIdSubcuenta
		If Not Found()	
			This.Err.SetNew(, "La subcuenta " + Alltrim(Str(lnIdSubcuenta)) + " no existe")
		Endif		
	EndProc
 	*===================================================================	

 	*===================================================================	
	Protected Function ObtenerCodigoJDESubcuenta(lcEstructura, lnIdSGCSubCue, loBizCuenta)
	* ObtenerCodigoJDESubcuenta
	* - - - - - - - - - - - - - -
	* Se fija la estructura de la subcuenta y busca el código de JDE
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If lcEstructura == "0"	
			Return lnIdSGCSubCue
		Else
			Return This.ObtenerCodigoJDEdeCursor(lcEstructura, lnIdSGCSubCue, loBizCuenta)
		Endif
	EndFunc
 	*===================================================================	

 
 	*===================================================================	
	Protected Function ObtenerCodigoJDESubcuentas(lcEstructura, lnIdSGCSubCue1, lnIdSGCSubCue2, lnIdJDESubCue1, lnIdJDESubCue2, loBizCuenta)
	* ObtenerCodigoJDESubcuentas
	* - - - - - - - - - - - - - -
	* Se fija la estructura de las subcuentas de la cuenta y busca los
	* códigos de JDE para las subcuentas
	* TO DO: cambiar JDE por CON en el código
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		lnIdJDESubCue1 = This.ObtenerCodigoJDESubcuenta(Left(lcEstructura,1), lnIdSGCSubCue1, loBizCuenta)		
		If This.IsOk
			lnIdJDESubCue2 = This.ObtenerCodigoJDESubcuenta(Right(lcEstructura,1), lnIdSGCSubCue2, loBizCuenta)		
		Endif
	EndFunc
 	*===================================================================	


 	*===================================================================	
	Protected Proc PasarCursorUsuarioACursorInterno(loBizCuenta)
	* PasarCursorUsuarioACursorInterno
	* - - - - - - - - - - - - - - - - -
	* Pasa los datos del asiento de los cursores de usuario a los internos
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lnNroLinea, lnIDRegion, lnNroCont, lnFCont
		Local lnCodEmp, lnCodReg, lnCodSubCue1, lnCodSubCue2
		Local lcCodificacionCuenta, lcSubcuenta

		*------------------------------------------------------------------------
		* Obtengo el código JDE de la empresa (que es = para todo el asiento)
		*------------------------------------------------------------------------
		lnCodEmp = This.ObtenerCodigoJDEdeCursor("E", ASCAsientos.IdEmpresa, loBizCuenta)
		*------------------------------------------------------------------------

		lnNroLinea = 0		&& El número de linea se inicializa a 0 para cada nuevo asiento
		
		Select ASCAsientosDet
		Scan For This.IsOk
			
			*---------------------------------------------------
			* Me paro en la información de la cuenta que corresponde
			*---------------------------------------------------
			This.PosicionarseEnInfoCuenta(ASCAsientosDet.Asiento, ASCAsientosDet.IdCuenta)
			*---------------------------------------------------

			*---------------------------------------------------
			* Me paro en la información de la subcuenta que corresponde
			*---------------------------------------------------
			lcSubcuenta = Space(0)
			If (Not IsNull(ASCAsientosDet.IdSubcuenta)) And (Not Empty(ASCAsientosDet.IdSubcuenta))
				This.PosicionarseEnInfoSubcuenta(ASCAsientosDet.IdSubcuenta)
				If This.IsOk
					lcSubcuenta = Alltrim(ASCSubcuentas.Subcuenta)
				Endif
			Endif
			*---------------------------------------------------

			*---------------------------------------------------
			* Obtengo el número de linea del asiento
			*---------------------------------------------------
			lnNroLinea = lnNroLinea + 1
			*---------------------------------------------------
			
			*---------------------------------------------------
			* Obtengo los datos del CC
			*---------------------------------------------------
			If This.IsOk
				This.ObtenerDatosCCdeCursor(ASCAsientosDet.Idb, @lnIDRegion, @lnNroCont, @lnFCont)
			Endif
			*---------------------------------------------------
			
			*---------------------------------------------------
			* Obtengo el código JDE de la región
			*---------------------------------------------------
			If This.IsOk
				lnCodReg = This.ObtenerCodigoJDEdeCursor("R", lnIDRegion, loBizCuenta)
			Endif
			*---------------------------------------------------

			*---------------------------------------------------
			* Obtengo la codificación de la cuenta contable
			*---------------------------------------------------
			If This.IsOk
				lcCodificacionCuenta = loBizCuenta.ArmarCodCuenta( ;
					Alltrim(ASCInfoCuentas.Mask), lnCodEmp, lnCodReg, lnFCont, ; 
				 	lnNroCont, Alltrim(ASCInfoCuentas.CuentaObjeto), Alltrim(ASCInfoCuentas.SubCta), ;
				 	ASCAsientosDet.SubCuenta1, ASCAsientosDet.SubCuenta2, ;
				 	ASCAsientosDet.SubCuenta3, ASCAsientosDet.SubCuenta4, ;
				 	lcSubcuenta)
				If Not loBizCuenta.IsOk
					This.Err.SetFrom(loBizCuenta.Err,loBizCuenta.Err.value)
				Endif
			
			Endif
			*---------------------------------------------------
			
			*---------------------------------------------------
			* Pongo los datos de la linea de detalle
			*---------------------------------------------------
			If This.IsOk
				Append Blank In ASCAsientosInt
				Replace	;
					IdTipoCompDet 	with ASCAsientos.IdTipoCompDet, ;
					IdbComp 		with ASCAsientos.IdbComp, ;
					IdMov 			with ASCAsientos.IdMov, ;
					NroAsiento		with ASCAsientosDet.NroAsiento, ;
					NroLinea 		with lnNroLinea, ;
					Fecha 			with ASCAsientos.Fecha, ;
					IdTipoComp	 	with ASCAsientos.IdTipoComp, ;
					IdEmpresa 		with ASCAsientos.IdEmpresa, ;
					IdRegion 		with lnIDRegion, ;
					Idb		 		with ASCAsientosDet.Idb, ;
					NroCuenta 		with lcCodificacionCuenta, ;
					DH 				with ASCAsientosDet.DH, ;
					Importe 		with ASCAsientosDet.Importe, ;
					Modulo 			with ASCAsientos.Modulo ;
				In ASCAsientosInt
			Endif
			*---------------------------------------------------
			
		Endscan

	EndProc
 	*===================================================================	


	*===================================================================	
	Protected Proc ObtenerDatosCCdeCursor(lnIdb, lnIDRegion, lnNroCont, lnFCont)
	* ObtenerDatosCCdeCursor
	* - - - - - - - - - - - -
	* Obtiene los datos de un Idb del cursor de CCs
	* 
	* Input:
	* Idb
	* 
	* Output:
	* IdRegion
	* Nro Contable
	* Función contable
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Select ASCCC
		Locate For Idb = lnIdb
		If Not Found()
			This.Err.SetNew(, "No se encuentra el CC de Idb " + Transform(lnIdb) + " en el MNL")
		Else
			lnIDRegion = ASCCC.IdRegion
			lnNroCont = ASCCC.NroContable
			lnFCont = ASCCC.IdFc
		Endif
	EndProc
	*===================================================================	


	*===================================================================	
	Protected Function ObtenerCodigoJDEdeCursor(lcTipoDato, lnId, loBizCuenta)
	* ObtenerCodigoJDEdeCursor
	* - - - - - - - - - - - - -
	* Obtiene el código JDE a partir del Id interno de un dato
	* 
	* Input:
	* Tipo de dato (E = empresa, R = región)
	* Id del dato a obtener
	* Objeto manejador de cuentas
	* 
	* Output:
	* Código JDE
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lnRes
		
		lnRes = loBizCuenta.ObtenerCodigoJDEdeCursor(lcTipoDato, lnId)
		If loBizCuenta.Err.Value <> 0
			This.Err.SetFrom(loBizCuenta.Err,loBizCuenta.Err.value)
			Return Null
		Else
			Return lnRes
		Endif

	EndFunc
	*===================================================================	


 	*===================================================================	
	Protected Proc TraerInfoParaArmarCuentas(loBizCuenta, llInterareaAutomatico)
	* Levanta la info de las estructura de las cuentas, los códigos de 
	* las empresas, regiones, etc.
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcXMLCuentas, lcXMLSubcuentas
						
		* Trae la info de la estructura de las cuentas
		lcXMLCuentas = This.XMLCuentas(llInterareaAutomatico)
		If This.IsOk
			This.TraerCuentas(lcXMLCuentas, loBizCuenta)
		EndIf

		* Trae la info de las subcuentas que se pasaron por Id
		lcXMLSubcuentas = This.XMLSubcuentas()
		If This.IsOk And Not (lcXMLSubcuentas == Space(0))
			This.TraerSubcuentas(lcXMLSubcuentas)
		EndIf
			
		* Trae los códigos de JDE de empresas, regiones, etc.
		If This.IsOk
			This.TraerCodigosJDE(loBizCuenta)
		EndIf
		
		* Trae los datos de los CC's del asiento
		If This.IsOk
			This.TraerCCs(llInterareaAutomatico)
		EndIf
	
	EndProc
	*===================================================================


 	*===================================================================	
	Protected Function XMLIdbs()
	* Devuelve un XML con los CCs del asiento
	*
	* Output: <Idb> con los Idbs de la cabecera y los detalles del asiento
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loResCC, lcXMLCC
	
		Select Distinct Idb ;	
			From ASCAsientosDet ;
			Into cursor _ASCIdb readwrite
		
		Select ASCAsientos
		Scan
			Select _ASCIdb
			Locate For Idb = ASCAsientos.IdbComp
			If Not Found()
				Append Blank in _ASCIdb
				Replace Idb with ASCAsientos.IdbComp
			Endif			
		EndScan
			
		loResCC = This.CursorToResource("_ASCIdb", "CC")
		lcXMLCC = This.ResourceToXML(loResCC)
		
		Use in _ASCIdb
		loResCC.Reset

		Return lcXMLCC
	EndFunc
 	*===================================================================	



 	*===================================================================	
	Protected Proc TraerCCs(llInterareaAutomatico)
	* Levanta la info de los CCs del asiento
	*
	* Input:
	* llInterareaAutomatico: si debe traerse la info de las administraciones, 
	* para insertar automáticamente las cuentas interarea
	*
	* Output (cursor):
	* Idb
	* Nro Contable del CC
	* Función contable
	* Región del CC
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loResCC, lcXMLCC
		
		*----------------------------------------------------------------
		* Arma un XML con los Idb's del asiento
		*----------------------------------------------------------------
		lcXMLCC = This.XMLIdbs()
		*----------------------------------------------------------------
		
		*----------------------------------------------------------------
		* Invoca a MNL para traer los datos contables de los Idb's del asiento
		*----------------------------------------------------------------
		loResCC = This.Global.GetResource()
		loResCC.SetReqFormats("DS.ADO")
		This.InvocarOtraApp(loResCC,"MNL","CC","TraerDatosContables",lcXMLCC,"CC", Iif(llInterareaAutomatico, "S", "N"))					
		*----------------------------------------------------------------
	
		*----------------------------------------------------------------
		* Arma un cursor con los datos de los locales
		*----------------------------------------------------------------
		If This.IsOk
			This.ResourceToCursor(loResCC)					
		Endif
		*----------------------------------------------------------------

	EndProc
 	*===================================================================	

 	*===================================================================	
	Protected Proc TraerCodigosJDE(loBizCuenta)
	* Levanta la info de los códigos JDE para las empresas, regiones, etc
	* 
	* Output (cursor):
	* TipoDato (E = empresa, R = región)
	* Id del dato en el SGC
	* IdCON, código de JDE
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		loBizCuenta.TraerCodigosJDE()
		If loBizCuenta.Err.Value <> 0
			This.Err.SetFrom(loBizCuenta.Err,loBizCuenta.Err.value)
		Endif
	EndProc
 	*===================================================================	

 	*===================================================================	
	Protected Proc TraerCuentas(lcXMLCuentas, loBizCuenta)
	* Obtiene la información de la estructura de las cuentas
	* 
	* Input:
	* XML con las cuentas a  buscar
	* Objeto que maneja las cuentas
	* 
	* Output:
	* Cursor con los datos de la estructura de las cuentas (ASCCuentas)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		loBizCuenta.TraerCuentas(lcXMLCuentas, "Cuentas")
		If loBizCuenta.Err.Value <> 0
			This.Err.SetFrom(loBizCuenta.Err,loBizCuenta.Err.value)
		Endif	
	EndProc
 	*===================================================================	

 	*===================================================================	
	Protected Proc TraerSubcuentas(lcXMLSubcuentas)
	* Obtiene la información de las subcuentas
	* 
	* Input:
	* XML con las subcuentas a  buscar
	* 
	* Output:
	* Cursor con los datos de las subcuentas (ASCSubcuentas)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loBiz

		loBiz = This.CrearBizSubcuentasJDE()		
		loBiz.TraerSubcuentas(lcXMLSubcuentas, "ASCSubcuentas")
		If loBiz.Err.Value <> 0
			This.Err.SetFrom(loBiz.Err,loBiz.Err.value)
		Endif	
	EndProc
 	*===================================================================	

 	*===================================================================	
	Protected Function XMLCuentas(llInterareaAutomatico)
	* Obtiene un XML con las cuentas de los cursores de usuario
	* Input:
	* llInterareaAutomatico: si debe traer la info de la cuenta InterArea
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loRes, lcXMLCuentas
		
		* Crea un cursor auxiliar con las cuentas
		Select Distinct Asiento, IdCuenta ;
			From AscAsientosDet 		;
			Into Cursor _ASCCuentas readwrite
		
		If llInterareaAutomatico
			Append Blank In _ASCCuentas
			Replace Asiento with INTERAREA, IdCuenta with 0 In _ASCCuentas
		Endif		
		
		* Carga el cursor en un Resource y obtiene el XML (con schema)
		loRes = This.CursorToResource("_AscCuentas", "Cuentas", .T.)
		lcXMLCuentas = loRes.Save()
		
		* Elimina el cursor auxiliar
		USE In _ASCCuentas 
		
		Return lcXMLCuentas
	Endfunc
	*===================================================================

	*===================================================================	
	Protected Function XMLSubcuentas()
	* Obtiene un XML con los IdSubcuenta de los cursores de usuario
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loRes, lcXMLSubcuentas
		
		* Crea un cursor auxiliar con las cuentas
		Select Distinct IdSubcuenta ;
			From AscAsientosDet 		;
			Where IdSubcuenta <> 0 		;
			Into Cursor _ASCSubcuentas
		
		* Si no hay subcuentas pasadas por ID, devuelve ""
		If Eof("_ASCSubcuentas")
			lcXMLSubcuentas = Space(0)
		Else
			* Carga el cursor en un Resource y obtiene el XML (con schema)
			loRes = This.CursorToResource("_ASCSubcuentas", "Subcuentas", .F.)
			lcXMLSubcuentas = loRes.Save()
		EndIf
				
		* Elimina el cursor auxiliar
		USE In _ASCSubcuentas 
		
		Return lcXMLSubcuentas
	Endfunc
	*===================================================================

 	*===================================================================	
	Protected Function CrearBizCuenta()
	* Crea un objeto BizCuenta
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return CreateObject("bizASCCuenta", This.Global)
	Endfunc
	*===================================================================

 	*===================================================================	
	Protected Function CrearBizSubcuentasJDE()
	* Crea un objeto BizASCSubcuentaJDE
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return CreateObject("bizASCSubcuentaJDE", This.Global)
	Endfunc
	*===================================================================

 	*===================================================================	
	Protected Proc XMLAResourceInterno(lcXML)
	* Pone en el Res interno el XML
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.XmlToRes(lcXML)			
	EndProc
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

	*===================================================================
	Function i_RPTListarAsientos(lnIdtipoComp,lnIdb,lnIdMov,lnOpcion)
		*-- Servicio q invoca datos para Reporte de Asientos
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("RPTListarAsientos",lnIdtipoComp,lnIdb,lnIdMov,lnOpcion)
			Return This.Res.Save()
		EndIf
		Return null
	EndFunc
	*===================================================================

	*===================================================================
	Protected Procedure DoCopiar(lcModulo, lcRevertir, lcXMLDatos, lcTagDatos)
	* Copia o revierte un asiento
	* 
	* Input:
	* ------
	* lcModulo: PAG, FAC, SGL, etc.
	* lcRevertir: S = Pone lo que estaba al debe en el haber y viceversa, N = lo copia tal cual
	* lcXMLDatos: Parámetros del SP metidos en un XML porque son muchos
	* lcTagDatos: Tag del XML de parámetros
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.ProcEjecutar( "Copiar",lcModulo,lcRevertir,lcXMLDatos,lcTagDatos)
	EndFunc 
 	*===================================================================

	*===================================================================
	Protected Function PasarParamCopiarAXML(lcTagXML, ;
		lnIdTipoCompDetSource, lnIdbCompSource, lnIdMovSource, lnNroAsientoSource, ; 
		lnIdTipoCompDetTarget, lnIdMovTarget,  lnNroAsientoTarget, ;
		lnIdTipoCompTarget, ldFechaTarget )
	* Arma un XML con los parámetros recibidos, para pasar al SP de Copiar
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcXML, loRes
		
		Create cursor (lcTagXML) ( ;
			IdTipoCompDetSource I, IdbCompSource I, IdMovSource I, NroAsientoSource I, ; 
			IdTipoCompDetTarget I, IdMovTarget I,  NroAsientoTarget I, ;
			IdTipoCompTarget I, FechaTarget T)		
		Append Blank in (lcTagXML)
		Replace  ;	
			IdTipoCompDetSource with lnIdTipoCompDetSource,; 
			IdbCompSource with lnIdbCompSource,;
			IdMovSource with lnIdMovSource,;
			NroAsientoSource with lnNroAsientoSource,;
			IdTipoCompDetTarget with lnIdTipoCompDetTarget,;
			IdMovTarget with lnIdMovTarget,;
			NroAsientoTarget with lnNroAsientoTarget,;
			IdTipoCompTarget with lnIdTipoCompTarget,;
			FechaTarget with ldFechaTarget ;
		In (lcTagXML)
		
		loRes = This.CursorToResource(lcTagXML, lcTagXML, .F.)
		If This.IsOk
			lcXML = This.ResourceToXML(loRes)
		Endif
		
		loRes.Reset
		Use In (lcTagXML)
		
		Return Iif(This.IsOk, lcXML, Space(0))
		
	EndFunc
	*===================================================================

	*===================================================================
	Procedure Copiar(lcModulo, ;
		IdTipoCompDetSource, IdbCompSource, IdMovSource, NroAsientoSource, ; 
		IdTipoCompDetTarget, IdMovTarget,  NroAsientoTarget, ;
		IdTipoCompTarget, FechaTarget )
	* Copia un asiento
	* 
	* Input:
	* ------
	* lcModulo: 				PAG, FAC, SGL, etc.
	* IdTipoCompDetSource:		Comprobante del asiento origen
	* IdbCompSource:			"
	* IdMovSource:				"
	* NroAsientoSource :		Nº de asiento de origen
	* IdTipoCompDetTarget:		Comprobante destino (mismo Idb)
	* IdMovTarget:				" 
	* NroAsientoTarget:			Nº asiento de destino
	* IdTipoCompTarget:			TipoComp comprobante de destino
	* FechaTarget:				Fecha del asiento	
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcXMLDatos
		
		lcXMLDatos = This.PasarParamCopiarAXML("parametros", ;
			IdTipoCompDetSource, IdbCompSource, IdMovSource, NroAsientoSource, ; 
			IdTipoCompDetTarget, IdMovTarget,  NroAsientoTarget, ;
			IdTipoCompTarget, FechaTarget)
		If This.IsOk	
			Return This.DoCopiar(lcModulo,"N",lcXMLDatos,"parametros")
		Endif
	EndFunc 
 	*===================================================================

	*===================================================================
	Procedure CopiarInvertido(lcModulo, ;
		IdTipoCompDetSource, IdbCompSource, IdMovSource, NroAsientoSource, ; 
		IdTipoCompDetTarget, IdMovTarget,  NroAsientoTarget, ;
		IdTipoCompTarget, FechaTarget )
	* Hace una Copia revertida de un asiento. Invierte debe y haber.
	* 
	* Input:
	* ------
	* lcModulo: 				PAG, FAC, SGL, etc.
	* IdTipoCompDetSource:		Comprobante del asiento origen
	* IdbCompSource:			"
	* IdMovSource:				"
	* NroAsientoSource :		Nº de asiento de origen
	* IdTipoCompDetTarget:		Comprobante destino (mismo Idb)
	* IdMovTarget:				" 
	* NroAsientoTarget:			Nº asiento de destino
	* IdTipoCompTarget:			TipoComp comprobante de destino
	* FechaTarget:				Fecha del asiento	
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcXMLDatos
		lcXMLDatos = This.PasarParamCopiarAXML("parametros", ;
			IdTipoCompDetSource, IdbCompSource, IdMovSource, NroAsientoSource, ; 
			IdTipoCompDetTarget, IdMovTarget,  NroAsientoTarget, ;
			IdTipoCompTarget, FechaTarget)
		If This.IsOk	
			Return This.DoCopiar(lcModulo,"S",lcXMLDatos,"parametros")
		Endif
	EndFunc 
 	*===================================================================


	*===================================================================
	Procedure CopiarInvertidoxComp(lcModulo, IdTipoCompDet, IdbComp, IdMov, ; 
		IdTipoComp, Fecha )
	* Hace una Copia revertida de los asientos de un comprobante. Invierte debe y haber.
	* 
	* Input:
	* ------
	* lcModulo: 				PAG, FAC, SGL, etc.
	* IdTipoCompDet:			Comprobante
	* IdbComp:					"
	* IdMov:					"
	* IdTipoComp:				TipoComp comprobante
	* Fecha:					Fecha de los nuevos asientos	
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.ProcEjecutar( "CopiarInvertxComp", lcModulo, IdTipoCompDet, IdbComp, IdMov, ;
			IdTipoComp, Fecha )
	EndFunc 
 	*===================================================================

	*=======================================================================================
	* Para Ingresos.
	*=======================================================================================
	* PrepararInsertarIngresos
	* - - - - - - - - - - - - - 
	* Devuelve basicamente la misma información (Xml) que el PrepararInsertar 
	* pero se agregan los sig. campos: ASCAsientosDet.IdCuenta y ASCAsientosDet.IdSubCuenta
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Function PrepararInsertarIngresos(lcXMLAsientos)
		Local loBizCuenta, loRes, lcXMLAsientosInt, llInterareaAutomatico 

		* No es necesario hacer Interarea
		llInterareaAutomatico = .F.
		*--------------------------------------------------------------
		* Obtiene cursores a partir del XML de los asientos que recibe
		*--------------------------------------------------------------
		loRes = This.XMLToResource(lcXMLAsientos, .T.)
		If This.IsOk
			This.ResourceToCursor(loRes)
		EndIf
		loRes.Reset
		*--------------------------------------------------------------
		*--------------------------------------------------------------
		* Crea un objeto BizCuenta, para usarlo al armar las cuentas
		*--------------------------------------------------------------
		If This.IsOk
			loBizCuenta = This.CrearBizCuenta()
		EndIf
		*--------------------------------------------------------------
		*--------------------------------------------------------------
		* Se traen los datos de las empresas, CCs, etc. de todos los asientos a grabar
		*--------------------------------------------------------------
		If This.IsOk
			This.TraerInfoParaArmarCuentas(loBizCuenta, llInterareaAutomatico)
		EndIf
		*--------------------------------------------------------------
		*--------------------------------------------------------------
		* Crea los cursores internos, que son los usados para grabar
		*--------------------------------------------------------------
		This.CrearCursoresInternosIngresos()	
		*--------------------------------------------------------------
		*--------------------------------------------------------------
		* Para cada Asiento (pueden venir varios juntos)
		*--------------------------------------------------------------
		Select AscAsientos
		Scan For This.IsOk
			*--------------------------------------------------------------
			* Filtra los detalles del asiento que se va a procesar
			* Hay 2 opciones acá:
			* - Que sean todos asientos del mismo comprobante: mandan el
			*		IdMov, después en el InsertarAsientos y NO mandan IdTipoComp,
			*		etc. en el detalle. Join por NroAsiento.
			* - Que sean asientos de varios comprobantes: mandan IdMov al Preparar.
			*		Join por IdTipoComp, Idb, IdMov, NroAsiento.
			*--------------------------------------------------------------
			If AscAsientos.IdMov = 0
				Set Filter To NroAsiento = AscAsientos.NroAsiento In AscAsientosDet
			Else
				Set Filter To ;
					IdTipoComp = AscAsientos.IdTipoComp And ;
					IdbComp = AscAsientos.IdbComp And ;
					IdMov = AscAsientos.IdMov And ;
					NroAsiento = AscAsientos.NroAsiento ;
				In AscAsientosDet
			Endif

			*--------------------------------------------------------------
			* Pasa el asiento del cursor de usuario al cursor interno			
			*--------------------------------------------------------------
			If This.IsOk
				This.PasarCursorUsuarioACursorInternoIngresos(loBizCuenta)
			EndIf			
			*--------------------------------------------------------------

		EndScan				
		*--------------------------------------------------------------
		*--------------------------------------------------------------
		* Obtiene el XML del cursor interno, que se va a devolver
		*--------------------------------------------------------------
		If This.IsOk
			loRes = This.CursorToResource("ASCAsientosInt", "ASCAsiento", .T.)
		Endif
		If This.IsOk
			lcXMLAsientosInt = This.ResourceToXML(loRes)
		Endif
		*--------------------------------------------------------------
		*--------------------------------------------------------------
		* Libera los cursores usados en el Insertar
		*--------------------------------------------------------------
		This.CerrarCursoresInsertar()
		*--------------------------------------------------------------
	
		Return lcXMLAsientosInt

	EndFunc
	*===================================================================	
	*===================================================================	
	Protected Proc CrearCursoresInternosIngresos()
	* CrearCursoresInternos
	* - - - - - - - - - - - 
	* Crea los cursores Internos que serán mandados al Insertar para grabar
	* deben ser similares a hacer un NuevoCompleto
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Create cursor ASCAsientosInt ( ;
			IdTipoCompDet I, ;
			IdbComp I, ;
			IdMov I, ;
			NroAsiento I, ;
			NroLinea I, ;
			Fecha T, ;
			IdTipoComp I, ;
			IdEmpresa I, ;
			IdRegion I, ;
			Idb I, ;
			NroCuenta C(30), ;
			DH C(1), ;
			Importe Y, ;
			Modulo C(3), ;	
			IdCuenta I, ;
			IdSubCuenta I ; 
		)
	EndProc
 	*===================================================================	
	*===================================================================	
	Protected Proc PasarCursorUsuarioACursorInternoIngresos(loBizCuenta)
	* PasarCursorUsuarioACursorInterno
	* - - - - - - - - - - - - - - - - -
	* Pasa los datos del asiento de los cursores de usuario a los internos
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lnNroLinea, lnIDRegion, lnNroCont, lnFCont
		Local lnCodEmp, lnCodReg, lnCodSubCue1, lnCodSubCue2
		Local lcCodificacionCuenta, lcSubcuenta

		*------------------------------------------------------------------------
		* Obtengo el código JDE de la empresa (que es = para todo el asiento)
		*------------------------------------------------------------------------
		lnCodEmp = This.ObtenerCodigoJDEdeCursor("E", ASCAsientos.IdEmpresa, loBizCuenta)
		*------------------------------------------------------------------------

		lnNroLinea = 0		&& El número de linea se inicializa a 0 para cada nuevo asiento
		
		Select ASCAsientosDet
		Scan For This.IsOk
			
			*---------------------------------------------------
			* Me paro en la información de la cuenta que corresponde
			*---------------------------------------------------
			This.PosicionarseEnInfoCuenta(ASCAsientosDet.Asiento, ASCAsientosDet.IdCuenta)
			*---------------------------------------------------
			*---------------------------------------------------
			* Me paro en la información de la subcuenta que corresponde
			*---------------------------------------------------
			lcSubcuenta = Space(0)
			If (Not IsNull(ASCAsientosDet.IdSubcuenta)) And (Not Empty(ASCAsientosDet.IdSubcuenta))
				This.PosicionarseEnInfoSubcuenta(ASCAsientosDet.IdSubcuenta)
				If This.IsOk
					lcSubcuenta = Alltrim(ASCSubcuentas.Subcuenta)
				Endif
			Endif
			*---------------------------------------------------
			*---------------------------------------------------
			* Obtengo el número de linea del asiento
			*---------------------------------------------------
			lnNroLinea = lnNroLinea + 1
			*---------------------------------------------------
			*---------------------------------------------------
			* Obtengo los datos del CC
			*---------------------------------------------------
			If This.IsOk
				This.ObtenerDatosCCdeCursor(ASCAsientosDet.Idb, @lnIDRegion, @lnNroCont, @lnFCont)
			Endif
			*---------------------------------------------------
			*---------------------------------------------------
			* Obtengo el código JDE de la región
			*---------------------------------------------------
			If This.IsOk
				lnCodReg = This.ObtenerCodigoJDEdeCursor("R", lnIDRegion, loBizCuenta)
			Endif
			*---------------------------------------------------
			*---------------------------------------------------
			* Obtengo la codificación de la cuenta contable
			*---------------------------------------------------
			If This.IsOk
				lcCodificacionCuenta = loBizCuenta.ArmarCodCuenta( ;
					Alltrim(ASCInfoCuentas.Mask), lnCodEmp, lnCodReg, lnFCont, ; 
				 	lnNroCont, Alltrim(ASCInfoCuentas.CuentaObjeto), Alltrim(ASCInfoCuentas.SubCta), ;
				 	ASCAsientosDet.SubCuenta1, ASCAsientosDet.SubCuenta2, ;
				 	ASCAsientosDet.SubCuenta3, ASCAsientosDet.SubCuenta4, ;
				 	lcSubcuenta)
				If Not loBizCuenta.IsOk
					This.Err.SetFrom(loBizCuenta.Err,loBizCuenta.Err.value)
				Endif
			
			Endif
			*---------------------------------------------------
			*---------------------------------------------------
			* Pongo los datos de la linea de detalle
			*---------------------------------------------------
			If This.IsOk
				Append Blank In ASCAsientosInt
				Replace	;
					IdTipoCompDet 	with ASCAsientos.IdTipoCompDet, ;
					IdbComp 		with ASCAsientos.IdbComp, ;
					IdMov 			with ASCAsientos.IdMov, ;
					NroAsiento		with ASCAsientosDet.NroAsiento, ;
					NroLinea 		with lnNroLinea, ;
					Fecha 			with ASCAsientos.Fecha, ;
					IdTipoComp	 	with ASCAsientos.IdTipoComp, ;
					IdEmpresa 		with ASCAsientos.IdEmpresa, ;
					IdRegion 		with lnIDRegion, ;
					Idb		 		with ASCAsientosDet.Idb, ;
					NroCuenta 		with lcCodificacionCuenta, ;
					DH 				with ASCAsientosDet.DH, ;
					Importe 		with ASCAsientosDet.Importe, ;
					Modulo 			with ASCAsientos.Modulo ;
					IdCuenta		with ASCAsientosDet.IdCuenta ;
					IdSubCuenta		with ASCAsientosDet.IdSubCuenta ;
				In ASCAsientosInt
			Endif
			*---------------------------------------------------
			
		Endscan

	EndProc
 	*===================================================================	
	Function i_RPTListarDescuentos(lnIdEmpresa , lnIdRegion , ldDesde, ldHasta)
		*-- Servicio q invoca datos para Reporte de Asientos
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("RPTListarDescuentos",lnIdEmpresa , lnIdRegion , ldDesde, ldHasta)
			Return This.Res.Save()
		EndIf
		Return null
	EndFunc
	*===================================================================

Enddefine

**************************************************************************************
Define Class ASCAsiento as CWrapper olepublic
**************************************************************************************
	*===================================================================
	Function RPTListarAsientos(lcXmlErr,lcTerminal,lcReqFormats,lnIdtipoComp,lnIdb,lnIdMov,lnOpcion)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarAsientos(lnIdtipoComp,lnIdb,lnIdMov,lnOpcion);
			))
	EndFunc
	*===================================================================
	Function RPTListarDescuentos(lcXmlErr,lcTerminal,lcReqFormats,lnIdEmpresa , lnIdRegion , ldDesde, ldHasta)
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_RPTListarDescuentos(lnIdEmpresa , lnIdRegion , ldDesde, ldHasta);
			))
	EndFunc
	*===================================================================
EndDefine