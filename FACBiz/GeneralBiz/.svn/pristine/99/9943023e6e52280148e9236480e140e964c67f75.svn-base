***********************************************************************************
* bizASCAsiento.Prg
* Asiento contable - cabecera
***********************************************************************************

#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"
#define INTERAREA "INTERAREA"
**************************************************************************************
Define class bizASCAsientoSAP as CBizEntSimple
**************************************************************************************

	NomEntidad = "ASCAsientoSAP"		
	DataServer = "ASC"			
	PrefijoSp = "ASCAsientoSAP_"	
 	ClaseDsc = "DscEntMult"		&& Para que el Insertar inserte todo el cursor interno del asiento junto
 
	
	*===================================================================
	* AsientoVacio
	* - - - - - - -
	* Obtiene un cursor vacío del asiento, para que la valorización
	* lo complete con los datos.
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Proc AsientoVacio()
	
		* Cabecera del asiento
		Create cursor ASCAsientoCab ( ;
			NroAsiento I, ;			
			FhDoc D, ;
			IdEmpresa I, ;
			IdRegion I, ;
			Modulo C(3), ;
			IdbComp I, ;
			IdTipoComp I, ;
			IdTipoCompDet I, ;
			IdMov	I, ;			
			FhImpCont D, ;
			Referencia C(16), ;
			Texto C(50), ;
			Cai N(18), ;
			Moneda I, ;
			TipoCambio Y, ;
			FhConversion D, ;
			IdAsiento I ;
		)
		
&& 30/07/2008 - Andrea Long - Agrego campos SSnoCom y NoCom al cursor
		* Detalle del asiento
		Create cursor ASCAsientoDet ( ;
			NroAsiento I, ;			
			NroLinea I, ;
			Modulo C(3), ;
			ClaveCont I, ;
			Idb I, ;
			Asiento C(30), ;		
			IdCuenta I, ;			
			IdCuentaSAP I, ;			
			IdSubcuenta I, ;		
			IdDatoMSAP I, ;		
			CuentaSAP C(10), ;
			TipoCtaSAP C(1), ;
			Sector C(1), ;			
			Seccion C(1), ;			
			DH C(1), ;				
			Signo I, ;
			idRegionAdm I, ;
			Importe Y, ;
			Texto C(50), ;
			CeCo C(10), ;
			CeBe C(10), ;
			Asignacion C(18), ;
			IdentImp C(100), ;
			BaseImponible C(1), ;
			CME C(1), ;
			DatIVA Y , ;
			IdAsiento I, ;
			SSNoCom c(3), ;
			NoCom c(1) ;
		)
		
		* Detalle del asiento comprobante
		Create cursor ASCAsientoDetCom ( ;
			NroAsiento I, ;
			NroLinea I, ;
			Modulo C(3), ;
			CondPag C(10), ;
			BloqueoPag C(1), ;
			ViaPago C(1), ;
			FhValor D, ;
			IdentRet C(100), ;
			FhBaseVto D, ;
			CalcImp C(1), ;
			IdAsiento I ;
		)
		
		* Detalle del asiento clientes
		Create cursor ASCAsientoDetCli ( ;
			NroAsiento I, ;		
			NroLinea I, ;
			Modulo C(3), ;
			NomCli C(35), ;
			LocCli C(35), ;
			PaisCli C(3), ;
			TipoDoc I , ;
			NroDoc C(16), ;
			TipoImp I , ;
			IdAsiento I ;
		)	
	EndProc	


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
	* Output:
	* XML con los asientos listos para grabar
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*--AVP ATENCION: REVISAR:
*-- A) PARAMETRO LLDEVOLVERDSADO ES TEMPORAL. NO VA. SE DEBERA REVISAR EL METODO 
*--      ASCASIENTOS.PREPARARINSERTAR(), PARA VERIFICAR CÓMO SE DEVOLVÍA ANTES.
*--B)  LLUSARINTERAREAAUTO FALTA SER DESARROLLADO.
*--C)  CERRAR LOS CURSORES CREADOS (Por ej "losasientos")
	Function PrepararInsertar(llDevolverDSADO, llUsarInterAreaAuto)
		Local lcXmlAsientos, lbOk
		Local wmodulo, wnroAsiento, wdh, wimporte, wMaxLinea, widb
		Local loRes, lcXmlIdb, lcTag, lcXmlIdb2
		
		Local lnCant, lcMsg
		
		* Valido la 
		lbok = this.Validar()
		If lbOk
			
			** Cabecera
			
			
			* Inserto valor default en Moneda
			Update ASCAsientoCab set moneda = 1 where moneda is null or empty(moneda)
			Update ASCAsientoCab set fhImpCont = FhDoc where FhImpCont is null or Empty(FhImpCont)
			
			* Peso Chileno		
			Update ASCAsientoCab set TipoCambio = TipoCambio * 1000 where moneda = 3
			
			* Actualizo Empresa y Region
			Select distinct idb ;
			From  ASCAsientoDet ;
			Into Cursor LosIdbs readwrite
			
			
			Select ASCAsientoCab
			Go top
			Scan 
				Select LosIdbs
				Locate for idb = ASCAsientoCab.idbComp
				If Eof()
					Append Blank
					Replace idb with ASCAsientoCab.idbComp
				EndIf
				Select ASCAsientoCab
			EndScan
			
			loRes = Createobject('CRes')
			loRes.Reset
			loRes.AddCursor('LosIdbs')
			loRes.ReqFormats = 'TS.ATT'
			lcXmlIdb = loRes.Save('LosIdbs')
			loRes = Null
			lcTag = 'LosIdbs'
			
			*this.i_leer(lcXml, lcTag)
			this.res.ReqFormats = 'TS.ATT'
			lcXmlIdb2 = This.i_ListarCCs(lcXmlIdb, lcTag)
			
			If Not this.IsOk
				This.Err.SetFrom(this.Err, this.Err.Value)
				Return Null
			EndIf

			*-- Levanto cursor
			loRes = This.Global.GetResource()
			*a.Idb, b.idEmpresa, b.idRegion, b.idFC, b.CC, IdRegionAdm = b.idRegion
			loRes.SetTableDef( 0, , ,"DatosIdb", "Idb I, idEmpresa I, idRegion I, idFC I, CC I, IdRegionAdm I")
			loRes.DefaultTableType = 'C'
			loRes.ReqFormats = 'TS.ATT'
			loRes.Load(lcXmlIdb2)
			If Not loRes.IsOk
				This.Err.SetFrom(loRes.Err, loRes.Err.Value)
				Return Null
			EndIf
			loRes.Reset()

			
			Select DatosIdb
			Go top
			Scan 
				*Select AscAsientoCab
				Replace all idempresa with DatosIdb.idempresa, idregion with DatosIdb.Idregion for idbcomp = DatosIdb.Idb in AscAsientoCab
				* Agrego Region Administrativa
				Replace all idregionAdm with datosIdb.IdRegionAdm for idb = datosidb.idb in AscAsientoDet
				Replace all sector with "0", seccion with "0" For((not Empty(ceco) or not Empty(Cebe)) and Empty(sector) and Empty(seccion)) in ASCAsientoDET
				*	Update ASCAsientoDet set CeCo with .... where Upper(CeCo) = 'X'
				* Agrego CeCo 
				wCeCoBe = Alltrim(Str(datosIdb.idregionAdm)) + Alltrim(Str(idFc)) + Right("0000" + Alltrim(Str(CC)),4) 
				Replace all CeCo with wCeCoBe for Upper(CeCo) = 'X' and idb = datosidb.idb in ASCAsientoDet
				* Agrego CeBe
				Replace all CeBe with wCeCoBe for Upper(CeBe) = 'X' and idb = datosidb.idb in ASCAsientoDet
				* Sector y Seccion en 0 cuando Ceco o Cebe = 000090
				Replace all sector with "0", seccion with "0" For ceco = "000090" or Cebe = "000090" in ASCAsientoDET
				
			EndScan
			
			* Agrego Signo
			Update ASCAsientoDet set Signo = 1 where DH = "D"
			Update ASCAsientoDet set Signo = -1 where DH = "H"
			
			* Agrego Asignacion
			Update ASCAsientoDet set Asignacion = CeCo where Upper(Asignacion) = 'X' and not Empty(CeCo)
			Update ASCAsientoDet set Asignacion = CeBe where Upper(Asignacion) = 'X' and not Empty(CeBe)
			
			&& 30/07/2008 - Andrea Long - Actualizo campo NoCom con 'X' si está informado SSNoCom
			UPDATE ASCAsientoDet set NoCom = 'X' WHERE NOT EMPTY(SSNoCom)
			
			
			** INTERAREA
			If llUsarInterAreaAuto
			
				Select 	Modulo, NroAsiento, IdRegionAdm, Sum((Importe + DatIVA)* signo) as Diferencia, Min(idb) as idb ;
				from	ASCAsientoDet ;
				group by Modulo, NroAsiento, IdRegionAdm ;
				having sum((Importe + dativa) * signo) <> 0 ;
				into cursor InterArea readwrite
				
				select	Modulo, NroAsiento, Max(nroLinea) as MaxLinea ;
				from	ASCAsientoDet ;
				group by Modulo, NroAsiento ;
				into cursor InterLinea readwrite
				
				
				Select Interarea
				Go top
				DO while not Eof("Interarea")
					
					wmodulo = modulo
					wnroAsiento = NroAsiento
					widb = idb
					widRegionAdm = IdRegionAdm
					If Diferencia < 0
						wdh = "D"
						wsigno = 1
					Else
						wdh = "H"
						wsigno = -1
					EndIf
					wimporte = Abs(Diferencia)
					
					Select InterLinea
					Locate for Modulo = wmodulo and NroAsiento = wNroAsiento
					If not Eof()
						wMaxLinea = MaxLinea + 1
						replace MaxLinea with wMaxLinea
					EndIf
					
					Select ASCAsientoDet
					Append Blank
					Replace NroAsiento with wnroAsiento, NroLinea with WMaxLinea, Modulo with WModulo, idb with wIdb, ;
						idCuentaSAP with 633, DH with wdh, Importe with Wimporte, TipoCtaSAP with "O" , signo with wsigno, ;
						idRegionAdm with widregionAdm in ASCAsientoDet
					
					Select Interarea
					Skip
				
				
				EndDo
	
				Select interarea
				Use
				Select InterLinea
				Use
	
			EndIf
			** Fin INTERAREA
			
			* Armar Cuenta *
			this.ArmarCuenta ()

			**** Ctrol Ctas sin informar
			* sacar una vez realizada la validacion
			*replace ALL CuentaSAP WITH ALLTRIM(asiento)+ "-" + ALLTRIM(STR(idsubcuenta))+"-" + ALLTRIM(STR(IdCuenta)) +"-" + ALLTRIM(STR(IdCuentaSAP)) FOR EMPTY(CuentaSAP) IN ASCAsientoDet
			
			* - Busca si hay cuantas inexistentes
			lnCant = 0
			lcMsg = ""
			Select ASCAsientoDet
			Count All For Empty(CuentaSAP) To lnCant
			If lnCant > 0
				Select ASCAsientoDet
				Scan For Empty(CuentaSAP)
				
					lcMsg = lcMsg + Alltrim(Str(NroAsiento)) + " - " +;
						"Asiento: " + Alltrim(Asiento) + ", " + ;
						"IdSubCuenta: " + Alltrim(Str(IdSubCuenta)) + ", " + ;
						"IdCuenta: " + Alltrim(Str(IdCuenta)) + ", " + ;
						"IdCuentaSAP: " + Alltrim(Str(IdCuentaSAP)) + ". " + Chr(13)
				Endscan
	 
				This.Err.SetNew(99, "No se encontró la configuración de las siguientes cuentas: " + Chr(13) + lcMsg)
				Return .F.
			Endif
			**** Fin Ctrol Ctas sin informar
			
			* Calcular Clave de contabilizacion
			replace all ClaveCont with 40 for TipoCtaSap = "O" and DH = "D" in ASCAsientoDet
			replace all ClaveCont with 50 for TipoCtaSap = "O" and DH = "H" in ASCAsientoDet
			replace all ClaveCont with  1 for TipoCtaSap = "C" and DH = "D" and (Empty(CME) or CME = '/') in ASCAsientoDet
			replace all ClaveCont with 11 for TipoCtaSap = "C" and DH = "H" and (Empty(CME) or CME = '/') in ASCAsientoDet
			replace all ClaveCont with  9 for TipoCtaSap = "C" and DH = "D" and (not Empty(CME) and CME <> '/')  in ASCAsientoDet
			replace all ClaveCont with 19 for TipoCtaSap = "C" and DH = "H" and (not Empty(CME) and CME <> '/')  in ASCAsientoDet
			replace all ClaveCont with 21 for TipoCtaSap = "P" and DH = "D" and (Empty(CME) or CME = '/') in ASCAsientoDet
			replace all ClaveCont with 31 for TipoCtaSap = "P" and DH = "H" and (Empty(CME) or CME = '/') in ASCAsientoDet
			replace all ClaveCont with 29 for TipoCtaSap = "P" and DH = "D" and (not Empty(CME) and CME <> '/')  in ASCAsientoDet
			* Mantis 24171 - Modificación datos Cuenta y ClaveCont de asientos "Adelantos de Sueldos" - 20/30/2017 - Baufest - Bianca Castro
			* En los comprobantes de Adelanto de Sueldos en uno de los registros, actualmente se informa
			* campo clavecont="39", cme="O" y el campo cuentasap="0FFS_XXXX" (XXXX = Nro local).
			* El requerimiento es que en lugar de 39, O y 0FFS_XXXX se informe clavecont="50", cme=" " y cuentasap="0001111015" 
			* El cambio de la CuentaSAP ocurre en el SP: BOFAsientosSAP_207 
			*!*	Inicialmente se coloca ClaveCont=39 segun las condiciones actuales
			replace all ClaveCont with 39 for TipoCtaSap = "P" and DH = "H" and (not Empty(CME) and CME <> '/')  in ASCAsientoDet
			*!*	Para las ClaveCont=39 que tengan CME='O' se cambia a ClaveCont=50 y CME="", de esta forma se restringue la modificacion de ClaveCont y CME
			*!*	a los comprobantes de Adelanto de Sueldos
			*!*	Se agrega la condicion Modulo='BOF' para no afectar otros modulos del SGC que utilizan este mismo metodo para asientos contables
			replace all ClaveCont with 50, CME with "" for ClaveCont = 39 and CME = 'O' and Modulo = 'BOF' in ASCAsientoDet
			* FIN: Mantis 24171 - Modificación datos Cuenta y ClaveCont de asientos "Adelantos de Sueldos" - 20/30/2017 - Baufest - Bianca Castro
			
			* Armar XML de Asientos para devolver...
			lores = This.Global.getresource()
			
			
			If llDevolverDSADO
				loRes.ReqFormats = 'DS.ADO'
			Else
				loRes.ReqFormats = 'TS.ATT'
			EndIf
			
			lores.addcursor ("ASCAsientoCab", "ASCAsientoCab")
			lores.addcursor ("ASCAsientoDet", "ASCAsientoDet")
			lores.addcursor ("ASCAsientoDetCli", "ASCAsientoDetCli")
			lores.addcursor ("ASCAsientoDetCom", "ASCAsientoDetCom")
			lcxmlAsientos = lores.Save()
			
		EndIf

		
		
		Return Iif(This.isok, lcXmlAsientos, Null)
	Endfunc
	*===================================================================	
 	*===================================================================	
*-- ATENCION AVP: llRecibirDSADO es un parámetro OPCIONAL que no debería ir
*-- si se está recibiendo un DSADO. ¿Anteriormente se recibía un DS.ADO?
*-- REVISAR SI ESTO ES ASI.
	Proc InsertarAsientos(lcXMLAsientosPreparados, llRecibirDSADO)
		Local loRes, lcLista, lcxmlAsientoCab, lcXmlAsc2, lcxmlAsientoDet
		
		loRes = This.Global.GetResource()
		loRes.DefaultTableType = 'C'


If !llRecibirDSADO
		loRes.SetTableDef( 0, , ,"ASCAsientoCab", "NroAsiento I, FhDoc D, IdEmpresa I, IdRegion I, Modulo C(3), IdbComp I, IdTipoComp I, IdTipoCompDet I, IdMov I, FhImpCont D, Referencia C(16), Texto C(50), Cai N(18), Moneda I, TipoCambio Y, FhConversion D")
		
		lclista = "NroAsiento I, NroLinea I, Modulo C(3), ClaveCont I, Idb I,Asiento C(30), IdCuenta I, CME C(1), "
		lcLista = LcLista + "Sector C(1), Seccion C(1), IdSubcuenta I, DH C(1), Signo I, idRegionAdm I, Importe Y, Texto C(50), CeCo C(6), CeBe C(6), Asignacion C(18), IdentImp C(100), BaseImponible C(1), CuentaSAP C(10),DatIVA Y, IdAsiento I, idDatomSAP I "
		lcLista = LcLista + ", SSNoCom C(3), NoCom C(1)"
		loRes.SetTableDef( 1, , ,"ASCAsientoDet", lcLista )
		
		loRes.SetTableDef( 2, , ,"ASCAsientoDetCli", "NroAsiento I, NroLinea I, Modulo C(3), NomCli C(35), LocCli C(35), PaisCli C(3), TipoDoc I, NroDoc C(16), TipoImp I, IdAsiento I")
		loRes.SetTableDef( 3, , ,"ASCAsientoDetCom", "NroAsiento I, NroLinea I, Modulo C(3), CondPag C(10), BloqueoPag C(1), ViaPago C(1), FhValor D,  IdentRet C(100), FhBaseVto D, CalcImp C(1), IdAsiento I")
		
		loRes.ReqFormats = 'TS.ATT'
EndIf


		loRes.Load(lcXmlAsientosPreparados)
		If Not loRes.IsOk
			This.Err.SetFrom(loRes.Err, loRes.Err.Value)
			Return Null
		EndIf
		loRes.Reset()

		lores = This.Global.getresource()
		loRes.ReqFormats = 'TS.ATT'
		lores.addcursor ("ASCAsientoCab", "ASCAsientoCab")
		lcxmlAsientoCab = lores.Save()
		
		* grabo cabecera y obtengo IdNroAsiento..
				
		this.res.reset
		this.res.ReqFormats = 'TS.ATT'
		lcXmlAsc2 = This.i_InsertarCab(lcxmlAsientoCab, "ASCAsientoCab")
		If Not this.IsOk
			This.Err.SetFrom(this.Err, this.Err.Value)
			Return Null
		EndIf
				

		loRes = This.Global.GetResource()
		loRes.SetTableDef( 0, , ,"IdAsientos", "IdAsiento I, NroAsiento I")
		loRes.DefaultTableType = 'C'
		loRes.ReqFormats = 'TS.ATT'
		loRes.Load(lcXmlAsc2)
		If Not loRes.IsOk
			This.Err.SetFrom(loRes.Err, loRes.Err.Value)
			Return Null
		EndIf
		loRes.Reset()

		Select IdAsientos
		Go top
		Scan 
			Replace all idAsiento with IdAsientos.idAsiento for nroAsiento = IdAsientos.nroAsiento in ASCAsientoDet
			Replace all idAsiento with IdAsientos.idAsiento for nroAsiento = IdAsientos.nroAsiento in ASCAsientoDetCli
			Replace all idAsiento with IdAsientos.idAsiento for nroAsiento = IdAsientos.nroAsiento in ASCAsientoDetCom
		EndScan

		* Grabo DETALLES		
		* grabo Detalle 
		lores = This.Global.getresource()
		loRes.ReqFormats = 'TS.ATT'
		lores.addcursor ("ASCAsientoDet", "ASCAsientoDet")
		lcxmlAsientoDet = lores.Save()

		this.res.reset
		this.res.ReqFormats = 'TS.ATT'
		This.i_InsertarDet(lcxmlAsientoDet, "ASCAsientoDet")
		If Not this.IsOk
			This.Err.SetFrom(this.Err, this.Err.Value)
			Return Null
		EndIf
				
		* grabo Detalle Cliente
		If Reccount("ASCAsientoDetCli") > 0
			lores = This.Global.getresource()
			loRes.ReqFormats = 'TS.ATT'
			lores.addcursor ("ASCAsientoDetCli", "ASCAsientoDetCli")
			lcxmlAsientoDet = lores.Save()
*!*				this.res.reset
*!*				this.res.ReqFormats = 'TS.ATT'
			This.i_InsertarDetCli(lcxmlAsientoDet, "ASCAsientoDetCli")
			If Not this.IsOk
				This.Err.SetFrom(this.Err, this.Err.Value)
				Return Null
			EndIf
		EndIf
		
		* grabo Detalle Comprobante
		If Reccount("ASCAsientoDetCom") > 0
			lores = This.Global.getresource()
			loRes.ReqFormats = 'TS.ATT'
			lores.addcursor ("ASCAsientoDetCom", "ASCAsientoDetCom")
			lcxmlAsientoDet = lores.Save()
			this.res.reset
			this.res.ReqFormats = 'TS.ATT'
			This.i_InsertarDetCom(lcxmlAsientoDet, "ASCAsientoDetCom")
			If Not this.IsOk
				This.Err.SetFrom(this.Err, this.Err.Value)
				Return Null
			EndIf
		EndIf				
		
		
		

		*Return This.isok
		Return Iif(This.isok,'',Null)
	EndProc
 	*===================================================================	
 	*===================================================================	
	Function Validar()
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lnDebe, lnHaber, lnCountZero, lnCountOtraLetra
		Local lcModulo, lnNroAsiento, lnCountDet
		
		Select ASCAsientoCAB 
		Go Top
		Scan 
			lcModulo = ASCAsientoCab.Modulo
			lnNroAsiento = ASCAsientoCab.NroAsiento
			replace modulo with lcModulo for nroasiento = lnNroAsiento in ASCAsientoDet
			replace modulo with lcModulo for nroasiento = lnNroAsiento in ASCAsientoDetCom
			replace modulo with lcModulo for nroasiento = lnNroAsiento in ASCAsientoDetCli

			
			** hacer la validacion por cada cabecera y no en total...
			Select ASCAsientoDet
			
			* - Valido que el Asiento tenga detalle
			Count All For nroasiento = lnNroAsiento To lnCountDet
			If lnCountDet = 0 
				This.Err.SetNew(99, "El Asiento no tiene detalle" + Str(nroAsiento))
				Return .F.
			EndIf
			
			* - Valido que los importes sean valores absolutos
			Count All For nroasiento = lnNroAsiento  and importe < 0 To lnCountDet
			If lnCountDet > 0 
				This.Err.SetNew(99, "El Importe del asiento debe estar en Valor Absoluto" + Str(nroAsiento))
				Return .F.
			EndIf
			
			* - Valido que el valor del importe no sea muy grande
			Count All For nroasiento = lnNroAsiento  and importe > 9999999999.99 To lnCountDet  
			If lnCountDet > 0 
				This.Err.SetNew(99, "El Importe no puede ser mayor a 9999999999.99" + Str(nroAsiento))
				Return .F.
			EndIf
 			
			* - Que en el campo DH venga D o H
			Count All For (DH <> 'D' And DH <> 'H') and nroasiento = lnNroAsiento To lnCountOtraLetra
			If lnCountOtraLetra > 0
				This.Err.SetNew(99, "El contenido del campo DH debe ser siempre 'D' o 'H'" + Str(nroAsiento))
				Return .F.
			EndIf
			
			* - Que no vengan importes en 0 
			Count All For Importe + DatIva = 0 and nroasiento = lnNroAsiento To lnCountZero
			If lnCountZero > 0
				This.Err.SetNew(99, "No pueden realizarse asientos con importe 0" + Str(lnNroAsiento))
				Return .F.
			EndIf
			
			* - Que el asiento salde
			Sum Importe + DatIVA All For DH == 'D' and nroasiento = lnNroAsiento To lnDebe   
			Sum Importe + DatIVA All For DH == 'H' and nroasiento = lnNroAsiento To lnHaber
			
			If lnDebe <> lnHaber
				This.Err.SetNew(100, "El asiento no salda" + Str(lnNroAsiento))
				Return .F.
			Endif
			Select ASCAsientoCab
		
		EndScan
		
		Return .T.

		

	Endfunc


	*===================================================================
	Function ArmarCuenta()
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loRes, lcXmlCta, lcTag, lcXmlCta2, lcXmlSubCta, lcXmlSubCta2, lcXmlAsc, lcXmlAsc2


		** Agrego CuentaSAP **
		* DatosMaestrosSAP
		Select Distinct idDatoMSAP ;
			From  ASCAsientoDet ;
			where	idDatoMSAP <> 0 ;
			Into Cursor LosDatosMSAP Readwrite

		If Reccount('LosDatosMSAP') > 0
			loRes = Createobject('CRes')
			loRes.Reset
			loRes.AddCursor('LosDatosMSAP')
			loRes.ReqFormats = 'TS.ATT'
			lcXmlCta = loRes.Save('LosDatosMSAP')
			loRes = Null
			lcTag = 'LosDatosMSAP'

			This.res.Reset
			This.res.ReqFormats = 'TS.ATT'
			lcXmlCta2 = This.i_ListarDatosMSAP(lcXmlCta, lcTag)

			If Not This.IsOk
				This.Err.SetFrom(This.Err, This.Err.Value)
				Return Null
			Endif

			*-- Levanto cursor
			loRes = This.Global.GetResource()
			loRes.SetTableDef( 0, , ,"DatosCta", "IdDatoMSAP I, CuentaSAP c(10)")
			loRes.DefaultTableType = 'C'
			loRes.ReqFormats = 'TS.ATT'
			loRes.Load(lcXmlCta2)
			If Not loRes.IsOk
				This.Err.SetFrom(loRes.Err, loRes.Err.Value)
				Return Null
			Endif
			loRes.Reset()

			Select DatosCta
			Go Top
			Scan
				Replace All CuentaSAP With Alltrim(DatosCta.CuentaSAP) For idDatoMSAP = datosCta.idDatoMSAP And Empty(CuentaSAP) In ASCAsientoDet
			Endscan
		Endif

		* CuentasSAP
		Select Distinct idcuentaSAP ;
			From  ASCAsientoDet ;
			where	idcuentasap <> 0 ;
			Into Cursor LasCtasSAP Readwrite

		If Reccount('LasCtasSAP') > 0
			loRes = Createobject('CRes')
			loRes.Reset
			loRes.AddCursor('LasCtasSAP')
			loRes.ReqFormats = 'TS.ATT'
			lcXmlCta = loRes.Save('LasCtasSAP')
			loRes = Null
			lcTag = 'LasCtasSAP'

			This.res.Reset
			This.res.ReqFormats = 'TS.ATT'
			lcXmlCta2 = This.i_ListarCuentasSAP(lcXmlCta, lcTag)

			If Not This.IsOk
				This.Err.SetFrom(This.Err, This.Err.Value)
				Return Null
			Endif

			*-- Levanto cursor
			loRes = This.Global.GetResource()
			*a.Idb, b.idEmpresa, b.idRegion, b.idFC, b.CC, IdRegionAdm = b.idRegion
			loRes.SetTableDef( 0, , ,"DatosCta", "IdCuentaSAP I, CuentaSAP c(7)")
			loRes.DefaultTableType = 'C'
			loRes.ReqFormats = 'TS.ATT'
			loRes.Load(lcXmlCta2)
			If Not loRes.IsOk
				This.Err.SetFrom(loRes.Err, loRes.Err.Value)
				Return Null
			Endif
			loRes.Reset()

			Select DatosCta
			Go Top
			Scan
				Replace All CuentaSAP With "000"+Alltrim(DatosCta.CuentaSAP) For idCuentaSAP = datosCta.idCuentaSAP And Empty(CuentaSAP) In ASCAsientoDet
			Endscan
		Endif


		* SubCuentas
		Select Distinct idsubcuenta ;
			From  ASCAsientoDet ;
			where	idsubcuenta <> 0 ;
			Into Cursor LasSubCtas Readwrite

		If Reccount('LasSubCtas') > 0
			loRes = Createobject('CRes')
			loRes.Reset
			loRes.AddCursor('LasSubCtas')
			loRes.ReqFormats = 'TS.ATT'
			lcXmlSubCta = loRes.Save('LasSubCtas')
			loRes = Null
			lcTag = 'LasSubCtas'

			This.res.Reset
			This.res.ReqFormats = 'TS.ATT'
			lcXmlSubCta2 = This.i_ListarSubCuentas(lcXmlSubCta, lcTag)

			If Not This.IsOk
				This.Err.SetFrom(This.Err, This.Err.Value)
				Return Null
			Endif

			*-- Levanto cursor

			loRes = This.Global.GetResource()
			loRes.SetTableDef( 0, , ,"DatosSubCta", "IdSubCuenta I, CuentaSAP c(7), IdCuentaSAP I")
			loRes.DefaultTableType = 'C'
			loRes.ReqFormats = 'TS.ATT'
			loRes.Load(lcXmlSubCta2)
			If Not loRes.IsOk
				This.Err.SetFrom(loRes.Err, loRes.Err.Value)
				Return Null
			Endif
			loRes.Reset()

			Select DatosSubCta
			Go Top
			Scan
				*			Replace all CuentaSAP with "000"+ alltrim(DatosSubCta.CuentaSAP) for idsubCuenta = datosSubCta.idSubCuenta and Empty(CuentaSAP) in ASCAsientoDet
				Replace All CuentaSAP 	With "000"+ Alltrim(DatosSubCta.CuentaSAP) ,;
					IdCuentaSAP With DatosSubCta.IdCuentaSAP  			    ;
					for idsubCuenta = datosSubCta.idSubCuenta And Empty(CuentaSAP) In ASCAsientoDet
			Endscan
		Endif

		* Cuentas
		Select Distinct idcuenta ;
			From  ASCAsientoDet ;
			where	idcuenta <> 0 ;
			Into Cursor LasCtas Readwrite

		If Reccount('LasCtas') > 0
			loRes = Createobject('CRes')
			loRes.Reset
			loRes.AddCursor('LasCtas')
			loRes.ReqFormats = 'TS.ATT'
			lcXmlCta = loRes.Save('LasCtas')
			loRes = Null
			lcTag = 'LasCtas'

			This.res.Reset
			This.res.ReqFormats = 'TS.ATT'
			lcXmlCta2 = This.i_ListarCuentas(lcXmlCta, lcTag)

			If Not This.IsOk
				This.Err.SetFrom(This.Err, This.Err.Value)
				Return Null
			Endif

			*-- Levanto cursor
			loRes = This.Global.GetResource()
			*a.Idb, b.idEmpresa, b.idRegion, b.idFC, b.CC, IdRegionAdm = b.idRegion
			loRes.SetTableDef( 0, , ,"DatosCta", "IdCuenta I, CuentaSAP c(7), IdCuentaSAP I")
			loRes.DefaultTableType = 'C'
			loRes.ReqFormats = 'TS.ATT'
			loRes.Load(lcXmlCta2)
			If Not loRes.IsOk
				This.Err.SetFrom(loRes.Err, loRes.Err.Value)
				Return Null
			Endif
			loRes.Reset()

			Select DatosCta
			Go Top
			Scan
				*			Replace all CuentaSAP with "000"+Alltrim(DatosCta.CuentaSAP) for idCuenta = datosCta.idCuenta and Empty(CuentaSAP) in ASCAsientoDet
				Replace All CuentaSAP 	With "000"+Alltrim(DatosCta.CuentaSAP) 	,;
					IdCuentaSAP With DatosCta.IdCuentaSAP			;
					for idCuenta = datosCta.idCuenta And Empty(CuentaSAP) In ASCAsientoDet
			Endscan
		Endif

		* Asiento
		Select Distinct Asiento ;
			From  ASCAsientoDet ;
			where Not Empty(asiento);
			Into Cursor LosAsientos Readwrite

		If Reccount('LosAsientos') > 0
			loRes = Createobject('CRes')
			loRes.Reset
			loRes.AddCursor('LosAsientos')
			loRes.ReqFormats = 'TS.ATT'
			lcXmlAsc = loRes.Save('LosAsientos')
			loRes = Null
			lcTag = 'LosAsientos'

			This.res.Reset
			This.res.ReqFormats = 'TS.ATT'
			lcXmlAsc2 = This.i_ListarAsientos(lcXmlAsc, lcTag)

			If Not This.IsOk
				This.Err.SetFrom(This.Err, This.Err.Value)
				Return Null
			Endif

			*-- Levanto cursor

			loRes = This.Global.GetResource()
			loRes.SetTableDef( 0, , ,"DatosAsiento", "Asiento c(30), CuentaSAP c(7), IdCuentaSAP I")
			loRes.DefaultTableType = 'C'
			loRes.ReqFormats = 'TS.ATT'
			loRes.Load(lcXmlAsc2)
			If Not loRes.IsOk
				This.Err.SetFrom(loRes.Err, loRes.Err.Value)
				Return Null
			Endif
			loRes.Reset()


			Select DatosAsiento
			Go Top
			Scan
				Replace All CuentaSAP With "000"+Alltrim(DatosAsiento.CuentaSAP) 	,;
					IdCuentaSAP With DatosAsiento.IdCuentaSAP				 ;
					for Asiento = datosAsiento.Asiento  And Empty(CuentaSAP) In ASCAsientoDet
			Endscan
		Endif
	EndFunc
 	*===================================================================	
	Function ArmarCuenta_old()
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Local loRes, lcXmlCta, lcTag, lcXmlCta2, lcXmlSubCta, lcXmlSubCta2, lcXmlAsc, lcXmlAsc2

	** Agrego CuentaSAP **
	* CuentasSAP
	Select distinct idcuentaSAP ;
	From  ASCAsientoDet ;
	where	idcuentasap <> 0 ;
	Into Cursor LasCtasSAP readwrite
	
	If Reccount('LasCtasSAP') > 0 
		loRes = Createobject('CRes')
		loRes.Reset
		loRes.AddCursor('LasCtasSAP')
		loRes.ReqFormats = 'TS.ATT'
		lcXmlCta = loRes.Save('LasCtasSAP')
		loRes = Null
		lcTag = 'LasCtasSAP'
		
		this.res.reset
		this.res.ReqFormats = 'TS.ATT'
		lcXmlCta2 = This.i_ListarCuentasSAP(lcXmlCta, lcTag)
		
		If Not this.IsOk
			This.Err.SetFrom(this.Err, this.Err.Value)
			Return Null
		EndIf
	
		*-- Levanto cursor
		loRes = This.Global.GetResource()
		*a.Idb, b.idEmpresa, b.idRegion, b.idFC, b.CC, IdRegionAdm = b.idRegion
		loRes.SetTableDef( 0, , ,"DatosCta", "IdCuentaSAP I, CuentaSAP c(7)")
		loRes.DefaultTableType = 'C'
		loRes.ReqFormats = 'TS.ATT'
		loRes.Load(lcXmlCta2)
		If Not loRes.IsOk
			This.Err.SetFrom(loRes.Err, loRes.Err.Value)
			Return Null
		EndIf
		loRes.Reset()

		Select DatosCta
		Go top
		Scan 
			Replace all CuentaSAP with "000"+Alltrim(DatosCta.CuentaSAP) for idCuentaSAP = datosCta.idCuentaSAP and Empty(CuentaSAP) in ASCAsientoDet
		EndScan
	EndIf


	* SubCuentas
	Select distinct idsubcuenta ;
	From  ASCAsientoDet ;
	where	idsubcuenta <> 0 ;
	Into Cursor LasSubCtas readwrite

	If Reccount('LasSubCtas') > 0
		loRes = Createobject('CRes')
		loRes.Reset
		loRes.AddCursor('LasSubCtas')
		loRes.ReqFormats = 'TS.ATT'
		lcXmlSubCta = loRes.Save('LasSubCtas')
		loRes = Null
		lcTag = 'LasSubCtas'
		
		this.res.reset
		this.res.ReqFormats = 'TS.ATT'
		lcXmlSubCta2 = This.i_ListarSubCuentas(lcXmlSubCta, lcTag)
		
		If Not this.IsOk
			This.Err.SetFrom(this.Err, this.Err.Value)
			Return Null
		EndIf
	
		*-- Levanto cursor
		
		loRes = This.Global.GetResource()
		loRes.SetTableDef( 0, , ,"DatosSubCta", "IdSubCuenta I, CuentaSAP c(7)")
		loRes.DefaultTableType = 'C'
		loRes.ReqFormats = 'TS.ATT'
		loRes.Load(lcXmlSubCta2)
		If Not loRes.IsOk
			This.Err.SetFrom(loRes.Err, loRes.Err.Value)
			Return Null
		EndIf
		loRes.Reset()

		Select DatosSubCta
		Go top
		Scan 
			Replace all CuentaSAP with "000"+ alltrim(DatosSubCta.CuentaSAP) for idsubCuenta = datosSubCta.idSubCuenta and Empty(CuentaSAP) in ASCAsientoDet
		EndScan
	EndIf
				
	* Cuentas
	Select distinct idcuenta ;
	From  ASCAsientoDet ;
	where	idcuenta <> 0 ;
	Into Cursor LasCtas readwrite
	
	If Reccount('LasCtas') > 0 
		loRes = Createobject('CRes')
		loRes.Reset
		loRes.AddCursor('LasCtas')
		loRes.ReqFormats = 'TS.ATT'
		lcXmlCta = loRes.Save('LasCtas')
		loRes = Null
		lcTag = 'LasCtas'
		
		this.res.reset
		this.res.ReqFormats = 'TS.ATT'
		lcXmlCta2 = This.i_ListarCuentas(lcXmlCta, lcTag)
		
		If Not this.IsOk
			This.Err.SetFrom(this.Err, this.Err.Value)
			Return Null
		EndIf
	
		*-- Levanto cursor
		loRes = This.Global.GetResource()
		*a.Idb, b.idEmpresa, b.idRegion, b.idFC, b.CC, IdRegionAdm = b.idRegion
		loRes.SetTableDef( 0, , ,"DatosCta", "IdCuenta I, CuentaSAP c(7)")
		loRes.DefaultTableType = 'C'
		loRes.ReqFormats = 'TS.ATT'
		loRes.Load(lcXmlCta2)
		If Not loRes.IsOk
			This.Err.SetFrom(loRes.Err, loRes.Err.Value)
			Return Null
		EndIf
		loRes.Reset()

		Select DatosCta
		Go top
		Scan 
			Replace all CuentaSAP with "000"+Alltrim(DatosCta.CuentaSAP) for idCuenta = datosCta.idCuenta and Empty(CuentaSAP) in ASCAsientoDet
		EndScan
	EndIf
				
	* Asiento
	Select distinct Asiento ;
	From  ASCAsientoDet ;
	where not Empty(asiento);
	Into Cursor LosAsientos readwrite
	
	If Reccount('LosAsientos') > 0
		loRes = Createobject('CRes')
		loRes.Reset
		loRes.AddCursor('LosAsientos')
		loRes.ReqFormats = 'TS.ATT'
		lcXmlAsc = loRes.Save('LosAsientos')
		loRes = Null
		lcTag = 'LosAsientos'
		
		this.res.reset
		this.res.ReqFormats = 'TS.ATT'
		lcXmlAsc2 = This.i_ListarAsientos(lcXmlAsc, lcTag)
		
		If Not this.IsOk
			This.Err.SetFrom(this.Err, this.Err.Value)
			Return Null
		EndIf
	
		*-- Levanto cursor
		
		loRes = This.Global.GetResource()
		loRes.SetTableDef( 0, , ,"DatosAsiento", "Asiento c(30), CuentaSAP c(7)")
		loRes.DefaultTableType = 'C'
		loRes.ReqFormats = 'TS.ATT'
		loRes.Load(lcXmlAsc2)
		If Not loRes.IsOk
			This.Err.SetFrom(loRes.Err, loRes.Err.Value)
			Return Null
		EndIf
		loRes.Reset()


		Select DatosAsiento
		Go top
		Scan 
			Replace all CuentaSAP with "000"+Alltrim(DatosAsiento.CuentaSAP) for Asiento = datosAsiento.Asiento  and Empty(CuentaSAP) in ASCAsientoDet
		EndScan
	EndIf



	*===================================================================
	Function i_ListarCCs(tcxml, tctag)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		
		If This.ProcListarEx("ListarCCs", tcxml, tctag)
			Return This.Res.Save()
		EndIf
		Return Null
	EndFunc
	*===================================================================
	*===================================================================
	Function i_ListarSubCuentas(tcxml, tctag)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	
		If This.ProcListarEx("ListarSubCuentas", tcxml, tctag)
			Return This.Res.Save()
		EndIf
		Return Null
	EndFunc
	*===================================================================
	*===================================================================
	Function i_ListarDatosMSAP(tcxml, tctag)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		If This.ProcListarEx("ListarDatosM", tcxml, tctag)
			Return This.Res.Save()
		EndIf
		Return Null
	EndFunc
	*===================================================================
	*===================================================================
	Function i_ListarCuentas(tcxml, tctag)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		If This.ProcListarEx("ListarCuentas", tcxml, tctag)
			Return This.Res.Save()
		EndIf
		Return Null
	EndFunc
	*===================================================================
	*===================================================================
	Function i_ListarCuentasSAP(tcxml, tctag)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		If This.ProcListarEx("ListarCuentasSAP", tcxml, tctag)
			Return This.Res.Save()
		EndIf
		Return Null
	EndFunc
	*===================================================================
	*===================================================================
	Function i_ListarAsientos(tcxml, tctag)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		If This.ProcListarEx("ListarAsientos", tcxml, tctag)
			Return This.Res.Save()
		EndIf
		Return Null
	EndFunc
	*===================================================================
	*===================================================================
	Function i_InsertarCab(tcxml, tctag)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		If This.ProcListarEx("InsertarCab", tcxml, tctag)
			Return This.Res.Save()
		EndIf
		Return Null
	EndFunc
	*===================================================================
	*===================================================================
	Function i_InsertarDet(tcxml, tctag)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		If This.ProcEjecutar("InsertarDet", tcxml, tctag)
			This.Res.Save()
		EndIf
		Return Iif(This.isok, '', Null)
	EndFunc
	*===================================================================
	*===================================================================
	Function i_InsertarDetCli(tcxml, tctag)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		If This.ProcEjecutar("InsertarDetCli", tcxml, tctag)
			This.Res.Save()
		EndIf
		Return Iif(This.isok, '', Null)	
	EndFunc
	*===================================================================
	*===================================================================
	Function i_InsertarDetCom(tcxml, tctag)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

		If This.ProcEjecutar("InsertarDetCom", tcxml, tctag)
			This.Res.Save()
		EndIf
		Return Iif(This.isok, '', Null)	
	EndFunc
	*===================================================================
	*===================================================================	
	Proc BorrarxIdbFecha(lcModulo, liIdb, ldFecha, liIdTipoCompDet)

		if	This.ProcEjecutar("BorrarxIdbFecha", lcModulo, liIdb, ldFecha, liIdTipoCompDet)
			This.Res.Save()
		ENDIF
		*Return This.isok
		Return Iif(This.isok,'',Null)
	EndProc
	*===================================================================	
	Proc BorrarxIdbFechaIdMov(lcModulo, liIdb, ldFecha, liIdTipoCompDet, liIdMov)

		if	This.ProcEjecutar("BorrarxIdbFechaIdMov", lcModulo, liIdb, ldFecha, liIdTipoCompDet, liIdMov)
			This.Res.Save()
		ENDIF
		*Return This.isok
		Return Iif(This.isok,'',Null)
	EndProc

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

	*===================================================================	
	*Javier Belloni
	Function Preparar_RPT(llDevolverDSADO, llUsarInterAreaAuto)
		Local lcXmlAsientos, lbOk
		Local wmodulo, wnroAsiento, wdh, wimporte, wMaxLinea, widb
		Local loRes, lcXmlIdb, lcTag, lcXmlIdb2

		* Valido la
		*		lbok = this.Validar()
		lbok = .t.
		If lbOk

			** Cabecera
			* Inserto valor default en Moneda
			Update ASCAsientoCab Set moneda = 1 Where moneda Is Null Or Empty(moneda)

			* Actualizo Empresa y Region
			Select Distinct idb ;
				From  ASCAsientoDet ;
				Into Cursor LosIdbs Readwrite

			Select ASCAsientoCab
			Go Top
			Scan
				Select LosIdbs
				Locate For idb = ASCAsientoCab.idbComp
				If Eof()
					Append Blank
					Replace idb With ASCAsientoCab.idbComp
				Endif
				Select ASCAsientoCab
			Endscan

			loRes = Createobject('CRes')
			loRes.Reset
			loRes.AddCursor('LosIdbs')
			loRes.ReqFormats = 'TS.ATT'
			lcXmlIdb = loRes.Save('LosIdbs')
			loRes = Null
			lcTag = 'LosIdbs'

			*this.i_leer(lcXml, lcTag)
			This.res.ReqFormats = 'TS.ATT'
			lcXmlIdb2 = This.i_ListarCCs(lcXmlIdb, lcTag)

			If Not This.IsOk
				This.Err.SetFrom(This.Err, This.Err.Value)
				Return Null
			Endif

			*-- Levanto cursor
			loRes = This.Global.GetResource()
			*a.Idb, b.idEmpresa, b.idRegion, b.idFC, b.CC, IdRegionAdm = b.idRegion
			loRes.SetTableDef( 0, , ,"DatosIdb", "Idb I, idEmpresa I, idRegion I, idFC I, CC I, IdRegionAdm I")
			loRes.DefaultTableType = 'C'
			loRes.ReqFormats = 'TS.ATT'
			loRes.Load(lcXmlIdb2)
			If Not loRes.IsOk
				This.Err.SetFrom(loRes.Err, loRes.Err.Value)
				Return Null
			Endif
			loRes.Reset()


			Select DatosIdb
			Go Top
			Scan
				*Select AscAsientoCab
				Replace All idempresa With DatosIdb.idempresa, idregion With DatosIdb.Idregion For idbcomp = DatosIdb.Idb In AscAsientoCab
				* Agrego Region Administrativa
				Replace All idregionAdm With datosIdb.IdRegionAdm For idb = datosidb.idb In AscAsientoDet
				* Agrego CeCo
				*	Update ASCAsientoDet set CeCo with .... where Upper(CeCo) = 'X'
				wCeCoBe = Alltrim(Str(datosIdb.idregionAdm)) + Alltrim(Str(idFc)) + Right("0000" + Alltrim(Str(CC)),4)
				Replace All CeCo With wCeCoBe For Upper(CeCo) = 'X' And idb = datosidb.idb In ASCAsientoDet
				* Agrego CeBe
				Replace All CeBe With wCeCoBe For Upper(CeBe) = 'X' And idb = datosidb.idb In ASCAsientoDet

			Endscan

			* Agrego Signo
			Update ASCAsientoDet Set Signo = 1 Where DH = "D"
			Update ASCAsientoDet Set Signo = -1 Where DH = "H"

			* Agrego Asignacion
			Update ASCAsientoDet Set Asignacion = CeCo Where Upper(Asignacion) = 'X' And Not Empty(CeCo)
			Update ASCAsientoDet Set Asignacion = CeBe Where Upper(Asignacion) = 'X' And Not Empty(CeBe)

			** INTERAREA
			If llUsarInterAreaAuto

				Select 	Modulo, NroAsiento, IdRegionAdm, Sum((Importe + DatIVA)* signo) As Diferencia, Min(idb) As idb ;
					from	ASCAsientoDet ;
					group By Modulo, NroAsiento, IdRegionAdm ;
					having Sum((Importe + dativa) * signo) <> 0 ;
					into Cursor InterArea Readwrite

				Select	Modulo, NroAsiento, Max(nroLinea) As MaxLinea ;
					from	ASCAsientoDet ;
					group By Modulo, NroAsiento ;
					into Cursor InterLinea Readwrite


				Select Interarea
				Go Top
				Do While Not Eof("Interarea")

					wmodulo = modulo
					wnroAsiento = NroAsiento
					widb = idb
					widRegionAdm = IdRegionAdm
					If Diferencia < 0
						wdh = "D"
						wsigno = 1
					Else
						wdh = "H"
						wsigno = -1
					Endif
					wimporte = Abs(Diferencia)

					Select InterLinea
					Locate For Modulo = wmodulo And NroAsiento = wNroAsiento
					If Not Eof()
						wMaxLinea = MaxLinea + 1
						Replace MaxLinea With wMaxLinea
					Endif

					Select ASCAsientoDet
					Append Blank
					Replace NroAsiento With wnroAsiento, NroLinea With WMaxLinea, Modulo With WModulo, idb With wIdb, ;
						idCuentaSAP With 633, DH With wdh, Importe With Wimporte, TipoCtaSAP With "O" , signo With wsigno, ;
						idRegionAdm With widregionAdm In ASCAsientoDet

					Select Interarea
					Skip


				Enddo

				Select interarea
				Use
				Select InterLinea
				Use

			Endif
			** Fin INTERAREA

			**			replace CuentaSAP with this.armarcuenta(idcuentasap, idsubcuenta, IdCuenta, Asiento ) ;
			**					in ASCAsientoDet

			This.armarcuenta()

			* sacar una vez realizada la validacion
			Replace All CuentaSAP With Alltrim(asiento)+ "-" + Alltrim(Str(idsubcuenta))+"-" + Alltrim(Str(IdCuenta)) +"-" + Alltrim(Str(IdCuentaSAP)) For Empty(CuentaSAP) In ASCAsientoDet

			* Calcular Clave de contabilizacion
			Replace All ClaveCont With 40 For TipoCtaSap = "O" And DH = "D" In ASCAsientoDet
			Replace All ClaveCont With 50 For TipoCtaSap = "O" And DH = "H" In ASCAsientoDet
			Replace All ClaveCont With  1 For TipoCtaSap = "C" And DH = "D" And Empty(CME) In ASCAsientoDet
			Replace All ClaveCont With 11 For TipoCtaSap = "C" And DH = "H" And Empty(CME) In ASCAsientoDet
			Replace All ClaveCont With  9 For TipoCtaSap = "C" And DH = "D" And Not Empty(CME) In ASCAsientoDet
			Replace All ClaveCont With 19 For TipoCtaSap = "C" And DH = "H" And Not Empty(CME) In ASCAsientoDet
			Replace All ClaveCont With 21 For TipoCtaSap = "P" And DH = "D" And Empty(CME) In ASCAsientoDet
			Replace All ClaveCont With 31 For TipoCtaSap = "P" And DH = "H" And Empty(CME) In ASCAsientoDet
			Replace All ClaveCont With 29 For TipoCtaSap = "P" And DH = "D" And Not Empty(CME) In ASCAsientoDet
			* Mantis 24171 - Modificación datos Cuenta y ClaveCont de asientos "Adelantos de Sueldos" - 20/30/2017 - Baufest - Bianca Castro
			* En los comprobantes de Adelanto de Sueldos en uno de los registros, actualmente se informa
			* campo clavecont="39", cme="O" y el campo cuentasap="0FFS_XXXX" (XXXX = Nro local).
			* El requerimiento es que en lugar de 39, O y 0FFS_XXXX se informe clavecont="50", cme=" " y cuentasap="0001111015" 
			* El cambio de la CuentaSAP ocurre en el SP: BOFAsientosSAP_207 
			*!*	Inicialmente se coloca ClaveCont=39 segun las condiciones actuales
			replace all ClaveCont with 39 for TipoCtaSap = "P" and DH = "H" and (not Empty(CME) and CME <> '/')  in ASCAsientoDet
			*!*	Para las ClaveCont=39 que tengan CME='O' se cambia a ClaveCont=50 y CME="", de esta forma se restringue la modificacion de ClaveCont y CME
			*!*	a los comprobantes de Adelanto de Sueldos
			*!*	Se agrega la condicion Modulo='BOF' para no afectar otros modulos del SGC que utilizan este mismo metodo para asientos contables
			replace all ClaveCont with 50, CME with "" for ClaveCont = 39 and CME = 'O' and Modulo = 'BOF' in ASCAsientoDet
			* FIN: Mantis 24171 - Modificación datos Cuenta y ClaveCont de asientos "Adelantos de Sueldos" - 20/30/2017 - Baufest - Bianca Castro

			

			* Armar XML de Asientos para devolver...
			lores = This.Global.getresource()

			If llDevolverDSADO
				loRes.ReqFormats = 'DS.ADO'
			Else
				loRes.ReqFormats = 'TS.ATT'
			Endif

			lores.addcursor ("ASCAsientoCab", "ASCAsientoCab")
			lores.addcursor ("ASCAsientoDet", "ASCAsientoDet")
			lores.addcursor ("ASCAsientoDetCli", "ASCAsientoDetCli")
			lores.addcursor ("ASCAsientoDetCom", "ASCAsientoDetCom")
			lcxmlAsientos = lores.Save()

		Endif
		Return Iif(This.isok, lcXmlAsientos, Null)
	Endfunc

*===================================================================
	Function ListarxCuentasSAP(tcxml, tctag)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If This.ProcListarEx("ListarxCuentasSAP", tcxml, tctag)
			Return This.Res.Save()
		EndIf
		Return Null
	EndFunc


EndDefine
