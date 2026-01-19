***********************************************************************************
* bizASCValorizacion.Prg
* Clase base de las valorizaciones de los distintos módulos
***********************************************************************************

#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"

**************************************************************************************
Define class bizASCValorizacion as CBiz
**************************************************************************************

	DataServer = ""			&& Setear el valor en la clase derivada
	PrefijoSp = ""			&&

	*=====================================================================
	* Valorizar
	* - - - - -
	* Pisar con la valorización de cada módulo
	* Debe ser invocado FUERA de la Tx, en el i_Insertar
	* El cursor del asiento se obtendrá de la siguiente manera:
	* - Invocar a This.CrearAsientoVacio()
	* - Completar los datos de los asientos
	* - Invocar a This.ObtenerXMLAsiento()
	* 
	* Input:
	* Los datos que necesite para valorizar
	* Los XML a devolver por referencia
	* 
	* Output:	
	* XML con al menos 2 cursores:
	* 1) Cursor del asiento, el devuelto por bizASCAsiento.PrepararInsertar
	*    Este será el XML con el que t_Insertar deberá invocar a 
	*    bizASCAsiento.InsertarAsientos
	* 2) Cursor/es de la valorización, su estructura depende del módulo
	* - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Procedure Valorizar(tcXMLValorizacion, tcXMLAsiento)
	EndProc
	*=====================================================================


	*=====================================================================
	* InsertarValorizacion
	* - - - - - - - - - - -
	* Invoca a los SP's para grabar la valorización.
	* Puede utilizarse el método This.Ejecutar para invocar a los SP's
	* 
	* Input:
	* XML con la valorización (puede pisarse con más XML´s o parámetros que sea)
	* - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Procedure InsertarValorizacion(tcXMLValorizacion)
	EndProc
	*=====================================================================


	*=====================================================================
	* CrearAsientoVacio
	* - - - - - - - - -
	* Crea el cursor de Asientos vacío
	* - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Protected Procedure CrearAsientoVacio()
		Local loBizAsientos

		loBizAsientos = This.Global.GetBizEnt("bizASCAsiento")
		loBizAsientos.AsientoVacio()

		If Not loBizAsientos.IsOk
			This.Err.SetFrom(loBizAsientos.Err)
		Endif
	EndProc 
	*=====================================================================


	*=====================================================================
	* ObtenerXMLAsiento
	* - - - - - - - - -
	* Crea el cursor de Asientos vacío y cierra los cursores del asiento
	* - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
	Protected Function ObtenerXMLAsiento()
		Local loBizAsientos, loRes, lcXML

		*--------------------------------------------------------------
		* Obtiene un XML con los cursores del asiento
		*--------------------------------------------------------------
		loRes = This.Global.GetResource()
		loRes.AddCursor ("ASCAsientos", "ASCAsientos")
		If loRes.IsOk
			loRes.AddCursor ("ASCAsientosDet", "ASCAsientosDet")
			If loRes.IsOk 
				lcXML = loRes.Save()	
				If Not loRes.IsOk 
					This.Err.SetFrom(loRes.Err)
				Endif	
			Else
				This.Err.SetFrom(loRes.Err)
			Endif
		Else
			This.Err.SetFrom(loRes.Err)
		Endif
		*--------------------------------------------------------------

		*--------------------------------------------------------------
		* Cierra los cursores del asiento
		*--------------------------------------------------------------
		Use in AscAsientos
		Use in AscAsientosDet
		*--------------------------------------------------------------

		*--------------------------------------------------------------
		* Obtiene el XML del asiento preparado
		*--------------------------------------------------------------
		If This.IsOk
			loBizAsientos = This.Global.GetBizEnt("bizASCAsiento")
			lcXML = loBizAsientos.PrepararInsertar(lcXML)
			If Not loBizAsientos.IsOk
				This.Err.SetFrom(loBizAsientos.Err)
			Endif
		Endif	
		*--------------------------------------------------------------
		
		If This.IsOk
			Return lcXML
		Else
			Return Space(0)
		Endif		
	
	EndFunc 
	*=====================================================================

 	*===================================================================
	Protected Function Ejecutar( lcSp, lvP1, lvP2, lvP3, lvP4, lvP5, lvP6)
	* Ejecuta un SP
	* 
	* Input:
	* lcSp: nombre del SP a ejecutar
	* lvClaveXX: parámetros enviados al SP
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcResult
		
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

Enddefine