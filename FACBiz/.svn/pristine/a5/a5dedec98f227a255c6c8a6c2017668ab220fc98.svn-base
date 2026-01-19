* BizPrueba.Prg
* Clases para manejo de una entidad:
* Prueba - Diferencias Controles Locales

#include "GeneralBiz\Libs\AppBiz.H"
#include "GeneralSha\Libs\Comun.H"
#include "GeneralBiz\Libs\BizEnt.H"

**************************************************************************************
define class BizPrueba as CBizEntSimple
**************************************************************************************

	* Propiedades de uso interno
	* DEBEN ESPECIFICARSE EN CADA SUBCLASE
	NomEntidad = "Prueba"
	DataServer = "FAC"
	PrefijoSp = "FACPrueba_"

*!*		Function i_Listar()

*!*			Create CURSOR Regiones;
*!*					(IdRegion I,Descrip C(30))

*!*			Create CURSOR Prueba;
*!*					(IdRegistro I, IdRegion I, Prueba N(18,0))

*!*			* Traer las Regiones con sus descripciones desde el MNL
*!*			lcResult = This.InvocarOtraApp( , "MNL", "Region", "ListarNombre")
*!*			If This.IsOk
*!*				*-- Levanta el xml devuelto a Cursor Fox dentro del resource
*!*				this.res.defaulttabletype = "C"
*!*				this.res.load(lcResult)
*!*			endif

*!*			* Crear un Resource Local Temporario
*!*			loRes = This.Global.GetResource()
*!*			* Invocar al SP que retorna el XML de nuestra Aplicación
*!*			With This.Global.GetDsc( This.ClaseDsc, This.DataServer, This.PrefijoSp)
*!*				If Not .CargarStrXml(loRes, "Listar")
*!*					This.Err.SetFrom( .Err, .Err.Value)
*!*				EndIf
*!*			EndWith
*!*			*-- Guardar el xml al cursor Fox correspondiente
*!*			this.Res.defaulttabletype = 'C'
*!*			This.Res.Load(loRes.Save())

*!*			* Generar el Cursor Resultado
*!*			If this.IsOk
*!*				Select T.IdRegistro, T.IdRegion, T.Prueba, R.Descrip ;
*!*				From Prueba T, Regiones R ;
*!*				where T.IdRegion = R.IdRegion ;
*!*				Into Cursor Resultado
*!*								
*!*				This.Res.AddCursor("Resultado")
*!*			Endif
*!*			
*!*			* Convertir el Cursor Resultado en XML	
*!*			lcXml = Iif(This.IsOk, This.Res.Save("Resultado"), Null)							

*!*			* Cerrar los Cursores Utilizados
*!*			If Used("Prueba")
*!*				Use in Prueba
*!*			EndIf
*!*			If Used("Regiones")
*!*				Use in Regiones
*!*			EndIf
*!*			If Used("Resultado")
*!*				Use in Resultado
*!*			EndIf
*!*			
*!*			* Devolver el XML resultado
*!*			Return lcXml

*!*		EndFunc

EndDefine

**************************************************************************************
define class Prueba as CWrapper olepublic
**************************************************************************************

	*===================================================================
	Function Listar(lcXmlErr,lcTerminal,lcReqFormats)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Listar();
			))
	EndFunc
	*===================================================================
	Function Leer(lcXmlErr,lcTerminal,lcReqFormats,lnId)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Leer(lnId);
			))
	EndFunc
	*===================================================================
	Function Nuevo(lcXmlErr,lcTerminal,lcReqFormats)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Nuevo();
			))
	EndFunc
	*===================================================================
	Function Insertar(lcXmlErr,lcTerminal,lcReqFormats,lcXml)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Insertar(lcXml);
			))
	EndFunc
	*===================================================================
	Function Eliminar(lcXmlErr,lcTerminal,lcReqFormats,lnId)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Eliminar(lnId);
			))
	EndFunc
	*===================================================================
	Function Modificar(lcXmlErr,lcTerminal,lcReqFormats,lcXml)
	*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Return This.RetornarResultado( @lcXmlErr, ;
			Iif(not This.IniciarInvocacion(lcTerminal,lcReqFormats), Null, ;
				This.BizEnt.i_Modificar(lcXml);
			))
	EndFunc
ENDDEFINE

