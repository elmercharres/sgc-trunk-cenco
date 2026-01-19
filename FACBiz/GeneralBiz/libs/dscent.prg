* DscEnt.Prg
* Clase DscEnt (DataSource para persistencia de entidades)
* y su subclases DscEntMult (multiples registros)
* =============================================================================
* Historia de modificaciones
* - - - {JMM-2005.05.30} José M. Marcenaro - - - - - - - - - - - - - - - - - -
* Por recomendacion de Microsoft se reemplazan las lineas 
* (recordset).ActiveConnection = Null
* por su equivalente usando "Early Binding", debido a un bug del VFP
* =============================================================================


#include "GeneralBiz\Libs\GenBiz.H"
#Include "GeneralSha\Libs\Comun.H"
#Include "GeneralBiz\Libs\BizEnt.H"
#Include "GeneralSha\Libs\Ado.h"

**************************************************************************************
Define Class DscEnt as CBiz
	**********************************************************************************

	* Propiedades auxiliares
	Protected DataServer
	DataServer = ""
	Protected PrefijoSp
	PrefijoSp = ""
	Protected IdTemp
	IdTemp = Null

	*==============================================================
	Proc Init( loGlobal, lcDataServer, lcPrefijoSp, lnIdTemp, lcCaller)
		* Inicializa el objeto. 
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If (Empty(lcCaller))
			lcCaller = Program(Program(-1)-1)
		EndIf 
		If not DoDefault( loGlobal, lcCaller)
			Return .f.
		EndIf

		*-- Carga el IdTemp del Objeto DataSource
		If !(Vartype(lnIdTemp) == 'L') And !Empty(lnIdTemp) And !IsNull(lnIdTemp)
			This.IdTemp = lnIdTemp
		EndIf

		This.DataServer = lcDataServer
		This.PrefijoSp = lcPrefijoSp
		Return .T.
	Endproc

	*==============================================================
	Proc CargarParametrosVar(loCmd, loRs)
		*- Carga los parametros variables se loagrupo en una 
		*- función para no repetir código
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcNom
		
		With loCmd.AdoCmd.Parameters
			For ln=beCantParSpUniv+1 to .Count-1
				*-- Para los parametros que empiezen con @ (caso SQL) empezar en la posicion 3
				*-- Sino para los parametros que NO empiezen con @ (caso ORACLE) empezar en la posicion 2
				lcNom = Substr(.Item(ln).Name, Iif(Asc(.Item(ln).Name) = 64, 3, 2))
				
				DO Case 
					Case Lower(lcNom) = 'valorretorno'
						This.Err.Do("lvP1.Value = ''", .Item(ln))
						*.Item(ln).Value = ''
						
					Case Lower(lcNom) = 'idtemp' And !Empty(This.idTemp) And !IsNull(This.idTemp)
						This.Err.Do("lvP1.Value = lvP2", .Item(ln), This.idTemp)
						*.Item(ln).Value = This.idTemp
						
					Otherwise
						This.Err.Do("lvP1.Value = lvP2", .Item(ln), This.Err.Eval("lvP1.Fields.Item('" + lcNom + "').Value", loRs))
						*.Item(ln).Value = This.Err.Eval("lvP1.Fields.Item('"+lcNom+"').Value",loRs)
						If Not This.IsOk
							This.Err.SetNew( , "Parámetro corresponde a un campo inexistente, o no coincide el tipo", .Item(ln).Name)
							Exit
						EndIf
				EndCase
			Next
		EndWith
	EndProc	
	
	*==============================================================
	Proc CargarRsAdo(loRes,lcTabla,lcSp,lvClave1,lvClave2,lvClave3,lvClave4,lvClave5,lvClave6,lvClave7,lvClave8)
		* Invoca a SP para leer datos, los carga en el RES
		* Formato del parametro lcTabla (uno o mas nombres sep.por comas):
		*    "Cliente"   			... solo recupera 1 rs, con ese nombre
		*    "Factura,FacturaTot"	... recupera 2 rs con esos nombres
		*    "*"         			... recupera todos los rs, como Table1,Table2...
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loRs, loRsEarly, loRs2, loRs2Early
		Local loRsAux, lc, ln, lcTablaActual

		*-- crea objeto Cmd y lo invoca
		With This.Global.GetCmd( This.DataServer, This.PrefijoSp)
			loRs = .GetRsAdo( Iif(Empty(lcSp),"Leer",lcSp),;
					lvClave1,lvClave2,lvClave3,lvClave4,lvClave5,lvClave6,lvClave7,lvClave8)
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			Else
				*-- Según el parametro lcTabla ... realizo las siguientes operaciones!!!
				DO Case
					*-- Deja los nombres como Table1,Table2 ...
					Case lcTabla = '*'
						*-- agrega Rs al Resource
						loRs2 = loRs.Clone
						* {JMM-2005.05.30}  loRs2.ActiveConnection = Null
						* -- nuevo desde acá {JMM-2005.05.30}
                        loRs2Early = GetInterface(loRs2,"{00000556-0000-0010-8000-00AA006D2EA4}")
                        loRs2Early.ActiveConnection = Null
                        loRs2Early = Null
						* -- nuevo hasta acá {JMM-2005.05.30}
						loRes.AddRs(loRs2)
						loRsAux = loRs.NextRecordset
						DO While Vartype(loRsAux) == 'O'
							*-- Agrego el RecordSet al Resource
							loRs2 = loRsAux.Clone
							* {JMM-2005.05.30}  loRs2.ActiveConnection = Null
							* -- nuevo desde acá {JMM-2005.05.30}
	                        loRs2Early = GetInterface(loRs2,"{00000556-0000-0010-8000-00AA006D2EA4}")
	                        loRs2Early.ActiveConnection = Null
	                        loRs2Early = Null
							* -- nuevo hasta acá {JMM-2005.05.30}
							loRes.AddRs(loRs2)
							loRsAux = loRsAux.NextRecordset					
						EndDo
					*-- Asigna los nombre como el parametro lo inisca en forma concecutiva
					*-- con lo que devuelve el SP ...
					Case ',' $ lcTabla
						lc = Strtran(lcTabla, ',', Chr(13))
						ln = 1
						lcTablaActual = Alltrim(Mline(lc, ln))
						*-- agrega Rs al Resource
						loRs2 = loRs.Clone
						* {JMM-2005.05.30}  loRs2.ActiveConnection = Null
						* -- nuevo desde acá {JMM-2005.05.30}
                        loRs2Early = GetInterface(loRs2,"{00000556-0000-0010-8000-00AA006D2EA4}")
                        loRs2Early.ActiveConnection = Null
                        loRs2Early = Null
						* -- nuevo hasta acá {JMM-2005.05.30}
						loRes.AddRs(loRs2, lcTablaActual)
						loRsAux = loRs.NextRecordset
						DO While Vartype(loRsAux) == 'O' And Memlines(lc) > ln
							*-- Paso al siguiente nombre de tabla ...
							ln = ln + 1
							lcTablaActual = Alltrim(Mline(lc, ln))
							*-- Agrego el RecordSet al Resource
							loRs2 = loRsAux.Clone
							* {JMM-2005.05.30}  loRs2.ActiveConnection = Null
							* -- nuevo desde acá {JMM-2005.05.30}
	                        loRs2Early = GetInterface(loRs2,"{00000556-0000-0010-8000-00AA006D2EA4}")
	                        loRs2Early.ActiveConnection = Null
	                        loRs2Early = Null
							* -- nuevo hasta acá {JMM-2005.05.30}
							loRes.AddRs(loRs2, lcTablaActual)
							loRsAux = loRsAux.NextRecordset					
						EndDo					

					*-- Realiza lo convencional ... solo para una tabla	
					Otherwise
						*-- agrega Rs al Resource
						loRs2 = loRs.Clone
						* {JMM-2005.05.30}  loRs2.ActiveConnection = Null
						* -- nuevo desde acá {JMM-2005.05.30}
                        loRs2Early = GetInterface(loRs2,"{00000556-0000-0010-8000-00AA006D2EA4}")
                        loRs2Early.ActiveConnection = Null
                        loRs2Early = Null
						* -- nuevo hasta acá {JMM-2005.05.30}
						loRes.AddRs( loRs2, lcTabla)
				EndCase
				* -- nuevo desde acá {GL-2007.03.26}
				loRsEarly = GetInterface(loRs, "{00000556-0000-0010-8000-00AA006D2EA4}")
				loRsEarly.ActiveConnection = Null
				loRsEarly = Null
				* -- nuevo hasta acá {GL-2007.03.26}
			EndIf 
		EndWith
		loRs2 = Null
		loRsAux = Null
		loRs = Null
		
		Return This.IsOk
	EndProc
	
*!*		*==============================================================
*!*		Proc CargarRsAdoMultiple(loRes,lcSp,lvClave1,lvClave2,lvClave3,lvClave4,lvClave5)
*!*			* Invoca a SP para leer datos, los carga en el RES, en este método no se pasa el nombre
*!*			* de las tablas porque pueden ser variables, asigna Table1, Table2, etc....
*!*			*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*			Local loRs, loRs2
*!*			*-- crea objeto Cmd y lo invoca
*!*			With This.Global.GetCmd( This.DataServer, This.PrefijoSp)
*!*				loRs = .GetRsAdo( Iif(Empty(lcSp),"Leer",lcSp),;
*!*						lvClave1,lvClave2,lvClave3,lvClave4,lvClave5)
*!*				If Not .IsOk
*!*					This.Err.SetFrom( .Err, .Err.Value)
*!*				Else
*!*					*-- agrega Rs al Resource
*!*					loRs2 = loRs.Clone
*!*					loRs2.ActiveConnection = Null
*!*					loRes.AddRs(loRs2)
*!*					loRsAux = loRs.NextRecordset
*!*					DO While Vartype(loRsAux) == 'O'
*!*						*-- Agrego el RecordSet al Resource
*!*						loRs2 = loRsAux.Clone
*!*						loRs2.ActiveConnection = Null
*!*						loRes.AddRs(loRs2)
*!*						loRsAux = loRsAux.NextRecordset					
*!*					EndDo
*!*				EndIf 
*!*			EndWith
*!*			
*!*			Return This.IsOk
*!*		Endproc
	
	*==============================================================
	Proc CargarStrXml(loRes,lcSp,lvClave1,lvClave2,lvClave3,lvClave4,lvClave5,lvClave6,lvClave7,lvClave8,lvClave9,lvClave10, ;
			lvClave11,lvClave12,lvClave13,lvClave14,lvClave15,lvClave16,lvClave17,lvClave18,lvClave19,lvClave20)
		* Invoca a SP para listar datos (XML), los carga en el RES
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcXml, lcStrFormat
		Local loSB
		
		lcStrFormat = ""
		*-- crea objeto Cmd y lo invoca
		With This.Global.GetCmd( This.DataServer, This.PrefijoSp)
			lcXml = .GetStrXml( @lcStrFormat,Iif(Empty(lcSp),"Listar",lcSp),;
					lvClave1,lvClave2,lvClave3,lvClave4,lvClave5,lvClave6,lvClave7,lvClave8,lvClave9,lvClave10, ;
					lvClave11,lvClave12,lvClave13,lvClave14,lvClave15,lvClave16,lvClave17,lvClave18,lvClave19,lvClave20)
			If Not .IsOk
				This.Err.SetFrom( .Err, .Err.Value)
			EndIf 
		EndWith		
		*-- agrega en el resource el string XML obtenido
		If This.IsOk
			*-- agrega wrapper <Tables>
			If Left(loRes.ReqFormats,2) # "XX" Then
				*lcXml = "<Tables Format='"+lcStrFormat+"'>"+lcXml+"</Tables>"+Chr(13)

				loSB = CreateObject("cStringBuilder")

				loSB.Append("<Tables Format='")
				loSB.Append(lcStrFormat)
				loSB.Append("'>")
				loSB.Append(lcXml)
				loSB.Append("</Tables>")
				loSB.Append(Chr(13))

				lcXml = loSB.GetString()
			
				loSB = Null
			Else
				If lcStrFormat = "DS.ADO" Then
					lcStrFormat = "XX.ADO"
				EndIf 
			EndIf 
			*-- carga en el Res, verifica que formato sea adecuado
			If Not loRes.AddStr(lcXml, lcStrFormat)
				This.Err.SetFrom( loRes.Err)
			EndIf 
		EndIf 
		
		Return This.IsOk
	Endproc

	*==============================================================
	Proc Insertar(loRes,lcTabla,lcSpI)
		* Invoca a SP para insertar datos del Res
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loRs

		loRs = loRes.GetRs(lcTabla)
		Return This.InsertarActual( loRs, lcSpI)
	Endproc

	*==============================================================
	Proc InsertarActual(loRs,lcSpI)
		* Invoca a SP para insertar datos del registro actual del RS
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lnCant, ln, loCmd
		Local loRs, loPar, lcNom, lcRet
		
		*-- preparacion
		This.Err.Reset
		lcRet = ''
		loCmd = This.Global.GetCmd( This.DataServer, This.PrefijoSp)
		*-- realiza inserciones
		If This.IsOk and not loRs.EOF
			If Not loCmd.Prepare( Iif(Empty(lcSpI),"Insertar",lcSpI))
				This.Err.SetFrom( loCmd.Err, loCmd.Err.Value)
			Endif
		EndIf 
		If This.IsOk and not loRs.EOF 
			*-- Carga los perametros variables
			This.CargarParametrosVar(loCmd, loRs)
			
			If This.IsOk 
				lcRet = loCmd.ExecuteRet()
				If not loCmd.IsOk
					This.Err.SetFrom( loCmd.Err, loCmd.Err.Value)
				EndIf 
			Endif
		EndIf
		
		Return Iif(This.IsOk,lcRet,Null)
	Endproc

	*==============================================================
	Proc Modificar(loRes,lcTabla,lcSpM)
		* Invoca a SP para modificar datos del Res
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lnCant, ln, loCmd
		Local loRs, loPar, lcNom, lcRet
		
		*-- preparacion
		This.Err.Reset
		lcRet = ''
		loCmd = This.Global.GetCmd( This.DataServer, This.PrefijoSp)
		loRs = loRes.GetRs(lcTabla)
		
		*-- realiza modificaciones
		If This.IsOk and not loRs.EOF 
			If Not loCmd.Prepare( Iif(Empty(lcSpM),"Modificar",lcSpM))
				This.Err.SetFrom( loCmd.Err, loCmd.Err.Value)
			Endif
		EndIf 
		If This.IsOk and not loRs.EOF 
			*-- Carga los perametros variables
			This.CargarParametrosVar(loCmd, loRs)
		
			If This.IsOk 
				lcRet = loCmd.ExecuteRet()
				If not loCmd.IsOk
					This.Err.SetFrom( loCmd.Err, loCmd.Err.Value)
				EndIf 
			Endif
		EndIf
		
		Return Iif(This.IsOk,lcRet,Null)
	Endproc

	*==============================================================
	Proc Actualizar(loRes,lcTabla,lcSpI, lcSpE, lcSpM, lcCodAcc)
		* Invoca a SP para actualizar datos del Res (ins,elim,modif)
		* segun el EditMode
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lnCant, ln, loCmd
		Local loRs, loPar, lcNom
		
		*-- preparacion
		This.Err.Reset

		*-- Por default realiza las tres acciones
		If Vartype(lcCodAcc) = 'L'
			lcCodAcc = 'IME'
		EndIf
		
		*-- Si realiza Eliminaciones
		If  'E' $ lcCodAcc

			*-- Prepara eliminaciones
			If This.IsOk
				loRs = loRes.GetRsDel(lcTabla)
				If not IsNull(loRs) and not loRs.EOF 
					loCmd = This.Global.GetCmd( This.DataServer, This.PrefijoSp)
					If Not loCmd.Prepare( Iif(Empty(lcSpE),"Eliminar",lcSpE))
						This.Err.SetFrom( loCmd.Err, loCmd.Err.Value)
					Endif
				Endif
			EndIf 

			*-- Realiza eliminaciones			
			If This.IsOk and not IsNull(loRs) and not loRs.EOF 
				*-- Carga los perametros variables
				This.CargarParametrosVar(loCmd, loRs)

				If This.IsOk 
					If not loCmd.Execute()
						This.Err.SetFrom( loCmd.Err, loCmd.Err.Value)
					EndIf 
				Endif
			EndIf
		
		EndIf
		
		*-- Si realiza Inserción ó Modificación
		If  'IM' $ lcCodAcc

			*-- prepara inserciones / actualizaciones
			If This.IsOk 
				loRs = loRes.GetRs(lcTabla)
				loRs.Filter = adFilterPendingRecords
			EndIf 
			
			*-- realiza inserciones
			If This.IsOk and not loRs.EOF and loRs.EditMode = 2  && adEditAdd
				loCmd = This.Global.GetCmd( This.DataServer, This.PrefijoSp)
				If Not loCmd.Prepare( Iif(Empty(lcSpI),"Insertar",lcSpI))
					This.Err.SetFrom( loCmd.Err, loCmd.Err.Value)
				Endif
			EndIf 
			If This.IsOk and not loRs.EOF and loRs.EditMode = 2  && adEditAdd
				*-- Carga los perametros variables
				This.CargarParametrosVar(loCmd, loRs)
			
				If This.IsOk 
					If not loCmd.Execute()
						This.Err.SetFrom( loCmd.Err, loCmd.Err.Value)
					EndIf 
				Endif
			EndIf
			
			*-- realiza modificaciones
			If This.IsOk and not loRs.EOF and loRs.EditMode = 1  && adEditInProgress
				loCmd = This.Global.GetCmd( This.DataServer, This.PrefijoSp)
				If Not loCmd.Prepare( Iif(Empty(lcSpM),"Modificar",lcSpM))
					This.Err.SetFrom( loCmd.Err, loCmd.Err.Value)
				Endif
			EndIf 
			If This.IsOk and not loRs.EOF and loRs.EditMode = 1  && adEditInProgress
				*-- Carga los perametros variables
				This.CargarParametrosVar(loCmd, loRs)

				If This.IsOk 
					If not loCmd.Execute()
						This.Err.SetFrom( loCmd.Err, loCmd.Err.Value)
					EndIf 
				Endif
			EndIf
			loRs.Filter = adFilterNone
		
		EndIf
		
		Return Iif(This.IsOk,'',Null)
	Endproc


EndDefine 

**************************************************************************************
Define Class DscEntMult as DscEnt
	**********************************************************************************
	
	*==============================================================
	Proc Insertar(loRes,lcTabla,lcSpI)
		* Invoca a SP para insertar datos del Res
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lnCant, ln, loCmd
		Local loRs as ADODB.Recordset
		Local loPar, lcNom
		
		*-- preparacion
		This.Err.Reset
		loCmd = This.Global.GetCmd( This.DataServer, This.PrefijoSp)
		loRs = loRes.GetRs(lcTabla)
		If loRs.RecordCount > 0
			loRs.MoveFirst
		EndIf 
		
		*-- realiza inserciones
		If This.IsOk and not loRs.EOF
			If Not loCmd.Prepare( Iif(Empty(lcSpI),"Insertar",lcSpI))
				This.Err.SetFrom( loCmd.Err, loCmd.Err.Value)
			Endif
		EndIf 
		If This.IsOk and not loRs.EOF 
			*-- prepara iter. registros
			lnCant = loCmd.AdoCmd.Parameters.Count 
			loRs.MoveFirst
			Do While This.IsOk and not loRs.EOF
				*-- Carga los perametros variables
				This.CargarParametrosVar(loCmd, loRs)
			
				If This.IsOk 
					If not loCmd.Execute()
						This.Err.SetFrom( loCmd.Err, loCmd.Err.Value)
					EndIf 
				Endif
				loRs.MoveNext
			EndDo
			loRs.MoveFirst
		EndIf
		
		Return Iif(This.IsOk,'',Null)
	Endproc

	*==============================================================
	Proc Modificar(loRes,lcTabla,lcSpM)
		* Invoca a SP para modificar datos del Res
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lnCant, ln, loCmd
		Local loRs, loPar, lcNom
		
		*-- preparacion
		This.Err.Reset
		loCmd = This.Global.GetCmd( This.DataServer, This.PrefijoSp)
		loRs = loRes.GetRs(lcTabla)
		If loRs.RecordCount > 0
			loRs.MoveFirst
		EndIf 
		
		*-- realiza modificaciones
		If This.IsOk and not loRs.EOF
			If Not loCmd.Prepare( Iif(Empty(lcSpM),"Modificar",lcSpM))
				This.Err.SetFrom( loCmd.Err, loCmd.Err.Value)
			Endif
		EndIf 
		If This.IsOk and not loRs.EOF
			*-- prepara iter. registros
			lnCant = loCmd.AdoCmd.Parameters.Count 
			loRs.MoveFirst
			Do While This.IsOk and not loRs.EOF
				*-- Carga los perametros variables
				This.CargarParametrosVar(loCmd, loRs)
			
				If This.IsOk 
					If not loCmd.Execute()
						This.Err.SetFrom( loCmd.Err, loCmd.Err.Value)
					EndIf 
				Endif
				loRs.MoveNext
			EndDo
			loRs.MoveFirst
		EndIf
		
		Return Iif(This.IsOk,'',Null)
	Endproc

	*==============================================================
	Proc Actualizar(loRes,lcTabla,lcSpI, lcSpE, lcSpM, lcCodAcc)
		* Invoca a SP para actualizar datos del Res (ins,elim,modif)
		* segun el EditMode
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lnCant, ln, loCmd, llPrepareMod, llPrepareIns
		Local loRs, loPar, lcNom
		
		*-- preparacion
		This.Err.Reset

		*-- Por default realiza las tres acciones
		If Vartype(lcCodAcc) = 'L'
			lcCodAcc = 'IME'
		EndIf

		*-- Si realiza Eliminaciones
		If 'E' $ lcCodAcc
			*-- realiza eliminaciones
			If This.IsOk 
				loRs = loRes.GetRsDel(lcTabla)
				If not IsNull(loRs) and not loRs.EOF 
					loCmd = This.Global.GetCmd( This.DataServer, This.PrefijoSp)
					If Not loCmd.Prepare( Iif(Empty(lcSpE),"Eliminar",lcSpE))
						This.Err.SetFrom( loCmd.Err, loCmd.Err.Value)
					Endif
				Endif
			EndIf 
			If This.IsOk and not IsNull(loRs) and not loRs.EOF 
				*-- prepara iter. registros
				lnCant = loCmd.AdoCmd.Parameters.Count 
				Do While This.IsOk and not loRs.EOF
					*-- Carga los perametros variables
					This.CargarParametrosVar(loCmd, loRs)
				
					If This.IsOk 
						If not loCmd.Execute()
							This.Err.SetFrom( loCmd.Err, loCmd.Err.Value)
						EndIf 
					Endif
					loRs.MoveNext
				EndDo
				loRs.MoveFirst
			EndIf

		EndIf

		*-- Si realiza Inserciones o Modificaciones
		If 'M' $ lcCodAcc or 'I' $ lcCodAcc
			*-- prepara inserciones / modificaciones
			If This.IsOk
				loRs = loRes.GetRs(lcTabla)
				loRs.Filter = adFilterPendingRecords
			EndIf 

			*-- prepara inserciones 
			If 'I' $ lcCodAcc and This.IsOk and not loRs.EOF 
				Do While This.IsOk and not loRs.EOF
					*-- procesa solo registros insertados
					If loRs.EditMode = 2  && adEditAdd

						*-- La primera vez si hay Insercciones preparo los parameros
						*-- del SP a invocar
						If  This.IsOk And !llPrepareIns and not loRs.EOF
							loCmd = This.Global.GetCmd( This.DataServer, This.PrefijoSp)
							If Not loCmd.Prepare( Iif(Empty(lcSpI),"Insertar",lcSpI))
								This.Err.SetFrom( loCmd.Err, loCmd.Err.Value)
							Else
								*-- prepara iter. registros
								lnCant = loCmd.AdoCmd.Parameters.Count 
								llPrepareIns = .T.
							EndIf
						EndIf 
				
						If This.IsOk
							*-- Carga los perametros variables
							This.CargarParametrosVar(loCmd, loRs)
						EndIf
						
						If This.IsOk 
							If not loCmd.Execute()
								This.Err.SetFrom( loCmd.Err, loCmd.Err.Value)
							EndIf 
						Endif
					Endif
					loRs.MoveNext
				EndDo
				loRs.MoveFirst
			EndIf
			
			*-- realiza modificaciones
			If 'M' $ lcCodAcc and This.IsOk and not loRs.EOF 
				*-- prepara iter. registros
				Do While This.IsOk and not loRs.EOF
					*-- procesa solo registros insertados
					If loRs.EditMode = 1  && adEditInProgress

						*-- La primera vez si hay Insercciones preparo los parameros
						*-- del SP a invocar
						If !llPrepareMod and This.IsOk and not loRs.EOF 
							loCmd = This.Global.GetCmd( This.DataServer, This.PrefijoSp)
							If Not loCmd.Prepare( Iif(Empty(lcSpM),"Modificar",lcSpM))
								This.Err.SetFrom( loCmd.Err, loCmd.Err.Value)
							Else
								lnCant = loCmd.AdoCmd.Parameters.Count 
								llPrepareMod = .T.
							Endif
						EndIf 
					
						If This.IsOk
							*-- Carga los perametros variables
							This.CargarParametrosVar(loCmd, loRs)
						EndIf
						
						If This.IsOk 
							If not loCmd.Execute()
								This.Err.SetFrom( loCmd.Err, loCmd.Err.Value)
							EndIf 
						Endif
					Endif
					loRs.MoveNext
				EndDo
			EndIf
			loRs.Filter = adFilterNone
		EndIf
		
		Return Iif(This.IsOk,'',Null)
	Endproc

EndDefine
**************************************************************************************
