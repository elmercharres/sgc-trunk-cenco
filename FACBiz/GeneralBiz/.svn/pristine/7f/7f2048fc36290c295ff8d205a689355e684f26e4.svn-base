#Include "GeneralSha\Libs\Comun.H"
#Include "GeneralBiz\Libs\BizEnt.H"

*===================================================================
Define Class ReportCom As CBiz
*===================================================================
	cRptOut = '' 	&& File a generar
	cPathRpt = '' 	&& De donde levanta el rpt
	cTmpRPT = '' 	&& rpt Temporario
	cFormato = ''
	Global = Null
	Res = Null

	*===================================================================
	Procedure Init(loGlobal, tcPathRpt, toRes)
	*===================================================================
		* tcPathRpt: path de donde levantar el rpt
		* toRes: res donde esta la data para el rpt
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		DoDefault(loGlobal)

		This.cPathRpt = tcPathRpt
		This.cFormato = 'rpt'
		This.Global=loGlobal
		This.Res = toRes
	EndProc
	*==============================================================
	Procedure ReleaseMembers( )
	*==============================================================
		* Libera referencias a los objetos que contiene.
		* En cada subclase debe incluirse el código necesario (e invocar a DODEFAULT)
		*    - Para objetos creados por el objeto actual: invocar a Release
		*    - Para referencias a objetos "ajenos": asignar null
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		This.Global = Null  && no lo creó => no le invoca Release
		This.Res = Null  && no lo creó => no le invoca Release
		DoDefault()
	EndProc
	*===================================================================
	Procedure AgregarParametro(tcNomParam, tuValor)
	*===================================================================
		If PemStatus(This, "p_" + tcNomParam,5)
			Store tuValor To ("This.p_" + tcNomParam)
		Else
			This.AddProperty("p_" + tcNomParam, tuValor)
		EndIf
	EndProc
	*===================================================================
	Function Exportar(tcPathOut)
	*===================================================================
		Local loCRApp As CRAXDRT.Application
		Local loReport As CRAXDRT.Report
		Local loSubrep As CRAXDRT.Report
		Local loSection As CRAXDRT.Section
		Local loRepObj As CRAXDRT.Report
		Local loErr
		
		loErr = CreateObject("Err")

		This.Preparar(tcPathOut)

		If This.IsOk
			*-- Instancia aplicacion CrystalRuntime
			loCRApp = loErr.Eval([CreateObject("CrystalRuntime.Application")])
			If loErr.Value <> 0
				This.Err.SetNew( , "No puede crearse el objeto Crystal Reports." + Chr(13) + loErr.Msg)
			EndIf
		EndIf
		
		If This.IsOk
			*-- Copia el rpt a disco
			StrToFile(FileToStr(This.cPathRpt), This.cTmpRPT)
			If Not File(This.cTmpRPT)
				This.Err.SetNew( , "No pudo crear el archivo " + This.cTmpRPT)
			EndIf
		EndIf
		
		If This.IsOk
			*-- Abre el reporte
			loReport = loErr.Eval([lvP1.OpenReport("] + This.cTmpRPT + [", 1)], loCRApp)
			If loErr.Value <> 0
				This.Err.SetNew( , "No puede abrir el reporte " + This.cPathRpt + Chr(13) + loErr.Msg)
			EndIf
		EndIf

		If This.IsOk
			*-- Setea parametros de los reportes para que funcione como Server
			loReport.MorePrintEngineErrorMessages = .F. 	&& Disable pop up database error dialogs
			loReport.EnableParameterPrompting = .F. 		&& Disable the prompting for parameter fields option
			loReport.DisplayProgressDialog = .F.			&& Disable the progress dialog

			*-- Procesa (prepara tablas, etc.) para el nivel principal y los subreportes
			This.ProcesarNivelReporte(loReport)
			If This.IsOk
				For Each loSection In loReport.Sections
					For Each loRepObj In loSection.ReportObjects
						If loRepObj.Kind = 5  && subreport
							loSubrep = loReport.OpenSubreport(loRepObj.SubreportName)
							*-- Setea parametros de los reportes para que funcione como Server
							loSubrep.MorePrintEngineErrorMessages = .F. 	&& Disable pop up database error dialogs
							loSubrep.EnableParameterPrompting = .F. 		&& Disable the prompting for parameter fields option
							loSubrep.DisplayProgressDialog = .F.			&& Disable the progress dialog

							This.ProcesarNivelReporte(loSubrep)
							If Not This.IsOk
								Exit
							EndIf
						EndIf
					Next
					If Not This.IsOk
						Exit
					EndIf
				Next
			EndIf
		EndIf
		
		If This.IsOk
			*-- Genera el reporte
			With loReport
				.ExportOptions.PDFExportAllPages= .T.
				.ExportOptions.DestinationType= 1  && crEDTDiskFile
				.ExportOptions.DiskFileName = This.cRptOut
				.ExportOptions.FormatType= Iif(Lower(This.cFormato) = 'pdf', 31, 33)  && crEFTPortableDocFormat
				.DisplayProgressDialog = .F.
			EndWith
				
			loErr.Eval([lvP1.Export(.F.)], loReport)
			If loErr.Value <> 0
				This.Err.SetNew( , "No puede exportar el reporte " + This.cTmpRPT + Chr(13) + loErr.Msg)
			Else
				If Not File(This.cRptOut)
					This.Err.SetNew( , 'Error generando reporte: ' + This.cRptOut)
				EndIf
			EndIf
			*-- lo ejecuto con el objeto erro para que no pinche la aplicación
			*-- pero no controlo si se produjo un error porque no interesa
			loErr.Do([lvP1.DiscardSavedData()], loReport)
		EndIf

		loRepObj = Null
		loSection = Null
		loSubrep = Null
		loReport = Null
		loCRApp = Null
		loErr = Null
		This.Salir()
		
		Return Iif(This.IsOk, This.cRptOut, Null)
	EndFunc
	*===================================================================
	Procedure Salir()
	*===================================================================
		* Borra temps
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		If Not Empty(This.cTmpRPT)
			Delete File (This.cTmpRPT)
		EndIf
	EndProc
	*===================================================================
	Procedure ProcesarNivelReporte(loReport As CRAXDRT.Report)
	*===================================================================
		* Procesa un nivel del reporte actual
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local loTable As CRAXDRT.DatabaseTable
		Local loParam As CRAXDRT.ParameterFieldDefinition
		Local ln, lc

		*-- Asigna parametros
		If This.Err.Value = 0
			For Each loParam In loReport.ParameterFields
				If Left(loParam.Name,2) = '{?'
					lc = Substr(loParam.Name, 3, Len(loParam.Name)-3)
					If PemStatus(This, "p_"+ lc, 5)
						loParam.SetCurrentValue(Evaluate("This.p_" + lc))
					Else
						This.Err.SetNew( , "Falta asignar el parámetro " + loParam.Name)
						Exit
					EndIf
				EndIf
*				? "Param. " + loParam.Name + "=" + Transform(loParam.CurrentValue)
			Next
		EndIf
		
		*-- Recorre tablas asignando conexion y path
		ln = 1
		Do While This.Err.Value = 0 And ln <= loReport.Database.Tables.Count
			loTable = loReport.Database.Tables(ln)
			If This.Res.IsTable(loTable.Name) Or (Lower(loTable.Name) = "listafiltros" And Not This.p_IncluirListaFiltros)
				If This.Res.IsTable(loTable.Name)
					loTable.SetDataSource(This.Res.GetRs(loTable.Name))
				EndIf
			Else
				This.Err.SetNew( , "Falta una tabla requerida en el reporte", loTable.Name)
				Exit
			EndIf
			ln = ln + 1
		EndDo

		loTable = Null
		loParam = Null
		loReport = Null

		Return This.IsOk
	Endproc
	*===================================================================
	Procedure Preparar(tcPathOut)
	*===================================================================
		* Prepara el report
		*- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
		Local lcXml, loRes
		
		*-- Necesitamos formato ADO
		If This.Res.DefaultTableType = "C"
			This.Res.ReqFormats = "DS.ADO"
			lcXML = This.Res.Save()
			loRes = This.Global.GetResource()
			loRes.Load(lcXML)
			This.Res = loRes
			loRes = Null
		EndIf

		*-- Armo nombre del archivo .rpt a generar
		If Not Empty(tcPathOut) And (Type('tcPathOut') == 'C')
			This.cRptOut = Addbs(tcPathOut) + This.Global.Terminal + "_" + ;
				JustFname(This.Global.Usuario) + "_" + Sys(2015) + "." + This.cFormato
		Else
			This.cRptOut = Lower(Justpath(This.Global.PathIni) + '\reports\' + ;
				This.Global.Terminal + "_" + JustFname(This.Global.Usuario) + "_" + Sys(2015) + "." + This.cFormato)
		EndIf

		If Not Directory(Justpath(This.cRptOut))
			This.Err.Do("MD '" + Justpath(Alltrim(This.cRptOut)) + "'")
		Endif

		If This.IsOk
			This.cTmpRPT = Forceext(This.cRptOut, 'tmp')
			*-- Asigna en el objeto actual los parametros como propiedades
			With This
				.AddProperty("p_IncluirListaFiltros", .F.)
				.AddProperty("p_IncluirDetalle", .T.)
				.AddProperty("p_Usuario", This.Global.Usuario)
				.AddProperty("p_Terminal", This.Global.Terminal)
				.AddProperty("p_Modulo", This.Global.NomApp)
				.AddProperty("p_FechaRpt", Date())
				.AddProperty("p_HoraRpt", Time())
			EndWith
		EndIf
	EndProc
	*===================================================================

EndDefine
*===================================================================
