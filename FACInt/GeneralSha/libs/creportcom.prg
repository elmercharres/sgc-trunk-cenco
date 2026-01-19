Define Class ReportBiz As CBizEntSimple

*!*		Local loCRApp As CRAXDRT.Application
*!*		Local loReport As CRAXDRT.Report
*!*		Local loSubrep As CRAXDRT.Report
*!*		Local loTable As CRAXDRT.DatabaseTable
*!*		Local loSection As CRAXDRT.Section
*!*		Local loRepObj
*!*		Local loErr, ln, lc, loMouse
*!*		PdfOut = ''
*!*		PathRpt= ''
*!*		*----------------------------------------------
*!*		Procedure Init(tcPdfOut, tcPathRpt, oRes)
*!*		*----------------------------------------------
*!*			*// oRptBiz.Init (
*!*			*// 					tcPdfOut, 	-donde genera el pdf-
*!*			*//					tcPathRpt,	-path de donde levantar el rpt-
*!*			*//					oRes)			-res donde esta la data para el rpt-
*!*			Local loErr, ln, lc, loMouse, loApi

*!*			loErr = Createobject("Err")
*!*			This.PathRpt = tcPathRpt
*!*			This.Res = oRes
*!*			*-- arma nombre del archivo .PDF a generar
*!*			This.PdfOut = Fullpath(Addbs(tcPdfOut)+This.Global.Terminal+"_"+ ;
*!*				JustFname(This.Global.Usuario)+"_"+Sys(2015))+".pdf"

*!*			*-- asigna en el objeto actual los parametros como propiedades
*!*			This.AddProperty("p_IncluirListaFiltros", .F.)
*!*			This.AddProperty("p_IncluirDetalle", .T.)
*!*			This.AddProperty("p_Usuario", This.Global.Usuario)
*!*			This.AddProperty("p_Terminal", This.Global.Terminal)
*!*			This.AddProperty("p_Modulo", This.Global.NomApp)
*!*			This.AddProperty("p_FechaRpt", Date())
*!*			This.AddProperty("p_HoraRpt", Time())
*!*			*-- extrae reporte a disco, con el mismo path/nombre, y extension .RPT
*!*			lcPathRpt = This.BuscarRpt(This.PathRpt)

*!*		Endproc


*!*		Procedure Exportar()

*!*			*-- instancia aplicacion CrystalRuntime
*!*			loCRApp = loErr.Eval([CreateObject("CrystalRuntime.Application")])
*!*			If loErr.Value # 0
*!*				This.Err.SetNew(, "No puede crearse el objeto Crystal Reports")
*!*			Endif

*!*			*-- abre el reporte
*!*			If This.IsOk
*!*				loReport = loErr.Eval([lvP1.OpenReport("]+This.PathRpt+[", 1)],loCRApp)
*!*				If loErr.Value # 0
*!*					This.Err.SetNew(, "No puede abrir el reporte "+This.PathRpt+Chr(13);
*!*						+loErr.Msg)
*!*				Endif
*!*			Endif

*!*			*-- procesa (prepara tablas, etc.) para el nivel principal y los subreportes
*!*			If This.IsOk
*!*				This.ProcesarNivelReporte( loReport)
*!*				For Each loSection In loReport.Sections
*!*					For Each loRepObj In loSection.ReportObjects
*!*						If loRepObj.Kind = 5  && subreport
*!*							loSubrep = loReport.OpenSubreport(loRepObj.SubreportName)
*!*							This.ProcesarNivelReporte( loSubrep)
*!*						Endif
*!*					Next
*!*				Next
*!*			Endif

*!*			*-- genera el reporte
*!*			If This.IsOk
*!*				loReport.ExportOptions.PDFExportAllPages= .T.
*!*				loReport.ExportOptions.DestinationType= 1  && crEDTDiskFile
*!*				loReport.ExportOptions.DiskFileName = This.PdfOut
*!*				loReport.ExportOptions.FormatType= 31  && crEFTPortableDocFormat
*!*				loReport.Export(.F.)
*!*				loReport = loErr.Eval([lvP1.Export(.f.)],loReport)
*!*				If loErr.Value # 0
*!*					This.Err.SetNew(, "No puede emitir el reporte "+This.PathRpt+Chr(13);
*!*						+loErr.Msg)
*!*				Endif
*!*			Endif

*!*			loReport = Null
*!*			loCRApp = Null	

*!*			*-- borra temporarios
*!*			Delete File(This.PathRpt)

*!*			Return lcPathPdf
*!*		Endproc

*!*		* - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*		Procedure ProcesarNivelReporte(loReport As CRAXDRT.Report)
*!*			* Procesa un nivel del reporte actual
*!*			* - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -
*!*			Local loTable As CRAXDRT.DatabaseTable
*!*			Local loErr, ln, lc
*!*			Local loParam As CRAXDRT.ParameterFieldDefinition

*!*			*-- asigna parametros
*!*			If This.Err.Value = 0
*!*				For Each loParam In loReport.ParameterFields
*!*					If Left(loParam.Name,2)='{?'
*!*						lc = Substr(loParam.Name,3,Len(loParam.Name)-3)
*!*						If PemStatus(This,"p_"+lc,5)
*!*							loParam.SetCurrentValue( Evaluate("This.p_"+lc))
*!*						Else
*!*							This.Err.SetNew(, "Falta asignar el parámetro "+loParam.Name)
*!*							Exit
*!*						Endif
*!*					Endif
*!*					? "Param. "+loParam.Name+"="+Transform(loParam.CurrentValue)
*!*				Next
*!*			Endif


*!*			*-- recorre tablas asignando conexion y path
*!*			ln = 1
*!*			Do While This.Err.Value = 0 And ln <= loReport.Database.Tables.Count
*!*				loTable = loReport.Database.Tables(ln)
*!*				If This.Res.IsTable( loTable.Name) ;
*!*						or (Lower(loTable.Name)="listafiltros" And Not This.p_IncluirListaFiltros)

*!*					If This.Res.IsTable( loTable.Name)
*!*						loTable.SetDataSource(This.Res.GetRs( loTable.Name))
*!*						*						loTable.Location = ""
*!*						*						loTable.SetLogOnInfo("")
*!*					Endif
*!*				Else
*!*					This.Err.SetNew(, "Falta una tabla requerida en el reporte", loTable.Name)
*!*				Endif
*!*				ln = ln+1
*!*			Enddo

*!*			*-- termina
*!*			Return This.IsOk
*!*		Endproc
*!*		
*!*		Procedure BuscarRpt(tcPathRpt)
*!*			*-- extrae reporte a disco, con el mismo path/nombre, y extension .RPT
*!*			If This.IsOk
*!*				tcPathRpt = ForceExt(tcPathRpt,"rpt")
*!*				loErr.Do([StrToFile(FileToStr("]+tcPathRpt+["),"\reports]+Justfname(tcPathRpt)+[")])
*!*				If loErr.Value # 0
*!*					This.Err.SetNew(, "No puede obtener el reporte "+tcPathRpt)
*!*				EndIf 
*!*			EndIf 
*!*		Endproc

Enddefine
