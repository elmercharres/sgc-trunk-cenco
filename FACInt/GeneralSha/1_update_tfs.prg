* 1_Update_TFS.Prg
* Programa que inicia UPDATE de un proyecto basado en Team Foundation Server
* Se lo invoca siempre desde un proyecto en el cual está insertado

Local lc


*-- preparacion
If Type("_vfp.ActiveProject") # 'O' Or Isnull(_vfp.ActiveProject)
	Messagebox("No hay proyecto activo")
	Cancel
Endif
If Fullpath('') # Upper(Justpath(_vfp.ActiveProject.Name))
	Messagebox("No está ubicado en el directorio del proyecto activo")
	Cancel
Endif

lc = '! /n cmd.exe /c "'+ JustPath(_vfp.ActiveProject.Name) + '\'+ JustStem(_vfp.ActiveProject.Name) + '.vfpproj"'
Close all

&lc
Return
