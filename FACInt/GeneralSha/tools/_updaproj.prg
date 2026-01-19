* _UpdateProject
* Invocado desde 1_update.Prg
* Activa aplicacion de herramientas del proyecto (_ProjTools.app)
Lparameters lcDatabaseVss, lcProjVss

Local loProj, lcProjName, lcFNameRela, loFiles, loFile
Local loVss

*-- preparacion
Set Status Bar On
Set Path To          && necesario para que retorne bien el fullpath!!!

If not Empty(lcDatabaseVss)
	*-- inicia objeto para VSS
	loVss = create("SourceSafe")
	loVss.open(lcDatabaseVss)

	*-- obtiene ultima version de las herramientas
	GetVSSItem( loVss.VSSItem( lcProjVss + "/GeneralSha/Tools/vfpcompression.fll"))
	GetVSSItem( loVss.VSSItem( lcProjVss + "/GeneralSha/Tools/_ProjTools.app"))
	GetVSSItem( loVss.VSSItem( lcProjVss + "/GeneralSha/Tools/_ProjTools.xml"))
	loVss = null
EndIf 

*-- invoca a la aplicación
do GeneralSha/Tools/_ProjTools.app with lcDatabaseVss, lcProjVss

Return

*------------------------------------------------
Procedure GetVSSItem( loItem)
	* Realiza el Get (Replace) del item especificado
	* - - - - - - - - - - - - - - - - - - - - - - - -

	loItem.get("",128) && 0 = leave, 128 = VSSFLAG_REPREPLACE

Endproc
