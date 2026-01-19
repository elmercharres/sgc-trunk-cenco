Lparameters lcClaseAplic   && clase app a usar, en lib propia (opcional)

#Include "GeneralInt\Libs\Strings.h"

Local llEsModoPrg

*--
If Version(2) = 0 THEN
	Cd ((Left(Sys(16,0),At('\',Sys(16,0),Occurs('\',Sys(16,0)))-1)))
Endif

*-- preserva parametros y CLEAR ALL
_Screen.AddProperty("ParamMain")
_Screen.ParamMain = lcClaseAplic
Clear All
Close Tables All

*-- Si la ventana del manager del proyecto esta abierta, la cierra
If Wexist('project manager')
	Hide Window 'project manager'
Endif

*-- recupera param.
Local lcClaseAplic   && desaparece despues del CLEAR ALL
lcClaseAplic = _Screen.ParamMain
_Screen.ParamMain = ''

If Empty(lcClaseAplic)
	Set Classlib To GeneralInt\libs\cAplicacion Additive
	goApp = Createobject("CApp")
Else
	Set Classlib To ('Libs\Aplicacion') Additive
	goApp = Createobject(lcClaseAplic)
Endif
If Vartype(goApp)=='O' THEN
	*-- valido que este utilizando vfp7 con los servicepacks
	llEsModoPrg = goApp.EsModoPrg
	If llEsModoPrg And (Left(Version(4),2) < '08') And (Right(Version(4),4) < '9465') THEN
		Messagebox('Para poder trabajar debe instalarse el service pack de visual fox 7',0,'VERSION ANTICUADA!')
		oExplorer = Createobject('InternetExplorer.application')
		oExplorer.navigate('\\d712srtec07\aplicaci\TO_INST\SERVICE_PACKS\VFP7')
		oExplorer.Visible = .T.
		Do RestaurarEntornoDesarrollo
		Cancel
	Endif

	If Type('goApp') =='O' And Not Isnull(goApp) THEN
		If goApp.Err.Value # 0
			_Screen.Visible = .T.
			Messagebox(goApp.Err.GetMsgText(),48,"Error")
		Else
			loAcc = Createobject("formlogacc", "I")
			loAcc = Null
			goApp.Do()
			*-- termina
			If Type('goApp') == 'O'  And Not Isnull(goApp) THEN
				loAcc = Createobject("formlogacc", "O")
				loAcc = Null
				goApp.Release
				If llEsModoPrg THEN
					Do RestaurarEntornoDesarrollo
					Cancel
				Endif
				On Shutdown
				Quit
			Else
				Do RestaurarEntornoDesarrollo
				Cancel
			Endif
		Endif
	Else
		Return .F.
	Endif
Else
	Return .F.
Endif

