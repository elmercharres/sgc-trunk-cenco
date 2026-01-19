Lparameters llFiltra, loForm

#Include 'generalint\libs\strings.h'

*--Este programa recibe el formulario que lo está llamando y una bandera que indica
*--si los datos del cursor empresa se va a filtrar a partir del campo Estado.
*--Si el campo llFiltra está en .T., entonces, me arma el cursor Empresas con las 
*--empresas que estén activas, si no, me los pone todos.
*--loForm lo mando para invocar al servicio de MNL que me lista las empresas (este 
*--servicio me trae el campo Estado)

If (Pcount() < 2) Or (Type('loForm') # 'O') Then
	GoPresentador.Mensaje('Parámetros incorrectos', Mb_IconExclamation + Mb_Ok, Informa)
	Return .F.
EndIf

If !Used('ProvDivEmpReg') Then
	GoPresentador.Mensaje('Falta el cursor de Empresas-Regiones', Mb_IconExclamation + Mb_Ok, Informa)
	Return .F.
EndIf

*--Valido que en el formulario existe el objeto del proxy "Empresa"
If (Type('loForm.pxyEmpresa') # 'O') Then
	GoPresentador.Mensaje('Falta el Proxy "Empresa" en el formulario', Mb_IconExclamation + Mb_Ok, Informa)
	Return .F.
EndIf

*--Invoco a MNL para que me traiga las empresas junto con el campo ESTADO
loForm.pxyEmpresa.Invocar( loForm.resEmpresa, "ListarxPaisAplicacion", goApp.IdPais, goApp.NomApp)
If !Empty(loForm.pxyEmpresa.Err.Value) Then
	loForm.Err.SetFrom(loForm.pxyEmpresa.Err)
	loForm.ErrWarning()
	loForm.MousePointer = 0
	Return .F.
EndIf

If (llFiltra) Then
	*--Filtro las empresas y dejo solamente las que están activas
	Select A.IdEmpresa, A.Empresa, A.IdRegion, B.Estado ;
		From ProvDivEmpReg A ;
			Inner Join Empresas B ;
				On A.IdEmpresa = B.IdEmpresa ;
		Where Upper(Alltrim(B.Estado)) = 'A' ;
		Group by A.IdEmpresa ;
		Into Cursor EmpresasActivas
Else
	*--Filtro las empresas y dejo solamente las que están activas
	Select A.IdEmpresa, A.Empresa, A.IdRegion, B.Estado ;
		From ProvDivEmpReg A ;
			Inner Join Empresas B ;
				On A.IdEmpresa = B.IdEmpresa ;
		Group by A.IdEmpresa ;
		Into Cursor EmpresasActivas
EndIf

*--Cierro el cursor temporal y lo dejo como cursor "Empresas"
USE In Empresas
USE Dbf("EmpresasActivas") In 0 Alias Empresas Again
USE In EmpresasActivas