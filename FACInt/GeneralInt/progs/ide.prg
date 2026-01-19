Procedure set_ide
	On Key Label f11 Do restaurarentornodesarrollo With .T.
	On Key Label f10 Do progs\Main
	On Key Label f9 Do flipmenu In generalint\progs\ide.prg
	On Key Label ctrl+f2 Activate Window Command
	On Key Label ctrl+N Messagebox(Iif(Type('_screen.ActiveForm')=='O',_Screen.ActiveForm.Name+Chr(13)+Sys(1271,_Screen.ActiveForm),'no hay form activo... '))
	On Error
Endproc

Procedure flipmenu
	If Set('sysmenu') == 'ON'
		Set Sysmenu Off
	Else
		Set Sysmenu On 
	Endif
Endproc

Procedure restaurarentornodesarrollo
	Lparameters tlvengodef11
	Activate Screen
	If Vartype(goapp)='O'
		goapp.Release
		goapp = Null
	Endif
	For Each loform In _Screen.Forms
		loform.Release
	Next
	With _Screen
		For ln = 1 To .ControlCount
			.RemoveObject(.Controls(1).Name)
		Endfor
		.Caption = Version() + " - AHOLD - SGC3 -"
		.Icon = ""
		.Picture = ""
		.BorderStyle = 3
		.ControlBox = .T.
		.MaxButton = .T.
		.MinButton = .T.
		.Movable = .T.
		.Left = -4
		If Right(Left(Version(1),16),1) = '7' then
			.Top = 38
		Else
			.Top=-4
		Endif
	Endwith
	_Screen.WindowState = 2
	Set Status Bar On
	*-- reponer toolbars
	If Vartype(_Screen.atoolbars[1])<>'U' then
		ln = 1
		Do While Not Isnull(_Screen.atoolbars[ln])
			Show Window (_Screen.atoolbars[ln])
			ln = ln+1
		Enddo
	Endif
	If Wexist("Project Manager")
		Activate Window "Project Manager" Same
	Endif
	Set Sysmenu On
	Set Sysm To Defa
	Close Data All
	Clear Class All
	On Error
	Capslock(.F.)
	Set Sysmenu To Default
	Close Data All
	Clear Class All
	Clear Events
	On Shutdown
	On Key Label f11
	Set Path To
	Close debugger
	*-- Este es un Hook que dejo abierto por si alguien quiere personalizar su entorno de trabajo
	If File('C:\FoxHandler.prg') then
		*-- Miro si hay algun manejador de VFP
		Do ('C:\FoxHandler')
	Endif
	If Wexist('command') then
		if pemstatus(_vfp,"EditorOptions",5) && para exceptuarlo en VFP 6
			_VFP.EditorOptions = "lq"   
		endif 
		Keyboard '{CTRL+F2}'
		Activate Window Command
		Keyboard '{ctrl+end}'
		doevents
		Keyboard '{dnarrow}'
		Keyboard 'Clear all'
		KEYBOARD '{ENTER}'
		Keyboard 'Clear program'
		KEYBOARD '{ENTER}'
		Keyboard 'Close procedures'
		KEYBOARD '{ENTER}'
		Keyboard '_Screen.WindowState = 2{ENTER}'  && [JMarcenaro/Sgc4]
		if pemstatus(_vfp,"EditorOptions",5) && para exceptuarlo en VFP 6
			_VFP.EditorOptions = "LQ" 
		endif 
			
	Else
		Messagebox('atencion, la ventana de comandos se encuentra dockable')
		Cancel
		Clear All
		Clear Program
		Close Procedures
	Endif
Endproc

*********************************
Define Class MouseWait as Line
	* Al crear un objeto de esta clase almacena el valor anterior
	* y reasigna el mouseptr desde el form actual hacia abajo
	* Al liberarlo (en el mismo procedure!!!) lo restablece
	* Param.opcional loForm: si se especifica (puede ser _Screen) usa ese
	* Conservar siempre el objeto en una variable local; 
	* no hacerlo "persistente" asignandolo a propiedades
	Form = Null
	MousePtrOld = 0
	
	Procedure Init( loForm)
		Local loForm2
		
		loForm2 = Iif(Vartype(loForm)="O",loForm,;
				Iif(Type("ThisForm")="O",ThisForm,;
				Iif(Type("_Screen.ActiveForm")="O",_Screen.ActiveForm, _Screen)))

		*-- el objeto sólo actúa si no se había cambiado previamente el cursor
		If loForm2.MousePointer = 0
			This.Form = loForm2
			This.Form.MousePointer = 11
		EndIf
		
	EndProc
	
	Procedure Destroy
		If not IsNull(This.Form)
			This.Form.MousePointer = 0
			This.Form = Null
		EndIf 
	EndProc
EndDefine 