*-- STRINGS.H
*-- Incluir este archivo donde sea necesario para la localización

#DEFINE SALIDA				"¿Desea salir del Sistema?"

#DEFINE CRLF				CHR(13) + CHR(10)
#DEFINE ENTER				CHR(13)

*-- Titulos de MessageBox
#DEFINE AVISO             "Avise al HelpDesk"
#DEFINE INFORMA	          "Mensaje de Información"
#DEFINE RECHAZO 		  "Archivo Rechazado"

*-- Preguntas
#DEFINE CANCELMODI			"¿Cancela las modificaciones?"
#DEFINE SAVECHANGES			"¿Desea guardar sus cambios?"
#DEFINE EXITSYSTEM	        "¿Abandona la aplicación?" 
#DEFINE GRABASALIDA			"Se han realizado modificaciones, ¿desea grabar?"
#DEFINE DELETEREC			"¿Confirma que desea ELIMINAR este elemento?"

*-- Advertencias de MessageBox que utiliza Front End
#DEFINE NODELETEREC			"No se pudo eliminar este elemento."
#DEFINE NOCONSULTA 		    "No se pudo realizar la consulta."
#DEFINE NOGRABA 		    "No se pudo realizar la actualización."
#DEFINE FALTANDATOS         "No se han completado todos los datos." 
#DEFINE SINDATOS            "No se han encontrado datos." 
#DEFINE NONEGATIVOS         "No se aceptan valores negativos" 
#DEFINE GRABOOK				"La operación fue realizada con éxito."
#DEFINE FECHAMAL			"La fecha ingresada es inválida."
#DEFINE	FALTANDATOSOBLIG	"No se han completado todos los datos obligatorios."
#DEFINE FECHAINGRESADA      "La fecha ingresada no puede ser menor a la fecha actual."
#DEFINE FECHAINGRESADAMAYOR "La fecha ingresada no puede ser mayor a la fecha actual."
#DEFINE FECHADESDEHASTA		"La fecha 'Desde' no puede ser mayor a la fecha 'Hasta'."
#DEFINE FECHAHASTADESDE		"La fecha 'Hasta' no puede ser menor a la fecha 'Desde'."
#DEFINE CANTPARAM           "La cantidad de parámetros es incorrecta."
#DEFINE DESCRIPCIONEXISTE	"Descripción Existente."
#DEFINE DESCRIPCORTAEXISTE	"Descripción Corta Existente."
#DEFINE SINPERMISOS			"No tiene permisos para realizar esta Acción."
#DEFINE FECHADEPWARNING		"La información que mostrará el Sistema anterior a la fecha de Depuración son transacciones que no completaron sus circuito operativo ó en están en proceso de Depuración."
#DEFINE FECHADEPERROR		"La información ha sido depurada. Sólo se puede realizar la consulta con fecha posterior a la fecha de depuración."

*-- Parametros del MessageBox
#DEFINE MB_OK                   0       && OK button
#DEFINE MB_OKCANCEL             1       && OK and Cancel buttons
#DEFINE MB_ABORTRETRYIGNORE     2       && Abort, Retry and Ignore buttons
#DEFINE MB_YESNOCANCEL          3       && Yes, No, and Cancel buttons
#DEFINE MB_YESNO                4       && Yes and No buttons
#DEFINE MB_RETRYCANCEL          5       && Retry and Cancel buttons
#DEFINE MB_YESRETRYCANCEL       6       && Yes, Retry and Cancel buttons

#DEFINE MB_ICONSTOP             16      && Critical message
#DEFINE MB_ICONQUESTION         32      && Warning query
#DEFINE MB_ICONEXCLAMATION      48      && Warning message
#DEFINE MB_ICONINFORMATION      64      && Information message

#DEFINE MB_APPLMODAL            0       && Application modal message box
#DEFINE MB_DEF1           0       && First button is default
#DEFINE MB_DEF2           256     && Second button is default
#DEFINE MB_DEF3           512     && Third button is default
#DEFINE MB_SYSTEMMODAL          4096    && System Modal
