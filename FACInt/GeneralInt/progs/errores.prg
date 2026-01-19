lparameters auxtitulopantalla
#include "GeneralInt\Libs\Strings.h"
aerror(vector)

store space(0) to cerror,clinea1,clinea2,clinea3,clinea4,clinea5,clinea6,clinea7
if not isnull(vector(1))
	cerror=cerror + 'Error Nro.: ' + iif( upper(type('Vector(1)'))='N',alltrim(str(vector(1))),iif(upper(type('Vector(1)'))='C',alltrim(vector(1)),''))
	clinea1=iif( upper(type('Vector(1)'))='N',alltrim(str(vector(1))),iif(upper(type('Vector(1)'))='C',alltrim(vector(1)),''))
endif
if not isnull(vector(2))
	cerror=cerror + chr(13) + iif(upper(type('Vector(2)'))='N',alltrim(str(vector(2))),iif(upper(type('Vector(2)'))='C',alltrim(vector(2)),''))
	clinea2=iif( upper(type('Vector(2)'))='N',alltrim(str(vector(2))),iif(upper(type('Vector(2)'))='C',alltrim(vector(2)),''))
endif
if not isnull(vector(3))
	cerror=cerror + chr(13) + iif(upper(type('Vector(3)'))='N',alltrim(str(vector(3))),iif(upper(type('Vector(3)'))='C',alltrim(vector(3)),''))
	clinea3=iif( upper(type('Vector(3)'))='N',alltrim(str(vector(3))),iif(upper(type('Vector(3)'))='C',alltrim(vector(3)),''))
endif
if not isnull(vector(4))
	cerror=cerror + chr(13) + iif(upper(type('Vector(4)'))='N',alltrim(str(vector(4))),iif(upper(type('Vector(4)'))='C',alltrim(vector(4)),''))
	clinea4=iif( upper(type('Vector(4)'))='N',alltrim(str(vector(4))),iif(upper(type('Vector(4)'))='C',alltrim(vector(4)),''))
endif
if not isnull(vector(5))
	cerror=cerror + chr(13) + iif(upper(type('Vector(5)'))='N',alltrim(str(vector(5))),iif(upper(type('Vector(5)'))='C',alltrim(vector(5)),''))
	clinea5=iif( upper(type('Vector(5)'))='N',alltrim(str(vector(5))),iif(upper(type('Vector(5)'))='C',alltrim(vector(5)),''))
endif
if not isnull(vector(6))
	cerror=cerror + chr(13) + iif(upper(type('Vector(6)'))='N',alltrim(str(vector(6))),iif(upper(type('Vector(6)'))='C',alltrim(vector(6)),''))
	clinea6=iif( upper(type('Vector(6)'))='N',alltrim(str(vector(6))),iif(upper(type('Vector(6)'))='C',alltrim(vector(6)),''))
endif
if not isnull(vector(7))
	cerror=cerror + chr(13) + iif(upper(type('Vector(7)'))='N',alltrim(str(vector(7))),iif(upper(type('Vector(7)'))='C',alltrim(vector(7)),''))
	clinea7=iif( upper(type('Vector(7)'))='N',alltrim(str(vector(7))),iif(upper(type('Vector(7)'))='C',alltrim(vector(7)),''))
endif
auxlinea4=''
if _screen.visible then
	loerr = createobject('err')
	loerr.setnew(vector(1,1),cerror,'','')
	lofrm = createobject('formshowerr',loerr,'','')
	lofrm.show
else
	messagebox(cerror,+mb_iconexclamation,aviso)
	Clear EVENTS 
ENDIF

*!*	if version(2)=0
*!*		on shutdown quit
*!*		quit
*!*	endif
