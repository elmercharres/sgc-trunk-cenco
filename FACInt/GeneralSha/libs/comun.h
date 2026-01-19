* Comun.H
* Definiciones comunes (Biz e Int)
* Mantener esta lista al mínimo posible!

* Deteccion de error  (se usa sobre el objeto contenedor, ej. This.IsOk)
#Define IsOk	Err.Value=0

* Version VFP
#Define IsVfp6  (Version(5)<700)

* Opciones en save del resource
#Define reSaveOptNoRoot        2		&& no incluir nodo principal (Root)
#Define reSaveOptIncludeNoMod  4		&& incluir siempre registros no modificados en UpdaGram

******************************
