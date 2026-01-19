*==================================================================================
* Gabriel Lavini - 04/07/2006
* Clase para el manejo de concatenaciones de cadenas de caracteres
*----------------------------------------------------------------------------------
* Para agilizar la concatenacion, si la longitud de la cadena que se quiere agregar,
* es menor a 128 caracteres, se va concatenando en una variable auxiliar.
* Cuando esta variable auxiliar alcanza la longitud de 1KB (1024), se guarda en memoria.
* Para cadenas mayores de 128 caracteres directamente se guardan en memoria.
*==================================================================================
Define Class cStringBuilder As Custom
	Hidden BlockSize, NextChar, Allocated, Pointer, ProcessHeap, AuxString

	BlockSize = 128 * 1024		&& 128 Kb
	NextChar  = 0
	Allocated = 0
	Pointer   = 0
	ProcessHeap = 0
	AuxString = ""

	*==============================================================================
	* Allocate memory. Initial size can be specified.
	*==============================================================================
	Procedure Init(tnInitialSize As Number)
		Declare Long GetProcessHeap In Win32API
		*-- Declara la API que habilita Low-fragmentation Heap - Solo para Windows 2003
		If Os(1) == "Windows 5.02"
			Declare Long HeapSetInformation In Win32API Long hHeap, Long dwClass, Long @ lpOption, Long dwOptionLen
		EndIf
		Declare Long HeapAlloc In Win32API Long hHeap, Long dwFlags, Long dwBytes
		Declare Long HeapReAlloc In Win32API Long hHeap, Long dwFlags, Long lpMem, Long dwBytes
		Declare Long HeapFree In Win32API Long hHeap, Long dwFlags, Long lpMem

		If Vartype(tnInitialSize) == "N"
			This.Allocated = tnInitialSize
			This.BlockSize = tnInitialSize
		Else
			This.Allocated = This.BlockSize
		EndIf
      
		This.ProcessHeap = GetProcessHeap()
		*-- Habilita Low-fragmentation Heap - Solo para Windows 2003
		If Os(1) == "Windows 5.02"
			HeapSetInformation(This.ProcessHeap, 0, 2, 8)
		EndIf
		This.Pointer  = HeapAlloc(This.ProcessHeap, 0, This.Allocated)
		This.NextChar = This.Pointer

		If This.Pointer == 0
			Error "Out of memory: " + Transform(This.Allocated)
		EndIf
	EndProc
	*==============================================================================
	* Free all resources.
	*==============================================================================
	Procedure Destroy
		If This.Pointer # 0
			HeapFree(This.ProcessHeap, 0, This.Pointer)
		EndIf
	EndProc
	*==============================================================================
	* Adds a new substring.
	*==============================================================================
	Procedure Append(tcString)
		If Len(tcString) > 128
			If Len(This.AuxString) > 0
				This.SaveString(This.AuxString)
				This.AuxString = ""
			EndIf
			This.SaveString(tcString)
		Else
			This.AuxString = This.AuxString + tcString
			If Len(This.AuxString) > (1024)
				This.SaveString(This.AuxString)
				This.AuxString = ""
			EndIf
		EndIf
	EndProc
	*==============================================================================
	* Save string.
	*==============================================================================
	Hidden Procedure SaveString(tcString)
		Local lnLength, lnSize, lnNewPointer
		lnLength = Len(tcString)

		If lnLength > This.Allocated Or (This.NextChar + lnLength > This.Pointer + This.Allocated AND lnLength > This.BlockSize)
			lnSize = This.NextChar - This.Pointer
			This.Allocated = This.Allocated + lnLength
			lnNewPointer = HeapReAlloc(This.ProcessHeap, 0, This.Pointer, This.Allocated)

			*-- No piso el valor de This.Pointer, hasta no saber que el pedido de reasignacion de memoria
			*-- no fallo, porque en caso de que falle la funcion HeapReAlloc no libera la memoria que tenia reservada,
			*-- sino que sigue activo el ProcessHeap y el Pointer apuntando a lo que tenia antes reservado.
			*-- Esto se hace para que en caso de error el Destroy libere la memoria asignada previamente.
			If lnNewPointer == 0
				Error "Out of memory: " + Transform(This.Allocated)
			Else
				This.Pointer = lnNewPointer
			EndIf
			This.NextChar = This.Pointer + lnSize
		Else
			If This.NextChar + lnLength > This.Pointer + This.Allocated
				lnSize = This.NextChar - This.Pointer
				This.Allocated = This.Allocated + This.BlockSize
				lnNewPointer = HeapReAlloc(This.ProcessHeap, 0, This.Pointer, This.Allocated)

				*-- No piso el valor de This.Pointer, hasta no saber que el pedido de reasignacion de memoria
				*-- no fallo, porque en caso de que falle la funcion HeapReAlloc no libera la memoria que tenia reservada,
				*-- sino que sigue activo el ProcessHeap y el Pointer apuntando a lo que tenia antes reservado.
				*-- Esto se hace para que en caso de error el Destroy libere la memoria ya asignada previamente.
				If lnNewPointer == 0
					Error "Out of memory: " + Transform(This.Allocated)
				Else
					This.Pointer = lnNewPointer
				EndIf
				This.NextChar = This.Pointer + lnSize
			EndIf
		EndIf
      
		Sys(2600, This.NextChar, lnLength, tcString)
		This.NextChar = This.NextChar + lnLength
	EndProc
	*==============================================================================
	* Returns the whole string.
	*==============================================================================
	Function GetString
		Local lnLength

		lnLength = Len(This.AuxString)
		If lnLength > 0
			This.SaveString(This.AuxString)
		EndIf
	
		Return Sys(2600, This.Pointer, This.NextChar - This.Pointer)
	EndFunc
	*==============================================================================

EndDefine
