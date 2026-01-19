Function val_cuit(lccuit, lnTipoPersona)
**
*³ valido el cuit con el digito verificador    
**
Local lccuit1, wsuma, wmult, wmod, i, j

*--Valida que el primer digito sea 2 o 3
*--según el tipo de persona.
If lnTipoPersona = 1
	*--Persona Física
	If Substr(lccuit,1,1) # '2'
		Return .F.
	EndIf	
Else
	*--Persona Jurídica
	If Substr(lccuit,1,1) # '3'
		Return .F.
	EndIf	
EndIf		

dimension v_cuit(11)
If Len(lccuit)=13
	lccuit1=substr(lccuit,1,2)+substr(lccuit,4,8)+substr(lccuit,13,1)
Else
	lccuit1=lccuit
EndIf
j=1
for i=11 to 1 step -1
   v_cuit(j)=val(substr(lccuit1,i,1))
   j=j+1
endfor

wsuma=0
for i=1 to 11
   if i<8
      wmult=i
   else
      wmult=i-6
   endi
   wsuma=wsuma + v_cuit(i) * wmult
endfor

wmod = mod(wsuma,11)
if wmod#0
   return .F.
endi
Return .T.
EndFunc

*=====================================================
Function Val_RUT(lcNroImpos)
**
*³ valido el RUT con el digito verificador (Chile)   
**

lcDigitoVerif = Right(Alltrim(lcNroImpos),1)

tcCuit = Left(AllTrim(lcNroImpos),8)
lnAux = 2
lnsuma = 0
lcResultado=''

For i = Len(tcCuit) To 1 Step -1
	lnsuma = lnsuma + (Val(substr(tcCuit, i, 1)) * lnAux)
	lnAux = lnAux + 1
	If lnAux > 7
		lnAux = 2
	Endif
Endfor

lnentero = Int(lnsuma / 11)

lnresto = 11 - (lnsuma - (lnentero * 11))

If lnresto = 11 then
	lcDigito = "0"
Else
	If lnresto = 10 then
		lcDigito = "K"
	Else
		lcDigito = Str(lnresto)
	Endif
Endif

lcResultado = Alltrim(lcDigito)

If lcResultado # lcDigitoVerif
	Return .F.
Else
	Return .T.			
EndIf			

Endfunc

