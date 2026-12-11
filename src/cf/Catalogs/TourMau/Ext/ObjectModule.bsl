#If Server Or ThickClientOrdinaryApplication Or ExternalConnection Then

Procedure OnCopy(CopiedObject)
	TrangThaiTour = Enums.TrangThaiTour.DangBan;
EndProcedure

Procedure BeforeWrite(Cancel)
	If DataExchange.Load Then
		Return;
	EndIf;
	If Not ValueIsFilled(TrangThaiTour) Then
		TrangThaiTour = Enums.TrangThaiTour.DangBan;
	EndIf;
EndProcedure

#EndIf
