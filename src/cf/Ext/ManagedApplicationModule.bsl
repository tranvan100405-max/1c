Var SoThongBaoTruocDo;

Procedure OnStart()
	SoThongBaoTruocDo = ThongBaoServerCall.DemChuaDoc();
	If SoThongBaoTruocDo > 0 Then
		ShowUserNotification(
			"Thông báo TourCore",
			,
			"Bạn có " + Format(SoThongBaoTruocDo, "NG=0") + " thông báo chưa đọc."
		);
	EndIf;
	AttachIdleHandler("KiemTraThongBaoChuaDoc", 60, False);
EndProcedure

Procedure KiemTraThongBaoChuaDoc() Export
	SoMoi = ThongBaoServerCall.DemChuaDoc();
	If SoMoi > SoThongBaoTruocDo Then
		ShowUserNotification(
			"Thông báo TourCore",
			,
			"Bạn có " + Format(SoMoi, "NG=0") + " thông báo chưa đọc."
		);
	EndIf;
	SoThongBaoTruocDo = SoMoi;
EndProcedure
