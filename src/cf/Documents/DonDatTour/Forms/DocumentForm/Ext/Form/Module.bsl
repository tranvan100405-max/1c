&AtServer
Procedure OnCreateAtServer(Cancel, StandardProcessing)
	CoVaiSep = DungChungServer.CoVai(Enums.VaiTro.Sep);
	CoVaiSales = DungChungServer.CoVai(Enums.VaiTro.Sales);
	CoVaiDieuHanh = DungChungServer.CoVai(Enums.VaiTro.DieuHanh);

	If Not ValueIsFilled(Object.Ref) Then
		Object.Sales = SessionParameters.NguoiDungHienTai;
		Object.TrangThai = Enums.TrangThaiDon.Nhap;
		Object.TrangThaiDuyetGia = Enums.TrangThaiDuyetGia.KhongCan;
		Object.HanCocGio = Constants.HanCocMacDinh.Get();
		If Parameters.Property("Dot") Then
			Object.Dot = Parameters.Dot;
		EndIf;
	EndIf;

	CapNhatThongTinGoiYAtServer();
	CapNhatHienThiNut();
EndProcedure

&AtServer
Procedure OnReadAtServer(CurrentObject)
	CapNhatThongTinGoiYAtServer();
	CapNhatHienThiNut();
EndProcedure

&AtServer
Procedure CapNhatThongTinGoiYAtServer()
	Object.TongTien = Object.SoKhach * Object.GiaChot;
	ChoTrong = 0;
	HoaHongTamTinh = 0;
	LaDuoiSan = False;

	If ValueIsFilled(Object.Dot) Then
		ChoTrong = QuyChoServer.ChoTrong(Object.Dot);
		ThongTinGia = TinhGiaServer.GiaBanHieuLuc(Object.Dot.TourMau, CurrentSessionDate());
		If ThongTinGia.CoGia Then
			LaDuoiSan = TinhGiaServer.LaDuoiSan(Object.GiaChot, ThongTinGia.GiaSanSales);
			HoaHongTamTinh = TinhGiaServer.TinhHoaHong(
				Object.GiaChot,
				ThongTinGia.GiaSanSales,
				Object.SoKhach,
				ThongTinGia.PhanTramThuong
			);
		EndIf;
	EndIf;
EndProcedure

&AtServer
Procedure CapNhatHienThiNut()
	LaNhap = (Object.TrangThai = Enums.TrangThaiDon.Nhap);
	LaGiuCho = (Object.TrangThai = Enums.TrangThaiDon.GiuCho);
	LaDaCocHoacThuDu = (Object.TrangThai = Enums.TrangThaiDon.DaCoc Or Object.TrangThai = Enums.TrangThaiDon.DaThuDu);
	LaDaThuDu = (Object.TrangThai = Enums.TrangThaiDon.DaThuDu);
	DangChoDuyet = (Object.TrangThaiDuyetGia = Enums.TrangThaiDuyetGia.ChoDuyet);
	DaDuocDuyet = (Object.TrangThaiDuyetGia = Enums.TrangThaiDuyetGia.DaDuyet);

	Items.BtnGiuCho.Visible = (CoVaiSales Or CoVaiSep) And LaNhap And (Not LaDuoiSan Or DaDuocDuyet);
	Items.BtnGuiDuyetGia.Visible = (CoVaiSales Or CoVaiSep) And LaNhap And LaDuoiSan And Not DaDuocDuyet;
	Items.BtnDuyetGia.Visible = CoVaiSep And DangChoDuyet;
	Items.BtnTuChoiDuyet.Visible = CoVaiSep And DangChoDuyet;
	Items.BtnHuyDon.Visible = ((CoVaiSales Or CoVaiSep) And (LaNhap Or LaGiuCho)) Or (CoVaiSep And LaDaCocHoacThuDu);
	Items.BtnGuiYeuCauHuy.Visible = CoVaiSales And Not CoVaiSep And LaDaCocHoacThuDu;
	Items.BtnHoanTatTay.Visible = (CoVaiSep Or CoVaiDieuHanh) And LaDaThuDu;
	Items.PhiPhat.ReadOnly = Not CoVaiSep;
EndProcedure

&AtClient
Procedure DotOnChange(Item)
	CapNhatSauThayDoiAtServer();
EndProcedure

&AtClient
Procedure SoKhachHoacGiaOnChange(Item)
	Object.TongTien = Object.SoKhach * Object.GiaChot;
	CapNhatSauThayDoiAtServer();
EndProcedure

&AtServer
Procedure CapNhatSauThayDoiAtServer()
	CapNhatThongTinGoiYAtServer();
	CapNhatHienThiNut();
EndProcedure

&AtClient
Procedure GiuCho(Command)
	TrangThaiCu = Object.TrangThai;
	Object.TrangThai = PredefinedValue("Enum.TrangThaiDon.GiuCho");
	ThamSoGhi = New Structure("WriteMode", DocumentWriteMode.Posting);
	If Not Write(ThamSoGhi) Then
		Object.TrangThai = TrangThaiCu;
	EndIf;
	CapNhatSauThayDoiAtServer();
EndProcedure

&AtClient
Procedure GuiDuyetGia(Command)
	Object.TrangThaiDuyetGia = PredefinedValue("Enum.TrangThaiDuyetGia.ChoDuyet");
	Write(New Structure("WriteMode", DocumentWriteMode.Write));
	CapNhatSauThayDoiAtServer();
EndProcedure

&AtClient
Procedure DuyetGia(Command)
	DuyetGiaAtServer();
EndProcedure

&AtServer
Procedure DuyetGiaAtServer()
	Object.TrangThaiDuyetGia = Enums.TrangThaiDuyetGia.DaDuyet;
	Object.GiaDuocDuyet = Object.GiaChot;
	Object.NguoiDuyet = SessionParameters.NguoiDungHienTai;
	Write(New Structure("WriteMode", DocumentWriteMode.Write));
	CapNhatHienThiNut();
EndProcedure

&AtClient
Procedure TuChoiDuyet(Command)
	TuChoiDuyetAtServer();
EndProcedure

&AtServer
Procedure TuChoiDuyetAtServer()
	Object.TrangThaiDuyetGia = Enums.TrangThaiDuyetGia.TuChoi;
	Object.NguoiDuyet = SessionParameters.NguoiDungHienTai;
	Write(New Structure("WriteMode", DocumentWriteMode.Write));
	CapNhatHienThiNut();
EndProcedure

&AtClient
Procedure HuyDon(Command)
	TrangThaiCu = Object.TrangThai;
	Object.TrangThai = PredefinedValue("Enum.TrangThaiDon.DaHuy");
	If Not Write(New Structure("WriteMode", DocumentWriteMode.Posting)) Then
		Object.TrangThai = TrangThaiCu;
	EndIf;
	CapNhatSauThayDoiAtServer();
EndProcedure

&AtClient
Procedure GuiYeuCauHuy(Command)
	GuiYeuCauHuyAtServer();
	ShowUserNotification("Yêu cầu hủy", , "Đã gửi yêu cầu hủy đơn cho Sếp.");
EndProcedure

&AtServer
Procedure GuiYeuCauHuyAtServer()
	NoiDung = "Sales yêu cầu hủy đơn đã cọc " + TrimAll(Object.Number) + ". Lý do: " + String(Object.LyDoHuy);
	ThongBaoServer.GuiChoVai(Enums.VaiTro.Sep, Enums.LoaiThongBao.YeuCauHuy, NoiDung, Object.Ref);
EndProcedure

&AtClient
Procedure HoanTatTay(Command)
	HoanTatTayAtServer();
	Read();
EndProcedure

&AtServer
Procedure HoanTatTayAtServer()
	DungChungServer.HoanTatDon(Object.Ref);
EndProcedure
