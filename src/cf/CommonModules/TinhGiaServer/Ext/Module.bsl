// Lấy giá bán hiệu lực và tính hoa hồng tạm tính (dùng chung GĐ 1 và GĐ 2)

Function GiaBanHieuLuc(TourMauRef, Ngay = Undefined) Export
	KetQua = New Structure("CoGia, GiaSanSales, GiaNiemYet, PhanTramThuong", False, 0, 0, 0);
	If Not ValueIsFilled(TourMauRef) Then
		Return KetQua;
	EndIf;
	If Ngay = Undefined Then
		Ngay = EndOfDay(CurrentSessionDate());
	Else
		Ngay = EndOfDay(Ngay);
	EndIf;

	Query = New Query;
	Query.Text =
		"SELECT
		|	GiaBanSliceLast.GiaSanSales AS GiaSanSales,
		|	GiaBanSliceLast.GiaNiemYet AS GiaNiemYet,
		|	GiaBanSliceLast.PhanTramThuong AS PhanTramThuong
		|FROM
		|	InformationRegister.GiaBan.SliceLast(&Ngay, TourMau = &TourMau) AS GiaBanSliceLast";
	Query.SetParameter("Ngay", Ngay);
	Query.SetParameter("TourMau", TourMauRef);

	Result = Query.Execute();
	If Not Result.IsEmpty() Then
		Selection = Result.Select();
		Selection.Next();
		KetQua.CoGia = True;
		KetQua.GiaSanSales = Selection.GiaSanSales;
		KetQua.GiaNiemYet = Selection.GiaNiemYet;
		KetQua.PhanTramThuong = Selection.PhanTramThuong;
	EndIf;
	Return KetQua;
EndFunction

Function LaDuoiSan(GiaChot, GiaSanSales) Export
	Return GiaChot < GiaSanSales;
EndFunction

Function TinhHoaHong(GiaChot, GiaSanSales, SoKhach, PhanTramThuong) Export
	// Công thức thống nhất cho cả form đơn và nghiệm thu đợt (GĐ 2)
	If GiaChot <= GiaSanSales Or SoKhach <= 0 Or PhanTramThuong <= 0 Then
		Return 0;
	EndIf;
	Return Round((GiaChot - GiaSanSales) * SoKhach * (PhanTramThuong / 100), 0);
EndFunction
