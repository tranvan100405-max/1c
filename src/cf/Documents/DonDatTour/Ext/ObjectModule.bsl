#If Server Or ThickClientOrdinaryApplication Or ExternalConnection Then

Function KiemTraChuyenTrangThaiHopLe(TrangThaiCu, TrangThaiMoi)
	If TrangThaiCu = TrangThaiMoi Then
		Return True;
	EndIf;
	// HoanTat, DaHuy, HetHan là trạng thái cuối
	If TrangThaiCu = Enums.TrangThaiDon.HoanTat
		Or TrangThaiCu = Enums.TrangThaiDon.DaHuy
		Or TrangThaiCu = Enums.TrangThaiDon.HetHan Then
		Return False;
	EndIf;

	If TrangThaiCu = Enums.TrangThaiDon.Nhap Then
		Return TrangThaiMoi = Enums.TrangThaiDon.GiuCho
			Or TrangThaiMoi = Enums.TrangThaiDon.DaHuy;
	ElsIf TrangThaiCu = Enums.TrangThaiDon.GiuCho Then
		Return TrangThaiMoi = Enums.TrangThaiDon.DaCoc
			Or TrangThaiMoi = Enums.TrangThaiDon.DaHuy
			Or TrangThaiMoi = Enums.TrangThaiDon.HetHan;
	ElsIf TrangThaiCu = Enums.TrangThaiDon.DaCoc Then
		Return TrangThaiMoi = Enums.TrangThaiDon.DaThuDu
			Or TrangThaiMoi = Enums.TrangThaiDon.DaHuy;
	ElsIf TrangThaiCu = Enums.TrangThaiDon.DaThuDu Then
		Return TrangThaiMoi = Enums.TrangThaiDon.HoanTat
			Or TrangThaiMoi = Enums.TrangThaiDon.DaHuy;
	EndIf;
	Return False;
EndFunction

Procedure BeforeWrite(Cancel, WriteMode, PostingMode)
	If DataExchange.Load Then
		Return;
	EndIf;

	// Khởi tạo giá trị mặc định cho đơn mới
	If Not ValueIsFilled(TrangThai) Then
		TrangThai = Enums.TrangThaiDon.Nhap;
	EndIf;
	If Not ValueIsFilled(TrangThaiDuyetGia) Then
		TrangThaiDuyetGia = Enums.TrangThaiDuyetGia.KhongCan;
	EndIf;
	If Not ValueIsFilled(Sales) Then
		Sales = SessionParameters.NguoiDungHienTai;
	EndIf;

	DuLieuCu = Undefined;
	If Not IsNew() Then
		DuLieuCu = DungChungServer.LayDuLieuDonCu(Ref);
	EndIf;

	// 1. Kiểm tra khóa trường cốt lõi, chặn hủy ghi sổ và xóa sau khi rời trạng thái Nhap
	If DuLieuCu <> Undefined And DuLieuCu.TrangThai <> Enums.TrangThaiDon.Nhap Then
		If DeletionMark Or WriteMode = DocumentWriteMode.UndoPosting Then
			DungChungServer.BaoLoi("Không được hủy ghi sổ hoặc xóa đơn sau khi đã giữ chỗ.", "", ThisObject);
			Cancel = True;
			Return;
		EndIf;

		If Dot <> DuLieuCu.Dot
			Or KhachHang <> DuLieuCu.KhachHang
			Or Sales <> DuLieuCu.Sales
			Or SoKhach <> DuLieuCu.SoKhach
			Or GiaChot <> DuLieuCu.GiaChot
			Or HanCocGio <> DuLieuCu.HanCocGio
			Or HanGiu <> DuLieuCu.HanGiu
			Or GiaDuocDuyet <> DuLieuCu.GiaDuocDuyet Then
			DungChungServer.BaoLoi("Không được sửa thông tin chính của đơn sau khi đã giữ chỗ.", "", ThisObject);
			Cancel = True;
			Return;
		EndIf;

		// Khóa cứng PhiPhat và LyDoHuy khi đơn đã ở trạng thái cuối (tránh sửa công nợ sau hủy)
		LaTrangThaiCuoi = (DuLieuCu.TrangThai = Enums.TrangThaiDon.DaHuy
			Or DuLieuCu.TrangThai = Enums.TrangThaiDon.HetHan
			Or DuLieuCu.TrangThai = Enums.TrangThaiDon.HoanTat);
		If LaTrangThaiCuoi And (PhiPhat <> DuLieuCu.PhiPhat Or LyDoHuy <> DuLieuCu.LyDoHuy) Then
			DungChungServer.BaoLoi("Không được sửa phí phạt hoặc lý do hủy sau khi đơn đã kết thúc.", "PhiPhat", ThisObject);
			Cancel = True;
			Return;
		EndIf;
	EndIf;

	// Chặn Sales tự ý nhập/sửa PhiPhat ở bất kỳ trạng thái nào (chỉ Sếp)
	PhiPhatCu = ?(DuLieuCu = Undefined, 0, DuLieuCu.PhiPhat);
	If PhiPhat <> PhiPhatCu And Not DungChungServer.LaSep() Then
		DungChungServer.BaoLoi("Chỉ Sếp được nhập hoặc sửa phí phạt hủy.", "PhiPhat", ThisObject);
		Cancel = True;
		Return;
	EndIf;

	If DeletionMark Or WriteMode = DocumentWriteMode.UndoPosting Then
		Return;
	EndIf;

	// Quy tắc ghi sổ theo trạng thái (Mục 5.2)
	If TrangThai = Enums.TrangThaiDon.Nhap And WriteMode = DocumentWriteMode.Posting Then
		DungChungServer.BaoLoi("Đơn ở trạng thái Nháp chỉ được lưu, không được ghi sổ.", "TrangThai", ThisObject);
		Cancel = True;
		Return;
	EndIf;
	If TrangThai <> Enums.TrangThaiDon.Nhap And WriteMode = DocumentWriteMode.Write Then
		DungChungServer.BaoLoi("Đơn từ trạng thái Giữ chỗ trở đi phải được ghi sổ.", "TrangThai", ThisObject);
		Cancel = True;
		Return;
	EndIf;

	// 2. Kiểm tra máy trạng thái (Bảng 5.2)
	TrangThaiCu = ?(DuLieuCu = Undefined, Enums.TrangThaiDon.Nhap, DuLieuCu.TrangThai);
	If TrangThai <> TrangThaiCu Then
		If Not KiemTraChuyenTrangThaiHopLe(TrangThaiCu, TrangThai) Then
			DungChungServer.BaoLoi("Không được chuyển trạng thái đơn theo cách này.", "TrangThai", ThisObject);
			Cancel = True;
			Return;
		EndIf;

		// Kiểm tra quyền theo từng nhánh chuyển trạng thái
		If TrangThai = Enums.TrangThaiDon.DaHuy Then
			// Chốt chặn 4: đơn đã cọc chỉ Sếp hủy được
			If (TrangThaiCu = Enums.TrangThaiDon.DaCoc Or TrangThaiCu = Enums.TrangThaiDon.DaThuDu)
				And Not DungChungServer.LaSep() Then
				DungChungServer.BaoLoi("Đơn đã cọc: gửi yêu cầu hủy cho Sếp.", "TrangThai", ThisObject);
				Cancel = True;
				Return;
			EndIf;
			If Not ValueIsFilled(LyDoHuy) Or LyDoHuy.Loai <> Enums.LoaiLyDo.Huy Then
				DungChungServer.BaoLoi("Bắt buộc chọn lý do hủy (loại Hủy đơn).", "LyDoHuy", ThisObject);
				Cancel = True;
				Return;
			EndIf;
			If PhiPhat < 0 Then
				DungChungServer.BaoLoi("Phí phạt không được nhỏ hơn 0.", "PhiPhat", ThisObject);
				Cancel = True;
				Return;
			EndIf;
		ElsIf TrangThai = Enums.TrangThaiDon.DaCoc Or TrangThai = Enums.TrangThaiDon.DaThuDu Then
			If Not AdditionalProperties.Property("TuPhieuThuChi") Then
				DungChungServer.BaoLoi("Không được chuyển trạng thái đơn theo cách này.", "TrangThai", ThisObject);
				Cancel = True;
				Return;
			EndIf;
		ElsIf TrangThai = Enums.TrangThaiDon.HetHan Then
			If Not AdditionalProperties.Property("TuTacVuNgam") Then
				DungChungServer.BaoLoi("Không được chuyển trạng thái đơn theo cách này.", "TrangThai", ThisObject);
				Cancel = True;
				Return;
			EndIf;
		ElsIf TrangThai = Enums.TrangThaiDon.HoanTat Then
			If Not (DungChungServer.CoVai(Enums.VaiTro.Sep) Or DungChungServer.CoVai(Enums.VaiTro.DieuHanh)) Then
				DungChungServer.BaoLoi("Chỉ Sếp hoặc Điều hành được hoàn tất đơn.", "TrangThai", ThisObject);
				Cancel = True;
				Return;
			EndIf;
		EndIf;
	EndIf;

	// 3. Kiểm tra quyền duyệt giá (chỉ Sếp được duyệt, từ chối hoặc thay đổi GiaDuocDuyet / NguoiDuyet)
	DuyetCu = ?(DuLieuCu = Undefined, Enums.TrangThaiDuyetGia.KhongCan, DuLieuCu.TrangThaiDuyetGia);
	GiaDuyetCu = ?(DuLieuCu = Undefined, 0, DuLieuCu.GiaDuocDuyet);
	NguoiDuyetCu = ?(DuLieuCu = Undefined, Catalogs.NguoiDung.EmptyRef(), DuLieuCu.NguoiDuyet);

	// Nếu đơn còn Nhap mà đổi sang đợt khác -> reset trạng thái duyệt giá
	If TrangThaiCu = Enums.TrangThaiDon.Nhap And DuLieuCu <> Undefined And Dot <> DuLieuCu.Dot Then
		TrangThaiDuyetGia = Enums.TrangThaiDuyetGia.KhongCan;
		GiaDuocDuyet = 0;
		NguoiDuyet = Catalogs.NguoiDung.EmptyRef();
	ElsIf Not DungChungServer.LaSep() Then
		DoiTrangThaiDuyet = (TrangThaiDuyetGia <> DuyetCu
			And (TrangThaiDuyetGia = Enums.TrangThaiDuyetGia.DaDuyet
				Or TrangThaiDuyetGia = Enums.TrangThaiDuyetGia.TuChoi));
		If DoiTrangThaiDuyet Or GiaDuocDuyet <> GiaDuyetCu Or NguoiDuyet <> NguoiDuyetCu Then
			DungChungServer.BaoLoi("Chỉ Sếp được duyệt giá.", "GiaDuocDuyet", ThisObject);
			Cancel = True;
			Return;
		EndIf;
	EndIf;

	// 4. Luôn tính lại tổng tiền ở Server
	TongTien = SoKhach * GiaChot;

	// 5. Kiểm tra các chốt chặn khi chuyển vào GiuCho (từ Nhap)
	If TrangThai = Enums.TrangThaiDon.GiuCho And TrangThaiCu = Enums.TrangThaiDon.Nhap Then
		// Đợt phải đã ghi sổ, chưa khởi hành và tour phải đang bán
		If Not ValueIsFilled(Dot) Or Not Dot.Posted Or Dot.NgayDi < BegOfDay(CurrentSessionDate()) Then
			DungChungServer.BaoLoi("Chỉ được giữ chỗ cho đợt đã mở và chưa khởi hành.", "Dot", ThisObject);
			Cancel = True;
			Return;
		EndIf;
		If Dot.TourMau.TrangThaiTour <> Enums.TrangThaiTour.DangBan Then
			DungChungServer.BaoLoi("Tour chưa mở bán hoặc đã ngừng bán, không được giữ chỗ.", "Dot", ThisObject);
			Cancel = True;
			Return;
		EndIf;

		// Chốt chặn 2: Số khách & giá chốt > 0, kiểm tra giá sàn & duyệt giá
		If SoKhach <= 0 Or GiaChot <= 0 Then
			DungChungServer.BaoLoi("Số khách và giá chốt phải lớn hơn 0.", "GiaChot", ThisObject);
			Cancel = True;
			Return;
		EndIf;

		ThongTinGia = TinhGiaServer.GiaBanHieuLuc(Dot.TourMau, CurrentSessionDate());
		If Not ThongTinGia.CoGia Then
			DungChungServer.BaoLoi("Tour chưa được thiết lập giá bán hiệu lực.", "Dot", ThisObject);
			Cancel = True;
			Return;
		EndIf;

		If TinhGiaServer.LaDuoiSan(GiaChot, ThongTinGia.GiaSanSales) Then
			If Not (TrangThaiDuyetGia = Enums.TrangThaiDuyetGia.DaDuyet And GiaChot >= GiaDuocDuyet) Then
				DungChungServer.BaoLoi("Giá dưới giá sàn Sales, cần Sếp duyệt trước khi giữ chỗ.", "GiaChot", ThisObject);
				Cancel = True;
				Return;
			EndIf;
		EndIf;

		// Giới hạn giữ chỗ mỗi Sales (khóa độc quyền theo Sales để chống race condition)
		GioiHan = Constants.GioiHanGiuCho.Get();
		If GioiHan > 0 Then
			KhoaSales = New DataLock;
			MucKhoaSales = KhoaSales.Add("Catalog.NguoiDung");
			MucKhoaSales.Mode = DataLockMode.Exclusive;
			MucKhoaSales.SetValue("Ref", Sales);
			KhoaSales.Lock();

			DangGiu = QuyChoServer.TongChoDangGiuCuaSales(Sales, Ref);
			If DangGiu + SoKhach > GioiHan Then
				DungChungServer.BaoLoi("Bạn đang giữ quá số chỗ cho phép cùng lúc.", "SoKhach", ThisObject);
				Cancel = True;
				Return;
			EndIf;
		EndIf;

		// Chốt chặn 3: Hạn cọc
		If HanCocGio = 0 Then
			HanCocGio = Constants.HanCocMacDinh.Get();
		EndIf;
		HanToiThieu = Constants.HanCocToiThieu.Get();
		HanToiDa = Constants.HanCocToiDa.Get();
		If HanCocGio < HanToiThieu Or HanCocGio > HanToiDa Then
			DungChungServer.BaoLoi("Hạn cọc ngoài giới hạn công ty cho phép.", "HanCocGio", ThisObject);
			Cancel = True;
			Return;
		EndIf;

		HanGiuMoi = CurrentSessionDate() + HanCocGio * 3600;
		CuoiNgayDi = EndOfDay(Dot.NgayDi);
		If HanGiuMoi > CuoiNgayDi Then
			HanGiuMoi = CuoiNgayDi;
		EndIf;
		HanGiu = HanGiuMoi;

		AdditionalProperties.Insert("VuaGiuCho", True);
	EndIf;

	// Lưu cờ cho OnWrite gửi thông báo
	If TrangThaiDuyetGia <> DuyetCu Then
		If TrangThaiDuyetGia = Enums.TrangThaiDuyetGia.ChoDuyet Then
			AdditionalProperties.Insert("GuiYeuCauDuyetGia", True);
		ElsIf TrangThaiDuyetGia = Enums.TrangThaiDuyetGia.DaDuyet
			Or TrangThaiDuyetGia = Enums.TrangThaiDuyetGia.TuChoi Then
			AdditionalProperties.Insert("GuiKetQuaDuyetGia", True);
		EndIf;
	EndIf;

	If (TrangThaiCu = Enums.TrangThaiDon.GiuCho
			Or TrangThaiCu = Enums.TrangThaiDon.DaCoc
			Or TrangThaiCu = Enums.TrangThaiDon.DaThuDu)
		And (TrangThai = Enums.TrangThaiDon.DaHuy Or TrangThai = Enums.TrangThaiDon.HetHan) Then
		AdditionalProperties.Insert("KiemTraBaoChoTrong", True);
	EndIf;
EndProcedure

Procedure Posting(Cancel, PostingMode)
	If DataExchange.Load Then
		Return;
	EndIf;

	RegisterRecords.QuyCho.Write = True;
	RegisterRecords.CongNoKhach.Write = True;

	// Ghi thanh ghi QuyCho theo bảng 5.3
	If TrangThai = Enums.TrangThaiDon.GiuCho Then
		DongCho = RegisterRecords.QuyCho.Add();
		DongCho.RecordType = AccumulationRecordType.Receipt;
		DongCho.Period = Date;
		DongCho.Dot = Dot;
		DongCho.TrangThaiCho = Enums.TrangThaiCho.ChoCoc;
		DongCho.SoCho = SoKhach;
	ElsIf TrangThai = Enums.TrangThaiDon.DaCoc
		Or TrangThai = Enums.TrangThaiDon.DaThuDu
		Or TrangThai = Enums.TrangThaiDon.HoanTat Then
		DongCho = RegisterRecords.QuyCho.Add();
		DongCho.RecordType = AccumulationRecordType.Receipt;
		DongCho.Period = Date;
		DongCho.Dot = Dot;
		DongCho.TrangThaiCho = Enums.TrangThaiCho.DaCoc;
		DongCho.SoCho = SoKhach;
	EndIf;

	// Ghi thanh ghi CongNoKhach (PhaiThu) theo bảng 5.3
	If TrangThai = Enums.TrangThaiDon.DaCoc
		Or TrangThai = Enums.TrangThaiDon.DaThuDu
		Or TrangThai = Enums.TrangThaiDon.HoanTat Then
		DongNo = RegisterRecords.CongNoKhach.Add();
		DongNo.RecordType = AccumulationRecordType.Receipt;
		DongNo.Period = Date;
		DongNo.DonDat = Ref;
		DongNo.PhaiThu = TongTien;
		DongNo.DaThu = 0;
	ElsIf TrangThai = Enums.TrangThaiDon.DaHuy And PhiPhat > 0 Then
		DongNo = RegisterRecords.CongNoKhach.Add();
		DongNo.RecordType = AccumulationRecordType.Receipt;
		DongNo.Period = Date;
		DongNo.DonDat = Ref;
		DongNo.PhaiThu = PhiPhat;
		DongNo.DaThu = 0;
	EndIf;

	// Chốt chặn 1: Không bán vượt chỗ (DataLock Exclusive trên QuyCho theo Dot)
	If TrangThai = Enums.TrangThaiDon.GiuCho
		Or TrangThai = Enums.TrangThaiDon.DaCoc
		Or TrangThai = Enums.TrangThaiDon.DaThuDu
		Or TrangThai = Enums.TrangThaiDon.HoanTat Then

		Khoa = New DataLock;
		MucKhoa = Khoa.Add("AccumulationRegister.QuyCho");
		MucKhoa.Mode = DataLockMode.Exclusive;
		MucKhoa.SetValue("Dot", Dot);
		Khoa.Lock();

		// Ghi các dòng của chính đơn này trước
		RegisterRecords.QuyCho.Write();

		// Truy vấn tổng số dư hiện tại (không truyền tham số thời điểm vào Balance())
		Query = New Query;
		Query.Text =
			"SELECT
			|	SUM(QuyChoBalance.SoChoBalance) AS TongDangChiem
			|FROM
			|	AccumulationRegister.QuyCho.Balance(, Dot = &Dot) AS QuyChoBalance";
		Query.SetParameter("Dot", Dot);
		KetQua = Query.Execute();
		TongDangChiem = 0;
		If Not KetQua.IsEmpty() Then
			Selection = KetQua.Select();
			Selection.Next();
			If Selection.TongDangChiem <> Null Then
				TongDangChiem = Selection.TongDangChiem;
			EndIf;
		EndIf;

		ChoTrong = Dot.TongSoCho - TongDangChiem;
		If ChoTrong < 0 Then
			DungChungServer.BaoLoi("Đợt này không còn đủ chỗ.", "SoKhach", ThisObject);
			Cancel = True;
			Return;
		EndIf;
	EndIf;
EndProcedure

Procedure OnWrite(Cancel)
	If DataExchange.Load Then
		Return;
	EndIf;

	If AdditionalProperties.Property("VuaGiuCho") Then
		ThongBaoServer.XoaDangKyCho(Sales, Dot);
	EndIf;

	If AdditionalProperties.Property("GuiYeuCauDuyetGia") Then
		ThongBaoServer.GuiChoVai(
			Enums.VaiTro.Sep,
			Enums.LoaiThongBao.YeuCauDuyetGia,
			"Có đơn giá dưới sàn cần duyệt.",
			Ref
		);
	EndIf;

	If AdditionalProperties.Property("GuiKetQuaDuyetGia") Then
		If TrangThaiDuyetGia = Enums.TrangThaiDuyetGia.DaDuyet Then
			NoiDungKQ = "Đơn " + TrimAll(Number) + " đã được Sếp duyệt giá.";
		Else
			NoiDungKQ = "Đơn " + TrimAll(Number) + " bị Sếp từ chối duyệt giá.";
		EndIf;
		ThongBaoServer.GuiChoNguoi(
			Sales,
			Enums.LoaiThongBao.KetQuaDuyetGia,
			NoiDungKQ,
			Ref
		);
	EndIf;

	If AdditionalProperties.Property("KiemTraBaoChoTrong") Then
		ThongBaoServer.ThongBaoCoChoTrong(Dot);
	EndIf;
EndProcedure

Procedure UndoPosting(Cancel)
	If DataExchange.Load Then
		Return;
	EndIf;
	If TrangThai <> Enums.TrangThaiDon.Nhap Then
		DungChungServer.BaoLoi("Không được hủy ghi sổ đơn sau khi đã giữ chỗ.", "", ThisObject);
		Cancel = True;
	EndIf;
EndProcedure

#EndIf
