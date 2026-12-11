#If Server Or ThickClientOrdinaryApplication Or ExternalConnection Then

Procedure BeforeWrite(Cancel, WriteMode, PostingMode)
	If DataExchange.Load Then
		Return;
	EndIf;

	// Chặn sửa, xóa và hủy ghi sổ phiếu đã ghi sổ
	If Not IsNew() Then
		DuLieuCu = DungChungServer.LayDuLieuPhieuCu(Ref);
		If DuLieuCu <> Undefined And DuLieuCu.Posted Then
			If DeletionMark Or WriteMode = DocumentWriteMode.UndoPosting Then
				DungChungServer.BaoLoi("Không được xóa hoặc hủy ghi sổ phiếu thu chi đã ghi sổ.", "", ThisObject);
				Cancel = True;
				Return;
			EndIf;
			If DonDat <> DuLieuCu.DonDat
				Or LoaiPhieu <> DuLieuCu.LoaiPhieu
				Or SoTien <> DuLieuCu.SoTien Then
				DungChungServer.BaoLoi("Không được sửa đơn, loại phiếu hoặc số tiền của phiếu thu chi đã ghi sổ.", "", ThisObject);
				Cancel = True;
				Return;
			EndIf;
		EndIf;
	EndIf;

	If DeletionMark Or WriteMode = DocumentWriteMode.UndoPosting Then
		Return;
	EndIf;

	If SoTien <= 0 Then
		DungChungServer.BaoLoi("Số tiền phải lớn hơn 0.", "SoTien", ThisObject);
		Cancel = True;
		Return;
	EndIf;
EndProcedure

Procedure Posting(Cancel, PostingMode)
	If DataExchange.Load Then
		Return;
	EndIf;

	// Khóa độc quyền DonDatTour và CongNoKhach để tránh xung đột đồng thời
	Khoa = New DataLock;
	MucKhoaDon = Khoa.Add("Document.DonDatTour");
	MucKhoaDon.Mode = DataLockMode.Exclusive;
	MucKhoaDon.SetValue("Ref", DonDat);
	MucKhoaNo = Khoa.Add("AccumulationRegister.CongNoKhach");
	MucKhoaNo.Mode = DataLockMode.Exclusive;
	MucKhoaNo.SetValue("DonDat", DonDat);
	Khoa.Lock();

	DuLieuDon = DungChungServer.LayDuLieuDonCu(DonDat);
	If DuLieuDon = Undefined Then
		DungChungServer.BaoLoi("Không tìm thấy đơn đặt tour.", "DonDat", ThisObject);
		Cancel = True;
		Return;
	EndIf;

	CongNo = DungChungServer.SoDuCongNoDon(DonDat);

	// Kiểm tra điều kiện theo loại phiếu (Bảng 5.7)
	If LoaiPhieu = Enums.LoaiPhieu.Coc Then
		If DuLieuDon.TrangThai <> Enums.TrangThaiDon.GiuCho Then
			DungChungServer.BaoLoi("Chỉ thu cọc cho đơn đang giữ chỗ.", "DonDat", ThisObject);
			Cancel = True;
			Return;
		EndIf;
	ElsIf LoaiPhieu = Enums.LoaiPhieu.ThanhToan Then
		If DuLieuDon.TrangThai <> Enums.TrangThaiDon.DaCoc
			And DuLieuDon.TrangThai <> Enums.TrangThaiDon.DaThuDu Then
			DungChungServer.BaoLoi("Chỉ thu thanh toán cho đơn đã cọc.", "DonDat", ThisObject);
			Cancel = True;
			Return;
		EndIf;
		If SoTien > CongNo.ConNo Then
			DungChungServer.BaoLoi("Số tiền thanh toán vượt quá công nợ còn lại của đơn.", "SoTien", ThisObject);
			Cancel = True;
			Return;
		EndIf;
	ElsIf LoaiPhieu = Enums.LoaiPhieu.Hoan Then
		If DuLieuDon.TrangThai <> Enums.TrangThaiDon.DaHuy Then
			DungChungServer.BaoLoi("Chỉ hoàn tiền cho đơn đã hủy.", "DonDat", ThisObject);
			Cancel = True;
			Return;
		EndIf;
		SoDuDuocHoan = CongNo.DaThu - CongNo.PhaiThu;
		If SoTien > SoDuDuocHoan Then
			DungChungServer.BaoLoi("Số tiền hoàn vượt quá số tiền được phép hoàn của đơn.", "SoTien", ThisObject);
			Cancel = True;
			Return;
		EndIf;
	EndIf;

	// Ghi thanh ghi CongNoKhach: Coc/ThanhToan -> Receipt; Hoan -> Expense số dương vào DaThu
	RegisterRecords.CongNoKhach.Write = True;
	DongNo = RegisterRecords.CongNoKhach.Add();
	DongNo.Period = Date;
	DongNo.DonDat = DonDat;
	DongNo.PhaiThu = 0;
	DongNo.DaThu = SoTien;
	If LoaiPhieu = Enums.LoaiPhieu.Hoan Then
		DongNo.RecordType = AccumulationRecordType.Expense;
	Else
		DongNo.RecordType = AccumulationRecordType.Receipt;
	EndIf;

	// Ghi thanh ghi trước khi cập nhật trạng thái đơn
	RegisterRecords.CongNoKhach.Write();

	// Cập nhật trạng thái đơn tự động qua hàm đặc quyền (GiuCho -> DaCoc -> DaThuDu)
	If LoaiPhieu = Enums.LoaiPhieu.Coc Or LoaiPhieu = Enums.LoaiPhieu.ThanhToan Then
		DungChungServer.CapNhatTrangThaiDonTuPhieuThuChi(DonDat, LoaiPhieu);
	EndIf;
EndProcedure

Procedure UndoPosting(Cancel)
	If DataExchange.Load Then
		Return;
	EndIf;
	DungChungServer.BaoLoi("Không được hủy ghi sổ phiếu thu chi đã ghi sổ.", "", ThisObject);
	Cancel = True;
EndProcedure

#EndIf
