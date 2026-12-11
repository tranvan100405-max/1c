#If Server Or ThickClientOrdinaryApplication Or ExternalConnection Then

Procedure BeforeWrite(Cancel, WriteMode, PostingMode)
	If DataExchange.Load Then
		Return;
	EndIf;

	// Chặn đánh dấu xóa hoặc hủy ghi sổ đợt đã có đơn đặt tour tham chiếu
	If Not IsNew() And (DeletionMark Or WriteMode = DocumentWriteMode.UndoPosting) Then
		If DungChungServer.DotDaCoDonThamChieu(Ref) Then
			DungChungServer.BaoLoi("Không được hủy ghi sổ hoặc xóa đợt đã có đơn đặt tour tham chiếu.", "", ThisObject);
			Cancel = True;
			Return;
		EndIf;
	EndIf;

	If WriteMode = DocumentWriteMode.UndoPosting Or DeletionMark Then
		Return;
	EndIf;

	If TongSoCho <= 0 Then
		DungChungServer.BaoLoi("Tổng số chỗ phải lớn hơn 0.", "TongSoCho", ThisObject);
		Cancel = True;
		Return;
	EndIf;

	// Chặn mở đợt mới (hoặc đổi sang tour) chưa mở bán / đã ngừng bán
	If ValueIsFilled(TourMau) And (IsNew() Or TourMau <> Ref.TourMau) Then
		If TourMau.TrangThaiTour <> Enums.TrangThaiTour.DangBan Then
			DungChungServer.BaoLoi("Chỉ được mở đợt cho tour đang bán.", "TourMau", ThisObject);
			Cancel = True;
			Return;
		EndIf;
	EndIf;

	// Chặn giảm TongSoCho nhỏ hơn chỗ đang chiếm (có khóa độc quyền) và khóa TourMau/NgayDi khi đã có đơn
	If Not IsNew() Then
		If DungChungServer.DotDaCoDonThamChieu(Ref)
			And (TourMau <> Ref.TourMau Or NgayDi <> Ref.NgayDi) Then
			DungChungServer.BaoLoi("Không được đổi Tour mẫu hoặc Ngày đi của đợt đã có đơn đặt tour.", "TourMau", ThisObject);
			Cancel = True;
			Return;
		EndIf;

		Khoa = New DataLock;
		MucKhoa = Khoa.Add("AccumulationRegister.QuyCho");
		MucKhoa.Mode = DataLockMode.Exclusive;
		MucKhoa.SetValue("Dot", Ref);
		Khoa.Lock();

		ThongTin = QuyChoServer.ThongTinCho(Ref);
		DangChiem = ThongTin.ChoCoc + ThongTin.DaCoc;
		If TongSoCho < DangChiem Then
			DungChungServer.BaoLoi("Tổng số chỗ không được nhỏ hơn số chỗ đã giữ và đã cọc.", "TongSoCho", ThisObject);
			Cancel = True;
			Return;
		EndIf;
	EndIf;
EndProcedure

Procedure UndoPosting(Cancel)
	If DataExchange.Load Then
		Return;
	EndIf;
	If DungChungServer.DotDaCoDonThamChieu(Ref) Then
		DungChungServer.BaoLoi("Không được hủy ghi sổ đợt đã có đơn đặt tour tham chiếu.", "", ThisObject);
		Cancel = True;
	EndIf;
EndProcedure

#EndIf
