def tinh_diem(tong_tien):
    return tong_tien // 100000
#Nếu khách hàng quay lại mua sản phẩm
def cong_diem(diem_cu, tong_tien):
    diem_moi = tong_tien // 100000
    tong_diem = diem_cu + diem_moi
    return tong_diem