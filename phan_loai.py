def xep_hang(diem):
    if diem >= 100:
        return "Kim cương"
    elif diem >= 50:
        return "Vàng"
    elif diem >= 25:
        return "Bạc"
    elif diem >= 10:
        return "Đồng"
    else:
        return "Thường"