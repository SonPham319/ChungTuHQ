import argparse
import os
import sys
from datetime import datetime, timedelta

# Configure UTF-8 for console output
try:
    sys.stdout.reconfigure(encoding='utf-8')
except AttributeError:
    pass

from services import (
    analyze_export_shipment,
    generate_export_documents,
    analyze_import_tokhai,
    generate_import_documents,
    extract_plhd_from_folder,
    analyze_congvan_file,
    split_congvan_documents,
)


def process_shipment(
    do_path,
    bk_path,
    date_str,
    output_dir,
    template_path=None,
    bk_template_path=None,
    inv_path=None,
    pl_path=None,
):
    if not os.path.exists(do_path):
        raise FileNotFoundError(f"Delivery order file not found: {do_path}")
    if not os.path.exists(bk_path):
        raise FileNotFoundError(f"Booking/AWB file not found: {bk_path}")

    print("\n==========================================")
    print("Đang xử lý lô hàng xuất khẩu:")
    print(f"  DO File     : {os.path.basename(do_path)}")
    print(f"  Booking/AWB : {os.path.basename(bk_path)}")
    if inv_path:
        print(f"  Invoice     : {os.path.basename(inv_path)}")
    if pl_path:
        print(f"  Packing List: {os.path.basename(pl_path)}")
    print(f"  Ngày        : {date_str}")
    print(f"  Thư mục xuất: {output_dir}")
    print("==========================================")

    analysis = analyze_export_shipment(do_path, bk_path, inv_path=inv_path, pl_path=pl_path)
    do_info = analysis['delivery_info']
    booking_info = analysis['booking_info']
    val = analysis['val_report']

    print(f"-> DO Code: {do_info['do_code']}, Consignee: {do_info['consignee']}")
    print(f"-> Số kiện: {do_info['package_str']}, GW: {do_info['total_gw']} kg, PCS: {do_info['total_pcs']}")
    print(f"-> Số dòng hàng sau khi gộp: {len(do_info['grouped_items'])} (Đã gộp {do_info['duplicates_count']} dòng trùng)")
    print(f"-> Hãng vận chuyển: {booking_info['carrier']}, Số BK: {booking_info['bk_no']}")
    print(f"-> Số PTVC: {booking_info['flight']}, Chuyến bay/Ngày: {booking_info['flight_date']}, Kho/Terminal: {booking_info['warehouse']}")

    print(f"-> Tình trạng kiểm tra chất lượng: {val['status']}")
    for w in val['warnings']:
        print(f"   [CẢNH BÁO] {w}")
    for iss in val['issues']:
        print(f"   [LỖI] {iss}")

    res = generate_export_documents(
        do_info,
        booking_info,
        date_str,
        output_dir,
        invoice_info=analysis['invoice_info'],
        pl_info=analysis['pl_info'],
        bk_template_path=bk_template_path,
        mau25_template_path=template_path,
    )

    print(f"-> Xuất thành công: {res['bk']}")
    print(f"-> Xuất thành công: {res['mau25']}")
    print(f"-> Xuất thành công: {res['maxuat']}")
    if res['cv']:
        print(f"-> Xuất thành công: {res['cv']} (Lô hàng có từ 2 số TK nhập khác nhau)")
    if res['ahk']:
        print(f"-> Xuất thành công: {res['ahk']}")
    return res['bk'], res['mau25'], res['cv']


def process_import(tokhai_path, plhd_num, date_str, output_dir):
    if not os.path.exists(tokhai_path):
        raise FileNotFoundError(f"Customs declaration file not found: {tokhai_path}")

    tokhai_info = analyze_import_tokhai(tokhai_path)
    if not plhd_num:
        plhd_num = extract_plhd_from_folder(os.path.basename(os.path.dirname(os.path.abspath(tokhai_path)))) or "100"

    res = generate_import_documents(tokhai_info, plhd_num, date_str, output_dir)
    print(f"-> Xuất thành công: {res['cv']}")
    print(f"-> Xuất thành công: {res['nhapkho']}")
    return res['cv'], res['nhapkho']


def process_congvan(pdf_path, output_dir, skip_blank=True):
    if not os.path.exists(pdf_path):
        raise FileNotFoundError(f"CongVan PDF file not found: {pdf_path}")

    analysis = analyze_congvan_file(pdf_path, skip_blank=skip_blank)
    print(f"-> Tổng số trang: {analysis['total_pages']} | Trang trắng bỏ qua: {analysis['blank_pages']}")
    created = split_congvan_documents(pdf_path, analysis['documents'], output_dir)
    for p in created:
        print(f"-> Đã cắt thành công: {p}")
    return created


def main():
    parser = argparse.ArgumentParser(description="Tự động trích xuất chứng từ Xuất / Nhập Khẩu & Cắt PDF Công Văn")
    parser.add_argument("--do", help="Đường dẫn tệp Delivery Order (.xlsx)")
    parser.add_argument("--bk", help="Đường dẫn tệp Booking Confirmation hoặc AWB (.pdf / .xlsx)")
    parser.add_argument("--inv", default=None, help="Đường dẫn tệp Invoice (.pdf)")
    parser.add_argument("--pl", default=None, help="Đường dẫn tệp Packing List (.pdf)")
    parser.add_argument("--tokhai", default=None, help="Đường dẫn tệp Tờ khai HQ (.xls) cho luồng Nhập Khẩu")
    parser.add_argument("--plhd", default=None, help="Số PLHĐ cho NhapKho.xlsx")
    parser.add_argument("--congvan", default=None, help="Đường dẫn tệp PDF Công văn (CongVan.pdf) cần cắt")
    parser.add_argument(
        "--date",
        default=None,
        help="Ngày làm chứng từ (DD/MM/YYYY). Mặc định: ngày mai (Xuất) / hôm nay (Nhập)",
    )
    parser.add_argument("--out", default="output", help="Thư mục xuất kết quả")
    parser.add_argument("--template", default=None, help="Đường dẫn mẫu 25 NQ template tùy chỉnh")
    parser.add_argument("--bk-template", default=None, help="Đường dẫn BK template tùy chỉnh")

    args = parser.parse_args()
    if args.congvan:
        process_congvan(args.congvan, args.out)
    elif args.tokhai:
        date_str = args.date or datetime.now().strftime("%d/%m/%Y")
        process_import(args.tokhai, args.plhd, date_str, args.out)
    elif args.do and args.bk:
        date_str = args.date or (datetime.now() + timedelta(days=1)).strftime("%d/%m/%Y")
        process_shipment(args.do, args.bk, date_str, args.out, args.template, args.bk_template, args.inv, args.pl)
    else:
        parser.error("Cần cung cấp (--do và --bk), --tokhai, hoặc --congvan.")


if __name__ == '__main__':
    main()
