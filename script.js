function generateDocument() {
    // 1. Lấy file mẫu (Bạn cần để file mẫu cùng thư mục với code)
    fetch('mau_giay_phep.docx')
        .then(response => response.arrayBuffer())
        .then(data => {
            const zip = new PizZip(data);
            const doc = new window.docxtemplater(zip, {
                paragraphLoop: true,
                linebreaks: true,
            });

            // 2. Lấy dữ liệu từ Form
            const formData = {
                ten_don_vi: document.getElementById('ten_don_vi').value,
                tan_so: document.getElementById('tan_so').value,
                ngay_het_han: document.getElementById('ngay_het_han').value,
            };

            // 3. Thay thế dữ liệu vào file Word
            doc.render(formData);

            // 4. Xuất file và tải về máy
            const out = doc.getZip().generate({
                type: "blob",
                mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            });
            saveAs(out, "Giay_Phep_Xuat_Ra.docx");
        })
        .catch(error => {
            alert("Lỗi: Hãy đảm bảo bạn đang chạy tool trên môi trường web (Live Server)");
            console.error(error);
        });
}