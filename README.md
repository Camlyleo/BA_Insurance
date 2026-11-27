# script2ppt: Script → PowerPoint có giọng đọc Anh-Anh (chạy offline trên Mac)

Đưa vào một file script bài giảng tiếng Anh (`.txt`), nhận lại:

- File **PPTX** có cấu trúc: slide tiêu đề, mục tiêu, các phần (section), khái niệm, số liệu, sơ đồ quy trình, so sánh, bảng từ vựng (kèm tiếng Việt), tóm tắt, quiz và đáp án.
- **Speaker notes** chứa lời giảng cho từng slide.
- **File MP3 nhúng sẵn trong từng slide**, đọc bằng giọng Anh-Anh tự nhiên (mặc định giọng nam `bm_george`), tự phát khi mở slide.
- Giao diện theo phong cách file *Template ppt* của bạn: nền kem, tiêu đề xanh navy, nhãn xanh lá, thẻ trắng, thanh "Key point" navy, slide section màu cam, font Be Vietnam Pro.

Mọi thứ chạy **trên máy**: Ollama (Qwen2.5 7B) để dựng nội dung, Kokoro-82M để đọc. Không gửi dữ liệu ra ngoài. Chỉ cần internet ở lần cài đặt đầu tiên.

---

## Bắt đầu nhanh (3 lệnh)

Mở app **Terminal** trên Mac, kéo thả thư mục `script2ppt` vào sau chữ `cd ` rồi Enter, sau đó:

```bash
./setup_mac.sh                                   # cài đặt, chỉ làm 1 lần
source .venv/bin/activate                        # mỗi lần mở Terminal mới
python main.py "đường/dẫn/tới/script.txt"        # tạo bài giảng
```

Mở file `.pptx` trong `output/<tên script>/` bằng PowerPoint, bấm **Slide Show**: mỗi slide tự đọc lời giảng.

---

## 1. Cài đặt (một lần, khoảng 15 phút)

Yêu cầu: MacBook Apple Silicon (M1/M2/M3), macOS 13 trở lên, trống khoảng 8 GB ổ cứng.

### Cách nhanh: chạy script cài đặt

```bash
cd script2ppt
./setup_mac.sh
```

Script sẽ cài Homebrew (nếu chưa có), Python 3.11, ffmpeg, espeak-ng, Ollama, font Be Vietnam Pro, tạo môi trường `.venv`, tải model `qwen2.5:7b` và giọng đọc Kokoro, rồi phát thử một câu bằng giọng Anh.

### Cách thủ công (nếu muốn làm từng bước)

```bash
# 1. Homebrew (bỏ qua nếu đã có)
/bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)"

# 2. Công cụ hệ thống
brew install python@3.11 ffmpeg espeak-ng
brew install --cask ollama font-be-vietnam-pro

# 3. Môi trường Python (BẮT BUỘC Python 3.10-3.12; Kokoro chưa hỗ trợ 3.13)
cd script2ppt
python3.11 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt

# 4. Model ngôn ngữ (khoảng 4.7 GB)
open -a Ollama          # hoặc: ollama serve
ollama pull qwen2.5:7b
```

Lần chạy đầu tiên, Kokoro sẽ tự tải giọng đọc (khoảng 330 MB) từ Hugging Face; sau đó chạy hoàn toàn offline.

---

## 2. Sử dụng

```bash
source .venv/bin/activate

# Thử ngay, KHÔNG cần Ollama: dựng PPTX từ nội dung mẫu đã soạn sẵn cho script của bạn
python main.py --from-json samples/insurance_industry_foundation.deck.json

# Chạy đầy đủ: script -> LLM -> giọng đọc -> PPTX
python main.py samples/insurance_industry_foundation.txt
```

Kết quả nằm trong `output/<tên script>/`:

| File | Nội dung |
|---|---|
| `<tên>.pptx` | Bài trình chiếu có audio + speaker notes |
| `deck.json` | Nội dung slide do LLM tạo (sửa được) |
| `audio/` | MP3 từng slide (được cache) |

### Sửa nội dung rồi dựng lại (khuyên dùng)

LLM 7B thỉnh thoảng viết chưa ưng ý. Mở `output/<tên>/deck.json`, sửa tiêu đề, bullet hoặc lời giảng (`narration`), rồi chạy:

```bash
python main.py --from-json output/insurance_industry_foundation/deck.json
```

Không gọi lại LLM, và chỉ những slide có lời giảng thay đổi mới bị đọc lại, nên rất nhanh.

### Tuỳ chọn hay dùng

| Tuỳ chọn | Ý nghĩa |
|---|---|
| `--voice bm_george` | Giọng Kokoro Anh-Anh. Nam: `bm_george` (mặc định), `bm_lewis`, `bm_daniel`, `bm_fable`. Nữ: `bf_emma`, `bf_isabella`, `bf_alice`, `bf_lily` |
| `--speed 0.95` | Tốc độ đọc (0.8 – 1.2) |
| `--tts say` | Dùng giọng có sẵn của macOS (Daniel, Anh-Anh) thay cho Kokoro |
| `--lang vi` | Chữ trên slide bằng tiếng Việt, lời giảng vẫn tiếng Anh-Anh |
| `--model llama3.1:8b` | Đổi model (nhớ `ollama pull` trước) |
| `--quiz 5` | Số câu hỏi quiz |
| `--auto-advance` | Tự chuyển slide khi đọc xong (thành bài giảng tự chạy) |
| `--no-autoplay` | Audio chỉ phát khi bấm vào biểu tượng loa |
| `--primary 14213D --accent 1F7A63 --font "Be Vietnam Pro"` | Đổi màu/font |
| `--template brand.pptx` | Dùng layout của một template PowerPoint thật (có layout *Title Only*/*Title and Content*) |
| `--mp4` | Xuất thêm video MP4 (cần `brew install --cask libreoffice` và `brew install poppler`) |

### Sửa cách đọc từ viết tắt

`pronunciations.json` thay từ **chỉ trong phần audio** (slide giữ nguyên). Ví dụ `"IRDAI": "I.R.D.A.I."`, `"LIC": "L.I.C."`. Thêm từ của bạn vào đó.

---

## 3. Gợi ý cho máy RAM 8 GB

- `qwen2.5:7b` dùng khoảng 5 GB RAM. Đóng bớt Chrome/Zoom khi chạy bước LLM.
- Chương trình tự giải phóng model khỏi RAM trước khi sang bước đọc giọng.
- Mặc định đã chỉnh cho 8 GB: `--num-ctx 6144`, `--chunk-words 1000`. Nếu máy quá chậm hoặc bị swap: `--num-ctx 4096 --chunk-words 700`, hoặc dùng model nhỏ hơn `--model qwen2.5:3b` (chất lượng thấp hơn).
- **Không** dùng `qwen2.5:14b` trên máy 8 GB.
- Thời gian ước tính cho script khoảng 2.000 từ trên M2 8 GB: LLM 4–8 phút, giọng đọc 2–4 phút.

---

## 4. Cách hoạt động

```
script.txt
  └─ chia đoạn (~1000 từ) ─► Ollama / Qwen2.5 7B (JSON có schema)
        lượt 1: mỗi đoạn -> các section + slide (bullets / concepts / process / comparison / stats) + từ vựng
        lượt 2: toàn bộ dàn ý -> tiêu đề khoá học, mục tiêu, tóm tắt, quiz, lời chào/kết
  └─ deck.json  (sửa được)
  └─ Kokoro-82M (lang 'b' = British) ─► MP3 từng slide (cache theo nội dung)
  └─ python-pptx ─► PPTX: slide vẽ bằng shape gốc (sửa được trong PowerPoint), notes, audio tự phát
  └─ (tuỳ chọn) LibreOffice + ffmpeg ─► MP4
```

Cấu trúc code:

```
main.py              CLI
s2p/llm.py           Prompt + schema cho Ollama, chia đoạn, ghép deck; HeuristicBackend (không cần LLM, để test)
s2p/deck.py          Mô hình dữ liệu slide, chuẩn hoá, chia trang bảng từ vựng, tạo slide đáp án quiz
s2p/tts.py           Kokoro / macOS say, chuẩn hoá chữ trước khi đọc, cache MP3
s2p/pptx_builder.py  Thiết kế slide, speaker notes, nhúng audio + tự phát
s2p/video.py         Xuất MP4
samples/             Script của bạn (insurance_industry_foundation.txt), deck.json mẫu, PPTX xem trước, và ba_insurance_script.txt để thử thêm
```

---

## 5. Xử lý sự cố

| Hiện tượng | Cách xử lý |
|---|---|
| `Cannot reach Ollama` | Mở app Ollama hoặc chạy `ollama serve` |
| `Model 'qwen2.5:7b' is not pulled` | `ollama pull qwen2.5:7b` |
| Lỗi cài `spacy` / `kokoro` khi `pip install` | Bạn đang dùng Python 3.13. Tạo lại `.venv` bằng `python3.11` |
| Lỗi liên quan `espeak` | `brew install espeak-ng` |
| Kokoro lỗi, muốn chạy tạm | `--tts say` (giọng Daniel của macOS) |
| PowerPoint báo "repair" khi mở | Chạy lại với `--no-autoplay` và báo lại cho mình |
| Keynote không tự phát audio | Keynote không hỗ trợ autoplay kiểu PowerPoint; bấm biểu tượng loa, hoặc dùng `--mp4` |
| Font hiển thị khác | Cài font: `brew install --cask font-be-vietnam-pro` |
| JSON từ LLM lỗi | Chương trình tự thử lại 3 lần; nếu vẫn lỗi, giảm `--chunk-words` |
