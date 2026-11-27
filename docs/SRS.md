# Đặc tả yêu cầu phần mềm (SRS): script2ppt

| | |
|---|---|
| Phiên bản tài liệu | 1.0 |
| Ngày | 27/11/2026 |
| Nguồn | Viết lại từ code hiện tại (`main.py`, `s2p/`) và `README.md` |

> Sơ đồ trong tài liệu viết bằng Mermaid. GitHub hiển thị trực tiếp. Trong VS Code cần extension *Markdown Preview Mermaid Support* để xem dạng hình.

---

## 1. Giới thiệu

### 1.1 Mục đích
Tài liệu này mô tả chức năng, dữ liệu, giao diện dòng lệnh và các ràng buộc của script2ppt. Nó dùng làm cơ sở khi sửa code, kiểm thử, hoặc chuyển công cụ sang nền tảng khác.

### 1.2 Phạm vi
script2ppt là công cụ dòng lệnh chạy hoàn toàn trên máy. Đầu vào là một script bài giảng tiếng Anh. Đầu ra gồm:

- Một file PowerPoint có cấu trúc khoá học, speaker notes, và audio giọng Anh-Anh nhúng sẵn trong từng slide.
- Một file `deck.json` chứa nội dung slide, sửa tay được.
- Tuỳ chọn: một video MP4.

Ngoài phạm vi: giao diện đồ hoạ, dịch vụ đám mây, chỉnh sửa PPTX sau khi đã tạo.

### 1.3 Thuật ngữ
| Thuật ngữ | Nghĩa |
|---|---|
| Script | File văn bản `.txt` / `.md` chứa lời giảng tiếng Anh |
| Deck | Cấu trúc dữ liệu của cả bài trình chiếu, lưu dưới dạng `deck.json` |
| Narration | Lời giảng của một slide. Được đọc thành audio và ghi vào speaker notes |
| Chunk (phần) | Một đoạn của script, tối đa khoảng `--chunk-words` từ, gửi cho LLM một lần |
| Lượt 1 / Lượt 2 | Hai lượt gọi LLM: lượt 1 theo từng phần, lượt 2 trên dàn ý toàn bài |
| TTS | Chuyển văn bản thành giọng nói (Kokoro-82M hoặc `say` của macOS) |

---

## 2. Mô tả tổng quan

### 2.1 Bối cảnh sản phẩm
Công cụ ghép bốn thành phần chạy trên máy:

| Thành phần | Vai trò |
|---|---|
| Ollama + Qwen2.5 7B | Dựng nội dung slide từ script (qua HTTP `localhost:11434`) |
| Kokoro-82M | Đọc lời giảng giọng Anh-Anh |
| python-pptx | Tạo file PPTX |
| ffmpeg, LibreOffice, poppler | Chuyển audio sang MP3; xuất MP4 |

### 2.2 Người dùng
Người soạn bài giảng (giảng viên, BA làm đào tạo nội bộ). Họ biết chạy vài lệnh Terminal nhưng không cần biết lập trình.

### 2.3 Môi trường vận hành
- MacBook Apple Silicon (M1/M2/M3), macOS 13 trở lên, RAM từ 8 GB, ổ cứng trống khoảng 8 GB.
- Python 3.10–3.12. Kokoro chưa hỗ trợ 3.13.
- Gói Python: `python-pptx`, `requests`, `Pillow`, `numpy`, `soundfile`, `kokoro`.

### 2.4 Ràng buộc
- **C-1:** Không gửi dữ liệu ra ngoài máy. Chỉ cần internet khi cài đặt và khi Kokoro tải giọng lần đầu (khoảng 330 MB).
- **C-2:** Lời giảng luôn bằng tiếng Anh-Anh, cả khi chữ trên slide là tiếng Việt.
- **C-3:** Prompt hệ thống cố định vai trò là *khoá đào tạo Business Analysis ngành bảo hiểm* (`STYLE` trong `s2p/llm.py`). Muốn dùng cho lĩnh vực khác thì phải sửa prompt.

### 2.5 Giả định
- Script là văn bản thường, các đoạn cách nhau bằng dòng trống.
- Script có thể là bản ghi lời nói chưa sạch. LLM được yêu cầu làm sạch nhưng không thêm dữ kiện mới.

---

## 3. Luồng xử lý

### 3.1 Tổng quan

```mermaid
flowchart TD
    A["script.txt"] --> B["Bước 1: Ollama, 2 lượt gọi LLM"]
    A2["deck.json có sẵn (--from-json)"] --> B2["Bước 1: load_deck()"]
    B --> C["Chuẩn hoá deck<br/>normalise, lời giảng mặc định, đáp án quiz"]
    B2 --> C
    C -- "lưu (chỉ khi chạy từ script)" --> J["output/&lt;tên&gt;/deck.json"]
    J -. "sửa tay rồi chạy lại" .-> A2
    C -- "slide + narration" --> D["Bước 2: đọc lời giảng (Kokoro)"]
    P["pronunciations.json"] --> D
    D <-- "đọc / ghi" --> K["audio/*.mp3 (cache)"]
    D -- "MP3 + thời lượng" --> E["Bước 3: dựng PPTX (python-pptx)"]
    T["Theme / template"] --> E
    E --> O["&lt;tên&gt;.pptx"]
    E -. "chỉ khi --mp4" .-> F["Bước 4: xuất MP4"]
    F -.-> V["&lt;tên&gt;.mp4"]
```

Terminal in tiến độ `[1/4]` đến `[4/4]` cho bốn bước.

### 3.2 Bước 1: dựng nội dung

```mermaid
flowchart LR
    S["script.txt"] --> SP["Chia phần<br/>theo đoạn văn, ≤ chunk-words"]
    SP --> L1["Lượt 1 (mỗi phần)<br/>section, slide, từ vựng"]
    L1 --> G["Gộp section trùng tên"]
    G -- "rút gọn" --> O["Dàn ý ≤ 12.000 ký tự"]
    O --> L2["Lượt 2 (toàn bài)<br/>tiêu đề, mục tiêu, tóm tắt, quiz"]
    L2 --> U["unload(): giải phóng RAM"]
    U --> AS["assemble()"]
    G -- "slide nội dung" --> AS
    AS --> N["normalise_deck + add_quiz_answers"]
```

### 3.3 Bước 2: audio cho từng slide

```mermaid
flowchart LR
    N["narration"] --> PT["prepare_text<br/>thay từ, đổi ký hiệu"]
    PT --> H["Khoá = sha1(engine, giọng, tốc độ, chữ)"]
    H --> Q{"Đã có<br/>slideNN_khoá.mp3?"}
    Q -- "có" --> R["Dùng lại"]
    Q -- "chưa" --> SY["Tổng hợp bằng Kokoro<br/>→ WAV → MP3"]
    SY --> R
    R --> OUT["Đường dẫn MP3 + thời lượng"]
```

---

## 4. Yêu cầu chức năng

### 4.1 Đầu vào
| Mã | Yêu cầu |
|---|---|
| FR-01 | Nhận một file script (`.txt`/`.md`, UTF-8) qua đối số vị trí, **hoặc** một `deck.json` qua `--from-json`. Thiếu cả hai thì báo lỗi và dừng. |
| FR-02 | Thư mục output mặc định là `output/<tên>/`. Tên lấy từ tên file script. Với `--from-json`: nếu file tên `deck.json` thì lấy tên thư mục cha, không thì lấy phần trước dấu chấm đầu tiên (`foo.deck.json` → `foo`). Có `-o` thì dùng thư mục đó. |

### 4.2 Bước 1: nội dung (backend Ollama)
| Mã | Yêu cầu |
|---|---|
| FR-10 | Trước khi gọi model, kiểm tra Ollama trả lời ở `--ollama-host` và model đã được pull. Nếu không thì dừng, kèm hướng dẫn (`ollama serve`, `ollama pull <model>`, hoặc `--llm heuristic`). |
| FR-11 | Chia script theo dòng trống thành các phần tối đa `--chunk-words` từ (mặc định 1000). Không cắt ngang một đoạn văn. |
| FR-12 | **Lượt 1:** gửi từng phần cho LLM kèm JSON schema. Kết quả gồm các section; mỗi section có slide loại `bullets`, `concepts`, `process`, `comparison` hoặc `stats`; mỗi slide có `narration`. Kèm theo danh sách từ vựng có bản dịch tiếng Việt. |
| FR-13 | Nếu section đầu của phần sau trùng tên (không phân biệt hoa thường) với section cuối của phần trước thì gộp slide vào section đó. |
| FR-14 | **Lượt 2:** gửi dàn ý (tiêu đề section và ý chính mỗi slide, tối đa 12.000 ký tự) để lấy tiêu đề khoá học, phụ đề, 3–5 mục tiêu, 4–6 ý tóm tắt, `--quiz` câu hỏi trắc nghiệm 4 lựa chọn, và lời chào/kết. |
| FR-15 | Mỗi lần gọi LLM được thử tối đa 3 lần. Sau lần lỗi đầu tiên, temperature hạ từ 0.3 xuống 0.1. Mỗi lần gọi có timeout 1800 giây. |
| FR-16 | Sau lượt 2, yêu cầu Ollama giải phóng model khỏi RAM (`keep_alive: 0`) trước khi sang bước TTS. |
| FR-17 | `--lang vi`: chữ trên slide bằng tiếng Việt, giữ thuật ngữ tiếng Anh trong ngoặc khi cần. Lời giảng vẫn tiếng Anh-Anh. |
| FR-18 | `--llm heuristic`: dựng deck không cần LLM, dựa vào tiêu đề (`#`, `Section n:`, `Part n:`, …), dòng bước (`Step 1:`, `1.`) và dòng `Thuật ngữ: định nghĩa`. Dùng để test pipeline. |

### 4.3 Bước 1: ghép và chuẩn hoá deck
| Mã | Yêu cầu |
|---|---|
| FR-20 | Ghép slide theo thứ tự: Tiêu đề → Mục tiêu → [Section → slide nội dung]… → Từ vựng → Tóm tắt → Quiz… → Đáp án quiz → Cảm ơn. |
| FR-21 | Chỉ chèn slide section khi deck có từ 2 section trở lên. |
| FR-22 | Từ vựng: bỏ thuật ngữ trùng (không phân biệt hoa thường), xếp theo ABC, mỗi slide tối đa 6 thuật ngữ. Nếu nhiều hơn thì tách trang, tiêu đề có dạng `(n/N)`. |
| FR-23 | Chuẩn hoá từng slide: nhận các tên loại khác (`content`→`bullets`, `flow`/`diagram`→`process`, `compare`→`comparison`, …). Nếu loại không hợp lệ thì suy ra từ các trường có trong slide. Cắt bớt theo giới hạn ở mục 5.2. |
| FR-24 | Bỏ slide không hợp lệ: `bullets` rỗng, `concepts` rỗng, `process` dưới 2 bước, `stats` dưới 2 số liệu, `comparison` cả hai cột rỗng, `quiz` thiếu câu hỏi hoặc dưới 2 lựa chọn. `answer_index` bị kẹp vào khoảng hợp lệ. |
| FR-25 | Slide nào không có `narration` thì tự sinh lời giảng mặc định theo loại slide, để slide nào cũng có audio. |
| FR-26 | Nếu deck có quiz mà chưa có slide đáp án thì chèn slide `quiz_answers` ngay sau câu quiz cuối. |
| FR-27 | Lưu `deck.json` (UTF-8, giữ nguyên dấu tiếng Việt, thụt lề 2) khi chạy từ script. `--from-json` cũng chạy qua FR-23 đến FR-26. |

### 4.4 Bước 2: giọng đọc
| Mã | Yêu cầu |
|---|---|
| FR-30 | `--tts auto` (mặc định) thử Kokoro trước, lỗi thì chuyển sang `say` của macOS. `--tts kokoro` báo lỗi luôn nếu Kokoro hỏng. `--tts none` bỏ qua bước 2. |
| FR-31 | Kokoro dùng `lang_code='b'` (Anh-Anh). Giọng hợp lệ: `bf_emma`, `bf_isabella`, `bf_alice`, `bf_lily`, `bm_george`, `bm_lewis`, `bm_daniel`, `bm_fable`. Giọng ngoài danh sách thì dùng `bf_emma`. |
| FR-32 | Khi rơi về `say`, giọng Kokoro được đổi sang giọng `en_GB` cùng giới tính đã cài trên máy (nam: Daniel, Oliver, Arthur; nữ: Serena, Kate, Stephanie, Martha). |
| FR-33 | Trước khi đọc: bỏ ký tự markdown; thay từ theo `pronunciations.json` (từ dài trước, khớp nguyên từ); đổi `₹…lakh/crore`, `$…K/M`, `$`, `%`, `&` thành chữ. Thay đổi này chỉ áp dụng cho audio, chữ trên slide giữ nguyên. |
| FR-34 | Tách câu, chèn khoảng lặng 0,25 giây giữa các câu, ghi WAV 24 kHz rồi chuyển sang MP3 mono 128 kbps bằng ffmpeg. |
| FR-35 | Cache audio: tên file `audio/slideNN_<khoá>.mp3`, khoá là 12 ký tự đầu của sha1(engine, giọng, tốc độ, chữ đã xử lý). File đã có thì dùng lại, không đọc lại. Slide có narration rỗng thì không có audio. |
| FR-36 | Đo thời lượng MP3 bằng `ffprobe`. Không có `ffprobe` thì thời lượng bằng 0. |

### 4.5 Bước 3: PowerPoint
| Mã | Yêu cầu |
|---|---|
| FR-40 | Không có template: tạo bài 16:9 (13,333 × 7,5 inch) với style dựng sẵn. Có `--template` chứa layout *Title Only* hoặc *Title and Content* có ô tiêu đề: dùng layout của template (slide tiêu đề/cảm ơn dùng *Title Slide* nếu có) và xoá slide sẵn có trong đó. Template không có layout dùng được thì dùng style dựng sẵn. |
| FR-41 | Vẽ mỗi loại slide bằng shape gốc của PowerPoint để người dùng sửa được. Slide `process` có trường `mermaid` và máy có `mmdc` thì chèn ảnh sơ đồ Mermaid. Không thì vẽ bằng shape. |
| FR-42 | Slide có `callout` (trừ tiêu đề, section, cảm ơn) có thanh "Key point:" / "Ghi nhớ:" ở cuối slide. |
| FR-43 | Khi không dùng template: hiện số trang ở góc phải trên, trừ slide tiêu đề, section và cảm ơn. |
| FR-44 | Ghi `narration` vào speaker notes của slide. |
| FR-45 | Nhúng MP3 dạng audio, kèm biểu tượng loa ở góc phải dưới. Mặc định tự phát khi mở slide. `--no-autoplay` đổi sang bấm mới phát. |
| FR-46 | `--auto-advance`: tự chuyển slide sau thời lượng audio + 0,8 giây. Chỉ có tác dụng khi thời lượng lớn hơn 0. |
| FR-47 | Nhãn trên slide (MỤC TIÊU, TỪ VỰNG, ĐÁP ÁN, …) theo `--lang`. Màu và font lấy từ `--primary`, `--accent`, `--font`. |

### 4.6 Bước 4: video (tuỳ chọn)
| Mã | Yêu cầu |
|---|---|
| FR-50 | Chỉ chạy khi có `--mp4`. Cần `soffice` (LibreOffice), `pdftoppm` (poppler) và `ffmpeg`. Thiếu công cụ nào thì dừng và báo tên công cụ đó. |
| FR-51 | PPTX → PDF (LibreOffice headless) → PNG rộng 1920 px → mỗi slide thành một đoạn H.264 25 fps + AAC 48 kHz → nối thành `<tên>.mp4` (bật faststart). |
| FR-52 | Mỗi đoạn dài bằng audio + 0,8 giây. Slide không có audio hiện 4 giây im lặng. Số ảnh khác số slide thì in cảnh báo. |

---

## 5. Dữ liệu

### 5.1 Cấu trúc `deck.json`
```json
{
  "title": "string",
  "subtitle": "string",
  "slides": [
    { "type": "bullets", "title": "string", "narration": "string",
      "callout": "string (tuỳ chọn)", "bullets": ["string"] }
  ]
}
```
Mọi slide có `type`, `title`, `narration`. Ngoài ra slide có thể có `callout`, `eyebrow`, `mermaid` (đều tuỳ chọn).

### 5.2 Loại slide
| `type` | Trường riêng | Giới hạn |
|---|---|---|
| `title`, `section`, `closing` | `subtitle` | |
| `objectives`, `bullets`, `summary` | `bullets[]` | tối đa 6 |
| `concepts` | `concepts[] {term, definition}` | tối đa 4 |
| `process` | `steps[]` | 2–7 |
| `comparison` | `left_title`, `left[]`, `right_title`, `right[]` | tối đa 6 mỗi cột |
| `stats` | `stats[] {value, label, detail}` | 2–4 |
| `glossary` | `terms[] {term, definition, vietnamese}` | 6 mỗi slide, tự tách trang |
| `quiz` | `question`, `options[]`, `answer_index`, `explanation` | 2–4 lựa chọn |
| `quiz_answers` | `answers[] {question, answer, explanation}` | tự sinh |

### 5.3 File khác
| File | Nội dung |
|---|---|
| `pronunciations.json` | Object `{"từ gốc": "cách đọc"}`, ví dụ `"IRDAI": "I.R.D.A.I."` |
| `output/<tên>/audio/` | MP3 cache của từng slide |
| `output/<tên>/<tên>.pptx` | Kết quả chính |

---

## 6. Giao diện dòng lệnh

```
python main.py [script] [--from-json FILE] [-o DIR]
               [--llm ollama|heuristic] [--model M] [--ollama-host URL]
               [--num-ctx N] [--chunk-words N] [--quiz N] [--lang en|vi]
               [--tts auto|kokoro|say|none] [--voice V] [--speed X] [--pronunciations FILE]
               [--template FILE] [--primary HEX] [--accent HEX] [--font NAME]
               [--no-autoplay] [--auto-advance] [--mp4]
```

| Tuỳ chọn | Mặc định | Bước |
|---|---|---|
| `--model` | `qwen2.5:7b` | 1 |
| `--ollama-host` | `http://localhost:11434` | 1 |
| `--num-ctx` | 6144 | 1 |
| `--chunk-words` | 1000 | 1 |
| `--quiz` | 5 | 1 |
| `--lang` | `en` | 1, 3 |
| `--tts` | `auto` | 2 |
| `--voice` | `bm_george` | 2 |
| `--speed` | 1.0 | 2 |
| `--pronunciations` | `pronunciations.json` | 2 |
| `--primary` / `--accent` | `14213D` / `1F7A63` | 3 |
| `--font` | `Be Vietnam Pro` | 3 |

---

## 7. Yêu cầu phi chức năng
| Mã | Yêu cầu |
|---|---|
| NFR-01 | **Riêng tư:** toàn bộ xử lý chạy trên máy người dùng (C-1). |
| NFR-02 | **Bộ nhớ:** chạy được trên máy 8 GB RAM với cấu hình mặc định. Model được giải phóng trước bước TTS (FR-16). |
| NFR-03 | **Hiệu năng:** với script khoảng 2.000 từ trên M2 8 GB, bước LLM mất 4–8 phút, bước giọng đọc 2–4 phút (theo README). |
| NFR-04 | **Dựng lại nhanh:** chạy lại bằng `--from-json` không gọi LLM, và chỉ đọc lại slide có lời giảng thay đổi (FR-35). |
| NFR-05 | **Sửa được:** slide vẽ bằng shape gốc. `deck.json` dễ đọc và sửa tay. |
| NFR-06 | **Chịu lỗi:** JSON lỗi từ LLM được thử lại (FR-15). Dữ liệu thiếu hoặc sai kiểu được chuẩn hoá thay vì làm dừng chương trình (FR-23, FR-24). |
| NFR-07 | **Tương thích:** PPTX mở được bằng PowerPoint và tự phát audio. Keynote không hỗ trợ tự phát; người dùng bấm biểu tượng loa hoặc dùng MP4. |

---

## 8. Xử lý lỗi
| Tình huống | Hành vi |
|---|---|
| Không kết nối được Ollama | Dừng, gợi ý `ollama serve` hoặc `--llm heuristic` |
| Model chưa pull | Dừng, in lệnh `ollama pull` và danh sách model đang có |
| LLM lỗi sau 3 lần | Dừng với `RuntimeError`. Người dùng giảm `--chunk-words` |
| Kokoro lỗi (thiếu gói, espeak, không tải được giọng) | Với `auto`: rơi về `say`. Với `kokoro`: dừng |
| `say` không có (máy không phải macOS) | Dừng với `RuntimeError` |
| Thiếu ffmpeg | Dừng, gợi ý cài ffmpeg |
| Thiếu ffprobe | Chạy tiếp, thời lượng audio bằng 0 |
| Thiếu `mmdc` | Slide `process` vẽ bằng shape thay vì ảnh Mermaid |
| Thiếu LibreOffice / poppler khi có `--mp4` | Dừng ở bước 4. PPTX đã được tạo trước đó |

---

## 9. Vấn đề đã biết và hướng mở rộng
- **Windows:** đường dự phòng `say` chỉ có trên macOS. Trên Windows, Kokoro lỗi thì bước 2 dừng. Script cài đặt `setup_mac.sh` và thông báo lỗi đều hướng dẫn theo Homebrew.
- **Thiếu `ffprobe`:** thời lượng bằng 0 nên timing audio là `indefinite` và `--auto-advance` không chuyển slide.
- **Lĩnh vực cố định:** prompt gắn với BA ngành bảo hiểm (C-3). Có thể tách thành tham số hoặc file cấu hình.
- **Chất lượng model 7B:** đôi khi nội dung chưa đạt. Quy trình khuyến nghị là sửa `deck.json` rồi dựng lại (NFR-04).
