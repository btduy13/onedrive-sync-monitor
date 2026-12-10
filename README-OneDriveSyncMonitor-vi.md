# OneDrive Sync Monitor cho Windows

## Cách hoạt động

Monitor chạy bằng tài khoản Windows đang đăng nhập. Mỗi 60 giây, nó đọc trạng thái `OneDrive.exe`, thư mục đồng bộ và file `SyncDiagnostics.log` của OneDrive. Các tình huống được phát hiện gồm:

- OneDrive không chạy hoặc không phản hồi.
- Thư mục đồng bộ biến mất, tài khoản đăng nhập lỗi, OneDrive tự báo sync/scan bị stall.
- Số file upload/download lỗi hoặc cảnh báo tăng.
- Có thay đổi local đang chờ nhưng các chỉ số upload/download không tiến triển trong 15 phút.

Khi lỗi xuất hiện, lỗi mới tăng, lỗi hồi phục hoặc đến kỳ nhắc lại, monitor gửi một HTTP POST tới Power Automate. Payload có thẻ Teams Adaptive Card cùng `computer`, `status`, `subject`, `reason`, `timestampUtc`, `text`, `issues` và `recipient`. Giá trị `recipient` là hộp thư IT do monitor đặt sẵn; flow phải có hành động gửi mail thật tới hộp thư này. `subject` chỉ có giá trị ở báo cáo đồng bộ ép buộc (xem bên dưới); ở cảnh báo thường nó rỗng. Nếu webhook chưa được cấu hình hoặc mạng mất, cảnh báo nằm trong log và sẽ thử gửi lại khi kết nối trở lại. Tool không tự sửa file hay restart OneDrive.

## Kiểm thử trước khi cài

Mở PowerShell trong thư mục bộ cài và chạy:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Test-OneDriveSyncMonitor.ps1
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\OneDriveSyncMonitor.ps1 -Once -LogPath "$env:TEMP\OneDriveMonitor-check.log" -StatePath "$env:TEMP\OneDriveMonitor-check-state.json"
```

Lệnh đầu giả lập trạng thái khỏe, upload lỗi, sync đứng, OneDrive tắt, hồi phục và mất kết nối webhook. Không gửi email/Teams thật. Lệnh thứ hai đọc OneDrive thật trên máy này và ghi log/state kiểm thử trong `%TEMP%`.

## Tạo nơi nhận cảnh báo trong Teams và email IT

1. Trong Microsoft Teams, tới team/channel nhận cảnh báo, chọn `...` → **Workflows** → mẫu **Send webhook alerts to a channel**. Lưu flow và sao chép URL webhook.
2. Mở flow trong Power Automate. Đảm bảo trigger **When a Teams webhook request is received** cho phép lời gọi bằng URL webhook từ monitor (tùy chọn `Anyone` nếu tenant cho phép). Mẫu này đăng thẻ Teams Adaptive Card từ payload vào channel.
3. Trước hành động **Office 365 Outlook → Send an email (V2)**, thêm Condition: `@equals(triggerBody()?['sendEmail'], true)`. Nhánh Yes gửi tới hộp thư IT; nhánh No bỏ qua email. Menu tray điều khiển email bằng cờ `sendEmail`.
4. IT nên là owner/co-owner của flow để cảnh báo không phụ thuộc vào một tài khoản cá nhân.
5. Trong **Send an email (V2)**, đặt **Subject** bằng biểu thức `if(empty(triggerBody()?['subject']), '<tiêu đề hiện có>', triggerBody()?['subject'])`. Báo cáo đồng bộ ép buộc có `subject` dạng `Forced sync Completed: <tên máy> (run 20261211-0500)`, nên IT nhìn tiêu đề thư là biết kết quả.
6. Thêm quy tắc trong flow: nếu đến 06:30 (giờ Việt Nam) chưa có báo cáo đồng bộ ép buộc của hôm nay (`reason` là `forced-sync`), cảnh báo IT. Không có báo cáo nghĩa là máy chủ đang tắt, tài khoản Windows đã đăng xuất hoặc phần mềm không chạy. Phần mềm không thể tự báo những trường hợp này. Báo cáo vẫn tới flow khi **Gửi email IT** đang tắt (`sendEmail` là `false`), nên quy tắc phải dựa trên lần chạy của flow, không dựa vào email.

URL webhook là bí mật của flow. Chỉ dán vào màn hình cài đặt trên máy cần theo dõi; không đưa vào email hoặc tài liệu công khai. Hành động Outlook gửi mail bằng account đã kết nối trong Power Automate.

Flow Power Automate của công ty do IT quản lý. URL webhook được lưu mã hóa riêng trên từng máy, không đóng gói trong ZIP. Khi cài máy khác, lấy URL từ flow theo quyền truy cập của bạn và dán lúc cài.

Tài liệu Microsoft: [Tạo Teams webhook bằng Workflows](https://learn.microsoft.com/en-us/microsoftteams/platform/webhooks-and-connectors/how-to/add-incoming-webhook), [Send an email (V2)](https://learn.microsoft.com/en-us/connectors/office365/).

## Đồng bộ ép buộc hằng ngày

Mục tiêu: sáng ra, đội kỹ sư thấy dữ liệu SharePoint mới trên thư mục chia sẻ của máy chủ. Từ 1.8.0, bộ đồng bộ nhiều thư viện chạy một lượt đồng bộ ép buộc mỗi ngày. Phần mềm chạy trong phiên Windows đang đăng nhập, nên tài khoản trên máy chủ phải luôn đăng nhập. Bật tự đăng nhập sau khi khởi động lại máy. Khi máy tắt hoặc tài khoản đăng xuất, phần mềm không chạy và không thể cảnh báo.

**Khi nào chạy.** Mặc định 05:00 giờ Việt Nam, mỗi ngày một lần. Lượt theo lịch luôn phải bắt đầu trong `ForcedSyncCatchUpHours` (mặc định 3 giờ) kể từ giờ hẹn, kể cả khi bộ đồng bộ đang chạy lúc đến giờ: nó bắt đầu ở chu kỳ đầu tiên sau giờ hẹn. Quá hạn đó, ngày hôm ấy ghi là `Failed` với tóm tắt "missed" và không chạy, vì kỹ sư đang làm việc. Khi đồng bộ đang tạm dừng (có file `supervisor.stop`), bộ đồng bộ không bắt đầu lượt nào (theo lịch, chạy bù hay chạy tay); nó chờ, và việc chờ không tự làm mất ngày đó. Nút **Đồng bộ ép buộc ngay** chạy ở chu kỳ tới, vào bất kỳ giờ nào. Nút bị từ chối khi `forced-sync.json` còn ghi đang chạy, kể cả khi mất tín hiệu. Yêu cầu chạy tay có trước giờ bắt đầu của một lượt được coi là đã thực hiện và bị xóa khi lượt đó kết thúc.

**Nó làm gì.** Với mỗi thư viện, theo thứ tự:

1. **Đọc thay đổi trên cloud:** đọc hết thay đổi từ lần trước.
2. **Quét file trên máy:** duyệt toàn bộ thư viện cục bộ.
3. **Đối chiếu và chuyển file:** chuyển mọi file đã sẵn sàng, theo cùng quy tắc của chu kỳ thường, không giới hạn số lượng.
4. **Chờ OneDrive áp dụng nốt thay đổi:** mỗi 60 giây kiểm tra lại phần còn chờ, tối đa `ForcedSyncSettleMinutes`.
5. Gửi báo cáo cho IT.

**Nó không bao giờ làm.** Không tải lên file mà OneDrive chưa tự đồng bộ (ngoại lệ duy nhất là cứu hộ khi monitor báo OneDrive bị đứng). Một file cục bộ không có bản trên cloud chờ 24 giờ rồi chuyển sang chờ xử lý. Không ghi đè file cục bộ khi chưa có baseline đã xác minh bằng hash. Không tải về file chỉ có trên cloud (online-only). Không xóa file ở cả hai phía. Không tự giải quyết file `NeedsReview`. Nó không thể bắt OneDrive tải một file: thay đổi trên cloud mà OneDrive chưa áp dụng chỉ được báo cáo.

**Đọc kết quả trên bảng theo dõi.** Dòng **Đồng bộ ép buộc** cho biết lần chạy gần nhất (theo lịch hay chạy tay), hạn, giờ xong và dòng **Lần tới**. Trạng thái cả lần chạy:

| Nhãn | Giá trị | Nghĩa |
|---|---|---|
| Hoàn tất | `Completed` | Mọi thư viện đã đọc và quét xong, không còn file chờ, kẹt hay lỗi. File cần xử lý không ngăn trạng thái này; số lượng nằm trong báo cáo. |
| Chưa hoàn tất | `Incomplete` | Hết giờ hoặc hết thời gian chờ mà còn việc, thư viện bị chặn, file kẹt, thay đổi cloud OneDrive chưa áp dụng, operator tạm dừng, hoặc có file chuyển lỗi. |
| Thất bại | `Failed` | Lần chạy không bắt đầu được hoặc chết giữa chừng, hoặc ngày đó bị bỏ lỡ. |

Mỗi thư viện có trạng thái riêng: Hoàn tất, Chưa xong, Bị chặn, Bỏ qua. Các số theo thư viện: thay đổi cloud, đã quét, tải về (cloud → máy), tải lên (máy → cloud), đã xác minh, chờ OneDrive, kẹt, cần xử lý, còn chờ, chuyển lỗi, và "Thay đổi trên cloud OneDrive chưa tải về" kèm tối đa 20 đường dẫn. Khi dòng ghi "Mất tín hiệu", bộ đồng bộ đã dừng giữa lượt chạy. Trong lúc chạy, thao tác xử lý file thủ công bị từ chối và cập nhật phần mềm phải chờ. Thay đổi trên cloud mà OneDrive chưa áp dụng sau hơn 24 giờ không còn giữ lượt chạy ở "Chưa hoàn tất"; chúng được báo riêng (`StaleAwaiting`), bảng theo dõi ghi "N thay đổi trên cloud quá 24 giờ chưa về máy".

Dòng tiêu đề của bảng theo dõi chỉ xanh khi mọi thứ ổn: nó chuyển đỏ khi monitor báo lỗi Critical trong `state.json` (ví dụ OneDrive.exe không chạy), vàng khi monitor có cảnh báo, chưa cập nhật quá 5 phút, `status.json` không đọc được 3 lần liền, hoặc lượt đồng bộ ép buộc hôm nay chưa chạy hay bị lỡ.

**Báo cáo cho IT.** Sau mỗi lần chạy, monitor gửi một báo cáo qua webhook (một báo cáo cho mỗi lần chạy). Nếu gửi lỗi, nó thử lại ở chu kỳ sau. Nếu chưa có webhook, báo cáo chỉ nằm trong `monitor.log`. Tiêu đề (`subject`): `Forced sync <Completed|Incomplete|Failed>: <tên máy> (run <yyyyMMdd-HHmm>)`.

**Tùy chọn** trong `%LOCALAPPDATA%\OneDriveSyncMonitor\config.json` (giờ sai định dạng bị bỏ qua và dùng mặc định). Giờ và bật/tắt cũng chỉnh được ở tab **Cài đặt**, mục "Đồng bộ ép buộc hằng ngày".

| Tùy chọn | Mặc định | Ý nghĩa |
|---|---|---|
| `ForcedSyncEnabled` | `true` | Bật hoặc tắt lịch hằng ngày |
| `ForcedSyncTime` | `"05:00"` | Giờ hẹn, `HH:mm` 24 giờ |
| `ForcedSyncTimeZone` | `"SE Asia Standard Time"` | Múi giờ Windows; cũng áp dụng cho `UpdateTime` |
| `ForcedSyncMaxMinutes` | `150` | Hạn chót một lần chạy, 30 đến 600 phút |
| `ForcedSyncSettleMinutes` | `30` | Thời gian chờ OneDrive tối đa, 0 đến 120 phút |
| `ForcedSyncCatchUpHours` | `3` | Trễ bao lâu vẫn được chạy bù, 0 đến 12 giờ |
| `UpdateTime` | `"04:15"` | Giờ kiểm tra cập nhật hằng ngày |

## Tạm dừng đồng bộ

- **Operator pause:** bấm **Tạm dừng đồng bộ** trên bảng theo dõi. Chu kỳ đang chạy làm xong rồi mới dừng (nút hiện "Sẽ dừng sau chu kỳ hiện tại"). Monitor không bao giờ tự tiếp tục; bấm **Tiếp tục đồng bộ**. Cập nhật phần mềm giữ nguyên trạng thái tạm dừng này.
- **Tạm dừng tạm thời:** thao tác thủ công trên một file hoặc đăng nhập, kiểm tra quyền ghi tự tạm dừng đồng bộ rồi bật lại. Nếu tiến trình thao tác bị đóng giữa chừng, monitor thấy nó đã thoát và tự tiếp tục đồng bộ (ghi `RECOVERY` trong `monitor.log`).
- Operator pause kéo dài hơn 60 phút gây cảnh báo `Library.Paused`.
- Lúc operator pause, đồng bộ ép buộc không chạy. IT nhận báo cáo `Failed` với tóm tắt "No forced sync ran: sync is paused." Nút **Đồng bộ ép buộc ngay** chỉ chạy sau khi tiếp tục đồng bộ.
- Tạm dừng tạm thời (thao tác trên bảng theo dõi, installer, updater) giữa lượt đồng bộ ép buộc: lượt đó kết thúc `Incomplete` với tóm tắt ghi đã tạm dừng, nhưng ngày đó chưa mất. Khi hết tạm dừng mà hạn chót ban đầu chưa qua, bộ đồng bộ chạy tiếp một lượt `<RunId>-2` (rồi `-3`…), Trigger `Resume`, cùng hạn chót.

## Cảnh báo IT có thể nhận từ 1.8.0

- `Library.SupervisorCrashLoop` (Critical): monitor đã khởi động lại bộ đồng bộ từ 3 lần trong 1 giờ. Nội dung có dòng cuối của `libraries\supervisor-error.log`, tức nguyên nhân. Từ lúc đó, mỗi lần khởi động lại cách nhau 30 phút thay vì 5 phút.
- `Library.Retrying`, `Library.Pending` (Warning): một thư viện ở trạng thái Retrying từ 60 phút, hoặc Pending 60 phút mà không có file nào được chuyển.
- `Alert.ConfigUnreadable` (Critical): `config.json` hỏng hoặc không đọc được. Monitor giữ cấu hình tốt gần nhất (nếu chưa có thì dùng mặc định và tắt tự cập nhật). Sửa lại file JSON.
- `Library.Paused` (Warning): operator pause quá 60 phút.

## Cài đặt và tự cập nhật

### Bộ cài một file cho máy khác

Dùng bộ cài của bản phát hành mới nhất, bằng **tài khoản Windows sẽ dùng phần mềm**: giải nén ZIP rồi chạy `OneClick-Setup.cmd`, hoặc chạy script PowerShell một file `OneDriveSyncMonitor-MultiLibrary-AllInOne-vX.Y.Z-PowerShell-OneClick.ps1` (xem `README-MultiLibrary.md`). Installer dừng các instance của chính phần mềm trong thư mục cài của user hiện tại, thay các mục tự khởi động cũ, rồi khởi chạy bản mới; nó không dừng PowerShell hoặc OneDrive không liên quan. Cấu hình và log được giữ lại. Nếu backup Graph trước đó đang bật, installer thử bật lại sau nâng cấp; nếu xác thực thất bại, nó cảnh báo và để backup tắt. Installer dùng Startup của user nếu chính sách máy chặn tạo Scheduled Task. Giữ cửa sổ cài đặt mở cho đến khi báo hoàn tất.

Sau khi cài, biểu tượng OneDrive Sync Monitor xuất hiện ở vùng khay hệ thống cạnh đồng hồ. Nhấp đúp icon để mở bảng theo dõi; nhấp phải để xem trạng thái, **Mở bảng theo dõi**, mở log monitor, mở thư mục dữ liệu, gửi test alert, bật/tắt mục **Gửi email IT**, khởi động lại monitor, xem trạng thái từng thư viện hoặc ẩn icon. Chọn “Ẩn icon và tiếp tục chạy nền” chỉ đóng giao diện; monitor vẫn chạy. Chọn “Dừng monitor và thoát icon” mới dừng cả monitor.

Bộ cài sẽ hỏi URL webhook Power Automate. URL không nằm trong EXE, nên phải lấy từ flow của công ty và dán riêng trên mỗi máy. Nếu bỏ trống, tool vẫn ghi log local nhưng **không gửi cảnh báo tới IT**. Sau khi cài, wizard gửi một cảnh báo `TEST ONLY`; kiểm tra Teams **và** email IT trước khi tin vào cảnh báo tự động. Mỗi máy mặc định dùng tên máy Windows của chính nó.

Wizard cũng hỏi có thiết lập sao lưu trực tiếp bằng Microsoft Graph hay không. Nếu chọn, máy cần `Microsoft.Graph.Authentication`. Với thư viện SharePoint, ưu tiên ứng dụng Entra + chứng chỉ riêng của máy (hướng dẫn bên dưới); cách này không cần đăng nhập `archive` khi watcher chạy nền. Chọn **SharePoint document library** cho nguồn `Design - Documents`; không chọn OneDrive cá nhân. Wizard xác minh site và thư viện từ URL trước khi lưu cấu hình. Chỉ bật sao lưu tự động sau khi thử **một file mẫu mới**, xác nhận đường dẫn cloud đúng. Nếu bỏ qua, monitor vẫn chạy nhưng sao lưu Graph chưa bật. Không đưa private key vào ZIP hoặc sao chép sang máy khác.

Ô kiểm thử tải file cần đường dẫn **tương đối của một file mẫu mới bên trong thư mục nguồn đã chọn**, ví dụ `Test-IT\probe.txt`. Không nhập đường dẫn ổ đĩa như `Z:\`. Nhấn Enter để bỏ qua; monitor và cảnh báo vẫn hoạt động, còn sao lưu Graph chưa bật. Trước khi thử tải file, xác nhận email tài khoản Graph và URL thư viện được in ra đúng đích cần dùng.

EXE được tạo bằng IExpress có sẵn trong Windows và hiện **chưa được ký mã**. Nếu chính sách công ty chặn EXE chưa ký, nhờ IT kiểm tra/ký hoặc dùng bộ ZIP; không tắt SmartScreen hay chính sách bảo mật để chạy. Tạo lại EXE từ mã nguồn bằng `powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Build-OneClickInstaller.ps1`. Auto-update chương trình sau cài vẫn dùng GitHub Release và checksum như bên dưới.

Giải nén bộ cài vào một thư mục, sau đó nhấp đúp `Setup-OneDriveSyncMonitor.cmd`. Dán URL webhook khi được hỏi; có thể để trống và cấu hình sau. Installer ưu tiên Task Scheduler; nếu chính sách máy chặn tạo task, nó dùng mục Startup của user Windows hiện tại. Cả hai cách đều tự chạy khi user đăng nhập.

Cách cài bằng PowerShell và đặt mã máy riêng:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Install-OneDriveSyncMonitor.ps1 -ComputerName 'TEN-MAY' -PromptForWebhook
```

Nếu không chọn `-ComputerName`, cảnh báo dùng tên Windows hiện tại. Bộ cài nằm tại `%LOCALAPPDATA%\OneDriveSyncMonitor`; log tại `monitor.log`, trạng thái gần nhất tại `state.json`. URL webhook được mã hóa bằng Windows DPAPI cho đúng user Windows đã cài.

Bản phát hành có version trong `version.json`. Với cấu hình **không dùng chứng chỉ**, monitor kiểm tra GitHub Release khi khởi động, hằng ngày lúc `UpdateTime` (mặc định 04:15) và khi bấm **Cập nhật ngay** trên bảng theo dõi. Nút này chạy vào bất kỳ giờ nào, kể cả khi tự cập nhật đang tắt. Chu kỳ kiểm tra 24 giờ cũ đã bỏ. Khi có version mới:

1. Nếu đồng bộ ép buộc đang chạy, cập nhật ghi `Tạm hoãn` và thử lại ở chu kỳ sau. Cập nhật không bao giờ chạy giữa một lần đồng bộ ép buộc.
2. Monitor tải ZIP bộ cài và kiểm tra SHA-256 từ asset `.sha256` tương ứng.
3. Updater sao lưu file chương trình vào `.previous\`, dừng monitor, bộ đồng bộ và tray, rồi chép file mới. `config.json`, `state.json`, `monitor.log` và webhook mã hóa không bị ghi đè. Operator pause được giữ nguyên.
4. Monitor mới phải ghi dòng khởi động vào `monitor.log` trong 3 phút. Nếu không, updater khôi phục bản cũ từ `.previous\`, khởi động lại bản cũ và ghi `Failed`. Khi thành công, `.previous\` bị xóa.

Tắt tự cập nhật bằng:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Install-OneDriveSyncMonitor.ps1 -DisableAutoUpdate
```

Để bật lại auto-update trên máy đã cài, chạy `Install-OneDriveSyncMonitor.ps1 -EnableAutoUpdate`. Kết quả mỗi lần kiểm tra nằm trong `update-status.json` (thư mục cài) và dòng **Cập nhật** trên bảng theo dõi; trường `Detail` nêu lý do.

| `Result` | Nhãn | Nghĩa |
|---|---|---|
| `UpToDate` | Đã là bản mới nhất | Không có version mới. |
| `Updating` | Đang cập nhật | Updater đang cài và xác minh. Dưới 10 phút monitor không kiểm tra thêm. Quá 15 phút mà version chưa đổi, monitor ghi `Failed`. |
| `Updated` | Đã cập nhật | Bản mới đã khởi động. |
| `Deferred` | Tạm hoãn | Đồng bộ ép buộc đang chạy. Yêu cầu thủ công vẫn được giữ. |
| `Failed` | Thất bại | Kiểm tra, tải, cài hoặc xác minh lỗi; nếu đã cài thì đã quay về bản cũ. |

Sau `Failed`, monitor không tự thử lại cùng version trong 6 giờ. **Cập nhật ngay** bỏ qua quy tắc này. Với backup dùng chứng chỉ, tự cập nhật mã bị **chặn dù cờ auto-update đang bật**, và **Cập nhật ngay** cũng bị từ chối với kết quả `Failed`: checksum đặt cùng GitHub Release không đủ để xác thực mã chạy với khóa riêng. IT cần kiểm tra nguồn phát hành và cài bản mới thủ công cho đến khi có cơ chế ký độc lập.

Không đưa GitHub token vào máy cài đặt. Vì vậy repo chứa bản release tự cập nhật phải cho phép máy theo dõi tải asset công khai; secret webhook không nằm trong repo hoặc file ZIP.

### Cập nhật qua GitHub CLI (tùy chọn)

Nếu máy đã cài GitHub CLI (`gh.exe` có chữ ký số hợp lệ của GitHub, Inc.) và user Windows chạy monitor đã đăng nhập bằng `gh auth login`, monitor dùng `gh` để kiểm tra và tải bản phát hành. Kênh này có xác thực nên không bị giới hạn lượt gọi API ẩn danh và vẫn chạy nếu repo chuyển sang private. Không cần thêm cấu hình; kiểm tra SHA-256 và ZIP vẫn giữ nguyên. Nếu `gh` không có, không có chữ ký hợp lệ, chưa đăng nhập, bị lỗi hoặc bị treo (tối đa 30 giây mỗi lệnh, 120 giây khi tải), monitor ghi một dòng `WARN` rồi dùng đường HTTPS ẩn danh như cũ ngay trong lần kiểm tra đó. `monitor.log` ghi `INFO update check via gh` hoặc `INFO update check via https`. Đăng nhập `gh` sẽ lưu GitHub token của user đó trên máy, vì vậy chỉ làm khi IT cho phép. Kiểm tra đăng nhập bằng `gh auth status --hostname github.com` dưới đúng user đó.

## Thử gửi cảnh báo thật

Sau khi cài và dán URL webhook, chạy:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$env:LOCALAPPDATA\OneDriveSyncMonitor\OneDriveSyncMonitor.ps1" -TestAlert
```

Thông báo có chữ `TEST ONLY` và tên máy. Kiểm tra cả channel Teams, hộp thư IT và lịch sử chạy flow. `-TestAlert` không đổi trạng thái OneDrive thật. Trường `recipient` trong JSON không tự gửi email; Condition `sendEmail` trong flow quyết định có gửi email hay không.

## Sao lưu trực tiếp lên OneDrive khi ứng dụng sync lỗi

`OneDriveCloudBackup.ps1` giữ đường dẫn tương đối dưới thư mục SharePoint local và dùng Microsoft Graph để khôi phục thay đổi một phía đã có mốc xác minh: local thay đổi còn cloud giữ mốc cũ thì push lên cloud; cloud thay đổi còn local giữ mốc cũ thì pull về local. Graph delta được kiểm tra theo chu kỳ để phát hiện thay đổi từ cloud ngay cả khi Windows không tạo event local. Nếu cả local và cloud đều thay đổi, hoặc file chỉ tồn tại một phía nhưng chưa có mốc chung, tool không chọn theo timestamp, không ghi đè, không xóa file; nó ghi conflict để IT xử lý. File online-only (Files On-Demand) bị bỏ qua để không hydrate thư viện lớn ngoài ý muốn.

Chế độ này cần đăng nhập tài khoản Microsoft 365 một lần với quyền Graph `Files.ReadWrite`. Chạy trên máy đã cài monitor:

```powershell
powershell.exe -NoProfile -Command "Install-Module Microsoft.Graph.Authentication -Scope CurrentUser -Force"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$env:LOCALAPPDATA\OneDriveSyncMonitor\OneDriveCloudBackup.ps1" -Setup
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$env:LOCALAPPDATA\OneDriveSyncMonitor\OneDriveCloudBackup.ps1" -Once -RelativePath 'Documents\example.docx'
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$env:LOCALAPPDATA\OneDriveSyncMonitor\OneDriveCloudBackup.ps1" -Enable
```

Lệnh `-Setup` lấy thư mục Business1, tenant và email từ cấu hình OneDrive của Windows, yêu cầu đăng nhập đúng tài khoản đó rồi xác nhận drive cloud. `-Once -RelativePath` thử riêng một file; `-Enable` theo dõi các lần lưu tiếp theo mà không tải hàng loạt file cũ. Sau khi bạn lưu thay đổi mới, tool tải lên đúng đường dẫn nếu phiên bản cloud chưa bị người khác sửa. Nếu phát hiện xung đột hoặc tải lên thất bại, tool giữ file local, báo Teams/email IT qua webhook monitor và thử lại ở vòng sau. Tool chạy khi user Windows đăng nhập và tự nạp script mới sau cập nhật release.

Đối với thư viện SharePoint `Design - Documents`, dùng URL `https://aspectengwa.sharepoint.com/sites/Design/Shared%20Documents/Forms/AllItems.aspx` và nguồn local `D:\Users\qqqq\aspectengineering.com.au\Design - Documents`. Chế độ cũ `-SetupSharePoint` dùng tài khoản Business1 với quyền delegated `Files.ReadWrite.All`, `Sites.Read.All`; nó có thể cần đăng nhập lại và không phù hợp để cam kết chạy nền không gián đoạn.

### Sao lưu SharePoint chạy nền bằng ứng dụng Entra + chứng chỉ

IT tạo **app registration riêng** trong đúng tenant, cấp Microsoft Graph **Application** permission `Sites.Selected` và admin consent. Sau đó cấp ứng dụng vai trò `write` trên **site Design** (không phải toàn bộ SharePoint) theo [hướng dẫn selected permissions của Microsoft](https://learn.microsoft.com/en-us/graph/permissions-selected-overview). Quyền `Sites.Selected` một mình chưa đủ: phải có cả site grant. Việc này cho phép ứng dụng ghi trong site Design; nếu cần giới hạn tới riêng document library, cần thiết kế `Lists.SelectedOperations.Selected` riêng trước khi cấp quyền.

Trên từng máy, chạy helper bằng **đúng Windows user sẽ chạy watcher**. Helper tạo khóa riêng không export được trong `Cert:\CurrentUser\My` và chỉ xuất chứng chỉ công khai `.cer`:

```powershell
$p = "$env:LOCALAPPDATA\OneDriveSyncMonitor"
& "$p\New-CloudBackupCertificate.ps1" -PublicCertPath "$env:USERPROFILE\Desktop\OneDriveCloudBackup-$env:COMPUTERNAME.cer"
```

IT tải file `.cer` công khai lên **Certificates & secrets** của app registration; không gửi private key/PFX. Ghi lại tenant ID, app (client) ID và thumbprint do helper in ra. Sau khi IT đã cấp site grant, chạy trên máy cần sao lưu:

```powershell
& "$p\OneDriveCloudBackup.ps1" -SetupSharePoint `
  -SharePointLibraryUrl 'https://aspectengwa.sharepoint.com/sites/Design/Shared%20Documents/Forms/AllItems.aspx' `
  -SourceRoot 'D:\Users\qqqq\aspectengineering.com.au\Design - Documents' `
  -TenantId '<tenant-guid>' -ClientId '<app-guid>' -CertificateThumbprint '<thumbprint>'
```

Lệnh thiết lập chỉ đọc Graph để xác minh **đúng site và document library**, lưu cấu hình nhưng **không bật tự động**. Tạo một file mẫu mới bên trong nguồn, chạy `& "$p\OneDriveCloudBackup.ps1" -Once -RelativePath 'Test-IT\probe.txt' -NoAlerts`, kiểm tra `uploaded=1, failed=0` và file xuất hiện ở đúng thư viện/đường dẫn SharePoint. Chỉ sau đó chạy `& "$p\OneDriveCloudBackup.ps1" -Enable` và kiểm tra watcher trong một phiên Windows mới. Nếu kiểm tra quyền hoặc chứng chỉ thất bại, giữ backup tắt và nhờ IT xử lý; không cấp quyền tenant-wide `Sites.ReadWrite.All` cho tiện.

Để lập mốc an toàn cho file đã có từ trước, IT có thể dùng `-Once -Repair -BaselineAll -NoAlerts`. Lệnh này chỉ đối chiếu các file local đã có nội dung: file giống cloud thì được nhận mốc; file khác nhau hoặc chỉ có một phía được báo conflict, không copy hàng loạt. Thư mục lớn có thể cần rất nhiều lệnh Graph và thời gian dài; nên kiểm tra phạm vi trước khi chạy. Chế độ cũ `-BaselineAll -Backfill` là migration một chiều có chủ đích, không dùng cho thư viện 400 GB hoặc để tự chọn bên thắng.

Trạng thái cloud backup nằm ở `%LOCALAPPDATA%\OneDriveSyncMonitor\cloud-backup-state.json`; log ở `cloud-backup.log`. Watcher dùng chứng chỉ kiểm tra lại kết nối Graph khoảng mỗi 10 phút kể cả khi không có file mới; lỗi xác thực/quyền được ghi log và báo qua webhook monitor nếu webhook hoạt động. Không xóa file trạng thái khi đang dùng: nó giữ mốc phiên bản cloud để tránh ghi đè thay đổi của người khác. Cấu hình SharePoint mới dùng `SyncMode = BidirectionalRepair`. Có thể kiểm thử một file đã có mốc bằng `-Once -Repair -RelativePath 'folder\file.ext'`. `-Once -Repair -BaselineAll` chỉ kiểm kê an toàn: file chưa có mốc mà khác nhau sẽ báo conflict, không copy hàng loạt. Nếu IT đã kiểm tra và chủ động chọn bên đúng cho **một file cụ thể**, dùng `-Once -Repair -RelativePath 'folder\file.ext' -ResolveWith Local` để push local, hoặc `-ResolveWith Cloud` để pull cloud. Hai lệnh này chỉ hoạt động với đúng một đường dẫn, ghi `MANUAL-PUSHED`/`MANUAL-PULLED` vào log và không chạy nền. Xóa và đổi tên vẫn không được tự động nhân bản; nếu `-Once` báo lỗi, chưa chạy `-Enable`. Muốn dừng, chạy script với `-Disable`.

## Gỡ cài đặt

Trong ZIP đã giải nén hoặc thư mục `%LOCALAPPDATA%\OneDriveSyncMonitor`, chạy `OneClick-Uninstall.cmd` bằng **đúng Windows user đã cài**. Lệnh gỡ một-click dừng tiến trình của đúng bản cài này, xóa các mục tự khởi động và các file chương trình đã biết. `config.json`, `cloud-backup.json`, `state.json`, `cloud-backup-state.json`, log và chứng chỉ cá nhân vẫn được giữ để IT kiểm tra hoặc cài lại. Nó không gỡ ứng dụng Microsoft OneDrive.

Lựa chọn dùng PowerShell:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Uninstall-OneDriveSyncMonitor.ps1 -RemoveProgramFiles
```

Chỉ dùng `-RemoveFiles` khi muốn xóa **cả dữ liệu cấu hình, trạng thái và log** sau khi đã lưu chứng cứ; bộ gỡ một-click **không** dùng tùy chọn này.

`-RemoveFiles` từ chối chạy khi thư mục `recovery\` còn file (bản cục bộ bị thay thế khi đồng bộ, có thể là bản duy nhất). Sao chép các file đó đi nơi khác, hoặc thêm `-IncludeRecoveredFiles` để xóa chúng cùng mọi thứ khác.

## Giới hạn

Monitor chạy khi Windows user đang đăng nhập. Nếu máy tắt, ngủ hoặc mất mạng, nó không thể gửi cảnh báo ngay; cảnh báo sẽ chờ gửi khi máy chạy và kết nối lại. Chỉ số trong `SyncDiagnostics.log` là tín hiệu của OneDrive, không phải xác nhận từng file đã lên cloud. Hãy dùng lịch sử phiên bản/kiểm tra file trên OneDrive nếu cần xác nhận một file cụ thể.

- Máy chủ phải luôn đăng nhập tài khoản Windows chạy phần mềm (bật tự đăng nhập sau khi khởi động lại). Khi đăng xuất, phần mềm không chạy, không đồng bộ ép buộc và không thể cảnh báo; chỉ quy tắc 06:30 trong flow phát hiện được.
- Bản phát hành không được ký mã. Checksum SHA-256 nằm cùng bản phát hành với gói cài, nên chỉ phát hiện tải lỗi, không chứng minh gói là của IT.
- Đồng bộ ép buộc không thể bắt OneDrive tải một file. Thay đổi trên cloud mà OneDrive chưa áp dụng chỉ được báo cáo; kiểm tra OneDrive trên máy chủ.
- Chưa có thay đổi nào của 1.8.0 được chạy thử với tenant Microsoft 365 thật trước khi phát hành. Theo dõi báo cáo và cảnh báo vài ngày đầu.
