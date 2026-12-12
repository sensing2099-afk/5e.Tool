# 5e.Tool — ប្រព័ន្ធឯកសារសកម្មភាពសិក្សា

ឧបករណ៍ជំនួយសម្រាប់លោកគ្រូ អ្នកគ្រូ សាលាបឋមសិក្សាព្រៃអារ

- `index.html` — ទំព័រដើម (ម៉ូឌុលទាំង ១៣)
- `apps/khchey-sievphov.html` — សិស្សខ្ចីសៀវភៅរឿងនិទាន (បញ្ចូល • គណនា • នាំចេញ Excel/Word/PDF)
- `apps/sdandar-amnan.html` — ប្រឡងស្ដង់ដាអំណានប្រចាំខែ (នាំចូល Word ដើម • ចំណាត់ថ្នាក់ • វឌ្ឍនភាព • ប័ណ្ណសញ្ញា • នាំចេញ Excel/Word/PDF)
- `apps/phenkar-4.html` — ផែនការសិស្សចូលបណ្ណាល័យ កុំព្យូទ័រ អប់រំសុខភាព សិល្បៈ (បង្កើតថ្ងៃប្រចាំសប្ដាហ៍ • ចំនួនដង • អត្រាចូលរួម • នាំចូល Excel ដើម • នាំចេញ Excel/Word/PDF)
- `lib/` — ExcelJS, docx, html2canvas, jsPDF, JSZip (ដំណើរការ offline)
- `assets/` — ឡូហ្គោសាលា

ដាក់ថតទាំងមូលលើ GitHub/Vercel ឬបើក `index.html` ផ្ទាល់ក្នុង Browser។
ទិន្នន័យរក្សាទុកក្នុង localStorage របស់ Browser — ប្រើ «បម្រុងទុក (JSON)» ដើម្បីរក្សាទុកបន្ថែម។

## ដាក់ដំណើរការដោយ Docker

ត្រូវការ៖ Docker Desktop (Windows/Mac) ឬ Docker Engine (Linux)។ បើកថតនេះក្នុង Terminal រួចវាយ៖

```bash
docker compose up -d --build
```

បើកក្នុង Browser៖ http://localhost:8080  (ពីកុំព្យូទ័រផ្សេងក្នុងបណ្ដាញតែមួយ៖ http://IP-របស់-server:8080)

| ការងារ | ពាក្យបញ្ជា |
|---|---|
| មើលស្ថានភាព | `docker compose ps` |
| មើល log | `docker compose logs -f` |
| បញ្ឈប់ | `docker compose down` |
| ធ្វើបច្ចុប្បន្នភាពក្រោយកែឯកសារ | `docker compose up -d --build` |
| ប្ដូរ port (ឧ. 80) | កែ `"8080:80"` ទៅ `"80:80"` ក្នុង docker-compose.yml |

គ្មាន docker compose? ប្រើ៖
```bash
docker build -t prey-ar-school-tool .
docker run -d --name prey-ar-school-tool -p 8080:80 --restart unless-stopped prey-ar-school-tool
```

ចំណាំ៖ ទិន្នន័យសិស្សរក្សាទុកក្នុង Browser របស់អ្នកប្រើម្នាក់ៗ (localStorage) មិនមែនលើ server ទេ — គ្រូម្នាក់ៗគួរចុច «បម្រុងទុក (JSON)» ជាប្រចាំ។

## ដំណើរការលើ Laragon (Apache)

1. ចម្លងថតនេះទៅ `C:\laragon\www\5e-tool`
2. បើក Laragon → **Start All**
3. បើក Browser៖ **http://localhost/5e-tool/** (ឬ http://5e-tool.test ក្រោយចុច Reload ក្នុង Laragon)

ឯកសារ `.htaccess` កំណត់ UTF-8 និងការពារឯកសារ Docker/config មិនឱ្យគេបើកមើលបាន។


## ម៉ូឌុលទាំង ១៣ (v1.2)
| ម៉ូឌុល | ឯកសារ | ការគណនា |
|---|---|---|
| សិស្សខ្ចីសៀវភៅរឿងនិទាន | apps/khchey-sievphov.html | ខ្ចី/សង ហួសកំណត់ |
| ប្រកួតអំណាន | apps/sdandar-amnan.html | ពិន្ទុ ចំណាត់ថ្នាក់ |
| ផែនការ ៤ មុខវិជ្ជា | apps/phenkar-4.html | ថ្ងៃប្រចាំសប្ដាហ៍ ចំនួនដង |
| អាហារូបត្ថម្ភ | apps/ahara.html | អាយុ BMI រាប់ស្រី/សរុប |
| ក្លឹបជួយសិស្សរៀនយឺត | apps/klub.html | បែងចែកក្លឹប % ជួយ/រម្លស់ |
| សិស្សមានវិបត្តិ | apps/vibat.html | រាប់តាមប្រភេទ |
| ប័ណ្ណសរសើរ | apps/bannsorser.html | ចំណាត់ថ្នាក់ពីមធ្យមភាគ |
| កិច្ចការជាគម្រោង | apps/kechkar-kamrong.html | តាមដានប្រចាំខែ |
| ទស្សនកិច្ចសិក្សា | apps/tosnakech.html | បង្វិលទីតាំង ស្ថិតិត្រីមាស |
| កាលវិភាគ | apps/kalvipheak.html | ម៉ោងតាមស្តង់ដា ៣០ម៉ោង |
| ក្រុមប្រឹក្សាកុមារ | apps/kromprekhsa.html | កំណត់ហេតុ |
| ប្រជុំ គ.គ.ថ | apps/ggt.html | បោះឆ្នោត → តួនាទី |
| បំណិនជីវិតមូលដ្ឋាន | apps/bamnin.html | ផែនការ |

ម៉ូឌុលថ្មីប្រើម៉ាស៊ីនរួម `lib/5e-kit.js` / `lib/5e-kit.css` (Excel • Word • PDF ពីគំរូតែមួយ)។
