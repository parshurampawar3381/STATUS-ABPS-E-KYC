# ABPS / E-KYC Mobile Web App — GitHub Source Package

ही repository ABPS / E-KYC प्रणालीचा **source code** ठेवण्यासाठी आहे. हा GitHub Pages वर थेट चालणारा static website नाही. `Code.gs` हा Google Apps Script backend आहे आणि `Index.html` हा त्याचा frontend आहे. प्रत्यक्ष अॅप चालवण्यासाठी Google Apps Script मधून Web App Deploy करणे आवश्यक आहे.

## फोल्डरमधील फाईल्स
- `Code.gs` — Google Apps Script server-side code
- `Index.html` — mobile-friendly user interface
- `README_MR.txt` — मराठी setup व वापर सूचना
- `docs/` — इंस्टॉल-पृष्ठ (PWA) — GitHub Pages साठी; मार्गदर्शिका `README_PWA_MR.txt`
- `appsscript.json` — Apps Script manifest (V8, Web App सेटिंग्ज, ई-मेल परवानगी)

## GitHub वर अपलोड कसे करायचे
1. GitHub मध्ये sign in करा.
2. `New repository` निवडा.
3. Repository name: `ABPS-Google-System` (किंवा तुमच्या पसंतीचे नाव).
4. सरकारी कामाचा source code मर्यादित ठेवायचा असल्यास **Private** निवडा.
5. `Create repository` करा.
6. `Add file` → `Upload files` निवडा.
7. या ZIP मधील `Code.gs`, `Index.html`, `appsscript.json`, `README_MR.txt` आणि `README_GITHUB_MR.md` या फाईल्स drag-and-drop करा. ZIP फाईल स्वतः upload करण्याऐवजी Extract करून आतल्या फाईल्स upload करा.
8. खाली `Commit changes` निवडा.

## Google Apps Script मध्ये वापरणे / अपडेट करणे
1. GitHub मधील `Code.gs` उघडा आणि पूर्ण मजकूर कॉपी करा.
2. Google Sheets → Extensions → Apps Script मधील `Code.gs` मध्ये paste करा.
3. GitHub मधील `Index.html` उघडा आणि पूर्ण मजकूर कॉपी करा.
4. Apps Script मधील `Index` HTML फाईलमध्ये paste करा.
5. Save करून Deploy → Manage deployments → Edit → New version → Deploy करा.

## अत्यंत महत्त्वाची सुरक्षा सूचना
- मूळ Excel/Google Sheet, मजुरांची नावे, Job Card, Aadhaar किंवा इतर वैयक्तिक माहिती GitHub वर **कधीही upload करू नका**.
- Master Google Spreadsheet कोणत्याही User सोबत share करू नका.
- GitHub repository मध्ये password, OTP, API key, Script Properties किंवा वैयक्तिक डेटा ठेवू नका.
- शक्यतो Private repository वापरा आणि फक्त अधिकृत लोकांनाच access द्या.
- GitHub Pages enable करू नका; या अॅपचा backend Google Apps Script वर चालतो.
- हा source package आहे; GitHub वर upload केल्याने अॅप आपोआप deploy किंवा update होत नाही.

## महत्त्वाची मर्यादा
V3 मध्ये User registration email OTP वर आधारित आहे. ग्रामपंचायत निवडून User registration करतो आणि एका ग्रामपंचायतीत कमाल दोन सक्रिय User ठेवले जातात. OTP-verified email असलेला अनधिकृत व्यक्ती रिकामी जागा आधी घेऊ नये यासाठी प्रत्यक्ष वापरापूर्वी कर्मचारी ओळख पडताळणी / मंजुरीची व्यवस्था लागू करणे आवश्यक आहे.
