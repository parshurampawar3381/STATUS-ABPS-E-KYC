App सारखे इंस्टॉल करणे (मोबाईल + PC) — सेटअप मार्गदर्शिका
=========================================================

हे का लागते?
Google Apps Script ची लिंक (script.google.com/…) थेट "इंस्टॉल" होऊ शकत नाही. म्हणून docs/ फोल्डरमध्ये एक छोटे "इंस्टॉल-पृष्ठ" दिले आहे. ते तुमचे अॅप पूर्ण स्क्रीनवर उघडते आणि इंस्टॉलचा पर्याय देते. वापरकर्त्यांना या पृष्ठाची लिंक द्यायची.

सेटअप (एकदाच, सुमारे 10 मिनिटे)
-------------------------------
1) Apps Script मध्ये नवीन Code.gs व Index.html पेस्ट करा > Deploy > Manage deployments > Edit > New version > Deploy.
   तेथील "Web app" URL कॉपी करा (https://script.google.com/macros/s/…/exec).
2) GitHub वर repository बनवा (Public). या zip मधील सर्व फाईल्स (docs फोल्डरसह) upload करा.
3) GitHub > Settings > Pages > Source: "Deploy from a branch" > Branch: main, फोल्डर: /docs > Save.
   1–2 मिनिटांत लिंक मिळेल: https://तुमचे-नाव.github.io/रेपो-नाव/
4) docs/config.js उघडून (GitHub वर पेन्सिल चिन्ह) PASTE_YOUR_APPS_SCRIPT_WEB_APP_URL_HERE च्या जागी पायरी 1 ची URL पेस्ट करा > Commit.
5) Apps Script > Project Settings > Script Properties मध्ये INSTALL_URL = पायरी 3 ची GitHub Pages लिंक जोडा.
   (यामुळे कोणी चुकून थेट Apps Script लिंक उघडली तरी अॅपच्या वरती "App म्हणून इंस्टॉल करा" पट्टी दिसते.)
6) वापरकर्त्यांना फक्त पायरी 3 ची लिंक द्या.

वापरकर्त्यांसाठी
----------------
- Android (Chrome / Edge / Samsung Internet): लिंक उघडताच खाली "इंस्टॉल करा" पट्टी येते > दाबा > Install.
- Windows / Mac / Linux (Chrome / Edge): लिंक उघडताच उजव्या कोपऱ्यात "इंस्टॉल करा" येते (किंवा address bar मधील इंस्टॉल चिन्ह) > Install. App स्वतःच्या विंडोत उघडते.
- iPhone / iPad: Apple इंस्टॉल बटन देत नाही. Safari मध्ये लिंक उघडा > Share ⬆︎ > Add to Home Screen > Add. (पृष्ठावर ही सूचना आपोआप दिसते.)
- इंस्टॉल झाल्यावर App होम स्क्रीन / Start मेनूमधून उघडते आणि पूर्ण स्क्रीन दिसते. मोबाईलवर मोबाईल-रचना, PC वर रुंद रचना आपोआप.

मर्यादा / लक्षात ठेवा
---------------------
- Gmail (वैयक्तिक) खात्यावरून Deploy केले असल्यास Google वरती "हे अॅप Google ने बनवलेले नाही" अशी एक पट्टी दाखवतो; ती काढता येत नाही (Workspace खात्यावर दिसत नाही).
- App उघडण्यासाठी इंटरनेट लागते (डेटा Google Sheet मधून येतो). इंटरनेट नसल्यास फक्त लोडिंग स्क्रीन दिसते.
- App लोड होत नसल्यास लोडिंग स्क्रीनवरील "थेट उघडा" लिंक वापरा.
- config.js मध्ये फक्त Web app URL असते; कोणताही पासवर्ड / PIN / डेटा तेथे ठेवू नका.
- Apps Script पुन्हा Deploy केल्यावर URL तीच राहते (Edit > New version निवडल्यास). नवीन deployment बनवल्यास URL बदलते — तेव्हा config.js अपडेट करा.
