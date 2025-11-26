const express = require('express');
const multer = require('multer');
const cors = require('cors');
const path = require('path');
const fs = require('fs');
const { execSync } = require('child_process');
const os = require('os');

const app = express();
const PORT = 3000;

// ========== הגדרות Multer לעלאת קבצים ==========
const storage = multer.diskStorage({
  destination: (req, file, cb) => {
    const tempDir = path.join(os.tmpdir(), 'outlook-drafts');
    if (!fs.existsSync(tempDir)) {
      fs.mkdirSync(tempDir, { recursive: true });
    }
    cb(null, tempDir);
  },
  filename: (req, file, cb) => {
    const uniqueSuffix = Date.now() + '-' + Math.round(Math.random() * 1E9);
    cb(null, file.fieldname + '-' + uniqueSuffix + path.extname(file.originalname));
  }
});

const upload = multer({
  storage: storage,
  limits: { fileSize: 25 * 1024 * 1024 } // 25MB max
});

// ========== Middleware ==========
app.use(cors());
app.use(express.json({ limit: '50mb' }));
app.use(express.urlencoded({ limit: '50mb', extended: true }));
app.use(express.static(__dirname));

// ========== WINDOWS - Outlook דרך PowerShell ==========
const createWindowsDraft = (recipient, subject, body, attachmentPath) => {
  try {
    // נקה את תווים מיוחדים
    const cleanSubject = subject.replace(/'/g, "''");
    const cleanBody = body.replace(/'/g, "''");
    const cleanRecipient = recipient.replace(/'/g, "''");
    
    // PowerShell script - גרסה משופרת
    const powershellScript = `
Add-Type -AssemblyName "Microsoft.Office.Interop.Outlook"
$outlook = New-Object -ComObject Outlook.Application
$mail = $outlook.CreateItem(0)
$mail.To = '${cleanRecipient}'
$mail.Subject = '${cleanSubject}'
$mail.Body = '${cleanBody}'
${attachmentPath ? `$mail.Attachments.Add('${attachmentPath.replace(/\\/g, '\\\\')}') | Out-Null` : ''}
$mail.Save()
$inspector = $mail.GetInspector
$inspector.Display($true)
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($mail) | Out-Null
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($outlook) | Out-Null
[System.GC]::Collect()
[System.GC]::WaitForPendingFinalizers()
`;

    // שמור את ה-Script בקובץ זמני
    const tempScript = path.join(os.tmpdir(), `outlook-${Date.now()}.ps1`);
    fs.writeFileSync(tempScript, powershellScript, 'utf8');

    console.log(`📝 יצירת טיוטה ל-${recipient}...`);

    // הפעל את ה-PowerShell Script
    const result = execSync(`powershell -ExecutionPolicy Bypass -File "${tempScript}"`, {
      stdio: 'pipe',
      timeout: 30000,
      encoding: 'utf8',
      windowsHide: false
    });

    console.log(`✅ טיוטה נוצרה בהצלחה ל-${recipient}`);
    console.log(`📂 התוצאה: ${result}`);

    // נקה את הקובץ הזמני
    setTimeout(() => {
      try {
        if (fs.existsSync(tempScript)) {
          fs.unlinkSync(tempScript);
        }
      } catch (e) {
        console.log('⚠️ לא הצלחתי למחוק קובץ זמני (זה בסדר)');
      }
    }, 3000);

    return true;
  } catch (error) {
    console.error(`❌ שגיאה: לא היה ניתן ליצור טיוטה ל-${recipient}`);
    console.error(`   סיבה: ${error.message}`);
    if (error.stderr) {
      console.error(`   פרטים: ${error.stderr}`);
    }
    return false;
  }
};

// ========== Endpoint ראשי ==========
app.post('/create-drafts', upload.single('cv'), async (req, res) => {
  try {
    const { subject, recipients, body } = req.body;
    const attachmentPath = req.file ? req.file.path : null;

    // בדיקה שהנתונים קיימים
    if (!subject || !recipients || !body) {
      return res.status(400).json({
        success: false,
        error: 'חסרים נתונים: נושא, נמענים, או גוף ההודעה'
      });
    }

    // פרסום של רשימת הנמענים
    let recipientList = [];
    try {
      recipientList = JSON.parse(recipients);
    } catch (e) {
      return res.status(400).json({
        success: false,
        error: 'פורמט נמענים לא תקין'
      });
    }

    if (!Array.isArray(recipientList) || recipientList.length === 0) {
      return res.status(400).json({
        success: false,
        error: 'יש להזין לפחות נמען אחד'
      });
    }

 // בדיקת כתובות מייל
// בדיקת כתובות מייל - וודא שהן מחרוזות תקינות
const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
const validRecipients = recipientList
  .map(r => String(r || '').trim())
  .filter(email => email && emailRegex.test(email));

console.log('📧 נמענים שהתקבלו:', recipientList);
console.log('✅ נמענים תקינים:', validRecipients);

if (validRecipients.length === 0) {
  return res.status(400).json({
    success: false,
    error: 'לא נמצאו כתובות מייל תקינות. בדוק שהזנת כתובות בפורמט: name@domain.com'
  });
}

    console.log(`\\n📨 יצירה של ${validRecipients.length} טיוטות...`);

    const results = [];

    // יצירת טיוטה לכל נמען
    for (let i = 0; i < validRecipients.length; i++) {
      const recipient = validRecipients[i].trim();
      const success = createWindowsDraft(recipient, subject, body, attachmentPath);

      results.push({
        recipient,
        success,
        message: success ? 'טיוטה נוצרה בהצלחה' : 'כשל ביצירת הטיוטה'
      });

      // הוסף עיכוב בין טיוטות כדי למנוע בעיות
      if (i < validRecipients.length - 1) {
        await new Promise(resolve => setTimeout(resolve, 1000));
      }
    }

    // נקה את הקובץ המצורף אחרי זמן מה
    if (attachmentPath) {
      setTimeout(() => {
        try {
          if (fs.existsSync(attachmentPath)) {
            fs.unlinkSync(attachmentPath);
          }
        } catch (e) {
          // זה בסדר אם נכשל
        }
      }, 5000);
    }

    const successCount = results.filter(r => r.success).length;

    res.json({
      success: true,
      message: `נוצרו בהצלחה ${successCount}/${validRecipients.length} טיוטות`,
      results
    });

    console.log(`✅ סיום: ${successCount}/${validRecipients.length} טיוטות נוצרו\\n`);

  } catch (error) {
    console.error(`❌ שגיאה בשרת: ${error.message}`);
    res.status(500).json({
      success: false,
      error: error.message
    });
  }
});

// ========== בדיקת חיות השרת ==========
app.get('/health', (req, res) => {
  res.json({
    status: 'ok',
    platform: os.platform(),
    timestamp: new Date().toISOString()
  });
});

// ========== הפעלת השרת ==========
app.listen(PORT, '127.0.0.1', () => {
  console.log(`
╔════════════════════════════════════════╗
║  ✅ Outlook Draft Server פעיל ✅      ║
╠════════════════════════════════════════╣
║ 🌐 כתובת: http://localhost:3000       ║
║ 💻 מערכת: Windows                     ║
║ ✅ סטטוס: מוכן לבקשות                 ║
║ 📧 מחכה לבקשות טיוטה...               ║
╚════════════════════════════════════════╝

האפליקציה שלך כנראה פתוחה בקישור זה:
http://localhost:3000

אל תסגור את חלון זה! 🚫
  `);
});

// ========== עצירת graceful ==========
process.on('SIGINT', () => {
  console.log('\\n\\n🛑 עצירת השרת...');
  process.exit(0);
});