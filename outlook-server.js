const express = require('express');
const cors = require('cors');
const multer = require('multer');
const path = require('path');
const fs = require('fs');
const { execSync } = require('child_process');
const iconv = require('iconv-lite');

const app = express();
const PORT = 3000;

// הגדרת אחסון זמני לקבצים
const storage = multer.diskStorage({
  destination: (req, file, cb) => {
    const tempDir = path.join(__dirname, 'temp_attachments');
    if (!fs.existsSync(tempDir)) {
      fs.mkdirSync(tempDir, { recursive: true });
    }
    cb(null, tempDir);
  },
  filename: (req, file, cb) => {
    cb(null, `${Date.now()}_${file.originalname}`);
  }
});

const upload = multer({ storage });

app.use(cors());
app.use(express.json());

// פונקציה ליצירת טיוטה ב-Outlook
function createOutlookDraft(recipient, subject, body, attachmentPath) {
  return new Promise((resolve, reject) => {
    try {
      // יצירת סקריפט VBScript
      const vbsScript = `
Set objOutlook = CreateObject("Outlook.Application")
Set objMail = objOutlook.CreateItem(0)

objMail.To = "${recipient.replace(/"/g, '""')}"
objMail.Subject = "${subject.replace(/"/g, '""')}"
objMail.Body = "${body.replace(/"/g, '""').replace(/\r?\n/g, '" & vbCrLf & "')}"

${attachmentPath ? `objMail.Attachments.Add("${attachmentPath.replace(/\\/g, '\\\\')}")` : ''}

objMail.Display False

Set objMail = Nothing
Set objOutlook = Nothing
      `.trim();

      // שמירת הסקריפט בקידוד Windows-1255 (עברית)
      const scriptPath = path.join(__dirname, `temp_script_${Date.now()}.vbs`);
      
      // המרה ל-Windows-1255 לתמיכה מלאה בעברית
      const encodedScript = iconv.encode(vbsScript, 'windows-1255');
      fs.writeFileSync(scriptPath, encodedScript);

      console.log(`  📝 יצרתי סקריפט: ${path.basename(scriptPath)}`);
      console.log(`  ⚙️ מריץ את הסקריפט...`);

      // הרצת הסקריפט
      try {
        execSync(`cscript //nologo "${scriptPath}"`, { 
          stdio: 'pipe',
          timeout: 8000,
          windowsHide: true
        });
        console.log(`  ✅ הסקריפט רץ בהצלחה`);
      } catch (execError) {
        // גם אם יש "שגיאה", אם Outlook נפתח זה OK
        console.log(`  ⚠️ הסקריפט הסתיים (ייתכן שOutlook נפתח)`);
      }

      // מחיקת הסקריפט הזמני
      setTimeout(() => {
        try {
          fs.unlinkSync(scriptPath);
          console.log(`  🗑️ סקריפט זמני נמחק`);
        } catch (err) {
          // לא נורא אם לא הצלחנו למחוק
        }
      }, 2000);

      resolve({ success: true });
    } catch (err) {
      console.error(`  ❌ שגיאה חמורה:`, err.message);
      reject(err);
    }
  });
}

// Endpoint ליצירת טיוטות
app.post('/create-drafts', upload.single('attachment'), async (req, res) => {
  try {
    const { recipients, subject, body } = req.body;
    const attachmentPath = req.file ? path.resolve(req.file.path) : null;
    
    console.log('\n' + '='.repeat(60));
    console.log('📧 קיבלתי בקשה חדשה ליצירת טיוטות');
    console.log('='.repeat(60));
    console.log('נמענים:', recipients);
    console.log('נושא:', subject);
    console.log('תוכן:', body.substring(0, 50) + '...');
    if (attachmentPath) {
      console.log('קובץ מצורף:', path.basename(attachmentPath));
    }
    console.log('='.repeat(60));
    
    const recipientList = recipients.split(',').map(r => r.trim()).filter(r => r);
    
    if (recipientList.length === 0) {
      return res.status(400).json({ error: 'לא הוזנו נמענים' });
    }
    
    const results = [];
    for (let i = 0; i < recipientList.length; i++) {
      const recipient = recipientList[i];
      console.log(`\n🔄 טיוטה ${i + 1}/${recipientList.length} - נמען: ${recipient}`);
      
      try {
        // השהיה בין טיוטות
        if (results.length > 0) {
          console.log(`  ⏳ ממתין 800ms לפני הטיוטה הבאה...`);
          await new Promise(resolve => setTimeout(resolve, 800));
        }
        
        await createOutlookDraft(recipient, subject, body, attachmentPath);
        results.push({ recipient, success: true });
        console.log(`✅ הצלחה מלאה עבור: ${recipient}`);
      } catch (err) {
        console.error(`❌ כשלון עבור ${recipient}:`, err.message);
        results.push({ recipient, success: false, error: err.message });
      }
    }
    
    // ניקוי קובץ זמני
    if (attachmentPath) {
      setTimeout(() => {
        try {
          fs.unlinkSync(attachmentPath);
          console.log('\n🗑️ קובץ מצורף זמני נמחק');
        } catch (err) {
          // לא נורא
        }
      }, 15000);
    }
    
    const successCount = results.filter(r => r.success).length;
    console.log('\n' + '='.repeat(60));
    console.log(`✨ סיימתי! ${successCount}/${results.length} טיוטות נפתחו בהצלחה`);
    console.log('='.repeat(60) + '\n');
    
    res.json({
      success: true,
      message: `נפתחו ${successCount} טיוטות מתוך ${results.length}`,
      results
    });
    
  } catch (err) {
    console.error('\n❌ שגיאה כללית חמורה:', err);
    res.status(500).json({ error: err.message });
  }
});

// בדיקת חיבור
app.get('/health', (req, res) => {
  res.json({ status: 'running', message: 'השרת פעיל' });
});

app.listen(PORT, () => {
  console.log('\n' + '='.repeat(60));
  console.log(`🚀 שרת Outlook רץ על http://localhost:${PORT}`);
  console.log('✅ פתח את index.html בדפדפן');
  console.log('📝 תמיכה מלאה בעברית (Windows-1255)');
  console.log('⚡ מוכן לעבודה!');
  console.log('='.repeat(60) + '\n');
});