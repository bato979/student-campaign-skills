/** ينشئ Google Form وشيت الردود من CONFIG. شغّل الدالة buildForm. */
/*CONFIG_START*/
const CONFIG = {};
/*CONFIG_END*/

function buildForm() {
  const images = CONFIG.items.map(q => q.type === 'image' ? imageBlob_(q.drive) : null);
  const form = FormApp.create(CONFIG.title);
  form.setDescription(CONFIG.description || '');
  if (CONFIG.confirmation) form.setConfirmationMessage(CONFIG.confirmation);
  form.setProgressBar(CONFIG.items.some(q => q.type === 'page'));

  const made = CONFIG.items.map((q, i) => addItem_(form, q, images[i]));

  // التفرّع يُضبط بعد إنشاء كل الصفحات
  const pages = {};
  CONFIG.items.forEach((q, i) => { if (q.type === 'page' && q.id) pages[q.id] = made[i]; });
  CONFIG.items.forEach((q, i) => {
    if (q.goto) {
      made[i].setChoices(q.choices.map(c => {
        const to = q.goto[c];
        if (to === 'submit') return made[i].createChoice(c, FormApp.PageNavigationType.SUBMIT);
        if (to) return made[i].createChoice(c, pages[to]);
        return made[i].createChoice(c, FormApp.PageNavigationType.CONTINUE);
      }));
    }
    // after: إلى أين يذهب من أنهى الصفحة السابقة لهذه الصفحة
    if (q.type === 'page' && q.after) {
      made[i].setGoToPage(q.after === 'submit' ? FormApp.PageNavigationType.SUBMIT : pages[q.after]);
    }
  });

  const sheet = SpreadsheetApp.create(CONFIG.title + ' - الردود');
  form.setDestination(FormApp.DestinationType.SPREADSHEET, sheet.getId());

  try { form.setPublished(true); }
  catch (e) { Logger.log('انشر النموذج يدويًا من زر Publish: ' + e.message); }

  Logger.log('رابط التعبئة: ' + form.getPublishedUrl());
  Logger.log('رابط التعديل: ' + form.getEditUrl());
  Logger.log('شيت الردود: ' + sheet.getUrl());
}

function imageBlob_(link) {
  const id = String(link).match(/[-\w]{25,}/);
  if (!id) throw new Error('رابط صورة غير صالح: ' + link);
  return DriveApp.getFileById(id[0]).getBlob();
}

function addItem_(form, q, blob) {
  const make = {
    text: () => form.addTextItem(),
    paragraph: () => form.addParagraphTextItem(),
    choice: () => form.addMultipleChoiceItem(),
    checkbox: () => form.addCheckboxItem(),
    dropdown: () => form.addListItem(),
    scale: () => form.addScaleItem(),
    date: () => form.addDateItem(),
    page: () => form.addPageBreakItem(),
    section: () => form.addSectionHeaderItem(),
    image: () => form.addImageItem()
  };
  const item = make[q.type]();
  item.setTitle(q.title || '');
  if (q.help) item.setHelpText(q.help);
  if (q.required) item.setRequired(true);
  if (q.choices && !q.goto) item.setChoiceValues(q.choices);
  if (q.other) item.showOtherOption(true);
  if (q.type === 'scale') {
    item.setBounds(1, q.max || 5);
    if (q.labels) item.setLabels(q.labels[0], q.labels[1]);
  }
  if (q.type === 'image') item.setImage(blob);
  if (q.check) {
    const v = FormApp.createTextValidation();
    if (q.check === 'email') v.requireTextIsEmail();
    if (q.check === 'mobile') v.requireTextMatchesPattern('^05[0-9]{8}$');
    if (q.check === 'digits') v.requireTextMatchesPattern('^[0-9]+$');
    v.setHelpText({
      email: 'اكتب بريدًا صحيحًا',
      mobile: 'اكتب الرقم بالإنجليزي بهذه الصيغة: 05XXXXXXXX',
      digits: 'اكتب أرقامًا إنجليزية فقط'
    }[q.check]);
    item.setValidation(v.build());
  }
  return item;
}
