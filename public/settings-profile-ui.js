/* Paker SDK Settings profile UI 0.1.0, text-only interchange; no clipboard permission or file access. */
(function(root){
  'use strict';
  const labels={
  "pl": [
    "Profil wyglądu",
    "Skopiuj lub wklej profil języka i motywu",
    "Eksportuj",
    "Podgląd importu",
    "Zastosuj i odśwież",
    "Anuluj",
    "Sprawdź zmianę przed zastosowaniem.",
    "Nieprawidłowy profil lub brak dostępu do ustawień.",
    "Zmiana nie została zastosowana. Ponów podgląd.",
    "Nie udało się potwierdzić cofnięcia zmian. Sprawdź ustawienia ręcznie."
  ],
  "en": [
    "Appearance profile",
    "Copy or paste the language and theme profile",
    "Export",
    "Preview import",
    "Apply and reload",
    "Cancel",
    "Review the change before applying.",
    "Invalid profile or settings unavailable.",
    "No change applied. Preview again.",
    "Rollback could not be verified. Check settings manually."
  ],
  "de": [
    "Darstellungsprofil",
    "Sprach- und Designprofil kopieren oder einfügen",
    "Exportieren",
    "Importvorschau",
    "Anwenden und neu laden",
    "Abbrechen",
    "Änderung vor dem Anwenden prüfen.",
    "Ungültiges Profil oder Einstellungen nicht verfügbar.",
    "Keine Änderung angewendet. Vorschau erneut öffnen.",
    "Rücknahme nicht bestätigt. Einstellungen manuell prüfen."
  ],
  "fr": [
    "Profil d’apparence",
    "Copier ou coller le profil de langue et de thème",
    "Exporter",
    "Aperçu de l’import",
    "Appliquer et recharger",
    "Annuler",
    "Vérifiez le changement avant application.",
    "Profil invalide ou réglages indisponibles.",
    "Aucune modification appliquée. Refaites l’aperçu.",
    "Annulation non vérifiée. Vérifiez les réglages manuellement."
  ],
  "es": [
    "Perfil de apariencia",
    "Copia o pega el perfil de idioma y tema",
    "Exportar",
    "Vista previa de importación",
    "Aplicar y recargar",
    "Cancelar",
    "Revisa el cambio antes de aplicarlo.",
    "Perfil no válido o ajustes no disponibles.",
    "No se aplicó ningún cambio. Repite la vista previa.",
    "No se pudo verificar la reversión. Revisa los ajustes manualmente."
  ],
  "it": [
    "Profilo aspetto",
    "Copia o incolla il profilo di lingua e tema",
    "Esporta",
    "Anteprima importazione",
    "Applica e ricarica",
    "Annulla",
    "Verifica la modifica prima di applicarla.",
    "Profilo non valido o impostazioni non disponibili.",
    "Nessuna modifica applicata. Ripeti l’anteprima.",
    "Ripristino non verificato. Controlla le impostazioni manualmente."
  ],
  "pt": [
    "Perfil de aparência",
    "Copie ou cole o perfil de idioma e tema",
    "Exportar",
    "Pré-visualizar importação",
    "Aplicar e recarregar",
    "Cancelar",
    "Verifique a alteração antes de aplicar.",
    "Perfil inválido ou definições indisponíveis.",
    "Nenhuma alteração aplicada. Repita a pré-visualização.",
    "Não foi possível verificar a reversão. Verifique as definições manualmente."
  ],
  "nl": [
    "Weergaveprofiel",
    "Kopieer of plak het taal- en themaprofiel",
    "Exporteren",
    "Importvoorbeeld",
    "Toepassen en herladen",
    "Annuleren",
    "Controleer de wijziging vóór het toepassen.",
    "Ongeldig profiel of instellingen niet beschikbaar.",
    "Geen wijziging toegepast. Bekijk opnieuw.",
    "Herstel niet bevestigd. Controleer instellingen handmatig."
  ],
  "cs": [
    "Profil vzhledu",
    "Zkopírujte nebo vložte profil jazyka a motivu",
    "Exportovat",
    "Náhled importu",
    "Použít a obnovit",
    "Zrušit",
    "Před použitím zkontrolujte změnu.",
    "Neplatný profil nebo nedostupná nastavení.",
    "Změna nebyla použita. Zopakujte náhled.",
    "Vrácení změn nebylo ověřeno. Zkontrolujte nastavení ručně."
  ],
  "sk": [
    "Profil vzhľadu",
    "Skopírujte alebo vložte profil jazyka a motívu",
    "Exportovať",
    "Náhľad importu",
    "Použiť a obnoviť",
    "Zrušiť",
    "Pred použitím skontrolujte zmenu.",
    "Neplatný profil alebo nedostupné nastavenia.",
    "Zmena nebola použitá. Zopakujte náhľad.",
    "Vrátenie zmien nebolo overené. Skontrolujte nastavenia ručne."
  ],
  "uk": [
    "Профіль вигляду",
    "Скопіюйте або вставте профіль мови й теми",
    "Експорт",
    "Перегляд імпорту",
    "Застосувати й оновити",
    "Скасувати",
    "Перевірте зміну перед застосуванням.",
    "Недійсний профіль або налаштування недоступні.",
    "Зміни не застосовано. Повторіть перегляд.",
    "Відновлення не підтверджено. Перевірте налаштування вручну."
  ],
  "ru": [
    "Профиль оформления",
    "Скопируйте или вставьте профиль языка и темы",
    "Экспорт",
    "Просмотр импорта",
    "Применить и обновить",
    "Отмена",
    "Проверьте изменение перед применением.",
    "Недопустимый профиль или настройки недоступны.",
    "Изменения не применены. Повторите просмотр.",
    "Откат не подтверждён. Проверьте настройки вручную."
  ],
  "tr": [
    "Görünüm profili",
    "Dil ve tema profilini kopyalayın veya yapıştırın",
    "Dışa aktar",
    "İçe aktarmayı önizle",
    "Uygula ve yenile",
    "İptal",
    "Uygulamadan önce değişikliği inceleyin.",
    "Geçersiz profil veya ayarlar kullanılamıyor.",
    "Değişiklik uygulanmadı. Yeniden önizleyin.",
    "Geri alma doğrulanamadı. Ayarları elle kontrol edin."
  ],
  "zh": [
    "外观配置",
    "复制或粘贴语言和主题配置",
    "导出",
    "预览导入",
    "应用并刷新",
    "取消",
    "应用前请检查更改。",
    "配置无效或设置不可用。",
    "未应用更改。请重新预览。",
    "无法确认回滚。请手动检查设置。"
  ]
};
  function mount({container,locale,storage,format,onApplied,doc=root.document,sdk=root.PakerSettings}){
    const l=Object.hasOwn(labels,locale)?labels[locale]:labels.en;
    const el=(tag,text,id)=>{const e=doc.createElement(tag);if(text)e.textContent=text;if(id)e.id=id;return e;};
    const button=(text,id)=>{const b=el('button',text,id);b.type='button';return b;};
    const section=el('section',null,'paker-profile');section.className='paker-profile';
    const title=el('h3',l[0]);title.className='ps-s';
    const label=el('label',l[1]);label.htmlFor='paker-profile-text';
    const text=el('textarea',null,'paker-profile-text');text.rows=3;text.spellcheck=false;text.autocomplete='off';
    text.setAttribute('data-notr','');
    const actions=el('div');actions.className='ps-seg paker-profile-actions';
    const exp=button(l[2],'paker-profile-export'),preview=button(l[3],'paker-profile-preview'),apply=button(l[4],'paker-profile-apply'),cancel=button(l[5],'paker-profile-cancel');
    const status=el('p',null,'paker-profile-status');status.setAttribute('role','status');status.setAttribute('aria-live','polite');
    actions.append(exp,preview,apply,cancel);section.append(title,label,text,actions,status);container.appendChild(section);
    let store,pending=null,disposed=false;
    try{store=sdk.createLegacyStore(storage);}catch{}
    const invalidate=()=>{pending=null;store?.cancel();apply.disabled=true;cancel.disabled=true;status.textContent='';};
    invalidate();
    if(!store){exp.disabled=preview.disabled=true;status.textContent=l[7];}
    text.addEventListener('input',()=>{if(!disposed)invalidate();});
    exp.addEventListener('click',()=>{if(disposed||!store)return;invalidate();const r=store.read();if(r.status!=='ok'){status.textContent=l[7];return;}text.value=sdk.exportProfile(r.appearance);text.focus();text.select();});
    preview.addEventListener('click',()=>{if(disposed||!store)return;invalidate();try{pending=store.prepareImport(text.value);status.textContent=l[6]+' '+format(pending.before)+' → '+format(pending.after);apply.disabled=cancel.disabled=false;}catch{status.textContent=l[7];}});
    cancel.addEventListener('click',()=>{if(!disposed)invalidate();});
    apply.addEventListener('click',()=>{if(disposed||!pending||!store)return;const p=pending;pending=null;apply.disabled=cancel.disabled=true;const result=store.applyFromUi(p);
      if(result==='applied'){onApplied();return;}status.textContent=result==='rollback-failed'?l[9]:l[8];});
    return ()=>{disposed=true;invalidate();section.remove();};
  }
  root.PakerProfileUI=Object.freeze({mount});
})(typeof window==='undefined'?globalThis:window);
