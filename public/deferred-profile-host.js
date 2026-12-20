/* Deferred appearance profile host: preserve active work and apply at next reopen. */
(function(root,factory){const api=factory();if(typeof module==='object'&&module.exports)module.exports=api;else root.PakerDeferredProfile=api;})(typeof globalThis==='undefined'?window:globalThis,function(){
 'use strict';
 const labels={
 en:['Save profile','Language and theme take effect when the app is opened again. Current work is not interrupted.','Saved. Reopen the app when your work is finished.'],
 pl:['Zapisz profil','Język i motyw zostaną zastosowane po ponownym otwarciu programu. Bieżąca praca nie zostanie przerwana.','Zapisano. Otwórz program ponownie po zakończeniu pracy.'],
 de:['Profil speichern','Sprache und Design gelten beim nächsten Öffnen. Die aktuelle Arbeit wird nicht unterbrochen.','Gespeichert. Öffne die App nach Abschluss der Arbeit erneut.'],
 fr:['Enregistrer le profil','La langue et le thème seront appliqués à la prochaine ouverture. Le travail en cours continue.','Enregistré. Rouvrez l’application après votre travail.'],
 es:['Guardar perfil','El idioma y el tema se aplicarán al volver a abrir la aplicación. El trabajo actual continúa.','Guardado. Vuelva a abrir la aplicación al terminar.'],
 it:['Salva profilo','Lingua e tema si applicano alla prossima apertura. Il lavoro in corso continua.','Salvato. Riapri l’app al termine del lavoro.'],
 pt:['Guardar perfil','O idioma e o tema serão aplicados ao reabrir a aplicação. O trabalho atual continua.','Guardado. Reabra a aplicação ao terminar.'],
 nl:['Profiel opslaan','Taal en thema gelden bij de volgende opening. Het huidige werk gaat door.','Opgeslagen. Open de app opnieuw als het werk klaar is.'],
 cs:['Uložit profil','Jazyk a motiv se použijí při příštím otevření. Práce se nepřeruší.','Uloženo. Po dokončení práce aplikaci znovu otevřete.'],
 sk:['Uložiť profil','Jazyk a motív sa použijú pri ďalšom otvorení. Práca sa nepreruší.','Uložené. Po dokončení práce aplikáciu znova otvorte.'],
 uk:['Зберегти профіль','Мова й тема застосуються після повторного відкриття. Поточна робота не переривається.','Збережено. Відкрийте програму знову після завершення роботи.'],
 ru:['Сохранить профиль','Язык и тема применятся при следующем открытии. Текущая работа не прерывается.','Сохранено. Откройте приложение снова после завершения работы.'],
 tr:['Profili kaydet','Dil ve tema uygulama yeniden açıldığında geçerli olur. Mevcut çalışma kesilmez.','Kaydedildi. İşiniz bittiğinde uygulamayı yeniden açın.'],
 zh:['保存配置','重新打开应用时应用语言和主题。当前工作不会中断。','已保存。完成工作后重新打开应用。']
 };
 function mount({container,locale,storage,format,ui,doc}){
  const l=Object.hasOwn(labels,locale)?labels[locale]:labels.en;
  const dispose=ui.mount({container,locale,storage,format,doc,onApplied(){
   const status=container.querySelector('#paker-profile-status');if(status)status.textContent=l[2];
  }});
  const apply=container.querySelector('#paker-profile-apply');if(apply)apply.textContent=l[0];
  const note=doc.createElement('p');note.className='paker-profile-note';note.textContent=l[1];
  container.querySelector('#paker-profile').prepend(note);
  return dispose;
 }
 return Object.freeze({mount,locales:Object.freeze(Object.keys(labels))});
});
