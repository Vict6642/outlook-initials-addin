Office.onReady(() => {
  document.getElementById("saveBtn").addEventListener("click", () => {
    Office.context.roamingSettings.set("sharedEmail", document.getElementById("sharedEmail").value);
    Office.context.roamingSettings.set("myInitials", document.getElementById("myInitials").value);
    Office.context.roamingSettings.set("colleagueInitials", document.getElementById("colleagueInitials").value);
    Office.context.roamingSettings.saveAsync(() => {
      alert("Indstillinger gemt!");
    });
  });
});
