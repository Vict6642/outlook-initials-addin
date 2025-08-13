function onMessageSend(eventArgs) {
  const item = Office.context.mailbox.item;
  try {
    const currentEmail = Office.context.mailbox.userProfile.emailAddress;
    const sharedEmail = Office.context.roamingSettings.get("sharedEmail");
    const myInitials = Office.context.roamingSettings.get("myInitials");
    const colleaguesRaw = Office.context.roamingSettings.get("colleagueInitials");

    if (!sharedEmail || !myInitials) {
      eventArgs.completed({ allowEvent: true }); return;
    }

    if (currentEmail.toLowerCase() !== sharedEmail.toLowerCase()) {
      eventArgs.completed({ allowEvent: true }); return;
    }

    const colleagues = colleaguesRaw ? colleaguesRaw.split(",").map(s => s.trim()) : [];
    const allInitials = [myInitials, ...colleagues];

    item.subject.getAsync((res) => {
      if (res.status !== Office.AsyncResultStatus.Succeeded) {
        eventArgs.completed({ allowEvent: true }); return;
      }

      const subject = res.value || "";
      const alreadyIncluded = allInitials.some(init => subject.includes(init));

      if (!alreadyIncluded) {
        const updatedSubject = subject.trim() + ` // ${myInitials}`;
        item.subject.setAsync(updatedSubject, () => {
          eventArgs.completed({ allowEvent: true });
        });
      } else {
        eventArgs.completed({ allowEvent: true });
      }
    });
  } catch (e) {
    eventArgs.completed({ allowEvent: true });
  }
}
