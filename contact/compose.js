const form = document.querySelector("#message-form");
const email = document.querySelector("#email-link");
const message = document.querySelector("#message");

form.addEventListener("submit", event => {
  event.preventDefault();
  const body = message.value.trim();
  window.location.href = body ? `${email.href}?body=${encodeURIComponent(body)}` : email.href;
});
