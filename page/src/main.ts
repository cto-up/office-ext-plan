import { createApp } from "vue";
import { connect } from "office-app-sdk";
import { defineParts, OfficeButton, OfficeToast } from "office-app-sdk/parts";
import App from "./App.vue";
import "./plan.css";

defineParts(OfficeButton, OfficeToast);
void connect().then((app) => {
  document.documentElement.lang = app.context.locale;
  createApp(App, { app }).mount("#app");
});
