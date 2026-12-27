import { createApp } from "vue";
import { connect } from "office-ext-sdk";
import {
  defineParts,
  OfficeButton,
  OfficeMenu,
  OfficeToast,
} from "office-ext-sdk/parts";
import App from "./App.vue";
import "./plan.css";

defineParts(OfficeButton, OfficeMenu, OfficeToast);
void connect().then((app) => {
  document.documentElement.lang = app.context.locale;
  createApp(App, { app }).mount("#app");
});
