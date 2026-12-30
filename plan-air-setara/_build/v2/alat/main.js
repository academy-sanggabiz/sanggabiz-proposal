import { createApp, h } from 'vue';
import { OdkWebForm, webFormsPlugin } from '@getodk/web-forms';
import x1 from '../form.xml?raw'; import x2 from '../form2.xml?raw'; const xml=location.search?x2:x1;
createApp({ render: () => h(OdkWebForm, { formXml: xml, fetchFormAttachment: async () => new Response('', { status: 404 }), missingResourceBehavior: 'BLANK', onSubmit(){} }) }).use(webFormsPlugin).mount('#app');
