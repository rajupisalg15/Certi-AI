const axios = require('axios');
const key = 'AIzaSyDYeoa8jfDxz2tX5ynvNwbF_S6JsJI9xNA';
axios.get(`https://generativelanguage.googleapis.com/v1beta/models?key=${key}`)
  .then(res => {
      console.log(res.data.models.map(m => m.name).join('\n'));
  })
  .catch(err => console.error(err.message));
