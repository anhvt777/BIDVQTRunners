module.exports = {
  content: ['./index.html'],
  ...{
      theme: {
        extend: {
          fontFamily: { sans: ['Inter', 'system-ui', 'sans-serif'] },
          colors: {
            bidv: {
              50: '#eaf9f7',
              100: '#cef2ed',
              200: '#9fe4dc',
              300: '#5fcfc4',
              500: '#009b8e',
              600: '#007d73',
              700: '#006159',
              800: '#004b45',
              900: '#003531',
            },
            gold: {
              100: '#fff7d6',
              200: '#ffeeb0',
              300: '#ffe066',
              400: '#ffc800',
              500: '#f5a800',
              600: '#d48b00',
            }
          }
        }
      }
    }
};
