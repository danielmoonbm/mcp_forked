const React = require('react');
const ReactDOMServer = require('react-dom/server');
const sharp = require('sharp');
const fs = require('fs');
const fi = require('react-icons/fi');

const ICONS = {
  book: 'FiBookOpen',
  target: 'FiTarget',
  users: 'FiUsers',
  chat: 'FiMessageCircle',
  chart: 'FiBarChart2',
  check: 'FiCheckCircle',
  flag: 'FiFlag',
  clipboard: 'FiClipboard',
  mail: 'FiMail',
  zap: 'FiZap',
  award: 'FiAward',
  smile: 'FiSmile',
  edit: 'FiEdit3',
  clock: 'FiClock',
  compass: 'FiCompass',
  layers: 'FiLayers',
  playCircle: 'FiPlayCircle',
  search: 'FiSearch',
  code: 'FiCode',
  shield: 'FiShield',
};

const COLORS = {
  white: '#FFFFFF',
  orange: '#F2994A',
  navy: '#1F2A44',
  teal: '#3DB9A4',
};

async function main() {
  if (!fs.existsSync('icons')) fs.mkdirSync('icons');
  for (const [name, comp] of Object.entries(ICONS)) {
    for (const [cname, hex] of Object.entries(COLORS)) {
      const el = React.createElement(fi[comp], { color: hex, size: 256 });
      const svg = ReactDOMServer.renderToStaticMarkup(el);
      const full = svg.includes('xmlns=')
        ? svg
        : svg.replace('<svg ', '<svg xmlns="http://www.w3.org/2000/svg" ');
      const out = `icons/${name}_${cname}.png`;
      await sharp(Buffer.from(full)).resize(256, 256).png().toFile(out);
      console.log('wrote', out);
    }
  }
}

main();
