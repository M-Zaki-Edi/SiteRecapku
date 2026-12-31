import { tokenizePhotoPath } from './src/lib/pathTokenizer';

const samplePaths = [
  'day1/before/s1/full atnea.jpg',
  'day1/before/AAU2/TimePhoto_20261228_150552.jpg',
  'day1/justifikasi/s1/full antena.jpg',
  'day1/panoramic/IMG_20261228_090015.jpg',
  'day1/panoramic/pano 30 derajat.jpg',
  'day1/rru/sec2 sec 3 L1800_21000.jpg',
  'day2/sec1/compas.jpg',
  'day2/after/sec3/view.jpg',
  'day2/tower/full tower.jpg',
  'day1/MIMO_2300/IMG-20261228-WA0003.jpg',
  'day1/EHS/full body harness.jpg',
  'day1/before/s1/sec2_view.jpg',
];

const results = samplePaths.map((path, index) =>
  tokenizePhotoPath(path, `photo-${index + 1}`)
);

console.log(JSON.stringify(results, null, 2));