// pages/index.tsx

import ExcelUploader from '../components/ExcelUploader';
import Head from 'next/head';

const HomePage: React.FC = () => {
  return (
    <div>
      <Head>
        <title>Next.js Excel Upload Demo</title>
      </Head>
      <main style={{ padding: '40px' }}>
        <h1>Demo: Upload Excel File with Next.js & ExcelJS</h1>
        <ExcelUploader />
      </main>
    </div>
  );
};

export default HomePage;