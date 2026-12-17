import { createRoot } from 'react-dom/client'
import App from './App'

// 不要包 StrictMode：它会让 useEffect 跑两次，宿主连接与读表会被触发两遍
createRoot(document.getElementById('root')!).render(<App />)
