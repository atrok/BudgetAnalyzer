import { NavLink, Route, Routes } from 'react-router-dom'
import LoanModel from './components/LoanModel'

export default function App() {
  return (
    <div>
      <nav style={{ display: 'flex', gap: 12, padding: 12, borderBottom: '1px solid #e5e7eb' }}>
        <NavLink to="/accounts">Accounts</NavLink>
        <NavLink to="/reports">Reports</NavLink>
        <NavLink to="/loans">Loans</NavLink>
        <NavLink to="/settings">Settings</NavLink>
      </nav>
      <Routes>
        <Route path="/" element={<LoanModel section="accounts" />} />
        <Route path="/accounts" element={<LoanModel section="accounts" />} />
        <Route path="/reports" element={<LoanModel section="reports" />} />
        <Route path="/loans" element={<LoanModel section="loans" />} />
        <Route path="/settings" element={<LoanModel section="settings" />} />
      </Routes>
    </div>
  )
}
