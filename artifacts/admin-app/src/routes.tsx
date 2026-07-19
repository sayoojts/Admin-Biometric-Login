import { Switch, Route, Redirect, useLocation } from "wouter";
import { useGetCurrentUser } from "@workspace/api-client-react";
import { Loader2 } from "lucide-react";

import { DashboardLayout } from "./components/layout/dashboard-layout";
import { LoginPage } from "./pages/login";
import { BiometricPage } from "./pages/dashboard/biometric";
import { AccountPage } from "./pages/dashboard/account";
import { EmployeesPage } from "./pages/dashboard/employees";

function LoadingScreen() {
  return (
    <div className="flex h-screen w-full items-center justify-center bg-background">
      <Loader2 className="h-8 w-8 animate-spin text-primary" />
    </div>
  );
}

function NotFoundPage() {
  return (
    <div className="flex h-screen items-center justify-center">
      <h1 className="text-2xl font-bold text-foreground">404 Not Found</h1>
    </div>
  );
}

export function AppRoutes() {
  const [location, setLocation] = useLocation();

  const { data: user, isLoading } = useGetCurrentUser({
    query: {
      retry: false,
      staleTime: 60_000,
      refetchOnWindowFocus: false,
    },
  });

  // Show spinner only on the initial auth check
  if (isLoading) {
    return <LoadingScreen />;
  }

  // Not authenticated — show login page
  if (!user) {
    return <LoginPage />;
  }

  // Authenticated — render the app
  return (
    <Switch>
      <Route path="/">
        <Redirect to="/dashboard/biometric" />
      </Route>
      <Route path="/login">
        <Redirect to="/dashboard/biometric" />
      </Route>
      <Route path="/dashboard">
        <Redirect to="/dashboard/biometric" />
      </Route>
      <Route path="/dashboard/biometric">
        <DashboardLayout>
          <BiometricPage />
        </DashboardLayout>
      </Route>
      <Route path="/dashboard/employees">
        <DashboardLayout>
          <EmployeesPage />
        </DashboardLayout>
      </Route>
      <Route path="/dashboard/account">
        <DashboardLayout>
          <AccountPage />
        </DashboardLayout>
      </Route>
      <Route component={NotFoundPage} />
    </Switch>
  );
}
