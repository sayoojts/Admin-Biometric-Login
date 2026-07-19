import { ReactNode } from "react";
import { Link, useLocation } from "wouter";
import { Fingerprint, UserCircle, LogOut, Users } from "lucide-react";
import { useGetCurrentUser, useLogout } from "@workspace/api-client-react";
import { cn } from "@/lib/utils";

interface DashboardLayoutProps {
  children: ReactNode;
}

export function DashboardLayout({ children }: DashboardLayoutProps) {
  const [location, setLocation] = useLocation();
  const { data: user } = useGetCurrentUser();
  const logoutMutation = useLogout();

  const handleLogout = () => {
    logoutMutation.mutate(undefined, {
      onSuccess: () => {
        setLocation("/login");
      },
    });
  };

  const navItems = [
    { href: "/dashboard/biometric",  label: "Biometric",  icon: Fingerprint },
    { href: "/dashboard/employees",  label: "Employees",  icon: Users },
    { href: "/dashboard/account",    label: "Account",    icon: UserCircle },
  ];

  return (
    <div className="flex min-h-screen w-full flex-col md:flex-row bg-background">
      {/* Sidebar */}
      <aside className="w-full md:w-64 shrink-0 bg-[#1e232b] text-white flex flex-col justify-between border-r border-[#262c36]">
        <div>
          <div className="p-6 border-b border-[#262c36]">
            <h1 className="text-xl font-bold tracking-tight text-white flex items-center gap-2">
              <div className="w-6 h-6 bg-primary rounded-md flex items-center justify-center">
                <span className="text-xs text-white font-mono font-bold leading-none">AO</span>
              </div>
              Admin Portal
            </h1>
            <p className="mt-2 text-sm text-[#8c9bab] truncate">
              {user?.firstName ? `${user.firstName} ${user.lastName || ""}` : user?.username}
            </p>
          </div>
          
          <nav className="flex-1 p-4 space-y-1">
            {navItems.map((item) => {
              const isActive = location === item.href;
              const Icon = item.icon;
              return (
                <Link key={item.href} href={item.href} className="block">
                  <div
                    className={cn(
                      "flex items-center gap-3 px-3 py-2.5 rounded-md text-sm font-medium transition-colors cursor-pointer",
                      isActive
                        ? "bg-primary text-primary-foreground"
                        : "text-[#a0b0c0] hover:bg-[#262c36] hover:text-white"
                    )}
                  >
                    <Icon className="w-4 h-4 shrink-0" />
                    {item.label}
                  </div>
                </Link>
              );
            })}
          </nav>
        </div>

        <div className="p-4 border-t border-[#262c36]">
          <button
            onClick={handleLogout}
            disabled={logoutMutation.isPending}
            className="flex w-full items-center gap-3 px-3 py-2.5 rounded-md text-sm font-medium text-[#a0b0c0] hover:bg-[#262c36] hover:text-white transition-colors"
          >
            <LogOut className="w-4 h-4 shrink-0" />
            Sign Out
          </button>
        </div>
      </aside>

      {/* Main Content */}
      <main className="flex-1 flex flex-col min-h-screen bg-[#f8fafc]">
        <div className="flex-1 p-6 md:p-8 max-w-7xl mx-auto w-full">
          {children}
        </div>
      </main>
    </div>
  );
}
