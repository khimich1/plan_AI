import { BrowserRouter, Navigate, Route, Routes } from "react-router";
import { AppLayout } from "@/app/layout/AppLayout";
import { ProtectedRoute } from "@/features/auth/components/ProtectedRoute";
import { RequireRole } from "@/features/auth/components/RequireRole";
import { useAuth } from "@/features/auth/model/AuthProvider";
import { LoginPage } from "@/pages/login/LoginPage";
import { CommercialOfferCreatePage } from "@/pages/commercial-offer-create/CommercialOfferCreatePage";
import { CommercialOfferArchivePage } from "@/pages/commercial-offer-archive/CommercialOfferArchivePage";
import { BalconyCardListPage } from "@/pages/balcony-cards/BalconyCardListPage";
import { BalconyCardPage } from "@/pages/balcony-cards/BalconyCardPage";
import { ProductionPage } from "@/pages/production/ProductionPage";
import { LogisticsPage } from "@/pages/logistics/LogisticsPage";
import { LogisticsCarriersPage } from "@/pages/logistics/LogisticsCarriersPage";
import { GsmPage } from "@/pages/gsm/GsmPage";
import { PricesPage } from "@/pages/prices/PricesPage";
import { defaultRouteForRole } from "@/shared/lib/roleRoutes";

const routerBasename = import.meta.env.BASE_URL.replace(/\/$/, "");

const RoleHomeRedirect = () => {
  const { user } = useAuth();
  return <Navigate to={defaultRouteForRole(user?.role)} replace />;
};

export const AppRouter = () => (
  <BrowserRouter basename={routerBasename}>
    <Routes>
      <Route path="/login" element={<LoginPage />} />
      <Route element={<ProtectedRoute />}>
        <Route element={<AppLayout />}>
          {/* Относительные сегменты: в RR7 надёжнее вложенности под pathless layout + basename */}
          <Route index element={<RoleHomeRedirect />} />
          <Route element={<RequireRole allowedRoles={["admin", "manager"]} />}>
            <Route path="new" element={<CommercialOfferCreatePage />} />
            <Route path="archive" element={<CommercialOfferArchivePage />} />
            <Route path="balcony-cards" element={<BalconyCardListPage />} />
            <Route path="balcony-cards/:id" element={<BalconyCardPage />} />
          </Route>
          <Route element={<RequireRole allowedRoles={["admin", "production"]} />}>
            <Route path="production" element={<ProductionPage />} />
          </Route>
          <Route element={<RequireRole allowedRoles={["admin", "logistics"]} />}>
            <Route path="logistics" element={<LogisticsPage />} />
            <Route path="logistics/carriers" element={<LogisticsCarriersPage />} />
          </Route>
          <Route element={<RequireRole allowedRoles={["admin", "accountant"]} />}>
            <Route path="gsm" element={<GsmPage />} />
          </Route>
          <Route element={<RequireRole allowedRoles={["admin", "economist"]} />}>
            <Route path="prices" element={<PricesPage />} />
          </Route>
          <Route path="*" element={<RoleHomeRedirect />} />
        </Route>
      </Route>
    </Routes>
  </BrowserRouter>
);
