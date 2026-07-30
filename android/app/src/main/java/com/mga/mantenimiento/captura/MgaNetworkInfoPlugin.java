package com.mga.mantenimiento.captura;

import android.content.Context;
import android.net.DhcpInfo;
import android.net.wifi.WifiManager;

import com.getcapacitor.JSObject;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.CapacitorPlugin;

@CapacitorPlugin(name = "MgaNetworkInfo")
public class MgaNetworkInfoPlugin extends Plugin {
    @PluginMethod
    public void getWifiInfo(PluginCall call) {
        JSObject result = new JSObject();
        try {
            WifiManager wifiManager = (WifiManager) getContext().getApplicationContext().getSystemService(Context.WIFI_SERVICE);
            if (wifiManager == null) {
                call.resolve(result);
                return;
            }
            DhcpInfo dhcpInfo = wifiManager.getDhcpInfo();
            int ipAddress = wifiManager.getConnectionInfo() != null ? wifiManager.getConnectionInfo().getIpAddress() : 0;
            result.put("ipAddress", toIp(ipAddress));
            if (dhcpInfo != null) {
                result.put("gateway", toIp(dhcpInfo.gateway));
                result.put("netmask", toIp(dhcpInfo.netmask));
            }
        } catch (Exception ignored) {
            result.put("ipAddress", "");
            result.put("gateway", "");
            result.put("netmask", "");
        }
        call.resolve(result);
    }

    private String toIp(int value) {
        if (value == 0) return "";
        return String.format(
            "%d.%d.%d.%d",
            value & 0xff,
            (value >> 8) & 0xff,
            (value >> 16) & 0xff,
            (value >> 24) & 0xff
        );
    }
}
