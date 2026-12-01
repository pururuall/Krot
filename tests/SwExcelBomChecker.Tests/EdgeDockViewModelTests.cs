using SwExcelBomChecker.Models;
using SwExcelBomChecker.Services;
using SwExcelBomChecker.UI.ViewModels;
using Xunit;

namespace SwExcelBomChecker.Tests
{
    public class EdgeDockViewModelTests
    {
        [Theory]
        [InlineData(0, false, false, false, false)]
        [InlineData(1, true, false, false, false)]
        [InlineData(2, true, true, false, false)]
        [InlineData(3, true, true, true, false)]
        [InlineData(4, true, true, true, true)]
        [InlineData(7, true, true, true, true)]
        public void ApplyLiveStatus_LightsExcelOrbsProportionally(
            int openCount, bool orb1, bool orb2, bool orb3, bool orb4)
        {
            var vm = new EdgeDockViewModel(new ComparisonOptions(), new SettingsService("nonexistent_test_settings.json"));

            vm.ApplyLiveStatus(new LiveStatusSnapshot
            {
                IsSolidWorksRunning = openCount > 0,
                OpenExcelWindowCount = openCount
            });

            Assert.Equal(orb1, vm.ExcelOrb1Active);
            Assert.Equal(orb2, vm.ExcelOrb2Active);
            Assert.Equal(orb3, vm.ExcelOrb3Active);
            Assert.Equal(orb4, vm.ExcelOrb4Active);
            Assert.Equal(openCount > 0, vm.IsSolidWorksRunning);
        }

        [Fact]
        public void InitialVisualState_StartsHiddenWhenAutoHideEnabled()
        {
            var opts = new ComparisonOptions { AutoHideDock = true, DockPinnedVisible = false };
            var vm = new EdgeDockViewModel(opts, new SettingsService("nonexistent_test_settings.json"));

            Assert.Equal(DockVisualState.Hidden, vm.VisualState);
        }

        [Fact]
        public void InitialVisualState_StartsCollapsedWhenPinnedOrAutoHideDisabled()
        {
            var opts = new ComparisonOptions { AutoHideDock = false };
            var vm = new EdgeDockViewModel(opts, new SettingsService("nonexistent_test_settings.json"));

            Assert.Equal(DockVisualState.Collapsed, vm.VisualState);
        }
    }
}
