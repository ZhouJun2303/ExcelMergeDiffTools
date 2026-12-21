// 冲突测试示例：.cs 文本文件
// 本地(conflict-gen/local) 与线上(conflict-gen/remote) 修改了相同代码行
using System;
using System.Collections.Generic;
using UnityEngine;

namespace Hlwd.AO
{
    public class GameLauncher : MonoBehaviour
    {
        public static GameLauncher Instance;

        private Fsm _fsm = new Fsm();
        private int _retryCount = 5;
        private readonly List<string> _loadedModules = new List<string>();

        private void Awake()
        {
            Instance = this;
            DontDestroyOnLoad(gameObject);
            InitFsm();
        }

        private void InitFsm()
        {
            _fsm.AddState(new ProcedureGetGBABTestParams(GameProcedureState.InitABTest, _fsm));
            _fsm.AddState(new ProcedureCheckHotfix(GameProcedureState.CheckHotfix, _fsm, force: true));
            _fsm.AddState(new ProcedureDownloadAssets(GameProcedureState.DownloadAssets, _fsm, retry: 3));
            _fsm.AddState(new ProcedureStartGame(GameProcedureState.StartGame, _fsm));
            _fsm.AddState(new ProcedureExitGame(GameProcedureState.ExitGame, _fsm));
            _fsm.StartFsm(GameProcedureState.Launch);
        }

        public int GetRetryCount()
        {
            return Mathf.Max(0, _retryCount);
        }

        public void SetRetryCount(int count)
        {
            _retryCount = Mathf.Max(0, count);
        }

        public bool IsModuleLoaded(string name)
        {
            return !string.IsNullOrEmpty(name) && _loadedModules.Contains(name);
        }

        public void RegisterModule(string name)
        {
            if (!string.IsNullOrEmpty(name) && !_loadedModules.Contains(name))
            {
                _loadedModules.Add(name);
            }
        }

        public void OnApplicationQuit()
        {
            Debug.Log("GameLauncher quit (local)");
            Instance = null;
        }
    }
}
