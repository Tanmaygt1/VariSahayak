package com.varisahayak.core.walkie

import javax.inject.Inject
import javax.inject.Singleton
import kotlinx.coroutines.flow.MutableStateFlow
import kotlinx.coroutines.flow.StateFlow
import kotlinx.coroutines.flow.asStateFlow

/**
 * Switch for the push-to-talk radio.
 *
 * Off: the LiveKit server it depends on is not running, so every attempt to join a channel
 * failed with "Not signed in" and retried in the background. With this off the radio
 * buttons and channel chip are hidden and [DisabledWalkieController] is bound, which makes
 * no network calls. Flip to `true` (and bring the LiveKit server back) to restore it.
 */
object RadioFeature {
    const val ENABLED = false
}

/** A radio that is switched off: no channel, no network, push-to-talk unavailable. */
@Singleton
class DisabledWalkieController @Inject constructor() : WalkieController {

    private val _state = MutableStateFlow(
        WalkieUiState(
            channel = null,
            availableChannels = emptyList(),
            connection = WalkieConnection.NotConfigured,
            isSimulated = false,
        ),
    )
    override val state: StateFlow<WalkieUiState> = _state.asStateFlow()

    override fun join(channelId: String) = Unit
    override fun leave() = Unit
    override fun startTransmit() = Unit
    override fun stopTransmit() = Unit
}
